"""Source-bound PDF glyph / pixel removal, with preservation outside each target."""
from __future__ import annotations

import hashlib
import io
import math
import struct
import uuid
from collections import Counter, defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET
from PIL import Image, ImageChops, ImageDraw
from local_doc_output.source_materials import AIImageMaterial
from .policy import FIELDS, NeedsReview, PRICE_FIELDS, rectangle, overlaps
from .wording import places


def character_identity(character, origin):
    # MuPDF coordinates are float32. XML's round-trip decimal coordinates and
    # rawdict origins identify the same character without near-neighbour guesses.
    return character, struct.pack('!ff', *origin)


def read_characters(page):
    """Keep the original extraction order; never substitute texttrace order."""
    return [char for block in page.get_text('rawdict')['blocks']
            for line in block.get('lines', []) for span in line['spans']
            for char in span['chars']]


def character_counts(page):
    return Counter(character_identity(char['c'], char['origin'])
                   for char in read_characters(page) if not char['c'].isspace())


def _nearby_character(key, candidates):
    """内容流重写会改变 float32 的末位。只允许同字在两轴各 0.001 点内唯一对应。"""
    character, origin = key
    x, y = struct.unpack('!ff', origin)
    match = None
    for other, count in candidates.items():
        if other[0] != character:
            continue
        ox, oy = struct.unpack('!ff', other[1])
        if abs(x - ox) <= 0.001 and abs(y - oy) <= 0.001:
            if match is not None or count != 1:
                return None
            match = other
    return match


def _current_characters(required, current):
    """先锁定原点完全相同的字符，再为未配上的字符找唯一原点，不按遍历顺序消解歧义。"""
    bound = Counter()
    for key, count in required.items():
        if key in current:
            if current[key] != count:
                return None
            bound[key] = count
    if len(bound) == len(required):
        return bound
    candidates = current - bound
    for key, count in (required - bound).items():
        match = _nearby_character(key, candidates)
        if count != 1 or match is None or match in bound:
            return None
        bound[match] = 1
    return bound


def _same_characters(expected, actual):
    if expected == actual:
        return True
    extra = actual - expected
    return _current_characters(expected - actual, extra) == extra


def remove_source_characters(engine, page, selected, location):
    """Remove bound text-show characters, not every font box touching a region.

    MuPDF's sanitizer preserves the deleted characters' text advance. Its
    callback sees the actual Unicode mapping and text/graphics transforms;
    neither extraction order nor a narrowed rectangle chooses what to delete.
    Forms are instantiated per use so an unselected placement stays intact.
    """
    before = character_counts(page)
    if not selected:
        return before
    selected = _current_characters(selected, before)
    if selected is None:
        raise NeedsReview('PDF目标字符的原点存在歧义或原文已变化：' + location, retryable=False)
    try:
        mupdf = engine.mupdf
        pdf_page = page._pdf_page()
        page_transform = mupdf.FzMatrix()
        mupdf.pdf_page_transform(pdf_page, mupdf.FzRect(), page_transform)

        class SourceFilter(mupdf.PdfSanitizeFilterOptions2):
            def __init__(self):
                super().__init__()
                self.use_virtual_text_filter()
                self.remaining = selected.copy()
                self.seen = Counter()
                self.failed = False

            def text_filter(self, context, codepoints, length, trm, ctm, bounds, *rendering):
                # A single encoded glyph may map to multiple Unicode characters.
                # Keep it intact; an unconsumed target below requires inspection.
                if length != 1:
                    return 0
                try:
                    character = chr(mupdf.pint_value(codepoints))
                    origin = mupdf.fz_transform_point(mupdf.FzPoint(trm.e, trm.f),
                        mupdf.fz_concat(mupdf.FzMatrix(ctm), page_transform))
                    if not all(math.isfinite(value) for value in (origin.x, origin.y)):
                        self.failed = True
                        return 0
                    key = character_identity(character, (origin.x, origin.y))
                    if key not in before and not character.isspace():
                        key = _nearby_character(key, before)
                    if key in selected:
                        self.seen[key] += 1
                        if self.remaining[key]:
                            self.remaining[key] -= 1
                            return 1
                except (AttributeError, TypeError, ValueError, OverflowError, RuntimeError):
                    # Never propagate a Python callback failure through a C
                    # director or claim an incompletely filtered page succeeded.
                    self.failed = True
                return 0

        source_filter = SourceFilter()
        # The installed PyMuPDF factory owns the sanitizer and its director for
        # this operation. No TOOLS/global engine option is changed.
        options = engine._make_PdfFilterOptions(instance_forms=1, recurse=0,
            ascii=1, sanitize=1, sopts=source_filter)
        mupdf.pdf_filter_page_contents(pdf_page.doc(), pdf_page, options)
    except (AttributeError, TypeError, ValueError, OverflowError, RuntimeError) as error:
        raise NeedsReview('PDF原字符删除服务无法可靠执行：' + location, retryable=False) from error
    if source_filter.failed or +source_filter.remaining or source_filter.seen != selected:
        raise NeedsReview('PDF目标字符无法按原字符和原点完整删除：' + location, retryable=False)
    expected = before - selected
    if not _same_characters(expected, character_counts(page)):
        raise NeedsReview('PDF实际删除后目标或保留字符位置不一致：' + location, retryable=False)
    return expected


def glyph_bounds(engine, page, characters):
    """Independent glyph geometry, paired to source identities, not sequence.

    XML directly exposes MuPDF's accurate glyph quads. Unlike adjusted rawdict
    quads it needs no process-global TOOLS setting. Unmapped/ambiguous glyphs
    remain unknown and only block a target that actually needs their geometry.
    """
    accurate = getattr(engine, 'TEXT_ACCURATE_BBOXES', None)
    if accurate is None:
        return [None] * len(characters)
    mapped = defaultdict(list)
    try:
        root = ET.fromstring(page.get_text('xml', flags=engine.TEXTFLAGS_RAWDICT | accurate))
        for node in root.iter('char'):
            origin = (float(node.attrib['x']), float(node.attrib['y']))
            quad = [float(value) for value in node.attrib['quad'].split()]
            if len(quad) != 8 or not all(math.isfinite(value) for value in (*origin, *quad)):
                continue
            bounds = (min(quad[0::2]), min(quad[1::2]), max(quad[0::2]), max(quad[1::2]))
            mapped[character_identity(node.attrib['c'], origin)].append(bounds)
    except (ET.ParseError, KeyError, ValueError, RuntimeError):
        return [None] * len(characters)
    keys = [character_identity(char['c'], char['origin']) for char in characters]
    counts = Counter(keys)
    return [mapped[key][0] if counts[key] == 1 and len(mapped[key]) == 1 else None for key in keys]


def type3_source_scene(engine, page, display):
    """Expose original CharProc call boundaries in a prediction-only copy.

    Non-cacheable Type3 paint precedes its extraction-only ignore_text event.
    A marker inside the actual CharProc supplies its complete entry matrix;
    original native font identity and that exact matrix bind it to source text.
    No edited output, sanitizer, font-name guess or neighbouring path is used.
    """
    m = engine.mupdf

    def matrix_key(matrix):
        values = (matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f)
        if not all(math.isfinite(value) for value in values):
            raise ValueError('Non-finite source glyph matrix')
        return struct.pack('!6f', *values)

    class Glyphs(m.FzDevice2):
        def __init__(self):
            super().__init__()
            self.items, self.fonts, self.uncached = defaultdict(set), {}, set()
            self.uncached_codes = defaultdict(set)
            self.failed = False
            for name in ('fill_text', 'stroke_text', 'ignore_text', 'clip_text', 'clip_stroke_text'):
                getattr(self, 'use_virtual_' + name)()

        def text(self, text, ctm):
            try:
                span = text.head
                while span:
                    if span.font.t3procs:
                        pointer = int(span.font.this)
                        font = self.fonts.setdefault(pointer, m.FzFont(m.ll_fz_keep_font(span.font)))
                        wrapped = m.FzTextSpan(span)
                        for index in range(span.len):
                            item = wrapped.items(index)
                            if not 0 <= item.ucs <= 0x10ffff:
                                continue
                            trm = m.FzMatrix(span.trm)
                            trm.e, trm.f = item.x, item.y
                            origin = m.fz_transform_point(m.FzPoint(item.x, item.y), m.FzMatrix(ctm))
                            key = character_identity(chr(item.ucs), (origin.x, origin.y))
                            entry = m.fz_concat(m.FzMatrix(span.font.t3matrix),
                                m.fz_concat(trm, m.FzMatrix(ctm)))
                            self.items[pointer, matrix_key(entry)].add(key)
                            if not m.fz_glyph_cacheable(font, item.gid):
                                self.uncached.add(pointer)
                                self.uncached_codes[pointer].add(item.gid)
                    span = span.next
            except Exception:
                self.failed = True

    def observe(name):
        def invoke(self, context, text, *arguments):
            self.text(text, arguments[1] if name in {'stroke_text', 'clip_stroke_text'} else arguments[0])
        return invoke

    for name in ('fill_text', 'stroke_text', 'ignore_text', 'clip_text', 'clip_stroke_text'):
        setattr(Glyphs, name, observe(name))
    glyphs = Glyphs()
    m.fz_run_display_list(display.this, glyphs, m.FzMatrix(),
        m.FzRect(m.FzRect.Fixed_INFINITE), m.FzCookie())
    m.fz_close_device(glyphs)
    if glyphs.failed:
        raise NeedsReview('PDF原字形程序来源无法完整回读，待检查', retryable=False)
    if not glyphs.uncached:
        return display, {}, matrix_key, None

    # Paired actual resource dictionaries also cover shared Forms and fonts
    # whose CharProcs inherit page resources. Never replace them with an empty
    # resource dictionary or identify a font by its displayed name.
    with engine.open(stream=page.parent.tobytes(), filetype='pdf') as clone:
        source_pdf, clone_pdf = page._pdf_page().doc(), clone[page.number]._pdf_page().doc()
        resources, fonts = {}, []

        def visit(source, copied):
            if not m.pdf_is_dict(source) or int(source.m_internal) in resources:
                return
            resources[int(source.m_internal)] = copied
            originals, copies = m.pdf_dict_gets(source, 'Font'), m.pdf_dict_gets(copied, 'Font')
            for index in range(m.pdf_dict_len(originals)):
                name = m.pdf_to_name(m.pdf_dict_get_key(originals, index))
                font, copy = m.pdf_dict_get_val(originals, index), m.pdf_dict_gets(copies, name)
                if m.pdf_to_name(m.pdf_dict_gets(font, 'Subtype')) == 'Type3':
                    fonts.append((font, copy, source))
                    visit(m.pdf_dict_gets(font, 'Resources'), m.pdf_dict_gets(copy, 'Resources'))
            for category in ('XObject', 'Pattern'):
                originals, copies = m.pdf_dict_gets(source, category), m.pdf_dict_gets(copied, category)
                for index in range(m.pdf_dict_len(originals)):
                    name = m.pdf_to_name(m.pdf_dict_get_key(originals, index))
                    obj, copy = m.pdf_dict_get_val(originals, index), m.pdf_dict_gets(copies, name)
                    visit(m.pdf_dict_gets(obj, 'Resources'), m.pdf_dict_gets(copy, 'Resources'))
            originals, copies = m.pdf_dict_gets(source, 'ExtGState'), m.pdf_dict_gets(copied, 'ExtGState')
            for index in range(m.pdf_dict_len(originals)):
                name = m.pdf_to_name(m.pdf_dict_get_key(originals, index))
                obj, copy = m.pdf_dict_get_val(originals, index), m.pdf_dict_gets(copies, name)
                visit(m.pdf_dict_getp(obj, 'SMask/G/Resources'), m.pdf_dict_getp(copy, 'SMask/G/Resources'))

        visit(m.pdf_page_resources(page._pdf_page()), m.pdf_page_resources(clone[page.number]._pdf_page()))
        scopes, bound = {}, set()
        marker_name = 'LDOS' + uuid.uuid4().hex
        marker_xref = clone.get_new_xref()
        clone.update_object(marker_xref, '<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>')
        marker_font = m.pdf_new_indirect(clone_pdf, marker_xref, 0)
        for original, copied, resource in fonts:
            stack = m.pdf_resource_stack()
            stack.resources = resource.m_internal
            try:
                descriptor = m.ll_pdf_load_font(source_pdf.m_internal, stack, original.m_internal)
            except (RuntimeError, ValueError):
                # An unused resource need not load. Every actually observed
                # uncached font still has to match below before this proof runs.
                continue
            try:
                pointer = int(descriptor.font.this)
                inherited = int(descriptor.font.t3resources) if descriptor.font.t3resources else 0
            finally:
                m.ll_pdf_drop_font(descriptor)
            if pointer not in glyphs.uncached or pointer in bound:
                continue
            if inherited and inherited not in resources:
                raise NeedsReview('PDF字形程序继承资源无法按原件对应，待检查', retryable=False)
            copied_resources = (m.pdf_copy_dict(resources[inherited]) if inherited
                                else m.pdf_new_dict(clone_pdf, 1))
            copied_fonts = m.pdf_dict_gets(copied_resources, 'Font')
            copied_fonts = m.pdf_copy_dict(copied_fonts) if copied_fonts else m.pdf_new_dict(clone_pdf, 1)
            m.pdf_dict_puts(copied_fonts, marker_name, marker_font)
            m.pdf_dict_puts(copied_resources, 'Font', copied_fonts)
            m.pdf_dict_puts(copied, 'Resources', copied_resources)
            programs = m.pdf_copy_dict(m.pdf_dict_gets(copied, 'CharProcs'))
            # Type3 uses an 8-bit identity code-to-gid map (MuPDF's Type3
            # loader). Explicit Differences bind those codes to CharProcs.
            # Programs used only by cacheable siblings need no marker; retain
            # their original native glyph-cache path.
            encoding = m.pdf_dict_getp(original, 'Encoding/Differences')
            names, code = {}, 0
            for index in range(m.pdf_array_len(encoding)):
                item = m.pdf_array_get(encoding, index)
                if m.pdf_is_int(item):
                    code = m.pdf_to_int(item)
                elif m.pdf_is_name(item) and 0 <= code < 256:
                    names[code] = m.pdf_to_name(item)
                    code += 1
            needed = glyphs.uncached_codes[pointer]
            named_programs = {names[code] for code in needed} if needed <= names.keys() else None
            # Each original program stays byte-for-byte inside its own scope.
            # Copy per font even when two font dictionaries share one stream.
            for index in range(m.pdf_dict_len(programs)):
                name = m.pdf_to_name(m.pdf_dict_get_key(programs, index))
                if named_programs is not None and name not in named_programs:
                    continue
                program = m.pdf_dict_get_val(programs, index)
                if not m.pdf_is_stream(program):
                    continue
                token = marker_name + '-' + str(len(scopes))
                scopes[token] = {transform: keys for (font, transform), keys in glyphs.items.items()
                                 if font == pointer}
                prefix = ('/Span <</ActualText (' + token + ')>> BDC q BT /' + marker_name
                    + ' 1 Tf 3 Tr 0 Tc 0 Tw 100 Tz 0 Ts 1 0 0 1 0 0 Tm (X) Tj ET Q\n').encode('ascii')
                body = engine.JM_BinFromBuffer(m.pdf_load_stream(program))
                wrapped = m.fz_new_buffer_from_copied_data(prefix + body + b'\nEMC\n')
                replacement = m.pdf_add_stream(clone_pdf, wrapped, m.PdfObj(), 0)
                m.pdf_dict_puts(programs, name, replacement)
            m.pdf_dict_puts(copied, 'CharProcs', programs)
            bound.add(pointer)
        if bound != glyphs.uncached:
            raise NeedsReview('PDF原字体与字形程序无法完整对应，待检查', retryable=False)
        # Reopen to discard loaded caches. Keep this document alive while
        # drawing: closing a PDF decouples its Type3 programs even if a display
        # list still references the font (cacheable sibling glyphs would vanish).
        marked = engine.open(stream=clone.tobytes(), filetype='pdf')
        try:
            marked_display = marked[page.number].get_displaylist()
        except Exception:
            marked.close()
            raise
    return marked_display, scopes, matrix_key, marked


def predicted_text_pixels(engine, page, selected, added_display=None):
    """Independently render the source scene with only bound text changed.

    This observes source drawing events, not the edited page's differences.
    Original fonts, glyphs, transforms, stroke, clipping and transparency reach
    MuPDF's draw device, including its raster/subpixel rules. Text alpha layers
    check actual ink collisions; they never authorize an ignored pixel region.
    """
    mupdf = engine.mupdf
    display, type3_scopes, matrix_key, type3_document = type3_source_scene(engine, page, page.get_displaylist())
    matrix = mupdf.FzMatrix(1.5, 0, 0, 1.5, 0, 0)
    bounds = mupdf.fz_round_rect(mupdf.fz_transform_rect(
        mupdf.fz_bound_display_list(display.this), matrix))
    pixels = [engine.Pixmap('raw', mupdf.fz_new_pixmap_with_bbox(
        mupdf.fz_device_rgb(), bounds, mupdf.FzSeparations(), alpha))
        for alpha in (0, 0, 1, 1)]
    for index, pixel in enumerate(pixels):
        pixel.clear_with(255) if index < 2 else pixel.clear_with()
    draws = [mupdf.fz_new_draw_device(matrix, pixel.this) for pixel in pixels]
    # Layers: unchanged source, source minus selected text, selected text alpha,
    # retained text alpha. Ordinary backgrounds/images do not become text ink.
    paint_operations = {'fill_path', 'stroke_path', 'fill_shade', 'fill_image', 'fill_image_mask'}
    aliases = {'end_mask': 'end_mask_tr', 'begin_tile': 'begin_tile_tid'}

    class SourcePaint(mupdf.FzDevice2):
        def __init__(self):
            super().__init__()
            self.failed = False
            self.seen = set()
            self.mask_depth = 0
            self.scopes = []
            self.metatext = []
            for name in callbacks:
                getattr(self, 'use_virtual_' + name)()

        def forward(self, name, arguments, layers=range(4)):
            if name == 'begin_tile':
                # Four independent renderings must not share a cached tile.
                # id=0 disables caching for this operation, not global state.
                arguments = (*arguments[:-2], 0, arguments[-1])
            function = getattr(mupdf._mupdf, 'll_fz_' + aliases.get(name, name))
            result = None
            for layer in layers:
                result = function(draws[layer].m_internal, *arguments)
            return result

        def split(self, text, ctm):
            groups = [mupdf.FzText(), mupdf.FzText()]
            hits = set()
            span = text.head
            while span:
                wrapped = mupdf.FzTextSpan(span)
                # Callback font pointers are borrowed. The new text and this
                # wrapper need their own references until the draw completes.
                font = mupdf.FzFont(mupdf.ll_fz_keep_font(span.font))
                for index in range(span.len):
                    item = wrapped.items(index)
                    origin = mupdf.fz_transform_point(mupdf.FzPoint(item.x, item.y), mupdf.FzMatrix(ctm))
                    key = (character_identity(chr(item.ucs), (origin.x, origin.y))
                           if 0 <= item.ucs <= 0x10ffff else None)
                    chosen = key in selected
                    if chosen:
                        hits.add(key)
                    transform = mupdf.FzMatrix(span.trm)
                    transform.e, transform.f = item.x, item.y
                    mupdf.fz_show_glyph_aux(groups[int(chosen)], font, transform,
                        item.adv, item.gid, item.ucs, item.cid, span.wmode,
                        span.bidi_level, span.markup_dir, span.language)
                span = span.next
            self.seen.update(hits)
            return groups, hits

        def text_event(self, name, arguments):
            text = arguments[0]
            ctm = arguments[2] if name in {'stroke_text', 'clip_stroke_text'} else arguments[1]
            if self.scopes:
                scope = self.scopes[-1]
                if scope['chosen'] is None:
                    # This is the explicit marker inserted before the original
                    # CharProc, not the following extraction event. Its full
                    # entry matrix must match one original font/glyph instance.
                    span = text.head
                    if name != 'ignore_text' or not span or span.next or span.len != 1:
                        raise ValueError('Missing Type3 entry marker')
                    item = mupdf.FzTextSpan(span).items(0)
                    if item.ucs != ord('X'):
                        raise ValueError('Invalid Type3 entry marker')
                    trm = mupdf.FzMatrix(span.trm)
                    trm.e, trm.f = item.x, item.y
                    keys = scope['bindings'].get(matrix_key(mupdf.fz_concat(trm, mupdf.FzMatrix(ctm))), set())
                    choices = {key in selected for key in keys}
                    if len(choices) != 1:
                        raise ValueError('Ambiguous Type3 source matrix')
                    # Multiple Unicode mappings or overprints that are all
                    # retained stay a retained paint subtree. Only a selection
                    # that would divide the same program instance is ambiguous.
                    scope['chosen'] = choices.pop()
                    if scope['chosen'] and (self.mask_depth or len(self.scopes) > 1):
                        self.failed = True
                    return  # The synthetic invisible marker is never output.
                if name in {'clip_text', 'clip_stroke_text'} or self.mask_depth:
                    if scope['chosen'] and name in {'clip_text', 'clip_stroke_text'}:
                        self.failed = True
                    return self.forward(name, arguments)
                return self.forward(name, arguments, self.scope_layers())
            groups, hits = self.split(text, ctm)
            if name in {'clip_text', 'clip_stroke_text'} or self.mask_depth:
                # Removing text that defines a clip/mask changes other paint.
                # Unrelated clips and mask-building content are forwarded whole.
                if hits:
                    self.failed = True
                return self.forward(name, arguments)
            self.forward(name, arguments, [0])
            if name == 'ignore_text':
                return  # Visible direct Type3 paint was handled in its scope.
            kept = groups[0].m_internal if hits else text
            self.forward(name, (kept, *arguments[1:]), [1, 3])
            if hits:
                self.forward(name, (groups[1].m_internal, *arguments[1:]), [2])

        def scope_layers(self):
            if any(scope['chosen'] is None for scope in self.scopes):
                raise ValueError('Paint before a bound Type3 marker')
            return [0, 2] if any(scope['chosen'] for scope in self.scopes) else [0, 1, 3]

    def callback(name):
        def invoke(self, context, *arguments):
            try:
                if name == 'begin_metatext':
                    binding = type3_scopes.get(arguments[1])
                    self.metatext.append(binding is not None)
                    if binding is not None:
                        self.scopes.append({'bindings': binding, 'chosen': None})
                        return
                elif name == 'end_metatext' and self.metatext.pop():
                    if self.scopes.pop()['chosen'] is None:
                        self.failed = True
                    return
                if name in {'fill_text', 'stroke_text', 'ignore_text', 'clip_text', 'clip_stroke_text'}:
                    return self.text_event(name, arguments)
                layers = ((self.scope_layers() if self.scopes else [0, 1])
                          if name in paint_operations and not self.mask_depth else range(4))
                result = self.forward(name, arguments, layers)
                if name == 'begin_mask':
                    self.mask_depth += 1
                elif name == 'end_mask':
                    self.mask_depth -= 1
                return result
            except Exception:
                # A Python exception must not escape a SWIG director callback.
                self.failed = True
                return 0 if name == 'begin_tile' else None
        return invoke

    callbacks = [name.removeprefix('use_virtual_') for name in dir(mupdf.FzDevice2)
                 if name.startswith('use_virtual_') and name != 'use_virtual_drop_device']
    for name in callbacks:
        setattr(SourcePaint, name, callback(name))
    device = SourcePaint()
    fake_pixels = None
    try:
        mupdf.fz_run_display_list(display.this, device, mupdf.FzMatrix(),
            mupdf.FzRect(mupdf.FzRect.Fixed_INFINITE), mupdf.FzCookie())
        if device.failed or device.scopes or device.metatext or device.seen != set(selected):
            raise NeedsReview('PDF目标绘制无法按原字符和原点完整回读，待检查', retryable=False)
        if added_display is not None:
            mupdf.fz_run_display_list(added_display.this, draws[1], mupdf.FzMatrix(),
                mupdf.FzRect(mupdf.FzRect.Fixed_INFINITE), mupdf.FzCookie())
            fake_pixels = added_display.get_pixmap(matrix=engine.Matrix(1.5, 1.5), alpha=True)
    finally:
        try:
            mupdf.fz_close_device(device)
        finally:
            if type3_document is not None:
                type3_document.close()
    if device.failed:
        raise NeedsReview('PDF原件绘制状态无法完整回读，待检查', retryable=False)
    original = page.get_pixmap(matrix=engine.Matrix(1.5, 1.5), alpha=False)
    if (pixels[0].irect != original.irect or pixels[0].samples != original.samples):
        raise NeedsReview('PDF原件独立绘制与原页面不一致，待检查', retryable=False)

    def ink(pixel):
        image = Image.frombytes('RGBA', (pixel.width, pixel.height), pixel.samples)
        return image.getchannel('A').point(lambda value: 255 if value else 0)

    retained_ink = ink(pixels[3])
    if ImageChops.multiply(ink(pixels[2]), retained_ink).getbbox():
        raise NeedsReview('PDF目标实际绘制与保留文字相交，待检查', retryable=False)
    if fake_pixels is not None and ImageChops.multiply(ink(fake_pixels), retained_ink).getbbox():
        raise NeedsReview('PDF模拟文字实际绘制与保留文字相交，待检查', retryable=False)
    return Image.frombytes('RGB', (pixels[1].width, pixels[1].height), pixels[1].samples)


class PDFSource:
    format = 'pdf'

    def __init__(self, path, name=None, source_sha=None):
        try:
            import pymupdf
        except ImportError as error:
            raise NeedsReview('当前应用缺少原格式PDF处理支持', retryable=False,
                              user='应用里缺少处理 PDF 的组件。请联系维护人员。') from error
        self.engine = pymupdf
        self.path, self.name = Path(path), name or Path(path).name
        self.sha256 = source_sha or hashlib.sha256(self.path.read_bytes()).hexdigest()
        self.document = pymupdf.open(path)
        if self.document.is_encrypted or len(self.document) > 16 or not len(self.document):
            self.document.close()
            raise NeedsReview('PDF加密或超过单份16页的范围，待检查', retryable=False,
                              user='这份 PDF 加了密，或超过 16 页。请去掉密码，或拆成每份不超过 16 页后重新放入。')
        if self.document.get_xml_metadata() or self.document.embfile_count() or self.document.get_ocgs():
            self.document.close()
            raise NeedsReview('PDF含独立元数据、附件或可选图层，待检查', retryable=False,
                              user='这份 PDF 带有附件、图层或附加信息，程序处理不了。请手工处理。')
        self.protected = []
        self.part_ids = [str(index + 1) for index in range(len(self.document))]
        self.pages, self.images, self.characters = [], [], {}
        self.identities, self.glyphs = {}, {}
        for index, page in enumerate(self.document):
            if page.rotation != 0:
                self.document.close()
                raise NeedsReview('PDF页面含旋转变换，待检查', retryable=False,
                                  user='这份 PDF 有旋转过的页面，程序处理不了。请手工处理。')
            width, height = page.rect.width, page.rect.height
            pix = page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5), alpha=False)
            self.images.append(AIImageMaterial(self.name, self.sha256, 'image/png', pix.tobytes('png'), page_number=index + 1))
            characters = read_characters(page)
            key = str(index + 1)
            self.characters[key] = [(char['c'], tuple(char['bbox'])) for char in characters]
            self.identities[key] = [character_identity(char['c'], char['origin']) for char in characters]
            self.glyphs[key] = glyph_bounds(pymupdf, page, characters)
            self.pages.append({'page': str(index + 1), 'width': width, 'height': height,
                'words': [{'text': word[4], 'rect': [word[0]/width, word[1]/height, word[2]/width, word[3]/height]}
                          for word in page.get_text('words')]})

    def close(self):
        self.document.close()

    def inventory(self):
        return {'format': self.format, 'parts': self.part_ids, 'pages': self.pages,
                'metadata_readonly': self.document.metadata}

    def protection(self, declarations):
        protected = []
        for region in declarations:
            if type(region) is not dict or region.get('page') not in self.part_ids:
                raise NeedsReview('PDF产品明细页码不明确，待检查')
            protected.append((region['page'], rectangle(region.get('rect'), 'PDF第' + region['page'] + '页的产品明细')))
        self.protected = protected
        return protected

    def location(self, target):
        return 'PDF第' + str(target.get('page', '?')) + '页区域' + str(target.get('rect', []))

    def place(self, target):
        rect = target.get('rect')
        middle = (rect[1] + rect[3]) / 2 if type(rect) is list and len(rect) == 4 else None
        return f"第 {target.get('page', '?')} 页" + ('' if middle is None else
                                                  '上部' if middle < 1 / 3 else '中部' if middle < 2 / 3 else '下部')

    def visible_references(self, identifiers):
        return []  # Static pages have no kept formulas.

    def formula_target(self, target):
        return False  # Static pages have no spreadsheet / Word formula structure.

    def _box(self, page, rect):
        return self.engine.Rect(rect[0] * page.rect.width, rect[1] * page.rect.height,
                                rect[2] * page.rect.width, rect[3] * page.rect.height)

    def _normalized(self, page, box):
        return [max(0, box.x0/page.rect.width), max(0, box.y0/page.rect.height),
                min(1, box.x1/page.rect.width), min(1, box.y1/page.rect.height)]

    def _other_character_intersects(self, key, boxes, selected):
        for index, (char, bounds) in enumerate(self.characters[key]):
            if index in selected or char.isspace():
                continue
            # Unknown geometry is not silently declared safe. Unrelated complex
            # characters away from an actual target do not reject the document.
            other = self.engine.Rect(self.glyphs[key][index] or bounds)
            if any((box & other).get_area() > 0 for box in boxes):
                return True
        return False

    def _bind(self, target, *, image=False):
        if target.get('page') not in self.part_ids:
            raise NeedsReview('PDF修改页码无法定位，待检查')
        rect = rectangle(target.get('rect'), 'PDF第' + target['page'] + '页')
        page = self.document[int(target['page']) - 1]
        declared = self._box(page, rect)
        if image:
            uncertain_text = (target.get('field') == 'uncertain'
                              and target.get('role') in (FIELDS | PRICE_FIELDS) - {'logo', 'stamp'})
            selected, glyphs = [], []
            for index, (char, bounds) in enumerate(self.characters[target['page']]):
                if char.isspace():
                    continue
                box = self.engine.Rect(self.glyphs[target['page']][index] or bounds)
                if not declared.intersects(box):
                    continue
                if uncertain_text:
                    if (declared & box).get_area() < box.get_area() / 2:
                        continue
                    glyphs.append(box)
                elif not declared.contains(box):
                    raise NeedsReview('PDF图像目标边界切到相邻文字：' + self.location(target))
                selected.append(index)
            target['rect'] = list(rect)
            target['_boxes'] = [list(rect)]
            if uncertain_text:
                # 行框可能略小于本行字形，也可能擦到邻行。保留原框供复核定位。
                region = self.engine.Rect(declared)
                for box in glyphs:
                    region |= box
                indices = set(selected)
                if self._other_character_intersects(target['page'], [region], indices):
                    if not glyphs or self._other_character_intersects(target['page'], glyphs, indices):
                        raise NeedsReview('PDF目标字形与保留文字无法分离：' + self.location(target))
                    target['_boxes'] = [self._normalized(page, box) for box in glyphs]
                elif glyphs:
                    target['_boxes'] = [self._normalized(page, region)]
            target['_selected_chars'] = selected
            target['_raster'] = True
            return
        before = target.get('before')
        if type(before) is not str or not before.strip():
            raise NeedsReview('PDF目标缺少原文依据：' + self.location(target))
        characters = self.characters[target['page']]
        indexed = [(index, char) for index, (char, _) in enumerate(characters) if not char.isspace()]
        text = ''.join(char for _, char in indexed)
        needle = ''.join(before.split())
        matches, offset = [], 0
        while (start := text.find(needle, offset)) >= 0:
            end = start + len(needle)
            indices = [index for index, _ in indexed[start:end]]
            boxes = [self.engine.Rect(characters[index][1]) for index in indices]
            area = sum(box.get_area() for box in boxes)
            inside = sum((box & declared).get_area() for box in boxes)
            if area and inside / area >= 0.5:
                matches.append((indices, boxes))
            offset = start + 1
        if len(matches) > 1:
            raise NeedsReview('PDF原文在指定区域存在多个位置：' + self.location(target))
        if matches:
            indices, _ = matches[0]
            selected = set(indices)
            glyphs = [self.glyphs[target['page']][index] for index in indices]
            if any(bounds is None or self.engine.Rect(bounds).is_empty for bounds in glyphs):
                raise NeedsReview('PDF目标缺少可绑定的实际字形范围：' + self.location(target))
            boxes = [self.engine.Rect(bounds) for bounds in glyphs]
            if self._other_character_intersects(target['page'], boxes, selected):
                raise NeedsReview('PDF目标字形与保留文字无法分离：' + self.location(target))
            bound = self.engine.Rect(boxes[0])
            for box in boxes[1:]:
                bound |= box
            target['rect'] = self._normalized(page, bound)
            target['_boxes'] = [self._normalized(page, box) for box in boxes]
            target['_selected_chars'] = indices
        else:
            if any(declared.intersects(self.engine.Rect(bounds)) and char.strip() for char, bounds in characters):
                raise NeedsReview('PDF目标原文无法在指定区域回读：' + self.location(target))
            target['rect'], target['_boxes'] = list(rect), [list(rect)]
        target['_raster'] = any(self._box(page, box).intersects(self.engine.Rect(info['bbox']))
                                for box in target['_boxes'] for info in page.get_image_info())
        if target['_raster'] and matches:
            # An OCR glyph does not describe the scanned pixels underneath it.
            # Use only the model's original, source-bound image region, never an
            # enlarged white rectangle inferred from a font's metrics.
            if (any(not declared.contains(box) for box in boxes)
                    or self._other_character_intersects(target['page'], [declared], selected)):
                raise NeedsReview('PDF扫描目标与邻接内容无法在原引用区域分离：' + self.location(target))
            target['rect'], target['_boxes'] = list(rect), [list(rect)]
        if not matches and not target['_raster']:
            raise NeedsReview('PDF区域缺少可回读文字或扫描图：' + self.location(target))

    def validate_reference(self, reference):
        self._bind(reference)
        return reference

    def references_overlap(self, left, right):
        return left.get('page') == right.get('page') and any(
            overlaps(a, b) for a in left.get('_boxes', [left['rect']])
            for b in right.get('_boxes', [right['rect']]))

    def validate_target(self, target, protected, occupied):
        self._bind(target, image=target['field'] in {'logo', 'stamp'})
        boxes = target['_boxes']
        if target['field'] not in PRICE_FIELDS and any(
                part == target['page'] and overlaps(box, protected_box)
                for part, protected_box in protected for box in boxes):
            raise NeedsReview('PDF修改区域与产品明细重叠，待检查')
        if any(part == target['page'] and overlaps(box, previous)
               for part, previous in occupied for box in boxes):
            raise NeedsReview('PDF修改区域重复，待检查')
        occupied.update((target['page'], tuple(box)) for box in boxes)

    def assign_repeated_quotes(self, targets):
        pass  # Page regions already tell equal quotes apart.

    def in_details(self, reference, protected):
        return bool(reference.get('rect')) and any(
            part == reference.get('page') and overlaps(rectangle(reference['rect']), region) for part, region in protected)

    def only_kept_text(self, reference, keep):
        return any(reference['before'] in item['before'] for item in keep)

    def uncertain_targets(self, reference, keep=(), exact=False):
        """Clear the whole located region; without a usable region the file stays pending."""
        try:
            target = {'page': reference.get('page'), 'rect': reference.get('rect'), 'field': 'uncertain',
                      'role': reference.get('field'), 'before': ''}
            self._bind(target, image=True)
        except NeedsReview as error:
            raise NeedsReview(str(error), retryable=False, user=error.user) from error
        self._check_uncertain_keep(target, keep)
        return [target]

    def _check_uncertain_keep(self, target, keep):
        selected = set(target['_selected_chars'])
        for item in keep:
            if item.get('page') != target['page']:
                continue
            if item.get('_raster'):
                conflict = self.references_overlap(target, item)
            else:
                conflict = not selected.isdisjoint(item['_selected_chars'])
            if conflict:
                raise NeedsReview('有一处拿不准，但和要保留的内容分不开：' + self.location(target), retryable=False,
                                  user=places(self, [target]) + '有内容拿不准要不要清掉，但和要保留的内容分不开。请手工处理。')

    def uncertain_covers(self, target, reference):
        # 复核报漏的位置尚未绑定，不能仅凭两框相交就当作已清。
        if target['page'] != reference.get('page'):
            return False
        item = {key: value for key, value in reference.items() if not key.startswith('_')}
        try:
            self._bind(item, image=item.get('field') in {'logo', 'stamp'})
        except NeedsReview:
            return False
        return self._covers_bound(target, item)

    def _covers_bound(self, target, item):
        if not set(item.get('_selected_chars', ())).issubset(target['_selected_chars']):
            return False
        return not item['_raster'] or all(
            any(self.engine.Rect(box).contains(self.engine.Rect(part)) for box in target['_boxes'])
            for part in item['_boxes'])

    def merge_uncertain(self, target, others, keep):
        # 只合并实际清除范围，不把两个位置间的空隙也授权给删除批注。
        for item in others:
            if self._covers_bound(target, item):
                continue
            target['_selected_chars'] = sorted(set(target['_selected_chars']).union(item.get('_selected_chars', ())))
            target['_boxes'].extend(item['_boxes'])
            a, b = target['rect'], item['rect']
            target['rect'] = [min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3])]
        self._check_uncertain_keep(target, keep)

    def _check_image_pixels(self, original, output, items):
        """Prove scan pixels outside source-bound integer pixel cells unchanged.

        Raster redaction quantizes on the embedded image grid; page rendering
        then interpolates those cells. Check the image itself before retaining
        the existing scan-only rendering edge allowance.
        """
        regions = [self._box(original, rect) for item in items if item['_raster']
                   for rect in item['_boxes']]
        if not regions:
            return
        remaining = list(output.get_image_info(xrefs=True))

        def pixels(page, info):
            if not info['xref']:
                raise NeedsReview('PDF扫描图像缺少可回读的原始像素，待检查', retryable=False)
            data = page.parent.extract_image(info['xref'])
            with Image.open(io.BytesIO(data['image'])) as image:
                result = image.convert('RGBA')
            if data.get('smask'):
                alpha = page.parent.extract_image(data['smask'])
                with Image.open(io.BytesIO(alpha['image'])) as image:
                    result.putalpha(image.convert('L'))
            return result

        def placement(info):
            return info['width'], info['height'], tuple(info['transform'])

        checked_images = 0
        for info in original.get_image_info(xrefs=True):
            if not any(region.intersects(self.engine.Rect(info['bbox'])) for region in regions):
                continue
            checked_images += 1
            candidates = [other for other in remaining if placement(other) == placement(info)]
            if not candidates and any(region.contains(self.engine.Rect(info['bbox'])) for region in regions):
                continue  # A wholly authorized image can be physically removed.
            if len(candidates) != 1:
                raise NeedsReview('PDF扫描图像保存后位置或像素来源无法对应，待检查', retryable=False)
            other = candidates[0]
            remaining.remove(other)
            before, after = pixels(original, info), pixels(output, other)
            if before.size != after.size:
                raise NeedsReview('PDF扫描图像保存后尺寸改变，待检查', retryable=False)
            difference = ImageChops.difference(before, after)
            mask = ImageDraw.Draw(difference)
            transform = self.engine.Matrix(info['transform'])
            for region in regions:
                if not region.intersects(self.engine.Rect(info['bbox'])):
                    continue
                if not transform.is_rectilinear or transform.a * transform.d == transform.b * transform.c:
                    raise NeedsReview('PDF扫描目标的图像变换无法可靠回读，待检查', retryable=False)
                local = region * ~transform
                mask.rectangle((math.floor(local.x0 * before.width), math.floor(local.y0 * before.height),
                                math.ceil(local.x1 * before.width) - 1, math.ceil(local.y1 * before.height) - 1),
                               fill=(0, 0, 0, 0))
            if any(channel.getbbox() for channel in difference.split()):
                raise NeedsReview('PDF扫描目标区域以外的原图像素改变，待检查', retryable=False)
        if not checked_images:
            raise NeedsReview('PDF目标外变化没有可核对的扫描图像来源，待检查', retryable=False)

    def apply(self, targets, destination, replacement):
        engine = self.engine
        document = engine.open(self.path)
        by_page = {}
        for target in targets:
            by_page.setdefault(int(target['page']) - 1, []).append(target)
        expected_characters, insertions, added_displays = {}, {}, {}
        try:
            for number, items in by_page.items():
                page = document[number]
                if any(annotation.type[0] == engine.PDF_ANNOT_REDACT for annotation in (page.annots() or ())):
                    raise NeedsReview('PDF原页已有待应用的删除批注，待检查', retryable=False,
                                  user='这份 PDF 里有还没完成的删除标记。请先在 PDF 软件里完成或去掉，再重新放入。')
                for target in items:
                    boxes = [self._box(page, rect) for rect in target['_boxes']]
                    text = replacement(target).strip()
                    target['_output_boxes'] = target['_boxes']
                    if text and target['field'] not in {'logo', 'stamp'}:
                        outer = self._box(page, target['rect'])
                        selected = set(target.get('_selected_chars', []))
                        if (self._other_character_intersects(target['page'], [outer], selected)
                                or any(part == target['page'] and overlaps(target['rect'], region)
                                       for part, region in self.protected)
                                or any(other is not target and self.references_overlap(
                                    {'page': target['page'], 'rect': target['rect']}, other) for other in items)):
                            raise NeedsReview('模拟文字插入范围与非目标内容无法分离，待检查')
                        target['_output_boxes'] = [target['rect']]
                    widgets = [widget.rect for widget in (page.widgets() or ())]
                    annotations = [annotation.rect for annotation in (page.annots() or ())]
                    for box in boxes:
                        if any(box.intersects(bounds) for bounds in widgets):
                            raise NeedsReview('PDF目标与未授权表单字段重叠：' + self.location(target), retryable=False,
                                              user=places(self, [target]) + '要处理的内容和表单栏叠在一起，程序分不开。请手工处理。')
                        if any(box.intersects(bounds) for bounds in annotations):
                            raise NeedsReview('PDF目标与未授权批注重叠：' + self.location(target), retryable=False,
                                              user=places(self, [target]) + '要处理的内容和批注叠在一起，程序分不开。请手工处理。')
                        page.add_redact_annot(box, fill=None, cross_out=False)
                    removed = Counter(self.identities[target['page']][index]
                                      for index in target.get('_selected_chars', []))
                    expected = remove_source_characters(engine, page, removed, self.location(target))
                    # Redaction rectangles still handle authorized raster/vector
                    # content and links, but must never select text by font boxes.
                    page.apply_redactions(images=2 if target['_raster'] else 0,
                                          graphics=1 if target['field'] in {'logo', 'stamp', 'uncertain'} else 0, text=1)
                    if not _same_characters(expected, character_counts(page)):
                        raise NeedsReview('PDF实际删除后目标或保留字符位置不一致：' + self.location(target), retryable=False)
                    if text:
                        box = self._box(page, target['rect'])
                        inserted = False
                        for size in (10, 8, 6, 4):
                            shape = page.new_shape()
                            if shape.insert_textbox(box, text, fontsize=size, fontname='helv', color=(0, 0, 0)) >= 0:
                                # Keep the authorized generated operators before
                                # commit/save; do not infer fake paint from output.
                                insertions.setdefault(number, []).append(shape.text_cont)
                                shape.commit()
                                inserted = True
                                break
                        if not inserted:
                            raise NeedsReview('模拟文字无法放入PDF原位置，待检查', retryable=False)
                expected_characters[number] = character_counts(page)
            for number, generated in insertions.items():
                # Reuse the actual font resources/coordinate system selected by
                # insert_textbox. Re-layout with a fresh font alias can differ.
                # This temporary scene contains only the approved new operators.
                with engine.open() as overlay:
                    overlay.insert_pdf(document, from_page=number, to_page=number, links=False, annots=False)
                    stream = overlay.get_new_xref()
                    overlay.update_object(stream, '<<>>')
                    overlay.update_stream(stream, ''.join(generated).encode('utf-8'))
                    overlay[0].set_contents(stream)
                    added_displays[number] = overlay[0].get_displaylist(annots=False)
            # No string-wide substitution in Info/XMP or at identical amounts.
            destination = Path(destination)
            destination.parent.mkdir(parents=True, exist_ok=True)
            document.save(destination, garbage=4, deflate=True, clean=True)
        finally:
            document.close()
        with engine.open(destination) as result:
            if len(result) != len(self.document) or result.metadata != self.document.metadata:
                raise NeedsReview('PDF保存后页数或非目标元数据改变，待检查', retryable=False)
            for number in range(len(result)):
                original, output = self.document[number], result[number]
                if original.rect != output.rect:
                    raise NeedsReview('PDF保存后页面尺寸改变，待检查', retryable=False)
                expected = expected_characters.get(number)
                if expected is None:
                    expected = character_counts(original)
                if not _same_characters(expected, character_counts(output)):
                    raise NeedsReview('PDF保存后目标或保留字符位置改变，待检查', retryable=False)
                page_targets = by_page.get(number, ())
                selected = Counter(self.identities[str(number + 1)][index]
                    for target in page_targets for index in target.get('_selected_chars', []))
                if selected or number in added_displays:
                    try:
                        before = predicted_text_pixels(engine, original, selected, added_displays.get(number))
                    except NeedsReview:
                        raise
                    except Exception as error:
                        raise NeedsReview('PDF来源绑定绘制服务无法可靠执行，待检查', retryable=False) from error
                else:
                    before = Image.open(io.BytesIO(original.get_pixmap(matrix=engine.Matrix(1.5, 1.5), alpha=False).tobytes('png'))).convert('RGB')
                after = Image.open(io.BytesIO(output.get_pixmap(matrix=engine.Matrix(1.5, 1.5), alpha=False).tobytes('png'))).convert('RGB')
                if before.size != after.size:
                    raise NeedsReview('PDF独立绘制与输出栅格尺寸不一致，待检查', retryable=False)
                difference = ImageChops.difference(before, after)
                mask = ImageDraw.Draw(difference)
                # Ordinary text has an exact source-derived expected raster,
                # never an outline/bounds region in which damage is ignored.
                for target in page_targets:
                    if not target['_raster']:
                        continue
                    for x0, y0, x1, y1 in target['_output_boxes']:
                        mask.rectangle((math.floor(x0*before.width), math.floor(y0*before.height),
                                        math.ceil(x1*before.width)-1, math.ceil(y1*before.height)-1), fill=(0, 0, 0))
                if difference.getbbox() is not None:
                    # Image pixel quantization/interpolation may affect the old
                    # scan-only two-pixel fringe. It is allowed only with an
                    # independent source-image pixel proof, never for text.
                    raster = [target for target in by_page.get(number, ()) if target['_raster']]
                    for target in raster:
                        for x0, y0, x1, y1 in target['_output_boxes']:
                            mask.rectangle((math.floor(x0*before.width)-2, math.floor(y0*before.height)-2,
                                            math.ceil(x1*before.width)-1+2, math.ceil(y1*before.height)-1+2),
                                           fill=(0, 0, 0))
                    if difference.getbbox() is not None:
                        raise NeedsReview('PDF目标区域以外的可见内容发生变化，待检查', retryable=False)
                    self._check_image_pixels(original, output, raster)
        return {'changed_objects': len(targets), 'pages': len(self.part_ids),
                'source_character_check': 'PASS', 'outside_target_pixel_check': 'PASS'}

