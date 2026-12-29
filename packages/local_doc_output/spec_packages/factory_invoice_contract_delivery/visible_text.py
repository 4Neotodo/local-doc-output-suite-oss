"""从 PDF 报关单中仅提取落在有效裁剪框内的可见文字（零模型调用）。

逐页先复用共用层 ``_prepare_pdf_text_resources`` 修正字体解码，再逐条解析
页面及子表单（Form XObject）绘制指令，按首个字符大致中心 ``(0.3 * font_size,
0.3 * font_size)`` 判断是否落在当前裁剪框外；仅在确实去掉了不可见文字指令时
才以普通 ``DecodedStreamObject`` 写回内容流，其余页面保持原样以确保与共用
文字层逐字一致。
"""
from __future__ import annotations

import math
from pathlib import Path
from typing import Any, Sequence

from pypdf import PdfReader
from pypdf.errors import PdfReadError
from pypdf.generic import (
    ContentStream,
    DecodedStreamObject,
    DictionaryObject,
    NameObject,
    StreamObject,
)

from local_doc_output.phase_b.materials import _prepare_pdf_text_resources

_IDENT: tuple[float, float, float, float, float, float] = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
_PATH_OPS = frozenset({b"re", b"m", b"l", b"c", b"v", b"y", b"h"})
_PAINT_OPS = frozenset({b"n", b"f", b"F", b"f*", b"S", b"s", b"B", b"B*", b"b", b"b*"})
_SHOW_OPS = frozenset({b"Tj", b"TJ", b"'", b'"'})
_SKIP_FORM_KEYS = frozenset({"/Filter", "/DecodeParms", "/Length"})


def _mul(m: Sequence[float], n: Sequence[float]) -> list[float]:
    return [
        m[0] * n[0] + m[1] * n[2],
        m[0] * n[1] + m[1] * n[3],
        m[2] * n[0] + m[3] * n[2],
        m[2] * n[1] + m[3] * n[3],
        m[4] * n[0] + m[5] * n[2] + n[4],
        m[4] * n[1] + m[5] * n[3] + n[5],
    ]


def _pt(x: float, y: float, m: Sequence[float]) -> tuple[float, float]:
    return (x * m[0] + y * m[2] + m[4], x * m[1] + y * m[3] + m[5])


def _intersect(a: list[float] | None, b: Sequence[float]) -> list[float]:
    if a is None:
        return [b[0], b[1], b[2], b[3]]
    return [max(a[0], b[0]), max(a[1], b[1]), min(a[2], b[2]), min(a[3], b[3])]


def _bbox(rect: Sequence[float], m: Sequence[float]) -> list[float]:
    xs: list[float] = []
    ys: list[float] = []
    for x, y in (
        (rect[0], rect[1]),
        (rect[2], rect[3]),
        (rect[0], rect[3]),
        (rect[2], rect[1]),
    ):
        px, py = _pt(x, y, m)
        xs.append(px)
        ys.append(py)
    return [min(xs), min(ys), max(xs), max(ys)]


def _as_float(value: Any) -> float | None:
    if hasattr(value, "get_object"):
        value = value.get_object()
    if isinstance(value, bool):
        return None
    try:
        num = float(value)
    except (TypeError, ValueError):
        return None
    return num if math.isfinite(num) else None


def _as_floats(values: Any, expected_len: int | None = None) -> list[float] | None:
    if hasattr(values, "get_object"):
        values = values.get_object()
    if values is None or isinstance(values, (str, bytes, dict)):
        return None
    try:
        items = list(values)
    except TypeError:
        return None
    if expected_len is not None and len(items) != expected_len:
        return None
    parsed: list[float] = []
    for item in items:
        num = _as_float(item)
        if num is None:
            return None
        parsed.append(num)
    return parsed


def _write_back_form_stream(
    xobjs: DictionaryObject,
    xobj_name: Any,
    form: StreamObject,
    data: bytes,
) -> None:
    """将修改后的子表单内容写回内存对象，优先原地写回并兼容非 Flate 过滤器。"""
    try:
        form.set_data(data)
        return
    except PdfReadError:
        pass
    replacement = DecodedStreamObject()
    for key, val in form.items():
        if str(key) in _SKIP_FORM_KEYS:
            continue
        replacement[NameObject(str(key))] = val
    replacement.set_data(data)
    xobjs[NameObject(str(xobj_name))] = replacement


def _filter_operations(
    operations: Sequence[tuple[list[Any], bytes]],
    *,
    ctm0: Sequence[float] | None = None,
    clip0: list[float] | None = None,
    resources: DictionaryObject | None = None,
    reader: PdfReader | None = None,
    seen_forms: set[int] | None = None,
) -> tuple[list[tuple[list[Any], bytes]], int]:
    ctm = list(ctm0) if ctm0 is not None else list(_IDENT)
    clip = list(clip0) if clip0 is not None else None
    stack: list[tuple[list[float], list[float] | None, float, float]] = []
    seen = seen_forms if seen_forms is not None else set()

    path: list[float] | None = None
    pending_clip = False
    tm = list(_IDENT)
    tlm = list(_IDENT)
    leading = 0.0
    font_size = 10.0

    kept: list[tuple[list[Any], bytes]] = []
    local_dropped = 0

    for operands, op in operations:
        if op == b"Do" and resources is not None and operands:
            xobjs_raw = resources.get("/XObject")
            xobjs = xobjs_raw.get_object() if xobjs_raw is not None else None
            if isinstance(xobjs, DictionaryObject):
                xobj_name = operands[0]
                ref = xobjs.get(xobj_name)
                form = ref.get_object() if ref is not None else None
                if isinstance(form, StreamObject) and form.get("/Subtype") == "/Form":
                    fm = _as_floats(form.get("/Matrix"), 6) or list(_IDENT)
                    fctm = _mul(fm, ctm)
                    bbox_nums = _as_floats(form.get("/BBox"), 4)
                    if bbox_nums is not None:
                        fclip = _intersect(clip, _bbox(bbox_nums, fctm))
                    else:
                        fclip = list(clip) if clip is not None else None
                    key = id(form)
                    if key not in seen:
                        seen.add(key)
                        sub_stream = ContentStream(form, reader, "bytes")
                        sub_res_raw = form.get("/Resources")
                        sub_res = sub_res_raw.get_object() if sub_res_raw is not None else resources
                        if not isinstance(sub_res, DictionaryObject):
                            sub_res = resources
                        sub_kept, sub_dropped = _filter_operations(
                            sub_stream.operations,
                            ctm0=fctm,
                            clip0=fclip,
                            resources=sub_res,
                            reader=reader,
                            seen_forms=seen,
                        )
                        if sub_dropped > 0:
                            sub_stream.operations = sub_kept
                            _write_back_form_stream(xobjs, xobj_name, form, sub_stream.get_data())

        if op == b"q":
            stack.append((list(ctm), list(clip) if clip is not None else None, leading, font_size))
        elif op == b"Q":
            if stack:
                ctm, clip, leading, font_size = stack.pop()
        elif op == b"cm":
            nums = _as_floats(operands, 6)
            if nums is not None:
                ctm = _mul(nums, ctm)
        elif op in _PATH_OPS:
            if op == b"re":
                nums = _as_floats(operands, 4)
                if nums is not None:
                    rx, ry, rw, rh = nums
                    pts = (
                        (rx, ry),
                        (rx + rw, ry),
                        (rx + rw, ry + rh),
                        (rx, ry + rh),
                    )
                    for px0, py0 in pts:
                        px, py = _pt(px0, py0, ctm)
                        path = (
                            [px, py, px, py]
                            if path is None
                            else [min(path[0], px), min(path[1], py), max(path[2], px), max(path[3], py)]
                        )
            elif op != b"h":
                expected = 2 if op in (b"m", b"l") else (4 if op in (b"v", b"y") else 6)
                nums = _as_floats(operands, expected)
                if nums is not None:
                    for idx in range(0, len(nums), 2):
                        px, py = _pt(nums[idx], nums[idx + 1], ctm)
                        path = (
                            [px, py, px, py]
                            if path is None
                            else [min(path[0], px), min(path[1], py), max(path[2], px), max(path[3], py)]
                        )
        elif op in (b"W", b"W*"):
            pending_clip = True
        elif op in _PAINT_OPS:
            if pending_clip and path is not None:
                clip = _intersect(clip, path)
            pending_clip = False
            path = None
        elif op == b"BT":
            tm = list(_IDENT)
            tlm = list(_IDENT)
        elif op == b"Tm":
            nums = _as_floats(operands, 6)
            if nums is not None:
                tm = nums
                tlm = list(tm)
        elif op in (b"Td", b"TD"):
            nums = _as_floats(operands, 2)
            if nums is not None:
                tx, ty = nums
                if op == b"TD":
                    leading = -ty
                tlm = _mul((1.0, 0.0, 0.0, 1.0, tx, ty), tlm)
                tm = list(tlm)
        elif op == b"Tf":
            if len(operands) >= 2:
                sz = _as_float(operands[1])
                if sz is not None and abs(sz) > 0:
                    font_size = abs(sz)
        elif op == b"TL":
            if len(operands) >= 1:
                ld = _as_float(operands[0])
                if ld is not None:
                    leading = ld
        elif op == b"T*":
            tlm = _mul((1.0, 0.0, 0.0, 1.0, 0.0, -leading), tlm)
            tm = list(tlm)

        if op in (b"'", b'"'):
            tlm = _mul((1.0, 0.0, 0.0, 1.0, 0.0, -leading), tlm)
            tm = list(tlm)

        if op in _SHOW_OPS and clip is not None:
            cx, cy = _pt(0.3 * font_size, 0.3 * font_size, _mul(tm, ctm))
            if not (clip[0] <= cx <= clip[2] and clip[1] <= cy <= clip[3]):
                local_dropped += 1
                if op in (b"'", b'"'):
                    kept.append(([], b"T*"))
                continue

        kept.append((operands, op))

    return kept, local_dropped


def extract_visible_pdf_texts(pdf_path: Path | str) -> dict[int, str]:
    """按 1-based 页码返回 PDF 每页落在当前裁剪框内的可见文字（strip 后文本）。"""
    path = Path(pdf_path)
    reader = PdfReader(path, strict=True)
    if reader.is_encrypted and not reader.decrypt(""):
        return {}

    texts: dict[int, str] = {}
    text_resources_seen: set[int] = set()

    for page_index, page in enumerate(reader.pages):
        _prepare_pdf_text_resources(page.get("/Resources"), text_resources_seen)
        contents = page.get_contents()
        if contents is not None:
            raw_res = page.get("/Resources")
            page_res = raw_res.get_object() if raw_res is not None else None
            if not isinstance(page_res, DictionaryObject):
                page_res = None
            content_stream = ContentStream(contents, reader, "bytes")
            kept, dropped = _filter_operations(
                content_stream.operations,
                resources=page_res,
                reader=reader,
                seen_forms=set(),
            )
            if dropped > 0:
                stream = DecodedStreamObject()
                content_stream.operations = kept
                stream.set_data(content_stream.get_data())
                page[NameObject("/Contents")] = stream
        texts[page_index + 1] = (page.extract_text() or "").strip()

    return texts


__all__ = ["extract_visible_pdf_texts"]
