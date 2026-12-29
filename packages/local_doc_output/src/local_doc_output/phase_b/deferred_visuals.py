"""Snapshot-bound, lazy worksheet visual evidence for opted-in packages."""
from pathlib import Path
import posixpath
from xml.etree import ElementTree
from zipfile import ZipFile
from threading import Lock
import hashlib

from local_doc_output.source_materials import (
    AITextMaterial, AIImageMaterial, workbook_worksheet_names, workbook_cell_facts, validate_ai_images,
    MAX_AI_IMAGE_BYTES,
)
from local_doc_output.workbook_materialization import NonCriticalTemporaryDirectory
from .materials import WorksheetVisual, XLS_MEDIA_TYPE, XLSX_MEDIA_TYPE, detect_material_media_type


def _native_picture_pages(snapshot, material, selected):
    """Keep original pixels for unambiguous single-picture, cell-empty sheets.

    Mixed content, multiple objects, cropping and visual effects require the
    ordinary layout renderer. This path changes no business interpretation.
    """
    if snapshot.media_type != XLSX_MEDIA_TYPE:
        return None
    ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          "p": "http://schemas.openxmlformats.org/package/2006/relationships",
          "x": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
          "a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    try:
        if any(sheet in selected for sheet, cell in workbook_cell_facts(material, allow_empty=True)):
            return None
        with ZipFile(snapshot.snapshot_path) as archive:
            def xml(name):
                if archive.getinfo(name).file_size > 4 * 1024 * 1024:
                    raise ValueError("visual metadata exceeds its bound")
                data = archive.read(name)
                if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
                    raise ValueError("visual metadata declarations are unsupported")
                return ElementTree.fromstring(data)

            def target(part, rid, prefix):
                rels = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
                matches = [r for r in xml(rels) if r.get("Id") == rid]
                if len(matches) != 1 or matches[0].get("TargetMode") == "External":
                    raise ValueError("visual relationship is ambiguous or external")
                raw = matches[0].get("Target", "")
                if not raw or "\\" in raw or ":" in raw:
                    raise ValueError("visual relationship is invalid")
                name = posixpath.normpath(raw.lstrip("/") if raw.startswith("/") else
                                         posixpath.join(posixpath.dirname(part), raw))
                if not name.startswith(prefix):
                    raise ValueError("visual relationship escapes its part family")
                return name

            sheets = {s.get("name"): s for s in xml("xl/workbook.xml").findall("s:sheets/s:sheet", ns)}
            images = []
            for name in selected:
                sheet = target("xl/workbook.xml", sheets[name].get("{" + ns["r"] + "}id"), "xl/worksheets/")
                root = xml(sheet)
                drawings = root.findall("s:drawing", ns)
                if (len(drawings) != 1 or root.find("s:legacyDrawing", ns) is not None
                        or root.find("s:legacyDrawingHF", ns) is not None
                        or any((e.text or "").strip() for e in root.findall("s:headerFooter/*", ns))):
                    return None
                drawing = target(sheet, drawings[0].get("{" + ns["r"] + "}id"), "xl/drawings/")
                anchors = list(xml(drawing))
                if len(anchors) != 1:
                    return None
                anchor = anchors[0]
                allowed = {"from", "to", "pos", "ext", "pic", "clientData"}
                if any(e.tag.rsplit("}", 1)[-1] not in allowed for e in anchor):
                    return None
                pictures = anchor.findall("x:pic", ns)
                if len(pictures) != 1:
                    return None
                pic = pictures[0]
                blip = pic.find("x:blipFill/a:blip", ns)
                crop = pic.find("x:blipFill/a:srcRect", ns)
                transform = pic.find("x:spPr/a:xfrm", ns)
                geometry = pic.find("x:spPr/a:prstGeom", ns)
                fill = pic.find("x:blipFill/a:stretch/a:fillRect", ns)
                props = pic.find("x:nvPicPr/x:cNvPr", ns)
                if (pic.find("x:blipFill/a:tile", ns) is not None
                        or pic.find("x:spPr/a:custGeom", ns) is not None
                        or geometry is not None and geometry.get("prst") != "rect"
                        or fill is not None and any(v not in ("0", "0.0") for v in fill.attrib.values())
                        or props is not None and props.get("hidden") in ("1", "true")):
                    return None
                if (blip is None or list(blip) or blip.get("{" + ns["r"] + "}link")
                        or crop is not None and any(v not in ("0", "0.0") for v in crop.attrib.values())
                        or transform is not None and any(transform.get(k) not in (None, "0", "false") for k in ("rot", "flipH", "flipV"))
                        or pic.find("x:spPr/a:effectLst", ns) is not None
                        or pic.find("x:spPr/a:effectDag", ns) is not None):
                    return None
                member = target(drawing, blip.get("{" + ns["r"] + "}embed"), "xl/media/")
                if archive.getinfo(member).file_size > MAX_AI_IMAGE_BYTES:
                    return None
                data = archive.read(member)
                media = detect_material_media_type(data)
                images.append(AIImageMaterial(snapshot.source_name, snapshot.sha256, media, data, name, 1))
            result = tuple(images)
            validate_ai_images(result)
            return result
    except (KeyError, ValueError, OSError, ElementTree.ParseError):
        return None


class DeferredWorkbookVisuals:
    def __init__(self, snapshots, options_factory):
        self._snapshots = {item.source_name:item for item in snapshots}
        self._options_factory = options_factory
        self._cache = {}
        self._lock = Lock()

    def __call__(self, source_name, worksheet_names=None):
        with self._lock:
            snapshot = self._snapshots.get(source_name)
            if snapshot is None:
                raise ValueError("visual source is not bound to this run")
            path=snapshot.snapshot_path
            if path.is_symlink() or hashlib.sha256(path.read_bytes()).hexdigest()!=snapshot.sha256:
                raise ValueError("visual source snapshot identity changed")
            material=AITextMaterial(source_name,"\n\n".join(p.text for p in snapshot.content_view.parts if p.text is not None))
            all_names=workbook_worksheet_names(material)
            selected=all_names if worksheet_names is None else tuple(worksheet_names)
            if not selected or len(set(selected))!=len(selected) or any(n not in all_names for n in selected):
                raise ValueError("visual worksheet is outside the bound source")
            selected=tuple(n for n in all_names if n in selected)
            key=(source_name,snapshot.sha256,selected)
            if key in self._cache:
                return self._cache[key]
            native = _native_picture_pages(snapshot, material, selected)
            if native is not None:
                if path.is_symlink() or hashlib.sha256(path.read_bytes()).hexdigest() != snapshot.sha256:
                    raise ValueError("source changed during native visual reading")
                self._cache[key] = native
                return native
            options=self._options_factory()
            renderer=options.get("workbook_page_renderer")
            if renderer is None:
                raise ValueError("worksheet visual renderer is unavailable")
            select=getattr(renderer,"render_evidence_workbook",None) or getattr(renderer,"render_selected_workbook",None)
            with NonCriticalTemporaryDirectory(prefix="ldos-demand-visual-") as directory:
                derived=None
                if snapshot.media_type==XLS_MEDIA_TYPE and snapshot.content_view.editable_workbook is not None:
                    derived=Path(directory)/"retained.xlsx"
                    derived.write_bytes(snapshot.content_view.editable_workbook)
                converter=options.get("legacy_workbook_converter")
                if callable(select):
                    visuals=select(path,all_names,selected,derived=derived,
                                   conversion_executable=getattr(converter,"executable",None))
                else:
                    # Compatibility adapters can render the complete source;
                    # only the requested source-bound images enter the request.
                    visuals=renderer.render_workbook(path,all_names)
                images=[]
                coverage={name:[] for name in selected}
                for visual in visuals:
                    if not isinstance(visual,WorksheetVisual) or visual.worksheet_name not in all_names:
                        raise ValueError("unbound visual")
                    if visual.worksheet_name not in coverage:
                        continue
                    if detect_material_media_type(visual.data)!=visual.media_type:
                        raise ValueError("visual media mismatch")
                    coverage[visual.worksheet_name].append(visual.page_number)
                    images.append(AIImageMaterial(source_name,snapshot.sha256,visual.media_type,visual.data,
                                                  visual.worksheet_name,visual.page_number))
                validate_ai_images(tuple(images))
                if any(not pages or pages!=list(range(1,len(pages)+1)) for pages in coverage.values()):
                    raise ValueError("requested worksheet visual coverage is incomplete")
                if path.is_symlink() or hashlib.sha256(path.read_bytes()).hexdigest()!=snapshot.sha256:
                    raise ValueError("source changed during visual rendering")
                self._cache[key]=tuple(images)
                return self._cache[key]

