"""RFC 5322 snapshot identity and inert MIME content; never execute mail content."""
from __future__ import annotations
import hashlib
import io
import json
import re
from collections import OrderedDict
from threading import Lock
from email import policy
from email.parser import BytesParser, BytesHeaderParser
from html.parser import HTMLParser
from pathlib import Path
from tempfile import TemporaryDirectory

EMAIL_MEDIA_TYPE = "message/rfc822"
# Retain small identities, never mail bodies/attachments, within this process only.
_IDENTITY_CACHE = OrderedDict()
_IDENTITY_LOCK = Lock()
_IDENTITY_CACHE_LIMIT = 256

class _Text(HTMLParser):
    def __init__(self):
        super().__init__(); self.parts=[]; self.hidden=0
    def handle_starttag(self, tag, attrs):
        if tag in {"script", "style"}: self.hidden += 1
        if tag in {"p", "div", "br", "tr", "table", "blockquote", "hr"}: self.parts.append("\n")
        if tag == "td": self.parts.append("\t")
        if tag == "img":
            values=dict(attrs)
            self.parts.append(" [图片 " + values.get("src", "") + "] ")
    def handle_endtag(self, tag):
        if tag in {"script", "style"}: self.hidden=max(0,self.hidden-1)
        if tag in {"p", "div", "tr", "blockquote"}: self.parts.append("\n")
    def handle_data(self, data):
        if not self.hidden: self.parts.append(data)

def html_text(text):
    parser=_Text(); parser.feed(text)
    return re.sub(r"\n[ \t]*\n(?:[ \t]*\n)+", "\n\n", "".join(parser.parts)).strip()

def is_email(data):
    separators=[index for token in (b"\n\n",b"\r\n\r\n") if (index:=data.find(token))>=0]
    if not separators: return False
    try:
        headers=BytesHeaderParser(policy=policy.default).parsebytes(data[:min(separators)]+b"\n\n")
        return bool(headers.get("From") and (headers.get("Subject") or headers.get("Date"))
                    and (headers.get("To") or headers.get("Message-ID") or headers.get("MIME-Version")))
    except (ValueError, TypeError): return False

def parse_email(data):
    if not is_email(data): raise ValueError("不是可读取的EML邮件")
    return BytesParser(policy=policy.default).parsebytes(data)

def _body(message):
    part=message.get_body(preferencelist=("html","plain"))
    if part is None:
        return ""
    value=part.get_content()
    if not isinstance(value,str): return ""
    return html_text(value) if part.get_content_type()=="text/html" else value.strip()

def mime_payloads(message):
    """Treat an attached EML as one opaque source, not as outer body parts."""
    for part in message.iter_parts() if message.is_multipart() else (message,):
        if part.get_content_type()==EMAIL_MEDIA_TYPE:
            value=part.get_payload()
            payload=value[0].as_bytes(policy=policy.default) if isinstance(value,list) and value else part.get_payload(decode=True)
            yield part,payload or b""
        elif part.is_multipart():
            yield from mime_payloads(part)
        else:
            yield part,part.get_payload(decode=True) or b""


def local_image_copy(data):
    """Use an embedded image when OOXML also links that same image externally."""
    from zipfile import ZipFile
    from xml.etree import ElementTree as ET
    relns="{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    updates={};changed=False
    with ZipFile(io.BytesIO(data)) as archive:
        for name in archive.namelist():
            if not (name.startswith("xl/drawings/_rels/") and name.endswith(".xml.rels")):continue
            relations=ET.fromstring(archive.read(name))
            external={e.get("Id"):e for e in relations if e.get("TargetMode")=="External"}
            if not external:continue
            drawing_name="xl/drawings/"+Path(name).name.removesuffix(".rels")
            drawing=ET.fromstring(archive.read(drawing_name))
            internal={e.get("Id"):e for e in relations if e.get("TargetMode")!="External"}
            removed=set()
            for node in drawing.iter():
                link=node.get(relns+"link");embedded=node.get(relns+"embed")
                if (link in external and embedded in internal
                    and external[link].get("Type","").endswith("/image")
                    and internal[embedded].get("Type","").endswith("/image")):
                    del node.attrib[relns+"link"];removed.add(link)
            if removed:
                for key in removed:relations.remove(external[key])
                updates[name]=ET.tostring(relations,encoding="utf-8",xml_declaration=True)
                updates[drawing_name]=ET.tostring(drawing,encoding="utf-8",xml_declaration=True)
                changed=True
        if not changed:return data,False
        output=io.BytesIO()
        with ZipFile(output,"w") as target:
            for info in archive.infolist():target.writestr(info,updates.get(info.filename,archive.read(info.filename)))
        return output.getvalue(),True


def ofd_text(data):
    from zipfile import ZipFile
    from xml.etree import ElementTree as ET
    with ZipFile(io.BytesIO(data)) as archive:
        if "OFD.xml" not in archive.namelist():return None
        files=archive.infolist()
        if len(files)>2000 or sum(x.file_size for x in files)>32*1024*1024:raise ValueError("OFD超过读取范围")
        pages=[]
        for item in files:
            if item.filename.endswith("Content.xml"):
                root=ET.fromstring(archive.read(item))
                values=[e.text for e in root.iter() if e.tag.rsplit("}",1)[-1]=="TextCode" and e.text]
                if values:pages.append("\n".join(values))
        if not pages:raise ValueError("OFD无可读取文字，请提供PDF或人工核对")
        return "OFD内嵌文字（印章与签名未识别）：\n"+"\n\n".join(pages)


def embedded_workbook_images(archive, sheet_target, sheet_name, *, errors=None, repairs=None):
    """Read local DrawingML images with anchors, independently of print area/cell extent."""
    import posixpath
    from xml.etree import ElementTree as ET
    from PIL import Image
    from openpyxl.utils import get_column_letter
    relns="{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    def resolve(owner, target):
        resolved=target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.dirname(owner)+"/"+target)
        if not resolved.startswith("xl/") or ".." in resolved.split("/"):raise ValueError("内嵌图片路径越界")
        return resolved
    def relations(owner):
        name=posixpath.dirname(owner)+"/_rels/"+posixpath.basename(owner)+".rels"
        return {r.get("Id"):r for r in ET.fromstring(archive.read(name))} if name in archive.namelist() else {}
    output=[];sheet_rels=relations(sheet_target)
    for drawing in ET.fromstring(archive.read(sheet_target)).iter():
        if drawing.tag.rsplit("}",1)[-1]!="drawing":continue
        relation=sheet_rels.get(drawing.get(relns+"id"))
        if relation is None or relation.get("TargetMode")=="External":continue
        name=resolve(sheet_target,relation.get("Target",""));image_rels=relations(name)
        drawing_root=ET.fromstring(archive.read(name))
        failed=set()
        for anchor in drawing_root:
            location="未提供单元格锚点"
            marker=next((e for e in anchor if e.tag.rsplit("}",1)[-1]=="from"),None)
            if marker is not None:
                values={e.tag.rsplit("}",1)[-1]:e.text for e in marker}
                location=get_column_letter(int(values['col'])+1)+str(int(values['row'])+1)
            for blip in anchor.iter():
                if blip.tag.rsplit("}",1)[-1]!="blip":continue
                rid=blip.get(relns+"embed")
                if not rid:continue  # 只有外链的 blip 不指向本地媒体。
                relation=image_rels.get(rid)
                if relation is None:
                    error=KeyError(f"Unknown relationship: {rid}")
                    if errors is None:raise error
                    errors.append((sheet_name,location,rid,error))
                    failed.add(rid)
                    continue
                if relation.get("TargetMode")=="External":
                    # openpyxl 仍会尝试把外部 embed 当作 ZIP 成员，读表副本中跳过它。
                    failed.add(rid)
                    continue
                target=resolve(name,relation.get("Target",""))
                try:
                    payload=archive.read(target)
                    with Image.open(io.BytesIO(payload)) as original:
                        if original.width<=2 and original.height<=2:continue
                        png=original.format=="PNG" and payload.startswith(b"\x89PNG\r\n\x1a\n")
                        jpeg=original.format=="JPEG" and payload.startswith(b"\xff\xd8") and payload.endswith(b"\xff\xd9")
                        if png or jpeg:
                            with Image.open(io.BytesIO(payload)) as check:
                                check.verify()
                            original.load()
                            media="image/png" if png else "image/jpeg"
                        else:
                            out=io.BytesIO()
                            original.convert("RGB").save(out,format="PNG")
                            payload=out.getvalue()
                            media="image/png"
                except Exception as exc:
                    if errors is None:raise
                    failed.add(relation.get("Id"))
                    errors.append((sheet_name,location,target,exc))
                    continue
                output.append((sheet_name,location,target,media,payload))
        if failed and repairs is not None:
            # 只改供读表、渲染的副本。原图及错误位置均以上面读取的原件为准。
            rel_name=posixpath.dirname(name)+"/_rels/"+posixpath.basename(name)+".rels"
            if rel_name in archive.namelist():
                rel_root=ET.fromstring(archive.read(rel_name))
                for rel in list(rel_root):
                    if rel.get("Id") in failed:rel_root.remove(rel)
                repairs[rel_name]=ET.tostring(rel_root,encoding="utf-8",xml_declaration=True)
            for parent in drawing_root.iter():
                for child in list(parent):
                    if (child.tag.rsplit("}",1)[-1]=="pic"
                            and any(node.get(relns+"embed") in failed for node in child.iter())):
                        parent.remove(child)
            for anchor in list(drawing_root):
                if not any(child.tag.rsplit("}",1)[-1] not in {"from","to","ext","pos","clientData"} for child in anchor):
                    drawing_root.remove(anchor)
            repairs[name]=ET.tostring(drawing_root,encoding="utf-8",xml_declaration=True)
    return output


def workbook_attachment_view(path,media,options):
    """Keep every cell; render only worksheets with non-cell visual evidence."""
    from contextlib import ExitStack
    from traceback import clear_frames
    with ExitStack() as temporary:
        try:
            return _workbook_attachment_view(path,media,options,temporary)
        except Exception as error:
            # openpyxl 若在构造工作簿途中失败，异常链的读取器帧可能仍持有 ZIP。
            # 先释放已退出帧里的局部引用，再清理临时附件，保留原始异常与堆栈。
            seen=set()
            while error is not None and id(error) not in seen:
                seen.add(id(error))
                if error.__traceback__ is not None:clear_frames(error.__traceback__)
                error=error.__cause__ or error.__context__
            raise


def _workbook_attachment_view(path,media,options,temporary):
    from dataclasses import replace
    from zipfile import ZipFile
    from xml.etree import ElementTree as ET
    import posixpath
    from .materials import _build_content_view,ContentPart,XLS_MEDIA_TYPE
    from local_doc_output.source_materials import MAX_AI_IMAGES,AIImageMaterial,validate_ai_images
    renderer=options.get("workbook_page_renderer")
    selected_renderer=getattr(renderer,"render_selected_workbook",None)
    render=options.get("workbook_visuals") and callable(selected_renderer)
    text_options={**options,"workbook_visuals":False,"retain_editable_workbook":True}
    derived=None;executable=None;repairs={}
    if media==XLS_MEDIA_TYPE:
        if not render:return _build_content_view(path,media,**options)
        view=_build_content_view(path,media,**text_options)
        if view.editable_workbook is None:raise ValueError("旧版Excel缺少已校验转换副本")
        executable=getattr(options.get("legacy_workbook_converter"),"executable",None)
        if executable is None:return _build_content_view(path,media,**options)
        directory=temporary.enter_context(TemporaryDirectory(prefix="ldos-mail-derived-"))
        derived=Path(directory)/path.with_suffix(".xlsx").name
        derived.write_bytes(view.editable_workbook)
    with ZipFile(derived or path) as archive:
        relationships={e.get("Id"):e for e in ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))}
        names=[];selected=[];embedded=[];image_errors=[]
        for sheet in ET.fromstring(archive.read("xl/workbook.xml")).iter():
            if sheet.tag.rsplit("}",1)[-1]!="sheet":continue
            name=sheet.get("name");names.append(name)
            rid=sheet.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            relation=relationships[rid]
            if relation.get("TargetMode")=="External":raise ValueError("工作表不能是外部材料")
            target=relation.get("Target","")
            target=target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/"+target)
            tree=ET.fromstring(archive.read(target))
            embedded.extend(embedded_workbook_images(archive,target,name,errors=image_errors,repairs=repairs))
            if any(e.tag.rsplit("}",1)[-1] in {"drawing","legacyDrawing","picture","oleObject","control"} for e in tree.iter()):selected.append(name)
    def read(source):
        cells=view if derived else _build_content_view(source,media,**(text_options if render else options))
        pages=selected_renderer(source,tuple(names),tuple(selected),derived=derived,
                                conversion_executable=executable) if render and selected else ()
        return cells,pages

    source=path
    if repairs:
        # openpyxl 会在读文字时就打开图片。先隔离坏关系，避免失败路径持有原附件文件句柄。
        directory=temporary.enter_context(TemporaryDirectory(prefix="ldos-mail-cells-"))
        copy_path=Path(directory)/(derived or path).name
        broken={member for _,_,member,_ in image_errors if member.startswith("xl/media/")}
        with ZipFile(derived or path) as src, ZipFile(copy_path,"w") as dst:
            for info in src.infolist():
                if info.filename not in broken:
                    data=repairs[info.filename] if info.filename in repairs else src.read(info)
                    dst.writestr(info,data)
        if derived:derived=copy_path
        else:source=copy_path
    view,visuals=read(source)
    if not selected:return view
    if not render:
        selected=[];embedded=[]
    elif not visuals or len(visuals)>MAX_AI_IMAGES:raise ValueError("工作表画面不完整")
    digest=hashlib.sha256(path.read_bytes()).hexdigest();images=[];coverage={name:[] for name in selected};parts=list(view.parts)
    for visual in visuals:
        if visual.worksheet_name not in coverage:raise ValueError("工作表画面来源不一致")
        coverage[visual.worksheet_name].append(visual.page_number)
        images.append(AIImageMaterial(path.name,digest,visual.media_type,visual.data,visual.worksheet_name,visual.page_number))
        parts.append(ContentPart(len(parts),"worksheet_image",visual.media_type,binary=visual.data,
            binary_sha256=hashlib.sha256(visual.data).hexdigest(),worksheet_name=visual.worksheet_name,page_number=visual.page_number))
    for sheet,anchor,member,media,payload in embedded:
        sequence=len(images)+1
        try:
            candidate=AIImageMaterial(path.name,digest,media,payload,sheet,sequence)
            validate_ai_images((*images,candidate))
        except (ValueError,TypeError) as exc:
            image_errors.append((sheet,anchor,member,exc))
            continue
        images.append(candidate)
        # Separate text and image parts retain the source relation without changing ContentPart schema.
        parts.append(ContentPart(len(parts),"worksheet_image_anchor","text/plain",
            text=f"以下为工作簿内嵌原图；工作表={sheet}；锚点={anchor}；媒体={member}。原图独立于打印区，可能与上一页画面重叠，不得重复计费。"))
        parts.append(ContentPart(len(parts),"worksheet_embedded_image",media,binary=payload,
            binary_sha256=hashlib.sha256(payload).hexdigest(),worksheet_name=sheet,page_number=sequence))
    for sheet,anchor,member,exc in image_errors:
        parts.append(ContentPart(len(parts),"attachment_error","text/plain",
            text=f"内嵌图读取失败，工作表={sheet}，锚点={anchor}，媒体={member}，错误={type(exc).__name__}"))
    validate_ai_images(tuple(images))
    if any(pages!=list(range(1,len(pages)+1)) or not pages for pages in coverage.values()):raise ValueError("工作表画面页数不完整")
    return replace(view,parts=tuple(parts))


def email_identity(data):
    raw_digest=hashlib.sha256(data).hexdigest()
    with _IDENTITY_LOCK:
        cached=_IDENTITY_CACHE.get(raw_digest)
        if cached is not None:
            _IDENTITY_CACHE.move_to_end(raw_digest)
            return dict(cached)
    message=parse_email(data)
    body=_body(message)
    attachments=[]
    for part,payload in mime_payloads(message):
        if part.get_content_maintype()=="text" and part.get_content_disposition()!="attachment" and not part.get_filename(): continue
        attachments.append(hashlib.sha256(payload).hexdigest())
    normalized={"headers": [str(message.get(key,"")) for key in ("From","To","Cc","Date","Subject")],
                "body": re.sub(r"\s+", " ",body).strip(), "attachments":sorted(attachments)}
    digest=hashlib.sha256(json.dumps(normalized,ensure_ascii=False,sort_keys=True).encode()).hexdigest()
    value={"sha256":raw_digest, "content_sha256":digest,
           "message_id":str(message.get("Message-ID","")).strip()}
    with _IDENTITY_LOCK:
        _IDENTITY_CACHE[raw_digest]=value
        _IDENTITY_CACHE.move_to_end(raw_digest)
        while len(_IDENTITY_CACHE)>_IDENTITY_CACHE_LIMIT:_IDENTITY_CACHE.popitem(last=False)
    return dict(value)

def email_content_view(path, *, options, depth=0):
    from dataclasses import replace
    from .materials import ContentPart, MaterialContentView, detect_material_media_type, _build_content_view
    if depth>8:raise ValueError("邮件嵌套过深，请拆分后复核")
    message=parse_email(Path(path).read_bytes())
    body=_body(message)
    header_names=("Subject","From","To","Cc","Date","Delivered-To","X-Original-To","Received","Message-ID")
    header_text="\n".join(f"{key}: {message.get(key,'')}" for key in header_names if message.get(key))
    parts=[ContentPart(0,"email_body","text/plain",text="邮件头（不可用文件名替代取值）\n"+header_text+
        "\n\n邮件正文（最上面当前请款优先；下方引用只有相关时使用）\n"+body)]
    body_part=message.get_body(preferencelist=("html","plain"))
    seen=set()
    with TemporaryDirectory(prefix="ldos-mail-view-") as directory:
        for index,(part,payload) in enumerate(mime_payloads(message)):
            if part is body_part: continue
            if part.get_content_maintype()=="text" and not part.get_filename() and part.get_content_disposition()!="attachment": continue
            if not payload: continue
            digest=hashlib.sha256(payload).hexdigest()
            if digest in seen: continue
            seen.add(digest)
            name=str(part.get_filename() or f"内嵌材料{index}")
            cid=str(part.get("Content-ID","")).strip("<>")
            label=f"附件/内嵌材料：{name}；CID={cid}；必须先判断与当前请款的相关性"
            parts.append(ContentPart(len(parts),"attachment_label","text/plain",text=label))
            try:
                if payload.startswith(b"PK\x03\x04"):
                    decoded_ofd=ofd_text(payload)
                    if decoded_ofd is not None:
                        parts.append(ContentPart(len(parts),"attachment_text","text/plain",text=decoded_ofd));continue
                if part.get_content_type()=="text/plain" and not payload.startswith((b"PK\x03\x04",b"%PDF-")):
                    decoded=payload.decode(part.get_content_charset() or "utf-8",errors="replace")
                    parts.append(ContentPart(len(parts),"attachment_text","text/plain",text=decoded))
                    continue
                if part.get_content_maintype()=="image" or payload.startswith((b"GIF87a",b"GIF89a",b"BM",b"RIFF",b"\xff\xd8",b"\x89PNG")):
                    from PIL import Image
                    with Image.open(io.BytesIO(payload)) as im:
                        if im.width<=2 and im.height<=2:
                            parts.append(ContentPart(len(parts),"attachment_note","text/plain",text="已忽略不可见追踪图片"));continue
                        out=io.BytesIO(); im.convert("RGB").save(out,format="PNG"); payload=out.getvalue()
                media=detect_material_media_type(payload)
                suffix={EMAIL_MEDIA_TYPE:".eml","application/pdf":".pdf","image/png":".png","image/jpeg":".jpg",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":".xlsx",
                    "application/vnd.ms-excel":".xls","application/msword":".doc",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document":".docx"}[media]
                child=Path(directory)/f"attachment-{index}{suffix}"
                if media=="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":
                    payload,used_local=local_image_copy(payload)
                    if used_local:parts.append(ContentPart(len(parts),"attachment_note","text/plain",text="图片采用工作簿内保存的副本；未访问外部图片链接。"))
                child.write_bytes(payload)
                if media==EMAIL_MEDIA_TYPE:
                    view=email_content_view(child,options=options,depth=depth+1)
                    for item in view.parts:parts.append(replace(item,index=len(parts)))
                    continue
                child_options=dict(options); child_options["source_name"]=name
                if media=="application/vnd.ms-excel":
                    resolver=getattr(child_options.get("legacy_workbook_converter"),"for_mail_attachment",None)
                    if callable(resolver):child_options["legacy_workbook_converter"]=resolver()
                if media=="application/pdf": child_options["pdf_text_with_images"]=True
                if media in {"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet","application/vnd.ms-excel"}:
                    view=workbook_attachment_view(child,media,child_options)
                else:
                    view=_build_content_view(child,media,**child_options)
                for item in view.parts: parts.append(replace(item,index=len(parts)))
            except Exception as error:
                # Missing fields may remain blank, but lost evidence is never silent.
                parts.append(ContentPart(len(parts),"attachment_error","text/plain",
                    text=f"附件 {name} 未能读取（{getattr(error,'code',type(error).__name__)}）；不得推测其内容，需在识别说明提示人工复核。"))
    return MaterialContentView(EMAIL_MEDIA_TYPE,tuple(parts))
