"""Priority-first rendering of optional package-owned notices."""
import html
import json
from local_doc_output.phase_b.user_notices import LEVELS, CATEGORIES, grouped, is_plain, render_text, source_label, validate_report

COLORS={"important":("#fde9e7","#b42318"),"general":("#fff7df","#805a00"),"explanation":("#f2f4f5","#46515a")}


def _literal(st,text):
    st.markdown('<div style="white-space:pre-wrap;overflow-wrap:anywhere">'+html.escape(str(text))+'</div>',unsafe_allow_html=True)


def _short(text):
    if len(text)<=240:
        return text
    first=text.split("。",1)[0]
    return first+"。" if len(first)<=240 else text[:240]+"…"


def _group(st,item,index):
    level=item["level"]; bg,fg=COLORS[level]
    files={s.get("file") for s in item["sources"]}
    count=f" · 涉及{len(files)}份文件" if len(files)>1 else ""
    title=f"{LEVELS[level]} · {CATEGORIES[item['category']]}{count}"
    occurrences = item["occurrences"]
    heading = item["title"]
    first = item.get("message", "")
    message = _short(first) if first != heading else ""
    messages = {o["message"] for o in occurrences if o["message"]}
    hidden = messages - {message, heading}
    if len(occurrences) > 1:
        heading += f" · 共 {len(occurrences)} 处"
        if hidden - {first}:
            message = (message + "\n其余见下方完整说明。").lstrip("\n")
        elif item["sources"]:
            message = (message + "\n各处位置见下方。").lstrip("\n")
    effects = dict.fromkeys(o["effect"] for o in occurrences if o["effect"])
    actions = dict.fromkeys(o["action"] for o in occurrences if o["action"])
    treatment=''.join('<div class="ldos-notice-effect" style="white-space:pre-wrap;margin-top:6px;font-weight:600">'
                      +html.escape("本次处理："+effect)+'</div>' for effect in effects)
    advice = ''.join('<div style="white-space:pre-wrap;margin-top:6px">怎么办：'
                     +html.escape(action)+'</div>' for action in actions)
    st.markdown('<div class="ldos-notice ldos-notice-'+level+'" role="'+('alert' if level=='important' else 'note')+'" style="background:'+bg+';border-left:5px solid '+fg+';padding:12px 16px;margin:10px 0;color:'+fg+';overflow-wrap:anywhere">'
                +'<div style="font-size:.88rem">'+html.escape(title)+'</div><strong>'+html.escape(heading)+'</strong>'
                +('<div style="white-space:pre-wrap;margin-top:6px">'+html.escape(message)+'</div>' if message else '')+treatment+advice+'</div>',unsafe_allow_html=True)
    if not item["sources"] and not hidden:
        return
    parts = (["来源位置"] if item["sources"] else []) + (["完整说明"] if hidden else [])
    with st.expander(f"查看{'和'.join(parts)} · {index}", expanded=False):
        seen_sources = set()
        for occurrence in occurrences:
            text = occurrence["message"]
            if text in hidden:
                _literal(st, text)
                hidden.remove(text)
            for source in occurrence["sources"]:
                label = source_label(source)
                if label not in seen_sources:
                    _literal(st, "来源："+label)
                    seen_sources.add(label)


_TONE_COLORS={"ok":"#027a48","partial":"#b54708","problem":"#b42318"}


def _load(root, workspace_root):
    path=root/"user_notices.json"
    if not path.exists():
        return None
    from local_doc_output.phase_b.workspaces import ensure_regular_file
    ensure_regular_file(workspace_root,path)
    if path.stat().st_size>4*1024*1024:
        raise ValueError("notice report too large")
    report=validate_report(json.loads(path.read_text(encoding="utf-8")))
    if report is None:
        raise ValueError("unknown notice report")
    return report


def has_plain_report(root, workspace_root):
    """使用者直接看的提示不收进折叠栏。"""
    from local_doc_output.phase_b.errors import PhaseBError
    try:
        return is_plain(_load(root,workspace_root))
    except (OSError,ValueError,TypeError,UnicodeError,PhaseBError):
        return False


def _plain(st, report):
    overview=''.join('<div style="margin-top:4px">'+html.escape(line)+'</div>' for line in report.get("overview","").split("\n") if line)
    st.markdown('<div class="ldos-notice-summary" style="margin:8px 0 12px;overflow-wrap:anywhere">'
                '<div style="background:'+_TONE_COLORS[report["tone"]]+';color:#fff;padding:10px 16px;font-weight:700;font-size:1.05rem">'
                +html.escape(report["headline"])+'</div>'
                +('<div style="background:#f3f4f6;padding:8px 16px 10px;line-height:1.6">'+overview+'</div>' if overview else '')+'</div>',
                unsafe_allow_html=True)
    for item in report["items"]:
        level=item["level"]; bg,fg=COLORS[level]
        body='\n'.join(item[k] for k in ("message","effect","action") if item.get(k))
        tag='<span style="color:'+fg+';font-weight:700;margin-right:8px">'+html.escape(item["tag"])+'</span>' if item.get("tag") else ''
        st.markdown('<div class="ldos-notice ldos-notice-'+level+'" role="'+('alert' if level=='important' else 'note')+'" style="background:'+bg
                    +';border-left:5px solid '+fg+';padding:10px 16px;margin:8px 0;color:#1f2937;overflow-wrap:anywhere">'
                    '<div>'+tag+'<strong>'+html.escape(item["title"])+'</strong></div>'
                    +('<div style="white-space:pre-wrap;margin-top:4px;line-height:1.6">'+html.escape(body)+'</div>' if body else '')+'</div>',
                    unsafe_allow_html=True)


def render_missing_effects(st, effects):
    st.markdown('<div class="ldos-notice ldos-notice-general" role="note" style="background:#fff7df;border-left:5px solid #805a00;'
                'padding:10px 16px;margin:10px 0;color:#1f2937;overflow-wrap:anywhere"><strong>有资料没有放，会影响结果</strong>'
                +''.join('<div style="margin-top:4px;line-height:1.6">'+html.escape(text)+'</div>' for text in effects)
                +'<div style="margin-top:6px">需要的请先放进去；不需要的可以直接开始。</div></div>',unsafe_allow_html=True)


def render_notice_report(st, root, workspace_root, run_id):
    from local_doc_output.phase_b.errors import PhaseBError
    try:
        report=_load(root,workspace_root)
        if report is None:
            return False
        counts={level:sum(item.get("count",1) for item in report["items"] if item["level"]==level) for level in LEVELS}
    except (OSError,ValueError,TypeError,UnicodeError,PhaseBError):
        st.caption("分级说明暂时无法显示，以下保留完整处理说明。")
        return False
    if is_plain(report):
        _plain(st,report)
        return True
    groups=grouped(report)
    overview=('<div>'+html.escape(report["overview"])+"</div>") if report.get("overview") else ""
    summary=" · ".join(f"{label} <strong>{counts[level]}项</strong>" for level,label in LEVELS.items() if counts[level])
    summary_parts=([overview] if overview else [])+(['<div>'+summary+'</div>'] if summary else [])
    if summary_parts:
        st.markdown('<div class="ldos-notice-summary" style="display:flex;flex-direction:column;gap:8px;margin:8px 0 12px;line-height:1.6;overflow-wrap:anywhere">'
                    +''.join(summary_parts)+'</div>',unsafe_allow_html=True)
    for index,item in enumerate(groups,1):
        if item["level"]!="explanation":
            _group(st,item,index)
    explanations=[(i,g) for i,g in enumerate(groups,1) if g["level"]=="explanation"]
    if explanations:
        with st.expander(f"识别说明（{counts['explanation']}项）",expanded=False):
            for index,item in explanations:
                # Keep a single folding level for explanations.
                _literal(st,CATEGORIES[item["category"]]+" · "+item["title"])
                for occurrence in item["occurrences"]:
                    _literal(st,"\n".join(occurrence[k] for k in ("message","effect","action") if occurrence[k]))
                    for src in occurrence["sources"]:
                        _literal(st,"来源："+source_label(src))
    st.download_button("下载全部提醒与来源",data=render_text(report),file_name="处理提醒与来源.txt",mime="text/plain",
                       key="ldos_notice_download:"+run_id,on_click="ignore")
    return True
