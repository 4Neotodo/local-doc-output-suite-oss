"""Optional, nonblocking user-notice contract shared by specification packages.

Levels express attention, never validation severity or authorization to alter data.
No business meaning is inferred from Chinese prose by this module.
"""
from copy import deepcopy
import re

from .canonical_json import stable_json_bytes
from .errors import StableJsonError

SCHEMA = "ldos-user-notices:v1"
LEVELS = {"important": "重要提醒", "general": "一般提示", "explanation": "识别说明"}
CATEGORIES = {"identity": "单据信息与归属", "quantity": "数量与货物对应", "amount": "金额",
              "weight_volume": "重量与材积", "supplement": "补充资料", "recognition": "识别与追溯",
              "summary": "汇总"}

MODEL_NOTICE_GUIDANCE = """
用户提醒另给结构化元数据，提醒不等于阻断：每条notices可给level(important/general/explanation)、category(identity/quantity/amount/weight_volume/supplement/recognition)、kind(missing/conflict/total_difference/uncertain/normalization/location/info)、title(简短业务标题)。按最终输出影响判断：发票号缺失；货物对应、数量、金额、重量或材积存在实际差异或未决风险，important。普通可见缺值general。已经正确完成的清理/拆分/行号定位解释explanation。业务号冲突可能导致混票或错配不能降为普通缺号。仅大写文字措辞不同而金额相同属于explanation；若对应数值不同为important。不要把不同体积或重量口径直接说成数字错误。未决缺值/真实差异不得说成已解决。
同因多字段可合并paths，但重要发票号与普通地址缺值要分开。每条说明给locations:[{source_name:"实际文件名",worksheet_name:"实际工作表",cell_range:"F6:G7",relation:"evidence或context"}]，范围必须取自当前输入，跨文件差异给双方位置；可用page_number和region定位图片/PDF。缺失字段没有值格时标context定位已检查的相关标签或表头区域，不假造该值所在格；确实无法定位省略坐标并说明未知。范围是来源证据不是输出行序。给source_summary/source_summaries增加locations，定位原件TOTAL及大写；计算取数范围可另给relation:detail。不要只把坐标藏在reason中。按需给坐标，不输出所有正确单元格的证明。请用业务中文，不在解释中暴露JSON字段名。
"""


def source_location(file, *, sheet=None, cell_range=None, row=None, page=None, region=None, relation="evidence"):
    result = {"file": str(file), "relation": relation if isinstance(relation,str) and relation in {"evidence", "context", "detail"} else "evidence"}
    for key, value in (("sheet",sheet),("cell_range",cell_range),("row",row),("page",page),("region",region)):
        if value is not None:
            result[key]=value
    return result


def source_label(source):
    label = f'《{source["file"]}》' if source.get("file") else "来源文件未确定"
    if source.get("sheet"):
        label += f'“{source["sheet"]}”'
    match = re.fullmatch(r"([A-Z]+)([1-9][0-9]*)(?::([A-Z]+)([1-9][0-9]*))?", source.get("cell_range") or "")
    if match:
        col, row, last_col, last_row = match.groups()
        rows = f"{row}–{last_row}" if last_row and last_row != row else row
        cols = f"{col}–{last_col}" if last_col and last_col != col else col
        label += f"第 {rows} 行 {cols} 列"
    elif source.get("row"):
        label += f'第 {source["row"]} 行'
    elif source.get("page"):
        label += f'第 {source["page"]} 页'
        if source.get("region"):
            label += " " + str(source["region"])
    if source.get("relation") == "context":
        label += "（只是查过这里，缺的内容不一定在这里）"
    return label


def notice(*, level="general", category="supplement", kind="uncertain", field="", title,
           message="", effect="", action="", sources=(), group_key=None):
    return {"level":level,"category":category,"kind":kind,"field":field,"title":title,
            "message":message,"effect":effect,"action":action,"sources":list(sources),"group_key":group_key}


def report(items, *, overview=""):
    return {"schema_version":SCHEMA,"overview":overview,"items":list(items)}


TONES = ("ok", "partial", "problem")


def plain_report(items, *, headline, tone, overview=""):
    """直接给使用者看的提示：一句结论，再按给定顺序逐条列出；不分级、不归并、不附来源清单。

    每条的 message 已经写全（问题、在哪里、怎么办），可以带一个短标签 tag。
    """
    return {**report(items, overview=overview), "plain": True, "headline": headline, "tone": tone}


def is_plain(value):
    return isinstance(value, dict) and value.get("plain") is True


def validate_report(value):
    # A malformed optional report falls back to retained text; it cannot create P0.
    if not isinstance(value,dict) or value.get("schema_version")!=SCHEMA or not isinstance(value.get("items"),list):
        return None
    if not isinstance(value.get("overview", ""),str):
        return None
    if "plain" in value and (value["plain"] is not True or value.get("tone") not in TONES
                             or not isinstance(value.get("headline"),str) or not value["headline"].strip()):
        return None
    for item in value["items"]:
        if (not isinstance(item,dict) or not isinstance(item.get("level"),str)
                or not isinstance(item.get("category"),str)
                or item["level"] not in LEVELS or item["category"] not in CATEGORIES):
            return None
        if not isinstance(item.get("title"),str) or not item["title"].strip():
            return None
        if any(not isinstance(item.get(k,""),str) for k in ("message","effect","action","kind","field","tag")):
            return None
        if item.get("group_key") is not None and not isinstance(item["group_key"],str):
            return None
        if not isinstance(item.get("sources",[]),list):
            return None
        for src in item.get("sources",[]):
            if not isinstance(src,dict) or not isinstance(src.get("file"),str):
                return None
            if any(k in src and (not isinstance(src[k],str) or not src[k]) for k in ("sheet","cell_range","region")):
                return None
            if any(k in src and (type(src[k]) is not int or src[k]<1) for k in ("row","page")):
                return None
            if src.get("cell_range") and not re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]*(?::[A-Z]{1,3}[1-9][0-9]*)?",src["cell_range"]):
                return None
    try:
        stable_json_bytes(value)
    except StableJsonError:
        return None
    return deepcopy(value)


def grouped(value):
    groups={}
    for item in value["items"]:
        # Missing ordinary values may share one root cause across documents.
        # Conflicts with different facts must retain separate headlines.
        key=(item["level"],item["category"],item.get("group_key") or (item["title"],item.get("message"),item.get("effect")))
        if key not in groups:
            groups[key]={**deepcopy(item),"occurrences":[],"sources":[]}
        group=groups[key]
        for src in item.get("sources",[]):
            if src not in group["sources"]:
                group["sources"].append(deepcopy(src))
        occurrence={k:deepcopy(item.get(k,[] if k=="sources" else "")) for k in ("message","effect","action","sources")}
        if occurrence not in group["occurrences"]:
            group["occurrences"].append(occurrence)
    order={key:i for i,key in enumerate(LEVELS)}
    return sorted(groups.values(),key=lambda i:(order[i["level"]],list(CATEGORIES).index(i["category"])))


def render_text(value):
    if is_plain(value):
        lines=[value["headline"],value.get("overview","")]
        for item in value["items"]:
            tag="【"+item["tag"]+"】" if item.get("tag") else ""
            lines += ["",tag+item["title"],*(item[k] for k in ("message","effect","action") if item.get(k))]
        return "\n".join(lines).strip()
    lines=[value.get("overview","")]
    groups=grouped(value)
    for level,label in LEVELS.items():
        selected=[g for g in groups if g["level"]==level]
        if not selected:
            continue
        lines += ["",f"{label}（{len(selected)}项）"]
        for group in selected:
            lines.append(f"[{CATEGORIES[group['category']]}] {group['title']}")
            for occurrence in group["occurrences"]:
                lines.extend(occurrence[k] for k in ("message","effect","action") if occurrence[k])
                lines.extend("来源："+source_label(s) for s in occurrence["sources"])
    return "\n".join(lines).strip()
