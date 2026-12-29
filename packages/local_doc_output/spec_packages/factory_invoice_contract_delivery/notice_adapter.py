"""S7 提示适配与合并排序（零模型调用）。

严格对照开发方案第 5.3–5.4 节及共用 `local_doc_output.phase_b.user_notices` 契约：
- 四段式结构：`title`（不超过 20 字）、`message`（说明，不超过 240 字）、`effect`（现在怎么处理的）、`action`（你可以怎么做）；
- 涵盖第 5.4 节全部 20 种提示（含 U10 共享金额已分摊一般提示、Q1 一般提示、Q5 按份合并分级、Q6 重要提示、P7 非大写 Y 提示）；
- 按 `group_key` 合并同因多文件提示并列全受影响文件；
- 重要提示在前，重要内部按“缺主体或金额 → 数量或单位冲突 → 缺申报日期 → 货源地差异 → 整份扫描件待核对”排序；
- 严格禁用词与英文内部字段名过滤，保证通过 `user_notices.validate_report`。
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any, Mapping, Sequence

from local_doc_output.phase_b.user_notices import (
    CATEGORIES,
    LEVELS,
    grouped as user_notices_grouped,
    notice as make_user_notice,
    render_text as user_notices_render_text,
    report as make_user_notice_report,
    source_label,
    source_location,
    validate_report,
)

from .workbooks import resolve_group_filename

TITLE_MAX_LEN = 20
MESSAGE_MAX_LEN = 240

FORBIDDEN_CHINESE_WORDS: tuple[str, ...] = (
    "降草稿",
    "草稿",
    "降级",
    "置信度",
    "置信",
    "阶段",
    "通过",
    "合格",
)

_FORBIDDEN_CHINESE_REPLACEMENTS: tuple[tuple[str, str], ...] = (
    ("降草稿", "留空待补"),
    ("草稿", "待补文件"),
    ("降级", "留空处理"),
    ("置信度", "核对结果"),
    ("置信", "核对"),
    ("阶段", "步骤"),
    ("通过", "已确认"),
    ("合格", "符合"),
)

_INTERNAL_FIELD_TRANSLATIONS: dict[str, str] = {
    "group_id": "分组编号",
    "output_filename": "输出文件名",
    "contract_no": "合同号",
    "short_name": "工厂简称",
    "signing_place": "签订地点",
    "signing_date": "签订日期",
    "delivery_date": "交货期",
    "declaration_date": "申报日期",
    "product_name": "品名",
    "specification": "规格型号",
    "unit_price": "单价",
    "declaration_ref": "报关项位置",
    "ledger_rows": "开票记录行",
    "note_tags": "来源标记",
    "quantity_by_unit": "按单位数量合计",
    "amount_total": "金额合计",
    "amount_capital": "人民币大写",
    "shared_group_amount": "组级共享金额",
    "origin_check": "货源地核对",
    "master_origin": "工厂开票信息表货源地",
    "declaration_origin": "报关单境内货源地",
    "selected_row_count": "选中行数",
    "selected_row_locations": "选中行位置",
    "non_uppercase_y_markers": "非大写Y标记",
    "stage_seconds": "各步耗时",
    "provider_calls": "调用次数",
    "group_key": "合并标识",
    "affected_files": "受影响文件",
    "readback": "原件核对状态",
    "subcent_amount_mode": "超分位处理方式",
    "quantity_mismatch_mode": "数量不一致处理方式",
    "round_half_up": "四舍五入到分",
    "preserve_unrounded": "保留原小数位",
    "use_declaration": "采用报关单数量",
    "leave_blank": "留空待核对",
    "invoice_records": "开票记录",
    "company_master": "公司开票信息表",
    "factory_master": "工厂开票信息表",
    "declarations": "报关单",
    "candidate.json": "本次处理记录",
}

_CELL_RANGE_RE = re.compile(r"^[A-Z]{1,3}[1-9][0-9]*(?::[A-Z]{1,3}[1-9][0-9]*)?$")
_LEVEL_ORDER = {"important": 0, "general": 1, "explanation": 2}


@dataclass(frozen=True, slots=True)
class NoticeCatalogSpec:
    """开发方案第 5.4 节单条提示规格元数据。"""

    code: str
    level: str
    category: str
    kind: str
    important_priority: int
    field_label: str
    default_title: str


# 重要内部优先级：0 缺主体或金额 → 1 数量或单位冲突 → 2 缺申报日期 → 3 货源地差异 → 4 整份扫描件待核对
NOTICE_CATALOG: dict[str, NoticeCatalogSpec] = {
    "missing_supplier": NoticeCatalogSpec(
        "missing_supplier", "important", "identity", "missing", 0, "供方主体", "工厂缺少全称和地址"
    ),
    "ambiguous_supplier": NoticeCatalogSpec(
        "ambiguous_supplier", "important", "identity", "conflict", 0, "供方主体", "同简称存在多个法人"
    ),
    "missing_buyer": NoticeCatalogSpec(
        "missing_buyer", "important", "identity", "missing", 0, "需方主体", "需方在《公司开票信息表》里没找到"
    ),
    "missing_declaration": NoticeCatalogSpec(
        "missing_declaration", "important", "identity", "missing", 0, "报关单", "选中行缺少对应报关单"
    ),
    "unmatched_line": NoticeCatalogSpec(
        "unmatched_line", "important", "quantity", "uncertain", 0, "商品明细", "开票记录与报关项未匹配"
    ),
    "shared_or_compound_amount": NoticeCatalogSpec(
        "shared_or_compound_amount", "important", "amount", "missing", 0, "明细金额", "共享或复合金额未拆分"
    ),
    "shared_amount_allocated": NoticeCatalogSpec(
        "shared_amount_allocated", "general", "amount", "info", 0, "分摊金额", "共享金额已按报关金额分摊"
    ),
    "quantity_mismatch": NoticeCatalogSpec(
        "quantity_mismatch", "important", "quantity", "conflict", 1, "数量", "开票与报关数量不一致"
    ),
    "subcent_amount": NoticeCatalogSpec(
        "subcent_amount", "general", "amount", "normalization", 0, "金额精度", "金额超过分位已四舍五入"
    ),
    "date_conflict": NoticeCatalogSpec(
        "date_conflict", "general", "supplement", "conflict", 2, "日期", "开票表与申报日期不同"
    ),
    "missing_declaration_date": NoticeCatalogSpec(
        "missing_declaration_date", "important", "supplement", "missing", 2, "申报日期", "缺少可确认的申报日期"
    ),
    "origin_diff": NoticeCatalogSpec(
        "origin_diff", "important", "supplement", "conflict", 3, "货源地", "货源地与报关单不一致"
    ),
    "missing_master_origin": NoticeCatalogSpec(
        "missing_master_origin", "important", "supplement", "missing", 3, "货源地", "《工厂开票信息表》缺少货源地"
    ),
    "scan_declaration_key_fields": NoticeCatalogSpec(
        "scan_declaration_key_fields", "important", "recognition", "uncertain", 4, "扫描报关单", "扫描件报关单待核对"
    ),
    "declaration_chinese_image_only": NoticeCatalogSpec(
        "declaration_chinese_image_only", "general", "recognition", "uncertain", 4, "中文字段", "报关单中文字段看图识别"
    ),
    "unreadable_or_truncated": NoticeCatalogSpec(
        "unreadable_or_truncated", "important", "recognition", "uncertain", 4, "资料读取", "部分资料未完整读取"
    ),
    "duplicate_or_version_conflict_declaration": NoticeCatalogSpec(
        "duplicate_or_version_conflict_declaration", "important", "supplement", "conflict", 4, "重复报关单", "报关单重复或版本冲突"
    ),
    "non_uppercase_y_markers": NoticeCatalogSpec(
        "non_uppercase_y_markers", "general", "supplement", "info", 5, "待处理标记", "待处理栏存在非大写Y标记"
    ),
    "no_selected_y": NoticeCatalogSpec(
        "no_selected_y", "important", "supplement", "missing", 0, "待处理行", "本批未选中任何大写Y行"
    ),
    "no_usable_groups": NoticeCatalogSpec(
        "no_usable_groups", "important", "identity", "missing", 0, "合同组", "本批没有可生成的合同组"
    ),
}


def sanitize_business_text(text: str) -> str:
    """过滤禁用词与英文内部字段名，确保面向用户的文本完全使用业务中文。"""
    cleaned = str(text or "").strip()
    for bad, good in _FORBIDDEN_CHINESE_REPLACEMENTS:
        cleaned = cleaned.replace(bad, good)

    # 仅替换独立的内部字段标识，绝不破坏《...》或带扩展名的文件名（如 synth_factory_master.xlsx）。
    for ident, zh in _INTERNAL_FIELD_TRANSLATIONS.items():
        pattern = re.compile(rf"(?<![A-Za-z0-9_./]){re.escape(ident)}(?![A-Za-z0-9_./])")
        cleaned = pattern.sub(zh, cleaned)
    return cleaned


def clamp_title(title: str, *, max_len: int = TITLE_MAX_LEN) -> str:
    cleaned = sanitize_business_text(title).replace("\n", " ").strip()
    if len(cleaned) <= max_len:
        return cleaned
    return cleaned[: max_len - 1].rstrip("：:，,、 ") + "…"


def clamp_message(message: str, *, max_len: int = MESSAGE_MAX_LEN) -> str:
    cleaned = sanitize_business_text(message).strip()
    if len(cleaned) <= max_len:
        return cleaned
    return cleaned[: max_len - 1].rstrip("，,；; ") + "…"


def _infer_important_priority(item: Mapping[str, Any]) -> int:
    notice_type = str(item.get("notice_type") or "").strip()
    if notice_type in NOTICE_CATALOG:
        return NOTICE_CATALOG[notice_type].important_priority

    group_key = str(item.get("group_key") or "").lower()
    category = str(item.get("category") or "")
    text = f"{item.get('title', '')} {item.get('message', '')} {item.get('effect', '')}"

    if any(k in group_key for k in ("missing_decl_date", "missing_declaration_date")):
        return 2
    if any(k in group_key for k in ("missing_supplier", "ambiguous_supplier", "missing_buyer", "missing_decl", "shared_amount", "compound_amount", "unmatched", "no_selected_y", "no_usable")):
        return 0
    if any(k in group_key for k in ("qty_mismatch", "quantity_mismatch", "unit_conflict")):
        return 1
    if any(k in group_key for k in ("origin_diff", "missing_origin", "missing_master_origin")):
        return 3
    if any(k in group_key for k in ("scan_pdf", "scan_decl", "unreadable", "truncated", "dup_decl", "duplicate")):
        return 4

    if category == "identity" or ("供方" in text and ("缺" in text or "留空" in text or "法人" in text)) or ("需方" in text and "留空" in text) or ("报关单" in text and "未找到" in text):
        return 0
    if category == "amount" or "金额" in text or "共享" in text or "复合" in text:
        return 0
    if category == "quantity" or ("数量" in text and ("不一致" in text or "冲突" in text)) or ("单位" in text and "冲突" in text):
        return 1
    if "日期" in text and ("缺" in text or "留空" in text):
        return 2
    if "货源地" in text:
        return 3
    if category == "recognition" or "扫描" in text or "看图" in text or "截断" in text or "读不了" in text or "重复" in text:
        return 4
    return 5


def _infer_notice_type(item: Mapping[str, Any]) -> str:
    explicit = str(item.get("notice_type") or "").strip()
    if explicit in NOTICE_CATALOG:
        return explicit

    gk = str(item.get("group_key") or "").lower()
    for code in sorted(NOTICE_CATALOG, key=len, reverse=True):
        if code in gk:
            return code

    level = str(item.get("level") or "")
    cat = str(item.get("category") or "")
    kind = str(item.get("kind") or "")
    text = f"{item.get('title', '')} {item.get('message', '')} {item.get('effect', '')}"

    if "no_selected_y" in gk or "未选中任何" in text or ("没有" in text and "大写" in text and "y" in text.lower()):
        return "no_selected_y"
    if "no_usable" in gk or "无可用合同" in text or "没有任何一组" in text:
        return "no_usable_groups"
    if "non_upper" in gk or (level == "general" and ("非大写" in text or "小写" in text or "错写标记" in text)):
        return "non_uppercase_y_markers"

    if "dup_decl" in gk or "duplicate" in gk or ("重复" in text and "报关" in text) or "版本冲突" in text:
        return "duplicate_or_version_conflict_declaration"
    if "unreadable" in gk or "truncated" in gk or any(k in text for k in ("读不了", "截断", "未完整读取", "损坏", "未覆盖")):
        return "unreadable_or_truncated"
    if "scan_pdf" in gk or "scan_decl" in gk or cat == "recognition":
        if level == "general":
            return "declaration_chinese_image_only"
        return "scan_declaration_key_fields"

    if "ambiguous_supplier" in gk or (cat == "identity" and ("多个法人" in text or ("法人" in text and "分不出" in text) or "同名" in text)):
        return "ambiguous_supplier"
    if "missing_buyer" in gk or ("需方" in text and ("缺" in text or "留空" in text or "对不上" in text or "未匹配" in text)):
        return "missing_buyer"
    if "missing_decl_date" in gk or ("日期" in text and (kind == "missing" or "没有可确认" in text or "只有开票表日期" in text or ("申报日期" in text and "缺" in text))):
        return "missing_declaration_date"
    if "missing_decl" in gk or (cat == "identity" and kind == "missing" and ("报关单" in text or "未找到" in text or "未生成" in text)):
        return "missing_declaration"
    if "missing_supplier" in gk or ("供方" in text and ("缺" in text or "留空" in text or "全称" in text or "未查到" in text)):
        return "missing_supplier"

    if "unmatched" in gk or (cat == "quantity" and kind == "uncertain") or ("报关项" in text and ("对不上" in text or "分不清" in text or "未匹配" in text)):
        return "unmatched_line"
    if "qty_mismatch" in gk or "quantity_mismatch" in gk or "unit_conflict" in gk or cat == "quantity" or ("数量" in text and ("不一致" in text or "冲突" in text)):
        return "quantity_mismatch"

    if cat == "amount" and kind == "normalization":
        return "subcent_amount"
    if (
        "shared_amount_allocated" in gk
        or (
            level == "general"
            and cat == "amount"
            and (kind == "info" or any(k in text for k in ("分摊", "按报关金额比例")))
        )
    ):
        return "shared_amount_allocated"
    if "shared_amount" in gk or "compound_amount" in gk or (cat == "amount" and (kind == "missing" or any(k in text for k in ("共享", "复合", "未拆分", "分项")))):
        return "shared_or_compound_amount"
    if cat == "amount" or any(k in text for k in ("分位", "四舍五入", "小数", "尾差")):
        return "subcent_amount"

    if "date_conflict" in gk or ("日期" in text and (kind == "conflict" or "不同" in text or "不一致" in text or "冲突" in text)):
        return "date_conflict"
    if "missing_origin" in gk or ("货源地" in text and (kind == "missing" or "没有" in text or "缺" in text or "无法比较" in text)):
        return "missing_master_origin"
    if "origin_diff" in gk or "货源地" in text:
        return "origin_diff"

    if level == "general" and ("看图" in text or "中文" in text):
        return "declaration_chinese_image_only"
    if "扫描" in text or "看图" in text:
        return "scan_declaration_key_fields"

    prio = _infer_important_priority(item)
    mapping = {
        0: "missing_supplier",
        1: "quantity_mismatch",
        2: "missing_declaration_date",
        3: "origin_diff",
        4: "scan_declaration_key_fields",
    }
    return mapping.get(prio, "missing_supplier")


def build_catalog_notice(
    notice_type: str,
    *,
    title: str | None = None,
    message: str,
    effect: str,
    action: str,
    sources: Sequence[Mapping[str, Any]] = (),
    affected_files: Sequence[str] = (),
    group_key: str | None = None,
    level_override: str | None = None,
) -> dict[str, Any]:
    """按第 5.4 节目录生成标准候选提示条目，保证四段齐全、词句合规。"""
    if notice_type not in NOTICE_CATALOG:
        raise ValueError(f"未知的提示目录类型: {notice_type!r}")
    spec = NOTICE_CATALOG[notice_type]
    level = level_override if level_override in ("important", "general") else spec.level
    return {
        "level": level,
        "category": spec.category,
        "kind": spec.kind,
        "title": clamp_title(title or spec.default_title),
        "message": clamp_message(message),
        "effect": sanitize_business_text(effect),
        "action": sanitize_business_text(action),
        "sources": [dict(s) for s in sources],
        "affected_files": [str(f) for f in affected_files if str(f).strip()],
        "group_key": group_key,
    }


def _dedup_list(items: Sequence[str]) -> list[str]:
    seen: set[str] = set()
    out: list[str] = []
    for item in items:
        text = str(item).strip()
        if text and text not in seen:
            seen.add(text)
            out.append(text)
    return out


def _dedup_sources(items: Sequence[Mapping[str, Any]]) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    for item in items:
        copied = dict(item)
        if copied not in out:
            out.append(copied)
    return out


def _append_missing_affected_files(text: str, affected_files: Sequence[str]) -> str:
    missing = [f for f in affected_files if f and f not in text]
    if not missing:
        return text
    joined = "、".join(missing)
    if text.endswith(("。", "！", "!", ".", "；", ";")):
        return f"{text} 涉及 {len(affected_files)} 份文件：{joined}。"
    return f"{text}（涉及 {len(affected_files)} 份文件：{joined}）"


def merge_candidate_notices(candidate: Mapping[str, Any]) -> list[dict[str, Any]]:
    """按 group_key 合并同类提示、补齐受影响文件并按优先级排序（重要在前）。"""
    raw_notices = [dict(n) for n in (candidate.get("notices") or ()) if isinstance(n, Mapping)]

    # 阻断场景保底补齐（防止仅传 blocked=True 而未写入 notices 的候选数据漏提示）
    if candidate.get("blocked"):
        batch = candidate.get("batch") or {}
        selected_count = int(batch.get("selected_row_count") or 0)
        if selected_count == 0 and not any(
            "no_selected_y" in str(n.get("group_key") or "") or "没有" in str(n.get("title") or "")
            for n in raw_notices
        ):
            raw_notices.append(
                build_catalog_notice(
                    "no_selected_y",
                    title="本批未选中任何Y行",
                    message="在本次放入的开票记录中，待处理栏未发现去掉首尾空白后为大写 Y 的记录。",
                    effect="本次未生成合同与送货单，已有正式输出保持不变，已生成制作检查报告。",
                    action="请在开票记录表的待处理栏将需要处理的行标为大写 Y 后重新运行。",
                    group_key="no_selected_y",
                )
            )
        elif selected_count > 0 and not (candidate.get("groups") or ()) and not any(
            "no_usable_groups" in str(n.get("group_key") or "") or "没有" in str(n.get("title") or "")
            for n in raw_notices
        ):
            reason = str(candidate.get("block_reason") or "所选行均缺少必要报关或主体依据")
            raw_notices.append(
                build_catalog_notice(
                    "no_usable_groups",
                    title="本批无可用合同生成",
                    message=f"本次虽选中 {selected_count} 行，但均未能形成可生成合同：{reason}。",
                    effect="本次未生成合同与送货单，已有正式输出保持不变，已生成制作检查报告。",
                    action="请打开《制作检查报告.xlsx》查看各合同原因并补齐对应材料后重新运行。",
                    group_key="no_usable_groups",
                )
            )

    merged_buckets: dict[tuple[Any, ...], list[dict[str, Any]]] = {}
    bucket_order: list[tuple[Any, ...]] = []
    for item in raw_notices:
        level = str(item.get("level") or "general")
        if level not in LEVELS:
            level = "general"
        gkey = item.get("group_key")
        if isinstance(gkey, str) and gkey.strip():
            key: tuple[Any, ...] = (level, "gk", gkey.strip())
        else:
            key = (
                level,
                "sig",
                str(item.get("category") or ""),
                str(item.get("kind") or ""),
                str(item.get("title") or ""),
                str(item.get("message") or ""),
            )
        if key not in merged_buckets:
            merged_buckets[key] = []
            bucket_order.append(key)
        merged_buckets[key].append(item)

    consolidated: list[tuple[int, int, int, dict[str, Any]]] = []
    for idx, key in enumerate(bucket_order):
        bucket = merged_buckets[key]
        head = bucket[0]
        level = str(head.get("level") or "general")
        if level not in LEVELS:
            level = "general"
        category = str(head.get("category") or "supplement")
        if category not in CATEGORIES:
            category = "supplement"
        kind = str(head.get("kind") or "uncertain")

        affected_files = _dedup_list([f for entry in bucket for f in (entry.get("affected_files") or ())])
        sources = _dedup_sources([s for entry in bucket for s in (entry.get("sources") or ()) if isinstance(s, Mapping)])
        messages = _dedup_list([str(entry.get("message") or "") for entry in bucket])
        effects = _dedup_list([str(entry.get("effect") or "") for entry in bucket])
        actions = _dedup_list([str(entry.get("action") or "") for entry in bucket])

        title = clamp_title(str(head.get("title") or "需核对事项"))
        message_text = messages[0] if len(messages) == 1 else "；".join(messages)
        effect_text = effects[0] if len(effects) == 1 else "；".join(effects)
        action_text = actions[0] if len(actions) == 1 else "；".join(actions)

        if len(affected_files) > 1:
            effect_text = _append_missing_affected_files(effect_text, affected_files)
        effect_text = sanitize_business_text(effect_text)
        action_text = sanitize_business_text(action_text)
        message_text = clamp_message(message_text)

        inferred_type = _infer_notice_type(head)
        inferred_spec = NOTICE_CATALOG.get(inferred_type)
        inferred_prio = (
            inferred_spec.important_priority
            if inferred_spec is not None
            else _infer_important_priority(head)
        )
        merged_entry = {
            "level": level,
            "category": category,
            "kind": kind,
            "title": title,
            "message": message_text,
            "effect": effect_text,
            "action": action_text,
            "sources": sources,
            "affected_files": affected_files,
            "group_key": head.get("group_key"),
            "important_priority": inferred_prio,
            "notice_type": inferred_type,
        }
        level_rank = _LEVEL_ORDER.get(level, 9)
        prio_rank = merged_entry["important_priority"] if level == "important" else 0
        consolidated.append((level_rank, prio_rank, idx, merged_entry))

    consolidated.sort(key=lambda row: (row[0], row[1], row[2]))
    return [row[3] for row in consolidated]


def _normalize_source_for_user_notices(raw_source: Mapping[str, Any]) -> dict[str, Any] | None:
    file_name = str(raw_source.get("file") or raw_source.get("source_name") or "").strip()
    if not file_name:
        return None
    sheet = raw_source.get("sheet") or raw_source.get("worksheet_name")
    sheet_val = str(sheet).strip() if isinstance(sheet, str) and sheet.strip() else None

    raw_range = raw_source.get("cell_range") or raw_source.get("range") or raw_source.get("cell")
    cell_range: str | None = None
    inferred_row: int | None = None
    if isinstance(raw_range, str) and raw_range.strip():
        cleaned = raw_range.replace("$", "").strip().upper()
        if _CELL_RANGE_RE.fullmatch(cleaned):
            cell_range = cleaned
        else:
            m = re.search(r"([1-9][0-9]*)", raw_range)
            if m:
                inferred_row = int(m.group(1))

    row = raw_source.get("row")
    row_val = row if type(row) is int and row >= 1 else inferred_row
    if cell_range is not None:
        row_val = None  # user_notices.source_label 在有 cell_range 时优先使用 cell_range

    page = raw_source.get("page") or raw_source.get("page_number")
    page_val = page if type(page) is int and page >= 1 else None

    region = raw_source.get("region")
    region_val = str(region).strip() if isinstance(region, str) and region.strip() else None

    relation = raw_source.get("relation")
    relation_val = relation if relation in {"evidence", "context", "detail"} else "evidence"

    return source_location(
        file_name,
        sheet=sheet_val,
        cell_range=cell_range,
        row=row_val,
        page=page_val,
        region=region_val,
        relation=relation_val,
    )


def format_sources_summary(sources: Sequence[Mapping[str, Any]]) -> str:
    """将来源对象列表格式化为简洁的业务中文位置串。"""
    labels: list[str] = []
    for src in sources:
        if not isinstance(src, Mapping):
            continue
        norm = _normalize_source_for_user_notices(src)
        if norm is not None:
            label = source_label(norm)
            if label not in labels:
                labels.append(label)
        elif src.get("location"):
            txt = f"{src.get('source_name', '')} · {src['location']}".strip(" ·")
            if txt and txt not in labels:
                labels.append(txt)
    return "；".join(labels) if labels else "请核对相关原件"


@dataclass(frozen=True, slots=True)
class FileNoticeCounts:
    """单份已生成合同文件的分级事项计数与转发判定（供 notice_adapter 与 report 共用）。"""

    group_id: str
    output_filename: str
    important_count: int
    general_count: int

    @property
    def can_forward_directly(self) -> bool:
        return self.important_count == 0

    @property
    def status_label(self) -> str:
        if self.important_count == 0:
            return "可直接转发"
        return f"转发前先处理 {self.important_count} 项"


@dataclass(frozen=True, slots=True)
class BatchNoticeSummary:
    """全批与逐文件唯一计数汇总（一项跨多文件时逐文件各计 1、全批仅计 1）。"""

    total_contracts: int
    forwardable_contracts: int
    action_required_contracts: int
    unassigned_count: int
    batch_important_count: int
    batch_general_count: int
    file_counts: Mapping[str, FileNoticeCounts]


def summarize_batch_notices(
    candidate: Mapping[str, Any],
    merged_notices: Sequence[Mapping[str, Any]] | None = None,
    *,
    filename_map: Mapping[str, str] | None = None,
) -> BatchNoticeSummary:
    """全批与逐文件唯一计数入口（供总览句、页面汇总与检查报告总览共用）。"""
    merged = list(merged_notices) if merged_notices is not None else merge_candidate_notices(candidate)
    batch = candidate.get("batch") or {}
    groups = list(candidate.get("groups") or ())
    unassigned = list(candidate.get("unassigned") or ())

    x_selected = int(batch.get("selected_row_count") or 0)
    unassigned_count = len(unassigned) if (groups or unassigned or x_selected == 0) else x_selected

    batch_important_count = sum(1 for n in merged if n.get("level") == "important")
    batch_general_count = sum(1 for n in merged if n.get("level") == "general")

    forwardable_contracts = 0
    action_required_contracts = 0
    file_counts: dict[str, FileNoticeCounts] = {}
    used_names: set[str] = set()
    if filename_map:
        used_names.update(name.casefold() for name in filename_map.values() if name)

    for idx, grp in enumerate(groups):
        gid = str(grp.get("group_id") or f"group_{idx}")
        orig_name = str(grp.get("output_filename") or "")
        if filename_map and gid in filename_map:
            actual_name = filename_map[gid]
        else:
            actual_name = resolve_group_filename(grp, used_names=used_names)
        match_names = {name for name in (actual_name, orig_name) if name}
        imp_cnt = sum(
            1
            for n in merged
            if n.get("level") == "important"
            and any(f in match_names for f in (n.get("affected_files") or ()))
        )
        gen_cnt = sum(
            1
            for n in merged
            if n.get("level") == "general"
            and any(f in match_names for f in (n.get("affected_files") or ()))
        )
        fc = FileNoticeCounts(
            group_id=gid,
            output_filename=actual_name,
            important_count=imp_cnt,
            general_count=gen_cnt,
        )
        file_counts[gid] = fc
        if fc.can_forward_directly:
            forwardable_contracts += 1
        else:
            action_required_contracts += 1

    return BatchNoticeSummary(
        total_contracts=len(groups),
        forwardable_contracts=forwardable_contracts,
        action_required_contracts=action_required_contracts,
        unassigned_count=unassigned_count,
        batch_important_count=batch_important_count,
        batch_general_count=batch_general_count,
        file_counts=file_counts,
    )


def build_batch_overview_sentence(
    candidate: Mapping[str, Any],
    merged_notices: Sequence[Mapping[str, Any]] | None = None,
    *,
    filename_map: Mapping[str, str] | None = None,
) -> str:
    """生成规范的一句话批处理总览结论（P2 / P8）。"""
    summary = summarize_batch_notices(candidate, merged_notices, filename_map=filename_map)
    n_total = summary.total_contracts
    n_fwd = summary.forwardable_contracts
    n_act = summary.action_required_contracts
    n_un = summary.unassigned_count

    if n_total > 0 and not candidate.get("blocked"):
        if n_act == 0:
            base = f"{n_total} 份合同都可直接转发"
        else:
            base = f"共 {n_total} 份合同，{n_fwd} 份可直接转发，{n_act} 份转发前先处理"
        if n_un > 0:
            return f"{base}，另有 {n_un} 行未生成"
        return base

    x_selected = int((candidate.get("batch") or {}).get("selected_row_count") or 0)
    if n_un > 0:
        base = f"共 {n_total} 份合同，另有 {n_un} 行未生成"
    elif x_selected == 0:
        base = f"共 {n_total} 份合同，未选中任何大写 Y 行"
    else:
        base = f"共 {n_total} 份合同"

    if candidate.get("blocked") and candidate.get("block_reason"):
        reason = sanitize_business_text(str(candidate["block_reason"]))
        return f"{base}。已停止生成合同：{reason}。"
    return base


def build_user_notices_report(candidate: Mapping[str, Any]) -> dict[str, Any]:
    """将候选数据转为通过共用 `user_notices.validate_report` 校验的结构化提示报告。

    - 生成了合同文件时（P8）：不再逐条转出，每级最多 1 条汇总提醒并附 ``count``，指向检查报告“待处理事项”；
    - 阻断或未生成任何合同时：保留逐条输出以便直接展示阻断原因与做法。
    """
    merged = merge_candidate_notices(candidate)
    summary = summarize_batch_notices(candidate, merged)
    overview = build_batch_overview_sentence(candidate, merged)
    has_generated_contracts = (not candidate.get("blocked")) and bool(candidate.get("groups"))

    items: list[dict[str, Any]] = []
    if has_generated_contracts:
        imp_j = summary.batch_important_count
        gen_j = summary.batch_general_count
        report_sources = [source_location("制作检查报告.xlsx", sheet="待处理事项")]
        if imp_j > 0:
            imp_item = make_user_notice(
                level="important",
                category="summary",
                kind="info",
                field="检查报告汇总",
                title=clamp_title(f"有 {imp_j} 项重要事项需先处理"),
                message=f"有 {imp_j} 项重要事项，请打开《制作检查报告.xlsx》，按“总览”处理后再转发",
                effect="请先按《制作检查报告.xlsx》“总览”核对并处理受影响合同后再转发。",
                action="请打开《制作检查报告.xlsx》，按“总览”与“待处理事项”逐项处理后再转发。",
                sources=report_sources,
                group_key="summary_important",
            )
            imp_item["count"] = imp_j
            items.append(imp_item)
        if gen_j > 0:
            if imp_j == 0:
                gen_title = clamp_title(f"有 {gen_j} 项一般提示")
                gen_msg = f"有 {gen_j} 项一般提示，文件可直接转发，需要时看《制作检查报告.xlsx》"
            else:
                gen_title = clamp_title(f"另有 {gen_j} 项一般提示")
                gen_msg = f"另有 {gen_j} 项一般提示，不影响转发，需要时看《制作检查报告.xlsx》"
            gen_item = make_user_notice(
                level="general",
                category="summary",
                kind="info",
                field="检查报告汇总",
                title=gen_title,
                message=gen_msg,
                effect="不影响直接转发合同，需要查看分摊或识别细节时可打开检查报告。",
                action="需要时请打开《制作检查报告.xlsx》查看“待处理事项”和“说明”工作表。",
                sources=report_sources,
                group_key="summary_general",
            )
            gen_item["count"] = gen_j
            items.append(gen_item)
    else:
        for entry in merged:
            spec = NOTICE_CATALOG.get(entry["notice_type"])
            field_label = spec.field_label if spec else ""
            normalized_sources: list[dict[str, Any]] = []
            for raw_src in entry.get("sources") or ():
                norm = _normalize_source_for_user_notices(raw_src)
                if norm is not None and norm not in normalized_sources:
                    normalized_sources.append(norm)

            items.append(
                make_user_notice(
                    level=entry["level"],
                    category=entry["category"],
                    kind=entry["kind"],
                    field=field_label,
                    title=entry["title"],
                    message=entry["message"],
                    effect=entry["effect"],
                    action=entry["action"],
                    sources=normalized_sources,
                    group_key=entry.get("group_key"),
                )
            )

    built = make_user_notice_report(items, overview=overview)
    validated = validate_report(built)
    if validated is None:
        raise ValueError("构造的 user_notices 未能通过共用 validate_report() 校验")
    return validated


def format_user_detail(candidate: Mapping[str, Any]) -> tuple[str, str, dict[str, Any]]:
    """返回 `(user_summary, user_detail, user_notices_report)` 供执行编排直接消费。"""
    report_obj = build_user_notices_report(candidate)
    summary = report_obj.get("overview") or "已完成处理。"
    detail = user_notices_render_text(report_obj)
    return summary, detail, report_obj


__all__ = [
    "BatchNoticeSummary",
    "FORBIDDEN_CHINESE_WORDS",
    "FileNoticeCounts",
    "MESSAGE_MAX_LEN",
    "NOTICE_CATALOG",
    "NoticeCatalogSpec",
    "TITLE_MAX_LEN",
    "build_batch_overview_sentence",
    "build_catalog_notice",
    "build_user_notices_report",
    "clamp_message",
    "clamp_title",
    "format_sources_summary",
    "format_user_detail",
    "merge_candidate_notices",
    "sanitize_business_text",
    "summarize_batch_notices",
    "user_notices_grouped",
]
