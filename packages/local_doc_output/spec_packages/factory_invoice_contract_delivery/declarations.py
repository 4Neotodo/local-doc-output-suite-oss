"""S4 报关单识别、C7 完整性校验与定向重问、C1 文字层去空白回读及 Q5 合并提示。

支持 PDF（每页文字层 + 页面图片）、PNG/JPG 图片与 Excel 报关单。
遵循 AGENTS.md §14–16：模型理解页面角色与申报要素语义，程序负责 C1 回读、C7 校验、
有界重问（最多 2 次）与确定性提示分级；绝不写死真实样本公司名、合同号或固定分隔段位。
"""
from __future__ import annotations

import copy
import datetime as dt
import hashlib
import json
import re
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Mapping, Sequence

from local_doc_output.ai_structuring import (
    AIInvocationError,
    AITextRequest,
    AITextResponse,
    AITextService,
    StructuredResultError,
    structure_business_input,
)
from local_doc_output.extraction.evidence import ReadbackResult, ReadbackStatus
from local_doc_output.extraction.field_state import (
    FieldState,
    FieldStatus,
    SourceKind,
    decide_status,
)
from local_doc_output.extraction.reask import (
    KIND_FIRST_PASS,
    KIND_REASK,
    CallMode,
    DegradationController,
    Finding,
    WaitPolicy,
    call_mode_context,
    is_cancel,
    run_targeted_reask,
)
from local_doc_output.extraction.replay import RecordingAIService, ReplayLog
from local_doc_output.phase_b.user_notices import source_location
from local_doc_output.source_materials import (
    AIImageMaterial,
    AITextMaterial,
    MAX_AI_IMAGES,
    MAX_AI_TOTAL_IMAGE_BYTES,
)
from local_doc_output.spec_packages import SpecificationPackageDescriptor

from .candidate import make_evidence, make_field_value
from .facts import (
    ENCRYPTED_PDF,
    DocumentFacts,
    PageFact,
    WorkbookFacts,
    load_policy,
    serialize_workbook_facts_to_model_text,
)

PROMPT_PATH = Path(__file__).with_name("prompt_declaration.txt")
DECLARATION_SCHEMA_VERSION = "factory-declaration-s4:v1"
PAGE_ROLES = frozenset(
    {"declaration_main", "declaration_continuation", "attachment", "unreadable"}
)
_STRIP_READBACK_RE = re.compile(r"[\s\x00-\x1f\x7f\u200b-\u200f\ufeff]+")
_CELL_COORD_RE = re.compile(r"^\$?[A-Z]{1,3}\$?[1-9][0-9]*$")
_CJK_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbf]")
_NUM_WITH_NON_ASCII_UNIT_RE = re.compile(r"^([0-9]+(?:\.[0-9]+)?)([^\x00-\x7f]+)$")
_BOX_CODE_AND_BODY_RE = re.compile(
    r"^(?:(?P<label>[\u4e00-\u9fff]{2,12})\s*)?(?P<code>[\(（][A-Za-z0-9-]+[\)）])\s*(?P<body>.+)$",
    flags=re.DOTALL,
)
_EMPTY_SPEC_LITERALS = frozenset({"", "无", "无型号", "暂无", "none", "null", "n/a"})
_DEFAULT_DESCRIPTOR = SpecificationPackageDescriptor(
    contract_version=1,
    package_id="factory_invoice_contract_delivery",
    package_version="0.2.0",
    display_name="购销合同和送货单（工厂开票）",
    required_kernel_capabilities=("ai.text.generate",),
    provided_business_capabilities=("factory-invoice.contract-and-delivery",),
)


class DeclarationParseError(ValueError):
    """模型输出无法解析为有效报关单结构（包括 JSON 截断）。"""


@dataclass(frozen=True, slots=True)
class PageClassification:
    """S4 对报关资料单页角色的判定结果。"""

    page: int
    page_role: str
    doc_title: str = ""
    reason: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "page": self.page,
            "page_role": self.page_role,
            "doc_title": self.doc_title,
            "reason": self.reason,
        }


@dataclass(frozen=True, slots=True)
class DeclarationItem:
    """报关单单条商品明细（已附 C1 回读与字段状态）。"""

    item_no: int
    page: int
    product_name: dict[str, Any]
    specification: dict[str, Any]
    unit: dict[str, Any]
    quantity: dict[str, Any]
    origin: dict[str, Any]
    region: str | None = None
    hs_code: str | None = None
    notes: tuple[str, ...] = ()
    declared_amount: dict[str, Any] = field(default_factory=dict)
    currency: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "item_no": self.item_no,
            "page": self.page,
            "region": self.region,
            "hs_code": self.hs_code,
            "product_name": self.product_name,
            "specification": self.specification,
            "unit": self.unit,
            "quantity": self.quantity,
            "origin": self.origin,
            "declared_amount": self.declared_amount,
            "currency": self.currency,
            **({"notes": list(self.notes)} if self.notes else {}),
        }


@dataclass(frozen=True, slots=True)
class ExtractedDeclaration:
    """单份实际报关单（含续页归并）的结构化结果。"""

    declaration_id: str
    source_name: str
    sha256: str
    pages: tuple[int, ...]
    customs_no: str | None
    contract_no: dict[str, Any]
    declaration_date: dict[str, Any]
    buyer_unit: dict[str, Any]
    items: tuple[DeclarationItem, ...]
    is_complete_pages: bool = True
    incomplete: bool = False
    uncovered_scopes: tuple[str, ...] = ()

    def to_dict(self) -> dict[str, Any]:
        return {
            "declaration_id": self.declaration_id,
            "source_name": self.source_name,
            "sha256": self.sha256,
            "pages": list(self.pages),
            "customs_no": self.customs_no,
            "contract_no": self.contract_no,
            "declaration_date": self.declaration_date,
            "buyer_unit": self.buyer_unit,
            "items": [item.to_dict() for item in self.items],
            "is_complete_pages": self.is_complete_pages,
            "incomplete": self.incomplete,
            "uncovered_scopes": list(self.uncovered_scopes),
        }


@dataclass(frozen=True, slots=True)
class DeclarationDocumentResult:
    """单个报关输入文件的 S4 完整结果。"""

    source_name: str
    sha256: str
    media_type: str
    readable: bool
    error_code: str | None
    is_customs_declaration: bool
    page_classifications: tuple[PageClassification, ...]
    declarations: tuple[ExtractedDeclaration, ...]
    incomplete: bool
    uncovered_scopes: tuple[str, ...]
    notices: tuple[dict[str, Any], ...]
    field_states: tuple[FieldState, ...] = ()
    provider_calls: int = 0
    reask_outcome: dict[str, Any] | None = None
    raw_answers: tuple[str, ...] = ()
    elapsed_seconds: float = 0.0

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": DECLARATION_SCHEMA_VERSION,
            "source_name": self.source_name,
            "sha256": self.sha256,
            "media_type": self.media_type,
            "readable": self.readable,
            "error_code": self.error_code,
            "is_customs_declaration": self.is_customs_declaration,
            "page_classifications": [p.to_dict() for p in self.page_classifications],
            "declarations": [d.to_dict() for d in self.declarations],
            "incomplete": self.incomplete,
            "uncovered_scopes": list(self.uncovered_scopes),
            "notices": list(self.notices),
            "field_states": [s.to_dict() for s in self.field_states],
            "provider_calls": self.provider_calls,
            "reask_outcome": self.reask_outcome,
            "elapsed_seconds": round(self.elapsed_seconds, 3),
        }


@dataclass(frozen=True, slots=True)
class DeclarationBatchResult:
    """整批报关资料的 S4 并发识别汇总。"""

    documents: tuple[DeclarationDocumentResult, ...]
    declarations: tuple[ExtractedDeclaration, ...]
    notices: tuple[dict[str, Any], ...]
    provider_calls: int
    elapsed_seconds: float
    duplicate_sha_sources: tuple[tuple[str, tuple[str, ...]], ...] = ()

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": DECLARATION_SCHEMA_VERSION,
            "documents": [doc.to_dict() for doc in self.documents],
            "declarations": [d.to_dict() for d in self.declarations],
            "notices": list(self.notices),
            "provider_calls": self.provider_calls,
            "elapsed_seconds": round(self.elapsed_seconds, 3),
            "duplicate_sha_sources": [
                {"sha256": sha, "sources": list(names)}
                for sha, names in self.duplicate_sha_sources
            ],
        }


def load_declaration_prompt(prompt_path: Path | None = None) -> str:
    return (prompt_path or PROMPT_PATH).read_text(encoding="utf-8")


def normalize_readback_text(text: object) -> str:
    """C1 回读标准化：NFKC、全小写，并去除全部空白、空字节及不可见控制符。"""
    if text is None:
        return ""
    normalized = unicodedata.normalize("NFKC", str(text))
    return _STRIP_READBACK_RE.sub("", normalized).casefold()


def _contains_cjk(text: object) -> bool:
    return bool(_CJK_RE.search(str(text or "")))


def verify_pdf_text_readback(
    original_text: str | None,
    page_text: str | None,
    *,
    allow_numeric_before_garbled_unit: bool = False,
) -> str:
    """对 PDF 文字层执行去空白包含核对。

    命中返回 ``"已核对"``；无文字层、中文乱码或无法比对一律返回 ``"看图识别"``。
    """
    if not page_text or not str(page_text).strip():
        return "看图识别"
    if not original_text or not str(original_text).strip():
        return "看图识别"
    needle = normalize_readback_text(original_text)
    haystack = normalize_readback_text(page_text)
    if not needle or not haystack:
        return "看图识别"
    if needle in haystack:
        return "已核对"
    # 针对部分双字节 CID 字体导致数字保真（如 "\x006\x004\x000\x000YW"）但中文单位乱码的场景：
    # 当仅尾部非 ASCII 单位在含空字节的文字层里丢失、而纯数字正文严格存在时，允许核对数量数字。
    if allow_numeric_before_garbled_unit and "\x00" in str(page_text):
        match = _NUM_WITH_NON_ASCII_UNIT_RE.fullmatch(needle)
        if match and match.group(1) in haystack:
            return "已核对"
    # 多行表头方框（如“标签 (代码)”在第一行、名称在第二行）在 PDF 内容流中可能倒序抽出；
    # 仅当原始括号代码、可选标签与正文（>=2字符）分别在整页文字层原样命中时，才记为已核对。
    box_match = _BOX_CODE_AND_BODY_RE.match(str(original_text).strip())
    if box_match:
        label_n = normalize_readback_text(box_match.group("label"))
        code_n = normalize_readback_text(box_match.group("code"))
        body_n = normalize_readback_text(box_match.group("body"))
        if (
            len(body_n) >= 2
            and code_n in haystack
            and body_n in haystack
            and (not label_n or label_n in haystack)
        ):
            return "已核对"
    return "看图识别"


def verify_excel_cell_readback(
    original_text: str | None,
    workbook: WorkbookFacts | None,
    sheet: str | None,
    cells: Sequence[str],
) -> str:
    """对 Excel 报关单原单元格执行回读核对。"""
    if workbook is None or not sheet or not cells or not original_text or not str(original_text).strip():
        return "不符"
    collected: list[str] = []
    for coord in cells:
        fact = workbook.read_cell(sheet, coord)
        if fact is None:
            continue
        if fact.display_text:
            collected.append(fact.display_text)
        if fact.raw_lexeme:
            collected.append(fact.raw_lexeme)
    if not collected:
        return "不符"
    needle = normalize_readback_text(original_text)
    haystack = normalize_readback_text(" ".join(collected))
    return "已核对" if needle and needle in haystack else "不符"


def _normalize_iso_date(value: object) -> str | None:
    if value is None:
        return None
    text = unicodedata.normalize("NFKC", str(value)).strip()
    if not text:
        return None
    digits = re.sub(r"[^0-9]", "", text)
    if len(digits) == 8:
        try:
            return dt.date(int(digits[:4]), int(digits[4:6]), int(digits[6:8])).isoformat()
        except ValueError:
            pass
    m = re.match(r"^\s*(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?\s*$", text)
    if m:
        try:
            return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
        except ValueError:
            return None
    return None


def _normalize_quantity(value: object) -> int | str | None:
    if value is None or isinstance(value, bool):
        return None
    text = unicodedata.normalize("NFKC", str(value)).replace(",", "").strip()
    if not text:
        return None
    try:
        dec = Decimal(text)
    except InvalidOperation:
        return None
    if not dec.is_finite() or dec < 0:
        return None
    if dec == dec.to_integral_value():
        return int(dec)
    return format(dec.normalize(), "f")


def _clean_text_value(value: object) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    return text if text else None


def _clean_spec_value(value: object) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    if text.casefold() in _EMPTY_SPEC_LITERALS:
        return None
    return text


def _short_label(source_name: str, max_chars: int = 9) -> str:
    stem = Path(source_name).stem or source_name
    return stem if len(stem) <= max_chars else stem[: max_chars - 1] + "…"


def _resolve_stage_params(
    policy: Mapping[str, Any],
    stage_name: str,
    call_mode: CallMode | None,
) -> tuple[str | None, str | None, float | None, float | None]:
    stage_cfg = (policy.get("stages") or {}).get(stage_name, {})
    raw_effort = stage_cfg.get("reasoning_effort")
    effort = raw_effort if raw_effort in {"low", "high", "max"} else None
    raw_thinking = stage_cfg.get("thinking_policy")
    thinking = "disabled" if raw_thinking == "disabled" else None
    raw_timeout = stage_cfg.get("timeout_seconds")
    timeout_s = float(raw_timeout) if isinstance(raw_timeout, (int, float)) and raw_timeout > 0 else None
    deadline: float | None = None
    if call_mode is not None:
        effort, thinking = call_mode.apply(effort, thinking)
        if call_mode.wait_seconds is not None:
            timeout_s = float(call_mode.wait_seconds)
        deadline = call_mode.deadline_monotonic
    return effort, thinking, timeout_s, deadline


def _effective_doc_sha(doc: DocumentFacts) -> str:
    if isinstance(doc.sha256, str) and re.fullmatch(r"[0-9a-f]{64}", doc.sha256):
        return doc.sha256
    hasher = hashlib.sha256()
    hasher.update(doc.source_name.encode("utf-8"))
    for p in doc.pages:
        if p.image_bytes:
            hasher.update(p.image_bytes)
        elif p.text:
            hasher.update(p.text.encode("utf-8"))
    return hasher.hexdigest()


def _chunk_pages(pages: Sequence[PageFact]) -> list[tuple[PageFact, ...]]:
    if not pages:
        return [()]
    chunks: list[list[PageFact]] = []
    cur: list[PageFact] = []
    cur_imgs = 0
    cur_bytes = 0
    for page in pages:
        img_len = len(page.image_bytes) if page.image_bytes else 0
        img_add = 1 if img_len > 0 else 0
        if cur and (
            cur_imgs + img_add > MAX_AI_IMAGES
            or cur_bytes + img_len > MAX_AI_TOTAL_IMAGE_BYTES
        ):
            chunks.append(cur)
            cur = []
            cur_imgs = 0
            cur_bytes = 0
        cur.append(page)
        cur_imgs += img_add
        cur_bytes += img_len
    if cur:
        chunks.append(cur)
    return [tuple(c) for c in chunks]


def _build_material_for_doc(
    doc: DocumentFacts,
    *,
    page_subset: Sequence[PageFact] | None = None,
) -> AITextMaterial:
    if doc.workbook is not None:
        text = serialize_workbook_facts_to_model_text(doc.workbook, expand_merges=True)
        return AITextMaterial(doc.source_name, text, images=())

    selected_pages = tuple(page_subset) if page_subset is not None else doc.pages
    doc_sha = _effective_doc_sha(doc)
    sections: list[str] = [
        f"报关资料文件名（仅供定位，不作业务取值依据）：{doc.source_name}",
        f"本次提供页码：{[p.page_number for p in selected_pages]}",
    ]
    images: list[AIImageMaterial] = []
    for page in selected_pages:
        page_text = page.text or ""
        page_section = [f"--- 第 {page.page_number} 页辅助文字层 ---"]
        if page.image_bytes and "\x00" in page_text:
            # 仅调整送模材料，原文字层仍用于 C1 证据回读。
            cleaned_text = "\n".join(line for line in page_text.splitlines() if "\x00" not in line).strip()
            page_section.append("（含编码异常的行已省略，请以本页原图为准。）")
        else:
            cleaned_text = page_text.replace("\x00", "").strip()
        if cleaned_text:
            page_section.append(cleaned_text)
        elif page.image_bytes:
            page_section.append("（无可用辅助文字层，请依据本页原图识别。）")
        else:
            page_section.append("（无可用辅助文字层或页图。）")
        sections.append("\n".join(page_section))
        if page.image_bytes:
            images.append(
                AIImageMaterial(
                    source_name=doc.source_name,
                    source_sha256=doc_sha,
                    media_type=page.image_media_type or "image/png",
                    data=page.image_bytes,
                    worksheet_name=None,
                    page_number=page.page_number,
                )
            )
    return AITextMaterial(doc.source_name, "\n\n".join(sections), images=tuple(images))


def _unwrap_json_envelope(parsed: dict[str, Any], decoder: json.JSONDecoder) -> dict[str, Any]:
    """解包部分模型/网关在 JSON 模式下偶发附加的 `{"type": "json_object", "content"/"value": ...}` 外壳。"""
    current: dict[str, Any] = parsed
    for _ in range(2):
        if isinstance(current.get("declarations"), list):
            return current
        if current.get("type") != "json_object":
            break
        inner: object = None
        for key in ("content", "value"):
            if current.get(key) is not None:
                inner = current[key]
                break
        if isinstance(inner, dict):
            current = inner
            continue
        if isinstance(inner, str) and inner.strip():
            s = inner.strip()
            s_start = s.find("{")
            if s_start >= 0:
                try:
                    inner_obj, _ = decoder.raw_decode(s[s_start:])
                    if isinstance(inner_obj, dict):
                        current = inner_obj
                        continue
                except json.JSONDecodeError:
                    pass
        break
    return current


def _extract_json_object(raw_text: str) -> dict[str, Any]:
    text = (raw_text or "").strip()
    if not text:
        raise DeclarationParseError("模型返回为空，无法解析报关单结构")
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.IGNORECASE)
        text = re.sub(r"\s*```\s*$", "", text)
    start = text.find("{")
    if start < 0:
        raise DeclarationParseError("模型返回未包含 JSON 对象")
    decoder = json.JSONDecoder()
    try:
        parsed, end = decoder.raw_decode(text[start:])
    except json.JSONDecodeError as exc:
        raise DeclarationParseError(f"模型返回 JSON 被截断或格式错误：{exc.msg}") from exc
    trailing = text[start + end :].strip()
    if trailing and not trailing.startswith("```"):
        # 允许少量尾随说明文字，但如果后面明显断裂且主对象未闭合已在 raw_decode 捕获
        pass
    if not isinstance(parsed, dict):
        raise DeclarationParseError("模型返回顶层必须是 JSON 对象")
    parsed = _unwrap_json_envelope(parsed, decoder)
    if not isinstance(parsed.get("declarations"), list):
        raise DeclarationParseError("模型返回缺少 declarations 数组")
    return parsed


def _normalize_raw_payload(raw: Mapping[str, Any], doc: DocumentFacts) -> dict[str, Any]:
    """将模型原始字典规范化为内部一致结构，不做任何业务猜测。"""
    pages_out: list[dict[str, Any]] = []
    seen_pages: set[int] = set()
    for p_entry in raw.get("pages") if isinstance(raw.get("pages"), list) else ():
        if not isinstance(p_entry, Mapping):
            continue
        p_no = p_entry.get("page")
        if type(p_no) is not int or p_no < 1 or p_no in seen_pages:
            continue
        role = str(p_entry.get("page_role") or "").strip()
        if role not in PAGE_ROLES:
            continue
        seen_pages.add(p_no)
        pages_out.append(
            {
                "page": p_no,
                "page_role": role,
                "doc_title": str(p_entry.get("doc_title") or "").strip(),
                "reason": str(p_entry.get("reason") or "").strip(),
            }
        )

    decls_out: list[dict[str, Any]] = []
    for d_entry in raw.get("declarations") if isinstance(raw.get("declarations"), list) else ():
        if not isinstance(d_entry, Mapping):
            continue
        decl_pages = [
            p for p in (d_entry.get("declaration_pages") or []) if type(p) is int and p >= 1
        ]
        items_out: list[dict[str, Any]] = []
        for it in d_entry.get("items") if isinstance(d_entry.get("items"), list) else ():
            if not isinstance(it, Mapping):
                continue
            item_no = it.get("item_no")
            item_page = it.get("page")
            if type(item_page) is not int or item_page < 1:
                item_page = decl_pages[0] if decl_pages else 1
            items_out.append(
                {
                    "item_no": item_no if type(item_no) is int and not isinstance(item_no, bool) else None,
                    "page": item_page,
                    "region": str(it.get("region") or f"第{item_no}项").strip() if item_no is not None else None,
                    "hs_code": _clean_text_value(it.get("hs_code")),
                    "product_name": _coerce_field_dict(it.get("product_name"), default_page=item_page, default_region=f"第{item_no}项 品名"),
                    "specification": _coerce_field_dict(it.get("specification"), default_page=item_page, default_region=f"第{item_no}项 申报要素"),
                    "unit": _coerce_field_dict(it.get("unit"), default_page=item_page, default_region=f"第{item_no}项 成交单位"),
                    "quantity": _coerce_field_dict(it.get("quantity"), default_page=item_page, default_region=f"第{item_no}项 成交数量"),
                    "declared_amount": _coerce_field_dict(it.get("declared_amount"), default_page=item_page, default_region=f"第{item_no}项 总价"),
                    "currency": _coerce_field_dict(it.get("currency"), default_page=item_page, default_region=f"第{item_no}项 币制"),
                    "origin": _coerce_field_dict(it.get("origin"), default_page=item_page, default_region=f"第{item_no}项 境内货源地"),
                }
            )
        default_hdr_page = decl_pages[0] if decl_pages else (items_out[0]["page"] if items_out else 1)
        if not decl_pages and items_out:
            decl_pages = sorted({it["page"] for it in items_out})
        decls_out.append(
            {
                "declaration_pages": decl_pages,
                "customs_no": _clean_text_value(d_entry.get("customs_no")),
                "is_complete_pages": bool(d_entry.get("is_complete_pages", True)),
                "contract_no": _coerce_field_dict(d_entry.get("contract_no"), default_page=default_hdr_page, default_region="合同协议号"),
                "declaration_date": _coerce_field_dict(d_entry.get("declaration_date"), default_page=default_hdr_page, default_region="申报日期"),
                "buyer_unit": _coerce_field_dict(d_entry.get("buyer_unit"), default_page=default_hdr_page, default_region="生产销售单位"),
                "items": items_out,
            }
        )

    is_decl = raw.get("is_customs_declaration")
    if not isinstance(is_decl, bool):
        is_decl = bool(decls_out) or any(
            p["page_role"] in {"declaration_main", "declaration_continuation"} for p in pages_out
        )
    return {
        "pages": sorted(pages_out, key=lambda p: p["page"]),
        "is_customs_declaration": is_decl,
        "declarations": decls_out,
    }


def _coerce_field_dict(
    raw_field: object,
    *,
    default_page: int,
    default_region: str,
) -> dict[str, Any]:
    if not isinstance(raw_field, Mapping):
        return {
            "value": raw_field if isinstance(raw_field, (str, int, float)) and not isinstance(raw_field, bool) else None,
            "page": default_page,
            "region": default_region,
            "sheet": None,
            "cells": [],
            "original_text": "" if raw_field is None else str(raw_field),
        }
    page = raw_field.get("page")
    if type(page) is not int or page < 1:
        page = default_page
    sheet = _clean_text_value(raw_field.get("sheet"))
    raw_cells = raw_field.get("cells")
    cells: list[str] = []
    if isinstance(raw_cells, list):
        cells = [str(c).replace("$", "").strip().upper() for c in raw_cells if isinstance(c, str) and _CELL_COORD_RE.fullmatch(c.strip())]
    single_cell = _clean_text_value(raw_field.get("cell"))
    if single_cell and _CELL_COORD_RE.fullmatch(single_cell):
        norm_cell = single_cell.replace("$", "").upper()
        if norm_cell not in cells:
            cells.append(norm_cell)
    orig = raw_field.get("original_text")
    return {
        "value": raw_field.get("value"),
        "page": page,
        "region": _clean_text_value(raw_field.get("region")) or default_region,
        "sheet": sheet,
        "cells": cells,
        "original_text": "" if orig is None else str(orig),
    }


class _DeclarationStepAdapter:
    """适配 `structure_business_input` 协议的单步识别器。"""

    def __init__(
        self,
        descriptor: SpecificationPackageDescriptor,
        doc: DocumentFacts,
        *,
        prompt_text: str,
        policy: Mapping[str, Any],
        stage_name: str,
        reask_findings: Sequence[Finding] = (),
        previous_payload: Mapping[str, Any] | None = None,
        call_mode: CallMode | None = None,
    ) -> None:
        self.descriptor = descriptor
        self.doc = doc
        self.prompt_text = prompt_text
        self.policy = policy
        self.stage_name = stage_name
        self.reask_findings = tuple(reask_findings)
        self.previous_payload = previous_payload
        self.call_mode = call_mode
        self.last_response: str = ""

    def build_ai_request(self, source_materials: tuple[AITextMaterial, ...]) -> AITextRequest:
        parts = [self.prompt_text]
        images: list[AIImageMaterial] = []
        for mat in source_materials:
            parts.append(mat.content)
            images.extend(mat.images)
        if self.reask_findings:
            problems = [
                {
                    "path": f.path,
                    "code": f.code,
                    "message": f.message,
                    "allowed_scope": list(f.allowed_scope),
                }
                for f in self.reask_findings
            ]
            parts.append(
                "\n# 定向复核与修正要求（仅修正以下问题，保留已正确的页面与字段）\n"
                + json.dumps(problems, ensure_ascii=False, indent=1)
            )
            if self.previous_payload and not self.previous_payload.get("_truncated"):
                parts.append(
                    "上次已识别的候选结构（请在此基础上修正上述问题并输出完整合法 JSON）：\n"
                    + json.dumps(self.previous_payload, ensure_ascii=False)
                )
        effort, thinking, timeout_s, deadline = _resolve_stage_params(
            self.policy, self.stage_name, self.call_mode
        )
        return AITextRequest(
            prompt="\n\n".join(parts),
            images=tuple(images),
            deadline_monotonic=deadline,
            reasoning_effort=effort,
            thinking_policy=thinking,
            attempt_timeout_seconds=timeout_s,
        )

    def parse_ai_response(self, response: AITextResponse) -> dict[str, Any]:
        self.last_response = response.content
        raw = _extract_json_object(response.content)
        return _normalize_raw_payload(raw, self.doc)


def _item_pages_referenced(item: Mapping[str, Any]) -> set[int]:
    pages: set[int] = set()
    p = item.get("page")
    if type(p) is int and p >= 1:
        pages.add(p)
    for fname in ("product_name", "specification", "unit", "quantity", "origin", "declared_amount", "currency"):
        fobj = item.get(fname)
        if isinstance(fobj, Mapping) and type(fobj.get("page")) is int and fobj["page"] >= 1:
            pages.add(fobj["page"])
    return pages


def validate_declaration_c7(
    payload: Mapping[str, Any],
    doc: DocumentFacts,
) -> list[Finding]:
    """执行 C7（报关单成套完整性与附件页零产出）及 Excel C1 回读检查。"""
    findings: list[Finding] = []
    if payload.get("_truncated") or payload.get("_parse_error"):
        findings.append(
            Finding(
                path="$",
                code="OUTPUT_TRUNCATED",
                message="上次模型输出被截断或不是合法 JSON，请完整重新输出本文件的 pages 与 declarations。",
                allowed_scope=("pages", "declarations"),
            )
        )
        return findings

    pages_info = payload.get("pages") or []
    decls = payload.get("declarations") or []
    is_decl = bool(payload.get("is_customs_declaration"))

    page_roles: dict[int, str] = {}
    if doc.pages:
        expected_pages = {p.page_number for p in doc.pages}
        for p_entry in pages_info:
            if isinstance(p_entry, Mapping) and type(p_entry.get("page")) is int:
                page_roles[p_entry["page"]] = str(p_entry.get("page_role") or "")
        missing_cls = sorted(expected_pages - set(page_roles))
        if missing_cls:
            findings.append(
                Finding(
                    path="$.pages",
                    code="MISSING_PAGE_CLASSIFICATION",
                    message=f"第 {missing_cls} 页尚未给出页面角色判定（declaration_main/declaration_continuation/attachment/unreadable）。",
                    allowed_scope=("pages",),
                )
            )
        unreadable_pages = sorted(p for p, role in page_roles.items() if role == "unreadable")
        if unreadable_pages and is_decl:
            findings.append(
                Finding(
                    path="$.pages",
                    code="UNREADABLE_PAGE",
                    message=f"第 {unreadable_pages} 页被标为不可读，请复核是否影响报关单正文或续页完整性。",
                    allowed_scope=("pages", "declarations"),
                )
            )

    attachment_pages = {p for p, role in page_roles.items() if role == "attachment"}
    decl_pages = {
        p for p, role in page_roles.items() if role in {"declaration_main", "declaration_continuation"}
    }
    continuation_pages = {p for p, role in page_roles.items() if role == "declaration_continuation"}

    # 检查 1：附件页绝不产出商品项
    for d_idx, decl in enumerate(decls):
        bad_pages: set[int] = set()
        for it in decl.get("items") or ():
            bad_pages |= (_item_pages_referenced(it) & attachment_pages)
        if bad_pages:
            findings.append(
                Finding(
                    path=f"$.declarations[{d_idx}].items",
                    code="ATTACHMENT_PAGE_ITEMS",
                    message=(
                        f"第 {sorted(bad_pages)} 页已判定为非报关单附件（如放行通知书/装船单/委托协议），"
                        "严禁从附件页产出商品项；请删除所有来源于附件页的商品项，仅保留实际报关单正文/续页明细。"
                    ),
                    allowed_scope=(f"declarations[{d_idx}].items", "pages"),
                )
            )

    # 检查 2：若识别为报关单但无 declaration 对象
    if (decl_pages or is_decl) and not decls:
        findings.append(
            Finding(
                path="$.declarations",
                code="MISSING_DECLARATION_ITEMS",
                message="文件包含报关单正文页，但未识别出任何报关单明细；请输出至少 1 份报关单及全部商品项。",
                allowed_scope=("declarations",),
            )
        )

    # 检查 3：续页未归并（如后一份报关单从 item_no > 1 开始）
    for d_idx, decl in enumerate(decls):
        items = decl.get("items") or []
        if not items:
            findings.append(
                Finding(
                    path=f"$.declarations[{d_idx}].items",
                    code="EMPTY_DECLARATION_ITEMS",
                    message=f"第 {d_idx + 1} 份报关单商品明细为空；每份报关单至少应有 1 项商品。",
                    allowed_scope=(f"declarations[{d_idx}].items",),
                )
            )
            continue

        item_nos = [it.get("item_no") for it in items]
        if any(type(n) is not int or n < 1 for n in item_nos):
            findings.append(
                Finding(
                    path=f"$.declarations[{d_idx}].items",
                    code="INVALID_ITEM_NO",
                    message=f"第 {d_idx + 1} 份报关单存在无效项号：{item_nos}，请改为从 1 开始的连续整数。",
                    allowed_scope=(f"declarations[{d_idx}].items",),
                )
            )
            continue

        unique_nos = sorted(set(item_nos))
        if d_idx > 0 and unique_nos[0] > 1:
            findings.append(
                Finding(
                    path="$.declarations",
                    code="CONTINUATION_NOT_MERGED",
                    message=(
                        f"第 {d_idx + 1} 份报关单对象的项号从 {unique_nos[0]} 开始，"
                        "疑似同一报关单续页未并入前一份报关单；请将同一份报关单及其续页合并为同一个 declarations 对象。"
                    ),
                    allowed_scope=("declarations",),
                )
            )
            continue

        expected_seq = list(range(1, unique_nos[-1] + 1))
        if len(item_nos) != len(unique_nos):
            findings.append(
                Finding(
                    path=f"$.declarations[{d_idx}].items",
                    code="DUPLICATE_ITEM_NO",
                    message=f"第 {d_idx + 1} 份报关单存在重复项号：{item_nos}；请确认续页归并并消除重复。",
                    allowed_scope=(f"declarations[{d_idx}].items",),
                )
            )
        elif unique_nos != expected_seq:
            missing_nos = sorted(set(expected_seq) - set(unique_nos))
            findings.append(
                Finding(
                    path=f"$.declarations[{d_idx}].items",
                    code="ITEM_NO_GAP",
                    message=(
                        f"第 {d_idx + 1} 份报关单项号不连续（当前 {unique_nos}，缺少项号 {missing_nos}）；"
                        "请核对报关单全部正文与续页并补全缺失项。"
                    ),
                    allowed_scope=(f"declarations[{d_idx}].items",),
                )
            )

        if decl.get("is_complete_pages") is False:
            findings.append(
                Finding(
                    path=f"$.declarations[{d_idx}]",
                    code="INCOMPLETE_PAGES",
                    message=f"第 {d_idx + 1} 份报关单标记页码不完整，请复核是否遗漏续页。",
                    allowed_scope=(f"declarations[{d_idx}]", "pages"),
                )
            )

    # 检查 4：续页是否真正产出项（避免续页被漏读）
    if continuation_pages:
        covered_item_pages = {
            it.get("page")
            for decl in decls
            for it in (decl.get("items") or ())
            if type(it.get("page")) is int
        }
        uncovered_cont = sorted(continuation_pages - covered_item_pages)
        if uncovered_cont:
            findings.append(
                Finding(
                    path="$.declarations",
                    code="CONTINUATION_UNCOVERED",
                    message=f"第 {uncovered_cont} 页被判定为报关单续页，但未从中提取出商品明细，请补全该续页商品项。",
                    allowed_scope=("declarations", "pages"),
                )
            )

    # 检查 5：Excel 报关单 C1 格级回读不一致
    if doc.workbook is not None:
        for d_idx, decl in enumerate(decls):
            for fname in ("contract_no", "declaration_date", "buyer_unit"):
                fobj = decl.get(fname)
                if not isinstance(fobj, Mapping) or fobj.get("value") in (None, ""):
                    continue
                rb = verify_excel_cell_readback(
                    str(fobj.get("original_text") or ""),
                    doc.workbook,
                    fobj.get("sheet"),
                    fobj.get("cells") or (),
                )
                if rb == "不符":
                    findings.append(
                        Finding(
                            path=f"$.declarations[{d_idx}].{fname}",
                            code="EXCEL_READBACK_MISMATCH",
                            message=f"Excel 报关单字段 {fname} 的单元格定位与原文回读不一致，请给出准确的 sheet/cell 与原文。",
                            allowed_scope=(f"declarations[{d_idx}].{fname}",),
                            fields=(fname,),
                        )
                    )
            for i_idx, it in enumerate(decl.get("items") or ()):
                for fname in ("product_name", "specification", "unit", "quantity", "origin", "declared_amount", "currency"):
                    fobj = it.get(fname)
                    if not isinstance(fobj, Mapping) or fobj.get("value") in (None, ""):
                        continue
                    rb = verify_excel_cell_readback(
                        str(fobj.get("original_text") or ""),
                        doc.workbook,
                        fobj.get("sheet"),
                        fobj.get("cells") or (),
                    )
                    if rb == "不符":
                        findings.append(
                            Finding(
                                path=f"$.declarations[{d_idx}].items[{i_idx}].{fname}",
                                code="EXCEL_READBACK_MISMATCH",
                                message=f"Excel 报关单第 {i_idx + 1} 项 {fname} 回读不一致，请修正单元格坐标与原文。",
                                allowed_scope=(f"declarations[{d_idx}].items[{i_idx}].{fname}",),
                                fields=(fname,),
                            )
                        )

    return findings


def _merge_reask_patch(
    current: dict[str, Any],
    patch: object,
) -> dict[str, Any]:
    if not isinstance(patch, Mapping):
        return current
    if patch.get("_truncated") or patch.get("_parse_error"):
        return {**current, "_truncated": True, "_parse_error": patch.get("_parse_error")}
    merged = copy.deepcopy(current)
    merged.pop("_truncated", None)
    merged.pop("_parse_error", None)
    if isinstance(patch.get("pages"), list) and patch["pages"]:
        merged["pages"] = copy.deepcopy(patch["pages"])
    if isinstance(patch.get("is_customs_declaration"), bool):
        merged["is_customs_declaration"] = patch["is_customs_declaration"]
    if isinstance(patch.get("declarations"), list):
        merged["declarations"] = copy.deepcopy(patch["declarations"])
    return merged


def _build_field_and_state(
    doc: DocumentFacts,
    raw_field: Mapping[str, Any],
    *,
    field_path: str,
    normalized_value: Any,
    key_field: bool,
    required: bool,
    optional_empty: bool = False,
    allow_numeric_before_garbled_unit: bool = False,
) -> tuple[dict[str, Any], FieldState]:
    orig_text = str(raw_field.get("original_text") or "")
    if doc.workbook is not None:
        sheet = raw_field.get("sheet")
        cells = raw_field.get("cells") or []
        loc = f"{sheet}!{','.join(cells)}" if sheet and cells else (str(sheet or "") or "Excel")
        readback_str = (
            verify_excel_cell_readback(orig_text, doc.workbook, sheet, cells)
            if normalized_value is not None
            else "已核对"
        )
    else:
        page_no = raw_field.get("page") or 1
        region = raw_field.get("region") or "报关单"
        loc = f"第{page_no}页 / {region}"
        page_txt = doc.page_text(page_no)
        readback_str = (
            verify_pdf_text_readback(
                orig_text,
                page_txt,
                allow_numeric_before_garbled_unit=allow_numeric_before_garbled_unit,
            )
            if normalized_value is not None
            else ("看图识别" if not (page_txt and str(page_txt).strip()) else "已核对")
        )

    value_present = normalized_value is not None and not (
        isinstance(normalized_value, str) and normalized_value.strip() == ""
    )

    if not value_present:
        ev = [make_evidence(doc.source_name, loc, orig_text, readback_str)] if orig_text.strip() else []
        fv = make_field_value(
            None,
            state="缺失",
            source="原件抽取",
            evidence=ev,
            optional_empty=optional_empty,
        )
        status, reasons = decide_status(
            source=SourceKind.EXTRACTED,
            value_present=False,
            required=required,
            key=key_field,
        )
        fs = FieldState(
            path=field_path,
            status=status,
            source=SourceKind.EXTRACTED,
            key=key_field,
            value=None,
            reasons=reasons,
        )
        return fv, fs

    ev_dict = make_evidence(doc.source_name, loc, orig_text, readback_str)
    if readback_str == "已核对":
        field_state_cn = "通过"
        rb_enum = ReadbackResult(ReadbackStatus.VERIFIED, "text_found_at_location")
    elif readback_str == "不符":
        field_state_cn = "待复核"
        rb_enum = ReadbackResult(ReadbackStatus.MISMATCH, "text_not_found_at_location")
    else:
        field_state_cn = "待复核"
        rb_enum = ReadbackResult(ReadbackStatus.UNVERIFIABLE, "unverifiable_from_text_layer")

    fv = make_field_value(
        normalized_value,
        state=field_state_cn,
        source="原件抽取",
        evidence=[ev_dict],
        optional_empty=False,
    )
    status, reasons = decide_status(
        source=SourceKind.EXTRACTED,
        value_present=True,
        required=required,
        key=key_field,
        readback=(rb_enum,),
    )
    fs = FieldState(
        path=field_path,
        status=status,
        source=SourceKind.EXTRACTED,
        key=key_field,
        value=str(normalized_value),
        reasons=reasons,
    )
    return fv, fs


def _uncovered_descriptions(findings: Sequence[Finding]) -> list[str]:
    descriptions: list[str] = []
    for f in findings:
        if f.code == "ITEM_NO_GAP":
            descriptions.append(f.message.split("；")[0])
        elif f.code == "ATTACHMENT_PAGE_ITEMS":
            descriptions.append("附件页被模型误标商品项，已程序剔除")
        elif f.code == "OUTPUT_TRUNCATED":
            descriptions.append("模型输出被截断，重问后仍未恢复")
        elif f.code == "EMPTY_DECLARATION_ITEMS" or f.code == "MISSING_DECLARATION_ITEMS":
            descriptions.append("报关单正文未识别出商品项")
        elif f.code == "CONTINUATION_UNCOVERED":
            descriptions.append("报关单续页商品明细未覆盖")
        elif f.code == "INCOMPLETE_PAGES":
            descriptions.append("报关单页码显示存在缺页")
        elif f.code == "UNREADABLE_PAGE":
            descriptions.append("报关单存在无法读取的页面")
        else:
            descriptions.append(f.message[:80])
    return list(dict.fromkeys(descriptions))


def _build_q5_notice(
    doc: DocumentFacts,
    declarations: Sequence[ExtractedDeclaration],
) -> dict[str, Any] | None:
    """按 Q5 规则：每份报关单最多合成 1 条看图识别提示。"""
    if not declarations or doc.workbook is not None:
        return None

    other_critical_labels: list[str] = []
    unverified_cjk_only = False
    unverified_spec_entries: list[tuple[int, int, str]] = []
    seen_spec_entries: set[tuple[int, int, str]] = set()
    first_page = 1

    def _add_other_critical(label: str) -> None:
        if label not in other_critical_labels:
            other_critical_labels.append(label)

    for decl in declarations:
        if decl.pages:
            first_page = decl.pages[0]
        for fobj, label in (
            (decl.declaration_date, "申报日期"),
            (decl.contract_no, "合同号"),
        ):
            if fobj.get("value") is not None:
                for ev in fobj.get("evidence", ()):
                    if ev.get("readback") != "已核对":
                        if fobj is decl.declaration_date or not _contains_cjk(ev.get("original_text")):
                            _add_other_critical(label)
                        else:
                            unverified_cjk_only = True
        if decl.buyer_unit.get("value") is not None:
            for ev in decl.buyer_unit.get("evidence", ()):
                if ev.get("readback") != "已核对":
                    unverified_cjk_only = True

        for item in decl.items:
            if item.quantity.get("value") is not None:
                for ev in item.quantity.get("evidence", ()):
                    if ev.get("readback") != "已核对":
                        _add_other_critical("数量")
            if item.specification.get("value") is not None:
                spec_val = " ".join(str(item.specification.get("value")).splitlines()).strip()
                for ev in item.specification.get("evidence", ()):
                    if ev.get("readback") != "已核对":
                        # 任何一项规格型号回读不是“已核对”，一律触发重要提醒（不论是否含中文）
                        entry = (item.page, item.item_no, spec_val)
                        if entry not in seen_spec_entries:
                            seen_spec_entries.add(entry)
                            unverified_spec_entries.append(entry)
                        break
            for fobj in (item.product_name, item.unit, item.origin):
                if fobj.get("value") is None:
                    continue
                for ev in fobj.get("evidence", ()):
                    if ev.get("readback") != "已核对":
                        unverified_cjk_only = True

    unverified_other_critical = bool(other_critical_labels)
    unverified_spec_entries.sort(key=lambda entry: (entry[0], entry[1]))
    has_unverified_specs = bool(unverified_spec_entries)

    if not unverified_other_critical and not has_unverified_specs and not unverified_cjk_only:
        return None

    short_name = _short_label(doc.source_name)
    src = source_location(doc.source_name, page=first_page, region="报关单页面")
    spec_positions = sorted({(page, item_no) for page, item_no, _ in unverified_spec_entries})
    spec_action_sentence = ""
    if spec_positions:
        positions = "、".join(f"第{page}页第{number}项" for page, number in spec_positions)
        spec_action_sentence = f"请按原件{positions}的申报要素核对购销合同和送货单的对应型号。"

    if has_unverified_specs and not unverified_other_critical:
        if len(unverified_spec_entries) == 1:
            page, item_no, spec_val = unverified_spec_entries[0]
            header = (
                f"《{doc.source_name}》第{page}页第{item_no}项的规格型号在报关单上看得见的文字里核对不到，"
                "合同和送货单暂按看图读得的写入："
            )
            detail = spec_val
        else:
            header = (
                f"《{doc.source_name}》以下各项的规格型号在报关单上看得见的文字里核对不到，"
                "合同和送货单暂按看图读得的写入："
            )
            detail = "；".join(
                f"第{page}页第{item_no}项 {spec_val}" for page, item_no, spec_val in unverified_spec_entries
            )

        suffix = "。"
        if len(header) + len(detail) + len(suffix) <= 240:
            message = header + detail + suffix
            effect = "已采用看图识别结果并标为待复核，合同与送货单照常生成。"
        else:
            tail = "…（完整型号见下）。"
            if len(header) + len(tail) < 240:
                avail = 240 - len(header) - len(tail)
                message = header + detail[:avail].rstrip("；;、, ") + tail
            else:
                message = (header + detail)[:239] + "…"
            effect = f"已采用看图识别结果并标为待复核。完整型号：{detail}"

        action = spec_action_sentence
        if unverified_cjk_only:
            action = f"{spec_action_sentence} 另可抽看《{doc.source_name}》第{first_page}页的品名、单位与生产销售单位。"

        title = f"{short_name}型号需核对"[:20]
        return {
            "level": "important",
            "category": "recognition",
            "kind": "uncertain",
            "title": title,
            "message": message[:240],
            "effect": effect,
            "action": action,
            "sources": [src],
            "affected_files": [],
            "group_key": f"scan_pdf:{doc.source_name}",
        }

    if unverified_other_critical:
        parts: list[str] = []
        for decl in declarations:
            d_date = decl.declaration_date.get("value") or "缺失"
            c_no = decl.contract_no.get("value") or "无合同号"
            item_rows = []
            for it in decl.items:
                pname = it.product_name.get("value") or "未名品项"
                qty = it.quantity.get("value")
                qty_str = "?" if qty is None else str(qty)
                unit = it.unit.get("value") or ""
                spec_val = (
                    " ".join(str(it.specification.get("value")).splitlines()).strip()
                    if it.specification.get("value") is not None
                    and any(ev.get("readback") != "已核对" for ev in it.specification.get("evidence", ()))
                    else ""
                )
                spec_part = f" 型号{spec_val}" if spec_val else ""
                item_rows.append(f"第{it.item_no}项 {pname}{spec_part} {qty_str}{unit}")
            prefix = f"{c_no} " if len(declarations) > 1 else ""
            parts.append(f"{prefix}申报日期 {d_date}；" + "；".join(item_rows))
        full_table = " | ".join(parts)

        if has_unverified_specs:
            other_text = "、".join(other_critical_labels)
            header = f"《{doc.source_name}》的规格型号及{other_text}在看得见的文字里核对不到，看图读得："
            title = f"{short_name}型号等需核对"[:20]
        else:
            header = f"《{doc.source_name}》为扫描件或文字层缺数字，看图读得："
            title = f"{short_name}需看图核对"[:20]
        suffix = "。"
        if len(header) + len(full_table) + len(suffix) <= 240:
            message = header + full_table + suffix
            effect = "已采用看图识别结果并标为待复核，合同与送货单照常生成。"
        else:
            tail = "…（完整小表见下）。"
            if len(header) + len(tail) < 240:
                avail = 240 - len(header) - len(tail)
                message = header + full_table[:avail].rstrip("；; ") + tail
            else:
                message = (header + full_table)[:239] + "…"
            effect = f"已采用看图识别结果并标为待复核。完整核对表：{full_table}"

        spec_action = f" {spec_action_sentence}" if spec_action_sentence else ""
        return {
            "level": "important",
            "category": "recognition",
            "kind": "uncertain",
            "title": title,
            "message": message[:240],
            "effect": effect,
            "action": f"请对照《{doc.source_name}》第{first_page}页核对申报日期及各项品名与成交数量。{spec_action}",
            "sources": [src],
            "affected_files": [],
            "group_key": f"scan_pdf:{doc.source_name}",
        }

    # 仅中文字段无法通过文字层核对 → 1 条一般提示
    title = f"{short_name}中文字段看图"[:20]
    message = f"《{doc.source_name}》的申报日期与成交数量已核对原件文字。品名和单位等字段来自看图识别，请对照报关单核对。"
    if len(message) > 240:
        message = f"《{doc.source_name}》日期与数量已核对，品名与单位等中文字段采用看图识别。"[:240]
    return {
        "level": "general",
        "category": "recognition",
        "kind": "uncertain",
        "title": title,
        "message": message,
        "effect": "已采用看图识别的中文字段并标为待复核，合同与送货单照常生成。",
        "action": f"抽看《{doc.source_name}》第{first_page}页的品名、单位与生产销售单位。",
        "sources": [src],
        "affected_files": [],
        "group_key": f"cjk_visual:{doc.source_name}",
    }


def _build_incomplete_notice(
    doc: DocumentFacts,
    uncovered_scopes: Sequence[str],
) -> dict[str, Any]:
    short_name = _short_label(doc.source_name)
    detail = "；".join(uncovered_scopes) if uncovered_scopes else "部分内容未完整识别"
    if doc.error_code == ENCRYPTED_PDF:
        msg = f"《{doc.source_name}》有密码或加密，应用打不开。"
        action = "请用 PDF 阅读器打开后打印另存为一份没有密码的 PDF，替换后重新运行。"
    else:
        msg = f"《{doc.source_name}》未能完整覆盖：{detail}。"
        action = f"请检查《{doc.source_name}》清晰度与页数是否完整后重新运行。"
    if len(msg) > 240:
        msg = msg[:239] + "。"
    return {
        "level": "important",
        "category": "recognition",
        "kind": "missing",
        "title": f"{short_name}识别未完整"[:20],
        "message": msg,
        "effect": "受影响的报关单标为不完整，未覆盖的商品项未产出，不冒称完整。",
        "action": action,
        "sources": [source_location(doc.source_name, page=1, region="报关单页面")],
        "affected_files": [],
        "group_key": f"decl_incomplete:{doc.source_name}",
    }


def _finalize_document_result(
    doc: DocumentFacts,
    payload: Mapping[str, Any],
    remaining_findings: Sequence[Finding],
    *,
    provider_calls: int,
    reask_outcome: dict[str, Any] | None,
    raw_answers: Sequence[str],
    elapsed_seconds: float,
) -> DeclarationDocumentResult:
    doc_sha = _effective_doc_sha(doc)
    page_classifications = tuple(
        PageClassification(
            page=p["page"],
            page_role=p["page_role"],
            doc_title=p.get("doc_title", ""),
            reason=p.get("reason", ""),
        )
        for p in payload.get("pages") or ()
    )
    attachment_pages = {p.page for p in page_classifications if p.page_role == "attachment"}
    uncovered = _uncovered_descriptions(remaining_findings)
    doc_incomplete = bool(remaining_findings)

    extracted_decls: list[ExtractedDeclaration] = []
    field_states: list[FieldState] = []

    for d_idx, raw_decl in enumerate(payload.get("declarations") or ()):
        decl_id = f"{doc.source_name}#{d_idx + 1}"
        prefix = f"$.declarations[{d_idx}]"
        raw_items = raw_decl.get("items") or []

        # 严格兜底：绝不允许附件页商品项流出 S4
        kept_items = []
        stripped_attachment = False
        for it in raw_items:
            if _item_pages_referenced(it) & attachment_pages:
                stripped_attachment = True
                continue
            kept_items.append(it)
        if stripped_attachment:
            doc_incomplete = True
            if "附件页被错误产出商品项，已严格剔除" not in uncovered:
                uncovered.append("附件页被错误产出商品项，已严格剔除")

        if not kept_items and not raw_decl.get("contract_no", {}).get("value"):
            continue

        contract_fv, contract_fs = _build_field_and_state(
            doc,
            raw_decl.get("contract_no") or {},
            field_path=f"{prefix}.contract_no",
            normalized_value=_clean_text_value((raw_decl.get("contract_no") or {}).get("value")),
            key_field=True,
            required=True,
        )
        norm_date = _normalize_iso_date((raw_decl.get("declaration_date") or {}).get("value"))
        date_fv, date_fs = _build_field_and_state(
            doc,
            raw_decl.get("declaration_date") or {},
            field_path=f"{prefix}.declaration_date",
            normalized_value=norm_date,
            key_field=True,
            required=True,
        )
        buyer_fv, buyer_fs = _build_field_and_state(
            doc,
            raw_decl.get("buyer_unit") or {},
            field_path=f"{prefix}.buyer_unit",
            normalized_value=_clean_text_value((raw_decl.get("buyer_unit") or {}).get("value")),
            key_field=True,
            required=True,
        )
        field_states.extend((contract_fs, date_fs, buyer_fs))

        items_objs: list[DeclarationItem] = []
        for idx, it in enumerate(kept_items):
            item_no = it.get("item_no") if type(it.get("item_no")) is int else idx + 1
            item_prefix = f"{prefix}.items[{idx}]"
            pname_val = _clean_text_value((it.get("product_name") or {}).get("value"))
            pname_fv, pname_fs = _build_field_and_state(
                doc,
                it.get("product_name") or {},
                field_path=f"{item_prefix}.product_name",
                normalized_value=pname_val,
                key_field=True,
                required=True,
            )
            spec_val = _clean_spec_value((it.get("specification") or {}).get("value"))
            spec_fv, spec_fs = _build_field_and_state(
                doc,
                it.get("specification") or {},
                field_path=f"{item_prefix}.specification",
                normalized_value=spec_val,
                key_field=True,
                required=False,
                optional_empty=(spec_val is None),
            )
            unit_val = _clean_text_value((it.get("unit") or {}).get("value"))
            unit_fv, unit_fs = _build_field_and_state(
                doc,
                it.get("unit") or {},
                field_path=f"{item_prefix}.unit",
                normalized_value=unit_val,
                key_field=True,
                required=True,
            )
            qty_val = _normalize_quantity((it.get("quantity") or {}).get("value"))
            qty_fv, qty_fs = _build_field_and_state(
                doc,
                it.get("quantity") or {},
                field_path=f"{item_prefix}.quantity",
                normalized_value=qty_val,
                key_field=True,
                required=True,
                allow_numeric_before_garbled_unit=True,
            )
            origin_val = _clean_text_value((it.get("origin") or {}).get("value"))
            origin_fv, origin_fs = _build_field_and_state(
                doc,
                it.get("origin") or {},
                field_path=f"{item_prefix}.origin",
                normalized_value=origin_val,
                key_field=False,
                required=False,
            )
            # 只用于一行多项的分摊。按各项原文绑定，普通单项不因缺权重产生提示。
            weights = {}
            for name, normalize in (("declared_amount", _normalize_quantity), ("currency", _clean_text_value)):
                raw = it.get(name) or {}
                value = normalize(raw.get("value"))
                if value != normalize(raw.get("original_text")):
                    value = None
                weights[name], _ = _build_field_and_state(
                    doc, raw, field_path=f"{item_prefix}.{name}", normalized_value=value,
                    key_field=False, required=False,
                )
            field_states.extend((pname_fs, spec_fs, unit_fs, qty_fs, origin_fs))
            items_objs.append(
                DeclarationItem(
                    item_no=item_no,
                    page=it.get("page") or 1,
                    product_name=pname_fv,
                    specification=spec_fv,
                    unit=unit_fv,
                    quantity=qty_fv,
                    origin=origin_fv,
                    **weights,
                    region=it.get("region"),
                    hs_code=it.get("hs_code"),
                )
            )

        item_nos_sorted = sorted(it.item_no for it in items_objs)
        decl_incomplete = (
            doc_incomplete
            or not items_objs
            or not bool(raw_decl.get("is_complete_pages", True))
            or item_nos_sorted != list(range(1, len(items_objs) + 1))
        )
        if decl_incomplete:
            doc_incomplete = True

        decl_pages = tuple(
            sorted(
                {
                    *(p for p in (raw_decl.get("declaration_pages") or ()) if p not in attachment_pages),
                    *(it.page for it in items_objs),
                }
            )
        )
        extracted_decls.append(
            ExtractedDeclaration(
                declaration_id=decl_id,
                source_name=doc.source_name,
                sha256=doc_sha,
                pages=decl_pages or (1,),
                customs_no=raw_decl.get("customs_no"),
                contract_no=contract_fv,
                declaration_date=date_fv,
                buyer_unit=buyer_fv,
                items=tuple(items_objs),
                is_complete_pages=bool(raw_decl.get("is_complete_pages", True)),
                incomplete=decl_incomplete,
                uncovered_scopes=tuple(uncovered) if decl_incomplete else (),
            )
        )

    notices: list[dict[str, Any]] = []
    q5_notice = _build_q5_notice(doc, extracted_decls)
    if q5_notice is not None:
        notices.append(q5_notice)
    if doc_incomplete or (payload.get("is_customs_declaration") and not extracted_decls):
        if not uncovered:
            uncovered.append("报关单未能抽取完整明细")
        notices.append(_build_incomplete_notice(doc, uncovered))

    return DeclarationDocumentResult(
        source_name=doc.source_name,
        sha256=doc_sha,
        media_type=doc.media_type,
        readable=True,
        error_code=None,
        is_customs_declaration=bool(payload.get("is_customs_declaration") or extracted_decls),
        page_classifications=page_classifications,
        declarations=tuple(extracted_decls),
        incomplete=doc_incomplete,
        uncovered_scopes=tuple(uncovered),
        notices=tuple(notices),
        field_states=tuple(field_states),
        provider_calls=provider_calls,
        reask_outcome=reask_outcome,
        raw_answers=tuple(raw_answers),
        elapsed_seconds=elapsed_seconds,
    )


def _merge_chunk_payloads(chunk_payloads: Sequence[dict[str, Any]]) -> dict[str, Any]:
    if len(chunk_payloads) == 1:
        return chunk_payloads[0]
    pages: list[dict[str, Any]] = []
    decls: list[dict[str, Any]] = []
    is_decl = False
    for cp in chunk_payloads:
        pages.extend(cp.get("pages") or ())
        is_decl = is_decl or bool(cp.get("is_customs_declaration"))
        for d in cp.get("declarations") or ():
            items = d.get("items") or []
            if decls and items and min((it.get("item_no") or 1) for it in items) > 1:
                prev = decls[-1]
                prev["items"].extend(items)
                prev["declaration_pages"] = sorted(
                    set(prev.get("declaration_pages") or ()) | set(d.get("declaration_pages") or ())
                )
            else:
                decls.append(copy.deepcopy(d))
    return {
        "pages": sorted(pages, key=lambda p: p["page"]),
        "is_customs_declaration": is_decl,
        "declarations": decls,
    }


def recognize_declaration(
    doc: DocumentFacts,
    ai_service: AITextService,
    *,
    descriptor: SpecificationPackageDescriptor | None = None,
    policy: Mapping[str, Any] | None = None,
    controller: DegradationController | None = None,
    replay_log: ReplayLog | None = None,
    prompt_text: str | None = None,
) -> DeclarationDocumentResult:
    """对单个报关资料文件执行 S4 识别、C7 校验与定向重问（最多 2 次）及 C1/Q5 整理。"""
    if ai_service is None:
        raise ValueError("ai_service is required")
    started = time.monotonic()
    policy_obj = policy or load_policy()
    desc = descriptor or _DEFAULT_DESCRIPTOR
    prompt = prompt_text if prompt_text is not None else load_declaration_prompt()
    reask_limit = int(policy_obj.get("reask_max_attempts", 2))
    decl_timeout = (policy_obj.get("stages") or {}).get("declaration", {}).get("timeout_seconds", 180)
    reask_timeout = (policy_obj.get("stages") or {}).get("reask", {}).get("timeout_seconds", 180)
    ctrl = controller or DegradationController(
        WaitPolicy(
            first_pass_seconds=float(decl_timeout),
            reask_seconds=float(reask_timeout),
            max_attempts=reask_limit,
        )
    )

    # 若文件本身不可读（损坏 PDF / 密码保护等）
    if doc.error_code or (doc.workbook is None and not doc.pages):
        err = doc.error_code or "EMPTY_DECLARATION_DOCUMENT"
        scope = "有密码或加密，应用打不开" if err == ENCRYPTED_PDF else "文件无法读取"
        return DeclarationDocumentResult(
            source_name=doc.source_name,
            sha256=_effective_doc_sha(doc),
            media_type=doc.media_type,
            readable=False,
            error_code=err,
            is_customs_declaration=False,
            page_classifications=(),
            declarations=(),
            incomplete=True,
            uncovered_scopes=(scope,),
            notices=(_build_incomplete_notice(doc, (scope,)),),
            provider_calls=0,
            elapsed_seconds=time.monotonic() - started,
        )

    service: AITextService = (
        ai_service
        if replay_log is None or isinstance(ai_service, RecordingAIService)
        else RecordingAIService(ai_service, replay_log)
    )

    chunks = _chunk_pages(doc.pages) if doc.workbook is None else [()]
    raw_answers: list[str] = []
    provider_calls = 0
    chunk_payloads: list[dict[str, Any]] = []
    first_pass_failed_scope: str | None = None

    for chunk in chunks:
        mat = _build_material_for_doc(doc, page_subset=chunk if chunk else None)
        mode = ctrl.mode(KIND_FIRST_PASS)
        step = _DeclarationStepAdapter(
            desc,
            doc,
            prompt_text=prompt,
            policy=policy_obj,
            stage_name="declaration",
            call_mode=mode,
        )
        provider_calls += 1
        try:
            with call_mode_context(mode):
                parsed = structure_business_input(step, service, (mat,))
            if step.last_response:
                raw_answers.append(step.last_response)
            chunk_payloads.append(parsed)
        except StructuredResultError as exc:
            if step.last_response:
                raw_answers.append(step.last_response)
            chunk_payloads.append({"pages": [], "is_customs_declaration": True, "declarations": [], "_truncated": True, "_parse_error": str(exc)})
        except AIInvocationError as exc:
            if is_cancel(exc):
                raise
            first_pass_failed_scope = f"模型识别调用未完成（{type(exc.__cause__ or exc).__name__}）"
            break

    if first_pass_failed_scope is not None:
        return DeclarationDocumentResult(
            source_name=doc.source_name,
            sha256=_effective_doc_sha(doc),
            media_type=doc.media_type,
            readable=True,
            error_code=None,
            is_customs_declaration=True,
            page_classifications=(),
            declarations=(),
            incomplete=True,
            uncovered_scopes=(first_pass_failed_scope,),
            notices=(_build_incomplete_notice(doc, (first_pass_failed_scope,)),),
            provider_calls=provider_calls,
            raw_answers=tuple(raw_answers),
            elapsed_seconds=time.monotonic() - started,
        )

    payload = _merge_chunk_payloads(chunk_payloads)
    initial_findings = validate_declaration_c7(payload, doc)
    reask_summary: dict[str, Any] | None = None
    remaining_findings = initial_findings

    if initial_findings and reask_limit > 0:
        # 定向重问使用全页（或在超 16 页时仅重问有问题的报关页）
        reask_pages = doc.pages
        if doc.workbook is None and len(doc.pages) > MAX_AI_IMAGES:
            # 超限 PDF 优先保留声明页与未识别页进行定向重问
            decl_pnos = {
                p.get("page")
                for p in payload.get("pages") or ()
                if p.get("page_role") in {"declaration_main", "declaration_continuation", "unreadable"}
            }
            filtered = [p for p in doc.pages if p.page_number in decl_pnos] or list(doc.pages[:MAX_AI_IMAGES])
            reask_pages = tuple(filtered[:MAX_AI_IMAGES])
        reask_mat = _build_material_for_doc(doc, page_subset=reask_pages if doc.workbook is None else None)

        def _ask(current_val: dict[str, Any], open_f: Sequence[Finding], mode: CallMode, _attempt: int) -> dict[str, Any]:
            nonlocal provider_calls
            step = _DeclarationStepAdapter(
                desc,
                doc,
                prompt_text=prompt,
                policy=policy_obj,
                stage_name="reask",
                reask_findings=open_f,
                previous_payload=current_val,
                call_mode=mode,
            )
            provider_calls += 1
            try:
                res = structure_business_input(step, service, (reask_mat,))
                if step.last_response:
                    raw_answers.append(step.last_response)
                return res
            except StructuredResultError as exc:
                if step.last_response:
                    raw_answers.append(step.last_response)
                return {"_truncated": True, "_parse_error": str(exc)}

        def _keep(
            curr: dict[str, Any],
            curr_f: Sequence[Finding],
            cand: dict[str, Any],
            cand_f: Sequence[Finding],
        ) -> bool:
            if cand.get("_truncated") and not curr.get("_truncated"):
                return False
            # 只要不再是截断且未把非空结果抹成全空，就接受修正；或在缺陷数减少/持平时采纳
            if curr.get("declarations") and not cand.get("declarations") and len(cand_f) >= len(curr_f):
                return False
            return len(cand_f) <= len(curr_f) or bool(curr.get("_truncated"))

        outcome = run_targeted_reask(
            value=payload,
            findings=initial_findings,
            ask=_ask,
            merge=_merge_reask_patch,
            validate=lambda val: validate_declaration_c7(val, doc),
            controller=ctrl,
            kind=KIND_REASK,
            max_attempts=reask_limit,
            keep=_keep,
        )
        payload = outcome.value
        remaining_findings = outcome.findings
        reask_summary = outcome.to_dict()

    return _finalize_document_result(
        doc,
        payload,
        remaining_findings,
        provider_calls=provider_calls,
        reask_outcome=reask_summary,
        raw_answers=raw_answers,
        elapsed_seconds=time.monotonic() - started,
    )


def recognize_declarations(
    declarations: Sequence[DocumentFacts],
    ai_service: AITextService,
    *,
    descriptor: SpecificationPackageDescriptor | None = None,
    policy: Mapping[str, Any] | None = None,
    max_concurrency: int | None = None,
    controller: DegradationController | None = None,
    replay_log: ReplayLog | None = None,
) -> DeclarationBatchResult:
    """并发执行全批报关资料识别（每个报关文件 1 次主调用，按 max_concurrency 并发）。"""
    started = time.monotonic()
    policy_obj = policy or load_policy()
    prompt_text = load_declaration_prompt()
    reask_limit = int(policy_obj.get("reask_max_attempts", 2))
    decl_timeout = (policy_obj.get("stages") or {}).get("declaration", {}).get("timeout_seconds", 180)
    reask_timeout = (policy_obj.get("stages") or {}).get("reask", {}).get("timeout_seconds", 180)
    ctrl = controller or DegradationController(
        WaitPolicy(
            first_pass_seconds=float(decl_timeout),
            reask_seconds=float(reask_timeout),
            max_attempts=reask_limit,
        )
    )

    if not declarations:
        return DeclarationBatchResult(
            documents=(),
            declarations=(),
            notices=(),
            provider_calls=0,
            elapsed_seconds=0.0,
        )

    sha_map: dict[str, list[str]] = {}
    unique_docs: list[DocumentFacts] = []
    seen_sha: set[str] = set()
    for doc in declarations:
        sha = _effective_doc_sha(doc)
        sha_map.setdefault(sha, []).append(doc.source_name)
        if sha not in seen_sha:
            seen_sha.add(sha)
            unique_docs.append(doc)
    duplicate_sha_sources = tuple(
        (sha, tuple(names)) for sha, names in sha_map.items() if len(names) > 1
    )

    service: AITextService = (
        ai_service
        if replay_log is None or isinstance(ai_service, RecordingAIService)
        else RecordingAIService(ai_service, replay_log)
    )

    workers = max(1, min(len(unique_docs), int(max_concurrency or policy_obj.get("max_concurrency", 8))))

    def _run_one(doc: DocumentFacts) -> DeclarationDocumentResult:
        return recognize_declaration(
            doc,
            service,
            descriptor=descriptor,
            policy=policy_obj,
            controller=ctrl,
            replay_log=None,  # 外层已包装 RecordingAIService
            prompt_text=prompt_text,
        )

    if workers > 1:
        with ThreadPoolExecutor(max_workers=workers) as executor:
            doc_results = tuple(executor.map(_run_one, unique_docs))
    else:
        doc_results = tuple(_run_one(doc) for doc in unique_docs)

    all_decls = tuple(decl for res in doc_results for decl in res.declarations)
    all_notices = tuple(n for res in doc_results for n in res.notices)
    total_calls = sum(res.provider_calls for res in doc_results)

    return DeclarationBatchResult(
        documents=doc_results,
        declarations=all_decls,
        notices=all_notices,
        provider_calls=total_calls,
        elapsed_seconds=time.monotonic() - started,
        duplicate_sha_sources=duplicate_sha_sources,
    )
