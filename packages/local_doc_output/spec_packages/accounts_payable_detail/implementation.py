"""Append-only payable package using the common snapshot/candidate transaction."""
from __future__ import annotations
import copy
import io
import json
import unicodedata
import hashlib
import shutil
from dataclasses import replace
from datetime import datetime
from zoneinfo import ZoneInfo
from concurrent.futures import ThreadPoolExecutor
from decimal import Decimal, InvalidOperation
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from local_doc_output.ai_structuring import StructuredResultError, structure_business_input
from local_doc_output.source_materials import AIImageMaterial, AITextMaterial
from local_doc_output.phase_b.canonical_json import parse_canonical_json_bytes
from local_doc_output.phase_b.email_materials import email_identity, parse_email
from local_doc_output.phase_b.errors import PhaseBError
from local_doc_output.phase_b.runtime import CandidateArtifact, PackageExecutionResult
from local_doc_output.phase_b.user_notices import notice, report as notice_report, source_location
from local_doc_output.phase_b.workspaces import atomic_write_json, ensure_contained, read_stable_json
from .business import (
    FIELDS,
    HEADERS,
    OUTPUT_NAME,
    PayableUserError,
    STATE_SCHEMA,
    flag_rows,
    apply_stated_totals,
    note_pallet_fee,
    identity,
    normalized_row, is_service_fee, normalize_date_key, resolve_payment_time,
    row_description,
    text,
)
from .field_review import PayableFieldReview, PayableNumberResolution, issue_list
from .field_issues import REVIEW_ISSUE_FIELDS, apply_field_issues
from . import corrections
from .prompts import MAIL_RULES_FILE, PAYMENT_ROW_RULES_FILE, build_mail_request
from .remark_sources import ATTACHMENT_TEXT_KINDS, RemarkSources
from .requesters import directory_from_snapshots, match_requester, sender_addresses
from .workbook import CRITICAL_TYPO_FIELDS, FORMAL_RECOVERY_HINT, append_rows, read_rows, render_workbook, _last_nonempty_row, load_preserved_book
from .history import extend_mapping, merge_transferred_shared
from .pipeline import (
    CHECKPOINT_SCHEMA,
    _result as checkpoint_result,
    invoke_stage,
    process_email,
    source_correction,
)
from .notices import build_records, summary_report, DISPOSITION_LABELS, row_label, format_record_detail

FIELD_LABELS = dict(zip(FIELDS, HEADERS))
# 原文复核无改动/增量短答允许在行对象顶层直接给出的项（向后兼容旧写法）。
UNCHANGED_ROW_KEYS = ("general_remarks", "remark_references", "field_issues", "fee_type", "correction")
# 由程序回填、不由原文复核判断的列：请款时间、来源邮箱、邮件标题、请款人按元数据，付款情况由人工。
PROGRAM_FILLED_FIELDS = ("requested_at", "source_mailbox", "email_subject", "requester", "payment_status")
# 按行增量复核 changes 允许改动的行字段集合。
INCREMENTAL_CHANGE_FIELDS = frozenset(
    key for key in FIELDS if key not in PROGRAM_FILLED_FIELDS
) | frozenset({
    "payment_stage",
    "shipment",
    "business_voucher",
    "account_status",
    "conflicting_fields",
    "other_accounts",
    "amount_components",
    "fee_type",
})


def nfc_normalize(value):
    """递归归一化全部字符串为 NFC，避免写入稳定 JSON 时触发 NON_NFC_STRING。"""
    if isinstance(value, str):
        return unicodedata.normalize("NFC", value)
    if isinstance(value, list):
        return [nfc_normalize(item) for item in value]
    if isinstance(value, tuple):
        return tuple(nfc_normalize(item) for item in value)
    if isinstance(value, dict):
        return {
            (unicodedata.normalize("NFC", key) if isinstance(key, str) else key): nfc_normalize(item)
            for key, item in value.items()
        }
    return value


def _append_field_issue_remark(row):
    """Use current issue scope for a short cell label; keep reasons in the notices."""
    fields = {field for issue in row.get("_field_issues", ()) for field in issue["fields"]}
    labels = [label for field, label in FIELD_LABELS.items() if field in REVIEW_ISSUE_FIELDS and field in fields]
    if labels:
        row["remarks"] = "；".join(filter(None, (row["remarks"], "、".join(labels) + "待核对")))


def empty_state():
    return {"schema_version": STATE_SCHEMA, "emails": {}, "history_files": [], "row_traces": []}


def validate_state(value):
    if (
        not isinstance(value, dict)
        or value.get("schema_version") != STATE_SCHEMA
        or not isinstance(value.get("emails"), dict)
        or not isinstance(value.get("history_files"), list)
        or not isinstance(value.get("row_traces"), list)
    ):
        raise PayableUserError("应付累计登记缺失或损坏；" + FORMAL_RECOVERY_HINT)
    return value


def visible_identity(row):
    values = {
        k: text(row.get(k))
        for k in ("sales_order", "invoice", "po", "account", "payee", "amount", "currency", "fee_type", "remarks")
    }
    try:
        if values["amount"]:
            values["amount"] = str(Decimal(values["amount"]).normalize())
    except InvalidOperation:
        pass
    return identity(values)


def snapshot_email_identity(snapshot):
    try:
        return email_identity(snapshot.snapshot_path.read_bytes())
    except (LookupError, UnicodeError, ValueError, TypeError) as error:
        # 坏封仍用原始快照身份隔离；不把读取失败登记成已处理。
        return {"sha256": snapshot.sha256, "content_sha256": snapshot.sha256,
                "message_id": "", "identity_error": type(error).__name__}


def plans(snapshots, state):
    seen_batch = set()
    history_seen = set(state["history_files"])
    result = []
    for item in snapshots:
        if item.role == "reference":
            continue
        if item.role == "current_state_import":
            skip = item.sha256 in history_seen
            history_seen.add(item.sha256)
            result.append((item, item.sha256, skip, None))
            continue
        ident = snapshot_email_identity(item)
        key = ident["content_sha256"]
        registered = state["emails"].get(key)
        # 0.1.9无阶段字段的登记已完成；新降级登记允许只补复核。
        complete = registered is not None and registered.get("pipeline_completed", True)
        result.append((item, key, key in seen_batch or complete, ident))
        seen_batch.add(key)
    return result


def cache_path(workspace, snapshot, snapshots, peer_keys=()):
    prompt = Path(__file__).with_name("prompt.txt").read_text(encoding="utf-8")
    key = identity(
        [
            "payable-extraction:v1",
            list(peer_keys),
            snapshot_email_identity(snapshot)["content_sha256"],
            prompt,
            Path(__file__).read_text(encoding="utf-8"),
            Path(__file__).with_name("business.py").read_text(encoding="utf-8"),
            Path(__file__).with_name("pipeline.py").read_text(encoding="utf-8"),
            Path(__file__).with_name("table_reading.py").read_text(encoding="utf-8"),
            Path(__file__).with_name("review_prompt.txt").read_text(encoding="utf-8"),
            Path(__file__).with_name("field_review.py").read_text(encoding="utf-8"),
            Path(__file__).with_name("order_uses.py").read_text(encoding="utf-8"),
            Path(__file__).with_name("field_issues.py").read_text(encoding="utf-8"),
            Path(__file__).with_name("corrections.py").read_text(encoding="utf-8"),
            Path(__file__).with_name("field_review_prompt.txt").read_text(encoding="utf-8"),
            Path(__file__).with_name("number_resolution_prompt.txt").read_text(encoding="utf-8"),
            Path(__file__).with_name(MAIL_RULES_FILE).read_text(encoding="utf-8"),
            Path(__file__).with_name(PAYMENT_ROW_RULES_FILE).read_text(encoding="utf-8"),
            Path(__file__).with_name("prompts.py").read_text(encoding="utf-8"),
            Path(__file__).with_name("remark_sources.py").read_text(encoding="utf-8"),
        ]
    )
    return workspace.root / ".ldos" / "payable_extraction_cache" / (key + ".json")


def cached_result(path, workspace):
    if not path.exists():
        return None
    try:
        value = read_stable_json(path, root=workspace.root)
        if value.get("schema") == CHECKPOINT_SCHEMA:
            return checkpoint_result(value)
        if (value.get("decision") not in {"request", "uncertain", "no_new_request"}
                or not isinstance(value.get("rows"), list) or not isinstance(value.get("issues"), list)):
            return None
        if any(not isinstance(row, dict) or any(not isinstance(row.get(k), str) for k in FIELDS) for row in value["rows"]):
            return None
        # 旧最终缓存仅作为最终结果使用，不补造初识/复核轨迹。
        if not value["rows"] and value["decision"] != "no_new_request":
            return None
        value.setdefault("pipeline_completed", True)
        value.setdefault("pipeline_usable", True)
        return value
    except (KeyError, TypeError, ValueError, OSError, PhaseBError):
        return None


def _material_image(part):
    """等比放大邮件截图和工作簿内嵌图：表格截图字小，原尺寸会读错收款户名。"""
    if part.kind not in {"image", "worksheet_embedded_image"} or part.media_type != "image/png":
        return part.binary
    from PIL import Image

    with Image.open(io.BytesIO(part.binary)) as source:
        if max(source.size) > 1600:
            return part.binary
        target = (source.width * 2, source.height * 2)
        buffer = io.BytesIO()
        source.convert("RGB").resize(target, Image.Resampling.LANCZOS).save(buffer, format="PNG")
        # 16 张图合计不超过服务上限；照片类大图放大后过大时送原图。
        return buffer.getvalue() if buffer.tell() <= 2 * 1024 * 1024 else part.binary


def as_material(snapshot, *, remark_sources=None):
    parts = []
    images = []
    readable = False
    for part in snapshot.content_view.parts:
        if part.kind != "attachment_error" and ((part.text and part.text.strip()) or part.binary is not None):
            readable = True
        if part.text is not None:
            marker = remark_sources.marker(part) if remark_sources is not None else ""
            if marker:
                parts.append(marker)
            parts.append(part.text)
        if part.binary is not None:
            sequence = len(images) + 1
            parts.append(
                f"图像{sequence}；原材料页={part.page_number or '内嵌图片'}；工作表={part.worksheet_name or ''}"
            )
            images.append(
                AIImageMaterial(
                    snapshot.source_name,
                    snapshot.sha256,
                    part.media_type,
                    _material_image(part),
                    part.worksheet_name,
                    sequence,
                )
            )
    if (not parts and not images) or not readable:
        raise PayableUserError(f"邮件 {snapshot.source_name} 未能读取任何可用正文或附件内容，请检查邮件文件是否完整可读后重试")
    return AITextMaterial(snapshot.source_name, "\n\n".join(parts), images=tuple(images))


def _correction_material(key, info, workspace):
    snapshot = info.get("snapshot")
    if snapshot is None:
        path = corrections.archived_path(key, info, workspace)
        if path is None:
            return None
        from types import SimpleNamespace
        from local_doc_output.phase_b.materials import build_content_view
        name = info.get("source_name") or "被引旧邮件"
        view = build_content_view(path, "message/rfc822", source_name=name, isolate_content_errors=True)
        snapshot = SimpleNamespace(source_name=name, sha256=info["sha256"], content_view=view)
    try:
        return as_material(snapshot)
    except PayableUserError:
        return None


def finalize_mail_fields(row, completed, batch_date):
    row['sales_order'] = text(row.get('sales_order')).rstrip(' -_,，')
    row["payment_time"] = resolve_payment_time(row.get("payment_time", ""), requested_at=row.get("requested_at"), today=batch_date)
    if is_service_fee(row.get("fee_type")):
        row["supplier"] = ""
        apply_field_issues(row, [], ("supplier",))
        row["_evidence_warnings"] = [w for w in row.get("_evidence_warnings", ()) if "supplier" not in w["fields"]]
    if (completed is True and not row.get("payment_header") and not row.get("_header_unresolved")
            and not any("payment_header" in issue["fields"] for issue in row.get("_field_issues", ()))):
        row["payment_header"] = "私账"


def email_metadata(data):
    from email.utils import parsedate_to_datetime
    message = parse_email(data)
    mailboxes = sender_addresses(data)
    received = ""
    for value in [str(x).rsplit(";", 1)[-1] for x in message.get_all("Received", [])] + [str(message.get("Date", ""))]:
        try:
            received = normalize_date_key(parsedate_to_datetime(value))
            break
        except (ValueError, TypeError, OverflowError):
            pass
    return nfc_normalize({"email_subject": str(message.get("Subject", "")), "source_mailbox": "; ".join(mailboxes), "requested_at": received})


class PayableFormatRetry:
    def __init__(self, package):
        self.package = package
        self.descriptor = package.descriptor

    def build_ai_request(self, materials):
        original = self.package.build_ai_request(materials)
        return replace(original, prompt=original.prompt + "\n" + getattr(
            self.package, "format_retry_hint",
            "上次返回未通过JSON合同检查，请按相同材料返回完整decision、rows、issues。"))


    def parse_ai_response(self, response):
        return self.package.parse_ai_response(response)


def structure_once_with_format_repair(package, service, materials):
    return invoke_stage(package, service, materials)


class PayableSourceReview:
    """One bounded model review against the same immutable source, never an expected workbook."""

    def __init__(self, package, draft, *, metadata=None, peer_context="", remark_snapshot=None):
        self.package = package
        self.descriptor = package.descriptor
        self.metadata = metadata
        self.peer_context = peer_context
        self.remark_snapshot = remark_snapshot
        self.remark_sources = None if remark_snapshot is None else RemarkSources(
            remark_snapshot.content_view.parts, (metadata or {}).get("email_subject", "")
        )
        claim = draft.get("correction")
        self.review_correction = isinstance(claim, dict) and claim.get("scope") in ("whole_request", "selected_charges")
        multiple_charges = len(draft["rows"]) > 1
        self.draft_fee_types = [text(row.get("fee_type")) for row in draft["rows"]]
        self.invalid_components = {i for i, row in enumerate(draft["rows"]) if row.get("_invalid_components")}
        self.draft_evidence = [
            copy.deepcopy(row.get("_evidence", {})) if isinstance(row.get("_evidence"), dict) else {}
            for row in draft["rows"]
        ]
        self.draft = {
            "decision": draft["decision"],
            "stated_totals": draft.get("stated_totals", []),
            # 全封自由说明可能已按整份账单给出旧费类，独立核费时不沿用。
            "issues": [] if multiple_charges else draft["issues"],
            "rows": [],
        }
        for row, full_evidence in zip(draft["rows"], self.draft_evidence):
            # 程序按元数据或基础档回填的列不送审，免得模型把回填当成改动而放弃短答。
            value = {key: row.get(key, "") for key in FIELDS if key not in PROGRAM_FILLED_FIELDS}
            # 金额冲突时写表留空，但增量复核仍需原文声称值及相应冲突标识。
            if "_stated_amount" in row:
                value["amount"] = row["_stated_amount"]
            for key in (
                "payment_stage",
                "shipment",
                "business_voucher",
                "account_status",
                "conflicting_fields",
                "other_accounts",
                "amount_components",
            ):
                value[key] = copy.deepcopy(row.get(
                    "_" + key,
                    [] if key in {"amount_components", "conflicting_fields", "other_accounts"} else "",
                ))
            # 送审初稿只保留必要定位摘要 source_block，去掉经 text() 字符串化的单引号字典噪音；
            # 完整依据由 self.draft_evidence 保存在内存，供增量合并还原。
            source_block = text(full_evidence.get("source_block"))
            value["evidence"] = {"source_block": source_block} if source_block else {}
            if multiple_charges:
                value.pop("fee_type")
            self.draft["rows"].append(value)

    def build_ai_request(self, materials):
        materials = tuple(materials)
        if self.remark_sources is not None:
            materials = (as_material(self.remark_snapshot, remark_sources=self.remark_sources), *materials[1:])
        draft = "PAYABLE_DRAFT_JSON\n" + json.dumps(self.draft, ensure_ascii=False) + "\nEND_PAYABLE_DRAFT"
        if self.review_correction:
            draft += "\n初识发现更正线索。即使 same_rows=true，也须按当前原文独立判断关系，返回顶层 correction，" \
                     "如无更正请明确给出 independent 或 supplement，关系不明用 uncertain。"
        if self.peer_context:
            draft += "\n" + self.peer_context
        return build_mail_request(
            materials, "review_prompt.txt", metadata=self.metadata, context=draft,
            # 2026-11-24 起服务端未指定强度时推理长度约为原来 5 倍（同一留存请求 38→180 秒、复核超时），
            # 指定 high 后回到 62、32 秒且关键字段一致；触顶时仍由阶段重试降为 low。
            full_rows=True, reasoning_effort="high",
        )

    def parse_ai_response(self, response):
        result = self.package.parse_ai_response(
            response, include_field_issues=True, remark_sources=self.remark_sources, unchanged_base=self
        )
        if self.review_correction and result["rows"]:
            claim = source_correction(result)
            if not isinstance(claim, dict) or claim.get("scope") not in (
                "whole_request", "selected_charges", "independent", "supplement", "uncertain"
            ):
                raise ValueError("原文复核缺少对旧请款关系的判断")
        return result

    def expand_unchanged(self, raw):
        """行数与行序不变时按行增量合并（兼容旧 unchanged:true 短答）；结构或行数不符抛 ValueError 触发重答。"""
        rows = raw.get("rows")
        if (not isinstance(rows, list) or len(rows) != len(self.draft["rows"])
                or any(not isinstance(row, dict) for row in rows)):
            raise ValueError("复核短答或增量复核的行数与初稿不符")
        merged = []
        any_changes = False
        top_level_data_fields = INCREMENTAL_CHANGE_FIELDS - {"fee_type", "remarks", "other_accounts"}
        for base, fee_type, draft_ev, short in zip(
            self.draft["rows"], self.draft_fee_types, self.draft_evidence, rows
        ):
            misplaced = sorted(key for key in short if key in top_level_data_fields)
            if misplaced:
                raise ValueError(f"复核增量改动字段必须放在 changes 内：{','.join(misplaced)}")
            changes = short.get("changes")
            if changes is None:
                changes = {}
            elif not isinstance(changes, dict):
                raise ValueError("复核增量 changes 必须是对象")
            short_evidence = short.get("evidence")
            if short_evidence is None:
                short_evidence = {}
            elif not isinstance(short_evidence, dict):
                raise ValueError("复核增量 evidence 必须是对象")
            row = copy.deepcopy(base)
            # 多行初稿送审时不带费用类型；未改时沿用初识的费用类型，不留空。
            row.setdefault("fee_type", fee_type)
            evidence = copy.deepcopy(draft_ev)
            changed_fields = set()
            for key in ("general_remarks", "remark_references", "field_issues", "correction", "other_accounts"):
                if key in short:
                    row[key] = copy.deepcopy(short[key])
            if "fee_type" in short and "fee_type" not in changes:
                if text(short["fee_type"]) != text(row.get("fee_type")):
                    changed_fields.add("fee_type")
                row["fee_type"] = short["fee_type"]
            for key, val in changes.items():
                if key in INCREMENTAL_CHANGE_FIELDS:
                    row[key] = copy.deepcopy(val)
                    changed_fields.add(key)
            # 短答错键会让备选账户在标准化时丢失；完整列表（含显式清空）才替换已有候选。
            others = row.get("other_accounts")
            if base.get("other_accounts") and not (isinstance(others, list) and all(
                isinstance(item, dict) and {"account", "payee", "bank"} <= item.keys() for item in others
            )):
                row["other_accounts"] = copy.deepcopy(base["other_accounts"])
                changed_fields.discard("other_accounts")
            # 空列表与原有组成全部无效不同。短答没有补充明细时，保留后者的待核状态。
            if len(merged) in self.invalid_components and not row.get("amount_components"):
                row["_invalid_components"] = True
            if changed_fields:
                any_changes = True
            # 被改动字段若本次未提供有效新依据（空串或空字典/空列表均视作未给），移除初稿旧依据，避免新值配旧摘录。
            def _has_evidence(item):
                if item is None:
                    return False
                if isinstance(item, (dict, list)):
                    return bool(item)
                return bool(text(item))
            for field in changed_fields:
                if not _has_evidence(short_evidence.get(field)):
                    evidence.pop(field, None)
            for key, val in short_evidence.items():
                if _has_evidence(val):
                    evidence[str(key)] = copy.deepcopy(val)
            row["evidence"] = evidence
            merged.append(row)
        decision = raw.get("decision") if raw.get("decision") is not None else self.draft["decision"]
        has_explicit_changes = any(bool(short.get("changes")) for short in rows)
        review_unchanged = (raw.get("unchanged") is True and not has_explicit_changes) or not any_changes
        return {
            **raw,
            "decision": decision,
            "rows": merged,
            "stated_totals": raw.get("stated_totals", self.draft["stated_totals"]),
            "review_same_rows": True,
            "review_unchanged": review_unchanged,
        }


def _loc(file_name, region=""):
    clean_file = text(file_name) or "请款资料"
    clean_region = text(region)
    return source_location(clean_file, **({"region": clean_region} if clean_region else {}))


def _build_user_notices(entries, source):
    # 旧包内调用仍返回通用报告；落表路径使用同一records及实际辅助表名。
    return summary_report(build_records(entries, source), source.get("notices_sheet_name", "提示明细"))


class AccountsPayablePackage:
    def __init__(self, descriptor):
        self.descriptor = descriptor

    def describe_failure(self, error):
        return str(error) if isinstance(error, PayableUserError) else None

    def build_ai_request(self, materials):
        # 用户授权验证初次识别采用 low 推理强度提速与质量；原文复核、字段核验与分歧核对保持 high。
        return build_mail_request(materials, "prompt.txt", full_rows=True, reasoning_effort="low")

    def parse_ai_response(self, response, *, include_field_issues=False, remark_sources=None, unchanged_base=None):
        content = response.content.strip()
        start = content.find("{")
        if start < 0:
            raise ValueError("模型未返回请款JSON")
        raw, _ = json.JSONDecoder().raw_decode(content[start:])
        if unchanged_base is not None and isinstance(raw, dict) and (raw.get("same_rows") is True or raw.get("unchanged") is True):
            raw = unchanged_base.expand_unchanged(raw)
        if raw.get("decision") not in {"request", "no_new_request", "uncertain"} or not isinstance(raw.get("rows"), list):
            raise ValueError("请款识别结构不完整")
        if raw["decision"] == "no_new_request" and raw["rows"]:
            raise ValueError("无新请款与非空明细冲突")
        original_rows = raw["rows"]
        # 只有单号或无关占位键时不是付款行。键存在但值缺失仍按 AP-10/11 留空并提示。
        payment_fields = {"amount", "amount_components", "account", "payee", "supplier", "payment_header",
                          "fee_type", "payment_time", "remarks", "general_remarks", "remark_references"}
        if any(not isinstance(row, dict) or payment_fields.isdisjoint(row) for row in original_rows):
            raise ValueError("请款行缺少全部付款字段，请按原件重新提取")
        raw["rows"] = [
            remark_sources.normalize(row)
            if remark_sources is not None and isinstance(row, dict) else normalized_row(row)
            for row in original_rows
        ]
        if include_field_issues:
            if len(original_rows) == 1 and raw.get("correction") in (None, {}):
                claim = original_rows[0].get("correction")
                if isinstance(claim, dict):
                    raw["rows"][0]["_source_correction"] = claim
            # 只绑定同一次JSON的原始行和标准化行，不配对初识与复核的行。
            for original, row in zip(original_rows, raw["rows"]):
                apply_field_issues(row, original.get("field_issues"), REVIEW_ISSUE_FIELDS)
        raw["issues"] = [text(x) for x in issue_list(raw.get("issues"))]
        raw["issues"].extend(row["_amount_issue"] for row in raw["rows"] if row.get("_amount_issue"))
        if remark_sources is not None:
            raw["remarks_source_checked"] = all(remark_sources.uses_contract(row) for row in original_rows)
        return nfc_normalize(raw)

    def prepare_current_state(self, *, state_bytes, material_snapshots, workspace):
        state = empty_state() if state_bytes is None else validate_state(parse_canonical_json_bytes(state_bytes))
        output = workspace.formal_output_current / OUTPUT_NAME
        if state_bytes is not None and not output.exists():
            raise PayableUserError("当前应付明细表缺失；请先在“结果 → 历史版本与恢复”恢复保存后的完整备份，然后重新处理")
        if state_bytes is None and output.exists():
            raise PayableUserError("应付累计登记缺失；" + FORMAL_RECOVERY_HINT)
        return state

    def required_material_content(self, *, material_snapshots, state_bytes, workspace):
        state = self.prepare_current_state(state_bytes=state_bytes, material_snapshots=material_snapshots, workspace=workspace)
        required = set()
        planned = plans(material_snapshots, state)
        infos = corrections.catalog(planned, state)
        for item, key, skip, _ in planned:
            if skip or item.role != "update_input":
                continue
            if snapshot_email_identity(item).get("identity_error"):
                # 身份读取已证实无法解码，交execute逐封报告，不让共用内容准备整批抛错。
                continue
            peers = corrections.locate(key, infos) if key in infos else []
            cached = cached_result(cache_path(workspace, item, material_snapshots, peers), workspace)
            if cached is None or not cached.get("pipeline_completed", False):
                required.add((item.material_id, item.source_name))
                if len(peers) == 1 and (other := infos[peers[0]].get("snapshot")) is not None:
                    required.add((other.material_id, other.source_name))
        required.update((item.material_id, item.source_name) for item in material_snapshots
                        if item.role == "reference" and item.snapshot_path.suffix.lower() == ".xls")
        return frozenset(required)

    def _current_rows(self, output, state, service=None, *, report_existing_layout_issues=True):
        if not output.exists():
            return [], None
        mapping = state.get("layout")
        if mapping:
            book = load_workbook(output, data_only=False)
            try:
                mapping = extend_mapping(mapping, _last_nonempty_row(book.worksheets[0]))
                # 人工换列后不能继续使用旧坐标。重新回读/识别，旧值不改。
                for binding in mapping.get("columns", {}).values():
                    if text(book.worksheets[0][binding["header_ref"]].value) != text(binding.get("quote")):
                        mapping = None
                        break
            finally:
                book.close()
            if mapping and mapping.get("incomplete") and service is not None:
                mapping = None
        try:
            rows, meta = read_rows(output, strict=True, return_meta=True, mapping=mapping,
                                   descriptor=self.descriptor, service=service)
            if mapping and not report_existing_layout_issues:
                # Saved layout issues already have notices. Keep newly discovered issues
                # and leave the mapping persisted with its original evidence.
                existing_issues = set(mapping.get("issues", ()))
                meta["issues"] = [message for message in meta["issues"] if message not in existing_issues]
            return rows, meta
        except Exception as error:
            from local_doc_output.extraction.reask import is_cancel
            if is_cancel(error):
                raise
            rows, meta = read_rows(output, return_meta=True)
            meta["issues"].append("当前表布局复核未完成（" + type(error).__name__ + "），原值保留，无法充分查重。")
            return rows, meta

    def execute(self, context):
        state = copy.deepcopy(context.current_state or empty_state())
        validate_state(state)
        planned = plans(context.material_snapshots, state)
        if not planned:
            raise PayableUserError("未检测到请款邮件或历史应付明细表；请在“项目与材料”放入请款邮件（.eml）或历史应付明细导入表（.xlsx）后运行。")
        batch_date = datetime.now(ZoneInfo("Asia/Taipei")).date()
        requesters = directory_from_snapshots(context.material_snapshots)
        service = context.services.services.get("ai.text.generate")
        output = context.workspace.formal_output_current / OUTPUT_NAME
        current, base_meta = self._current_rows(
            output, state, service, report_existing_layout_issues=any(not skip for _, _, skip, _ in planned)
        )
        if base_meta is not None:
            base_meta["append_floor"] = state.get("append_floor", 0)
        traces = {visible_identity(row): row for row in state["row_traces"]}
        historical = [
            {**{k: v for k, v in traces.get(visible_identity(row), {}).items() if k != "_shared_group"}, **row}
            for row in current
        ]
        # 只有追踪身份仍一致才沿用模型给出的阶段/批次；不覆盖用户现值。
        base = None
        if output.exists():
            base = context.candidate_directory / "_payable_base.xlsx"
            shutil.copyfile(output, base)
        changed = [item for item, _, skip, _ in planned if not skip and item.role == "update_input"]
        infos = corrections.catalog(planned, state)

        def extract(item):
            key = snapshot_email_identity(item)["content_sha256"]
            peers = corrections.locate(key, infos) if key in infos else []
            path = cache_path(context.workspace, item, context.material_snapshots, peers)
            value = cached_result(path, context.workspace)
            ident = snapshot_email_identity(item)
            if ident.get("identity_error"):
                return (item.material_id, item.source_name), {"decision": "uncertain", "rows": [], "issues": [],
                    "pipeline_usable": False, "pipeline_completed": False,
                    "pipeline_warnings": [{"title": "邮件内容未能读取", "level": "important",
                        "message": "本封邮件的编码或内容未能读取，未登记为完成；请从邮件程序重新导出后执行。"}]}
            metadata = email_metadata(item.snapshot_path.read_bytes())
            errors = [part.text for part in item.content_view.parts if part.kind == "attachment_error" and part.text]
            checkpoint = (value or {}).get("stage_checkpoint") or state["emails"].get(key, {}).get("stage_checkpoint")
            if value is None or not value.get("pipeline_completed", False):
                peer_materials = ()
                peer_context = ""
                if len(peers) == 1:
                    old_key = peers[0]
                    old = infos[old_key]
                    related = _correction_material(old_key, old, context.workspace)
                    if related is not None:
                        old["peer_source_text"] = related.content
                    old_rows = [{field: r.get(field) for field in ("sales_order", "po", "invoice", "fee_type",
                                 "amount", "currency", "_field_issues")} for r in state["row_traces"] if r.get("_origin") == old_key]
                    if old_rows:
                        peer_context = "以往识别的候选与疑点（不能作原件证据）：" + json.dumps(old_rows, ensure_ascii=False)
                    evidence = ("以下是被引用旧版，仅用于核实更正关系、收费范围和单号角色；不可计入本封付款金额。"
                        + "\n旧邮件标题：" + text(old.get("email_subject")) + "\n旧 Message-ID：" + text(old.get("message_id"))
                        + "\n" + (related.content if related else corrections.old_body(old_key, infos, context.workspace)))
                    peer_name = old.get("source_name") or "被引旧邮件"
                    peer_images = related.images if related else ()
                    if peer_name == item.source_name:
                        evidence = f"被引旧版原文件名：{peer_name}\n" + evidence
                        peer_name = "旧版-" + old_key[:12] + ".eml"
                        peer_images = tuple(replace(image, source_name=peer_name) for image in peer_images)
                    peer_materials = (AITextMaterial(peer_name, evidence, images=peer_images),)
                if checkpoint and (source := checkpoint.get("source")) and "remarks_source_checked" not in source:
                    # Preserve the initial reading. Recreate downstream row indexes
                    # using the source stage that binds the new remark contract.
                    checkpoint = {**checkpoint, "source": None, "fields": None, "number": None,
                                  "next_stage": "source", "completed": False}
                    checkpoint.pop("pending_failure", None)
                def persist(checkpoint):
                    path.parent.mkdir(parents=True, exist_ok=True)
                    ensure_contained(context.workspace.root, path.parent, must_exist=True)
                    atomic_write_json(path, nfc_normalize(checkpoint), root=context.workspace.root)
                def review_factory(package, draft):
                    return PayableSourceReview(package, draft, metadata=metadata, peer_context=peer_context,
                                               remark_snapshot=item)
                value = process_email(self, service, lambda: (as_material(item),), metadata,
                                      checkpoint=checkpoint, persist=persist, attachment_errors=errors,
                                      source_review_factory=review_factory, peer_materials=peer_materials,
                                      peer_context=peer_context, parallel_review=concurrency > 1,
                                      table_sources=None if peers else RemarkSources(item.content_view.parts, metadata['email_subject']))
            value = nfc_normalize(copy.deepcopy(value))
            value["email_subject"] = metadata["email_subject"]
            data = item.snapshot_path.read_bytes()
            requester, requester_issue = match_requester(data, requesters)
            for index, row in enumerate(value["rows"]):
                row.update(metadata)
                finalize_mail_fields(row, value.get("pipeline_completed"), batch_date)
                row["requester"] = requester
                row["_origin"] = key
                row["_origin_kind"] = "email"
                row["_origin_index"] = index
            apply_stated_totals(value, metadata["email_subject"], (
                part.text for part in item.content_view.parts if part.kind in ATTACHMENT_TEXT_KINDS and part.text
            ))
            for row in value["rows"]:
                note_pallet_fee(row)
            if value["rows"] and requester_issue:
                value["issues"].append(requester_issue)
            value["attachment_errors"] = list(dict.fromkeys(list(value.get("attachment_errors", [])) + errors))
            return (item.material_id, item.source_name), value

        concurrency = max(1, int(context.services.services.get("run.model_concurrency", 1)))
        with ThreadPoolExecutor(max_workers=min(concurrency, len(changed) or 1)) as pool:
            def isolated_extract(item):
                try:
                    return extract(item)
                except Exception as error:
                    from local_doc_output.extraction.reask import is_cancel
                    if is_cancel(error):
                        raise
                    return (item.material_id, item.source_name), {"decision": "uncertain", "rows": [], "issues": [],
                        "pipeline_usable": False, "pipeline_completed": False,
                        "pipeline_warnings": [{"title": "邮件未完成", "level": "important", "error_type": type(error).__name__,
                            "message": "本封邮件处理未完成，未登记为完成；已完成阶段缓存保留，请核对后重新执行。"}]}
            extracted = dict(pool.map(isolated_extract, changed))
        proposals, dispositions, issues, attachment_errors, history_missing, pipeline_warnings, map_warnings = [], [], [], [], [], [], []
        history_updates = []
        review_results = []
        useful = bool(output.exists())
        if base_meta:
            map_warnings.extend({"source_name": output.name, "message": message, "is_history": True} for message in base_meta.get("issues", []))
        for item, key, skip, ident in planned:
            if skip:
                dispositions.append({"source_name": item.source_name, "disposition": "skipped", "reason": "相同邮件或历史文件已处理/本批重复"})
                # 本批重复副本本身不提供可用结果；首份成功或已有正式表才算可用。
                continue
            if item.role == "current_state_import":
                try:
                    rows, meta = read_rows(item.snapshot_path, return_meta=True, descriptor=self.descriptor, service=service)
                except Exception as error:
                    from local_doc_output.extraction.reask import is_cancel
                    if is_cancel(error):
                        raise
                    # 原件仍保留；布局请求失败可采用仅原格保留的未知比较视图。
                    try:
                        rows, meta = read_rows(item.snapshot_path, return_meta=True)
                        meta["issues"].append("历史布局识别未完成（" + type(error).__name__ + "）；原表保留，本次无法充分查重。")
                    except Exception:
                        dispositions.append({"source_name": item.source_name, "disposition": "failed", "reason": "历史工作簿未能读取，原件保留；请核对文件后重新执行。"})
                        continue
                is_base = base is None
                if is_base:
                    try:
                        check = load_preserved_book(item.snapshot_path)
                        check.close()
                    except PayableUserError as error:
                        dispositions.append({"source_name": item.source_name, "disposition": "failed", "reason": str(error)})
                        continue
                useful = True
                if is_base:
                    base = context.candidate_directory / "_payable_base.xlsx"
                    shutil.copyfile(item.snapshot_path, base)
                    base_meta = meta
                by_row = {row["_excel_row"]: row for row in rows}
                for group in meta["groups"]:
                    members = [copy.deepcopy(by_row[number]) for number in group if number in by_row]
                    if not members:
                        continue
                    representative = copy.deepcopy(members[0])
                    proposal = {"id": identity([key, group]), "row": representative, "group_rows": members,
                        "source_name": item.source_name, "origin": key, "is_history": True,
                        "base_history": is_base, "source_rows": list(group), "history_path": str(item.snapshot_path),
                        "history_meta": meta}
                    for row in members:
                        row["_source_excel_row"] = row["_excel_row"]
                        row["_origin"] = key
                        row["_origin_kind"] = "history"
                    proposal["shared_amounts"] = [value for value in meta.get("shared_amounts", []) if set(value["rows"]) & set(group)]
                    proposals.append(proposal)
                history_missing.append({"source_name": item.source_name, "missing_headers": list(meta.get("missing_headers", []))})
                map_warnings.extend({"source_name": item.source_name, "message": message, "is_history": True} for message in meta.get("issues", []))
                history_updates.append(key)
                dispositions.append({"source_name": item.source_name, "disposition": "history", "rows": len(rows), "origin": key})
                continue
            result = extracted[(item.material_id, item.source_name)]
            registered = state["emails"].get(key)
            already_saved = bool(registered and registered.get("saved", True))
            checkpoint = result.get("stage_checkpoint") or {}
            reviewed = checkpoint.get("source") or {}
            issues.extend({"source_name": item.source_name, "reason": text(value)}
                          for value in result.get("issues", []))
            attachment_errors.extend({"source_name": item.source_name, "reason": text(value)} for value in result.get("attachment_errors", []) if text(value))
            pipeline_warnings.extend({**value, "source_name": item.source_name} for value in result.get("pipeline_warnings", []))
            if result.get("pipeline_usable", bool(result["rows"]) or result["decision"] == "no_new_request"):
                useful = True
                updated = {**ident, "source_name": item.source_name, "email_subject": result.get("email_subject", ""), "decision": result["decision"],
                    "saved": already_saved, "pipeline_completed": result.get("pipeline_completed", True),
                    "next_stage": result.get("next_stage", "done")}
                if key in infos:
                    claim = corrections.bound_claim(source_correction(reviewed), infos[key])
                    details = corrections.persistent_info(infos[key], claim)
                    updated.update(details)
                    infos[key].update(details)
                    if updated["next_stage"] == "source" and not updated["pipeline_completed"] and not reviewed:
                        initial = (checkpoint.get("draft") or {}).get("correction")
                        infos[key]["awaiting_source_review"] = True
                        infos[key]["pending_source_claim"] = corrections.bound_claim(initial, infos[key], initial=True)
                if not updated["pipeline_completed"]:
                    updated["stage_checkpoint"] = nfc_normalize(result["stage_checkpoint"])
                state["emails"][key] = updated
                for row in result["rows"]:
                    row.pop("_source_correction", None)
                if already_saved:
                    infos[key]["unchanged_saved_number_review"] = corrections.unchanged_saved_number_review(registered, result)
                    review_results.append({"source_name": item.source_name, "result": result})
                    disposition = "review_only" if updated["pipeline_completed"] else "review_pending"
                else:
                    for index, row in enumerate(result["rows"]):
                        proposals.append({"id": identity([key, index, row]), "row": row,
                                          "source_name": item.source_name, "origin": key})
                    disposition = result["decision"] if updated["pipeline_completed"] else "review_pending"
            else:
                disposition = "failed"
            dispositions.append({"source_name": item.source_name, "origin": key, "disposition": disposition, "rows": len(result["rows"]),
                                 "reason": "；".join(text(value) for value in result.get("issues", [])) if disposition == "no_new_request" else "",
                                 "email_subject": result.get("email_subject") or (result["rows"][0].get("email_subject", "") if result["rows"] else "")})
        if not useful:
            reasons = "；".join(value["source_name"] + "：" + value.get("reason", "未取得可用结果")
                                for value in dispositions if value.get("disposition") == "failed")
            raise PayableUserError("本次全部输入均未取得可用结果，原件和已完成阶段缓存保留；请核对未完成输入后重新执行。" + reasons)
        effects, pending_corrections = corrections.apply_corrections(proposals, infos, state, current, pipeline_warnings,
            context.workspace, {key for item, key, skip, ident in planned if not skip and ident is not None},
            original_material=_correction_material)
        for item in proposals:
            if not item.get("is_history"):
                _append_field_issue_remark(item["row"])
        for disp in dispositions:
            if disp.get("origin") in effects:
                disp["correction_effect"] = effects[disp["origin"]]
        state["_selection"] = {"entries": proposals, "issues": issues, "dispositions": dispositions,
            "attachment_errors": attachment_errors, "history_missing": history_missing,
            "pipeline_warnings": pipeline_warnings, "map_warnings": map_warnings, "review_results": review_results,
            "pending_corrections": sorted(pending_corrections),
            "history_updates": history_updates, "historical": historical,
            "base_name": base.name if base else None, "base_sha256": hashlib.sha256(base.read_bytes()).hexdigest() if base else None,
            "base_meta": base_meta, "owned_sheet": state.get("notices_sheet_name"),
            "batch": datetime.now(ZoneInfo("Asia/Taipei")).isoformat(timespec="seconds"),
            "has_requester_file": any(item.material_id == "requester_directory" for item in context.material_snapshots)}
        result = self._result(context.candidate_directory, state, proposals, base=base)
        return replace(
            result,
            state_value=nfc_normalize(result.state_value),
            user_summary=nfc_normalize(result.user_summary),
            user_detail=nfc_normalize(result.user_detail),
            machine_diagnostics=nfc_normalize(result.machine_diagnostics),
        )

    def _result(self, directory, state, entries, *, base=None, decisions=None):
        pending = state["_selection"]
        path = directory / OUTPUT_NAME
        attempted_history = {item["origin"] for item in entries if item.get("is_history") and not item.get("base_history")}
        rendered = render_workbook(path, entries, base=base, base_meta=pending.get("base_meta"),
            all_entries=pending["entries"], source=pending, owned_sheet=pending.get("owned_sheet"),
            batch=pending["batch"], historical=pending.get("historical", []))
        entries[:] = rendered["entries"]
        # 预览/确认均只登记实际迁入成功的历史；主动排除不等同迁入失败。
        accepted_origins = {item["origin"] for item in entries if item.get("is_history")}
        rejected_origins = attempted_history - accepted_origins
        pending["history_updates"] = [key for key in pending["history_updates"] if key not in rejected_origins]
        if decisions is None:
            pending["entries"] = entries
        state["notices_sheet_name"] = rendered["notices_sheet_name"]
        state["append_floor"] = rendered["append_floor"]
        original_mapping = copy.deepcopy(
            rendered.get("base_mapping") or (pending.get("base_meta") or {}).get("mapping", {})
        )
        header = rendered["header_row"]
        col_bindings = {field: {"column": col,
            "header_ref": f"{get_column_letter(col)}{header}",
            "quote": rendered["column_headers"][field]} for field, col in rendered["columns"].items()}
        for field, col in (rendered.get("extra_columns") or {}).items():
            old_info = original_mapping.get("columns", {}).get(field)
            if isinstance(old_info, dict):
                col_bindings[field] = {**old_info, "column": col, "header_ref": f"{get_column_letter(col)}{header}"}
        original_mapping.update(header_row=header, columns=col_bindings)
        original_mapping.setdefault("data_ranges", [])
        for item in entries:
            if not item.get("base_history") and item.get("_excel_rows"):
                original_mapping["data_ranges"].append([min(item["_excel_rows"]), max(item["_excel_rows"])])
        selected_ids = {item["id"] for item in entries}
        excluded_rows = {row for item in pending["entries"]
                         if item.get("base_history") and item["id"] not in selected_ids
                         for row in item.get("source_rows", [])}
        original_mapping["shared"] = merge_transferred_shared(
            original_mapping.get("shared", []), entries, excluded_rows=excluded_rows,
            invalidated_anchors=rendered.get("invalidated_shared_anchors", []))
        merged_amount_ranges = [
            [int(pair[0]), int(pair[1])]
            for pair in original_mapping.get("amount_merge_ranges", ())
            if isinstance(pair, (list, tuple)) and len(pair) == 2
            and not (set(range(int(pair[0]), int(pair[1]) + 1)) & excluded_rows)
        ]
        seen_amount_ranges = {tuple(pair) for pair in merged_amount_ranges}
        visited_amount_transfers = set()
        for item in entries:
            if not item.get("is_history") or item.get("base_history"):
                continue
            transfer = item.get("_history_transfer") or {}
            row_map = {int(s): int(t) for s, t in transfer.get("source_row_map", {}).items()}
            if not row_map:
                continue
            origin = (item.get("origin") or item.get("history_path"), tuple(sorted(row_map.items())))
            if origin in visited_amount_transfers:
                continue
            visited_amount_transfers.add(origin)
            for pair in item.get("history_meta", {}).get("mapping", {}).get("amount_merge_ranges", ()):
                if isinstance(pair, (list, tuple)) and len(pair) == 2:
                    r0, r1 = int(pair[0]), int(pair[1])
                    if r0 in row_map and r1 in row_map:
                        mapped = [row_map[r0], row_map[r1]]
                        if tuple(mapped) not in seen_amount_ranges:
                            seen_amount_ranges.add(tuple(mapped))
                            merged_amount_ranges.append(mapped)
        original_mapping["amount_merge_ranges"] = sorted(merged_amount_ranges)
        for item in entries:
            item.pop("_history_transfer", None)
        original_mapping.setdefault("excluded_ranges", [])
        original_mapping.setdefault("issues", [])
        state["layout"] = original_mapping
        records = rendered["records"]
        physical_rows = len({r for item in entries for r in item.get("_excel_rows", ())})
        email_dispositions = [value for value in pending["dispositions"] if value.get("disposition") != "history"]
        new_mails = len({value.get("origin", value["id"]) for value in entries if not value.get("is_history") and not value.get("replacement")})
        updates = sum(bool(value.get("replacement")) for value in entries)
        overview = (f"本次 {len(email_dispositions)} 封/份：新增请款 {new_mails} 封；可输出 {len(entries)} 项，"
                    f"占主表 {physical_rows} 行；无新增 {sum(value.get('disposition')=='no_new_request' for value in email_dispositions)} 封，"
                    f"已处理跳过 {sum(value.get('disposition')=='skipped' for value in email_dispositions)} 份，"
                    f"未完成 {sum(value.get('disposition') in {'failed','review_pending'} for value in email_dispositions)} 封。")
        if updates:
            overview += f"按更新邮件原位更正 {updates} 行。"
        notice_value = summary_report(records, rendered["notices_sheet_name"], overview)
        detail_lines = [overview, "合并的一组算一项；重复和疑似重复的行用本批同色系的深色标出，保存后保留。只处理第一张工作表；用户自己添加的内容会保留。"]
        for item in entries:
            positions = item.get("_excel_rows", [])
            detail_lines.append(row_label(positions) + "｜" + item["source_name"] + "｜" + row_description(item["row"]))
            if item.get("is_history"):
                detail_lines.append(f"  原表{item['history_meta']['sheet_title']}第{item['source_rows'][0]}—{item['source_rows'][-1]}行；{len(item['source_rows'])}行作为一组选择。")
            detail_lines.extend("  " + match["matched"] + "：" + match["reason"] for match in item.get("matches", []))
            for total in item.get("shared_amounts", []):
                detail_lines.append(f"  共享金额原锚点 {total['anchor']}：{total['amount'] or '未知'}，全组只计一次；逐行归属以提示为准。")
        for item in pending.get("issues", []):
            detail_lines.append("识别过程：" + item["source_name"] + "：" + item["reason"])
        for record in records:
            detail_lines.append(format_record_detail(record))
        for review in pending.get("review_results", []):
            detail_lines.append("已保存邮件补复核结果（未追加/覆盖）｜" + review["source_name"])
            for index, row in enumerate(review["result"]["rows"], 1):
                detail_lines.append(f"  复核第{index}条：" + "；".join(f"{FIELD_LABELS[key]}={text(row.get(key))}" for key in FIELDS))
        for value in pending["dispositions"]:
            detail_lines.append("材料：" + value["source_name"] + "；" +
                                (value.get("correction_effect") or DISPOSITION_LABELS.get(value["disposition"], value["disposition"])))
        if decisions is not None:
            detail_lines.append(f"已选择输出 {len(entries)} 项（占 {physical_rows} 行），未选 {sum(not value['included'] for value in decisions)} 项。")
        detail_lines.append(f"逐条说明见《{rendered['notices_sheet_name']}》；排序/删行后链接可能偏移，请结合来源邮件和定位信息对照。")
        detail = "\n".join(detail_lines)
        report_path = directory / "处理说明.txt"
        report_path.write_text(detail, encoding="utf-8")
        selection = []
        for item in entries:
            reasons = [value["matched"] + "：" + value["reason"] for value in item.get("matches", [])]
            reasons += [value["title"] + "：" + value["message"] for value in records
                        if item["id"] in value.get("entry_ids", [value["entry_id"]]) and value["level"] == "important"]
            description = row_description(item["row"], shared_amounts=item.get("shared_amounts", ()))
            selection.append({"id": item["id"], "description": row_label(item.get("_excel_rows", [])) + "｜" + description,
                "source_name": item["source_name"], "level": item.get("level", ""), "reasons": reasons,
                "physical_row_count": len(item.get("_excel_rows", []))})
        diagnostics = {"row_selection": selection, "source_dispositions": pending["dispositions"],
            "source_issues": [{"source_name": item["source_name"], "reason": item["reason"]}
                              for item in pending["issues"]], "decisions": decisions, "user_notices": notice_value,
            "notice_detail_count": len(records), "notice_summary_count": sum(value["count"] for value in notice_value["items"]),
            "notice_sheet": rendered["notices_sheet_name"], "physical_row_count": physical_rows}
        return PackageExecutionResult((CandidateArtifact("payable_workbook", path), CandidateArtifact("user_detail_report", report_path)),
            state, overview, detail, diagnostics)

    def finalize_selection(self, *, workspace, source_directory, candidate_directory, state_value, included_row_ids):
        state = copy.deepcopy(state_value)
        pending = state["_selection"]
        known = {value["id"] for value in pending["entries"]}
        if len(set(included_row_ids)) != len(included_row_ids) or set(included_row_ids) - known:
            raise PayableUserError("所选条目与本次结果不一致，请重新核对并选择")
        base = source_directory / pending["base_name"] if pending.get("base_name") else None
        if base:
            ensure_contained(source_directory, base, must_exist=True)
            if hashlib.sha256(base.read_bytes()).hexdigest() != pending["base_sha256"]:
                raise PayableUserError("本次处理使用的应付明细表副本已变动，未覆盖已保存的应付明细表。请放弃本次结果后重新处理")
        for item in pending["entries"]:
            if item.get("history_path"):
                history_path = Path(item["history_path"])
                ensure_contained(workspace.root, history_path, must_exist=True)
                if hashlib.sha256(history_path.read_bytes()).hexdigest() != item["origin"]:
                    raise PayableUserError("本次处理使用的历史资料副本已变动，未覆盖已保存的应付明细表。请放弃本次结果后重新处理")
        entries = [value for value in pending["entries"] if value["id"] in included_row_ids]
        decisions = [{"id": value["id"], "included": value["id"] in included_row_ids,
                      "source_name": value["source_name"]} for value in pending["entries"]]
        result = self._result(candidate_directory, state, entries, base=base, decisions=decisions)
        for item in entries:
            replacement = item.get("replacement")
            if replacement:
                for old in state["row_traces"]:
                    if old == replacement.get("trace"):
                        old["_superseded_by"] = item["origin"]
                        break
            for row in item.get("group_rows") or [item["row"]]:
                trace = copy.deepcopy(row)
                if replacement:
                    actual = item["saved_values"]
                    trace["_model_baseline"] = {k: row.get(k) for k in FIELDS
                                                 if not corrections.same_value(k, actual.get(k), row.get(k))}
                    trace.update(actual)
                state["row_traces"].append(trace)
        pending_corrections = set(pending.get("pending_corrections", []))
        for disposition in pending["dispositions"]:
            key = disposition.get("origin")
            if key in state["emails"] and disposition["disposition"] not in {"failed", "skipped", "history"}:
                state["emails"][key]["saved"] = key not in pending_corrections
        state["history_files"] = list(dict.fromkeys(state["history_files"] + pending.get("history_updates", [])))
        state["last_decisions"] = decisions
        state.pop("_selection")
        return replace(
            result,
            state_value=nfc_normalize(state),
            user_summary=nfc_normalize(result.user_summary),
            user_detail=nfc_normalize(result.user_detail),
            machine_diagnostics=nfc_normalize(result.machine_diagnostics),
        )
