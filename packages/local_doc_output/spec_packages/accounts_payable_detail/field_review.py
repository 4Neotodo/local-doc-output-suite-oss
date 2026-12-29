"""有界字段复核：按原文摘录回读，号码角色由模型判断，程序不据依据表达重判。"""
from __future__ import annotations

import copy
import json
import re
import unicodedata
from local_doc_output.source_materials import AITextMaterial, workbook_cell_facts

from .business import text, currency, normalize_payment_header, FIELDS, HEADERS, quoted_currencies, ORDER_PREFIX
from .field_issues import FIELD_ISSUE_FIELDS, apply_field_issues
from .order_uses import OrderUses
from .prompts import build_mail_request
from .remark_sources import _contains_number

FIELD_LABELS = dict(zip(FIELDS, HEADERS))
FIELD_KEYS = ("sales_order", "invoice", "po", "currency", "bank", "branch")
PARTY_KEYS = ("payment_header", "supplier")
REVIEW_KEYS = (*FIELD_KEYS, *PARTY_KEYS)
NUMBER_ROLES = {"sales_order": "own_main_order", "invoice": "own_commercial_invoice", "po": "own_purchase_order"}
BANK_KEYS = ("bank", "branch")
RESOLUTION_KEYS = (*NUMBER_ROLES, *PARTY_KEYS, *BANK_KEYS, "currency")


def _field_issue_context(row, field):
    issues = row.get("_field_issues", [])
    if not isinstance(issues, list):
        return []
    return [
        {key: issue.get(key, "") for key in ("reason", "source", "quote")}
        for issue in issues
        if (isinstance(issue, dict) and isinstance(issue.get("fields"), list)
            and field in issue["fields"])
    ]


def _sales_order_issue_context(row):
    return _field_issue_context(row, "sales_order")


def compact(value):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text(value))).casefold()


def _source_texts(materials, metadata):
    # 只含原件文字和原邮件头，不把提示词、候选值或模型前次回答当来源。
    return tuple(compact(item.content) for item in materials) + tuple(
        compact(metadata.get(key)) for key in ("email_subject", "source_mailbox") if metadata.get(key)
    )


def _order_quote_is_bound(value, proof, source_texts):
    if not isinstance(proof, dict) or not text(proof.get("source")):
        return False
    quote = compact(proof.get("quote"))
    return bool(quote and compact(value) in quote and any(quote in part for part in source_texts))


def contains_order(value, source):
    # 只移除紧贴本次回读值的制单组织，不放宽号尾、发票或外方编号边界。
    return _contains_number(value, re.sub(ORDER_PREFIX + rf"(?={re.escape(value)})", "", source))


def _order_basis_is_bound(value, proof, source_texts, subject, image_count):
    if not value or not isinstance(proof, dict):
        return False
    # The field and confirmed outcome already name the role. Some valid
    # responses repeat it in the proof; an explicit conflicting role matters.
    if text(proof.get("role")) and proof["role"] != NUMBER_ROLES["sales_order"]:
        return False
    quote = text(proof.get("quote"))
    if not contains_order(value, quote) or not text(proof.get("source")):
        return False
    basis = proof.get("role_basis")
    original_subject = compact(subject)
    quoted_text = compact(quote)
    subject_quote = quoted_text in original_subject
    if basis == "internal_pi_subject":
        # A combined excerpt can still contain the complete original Subject.
        # The general readback continues to check the full excerpt separately.
        has_full_subject = bool(original_subject and original_subject in quoted_text)
        return (subject_quote or has_full_subject) and contains_order(value, text(subject))
    if basis == "business_original":
        image_index = proof.get("image_index")
        located_image = type(image_index) is int and 1 <= image_index <= image_count
        return not subject_quote and (located_image or _order_quote_is_bound(value, proof, source_texts))
    return False


def _order_outcomes(item, proof):
    return item.get("sales_order_outcome"), proof.get("sales_order_outcome") if isinstance(proof, dict) else None


def _has_confirmed_order(item, proof):
    outcomes = _order_outcomes(item, proof)
    return "confirmed" in outcomes and "unresolved" not in outcomes


def _confirmed_order_is_bound(item, value, proof, source_texts, subject, image_count):
    return _has_confirmed_order(item, proof) and _order_basis_is_bound(
        value, proof, source_texts, subject, image_count,
    )


def issue_list(value):
    """过程说明 issues 只作记录，不校验表达格式（AGENTS §14）：一段文字当一条，其他非列表当没有。"""
    if isinstance(value, list):
        return value
    return [value] if isinstance(value, str) and value.strip() else []


def _order_tokens(value):
    return frozenset(compact(part) for part in re.split(r"[\s,，、;；/]+", text(value)) if compact(part))


def _fuller_order_reading(readings):
    """两次读法都非空、一次的号全部包含在另一次里时，返回（序号, 读全的值）；否则 None。"""
    first, second = (_order_tokens(value) for value in readings)
    if not first or not second or first == second:
        return None
    if first < second:
        return 1, text(readings[1])
    if second < first:
        return 0, text(readings[0])
    return None


def _anchors_only_in_subject(anchors, subject):
    """付款引用全部就是本封真实题名里的原字。"""
    key = compact(subject)
    return bool(key) and all(compact(anchor.get("quote")) and compact(anchor.get("quote")) in key for anchor in anchors)


def _claims_confirmed_title_order(item, proof):
    return (_has_confirmed_order(item, proof) and isinstance(proof, dict)
            and proof.get("role_basis") == "internal_pi_subject")


def _payment_order_issue(row, value, anchors, subject):
    previous = _sales_order_issue_context(row)
    reason = f"候选 {value} 在本笔付款资料中有引用。尚缺能另外确认其为本方销售主订单的原件依据。请对照原邮件题名及本方订单资料，分别核实这两个用途；确认后补入销售订单号。"
    if not any(issue["reason"] == reason for issue in previous):
        issues = [{**issue, "fields": ["sales_order"]} for issue in previous]
        issues.append({"fields": ["sales_order"], "reason": reason,
                       "source": "；".join(dict.fromkeys(item["source"] for item in anchors)),
                       "quote": "；".join(dict.fromkeys([text(subject), *(item["quote"] for item in anchors)]))})
        apply_field_issues(row, issues, ("sales_order",))


def _keep_unresolved_order_issue(row, subject, *, correction=False):
    """主订单留空而模型未给任何说明时，补一条简短事项。"""
    if _sales_order_issue_context(row):
        return
    reason = ("更新请款的销售主订单未能确认。请核对此笔费用对应的本方主订单。" if correction else
              "本笔销售主订单仍待核实。请对照本方订单资料及本笔收费，核实原件候选的用途和对应关系。")
    apply_field_issues(row, [{
        "fields": ["sales_order"], "reason": reason,
        "source": "本次真实邮件标题及本笔收费区块", "quote": text(subject),
    }], ("sales_order",))


def _keep_unresolved_party_issue(row, key):
    """付款抬头或工厂仍为空而模型未给任何说明时，补一条简短事项。"""
    if row.get(key) or _field_issue_context(row, key):
        return
    reason = (f"{FIELD_LABELS[key]}尚待核对。请核实承担本笔费用的付款主体。" if key == "payment_header"
              else "工厂尚待核对。请核实候选与本笔采购、生产或装货的关系。")
    apply_field_issues(row, [{"fields": [key], "reason": reason, "source": "本次邮件和本笔收费原件", "quote": ""}], (key,))


def _nfc(value):
    """递归归一化字符串为 NFC，避免字段核验/分歧核对的 evidence 或事项触发 NON_NFC_STRING。"""
    if isinstance(value, str):
        return unicodedata.normalize("NFC", value)
    if isinstance(value, list):
        return [_nfc(item) for item in value]
    if isinstance(value, tuple):
        return tuple(_nfc(item) for item in value)
    if isinstance(value, dict):
        return {
            (unicodedata.normalize("NFC", key) if isinstance(key, str) else key): _nfc(item)
            for key, item in value.items()
        }
    return value


def _bind_proof(row, key, value, proof, source_texts, stage):
    original = proof
    proof = _nfc(copy.deepcopy(proof)) if isinstance(proof, dict) else {"quote": text(proof)}
    quote = text(proof.get("quote"))
    source = text(proof.get("source"))
    found = bool(compact(quote)) and any(compact(quote) in part for part in source_texts)
    if key == "currency" and value and found:
        codes = quoted_currencies(quote)
        if codes and value not in codes:
            row["_currency_conflict"] = {"source": source, "quote": quote, "value": value,
                                         "codes": "、".join(sorted(codes))}
        else:
            row.pop("_currency_conflict", None)
    # 后一次字段结论会替代前一次；已成功回读时不遗留旧的“待核对”提示。
    warnings = [x for x in row.get("_evidence_warnings", []) if key not in x.get("fields", [])]
    if value and not found and not (key == "payment_header" and value == "私账" and not quote):
        warnings.append({
            "fields": [key], "stage": stage, "source": proof.get("source", ""),
            # 多条原件依据保留结构，避免展示时只剩字典的字符串表示。
            "quote": _nfc(original) if isinstance(original, list) else proof.get("quote", ""),
            "reason": f"{FIELD_LABELS[key]}原文摘录未能在本封可读文字中回读，可能来自图片；已保留识别值，请对照原件核对。",
        })
    if warnings:
        row["_evidence_warnings"] = warnings
    else:
        row.pop("_evidence_warnings", None)
    return proof


def _field_workbooks(materials):
    books = []
    for material in materials:
        for match in re.finditer(r"^WORKBOOK_SOURCE_BEGIN\nSOURCE_NAME (.+?)\n[\s\S]*?^WORKBOOK_SOURCE_END$", material.content, re.M):
            try:
                name = json.loads(match[1])
                facts = workbook_cell_facts(AITextMaterial(name, match[0]), allow_empty=True)
            except (TypeError, ValueError):
                continue
            books.append((name, facts))
    return books


def _field_source_locations(issues, materials, books):
    # Previous prose can point to a location. Only source text travels onward.
    anchors = []
    for issue in issues:
        location = text(issue.get("source"))
        named = [(name, facts) for name, facts in books
                 if re.search(rf"(?<![\w.-]){re.escape(name)}(?![\w.-])", location)]
        if len(named) != 1:
            continue
        name, facts = named[0]
        locator = location.partition(name)[2]
        sheets = {sheet for sheet, _ in facts}
        sheets = {sheet for sheet in sheets if re.search(rf"(?<!\w){re.escape(sheet)}(?!\w)", locator)}
        if len(sheets) != 1:
            continue
        sheet, = sheets
        tail = locator.partition(sheet)[2]
        for column, row in re.findall(r"(?<![a-zA-Z0-9_])\$?([A-Za-z]{1,3})\$?([1-9]\d*)(?![a-zA-Z0-9_])", tail):
            cell = column.upper() + row
            fact = facts.get((sheet, cell))
            if fact and fact.value_text is not None:
                original = json.loads(fact.value_text) if fact.value_type == "STRING" else fact.value_text
                anchor = {"source": name, "sheet": sheet, "cell": cell, "original": original}
                if fact.is_formula:
                    anchor["formula"] = fact.formula_text
                if anchor not in anchors:
                    anchors.append(anchor)
    excerpts = [text(issue.get("quote")) for issue in issues]
    for index, material in enumerate(materials, 1):
        for line_number, line in enumerate(material.content.splitlines(), 1):
            if any(excerpt and excerpt in line for excerpt in excerpts):
                anchors.append({"material": index, "line": line_number, "original": line})
    return anchors


class PayableFieldReview:
    format_retry_hint = "字段核验格式不完整。只返回rows、issues、source_warnings根对象；rows必须逐一包含全部row_index及values（sales_order/invoice/po/currency/bank/branch/payment_header/supplier）和evidence字典。不返回decision或完整付款行，不遗漏或重复row_index。非空字段附原文source、quote。"

    def __init__(self, package, result, metadata=None):
        self.descriptor = package.descriptor
        self.result = copy.deepcopy(result)
        self.metadata = dict(metadata or {})
        self.source_texts = ()
        self.order_uses = OrderUses()
        self.has_images = False
        self.independent_order_rows = set()
        self.targets = []
        for i, row in enumerate(result["rows"]):
            target = {
                "row_index": i,
                **{k: row.get(k, "") for k in ("amount", "fee_type", "account", "payee")},
                "payment_scope_evidence": {k: row.get("_evidence", {}).get(k, "") for k in ("source_block", "account")},
                "account_status": row.get("_account_status", ""),
            }
            self.targets.append(target)

    def build_ai_request(self, materials):
        materials = tuple(materials)
        self.source_texts = _source_texts(materials, self.metadata)
        self.order_uses = OrderUses(materials, self.metadata.get("email_subject", ""))
        field_targets = []
        books = None
        self.has_images = any(material.images for material in materials)
        self.independent_order_rows.clear()
        for target, row in zip(self.targets, self.result["rows"]):
            issues = _sales_order_issue_context(row)
            if issues:
                if books is None:
                    books = _field_workbooks(materials)
                target = dict(target)
                payment_scope = target["payment_scope_evidence"]
                target["payment_scope_evidence"] = {
                    key: value for key, value in payment_scope.items()
                    if isinstance(value, str) and value and any(value in item.content for item in materials)
                }
                target["order_review"] = {
                    "outer_subject": text(self.metadata.get("email_subject")),
                    "source_locations": _field_source_locations(issues, materials, books),
                    "question": "对于本行收费，完整题名涉及哪些候选，哪处经办用法能支持其本方主订单身份？如有并列，请逐一比较。"
                                "对照当前正文、引用旧信及账单原件，核实各处编号实际标识的对象和与本行的关系。"
                                "请同时考虑原件其他候选；已有收费或付款联系仍须辨明订单用途。",
                }
                self.independent_order_rows.add(target["row_index"])
            field_targets.append(target)
        targets = "PAYABLE_FIELD_TARGETS\n" + json.dumps(field_targets, ensure_ascii=False) + "\nEND_PAYABLE_FIELD_TARGETS"
        targets += "\n可绑定的原件位置：" + self.order_uses.request_index()
        return build_mail_request(
            materials, "field_review_prompt.txt", metadata=self.metadata,
            context=targets, reasoning_effort="high",
        )

    def parse_ai_response(self, response):
        content = response.content.strip()
        start = content.find("{")
        if start < 0:
            raise ValueError("字段核验未返回JSON")
        raw, _ = json.JSONDecoder().raw_decode(content[start:])
        if not isinstance(raw, dict) or not isinstance(raw.get("rows"), list):
            raise ValueError("字段核验结构不完整")
        raw["issues"] = issue_list(raw.get("issues"))
        indexes = [r.get("row_index") if isinstance(r, dict) else None for r in raw["rows"]]
        if len(indexes) != len(self.targets) or any(type(i) is not int for i in indexes) or set(indexes) != set(range(len(self.targets))):
            raise ValueError("字段核验必须完整覆盖每行且不能重复行号")
        result = copy.deepcopy(self.result)
        issues = [text(x.get("reason") or x.get("detail") or x) if isinstance(x, dict) else text(x) for x in raw["issues"]]
        for item in raw["rows"]:
            values = item.get("values")
            # 已留存的六/七列答复仅覆盖各自显式返回的值。
            if not isinstance(values, dict) or not set(FIELD_KEYS) <= values.keys() <= set(REVIEW_KEYS):
                raise ValueError("字段核验六列不完整或含非核验字段")
            proofs = item.get("evidence")
            proofs = proofs if isinstance(proofs, dict) else {}
            row = result["rows"][item["row_index"]]
            for key in ("account", "payee"):
                value = compact(row.get(key))
                if self.has_images and value and not any(value in part for part in self.source_texts):
                    _bind_proof(row, key, value, {"source": "本笔收款资料及原图"}, self.source_texts, "field_review")
            order_proof = proofs.get("sales_order")
            unresolved_order = "unresolved" in _order_outcomes(item, order_proof)
            subject = self.metadata.get("email_subject")
            order = text(values["sales_order"])
            stated = item.get("payment_references")
            candidates = {order, text(row.get("sales_order"))}
            if isinstance(stated, list):
                candidates.update(fact["value"] for fact in stated if isinstance(fact, dict) and isinstance(fact.get("value"), str))
            anchors = {value: self.order_uses.payment_anchors(item, row, value) for value in sorted(candidates - {""})}
            if any(anchors.values()):
                row["_payment_order_anchors"] = [anchor for facts in anchors.values() for anchor in facts]
            payment_anchors = anchors.get(order, [])
            separate_pi_use = bool(payment_anchors and self.order_uses.has_pi_use(item, order, order_proof, payment_anchors))
            claimed_title_order = _claims_confirmed_title_order(item, order_proof)
            title_confirmed = claimed_title_order and _confirmed_order_is_bound(
                item, order, order_proof, self.source_texts, subject, 0
            )
            # 用户裁定第3条：题名中符合构成、模型确认且能回读的 PI 直接采用；付款引用
            # 只是本封题名本身（如“尾款请款40250元”，M089）时不再另要一处用途。
            payment_pending = bool(payment_anchors and not separate_pi_use
                                   and not (title_confirmed and _anchors_only_in_subject(payment_anchors, subject)))
            if claimed_title_order and not separate_pi_use:
                unresolved_order = not title_confirmed
            for key in REVIEW_KEYS:
                if key not in values:
                    continue
                value = currency(values[key]) if key == "currency" else text(values[key])
                if key == "currency" and not value and key not in row.get("_conflicting_fields", ()):
                    if row.get(key) not in ("", None, "CNY"):
                        row["_field_review_dropped_currency"] = True
                        row.setdefault("_evidence", {})["field_currency"] = json.dumps(proofs.get(key, {}), ensure_ascii=False)
                        continue
                    value = "CNY"
                if key in row.get("_conflicting_fields", []) or (key == "sales_order" and (unresolved_order or payment_pending)):
                    value = ""
                if key == "payment_header":
                    value = normalize_payment_header(value)
                    if row.get(key) != value:
                        row["_header_unresolved"] = True
                if key in BANK_KEYS and row.get(key) and not value and key not in row.get("_conflicting_fields", ()):
                    row.setdefault("_field_review_dropped_bank", []).append(key)
                    row.setdefault("_evidence", {})["field_" + key] = json.dumps(proofs.get(key, {}), ensure_ascii=False)
                    continue
                proof_in = proofs.get(key, {})
                has_explicit_quote = bool(text(proof_in.get("quote") if isinstance(proof_in, dict) else proof_in))
                if key == "currency" and value == "CNY" and not has_explicit_quote:
                    warnings = [x for x in row.get("_evidence_warnings", []) if "currency" not in x.get("fields", [])]
                    if warnings:
                        row["_evidence_warnings"] = warnings
                    else:
                        row.pop("_evidence_warnings", None)
                    proof = _nfc(copy.deepcopy(proof_in)) if isinstance(proof_in, dict) else {"quote": text(proof_in)}
                else:
                    proof = _bind_proof(row, key, value, proof_in, self.source_texts, "field_review")
                if key == "sales_order":
                    row.pop("_confirmed_order_value", None)
                    if value and proof.get("pi_use") and item.get("sales_order_outcome") == "confirmed":
                        row["_confirmed_order_value"] = value
                old = row.get(key, "")
                if key == "currency" and row.get("_currency_conflict"):
                    value = ""
                row[key] = value
                if value or old != value:
                    row.setdefault("_evidence", {})["field_" + key] = json.dumps(proof, ensure_ascii=False)
                if old != value:
                    issues.append(f"字段核验第{item['row_index'] + 1}行{FIELD_LABELS[key]}：{old or '（空）'} → {value or '（空）'}；{text(proof.get('source')) or '原件依据待核对'}")
            # 新答复带 supplier。旧答复的事项快照只涉及主订单，即使已返回付款抬头。
            covered_fields = FIELD_ISSUE_FIELDS.intersection(values) if "supplier" in values else ("sales_order",)
            apply_field_issues(row, item.get("field_issues"), covered_fields)
            if unresolved_order:
                _keep_unresolved_order_issue(row, subject)
            if payment_pending:
                _payment_order_issue(row, order, payment_anchors, subject)
            if (item["row_index"] in self.independent_order_rows and title_confirmed
                    and row["sales_order"] == order and not payment_pending and not _sales_order_issue_context(row)):
                row["_independent_subject_order"] = {"value": order, "subject": text(subject)}
        warnings = raw.get("source_warnings", [])
        for warning in warnings if isinstance(warnings, list) else []:
            # 疑似笔误提醒逐项检查，不合格的单项丢弃，不影响其余项。
            if (not isinstance(warning, dict) or type(warning.get("row_index")) is not int
                    or warning["row_index"] not in range(len(self.targets))
                    or not isinstance(warning.get("fields"), list) or not warning["fields"]
                    or any(k not in FIELD_KEYS for k in warning["fields"])
                    or not all(text(warning.get(k)) for k in ("reason", "source", "quote"))):
                continue
            result["rows"][warning["row_index"]].setdefault("_source_warnings", []).append({
                "fields": list(dict.fromkeys(warning["fields"])),
                **{k: text(warning[k]) for k in ("reason", "source", "quote")},
            })
        result["issues"].extend(issues)
        result["field_review_completed"] = True
        return _nfc(result)


class PayableNumberResolution:
    """在同一原件上裁决单号及主体分歧。"""
    format_retry_hint = "分歧核对只返回rows、issues。每个目标row_index一次，values含sales_order、invoice、po三键，及各行disputed_fields中的payment_header、supplier、bank、branch或currency。evidence含非空值的原文source、quote。"

    def __init__(self, package, before, after, metadata=None):
        self.descriptor = package.descriptor
        self.result = copy.deepcopy(after)
        self.metadata = dict(metadata or {})
        self.source_texts = ()
        self.order_uses = OrderUses()
        self.image_count = 0
        self.peer_context = ""
        claim = after.get("correction")
        self.correction = claim if isinstance(claim, dict) and claim.get("scope") in ("whole_request", "selected_charges") else {}
        self.targets = []
        self.manual_order_rows = set()
        for i, (a, b) in enumerate(zip(before["rows"], after["rows"])):
            # 只在前两次读法的值确实不同，或有更正声明门禁时发起。
            dropped = set(b.get("_field_review_dropped_bank", ()))
            if b.get("_field_review_dropped_currency"):
                dropped.add("currency")
            disputed_fields = [
                k for k in RESOLUTION_KEYS
                if (k not in BANK_KEYS or (compact(a.get(k)) and k not in b.get("_conflicting_fields", ())))
                and (compact(a.get(k)) != compact(b.get(k)) or k in dropped)
            ]
            prior_issues = _sales_order_issue_context(a)
            current_issues = _sales_order_issue_context(b)
            if self.correction and "sales_order" in disputed_fields and (prior_issues or current_issues):
                self.manual_order_rows.add(i)
            if self.correction and "sales_order" not in disputed_fields:
                disputed_fields.append("sales_order")
            if not disputed_fields:
                continue
            evidence_a = a.get("_evidence", {})
            evidence_b = b.get("_evidence", {})
            evidence_keys = [*disputed_fields, "order_role"]
            reading_keys = (*NUMBER_ROLES, *(key for key in (*PARTY_KEYS, *BANK_KEYS, "currency") if key in disputed_fields))
            target = {
                "row_index": i,
                "disputed_fields": disputed_fields,
                **{k: b.get(k, "") for k in ("amount", "fee_type", "account", "payee")},
                "shipment": b.get("_shipment", ""),
                "charge_location": {k: evidence_a[k] for k in ("source_block", "shipment", "grouping") if evidence_a.get(k)},
                "reading_a": {k: a.get(k, "") for k in reading_keys},
                "reading_a_evidence": {k: evidence_a.get(k, "") for k in evidence_keys if evidence_a.get(k) or k in (*BANK_KEYS, "currency")},
                "reading_b": {k: "" if k in dropped else b.get(k, "") for k in reading_keys},
                "reading_b_evidence": {k: evidence_b.get("field_" + k, "") for k in evidence_keys if evidence_b.get("field_" + k) or k in (*BANK_KEYS, "currency")},
            }
            if b.get("_currency_conflict") and "currency" in disputed_fields:
                target["reading_b"]["currency"] = b["_currency_conflict"]["value"]
            for key in ("sales_order", *PARTY_KEYS):
                if key in disputed_fields:
                    for reading, row in (("reading_a", a), ("reading_b", b)):
                        open_issues = _field_issue_context(row, key)
                        if open_issues:
                            target[f"{reading}_{key}_issues"] = open_issues
            self.targets.append(target)
        self.issues = {"reading_a": before.get("issues", []), "reading_b": after.get("issues", [])}

    def _request_targets(self):
        targets = []
        correction_bound = self.order_uses.in_current_body(self.correction.get("instruction_quote"))
        links = self.correction.get("row_links")
        corrected_rows = {link["current_row"] for link in links if isinstance(link, dict)
                          and type(link.get("current_row")) is int} if isinstance(links, list) else set()
        subject = text(self.metadata.get("email_subject"))
        for target in self.targets:
            if "sales_order" not in target["disputed_fields"]:
                targets.append(target)
                continue
            target = dict(target)
            index = target["row_index"]
            earlier = text(target["reading_a"]["sales_order"])
            later = text(target["reading_b"]["sales_order"])
            row = self.result["rows"][index]
            candidates = dict.fromkeys(value for value in (earlier, later) if value)
            for anchor in row.get("_payment_order_anchors", []):
                value = text(anchor.get("value"))
                if value and contains_order(value, subject):
                    candidates[value] = None
            payment = self.order_uses.located_payment_evidence(row, candidates)
            if payment:
                target["located_payment_references"] = payment
                target["payment_order_review"] = (
                    "仅本行列明的付款原件及所指原号适用。若选择其中同号作为本方主订单，"
                    "从实际原件另定位能确认其本方订单用途及本笔对应的原文。两种用途可由同一句的不同"
                    "原文片段确证。没有可区分的用途时保留真实付款原字与待核事项。"
                    "证实同号另作本方主订单时用 evidence.sales_order.pi_use 提供其原句及定位，"
                    "该依据若来自题名，另给直接指明 PI 用途的原短语 role_quote。"
                )
            if (correction_bound and (self.correction["scope"] == "whole_request" or index in corrected_rows)
                    and earlier and not later and contains_order(earlier, subject)
                    and any(contains_order(earlier, text(issue.get("quote")))
                            for issue in target.get("reading_a_sales_order_issues", ()))):
                target["correction_order_review"] = (
                    "本行是已定位的更新收费。原文复核暂填该题名候选并记有本行用途疑点，独立核验留空。"
                    "若重新采用原候选，请指出解开原疑点的实际经办用法或其他原件事实；"
                    "同一题名和本笔交易语境仍可提供正证。疑点未解时保留收费并列出具体候选和位置。"
                )
            targets.append(target)
        return targets

    def build_ai_request(self, materials):
        materials = tuple(materials)
        self.source_texts = _source_texts(materials, self.metadata)
        self.order_uses = OrderUses(materials, self.metadata.get("email_subject", ""))
        self.image_count = sum(len(material.images) for material in materials)
        targets = self._request_targets()
        supplier_review = any("supplier" in target["disputed_fields"] for target in targets)
        if supplier_review:
            targets = [self._supplier_request_target(target) for target in targets]
        context = (
            "PAYABLE_NUMBER_DISAGREEMENTS\n" + json.dumps(targets, ensure_ascii=False)
            + "\nEND_PAYABLE_NUMBER_DISAGREEMENTS\n"
        )
        # 全封自由说明没有按字段标注，可能再次带入两侧的工厂角色结论。
        if self.issues and not supplier_review:
            context += "前两次模型解释（待核对的模型结果）：" + json.dumps(self.issues, ensure_ascii=False)
        context += "\n可绑定的原件位置：" + self.order_uses.request_index()
        if self.image_count:
            context += ("如主号用途依据来自附图且无法从可读文字回读，在 evidence.sales_order 提供含完整号码的图中原字、"
                        "图内位置 source 和 image_index（按本次所附图片从 1 开始编号）。")
        if self.correction:
            context += ("\n更正声明（仅用于定位被引旧版与对应收费范围；旧版不计入本次付款）：" +
                        json.dumps(self.correction, ensure_ascii=False))
            if self.peer_context:
                context += "\n" + self.peer_context
        return build_mail_request(
            materials, "number_resolution_prompt.txt", metadata=self.metadata,
            context=context, reasoning_effort="high",
        )

    def _supplier_request_target(self, target):
        if "supplier" not in target["disputed_fields"]:
            return target
        request = dict(target)
        request["charge_location"] = {
            key: value for key, value in target["charge_location"].items() if self._is_original_excerpt(value)
        }
        for reading in ("reading_a", "reading_b"):
            evidence_key = f"{reading}_evidence"
            evidence = dict(target[evidence_key])
            supplier = evidence.pop("supplier", "")
            if isinstance(supplier, str) and supplier.startswith("{"):
                try:
                    supplier = json.loads(supplier)
                except ValueError:
                    supplier = ""
            if isinstance(supplier, dict):
                if citation := self._supplier_citation(supplier):
                    evidence["supplier"] = citation
            elif self._is_original_excerpt(supplier):
                evidence["supplier"] = {"quote": supplier}
            request[evidence_key] = evidence
            issues_key = f"{reading}_supplier_issues"
            if issues_key in target:
                citations = [self._supplier_citation(issue) for issue in target[issues_key]]
                request[issues_key] = [citation for citation in citations if citation]
        return request

    def _is_original_excerpt(self, value):
        excerpt = compact(value)
        return bool(excerpt and any(excerpt in original for original in self.source_texts))

    def _supplier_citation(self, proof):
        citation = {}
        if source := text(proof.get("source")):
            citation["source"] = source
        if self._is_original_excerpt(proof.get("quote")):
            citation["quote"] = proof["quote"]
        return citation

    def parse_ai_response(self, response):
        start = response.content.find("{")
        if start < 0:
            raise ValueError("单号分歧核对未返回JSON")
        raw, _ = json.JSONDecoder().raw_decode(response.content[start:])
        if isinstance(raw, dict):
            raw["issues"] = issue_list(raw.get("issues"))
        if not isinstance(raw, dict) or not isinstance(raw.get("rows"), list):
            raise ValueError("单号分歧核对结构不完整")
        indexes = [x.get("row_index") if isinstance(x, dict) else None for x in raw["rows"]]
        targets = {target["row_index"]: target for target in self.targets}
        if (len(indexes) != len(targets) or any(type(i) is not int for i in indexes)
                or set(indexes) != targets.keys()):
            raise ValueError("单号分歧核对必须完整覆盖目标行")
        result = copy.deepcopy(self.result)
        subject = self.metadata.get("email_subject", "")
        for item in raw["rows"]:
            values = item.get("values")
            if not isinstance(values, dict) or not set(NUMBER_ROLES) <= values.keys() <= set(RESOLUTION_KEYS):
                raise ValueError("分歧核对必须包含三个单号且仅可另含付款抬头、工厂、币别、银行和支行")
            proofs = item.get("evidence")
            proofs = proofs if isinstance(proofs, dict) else {}
            row = result["rows"][item["row_index"]]
            target = targets[item["row_index"]]
            disputed_fields = target["disputed_fields"]
            earlier_order_issues = target.get("reading_a_sales_order_issues", []) + target.get("reading_b_sales_order_issues", [])
            order = text(values["sales_order"])
            order_proof = proofs.get("sales_order")
            number_target = any(key in NUMBER_ROLES for key in disputed_fields)
            if number_target and "_payment_order_anchors" in row:
                row["_payment_order_anchors"] = self.order_uses.cached_payment_anchors(row)
            # The old request may complete only at this stage. Keep any new,
            # explicitly reported payment occurrence so the correction review sees it.
            facts = item.get("payment_references")
            if number_target and isinstance(facts, list):
                for fact in facts:
                    if isinstance(fact, dict):
                        anchor = self.order_uses.bind_payment(fact, text(fact.get("value")))
                        if anchor and anchor not in row.get("_payment_order_anchors", []):
                            row.setdefault("_payment_order_anchors", []).append(anchor)
            payment_anchors = self.order_uses.payment_anchors({"evidence": item.get("evidence")}, row, order)
            separate_pi_use = bool(payment_anchors and self.order_uses.has_pi_use(item, order, order_proof, payment_anchors))
            title_confirmed = _claims_confirmed_title_order(item, order_proof) and _confirmed_order_is_bound(
                item, order, order_proof, self.source_texts, subject, self.image_count
            )
            payment_pending = bool(payment_anchors and not separate_pi_use
                                   and not (title_confirmed and _anchors_only_in_subject(payment_anchors, subject)))
            order_status, proof_status = _order_outcomes(item, order_proof)
            unresolved_outcome = "unresolved" in (order_status, proof_status)
            corroborated_order = (
                not unresolved_outcome and not payment_pending
                and order_status in (None, "confirmed") and proof_status in (None, "confirmed")
                and isinstance(order_proof, dict) and order_proof.get("role") == NUMBER_ROLES["sales_order"]
                and order_proof.get("role_basis") == "internal_pi_subject"
                and row.get("_independent_subject_order") == {"value": order, "subject": text(subject)}
                and order == row.get("sales_order")
                and not _sales_order_issue_context({"_field_issues": item.get("field_issues")})
                and _order_basis_is_bound(order, order_proof, self.source_texts, subject, self.image_count)
            )
            confirmed_order = corroborated_order or separate_pi_use or _confirmed_order_is_bound(
                item, order, order_proof, self.source_texts, subject, self.image_count
            )
            unresolved_order = (
                unresolved_outcome
                or (_claims_confirmed_title_order(item, order_proof) and not confirmed_order)
            )
            manual_order = item["row_index"] in self.manual_order_rows and not confirmed_order
            earlier_orders = [target[reading]["sales_order"] for reading in ("reading_a", "reading_b")]
            new_order = bool(order and any(compact(order) != compact(previous) for previous in earlier_orders))
            unproved_order = False
            if "sales_order" in disputed_fields and new_order and earlier_order_issues and not confirmed_order:
                order_proof = proofs.get("sales_order")
                unproved_order = not _order_quote_is_bound(order, order_proof, self.source_texts)
                if not unproved_order:
                    quote = compact(order_proof.get("quote"))
                    subject_key = compact(self.metadata.get("email_subject"))
                    if subject_key and quote in subject_key:
                        # 已质疑的同一主题不能独自证明用途；同柜收费行仍可独立支持主号。
                        unproved_order = any(quote in compact(issue.get("quote")) for issue in earlier_order_issues)
                    elif not earlier_orders[0] and earlier_orders[1]:
                        unproved_order = any(
                            quote in compact(issue.get("quote"))
                            or (subject_key and subject_key in quote and subject_key in compact(issue.get("quote")))
                            for issue in target.get("reading_a_sales_order_issues", [])
                        )
            row.pop("_field_review_dropped_bank", None)
            row.pop("_field_review_dropped_currency", None)
            for key in disputed_fields:
                if key in BANK_KEYS and key not in values:
                    continue
                value = text(values.get(key))
                if key in row.get("_conflicting_fields", ()):
                    value = ""
                if key == "payment_header":
                    value = normalize_payment_header(value)
                    if value:
                        row.pop("_header_unresolved", None)
                    else:
                        row["_header_unresolved"] = True
                if key == "currency":
                    value = currency(value)
                if key == "sales_order" and (manual_order or unproved_order or unresolved_order or payment_pending):
                    value = ""
                proof = _bind_proof(row, key, value, proofs.get(key, {}), self.source_texts, "number_resolution")
                if key == "sales_order":
                    row.pop("_confirmed_order_value", None)
                    if value and proof.get("pi_use") and item.get("sales_order_outcome") == "confirmed":
                        row["_confirmed_order_value"] = value
                old = row.get(key, "")
                if key == "currency" and row.get("_currency_conflict"):
                    value = ""
                row[key] = value
                if key in values:
                    row.setdefault("_evidence", {})["resolution_" + key] = json.dumps(proof, ensure_ascii=False)
                if old != value:
                    result["issues"].append(f"分歧核对第{item['row_index'] + 1}行{FIELD_LABELS[key]}：{old or '（空）'} → {value or '（空）'}")
            covered_fields = FIELD_ISSUE_FIELDS.intersection(disputed_fields, values)
            current_issues = item.get("field_issues")
            apply_field_issues(row, current_issues, covered_fields)
            if (
                current_issues is None and "sales_order" in covered_fields and row["sales_order"]
                and _confirmed_order_is_bound(item, order, order_proof, self.source_texts, subject, 0)
            ):
                apply_field_issues(row, [], ("sales_order",))
            for key in PARTY_KEYS:
                if key in disputed_fields:
                    _keep_unresolved_party_issue(row, key)
            if "sales_order" in disputed_fields:
                if manual_order or unproved_order or (not row["sales_order"] and earlier_order_issues
                                                      and not _sales_order_issue_context(row)):
                    candidates = list(dict.fromkeys(
                        text(value) for value in (*earlier_orders, order)
                        if compact(value) and any(compact(value) in part for part in self.source_texts)
                    ))
                    contexts = earlier_order_issues + _sales_order_issue_context(row)
                    proof = proofs.get("sales_order")
                    contexts.extend(p for p in (proof if isinstance(proof, list) else [proof]) if isinstance(p, dict))
                    # 只保留来源位置和能在原件中回读的摘录。旧阶段的判断不能成为最终人工提示。
                    subject_text = text(self.metadata.get("email_subject"))
                    locations = list(dict.fromkeys(text(c.get("source")) for c in contexts if text(c.get("source"))))
                    quotes = list(dict.fromkeys(text(c.get("quote")) for c in contexts if text(c.get("quote"))
                        and any(compact(c["quote"]) in part for part in self.source_texts)))
                    if subject_text and subject_text not in quotes:
                        quotes.insert(0, subject_text)
                    reason = "销售订单号留空。现有原件依据仍不能确认本方销售主订单的用途。"
                    if subject_text:
                        reason += f"原邮件主题「{subject_text}」。其中仍未确定用途的并列业务编号一并待核。"
                    if candidates:
                        reason += "各次读取曾取用的号码线索：" + "、".join(candidates) + "。"
                    reason += ("原件明示的票号、订舱号和运输标识按对应凭证的用途核对。"
                               "请对照原邮件主题、账单和本笔业务资料，核实候选号码的本方订单用途及与本笔的对应。")
                    apply_field_issues(row, [{"fields": ["sales_order"], "reason": reason,
                        "source": "；".join(locations) or "原邮件主题及本笔收费区块",
                        "quote": "；".join(quotes)}], ("sales_order",))
                if unresolved_order and not self.correction:
                    _keep_unresolved_order_issue(row, subject)
                if payment_pending:
                    _payment_order_issue(row, order, payment_anchors, subject)
                if self.correction and not row["sales_order"] and not _sales_order_issue_context(row):
                    candidates = list(dict.fromkeys(text(target[k].get("sales_order")) for k in ("reading_a", "reading_b")
                                                    if text(target[k].get("sales_order"))))
                    proof = proofs.get("sales_order")
                    proof = proof if isinstance(proof, dict) else {}
                    apply_field_issues(row, [{"fields": ["sales_order"], "reason": "更新请款的销售主订单未能确认。" +
                        ("请核对候选 " + "、".join(candidates) + " 与本笔收费的对应及本方用途。" if candidates else "请核对此笔费用对应的本方主订单。"),
                        "source": text(proof.get("source")) or "更新邮件标题、被引邮件与相应收费账单",
                        "quote": text(proof.get("quote"))}], ("sales_order",))
                if not row["sales_order"]:
                    _keep_unresolved_order_issue(row, subject, correction=bool(self.correction))
                fuller = _fuller_order_reading(earlier_orders)
                if fuller is not None and not self.correction:
                    # 用户 2026-11-24：一遍读出的号全在另一遍里，是漏读不是分歧，取读全的一遍，不再提示。
                    index, value = fuller
                    if row["sales_order"] and _order_tokens(row["sales_order"]) < _order_tokens(value):
                        reading = ("reading_a", "reading_b")[index]
                        proof = target.get(reading + "_evidence", {}).get("sales_order")
                        row["sales_order"] = value
                        if proof:
                            row.setdefault("_evidence", {})["resolution_sales_order"] = proof
                        result["issues"].append(f"分歧核对第{item['row_index'] + 1}行销售订单号：两次读取中一次漏读，采用读全的“{value}”")
                    row.pop("_order_disagreement", None)
                elif row["sales_order"] and compact(earlier_orders[0]) != compact(earlier_orders[1]):
                    # 两次独立读取不一致：保留裁决值，另记一条核对提示（不改变字段疑点的清除语义）。
                    proof = proofs.get("sales_order")
                    proof = proof if isinstance(proof, dict) else {}
                    row["_order_disagreement"] = {
                        "readings": [text(value) for value in earlier_orders], "value": row["sales_order"],
                        "source": text(proof.get("source")), "quote": text(proof.get("quote")),
                    }
                else:
                    row.pop("_order_disagreement", None)
        result["issues"].extend(text(x) for x in raw["issues"])
        result["number_resolution_completed"] = True
        return _nfc(result)
