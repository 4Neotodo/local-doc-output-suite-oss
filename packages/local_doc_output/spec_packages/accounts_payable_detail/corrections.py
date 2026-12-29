"""定位两版请款原件、消费模型判定，并以已保存工作簿为人工事实来源。"""
from __future__ import annotations

import json
import re
import unicodedata
from decimal import Decimal

from local_doc_output.phase_b.email_materials import parse_email, _body, html_text
from local_doc_output.phase_b.errors import PhaseBError
from local_doc_output.phase_b.workspaces import ensure_contained
from local_doc_output.source_materials import AITextMaterial
from .business import FIELDS, HEADERS, amount, currency, fee, norm, normalize_date_key, text, tokens, CURRENCY_LABEL
from .field_review import compact, _payment_order_issue, contains_order
from .order_uses import OrderUses


def mail_info(data):
    message = parse_email(data)
    parents = re.findall(r"<[^<>\s]+>", str(message.get("In-Reply-To", "")))
    refs = re.findall(r"<[^<>\s]+>", str(message.get("References", "")))
    body = _body(message)
    top = body
    part = message.get_body(preferencelist=("html", "plain"))
    if part is not None and part.get_content_type() == "text/html":
        html = part.get_content()
        top = html_text(re.split(r"<blockquote\b|<div\b[^>]*\bclass=[\"'][^\"']*gmail_quote", html, maxsplit=1, flags=re.I)[0])
    outer = []
    for line in top.splitlines():
        if re.match(r"^\s*(?:>|(?:From|Sent|Subject|发件人|发送时间|主题)\s*[:：]|On .+ wrote:|[-]{2,}\s*(?:Original Message|Forwarded message|原始邮件))", line, re.I):
            break
        outer.append(line)
    return {"message_id": text(message.get("Message-ID")), "email_subject": text(message.get("Subject")),
            "reply_to_ids": list(dict.fromkeys(parents or refs[-1:])), "body": body, "outer_body": "\n".join(outer)}


def catalog(planned, state):
    items = {key: dict(value) for key, value in state["emails"].items()}
    for snapshot, key, _, ident in planned:
        if ident is None or ident.get("identity_error"):
            continue
        try:
            info = mail_info(snapshot.snapshot_path.read_bytes())
        except (ValueError, UnicodeError, LookupError, TypeError):
            continue
        items[key] = {**items.get(key, {}), **info, "snapshot": snapshot, "source_name": snapshot.source_name}
    return items


def locate(key, items, claim=None):
    """RFC 直接父标识或在新封中实际引用的旧标题仅定位，不能推断更正。"""
    new = items[key]
    claim = claim if isinstance(claim, dict) else {}
    ids = new.get("reply_to_ids", [])
    body = compact(new.get("body"))
    subject = compact(claim.get("target_subject"))
    quoted_titles = {compact(v) for v in re.findall(r"(?im)^\s*(?:Subject|主题)\s*[:：]\s*([^\r\n]+)", text(new.get("body")))}
    exact_ids = [k for k, old in items.items() if k != key and old.get("message_id") in ids]
    if exact_ids:
        return exact_ids
    candidates = []
    for old_key, old in items.items():
        if key == old_key:
            continue
        old_subject = compact(old.get("email_subject"))
        by_quote = bool(old_subject and (old_subject in quoted_titles or subject == old_subject and subject in body))
        # 保存后的声明已在当时对照原文验证过，旧件可以之后才到。
        by_saved_quote = bool(new.get("bound_target_subject") and
                              compact(new["bound_target_subject"]) == old_subject)
        if by_quote or by_saved_quote:
            candidates.append(old_key)
    return candidates


def bound_claim(value, info, *, initial=False):
    if not isinstance(value, dict):
        return None
    scope = value.get("scope")
    quote = text(value.get("instruction_quote"))
    verified = bool(compact(quote) and compact(quote) in compact(info.get("outer_body")))
    if initial and not verified:
        return None
    if scope in ("independent", "supplement"):
        return {"scope": scope}
    if scope not in ("whole_request", "selected_charges", "uncertain"):
        return None
    if not verified and not info.get("reply_to_ids"):
        body = compact(info.get("body"))
        outer_body = compact(info.get("outer_body"))
        quoted_target = any(candidate and candidate in body and candidate not in outer_body
                            for candidate in (compact(value.get("target_subject")),
                                              compact(value.get("target_body_quote"))))
        # An optional model object cannot suppress a charge without an instruction or a source reference.
        if not quoted_target:
            return None
    prior = _prior_payment(value, info, quote if verified else "") or {"prior_bound": False}
    return {**prior, "scope": scope if verified else "uncertain", "instruction_quote": quote,
            "target_subject": text(value.get("target_subject")),
            "target_message_id": text(value.get("target_message_id")),
            "target_body_quote": text(value.get("target_body_quote")),
            "row_links": value.get("row_links") if isinstance(value.get("row_links"), list) else []}


def persistent_info(info, claim):
    values = {"reply_to_ids": info.get("reply_to_ids", [])}
    if claim:
        values["correction"] = claim
        subject = text(claim.get("target_subject"))
        if subject and compact(subject) in compact(info.get("body")):
            values["bound_target_subject"] = subject
        quote = compact(claim.get("target_body_quote"))
        if quote and quote in compact(info.get("body")):
            values["bound_target_quote"] = True
    return values


def archived_path(key, old, workspace):
    # 兼容首次增加更正合同之前的登记；正式快照由公共材料层按原始 SHA 命名。
    digest = text(old.get("sha256"))
    if not re.fullmatch(r"[0-9a-f]{64}", digest):
        return None
    from local_doc_output.phase_b.email_materials import email_identity
    try:
        path = workspace.inputs / "payment_emails" / (digest + ".eml")
        ensure_contained(workspace.root, path, must_exist=True)
        ident = email_identity(path.read_bytes())
        if ident["content_sha256"] == key and ident["sha256"] == digest:
            return path
    except (ValueError, LookupError, UnicodeError, OSError, PhaseBError):
        pass
    return None


def old_body(key, items, workspace):
    old = items[key]
    if "body" in old:
        return old["body"]
    path = archived_path(key, old, workspace)
    return mail_info(path.read_bytes())["body"] if path is not None else ""


def row_proof(row):
    parts = [row.get("_evidence", {}), row.get("_amount_components", []), row.get("_business_voucher", "")]
    return compact(json.dumps(parts, ensure_ascii=False))


def same_value(field, left, right):
    if field == "requested_at":
        return normalize_date_key(left) == normalize_date_key(right)
    if field == "amount" and amount(left) and amount(right):
        return Decimal(amount(left)) == Decimal(amount(right))
    return text(left) == text(right)


def find_saved_row(trace, current, siblings):
    # 排序后仍按实际原行的来源及值绑定；坐标自身不能证明原行身份。
    subject = text(trace.get("email_subject"))
    source_fields = ("email_subject", "source_mailbox", "requested_at")
    candidates = [row for row in current if subject and all(
        same_value(field, row.get(field), trace.get(field)) for field in source_fields)]
    if len(candidates) == 1 and len(siblings) == 1:
        return candidates[0]
    exact = [row for row in candidates if all(same_value(k, row.get(k), trace.get(k))
                                              for k in FIELDS if k not in ("payment_status", "payment_time"))]
    if exact:
        return exact[0] if len(exact) == 1 else None
    unique_fields = [k for k in ("remarks", "fee_type", "supplier", "payee", "account", "invoice", "sales_order", "po")
                     if text(trace.get(k)) and sum(same_value(k, r.get(k), trace[k]) for r in siblings) == 1]
    matches = [row for row in candidates if any(same_value(k, row.get(k), trace[k]) for k in unique_fields)]
    return matches[0] if len(matches) == 1 else None


def _target_bound(new, old, claim, body, old_rows):
    subject = compact(claim.get("target_subject"))
    old_subject = compact(old.get("email_subject"))
    old_id = text(old.get("message_id"))
    claimed_id = text(claim.get("target_message_id"))
    if (subject and subject != old_subject) or (claimed_id and old_id and claimed_id != old_id):
        return False
    if old_id and old_id in new.get("reply_to_ids", []):
        return True
    # 缺 RFC 时用新封引用的完整旧标题 + 两边实际可回读的旧文，排除只碰巧同名。
    quote = compact(claim.get("target_body_quote"))
    return bool(subject and subject == old_subject and quote and
                (subject in compact(new.get("body")) or subject == compact(new.get("bound_target_subject"))) and
                (quote in compact(new.get("body")) or new.get("bound_target_quote")) and
                (quote in compact(body) or any(quote in row_proof(r) for r in old_rows)))


def _prior_payment(value, info, instruction):
    """只在能回读的旧款摘录内核实数值，指令内须明确给出旧金额。"""
    body = compact(info.get("body"))
    cited = [text(value.get(k)) for k in ("target_subject", "target_body_quote") if text(value.get(k))]
    if any(compact(q) not in body for q in cited):
        return {}
    wanted = amount(value.get("prior_amount"))
    if text(value.get("prior_amount")) and not wanted:
        return {}
    unit = currency(value.get("prior_currency"))
    labels = CURRENCY_LABEL + "|块"
    found = set()
    # 带币别的旧件金额，或指令中紧贴原款标记的金额。单纯数字命中不能证成旧款。
    for quote, old_record in [(q, True) for q in cited] + [(instruction, False)]:
        quote = unicodedata.normalize("NFKC", quote)
        for match in re.finditer(r"(?<![\d.])([+-]?\d+(?:,\d{3})*(?:\.\d+)?)(?![\d.])", quote):
            left, right = quote[:match.start()], quote[match.end():]
            before = re.search(rf"({labels})\s*$", left, re.I)
            after = re.match(rf"\s*({labels})", right, re.I)
            marker = before or after
            context = (left[:before.start()] if before else left).rstrip(" ：:为是")
            # 旧件和指令采用相同的金额边界。模型给出的数值也不能绕过非金额上下文。
            if (re.search(r"(?:汇率|折算率|税率|比例|比率|第|编号|单号|账号|[÷/])$", context)
                    or re.match(r"\s*(?:[年月日号单期次份批柜箱件套个%]|[-/:]\s*\d)", right)):
                continue
            money_word = re.search(r"(?:金额|数额|货款|尾款|定金|订金|请款额|应付额|付款额)$", context)
            if not marker and not money_word:
                continue
            explicit_old = re.search(
                r"(?:原|旧|此前|之前)(?:请款|申请|应付|付款|转账|款项?|单)?"
                r"(?:金额|数额|货款|尾款|定金|订金|请款额|应付额|付款额)?$", context)
            if not explicit_old:
                if not old_record or compact(quote) in compact(instruction):
                    continue
                if re.search(r"(?:改付|改|更正|新款|现付|换算|折合|=)$", context):
                    continue
            code = currency(marker[1]) if marker else ""
            if code == "块":
                code = "CNY"
            if before and after and after[1] not in ("元", "圆", "块") and currency(after[1]) != code:
                return {}
            found.add((Decimal(amount(match[1])), code))
    amounts = {v for v, _ in found}
    units = {u for _, u in found if u}
    if (len(amounts) != 1 or (wanted and Decimal(wanted) not in amounts)
            or len(units) > 1 or (unit and unit not in units)):
        return {}
    return {"prior_amount": str(amounts.pop()), "prior_currency": next(iter(units), ""), "prior_bound": True}


def _is_paid_status(status):
    return any(label in text(status) for label in ("已付", "已支付", "已打款", "已转", "已登记付款", "已结清"))


def _direct_match(row, new, claim):
    prior = amount(claim.get("prior_amount"))
    if not prior or not same_value("amount", row.get("amount"), prior):
        return False
    if (not claim.get("prior_bound") and same_value("amount", prior, new.get("amount"))
            and (not claim.get("prior_currency") or claim.get("prior_currency") == currency(new.get("currency")))):
        return False
    if claim.get("prior_currency") and row.get("currency") and currency(row["currency"]) != claim["prior_currency"]:
        return False
    if claim.get("target_subject") and row.get("email_subject") and compact(row["email_subject"]) != compact(claim["target_subject"]):
        return False
    if row.get("fee_type") and new.get("fee_type") and fee(row["fee_type"]) != fee(new["fee_type"]):
        return False
    a, b = tokens(row), tokens(new)
    if not any(k in ("sales_order", "invoice", "po") for k, _ in a & b):
        return False
    for key in ("sales_order", "po"):
        left, right = ({v for k, v in ts if k == key} for ts in (a, b))
        if left and right and (not left & right or (key == "sales_order" and left != right)):
            return False
    old_name, new_name = norm(row.get("supplier")), norm(new.get("supplier"))
    payee = norm(row.get("payee"))
    return bool((old_name and new_name and (old_name in new_name or new_name in old_name))
                or (payee and payee == norm(new.get("payee"))))


def payment_change_warning(item, where):
    """无独立旧基准，核心付款组须完整且无分歧，不能逐格用旧值补全。"""
    row = item["row"]
    core = ("amount", "currency", "payee", "account")
    uncertain = set(row.get("_conflicting_fields", ()))
    for issue in row.get("_field_issues", ()):
        uncertain.update(issue["fields"])
    if row.get("_account_status") == "conflict":
        uncertain.add("account")
    if row.get("_amount_issue"):
        uncertain.add("amount")
    missing = [k for k in core if not text(row.get(k)) or k in uncertain]
    if not missing:
        return None
    labels = "、".join(HEADERS[FIELDS.index(k)] for k in missing)
    detail = ""
    if "amount" in row.get("_conflicting_fields", ()) and row.get("_amount_issue"):
        detail += "更正邮件的候选信息：" + row["_amount_issue"] + "。"
    if conflict := row.get("_currency_conflict"):
        detail += f"识别币别 {conflict['value']} 与更正原文币别 {conflict['codes']} 不符。"
    return {"title": "更正付款信息待确认", "level": "important", "is_history": False,
            "source_name": item["source_name"], "fields": missing, "location": where,
            "message": f"{where}。更正的{labels}缺失或有分歧，原行整行保留，未新增或覆盖。" + detail,
            "action": "请对照更正原件核实金额、币别、收款户名和收款账户，再在正式表整组更新。"}


def _payment_summary(row):
    return " ".join(text(row.get(k)) for k in ("amount", "currency", "payee", "account", "bank", "branch")).strip()


def _mark_unlocated(entries, claim):
    hint = claim.get("target_subject") or claim.get("target_body_quote") or claim.get("instruction_quote")
    for entry in entries:
        entry["_unlocated_correction"] = (
            f"旧款线索：{hint}。本次更正：{_payment_summary(entry['row'])}。"
            "①已有未付旧行，二留一：勾选新行并删除原旧行，或取消勾选并在原行直接覆盖币种、金额和收款信息。"
            "②没有旧行，勾选本次新行入表。③旧行已付，取消勾选，不要新增或覆盖，按已付核销处理。"
        )


def _old_payment_anchors(row, originals):
    # The old reader recorded a native material/region, a literal span, and
    # a separate reported location only for explicitly classified references.
    anchors = []
    for fact in row.get("_payment_order_anchors", []):
        if not isinstance(fact, dict) or type(fact.get("material_index")) is not int or fact["material_index"] != 1:
            continue
        region = fact.get("region_index")
        if type(region) is not int or (2, region) not in originals.regions:
            continue
        source, label, original = originals.regions[2, region]
        prefix = f"{source} · {label} · "
        location = text(fact.get("source"))
        if not location.startswith(prefix):
            continue
        span, quote, value = fact.get("span"), text(fact.get("quote")), text(fact.get("value"))
        if (not isinstance(span, list) or len(span) != 2 or not all(type(i) is int for i in span)
                or not 0 <= span[0] < span[1] <= len(original) or original[slice(*span)] != quote):
            continue
        role = fact.get("role_span")
        role_quote = ""
        if (isinstance(role, list) and len(role) == 2 and all(type(i) is int for i in role)
                and span[0] <= role[0] < role[1] <= span[1]):
            role_quote = original[slice(*role)]
        rebound = originals.bind_payment({**fact, "material_index": 2, "role_quote": role_quote,
                                          "location": location[len(prefix):]}, value)
        if rebound and rebound["span"] == span:
            anchors.append(rebound)
    return anchors


def _review_peer_order(row, prior, originals, subject):
    order = text(row.get("sales_order"))
    anchors = _old_payment_anchors(prior, originals)
    for value in dict.fromkeys(anchor["value"] for anchor in anchors):
        if (order and value != order) or (not order and not contains_order(value, subject)):
            continue
        matching = [anchor for anchor in anchors if anchor["value"] == value]
        if order:
            evidence = row.get("_evidence", {})
            proof = evidence.get("resolution_sales_order", evidence.get("field_sales_order", ""))
            try:
                proof = json.loads(proof) if isinstance(proof, str) else proof
            except ValueError:
                proof = None
            decision = {"sales_order_outcome": "confirmed"} if row.get("_confirmed_order_value") == order else {}
            if originals.has_pi_use(decision, order, proof, matching):
                continue
            row["sales_order"] = ""
        _payment_order_issue(row, value, matching, subject)


def unchanged_saved_number_review(registered, result):
    previous = registered.get("stage_checkpoint") or {}
    final = result.get("stage_checkpoint") or {}
    if (not registered.get("saved") or registered.get("pipeline_completed", True)
            or previous.get("next_stage") != "number" or not result.get("pipeline_completed")
            or previous.get("fields") != final.get("fields") or previous.get("source") != final.get("source")):
        return False
    before = (previous.get("fields") or {}).get("rows", [])
    after = (final.get("number") or {}).get("rows", [])
    if len(before) != 1 or len(after) != 1:
        return False
    old, updated = before[0], after[0]
    # The unresolved order may receive a new explanation. Its review notices
    # are still delivered. Any actual row value or located payment use matters.
    if old.get("sales_order") or updated.get("sales_order"):
        return False
    for key in old.keys() | updated.keys():
        if key not in ("_field_issues", "_evidence") and old.get(key) != updated.get(key):
            return False
    first, last = old.get("_evidence", {}), updated.get("_evidence", {})
    try:
        order_proof = json.loads(last.get("resolution_sales_order") or "{}")
    except (ValueError, TypeError):
        return False
    if (not isinstance(order_proof, dict) or order_proof.get("sales_order_outcome") not in (None, "unresolved")
            or any(order_proof.get(key) for key in ("pi_use", "quote", "source", "role", "role_basis", "image_index"))):
        return False
    return all(first.get(key) == last.get(key) for key in first.keys() | last.keys()
               if key != "resolution_sales_order")


def apply_corrections(entries, items, state, current, warnings, workspace, changed, *, original_material=None):
    """同批筛掉已取代的旧费用；分批只更新能唯一绑定的旧行。"""
    if not changed:
        return {}, set()
    candidates = {}
    for entry in entries:
        if not entry.get("is_history"):
            candidates.setdefault(entry["origin"], []).append(entry)
    traces = {}
    for trace in state["row_traces"]:
        if trace.get("_origin_kind") == "email" and not trace.get("_superseded_by"):
            traces.setdefault(trace["_origin"], []).append(trace)
    removed = set()
    superseded = set()
    pending = set()
    edges = {}
    for key, new in items.items():
        claim = new.get("correction") or {}
        initial = new.get("pending_source_claim") or {}
        if claim.get("scope") in ("independent", "supplement") or (
            not claim and initial.get("scope") in ("independent", "supplement")
        ):
            continue
        if key not in changed and not (claim or new.get("reply_to_ids")):
            continue
        targets = locate(key, items, claim or initial)
        if key not in changed and not set(targets).intersection(changed):
            continue
        if key not in changed and not traces.get(key):
            continue
        if targets or claim:
            edges[key] = targets
    owners = {}
    for key, targets in edges.items():
        for old in targets:
            owners.setdefault(old, set()).add(key)

    def warn(new, title, message, level="important", action="请对照两封邮件和所列收费，在正式表内核对后更新。", quote=None):
        warnings.append({"source_name": new.get("source_name", ""), "title": title, "level": level,
                         "message": message, "location": "原邮件正文、被引邮件及相应账单",
                         "quote": quote if quote is not None else (new.get("correction") or {}).get("instruction_quote", ""),
                         "action": action})

    def block_paid(row, entry, location):
        if not _is_paid_status(row.get("payment_status")):
            return False
        removed.add(entry["id"])
        warn(new, "已付原行禁止更正",
             f"{location}，付款情况“{row['payment_status']}”，原款 {_payment_summary(row)}，"
             f"更正为 {_payment_summary(entry['row'])}。原行保留，未新增或覆盖。",
             action="请按退款或差额处理，不要新增或覆盖。")
        return True

    pool = [(None, row) for row in current]
    pool.extend((item, row) for item in entries if item.get("is_history")
                for row in item.get("group_rows") or [item["row"]])
    occupied = set()
    for key, targets in edges.items():
        new = items[key]
        claim = new.get("correction") or {}
        newer = candidates.get(key, [])
        explicit = claim.get("scope") in ("whole_request", "selected_charges")
        if not targets:
            if explicit:
                hits = [(h, row) for h, row in pool if len(newer) == 1 and _direct_match(row, newer[0]["row"], claim)]
                if len(hits) == 1:
                    hist, row = hits[0]
                    number = row["_excel_row"]
                    where = (hist["source_name"] if hist else "正式表") + f"第{number}行"
                    if block_paid(row, newer[0], where):
                        continue
                    warning = payment_change_warning(newer[0], where)
                    if warning:
                        removed.add(newer[0]["id"])
                        warnings.append(warning)
                        continue
                    slot = (hist["id"] if hist else None, number)
                    if slot not in occupied and not row.get("_shared_group"):
                        occupied.add(slot)
                        replacement = {"mode": "direct_match", "number": number,
                                       "sources": where + " → " + new.get("source_name", "")}
                        if hist:
                            replacement.update(target_history_id=hist["id"], target_source_row=number)
                        newer[0]["replacement"] = replacement
                        continue
                _mark_unlocated(newer, claim)
            elif claim.get("scope") == "uncertain":
                removed.update(entry["id"] for entry in newer)
                warn(new, "请款关系待核对", "被引旧邮件未定位，本封收费是否另行应付仍有疑点，本次未新增。")
            continue
        old_names = "、".join(items[k].get("source_name") or items[k].get("email_subject", "") for k in targets)
        old_titles = "、".join(items[k].get("email_subject", "") for k in targets)
        sources = f"{old_names}（{old_titles}） → {new.get('source_name', '')}（{new.get('email_subject', '')}）"
        def uncertain(reason):
            # 已经确定的收费保留；同批和分批均不另计关系仍有争议的更新件。
            removed.update(entry["id"] for entry in newer)
            if key not in changed:
                removed.update(e["id"] for k in targets for e in candidates.get(k, []))
            warn(new, "两封邮件的请款关系待核对", sources + "。" + reason + " 有争议的收费本次未另行计入。")
        if len(targets) != 1:
            if explicit and newer:
                _mark_unlocated(newer, claim)
            else:
                uncertain("关联到多封旧件，未能唯一确定更正对象。")
            continue
        old_key, = targets
        prior = candidates.get(old_key, [])
        saved = traces.get(old_key, [])
        olds = [e["row"] for e in prior] if prior else saved
        if not claim and new.get("awaiting_source_review") and newer and olds:
            old = items[old_key]
            initial = new.get("pending_source_claim") or {}
            direct_reply = bool(old.get("message_id") and old["message_id"] in new.get("reply_to_ids", []))
            if direct_reply or (initial and _target_bound(new, old, initial, old_body(old_key, items, workspace), olds)):
                # 初识不足以判断更新范围。整封暂缓才能在原文复核后安全重新定位各行。
                removed.update(entry["id"] for entry in newer)
                pending.add(key)
                warn(new, "原文复核未完成，关联新请款暂缓",
                     sources + "。旧件的收费保留，本封与旧件的收费关系及范围还未核实，本封本次未计入。",
                     action="请保留两封原件并重新运行以补完原文复核；核对所列收费是否替换或另有新增。",
                     quote=initial.get("instruction_quote", ""))
                continue
        if (len(owners[old_key]) != 1 or old_key in edges or key in owners):
            uncertain("存在多封相互关联的版本，请核对最终依据和涉及费用。")
            continue
        if (claim.get("scope") not in ("whole_request", "selected_charges") or
                not _target_bound(new, items[old_key], claim, old_body(old_key, items, workspace), olds)):
            uncertain("尚未取得能绑定两封原件的明确更正范围；回复关系仅用于定位。")
            continue
        if not (newer or traces.get(key)):
            uncertain("更新版尚无可用付款行，旧明细保留。")
            continue
        if (not newer and not olds and key not in changed and items[old_key].get("unchanged_saved_number_review")
                and new.get("saved") and new.get("pipeline_completed") and claim["scope"] == "whole_request"
                and len(traces.get(key, [])) == 1):
            trace, = traces[key]
            live = find_saved_row(trace, current, traces[key])
            if live is not None and all(same_value(field, trace.get(field), live.get(field))
                                        for field in FIELDS if field not in ("payment_status", "payment_time")):
                continue
        pairs = []
        valid_new = newer or [{"row": r} for r in traces[key]]
        if len(olds) == 1 and len(valid_new) == 1 and claim["scope"] == "whole_request":
            pairs = [(0, 0)]
        else:
            old_info = items[old_key]
            original_text = compact(old_info.get("peer_source_text") or old_body(old_key, items, workspace))
            if old_info.get("snapshot") is not None:
                original_text += compact("\n".join(part.text for part in old_info["snapshot"].content_view.parts if part.text))
            for link in claim["row_links"]:
                if not isinstance(link, dict):
                    continue
                number, quote = link.get("current_row"), compact(link.get("prior_charge_quote"))
                matches = [i for i, row in enumerate(olds) if quote and quote in original_text and quote in row_proof(row)]
                indexes = [i for i, e in enumerate(valid_new) if e["row"].get("_origin_index", i) == number]
                if type(number) is int and len(indexes) == 1 and len(matches) == 1:
                    pairs.append((indexes[0], matches[0]))
        if (pairs == [(0, 0)] and len(olds) == len(valid_new) == 1 and original_material
                and (claim["scope"] == "whole_request" or len(claim["row_links"]) == 1)
                and olds[0].get("_payment_order_anchors")):
            old_info = items[old_key]
            old_original = (AITextMaterial(old_info["source_name"], old_info["peer_source_text"])
                            if old_info.get("peer_source_text") else original_material(old_key, old_info, workspace))
            new_original = original_material(key, new, workspace)
            if old_original is not None and new_original is not None:
                originals = OrderUses((new_original, old_original), new.get("email_subject", ""))
                if newer:
                    _review_peer_order(newer[0]["row"], olds[0], originals, new.get("email_subject", ""))
                else:
                    # The update was saved before this old attachment arrived.
                    # Report against the actual live value; it may have been edited.
                    trace = valid_new[0]["row"]
                    live = find_saved_row(trace, current, traces[key])
                    if live is not None:
                        examined = {**trace, **live, "_field_issues": []}
                        _review_peer_order(examined, olds[0], originals, new.get("email_subject", ""))
                        for issue in examined.get("_field_issues", []):
                            warnings.append({"source_name": new.get("source_name", ""), "level": "important",
                                "title": "已保存更正行的销售订单用途待核实",
                                "location": f"正式表第{live['_excel_row']}行 · " + issue["source"],
                                "message": "旧版原件留有与本行有关的付款记录。表内现值已保留。",
                                "quote": issue["quote"], "action": "对照所列付款原句及本方订单资料核实后，按需在正式表更新。"})
        if prior and claim["scope"] == "whole_request":
            removed.update(e["id"] for e in prior)
            superseded.update(e["id"] for e in prior)
        elif not olds and newer and old_key in state["emails"] and not saved:
            # 用户先前明确排除过旧行时不凭空重新登记。
            _mark_unlocated(newer, claim)
            continue
        elif (not pairs or len({n for n, _ in pairs}) != len(pairs) or
              len({o for _, o in pairs}) != len(pairs) or
              (claim["scope"] == "selected_charges" and len(pairs) != len(claim["row_links"])) or
              (not prior and claim["scope"] == "whole_request" and len(pairs) != len(olds))):
            if newer and not prior:
                _mark_unlocated(newer, claim)
            else:
                uncertain("无法把更新费用与旧版逐笔对应。")
            continue
        elif prior:
            removed.update(prior[o]["id"] for _, o in pairs)
            superseded.update(prior[o]["id"] for _, o in pairs)
        else:
            if not newer:
                continue
            locations = [find_saved_row(olds[o], current, saved) for _, o in pairs]
            if (any(row is None for row in locations) or
                    len({r["_excel_row"] for r in locations}) != len(locations)):
                _mark_unlocated(newer, claim)
                continue
            for (n, o), row in zip(pairs, locations):
                if block_paid(row, newer[n], f"正式表第{row['_excel_row']}行"):
                    continue
                if (None, row["_excel_row"]) in occupied:
                    _mark_unlocated([newer[n]], claim)
                    continue
                occupied.add((None, row["_excel_row"]))
                old_row, updated_row = olds[o], newer[n]["row"]
                baseline = {**old_row, **old_row.get("_model_baseline", {})}
                conflicts = [field for field in FIELDS
                             if field not in ("payment_status", "payment_time")
                             and not same_value(field, baseline.get(field), updated_row.get(field))
                             and not same_value(field, baseline.get(field), row.get(field))
                             and not same_value(field, updated_row.get(field), row.get(field))]
                if conflicts:
                    removed.add(newer[n]["id"])
                    warn(new, "更正与正式表人工值冲突", sources + f"。表内第{row['_excel_row']}行人工值与更新原件有差异：" +
                         "、".join(HEADERS[FIELDS.index(field)] for field in conflicts) + "；旧行保留。")
                else:
                    newer[n]["replacement"] = {"mode": "trace", "origin": old_key, "trace": old_row,
                        "number": row["_excel_row"], "sources": sources}
        if prior:
            warn(new, "旧版请款已被更正", sources + "。仅列入有效版本的相应收费。", "general",
                 "请按更新邮件与账单核对有效行。")
    entries[:] = [entry for entry in entries if entry["id"] not in removed]
    effects = {key: ("原文复核未完成，关联新请款暂缓" if key in pending
                  else "旧版费用已全部被更正" if all(entry["id"] in superseded for entry in values)
                  else "部分旧费用已被更正" if any(entry["id"] in superseded for entry in values)
                  else "更正关系或正式表存在疑点，仅提示核对")
            for key, values in candidates.items() if any(entry["id"] in removed for entry in values)}
    return effects, pending
