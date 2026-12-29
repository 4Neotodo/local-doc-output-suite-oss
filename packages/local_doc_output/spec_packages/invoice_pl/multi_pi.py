"""Source-owned PI extraction and deterministic assembly of several invoices."""
from concurrent.futures import ThreadPoolExecutor
from contextvars import copy_context
from copy import copy, deepcopy
from pathlib import Path
import json
import time

from . import second_read, second_read_settle
from .implementation import InvoicePLValidationError
from .local_review import generate, review, short_question, RUN_SECONDS
from .semantic_data import HEADERS, identity, rows, normalize_references
from .notices import bind
from .components import expand
from .routing import FACTORY_ENVELOPE, READ_ONLY_PI_END, assemble, groups, readonly_pi_view, _scoped_entries

PI_ENVELOPE = '''
多个出货PI分别返回 pi_results:[{source_name:输入原文件名,invoice:本文件发票事实,packing_list:{shipped_from_country,shipped_to_country},notices,review_requests}]。
每个Shipping PI来源恰好一个对象，不从文件名取业务值。全部PI明细line_id在本次响应中全局唯一；箱单matched_invoice_line_id只能指向这些真实ID。
所有对象完整识别，不能因为同构或样式相同省略。每对象中的notice/review路径从/invoice/lines/0起。
'''


def offset_path(path, line_base, charge_base):
    bits = path.split("/")
    if len(bits) > 3 and bits[1] == "invoice" and bits[2] in {"lines", "additional_charges"} and bits[3].isdigit():
        bits[3] = str(int(bits[3]) + (line_base if bits[2] == "lines" else charge_base))
    return "/".join(bits)


def scoped_pis(value, names):
    result = {}
    for name in names:
        candidates = [v for v in rows(value.get("pi_results")) if isinstance(v, dict) and v.get("source_name") == name]
        result[name] = deepcopy(candidates[0]) if len(candidates) == 1 else (deepcopy(value) if len(names) == 1 and isinstance(value.get("invoice"), dict) else {"invoice": {"lines": []}})
    return result


def lines_of(value, section):
    return rows(value[section].get("lines")) if isinstance(value.get(section), dict) else []


def _places(extracted):
    """各 PI 明细的 {内部行号: (来源, 原件行追溯, 同一原件行内的次序)}；行号重复的不取。"""
    found, seen, repeated = {}, {}, set()
    for source, value in extracted.items():
        for row in lines_of(value, "invoice"):
            if not isinstance(row, dict) or row.get("line_id") is None:
                continue
            ref = row.get("source_ref")
            ref = [ref.get("worksheet_name"), ref.get("physical_row")] if isinstance(ref, dict) else ref
            if not isinstance(ref, (list, str)):
                continue
            parsed = identity(ref) if isinstance(ref, str) else None
            place = (source, json.dumps([parsed.worksheet_name, parsed.physical_row] if parsed else ref, ensure_ascii=False))
            seen[place] = seen.get(place, -1) + 1
            key = str(row["line_id"])
            repeated.update({key} & found.keys())
            found[key] = (*place, seen[place])
    return {key: place for key, place in found.items() if key not in repeated}


def link_maps(extracted, second):
    """联合识别的两次读取各用自己的行号：按原件行把它们都对到基准的行号，供关联比对。"""
    mine = _places(extracted)
    by_place = {place: key for key, place in mine.items()}
    return {key: key for key in mine}, {key: by_place[place] for key, place in _places(second).items() if place in by_place}


# 多份 PI 表头表尾差异中，涉及这些项时为重要，其余为一般（规格“提示分级表”）。
CRITICAL_HEADER_KEYS = ("customer_name", "currency", "delivery_term", "shipped_from", "shipped_to",
                        "footer_text", "invoice_no", "customer_code")


def _plain(value):
    return "（空）" if value is None else " ".join(str(value).split())


def _different_text(entries):
    """Single-line values are shown whole; long text shows only lines not shared by all files."""
    if not any(isinstance(v, str) and "\n" in v.strip() for _, v in entries):
        return "；".join(f"{source}：{_plain(value)}" for source, value in entries)
    lines = [[l.strip() for l in str(v or "").splitlines() if l.strip()] for _, v in entries]
    shared = set(lines[0]).intersection(*map(set, lines[1:]))
    parts = []
    for (source, _), own in zip(entries, lines):
        unique = [l for l in own if l not in shared]
        parts.append(f"{source}：{' / '.join(unique) if unique else '（无独有的行）'}")
    return "；".join(parts) if any(l not in shared for own in lines for l in own) else None


def header_difference_warning(values, differences):
    """One notice for all header/footer differences between several PI files."""
    if not differences:
        return None
    from .feedback import LABELS
    first_source, first = values[0]
    first_invoice = first.get("invoice", {})
    ordered = []
    for key in dict.fromkeys(k for k, *_ in differences):
        entries = [(first_source, first_invoice.get(key))] + [(s, v) for k, _, s, v in differences if k == key]
        shown = _different_text(entries)
        if shown:
            ordered.append((key, f"{LABELS.get(key, key)}（{shown}）"))
    if not ordered:
        return None
    level = "important" if any(k in CRITICAL_HEADER_KEYS for k, _ in ordered) else "general"
    # 不挂在任何一个表头字段的路径上，避免被该字段自己的模型说明顶替。
    return {"path": "/invoice/header_difference", "source_name": first_source, "review": False,
            "code": "PI_HEADER_DIFFERS", "level": level, "category": "identity", "kind": "conflict", "status": "difference",
            "title": "多份 PI 的表头表尾不同",
            "reason": f"本票有 {len(values)} 份 PI，PI 号和客户合同号已按输入顺序并列，其余表头表尾整体采用第一份（{first_source}）。以下各项与其他 PI 不同："
                      + "；".join(text for _, text in ordered) + "。",
            "suggestion": "如需采用另一份 PI 的表头表尾，把该 PI 文件改名，使其按文件名排到最前，再重新生成。",
            "effect": "本次表头表尾整体采用第一份 PI 的内容。"}


def _mark_without_po(invoice):
    """多份 PI 合并出票时，唛头去掉各 PI 自己的客户 PO 号，标签与其余各行照原样（§3）。

    PO 号原文由模型在 shipping_mark_po_numbers 中给出；程序只删唛头里确实印着的这段文字。"""
    numbers = [n.strip() for n in rows(invoice.get("shipping_mark_po_numbers")) if isinstance(n, str) and n.strip()]
    for key in ("main_mark", "side_mark"):
        mark = invoice.get(key)
        if not numbers or not isinstance(mark, str):
            continue
        kept = []
        for line in mark.splitlines():
            for number in sorted(numbers, key=len, reverse=True):
                line = line.replace(number, "")
            kept.append(line.rstrip())
        invoice[key] = "\n".join(kept)


def combine_pi_results(values):
    """Keep one complete header and all source-owned detail/charge rows."""
    first_source, first = values[0]
    if len(values) > 1:
        values = [(source, deepcopy(value)) for source, value in values]
        for _, value in values:
            if isinstance(value.get("invoice"), dict):
                _mark_without_po(value["invoice"])
        first = values[0][1]
    result = deepcopy(first)
    invoice = result.setdefault("invoice", {})
    invoice["lines"], invoice["additional_charges"] = [], []
    result["notices"], result["review_requests"] = [], []
    result["_pi_source_summaries"] = []
    result["_pi_id_map"] = {}
    result["_incomplete_pi_sources"] = []
    numbers, contracts = [], []
    # PI 号、客户合同号按并列处理，单据日期不取 PI 日期，均不作为表头差异。
    header_keys = tuple(k for k in HEADERS if k not in ("pi_no", "customer_contract_no")) + (
        "shipped_from", "shipped_to", "currency", "customer_code", "shipped_per", "container_no", "footer_text")
    differences = []
    for index, (source, value) in enumerate(values):
        current = value.get("invoice", {})
        if not any(isinstance(r, dict) for r in rows(current.get("lines"))):
            result["_incomplete_pi_sources"].append(source)
        base = len(invoice["lines"])
        charge_base = len(invoice["additional_charges"])
        for j, row in enumerate(rows(current.get("lines"))):
            if not isinstance(row, dict):
                continue
            item = deepcopy(row)
            item.update(line_id=f"pi-{index + 1}-line-{j + 1}", _source_name=source)
            item["currency"] = item.get("currency") or current.get("currency")
            old_id = str(row.get("line_id")) if row.get("line_id") is not None else None
            if old_id:
                result["_pi_id_map"][old_id] = item["line_id"] if old_id not in result["_pi_id_map"] else None
            invoice["lines"].append(item)
        for row in rows(current.get("additional_charges")):
            if isinstance(row, dict):
                invoice["additional_charges"].append({**deepcopy(row), "_source_name": source,
                    "currency": row.get("currency") or current.get("currency")})
        for notice in bind(value.get("notices"), source):
            paths = []
            for path in notice["paths"]:
                bits = path.split("/")
                if len(bits) > 3 and bits[1] == "invoice" and bits[2] in {"lines", "additional_charges"} and bits[3].isdigit():
                    bits[3] = str(int(bits[3]) + (base if bits[2] == "lines" else charge_base))
                    path = "/".join(bits)
                elif index and path.startswith("/invoice/"):
                    # Header selection is reported separately; peer headers do
                    # not own the selected header's blank/value explanation.
                    continue
                paths.append(path)
            if paths:
                result["notices"].append({**notice, "paths": paths})
        if index:
            for key in header_keys:
                if current.get(key) != invoice.get(key):
                    differences.append((key, index, source, current.get(key)))
        contract = rows(current.get("_customer_contract_parts")) or [current.get("customer_contract_no")]
        for number in contract:
            if isinstance(number, str) and number.strip() and number not in contracts:
                contracts.append(number)
        for number in rows(current.get("pi_numbers")) or [current.get("pi_no")]:
            if isinstance(number, str) and number.strip() and number not in numbers:
                numbers.append(number)
        result["_pi_source_summaries"].append({"source_name": source, "invoice": deepcopy(current),
                                               "line_start": base, "line_count": len(invoice["lines"]) - base})
    result["_expanded_parent_ids"] = list({old for _, value in values for old in rows(value.get("_expanded_parent_ids"))})
    for old in result["_expanded_parent_ids"]:
        result["_pi_id_map"][old] = None
    invoice["pi_numbers"] = numbers
    # 多份 PI 时只有“PI 号”和“客户合同号”按输入顺序并列去重；其余表头仍取第一份。
    if numbers:
        invoice["pi_no"] = ", ".join(numbers)
    if contracts:
        invoice["customer_contract_no"] = ", ".join(contracts)
        invoice["_customer_contract_parts"] = list(contracts)
    result["_header_difference"] = header_difference_warning(values, differences)
    invoice.pop("source_summary", None)
    result["_header_source_name"] = first_source
    return result


def structure(package, service, source_materials, *, shipping_source_names,
              max_concurrency=1, visual_service=None, run_timeout_seconds=RUN_SECONDS, policy):
    materials = package._bind_source_materials(source_materials, enforce_request_image_limits=False)
    names = tuple(shipping_source_names)
    lookup = {m.source_name: m for m in materials}
    if not names or len(set(names)) != len(names) or any(n not in lookup for n in names):
        raise InvoicePLValidationError("bound Shipping PI materials required", code="INPUT_ROLE_INVALID")
    from .source_roles import historical_guidance
    packing = tuple(m for m in materials if m.source_name not in names)
    if not packing or type(max_concurrency) is not int or max_concurrency < 1:
        raise InvoicePLValidationError("packing sources required", code="INPUT_ROLE_INVALID")
    package._shipping_source_name = names[0]
    package._shipping_source_names = names
    started = time.monotonic(); deadline = started + run_timeout_seconds
    directory = Path(__file__).parent
    events, reviews, values, pi_warnings = [], [], [], []
    effort, repair_effort = policy.get("initial_effort"), policy.get("review_effort")
    total_chars = sum(len(m.content) for m in materials)

    def scoped_package(name):
        scoped = copy(package)
        scoped._shipping_source_name = name
        scoped._shipping_source_names = (name,)
        scoped._peer_pi = name != names[0]       # 表头表尾取第一份（§3），其他份的表头空白不追问
        return scoped
    joint = policy.get("mode", "adaptive") != "grouped" and total_chars <= policy.get("joint_input_chars", 50000)
    extracted, entries, second_pis, second_entries = {}, [], {}, {}
    double = policy.get("second_read") is True             # 每个首答请求同时发两次，第二次只用来比对

    def read(jobs, reserve):
        results = second_read.read_all(jobs, service=service, double=double, max_concurrency=max_concurrency, deadline=deadline,
                                       run_seconds=run_timeout_seconds, reserve=reserve + second_read.SPARE_REQUESTS)
        reviews.extend({"second_read_missed": missed} for *_, missed in results if missed)
        return [result[:3] for result in results]

    def job(prompt, batch, stage):
        def call(suffix, until, local_events):
            return generate(service, prompt, batch, until, stage=stage, evidence=local_events,
                            effort=effort, repair_effort=repair_effort, group=stage + suffix)[0]
        return call

    def settle(comparisons):
        """两次读取不同的项逐来源出短题裁定并就地采用；未能确认的给重要提示。"""
        local = []
        records, notes = second_read_settle.settle(comparisons, lambda question, sources, *, group, reason: short_question(
            service, deadline, local, question, sources, group=group, reason=reason, effort=repair_effort), max_concurrency)
        reviews.extend(local)
        reviews.extend({"second_read": record} for record in records)
        pi_warnings.extend(notes)

    def compare_entries(links, layout):
        return [second_read.compare_packing(package, source, entry, second_entries[source], lookup[source], links, layout=layout)
                for source, entry in entries if source in second_entries and lines_of(entry, "packing_list") and lines_of(second_entries[source], "packing_list")]
    if joint:
        prompt = (directory / "prompt.txt").read_text(encoding="utf-8") + PI_ENVELOPE + FACTORY_ENVELOPE
        prompt += "\nSHIPPING_PI_SOURCES " + json.dumps(names, ensure_ascii=False)
        prompt += historical_guidance(package, materials)
        sources = [m.source_name for m in packing]
        (response, peer, events), = read([job(prompt, materials, "invoice-multi-joint")], len(materials))
        extracted, entries = scoped_pis(response, names), _scoped_entries(response, sources)
        if peer is not None:
            second_pis, second_entries = scoped_pis(peer, names), dict(_scoped_entries(peer, sources))
            complete = [sum(bool(lines_of(v, "invoice")) for v in pis.values()) + sum(bool(lines_of(e, "packing_list")) for e in parts)
                        for pis, parts in ((extracted, dict(entries).values()), (second_pis, second_entries.values()))]
            if complete[1] > complete[0]:                  # 第一次漏了整份来源的明细而第二次没有：以第二次为基准
                extracted, second_pis = second_pis, extracted
                entries, second_entries = list(second_entries.items()), dict(entries)
    else:
        pi_batches = groups(tuple(lookup[n] for n in names), policy.get("group_input_chars", 18000))
        pi_prompt = (directory / "pi_prompt.txt").read_text(encoding="utf-8") + PI_ENVELOPE
        results = read([job(pi_prompt, batch, f"invoice-pi-group-{i + 1}") for i, batch in enumerate(pi_batches)],
                       len(groups(packing, policy.get("group_input_chars", 18000))) + len(materials))
        for batch, (response, peer, local_events) in zip(pi_batches, results):
            batch_names = [m.source_name for m in batch]
            extracted.update(scoped_pis(response, batch_names)); events.extend(local_events)
            if peer is not None:
                peers = scoped_pis(peer, batch_names)
                # 一次没有返回某份来源的明细、另一次有：用有的那次，这份来源不比对。
                extracted.update({name: peers[name] for name in batch_names if not lines_of(extracted[name], "invoice") and lines_of(peers[name], "invoice")})
                second_pis.update({name: value for name, value in peers.items() if value is not extracted[name]})
    links = link_maps(extracted, second_pis)               # 裁定可能增减明细，先按两次的原始返回对好行号
    comparisons = [second_read.compare_pi(scoped_package(name), name, extracted[name], second_pis[name], lookup[name], peer=name != names[0])
                   for name in names if name in second_pis and lines_of(extracted[name], "invoice") and lines_of(second_pis[name], "invoice")]
    if joint:
        comparisons += compare_entries(links, extracted[names[0]]["invoice"].get("customer_code") if isinstance(extracted[names[0]].get("invoice"), dict) else None)
    settle(comparisons)

    def review_one(name):
        value = extracted[name]
        if not isinstance(value.get("invoice"), dict):
            value["invoice"] = {"lines": []}
        if not isinstance(value.get("packing_list"), dict):
            value["packing_list"] = {"lines": []}
        if not rows(value["invoice"].get("lines")):
            value.setdefault("review_requests", []).append({"paths": ["/invoice/lines"], "source_name": name,
                "reason": "这份已提供的出货 PI 未返回可用明细，请从本文件恢复全部明细及表头。"})
        for row in rows(value["invoice"].get("lines")) + rows(value["invoice"].get("additional_charges")):
            if isinstance(row, dict):
                row["_source_name"] = name
        scoped = scoped_package(name)
        value = normalize_references(scoped, value)
        value["notices"] = bind(value.get("notices"), name)
        for request in rows(value.get("review_requests")):
            if isinstance(request, dict):
                request["source_name"] = name
        value, evidence = review(scoped, service, value, (lookup[name],), name, deadline,
                                 visual_service=visual_service, reasoning_effort=repair_effort)
        value, scoped._review_warnings = expand(value, getattr(scoped, "_review_warnings", []))
        return name, value, evidence, scoped._review_warnings

    # Each PI review owns its own value and package copy. Run them within the
    # concurrency cap and merge in input order; line/charge offsets depend on
    # that order, so they are computed in the merge, not in the workers.
    with ThreadPoolExecutor(max_workers=min(max_concurrency, len(names)), thread_name_prefix="invoice-pi-review") as executor:
        pending = [executor.submit(copy_context().run, review_one, name) for name in names]
        reviewed = [f.result() for f in pending]
    for name, value, evidence, review_warnings in reviewed:
        reviews.extend(evidence)
        base = sum(len(rows(v.get("invoice", {}).get("lines"))) for _, v in values)
        charge_base = sum(len(rows(v.get("invoice", {}).get("additional_charges"))) for _, v in values)
        pi_warnings.extend({**warning, "path": offset_path(warning["path"], base, charge_base), "source_name": name}
            for warning in review_warnings)
        values.append((name, value))
    pi = combine_pi_results(values)
    header_warning = pi.pop("_header_difference", None)
    prompt = (directory / "factory_pl_prompt.txt").read_text(encoding="utf-8") + FACTORY_ENVELOPE
    prompt += "\nREAD_ONLY_PI_FACTS_BEGIN\n" + json.dumps(readonly_pi_view(pi), ensure_ascii=False) + READ_ONLY_PI_END
    batches = groups(packing, policy.get("group_input_chars", 18000))
    concurrency = min(max_concurrency, len(batches))
    if joint:
        concurrency = 1
        for _, entry in entries:
            for j, row in enumerate(rows(entry["packing_list"].get("lines"))):
                if isinstance(row, dict) and row.get('zero_invoice_line_id') is not None:
                    row['zero_invoice_line_id'] = pi['_pi_id_map'].get(str(row['zero_invoice_line_id']))
                if isinstance(row, dict) and row.get("matched_invoice_line_id") is not None:
                    old_id = str(row["matched_invoice_line_id"])
                    row["matched_invoice_line_id"] = pi["_pi_id_map"].get(old_id)
                    if {old_id, row.get("_second_read_match")} & set(pi["_expanded_parent_ids"]):
                        row.pop("_second_read_match", None)   # 母行已展开为组件：两次的旧关联都失效，由组件重绑复核
                    if old_id in pi["_expanded_parent_ids"]:
                        row["source_pi_ref"] = None
                        entry.setdefault("review_requests", []).append({"paths": [f"/packing_list/lines/{j}/matched_invoice_line_id"],
                            "component_rebind": True, "reason": "原PI母行已展开为分别包装组件，旧关联失效，请依据原件与最终PI组件重新对应，保留箱单本身数量。"})
                if isinstance(row, dict) and row.get("_second_read_match") is not None:
                    row["_second_read_match"] = pi["_pi_id_map"].get(row["_second_read_match"])
    else:
        results = read([job(prompt + historical_guidance(package, batch), batch, f"packing-group-{i + 1}") for i, batch in enumerate(batches)], len(materials))
        for batch, (response, peer, local_events) in zip(batches, results):
            sources = [m.source_name for m in batch]
            events.extend(local_events)
            peers = dict(_scoped_entries(peer, sources)) if peer is not None else {}
            for source, entry in _scoped_entries(response, sources):
                if source in peers and not lines_of(entry, "packing_list") and lines_of(peers[source], "packing_list"):
                    entry = peers.pop(source)
                entries.append((source, entry))
            second_entries.update(peers)
        ids = {str(r["line_id"]): r["line_id"] for r in rows(pi["invoice"].get("lines")) if isinstance(r, dict) and r.get("line_id") is not None}
        settle(compare_entries((ids, ids), pi["invoice"].get("customer_code")))
    result = assemble(pi, entries, names[0])
    for key in ("_pi_source_summaries", "_header_source_name", "_incomplete_pi_sources"):
        result[key] = pi[key]
    # The PI fields were already reviewed against their own complete originals.
    result, evidence = review(package, service, result, materials, names[0], deadline,
                              visual_service=visual_service, reasoning_effort=repair_effort,
                              already_reviewed=names, frozen_invoice=True,
                              max_concurrency=max_concurrency)
    reviews.extend(evidence)
    package._review_warnings.extend(pi_warnings)
    if header_warning:
        package._review_warnings.append(header_warning)
    return result, {"policy": "invoice-pl-adaptive:v2", "route": "joint" if joint else "grouped",
                    "input_characters": total_chars,
                    "shipping_pi_count": len(names), "packing_source_count": len(packing),
                    "group_sizes": [len(b) for b in batches], "effective_concurrency": concurrency,
                    "stages": events, "reviews": reviews,
                    "logical_generation_calls": len(events) + sum(e.get("review", False) for e in reviews),
                    "elapsed_ms": round((time.monotonic() - started) * 1000),
                    "run_timeout_ms": int(run_timeout_seconds * 1000)}
