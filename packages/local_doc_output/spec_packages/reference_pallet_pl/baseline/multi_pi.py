"""Source-owned PI extraction and deterministic assembly of several invoices."""
from concurrent.futures import ThreadPoolExecutor, as_completed
from contextvars import copy_context
from copy import copy, deepcopy
from pathlib import Path
import json
import time

from .implementation import InvoicePLValidationError
from .local_review import generate, review, RUN_SECONDS
from .semantic_data import HEADERS, rows, normalize_references
from .notices import bind
from .components import expand
from .routing import FACTORY_ENVELOPE, assemble, groups, readonly_pi_view, _scoped_entries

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


def combine_pi_results(values):
    """Keep one complete header and all source-owned detail/charge rows."""
    first_source, first = values[0]
    result = deepcopy(first)
    invoice = result.setdefault("invoice", {})
    invoice["lines"], invoice["additional_charges"] = [], []
    result["notices"], result["review_requests"] = [], []
    result["_pi_source_summaries"] = []
    result["_pi_id_map"] = {}
    result["_incomplete_pi_sources"] = []
    numbers = []
    header_keys = HEADERS + ("shipped_from", "shipped_to", "currency", "customer_code", "shipped_per", "container_no", "footer_text", "invoice_date")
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
            from .feedback import LABELS
            for key in header_keys:
                if current.get(key) != invoice.get(key):
                    result["notices"].append({"paths": ["/invoice/" + key], "source_name": first_source,
                        "level": "important", "category": "identity", "status": "difference",
                        "reason": f"多份 PI 的{LABELS.get(key, '表头信息')}不一致。表头表尾整体采用 {first_source}；本字段采用 {invoice.get(key)!r}，{source} 为 {current.get(key)!r}。",
                        "suggestion": "如需采用另一份 PI 的表头表尾，请调整 PI 输入顺序后重新生成。"})
        for number in rows(current.get("pi_numbers")) or [current.get("pi_no")]:
            if isinstance(number, str) and number.strip() and number not in numbers:
                numbers.append(number)
        result["_pi_source_summaries"].append({"source_name": source, "invoice": deepcopy(current),
                                               "line_start": base, "line_count": len(invoice["lines"]) - base})
    result["_expanded_parent_ids"] = list({old for _, value in values for old in rows(value.get("_expanded_parent_ids"))})
    for old in result["_expanded_parent_ids"]:
        result["_pi_id_map"][old] = None
    invoice["pi_numbers"] = numbers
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
    joint = policy.get("mode", "adaptive") != "grouped" and total_chars <= policy.get("joint_input_chars", 50000)
    extracted, entries = {}, []
    if joint:
        prompt = (directory / "prompt.txt").read_text(encoding="utf-8") + PI_ENVELOPE + FACTORY_ENVELOPE
        prompt += "\nSHIPPING_PI_SOURCES " + json.dumps(names, ensure_ascii=False)
        prompt += historical_guidance(package, materials)
        response, _ = generate(service, prompt, materials, deadline, stage="invoice-multi-joint", evidence=events,
                               effort=effort, repair_effort=repair_effort)
        extracted = scoped_pis(response, names)
        entries = _scoped_entries(response, [m.source_name for m in packing])
    else:
        pi_batches = groups(tuple(lookup[n] for n in names), policy.get("group_input_chars", 18000))
        def extract_pis(i, batch):
            local_events = []
            response, _ = generate(service, (directory / "pi_prompt.txt").read_text(encoding="utf-8") + PI_ENVELOPE,
                                    batch, deadline, stage=f"invoice-pi-group-{i + 1}", evidence=local_events,
                                    effort=effort, repair_effort=repair_effort)
            return i, scoped_pis(response, [m.source_name for m in batch]), local_events
        with ThreadPoolExecutor(max_workers=min(max_concurrency, len(pi_batches)), thread_name_prefix="invoice-pi") as executor:
            pending = [executor.submit(copy_context().run, extract_pis, i, batch) for i, batch in enumerate(pi_batches)]
            results = [f.result() for f in as_completed(pending)]
        for _, scoped, local_events in sorted(results):
            extracted.update(scoped); events.extend(local_events)
    for name in names:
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
        scoped = copy(package)
        scoped._shipping_source_name = name
        scoped._shipping_source_names = (name,)
        value = normalize_references(scoped, value)
        value["notices"] = bind(value.get("notices"), name)
        for request in rows(value.get("review_requests")):
            if isinstance(request, dict):
                request["source_name"] = name
        value, evidence = review(scoped, service, value, (lookup[name],), name, deadline,
                                 visual_service=visual_service, reasoning_effort=repair_effort)
        reviews.extend(evidence)
        value, scoped._review_warnings = expand(value, getattr(scoped, "_review_warnings", []))
        base = sum(len(rows(v.get("invoice", {}).get("lines"))) for _, v in values)
        charge_base = sum(len(rows(v.get("invoice", {}).get("additional_charges"))) for _, v in values)
        pi_warnings.extend({**warning, "path": offset_path(warning["path"], base, charge_base), "source_name": name}
            for warning in getattr(scoped, "_review_warnings", []))
        values.append((name, value))
    pi = combine_pi_results(values)
    prompt = (directory / "factory_pl_prompt.txt").read_text(encoding="utf-8") + FACTORY_ENVELOPE
    prompt += "\nREAD_ONLY_PI_FACTS_BEGIN\n" + json.dumps(readonly_pi_view(pi), ensure_ascii=False) + "\nREAD_ONLY_PI_FACTS_END"
    batches = groups(packing, policy.get("group_input_chars", 18000))
    concurrency = min(max_concurrency, len(batches))
    def work(i, batch):
        local_events = []
        value, _ = generate(service, prompt + historical_guidance(package, batch), batch, deadline, stage=f"packing-group-{i + 1}", evidence=local_events,
                            effort=effort, repair_effort=repair_effort)
        return i, _scoped_entries(value, [m.source_name for m in batch]), local_events
    if joint:
        concurrency = 1
        for _, entry in entries:
            for j, row in enumerate(rows(entry["packing_list"].get("lines"))):
                if isinstance(row, dict) and row.get("matched_invoice_line_id") is not None:
                    old_id = str(row["matched_invoice_line_id"])
                    row["matched_invoice_line_id"] = pi["_pi_id_map"].get(old_id)
                    if old_id in pi["_expanded_parent_ids"]:
                        row["source_pi_ref"] = None
                        entry.setdefault("review_requests", []).append({"paths": [f"/packing_list/lines/{j}/matched_invoice_line_id"],
                            "component_rebind": True, "reason": "原PI母行已展开为分别包装组件，旧关联失效，请依据原件与最终PI组件重新对应，保留箱单本身数量。"})
    else:
        completed = []
        with ThreadPoolExecutor(max_workers=concurrency, thread_name_prefix="invoice-packing") as executor:
            pending = [executor.submit(copy_context().run, work, i, batch) for i, batch in enumerate(batches)]
            for future in as_completed(pending):
                completed.append(future.result())
        for _, scoped, local_events in sorted(completed):
            entries.extend(scoped); events.extend(local_events)
    result = assemble(pi, entries, names[0])
    for key in ("_pi_source_summaries", "_header_source_name", "_incomplete_pi_sources"):
        result[key] = pi[key]
    # The PI fields were already reviewed against their own complete originals.
    result, evidence = review(package, service, result, materials, names[0], deadline,
                              visual_service=visual_service, reasoning_effort=repair_effort,
                              already_reviewed=names, frozen_invoice=True)
    reviews.extend(evidence)
    package._review_warnings.extend(pi_warnings)
    return result, {"policy": "invoice-pl-adaptive:v2", "route": "joint" if joint else "grouped",
                    "input_characters": total_chars,
                    "shipping_pi_count": len(names), "packing_source_count": len(packing),
                    "group_sizes": [len(b) for b in batches], "effective_concurrency": concurrency,
                    "stages": events, "reviews": reviews,
                    "logical_generation_calls": len(events) + sum(e.get("review", False) for e in reviews),
                    "elapsed_ms": round((time.monotonic() - started) * 1000),
                    "run_timeout_ms": int(run_timeout_seconds * 1000)}
