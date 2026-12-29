"""Whole-file joint/group scheduling; business extraction stays with the model."""
from concurrent.futures import ThreadPoolExecutor, as_completed
from contextvars import copy_context
from copy import deepcopy
from pathlib import Path
import json
import time

from local_doc_output.source_materials import validate_ai_text_materials
from .local_review import generate, review, RUN_SECONDS
from .semantic_data import rows
from .notices import bind
from .implementation import InvoicePLValidationError

# 箱单阶段只读 PI 事实之后的收尾：实跑中箱单答复常把 PI 事实回抄成顶层 invoice（1.8–2.7 万字符，程序不使用，带回抄的组明显更慢）。
READ_ONLY_PI_END = "\nREAD_ONLY_PI_FACTS_END\n只读PI事实仅供关联，答复中不要回抄；本阶段不返回invoice。"
FACTORY_ENVELOPE = '''
本次包含多份独立工厂文件。返回 factory_results:[{source_name:原文件名,packing_list:{lines:本文件全部明细,source_summaries:本文件汇总},notices:本文件说明,review_requests:本文件疑点}]。
每份Factory PL恰好一个对象，按输入顺序；对象内部路径从/packing_list/lines/0开始。
文件名仅标记输入来源，不从文件名推断业务号。不同文件独立包装组，不能把同名托号合并。全票invoice明细ID唯一供各文件关联。
原prompt的packing_list.lines放入对应factory_results对象，顶层packing_list仅保留起运/目的国。
不得只返回第一份箱单，不得把重复格式当重复文件省略；不可读文件仍给对象及具体review_requests。
'''


def readonly_pi_view(value):
    """Only semantic matching facts; source references remain frozen in the PI result."""
    invoice = value.get("invoice", {})
    line_keys = ("line_id", "pi_no", "item_no", "description_group", "description", "specification", "packaging_method", "customer_po_no", "quantity", "unit_price", "factory_code", "source_line_no", "source_pi_line_no", "ref_header", "quantity_cell", "our_item_no", "pricing_group_id", "pricing_quantity", "pricing_unit", "quantity_unit")
    # pi_no 与 pi_numbers 一并给出：箱单按票号分段时，模型据此判断标签是否本票号。
    # 提示词允许模型省略：给了 source_ref 的 source_line_no、单一 PI 号文件的逐行 pi_no；这里按原值补回，箱单模型看到的事实不变。
    numbers = list(dict.fromkeys(n.strip() for n in [*rows(invoice.get("pi_numbers")), *str(invoice.get("pi_no") or "").split(",")]
                                 if isinstance(n, str) and n.strip()))

    def filled(row):
        item = {key: deepcopy(row[key]) for key in line_keys if key in row and row[key] is not None}
        if "pi_no" not in item and len(numbers) == 1:
            item["pi_no"] = numbers[0]
        if "source_line_no" not in item and (line := _physical_row(row.get("source_ref"))) is not None:
            item["source_line_no"] = line
        return item
    return {"invoice_no": invoice.get("invoice_no"), "pi_no": invoice.get("pi_no"), "pi_numbers": invoice.get("pi_numbers"),
            "lines": [{**filled(row), "factory_po_no": deepcopy(row.get("factory_po_no", row.get("po_no")))}
                      for row in rows(invoice.get("lines")) if isinstance(row, dict)]}


def _physical_row(ref):
    """模型紧凑追溯 [工作表, 行]、对象或已规范的行令牌中的物理行号。"""
    if isinstance(ref, list) and len(ref) == 2 and type(ref[1]) is int:
        return ref[1]
    if isinstance(ref, dict) and type(ref.get("physical_row")) is int:
        return ref["physical_row"]
    from .semantic_data import identity
    parsed = identity(ref)
    return parsed.physical_row if parsed else None


def groups(materials, target):
    """Stable whole-file groups; never cut a workbook at arbitrary text offsets."""
    result, current, count = [], [], 0
    for material in materials:
        size = len(material.content)
        if current and count + size > target:
            result.append(tuple(current)); current, count = [], 0
        current.append(material); count += size
    if current:
        result.append(tuple(current))
    return result


def _scoped_entries(response, sources):
    entries = rows(response.get("factory_results"))
    result = []
    for source in sources:
        candidates = [(i, entry) for i, entry in enumerate(entries) if isinstance(entry, dict) and entry.get("source_name") == source]
        # Multiple responses claiming the same source are ambiguous; do not choose one silently.
        entry = deepcopy(candidates[0][1]) if len(candidates) == 1 else {}
        if len(candidates) == 1:
            prefix = f"/factory_results/{candidates[0][0]}"
            for field in ("notices", "review_requests"):
                for notice in rows(entry.get(field)):
                    if not isinstance(notice, dict):
                        continue
                    # Only unwrap this source's envelope. A peer path must never
                    # become a local path and acquire the wrong source binding.
                    notice["paths"] = [p[len(prefix):] if p.startswith(prefix + "/") else p
                                       for p in rows(notice.get("paths")) if isinstance(p, str)]
        packing = entry.get("packing_list")
        if not isinstance(packing, dict):
            packing = {"lines": []}
        entry["packing_list"] = packing
        for row in rows(packing.get("lines")):
            if isinstance(row, dict):
                row["_source_name"] = source
        result.append((source, entry))
    return result


def assemble(pi_value, entries, shipping_source):
    header = pi_value.get("packing_list") or {}
    result = {"invoice": deepcopy(pi_value["invoice"]),
              "packing_list": {"shipped_from_country": header.get("shipped_from_country"),
                               "shipped_to_country": header.get("shipped_to_country"),
                               "lines": [], "source_summaries": []},
              "notices": deepcopy(pi_value.get("notices", [])) if pi_value.get("_header_source_name") else bind(pi_value.get("notices"), shipping_source),
              "review_requests": deepcopy(rows(pi_value.get("review_requests")))}
    for index, (source, entry) in enumerate(entries):
        packing = entry["packing_list"]
        lines = rows(packing.get("lines"))
        base = len(result["packing_list"]["lines"])
        if not lines:
            result.setdefault("_incomplete_sources", []).append(source)
        for j, row in enumerate(lines):
            if isinstance(row, dict):
                row["line_id"] = f"file-{index+1}-line-{j+1}"
            result["packing_list"]["lines"].append(row)
        result["notices"].extend(bind(entry.get("notices"), source, base=base))
        for summary in rows(packing.get("source_summaries")):
            if isinstance(summary, dict):
                summary["source_name"] = source
                result["packing_list"]["source_summaries"].append(summary)
        for request in rows(entry.get("review_requests")):
            if not isinstance(request, dict):
                continue
            request = deepcopy(request); request["source_name"] = source
            rewritten = []
            for path in rows(request.get("paths")):
                if not isinstance(path, str):
                    continue
                if path.startswith("/packing_list/lines/"):
                    parts = path.split("/")
                    try:
                        if int(parts[3]) < 0:
                            continue
                        parts[3] = str(int(parts[3]) + base)
                    except (ValueError, IndexError):
                        continue
                    path = "/".join(parts)
                rewritten.append(path)
            request["paths"] = rewritten
            result["review_requests"].append(request)
    return result


def structure(package, service, source_materials, *, shipping_source_name,
              max_concurrency=1, visual_service=None, run_timeout_seconds=RUN_SECONDS, policy):
    materials = validate_ai_text_materials(source_materials, enforce_request_image_limits=False)
    pi = tuple(m for m in materials if m.source_name == shipping_source_name)
    factories = tuple(m for m in materials if m.source_name != shipping_source_name)
    if len(pi) != 1 or not factories or type(max_concurrency) is not int or max_concurrency < 1:
        raise InvoicePLValidationError("one bound Shipping PI and Factory PLs required", code="INPUT_ROLE_INVALID")
    package._bind_source_materials(materials, enforce_request_image_limits=False)
    package._shipping_source_name = shipping_source_name
    start = time.monotonic(); deadline = start + run_timeout_seconds
    directory = Path(__file__).parent
    total_chars = sum(len(m.content) for m in materials)
    mode = policy.get("mode", "adaptive")
    if mode == "adaptive":
        mode = "joint" if total_chars <= policy["joint_input_chars"] else "grouped"
    if mode not in {"joint", "grouped"}:
        raise ValueError("unknown Invoice/PL recognition mode")
    evidence = []
    effort, repair_effort = policy.get("initial_effort"), policy.get("review_effort")
    if mode == "joint":
        prompt = (directory / "prompt.txt").read_text(encoding="utf-8") + FACTORY_ENVELOPE
        prompt += "\nSHIPPING_PI_SOURCE " + json.dumps(shipping_source_name, ensure_ascii=False)
        value, fixed = generate(service, prompt, materials, deadline, stage="invoice-joint", evidence=evidence,
                                effort=effort, repair_effort=repair_effort)
        entries = _scoped_entries(value, [m.source_name for m in factories])
        pi_value = value; concurrency = 1; group_sizes = [len(factories)]
    else:
        pi_value, fixed = generate(service, (directory / "pi_prompt.txt").read_text(encoding="utf-8"), pi, deadline,
                                   stage="invoice-pi", evidence=evidence, effort=effort, repair_effort=repair_effort)
        view = readonly_pi_view(pi_value)
        prompt = (directory / "factory_pl_prompt.txt").read_text(encoding="utf-8") + FACTORY_ENVELOPE
        prompt += "\nREAD_ONLY_PI_FACTS_BEGIN\n" + json.dumps(view, ensure_ascii=False, separators=(",", ":")) + READ_ONLY_PI_END
        batches = groups(factories, policy["group_input_chars"])
        concurrency = min(max_concurrency, len(batches)); group_sizes = [len(g) for g in batches]
        def work(i, batch):
            events = []
            value, fixed = generate(service, prompt, batch, deadline, stage=f"invoice-group-{i+1}", evidence=events,
                                    effort=effort, repair_effort=repair_effort)
            return i, _scoped_entries(value, [m.source_name for m in batch]), fixed, events
        completed = []
        with ThreadPoolExecutor(max_workers=concurrency, thread_name_prefix="invoice-group") as executor:
            pending = [executor.submit(copy_context().run, work, i, batch) for i, batch in enumerate(batches)]
            for future in as_completed(pending):
                completed.append(future.result())
        entries = []
        for i, scoped, fixed, events in sorted(completed):
            evidence.extend(events); entries.extend(scoped)
    result = assemble(pi_value, entries, shipping_source_name)
    result, reviews = review(package, service, result, materials, shipping_source_name, deadline,
                             visual_service=visual_service, reasoning_effort=repair_effort,
                             max_concurrency=max_concurrency)
    return result, {"policy": "invoice-pl-adaptive:v1", "route": mode, "input_characters": total_chars,
                    "factory_pl_count": len(factories), "group_sizes": group_sizes, "effective_concurrency": concurrency,
                    "logical_generation_calls": len(evidence) + sum(e.get("review", False) for e in reviews),
                    "elapsed_ms": round((time.monotonic()-start)*1000), "stages": evidence, "reviews": reviews,
                    "run_timeout_ms": int(run_timeout_seconds*1000)}
