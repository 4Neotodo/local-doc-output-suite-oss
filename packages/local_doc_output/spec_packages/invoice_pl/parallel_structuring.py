"""PI once, independent factory calls, then bounded local review."""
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
from . import routing
from .implementation import InvoicePLValidationError

POLICY = "invoice-pl-llm-first:v2"


def _stamp(value, source, section):
    if section == "invoice":
        return
    obj = value.get(section, {})
    if isinstance(obj, dict):
        for row in rows(obj.get("lines")):
            if isinstance(row, dict):
                row["_source_name"] = source


def _pi_view(value):
    return routing.readonly_pi_view(value)


def _structure_separate(package, service, source_materials, *,
                                shipping_source_name, max_concurrency=1,
                                visual_service=None, run_timeout_seconds=RUN_SECONDS, policy=None):
    policy = policy or {}
    effort = policy.get("initial_effort")
    repair_effort = policy.get("review_effort")
    materials = validate_ai_text_materials(source_materials, enforce_request_image_limits=False)
    pi = [m for m in materials if m.source_name == shipping_source_name]
    factories = [m for m in materials if m.source_name != shipping_source_name]
    if len(pi) != 1 or not factories or type(max_concurrency) is not int or max_concurrency < 1:
        raise InvoicePLValidationError("one bound Shipping PI and Factory PLs required", code="INPUT_ROLE_INVALID")
    package._bind_source_materials(materials, enforce_request_image_limits=False)
    package._shipping_source_name = shipping_source_name
    started = time.monotonic()
    deadline = started + run_timeout_seconds
    directory = Path(__file__).parent
    evidence = []
    if len(factories) == 1:
        prompt = (directory / "prompt.txt").read_text(encoding="utf-8")
        prompt += "\nSHIPPING_PI_SOURCE " + json.dumps(shipping_source_name, ensure_ascii=False)
        result, repaired = generate(service, prompt, materials, deadline, stage="invoice-combined", evidence=evidence, effort=effort, repair_effort=repair_effort, factory_source_name=factories[0].source_name)
        _stamp(result, shipping_source_name, "invoice")
        _stamp(result, factories[0].source_name, "packing_list")
        if not rows(result.get("packing_list",{}).get("lines")):
            result["_incomplete_sources"] = [factories[0].source_name]
        concurrency = 1
    else:
        pi_value, repaired = generate(service, (directory / "pi_prompt.txt").read_text(encoding="utf-8"),
                                      tuple(pi), deadline, stage="invoice-pi", evidence=evidence, effort=effort, repair_effort=repair_effort)
        if not isinstance(pi_value.get("invoice"), dict):
            raise InvoicePLValidationError("PI stage has no usable result", code="NO_USABLE_RESULT")
        _stamp(pi_value, shipping_source_name, "invoice")
        factory_prompt = (directory / "factory_pl_prompt.txt").read_text(encoding="utf-8")
        factory_prompt += "\nREAD_ONLY_PI_FACTS_BEGIN\n" + json.dumps(_pi_view(pi_value), ensure_ascii=False, separators=(",", ":")) + routing.READ_ONLY_PI_END
        concurrency = min(max_concurrency, len(factories))
        def work(i, material):
            events = []
            try:
                value, fixed = generate(service, factory_prompt, (material,), deadline,
                                        stage=f"invoice-factory-{i+1}", evidence=events, effort=effort, repair_effort=repair_effort)
            except Exception as error:
                error.parallel_source_name = material.source_name
                raise
            _stamp(value, material.source_name, "packing_list")
            return i, value, fixed, events
        completed = []
        with ThreadPoolExecutor(max_workers=concurrency, thread_name_prefix="invoice-pl") as executor:
            futures = {executor.submit(copy_context().run, work, i, m): i for i, m in enumerate(factories)}
            for future in as_completed(futures):
                completed.append(future.result())
        header = pi_value.get("packing_list", {})
        header = header if isinstance(header, dict) else {}
        result = {"invoice": deepcopy(pi_value["invoice"]), "packing_list": {
            "shipped_from_country": header.get("shipped_from_country"),
            "shipped_to_country": header.get("shipped_to_country"), "lines": [], "source_summaries": [],
        }, "review_requests": deepcopy(rows(pi_value.get("review_requests"))),
          "notices": bind(pi_value.get("notices"), shipping_source_name)}
        for i, value, repaired, events in sorted(completed):
            name = factories[i].source_name
            evidence.extend(events)
            packing = value.get("packing_list", {})
            packing = packing if isinstance(packing, dict) else {}
            lines = rows(packing.get("lines"))
            if not lines:
                result.setdefault("_incomplete_sources", []).append(name)
            base = len(result["packing_list"]["lines"])
            result["notices"].extend(bind(value.get("notices"), name, base=base))
            for j, row in enumerate(lines):
                if isinstance(row, dict):
                    row["line_id"] = f"file-{i+1}-line-{j+1}"
                result["packing_list"]["lines"].append(row)
            summaries = packing.get("source_summaries", [])
            if not isinstance(summaries, list):
                result.setdefault("_summary_unavailable_sources", []).append(name)
            for summary in rows(summaries):
                if isinstance(summary, dict):
                    summary["source_name"] = name
                    result["packing_list"]["source_summaries"].append(summary)
            for request in rows(value.get("review_requests")):
                if not isinstance(request, dict):
                    continue
                request = deepcopy(request)
                request["source_name"] = name
                rewritten = []
                for path in rows(request.get("paths")):
                    if isinstance(path, str) and path.startswith("/packing_list/lines/"):
                        parts = path.split("/")
                        try:
                            parts[3] = str(int(parts[3]) + base)
                        except (ValueError, IndexError):
                            continue
                        path = "/".join(parts)
                    rewritten.append(path)
                request["paths"] = rewritten
                result["review_requests"].append(request)
    if not isinstance(result.get("invoice"), dict) or not isinstance(result.get("packing_list"), dict):
        raise InvoicePLValidationError("no usable paired result", code="NO_USABLE_RESULT")
    result, reviews = review(package, service, result, materials, shipping_source_name, deadline,
                             visual_service=visual_service, reasoning_effort=repair_effort,
                             max_concurrency=max_concurrency)
    return result, {"policy": POLICY, "logical_generation_calls": len(evidence) + sum(e.get("review", False) for e in reviews),
                    "factory_pl_count": len(factories), "effective_concurrency": concurrency,
                    "elapsed_ms": round((time.monotonic()-started)*1000), "stages": evidence, "reviews": reviews,
                    "run_timeout_ms": int(run_timeout_seconds * 1000)}


def structure_invoice_materials(package, service, source_materials, **kwargs):
    path = Path(__file__).with_name("recognition_policy.json")
    policy = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
    if "shipping_source_names" in kwargs:
        from .multi_pi import structure
        return structure(package, service, source_materials, policy=policy, **kwargs)
    mode = policy.get("mode", "separate")
    if mode == "separate" or len(source_materials) == 2:
        return _structure_separate(package, service, source_materials, policy=policy, **kwargs)
    return routing.structure(package, service, source_materials, policy=policy, **kwargs)
