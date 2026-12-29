"""Expand model-owned PI components without inferring source business facts."""
from copy import deepcopy
from .semantic_data import rows, text, number, issue

GUIDANCE = """B901组件结构：每条原PI商品行返回source_components。单一成品、无分别包装的组件证据或明确一起包装为[]；确有拆分疑点但无法确认才为null并说明。完整组件集合为[{description,quantity,quantity_unit,item_no,specification,evidence}]。
已批准的B901客户模板规则：铰链及其匹配底座在当前PI同一商品行共同计价、明确分别包装，且没有非1:1配比、组件排除、额外备件或部分交付证据时，按1:1配套展成铰链和底座两行，每个组件quantity都取本PI母行quantity。该规则本身提供配比依据，不要求PI另行逐组件印出数量；不能仅以“只印母行总数”或“缺SET/PCS”拒绝这个已确定规则。evidence必须如实注明“按B901客户模板1:1规则派生，本PI母行数量为…”，并指出当前PI的配套/分别包装证据，不能伪称原件逐组件印有数量。此规则只适用于上述完整配套情形，不从工厂PL取数、不照抄样例数字，不把任意分别包装/任意套件自动按1:1。
组件description只抄PI原文，不自拟、不翻译、不补词：与母行为同一产品、承接母行货号的组件排在第一个，取母行所在原件行的本行描述格原文；其余组件取PI原文中称呼该组件的名词短语原文（只取名称本身，不带其后的属性说明）。其他组件数量及配比取本PI可确定的实际明细。quantity为本PI及上述适用规则支持的组件数量，evidence简述依据；不能从工厂箱单反推。单位未明写可null，不猜SET/PCS；普通未知属性可null。返回原母行一次，其quantity/unit_price保持原计价事实，由程序展开完整组件并共享套价；不要同时返回母行和另行平铺组件。已经明确返回的旧式pricing_group多行不会再次展开。复核只补允许的source_components，不改母行价格、数量或其他文件。"""


def valid_components(value):
    return isinstance(value, list) and (value == [] or len(value) >= 2 and all(
        isinstance(c, dict) and text(c.get("description")) and number(c.get("quantity"), integer=True) is not None
        and text(c.get("evidence")) for c in value))


def covered_group_ids(invoice):
    counts = {}
    for row in rows(invoice.get("lines")):
        if isinstance(row, dict) and number(row.get("quantity")) != 0 and text(row.get("pricing_group_id")):
            counts[row["pricing_group_id"]] = counts.get(row["pricing_group_id"], 0) + 1
    return {key for key, count in counts.items() if count >= 2}


def review_requests(value, source, *, verify_proposed=False):
    invoice = value.get("invoice", {})
    if invoice.get("customer_code") != "B901":
        return
    covered = covered_group_ids(invoice)
    for i, row in enumerate(rows(invoice.get("lines"))):
        if not isinstance(row, dict) or number(row.get("quantity")) == 0 or row.get("pricing_group_id") in covered:
            continue
        if verify_proposed and valid_components(row.get("source_components")) and row.get("source_components"):
            yield {**issue(f"/invoice/lines/{i}/source_components",
                "本行拟拆分为多个组件，须核对规则适用性：配套不等于分别包装。原PI写packed together/一起包装时必须返回[]，保留母行；写packed separately/分别包装且完整配套依据成立时才保留组件。以当前这份PI逐行原文为据，不能将其他PI的分装条件套过来。请实际返回核对后的组件字段，不改母行数量、价格。", source=source),
                "component_review": True, "needs_strong_reasoning": True}
        elif not valid_components(row.get("source_components")):
            yield {**issue(f"/invoice/lines/{i}/source_components",
                "本行分别包装的组件结构尚未判断完整。请逐行核对PI：完整组件及数量有据则返回组件数组；B901已批准1:1配套规则可支持按本PI母行数量派生，不要求原件重复逐组件印数；明确不分装则[]；未确定null并说明。", source=source),
                "coverage_review": True, "component_review": True}


def expand(value, review_warnings=()):
    """Atomic per parent; preserve original index maps and source-owned pricing."""
    if value.get("invoice", {}).get("customer_code") != "B901":
        return value, list(review_warnings)
    value = deepcopy(value)
    invoice = value["invoice"]
    covered = covered_group_ids(invoice)
    used_ids = {r.get("line_id") for r in rows(invoice.get("lines")) if isinstance(r, dict) and text(r.get("line_id"))}
    used_groups = {r.get("pricing_group_id") for r in rows(invoice.get("lines")) if isinstance(r, dict) and text(r.get("pricing_group_id"))}
    def allocate(prefix, used):
        candidate = prefix
        while candidate in used:
            candidate += "_"
        used.add(candidate)
        return candidate
    output, mapping, expanded, parent_ids, warnings = [], {}, set(), [], []
    for i, row in enumerate(rows(invoice.get("lines"))):
        start = len(output)
        parts = row.get("source_components") if isinstance(row, dict) else None
        if isinstance(row, dict) and number(row.get("quantity")) == 0:
            parts = []
        if (isinstance(row, dict) and row.get("pricing_group_id") not in covered
                and valid_components(parts) and parts):
            expanded.add(i)
            if text(row.get("line_id")):
                parent_ids.append(row["line_id"])
            group_id = allocate(f"components-{i+1}", used_groups)
            for j, component in enumerate(parts):
                item = deepcopy(row)
                for key in ("source_components", "source_amount"):
                    item.pop(key, None)
                item.update(line_id=allocate(f"component-{i+1}-{j+1}", used_ids), pricing_group_id=group_id,
                            pricing_quantity=row.get("quantity"), pricing_unit=row.get("quantity_unit"),
                            _component_parent_id=row.get("line_id"), _component_evidence=component["evidence"],
                            _component_source_context="\n".join(str(row[k]) for k in ("description_group", "description", "specification", "packaging_method") if row.get(k)),
                            _component_specification=text(component.get("specification")),
                            _component_parent_description=text(row.get("description")), _component_index=j,
                            _component_parent_specification=text(row.get("specification")),
                            quantity=component["quantity"], description=component["description"],
                            quantity_unit=text(component.get("quantity_unit")))
                for key in ("item_no", "specification"):
                    if text(component.get(key)):
                        item[key] = component[key]
                if j == 0 and "source_amount" in row:
                    item["source_amount"] = row["source_amount"]
                output.append(item)
        else:
            output.append(deepcopy(row))
            if isinstance(row, dict) and row.get("pricing_group_id") not in covered and not valid_components(parts):
                warnings.append({**issue(f"/invoice/lines/{start}/description",
                    "分别包装的完整组件及数量尚未确认，保留本PI原商品行及计价事实，请核对；未臆造组件。",
                    source=row.get("_source_name"), review=False), "level": "important"})
        mapping[i] = list(range(start, len(output)))
    invoice["lines"] = output
    value["_expanded_parent_ids"] = list(dict.fromkeys(rows(value.get("_expanded_parent_ids")) + parent_ids))
    value["_expanded_component_count"] = len(expanded)

    def remap(path):
        bits = path.split("/") if isinstance(path, str) else []
        if len(bits) > 3 and bits[1:3] == ["invoice", "lines"] and bits[3].isdigit():
            old = int(bits[3])
            if old not in mapping:
                return path
            if old in expanded and len(bits) > 4 and bits[4] == "quantity":
                return "/invoice/total_quantity"
            bits[3] = str(mapping[old][0])
            if len(bits) > 4 and bits[4] == "source_components":
                if old in expanded and len(bits) > 6 and bits[5].isdigit() and int(bits[5]) < len(mapping[old]):
                    bits[3] = str(mapping[old][int(bits[5])])
                    field = bits[6] if bits[6] in {"description", "quantity", "item_no", "specification", "quantity_unit"} else "description"
                    bits = bits[:4] + [field]
                else:
                    bits = bits[:4] + ["description"]
            return "/".join(bits)
        return path
    for key in ("notices", "review_requests"):
        value[key] = [{**n, "paths": list(dict.fromkeys(remap(path) for path in rows(n.get("paths"))))}
                      for n in rows(value.get(key)) if isinstance(n, dict)]
    warnings.extend({**warning, "path": remap(warning["path"])} for warning in review_warnings)
    if expanded:
        value.setdefault("notices", []).append({"paths": ["/invoice/total_quantity"], "status": "info",
            "reason": "数量合计按展开后的组件展示明细求和；共同计价数量只用于套价金额，不替代展示数量。"})
    return value, warnings
