"""票号分段归属与共托的确定性核对（AGENTS §14 ① 取值绑定、② 共享值只计一次）。

程序不判定行属于哪张发票、也不决定包装分组：发现矛盾只把出错字段退回模型重判
（并入该来源已有的局部复核），重判后仍矛盾才不并入 PI 行或留空并给重要提示。
"""
from __future__ import annotations

import json
from decimal import Decimal, InvalidOperation

from .semantic_data import identity, issue, number, rows, text

# 原件例子（S7 882ad17b）：E901-01 第35行分段标签 E90126020 被标为本票，而本票 PI 号为 E901-26019。
SCOPE_FIELDS = ("invoice_scope", "matched_invoice_line_id", "source_pi_ref")
# 原件例子（S7 882ad17b）：B901-03 第13–15行共用托号格 A13:A15 与托盘尺寸格 N13:N15，被拆成两个各带尺寸和托数的组。
PALLET_FIELDS = ("pallet_group_id", "is_pallet_group_anchor", "crate_pallets", "pallet_size_cm", "pallet_no",
                 "pallet_tare_weight", "pallet_tare_included")


def alnum(value):
    """只比较字母和数字、不分大小写：E90126019 与 E901-26019 是同一号。"""
    return "".join(c for c in str(value) if c.isalnum()).casefold()


def _owner(row):
    ref = identity(row.get("source_pl_ref"))
    return row.get("_source_name") or (ref.source_name if ref else None)


def own_numbers(value):
    """本次 PI 的 PI 号／合同号及发票号（均为模型给值），按出现顺序去重。"""
    invoice = value.get("invoice") if isinstance(value.get("invoice"), dict) else {}
    found = []

    def add(item):
        for part in (item.split(",") if isinstance(item, str) else ()):
            if text(part) and part.strip() not in found:
                found.append(part.strip())
    for item in (invoice.get("pi_no"), *rows(invoice.get("pi_numbers")), invoice.get("invoice_no")):
        add(item)
    for summary in rows(value.get("_pi_source_summaries")):
        current = summary.get("invoice") if isinstance(summary, dict) else None
        if isinstance(current, dict):
            for item in (current.get("pi_no"), *rows(current.get("pi_numbers")), current.get("invoice_no")):
                add(item)
    for row in rows(invoice.get("lines")):
        if isinstance(row, dict):
            add(row.get("pi_no"))
    return found


def label_matches(label, numbers):
    """标签与任一本票号只取字母数字后相同或互为子串（EX-B90126138-G9012600 含 B90126138）即一致。"""
    key = alnum(label)
    return bool(key) and any((n := alnum(number)) and (n in key or key in n) for number in numbers)


def scope_conflicts(value, *, flagged=()):
    """标为本票（或复核前被退回且未改为 other）的行，其分段标签与本票所有号都不一致。

    返回 [(来源, 标签, 标签位置, [行索引])]。本票没有任何已识别号码时无从比较，不出题。
    """
    numbers = own_numbers(value)
    if not numbers:
        return []
    groups = {}
    for i, row in enumerate(rows(value.get("packing_list", {}).get("lines"))):
        if not isinstance(row, dict):
            continue
        scope = row.get("invoice_scope")
        if scope != "current" and not (row.get("line_id") in flagged and scope != "other"):
            continue
        label = text(row.get("invoice_scope_label"))
        if not label or label_matches(label, numbers):
            continue
        ref = row.get("invoice_scope_ref")
        key = (_owner(row), label, ref if isinstance(ref, str) or ref is None else json.dumps(ref, ensure_ascii=False))
        groups.setdefault(key, (ref, []))[1].append(i)
    return [(owner, label, ref, indexes) for (owner, label, _), (ref, indexes) in groups.items()]


def _label_printed(cells, ref, label):
    """标签文字（只取字母数字）印在所引原件行上；原件不可读时视为可用（不因读不到而改动）。"""
    facts = cells.get(ref.source_name) if cells else None
    if not facts:
        return True
    from local_doc_output.source_materials import validate_cell_coordinate
    key = alnum(label)
    for (sheet, coordinate), fact in facts.items():
        if sheet == ref.worksheet_name and fact.value_text is not None and validate_cell_coordinate(coordinate)[0] == ref.physical_row:
            raw = json.loads(fact.value_text) if fact.value_type == "STRING" else fact.value_text
            if key and key in alnum(str(raw)):
                return True
    return False


def bind_nearest_scope_labels(value, cells=None):
    """箱单行的分段标签取同一工作表中它上方最近的一个（规格 §4“其下列出该票货物”）。

    只用模型自己给出的标签位置：某行所引标签与该行之间还有别的行引用过的另一个标签时，该行属于那个更近的分段，
    按其标签重判本票／他票，他票行不对应 PI。返回改动的行索引。
    实例：74b08112 E901 第4次 E901-01 第49–52行引第16行的本票标签，而第35行 E90126020 标签（第36–48行所引）在两者之间；
    复核又把这几行改为本票，挂到 PI 第72–74、80行。"""
    from local_doc_output.source_materials import canonical_source_row_token
    lines = rows(value.get("packing_list", {}).get("lines"))
    labels = {}
    for row in lines:
        ref, label = (identity(row.get("invoice_scope_ref")), text(row.get("invoice_scope_label"))) if isinstance(row, dict) else (None, None)
        if ref and label and _label_printed(cells, ref, label):     # 只用原件该行确实印着该标签的位置
            labels.setdefault((ref.source_name, ref.worksheet_name), {}).setdefault(ref.physical_row, label)
    numbers, changed = own_numbers(value), []
    for i, row in enumerate(lines):
        if not isinstance(row, dict):
            continue
        ref, own = identity(row.get("invoice_scope_ref")), identity(row.get("source_pl_ref"))
        if not own or ref and (ref.source_name, ref.worksheet_name) != (own.source_name, own.worksheet_name):
            continue
        positions = labels.get((own.source_name, own.worksheet_name), {})
        nearest = max((p for p in positions if p <= own.physical_row), default=None)
        # 没引标签的行同样归上方最近的已印标签（7508f74e E901 第3次第49–52行首读未给标签、复核改为本票）
        if nearest is None or ref and (nearest == ref.physical_row or ref.physical_row > own.physical_row):
            continue
        label = positions[nearest]
        row["invoice_scope_ref"] = canonical_source_row_token(own.source_name, own.worksheet_name, nearest)
        row["invoice_scope_label"] = label
        if numbers:
            row["invoice_scope"] = "current" if label_matches(label, numbers) else "other"
        if row.get("invoice_scope") == "other":
            row["matched_invoice_line_id"] = None
        changed.append(i)
    return changed


def _place(ref):
    parsed = identity(ref)
    return f"{parsed.worksheet_name} 第{parsed.physical_row}行" if parsed else "位置未给出"


def _row_list(value, indexes):
    lines = rows(value.get("packing_list", {}).get("lines"))
    by_sheet = {}
    for i in indexes:
        ref = identity(lines[i].get("source_pl_ref"))
        by_sheet.setdefault(ref.worksheet_name if ref else "", []).append(str(ref.physical_row) if ref else "位置未确定")
    return "；".join(f"{sheet + ' ' if sheet else ''}第{'、'.join(nums)}行" for sheet, nums in by_sheet.items())


def scope_review_issues(value):
    """每个（来源, 标签）一题，路径挂在首行；允许字段覆盖该段全部行。"""
    numbers = own_numbers(value)
    for owner, label, ref, indexes in scope_conflicts(value):
        yield {**issue(f"/packing_list/lines/{indexes[0]}/invoice_scope",
            f"分段票号标签“{label}”（{_place(ref)}）与本票 PI 号 {'、'.join(numbers)} 只比字母和数字既不相同也不互相包含，"
            f"但该段 {len(indexes)} 行（{_row_list(value, indexes)}）标为本票。请按票号规则重判："
            "标签号与本次 PI 号不是同一号时该段各行为 other、matched_invoice_line_id 为 null；"
            "表头同时列出多个合同号不改变各分段自身的归属。只有原件证明该标签就是本票号时才保留 current，并在说明中给出依据。",
            source=owner), "invoice_scope_review": True, "invoice_scope_rows": list(indexes)}


def second_read_scope_issues(value, flagged=()):
    """双读两次对“属于哪张发票”判断不同的行：每个（来源, 标签）一题，并入该来源已有的局部复核（不另出短题）。

    原件例子：E901-01 第35行起的分段，882ad17b 首答 17 行标为本票，其余各轮标为另票。已由标签核对出题的行不重复。"""
    lines, groups = rows(value.get("packing_list", {}).get("lines")), {}
    for i, row in enumerate(lines):
        if isinstance(row, dict) and "_second_read_scope" in row and row.get("line_id") not in flagged:
            groups.setdefault((_owner(row), text(row.get("invoice_scope_label"))), []).append(i)
    for (owner, label), indexes in groups.items():
        yield {**issue(f"/packing_list/lines/{indexes[0]}/invoice_scope",
            f"该文件 {_row_list(value, indexes)} 属于哪张发票，两次独立读取判断不同（本票／其他发票／未定）。本票 PI 号为 {'、'.join(own_numbers(value)) or '未识别'}。"
            + (f"现引分段标签为“{label}”。" if label else "") + "请按原件分段标签重判这些行的归属与对应：标签号不是本票号时为 other、matched_invoice_line_id 为 null；"
            "没有分段标签或标签就是本票号时为 current。确认原值正确时明确确认。",
            source=owner), "invoice_scope_review": True, "second_read_scope": True, "invoice_scope_rows": list(indexes)}


def second_read_scope_warnings(value, items, confirmed):
    """归属不同而复核没有给出结论：保留第一次的归属，一题一条重要提示。"""
    warnings = []
    for item in items:
        paths = {f"/packing_list/lines/{i}/invoice_scope" for i in item["invoice_scope_rows"]}
        if paths & set(confirmed):
            continue
        source = item["source_name"]
        warnings.append({**issue("/packing_list/second_read", f"{source} {_row_list(value, item['invoice_scope_rows'])} 属于本票还是其他发票，两次识别判断不同，"
                                 "复核未得到明确结论，本次保留第一次的判断。", source=source, review=False),
                         "title": "箱单行的所属发票未能确认", "level": "important", "category": "quantity", "kind": "uncertain", "status": "uncertain",
                         "effect": "这些行照常输出并计入 PL 合计。", "suggestion": "请按原件分段标签核对这些行属于哪一张发票。",
                         "locations": [{"source_name": source, "worksheet_name": ref.worksheet_name, "physical_row": ref.physical_row, "relation": "evidence"}
                                       for i in item["invoice_scope_rows"]
                                       if (ref := identity(rows(value.get("packing_list", {}).get("lines"))[i].get("source_pl_ref")))]})
    return warnings


def apply_unresolved_scopes(value, flagged):
    """重判后仍矛盾：这些行不并入 PI 行（作为仅装箱行），整段一条重要提示。

    提示挂在这些行的“PI 对应”字段上（写入 notices），由统一提示流程合并为一条，
    不再另出“PI 对应缺失”。返回受影响的行数。
    """
    numbers = own_numbers(value)
    lines = rows(value.get("packing_list", {}).get("lines"))
    affected = 0
    for owner, label, ref, indexes in scope_conflicts(value, flagged=flagged):
        for i in indexes:
            lines[i]["matched_invoice_line_id"] = None
            lines[i]["source_pi_ref"] = None
            lines[i]["_invoice_scope_unresolved"] = True
        affected += len(indexes)
        parsed = identity(ref)
        locations = [{"source_name": owner, "worksheet_name": parsed.worksheet_name, "physical_row": parsed.physical_row,
                      "relation": "evidence"}] if parsed else []
        value.setdefault("notices", []).append({
            "paths": [f"/packing_list/lines/{i}/matched_invoice_line_id" for i in indexes], "source_name": owner,
            "status": "uncertain", "level": "important", "category": "quantity", "kind": "conflict",
            "title": "箱单行的所属发票与分段标签不符", "locations": locations, "origin": "program",
            "reason": f"{owner} {_row_list(value, indexes)} 所在分段的票号标签为“{label}”（{_place(ref)}），"
                      f"与本票 PI 号 {'、'.join(numbers)} 不是同一号，复核后仍标为本票。这些行暂不对应本票 PI、不参与数量比较，"
                      "作为仅装箱行照常输出并计入 PL 合计。",
            "suggestion": "请按所列标签和行核对这些货物属于哪一张发票；属于本票时请确认标签号与本票 PI 号的对应关系。"})
    return affected


# ---------------------------------------------------------------- 共托：同一原生托号格被拆成多个计数的组

def _merged_ranges(material):
    from local_doc_output.source_materials import validate_cell_coordinate
    result, worksheet, inside = {}, None, False
    for line in material.content.splitlines():
        if line.startswith("WORKSHEET_NAME "):
            worksheet = json.loads(line[len("WORKSHEET_NAME "):])
        elif line == "MERGED_RANGES_BEGIN":
            inside = True
        elif line == "MERGED_RANGES_END":
            inside = False
        elif inside and ":" in line:
            first, last = line.split(":", 1)
            try:
                result.setdefault(worksheet, []).append((first, last, validate_cell_coordinate(first), validate_cell_coordinate(last)))
            except ValueError:
                continue
    return result


def _same_value(fact, value):
    """托号回读：数字按数值、文字按字母数字比较；不解析业务含义。"""
    if fact.value_text is None:
        return False
    raw = json.loads(fact.value_text) if fact.value_type == "STRING" else fact.value_text
    if fact.value_type != "STRING":
        try:
            return Decimal(str(raw)) == Decimal(str(value).strip())
        except (InvalidOperation, ValueError):
            return False
    return bool(alnum(raw)) and alnum(raw) == alnum(value)


def _counts_pallet(members):
    return any((number(r.get("crate_pallets"), integer=True) or 0) > 0 or r.get("pallet_size_cm") is not None for r in members)


def _rows_inside(members, sheet, top, bottom):
    found = []
    for i, row in members:
        ref = identity(row.get("source_pl_ref"))
        if ref and ref.worksheet_name == sheet and top <= ref.physical_row <= bottom:
            found.append((i, row))
    return found


def shared_pallet_groups(value, materials):
    """同一来源中，多个各带托数或托盘尺寸的组有行落在同一个托号合并格里。

    托号合并格由程序回读认定：跨多行，且格内某行模型所给托号等于该格原值。
    其余组只要有行落在格内即同托；它给的托号与格内原值不同（S7 0cd3984d B901-03 第14行给 2，
    A13:A15 原值 1）本身就是取值绑定不过，不能因此绕开核对。
    返回 [(来源, 工作表, 合并格, [组号...], [[各组行索引...]...])]。非工作簿或无法回读的来源不核对。
    """
    from local_doc_output.source_materials import workbook_cell_facts
    by_source = {}
    for i, row in enumerate(rows(value.get("packing_list", {}).get("lines"))):
        if isinstance(row, dict) and row.get("pallet_group_id") is not None:
            by_source.setdefault(_owner(row), {}).setdefault(row["pallet_group_id"], []).append((i, row))
    result = []
    for source, groups in by_source.items():
        material = materials.get(source)
        if material is None:
            continue
        counted = {g: m for g, m in groups.items() if _counts_pallet([r for _, r in m])}
        if not counted or len(groups) < 2:
            continue
        try:
            facts = workbook_cell_facts(material)
        except (TypeError, ValueError):
            continue
        for sheet, ranges in _merged_ranges(material).items():
            for first, last, (top, _), (bottom, _) in ranges:
                fact = facts.get((sheet, first))
                if bottom <= top or fact is None:
                    continue
                owners, bound = [], False
                for group, members in groups.items():
                    inside = _rows_inside(members, sheet, top, bottom)
                    # 不带托盘事实的组只有全部行都在格内才算同托（fd45636c B901-2 第14、15行另成一组按纸箱计材积，托数合计丢失）
                    if not inside or (group not in counted and len(inside) < len(members)):
                        continue
                    owners.append((group, [i for i, _ in members]))
                    bound = bound or any(r.get("pallet_no") is not None and str(r["pallet_no"]).strip()
                                         and _same_value(fact, r["pallet_no"]) for _, r in inside)
                if bound and len(owners) > 1 and any(group in counted for group, _ in owners):
                    result.append((source, sheet, f"{first}:{last}", [g for g, _ in owners], [idx for _, idx in owners]))
    return result


# 共托复核只开放托组事实（不开放数量、重量、票号归属）。
SHARED_PALLET_FIELDS = PALLET_FIELDS
# 同一托的托数、托盘尺寸、托盘自重只在锚点保留一次。
SHARED_VALUE_FIELDS = ("crate_pallets", "pallet_size_cm", "pallet_tare_weight")


def merge_repeated_shared_pallets(value, materials):
    """同一托号合并格内被拆成几组、但各组托盘事实相同或为空：是同一共享值重复给出，并为一组（AGENTS §14 ②）。

    原件例子：S7 B901-03 第13–15行托号格 A13:A15，首答拆成两组，两组托数都是 1、托盘尺寸都是 110×90×95。
    以格内物理行最靠前的行所在组为锚点；托数、托盘尺寸、托盘自重只留在锚点行，其余行置空；
    事实有不同（托数 1 对 2、尺寸不同）的合并格不动，照旧退回复核。返回合并记录（诊断用）。
    """
    lines = rows(value.get("packing_list", {}).get("lines"))
    merged = []
    for source, sheet, cell, groups, indexes in shared_pallet_groups(value, materials):
        members = [(i, lines[i]) for group in indexes for i in group]
        facts = {}
        for key in (*SHARED_VALUE_FIELDS, "pallet_tare_included"):
            given = {json.dumps(row.get(key), sort_keys=True) for _, row in members if row.get(key) is not None}
            if len(given) > 1:
                break
            facts[key] = next((row[key] for _, row in members if row.get(key) is not None), None)
        else:
            from local_doc_output.source_materials import validate_cell_coordinate, workbook_cell_facts
            number_fact = workbook_cell_facts(materials[source]).get((sheet, cell.split(":")[0]))
            printed = json.loads(number_fact.value_text) if number_fact is not None and number_fact.value_text is not None else None
            top, bottom = (validate_cell_coordinate(part)[0] for part in cell.split(":"))

            def position(item):
                ref = identity(item[1].get("source_pl_ref"))
                inside = ref is not None and ref.worksheet_name == sheet and top <= ref.physical_row <= bottom
                return (0 if inside else 1, ref.physical_row if ref else 10 ** 9, item[0])
            anchor_index, anchor = min(members, key=position)
            for i, row in members:
                row["pallet_group_id"] = anchor["pallet_group_id"]
                row["is_pallet_group_anchor"] = i == anchor_index
                if printed is not None and position((i, row))[0] == 0:
                    row["pallet_no"] = str(int(printed) if isinstance(printed, float) and printed.is_integer() else printed)          # 合并格只印一个托号，格内各行的托号就是它（模型改写的不留）
                for key in SHARED_VALUE_FIELDS:
                    row[key] = facts[key] if i == anchor_index else None
                if i != anchor_index and anchor.get("volume_basis") is not None:
                    row["volume_basis"] = anchor["volume_basis"]          # 并入同托后材积按该托计，不再按本行纸箱另计
                if row.get("pallet_tare_included") is None:
                    row["pallet_tare_included"] = facts["pallet_tare_included"]
            merged.append({"source": source, "sheet": sheet, "cell": cell, "groups": groups, "rows": [i for i, _ in members]})
    return merged


def shared_pallet_issues(value, materials):
    """每个被拆分的托号合并格一题（路径挂在首组首行的组号上，允许字段覆盖格内各组全部行），返回 (题目列表, 已退回的合并格)。"""
    items, flagged = [], set()
    for source, sheet, cell, groups, indexes in shared_pallet_groups(value, materials):
        flagged.add((source, sheet, cell))
        reason = (f"本文件托号合并格 {sheet} {cell} 只印一个托号，却被分成 {len(groups)} 个托组（{'、'.join(map(str, groups))}），"
                  "各组都给了托数或托盘尺寸，同一托会被计两次。托组只按原件托号、托号／托盘尺寸合并格和合计判断，"
                  "与行属于哪张发票无关；跨发票共用一托时各行用同一 pallet_group_id，托盘尺寸、托数只在锚点给一次。"
                  "原件确为不同托时保留并在说明中给出依据。")
        items.append({**issue(f"/packing_list/lines/{indexes[0][0]}/pallet_group_id", reason, source=source),
                      "shared_pallet_review": True, "shared_pallet_rows": [i for group in indexes for i in group]})
    return items, flagged


def apply_unresolved_shared_pallets(value, materials, flagged):
    """已退回的合并格重判后仍拆分：保留首组，其余组的托数、托盘尺寸留空且材积不计，给一条重要提示。"""
    warnings = []
    lines = rows(value.get("packing_list", {}).get("lines"))
    for source, sheet, cell, groups, _ in shared_pallet_groups(value, materials):
        if (source, sheet, cell) not in flagged:
            continue
        for row in lines:
            if isinstance(row, dict) and _owner(row) == source and row.get("pallet_group_id") in groups[1:]:
                row["crate_pallets"] = None
                row["pallet_size_cm"] = None
                row["volume_basis"] = "unknown"
        warnings.append({**issue("/packing_list/shared_pallet_split",
            f"{source} {sheet} 托号合并格 {cell} 只印一个托号，复核后仍被分为 {len(groups)} 个托组；"
            "除第一组外，其余组的托数和托盘尺寸已留空、材积不计，总托数和总材积因此留空。",
            source=source, review=False),
            "level": "important", "category": "weight_volume", "kind": "conflict", "status": "uncertain",
            "code": "PL_SHARED_PALLET_SPLIT", "title": "同一托被拆成多个托组",
            "suggestion": "请按原件托号和托盘尺寸核对这些行是否共用一托，并补填托数和材积。",
            "effect": "托数、托盘尺寸、总托数和总材积留空。",
            "locations": [{"source_name": source, "worksheet_name": sheet, "cell_range": cell, "relation": "evidence"}]})
    return warnings
