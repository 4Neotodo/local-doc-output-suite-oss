"""消费当前工作簿的人工维护差异，原始观察不变；所有变更随候选事务保存。"""
from __future__ import annotations
import copy
import hashlib
from datetime import date
from collections import defaultdict
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from local_doc_output.phase_b.workspaces import ensure_regular_file
from .business import (DISPLAY_FIELDS, EXTRA_HEADERS, EXTRA_NUMERIC, FIELDS, HEADERS, NUMERIC, IDENTITY,
                       V1_FIELDS, V1_HEADERS, effective, summaries, record_key,
                       text, decimal, number, customer_filename, make_observation, add_observation)
from .factory_reference import with_saved_resolution
from .workbook import (AUDIT_HEADERS, SHEET, SUMMARY_HEADERS, V1_SUMMARY_HEADERS,
                       index_controlled_sheet, summary_formulas, summary_formulas_for_columns)


def current_observations(state):
    return [
        with_saved_resolution(state, item, effective(item, state["confirmations"], state["manual_records"]))
        for item in state["observations"].values()
    ]


def _value(cell, field, location):
    if cell.data_type in {"f", "e"}:
        raise ValueError(f"{location}：维护输入请填写明确值，不能使用公式或错误值")
    value = text(cell.value) or None
    if value is not None and field in NUMERIC:
        try:
            return number(decimal(value))
        except ValueError as exc:
            raise ValueError(f"{location}：{exc}") from None
    return value


def _accepted_summary_formulas(row, columns, *, legacy=False):
    c_vol, c_pvol, c_pgross = summary_formulas(row, legacy=legacy)
    d_vol, d_pvol, d_pgross = summary_formulas_for_columns(row, columns)
    direct = f"{get_column_letter(columns['原文每包装材积(m³)'])}{row}"
    length, width, height = (f"{get_column_letter(columns[label])}{row}" for label in ("长(cm)", "宽(cm)", "高(cm)"))
    explicit_vol = f'=IF(ISNUMBER({direct}),{direct},IF(COUNT({length},{width},{height})=3,{length}*{width}*{height}/1000000,""))'
    return ({c_vol, d_vol, explicit_vol}, {c_pvol, d_pvol}, {c_pgross, d_pgross})


def consume_current(state, workspace):
    before = {item["id"]: item for item in current_observations(state)}
    customers = defaultdict(list)
    for item in before.values():
        if item["values"].get("customer_code"):
            customers[item["values"]["customer_code"]].append(item)
    changes, removed, sources, additions = {}, set(), {}, []

    def change(oid, field, value, location):
        if value == before[oid]["values"].get(field):
            return
        key = record_key(state["observations"][oid])
        pending = changes.setdefault(key, {})
        if field in pending and pending[field] != value:
            raise ValueError(f"{location}：同一记录在两处被改为不同值，请统一后生成")
        pending[field] = value
        sources.setdefault(key, []).append(location)

    for customer, items in sorted(customers.items()):
        path = workspace.formal_output_current / customer_filename(customer)
        if not path.exists():
            raise ValueError(f"当前基础表缺失：{path.name}；请在“结果”页的“历史版本与恢复”或“工作区管理”中恢复后生成，避免覆盖人工维护内容")
        ensure_regular_file(workspace.root, path)
        book = load_workbook(path, data_only=False, keep_links=False)
        try:
            if "估算参考明细" not in book or SHEET not in book:
                raise ValueError(f"{path.name}：基础表工作表不完整，请在“结果”页的“历史版本与恢复”中恢复备份")
            sheet = book["估算参考明细"]
            present_summary = {cell.value for cell in sheet[1] if isinstance(cell.value, str) and cell.value}
            is_legacy = ("完整描述/规格" in present_summary
                         and not ({"客户名称", "工厂简称", "产品描述"} & present_summary))
            if is_legacy:
                labels, identity_headers, identity_fields = V1_SUMMARY_HEADERS, V1_SUMMARY_HEADERS[:5], IDENTITY
            else:
                labels, identity_headers, identity_fields = SUMMARY_HEADERS, SUMMARY_HEADERS[:7], DISPLAY_FIELDS + ("basis",)
            summary_index = index_controlled_sheet(
                sheet, required=labels, allowed_only=set(labels), source=path.name
            )
            columns = summary_index.columns
            # The summary shows one display value for all equivalent observations.
            # Compare against that displayed value before applying a manual edit.
            displayed = {item["id"]: entry["values"]
                         for entry in summaries(sorted(items, key=lambda item: item["id"]))
                         for item in entry["records"]}
            seen = set()
            for row in range(2, sheet.max_row + 1):
                if not any(sheet.cell(row, col).value is not None and text(sheet.cell(row, col).value) != ""
                           for col in columns.values()):
                    continue
                location = f"{path.name} / 估算参考明细 / 第{row}行"
                ids = text(sheet.cell(row, columns["观察ID"]).value).split()
                if len(ids) != len(set(ids)) or any(oid not in displayed or oid in seen for oid in ids):
                    raise ValueError(f"{location}：观察ID未知或重复，请恢复原ID；新增记录请留空ID")
                seen.update(ids)
                basis = _value(sheet.cell(row, columns["包装口径"]), "basis", location)
                if basis not in {"carton", "single_product_pallet"}:
                    raise ValueError(f"{location}：包装口径只能是 carton 或 single_product_pallet")
                prefix = "carton" if basis == "carton" else "pallet"
                field_labels = list(zip(identity_fields, identity_headers)) + [
                    (f"{prefix}_quantity", "每包装装量"),
                    (f"{prefix}_length", "长(cm)"),
                    (f"{prefix}_width", "宽(cm)"),
                    (f"{prefix}_height", "高(cm)"),
                    (f"{prefix}_net", "净重(kg)"),
                    (f"{prefix}_gross", "毛重(kg)"),
                ]
                values = {
                    field: _value(sheet.cell(row, columns[label]), field, f"{location} / {label}")
                    for field, label in field_labels
                }
                if not values["customer_code"]:
                    raise ValueError(f"{location}：客户代码不能清空；删除整行可停用该记录")
                volume = sheet.cell(row, columns["每包装材积(m³)"])
                vol_formulas, pvol_formulas, pgross_formulas = _accepted_summary_formulas(row, columns, legacy=is_legacy)
                if volume.data_type == "f":
                    if volume.value not in vol_formulas:
                        raise ValueError(f"{location}：材积公式已改变；请填明确材积数值，或恢复原公式")
                    values[prefix + "_volume"] = _value(sheet.cell(row, columns["原文每包装材积(m³)"]), prefix + "_volume", location)
                else:
                    values[prefix + "_volume"] = _value(volume, prefix + "_volume", location)
                for name, allowed_formulas in (("每件材积(m³)", pvol_formulas), ("每件毛重(kg)", pgross_formulas)):
                    if ids and sheet.cell(row, columns[name]).value not in allowed_formulas:
                        raise ValueError(f"{location}：每件值由装量、材积和毛重计算，请修改对应输入列")
                if ids:
                    for oid in ids:
                        if before[oid]["values"]["basis"] != basis:
                            old = "carton" if before[oid]["values"]["basis"] == "carton" else "pallet"
                            for field in NUMERIC:
                                if field.startswith(old + "_"):
                                    change(oid, field, None, location)
                        for field, value in values.items():
                            if value != displayed[oid].get(field):
                                change(oid, field, value, location)
                else:
                    if any(not values.get(field) for field in IDENTITY):
                        raise ValueError(f"{location}：新增记录需填写客户、工厂、型号、完整描述及包装口径")
                    origin = {"file": path.name, "sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
                              "sheet": sheet.title, "row": str(row), "document": None, "evidence": "用户在当前基础表新增"}
                    observation = make_observation(values, origin=origin, transport=origin, raw=values)
                    observation["updated_on"] = date.today().isoformat()
                    additions.append(observation)
            removed.update(record_key(state["observations"][oid]) for oid in displayed.keys() - seen)
            detail = book[SHEET]
            present_detail = {cell.value for cell in detail[1] if isinstance(cell.value, str) and cell.value}
            if is_legacy and not ({"工厂简称", "其他工厂简称声明及来源", "工厂对应依据"} & present_detail):
                detail_headers, detail_fields = V1_HEADERS, V1_FIELDS
            else:
                detail_headers, detail_fields = HEADERS, FIELDS
            required_detail = (*detail_headers, *EXTRA_HEADERS, "观察ID")
            allowed_detail = set(detail_headers) | set(EXTRA_HEADERS) | set(AUDIT_HEADERS)
            detail_index = index_controlled_sheet(
                detail, required=required_detail, allowed_only=allowed_detail, source=path.name
            )
            id_col = detail_index.columns["观察ID"]
            source_idx = detail_fields.index("source_file")
            editable_pairs = list(zip(detail_headers[:source_idx], detail_fields[:source_idx]))
            editable_pairs.extend(zip(EXTRA_HEADERS, EXTRA_NUMERIC))
            editable = [(detail_index.columns[label], field) for label, field in editable_pairs]
            visible = {item["id"] for item in items if item["values"].get("basis") != "mixed_pallet"}
            # v0.1.0 may also contain mixed-pallet source rows; they are audit evidence only.
            legacy = {item["id"] for item in items}
            seen_detail = set()
            for row in range(2, detail.max_row + 1):
                oid = text(detail.cell(row, id_col).value)
                if not oid:
                    if any(detail.cell(row, col).value is not None and text(detail.cell(row, col).value) != ""
                           for col, _ in editable):
                        raise ValueError(f"{path.name} / {SHEET} / 第{row}行：新增请填在估算参考明细，来源记录须保留观察ID")
                    continue
                if oid not in legacy or oid in seen_detail:
                    raise ValueError(f"{path.name} / {SHEET}：观察ID未知或重复，请恢复原ID")
                seen_detail.add(oid)
                if oid not in visible:
                    continue
                for col, field in editable:
                    location = f"{path.name} / {SHEET} / {detail.cell(row,col).coordinate}"
                    value = _value(detail.cell(row, col), field, location)
                    if field == "basis" and value not in {"carton", "single_product_pallet", before[oid]["values"]["basis"]}:
                        raise ValueError(f"{location}：维护口径只能是 carton 或 single_product_pallet")
                    if field == "customer_code" and not value:
                        raise ValueError(f"{location}：客户代码不能清空")
                    change(oid, field, value, location)
            removed.update(record_key(state["observations"][oid]) for oid in visible - seen_detail)
        finally:
            book.close()
    if removed & changes.keys():
        raise ValueError("同一记录同时被删除和修改，请统一后生成；已有基础表保持不变")
    changed = 0
    for key in changes.keys() | removed:
        previous = state["manual_records"].get(key, {"fields": {}, "excluded": False})
        entry = copy.deepcopy(previous)
        entry["fields"].update(changes.get(key, {}))
        revisions = entry.setdefault("field_revisions", {})
        for field in changes.get(key, {}):
            revisions[field] = len(state["confirmation_history"]) + len(state["manual_history"]) + 1
        entry["excluded"] = entry["excluded"] or key in removed
        if entry != previous:
            state["manual_records"][key] = entry
            state["manual_history"].append({"record_key": key, "before": previous, "after": copy.deepcopy(entry),
                                            "locations": sources.get(key, ["用户删除当前基础表行"])})
            changed += 1
    for item in additions:
        if add_observation(state, item):
            key = record_key(item)
            state["manual_records"][key] = {"fields": {}, "excluded": False}
            state["manual_history"].append({"record_key": key, "added": True, "origin": item["origin"]})
            changed += 1
    return changed
