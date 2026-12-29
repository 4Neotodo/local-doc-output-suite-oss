"""写入客户基础表交换合同 v2 的原箱单观察，由接收包负责累计。"""

from collections import defaultdict
from decimal import Decimal
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
from unicodedata import normalize

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font
from openpyxl.utils.cell import coordinate_from_string, get_column_letter
from .evidence import unit_factor, _unit_word_present
from .source_layout import _row_measure


HEADERS = tuple(
    "客户代码,客户名称,工厂代码,工厂简称,客户产品型号,产品描述,包装口径,每箱数量,箱长(cm),箱宽(cm),箱高(cm),单箱净重(kg),单箱毛重(kg),单品托装数量,托长(cm),托宽(cm),托高(cm),单托净重(kg),单托毛重(kg),来源文件,来源SHA256,来源工作表,来源行,来源单据号,单箱材积(m³),单托材积(m³),交接批次".split(
        ","
    )
)
FIELDS = ("quantity", "length", "width", "height", "net", "gross", "volume")
# 这里是计量单位精确换算，字段、口径和来源的位置由同一次识别给出。
LENGTH_FIELDS = {"length", "width", "height"}
LENGTH = {
    "mm": ".1",
    "毫米": ".1",
    "cm": "1",
    "厘米": "1",
    "m": "100",
    "米": "100",
    "in": "2.54",
    "inch": "2.54",
    "inches": "2.54",
    "英寸": "2.54",
}

# 提示里给用户看的名称；键名本身是识别协议，不展示。
NAMES = {"customer_code": "客户代码", "customer_name": "客户名称", "factory_code": "工厂代码", "factory": "工厂简称",
         "customer_model": "客户产品型号", "description": "产品描述", "invoice_no": "发票号",
         "single_product_pallet": "单型号整托", "carton": "单箱", "mixed_pallet": "混托",
         "quantity": "装量", "length": "长", "width": "宽", "height": "高", "net": "净重", "gross": "毛重",
         "volume": "材积"}


def _text(source, item, sheet):
    return source.field_value(item, sheet=sheet)[0] or None


def _number(source, item, sheet, member_rows, goods):
    """从原始数值／缓存读取；文本尺寸允许模型指定原文中的完整数字。"""
    if not isinstance(item, dict) or item.get("confirmed") is False:
        raise ValueError("缺少已确认数值来源")
    ref = item.get("ref")
    if not isinstance(ref, dict):
        raise ValueError("缺少数值的原始单元格")
    cell = ref.get("cell")
    if ref.get("sheet", sheet) != sheet or not isinstance(cell, str):
        raise ValueError("缺少本箱单工作表内的单元格")
    _, number = coordinate_from_string(cell)
    if number in goods and number not in member_rows:
        col, _ = coordinate_from_string(cell)
        if not any(cell == area.start_cell.coordinate and any(f"{col}{i}" in area for i in member_rows)
                   for area in source.workbook[sheet].merged_cells.ranges):
            raise ValueError("数值引用了其他货物行")
    fact = source.facts.get((sheet, cell))
    if fact is None:
        raise ValueError("来源无可读数值")
    try:
        value = fact.numeric_value()
    except ValueError:
        # 多维尺寸文字中的某个轴必须是原文中的完整数字，不能截取一部分。
        if fact.is_formula:
            raise ValueError("原公式缺少可用缓存") from None
        original = source.workbook[sheet][cell].value
        raw = str(item.get("value") or "").strip()
        part, separator = item.get("part"), item.get("separator")
        if not raw and isinstance(original, str) and type(part) is int and isinstance(separator, str) and separator:
            # “115.5*164.5*H70.5”按分隔符取第几段，与 pl_layout.cartons 的写法相同。
            segments = original.split(separator)
            raw = segments[part - 1].strip() if 1 <= part <= len(segments) else ""
        found = re.fullmatch(r"[^\d.+-]*([+-]?\d+(?:\.\d+)?)[^\d.]*", raw)  # “H70.5”是高 70.5
        if not isinstance(original, str) or not found:
            raise ValueError("数值片段不是原表中的明确数字")
        raw = found[1]
        if not re.search(r"(?<![\d.])" + re.escape(raw) + r"(?![\d.])", original):
            raise ValueError("数值片段无法回查原表")
        value = Decimal(raw)
    if not value.is_finite() or value < 0:
        raise ValueError("包装数值必须是非负有限数")
    return value, source.location(ref, sheet=sheet)


def _located(ws, number, item):
    """按 pl_layout.cartons 的写法只给列号的，补成本行的原格；divide_by 直接给出单元格的，补上 ref 一层。"""
    if not isinstance(item, dict):
        return item
    if not item.get("ref") and item.get("column"):
        return _row_measure(ws, number, item)
    divisor = item.get("divide_by")
    if isinstance(divisor, dict) and not divisor.get("ref") and divisor.get("cell"):
        return {**item, "divide_by": {"ref": divisor}}
    return item


def _located_fields(ws, number, fields):
    fields = {key: _located(ws, number, item) for key, item in fields.items()}
    # 长宽高写在同一格时单位是同一个，识别服务常常只在长上写一次。
    axes = [fields[key] for key in ("length", "width", "height") if isinstance(fields.get(key), dict)]
    for item in axes:
        if not item.get("unit") and not item.get("unit_proof"):
            same = next((other for other in axes if (other.get("unit") or other.get("unit_proof")) and other.get("ref") == item.get("ref")), None)
            if same:
                item.update({key: same[key] for key in ("unit", "unit_ref", "unit_proof") if key in same})
    return fields


def _measure(source, item, key, sheet, members, goods):
    value, location = _number(source, item, sheet, members, goods)
    if key != "quantity":
        unit_fact = item.get("unit_proof")
        if not isinstance(unit_fact, dict):
            unit_fact = {}
        unit = unit_fact.get("value") or item.get("unit")
        ref = unit_fact.get("ref") or item.get("unit_ref") or item["ref"]
        if not isinstance(ref, dict):
            raise ValueError("单位没有可回查的位置")
        names = ref.get("cells") or [ref["cell"]]
        cells = [source.workbook[ref.get("sheet", sheet)][cell] for cell in names]
        original = " ".join(f"{cell.value} {cell.number_format}" for cell in cells)
        if not isinstance(unit,str) or not unit.strip():
            raise ValueError("原计量单位未能确认")
        unit_kind = "volume" if key == "volume" else "gross_weight"
        if key in LENGTH_FIELDS:
            token = normalize("NFKC", unit).strip().casefold()
            if token not in LENGTH or not _unit_word_present(unit, original, scalar=False):
                raise ValueError("尺寸单位缺少明确依据")
            factor = Decimal(LENGTH[token])
        else:
            if not _unit_word_present(unit, original, scalar=False):
                raise ValueError("单位不适用于该数值")
            _, factor = unit_factor(unit, unit_kind)
        value *= factor
    if "divide_by" in item:
        if key in LENGTH_FIELDS:
            raise ValueError("包装尺寸不能按包装数分摊")
        count, divisor_location = _number(source, item["divide_by"], sheet, members, goods)
        if count <= 0 or count != count.to_integral_value():
            raise ValueError("同范围包装数不是正整数")
        value /= count
        location += " / 按同范围包装数折算：" + divisor_location
    if item.get("qualifier"):
        try:
            wording = _text(source, item["qualifier"], sheet)
        except (KeyError, ValueError, TypeError):
            wording = None
        if wording:
            location += " / " + wording + "：" + source.location(item["qualifier"]["ref"], sheet=sheet)
    return value, location


def _physical_group(row):
    # Group identity is the model's relational conclusion; it need not literally occur in a cell.
    assessment = row.get("customs_assessment")
    claim = assessment.get("physical_group") if isinstance(assessment, dict) else None
    value = claim.get("value") if isinstance(claim, dict) else claim
    return value if isinstance(value, str) and value.strip() else None


def _invoice_facts(documents, sources, relations):
    """只在已建立的本行对应范围内补客户身份及单号。"""
    invoices = {
        r["id"]: (doc, r)
        for doc in documents
        if doc.get("role") == "invoice"
        for r in doc.get("customs_rows", ())
    }
    result = defaultdict(lambda: defaultdict(set))
    for edge in relations.get("customs_links", ()):
        if not isinstance(edge, dict) or not edge.get("pl_row"):
            continue
        linked = edge.get("source_rows") or ()
        if isinstance(linked, str):
            linked = (linked,)
        if not isinstance(linked, (list, tuple)):
            continue
        for identifier in linked:
            if not isinstance(identifier, str) or identifier not in invoices:
                continue
            doc, row = invoices[identifier]
            source = sources[doc["source_id"]]
            for name in ("customer_code", "customer_name", "invoice_no"):
                for fields in (row.get("fields", {}), doc.get("fields", {})):
                    try:
                        value = _text(source, fields.get(name), row["anchor"]["sheet"])
                    except (ValueError, TypeError, KeyError):
                        continue
                    if value:
                        result[edge["pl_row"]][name].add(value)
    return result


def write_handoff(destination, *, documents, sources, purchases, run_id, relations=None):
    """目标应为本次新候选路径；没有可交接观察时仅返回反馈。"""
    dest = Path(destination)
    if dest.exists() or not isinstance(run_id, str) or not run_id.strip():
        raise ValueError("本次交接未能生成可保存的文件")
    wb = Workbook()
    ws = wb.active
    ws.title = "产品包装明细"
    ws.append(HEADERS)
    messages = []
    observations = 0
    invoice_facts = _invoice_facts(documents, sources, relations or {})
    for doc in documents:
        if doc.get("role") != "pl":
            continue
        source = sources[doc["source_id"]]
        if source.workbook is None:
            continue
        digest = source.snapshot.sha256
        if len(digest) != 64 or any(c not in "0123456789abcdef" for c in digest):
            raise ValueError("无法核对本次读取的箱单。请重新放入箱单后处理")
        absent = set()
        by_sheet = defaultdict(dict)
        duplicate = set()
        for row in doc.get("customs_rows", ()):
            if purchases.get(row['id'], {}).get('zero'):
                continue
            anchor = row["anchor"]
            sheet, n = anchor["sheet"], anchor["row"]
            if n in by_sheet[sheet]:
                duplicate.add((sheet, n))
            by_sheet[sheet][n] = row
        for sheet, rows in by_sheet.items():
            written_pallets = set()
            group_rows = defaultdict(set)
            for number, line in rows.items():
                group = _physical_group(line)
                if group:
                    group_rows[group].add(number)
            for n, row in sorted(rows.items()):
                prefix = f"{source.name} / {sheet}!{n}"
                raw_observations = row.get("packing_observations") or []
                if isinstance(raw_observations, dict):
                    raw_observations = (raw_observations,)
                if not isinstance(raw_observations, (list, tuple)):
                    continue
                for obs in raw_observations:
                    try:
                        kind = obs["basis"]
                        if kind == "mixed_pallet":
                            messages.append(f"{prefix}：混托整体未交接，单独有据的单箱另行处理")
                            continue
                        if kind not in {"carton", "single_product_pallet"}:
                            raise ValueError("包装口径未确定")
                        members = {n}
                        if kind == "single_product_pallet":
                            declared = obs.get("member_rows", ())
                            if type(declared) is int:
                                declared = (declared,)
                            if isinstance(declared, (list, tuple)):
                                members.update(i for i in declared if type(i) is int)
                            group = _physical_group(row)
                            if group:
                                members.update(group_rows[group])
                        if any(i < 1 or i > source.workbook[sheet].max_row or (sheet,i) in duplicate for i in members):
                            raise ValueError("观察的原始货物行无法唯一定位")
                        members = tuple(sorted(members))
                        identity = {}
                        unread = set()
                        for name in (
                            "customer_code",
                            "customer_name",
                            "customer_model",
                            "english_description",
                            "factory_code",
                            "factory",
                        ):
                            vals = set()
                            noted = len(messages)
                            for member in members:
                                line = rows.get(member)
                                if line is None:
                                    continue
                                if name in {"factory_code", "factory"} and line["id"] in purchases:
                                    value = purchases[line["id"]].get(name)
                                else:
                                    item = line["fields"].get(name)
                                    if not item and name in {"customer_code", "customer_name"}:
                                        item = doc["fields"].get(name)
                                    try:
                                        value = _text(source, item, sheet)
                                    except (KeyError, TypeError, ValueError) as error:
                                        messages.append(f"{prefix}：{NAMES.get(name, name)} 待补，{error}")
                                        value = None
                                if value:
                                    vals.add(value)
                                if name in {"customer_code", "customer_name"}:
                                    vals.update(invoice_facts[line["id"]][name])
                            if len(vals) > 1:
                                if kind == "single_product_pallet" and name in {
                                    "customer_code",
                                    "factory_code",
                                    "customer_model",
                                }:
                                    raise ValueError("同一托内的货物信息不一致：" + NAMES.get(name, name))
                                messages.append(f"{prefix}：同一托内的货物信息不一致，{NAMES.get(name, name)} 待补")
                                vals.clear()
                            if kind == "single_product_pallet" and name == "customer_model" and not vals:
                                messages.append(f"{prefix}：该整托的客户型号待补")
                            identity[name] = next(iter(vals), None)
                            if name in {"customer_code", "customer_name"} and not vals and len(messages) == noted:
                                unread.add(name)
                        if kind == "single_product_pallet":
                            if members in written_pallets:
                                raise ValueError("同一单型号整托观察重复，未再次累计")
                        fields = obs["fields"]
                        if not isinstance(fields, dict):
                            raise ValueError("包装观察缺少字段")
                        result = {}
                        proof = {}
                        fields = _located_fields(source.workbook[sheet], n, fields)
                        for key in FIELDS:
                            if not fields.get(key):
                                continue
                            try:
                                if kind == "carton":
                                    shared = {
                                        "net": "group_net_kg",
                                        "gross": "group_gross_kg",
                                        "volume": "group_cbm",
                                    }.get(key)
                                    group_ref = (
                                        (row["fields"].get(shared) or {}).get("ref") if shared else None
                                    )
                                    if group_ref and source.location(
                                        group_ref, sheet=sheet
                                    ) == source.location(fields[key]["ref"], sheet=sheet):
                                        raise ValueError("整托共享数值不能作为单箱数据")
                                result[key], proof[key] = _measure(source, fields[key], key, sheet, members, rows)
                            except (ValueError, TypeError, KeyError, ArithmeticError) as error:
                                if kind == "carton" and key == "volume" and LENGTH_FIELDS.issubset(result):
                                    continue  # 长宽高已采用，用户不需要另补单箱材积。
                                messages.append(f"{prefix}：{NAMES.get(kind, kind)}的{NAMES.get(key, key)} 待补，{error}")
                        if not result:
                            raise ValueError("没有独立可回查的包装数值")
                        number = None
                        try:
                            number = _text(source, doc.get("fields", {}).get("invoice_no"), sheet) or _text(
                                source, (doc.get("c1_header") or {}).get("invoice_no"), sheet
                            )
                            if not number and doc.get("identity"):
                                number = _text(
                                    source, {"value": doc["identity"], "ref": doc.get("identity_ref")}, sheet
                                )
                        except (KeyError, TypeError, ValueError) as error:
                            messages.append(f"{prefix}：来源单据号待补，{error}")
                        if not number:
                            known = set().union(
                                *(invoice_facts[rows[i]["id"]]["invoice_no"] for i in members if i in rows)
                            )
                            if len(known) == 1:
                                number = known.pop()
                            elif len(known) > 1:
                                messages.append(f"{prefix}：关联的 Invoice 单号不唯一")
                        values = (
                            [
                                identity[key]
                                for key in (
                                    "customer_code",
                                    "customer_name",
                                    "factory_code",
                                    "factory",
                                    "customer_model",
                                    "english_description",
                                )
                            ]
                            + [kind]
                            + [None] * 12
                        )
                        start = 7 if kind == "carton" else 13
                        for i, key in enumerate(FIELDS[:6]):
                            values[start + i] = result.get(key)
                        values += [
                            source.name,
                            digest,
                            sheet,
                            ",".join(map(str, members)),
                            number,
                            result.get("volume") if kind == "carton" else None,
                            result.get("volume") if kind == "single_product_pallet" else None,
                            run_id,
                        ]
                        # Excel 数字有效位有限，超长的精确值按十进制文本交给 v2 读者。
                        values = [
                            format(v, "f") if isinstance(v, Decimal) and len(v.as_tuple().digits) > 15 else v
                            for v in values
                        ]
                        ws.append(values)
                        for i, value in enumerate(values, 1):
                            if isinstance(value, str):
                                ws.cell(ws.max_row, i).data_type = "s"
                        scope = obs.get("scope_proof")
                        if isinstance(scope, dict) and isinstance(scope.get("ref"),dict):
                            try:
                                ws.cell(ws.max_row, 7).comment = Comment(source.location(scope["ref"],sheet=sheet), "LDOS")
                            except (ValueError, KeyError, TypeError):
                                pass  # 说明位置可选，实际输出值已逐项回查。
                        for i, key in enumerate(FIELDS):
                            if key in proof:
                                col = start + i + 1 if key != "volume" else 25 if kind == "carton" else 26
                                ws.cell(ws.max_row, col).comment = Comment(proof[key], "LDOS")
                        observations += 1
                        absent |= unread
                        if kind == "single_product_pallet":
                            written_pallets.add(members)
                            for key in FIELDS:
                                if not fields.get(key):
                                    messages.append(f"{prefix}：单型号整托的{NAMES[key]} 待补，没有读到")
                    except (ValueError, TypeError, KeyError) as error:
                        messages.append(f"{prefix}：包装观察未交接，{error}")
        if absent:
            fields = "、".join(NAMES[name] for name in ("customer_code", "customer_name") if name in absent)
            where = "“待确认与导入记录”的“身份确认”表" if "customer_code" in absent else "客户产品包装基础表"
            messages.append(f"{source.name}：没有读到{fields}，已留空。存入客户产品包装基础表后，可在{where}里补填")
    if observations:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for col, cell in enumerate(ws[1], 1):
            cell.font = Font(bold=True)
            ws.column_dimensions[get_column_letter(col)].width = {6: 42, 20: 36, 21: 67, 27: 33}.get(col, 19)
        with NamedTemporaryFile(dir=dest.parent, suffix=".xlsx", delete=False) as tmp:
            temporary = Path(tmp.name)
        try:
            wb.save(temporary)
            temporary.replace(dest)
        finally:
            temporary.unlink(missing_ok=True)
    wb.close()
    return observations, messages
