"""跨簿历史迁入：逐单元格回读，保留原簿追溯表，按真实坐标改写引用。

仅处理本模块可保真的 XLSX 对象；不可支持对象在修改目标簿之前定位并拒绝
本份历史迁入。其他邮件和首次以原历史簿为底座的路径由调用方继续处理。
"""
from __future__ import annotations

from copy import copy, deepcopy
from pathlib import Path
import re
import zipfile
import xml.etree.ElementTree as ET

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.comments import Comment
from openpyxl.formula.tokenizer import Tokenizer, TokenizerError
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.workbook.properties import CalcProperties

from .business import HEADERS, FIELDS, text

_A1 = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)\Z")
_COL_RANGE = re.compile(r"\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}\Z")
_ROW_RANGE = re.compile(r"\$?[1-9][0-9]*:\$?[1-9][0-9]*\Z")
_XML_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


class UnsupportedTransfer(ValueError):
    def __init__(self, location, reason):
        self.location, self.reason = str(location), str(reason)
        super().__init__(self.reason)


def _problem(path, location, reason):
    return {"level": "important", "title": "本份历史表尚未迁入", "source_name": Path(path).name,
        "location": str(location), "message": str(reason),
        "action": "现有正式表和原历史附件均保留；可在新工作区以该原历史簿作为首次底座导入，或先在Excel中处理所列对象后重新导入。"}


def _last_content_row(sheet):
    last = max((cell.row for cell in sheet._cells.values() if cell.value is not None and cell.value != ""), default=1)
    while True:
        extended = max([last] + [area.max_row for area in sheet.merged_cells.ranges if area.min_row <= last])
        if extended == last:
            return last
        last = extended


def _unique_name(existing, source_title):
    base = source_title + "（历史原表）"
    title, suffix = base[:31], 2
    while title.casefold() in {x.casefold() for x in existing}:
        tail = f"({suffix})"
        title, suffix = base[:31 - len(tail)] + tail, suffix + 1
    existing.add(title)
    return title


def _quoted(title):
    return "'" + title.replace("'", "''") + "'"


def _split_reference(value, current_title, all_titles, location):
    if "[" in value or "]" in value:
        raise UnsupportedTransfer(location, "公式或链接含外部工作簿/结构化表引用：" + value)
    if "!" in value:
        raw_title, address = value.rsplit("!", 1)
        title = raw_title[1:-1].replace("''", "'") if raw_title.startswith("'") and raw_title.endswith("'") else raw_title
        if ":" in title:
            raise UnsupportedTransfer(location, "公式含三维工作表范围引用：" + value)
        matching = [name for name in all_titles if name.casefold() == title.casefold()]
        if len(matching) != 1:
            raise UnsupportedTransfer(location, "公式引用的来源工作表无法唯一定位：" + value)
        title, explicit = matching[0], True
    else:
        title, address, explicit = current_title, value, False
    if _COL_RANGE.fullmatch(address) or _ROW_RANGE.fullmatch(address):
        return title, address, explicit, None
    pieces = address.split(":")
    cells = []
    if len(pieces) not in (1, 2):
        raise UnsupportedTransfer(location, "仅支持普通A1单元格或范围引用，无法迁移：" + value)
    for piece in pieces:
        match = _A1.fullmatch(piece)
        if match is None:
            raise UnsupportedTransfer(location, "公式含命名范围或非普通A1引用：" + value)
        cabs, letters, rabs, number = match.groups()
        col, row = column_index_from_string(letters), int(number)
        if col > 16384 or row > 1048576:
            raise UnsupportedTransfer(location, "公式单元格引用超出XLSX范围：" + value)
        cells.append((col, row, bool(cabs), bool(rabs)))
    return title, address, explicit, cells


def _cell_address(cell):
    col, row, cabs, rabs = cell
    return ("$" if cabs else "") + get_column_letter(col) + ("$" if rabs else "") + str(row)


def _affine(mapping, start, end):
    if end < start:
        return None
    if end - start + 1 > len(mapping) or start not in mapping or end not in mapping:
        return None
    shift = mapping[start] - start
    return shift if all(mapping.get(x) == x + shift for x in range(start, end + 1)) else None


def _hyperlink_literals(tokens, current_title, plan, location, *, to_main):
    """只改HYPERLINK首参数的内部文字地址；显示文字与其他字符串原样保留。"""
    for index, token in enumerate(tokens):
        if not (token.type == "FUNC" and token.subtype == "OPEN"
                and token.value[:-1].rsplit(".", 1)[-1].upper() == "HYPERLINK"):
            continue
        argument, depth = [], 0
        for part in tokens[index + 1:]:
            if depth == 0 and (part.type == "SEP" and part.subtype == "ARG"
                               or part.type == "FUNC" and part.subtype == "CLOSE"):
                break
            if part.subtype == "OPEN":
                depth += 1
            elif part.subtype == "CLOSE":
                depth -= 1
            if part.type != "WHITE-SPACE":
                argument.append(part)
        if len(argument) != 1 or argument[0].type != "OPERAND" or argument[0].subtype != "TEXT":
            raise UnsupportedTransfer(location,
                "HYPERLINK位置含动态或复杂表达式，无法保证迁入后仍跳转至相同位置；请先改为明确的文字地址")
        literal = argument[0].value[1:-1].replace('""', '"')
        if not literal.startswith("#"):
            continue  # 外部URL或文件地址保持原字，不推断成内部链接。
        body = literal[1:]
        try:
            _split_reference(body, current_title, plan["source_titles"], location)
            updated = _formula("=" + body, current_title, plan, location, to_main=to_main)[1:]
        except UnsupportedTransfer as error:
            raise UnsupportedTransfer(location, "HYPERLINK内部位置不能安全迁移：" + error.reason) from error
        argument[0].value = '"' + ("#" + updated).replace('"', '""') + '"'


def _formula(source, current_title, plan, location, *, to_main=False, offset=(0, 0), extent=(1, 1)):
    if source is None or source == "":
        return source
    if not isinstance(source, str):
        raise UnsupportedTransfer(location, "数组公式或数据表公式不能按普通A1公式安全迁移")
    had_equals = source.startswith("=")
    try:
        tokens = Tokenizer(source if had_equals else "=" + source).items
    except (TokenizerError, ValueError, IndexError) as exc:
        raise UnsupportedTransfer(location, "公式不能按普通A1引用解析（" + type(exc).__name__ + "）") from exc
    _hyperlink_literals(tokens, current_title, plan, location, to_main=to_main)
    output = []
    for token in tokens:
        if token.type == "FUNC" and token.subtype == "OPEN":
            name = token.value[:-1].rsplit(".", 1)[-1].upper()
            if name in {"INDIRECT", "OFFSET"}:
                raise UnsupportedTransfer(location, "公式使用动态坐标函数" + name + "，无法保证跨簿改写后仍指向相同数据")
        if token.type != "OPERAND" or token.subtype != "RANGE":
            output.append(token.value)
            continue
        title, address, explicit, cells = _split_reference(token.value, current_title, plan["source_titles"], location)
        if not to_main:
            output.append((_quoted(plan["sheet_names"][title]) + "!" if explicit else "") + address)
            continue
        if cells is not None:
            dr, dc = offset
            cells = [(c if ca else c + dc, r if ra else r + dr, ca, ra) for c, r, ca, ra in cells]
            if any(c < 1 or c > 16384 or r < 1 or r > 1048576 for c, r, _, _ in cells):
                raise UnsupportedTransfer(location, "条件规则相对引用平移后超出XLSX坐标范围")
            address = ":".join(_cell_address(c) for c in cells)
        target_title = plan["sheet_names"][title]
        if title == plan["source_first"] and cells is not None:
            height, width = extent
            min_row = min(r for _, r, _, _ in cells)
            max_row = max(r + (0 if ra else height - 1) for _, r, _, ra in cells)
            min_col = min(c for c, _, _, _ in cells)
            max_col = max(c + (0 if ca else width - 1) for c, _, ca, _ in cells)
            row_delta = _affine(plan["row_map"], min_row, max_row)
            col_delta = _affine(plan["col_map"], min_col, max_col)
            if row_delta is not None and col_delta is not None:
                cells = [(c + col_delta, r + row_delta, ca, ra) for c, r, ca, ra in cells]
                address, target_title = ":".join(_cell_address(c) for c in cells), plan["target_title"]
            else:
                missing = any(r not in plan["row_map"] for r in range(max(plan["header_row"] + 1, min_row),
                    min(plan["last_source_row"], max_row) + 1))
                reason = ("引用涉及未迁入的原历史位置，保持指向追溯附表" if missing
                          else "该范围在目标主表不再是连续矩形，保持整段引用追溯附表")
                issue_key = (location, token.value, reason)
                if issue_key not in plan["issue_keys"]:
                    plan["issue_keys"].add(issue_key)
                    plan["issues"].append({"level": "general", "title": "公式保留历史追溯引用",
                        "source_name": plan["source_name"], "location": location,
                        "message": reason + "：" + token.value + " → " + target_title + "。",
                        "action": "可在追溯附表查看完整原公式依赖；其余工作表不参加业务查重。"})
        output.append(_quoted(target_title) + "!" + address)
    rendered = "".join(output)
    return ("=" if had_equals else "") + rendered


def _link(link, current_title, plan, location, *, to_main):
    if link is None:
        return None
    value = copy(link)
    if value.target and not value.target.startswith("#"):
        return value
    for attr in ("target", "location"):
        raw = getattr(value, attr, None)
        if not raw:
            continue
        if attr == "target" and not raw.startswith("#"):
            continue
        body = raw[1:] if raw.startswith("#") else raw
        updated = _formula("=" + body, current_title, plan, location, to_main=to_main)[1:]
        setattr(value, attr, ("#" if raw.startswith("#") else "") + updated)
    return value


def _style(source, target):
    # 样式表ID在工作簿间不通用，必须复制组件而不是复制 _style。
    for name in ("font", "fill", "border", "alignment", "protection"):
        setattr(target, name, copy(getattr(source, name)))
    target.number_format = source.number_format
    # 两项是样式本身的布尔标志，不是应跨簿重新绑定的样式表ID。
    target.quotePrefix = source.quotePrefix
    target.pivotButton = source.pivotButton


def _copy_cell(source, target, *, formula=None, hyperlink=None):
    target.value = deepcopy(source.value) if formula is None else formula
    target.data_type = source.data_type
    _style(source, target)
    target.comment = copy(source.comment) if source.comment else None
    target.hyperlink = hyperlink


def _copy_row_dimension(source, target):
    for name in ("height", "hidden", "outlineLevel", "collapsed", "thickTop", "thickBot"):
        setattr(target, name, getattr(source, name))
    if source.has_style:
        _style(source, target)


def _copy_col_dimension(source, target):
    for name in ("width", "hidden", "outlineLevel", "collapsed", "bestFit"):
        setattr(target, name, getattr(source, name))
    if source.has_style:
        _style(source, target)


def _column_dimension(sheet, column):
    direct = sheet.column_dimensions.get(get_column_letter(column))
    if direct is not None:
        return direct
    for letter, dimension in sheet.column_dimensions.items():
        start = dimension.min or column_index_from_string(letter)
        if start <= column <= (dimension.max or start):
            return dimension
    return None


def _runs(values, mapping):
    values = sorted(set(values))
    if not values:
        return []
    runs, start, previous = [], values[0], values[0]
    for value in values[1:]:
        if value != previous + 1 or mapping[value] != mapping[previous] + 1:
            runs.append((start, previous))
            start = value
        previous = value
    runs.append((start, previous))
    return runs


def _main_rectangles(area, plan):
    rows = [r for r in plan["row_map"] if area.min_row <= r <= area.max_row]
    cols = [c for c in plan["col_map"] if area.min_col <= c <= area.max_col]
    result = []
    for ra, rb in _runs(rows, plan["row_map"]):
        for ca, cb in _runs(cols, plan["col_map"]):
            source = CellRange(min_row=ra, max_row=rb, min_col=ca, max_col=cb)
            target = CellRange(min_row=plan["row_map"][ra], max_row=plan["row_map"][rb],
                min_col=plan["col_map"][ca], max_col=plan["col_map"][cb])
            result.append((source, target))
    return result


def _cf_rule(rule, title, plan, location, *, to_main=False, offset=(0, 0), extent=(1, 1)):
    result = deepcopy(rule)
    result.dxfId = None
    result.formula = [_formula(value, title, plan, location, to_main=to_main, offset=offset, extent=extent)
        for value in result.formula]
    for family in (result.colorScale, result.dataBar, result.iconSet):
        if family is not None:
            for cfvo in family.cfvo:
                if cfvo.type == "formula" and cfvo.val is not None:
                    cfvo.val = _formula(cfvo.val, title, plan, location, to_main=to_main, offset=offset, extent=extent)
    return result


def _preflight_zip(path):
    """只识别本次可安全处理的标准全局元数据；实际高级对象仍明确拒绝。"""
    calc_features = False
    with zipfile.ZipFile(path) as archive:
        for name in archive.namelist():
            if name.startswith(("xl/charts/", "xl/pivot", "xl/slicer", "xl/timeline", "xl/tables/",
                                "xl/activeX/", "xl/embeddings/", "xl/externalLinks/", "xl/threadedComments/", "customXml/")) or "vbaProject" in name:
                raise UnsupportedTransfer(name, "跨簿迁入暂不能保真复制此高级对象；原件和目标均保留")
        roots = {}
        for name in archive.namelist():
            if name.startswith("xl/") and name.endswith(".xml"):
                try:
                    roots[name] = ET.fromstring(archive.read(name))
                except ET.ParseError as exc:
                    raise UnsupportedTransfer(name, "来源XLSX部件XML无效") from exc
        person_refs = any(key.rsplit("}", 1)[-1] == "personId" for root in roots.values()
                          for node in root.iter() for key in node.attrib)
        person_ns = "{http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments}"
        for name in archive.namelist():
            if name.startswith("xl/persons/"):
                root = roots.get(name)
                valid = (not person_refs and root is not None
                         and root.tag == person_ns + "personList" and not root.attrib
                         and not len(root) and not (root.text or "").strip())
                if not valid:
                    raise UnsupportedTransfer(name, "人员登记存在引用、未知内容或关联线程批注，不能保真跨簿复制")
                continue
            if name.startswith("xl/drawings/"):
                if not name.endswith(".vml"):
                    raise UnsupportedTransfer(name, "跨簿迁入暂不能保真复制图形或图表对象")
                vml = ET.fromstring(archive.read(name))
                clients = list(vml.iter("{urn:schemas-microsoft-com:office:excel}ClientData"))
                if not clients or any(node.get("ObjectType") != "Note" for node in clients):
                    raise UnsupportedTransfer(name, "此VML部件含批注以外的绘图对象，不能保真跨簿复制")
            root = roots.get(name)
            if root is None:
                continue
            for container in root.iter(_XML_NS + "extLst"):
                for ext in container:
                    known = False
                    if (ext.tag == _XML_NS + "ext" and set(ext.attrib) == {"uri"} and len(ext) == 1
                            and not (ext.text or "").strip() and not (ext[0].tail or "").strip()):
                        payload = ext[0]
                        ns = "{http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures}"
                        if (name == "xl/workbook.xml" and ext.get("uri") == "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}"
                                and payload.tag == ns + "calcFeatures" and not payload.attrib and not (payload.text or "").strip()
                                and all(node.tag == ns + "feature" and set(node.attrib) == {"name"}
                                        and node.get("name") and not len(node) and not (node.text or "").strip() for node in payload)):
                            known = True
                            calc_features = True
                        for uri, tag, attribute in (
                            ("{EB79DEF2-80B8-43E5-95BD-54CBDDF9020C}",
                             "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}slicerStyles", "defaultSlicerStyle"),
                            ("{9260A510-F301-46A8-8635-F512D64BE5F5}",
                             "{http://schemas.microsoft.com/office/spreadsheetml/2010/11/main}timelineStyles", "defaultTimelineStyle"),
                        ):
                            if (name == "xl/styles.xml" and (ext.get("uri") or "").upper() == uri
                                    and payload.tag == tag and set(payload.attrib) == {attribute}
                                    and payload.get(attribute) and not len(payload) and not (payload.text or "").strip()):
                                known = True
                    if container.attrib or not known:
                        raise UnsupportedTransfer(name, "此部件含尚不支持或存在功能引用的扩展对象；原件保留，本份未迁入")
    return calc_features


def _preflight(source, destination, source_path, source_meta, items, columns, book):
    first = source.worksheets[0]
    header_row = source_meta.get("header_row", 1)
    source_columns = source_meta.get("columns", {})
    if type(header_row) is not int or not 1 <= header_row <= first.max_row:
        raise UnsupportedTransfer(first.title, "历史映射未提供有效的第一表表头行")
    if any(source.defined_names) or any(any(sheet.defined_names) for sheet in source.worksheets):
        names = list(source.defined_names)
        names += [sheet.title + "!" + name for sheet in source.worksheets for name in sheet.defined_names]
        raise UnsupportedTransfer("、".join(names), "自定义命名范围无法在跨簿合并时保证作用域与名称冲突安全")
    rows = []
    for item in items:
        physical = item.get("source_rows", ())
        if not physical or any(type(r) is not int or r <= header_row or r > first.max_row for r in physical):
            raise UnsupportedTransfer(first.title, "这组条目在历史表中缺少可核对的原始行号")
        rows.extend(physical)
    if len(rows) != len(set(rows)):
        raise UnsupportedTransfer(first.title, "本次选出的条目在历史表中包含相同行，无法追加")
    rows = sorted(rows)
    start_row = max(_last_content_row(destination), source_meta.get("append_after", 0)) + 1
    if start_row + len(rows) - 1 > 1048576:
        raise UnsupportedTransfer(destination.title, "追加后超过XLSX最大行数")
    row_map = {r: start_row + i for i, r in enumerate(rows)}
    active_cols = set(source_columns.values())
    for c in first._cells.values():
        if (c.value is not None and c.value != "") or c.comment is not None or c.hyperlink is not None:
            active_cols.add(c.column)
    for rng in first.merged_cells.ranges:
        active_cols.update(range(rng.min_col, rng.max_col + 1))
    for col_idx in range(1, first.max_column + 1):
        dim = _column_dimension(first, col_idx)
        if dim is not None and dim.hidden:
            active_cols.add(col_idx)
    last_active_col = max(active_cols, default=0)
    relevant_cols = {
        c.column for c in first._cells.values()
        if c.column <= last_active_col and ((c.value is not None and c.value != "") or c.has_style or c.comment or c.hyperlink)
    }
    for rng in first.merged_cells.ranges:
        relevant_cols.update(range(rng.min_col, rng.max_col + 1))
    # 整列默认格式与末尾纯空无头无隐藏列不新增为自用列；真实单元格、声明字段和合并仍逐列迁入。
    # 完整来源附表继续保留全部column_dimensions范围，不裁掉原格式。
    for field, col in source_columns.items():
        if field not in FIELDS or type(col) is not int or col < 1:
            raise UnsupportedTransfer(first.title, "历史映射含无效字段或原列坐标")
        relevant_cols.add(col)
    target_header_row = source_meta.get("target_header_row", 1)
    header_values = {text(cell.value) for cell in destination[target_header_row] if text(cell.value)}
    col_map, new_columns, next_col = {}, [], destination.max_column + 1
    inverse = {}
    for field, col in source_columns.items():
        if col in inverse:
            raise UnsupportedTransfer(first.title + "!" + get_column_letter(col), "一个源列绑定多个业务字段，无法确定目标写入列")
        if field not in columns:
            raise UnsupportedTransfer(first.title, "目标主表缺少已绑定业务字段的可写列：" + field)
        inverse[col] = field
    for src_col in sorted(relevant_cols):
        if src_col in inverse:
            col_map[src_col] = columns[inverse[src_col]]
            continue
        original = first.cell(header_row, src_col)
        base = text(original.value) or "历史自用列" + get_column_letter(src_col)
        title, counter = base, 2
        while title in header_values:
            title, counter = base + f"（历史{counter}）", counter + 1
        header_values.add(title)
        col_map[src_col] = next_col
        new_columns.append((src_col, next_col, title))
        next_col += 1
    if next_col - 1 > 16384:
        raise UnsupportedTransfer(destination.title, "保留历史自用列后超过XLSX最大列数")
    names = set(book.sheetnames)
    plan = {"source_first": first.title, "source_titles": source.sheetnames,
        "source_name": Path(source_path).name, "target_title": destination.title, "header_row": header_row,
        "last_source_row": _last_content_row(first), "row_map": row_map, "col_map": col_map,
        "new_columns": new_columns, "sheet_names": {s.title: _unique_name(names, s.title) for s in source.worksheets},
        "issues": [], "issue_keys": set(), "cloned_cells": {}, "main_cells": {},
        "cloned_cf": {}, "main_cf": [], "cloned_validations": {}, "main_validations": [], "main_merges": [],
        "source_merges": []}
    selected = set(rows)
    for rng in first.merged_cells.ranges:
        touching = selected.intersection(range(rng.min_row, rng.max_row + 1))
        if not touching:
            continue
        if touching != set(range(rng.min_row, rng.max_row + 1)):
            raise UnsupportedTransfer(first.title + "!" + str(rng), "所选范围拆开合并组，必须按完整组选择后迁入")
        if _affine(row_map, rng.min_row, rng.max_row) is None:
            raise UnsupportedTransfer(first.title + "!" + str(rng), "此合并区对应的目标行不连续，不能在保留分组的同时安全迁移")
        if rng.min_row > header_row:
            plan["source_merges"].append(rng)
    for sheet in source.worksheets:
        if sheet.tables or sheet._charts or sheet._images or sheet._pivots:
            raise UnsupportedTransfer(sheet.title, "此表含结构化表、图表、图像或透视对象，不能保真跨簿复制")
        for cell in list(sheet._cells.values()):
            if isinstance(cell, MergedCell):
                continue
            location = sheet.title + "!" + cell.coordinate
            formula = _formula(cell.value, sheet.title, plan, location) if cell.data_type == "f" else None
            hyperlink = _link(cell.hyperlink, sheet.title, plan, location, to_main=False)
            plan["cloned_cells"][(sheet.title, cell.coordinate)] = (formula, hyperlink)
            if sheet is first and cell.row in row_map and cell.column in col_map:
                main_formula = _formula(cell.value, sheet.title, plan, location, to_main=True) if cell.data_type == "f" else None
                main_link = _link(cell.hyperlink, sheet.title, plan, location, to_main=True)
                plan["main_cells"][cell.coordinate] = (main_formula, main_link)
        cloned_cf = []
        for cf, rules in sheet.conditional_formatting._cf_rules.items():
            location = sheet.title + "!" + str(cf.sqref) + " 条件格式"
            cloned_cf.extend((str(cf.sqref), _cf_rule(rule, sheet.title, plan, location)) for rule in rules)
        plan["cloned_cf"][sheet.title] = cloned_cf
        validations = []
        for validation in sheet.data_validations.dataValidation:
            cloned = deepcopy(validation)
            location = sheet.title + "!" + str(validation.sqref) + " 数据验证"
            for name in ("formula1", "formula2"):
                setattr(cloned, name, _formula(getattr(cloned, name), sheet.title, plan, location))
            validations.append(cloned)
            if sheet is not first or not validation.sqref:
                continue
            areas = sorted(validation.sqref.ranges, key=lambda x: (x.min_row, x.min_col))
            anchor = areas[0]
            for area in areas:
                for src, dst in _main_rectangles(area, plan):
                    moved = deepcopy(validation)
                    moved.sqref = str(dst)
                    offset = (src.min_row - anchor.min_row, src.min_col - anchor.min_col)
                    extent = (src.max_row - src.min_row + 1, src.max_col - src.min_col + 1)
                    for name in ("formula1", "formula2"):
                        setattr(moved, name, _formula(getattr(moved, name), sheet.title, plan, location,
                            to_main=True, offset=offset, extent=extent))
                    plan["main_validations"].append(moved)
        plan["cloned_validations"][sheet.title] = validations
    return plan


def _clone_sheet(source, destination, plan):
    for name in ("sheet_format", "sheet_properties", "sheet_view", "protection", "print_options",
                 "page_margins", "page_setup", "auto_filter", "views", "row_breaks", "col_breaks", "HeaderFooter"):
        if name != "sheet_view":  # sheet_view是只读views投影。
            setattr(destination, name, deepcopy(getattr(source, name)))
    destination.freeze_panes = source.freeze_panes
    destination.sheet_state = source.sheet_state
    destination.print_title_rows = source.print_title_rows
    destination.print_title_cols = source.print_title_cols
    if source._print_area:
        destination.print_area = [str(r) for r in source._print_area.ranges]
    for key, dimension in source.row_dimensions.items():
        _copy_row_dimension(dimension, destination.row_dimensions[key])
    for key, dimension in source.column_dimensions.items():
        target = destination.column_dimensions[key]
        _copy_col_dimension(dimension, target)
        target.min, target.max = dimension.min, dimension.max
    for cell in list(source._cells.values()):
        if isinstance(cell, MergedCell):
            continue
        formula, hyperlink = plan["cloned_cells"][(source.title, cell.coordinate)]
        _copy_cell(cell, destination.cell(cell.row, cell.column), formula=formula, hyperlink=hyperlink)
    for rng in source.merged_cells.ranges:
        destination.merge_cells(str(rng))
    for cell in source._cells.values():
        if isinstance(cell, MergedCell):
            _style(cell, destination.cell(cell.row, cell.column))
    for sqref, rule in plan["cloned_cf"][source.title]:
        destination.conditional_formatting.add(sqref, rule)
    destination.data_validations = deepcopy(source.data_validations)
    destination.data_validations.dataValidation = []
    for validation in plan["cloned_validations"][source.title]:
        destination.add_data_validation(validation)


def transfer_history(book, destination_sheet, source_path, source_meta, items, columns):
    """整份可迁入才变更book；返回具体拒绝对象或已接受的完整候选组。"""
    result = {"columns": dict(columns), "issues": [], "sheet_names": {}, "accepted_ids": [], "formula_cells": [],
        "source_row_map": {}, "source_col_map": {}, "source_sheet": "", "target_sheet": destination_sheet.title}
    if not items:
        return result
    source = None
    try:
        requires_recalculation = _preflight_zip(source_path)
        source = load_workbook(source_path, data_only=False, keep_links=True, rich_text=True)
        plan = _preflight(source, destination_sheet, source_path, source_meta, items, columns, book)
    except UnsupportedTransfer as exc:
        result["issues"].append(_problem(source_path, exc.location, exc.reason))
        if source is not None:
            source.close()
        return result
    except (OSError, ValueError, KeyError, zipfile.BadZipFile) as exc:
        result["issues"].append(_problem(source_path, Path(source_path).name,
            "无法完整读取本份历史簿（" + type(exc).__name__ + "），尚未修改现有正式表"))
        if source is not None:
            source.close()
        return result
    try:
        # 全部公式、链接、合并、CF和数据验证已在上述预检解析为可执行计划。
        for src in source.worksheets:
            dst = book.create_sheet(plan["sheet_names"][src.title])
            _clone_sheet(src, dst, plan)
            for cell in src._cells.values():
                if cell.data_type == "f":
                    result["formula_cells"].append({"source_sheet": src.title, "source_cell": cell.coordinate,
                        "target_sheet": dst.title, "target_cell": cell.coordinate})
        first = source.worksheets[0]
        target_header_row = source_meta.get("target_header_row", 1)
        source_columns = source_meta.get("columns", {})
        for src_col, dst_col, name in plan["new_columns"]:
            origin = first.cell(plan["header_row"], src_col)
            cell = destination_sheet.cell(target_header_row, dst_col)
            _copy_cell(origin, cell, hyperlink=plan["cloned_cells"].get((first.title, origin.coordinate), (None, None))[1])
            cell.value, cell.data_type = name, "s"
            cell.fill = PatternFill("solid", fgColor="17365D")
            cell.font = Font(name="微软雅黑", size=14, bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            provenance = f"历史原列：{Path(source_path).name} / {first.title}!{origin.coordinate}；原标题：{text(origin.value) or '（空白）'}。"
            cell.comment = Comment((origin.comment.text + "\n\n" if origin.comment else "") + provenance, "应付明细")
            source_dimension = _column_dimension(first, src_col)
            if source_dimension is not None:
                _copy_col_dimension(source_dimension, destination_sheet.column_dimensions[get_column_letter(dst_col)])
        for src_row, dst_row in plan["row_map"].items():
            if src_row in first.row_dimensions:
                _copy_row_dimension(first.row_dimensions[src_row], destination_sheet.row_dimensions[dst_row])
            for src_col, dst_col in plan["col_map"].items():
                source_cell = first.cell(src_row, src_col)
                if isinstance(source_cell, MergedCell):
                    continue
                formula, hyperlink = plan["main_cells"].get(source_cell.coordinate, (None, None))
                _copy_cell(source_cell, destination_sheet.cell(dst_row, dst_col), formula=formula, hyperlink=hyperlink)
                if source_cell.data_type == "f":
                    result["formula_cells"].append({"source_sheet": first.title, "source_cell": source_cell.coordinate,
                        "target_sheet": destination_sheet.title, "target_cell": destination_sheet.cell(dst_row, dst_col).coordinate})
        from .workbook import _apply_history_currency_and_amount_cells, _flatten_merge_span, _normalize_main_sheet_style, request_merge_spans
        target_shared, spans = {}, []
        amount_src_col = source_columns.get("amount")
        for item in items:
            for shared in item.get("shared_amounts", ()):
                rows_list = shared.get("rows", ())
                if rows_list and amount_src_col in plan["col_map"]:
                    r0 = min(rows_list)
                    if r0 in plan["row_map"]:
                        dst_anchor = f"{get_column_letter(plan['col_map'][amount_src_col])}{plan['row_map'][r0]}"
                        entry = dict(shared)
                        entry["anchor"] = dst_anchor
                        owner = entry.get("owner_row")
                        entry["owner_row"] = plan["row_map"].get(owner) if type(owner) is int else None
                        target_shared[dst_anchor] = entry
        target_cols = {field: columns[field] for field in source_columns if field in columns}
        for rng in plan["source_merges"]:
            dst_r0, dst_r1 = plan["row_map"][rng.min_row], plan["row_map"][rng.max_row]
            dst_c0 = plan["col_map"][rng.min_col]
            dst_c1 = plan["col_map"].get(rng.max_col, dst_c0)
            _flatten_merge_span(destination_sheet, dst_r0, dst_r1, dst_c0, dst_c1, target_cols, shared_lookup=target_shared)
            spans.append((dst_r0, dst_r1, dst_c0, dst_c1))
        result["merge_spans"] = request_merge_spans(destination_sheet, spans, target_cols)
        transferred_by_dst = {}
        for item in items:
            for row in (item.get("group_rows") or [item.get("row", {})]):
                src_r = row.get("_source_excel_row", row.get("_excel_row"))
                if src_r in plan["row_map"]:
                    transferred_by_dst[plan["row_map"][src_r]] = row
        for src_r, dst_r in plan["row_map"].items():
            transferred_by_dst.setdefault(dst_r, {})
        _apply_history_currency_and_amount_cells(destination_sheet, transferred_by_dst, columns)
        if plan["row_map"]:
            min_dst, max_dst = min(plan["row_map"].values()), max(plan["row_map"].values())
            _normalize_main_sheet_style(
                destination_sheet, target_header_row, columns,
                row_range=(min_dst, max_dst), clear_cf=False, normalize_headers=False,
                update_view=False, preserve_taller_heights=True,
            )
        for validation in plan["main_validations"]:
            destination_sheet.add_data_validation(validation)
        for item in items:
            item["_excel_rows"] = [plan["row_map"][r] for r in item["source_rows"]]
        result["accepted_ids"] = [item["id"] for item in items]
        result["sheet_names"] = plan["sheet_names"]
        result["source_row_map"] = dict(plan["row_map"])
        result["source_col_map"] = dict(plan["col_map"])
        result["source_sheet"] = plan["source_first"]
        result["issues"] = plan["issues"]
        if requires_recalculation and result["formula_cells"]:
            # 仍由正常render/save路径发出既有迁入公式重算提示与全量重算标志。
            if book.calculation is None:
                book.calculation = CalcProperties()
            book.calculation.calcCompleted = False
        return result
    finally:
        source.close()
