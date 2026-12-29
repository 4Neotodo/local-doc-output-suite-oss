"""模型给的数量单位须能在原件回读（AGENTS §14 ①），否则按未确定处理；程序不填单位、不换算。

回读到指下列之一：① 所引原件行有一格就是该单位，或该单位紧跟在数字后（套；15sets/box）；② 该行数量所在列
（按数量回读到的格定列，同值多列时取同表各行最常用的列）在本行以上、非明细行的表头格里，印出的数量单位只有它。
表头同时印两个以上单位（SETS/PCS）而本行没有印明、或哪里都没有印的，清空单位，箱单行把表头印的单位放入
quantity_unit_options，并撤下只写在这些单位字段上的模型说明。比较只看字母大小写和单复数，不做套/SETS、件/PCS 换写。

原件例子：7271f04e B902-01 数量列表头只有“数量”，26 行 PCS（前几轮同一输入给 SETS）；E901-01 F14 印 SETS/PCS，33 行 PCS。
"""
from __future__ import annotations

from collections import Counter
import json
import re
import unicodedata

from local_doc_output.source_materials import validate_cell_coordinate

from .semantic_data import _cells_on_row, _read_back, identity, rows, text

# 表头里按独立的词认数量单位；汉字单位须独立成词或写作“套数”，避免把“付款”“对应”等当单位。
_LATIN = {"set", "pc", "pce", "piece", "pr", "pair", "kit", "roll", "doz", "dozen"}
_HAN = re.compile(r"(?<![一-鿿])([套件只個个對对副付双支根片条张把台卷组])(?=数|(?![一-鿿]))")


def _fold(value):
    return unicodedata.normalize("NFKC", value).casefold().strip()


def _key(unit):
    unit = _fold(unit).strip(".()")
    return unit[:-1] if len(unit) > 2 and unit.endswith("s") and unit.isascii() else unit


def _header_units(cells, given):
    """表头格印出的单位：{比较键: 原文}。given 为模型所给单位的比较键，不在上表的也认。"""
    found = {}
    for cell in cells:
        cell = unicodedata.normalize("NFKC", cell)
        for word in re.findall(r"[A-Za-z]+", cell) + _HAN.findall(cell) + ([given] if not given.isascii() and given in cell else []):
            if _key(word) in _LATIN or not word.isascii() or _key(word) == given:
                found.setdefault(_key(word), word)
    return found


def _on_row(cells, key):
    unit = re.escape(key) + ("s?(?![a-z])" if key.isascii() else "")
    return any(re.fullmatch(rf"\W*{unit}\W*", cell) or re.search(rf"\d\s*{unit}", cell) for cell in map(_fold, cells))


def bind(value, cells):
    """就地清空回读不到的数量单位；记录在 _unread_quantity_units（路径 -> 模型原给单位）。"""
    members = []                                           # (明细, 路径, 原件行)
    for section, field in (("invoice", "source_ref"), ("packing_list", "source_pl_ref")):
        part = value.get(section)
        for i, row in enumerate(rows(part.get("lines")) if isinstance(part, dict) else []):
            if isinstance(row, dict):
                members.append((row, f"/{section}/lines/{i}", identity(row.get(field))))
    strings, detail, columns, common = {}, set(), {}, {}
    for source in {ref.source_name for _, _, ref in members if ref}:
        for (sheet, coordinate), fact in cells.get(source, {}).items():
            if fact.value_type == "STRING" and fact.value_text is not None:
                strings.setdefault((source, sheet), []).append((coordinate, json.loads(fact.value_text)))
    for _, path, ref in members:
        if ref:
            detail.add((ref.source_name, ref.worksheet_name, ref.physical_row))
    for row, path, ref in members:
        if ref is None:
            continue
        on_row = _cells_on_row(ref, cells)
        found = [c for name in ("quantity", "pricing_quantity") for c in (_read_back(row.get(name), on_row) or [])]
        columns[path] = {coordinate.rstrip("0123456789") for coordinate, _ in found}
        common.setdefault((ref.source_name, ref.worksheet_name), Counter()).update(columns[path])
    cleared = value["_unread_quantity_units"] = {}
    for row, path, ref in members:
        for name in ("quantity_unit", "pricing_unit"):
            given = text(row.get(name))
            if given is None:
                continue
            parts = [p.strip() for p in re.split(r"[/／、,，|&+]|\bor\b|或", given) if p.strip()]
            key, options, printed = _key(given), {}, False
            if ref is not None:
                place = (ref.source_name, ref.worksheet_name)
                here = strings.get(place, [])
                used = columns[path]
                used = {c for c in used if common[place][c] == max(common[place][u] for u in used)}
                header = [cell for coordinate, cell in here if coordinate.rstrip("0123456789") in used
                          and (at := validate_cell_coordinate(coordinate)[0]) < ref.physical_row and (*place, at) not in detail]
                options = _header_units(header, key)
                printed = len(parts) == 1 and (_on_row([cell for coordinate, cell in here if validate_cell_coordinate(coordinate)[0] == ref.physical_row], key)
                                               or set(options) == {key})
            if not printed:
                row[name] = None
                cleared[f"{path}/{name}"] = given
                if path.startswith("/packing_list/") and (options or len(parts) > 1) and not rows(row.get("quantity_unit_options")):
                    row["quantity_unit_options"] = list(options.values()) or parts
        if f"{path}/quantity_unit" in cleared:
            row["pricing_unit"] = None                     # 数量单位未确定时不拿计价单位代替
    for notice in list(rows(value.get("notices"))):
        paths = rows(notice.get("paths")) if isinstance(notice, dict) else []
        if paths and all(p in cleared for p in paths):
            value.setdefault("_superseded_notice_records", []).append(notice)
            value["notices"].remove(notice)
