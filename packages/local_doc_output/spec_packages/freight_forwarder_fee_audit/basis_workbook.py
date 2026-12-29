"""源实现：对应通用模块。

基础档 AI 整理稿 Excel：渲染与读回（basis_rule_spec §3.4，INTERFACE_CHECK ②）。

整理稿可导出为第三个交付物“基础档AI整理”；工作区也保留可自动复用的副本。
可见三张表给人看（规则清单、待留意、版本与来源），原文由程序按位置回填，不再调用模型；
隐藏表 ``_机器数据`` 存键和完整规则文档，下次运行读回比较键。用户只改可见表时仍可读回；
隐藏表缺失或损坏时读不回，按无整理稿处理（重新整理）。
"""
from __future__ import annotations

import io
import json
import os
from pathlib import Path
from tempfile import NamedTemporaryFile

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Side
from openpyxl.utils import get_column_letter, range_boundaries

from local_doc_output.phase_b.errors import WorkspaceContractError
from local_doc_output.phase_b.workspaces import ensure_contained, ensure_regular_file, replace_file

from .basis import BASIS_RULE_VERSION, DRAFT_MODEL_TEXT, MACHINE_SHEET, SOURCE_PENDING, StoredBasis
from .candidate import format_ref
from .facts import FactBook

DIGEST_DIRECTORY = "基础档AI整理"
DIGEST_FILENAME = "货代费用审核依据_AI整理稿.xlsx"
_CACHE_DIRECTORY = "freight-forwarder-basis"
TEMPLATE = Path(__file__).resolve().parent / "templates" / "基础档_AI整理稿模板.xlsx"

FIRST_ROW = 5
CELL_LIMIT = 32000  # Excel 单元格上限 32767 字符
CHUNK = 30000
_MARK = "|"
_THIN = Side(style="thin", color="FFBFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_WRAP = Alignment(wrap_text=True, vertical="top")
_NOTE = "由应用按“用户维护”中的基础档整理；原文依据由程序按来源位置取回。要修改规则，请把本文件复制到“用户维护”后修改，下次运行会按它重新整理。"


def render_digest(document: dict, book: FactBook, template: Path = TEMPLATE) -> bytes:
    """由最终规则文档和本次事实块渲染整理稿，返回 xlsx 字节。"""
    workbook = load_workbook(template)
    _rules(workbook["规则清单"], document, book)
    _attention(workbook["待留意"], document, book)
    _version(workbook["版本与来源"], document)
    for sheet in workbook.worksheets:
        _fit_tables(sheet)
    _machine(workbook, document)
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def read_stored_basis(formal_output_current: Path | None, *, key: str | None = None) -> StoredBasis | None:
    """读回已保存整理稿的键和规则文档；没有或读不出时为 None。"""
    if formal_output_current is None:
        return None
    directory = Path(formal_output_current) / DIGEST_DIRECTORY
    if not directory.is_dir():
        return None
    for path in sorted(directory.glob("*.xlsx")):
        stored = _read(path)
        if stored is not None and (key is None or stored.key == key):
            return stored
    return None


def read_cached_basis(workspace, key: str) -> StoredBasis | None:
    path = workspace.metadata_directory / _CACHE_DIRECTORY / (key + ".xlsx")
    try:
        ensure_regular_file(workspace.root, path, must_exist=True)
    except WorkspaceContractError:
        return None
    stored = _read(path)
    return stored if stored is not None and stored.key == key else None


def cache_basis(workspace, key: str, content: bytes) -> None:
    path = workspace.metadata_directory / _CACHE_DIRECTORY / (key + ".xlsx")
    ensure_contained(workspace.root, path.parent)
    path.parent.mkdir(exist_ok=True)
    ensure_regular_file(workspace.root, path, must_exist=False)
    temporary = None
    try:
        with NamedTemporaryFile(dir=path.parent, delete=False) as stream:
            temporary = Path(stream.name)
            stream.write(content)
            stream.flush()
            os.fsync(stream.fileno())
        replace_file(temporary, path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def _read(path: Path) -> StoredBasis | None:
    try:
        content = path.read_bytes()
        workbook = load_workbook(io.BytesIO(content), data_only=True)
    except Exception:
        return None
    try:
        if MACHINE_SHEET not in workbook.sheetnames:
            return None
        sheet = workbook[MACHINE_SHEET]
        key, version, count = sheet["B1"].value, sheet["B2"].value, sheet["B3"].value
        if type(key) is not str or version != BASIS_RULE_VERSION or type(count) is not int or count < 1:
            return None
        parts = [sheet.cell(row=4 + index, column=1).value for index in range(count)]
        if not all(type(part) is str and part.startswith(_MARK) for part in parts):
            return None
        text = "".join(part[len(_MARK):] for part in parts)
        document = json.loads(text)
        if not isinstance(document, dict) or document.get("key") != key or not isinstance(document.get("rules"), list):
            return None
        return StoredBasis(key, document, content)
    except (ValueError, KeyError):
        return None
    finally:
        workbook.close()


def source_text(book: FactBook | None, ref: str) -> str:
    """按位置回填原文。区域和整行逐格列出“坐标 值”，单个位置只给值。"""
    if book is None:
        return ""
    covered = book.covered(ref)
    if covered == (ref,):
        return _plain(book.value(ref))
    return "；".join(f"{item.rsplit('!', 1)[1]} {_plain(book.value(item))}" for item in covered)


def _plain(value) -> str:
    return "" if value is None else str(value).strip()


def _clip(text: str) -> str:
    return text if len(text) <= CELL_LIMIT else text[:CELL_LIMIT] + "…（过长截断）"


def _write(sheet, row: int, values) -> None:
    for column, value in enumerate(values, start=1):
        cell = sheet.cell(row=row, column=column, value=_clip(value) if isinstance(value, str) else value)
        if isinstance(value, str) and value.startswith("="):
            cell.data_type = "s"  # 模型文字不当公式
        cell.alignment = _WRAP
        cell.border = _BORDER


def _clear(sheet) -> None:
    if sheet.max_row >= FIRST_ROW:
        sheet.delete_rows(FIRST_ROW, sheet.max_row - FIRST_ROW + 1)


def _file_names(document, book: FactBook | None) -> dict[str, str]:
    names = {item["file_id"]: item["source_name"]
             for item in document.get("sources") or ()
             if item.get("file_id") and item.get("source_name")}
    if book is not None:
        names.update({item.file_id: item.source_name for item in book.files})
    return names


def _join_refs(refs, names: dict[str, str]) -> str:
    return "\n".join(text for ref in refs if (text := format_ref(ref, names)))


def _rules(sheet, document, book) -> None:
    sheet["A2"] = _NOTE
    _clear(sheet)
    names = _file_names(document, book)
    for offset, rule in enumerate(document["rules"]):
        display_refs = [format_ref(ref, names) for ref in rule["refs"]]
        texts = [f"{loc}：{source_text(book, ref)}" if loc else source_text(book, ref)
                 for loc, ref in zip(display_refs, rule["refs"])]
        _write(sheet, FIRST_ROW + offset, (
            rule["id"], rule["kind"], rule["fee"], rule["scope"], rule["standard"], rule["relations"],
            rule["needs"], "\n".join(loc for loc in display_refs if loc), "\n".join(texts), rule["unresolved"]))


def _attention(sheet, document, book) -> None:
    _clear(sheet)
    names = _file_names(document, book)
    rows = []
    for issue in document["issues"]:
        rows.append((issue["type"], _join_refs(issue["refs"], names), issue["text"], "、".join(issue["rules"])))
    for rule in document["rules"]:
        if rule["source_check"] == SOURCE_PENDING:
            rows.append(("出处待复核", _join_refs(rule.get("bad_refs") or rule["refs"], names),
                         "规则引用的位置在原文中不存在或为空，这条没有用来核价，请核对出处。", rule["id"]))
    for ref in document["uncovered"]:
        rows.append(("未归入规则", format_ref(ref, names),
                     f"原文：{source_text(book, ref)}。未被任何规则引用，也未说明无关，请核对是否遗漏。", ""))
    for item in document["ignored"]:
        rows.append(("与业务无关", _join_refs(item["refs"], names), item["why"], ""))
    for offset, values in enumerate(rows):
        _write(sheet, FIRST_ROW + offset, values)


def _fit_tables(sheet) -> None:
    """模板里的 Excel 表格对象随实际行数伸缩，列名与表头单元格一致；不一致时 Excel 打开会提示修复。"""
    for table in sheet.tables.values():
        min_col, header_row, max_col, _ = range_boundaries(table.ref)
        last = max(header_row + 1, sheet.max_row)
        table.ref = f"{get_column_letter(min_col)}{header_row}:{get_column_letter(max_col)}{last}"
        for column, item in zip(range(min_col, max_col + 1), table.tableColumns):
            item.name = str(sheet.cell(row=header_row, column=column).value or f"列{column}")


def _model_text(entry: dict) -> str:
    if entry.get("model"):
        role = {"primary": "默认模型", "fallback": "备用模型"}.get(entry.get("model_role"), "")
        return f"{entry['model']}（{role}）" if role else entry["model"]
    return DRAFT_MODEL_TEXT


def _version(sheet, document) -> None:
    _clear(sheet)
    sources = "\n".join(f"{item['file_id']} {item['source_name']}  sha256 {item['sha256']}" for item in document["sources"])
    rows = (
        ("规范版本", document["version"]),
        ("来源集合指纹", document["key"]),
        ("来源文件", sources),
        ("形成时间", document["created_at"]),
        ("起稿调用实际使用的模型", _model_text(document["models"]["draft"])),
        ("审稿定稿调用实际使用的模型", _model_text(document["models"]["review"])),
        ("规则数", len(document["rules"])),
        ("用户采用整理稿", "复制到“用户维护”后修改，作为下一次输入；不要求同时维护原表。"),
    )
    for offset, values in enumerate(rows):
        _write(sheet, FIRST_ROW + offset, values)


def _machine(workbook, document) -> None:
    sheet = workbook.create_sheet(MACHINE_SHEET)
    sheet.sheet_state = "veryHidden"
    text = json.dumps(document, ensure_ascii=False, separators=(",", ":"))
    chunks = [text[index:index + CHUNK] for index in range(0, len(text), CHUNK)] or [""]
    sheet["A1"], sheet["B1"] = "key", document["key"]
    sheet["A2"], sheet["B2"] = "version", BASIS_RULE_VERSION
    sheet["A3"], sheet["B3"] = "chunks", len(chunks)
    for index, chunk in enumerate(chunks):
        sheet.cell(row=4 + index, column=1, value=_MARK + chunk)  # 前缀防止片段以“=”开头被当成公式
