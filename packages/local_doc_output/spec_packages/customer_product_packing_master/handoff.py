"""场景四交接的批次声明与首次正式提交回执。"""
from pathlib import Path
from openpyxl import load_workbook

from local_doc_output.phase_b.workspaces import read_stable_json
from .business import HEADERS, text
from .workbook import SHEET, resolve_exchange_headers


def exchange_batch(path):
    """调用方已识别受控交换文件。先完成表头唯一列名与合并校验；仅 v2 观察可声明交接批次。"""
    source_path = Path(path)
    book = load_workbook(source_path, read_only=False, data_only=False, keep_links=False)
    try:
        sheet = book[SHEET]
        header_index, expected_headers, _, _ = resolve_exchange_headers(sheet, source=source_path.name)
        columns = header_index.columns
        if expected_headers != HEADERS or "交接批次" not in columns:
            return None
        batch_col = columns["交接批次"]
        core_cols = tuple(columns[label] for label in HEADERS)
        batches = set()
        for row_index in range(2, sheet.max_row + 1):
            if all(sheet.cell(row_index, col).value is None or text(sheet.cell(row_index, col).value) == "" for col in core_cols):
                continue
            cell = sheet.cell(row_index, batch_col)
            if cell.data_type in {"f", "e"}:
                raise ValueError("交接批次须为原始标识，不能使用公式或错误值")
            batches.add(text(cell.value))
        if len(batches) > 1:
            raise ValueError("同一交接文件的各项观察必须属于同一批次")
        return next(iter(batches), None) or None
    finally:
        book.close()


def committed_handoff_receipt(workspace, batch_id):
    """按已安装工作区查询。候选及已放弃批次均无正式回执。"""
    path = workspace.state_current / "current_state.json"
    if not path.exists():
        return None
    state = read_stable_json(path, root=workspace.root)
    run_id = state.get("handoff_batches", {}).get(batch_id)
    if run_id is None:
        return None
    receipt = read_stable_json(workspace.run_root(run_id) / "settlement.json", root=workspace.root)
    if receipt.get("run_id") != run_id or receipt.get("disposition") != "COMMITTED":
        raise ValueError("这批包装交接资料的记录与此前的保存记录不一致，请在结果页核对历史版本")
    return receipt
