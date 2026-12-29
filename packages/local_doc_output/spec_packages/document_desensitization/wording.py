"""User-facing positions and results (human_spec section 1). Codes and internal ids stay in the processing record."""
from __future__ import annotations

from openpyxl.utils import get_column_letter

FAILED = '这份没有处理成功，没有输出。'
RETRY = '请重新处理一次；仍不行就手工处理。'
FORMULA_NOTE = '公式没有动，公式算出来的金额可能仍看得见，请检查。'
RESULT = {'待检查': '没有处理成功'}


def _rows(rows):
    runs = []
    for row in sorted(rows):
        if runs and row == runs[-1][1] + 1:
            runs[-1][1] = row
        else:
            runs.append([row, row])
    return '、'.join(str(first) if first == last else f'{first}–{last}' for first, last in runs)


def places(source, references):
    """“‘某某’表 B 列第 4–6、27 行”; only consecutive rows of one column are merged."""
    cells, texts = {}, []
    for reference in references:
        place = source.place(reference)
        if type(place) is tuple:
            sheet, column, row = place
            if sheet not in cells:
                cells[sheet] = {}
                texts.append((sheet, None))
            cells[sheet].setdefault(column, set()).add(row)
        elif (place, place) not in texts:
            texts.append((place, place))
    return '；'.join(text or sheet + ' ' + '，'.join(
        f'{get_column_letter(column)} 列第 {_rows(rows)} 行' for column, rows in sorted(cells[sheet].items()))
        for sheet, text in texts)


def place_count(source, references):
    return len({str(source.place(item)) if type(source.place(item)) is tuple
                else str((item.get('id'), item.get('page'), item.get('rect'))) for item in references})


def failure_text(error):
    """What the user can do; the technical reason is recorded separately."""
    return FAILED + (getattr(error, 'user', None) or RETRY)


def uncertain_notes(source, plan):
    grouped = {}
    for target in plan['uncertain']:
        grouped.setdefault(target['note'], []).append(target)
    return [places(source, targets) + '（' + note + '）' for note, targets in grouped.items()]


def ordered(records):
    """Failed files first, then files with unresolved positions (human_spec section 1)."""
    return sorted(records, key=lambda record: 0 if record['status'] == '待检查' else 1 if record['uncertain_locations'] else 2)
