"""S7 工作簿输出：生成《{合同号}{工厂简称}购销合同与送货单.xlsx》（零模型调用）。

仅只读消费符合 candidate.schema.json 的候选数据，不再访问原件或做语义匹配。
严格落实开发方案第 3.1、3.5.1、3.5.2 节与 P1 呈现约定：
- 文件平铺、Windows 非法字符替换为 `-`、重名加 `(2)` 等、不加哈希后缀；
- 双表仅输出正式打印区 `A1:G<末行>`（7 列），不设打印区外来源备注列、校验公式或批注，可直接转发；
- 单个业务行仅占一个 Excel 行，长型号自动换行并估算充裕行高，绝不拆成“型号续行”；
- 缺失或冲突字段显示为空白，不填任何占位文字。
"""
from __future__ import annotations

import math
from io import BytesIO
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import re
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Mapping, Sequence

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .candidate import assert_valid_candidate

CONTRACT_SHEET_NAME = "购销合同"
DELIVERY_SHEET_NAME = "送货单"
DEFAULT_SIGNING_PLACE = "示例签约地"

_FONT_NAME = "微软雅黑 Light"
_THIN_SIDE = Side(style="thin", color="555555")
_TABLE_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_HEADER_FILL = PatternFill("solid", fgColor="E8EEEE")

_CLAUSE_ONE = "一、供需双方同意成交下列商品，订立条款如下："
_CLAUSES_AFTER_TABLE = (
    "二、要求：货物要达到需方的样品标准并符合国家的出口标准，供方要按海关标准优化和完善贸易安全管理，并确保货物在运输过程中的安全、完整。",
    "三、交货地点：需方指定的出口口岸/地点，运输费由需方负责。",
    "四、包装：按需方要求的出口包装或供方的标准出口包装。",
    "五、结算方式：需方凭供方出具的每批出口货物的增值税发票付款。",
    "六、验收方式：出货前，需方安排人员进行验货。验收合格后，需方安排出货。",
    "七、解决合同纠纷的方式：由供需双方协商解决。",
    "八、其他约定事项：未尽事宜，由双方协商约定。",
    "九、甲乙方责任义务：供方如期提供合同中规定的产品和数量，不得有质量问题。需方收到增值税发票及时付款不得拖欠。",
)

_CONTRACT_HEADERS = ("品名", "规格型号", "单位", "数量", "单价", "金额", "交货期")
_DELIVERY_HEADERS = ("序号", "产品名称", "规格型号", "单位", "数量", "金额", "备注")
_CONTRACT_COL_WIDTHS = {"A": 16.0, "B": 32.0, "C": 7.0, "D": 12.0, "E": 13.0, "F": 14.0, "G": 14.0}
_DELIVERY_COL_WIDTHS = {"A": 6.0, "B": 15.0, "C": 32.0, "D": 7.0, "E": 12.0, "F": 14.0, "G": 22.0}

_INVALID_FILENAME_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_CHINESE_DATE_RE = re.compile(r"^\s*(\d{4})\s*[-/年]\s*(\d{1,2})\s*[-/月]\s*(\d{1,2})\s*日?\s*$")
_DIGITS = "零壹贰叁肆伍陆柒捌玖"


@dataclass(frozen=True, slots=True)
class WorkbookRenderRecord:
    """单个合同组生成的工作簿路径与关键输出坐标，供检查报告与测试引用。"""

    group_id: str
    output_filename: str
    path: Path
    contract_first_line_row: int
    contract_last_line_row: int
    contract_totals_row: int
    contract_capital_row: int
    contract_last_formal_row: int
    contract_print_area: str
    delivery_first_line_row: int
    delivery_last_line_row: int
    delivery_totals_row: int
    delivery_last_formal_row: int
    delivery_print_area: str


def sanitize_filename_part(value: str | None) -> str:
    """将 Windows 文件名非法字符统一替换为 `-`，并去掉首尾空白与末尾点号。"""
    if not value:
        return ""
    cleaned = _INVALID_FILENAME_CHARS_RE.sub("-", str(value))
    return cleaned.strip().rstrip(". ")


def _deduplicate_filename(stem: str, suffix: str, used_names: set[str] | None) -> str:
    candidate = f"{stem}{suffix}"
    if used_names is None:
        return candidate
    if candidate.casefold() not in used_names:
        used_names.add(candidate.casefold())
        return candidate
    idx = 2
    while True:
        alt = f"{stem}({idx}){suffix}"
        if alt.casefold() not in used_names:
            used_names.add(alt.casefold())
            return alt
        idx += 1


def build_output_filename(
    contract_no: str | None,
    factory_short_name: str | None,
    *,
    used_names: set[str] | None = None,
) -> str:
    """按 P1 规则构造平铺输出文件名：`{合同号}{工厂简称}购销合同与送货单.xlsx`。"""
    safe_contract = sanitize_filename_part(contract_no) or "未识别合同"
    safe_factory = sanitize_filename_part(factory_short_name) or "未识别工厂"
    stem = f"{safe_contract}{safe_factory}购销合同与送货单"[:180]
    return _deduplicate_filename(stem, ".xlsx", used_names)


def resolve_group_filename(group: Mapping[str, Any], *, used_names: set[str] | None = None) -> str:
    """优先使用候选数据中的输出文件名并做非法字符清理与同批重名去重（无哈希）。"""
    contract_val = _field_value(group.get("contract_no"))
    supplier = group.get("supplier") or {}
    short_name = supplier.get("short_name") if isinstance(supplier, Mapping) else None
    raw_name = group.get("output_filename")
    if isinstance(raw_name, str) and raw_name.strip():
        stem_raw = raw_name.strip()
        if stem_raw.lower().endswith(".xlsx"):
            stem_raw = stem_raw[:-5]
        safe_stem = sanitize_filename_part(stem_raw)
        if safe_stem:
            return _deduplicate_filename(safe_stem[:180], ".xlsx", used_names)
    return build_output_filename(
        str(contract_val) if contract_val is not None else None,
        str(short_name) if short_name is not None else None,
        used_names=used_names,
    )


def format_chinese_date(value: Any) -> str | None:
    """将日期值格式化为 `YYYY年M月D日`（月日不补零）。"""
    if value is None:
        return None
    if isinstance(value, datetime):
        return f"{value.year}年{value.month}月{value.day}日"
    if isinstance(value, date):
        return f"{value.year}年{value.month}月{value.day}日"
    text = str(value).strip()
    if not text:
        return None
    m = _CHINESE_DATE_RE.match(text)
    if m:
        year, month, day = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return f"{year}年{month}月{day}日"
    digits = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", text)
    if digits:
        return f"{int(digits.group(1))}年{int(digits.group(2))}月{int(digits.group(3))}日"
    return text


def money_to_chinese_upper(amount: Decimal | str | int | float) -> str:
    """将确定金额转为纯文本人民币大写（整元加“整”，有角或分不加“整”，如 `人民币贰拾壹万零伍佰肆拾叁元叁角`）。"""
    try:
        dec = Decimal(str(amount))
    except InvalidOperation as exc:
        raise ValueError(f"无效金额，无法生成人民币大写: {amount!r}") from exc
    n = dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if n < 0 or n >= Decimal("1000000000000"):
        raise ValueError(f"金额超出人民币大写支持范围: {n}")

    whole = int(n)
    cents = int(((n - whole) * 100).to_integral_value(rounding=ROUND_HALF_UP))

    def _section(num: int) -> str:
        s = ""
        zero = False
        for divisor, unit in ((1000, "仟"), (100, "佰"), (10, "拾"), (1, "")):
            d, num = divmod(num, divisor)
            if d:
                if zero and s:
                    s += "零"
                s += _DIGITS[d] + unit
                zero = False
            elif s and num:
                zero = True
        return s

    if whole == 0:
        out = "零"
    else:
        groups: list[int] = []
        v = whole
        while v:
            groups.append(v % 10000)
            v //= 10000
        out = ""
        pending_zero = False
        for idx in reversed(range(len(groups))):
            grp = groups[idx]
            if grp == 0:
                if out:
                    pending_zero = True
                continue
            if out and (pending_zero or grp < 1000):
                out += "零"
            out += _section(grp) + ("", "万", "亿")[idx]
            pending_zero = False

    out += "元"
    jiao, fen = divmod(cents, 10)
    if cents == 0:
        return "人民币" + out + "整"
    if jiao:
        out += _DIGITS[jiao] + "角"
    elif whole and fen:
        out += "零"
    if fen:
        out += _DIGITS[fen] + "分"
    return "人民币" + out


def _display_units(text: str) -> float:
    return sum(2.1 if unicodedata.east_asian_width(ch) in ("W", "F") else 1.10 for ch in text)


def estimate_row_height(
    text_width_pairs: Sequence[tuple[str | None, float]],
    *,
    min_height: float = 24.0,
    line_height: float = 18.0,
    padding: float = 8.0,
) -> float:
    """按东亚字符宽度与显式换行符估算充裕行高，防止打印与 PDF 转换被截断。"""
    max_lines = 1
    for text, col_width in text_width_pairs:
        if not text:
            continue
        effective_width = max(4.0, float(col_width) - 3.0)
        lines = 0
        for paragraph in str(text).split("\n"):
            units = _display_units(paragraph)
            lines += max(1, math.ceil(units / effective_width))
        if lines > max_lines:
            max_lines = lines
    return min(409.0, max(min_height, max_lines * line_height + padding))


def _field_value(field_obj: Any) -> Any:
    if not isinstance(field_obj, Mapping):
        return None
    if field_obj.get("state") in ("缺失", "冲突"):
        return None
    val = field_obj.get("value")
    if val is None:
        return None
    if isinstance(val, str) and not val.strip():
        return None
    return val


def _to_decimal(val: Any) -> Decimal | None:
    if val is None or isinstance(val, bool):
        return None
    try:
        dec = Decimal(str(val).strip())
    except InvalidOperation:
        return None
    return dec if dec.is_finite() else None


def _to_excel_number(val: Any) -> int | Decimal | None:
    dec = _to_decimal(val)
    if dec is None:
        return None
    if dec == dec.to_integral_value():
        return int(dec)
    return dec.normalize()


def _number_format_for_value(value: int | Decimal | None, *, max_decimals: int = 8) -> str | None:
    """按实际数值动态生成数字格式：整数用 `0`，小数按有效位数用 `0.0...`（绝不用常规格式或科学计数法）。"""
    if value is None:
        return None
    if isinstance(value, int):
        return "0"
    dec = value.normalize()
    if dec == dec.to_integral_value():
        return "0"
    exp = dec.as_tuple().exponent
    decimals = max(0, min(max_decimals, -exp if isinstance(exp, int) else 0))
    return "0" if decimals == 0 else f"0.{'0' * decimals}"


def _set_cell(
    ws: Any,
    row: int,
    col: int,
    value: Any,
    *,
    bold: bool = False,
    font_size: int = 10,
    font_color: str = "000000",
    horizontal: str = "center",
    vertical: str = "center",
    wrap_text: bool = True,
    border: Border | None = None,
    fill: PatternFill | None = None,
    number_format: str | None = None,
) -> Any:
    cell = ws.cell(row=row, column=col)
    cell.value = value
    if isinstance(value, str):
        # 显式强制为字符串类型，防止业务编号被误判为公式或数字。
        cell.data_type = "s"
    cell.font = Font(name=_FONT_NAME, size=font_size, bold=bold, color=font_color)
    cell.alignment = Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap_text)
    if border is not None:
        cell.border = border
    if fill is not None:
        cell.fill = fill
    if number_format is not None:
        cell.number_format = number_format
    return cell


def _merge_and_set(
    ws: Any,
    row: int,
    start_col: int,
    end_col: int,
    value: Any,
    *,
    bold: bool = False,
    font_size: int = 10,
    horizontal: str = "left",
    vertical: str = "center",
    wrap_text: bool = True,
    border: Border | None = None,
    fill: PatternFill | None = None,
    number_format: str | None = None,
) -> Any:
    if end_col > start_col:
        ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=end_col)
    cell = _set_cell(
        ws,
        row,
        start_col,
        value,
        bold=bold,
        font_size=font_size,
        horizontal=horizontal,
        vertical=vertical,
        wrap_text=wrap_text,
        border=border,
        fill=fill,
        number_format=number_format,
    )
    if border is not None or fill is not None:
        for c in range(start_col + 1, end_col + 1):
            extra = ws.cell(row=row, column=c)
            if border is not None:
                extra.border = border
            if fill is not None:
                extra.fill = fill
    return cell


def _apply_sheet_print_setup(
    ws: Any,
    *,
    col_widths: Mapping[str, float],
    print_title_rows: str,
    print_area: str,
) -> None:
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width
    ws.sheet_view.showGridLines = False
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.35
    ws.page_margins.right = 0.35
    ws.page_margins.top = 0.45
    ws.page_margins.bottom = 0.45
    ws.page_margins.header = 0.2
    ws.page_margins.footer = 0.25
    ws.oddFooter.center.text = "第 &P 页 / 共 &N 页"
    ws.oddFooter.center.font = _FONT_NAME
    ws.print_title_rows = print_title_rows
    ws.print_area = print_area


def _build_contract_sheet(ws: Any, group: Mapping[str, Any]) -> tuple[int, int, int, int, int, str]:
    contract_no = _field_value(group.get("contract_no"))
    supplier = group.get("supplier") or {}
    buyer = group.get("buyer") or {}

    supplier_name = _field_value(supplier.get("name"))
    supplier_addr = _field_value(supplier.get("address"))
    buyer_name = _field_value(buyer.get("name"))
    buyer_addr = _field_value(buyer.get("address"))
    signing_place = _field_value(group.get("signing_place")) or DEFAULT_SIGNING_PLACE
    signing_date = format_chinese_date(_field_value(group.get("signing_date")))
    delivery_date = format_chinese_date(_field_value(group.get("delivery_date")))

    ws.row_dimensions[1].height = 6
    _merge_and_set(ws, 2, 1, 7, "购 销 合 同", bold=True, font_size=18, horizontal="center")
    ws.row_dimensions[2].height = 34
    ws.row_dimensions[3].height = 6

    # 抬头信息区（标签与值分格，缺失/冲突时值格严格为 None）
    _set_cell(ws, 4, 1, "供方：", bold=True, horizontal="left")
    _merge_and_set(ws, 4, 2, 4, supplier_name, bold=bool(supplier_name), horizontal="left")
    _set_cell(ws, 4, 5, "合同编号：", bold=True, horizontal="left")
    _merge_and_set(ws, 4, 6, 7, str(contract_no) if contract_no is not None else None, horizontal="left")
    ws.row_dimensions[4].height = estimate_row_height([
        (str(supplier_name or ""), 51.0),
        (str(contract_no or ""), 28.0),
    ], min_height=24.0)

    _set_cell(ws, 5, 1, "供方地址：", horizontal="left")
    _merge_and_set(ws, 5, 2, 4, supplier_addr, horizontal="left")
    _set_cell(ws, 5, 5, "签订地点：", horizontal="left")
    _merge_and_set(ws, 5, 6, 7, str(signing_place), horizontal="left")
    ws.row_dimensions[5].height = estimate_row_height([(str(supplier_addr or ""), 51.0)], min_height=24.0)

    _set_cell(ws, 6, 1, "需方：", bold=True, horizontal="left")
    _merge_and_set(ws, 6, 2, 4, buyer_name, bold=bool(buyer_name), horizontal="left")
    _set_cell(ws, 6, 5, "签订日期：", horizontal="left")
    _merge_and_set(ws, 6, 6, 7, signing_date, horizontal="left")
    ws.row_dimensions[6].height = estimate_row_height([(str(buyer_name or ""), 51.0)], min_height=24.0)

    _set_cell(ws, 7, 1, "需方地址：", horizontal="left")
    _merge_and_set(ws, 7, 2, 7, buyer_addr, horizontal="left")
    ws.row_dimensions[7].height = estimate_row_height([(str(buyer_addr or ""), 92.0)], min_height=24.0)

    ws.row_dimensions[8].height = 6
    _merge_and_set(ws, 9, 1, 7, _CLAUSE_ONE, horizontal="left")
    ws.row_dimensions[9].height = 24

    # 表头（第 10 行）
    header_row = 10
    for col_idx, heading in enumerate(_CONTRACT_HEADERS, start=1):
        _set_cell(ws, header_row, col_idx, heading, bold=True, border=_TABLE_BORDER, fill=_HEADER_FILL)
    ws.row_dimensions[header_row].height = 26

    lines = list(group.get("lines") or ())
    first_line_row = header_row + 1
    cur_row = first_line_row
    for line in lines:
        prod = _field_value(line.get("product_name"))
        spec = _field_value(line.get("specification"))
        unit = _field_value(line.get("unit"))
        qty = _to_excel_number(_field_value(line.get("quantity")))
        price = _to_excel_number(_field_value(line.get("unit_price")))
        amt = _to_decimal(_field_value(line.get("amount")))
        if amt is None or qty is None or qty <= 0:
            price = None

        _set_cell(ws, cur_row, 1, str(prod) if prod is not None else None, horizontal="center", border=_TABLE_BORDER)
        _set_cell(ws, cur_row, 2, str(spec) if spec is not None else None, horizontal="left", border=_TABLE_BORDER)
        _set_cell(ws, cur_row, 3, str(unit) if unit is not None else None, horizontal="center", border=_TABLE_BORDER)
        _set_cell(ws, cur_row, 4, qty, horizontal="right", border=_TABLE_BORDER, number_format=_number_format_for_value(qty))
        _set_cell(ws, cur_row, 5, price, horizontal="right", border=_TABLE_BORDER, number_format=_number_format_for_value(price))
        _set_cell(ws, cur_row, 6, amt, horizontal="right", border=_TABLE_BORDER, number_format="#,##0.00")
        _set_cell(ws, cur_row, 7, delivery_date, horizontal="center", border=_TABLE_BORDER)

        ws.row_dimensions[cur_row].height = estimate_row_height([
            (str(prod or ""), _CONTRACT_COL_WIDTHS["A"]),
            (str(spec or ""), _CONTRACT_COL_WIDTHS["B"]),
        ], min_height=26.0)
        cur_row += 1

    last_line_row = max(first_line_row, cur_row - 1)
    total_row = cur_row
    totals = group.get("totals") or {}
    nature = totals.get("nature")

    _set_cell(ws, total_row, 1, "合计", bold=True, horizontal="center", border=_TABLE_BORDER)
    _merge_and_set(ws, total_row, 2, 4, None, horizontal="center", border=_TABLE_BORDER)
    _set_cell(ws, total_row, 5, None, border=_TABLE_BORDER)
    total_amount_val = _to_decimal(_field_value(totals.get("amount_total"))) if nature == "完整" else None
    _set_cell(
        ws,
        total_row,
        6,
        total_amount_val,
        bold=True,
        horizontal="right",
        border=_TABLE_BORDER,
        number_format="#,##0.00",
    )
    _set_cell(ws, total_row, 7, None, border=_TABLE_BORDER)
    ws.row_dimensions[total_row].height = 26

    cap_row = total_row + 1
    _set_cell(ws, cap_row, 1, "人民币大写：", bold=True, horizontal="left", border=_TABLE_BORDER)
    if nature == "完整" and total_amount_val is not None:
        capital_text = money_to_chinese_upper(total_amount_val)
    else:
        capital_text = None
    _merge_and_set(ws, cap_row, 2, 7, capital_text, bold=bool(capital_text), horizontal="left", border=_TABLE_BORDER)
    ws.row_dimensions[cap_row].height = 26

    # 固定条款二～九
    cur_row = cap_row + 1
    ws.row_dimensions[cur_row].height = 6
    cur_row += 1
    for clause in _CLAUSES_AFTER_TABLE:
        _merge_and_set(ws, cur_row, 1, 7, clause, horizontal="left")
        ws.row_dimensions[cur_row].height = estimate_row_height([(clause, 108.0)], min_height=23.0, line_height=17.0, padding=6.0)
        cur_row += 1

    # 盖章栏（U4：仅保留供方/需方盖章行，不设代表签字）
    ws.row_dimensions[cur_row].height = 10
    seal_row = cur_row + 1
    _merge_and_set(ws, seal_row, 1, 3, "供方（盖章）：", horizontal="left")
    _merge_and_set(ws, seal_row, 5, 7, "需方（盖章）：", horizontal="left")
    ws.row_dimensions[seal_row].height = 34

    print_area = f"A1:G{seal_row}"
    _apply_sheet_print_setup(
        ws,
        col_widths=_CONTRACT_COL_WIDTHS,
        print_title_rows=f"{header_row}:{header_row}",
        print_area=print_area,
    )
    return (
        first_line_row,
        last_line_row,
        total_row,
        cap_row,
        seal_row,
        print_area,
    )


def _build_delivery_sheet(ws: Any, group: Mapping[str, Any]) -> tuple[int, int, int, int, str]:
    contract_no = _field_value(group.get("contract_no"))
    supplier = group.get("supplier") or {}
    buyer = group.get("buyer") or {}

    supplier_name = _field_value(supplier.get("name"))
    buyer_name = _field_value(buyer.get("name"))
    delivery_date = format_chinese_date(_field_value(group.get("delivery_date")))

    ws.row_dimensions[1].height = 6
    # R2 供方抬头（缺失时严格留空 None；15 号微软雅黑 Light 显式加大行高与折行估算）
    _merge_and_set(
        ws,
        2,
        1,
        7,
        str(supplier_name) if supplier_name is not None else None,
        bold=True,
        font_size=15,
        horizontal="center",
    )
    ws.row_dimensions[2].height = estimate_row_height(
        [(str(supplier_name or ""), 72.0)],
        min_height=28.0,
        line_height=21.0,
    )

    _merge_and_set(ws, 3, 1, 7, "送 货 单", bold=True, font_size=16, horizontal="center")
    ws.row_dimensions[3].height = 32

    _merge_and_set(ws, 4, 1, 2, "收货单位：", bold=True, horizontal="left")
    _merge_and_set(ws, 4, 3, 4, buyer_name, bold=bool(buyer_name), horizontal="left")
    _set_cell(ws, 4, 5, "送货日期：", horizontal="left")
    _merge_and_set(ws, 4, 6, 7, delivery_date, horizontal="left")
    ws.row_dimensions[4].height = estimate_row_height([(str(buyer_name or ""), 39.0)], min_height=24.0)

    # U5：不设“合同编号”抬头行，表头上移至第 5 行
    header_row = 5
    for col_idx, heading in enumerate(_DELIVERY_HEADERS, start=1):
        _set_cell(ws, header_row, col_idx, heading, bold=True, border=_TABLE_BORDER, fill=_HEADER_FILL)
    ws.row_dimensions[header_row].height = 26

    lines = list(group.get("lines") or ())
    first_line_row = header_row + 1
    cur_row = first_line_row
    remark_text = f"合同编号：{contract_no}" if contract_no is not None else None
    for idx, line in enumerate(lines, start=1):
        line_no = line.get("line_index") or idx
        prod = _field_value(line.get("product_name"))
        spec = _field_value(line.get("specification"))
        unit = _field_value(line.get("unit"))
        qty = _to_excel_number(_field_value(line.get("quantity")))
        amt = _to_decimal(_field_value(line.get("amount")))

        _set_cell(ws, cur_row, 1, int(line_no), horizontal="center", border=_TABLE_BORDER)
        _set_cell(ws, cur_row, 2, str(prod) if prod is not None else None, horizontal="center", border=_TABLE_BORDER)
        _set_cell(ws, cur_row, 3, str(spec) if spec is not None else None, horizontal="left", border=_TABLE_BORDER)
        _set_cell(ws, cur_row, 4, str(unit) if unit is not None else None, horizontal="center", border=_TABLE_BORDER)
        _set_cell(ws, cur_row, 5, qty, horizontal="right", border=_TABLE_BORDER, number_format=_number_format_for_value(qty))
        _set_cell(ws, cur_row, 6, amt, horizontal="right", border=_TABLE_BORDER, number_format="#,##0.00")
        _set_cell(ws, cur_row, 7, remark_text, horizontal="center", border=_TABLE_BORDER)

        ws.row_dimensions[cur_row].height = estimate_row_height([
            (str(prod or ""), _DELIVERY_COL_WIDTHS["B"]),
            (str(spec or ""), _DELIVERY_COL_WIDTHS["C"]),
            (remark_text, _DELIVERY_COL_WIDTHS["G"]),
        ], min_height=26.0)
        cur_row += 1

    last_line_row = max(first_line_row, cur_row - 1)
    total_row = cur_row
    totals = group.get("totals") or {}
    nature = totals.get("nature")
    total_amount_val = _to_decimal(_field_value(totals.get("amount_total"))) if nature == "完整" else None

    _set_cell(ws, total_row, 1, "合计", bold=True, horizontal="center", border=_TABLE_BORDER)
    _merge_and_set(ws, total_row, 2, 5, None, horizontal="center", border=_TABLE_BORDER)
    _set_cell(
        ws,
        total_row,
        6,
        total_amount_val,
        bold=True,
        horizontal="right",
        border=_TABLE_BORDER,
        number_format="#,##0.00",
    )
    _set_cell(ws, total_row, 7, None, border=_TABLE_BORDER)
    ws.row_dimensions[total_row].height = 26

    spacer_row = total_row + 1
    ws.row_dimensions[spacer_row].height = 12

    # U7/U8：底部改为“送货单位：”“收货单位：”，冒号后留空供盖章
    sign_row = spacer_row + 1
    _merge_and_set(ws, sign_row, 1, 3, "送货单位：", horizontal="left")
    _merge_and_set(ws, sign_row, 5, 7, "收货单位：", horizontal="left")
    ws.row_dimensions[sign_row].height = 32

    print_area = f"A1:G{sign_row}"
    _apply_sheet_print_setup(
        ws,
        col_widths=_DELIVERY_COL_WIDTHS,
        print_title_rows=f"{header_row}:{header_row}",
        print_area=print_area,
    )
    return first_line_row, last_line_row, total_row, sign_row, print_area


def _save_contract(
    book: Workbook, path: Path, first: int, last: int, delivery_first: int, delivery_total: int,
) -> None:
    """在两张表的明细格写入公式，保留原值供不重算的预览和导入程序读取。"""
    # openpyxl 直接写入公式会清空缓存。只按本包的列对应关系生成公式，不解释用户文本。
    data = BytesIO()
    book.save(data)
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with ZipFile(data) as source, ZipFile(path, "w") as target:
        for info in source.infolist():
            content = source.read(info)
            if info.filename == "xl/worksheets/sheet1.xml":
                root = ET.fromstring(content)
                for cell in root.iter(ns + "c"):
                    address = cell.get("r")
                    if address.startswith("E") and cell.find(ns + "v") is not None:
                        row = int(address[1:])
                        if first <= row <= last:
                            formula = ET.Element(ns + "f")
                            formula.text = f"ROUND(F{row}/D{row},4)"
                            cell.insert(0, formula)
                content = ET.tostring(root, encoding="utf-8")
            elif info.filename == "xl/worksheets/sheet2.xml":
                root = ET.fromstring(content)
                columns = {"B": "A", "C": "B", "D": "C", "E": "D", "F": "F"}
                for cell in root.iter(ns + "c"):
                    address = cell.get("r")
                    col, row = address[0], int(address[1:])
                    if col == "A" or not delivery_first <= row < delivery_total:
                        continue
                    source_cell = "$F$4" if col == "G" else f"{columns[col]}{first + row - delivery_first}"
                    ref = f"'{CONTRACT_SHEET_NAME}'!{source_cell}"
                    result = f'"合同编号："&{ref}' if col == "G" else ref
                    # 数值已有 v。文本和空白改用公式的字符串缓存，空白仍保留引用。
                    if cell.find(ns + "v") is None:
                        inline = cell.find(ns + "is")
                        cell.set("t", "str")
                        value = ET.SubElement(cell, ns + "v")
                        if inline is not None:
                            value.text = inline.findtext(ns + "t")
                            cell.remove(inline)
                    formula = ET.Element(ns + "f")
                    formula.text = f'IF({ref}="","",{result})'
                    cell.insert(0, formula)
                content = ET.tostring(root, encoding="utf-8")
            target.writestr(info, content)


def render_group_workbook(group: Mapping[str, Any], output_path: Path) -> WorkbookRenderRecord:
    """将单个合同组渲染为《购销合同与送货单.xlsx》。"""
    book = Workbook()
    ws_contract = book.active
    ws_contract.title = CONTRACT_SHEET_NAME
    c_first, c_last, c_tot, c_cap, c_end, c_area = _build_contract_sheet(ws_contract, group)

    ws_delivery = book.create_sheet(DELIVERY_SHEET_NAME)
    d_first, d_last, d_tot, d_end, d_area = _build_delivery_sheet(ws_delivery, group)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    _save_contract(book, output_path, c_first, c_last, d_first, d_tot)
    book.close()

    return WorkbookRenderRecord(
        group_id=str(group.get("group_id") or output_path.stem),
        output_filename=output_path.name,
        path=output_path,
        contract_first_line_row=c_first,
        contract_last_line_row=c_last,
        contract_totals_row=c_tot,
        contract_capital_row=c_cap,
        contract_last_formal_row=c_end,
        contract_print_area=c_area,
        delivery_first_line_row=d_first,
        delivery_last_line_row=d_last,
        delivery_totals_row=d_tot,
        delivery_last_formal_row=d_end,
        delivery_print_area=d_area,
    )


def render_candidate_workbooks(
    candidate: Mapping[str, Any],
    output_dir: Path,
    *,
    validate: bool = True,
) -> list[WorkbookRenderRecord]:
    """根据候选数据平铺生成全部合同组工作簿；被阻断时不生成合同文件。"""
    if validate:
        assert_valid_candidate(candidate)
    if candidate.get("blocked"):
        return []
    output_dir.mkdir(parents=True, exist_ok=True)
    used_names: set[str] = set()
    records: list[WorkbookRenderRecord] = []
    for group in candidate.get("groups") or ():
        filename = resolve_group_filename(group, used_names=used_names)
        records.append(render_group_workbook(group, output_dir / filename))
    return records
