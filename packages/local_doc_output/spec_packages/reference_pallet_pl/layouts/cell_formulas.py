"""单据明细格的公式：用本行已写入的数能算出应得数值才写公式，否则该格仍写数值。"""
from decimal import Decimal, ROUND_HALF_UP
from math import isclose

from .invoice_workbook import _exact_product, _exact_sum, _rounded

_LONGEST = 8000  # Excel 单格公式上限 8192 个字符
_PLACES = 6  # 去浮点尾数时至少保留的小数位；按当前结果的位数取会让用户改箱数后的重量被多舍


def product_formula(terms, expected, *, divisor=None):
    """terms 是相加的各项，每项是相乘的 (公式文字, 数值)。返回等于 expected 的公式文字，算不出就返回 None。

    Excel 按二进制浮点计算。直接相乘的结果就是应得数值时写原式；差在浮点尾数时外加四舍五入，至少保留六位小数。
    """
    if expected is None or not terms or any(value is None for term in terms for _, value in term):
        return None
    wanted = Decimal(str(expected))
    values = [[Decimal(str(value)) for _, value in term] for term in terms]
    text = "+".join("*".join(part for part, _ in term) for term in terms)
    exact = _exact_sum(_exact_product(*term) for term in values)
    binary = 0.0
    for term in values:
        result = 1.0
        for value in term:
            result *= float(value)
        binary += result
    if divisor is not None:
        text = (f"({text})" if len(terms) > 1 else text) + f"/{divisor}"
        exact = _exact_product(exact, Decimal(1) / Decimal(divisor))
        binary /= divisor
    if len(text) > _LONGEST:
        return None
    places = max(_PLACES, -wanted.as_tuple().exponent)
    # 应得数值本身就带十位以上小数时，尾数差已在 Excel 的精度之外，不再套一层舍入。
    if binary == float(wanted) or places > 10 and isclose(binary, float(wanted), rel_tol=1e-12):
        return "=" + text
    if places <= 10 and _rounded(exact, str(Decimal(1).scaleb(-places))) == wanted:
        return f"=ROUND({text},{places})"
    return None


def line_amount_formula(expression, value, expected):
    """金额按两位小数四舍五入；value 是同一算式的精确结果。"""
    if value is None or expected is None:
        return None
    rounded = value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return f"=ROUND({expression},2)" if rounded == Decimal(str(expected)) else None


def volume_formula(group, members, pallets_cell):
    """材积组：整托＝托盘尺寸×托数；没打托＝各行纸箱尺寸×箱数。members 是 (箱数格, 明细行)。"""
    def dimensions(size):
        return [(str(size[axis]), size[axis]) for axis in ("length", "width", "height")]

    basis, expected = group.get("cbm_basis"), group.get("cbm_unrounded")
    if basis == "carton_dimensions":
        if any(not line.get("carton_size_cm") for _, line in members):
            return None
        terms = [[*dimensions(line["carton_size_cm"]), (cell, line.get("cartons"))] for cell, line in members]
    elif basis == "pallet_dimensions" and group.get("pallet_size_cm"):
        terms = [[*dimensions(group["pallet_size_cm"]), (pallets_cell, group.get("crate_pallets"))]]
    else:
        return None
    return product_formula(terms, expected, divisor=1000000)
