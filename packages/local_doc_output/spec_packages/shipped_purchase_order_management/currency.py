"""PO currency and amount-pair protection.

No exchange rates and no cross-currency arithmetic are provided here.
"""
from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import re

AMOUNT_FIELDS = ('采购金额', '采购出货金额', '预付货款', '应付货款')
def normalize(value):
    if value is None or value == '':
        return None
    if not isinstance(value, str):
        raise ValueError('currency must be a currency code or null')
    value = value.strip().upper()
    value = {'RMB':'CNY','人民币':'CNY','US$':'USD','美元':'USD'}.get(value, value)
    # Bare symbols need source context resolved by the model; do not guess.
    if not re.fullmatch(r'[A-Z]{3}', value):
        return None
    return value


def po_currency(po):
    currency = normalize(po.get('currency'))
    # A single Invoice+PO row cannot represent genuinely mixed currencies.
    if currency is None or any(normalize(line.get('currency')) != currency for line in po.get('lines', [])):
        return None
    return currency


def _number(value):
    result = Decimal(str(value or '0'))
    if not result.is_finite():
        raise InvalidOperation
    return result


def bind_prepaid(row, currency):
    try:
        empty = _number(row.get('预付货款')) == 0
    except (InvalidOperation, ValueError):
        empty = False
    if empty:
        row['币种3'] = currency
    else:
        # An existing amount retains its recorded denomination, including unknown.
        row['币种3'] = normalize(row.get('币种3'))


def payable(row):
    currency = normalize(row.get('币种2'))
    if not currency or row.get('采购出货金额') in (None,''):
        return None
    if any(normalize(row.get(key)) != currency for key in ('币种1','币种4')):
        return None
    try:
        amount, prepaid = _number(row['采购出货金额']), _number(row.get('预付货款'))
        if prepaid != 0 and normalize(row.get('币种3')) != currency:
            return None
        return format((amount-prepaid).quantize(Decimal('.01'), rounding=ROUND_HALF_UP), '.2f')
    except (InvalidOperation, ValueError):
        return None


def formula(r):
    return (f'=IFERROR(IF(OR(L{r}="",M{r}="",I{r}<>M{r},U{r}<>M{r},'
            f'AND(R{r}<>"",R{r}<>0,S{r}<>M{r})),"",'
            f'ROUND(L{r}-IF(R{r}="",0,R{r}),2)),"")')


def report_row(row, issues):
    if not row.get('采购订单号'):
        return
    currency = normalize(row.get('币种2'))
    reasons = []
    if currency is None:
        reasons.append((
            'PO币种缺失、冲突或含多币种；货款不能作为人民币计算。',
            '请在“工作”页核对原PO币种后重新处理；历史货款金额仅保留记录，应付货款留空。',
            'important', 'amount', 'uncertain', '采购币种缺失或冲突',
        ))
    try:
        if _number(row.get('预付货款')) != 0 and normalize(row.get('币种3')) != currency:
            reasons.append((
                '预付货款原币种未知或与PO币种不一致；应付货款留空。',
                '请核对预付款原币种，使用明确币种的历史表或正式表确认，不换算或改标原金额。',
                'important', 'amount', 'uncertain', '预付货款币种待核',
            ))
    except (InvalidOperation, ValueError):
        reasons.append((
            '预付货款不是有效数值；应付货款留空。',
            '请核对正式表中预付货款原金额后在“工作”页重新处理。',
            'important', 'amount', 'uncertain', '预付货款金额待核',
        ))
    try:
        expenses = [_number(row.get(key)) for key in ('打托费用RMB', '采购其他费用RMB')]
        if any(expenses):
            reasons.append((
                '所有币种的应付货款均不含打托费用RMB和采购其他费用RMB；两项人民币费用仅单独记录。',
                '按原币查看出货金额减同币预付款的应付货款；两项费用单独处理，不跨币种汇总。',
                'explanation', 'amount', 'info', '人民币费用口径说明',
            ))
    except (InvalidOperation, ValueError):
        reasons.append((
            '人民币费用不是有效数值；该费用不参与应付货款计算。',
            '请核对正式表中费用原金额后重新处理；应付货款仍只按出货金额减同币预付款计算。',
            'important', 'amount', 'uncertain', '人民币费用格式待核',
        ))
    ref = str(row.get('发票号')) + '|' + str(row.get('采购订单号'))
    for reason, action, level, category, kind, title in reasons:
        item = {
            'scope': 'field',
            'source_ref': ref,
            'notice_level': level,
            'notice_category': category,
            'notice_kind': kind,
            'notice_title': title,
            'reason': reason,
            'suggested_action': action,
        }
        if item not in issues:
            issues.append(item)


# Only registered pre-currency workspaces use these adapters. Public historical
# imports retain the current header contract.
def legacy_headers(headers):
    return tuple(field + "RMB" if field in AMOUNT_FIELDS else field
                 for field in headers if field not in {"币种1", "币种2", "币种3", "币种4", "币种"})


def legacy_row(values, headers):
    if not isinstance(values, dict) or set(values) != set(legacy_headers(headers)):
        raise ValueError("legacy row fields do not match the registered 22-column contract")
    row = {field: values.get(field + "RMB" if field in AMOUNT_FIELDS else field)
           for field in headers}
    # A legacy column label is not evidence of the PO or prepaid currency.
    row["应付货款"] = None
    return row


def upgrade_retained_state(state, headers):
    raw = state.get("normalized_result")
    if not isinstance(raw, dict) or raw.get("schema_version") != "shipped-po-ai-response:v1":
        return state
    def rename_fields(value, pairs):
        for old, new in pairs:
            if old not in value or new in value:
                raise ValueError("legacy retained amount fields are damaged")
            value[new] = value.pop(old)
    for entry in state["rows"].values():
        entry["values"] = legacy_row(entry["values"], headers)
        for slot, currencies in (("manual_snapshot", ("币种3",)),
                                 ("system_snapshot", ("币种1", "币种2", "币种4"))):
            if slot in entry:
                values = entry[slot]
                for field in AMOUNT_FIELDS:
                    if field + "RMB" in values:
                        rename_fields(values, [(field + "RMB", field)])
                values.update({field: None for field in currencies})
    for po in raw["purchase_orders"]:
        rename_fields(po, [("order_amount_rmb", "order_amount")])
        po["currency"] = None
        for line in po["lines"]:
            rename_fields(line, [(field + "_rmb", field) for field in
                                 ("line_total", "base_unit_price", "confirmed_unit_components")])
            line["currency"] = None
    for item in raw["historical_rows"]:
        item["values"] = legacy_row(item["values"], headers)
    for entry in state["evidence_catalog"].values():
        if "historical_rows" in entry:
            entry["historical_rows"] = [legacy_row(row, headers) for row in entry["historical_rows"]]
    raw["schema_version"] = "shipped-po-ai-response:v2"
    state["legacy_currency_sources"] = sorted(
        name for name, entry in state["documents"].items() if entry.get("role") == "purchase_order")
    return state
