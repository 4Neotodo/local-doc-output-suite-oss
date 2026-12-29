"""Deterministic append-only payable data and evidence-based duplicate rules."""
from __future__ import annotations
import hashlib, json, re, unicodedata
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo
from decimal import Decimal, InvalidOperation

FIELDS=("sales_order","invoice","po","requested_at","requester","supplier","account","payee","amount","currency","payment_header","payment_time","fee_type","bank","branch","source_mailbox","payment_status","email_subject","remarks")
HEADERS=("销售订单号","INVOICE号","PO号","请款时间","请款人","工厂","收款账户","收款户名","转账金额","币别","付款抬头","付款时间","费用类型","收款银行","收款银行支行","来源邮箱","付款情况","邮件标题","备注")
OUTPUT_NAME="应付明细表.xlsx"
STATE_SCHEMA="accounts-payable-detail-state:v1"


class PayableUserError(ValueError):
    """Actionable local validation error exposed directly to the user."""

def text(value):
    if value is None: return ""
    if isinstance(value,(date,datetime)): return value.isoformat(sep=" ") if isinstance(value,datetime) else value.isoformat()
    if isinstance(value,list): return "、".join(text(x) for x in value if text(x))
    return unicodedata.normalize("NFC", str(value).strip())

def norm(value):
    return re.sub(r"[\s\-_,，。:：()（）]+", "",unicodedata.normalize("NFKC",text(value))).casefold()

def stable(value): return json.dumps(value,ensure_ascii=False,sort_keys=True,separators=(",",":"))
def identity(value): return hashlib.sha256(stable(value).encode()).hexdigest()

def amount(value):
    value=text(value).replace(",","")
    if not value: return ""
    try:
        result=Decimal(value)
        if not result.is_finite(): raise InvalidOperation
        return format(result,"f")
    except (InvalidOperation,ValueError): return ""

_CURRENCY_MAP={
    "人民币":"CNY","RMB":"CNY","CNY":"CNY","元":"CNY","圆":"CNY",
    "¥":"CNY","￥":"CNY","RMB¥":"CNY","RMB￥":"CNY","CN¥":"CNY","CN￥":"CNY",
    "美元":"USD","美金":"USD","USD":"USD","$":"USD","US$":"USD","USD$":"USD",
    "港币":"HKD","港元":"HKD","HKD":"HKD","HK$":"HKD","HKD$":"HKD",
    "欧元":"EUR","EUR":"EUR","€":"EUR",
    "英镑":"GBP","GBP":"GBP","£":"GBP",
    "日元":"JPY","日币":"JPY","JPY":"JPY","円":"JPY","JP¥":"JPY","JPY¥":"JPY",
    "澳元":"AUD","澳币":"AUD","AUD":"AUD","A$":"AUD","AU$":"AUD",
    "加元":"CAD","加币":"CAD","CAD":"CAD","C$":"CAD","CA$":"CAD",
    "新加坡元":"SGD","新币":"SGD","SGD":"SGD","S$":"SGD","SG$":"SGD",
    "新台币":"TWD","台币":"TWD","TWD":"TWD","NT$":"TWD",
    "瑞士法郎":"CHF","瑞郎":"CHF","CHF":"CHF",
}
_ISO_CURRENCIES=frozenset({
    "CNY","RMB","USD","HKD","EUR","GBP","JPY","AUD","CAD","SGD","CHF","TWD",
    "NZD","KRW","THB","MYR","VND","AED","RUB","INR","IDR","PHP","MXN","BRL",
    "ZAR","SEK","NOK","DKK","PLN",
})
_AMOUNT_PREFIX_RE=re.compile(r"^([A-Za-z]{2,4}[$¥￥]?|[$￥¥€£円]|[\u4e00-\u9fff]{1,5})\s*([+-]?\d[\d,]*(?:\.\d+)?)\s*(?:[元圆])?$")
_AMOUNT_SUFFIX_RE=re.compile(r"^([+-]?\d[\d,]*(?:\.\d+)?)\s*([A-Za-z]{2,4}[$¥￥]?|[$￥¥€£円]|[\u4e00-\u9fff]{1,5})$")

def currency(value):
    cleaned=unicodedata.normalize("NFKC",text(value)).strip().upper()
    if not cleaned:return ""
    return _CURRENCY_MAP.get(cleaned,cleaned)

# 最长词优先，美元、港元等不能拆成单独的“元”，英文单词内的字母不能充当币种。
_CURRENCY_LABELS = sorted(_CURRENCY_MAP.keys() | _ISO_CURRENCIES, key=lambda s: (-len(s), s))
CURRENCY_LABEL = "(?:" + "|".join(
    (r"(?<![A-Za-z_])" if label[0].isascii() and label[0].isalpha() else "")
    + re.escape(label)
    + (r"(?![A-Za-z_])" if label[-1].isascii() and label[-1].isalpha() else "")
    for label in _CURRENCY_LABELS
) + ")"


def quoted_currencies(quote):
    original = unicodedata.normalize("NFKC", text(quote))
    codes = set()
    for match in re.finditer(CURRENCY_LABEL, original, re.I):
        if match[0] in ("元", "圆"):
            left = original[:match.start()].rstrip()
            if original != match[0] and not left[-1:].isdigit():
                continue
            # “USD 80元”的单位不再引入第二种币别。
            if re.search(rf"{CURRENCY_LABEL}\s*[+-]?[\d,.]+$", left, re.I):
                continue
        codes.add(currency(match[0]))
    return codes


def split_amount_currency(value):
    """拆分纯金额或连写币种与数值的字符串（如 USD500、$1,200.00），不匹配业务单号。"""
    if isinstance(value,bool) or value is None or value=="":return ("","")
    if isinstance(value,str) and value.lstrip().startswith("="):return ("","")
    amt=amount(value)
    if amt:return (amt,"")
    if not isinstance(value,str):return ("","")
    normalized=unicodedata.normalize("NFKC",text(value)).strip()
    if not normalized:return ("","")
    for pattern in (_AMOUNT_PREFIX_RE,_AMOUNT_SUFFIX_RE):
        match=pattern.fullmatch(normalized)
        if not match:continue
        if pattern is _AMOUNT_PREFIX_RE:
            token,number=match.group(1),match.group(2)
        else:
            number,token=match.group(1),match.group(2)
        key=token.upper()
        if key not in _CURRENCY_MAP and key not in _ISO_CURRENCIES:
            continue
        parsed=amount(number)
        if parsed:
            return (parsed,currency(key))
    return ("","")

def normalize_date_key(value):
    raw = text(value)
    try:
        stamp = datetime.fromisoformat(raw.replace("/", "-"))
        if stamp.tzinfo:
            stamp = stamp.astimezone(ZoneInfo("Asia/Taipei"))
        return stamp.strftime("%y/%m/%d")
    except ValueError:
        return raw


def resolve_payment_time(value, *, requested_at=None, today=None):
    prefix = r"(?:请|需|须|要求|务必|安排|希望|于|在)*"
    action = r"(?:安排|完成|请|需|须|付款|支付|打款|付清|付好|付|转账)*"
    weekly = r"(?:(?:本周|本星期|这周|本週|這週)内?|([本这這下]?)(?:周|週|星期|礼拜)([一二三四五六日天1-7])(之前|前)?)"
    daily = r"(今天|今日|当天|当日)(?:之?内|(之前|前|上午|下午|下班前))?"
    match = re.fullmatch(
        rf"(?:{prefix}{weekly}{action}|(?:麻烦)?{prefix}{daily}{action}(?:[，,]?谢谢)?)[。！!]?",
        re.sub(r"\s+", "", text(value)),
    )
    if not match:
        return value
    week, day, before, same_day, suffix = match.groups()
    if day or same_day:
        try:
            sent = datetime.strptime(normalize_date_key(requested_at), "%y/%m/%d").date()
        except ValueError:
            return value
        if same_day:
            return sent.strftime("%y/%m/%d") + ("前" if suffix == "之前" else suffix or "")
        weekday = int(day) - 1 if day.isdigit() else "一二三四五六日".index(day.replace("天", "日"))
        delta = weekday - sent.weekday()
        if week == "下" or (not week and delta < 0):
            delta += 7
        if delta < 0:
            return value
        return (sent + timedelta(days=delta)).strftime("%y/%m/%d") + ("前" if before else "")
    today = today or datetime.now(ZoneInfo("Asia/Taipei")).date()
    wd = today.weekday()
    return (today + timedelta(days=3-wd if wd < 4 else 0 if wd == 4 else 10-wd)).strftime("%y/%m/%d")


def normalize_payment_header(value):
    value = text(value)
    if value in {"对私","私对私","个体户","个体户付款","个人","个人付款","私户","私人","个人账户","私账付款","私人账户","非公账"}:
        return "私账"
    return "香港账户" if value == "香港账户付款USD" else value


def is_service_fee(fee_type):
    label = norm(fee_type)
    if any(word in label for word in ("货款","定金","订金","尾款","打托","模具","开版")):
        return False
    return fee(label) == "物流费" or label in {"仓储费","装柜费","快递费","港杂费","运输费"}


def normalized_row(value):
    if not isinstance(value,dict): raise ValueError("请款行必须是对象")
    row={key:text(value.get(key)) for key in FIELDS}
    amt_val,amt_curr=split_amount_currency(value.get("amount"))
    row["amount"]=amt_val
    row["currency"]=currency(value.get("currency")) or amt_curr or "CNY"
    row["payment_status"]=""
    row["account"]="".join(row["account"].split())
    row["payment_header"]=normalize_payment_header(row["payment_header"])
    if is_service_fee(row["fee_type"]):
        row["supplier"]=""
    for key in ("fee_type","payment_stage","shipment","business_voucher"):
        row["_"+key]=text(value.get(key))
    evidence=value.get("evidence",{})
    row["_evidence"]={str(k):text(v) for k,v in evidence.items()} if isinstance(evidence,dict) else {}
    # Business decisions stay with the model. Only enforce its explicit conflict and arithmetic contract.
    row["_account_status"]=text(value.get("account_status"))
    others = value.get('other_accounts')
    if isinstance(others, list):
        row['_other_accounts'] = [
            {key: (''.join(text(item.get(key)).split()) if key == 'account' else text(item.get(key)))
             for key in ('account', 'payee', 'bank', 'branch')}
            for item in others if isinstance(item, dict) and text(item.get('account'))
        ]
    conflicts=value.get("conflicting_fields",[])
    if not isinstance(conflicts,list) or any(k not in {"account","payee","bank","branch","amount","currency"} for k in conflicts):
        raise ValueError("冲突字段须明确列出收款信息、金额或币别字段")
    row["_conflicting_fields"]=list(dict.fromkeys(conflicts))
    for field in row["_conflicting_fields"]:row[field]=""
    if row["_account_status"]=="conflict":
        row["account"]=""
        if "账户冲突" not in row["remarks"]:row["remarks"]=(row["remarks"]+"；账户冲突，待核对").strip("；")
    amount_conflict = "amount" in row["_conflicting_fields"]
    if amount_conflict:
        row["_stated_amount"] = amt_val
        row["_amount_issue"] = "转账金额存在冲突待核对，金额留空" + (f"，原文金额 {amt_val}" if amt_val else "")
    components=value.get("amount_components",[])
    if not isinstance(components,list):
        raise ValueError("金额组成必须为带来源的明细列表")
    if components or value.get("_invalid_components"):
        # AP-11：裸数等杂项没有依据，不参与求和，也不丢弃同封的有效明细。
        components=[x for x in components if isinstance(x,dict)]
        values=[amount(x.get("amount")) for x in components]
        if not components:
            row["_invalid_components"] = True
            status = "已保留本行金额" if row["amount"] else "金额留空"
            row["_amount_issue"] = (row.get("_amount_issue", "") + f"；未取得有效金额组成，{status}待核对").lstrip("；")
        elif any(not v or not text(x.get("source")) for v,x in zip(values,components)):
            row["amount"] = ""
            row["_amount_issue"] = (row.get("_amount_issue", "") + "；金额组成缺少数值或来源，金额留空待核对").lstrip("；")
        else:
            raw_amt=Decimal(amt_val) if amt_val else None
            dec_values=[Decimal(v) for v in values]
            if raw_amt is not None and len(components)>=3:
                if dec_values[-1]==raw_amt and sum(dec_values[:-1],Decimal(0))==raw_amt:
                    components=components[:-1];values=values[:-1];dec_values=dec_values[:-1]
                elif dec_values[0]==raw_amt and sum(dec_values[1:],Decimal(0))==raw_amt:
                    components=components[1:];values=values[1:];dec_values=dec_values[1:]
            calculated=format(sum(dec_values,Decimal(0)),"f")
            row["_components_total"] = calculated
            if amount_conflict:
                row["_amount_issue"] += f"，所列明细合计 {calculated}"
                if raw_amt is not None and raw_amt != Decimal(calculated):
                    row["_amount_issue"] += "，两者不符"
            elif raw_amt is None:
                row["amount"]=calculated
            elif raw_amt!=Decimal(calculated) and stage(row['_payment_stage']) not in ('尾款', '订金'):
                # 守恒只做比较：不以明细之和改写原件读出的转账金额，提示人工核对。
                row["_amount_issue"]=f"所列明细合计 {calculated} 与本行金额 {row['amount']} 不符，已保留本行金额，请对照原件核对"
        row["_amount_components"]=components
    if "amount_components" in row["remarks"]:
        detail="；".join(text(x.get("label"))+" "+amount(x.get("amount")) for x in components
                         if amount(x.get("amount")) and text(x.get("source")))
        row["remarks"]=row["remarks"].replace("amount_components",("费用明细（"+detail+"）") if detail else "处理说明中的金额依据")
    return row


PALLET = re.compile("托板|托盘|打托")


def note_pallet_fee(row):
    """货款行并入托板费的，备注开头写明组成；组成与本行金额不等或备注已写该金额时不写。"""
    parts = [(text(x.get("label")), amount(x.get("amount"))) for x in row.get("_amount_components") or ()]
    if fee(row.get("fee_type")) != "货款" or not amount(row.get("amount")) or not all(v for _, v in parts):
        return
    parts = [(label, Decimal(v)) for label, v in parts]
    pallets = [(label, v) for label, v in parts if PALLET.search(label)]
    goods = sum((v for label, v in parts if not PALLET.search(label)), Decimal(0))
    if not pallets or not goods or goods + sum(v for _, v in pallets) != Decimal(amount(row["amount"])):
        return
    written = {Decimal(n.replace(",", "")) for n in re.findall(r"\d+(?:,\d{3})*(?:\.\d+)?", row["remarks"])}
    if all(v in written for _, v in pallets):
        return
    unit = "元" if row.get("currency") == "CNY" else ""
    note = "＋".join(f"{label} {format(v.normalize(), 'f')}{unit}" for label, v in [("货款", goods), *pallets])
    row["remarks"] = "；".join(filter(None, (note, row["remarks"])))


def apply_stated_totals(result, subject, attachments):
    """AP-11：只使用模型指明且能回读的合计；先确定各行应付金额，再核对覆盖多行的合计。"""
    rows = result['rows']
    totals = result.get('stated_totals')
    if not isinstance(totals, list) or not totals:
        return
    sources = {'subject': [subject], 'block': list(attachments)}
    checks = []
    for total in totals:
        total = total if isinstance(total, dict) else {}
        scope, quote = text(total.get('scope')), text(total.get('quote'))
        indexes, code = total.get('rows'), currency(total.get('currency'))
        stated = amount(total.get('amount'))
        # quote 可只有原格数字；不能从更长的金额中截取，也不按金额猜覆盖行。
        numbers = re.findall(r'[+-]?\d+(?:,\d{3})*(?:\.\d+)?', quote)
        if not (quote and stated and code and isinstance(indexes, list) and indexes
                and all(type(i) is int and 0 <= i < len(rows) and rows[i]['currency'] == code for i in indexes)
                and any(Decimal(n.replace(',', '')) == Decimal(stated) for n in numbers)
                and any(re.search(r'(?<![\d.,])' + re.escape(quote) + r'(?!\d|[.,]\d)', source)
                        for source in sources.get(scope, ()))):
            result['issues'].append(f"未采用合计（{text(total.get('source'))}）：请核对原文、金额、行号和币别。")
            continue
        covered = [rows[i] for i in dict.fromkeys(indexes)]
        target = Decimal(stated)
        if scope == 'subject' and len(covered) == 1:
            row = covered[0]
            detail = row.get('_components_total') or row['amount']
            row['amount'] = stated
            row['_evidence']['amount'] = text({'source': total.get('source'), 'quote': quote})
            if row.get('_components_total') and 'amount' not in row.get('_conflicting_fields', ()):
                previous = row.pop('_amount_issue', None)
                if previous in result['issues']:
                    result['issues'].remove(previous)
            if detail and stage(row['_payment_stage']) not in ('尾款', '订金'):
                checks.append((covered, target, Decimal(detail), '题名', '已按题名填写'))
        else:
            checks.append((covered, target, None, '题名' if scope == 'subject' else '附件付款区块', '各行按明细填写'))

    for covered, target, actual, label, action in checks:
        if actual is None:
            if not all(row['amount'] for row in covered):
                continue  # 缺金额按原有 AP-11 提示，不当作 0。
            actual = sum(Decimal(row['amount']) for row in covered)
        if target == actual:
            continue
        message = (f'{label}写本次应付 {target:,.2f}，明细合计 {actual:,.2f}，相差 {abs(target-actual):,.2f}，'
                   f'{action}。请核对差额（例如已付定金）后再付款。')
        for row in covered:
            row['_amount_issue'] = '；'.join(dict.fromkeys(filter(None, (row.get('_amount_issue'), message))))


ORDER_PREFIX = r"(?<![A-Za-zＡ-Ｚａ-ｚ\d])(?![Ii][Nn]-)[A-Za-z]{2}-"


def tokens(row, *, originals=None):
    result=set()
    for key in ("sales_order","invoice","po","_business_voucher"):
        for raw in re.split(r"[,，、;；\n]+" if key=="_business_voucher" else r"[\s,，、;；+＋&＆]+", text(row.get(key))):
            token=norm(re.sub('^' + ORDER_PREFIX, '', raw) if key == 'sales_order' else raw)
            if token:
                result.add((key,token))
                if originals is not None: originals.setdefault(token,raw.strip())
    return result

def fee(value):
    value=norm(value)
    groups=(("物流费",("物流","拖车","报关","货代","运费","过磅","thc","doc")),
            ("打托费",("打托","托板","托盘")),("货款",("货款","订金","定金","尾款")))
    matches={kind for kind,words in groups if any(word in value for word in words)}
    return next(iter(matches)) if len(matches)==1 else value

def stage(value):
    value=norm(value)
    return {"定金":"订金","预付款":"订金","预付":"订金","余款":"尾款","余额":"尾款"}.get(value,value)


def shipment_relation(a,b):
    """Only positively different dates/batches suppress duplicate warnings."""
    a,b=text(a),text(b)
    if not a or not b:return "missing"
    if norm(a)==norm(b):return "same"
    def parts(value):
        match=re.fullmatch(r"(?:(\d{4})[-./年])?(\d{1,2})[-./月](\d{1,2})日?",value)
        if not match:return None
        y,m,d=match.groups()
        try:date(int(y) if y else 2000,int(m),int(d))
        except ValueError:return None
        return (int(y) if y else None,int(m),int(d))
    x,y=parts(a),parts(b)
    if x and y:
        if x[1:]!=y[1:]:return "different"
        if x[0] and y[0]:return "same" if x[0]==y[0] else "different"
        return "uncertain"  # Never invent the year for a shortened date.
    # Explicit numbered batches have comparable identities. Free prose does not.
    pattern=r"(?:第\s*(\d+)\s*批|batch[ _-]*([a-z0-9]+))"
    x,y=re.fullmatch(pattern,a,re.I),re.fullmatch(pattern,b,re.I)
    if x and y:return "same" if (x[1] or x[2]).lower()==(y[1] or y[2]).lower() else "different"
    return "uncertain"


def _evaluate_duplicate(new, old):
    # 同一个共享金额组内的历史成员行互不判重；显式角色事项只影响本次比较。
    new_sg = new.get("_shared_group")
    old_sg = old.get("_shared_group")
    if (isinstance(new_sg, dict) and isinstance(old_sg, dict)
            and new.get("_origin") == old.get("_origin")
            and new_sg.get("anchor") and new_sg.get("anchor") == old_sg.get("anchor")):
        return None
    unresolved=set()
    if new.get("_field_issues") or old.get("_field_issues"):
        views=[]
        for row in (new,old):
            fields={field for issue in row.get("_field_issues",())
                    for field in issue.get("fields",()) if field in {"supplier","sales_order","payment_header"}}
            unresolved.update(fields)
            views.append({**row,**{field:"" for field in fields},
                          "_comparison_unknown":set(row.get("_comparison_unknown",())) | fields})
        new,old=views
    stage_a,stage_b=stage(new.get("_payment_stage")),stage(old.get("_payment_stage"))
    known_stages={"订金","尾款","全款","月结"}
    if stage_a in known_stages and stage_b in known_stages and stage_a!=stage_b:return None
    shipment=shipment_relation(new.get("_shipment"),old.get("_shipment"))
    if shipment=="different":return None
    stage_uncertain=bool(stage_a and stage_b and stage_a!=stage_b)
    shown={}
    new_tokens,old_tokens=tokens(new,originals=shown),tokens(old)
    shared=new_tokens&old_tokens
    for key in ("sales_order","po"):
        left={v for k,v in new_tokens if k==key};right={v for k,v in old_tokens if k==key}
        if left and right and not left&right:return None
    payee_a=norm(new.get("payee"));payee_b=norm(old.get("payee"))
    same_payee=bool(payee_a and payee_a==payee_b)
    supplier_a=norm(new.get("supplier"))
    supplier_b=norm(old.get("supplier"))
    same_supplier=bool(supplier_a and supplier_a==supplier_b)
    kind_a=norm(new.get("fee_type") or new.get("_fee_type"))
    kind_b=norm(old.get("fee_type") or old.get("_fee_type"))
    # 旧表笼统写的“物流费”与分行后的货代费、拖车费是同类；货代费与拖车费之间不同。
    general=kind_a!=kind_b and "物流费" in (kind_a,kind_b) and {kind_a,kind_b}<={"物流费","货代费","拖车费"}
    if kind_a and kind_b and kind_a!=kind_b and not general: return None
    same_kind=bool(kind_a and (kind_a==kind_b or general))
    sg=old.get("_shared_group") if isinstance(old.get("_shared_group"),dict) else None
    group_amt=amount(sg.get("amount")) if sg else ""
    a,b=amount(new.get("amount")),amount(old.get("amount"))
    compare_b=group_amt if sg else b
    same_amount=bool(a and compare_b and Decimal(a)==Decimal(compare_b))
    ca,cb=currency(new.get("currency")),currency(old.get("currency"))
    same_currency=bool(ca and ca==cb)
    # 有凭证仍须有一致的收款方/供应商关系，不能把同订单所有费用涂黄。
    account_a=norm(new.get("account"));account_b=norm(old.get("account"))
    same_account=bool(account_a and account_a==account_b)
    same_party_group_hit=bool(sg and not kind_b and same_payee and same_account and same_amount)
    if not (same_payee or same_supplier): return None
    if payee_a and payee_b and payee_a!=payee_b and a and b and not same_amount:return None
    if not shared and not ((same_payee or same_supplier) and same_kind and same_amount) and not same_party_group_hit: return None
    changes=[label for key,label in (("account","收款账户"),("payment_header","付款抬头"))
             if norm(new.get(key)) and norm(old.get(key)) and norm(new[key])!=norm(old[key])]
    new_unknown=set(new.get("_comparison_unknown",()))
    old_unknown=set(old.get("_comparison_unknown",()))
    if sg:
        old_unknown.discard("amount")
    required={"amount","currency","fee_type","payee"} | unresolved
    base_complete=bool(shared and same_payee and same_kind and same_currency and not changes
                       and shipment!="uncertain" and not stage_uncertain
                       and not (required & (new_unknown | old_unknown)))
    # A PO-only goods request needs a known payment stage (or shipment) to justify red.
    if shared and all(k in {"po","sales_order"} for k,_ in shared):
        base_complete=base_complete and bool(stage_a and stage_a==stage_b or shipment=="same")
    single_party=bool(sg.get("single_party",True)) if sg else True
    consistent_meta=bool(sg.get("consistent_meta",True)) if sg else True
    all_group_tokens={tuple(pair) for pair in sg.get("all_tokens",())} if sg else set()
    single_covers_all=(bool(all_group_tokens) and all_group_tokens <= new_tokens) if sg else True
    split_ready=bool(sg and a and base_complete and single_party and consistent_meta)
    complete=bool(base_complete and same_amount and single_party and consistent_meta and single_covers_all)
    reasons=[]
    # 比较用归一化值；向用户显示本行原字。
    if shared: reasons.append("相同凭证 "+"、".join(sorted({shown.get(v,v) for _,v in shared})))
    if unresolved:
        labels={"supplier":"工厂","sales_order":"销售订单号","payment_header":"付款抬头"}
        reasons.append("模型已标明"+"、".join(labels[field] for field in sorted(unresolved))+"角色或对应关系待核对，本次比较未用其作为确定依据")
    if same_payee: reasons.append("收款户名相同")
    if same_account: reasons.append("收款账户相同")
    if same_supplier: reasons.append("供应商相同")
    if same_kind: reasons.append("费用类型同属物流费" if general else "费用类型相同")
    if sg:
        range_rows=sg.get("range_rows") or sg.get("rows") or []
        range_label=(f"第{range_rows[0]}～{range_rows[-1]}行" if len(range_rows)>=2
                     else f"第{range_rows[0]}行" if range_rows else text(sg.get("anchor")))
        total_label=group_amt or "未知"
        if not single_party:
            reasons.append(f"命中共享金额组（{range_label}，原合并总额 {total_label}）；组内并列多收款方或账户，需人工核对")
        elif single_covers_all and same_amount:
            reasons.append(f"命中共享金额组（{range_label}，原合并总额 {total_label}）全部成员凭证且金额相等")
        elif a and group_amt and not same_amount:
            reasons.append(f"命中共享金额组（{range_label}，原合并总额 {total_label}）；金额变化或仅命中部分子单")
        else:
            reasons.append(f"命中共享金额组（{range_label}，原合并总额 {total_label}）；仅命中部分子订单或依据待核")
    else:
        if same_amount: reasons.append("金额相同")
        elif a and b: reasons.append("金额变化")
    if same_currency: reasons.append("币别相同")
    elif ca and cb: reasons.append("币别不同")
    reasons.extend(x+"变化" for x in changes)
    if shipment=="uncertain":reasons.append("出货批次或日期写法不同，缺少可确认依据")
    if stage_uncertain:reasons.append("付款阶段写法不一致，需核对")
    if not complete: reasons.append("部分关键依据缺失或不一致，需核对")
    return {"level":"red" if complete else "yellow","reason":"；".join(reasons),
            "split_ready":split_ready,"shared_group":sg,"new_tokens":new_tokens}


def duplicate(new, old):
    result=_evaluate_duplicate(new,old)
    return {"level":result["level"],"reason":result["reason"]} if result else None


def flag_rows(proposed, historical):
    """选择组内仍逐记录查重；同封邮件兄弟行例外不适用于历史文件。"""
    candidates=[]
    prior=[]
    by_payee,by_supplier={},{}
    def register(label,row,owner):
        idx=len(prior)
        prior.append((label,row,owner))
        p=norm(row.get("payee"))
        if p: by_payee.setdefault(p,[]).append(idx)
        s=norm(row.get("supplier"))
        if s: by_supplier.setdefault(s,[]).append(idx)

    for index,row in enumerate(historical):
        register(f"表内第{row.get('_excel_row',index+2)}行",row,None)

    split_hits={}
    for original in proposed:
        item=dict(original);matches=[]
        comparisons=item.get("group_rows") or [item["row"]]
        for index,new in enumerate(comparisons):
            cand_indices=[]
            p=norm(new.get("payee"))
            s=norm(new.get("supplier"))
            if p and p in by_payee: cand_indices.extend(by_payee[p])
            if s and s in by_supplier: cand_indices.extend(by_supplier[s])
            for idx in sorted(set(cand_indices)):
                label,old,owner=prior[idx]
                if owner is not None and (item.get("replacement") or {}).get("target_history_id") == owner.get("id"):
                    continue
                same_mail=(owner is not None and not item.get("is_history") and not owner.get("is_history")
                           and item.get("origin") and item.get("origin")==owner.get("origin"))
                if same_mail and any(text(new.get(key))!=text(old.get(key)) for key in FIELDS):continue
                res=_evaluate_duplicate(new,old)
                if res:
                    rownum=new.get("_excel_row")
                    match={"level":res["level"],"reason":res["reason"],"matched":label,
                           "matched_history":bool(old.get("_is_history") or (owner is not None and owner.get("is_history"))),
                           **({"row_number":rownum} if rownum else {})}
                    matches.append(match)
                    sg=res.get("shared_group")
                    if sg and not item.get("is_history") and item.get("origin"):
                        sg_key=(old.get("_origin",""),sg.get("anchor",""),tuple(sg.get("rows",())))
                        bucket=split_hits.setdefault((item["origin"],sg_key),{
                            "sg":sg,"all_split_ready":True,"matched_rows":{},"match_dicts":[],
                        })
                        if not res["split_ready"]:
                            bucket["all_split_ready"]=False
                        bucket["matched_rows"][(id(item),index)]=(item,new,res["new_tokens"])
                        bucket["match_dicts"].append((item,match))
            positions=item.get("_excel_rows",())
            number=new.get("_excel_row") or (positions[index] if index<len(positions) else None)
            label=f"表内第{number}行" if number else f"本批来源 {item.get('source_name','')} 第{index+1}条"
            register(label,new,item)
        item["matches"]=matches
        item["level"]="red" if any(x["level"]=="red" for x in matches) else "yellow" if matches else ""
        candidates.append(item)

    for (_,_),bucket in split_hits.items():
        if len(bucket["matched_rows"])<2:
            continue
        sg=bucket["sg"]
        group_amt=amount(sg.get("amount"))
        if not group_amt or not bucket["all_split_ready"]:
            continue
        all_group_tokens={tuple(pair) for pair in sg.get("all_tokens",())}
        if not all_group_tokens:
            continue
        union_tokens=set().union(*(toks for _,_,toks in bucket["matched_rows"].values()))
        member_sets=[{tuple(pair) for pair in m} for m in sg.get("member_tokens",()) if m]
        if not (all_group_tokens <= union_tokens and all(m & union_tokens for m in member_sets)):
            continue
        total=sum((Decimal(amount(row.get("amount"))) for _,row,_ in bucket["matched_rows"].values()),Decimal(0))
        if total!=Decimal(group_amt):
            continue
        for item,match in bucket["match_dicts"]:
            match["level"]="red"
            if "同封多行分单合计等于原合并总额并覆盖全部成员凭证" not in match["reason"]:
                match["reason"]+="；同封多行分单合计等于原合并总额并覆盖全部成员凭证"
            item["level"]="red" if any(x["level"]=="red" for x in item["matches"]) else "yellow" if item["matches"] else ""
    return candidates


def row_description(row, *, shared_amounts=()):
    account=text(row.get("payee")) or "收款户名待补"
    merged_amounts = [
        f"{item['anchor']} {item['amount']}" for item in shared_amounts if item["amount"]
    ]
    money = "原合并金额 " + "、".join(merged_amounts) if merged_amounts else (
        (text(row.get("amount"))+" "+text(row.get("currency"))).strip() or "金额/币别待补"
    )
    orders="、".join(text(row.get(k)) for k in ("sales_order","invoice","po") if text(row.get(k)))
    return "｜".join((text(row.get("fee_type")) or "费用类型待补",account,money,orders or "单号待补"))
