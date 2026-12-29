"""Exact sender lookup from user-maintained workbook data; no business mappings."""
import io
import re
from email.utils import getaddresses
from openpyxl import load_workbook
from local_doc_output.phase_b.email_materials import parse_email
from .business import PayableUserError, text

MATERIAL_ID = "requester_directory"


class RequesterDirectoryError(PayableUserError):
    """Actionable local workbook validation, without sending user data to AI."""



def mailbox(value):
    value = text(value).removeprefix("mailto:").strip()
    return value.casefold() if re.fullmatch(r"[^\s<>@,;]+@[^\s<>@,;]+\.[^\s<>@,;]+", value) else ""


def sender_addresses(data):
    message = parse_email(data)
    return list(dict.fromkeys(address.strip() for _, address in getaddresses(
        [str(v) for v in message.get_all("From", [])]) if mailbox(address)))


def directory_from_snapshots(snapshots):
    directory = {}
    for item in snapshots:
        if item.material_id != MATERIAL_ID:
            continue
        source = io.BytesIO(item.content_view.editable_workbook) if item.content_view.editable_workbook else item.snapshot_path
        book = load_workbook(source, data_only=False)
        try:
            found = False
            for sheet in book.worksheets:
                rows = list(sheet.iter_rows(values_only=True))
                if not any(any(text(v) for v in values) for values in rows):
                    continue
                if sheet.merged_cells.ranges:
                    raise RequesterDirectoryError(f"请款人基础档 {sheet.title} 不能合并单元格")
                header = [text(v) for v in rows[0]]
                if len(header) != 2 or set(header) != {"请款人", "邮箱"}:
                    raise RequesterDirectoryError(f"请款人基础档 {sheet.title} 第一行应仅含请款人、邮箱两列")
                found = True
                a, b = header.index("请款人"), header.index("邮箱")
                for number, values in enumerate(rows[1:], 2):
                    name, address = text(values[a]), text(values[b])
                    if not name and not address:
                        continue
                    key = mailbox(address)
                    if not name or name.startswith("=") or address.startswith("=") or not key:
                        raise RequesterDirectoryError(f"请款人基础档 {sheet.title} 第{number}行须填写姓名和一个完整邮箱，不使用公式")
                    directory.setdefault(key, set()).add(name)
            if not found:
                raise RequesterDirectoryError("请款人基础档为空，请保留请款人、邮箱两列表头")
        finally:
            book.close()
    return directory


def match_requester(data, directory):
    addresses = sender_addresses(data)
    keys = [mailbox(v) for v in addresses]
    if not keys:
        return "", "当前请款邮件没有可匹配的From发件邮箱，请款人留空"
    missing = [v for v, k in zip(addresses, keys) if k not in directory]
    conflicting = [v for v, k in zip(addresses, keys) if len(directory.get(k, ())) > 1]
    names = set().union(*(directory.get(k, set()) for k in keys))
    if conflicting or len(names) > 1:
        return "", "请款人基础档或多个From存在姓名冲突，请款人留空：" + "；".join(addresses)
    if missing or not names:
        return "", "请款人基础档未匹配From，请款人留空：" + "；".join(missing or addresses)
    return next(iter(names)), ""
