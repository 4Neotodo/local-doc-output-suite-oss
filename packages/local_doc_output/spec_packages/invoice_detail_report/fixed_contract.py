"""The reviewed output contract, not rules for recognizing a source workbook."""
from __future__ import annotations

import copy
import json
from pathlib import Path

CONTRACT = json.loads(Path(__file__).with_name("fixed_columns.json").read_text(encoding="utf-8"))
TEMPLATE_ID = CONTRACT["template_id"]
COLUMNS = tuple(CONTRACT["columns"])
FIELD_IDS = tuple(column["field_id"] for column in COLUMNS)
BY_ID = {column["field_id"]: column for column in COLUMNS}
CONTEXTS = tuple(column for column in COLUMNS if column.get("value_field"))
CONTEXT_IDS = frozenset(column["field_id"] for column in CONTEXTS)
PRICE_FIELDS = frozenset(column["value_field"] for column in CONTEXTS
                         if column["context_kind"] == "currency"
                         and BY_ID[column["value_field"]]["scope"] == "detail")
AUTHOR = "Invoice明细报表"
FIELD_MARKER = "IDR_FIELD_FIXED_V2:"
VALUE_MARKER = "IDR_VALUE_FIXED_V2:"
SHEET_MARKER = "IDR_SHEET_FIXED_V2:"


def definition(field_id):
    item = copy.deepcopy(BY_ID[field_id])
    item.update(label=item["title"], display_name=item["title"], role=field_id,
                repeat_scope="invoice" if item["scope"] in {"invoice", "total"} else "row")
    return item


def definitions():
    return {field_id: definition(field_id) for field_id in FIELD_IDS}
