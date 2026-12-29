"""Verify rendered values against prepared facts, including real blanks."""
from decimal import Decimal
from . import post_render as check
from .cell_formulas import line_amount_formula, product_formula, volume_formula
from .invoice_workbook import format_total_amount_text, money_description, unit_price_number_format
from .packing_list_workbook import _MONTHS, _optional_size_text, _say_text
from .pi_references import pi_label, po_label


def sum_known(values):
    values = list(values)
    return None if any(v is None for v in values) else check._sum_readback(values)


def numeric(ws, cells, row, column, expected):
    if expected is None:
        check._expect_blank(ws, cells, row, column)
        return None
    return check._expect_numeric(ws, cells, row, column, expected)


def formula(ws, cells, row, column, expression, expected):
    if expected is None:
        check._expect_blank(ws, cells, row, column)
    else:
        check._expect_formula(ws, cells, row, column, expression, Decimal(str(expected)))


def computed(ws, cells, row, column, expression, expected):
    """A detail cell is the formula its read-back operands prove, otherwise the plain number."""
    if expression is None:
        return numeric(ws, cells, row, column, expected)
    formula(ws, cells, row, column, expression, expected)
    return Decimal(str(expected))


def same_number(expected, actual, label):
    check._expect(None if expected is None else Decimal(str(expected)), actual, label)


def literal(ws, row, column, expected):
    cell = ws.cell(row, column)
    # Excel serializes empty text as a blank; footer spacing is still retained.
    expected = None if expected == "" else expected
    check._expect(cell.value, expected, f"{ws.title}!{cell.coordinate}")
    if expected is not None and cell.data_type == "f":
        raise check.RenderedBusinessConformanceError("literal source content became a formula")


def source_trace(ws, row, column, ref, label, references=None):
    literal(ws, row, column, label)
    if ref:
        check._expect_trace_comment(ws, ws.cell(row, column).coordinate, "\n".join(dict.fromkeys(r for r in references if r)) if references else ref)
    elif ws.cell(row, column).comment is not None:
        raise check.RenderedBusinessConformanceError("unknown trace was populated")


def no_unassigned_values(ws, allowed):
    # The template has no numeric constants outside mapped business cells.
    # Catch accidental extra amounts as well as changes to known amounts.
    for row in ws:
        for cell in row:
            if cell.value is None or cell.coordinate in allowed:
                continue
            if cell.data_type in {"f", "n"}:
                raise check.RenderedBusinessConformanceError("numeric value outside a mapped output cell")
            try:
                candidate = Decimal(str(cell.value))
            except Exception:
                continue
            if candidate.is_finite():
                raise check.RenderedBusinessConformanceError("numeric text outside a mapped output cell")


def invoice(data, path, day):
    book, ws, cells = check._open_single_sheet(path, "INVOICE")
    try:
        headers = {
            "B2": data["seller_name"], "B3": data["seller_address"],
            "B6": f"CUSTOMER:{data['customer_name'] or ''}", "B7": data["customer_address"],
            "B9": f"INVOICE NO.:{data['invoice_no'] or ''}", "B11": f"CONTRACT NO.:{data['pi_no'] or ''}",
            "B12": "YOUR CONTRACT NO.:" + (data["customer_contract_no"] or ""),
            "B14": f"Delivery Term：{data['delivery_term'] or ''}", "B17": data["delivery_term"],
            "D7": "DATE：" + (data.get("invoice_date") or ""), "D9": f"From：{data['shipped_from'] or ''}",
            "D11": f"To：{data['shipped_to'] or ''}", "D13": "SHIPPED PER:" + (data.get("shipped_per") or ""),
        }
        for coordinate, expected in headers.items():
            literal(ws, ws[coordinate].row, ws[coordinate].column, expected)
        currency = "see row" if data.get("mixed_currencies") else (data.get("currency") or "")
        literal(ws,16,5,f"Unit Price({currency})")
        literal(ws,16,6,f"Amount({currency})")
        row, prior = 18, None
        quantities, amounts = [], []
        product_rows = set()
        for item in data["lines"]:
            group = item["description_group"]
            if group is not None and group != prior:
                literal(ws, row, 3, group)
                row += 1
            prior = group
            source_trace(ws, row, 1, item['source_ref'], pi_label(item))
            literal(ws, row, 7, po_label(item))
            for column, key in ((2, "item_no"), (3, "description")):
                literal(ws, row, column, money_description(item, data.get("mixed_currencies")) if key == "description" else item[key])
            q = numeric(ws, cells, row, 4, item["quantity"])
            p = numeric(ws, cells, row, 5, item["unit_price"])
            amount = computed(ws, cells, row, 6, line_amount_formula(
                f"D{row}*E{row}", None if q is None or p is None else check._multiply_readback(q, p), item["amount"]), item["amount"])
            expected = Decimal(0) if q == 0 else None if q is None or p is None else check._round_readback(check._multiply_readback(q, p), 2)
            same_number(amount, expected, "line amount must follow known operands")
            check._expect(ws.cell(row, 5).number_format, unit_price_number_format(item.get("currency", data.get("currency"))), "unit price format")
            check._expect(ws.cell(row, 6).number_format, "0.00", "amount format")
            quantities.append(q)
            amounts.append(amount)
            product_rows.add(row)
            row += 1
        details_end = row - 1
        charge_start = row + 1
        merchandise = sum_known(amounts) if amounts else None
        for i, charge in enumerate(data["additional_charges"]):
            r = charge_start + i
            literal(ws, r, 3, money_description(charge, data.get("mixed_currencies")))
            q = numeric(ws, cells, r, 4, charge["quantity"])
            p = numeric(ws, cells, r, 5, charge["unit_price"])
            if p is not None:
                check._expect(ws.cell(r, 5).number_format, unit_price_number_format(charge.get("currency", data.get("currency"))), "charge unit price format")
            amount = numeric(ws, cells, r, 6, charge["amount"])
            amounts.append(amount)
        pallet_row = charge_start + len(data["additional_charges"])
        total_row = pallet_row + 2
        literal(ws, pallet_row, 3, "PALLET")
        for col in (4,5,6):
            numeric(ws, cells, pallet_row, col, None)
        for r in range(18, details_end + 1):
            if r not in product_rows:
                for col in (4,5,6):
                    numeric(ws, cells, r, col, None)
        total_q = sum_known(quantities) if quantities else None
        grand = sum_known(amounts) if data["lines"] else None
        if data["merchandise_total"] is not None:
            same_number(data["merchandise_total"], merchandise, "merchandise total")
        if data["grand_total"] is not None:
            same_number(data["grand_total"], grand, "grand total")
        else:
            grand = None
        if data["total_quantity"] is not None:
            same_number(data["total_quantity"], total_q, "quantity total")
        else:
            total_q = None
        formula(ws,cells,total_row,4,f"=SUM(D18:D{details_end})",total_q)
        formula(ws,cells,total_row,6,f"=ROUND(SUM(F18:F{pallet_row}),2)",grand)
        literal(ws,total_row,2,"TOTAL")
        literal(ws,total_row+1,2,format_total_amount_text(format(grand, ".2f"), data.get("currency", "USD")) if grand is not None else None)
        literal(ws,total_row+5,3,data["main_mark"])
        literal(ws,total_row+8,3,data["side_mark"])
        allowed = set(headers) | {f"D{total_row}", f"F{total_row}", f"C{total_row+5}", f"C{total_row+8}"}
        allowed.update(f"{col}{r}" for r in product_rows for col in "ABCDEFG")
        allowed.update(f"C{r}" for r in range(18, details_end+1))
        allowed.update(f"{col}{r}" for r in range(charge_start, pallet_row) for col in "CDEF")
        for offset, value in enumerate((data.get("footer_text") or "").splitlines()):
            literal(ws,total_row+10+offset,2,value)
            allowed.add(f"B{total_row+10+offset}")
        no_unassigned_values(ws, allowed)
        check._expect(ws.page_setup.fitToWidth,1,"page width")
        check._expect(ws.page_setup.fitToHeight,0,"natural pagination")
    finally:
        book.close()


def packing(data, path, day):
    book, ws, cells = check._open_single_sheet(path, "PACKING LIST")
    try:
        headers = {
            "B2": data["seller_name"], "B3": data["seller_address"],
            "B7": f"SHIPPED FROM {data['shipped_from_country'] or ''} TO {data['shipped_to_country'] or ''}",
            "B8": f"CONTRACT NO.: {data['pi_no'] or ''}", "B9": f"CUSTOMER: {data['customer_name'] or ''}",
            "B10": data["customer_address"], "J7": "DATE：" + (data.get("invoice_date") or ""),
            "J8": f"INVOICE NO.: {data['invoice_no'] or ''}", "J9": "SHIPPED PER: " + (data.get("shipped_per") or ""), "C15": data["delivery_term"],
        }
        for coordinate, expected in headers.items():
            literal(ws,ws[coordinate].row,ws[coordinate].column,expected)
        row, previous_group, previous_description = 16, None, None
        block_ranges = []
        values = {field: [] for field in ("cartons","quantity","net_weight","gross_weight")}
        detail_rows, members, zero_rows = set(), {}, []
        for item in data["lines"]:
            if item["pallet_group_id"] != previous_group:
                if previous_group is not None:
                    block_ranges[-1][2] = row - 1
                block_ranges.append([item["pallet_group_id"],row,None])
                previous_group = item["pallet_group_id"]
                previous_description = None
            group = item["description_group"]
            if group is not None and group != previous_description:
                literal(ws,row,3,group)
                row += 1
            previous_description = group
            origin = item['source_pi_ref'] or (item['source_pl_ref'] if item.get('_pi_refs') else None)
            source_trace(ws,row,1,origin,pi_label(item),item.get('source_pi_refs'))
            source_trace(ws,row,16,item['source_pl_ref'],po_label(item,item['source_pl_ref']),item.get('source_refs'))
            literal(ws,row,3,item["item_no"])
            literal(ws,row,4,item["description"])
            literal(ws,row,12,_optional_size_text(item["carton_size_cm"],"carton size"))
            pieces = numeric(ws,cells,row,5,item["pcs_per_carton"])
            cartons = (f"F{row}", numeric(ws,cells,row,6,item["cartons"]))
            values["cartons"].append(cartons[1])
            values["quantity"].append(computed(ws,cells,row,7,product_formula([[(f"E{row}",pieces),cartons]],item["quantity"]),item["quantity"]))
            for column, letter, key in ((8,"H","net_weight"),(10,"J","gross_weight")):
                unit = Decimal(str(item[key])) / Decimal(str(item["cartons"])) if item[key] is not None and item["cartons"] else None
                unit = numeric(ws,cells,row,column,unit)
                values[key].append(computed(ws,cells,row,column+1,product_formula([[cartons,(f"{letter}{row}",unit)]],item[key]),item[key]))
            members.setdefault(item['pallet_group_id'], [])
            if item['quantity'] == 0:
                zero_rows.append(row)
                for sequence in values.values():
                    sequence[-1] = Decimal(0)
            else:
                members[item['pallet_group_id']].append((f'F{row}',item))
            detail_rows.add(row)
            row += 1
        if block_ranges:
            block_ranges[-1][2] = row - 1
        metadata = {g["pallet_group_id"]:g for g in data["pallet_groups"]}
        counts, volumes, anchors = [], [], []
        for gid,start,end in block_ranges:
            g = metadata[gid]
            anchors.append(start)
            literal(ws,start,2,g["pallet_no"])
            from .layout_data import pallet_size_display
            literal(ws,start,14,pallet_size_display(g))
            count = numeric(ws,cells,start,13,g["crate_pallets"])
            volume = computed(ws,cells,start,15,volume_formula(g,members[gid],f"M{start}"),g["cbm_unrounded"])
            dims = g["pallet_size_cm"]
            expected = None if dims is None or count is None else check._multiply_readback(
                *(Decimal(dims[axis]) for axis in ("length","width","height")),count,Decimal("0.000001"))
            if g.get("cbm_basis") == "carton_dimensions":
                expected = sum_known(check._multiply_readback(*(Decimal(line["carton_size_cm"][axis]) for axis in ("length","width","height")),Decimal(str(line["cartons"])),Decimal("0.000001"))
                    if line.get("carton_size_cm") and line.get("cartons") is not None else None for line in data["lines"] if line["pallet_group_id"] == gid and line.get('quantity') != 0)
            if g.get("cbm_basis") == "source_group":
                expected = Decimal(g["source_group_cbm"]) if g.get("source_group_cbm") is not None else None
            if len(g.get("source_group_ids", [])) > 1:
                native = {item["pallet_group_id"]:item for item in data["source_pallet_groups"]}
                original_values = []
                for source_id in g["source_group_ids"]:
                    source = native[source_id]
                    source_dims, source_count = source.get("pallet_size_cm"), source.get("crate_pallets")
                    if source.get("cbm_basis") == "source_group":
                        source_value = Decimal(source["source_group_cbm"]) if source.get("source_group_cbm") is not None else None
                    else:
                        source_value = check._multiply_readback(*(Decimal(source_dims[axis]) for axis in ("length","width","height")),Decimal(source_count),Decimal("0.000001")) if source_dims and source_count is not None else None
                    original_values.append(source_value)
                expected = sum_known(original_values)
            same_number(volume,expected,"CBM dimensional arithmetic")
            same_number(g["cbm"],None if volume is None else check._round_readback(volume,3),"CBM display")
            counts.append(Decimal(0) if g.get('zero_only') else count)
            volumes.append(Decimal(0) if g.get('zero_only') else volume)
            for col in (2,13,14,15):
                if end > start:
                    letter=ws.cell(start,col).column_letter
                    if f"{letter}{start}:{letter}{end}" not in {str(m) for m in ws.merged_cells.ranges}:
                        raise check.RenderedBusinessConformanceError("pallet merge changed")
                check._expect(ws.cell(start,col).alignment.horizontal,"center","group alignment")
                check._expect(ws.cell(start,col).alignment.vertical,"center","group alignment")
        reserve_start, reserve_end = row, row + 2
        total_row = reserve_end + 1
        pallet_row = reserve_start + 1
        literal(ws,pallet_row,3,"PALLET")
        tare = numeric(ws,cells,pallet_row,11,data.get("pallet_tare_weight"))
        for r in range(16,reserve_end+1):
            if r not in detail_rows:
                for col in (5,6,7,9,11):
                    if (r,col) != (pallet_row,11):
                        numeric(ws,cells,r,col,None)
            if r not in anchors:
                for col in (13,15):
                    numeric(ws,cells,r,col,None)
        anchors = [start for gid, start, _ in block_ranges if not metadata[gid].get('zero_only')]
        calculated = {key:sum_known(items) if items else None for key,items in values.items()}
        calculated["gross_weight"] = sum_known([calculated["gross_weight"],tare or Decimal(0)])
        calculated.update(pallets=sum_known(counts) if counts else None,cbm=sum_known(volumes) if volumes else None)
        for col,key,expr in (
            (6,"cartons",f"=SUM(F16:F{reserve_end})"),(13,"pallets","=SUM("+",".join(f"M{r}" for r in anchors)+")"),
            (7,"quantity",f"=SUM(G16:G{reserve_end})"),(9,"net_weight",f"=SUM(I16:I{reserve_end})"),
            (11,"gross_weight",f"=SUM(K16:K{reserve_end})"),(15,"cbm","=SUM("+",".join(f"O{r}" for r in anchors)+")"),
        ):
            expected = data["total_"+key]
            # Explicitly incomplete coverage or unresolved tare can suppress a
            # total even when some read-back operands are known.
            actual = calculated[key]
            if expected is not None:
                if actual is None:
                    raise check.RenderedBusinessConformanceError("unknown operand has a numeric total")
                rounded = check._round_readback(actual,3 if key=="cbm" else 2) if key in ("cbm","net_weight","gross_weight") else actual
                same_number(expected,rounded,"packing total "+key)
            if col in (6, 9, 11):
                expr += ''.join(f'-{ws.cell(total_row, col).column_letter}{r}' for r in zero_rows)
            formula(ws,cells,total_row,col,expr,actual if expected is not None else None)
        literal(ws,total_row,3,"TOTAL")
        say = _say_text(int(data["total_cartons"]),int(data["total_pallets"])) if data["total_cartons"] is not None and data["total_pallets"] is not None else None
        literal(ws,total_row+1,2,say)
        literal(ws,total_row+4,4,data["main_mark"])
        literal(ws,total_row+4,10,data["side_mark"])
        allowed = set(headers) | {f"D{total_row+4}", f"J{total_row+4}", f"K{pallet_row}"}
        allowed.update(f"{col}{r}" for r in detail_rows for col in ("A","C","D","E","F","G","H","I","J","K","L","P"))
        allowed.update(f"C{r}" for r in range(16, reserve_start))
        allowed.update(f"{col}{r}" for r in anchors for col in ("B","M","N","O"))
        allowed.update(f"{col}{total_row}" for col in ("F","M","G","I","K","O"))
        for offset, value in enumerate((data.get("footer_text") or "").splitlines()):
            literal(ws,total_row+10+offset,2,value)
            allowed.add(f"B{total_row+10+offset}")
        no_unassigned_values(ws, allowed)
        check._expect(ws.page_setup.fitToWidth,1,"page width")
        check._expect(ws.page_setup.fitToHeight,0,"natural pagination")
    finally:
        book.close()

