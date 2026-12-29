"""B901 and E901 layouts, with source-derived values and exact numeric output."""
from copy import copy
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile
from decimal import Decimal
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from .invoice_workbook import (_stage_number, _save_exact_workbook, _literal_text, _worksheet_part,
                               _worksheet_cells, format_total_amount_text, _fit_wrapped_description, money_description, unit_price_number_format)
from .packing_list_workbook import _optional_size_text
from .semantic_data import number, total, decimal_text, identity, rows


class Sheet:
    def __init__(self, title, widths, template=None, body_start=18, prototype=19):
        self.book = load_workbook(Path(__file__).with_name("templates") / template) if template else Workbook()
        self.ws = self.book.active; self.ws.title = title
        self.template, self.body_start = template, body_start
        self.body_styles = {c: copy(self.ws.cell(prototype,c)._style) for c in range(1,len(widths)+1)} if template else {}
        for area in list(self.ws.merged_cells.ranges):self.ws.unmerge_cells(str(area))
        self.numbers, self.expected = {}, {}
        self.width = len(widths)
        if not template:
            for i, width in enumerate(widths, 1): self.ws.column_dimensions[get_column_letter(i)].width = width
        self.ws.sheet_view.showGridLines = False
        self.ws.page_setup.orientation = "landscape" if template in {"b901_packing_template.xlsx","e901_combined_template.xlsx"} else "portrait"
        self.ws.page_setup.paperSize = self.ws.PAPERSIZE_A4
        self.ws.page_setup.fitToWidth = 1; self.ws.page_setup.fitToHeight = 0
        self.ws.sheet_properties.pageSetUpPr.fitToPage = True
        if template:
            self.ws.print_title_rows = {"b901_invoice_template.xlsx":"15:16", "b901_packing_template.xlsx":"12:14", "e901_combined_template.xlsx":"14:16"}[template]
        self.ws.page_margins.left = self.ws.page_margins.right = 0.2
    def put(self, row, col, value, *, numeric=False, fmt="0.00", bold=False):
        # Excel serializes an empty literal as an empty cell. Keep the
        # readback contract identical to that representation.
        if not numeric and value == "": value = None
        cell = self.ws.cell(row, col)
        if self.template:
            if row>=self.body_start:cell._style=copy(self.body_styles[col])
            font=copy(cell.font);font.bold=bold or (bool(font.bold) if row<self.body_start else False);cell.font=font
        else:cell.font = Font(name="Arial", size=10, bold=bold)
        if self.template and row<self.body_start:
            alignment=copy(cell.alignment);alignment.wrap_text=True;alignment.vertical="center";cell.alignment=alignment
        else:cell.alignment = Alignment(horizontal="center" if numeric else "left", vertical="center", wrap_text=True)
        if numeric:
            _stage_number(self.ws, row, col, value, self.numbers); cell.number_format = fmt
        else: cell.value = value
        self.expected[cell.coordinate] = (numeric, value)
        return cell
    def merged(self, row, start, end, value, *, bold=False):
        self.put(row, start, value, bold=bold)
        if end > start: self.ws.merge_cells(start_row=row, start_column=start, end_row=row, end_column=end)
        _fit_wrapped_description(self.ws, self.ws.cell(row, start), end)
    def table(self, start, end, first=1, last=None):
        line = Side(style="thin", color="000000")
        for row in self.ws.iter_rows(min_row=start, max_row=end, min_col=first, max_col=last or self.width):
            for cell in row: cell.border = Border(left=line, right=line, top=line, bottom=line)
        for r in range(start, end+1): self.ws.row_dimensions[r].height = max(self.ws.row_dimensions[r].height or 15, 25)
    def finish(self, end, first=1):
        self.ws.print_area = f"{get_column_letter(first)}1:{get_column_letter(self.width)}{end}"
        _literal_text(self.ws, set())
    def save(self, path):
        _save_exact_workbook(self.book, path, self.ws.title, self.numbers, lambda book, output: book.save(output))


def header(sheet, data, day, title):
    if sheet.template:
        if sheet.template.startswith("e901"):
            sheet.merged(1,1,13,data.get("seller_name"),bold=True)
            sheet.merged(2,1,13,data.get("seller_address"))
            sheet.merged(4,1,13,"INVOICE / ИНВОЙС\n出口专用发票",bold=True)
            fields=((5,1,4,"APPLICANT: "+(data.get("customer_name") or "")),(6,1,4,data.get("customer_address")),
                (6,5,13,"DATE / Дата: "+(data.get("invoice_date") or "")),(8,5,13,"From / Из: "+(data.get("shipped_from") or "")),
                (10,1,4,"INVOICE NO. / Инвойс №: "+(data.get("invoice_no") or "")),
                (10,5,13,"To / В: "+(data.get("shipped_to") or "")),
                (11,1,4,"CONTRACT NO.: "+(data.get("pi_no") or "")),
                (12,1,4,"Delivery Term / Условия: "+(data.get("delivery_term") or "")),
                (12,5,13,"CONTAINER NO.: "+(data.get("container_no") or "")))
        else:
            sheet.merged(1,1,sheet.width,"<出口专用>")
            sheet.merged(2,1,sheet.width,data.get("seller_name"),bold=True)
            sheet.merged(3,1,sheet.width,data.get("seller_address"))
            sheet.merged(5,1,sheet.width,title+ ("\n出口专用发票" if sheet.width==6 else "\n装 箱 单"),bold=True)
            if sheet.width==6:
                fields=((6,1,3,"CUSTOMER: "+(data.get("customer_name") or "")),(7,1,3,data.get("customer_address")),
                    (7,4,6,"DATE: "+(data.get("invoice_date") or "")),(9,1,3,"INVOICE NO.: "+(data.get("invoice_no") or "")),
                    (9,4,6,"From: "+(data.get("shipped_from") or "")),(11,1,3,"CONTRACT NO.: "+(data.get("pi_no") or "")),
                    (11,4,6,"To: "+(data.get("shipped_to") or "")),(12,1,3,"YOUR CONTRACT NO.: "+(data.get("customer_contract_no") or "")),
                    (13,4,6,"SHIPPED PER: "+(data.get("shipped_per") or "")),(14,1,3,"Delivery Term: "+(data.get("delivery_term") or "")),
                    (14,4,6,"CONTAINER NO.: "+(data.get("container_no") or "")))
            else:
                fields=((7,1,7,"SHIPPED FROM "+(data.get("shipped_from_country") or "")+" TO "+(data.get("shipped_to_country") or "")),
                    (7,8,14,"DATE: "+(data.get("invoice_date") or "")),(8,1,7,"CONTRACT NO.: "+(data.get("pi_no") or "")),
                    (8,8,14,"INVOICE NO.: "+(data.get("invoice_no") or "")),(9,1,7,"YOUR CONTRACT NO.: "+(data.get("customer_contract_no") or "")),
                    (9,8,14,"SHIPPED PER: "+(data.get("shipped_per") or "")),(10,1,7,"CUSTOMER: "+(data.get("customer_name") or "")),
                    (10,8,14,"CONTAINER NO.: "+(data.get("container_no") or "")),(11,1,7,data.get("customer_address")),
                    (15,1,14,data.get("delivery_term")))
        for r,a,b,value in fields:sheet.merged(r,a,b,value)
        return
    sheet.merged(2, 1, sheet.width, data.get("seller_name"), bold=True)
    sheet.ws["A2"].font = Font(name="Arial", size=16, bold=True)
    sheet.merged(3, 1, sheet.width, data.get("seller_address"))
    sheet.merged(5, 1, sheet.width, title, bold=True)
    for row, value in ((7, "CUSTOMER: " + (data.get("customer_name") or "")),
                       (8, data.get("customer_address")),
                       (10, "INVOICE NO.: " + (data.get("invoice_no") or "")),
                       (11, "CONTRACT NO.: " + (data.get("pi_no") or "")),
                       (12, "DATE: " + (data.get("invoice_date") or "")), (14, data.get("delivery_term"))):
        sheet.merged(row, 1, sheet.width, value)


def trace_comment(cell, *references):
    refs = list(dict.fromkeys(ref for ref in references if isinstance(ref, str) and ref))
    if refs: cell.comment = Comment("\n".join(refs), "local-doc-output")


def b901_order_title(item):
    pi_no = item.get("pi_no")
    return "PO: " + (item.get("customer_po_no") or "") + (" (" + pi_no + ")" if pi_no else "")


def source_footer(sheet, row, data, first=1):
    for value in (data.get("footer_text") or "").splitlines():
        sheet.merged(row,first,sheet.width,value);row+=1
    return row


def unit_format(value):
    places=max(2,-Decimal(str(value)).as_tuple().exponent) if value is not None else 2
    return "0." + "0"*places


def b901_invoice(data, day):
    s = Sheet("INVOICE", [19, 58, 13, 14, 16, 18],"b901_invoice_template.xlsx",17,19); header(s, data, day, "INVOICE")
    for col,label in enumerate(("品号","货物名称","海关编码","数量","单价","总值"),1):s.put(15,col,label,bold=True)
    currency="see row" if data.get("mixed_currencies") else (data.get("currency") or "")
    for i, value in enumerate(("Item No.", "Description", "HS Code", "Quantity", "Unit Price " + currency, "Amount " + currency), 1): s.put(16,i,value,bold=True)
    row, previous_po, previous_desc = 17, object(), None
    price_groups = {}
    for item in data["lines"]:
        po = (item.get("customer_po_no"), item.get("pi_no"))
        if po != previous_po:
            s.merged(row, 1, 6, b901_order_title(item), bold=True); row += 1; previous_desc = None
        previous_po = po
        description = item.get("description_group")
        if description and description != previous_desc:
            s.merged(row, 2, 6, description, bold=True); row += 1
        previous_desc = description
        s.put(row,1,item.get("item_no")); s.put(row,2,money_description(item,data.get("mixed_currencies"))); s.put(row,3,item.get("hs_code"))
        s.put(row,4,item.get("quantity"),numeric=True,fmt="0")
        is_anchor = item.get("pricing_anchor", True)
        s.put(row,5,item.get("unit_price") if is_anchor or not item.get("shared_unit_price",True) else None,numeric=True,fmt=unit_price_number_format(item.get("currency", data.get("currency"))))
        s.put(row,6,item.get("amount") if is_anchor else None,numeric=True)
        trace_comment(s.ws.cell(row,1), item.get("source_ref"), item.get("_component_evidence"))
        if item.get("pricing_group_id"):
            price_groups.setdefault((item.get("_source_name"),item["pricing_group_id"],item.get("shared_unit_price",True)),[]).append(row)
        _fit_wrapped_description(s.ws,s.ws.cell(row,2),2)
        row += 1
    for group_key,members in price_groups.items():
        if len(members)>1 and members == list(range(members[0],members[-1]+1)):
            for col in ((5,6) if group_key[2] else (6,)): s.ws.merge_cells(start_row=members[0],start_column=col,end_row=members[-1],end_column=col)
    s.merged(row,1,5,"SUBTOTAL",bold=True); s.put(row,6,data.get("merchandise_total"),numeric=True,bold=True); row += 1
    for charge in data["additional_charges"]:
        s.merged(row,1,5,money_description(charge,data.get("mixed_currencies"))); s.put(row,6,charge.get("amount"),numeric=True); row+=1
    s.merged(row,1,3,"TOTAL",bold=True); s.put(row,4,data.get("total_quantity"),numeric=True,fmt="0",bold=True)
    s.put(row,6,data.get("grand_total"),numeric=True,bold=True)
    s.table(16,row)
    s.merged(row+1,1,6,format_total_amount_text(data["grand_total"],data.get("currency")) if data.get("grand_total") is not None else None)
    s.merged(row+3,1,6,"MAIN MARK: " + (data.get("main_mark") or ""))
    s.merged(row+4,1,6,"SIDE MARK: " + (data.get("side_mark") or ""))
    signature=source_footer(s,row+6,data)
    s.merged(signature,4,6,"SIGNATURE:"); s.finish(signature)
    return s


def b901_packing(data, day):
    s = Sheet("PACKING LIST",[8,20,38,10,10,8,12,12,13,12,13,17,20,11],"b901_packing_template.xlsx",16,18); header(s,data,day,"PACKING LIST")
    labels=("Pallet No.","Item No.","Description","Pcs/Ctn","Carton","Crate","Quantity","N.W./CTN","Total N.W.","G.W./CTN","Total G.W.","Carton Size","Pallet Size","CBM")
    for col,label in enumerate(labels,1):s.put(13,col,label,bold=True)
    for col,label in enumerate(("托板号","产品型号","货物名称","每箱数量","箱数","装箱情况","数量","净重","总净重","毛重","总毛重","尺码","尺码","总材积"),1):s.put(12,col,label,bold=True)
    for col in range(8,15):s.put(14,col,"KGS" if col<=11 else "CM" if col<=13 else "CBM")
    row=16; by_group={}
    for line in data["lines"]:by_group.setdefault(line["pallet_group_id"],[]).append(line)
    previous_po=object()
    for group in data["pallet_groups"]:
        start=row;first_product=None;previous_description=None
        for item in by_group.get(group["pallet_group_id"],[]):
            po = (item.get("customer_po_no"), item.get("pi_no"))
            if po != previous_po:
                s.merged(row,3,11,b901_order_title(item),bold=True);row+=1
            previous_po=po
            if item.get("description_group") and item["description_group"] != previous_description:
                s.merged(row,3,11,item["description_group"],bold=True);row+=1
            previous_description=item.get("description_group")
            if first_product is None:first_product=row
            s.put(row,2,item.get("item_no"));s.put(row,3,item.get("description"))
            for col,key in ((4,"pcs_per_carton"),(5,"cartons"),(7,"quantity"),(9,"net_weight"),(11,"gross_weight")):
                s.put(row,col,item.get(key),numeric=True,fmt="0" if col in (4,5,7) else "0.00")
            count=number(item.get("cartons"))
            for col,key in ((8,"net_weight"),(10,"gross_weight")):
                s.put(row,col,decimal_text(number(item[key])/count) if item.get(key) is not None and count else None,numeric=True)
            s.put(row,12,_optional_size_text(item.get("carton_size_cm"),"carton size"))
            trace_comment(s.ws.cell(row,2),item.get("source_pi_ref"),item.get("source_pl_ref"),*item.get("source_refs",[]),*item.get("source_pi_refs",[]))
            _fit_wrapped_description(s.ws,s.ws.cell(row,3),3);row+=1
        s.put(start,1,group.get("pallet_no"));s.put(first_product or start,6,group.get("crate_pallets"),numeric=True,fmt="0")
        from .layout_data import pallet_size_display
        s.put(start,13,pallet_size_display(group))
        s.put(start,14,group.get("cbm_unrounded"),numeric=True,fmt="0.000")
        for col in (1,13,14):
            if row-start>1:s.ws.merge_cells(start_row=start,start_column=col,end_row=row-1,end_column=col)
        from .packing_list_workbook import _fit_wrapped_column_text
        _fit_wrapped_column_text(s.ws, s.ws.cell(start,13), row-1)
    if data.get("pallet_tare_weight") is not None:
        s.put(row,3,"PALLET");s.put(row,11,data["pallet_tare_weight"],numeric=True);row+=1
    s.merged(row,2,3,"TOTAL",bold=True)
    for col,key in ((5,"total_cartons"),(6,"total_pallets"),(7,"total_quantity"),(9,"total_net_weight"),(11,"total_gross_weight"),(14,"total_cbm")):
        s.put(row,col,data.get(key),numeric=True,fmt="0.000" if col==14 else "0" if col in (5,6,7) else "0.00",bold=True)
    s.table(12,row)
    from .packing_list_workbook import _say_text
    s.merged(row+1,2,14,_say_text(int(data["total_cartons"]),int(data["total_pallets"])) if data.get("total_cartons") is not None and data.get("total_pallets") is not None else None)
    s.merged(row+2,2,14,"MAIN MARK: "+(data.get("main_mark") or ""))
    s.merged(row+3,2,14,"SIDE MARK: "+(data.get("side_mark") or ""))
    s.merged(row+5,10,14,"SIGNATURE:");s.finish(row+5)
    return s


def e901(data, day, images=None):
    invoice,packing=data["invoice"],data["packing_list"]
    s=Sheet("INVOICE & PACKING LIST",[18,37,17,13,13,13,13,18,13,12,14,14,13],"e901_combined_template.xlsx",18,19);header(s,invoice,day,"INVOICE & PACKING LIST / 发票及装箱单")
    currency="see row" if invoice.get("mixed_currencies") else (invoice.get("currency") or "")
    labels=("Item No.","Description","Picture","Quantity",f"Unit Price({currency})","Bag fee / PCS","Label fee / CTN",f"Amount({currency})","PCS/CTN","Carton","Net weight","Gross weight","CBM")
    for col,label in enumerate(labels,1):s.put(15,col,label,bold=True)
    for col,label in enumerate(("品号","货物名称","图片","数量","单价","每件包装费","每箱标签费","总值","每箱数量","箱数","净重","毛重","总材积"),1):s.put(14,col,label,bold=True)
    for col,label in enumerate(("Артикул","Наименование","Наименование","Количество",f"Цена, {currency}",None,None,f"Сумма, {currency}","Комплектов в кор.","Количество кор.","Вес нетто, кг","Вес брутто, кг","Объем, м3"),1):s.put(16,col,label,bold=True)
    s.merged(17,5,13,invoice.get("delivery_term"))
    original=packing.get("source_lines",packing["lines"]); groups={g["pallet_group_id"]:g for g in packing.get("source_pallet_groups",packing["pallet_groups"])}
    group_members={}
    for line in original:group_members.setdefault(line["pallet_group_id"],[]).append(line)
    linked={}
    for line in original:linked.setdefault(line.get("matched_invoice_line_id"),[]).append(line)
    items=[(item,linked.get(item["line_id"],[])) for item in invoice["lines"]]
    items += [(None,[item]) for item in original if not item.get("matched_invoice_line_id")]
    row=18;previous_group=None
    for item,members in items:
        invoice_item = item is not None
        item=item or {}; fallback=members[0] if members else {}
        description_group=item.get("description_group") or fallback.get("description_group")
        if description_group and description_group!=previous_group:
            s.merged(row,2,3,description_group,bold=True);row+=1
        previous_group=description_group
        s.put(row,1,item.get("item_no") if invoice_item else fallback.get("item_no") or fallback.get("source_item_no"))
        s.put(row,2,money_description(item,invoice.get("mixed_currencies")) or fallback.get("description"))
        for col,key in ((4,"quantity"),(5,"unit_price"),(6,"bag_fee_per_piece"),(7,"label_fee_per_carton"),(8,"amount")):
            s.put(row,col,item.get(key),numeric=True,fmt="0" if col==4 else unit_price_number_format(item.get("currency", invoice.get("currency"))) if col==5 else unit_format(item.get(key)) if col in (6,7) else "0.00")
        pcs={m.get("pcs_per_carton") for m in members}
        s.put(row,9,next(iter(pcs)) if len(pcs)==1 else None,numeric=True,fmt="0")
        for col,key in ((10,"cartons"),(11,"net_weight"),(12,"gross_weight")):
            s.put(row,col,decimal_text(total(number(m.get(key)) for m in members)) if members else None,numeric=True,fmt="0" if col==10 else "0.00")
        used={m["pallet_group_id"] for m in members}
        volumes=[]
        for g in used:
            group = groups[g]
            if group.get("cbm_basis") == "carton_dimensions":
                from .semantic_data import product
                volumes.extend(product(*(number(m["carton_size_cm"][axis]) for axis in ("length", "width", "height")), number(m.get("cartons")), Decimal("0.000001"))
                               if m.get("carton_size_cm") else None for m in members if m["pallet_group_id"] == g)
            else:
                volumes.append(number(group.get("cbm_unrounded")) if all(any(x is m for m in members) for x in group_members[g]) else None)
        s.put(row,13,decimal_text(total(volumes)) if members else None,numeric=True,fmt="0.000")
        trace_comment(s.ws.cell(row,1),item.get("source_ref"),*(m.get("source_pl_ref") for m in members))
        image=(images or {}).get(item.get("line_id"))
        if image:
            from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
            from openpyxl.drawing.xdr import XDRPositiveSize2D
            from openpyxl.utils.units import pixels_to_EMU
            pictures = (image,) if isinstance(image, bytes) else image
            columns = min(2, len(pictures)); tile_width = 95 / columns
            for index, pixels in enumerate(pictures):
                img = Image(BytesIO(pixels)); factor = min((tile_width-2)/img.width, 75/img.height)
                img.width *= factor; img.height *= factor
                img.anchor = OneCellAnchor(_from=AnchorMarker(col=2, row=row-1,
                    colOff=pixels_to_EMU(2+(index % columns)*tile_width),
                    rowOff=pixels_to_EMU(2+(index // columns)*80)),
                    ext=XDRPositiveSize2D(pixels_to_EMU(img.width), pixels_to_EMU(img.height)))
                s.ws.add_image(img)
            s.ws.row_dimensions[row].height=62*((len(pictures)+columns-1)//columns)
        _fit_wrapped_description(s.ws,s.ws.cell(row,2),2);row+=1
    if packing.get("pallet_tare_weight") is not None:
        s.merged(row,1,3,"PALLET / 托板");s.put(row,12,packing["pallet_tare_weight"],numeric=True);row+=1
    for charge in invoice["additional_charges"]:
        s.merged(row,1,7,money_description(charge,invoice.get("mixed_currencies")));s.put(row,8,charge.get("amount"),numeric=True);row+=1
    s.merged(row,1,3,"TOTAL",bold=True)
    s.put(row,4,invoice.get("total_quantity"),numeric=True,fmt="0",bold=True);s.put(row,8,invoice.get("grand_total"),numeric=True,bold=True)
    for col,key in ((10,"total_cartons"),(11,"total_net_weight"),(12,"total_gross_weight"),(13,"total_cbm")):
        s.put(row,col,packing.get(key),numeric=True,fmt="0.000" if col==13 else "0" if col==10 else "0.00",bold=True)
    s.table(14,row)
    s.merged(row+1,1,13,format_total_amount_text(invoice["grand_total"],invoice.get("currency")) if invoice.get("grand_total") is not None else None)
    s.merged(row+3,1,13,"MAIN MARK: "+(invoice.get("main_mark") or ""));s.merged(row+4,1,13,"SIDE MARK: "+(invoice.get("side_mark") or ""))
    signature=source_footer(s,row+6,invoice)
    s.merged(signature,10,13,"SIGNATURE:");s.finish(signature)
    return s


def verify(sheet, path):
    """Read every mapped literal/number and reject extra numeric output."""
    from .post_render import _expect, _read_number, RenderedBusinessConformanceError
    book=load_workbook(path,data_only=False)
    try:
        _expect(book.sheetnames,[sheet.ws.title],"customer worksheet")
        ws=book.active
        with ZipFile(path) as archive:
            _,xml=_worksheet_part(archive,ws.title);cells=_worksheet_cells(xml)
        for coordinate,(numeric,value) in sheet.expected.items():
            cell=ws[coordinate]
            if numeric and value is not None:
                _expect(_read_number(cells,coordinate),Decimal(str(value)),coordinate)
                if cell.column == 5 and sheet.ws.title in {"INVOICE", "INVOICE & PACKING LIST"}:
                    _expect(cell.number_format, sheet.ws[coordinate].number_format, "unit price format")
            else:
                _expect(cell.value,value,coordinate)
                if cell.data_type=="f":raise RenderedBusinessConformanceError("literal became a formula")
        for row in ws:
            for cell in row:
                if cell.value is not None and cell.data_type in {"n","f"} and cell.coordinate not in sheet.expected:
                    raise RenderedBusinessConformanceError("unexpected numeric cell")
        _expect({str(m) for m in ws.merged_cells.ranges},{str(m) for m in sheet.ws.merged_cells.ranges},"layout merges")
        _expect(len(ws._images),len(sheet.ws._images),"source images")
        _expect(str(ws.print_area),str(sheet.ws.print_area),"print area")
    finally:book.close();sheet.book.close()
