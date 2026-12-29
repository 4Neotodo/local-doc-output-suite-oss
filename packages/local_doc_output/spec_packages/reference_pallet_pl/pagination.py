"""Protect vertically merged invoice prices with XML-only manual page breaks.

The fixed templates use explicit row heights and fit-to-width printing.  Estimate
that geometry conservatively; never re-save numbers through a spreadsheet model.
Final release still requires rendered visual verification.
"""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from xml.etree import ElementTree as ET
import posixpath, re

from local_doc_output.phase_b.workspaces import replace_file

TAG='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
REL='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'


def _col(text):
    value=0
    for ch in text: value=value*26+ord(ch)-64
    return value


def protect_invoice_prices(path):
    path=Path(path)
    with ZipFile(path) as z: entries={i.filename:(i,z.read(i.filename)) for i in z.infolist()}
    book=ET.fromstring(entries['xl/workbook.xml'][1])
    rels={n.get('Id'):n.get('Target') for n in ET.fromstring(entries['xl/_rels/workbook.xml.rels'][1])}
    shared=[]
    if 'xl/sharedStrings.xml' in entries:
        shared=[''.join(n.itertext()) for n in ET.fromstring(entries['xl/sharedStrings.xml'][1])]
    changes=[]
    for index,sheet in enumerate(book.findall(TAG+'sheets/'+TAG+'sheet')):
        # E901 is one combined business sheet with its own print design.
        if sheet.get('name','').strip().upper()!='INVOICE': continue
        target=rels[sheet.get(REL)]
        name=target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
        root=ET.fromstring(entries[name][1])
        defined={n.get('name'):n.text or '' for n in book.findall(TAG+'definedNames/'+TAG+'definedName') if n.get('localSheetId')==str(index)}
        area=re.search(r'\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)',defined.get('_xlnm.Print_Area',''))
        setup=root.find(TAG+'pageSetup'); margins=root.find(TAG+'pageMargins')
        if area is None or setup is None or margins is None or int(setup.get('fitToHeight','0'))>0: continue
        first_col,start,last_col,end=area.groups(); start,end=int(start),int(end)
        rows={int(n.get('r')):n for n in root.findall(TAG+'sheetData/'+TAG+'row')}
        cells={n.get('r'):n for row in rows.values() for n in row.findall(TAG+'c')}
        def text(c):
            if c is None:return ''
            v=c.find(TAG+'v')
            if c.get('t')=='s' and v is not None:return shared[int(v.text)]
            inline=c.find(TAG+'is')
            return ''.join(inline.itertext()) if inline is not None else ''
        price_cols={re.match(r'[A-Z]+',addr).group() for addr,c in cells.items() if re.search(r'unit\s*price|^amount',text(c).strip(),re.I)}
        groups=set(); headings=set()
        for merge in root.findall(TAG+'mergeCells/'+TAG+'mergeCell'):
            match=re.fullmatch(r'([A-Z]+)(\d+):([A-Z]+)(\d+)',merge.get('ref',''))
            if not match:continue
            c1,r1,c2,r2=match.groups(); r1,r2=int(r1),int(r2)
            cell=cells.get(c1+str(r1))
            if r1==r2 and c1!=c2 and text(cell):headings.add(r1)
            if r1<r2 and c1==c2 and c1 in price_cols and cell is not None and cell.get('t','n')=='n' and cell.find(TAG+'v') is not None:
                groups.add((r1,r2))
        if not groups:continue
        blocks=[]
        for lo,hi in sorted(groups):
            # Include adjacent description/PO heading rows, never another item row.
            while lo-1 in headings and lo>start:lo-=1
            if blocks and lo<=blocks[-1][1]:blocks[-1]=(blocks[-1][0],max(hi,blocks[-1][1]))
            else:blocks.append((lo,hi))
        fmt=root.find(TAG+'sheetFormatPr')
        default=float(fmt.get('defaultRowHeight','15')) if fmt is not None else 15
        def height(row):
            n=rows.get(row)
            return 0 if n is not None and n.get('hidden')=='1' else float(n.get('ht',default)) if n is not None else default
        # Excel character widths use a 7px digit plus 5px padding at 96dpi.
        widths={c:13 for c in range(_col(first_col),_col(last_col)+1)}
        for col in root.findall(TAG+'cols/'+TAG+'col'):
            for c in widths:
                if int(col.get('min'))<=c<=int(col.get('max')):widths[c]=0 if col.get('hidden')=='1' else float(col.get('width','13'))
        paper={'9':(595.28,841.89),'8':(841.89,1190.55),'1':(612,792)}.get(setup.get('paperSize'))
        if paper is None:continue
        page_w,page_h=paper if setup.get('orientation')!='landscape' else paper[::-1]
        width=sum((7*w+5)*.75 for w in widths.values() if w)
        usable_w=page_w-72*(float(margins.get('left','0'))+float(margins.get('right','0')))
        scale=min(1,usable_w/width) if setup.get('fitToWidth')=='1' else float(setup.get('scale','100'))/100
        capacity=(page_h-72*(float(margins.get('top','0'))+float(margins.get('bottom','0'))))/scale*.995
        repeat=re.search(r'\$(\d+):\$(\d+)',defined.get('_xlnm.Print_Titles',''))
        repeated=sum(height(r) for r in range(int(repeat[1]),int(repeat[2])+1)) if repeat else 0
        breaks=root.find(TAG+'rowBreaks')
        existing={int(n.get('id')) for n in breaks} if breaks is not None else set()
        added=set(); used=0; protected=dict(blocks)
        for row in range(start,end+1):
            if row-1 in existing:used=repeated
            if row in protected:
                size=sum(height(r) for r in range(row,protected[row]+1))
                if size<=capacity-repeated and used+size>capacity and row>start:
                    added.add(row-1);used=repeated
            if used+height(row)>capacity:used=repeated
            used+=height(row)
        added-=existing
        if not added:continue
        if breaks is None:
            breaks=ET.Element(TAG+'rowBreaks')
            later={'colBreaks','customProperties','cellWatches','ignoredErrors','smartTags','drawing','legacyDrawing','legacyDrawingHF','picture','oleObjects','controls','webPublishItems','tableParts','extLst'}
            at=next((i for i,n in enumerate(root) if n.tag.removeprefix(TAG) in later),len(root));root.insert(at,breaks)
        for row in sorted(added):ET.SubElement(breaks,TAG+'brk',id=str(row),min='0',max='16383',man='1')
        breaks[:]=sorted(breaks,key=lambda n:int(n.get('id')))
        breaks.set('count',str(len(breaks)));breaks.set('manualBreakCount',str(sum(n.get('man')=='1' for n in breaks)))
        entries[name]=(entries[name][0],ET.tostring(root,encoding='utf-8',xml_declaration=True))
        changes.append({'sheet':sheet.get('name'),'break_after_rows':sorted(added)})
    if changes:
        temporary=path.with_suffix('.marking')
        try:
            with ZipFile(temporary,'w',ZIP_DEFLATED) as z:
                for info,raw in entries.values():z.writestr(info,raw)
            replace_file(temporary,path)
        finally:
            if temporary.exists():temporary.unlink()
    return changes
