import re
from datetime import datetime
from io import BytesIO
from zipfile import ZipFile, ZIP_DEFLATED
from collections import Counter
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo

headers = ['RO NUM','REPAIR SITE','VENDOR','UNIT NUMBER','FOLLOW UP ENTRY',
           'FOLLOWUP DATE BASED ON ENTRY','CREATED BY']
def clean(v):
    return ' '.join(str(v or '').upper().split())

def read_report(raw):
    book = load_workbook(BytesIO(raw), data_only=True, read_only=True)
    sheets = [s for s in book if s.title.lower().startswith('orders_followup_hist_detail')]
    if len(sheets)!=1:
        raise ValueError('Selecciona la exportación original de Orders Followup Hist Detail.')
    sheet = sheets[0]
    matrix = list(sheet.values)
    book.close()
    stamp = next((x for row in matrix[:5] for x in row if isinstance(x,datetime)),None)
    cols = None
    result = []
    counts = Counter()
    state = None
    for i,row in enumerate(matrix,1):
        titles = list(map(clean,row))
        if all(k in titles for k in headers+['FOLLOW UP VALID']):
            cols = [titles.index(k) for k in headers+['FOLLOW UP VALID']]
            state = None
            continue
        if not cols:
            continue
        if 'ORDER COUNT' in titles and 'CREATED BY' in titles:
            break
        vals = [row[j] if j<len(row) else None for j in cols]
        mark = clean(vals.pop())
        if mark in ('INVALID','VALID'):
            state = mark
            if isinstance(vals[0],(int,float)) or str(vals[0]).isdigit():
                counts[state] += int(vals[0])
                continue
        if not any(v not in (None,'') for v in vals):
            continue
        if state is None or not vals[0]:
            raise ValueError(f'Revisa la fila {i}. No se identificó la orden o su grupo.')
        if isinstance(vals[5],str) and vals[5].strip():
            try:
                vals[5] = datetime.strptime(' '.join(vals[5].split()),'%m/%d/%Y %H:%M')
            except ValueError:
                pass  # Conservar la entrada original si el sistema usa otro formato.
        result.append((state,vals))
    if not result or Counter(k for k,v in result)!=counts:
        raise ValueError('No se pudo verificar el total de VALID e INVALID. Revisa que sea el reporte original de un solo corte.')
    return stamp,result

def owner(v):
    return str(v[-1] or '').strip() or '(sin responsable)'

def export(rows,separator=True):
    book=Workbook()
    sheet=book.active
    sheet.title='Orders_Followup_Hist_Detail'
    normal=Font(name='Calibri',size=11)
    red=Font(name='Calibri',size=11,color='FFFF0000')
    center=Alignment(horizontal='center')
    row_number=0
    def write(values,font):
        nonlocal row_number
        row_number+=1
        sheet.append(values)
        for cell in sheet[row_number]:
            if isinstance(cell.value,str):
                cell.data_type='s'
            if isinstance(cell.value,datetime):
                cell.number_format='m/d/yy h:mm'
            cell.font=font
            cell.alignment=center
    write(headers,normal)
    for group in ('INVALID','VALID'):
        subset=[v for k,v in rows if k==group]
        if group=='VALID' and separator and subset:
            write([len(subset)]+[None]*6,normal)
        for v in subset:
            write(v,red if group=='INVALID' else normal)
    for col,width in zip('ABCDEFG',[12.6328125,12.7265625,12.54296875,15.90625,18.81640625,35.453125,18.54296875]):
        sheet.column_dimensions[col].width=width
    sheet.freeze_panes='A4' if sheet.max_row>=4 else 'A2'
    table=Table(displayName='Table1',ref=f'A1:G{sheet.max_row}')
    table.tableStyleInfo=TableStyleInfo(name='TableStyleMedium9',showRowStripes=True,
        showFirstColumn=False,showLastColumn=False,showColumnStripes=False)
    sheet.add_table(table)
    out=BytesIO()
    book.save(out)
    return out.getvalue()

def package(rows,selected,base,separator):
    if not selected:
        raise ValueError('Selecciona al menos un responsable.')
    output=BytesIO()
    with ZipFile(output,'w',ZIP_DEFLATED) as z:
        for i,user in enumerate(selected,1):
            subset=[r for r in rows if owner(r[1])==user]
            if not subset:
                raise ValueError('No se encontraron órdenes para '+user)
            name=re.sub(r'[^a-zA-Z0-9_.-]','_',user)
            z.writestr(f'{base}_{i:02}_{name}.xlsx',export(subset,separator))
    return output.getvalue()
