from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from xml.etree import ElementTree as E
from openpyxl.utils.cell import range_boundaries
import xlsxwriter
ns={'x':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
def has_format(k):
    return k in ('0%','# ?/?','0.0%')
with TemporaryDirectory() as td:
    p=Path(td)/'synthetic.xlsx';wb=xlsxwriter.Workbook(p)
    ws=wb.add_worksheet('Source');other=wb.add_worksheet('Other')
    for sh in (ws,other):
      for row in range(4,12):
       for col in range(7):sh.write_number(row,col,0.25 if row%2 else 1.5)
    opts=lambda fmt,**extra:dict(type='cell',criteria='>',value=0,format=wb.add_format({'num_format':fmt}),**extra)
    ws.conditional_format('A5:A6',opts('0%'))
    ws.conditional_format('C5:C6',opts('# ?/?',multi_range='C5:C6 E8:F9'))
    ws.conditional_format('D5:D10',opts('0" unit"'))
    ws.conditional_format('A10:B12',dict(type='cell',criteria='<',value=0,format=wb.add_format({'bold':True})))
    ws.conditional_format('E8:E9',opts('0.00'))  # overlapping harmless cannot certify a competing rule
    other.conditional_format('A5:G12',opts('0.0%'))
    wb.close()
    with ZipFile(p) as z:
      dxf=E.fromstring(z.read('xl/styles.xml')).find('x:dxfs',ns)
      fmt=[x.find('x:numFmt',ns).get('formatCode') if x.find('x:numFmt',ns) is not None else None for x in dxf]
      counts={}
      for n,sh in enumerate(('Source','Other'),1):
       root=E.fromstring(z.read(f'xl/worksheets/sheet{n}.xml'))
       covered=set()
       for cf in root.findall('x:conditionalFormatting',ns):
        if not any(has_format(fmt[int(r.get('dxfId'))]) for r in cf.findall('x:cfRule',ns) if r.get('dxfId') is not None):continue
        for s in cf.get('sqref').split():
         l,t,r,b=range_boundaries(s)
         covered.update((row,col) for row in range(t,b+1) for col in range(l,r+1))
       expected=({(r,1) for r in (5,6)}|{(r,3) for r in (5,6)}|{(r,c) for r in (8,9) for c in (5,6)}) if n==1 else {(r,c) for r in range(5,13) for c in range(1,8)}
       assert covered==expected,(sh,covered,expected)
       counts[sh]=(len(covered),56-len(covered))
    print('Actual XLSX OOXML scope model:',counts,'not CLR/native format evaluation')
