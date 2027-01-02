from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from tempfile import TemporaryDirectory
import openpyxl, re
from decimal import Decimal
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
formats=[('General',True),('0.00',True),('#,##0.00',True),('0%',False),('0.00%',False),('# ?/?',False),('# ??/??',False),('0"%"',True),('0\\%',True),('0;[Red]-0;0;@"%"',True),('0 0/16',False)]
with TemporaryDirectory() as tmp:
 p=Path(tmp)/'native-synthetic.xlsx'
 book=openpyxl.Workbook();sheet=book.active; sheet.title='取引一覧（統合）'
 manifest={}
 for col,(fmt,good) in enumerate(formats,1):
    for row,raw,kind in [(1,1,'qty'),(2,123.45,'amount'),(3,45664,'day'),(4,1e-100,'tiny')]:
        cell=sheet.cell(row,col,raw);cell.number_format=fmt
        manifest[cell.coordinate]=(raw,kind,good,fmt)
 book.save(p)
 with ZipFile(p) as z:
    styles=ET.fromstring(z.read('xl/styles.xml'))
    xfs=list(styles.find('m:cellXfs',ns))
    customs={int(x.attrib['numFmtId']):x.attrib['formatCode'] for x in styles.findall('m:numFmts/m:numFmt',ns)}
    sheetxml=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
    counters={'ordinary_accepted':0,'ambiguous_styles':0,'tiny_to_zero':0}
    for c in sheetxml.findall('.//m:c',ns):
        raw,kind,good,fmt=manifest[c.attrib['r']]
        assert c.attrib.get('t','n')=='n' and Decimal(c.findtext('m:v',namespaces=ns))==Decimal(str(raw))
        fmtid=int(xfs[int(c.attrib.get('s',0))].attrib['numFmtId'])
        if fmtid>=164: assert customs[fmtid]==fmt
        if not good: counters['ambiguous_styles']+=1
        elif kind=='tiny': counters['tiny_to_zero']+=1
        else: counters['ordinary_accepted']+=1
    assert counters=={'ordinary_accepted':18,'ambiguous_styles':20,'tiny_to_zero':6},counters
 print('actual XLSX raw numeric cells',len(manifest),counters)
 print('Cells are actual OOXML; veto expectations are a source model, not ClosedXML/CLR execution.')
