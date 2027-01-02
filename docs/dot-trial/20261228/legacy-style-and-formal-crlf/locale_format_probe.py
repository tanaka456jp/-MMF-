"""Actual synthetic stylesheet built-in IDs 67–70, no real spreadsheet."""
from openpyxl import Workbook
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from format_boundary_probe import ambiguous
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
with TemporaryDirectory() as tmp:
    p=Path(tmp)/'base.xlsx';q=Path(tmp)/'thai.xlsx'
    w=Workbook();s=w.active
    for i,c in enumerate(('0.0000001','0.0000002','0.0000003','0.0000004'),1):
        for j in range(1,12):
            s.cell(i,j,1000 if j<9 else 46028).number_format=c
    w.save(p)
    with ZipFile(p) as z,ZipFile(q,'w') as out:
        st=ET.fromstring(z.read('xl/styles.xml'))
        cfm=st.findall('m:numFmts/m:numFmt',ns)
        mp={int(x.get('numFmtId')):67+i for i,x in enumerate(cfm)}
        assert set(mp.values())==set(range(67,71))
        for x in st.findall('m:cellXfs/m:xf',ns):
            orig=int(x.get('numFmtId'))
            if orig in mp:x.set('numFmtId',str(mp[orig]))
        for name in z.namelist():
            out.writestr(name,ET.tostring(st,encoding='utf-8') if name=='xl/styles.xml' else z.read(name))
    with ZipFile(q) as z:
        xfs=ET.fromstring(z.read('xl/styles.xml')).findall('m:cellXfs/m:xf',ns)
        cells=ET.fromstring(z.read('xl/worksheets/sheet1.xml')).findall('.//m:c',ns)
        assert len(cells)==44
        for cell in cells:
            style=int(cell.get('s'));fmtid=int(xfs[style].get('numFmtId'))
            assert 67<=fmtid<=70 and cell.get('t')=='n' and ambiguous(fmtid,'')
        print('localized OOXML built-in 67-70: 44 actual raw numeric nodes; model HOLD, CLR not executed')
