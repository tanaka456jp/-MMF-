"""Synthetic OOXML typed metadata model. Not ClosedXML or native C# execution.
ClosedXML 0.105.1 fixed b4ebe47bd3ecebf8480dea7422188d16b35b9d9a:
XLWorkbook_Load.cs t=e -> XLError; XLCell.GetString -> XLCellValue.ToString -> display token.
openpyxl is a second independent read of the actual worksheet XML; no private inputs.
"""
from io import BytesIO
from collections import Counter
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles.numbers import FORMAT_GENERAL

ERRORS=('#NULL!','#DIV/0!','#VALUE!','#REF!','#NAME?','#NUM!','#N/A')
IDX='銘柄一覧';TX='取引一覧（統合）';HOLD='残高明細';CHK='残高照合'
SCHEMA=[
    (IDX,3, ['銘柄コード','銘柄名（最終確認名）','台帳シート名','取引件数','期首数量（2025/1/1）','期末数量（2025/12/31）'],
        [['A','Synthetic A','A',2,10,11],['B','Synthetic B','B',0,20,20]]),
    (TX,4,['通貨','銘柄コード','銘柄名','口座区分','約定日','取引区分','買付数量','買付単価','売付数量','外貨約定額','円貨約定額','受渡日','原本の金額欄','備考','出典PDF','PDF頁'],
        [['JPY','A','Old A','一般口座','2025-01-06','買',2,100,None,None,200,'2025-01-08',None,None,'synthetic.pdf',1],
        ['JPY','A','Synthetic A','NISA',None,'お引出し',None,None,1,None,None,'2025-01-09',None,None,'synthetic.pdf',2]]),
    (HOLD,5,['基準日','銘柄コード','銘柄名','保有数量','原本数量','原本銘柄名','原本記載（参考）','出典PDF','PDF頁'],
        [['2025-12-31','B','Synthetic B',20,'20','Synthetic B',None,'synthetic.pdf',3],
        ['2025-01-01','A','Synthetic A',10,'10','Synthetic A',None,'synthetic.pdf',1],
        ['2025-01-01','B','Synthetic B',20,'20','Synthetic B',None,'synthetic.pdf',1],
        ['2025-12-31','A','Synthetic A',11,'11','Synthetic A',None,'synthetic.pdf',3]]),
    (CHK,5,['基準日','銘柄コード','前期残高','増減数量','原本期末残高'],
        [['2025-12-31','A',10,1,11],['2025-12-31','B',20,0,20]])
]
FIELDS=[(IDX,4,c) for c in (1,2,3)]+[(TX,5,c) for c in (1,2,3,4,6,13,14,15,16)]+[(HOLD,7,c) for c in (2,3,5,6,7,8,9)]+[(CHK,6,2)]
OPTIONAL={(TX,13),(TX,14),(HOLD,5),(HOLD,6),(HOLD,7)}
CODE={(IDX,1),(TX,2),(HOLD,2),(CHK,2)}
NUMERIC=[(TX,5,10),(TX,5,5)]
def make():
    wb=Workbook();wb.remove(wb.active)
    for name,head,columns,data in SCHEMA:
        ws=wb.create_sheet(name)
        for row,values in enumerate([columns,*data],head):
            for col,value in enumerate(values,1):
                ws.cell(row,col).value=value
    return wb
def roundtrip(wb, name, row,col, value, typ):
    cell=wb[name].cell(row,col);cell.value=value
    if typ=='s':cell.data_type='s'
    if typ=='n':cell.number_format=FORMAT_GENERAL
    data=BytesIO();wb.save(data)
    with ZipFile(data) as archive:
        n=wb.sheetnames.index(name)+1; tree=ET.fromstring(archive.read(f'xl/worksheets/sheet{n}.xml'))
        ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        ref=get_column_letter(col)+str(row)
        elem=tree.find(f'.//m:c[@r="{ref}"]',ns)
        if typ=='e':
            assert elem is not None and elem.attrib['t']=='e' and elem.find('m:v',ns).text==value and elem.find('m:f',ns) is None
        elif typ=='s':
            assert elem is not None and elem.attrib['t']=='inlineStr' and elem.find('m:is/m:t',ns).text==value
    data.seek(0);read=load_workbook(data,data_only=False);cell=read[name].cell(row,col)
    assert cell.data_type==typ and cell.value==value
    return read
def old_read_metadata(wb,name,row,col):
    cell=wb[name].cell(row,col)
    return '' if cell.value is None else str(cell.value).strip()
def new_read_metadata(wb,name,row,col):
    if wb[name].cell(row,col).data_type=='e':raise ValueError("typed Excel error")
    return old_read_metadata(wb,name,row,col)
def model(wb,reader):
    """Source metadata conversion and independent selected synthetic linkage/balance oracle.
    Actual product tests also cover exact guard message. This does not implement product parsing."""
    try:
        code_map={reader(wb,IDX,r,1):wb[IDX].cell(r,4).value for r in (4,5)}
        names={name:[] for name in (IDX,TX,HOLD,CHK)}
        for s,row,col in FIELDS:
            v=reader(wb,s,row,col)
            if not v and (s,col) not in OPTIONAL: return False
            if (s,col) in CODE and s!=IDX and v not in code_map:return False
            names[s].append(v)
        for s,row,col in NUMERIC:
            c=wb[s].cell(row,col)
            if c.data_type=='e':return False
        # Existing independent reconciled ledger keeps all source quantities.
        count_a=sum(reader(wb,TX,r,2)=='A' for r in (5,6))
        count_b=sum(reader(wb,TX,r,2)=='B' for r in (5,6))
        if code_map.get('A')!=count_a or code_map.get('B')!=count_b:return False
        for r in range(6,10):
            if reader(wb,HOLD,r,2) not in code_map:return False
        for r in (6,7):
            if reader(wb,CHK,r,2) not in code_map:return False
        buys=sum(wb[TX].cell(r,7).value or 0 for r in (5,6))
        sells=sum(wb[TX].cell(r,9).value or 0 for r in (5,6))
        assert 10+buys-sells==11
        return True
    except ValueError:return False
cnt=Counter()
assert model(make(),old_read_metadata) and model(make(),new_read_metadata)
for name,row,col in FIELDS:
    for er in ERRORS:
        w=roundtrip(make(),name,row,col,er,'e')
        old=model(w,old_read_metadata);new=model(w,new_read_metadata)
        assert not new
        if old:cnt['old_false_metadata_admits']+=1
        else:cnt['already_held']+=1
        assert old_read_metadata(w,name,row,col)==er
        # Compare identical spelling, but actual XML text instead of error.
        w=roundtrip(make(),name,row,col,er,'s')
        assert model(w,old_read_metadata)==model(w,new_read_metadata)
        assert new_read_metadata(w,name,row,col)==er
        cnt['literal_spellings_unchanged']+=1
for name,row,col in NUMERIC:
    for er in ERRORS:
        w=roundtrip(make(),name,row,col,er,'e')
        assert not model(w,old_read_metadata) and not model(w,new_read_metadata)
        cnt['date_number_existing_reject']+=1
w=roundtrip(make(),TX,5,16,1,'n')
assert model(w,old_read_metadata) and model(w,new_read_metadata)
cnt['numeric_page_retained']+=1
w=make();assert new_read_metadata(w,TX,5,14)==''
cnt['optional_blank_retained']+=1
print(dict(cnt))
