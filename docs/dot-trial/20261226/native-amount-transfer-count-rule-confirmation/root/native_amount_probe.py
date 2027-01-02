"""Source-bound model, not ClosedXML/CLR execution; synthetic XLSX only."""
from decimal import Decimal
from datetime import datetime,time,timedelta
from tempfile import TemporaryDirectory
from pathlib import Path
import json, re, openpyxl, zipfile, xml.etree.ElementTree as ET
ROOT=Path(__file__).parent
source=(ROOT/'final/desktop/Mmf.Core/NativeLedger.cs').read_text()
assert 'cell.DataType==XLDataType.Text' in source and 'Need(cell.DataType==XLDataType.Number,message)' in source
assert 'AcceptancePresentation.ParseExact(text)' in source
maxd=Decimal('79228162514264337593543950335')
group=re.compile(r'[+-]?[0-9]{1,3}(?:,[0-9]{3})+(?:\.[0-9]+)?\Z')
bare=re.compile(r'[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)\Z')
def model(kind,x):
    if kind=='blank':return None
    if kind=='n':return str(Decimal(str(x)))  # exact Excel-double conversion NOT modeled
    if kind!='s':return 'HOLD'
    s=x.strip()
    if ',' in s:
        if not group.fullmatch(s):return 'HOLD'
        s=s.replace(',','')
    if len(s)>50 or not bare.fullmatch(s):return 'HOLD'
    v=Decimal(s);exp=v.as_tuple().exponent
    digits=list(v.as_tuple().digits)
    while digits and digits[-1]==0 and exp<0:digits.pop();exp+=1
    if exp<-28 or v.copy_abs()>maxd:return 'HOLD'
    if exp<0 and int(''.join(map(str,digits)) or '0')>int(maxd):return 'HOLD'
    return str(v)
cases=[('b',True,'HOLD'),('b',False,'HOLD'),('d',datetime(2025,1,1),'HOLD'),
       ('d',time(12,30),'HOLD'),('d',timedelta(hours=12),'HOLD')]
cases += [('s',s,'HOLD') for s in ('2025/1/1','12:30','1/2','10%','1,2','1,,000','1,000,','1E3','(100)','¥100','NA','1.00000000000000000000000000001','0.00000000000000000000000000001','79228162514264337593543950336')]
cases += [('s',s,str(Decimal(s.replace(',','').strip()))) for s in ('0','-0.25','1,234.50',' -12,345.67 ','1234567890123456.78','0.0000000000000000000000000001','79228162514264337593543950335','+.5','3.','0001.00')]
cases += [('n',0,'0'),('n',123.45,'123.45'),('blank',None,None)]
out=[]
with TemporaryDirectory() as td:
    path=Path(td)/'synthetic.xlsx';w=openpyxl.Workbook();ws=w.active
    for i,(kind,value,_) in enumerate(cases,1):ws.cell(i,1,value)
    w.save(path);w.close();b=openpyxl.load_workbook(path,data_only=True)
    for i,(kind,value,expected) in enumerate(cases,1):
        cell=b.active.cell(i,1)
        k='blank' if cell.value is None else cell.data_type
        assert k==kind,(i,k,kind)
        got=model(kind,cell.value)
        assert got==expected,(i,got,expected)
        out.append({'i':i,'type':kind,'result':'HOLD' if got=='HOLD' else 'BLANK' if got is None else 'EXACT_OR_NUMERIC_MODEL'})
    b.close()
print(json.dumps({'scope':'openpyxl actual synthetic XLSX type readback + source-bound strict text/typed gate model only','cases':len(out),'hold':sum(x['result']=='HOLD' for x in out),'raw_number_double_conversion':'NOT_TESTED','csharp':'NOT_RUN','rows':out},indent=2))
