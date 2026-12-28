"""Model the narrow C# format-token guard against actual synthetic XLSX raw types.
Not CLR/ClosedXML execution or a tax result. No user workbook.
"""
import re
import tempfile
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.styles.numbers import BUILTIN_FORMATS

def ambiguous(fmtid,code):
    if fmtid in (9,10,12,13,67,68,69,70):return True
    if not code:return False
    if len(code)>2048:return True
    tokens=[]; section=0;i=0
    while i<len(code):
        ch=code[i];i+=1
        if ch in '"[':
            end='"' if ch=='"' else ']'
            at=code.find(end,i)
            if at<0:return True
            i=at+1;tokens.append('|');continue
        if ch in '\\_*':
            if i==len(code):return True
            i+=1;tokens.append('|');continue
        if ch==';':
            section+=1
            if section>=4:return True
            tokens.append('|');continue
        if section==3:continue
        if ch=='%':return True
        tokens.append(ch)
    return bool(re.search(r'[0#?] */ *[0-9#?]', ''.join(tokens)))

# Builtin ID and custom expected hold decisions are explicit, not derived.
hold_formats=[BUILTIN_FORMATS[i] for i in (9,10,12,13)]+[
    "0.000%","[Red]0%;0.0","0;[Red]0.0%","0;0;0%","# ??/??","# ??/8",
    "0/16","[Blue]# ?/?","[>=100]0.00%;0.00","0.0% \"USD\"", "# ? / 32"]
normal_formats=["General","#,##0.0000",'0.00 "USD/JPY"',r'0.00 \%', '0.00 "%"',
                '0.0;[Red](0.0);0.0;@"%"',"0.00E+00","0.00;[Red](0.00);0.00","0.00*%","0.00_%"]
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
total=0
with tempfile.TemporaryDirectory() as temp:
    p=Path(temp)/"synthetic.xlsx"
    wb=Workbook();ws=wb.active
    for i, (fmt,hold) in enumerate([(f,True) for f in hold_formats]+[(f,False) for f in normal_formats],1):
        for col,value in enumerate([1000,0,123.45,18517.5,1000,0,1000,0,46028,46030,46387],1):
            c=ws.cell(i,col,value);c.number_format=fmt
    wb.save(p)
    with ZipFile(p) as z:
        st=ET.fromstring(z.read('xl/styles.xml'))
        custom={int(x.attrib['numFmtId']):x.attrib['formatCode'] for x in st.findall('m:numFmts/m:numFmt',ns)}
        xfs=st.findall('m:cellXfs/m:xf',ns)
        sh=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        codes={}
        for cell in sh.findall('.//m:c',ns):
            ref=cell.attrib['r'];row=int(re.search(r'\d+$',ref).group())
            style=int(cell.get('s','0'));fmtid=int(xfs[style].attrib['numFmtId'])
            code=custom.get(fmtid,"")
            raw=cell.find('m:v',ns).text
            assert cell.get('t')=='n',cell.attrib
            expect=row<=len(hold_formats)
            assert ambiguous(fmtid,code)==expect,(ref,fmtid,code,expect)
            total+=1
            codes.setdefault((row,fmtid,code,expect),[]).append(raw)
        for (row,fmtid,code,expected),raws in codes.items():
            print(row,fmtid,repr(code), 'HOLD' if expected else 'RETAIN', '11 numeric raw nodes:',len(raws))
    restored=load_workbook(p)
    assert restored.active.cell(1,1).value==1000 and restored.active.cell(len(hold_formats)+1,4).value==18517.5
    print("actual synthetic raw XLSX",total,"numeric styled cells;",len(hold_formats)*11,"HOLD model,",len(normal_formats)*11,"normal style model")
for code in ('0.0"broken','0.0[broken','0.0\\','0.0_','0.0*','0'*2049,'0;0;0;@"broken','0;0;0;@;0%'):
    assert ambiguous(164,code)
print("eight malformed/overlong lexical conditions HOLD")
