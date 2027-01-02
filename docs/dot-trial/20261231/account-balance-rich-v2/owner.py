"""Independent Python/OOXML coverage; not a CLR/ClosedXML or WPF run."""
from decimal import Decimal as D
from itertools import product
from io import BytesIO
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from pathlib import Path
import xlsxwriter,json

def F(x):
    if x is None:return '—'
    value=format(x,',f');return value.rstrip('0').rstrip('.') if '.' in value else value
def parts(ext,g,s):
    a=[]
    for name,(q,fx,y,u) in zip(('一般','特定'),(g,s)):
        if ext:a+= [('s',name+' '),('f','('+F(fx)+')'),('s','\n数量'+F(q)+' /'),('y','¥'+F(y)),('s','\n'+name+'円単価 '+F(u)+'\n')]
        else:a+= [('s',name+'数量 '+F(q)+'\n'),('f','('+F(fx)+')'),('s','\n'),('y','円簿価 '+F(y)),('s','\n')]
    return a+[('s','売却取得費 —\n損益 -0.001')]
def old(ext,g,s):
    rows=[]
    for name,(q,fx,y,u) in zip(('一般','特定'),(g,s)):
        if ext:rows += [name+' '+F(q)+' / '+F(y),'外貨簿価 '+F(fx),name+'円単価 '+F(u)]
        else:rows += [name+'数量 '+F(q),'外貨簿価 '+F(fx),'円簿価 '+F(y)]
    return '\n'.join(rows+['売却取得費 —','損益 -0.001'])
def h(t):
    # 27 width, 11pt, C# TextHeight.
    cap=int(27*.72*10/11)
    return max(76,16*sum(max(1,(sum(1 if ord(c)<=127 else 2 for c in line)+cap-1)//cap) for line in t.split('\n'))+10)
fixtures=[
    (D(0),D(0),D(0),None),
    (D(1000),D(1),D(100000),D(100)),
    (D(12345678),D(1),D(123456780000),D(10000)),
    (D(2000),D(2000),D(200000),D(100)),
    (D('1.1234567890123456789012345678'),D('0.0000000000000000000000000001'),D('12345678.123456789012345678901'),D(9)),
    (D('12345678901234567'),D('1234567.1234567890123456789'),D(0),D(0))
]
wide=[D(10)**d-1 for d in (1,3,4,5,6,8,12,15,18,24,28)]
cases=0
# Arbitrary independent digit widths, including values that cannot fit A4;
# compare only conservative height and rejection (not financial validity).
for q,f,y in product(wide,repeat=3):
    for ext in (False,True):
        g=(q,f,y,D('0.1234567890123456789'));s=(y,q,f,None)
        actual=''.join(v for _,v in parts(ext,g,s))
        before=h(old(ext,g,s));after=h(actual);assert after<=before
        assert max(before,after)==before
        cases+=1
assert h(old(True,fixtures[2],fixtures[1]))==h(''.join(t for _,t in parts(True,fixtures[2],fixtures[1])))==170
book=BytesIO(); w=xlsxwriter.Workbook(book,{'in_memory':True});sheet=w.add_worksheet('s');defs={key:w.add_format({'font_size':size,'bold':bold}) for key,size,bold in [('s',11,False),('f',8,False),('y',11,True)]}
expected=[]
for ext,g,s in product((False,True),fixtures,fixtures):
    p=parts(ext,g,s);idx=len(expected);expected.append(p)
    sheet.write_string(idx,0,'r'+str(idx));sheet.write_rich_string(idx,1,*[item for role,text in p for item in (defs[role],text)])
w.close()
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
with ZipFile(BytesIO(book.getvalue())) as z:
    rows=ET.fromstring(z.read('xl/worksheets/sheet1.xml')).findall('.//m:sheetData/m:row',ns)
    ss=ET.fromstring(z.read('xl/sharedStrings.xml')).findall('m:si',ns)
    assert len(rows)==len(expected)
    for idx,(r,parts_) in enumerate(zip(rows,expected)):
        c=r.findall('m:c',ns);assert len(c)==2 and c[1].get('r')=='B'+str(idx+1)
        runs=ss[int(c[1].find('m:v',ns).text)].findall('m:r',ns);assert len(runs)==len(parts_)
        for x,(role,t) in zip(runs,parts_):
            assert x.find('m:t',ns).text==t and x.find('m:rPr/m:sz',ns).get('val')==('8' if role=='f' else '11')
            assert (x.find('m:rPr/m:b',ns) is not None)==(role=='y')
src=Path(__file__).resolve().parent
rs=(src/'ReferenceReports.cs').read_text();prt=(src/'ReportPrint.cs').read_text();bc=(src/'ReportBalanceCell.cs').read_text()
assert rs.count('new ReportBalanceCell(result.Key.Currency,x.General,x.Specific,x.SaleCost,x.Gain,')==2
assert rs.count('var height=Math.Max(previousHeight,row.Select(')==2 and rs.count('if(balance!=null)balances.Add(pending.Count,balance);')==2
assert 'balance.WriteExcel(ws.Cell(r+6,3))' in rs and 'foreach(var (text,role) in balance.Parts())' in prt
assert '"\\n数量"+N(a.Quantity)+" /"' in bc
print(json.dumps({'widthCases':cases,'counterexamplePriorCandidate':'170->186 rejected; revised 170->170', 'realSurrogateOOXMLRows':len(expected),'accountBlocks':len(expected)*2,'equalsOriginalPackingHeight':True,'nativeCLR_WPF_Excel_PDF':'NOT_RUN'},indent=2))
