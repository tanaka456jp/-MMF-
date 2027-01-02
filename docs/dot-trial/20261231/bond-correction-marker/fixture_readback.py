from pathlib import Path
from hashlib import sha1
from io import BytesIO
import ast,re,json
from datetime import date
from fractions import Fraction as Q
from openpyxl import Workbook,load_workbook
P=Path(__file__).resolve().parent
def oid(p):
 s=p.read_bytes();return sha1(b'blob '+str(len(s)).encode()+b'\0'+s).hexdigest()
F=P.parent/'mmf-31-1405-bond-a'/'BondCorrectionFixture.cs'; N=P.parent/'mmf-31-1205-root'/'NativeLedger.cs'
assert oid(F)=='182074f8abc0e7f52acd3a3e0b827ba15af92e14'
assert oid(N)=='0e69dca54e01feb8994c30fe89a52fe13a601a37'
headers={n:re.findall('"([^"]+)"',body) for n,body in re.findall(r'string\[\] (IndexColumns|TradeColumns|CheckColumns|HoldingColumns)=\[(.*?)\];',N.read_text())}
sheets=re.findall(r'Sheet\("([^"]+)",\[\s*(.*?)\]\);',F.read_text(),re.S);assert len(sheets)==4
proof=[]
for kind in ('売','償還'):
 for marker in ('clean','note','amount'):
  def val(s):
   if s.startswith('"'):return ast.literal_eval(s)
   if s=='kind':return kind
   if s.startswith('marker=='):return ('取り消し' if marker=='amount' else '') if 'amount' in s else ('キャンセル' if marker=='note' else '')
   if s.startswith('kind=='):return '' if kind=='償還' else '2025-12-15'
   raise ValueError(s)
  book=Workbook();book.remove(book.active)
  for n,x in sheets:
   w=book.create_sheet(n)
   for row in re.findall(r'\[(.*?)\]',x,re.S):
    w.append([val(s.strip()) or None for s in row.split(',')])
  raw=BytesIO();book.save(raw);raw.seek(0);b=load_workbook(raw,read_only=True)
  names=['銘柄一覧','取引一覧（統合）','残高明細','残高照合'];assert b.sheetnames==names
  tabs=[list(b[n].values) for n in names]
  for tab,key in zip(tabs,['IndexColumns','TradeColumns','HoldingColumns','CheckColumns']):
   actual=list(tab[0]);expected=headers[key]
   if key=='IndexColumns':
    assert actual[:4]==expected[:4] and actual[4:]==['期首数量（2025/1/1）','期末数量（2025/12/31）']
   else:assert actual==expected
  p,t,h,c=[x[1:] for x in tabs];assert [len(x) for x in (p,t,h,c)]==[1,2,2,1]
  old,net,new=map(int,c[0][2:]);assert old+net==new
  assert old==int(h[0][3])==int(p[0][4]) and new==int(h[1][3])==int(p[0][5])
  assert all(date.fromisoformat(h[0][0])<date.fromisoformat(r[7])<date.fromisoformat(h[1][0])==date.fromisoformat(c[0][0]) for r in t)
  assert sum(int(r[2] or 0)-int(r[4] or 0) for r in t)==net
  assert [r[5] for r in t]==['985','1000']
  assert t[0][0]=='2025-01-06' and t[0][7]=='2025-01-08' and t[1][7]=='2025-12-15'
  assert (t[1][0] is None)==(kind=='償還')
  observed=[Q(r[5]) for r in t];assert observed==[985,1000];confirmed=[Q(980),Q(1000)]
  assert confirmed!=observed and confirmed[0]==980; assert Q(1000)*150-Q(980)*150==3000
  m=any('キャンセル' in (r[9] or '') or '取り消' in (r[8] or '') for r in t);assert m==(marker!='clean')
  proof.append((kind,marker,'HOLD' if m else 'ELIGIBLE'))
  b.close()
print(json.dumps(dict(fixture=oid(F),native=oid(N),independent_six_xlsx_from_exact_fixture_literals=proof,CLR='NOT_RUN'),ensure_ascii=False,indent=2))
