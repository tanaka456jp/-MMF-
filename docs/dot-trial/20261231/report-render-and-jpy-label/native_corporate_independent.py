"""Read exact candidate fixture literals, serialize into/reopen six in-memory four-sheet OOXML samples. Independent read/validation; not CLR."""
from pathlib import Path
from hashlib import sha1
from io import BytesIO
from dataclasses import dataclass
import re,ast,json
from datetime import date
from openpyxl import Workbook,load_workbook
P=Path(__file__).resolve().parent
def blob(p):
 s=p.read_bytes();return sha1(b'blob '+str(len(s)).encode()+b'\0'+s).hexdigest()
F=P.parent/'mmf-31-1405-corporate-a'/'CorporateCorrectionFixture.cs';N=P.parent/'mmf-31-1205-root'/'NativeLedger.cs'
assert blob(F)=='858fdbc1b1fea765b295284c2b56902035403ffa'
assert blob(N)=='0e69dca54e01feb8994c30fe89a52fe13a601a37'
headers={n:re.findall('"([^"]+)"',body) for n,body in re.findall(r'string\[\] (IndexColumns|TradeColumns|CheckColumns|HoldingColumns)=\[(.*?)\];',N.read_text())}
sheets=re.findall(r'Sheet\("([^"]+)",\[\s*(.*?)\]\);',F.read_text(),re.S);assert len(sheets)==4
proof=[]
for up in (True,False):
 for field in ('clean','note','amount'):
  title='株式分割' if up else '株式併合';closing='240' if up else '60'; delta='120' if up else '-60'
  def val(s):
   if s.startswith('"'):return ast.literal_eval(s)
   if s.startswith('up?'):
    a,b=s[3:].split(':');return val(a if up else b)
   if s.startswith('markerField=='):return '訂正' if field=='amount' else ''
   if s.startswith('title+'):return title+('取消' if field=='note' else '')
   return {'title':title,'closing':closing,'delta':delta}[s]
  book=Workbook();book.remove(book.active)
  for name,rows in sheets:
   ws=book.create_sheet(name)
   for row in re.findall(r'\[(.*?)\]',rows,re.S):
    values=[val(cell.strip()) for cell in row.split(',')];ws.append([v or None for v in values])
  raw=BytesIO();book.save(raw);raw.seek(0);re=__import__('re');b=load_workbook(raw,read_only=True)
  names=['銘柄一覧','取引一覧（統合）','残高明細','残高照合'];assert b.sheetnames==names
  tabs=[list(b[n].values) for n in names]
  p,t,h,c=[x[1:] for x in tabs]
  for tab,k in zip(tabs,['IndexColumns','TradeColumns','HoldingColumns','CheckColumns']):
   actual=list(tab[0]);expected=headers[k]
   if k=='IndexColumns':
    assert actual[4:]==['期首数量（2025/6/30）','期末数量（2025/7/2）'];assert expected[:4]==actual[:4]
   else:assert actual==expected,(actual,expected)
  assert list(map(len,[p,t,h,c]))==[1,2,2,1]
  old,net,new=map(int,c[0][2:]);assert old+net==new
  assert old==int(h[0][3])==int(p[0][4]) and new==int(h[1][3])==int(p[0][5])
  T=date.fromisoformat('2025-07-01');assert all(date.fromisoformat(r[7])==T and r[12]=='X' and r[15]=='JPY' for r in t)
  assert date.fromisoformat(h[0][0])<T<date.fromisoformat(h[1][0])==date.fromisoformat(c[0][0])
  assert sum(int(r[2] or 0)-int(r[4] or 0) for r in t)==net
  for r in t:
   pre={'一般口座':20,'特定口座':100}[r[14]]
   post=pre+int(r[2] or 0)-int(r[4] or 0)
   assert pre*(2 if up else 1)==post*(1 if up else 2)
  m=any('取消' in (r[9] or '') or '訂正' in (r[8] or '') for r in t)
  assert m==(field!='clean')
  proof.append(('split' if up else 'consolidation',field,'HOLD' if m else 'ELIGIBLE'))
  b.close()
print(json.dumps(dict(fixture=blob(F),native=blob(N),independent_xlsx_readback=proof,CLR='NOT_RUN'),ensure_ascii=False,indent=2))
