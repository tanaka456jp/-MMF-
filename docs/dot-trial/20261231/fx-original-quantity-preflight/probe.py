"""Synthetic worksheet gate probe, not execution of C#, ClosedXML or Windows.
Creates miniature amount-evidence books in memory. No original source/user data."""
from datetime import date,datetime
from decimal import Decimal
from io import BytesIO
from hashlib import sha256
from collections import Counter
from pathlib import Path
from openpyxl import Workbook,load_workbook
import json
D=lambda n:Decimal(str(n))
counts=Counter()
for product,unit in [('equity',1),('bond',100)]:
 for shape in ('unchanged','increase','decrease','zero-close','fractional'):
  start,end={'unchanged':(7,7),'increase':(7,10),'decrease':(7,3),'zero-close':(7,0),'fractional':(7.25,9.75)}[shape]
  start,end=(D(z)*unit for z in (start,end))
  day=date(2026,6,30)
  def row(code,dt,b,d,e,rb=None,rd=None,re=None):
   return [code,dt,b,d,e,b if rb is None else rb,d if rd is None else rd,e if re is None else re]
  sel=row('X',day,start,end-start,end)
  peer=row('PEER',day,start,end-start,end)
  cases={'right':[sel],'right+peer':[peer,sel],'right-last':[peer,peer,sel],
   'absent':[],'peer-only':[peer],'duplicate':[sel,sel],'other-day':[row('X',date(2026,6,29),start,end-start,end)],
   'wrong-ends':[row('X',day,start+1,end-start,end+1)],'wrong-delta':[row('X',day,start,end+1-start,end+1)],
   'bad-report':[row('X',day,start,end-start,end,rd=end-start+1)],'bad-peer':[sel,row('PEER',day,start,end-start,end,rb=start+1)]}
  for how,rows in cases.items():
   wb=Workbook();ct=wb.active;ct.title='cutoffs'
   for dt,quantity in [(date(2026,1,1),start),(day,end)]:
    ct.append([dt,quantity/4,quantity-quantity/4])
   ws=wb.create_sheet('checks');ws.append(['code','date','prior','delta','closing','report_prior','report_delta','report_closing'])
   for r in rows:ws.append(r)
   bio=BytesIO();wb.save(bio);wb.close()
   raw=bio.getvalue();digest=sha256(raw).digest()
   parsed=load_workbook(BytesIO(raw),read_only=True,data_only=True)
   c=[(a.date(),D(b)+D(e)) for a,b,e in parsed['cutoffs'].values]
   data=[(k,dt.date(),*(D(v) for v in nums)) for k,dt,*nums in list(parsed['checks'].values)[1:]]
   parsed.close();assert sha256(bio.getvalue()).digest()==digest
   allmatch=all(b+d==e and (b,d,e)==(rb,rd,re) for k,dt,b,d,e,rb,rd,re in data)
   chosen=[r for r in data if r[0]=='X']
   new=allmatch and len(chosen)==1 and chosen[0][1:5]==(c[1][0],c[0][1],c[1][1]-c[0][1],c[1][1])
   assert new==(how in ['right','right+peer','right-last'])
   counts['xlsx']+=1
   for route,n,old in [('single',2,bool(data) and allmatch),('multiple',3,allmatch)]:
    for slot in range(n): # exactly one altered source, all sibling intervals independently valid
     before=[True]*n;after=[True]*n
     before[slot]=old;after[slot]=new
     assert all(after)==(how.startswith('right'))
     counts[route+'_'+('normal' if all(after) else 'old_false_ready' if all(before) else 'held')]+=1
print(json.dumps(counts,sort_keys=True))
