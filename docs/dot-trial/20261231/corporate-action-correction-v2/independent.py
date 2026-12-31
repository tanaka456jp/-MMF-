"""D-owned independent synthetic OOXML readback and quantity/cost oracle.
No product/library execution. Writes only synthetic material to this directory.
Each case is a separate group of original XML row numbers in the same real .xlsx.
"""
from collections import Counter
from datetime import datetime,timedelta
from pathlib import Path
from fractions import Fraction as Q
from itertools import product
import hashlib,json,zipfile
from openpyxl import Workbook,load_workbook
from xml.etree import ElementTree as ET
from dataclasses import dataclass, replace
H=Path(__file__).resolve().parent
C=H.parent/'mmf-31-1405-corporate-a'/'CorporateActionReview.cs'
def blob(path):
 s=path.read_bytes();return hashlib.sha1(b'blob '+str(len(s)).encode()+b'\0'+s).hexdigest()
assert blob(C)=='6acc5819a4be08ca0ff80a4db65cfdb7d651dd27'
assert blob(C.with_name('CorporateActionReview.base.cs'))=='b89bd7cb1101608c92d9d125eec479193f5315b5'
T=H.parent/'mmf-31-1312-ordinary-a'/'TransferReview.cs'
assert blob(T)=='dd262b7009faa546cd311c9d497e7de70a007370'
src=C.read_text(); assert src.count('p.Rows')==1 and 'ids.All(id=>source.Count(t=>t.Row==id)==1)' in src
assert 'TransferReviewService.CorrectionMarker(t)' in src and 'SupportedCurrencies.Contains(t.Currency,StringComparer.Ordinal)' in src
S=H.parent/'mmf-31-1105-page-a'/'SpecialCalculation.cs'
assert 'updated=before with {Quantity=after}' in S.read_text()
M=('取消','取り消','訂正','キャンセル')
assert all('"'+w+'"' in T.read_text() for w in M)
day=datetime(2025,9,16)
def d(n):return None if n is None else day+timedelta(days=n)
cols=('約定日','取引区分','買付数量','買付単価','売付数量','外貨約定額','円貨約定額','受渡日','原本の金額欄','備考','出典PDF','PDF頁','銘柄コード','銘柄名','口座区分','通貨')
# actual filename is synthetic not real source.
@dataclass
class Leg:
 start:object=None;kind:str='お預り';buy:object=None;unit:object=None;sell:object=None;fc:object=None;yc:object=None;end:object=day;orig:str='';note:str='';source:str='synthetic-only.pdf';page:str='2';code:str='';name:str='Synthetic';acct:str='一般口座';ccy:str='JPY'
def ret(r):return tuple(vars(r).values())
def clean(v):return '' if v is None else v
def model(rows,target,dir,params,ver):
 # Only independently replicated conditions that vary in our tests, no tax calculation.
 selected=rows[:2]; candidate=rows[2:]; n,den,ga,sa,proof=params
 if not proof or len(proof)>500 or n<=0 or den<=0 or min(n,den)<1 or n==den:return False
 step=Q(n,den); old=(Q(48),Q(120)); after=(Q(ga),Q(sa)); costs=((Q(7321),Q(7321)),(Q(13851),Q(13851)))
 for i,r in enumerate(selected):
  text=clean(r.note)+'|'+clean(r.orig); allowed=('分割' if step>1 else '併合');other=('併合' if step>1 else '分割')
  if allowed not in text or other in text or r.end!=day or r.start not in (None,day) or r.ccy!='JPY' or r.yc!=None or r.fc!=None or not r.page or not r.source:return False
  if r.kind=='お預り' and (r.buy or 0)>0 and (r.sell or 0)==0:delta=Q(r.buy)
  elif r.kind=='お引出し' and (r.sell or 0)>0 and (r.buy or 0)==0:delta=-Q(r.sell)
  else:return False
  if old[i]+delta!=after[i] or old[i]*step!=after[i]: return False
  # independently check identical pre/post bases, no fresh valuation or implied profit.
  if after[i]*(costs[i][1]/after[i])!=costs[i][1] or old[i]*(costs[i][1]/old[i])!=costs[i][1]:return False
 for r in rows:
  if r.code!=target:continue
  marked=any(m in clean(r.orig) or m in clean(r.note) for m in M)
  if not marked or ver=='old':continue
  # Inputs in this matrix only use USD as recognized foreign currency; values absent from recognized list never prove exclusion.
  qualifies=r.ccy in ('JPY','',None,' ') if ver=='v1' else r.ccy!='USD'
  a,b=r.start,r.end
  if qualifies and (b is None or b==day or a==day or (a is not None and (a>b or a<day<b))):return False
 for r in candidate:
  if r.code!=target:continue
  if r.start==day or r.end==day or (r.start is not None and r.end is not None and r.start<=day<=r.end):return False
 return True

# day 0 is corporate effective date. Manifest defines the independent verdict for each date case:
# can a different-currency row still overlap (existing all-currency rule)? Is timing ambiguous even without ordinary overlap?
calendar={'same':(None,0,True,True),'trade_day':(0,1,True,True),'spans':(-1,1,True,True),
          'before':(-3,-1,False,False),'after':(1,3,False,False),'postingonlyprior':(None,-1,False,False),
          'date_unavailable':(None,None,False,True),'no_settle_prior':(-2,None,False,True),'no_settle_after':(2,None,False,True),
          'reversed_prev':(-1,-3,False,True),'reversed_future':(3,1,False,True),'reversed_spans':(1,-1,False,True)}
book=Workbook(write_only=True);w=book.create_sheet('取引一覧（統合）');w.append(cols)
manifest=[]
def add(direction,kind,casespec,alter,expected,old=None,v1=None):
 target=f'SYN{len(manifest):05}'
 sc='分割' if direction=='split' else '併合'
 opening=[48,120]; ratio=(2,1) if direction=='split' else (1,2)
 q=[int(Q(x)*Q(*ratio)) for x in opening];params=[*ratio,*q,'signed-ratio-original-reference']
 rows=[]
 for i,acct in enumerate(('一般口座','特定口座')):
  diff=q[i]-opening[i]
  rows.append(Leg(code=target,acct=acct,buy=max(diff,0) or None,sell=max(-diff,0) or None,
      kind='お預り' if diff>0 else 'お引出し',note='株式'+sc))
 alter(rows,params,target)
 for r in rows:w.append(ret(r))
 manifest.append((len(rows),target,direction,tuple(params),kind,casespec,expected,old,v1))
for direction in ('split','merge'):
 for word,field,pos in product(M,('note','orig'),(0,1)):
  def change(rows,p,t,word=word,field=field,pos=pos):
   r=rows[pos];setattr(r,field,getattr(r,field)+' / '+word)
  add(direction,'direct',f'{word}:{field}:{pos}',change,False,True,False)
 for word,field,ccy,code,key in product(M,('note','orig'),('JPY','USD','不明','JYP','', 'usd'),('same','other'),calendar):
  a,b,orderH,uncertain=calendar[key]
  def change(rows,p,t,word=word,field=field,ccy=ccy,code=code,a=a,b=b):
   s=Leg(start=d(a),end=d(b),kind='買',buy=1,yc=140,code=t if code=='same' else 'OTHER'+t,ccy=ccy);setattr(s,field,'伝票'+word);rows.append(s)
  old=not(code=='same' and orderH)
  new=not(code=='same' and (orderH or (uncertain and ccy!='USD')))
  v1=not(code=='same' and (orderH or (uncertain and ccy in ('JPY',''))))
  add(direction,'companion',f'{word}:{field}:{ccy}:{code}:{key}',change,new,old,v1)
 # independent core controls, including syntactically plausible quantity ratio but absent evidence.
 for label,fn,expect in [
   ('normal',lambda r,p,t:None,True), ('cash',lambda r,p,t:setattr(r[0],'yc',1),False),
   ('other_direction',lambda r,p,t:setattr(r[1],'orig','分割/併合'),False),('source_missing',lambda r,p,t:setattr(r[0],'page',''),False),
   ('ratio_changed',lambda r,p,t:p.__setitem__(0,3),False),('ratio_absent',lambda r,p,t:p.__setitem__(4,''),False),
   ('per_account_changed',lambda r,p,t:(p.__setitem__(2,p[2]+1),p.__setitem__(3,p[3]-1)),False),
   ('amount_only',lambda r,p,t:[(setattr(x,'orig',x.note),setattr(x,'note','')) for x in r],True),
   ('old_day_mark',lambda r,p,t:r.append(Leg(start=d(-5),end=d(-3),kind='買',code=t,note='訂正',ccy='JPY')),True),
   ('crossing_unmarked',lambda r,p,t:r.append(Leg(start=d(-5),end=d(2),kind='買',code=t,ccy='USD')),False),
   ('word_benign_distinct',lambda r,p,t:setattr(r[1],'orig','確定のお知らせ'),True)]:
  add(direction,'control',label,fn,expect,expect,expect)
f=H/'synthetic_matrix.xlsx';book.save(f)
with zipfile.ZipFile(f) as z:
 assert z.testzip() is None
 root=ET.fromstring(z.read('xl/worksheets/sheet1.xml'));xml_n=sum(1 for _ in root.iter('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row'))
 assert xml_n==1+sum(k[0] for k in manifest)
wb=load_workbook(f,read_only=True,data_only=True);it=iter(wb.active.values);assert next(it)==cols
c=Counter(); mismatch=[]
for count,target,direction,params,kind,case,n,o,v in manifest:
 rows=[Leg(*next(it)) for _ in range(count)]
 verdicts=[model(rows,target,direction,params,k) for k in ('old','v1','v2')]
 if verdicts!=[o,v,n]: mismatch.append((direction,kind,case,verdicts,[o,v,n]))
 c['cases']+=1;c[kind]+=1;c['OOXML_trade_rows']+=count;c['expected_HOLD' if not n else 'expected_allow']+=1
 if o and not n:c['old_false_admit']+=1
 if v and not n:c['v1_false_admit']+=1
 if verdicts[2] and not n:c['v2_false_admit']+=1
 if not verdicts[2] and n:c['v2_false_hold']+=1
 if o and n:c['normal_preserved']+=1
 if not o and not n:c['existing_hold_preserved']+=1
assert next(it,None) is None;wb.close()
result=dict(base=blob(C.with_name('CorporateActionReview.base.cs')),candidate=blob(C),shared=blob(T),counts=dict(c),mismatch_count=len(mismatch),examples=mismatch[:5],scope='Actual XLSX serialization/reload; independent mathematical model; not C#/ClosedXML/Windows/entire workbook ingestion')
(H/'result.json').write_text(json.dumps(result,ensure_ascii=False,indent=2)+'\n')
print(json.dumps(result,ensure_ascii=False));assert not mismatch
