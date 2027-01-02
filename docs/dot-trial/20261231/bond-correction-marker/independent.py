"""Independent read of exact bond source + physical synthetic native-shaped trade XLSX rows.
Replay mathematical invariants, not product .NET/ClosedXML execution.
"""
from pathlib import Path
from fractions import Fraction as Q
from datetime import date,timedelta
import hashlib,json,zipfile
from itertools import product
from collections import Counter
from openpyxl import Workbook,load_workbook
from dataclasses import dataclass
P=Path(__file__).resolve().parent; A=P.parent/'mmf-31-1405-bond-a'; T=P.parent/'mmf-31-1312-ordinary-a'/'TransferReview.cs'
def oid(p):
 s=p.read_bytes();return hashlib.sha1(b'blob '+str(len(s)).encode()+b'\0'+s).hexdigest()
base=A/'BondPreparation.base.cs';candidate=A/'BondPreparation.cs'
assert oid(base)=='6c1793374c4f11681223ceded28808f3f89c0c3a' and oid(candidate)=='e6537c35af1b54ea363c0b5e76cfe12ade3b7676'
assert oid(T)=='dd262b7009faa546cd311c9d497e7de70a007370'
src=candidate.read_text();old=base.read_text()
start='            // Preserve the source row but never classify a cancellation/correction\n            // as ordinary acquisition, sale or redemption using a manually supplied amount.\n            if(TransferReviewService.CorrectionMarker(t)||\n                new[]'
assert src.replace(start,'            if(new[]')==old
assert 'var rebuilt=Prepare(basis.Source,basis.Code,basis.Amounts,true);' in src
assert 'Bond=new(p,code,input)' in src
symbols=('取消','取り消','訂正','キャンセル'); assert all('"'+m+'"' in T.read_text() for m in symbols)
legacy=('移管','振替','分割','併合','交換','現物','出庫','入庫','訂正','取消','資本払戻','元本払戻')
buys=('買','買付','募集');sales=('売','売付','売却','償還');ccys=('USD','AUD','CAD','GBP','NZD')
cols=('約定日','取引区分','買付数量','買付単価','売付数量','外貨約定額','円貨約定額','受渡日','原本の金額欄','備考','出典PDF','PDF頁','銘柄コード','銘柄名','口座区分','通貨')
d0=date(2025,1,1);d1=date(2025,1,7);d2=date(2025,12,19);de=date(2025,12,31)
@dataclass
class R:
 trade:object;kind:str;buy:object;unit:object;sell:object;foreign:object;yen:object;settle:object
 original:str='';note:str='';source:str='synthetic-only.pdf';page:str='1';code:str='';name:str='Synthetic bond';account:str='一般口座';currency:str='USD'
def normalize(x):
 if hasattr(x,'date') and not isinstance(x,date):return x.date()
 # openpyxl returns datetime, subclass date
 if hasattr(x,'hour'):return x.date()
 return x
def model(rows,target,amounts,mutations,ver):
 # Direct API logic on passed, already reconciled synthetic inputs (not entire native parser).
 if not mutations.get('confirmed',True) or not mutations.get('checks',True):return None
 booked=[];opening=mutations.get('opening',0);closing=mutations.get('closing',0)
 targetrows=[r for r in rows if r.code==target]
 if len({r.currency for r in targetrows})!=1 or targetrows[0].currency not in ccys or not amounts or len(amounts)!=len(targetrows):return None
 for r,b in zip(targetrows,amounts):
  on,fc,yc,evidence=b; trade,settle=map(normalize,(r.trade,r.settle))
  if not settle or not d0<settle<=de or not d0<on<=settle or (trade is not None and trade!=on) or (trade is None and (r.kind!='償還' or on!=settle)): return None
  if r.account not in ('一般口座','特定口座') or r.kind not in buys+sales:return None
  if any(x in (r.note or '') for x in legacy):return None
  if ver=='new' and any(x in (r.note or '') or x in (r.original or '') for x in symbols):return None
  buy,sell=r.buy or 0,r.sell or 0
  if (r.kind in buys and (buy<=0 or sell!=0)) or (r.kind in sales and (sell<=0 or buy!=0)):return None
  if fc<=0 or (yc is not None and yc<=0) or (r.yen is not None and yc is None) or not evidence or evidence.strip()!=evidence or len(evidence)>500:return None
  booked.append((r.account,r.kind in sales,Q(buy or sell),Q(fc),None if yc is None else Q(yc),on))
 if opening+sum(-r[2] if r[1] else r[2] for r in booked)!=closing:return None
 return booked

wb=Workbook(write_only=True);w=wb.create_sheet('取引一覧（統合）');w.append(cols);manifest=[]
def add(kind,tag,bc,sc,ccy,mut,expected,oldexpect):
 idx=f'SYN{len(manifest):05}';rows=[R(d1,bc,1000,'98',None,985,None,d1+timedelta(days=2),code=idx,currency=ccy),
  R(None if sc=='償還' else d2,sc,None,None,1000,1000,None,d2+timedelta(days=0 if sc=='償還' else 2),code=idx,currency=ccy)]
 amounts=[(d1,Q(980),Q(147000),'synthetic-doc-basis-A'),(d2,Q(1000),Q(150000),'synthetic-doc-basis-B')]
 options={};mut(rows,amounts,options,idx)
 for r in rows:w.append(list(vars(r).values()))
 manifest.append((kind,tag,idx,len(rows),amounts,options,expected,oldexpect))
noop=lambda r,a,o,t:None
for bc,sc,ccy in product(buys,sales,ccys):
 for row,field,m in product(range(2),('note','original'),symbols):
  def mutate(rows,a,o,t,row=row,field=field,m=m):
   setattr(rows[row],field,'訂票 '+m)
  add('marker',f'{bc}/{sc}/{ccy}/{row}/{field}/{m}',bc,sc,ccy,mutate,False,not(field=='note' and m in legacy))
 # Existing special-note vetoes unchanged; lexical markers in source amount are not mass treated as every special token.
 for row,word in product(range(2),legacy):
  def mutate(rows,a,o,t,row=row,word=word):setattr(rows[row],'note',word)
  add('special',f'{bc}/{sc}/{ccy}/{row}/{word}',bc,sc,ccy,mutate,False,False)
 for row,wrd in product(range(2),('取消料なし','訂正済み','取消不能','払戻し取消','訂正ありません')):
  def mutate(rows,a,o,t,row=row,wrd=wrd):setattr(rows[row],'original',wrd)
  add('marker_context',f'{row}/{wrd}',bc,sc,ccy,mutate,False,True)
 for label,mut,expect in [
  ('clean',noop,True),('source_foreign_not_manual',lambda r,a,o,t:setattr(r[0],'foreign',123),True),
  ('explicit_foreign_original_and_manual',lambda r,a,o,t:setattr(r[0],'yen',148000),True),
  ('other_code_only',lambda r,a,o,t:r.append(R(d1,'買',1,None,None,10,None,d1+timedelta(days=1),'訂正','取消',code=t+'other',currency=r[0].currency)),True),
  ('missing_manual_amount',lambda r,a,o,t:a.pop(),False),
  ('nonpositive_manual_fx',lambda r,a,o,t:a.__setitem__(0,(a[0][0],Q(0),a[0][2],a[0][3])),False),
  ('nonpositive_manual_yen',lambda r,a,o,t:a.__setitem__(0,(a[0][0],a[0][1],Q(-1),a[0][3])),False),
  ('missing_manual_yen_when_source_exists',lambda r,a,o,t:(setattr(r[0],'yen',148000),a.__setitem__(0,(a[0][0],a[0][1],None,a[0][3]))),False),
  ('cash-optional-explicit-rate-selection',lambda r,a,o,t:a.__setitem__(0,(a[0][0],a[0][1],None,a[0][3])),True),
  ('evidence_absent',lambda r,a,o,t:a.__setitem__(0,(a[0][0],a[0][1],a[0][2],'')),False),
  ('evidence_space',lambda r,a,o,t:a.__setitem__(0,(a[0][0],a[0][1],a[0][2],' synthetic ')),False),
  ('undated-buy',lambda r,a,o,t:setattr(r[0],'trade',None),False),
  ('undated-settle',lambda r,a,o,t:setattr(r[1],'settle',None),False),
  ('contrary-qty',lambda r,a,o,t:setattr(r[0],'sell',1),False),
  ('nominal-mismatch',lambda r,a,o,t:setattr(r[1],'sell',999),False),
  ('coupon',lambda r,a,o,t:setattr(r[1],'kind','利金'),False),
  ('bad-timeline',lambda r,a,o,t:a.__setitem__(1,(d2-timedelta(days=1),a[1][1],a[1][2],a[1][3])),False),
  ('unconfirmed',lambda r,a,o,t:o.__setitem__('confirmed',False),False),
  ('balance-check',lambda r,a,o,t:o.__setitem__('checks',False),False),
  ('benign-text',lambda r,a,o,t:(setattr(r[1],'note','額面償還'),setattr(r[1],'original','額面1000')),True)]:
  add('controls',label,bc,sc,ccy,mut,expect,expect)

fname=P/'synthetic_bond_matrix.xlsx';wb.save(fname)
with zipfile.ZipFile(fname) as z:assert z.testzip() is None
b=load_workbook(fname,read_only=True,data_only=True);it=iter(b.active.values);assert next(it)==cols
c=Counter();mismatches=[]
for kind,tag,code,count,amounts,opts,want,wantold in manifest:
 rows=[R(*next(it)) for _ in range(count)]
 pre=model(rows,code,amounts,opts,'old');post=model(rows,code,amounts,opts,'new')
 check=(pre is not None,post is not None)
 if check!=(wantold,want):mismatches.append((kind,tag,check,(wantold,want)))
 c['cases']+=1;c[kind]+=1;c['rows']+=count
 if want:
  c['expected_allow']+=1
  if post:assert post==pre;c['normal_unchanged']+=1
 else:c['expected_HOLD']+=1
 if pre and not want:c['old_false_admit']+=1
 if post and not want:c['new_false_admit']+=1
 if not pre and not want:c['old_hold_preserved']+=1
 # Verify rebuild path: previously stored pre-admitted trades only accepted if new Preview's reconstruction agrees;
 # reclassifying correction doesn't discard the marked row and silently use other rows.
 if pre:
  rebuilt=post;valid_replay=(rebuilt is not None and rebuilt==pre)
  c['modeled_Verify_pass' if valid_replay else 'modeled_Verify_hold']+=1
assert next(it,None)==None;b.close()
d=dict(base=oid(base),candidate=oid(candidate),marker=oid(T),counts=dict(c),mismatch_count=len(mismatches),sample_mismatches=mismatches[:4],scope='real synthetic XLSX + model at Prepare/Verify boundary; not C#/ClosedXML/Windows')
print(json.dumps(d,ensure_ascii=False));(P/'result.json').write_text(json.dumps(d,ensure_ascii=False,indent=2)+'\n');assert not mismatches
