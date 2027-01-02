"""Source-bound independent rounded-report metadata model, synthetic only.
Finite integer/decimal ratios; actual C#/Windows/Excel product NOT_RUN.
"""
from fractions import Fraction as F
from dataclasses import dataclass,replace
from itertools import product
from collections import Counter,defaultdict
from pathlib import Path
import hashlib,json,openpyxl
root=Path(__file__).resolve().parent
for lane in ('dedicated','formal'):
 old=(root/'old'/lane/'ReferenceReports.cs').read_text();new=(root/lane/'desktop/Mmf.Core/ReferenceReports.cs').read_text();producer=(root/lane/'desktop/Mmf.Core/VbaBasis.cs').read_text()
 for phrase in ('MurcAnnual.SupportedCurrencies.Contains(key.Security.Currency)','t.Receipt>=t.Date','t.Receipt>=priorReceipt','(prior==t.Date)==(priorReceipt==t.Receipt)', 'BasisProfile.NomuraSpecificShares?(x.Trade.Kind==Kind.Sell?1:0):(x.Trade.Kind==Kind.Sell?0:1)', 'x.Trade.Account==Account.Specific&&x.Trade.Currency!="JPY"&&x.Trade.Yen==null'):
  assert phrase in producer,phrase
 for phrase in ('foreignMmf?!MurcAnnual.SupportedCurrencies.Contains(key.Currency)','receipt<priorReceipt.Value','(prior==t.Date)!=(priorReceipt==receipt)','priority<priorPriority.Value','rule.ConversionRounding!=YenRounding.NearestAwayFromZero'):
  assert phrase in new,phrase
 assert 'if(t.Quantity>quantity||yen<=0)' in old and 'x.SaleCost!=basis||x.Gain!=x.YenAmount-basis' in old

@dataclass(frozen=True)
class Rule:
 profile:str;account:str;quote:int;scale:int;receipt:bool;priority:str|None
PROFILES=(Rule('GeneralShares','General',1,1,False,None),Rule('NomuraSpecificShares','Specific',1,1,True,'buy'),
 Rule('GeneralFund10000','General',10000,1,False,None),Rule('GeneralMmf','General',100,100,True,None),
 Rule('NomuraSpecificMmf','Specific',100,100,True,'sell'),Rule('SbiSpecificMmf','Specific',1,10000,False,None))
SUPPORTED={'USD','AUD','CAD','GBP','NZD'}
@dataclass(frozen=True)
class T:
 date:int;receipt:int|None;kind:str;row:int;source:str;quantity:F;yen:F;foreign:F;original_yen:F|None
@dataclass(frozen=True)
class B:
 t:T;unit:F|None;sale:F|None;gain:F|None;q:F;y:F

def ceiling(x):return -(-x.numerator//x.denominator)
def calc(rule,opening,rows):
 q,y=map(F,opening);result=[]
 for t in rows:
  unit=sale=gain=None
  if t.kind=='sell':
   assert t.quantity<=q and y>0
   unit=F(ceiling(y*rule.quote*rule.scale/q),rule.scale);sale=unit*t.quantity/rule.quote
   q-=t.quantity;y=unit*q/rule.quote;gain=t.yen-sale
  else:q+=t.quantity;y+=t.yen
  result.append(B(t,unit,sale,gain,q,y))
 return tuple(result),q,y

def old_report_gate(rule,currency,opening,rows,expected_q,expected_y):
    ts=[x.t for x in rows]
    if len({(x.source,x.row) for x in ts})!=len(ts):return False
    if any(a.date>b.date for a,b in zip(ts,ts[1:])):return False
    for t in ts:
        if not t.source or t.row<=0 or t.kind not in ('buy','sell','reinvest') or min(t.quantity,t.yen)<=0:return False
        if max(t.quantity,t.yen)>999999999999999 or t.quantity.denominator!=1 or t.yen.denominator!=1:return False
        explicit=t.original_yen if t.original_yen is not None else (t.foreign if currency=='JPY' else None)
        if explicit is not None and explicit!=t.yen:return False
    actual,q,y=calc(rule,opening,ts)
    return actual==rows and q==expected_q and y==expected_y

def metadata(rule,currency,rows,require,rounding):
 if (currency not in SUPPORTED if 'Mmf' in rule.profile else currency!='JPY'):return 'currency'
 prior=None;receipt_prev=None;priority_prev=None
 for x in rows:
  t=x.t
  if rule.receipt:
   if t.receipt is None or t.receipt<t.date or (receipt_prev is not None and t.receipt<receipt_prev):return 'receipt'
   if rule.priority and receipt_prev is not None and ((prior==t.date)!=(receipt_prev==t.receipt)):return 'receipt_group'
   receipt_prev=t.receipt
  if rule.priority:
   priority=0 if (t.kind=='sell')==(rule.priority=='sell') else 1
   if prior==t.date and priority_prev is not None and priority<priority_prev:return 'priority'
   priority_prev=priority
  if require and currency!='JPY' and t.original_yen is None and (rule.account=='Specific' or rounding!='NearestAwayFromZero'):return 'known_vba_evidence'
  prior=t.date
 return None

def producer_oracle(rule,currency,rows,require,rounding):
 """Independent invariant from producer: allowed currency, settlement, stable priority and known evidence."""
 allowed=SUPPORTED if rule.profile.endswith('Mmf') else {'JPY'}
 if currency not in allowed:return False
 ts=[x.t for x in rows]
 if rule.receipt:
  if any(t.receipt is None or t.receipt<t.date for t in ts):return False
  if any(a.receipt>b.receipt for a,b in zip(ts,ts[1:])):return False
  if rule.priority:
   # Entire day partitions must be the same in trade vs settlement calendar.
   for a in ts:
    for b in ts:
     if (a.date==b.date)!=(a.receipt==b.receipt):return False
 if rule.priority:
  expected=sorted(range(len(ts)),key=lambda i:(ts[i].date,0 if ((ts[i].kind=='sell')==(rule.priority=='sell')) else 1))
  if expected!=list(range(len(ts))):return False
 if require and currency!='JPY':
  if any(t.original_yen is None for t in ts) and (rule.account=='Specific' or rounding!='NearestAwayFromZero'):return False
 return True

counts=Counter();why=Counter();examples={};matrix=[]
CURRENCIES=['JPY','USD','AUD','CAD','GBP','NZD','EUR','']
ORDER_MODES=['buy_sell_same','sell_buy_same','buy_reinvest_reverse_rows','different_days','same_kind_same_source_row_diff_source']
RECEIPTS=['valid','missing_first','missing_last','early','reverse','split_or_merge']
for rule,currency,order,receipt,require,rounding,explicit in product(PROFILES,CURRENCIES,ORDER_MODES,RECEIPTS,[False,True],['RequireInteger','NearestAwayFromZero'],[False,True]):
 if order=='buy_sell_same':kinds=['buy','sell'];days=[2,2];indices=[1,2];src=['s','s']
 elif order=='sell_buy_same':kinds=['sell','buy'];days=[2,2];indices=[2,1];src=['s','s']
 elif order=='buy_reinvest_reverse_rows':kinds=['buy','reinvest'];days=[2,2];indices=[5,3];src=['s','s']
 elif order=='different_days':kinds=['buy','sell'];days=[2,3];indices=[1,2];src=['s','s']
 else:kinds=['buy','buy'];days=[2,2];indices=[1,1];src=['sB','sA']
 receipts=[d+2 for d in days]
 if receipt=='missing_first':receipts[0]=None
 elif receipt=='missing_last':receipts[1]=None
 elif receipt=='early':receipts[0]=days[0]-1
 elif receipt=='reverse':receipts=[6,days[1]]
 elif receipt=='split_or_merge':receipts[1]=(receipts[0]+1 if days[0]==days[1] else receipts[0])
 trades=tuple(T(days[i],receipts[i],kinds[i],indices[i],src[i],F([20,10][i]),F([2000,500][i]),F([2000,500][i] if currency=='JPY' else [20,5][i]),F([2000,500][i]) if explicit else None) for i in range(2))
 # Known evidence model only: no actual rate/source fields in BasisRow, so
 # eligible general Nearest rule is an observable pass, not full evidence proof.
 opening=(F(100),F(10000));rows,q,y=calc(rule,opening,trades)
 old=old_report_gate(rule,currency,opening,rows,q,y)
 assert old # all old arithmetic/identity predicates coherent, new metadata distinguishes
 issue=metadata(rule,currency,rows,require,rounding);new=old and issue is None
 assert new==producer_oracle(rule,currency,rows,require,rounding),(rule,currency,order,receipt,require,rounding,explicit,issue)
 category='normal_preserved' if new else 'old_false_accept_new_hold';counts[category]+=1
 if issue:why[issue]+=1
 label=issue or 'valid';examples.setdefault((rule.profile,label),(rule,currency,order,receipt,require,rounding,explicit,rows,q,y))
# Actual model checks prior source/closing contradiction independently.
for rule in PROFILES:
 currency='USD' if rule.profile.endswith('Mmf') else 'JPY';opening=(F(100),F(10000))
 for i in range(30):
  kinds=['sell','buy'] if rule.priority=='sell' else ['buy','sell']
  ts=tuple(T(2,4,kinds[j],1 if i%2==0 else j+1,'s',F(10+j),F(100+i),F(100+i),F(100+i)) for j in range(2))
  rows,q,y=calc(rule,opening,ts);expected_y=y if i%2==0 else y+1
  old=old_report_gate(rule,currency,opening,rows,q,expected_y)
  new=old and metadata(rule,currency,rows,False,'RequireInteger') is None
  assert not old and not new
  counts['prior_hold_preserved']+=1
# No-trade valid/invalid currency domain still required even without rows.
for rule,currency in product(PROFILES,CURRENCIES):
 opening=(F(100),F(10000));assert old_report_gate(rule,currency,opening,(),*opening)
 issue=metadata(rule,currency,(),False,'RequireInteger');assert (issue is None)==producer_oracle(rule,currency,(),False,'RequireInteger')
 counts['normal_preserved' if issue is None else 'old_false_accept_new_hold']+=1
 if issue:why[issue]+=1
# Physical XLSX evidence model of representative report rows, not actual renderer.
wb=openpyxl.Workbook();ws=wb.active;ws.title='comparison_model'
ws.append(['Profile','Currency','Order','Receipts','VBA required','Rounding','Original yen','Disposition','Row','Kind','Date','Receipt','Yen','Qty','Book cost','Sale basis','Gain'])
for (profile,label),(rule,currency,order,receipt,require,rounding,explicit,rows,q,y) in examples.items():
 for r in rows:ws.append([profile,currency or '(empty)',order,receipt,require,rounding,explicit,label,r.t.row,r.t.kind,r.t.date,r.t.receipt,str(r.t.yen),str(r.q),str(r.y),None if r.sale is None else str(r.sale),None if r.gain is None else str(r.gain)])
expected=list(ws.values);path=root/'COMPARISON_METADATA_MODEL.xlsx';wb.save(path);wb.close();read=openpyxl.load_workbook(path,read_only=True,data_only=True);assert list(read.active.values)==expected;read.close()
print(json.dumps({'scope':'Independent source-bound exact finite rational comparison metadata and physical synthetic model XLSX only; C#/Windows actual NOT_RUN','total':sum(counts.values()),'counts':dict(counts),'first_failure':dict(why),'representative_xlsx_rows':len(expected),'xlsx_sha256':hashlib.sha256(path.read_bytes()).hexdigest()},ensure_ascii=False,indent=2))
