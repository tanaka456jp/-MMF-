"""Source-bound independent reference/report model; native C# is NOT_RUN.
All arithmetic examples are exact finite integer ratios, no .NET Decimal emulation claim.
"""
from dataclasses import dataclass,replace
from fractions import Fraction as F
from itertools import product
from pathlib import Path
from collections import Counter
import json,hashlib
import openpyxl
root=Path(__file__).resolve().parent
for lane in ('dedicated','formal'):
 old=(root/'old'/lane/'ReferenceReports.cs').read_text();new=(root/lane/'desktop/Mmf.Core/ReferenceReports.cs').read_text()
 calc=(root/lane/'desktop/Mmf.Core/Ledger.cs').read_text();producer=(root/lane/'desktop/Mmf.Core/ReferenceCalculation.cs').read_text()
 assert '.OrderBy(t=>t.Date).ThenBy(t=>t.Row)' in producer
 assert 'f * t.Quantity / q' in calc and 'y * t.Quantity / q' in calc and 'gain = yen - cost.Value' in calc
 assert 'q += t.Quantity; f += t.ForeignAmount; y += yen' in calc
 assert 'account.SaleCost!=rows.Sum(x=>x.SaleCost??0)' in old
 assert 'a.Date>b.Date' in old and 'Calculator.Calculate(account.Opening,rows.Select(x=>x.Balance.Trade))' in new
 assert 'replay.SequenceEqual(rows.Select(x=>x.Balance))' in new and 'a.Fx.Trade.Row>b.Fx.Trade.Row' in new

@dataclass(frozen=True)
class T:
 date:int;row:int;source:str;kind:str;q:F;foreign:F;yen:F
@dataclass(frozen=True)
class B:
 trade:T;q:F;foreign:F;yen:F;sale:F|None;gain:F|None

def calculator(opening,trades):
 q,f,y=map(F,opening); out=[]
 if min(q,f,y)<0 or (q==0 and (f!=0 or y!=0)) or (q>0 and (f<=0 or y<=0)):raise ValueError
 seen=set();prev=None
 for t in trades:
  if (t.source,t.row) in seen or (prev and t.date<prev.date) or min(t.q,t.foreign,t.yen)<=0:raise ValueError
  seen.add((t.source,t.row));prev=t;sale=gain=None
  if t.kind=='sell':
   if t.q>q:raise ValueError
   foreign=f if t.q==q else f*t.q/q;sale=y if t.q==q else y*t.q/q;gain=t.yen-sale
   q-=t.q; f-=foreign; y-=sale
  else:q+=t.q;f+=t.foreign;y+=t.yen
  out.append(B(t,q,f,y,sale,gain))
 return tuple(out)

def summary(opening,rows):
 last=(rows[-1].q,rows[-1].foreign,rows[-1].yen) if rows else opening
 return (*last,sum((b.sale or F(0) for b in rows),F(0)),sum((b.gain or F(0) for b in rows),F(0)))

def validate(opening,rows,expected,version):
 # All variants preserve bound FX/converted identity by construction, unless
 # explicitly duplicate/wrong date which the legacy report rejects.
 if len({(b.trade.source,b.trade.row) for b in rows})!=len(rows):return False
 if any(a.trade.date>b.trade.date for a,b in zip(rows,rows[1:])):return False
 if summary(opening,rows)!=expected:return False
 if version=='new':
  if any((a.trade.date,a.trade.row)>(b.trade.date,b.trade.row) for a,b in zip(rows,rows[1:])):return False
  try:return calculator(opening,[b.trade for b in rows])==rows
  except ValueError:return False
 return True

counts=Counter(); representative={}; details=[]
def compare(name,opening,rows,expected,good):
 old=validate(opening,rows,expected,'old');new=validate(opening,rows,expected,'new');assert new==good,(name,opening,rows,expected)
 category='normal_preserved' if new else ('old_false_accept_new_hold' if old else 'prior_hold_preserved')
 assert old or not new
 counts[category]+=1;details.append((name,old,new,category))
 if name not in representative:representative[name]=(opening,rows,expected,old,new)

for q0,unit,fx,amount,kind,same_day in product([0,20,50],[2,5,10],[100,150,175],[20,40,100],['buy','reinvest'],[False,True]):
 opening=(F(q0),F(q0*unit),F(q0*unit*fx))
 # Exact same unit native foreign and yen costs for all buys so sale ratio
 # arithmetic is finite and source model exact; positive/negative gain mix.
 d2=1 if same_day else 2
 trades=(T(1,1,'synthetic',kind,F(amount),F(amount*unit),F(amount*unit*fx)),
         T(d2,2,'synthetic','buy',F(amount),F(amount*unit),F(amount*unit*fx)),
         T(3,3,'synthetic','sell',F(amount),F(amount*unit),F(amount*unit*fx+300)),
         T(4,4,'synthetic','sell',F(amount),F(amount*unit),F(amount*unit*fx-100)))
 true=calculator(opening,trades);expected=summary(opening,true)
 compare('normal',opening,true,expected,True)
 for field in ('q','foreign','yen'):
  wrong=(replace(true[0],**{field:getattr(true[0],field)+1}),*true[1:]);compare('wrong_intermediate_'+field,opening,wrong,expected,False)
 for field in ('sale','gain'):
  wrong=(*true[:2],replace(true[2],**{field:getattr(true[2],field)+1}),replace(true[3],**{field:getattr(true[3],field)-1}))
  compare('offsetting_'+field,opening,wrong,expected,False)
 compare('invented_buy_zero_sale_gain',opening,(replace(true[0],sale=F(0),gain=F(0)),*true[1:]),expected,False)
 wrong_open=(opening[0]+1,opening[1]+unit,opening[2]+unit*fx)
 compare('opening_mismatch',wrong_open,true,expected,False)
 compare('closing_mismatch',opening,(*true[:-1],replace(true[-1],yen=true[-1].yen+1)),expected,False)
 compare('duplicate_source_row',opening,(*true,true[-1]),summary(opening,(*true,true[-1])),False)
 if same_day:
  wrong=calculator(opening,(trades[1],trades[0],*trades[2:]));compare('same_day_descending_row',opening,wrong,expected,False)
  tied_trades=(replace(trades[1],row=1,source='synthetic_B'),trades[0],*trades[2:])
  tied=calculator(opening,tied_trades);compare('same_day_row_tie_distinct_source',opening,tied,summary(opening,tied),True)
 # legitimate empty scope / zero balance / complete liquidation as emitted by producer
 compare('no_trades',opening,(),summary(opening,()),True)
 if q0>0:
  liquidation=(T(1,1,'synthetic','sell',F(q0),opening[1],opening[2]+5),)
  actual=calculator(opening,liquidation);compare('complete_liquidation',opening,actual,summary(opening,actual),True)

# Physical spreadsheet model only (not actual product renderer). Preserve exact
# old row evidence + required independent replay and held disposition visibly.
wb=openpyxl.Workbook();ws=wb.active;ws.title='source_model_evidence'
headers=['case','original row','source','row date','old quantity','correct qty','old foreign','correct foreign','old yen','correct yen','old sale','correct sale','old gain','correct gain','old accepted','new accepted']
ws.append(headers)
for name,(opening,rows,expected,old,new) in representative.items():
 try: replay=calculator(opening,[b.trade for b in rows]);
 except ValueError: replay=()
 def number(x):return None if x==None else str(x)
 for i,b in enumerate(rows):
  r=replay[i] if i<len(replay) else None
  ws.append([name,b.trade.row,b.trade.source,b.trade.date,number(b.q),number(r.q) if r else None,number(b.foreign),number(r.foreign) if r else None,number(b.yen),number(r.yen) if r else None,number(b.sale),number(r.sale) if r else None,number(b.gain),number(r.gain) if r else None,old,new])
expected_rows=list(ws.values);path=root/'ORDINARY_BALANCE_SOURCE_MODEL.xlsx';wb.save(path);wb.close()
loaded=openpyxl.load_workbook(path,read_only=True,data_only=True);assert list(loaded.active.values)==expected_rows;loaded.close()
evidence={'scope':'Independent Python Fraction exact finite ratio source-bound model, physical XLSX evidence only; actual C#/Windows/PDF/Excel renderer NOT_RUN','totals':dict(counts),'all_cases':sum(counts.values()),'by_variant':{name:dict(Counter(category for kind,_,_,category in details if kind==name)) for name in representative},'xlsx_sha256':hashlib.sha256(path.read_bytes()).hexdigest(),'xlsx_rows_including_header':len(expected_rows)}
print(json.dumps(evidence,ensure_ascii=False,indent=2))
