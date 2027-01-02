import itertools,json,collections
from fractions import Fraction as F
from pathlib import Path
ROOT=Path(__file__).resolve().parent;base=ROOT.parent/'mmf-jan2-1905-c'
for lane in ('dedicated','formal'):
 old=(base/'old'/lane/'ReferenceReports.cs').read_text();cur=(base/lane/'desktop/Mmf.Core/ReferenceReports.cs').read_text()
 assert 'bool foreignMmf=' not in old and 'bool foreignMmf=' in cur
 assert '(prior==t.Date)!=(priorReceipt==receipt)' in cur and 'priorPriority.HasValue&&priority<priorPriority.Value' in cur
 assert 'rule.RequireVbaEvidence&&t.Currency!="JPY"&&t.Yen==null' in cur
vba=(base/'dedicated/desktop/Mmf.Core/VbaBasis.cs').read_text()
assert 'Need((prior==t.Date)==(priorReceipt==t.Receipt)' in vba and '.GroupBy(x=>x.Trade.Date).SelectMany' in vba
profiles=['GeneralShares','NomuraSpecificShares','GeneralFund10000','GeneralMmf','NomuraSpecificMmf','SbiSpecificMmf']
fx_domain=['USD','AUD','CAD','GBP','NZD']
needs_receipt=['GeneralMmf','NomuraSpecificMmf','NomuraSpecificShares']
nomura=['NomuraSpecificMmf','NomuraSpecificShares']
def foreign(p):return p.endswith('Mmf')
def specific(p):return 'Specific' in p
def priority(p,k):return int(k=='sell') if p=='NomuraSpecificShares' else int(k!='sell')
def domain(p,cur):return cur in fx_domain if foreign(p) else cur=='JPY'
def arithmetic(p,seq,quoted=1,decimals=0):
 # Exact rational independent amount/balance replay from supplied source order.
 q,y=F(20),F(3000);result=[]
 for d,r,k,explicit in seq:
  qty,amount=F(2),F(450)
  if k=='sell':
   unit=-(-y*quoted*10**decimals//q)/F(10**decimals)
   basis=unit*qty/quoted;q-=qty;y=unit*q/quoted;gain=amount-basis
  else:q+=qty;y+=amount;unit=basis=gain=None
  assert q>0 and y>0
  result.append((q,y,unit,basis,gain))
 return result
def engine_can_emit(p,cur,seq,req,rounding):
 # Independent direct producer invariants, requiring observationally
 # possible proven rates only for non-explicit foreign originals.
 if not domain(p,cur):return False
 if req and cur!='JPY':
  if any(not explicit for _,_,_,explicit in seq) and (specific(p) or rounding!='nearest'):return False
 ds=[x[0] for x in seq]
 if any(a>b for a,b in zip(ds,ds[1:])):return False
 if p in needs_receipt:
  receipts=[x[1] for x in seq]
  if any(r is None or r<d for d,r,_,_ in seq):return False
  if any(a>b for a,b in zip(receipts,receipts[1:])):return False
  if p in nomura:
   actual=sorted(set(ds))
   mapping={i:set(r for d,r,_,_ in seq if d==i) for i in actual}
   if any(len(v)!=1 for v in mapping.values()) or len({list(v)[0] for v in mapping.values()})!=len(mapping):return False
 if p in nomura:
  # A producer sorts stable by intra-day kind; tie source row order unconstrained.
  if list(seq)!=sorted(seq,key=lambda row:(row[0],priority(p,row[2]))):return False
 return True
def gate(p,cur,seq,req,rounding):
 if not domain(p,cur):return False
 prior=prev_r=prev_p=None
 for d,r,k,e in seq:
  if prior is not None and d<prior:return False
  if p in needs_receipt:
   if r is None or r<d or (prev_r is not None and r<prev_r) or (p in nomura and prev_r is not None and (prior==d)!=(prev_r==r)):return False
   prev_r=r
  if p in nomura:
   pr=priority(p,k)
   if prior==d and prev_p is not None and pr<prev_p:return False
   prev_p=pr
  if req and cur!='JPY' and not e and (specific(p) or rounding!='nearest'):return False
  prior=d
 return True
results=[]
for p,cur,datepair,receipts,kinds,explicit,req,rounding in itertools.product(profiles,['JPY','USD','CAD','ZAR'],[(1,1),(1,2)],[(None,None),(None,3),(2,None),(1,2),(2,2),(2,3),(3,2),(0,1)],[('sell','buy'),('buy','sell'),('buy','buy')],[(True,True),(False,True),(True,False)],(False,True),('nearest','truncate','integer','ceiling')):
 seq=tuple(zip(datepair,receipts,kinds,explicit))
 # explicit JPY source available either way; x.YenAmount synthetic integral and consistent
 proof=engine_can_emit(p,cur,seq,req,rounding)
 new=gate(p,cur,seq,req,rounding)
 assert proof==new,(p,cur,seq,req,rounding,proof,new)
 bal=arithmetic(p,seq,quoted=10000 if p=='GeneralFund10000' else 1,decimals=4 if p=='SbiSpecificMmf' else 0)
 results.append(dict(profile=p,currency=cur,dates=datepair,receipt=receipts,kinds=kinds,explicit=explicit,required=req,rounding=rounding,old=True,new=new,ending=[str(v) if v is not None else None for v in bal[-1]]))
for p,cur in itertools.product(profiles,['JPY','USD','CAD','ZAR']):
 seq=()
 result=gate(p,cur,seq,True,'nearest')
 assert result==engine_can_emit(p,cur,seq,True,'nearest')==domain(p,cur)
 results.append(dict(profile=p,currency=cur,empty=True,old=True,new=result,ending=['20','3000']))
(ROOT/'c_comparison_independent.json').write_text(json.dumps(results))
print(len(results),collections.Counter((x['old'],x['new']) for x in results))
for p in profiles:print(p,collections.Counter(x['new'] for x in results if x['profile']==p))
