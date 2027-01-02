"""Independent NativeLedger contract oracle + C# source checks, never actual client data."""
from itertools import product
from collections import Counter
from dataclasses import dataclass,replace
from bisect import bisect_left
from pathlib import Path
import hashlib,json,sys,shutil,tempfile,subprocess
root=Path(__file__).resolve().parent
src=root.parent/'mmf-inventory-chain-20261224'
def blob(p):
 b=p.read_bytes();return hashlib.sha1(f'blob {len(b)}\0'.encode()+b).hexdigest()
names=['Mmf.Core/CustomerGeneralUnits.cs','Mmf.Tests/Program.cs'];actual={n:blob(src/'candidate/desktop'/n) for n in names}
assert actual[names[0]]==sys.argv[1] and actual[names[1]]==sys.argv[2]
assert blob(src/'base/desktop'/names[0])=='e4e24c593977e7edaefa3a421202beebf9aad818'
patch=src/'CANDIDATE.patch';pin=hashlib.sha256(patch.read_bytes()).hexdigest();assert pin==sys.argv[3]
with tempfile.TemporaryDirectory(dir=root) as tmp:
 r=Path(tmp)/'cold';shutil.copytree(src/'base',r)
 subprocess.run(['git','apply','--check',patch],cwd=r,check=True);subprocess.run(['git','apply',patch],cwd=r,check=True)
 for n in names:assert blob(r/'desktop'/n)==actual[n]
c=(src/'candidate/desktop'/names[0]).read_text()
p=(src/'candidate/desktop'/names[1]).read_text()
assert all(x in c for x in ['securities.Length!=1','dates.Length is <2 or >400','TradeCount!=trades.Length','holdings.Select(x=>x.Date).Distinct().Count()!=holdings.Length','holdings.Any(x=>x.Quantity<0)','checks.Select(x=>x.Date).Distinct().Count()!=checks.Length','t.SettlementDate is not DateOnly day||day<=dates[0]||day>dates[^1]','t.Buy is <0||t.Sell is <0||(t.Buy==null&&t.Sell==null)','Array.BinarySearch(dates,day)','if(source.Opening!=prior)','if(prior+delta!=closing)','c.Prior!=prior||c.Delta!=delta||c.Closing!=closing','prior!=0||closing!=0||deltas.ContainsKey(day)','return source.Closing==prior','catch(OverflowException){return false;}','p.Checks.Count!=0','GroupBy(h=>h.Code,StringComparer.Ordinal)'])
# The source binding for the eventual corrected spelling check is deliberately
# flexible until a revised candidate arrives. Model exact canonical key contract.
assert all(x in c for x in ['var indexed=securities[code].ToArray()','string? identity=indexed.Length==1?indexed[0].Name+" ["+code+"]":null','yield return (holding,ok,identity)','var identities=g.Select(x=>x.IdentityName).Distinct(StringComparer.Ordinal).ToArray()','identities.Length!=1||identities[0]==null','string.Equals(rows[0].Security,identities[0],StringComparison.Ordinal)','new CustomerUnitInventoryRow(g.Key,names[0],total,status)','!holdings.Any(x=>x.Holding.Code==row.Choice.Code)'])
assert all(x in p for x in ['var auditRawName=nativeEvidence.Source.Securities.Single(s=>s.Code=="A").Name','inventory uses exact indexed calculation identity rather than historical display name','inventory mismatched indexed calculation identity held'])
for filename in ['NativeCalculation.cs','InternalHistory.cs','ExternalHistory.cs']:
 assert 's.Name+" ["+s.Code+"]"' in (root.parent/'mmf-recovery-test-20261222-1933/source/desktop/Mmf.Core'/filename).read_text()

@dataclass(frozen=True)
class Check:
 day:int;prior:int;delta:int;closing:int;reported:tuple
 @property
 def matches(self):return self.prior+self.delta==self.closing and self.reported==(self.prior,self.delta,self.closing)
def checked(day,prior,delta,closing):return Check(day,prior,delta,closing,(prior,delta,closing))
@dataclass(frozen=True)
class Series:
 code:str;name:str;opening:int;closing:int;count:int;holdings:tuple;trades:tuple;checks:tuple
def make(code,opening,change,change2,dense=False,check_zero=False,dates=(0,4,9)):
 vals=[opening,opening+change,opening+change+change2];tx=[];checks=[]
 if min(vals)<0:return None
 for i,(delta,prior,closing) in enumerate(zip([change,change2],vals[:-1],vals[1:])):
  if delta>0:tx.append((dates[i]+1,delta,None))
  if delta<0:tx.append((dates[i]+1,None,-delta))
  if delta or prior or closing or check_zero:checks.append(checked(dates[i+1],prior,delta,closing))
 holdings=tuple((d,q) for d,q in zip(dates,vals) if q or dense)
 return Series(code,'Security '+code,opening,vals[-1],len(tx),holdings,tuple(tx),tuple(checks))
def core(series,dates,other_checks=True,complete=True,global_errors=0):
 if not complete or global_errors or not other_checks:return False
 if len(dates)<2 or len(dates)>400:return False
 if series.count!=len(series.trades) or len({x[0] for x in series.holdings})!=len(series.holdings) or any(v<0 for d,v in series.holdings):return False
 if len({x.day for x in series.checks})!=len(series.checks) or any(not x.matches or x.day not in dates[1:] for x in series.checks):return False
 h=dict(series.holdings);check={x.day:x for x in series.checks};deltas={}
 for day,buy,sell in series.trades:
  if day is None or day<=dates[0] or day>dates[-1] or (buy is None and sell is None) or (buy is not None and buy<0) or (sell is not None and sell<0):return False
  k=dates[bisect_left(dates,day)];deltas[k]=deltas.get(k,0)+(buy or 0)-(sell or 0)
 prior=h.get(dates[0],0)
 if prior!=series.opening:return False
 for k in dates[1:]:
  close=h.get(k,0);delta=deltas.get(k,0)
  if prior+delta!=close:return False
  if k in check:
   if (check[k].prior,check[k].delta,check[k].closing)!=(prior,delta,close):return False
  elif prior or close or k in deltas:return False
  prior=close
 return prior==series.closing
def status(series,day,selected_qty,selected_name,dates,**kw):
 h=dict(series.holdings)
 if day not in h:return 'absent-or-unlinked'
 q=h[day]
 if not core(series,dates,**kw):return 'source-hold'
 if selected_qty is None:return 'unselected'
 if selected_qty<0 or selected_qty>q:return 'quantity-hold'
 if selected_name!=series.name+' ['+series.code+']':return 'name-hold'
 return 'ready'
stats=Counter()
for opening,a,b,dense,z in product(range(0,7),range(-6,7),range(-6,7),[False,True],[False,True]):
 s=make('A',opening,a,b,dense,z)
 if s is None:continue
 # Another independently valid security establishes the global date grid and
 # one genuinely nonempty check list even where this security is all-zero.
 dates=(0,4,9);assert core(s,dates)
 stats['valid_native_chains']+=1
 if 9 in dict(s.holdings):
  m=s.name+' [A]';assert status(s,9,s.closing,m,dates)=='ready'
  assert status(s,9,0,m,dates)=='ready'
  assert status(s,9,s.closing+1,m,dates)=='quantity-hold'
  assert status(s,9,0,'unrelated [A]',dates)=='name-hold'
  assert status(s,9,None,'',dates)=='unselected'
  stats['normal_asof_reports']+=1
 mutations=[replace(s,count=s.count+1),replace(s,opening=s.opening+1),replace(s,closing=s.closing+1),
            replace(s,trades=s.trades+((None,1,None),),count=s.count+1),replace(s,trades=s.trades+((0,1,None),),count=s.count+1),
            replace(s,trades=s.trades+((10,1,None),),count=s.count+1),replace(s,trades=s.trades+((1,-1,None),),count=s.count+1),
            replace(s,trades=s.trades+((1,None,None),),count=s.count+1)]
 if s.holdings:mutations += [replace(s,holdings=s.holdings+(s.holdings[0],)),replace(s,holdings=tuple((d,q+1 if i==0 else q) for i,(d,q) in enumerate(s.holdings)))]
 if s.checks:
  k=s.checks[0];mutations+=[replace(s,checks=s.checks+(k,)),replace(s,checks=(checked(k.day,k.prior+1,k.delta,k.closing+1),)+s.checks[1:]),replace(s,checks=(replace(k,reported=(k.prior,k.delta+1,k.closing)),)+s.checks[1:]),replace(s,checks=(replace(k,day=3),)+s.checks[1:])]
  if k.prior or k.delta or k.closing:mutations+=[replace(s,checks=s.checks[1:])]
 for bad in mutations:assert not core(bad,dates);stats['rejected_mutations']+=1
 if s.closing:
  assert not core(s,dates,other_checks=False);assert not core(s,dates,complete=False)
  stats['global_rejected_flags']+=2
 # Active zero net movement still requires the independent check row.
 n=replace(s,trades=s.trades+((2,5,None),(3,None,5)),count=s.count+2)
 if any(k.day==4 for k in s.checks):assert core(n,dates)
 else:assert not core(n,dates)
 stats['zero_net_active_check_contract']+=1
# Internal transfer and external inflow, ordinary stock/MMF, zero opening,
# explicit no-trade holdings, legacy no evidence, 400/401 dates.
cases=[
('ordinary',Series('A','Synthetic USD MMF',0,250,3,((0,0),(9,250)),((1,300,None),(1,50,None),(2,None,100)),(checked(9,0,250,250),)),(0,9),200),
('internal',Series('X','Synthetic fund',120,130,4,((0,120),(9,130)),((3,None,40),(3,40,None),(4,None,10),(5,20,None)),(checked(9,120,10,130),)),(0,9),70),
('external',Series('X','Synthetic fund',130,140,1,((0,130),(9,140)),((3,10,None),),(checked(9,130,10,140),)),(0,9),70),
('initial-holding',Series('A','Synthetic prior',9,9,0,((0,9),(4,9),(9,9)),(),(checked(4,9,0,9),checked(9,9,0,9))),(0,4,9),9),
('sparse',Series('B','Synthetic sparse',0,4,1,((9,4),),((8,4,None),),(checked(9,0,4,4),)),(0,4,9),2)]
for label,s,dates,q in cases:
 assert status(s,9,q,s.name+' ['+s.code+']',dates)=='ready'
 stats['named_compatibility_cases']+=1
 assert status(s,9,None,'',dates)=='unselected'
 assert not core(s,dates,complete=False)
 # older v1 literal raw-name comparator would reject these normal calculated keys.
 assert (s.name+' ['+s.code+']')!=s.name
 stats['v1_raw_name_false_hold']+=1
z=Series('B','Zero sparse',0,0,0,(),(),())
assert core(z,tuple(range(400))) and not core(z,tuple(range(401)))
stats['date_boundary_checks']+=2
# Cross-source observations: historical display name is distinct from the
# calculation identity. All sources of the same code must agree on raw label
# (preserved conservative rule), index identity and quantity.
A=Series('A','Indexed name',5,5,0,((0,5),(9,5)),(),(checked(9,5,0,5),))
for first_name,second_name,second_index,second_total,second_check,selected_count,selected_q,selected in product(
 ['Historical title','Indexed name'],['Historical title','Indexed name'],['Indexed name','Different index'],[5,6],[False,True],[0,1,2],[0,2,7],['Indexed name [A]','Historical title [A]']):
 codes=[A.code,A.code]
 values=[5,second_total];names=[first_name,second_name];identities=[A.name+' [A]',second_index+' [A]']
 valid=(len(set(values))==1 and len(set(names))==1 and len(set(identities))==1 and second_check)
 status='source-hold' if not valid else 'unselected' if not selected_count else 'quantity-hold' if selected_count!=1 or selected_q>5 else 'name-hold' if selected!=identities[0] else 'ready'
 if status=='ready':
  assert selected_count==1 and selected_q<=5 and selected=='Indexed name [A]' and second_index==A.name and second_total==5 and first_name==second_name and second_check
  stats['multi_source_ready']+=1
 elif status=='source-hold':stats['multi_source_source_hold']+=1
 else:stats['multi_source_other']+=1
 stats['multi_source_cases']+=1
e=dict(review='REVIEWED_LIMITED_INVENTORY_CHAIN_SCOPE',fixed_parent='b3e0c4d91c7cb612d9226678dbebb219bb87f6ff',patch_sha256=pin,pins=actual,stats=dict(stats),limitations=['Independent source contract model, not CLR or SQLite','Native parser historical fixture source only; C# and Windows NOT_RUN','No tax amount calculation or actual original validation'],source_hashes={'NativeLedger':blob(root.parent/'mmf-single-db-active-design-20261224-v2/fixed/NativeLedger.cs'),'AuditFixture':blob(root.parent/'mmf-recovery-test-20261222-1933/source/desktop/Mmf.Tests/AuditFixture.cs')})
(root/'D_V2.json').write_text(json.dumps(e,indent=2)+'\n');print(json.dumps(e))
