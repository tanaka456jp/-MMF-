"""Independent source contract model for strict native history reference paths.
No CLR, DB, original documents or accounting results. All data synthetic."""
from pathlib import Path
from dataclasses import dataclass,replace
from itertools import product
from bisect import bisect_left
from collections import Counter
import json,hashlib,shutil,tempfile,subprocess,sys,re
root=Path(__file__).resolve().parent
@dataclass(frozen=True)
class Case:
 opening:int;closing:int;rows:tuple;holdings:tuple;checks:tuple;index_count:int
 dates:tuple=(0,5,10)
def cp(day,p,d,q):return(day,p,d,q,(p,d,q))
def old_gate(c):
 dates=c.dates
 if len(dates)<2 or c.index_count!=len(c.rows) or not c.rows or len(c.checks)!=len(dates)-1:return False
 # Existing strict paths check exactly all dates, but not holdings quantities.
 if sorted(k[0] for k in c.checks)!=list(dates[1:]):return False
 prior=c.opening;start=dates[0]
 for day,p,de,q,r in sorted(c.checks):
  if r!=(p,de,q) or p+de!=q or any(t[0]<=dates[0] or t[0]>dates[-1] for t in c.rows):return False
  delta=sum(b-s for d,b,s in c.rows if start<d<=day)
  if (p,de,q)!=(prior,delta,prior+delta):return False
  prior=q;start=day
 return prior==c.closing
def raw_chain(c):
 if len(c.dates)>400 or len({d for d,q in c.holdings})!=len(c.holdings) or any(q<0 for d,q in c.holdings):return False
 # Shared helper indexes raw holdings, preserving explicit NativeLedger sparse-zero policy.
 h=dict(c.holdings);cpby={k[0]:k for k in c.checks};deltas={}
 for d,b,s in c.rows:
  if d<=c.dates[0] or d>c.dates[-1] or b<0 or s<0:return False
  k=c.dates[bisect_left(c.dates,d)];deltas[k]=deltas.get(k,0)+b-s
 prior=h.get(c.dates[0],0)
 if c.opening!=prior:return False
 for day in c.dates[1:]:
  q=h.get(day,0);de=deltas.get(day,0)
  if prior+de!=q:return False
  chk=cpby.get(day)
  if chk is None:
   if prior or q or day in deltas:return False
  elif chk[1:4]!=(prior,de,q):return False
  prior=q
 return prior==c.closing
new_gate=lambda c:old_gate(c) and raw_chain(c)
counts=Counter()
for op,a,b,pair,dense in product(range(7),range(-5,6),range(-5,6),[0,1],[0,1]):
 mid=op+a;end=mid+b
 if min(op,mid,end)<0:continue
 # Model internal paired transfers (net zero) or external inflow/outflow/ordinary.
 rows=tuple((d,max(de,0),max(-de,0)) for d,de in [(3,a),(8,b)] if de)
 if pair:rows=rows+((2,0,3),(2,3,0))
 if not rows:continue
 holds=tuple((d,q) for d,q in [(0,op),(5,mid),(10,end)] if dense or q)
 checks=(cp(5,op,a,mid),cp(10,mid,b,end))
 c=Case(op,end,rows,holds,checks,len(rows))
 assert old_gate(c) and new_gate(c)
 counts['valid_strict_history']+=1
 if len(holds)<3:counts['valid_sparse_zero_history']+=1
 for date,quantity in holds:
  # Wrong amount, negative holding, duplicate or omission. Sibling dates preserve
  # source date grid, so selected-code data absence is independently checked.
  variants=[tuple((d,q+1 if d==date else q) for d,q in holds),
            tuple((d,-1 if d==date else q) for d,q in holds),
            holds+((date,quantity),)]
  if quantity:variants.append(tuple((d,q) for d,q in holds if d!=date))
  for h in variants:
   x=replace(c,holdings=h)
   assert old_gate(x) and not new_gate(x)
   counts['old_wrong_accept_new_hold']+=1
   # External Legacy path is unchanged, not claimed corrected.
   counts['legacy_not_claimed_fixed']+=1
 # Existing mandatory selected check date completeness remains untouched,
 # including sparse inactive zero dates: a missing strict check stays HOLD.
 for missing in checks:
  x=replace(c,checks=tuple(k for k in checks if k!=missing))
  assert not old_gate(x) and not new_gate(x)
  counts['old_missing_check_hold_preserved']+=1
 for bad in [replace(c,checks=checks+(checks[0],)),replace(c,checks=(cp(3,op,a,mid),checks[1])),
             replace(c,checks=(cp(5,op+1,a,mid+1),checks[1])),replace(c,checks=(checks[0],cp(10,mid,b,end+1)))]:
  assert not old_gate(bad) and not new_gate(bad);counts['existing_check_guard_preserved']+=1
# Actual fixture numerical projections read from known synthetic C# test source.
named=[
 ('externalFX',20,50,((3,40,0),(8,0,10))),
 ('internal',120,110,((3,0,40),(3,40,0),(8,0,10))),
 ('internalGrouped',120,110,((3,0,15),(3,10,0),(3,0,25),(3,30,0),(8,0,10))),
 ('mixedInternalExternal',120,130,((3,0,40),(3,40,0),(8,0,10),(9,20,0))),
 ('nextAnnual',130,140,((8,10,0),)),
 ('thirdAnnual',140,145,((8,5,0),)),
 ('corporateSplit',120,250,((1,10,0),(3,100,0),(3,30,0),(8,0,10))),
 ('internalBuyCorrected',120,130,((3,0,40),(3,40,0),(8,10,0)))]
for name,op,end,rows in named:
 c=Case(op,end,rows,((0,op),(10,end)),(cp(10,op,end-op,end),),len(rows),(0,10))
 assert old_gate(c) and new_gate(c),name
 counts['named_existing_fixture_normal']+=1
 if name=='internalBuyCorrected':
  stale=replace(c,holdings=((0,120),(10,110)))
  assert old_gate(stale) and not new_gate(stale)
  counts['old_positive_test_stale_fixture_hold']+=1
# Model complete check coverage on limit. Existing native source parser limits 400.
ds=tuple(range(400)); rows=((1,1,0),)
c=Case(0,1,rows,tuple((d,1) for d in ds[1:]),tuple(cp(d,0 if d==1 else 1,1 if d==1 else 0,1) for d in ds[1:]),1,ds)
assert new_gate(c)
ds2=tuple(range(401)); c2=replace(c,dates=ds2,checks=c.checks+(cp(400,1,0,1),),holdings=c.holdings+((400,1),))
assert old_gate(c2) and not new_gate(c2)
counts['date_bound_checks']+=2
print(json.dumps(dict(counts)))
(root/'MODEL.json').write_text(json.dumps(dict(counts),indent=2)+'\n')
# Bind exact C# function bodies to the two modeled gates, and prove that the
# only product edits are input-array capture plus one raw-chain call (and
# internal visibility of the already independently reviewed shared helper).
src=root.parent/'mmf-native-history-chain-20261224'
names=['Mmf.Core/CustomerGeneralUnits.cs','Mmf.Core/ExternalHistory.cs','Mmf.Core/InternalHistory.cs','Mmf.Tests/Program.cs']
expected=['31f6955ea19abf6eb04149a0f462cb8c3635eaa7','52c2503626c75fe6765615988da1d00a5cec9521','f31c00f75c0c3ad7e0e4a89325a230bd36ece998','b19d03e71ef6c2d4dbf721b6feb551b801f44331']
def blob(b):return hashlib.sha1(f'blob {len(b)}\0'.encode()+b).hexdigest()
pins={};basepins={}
for file,expect in zip(names,expected):
 p=src/'candidate/desktop'/file; b=src/'base/desktop'/file
 pins[file]=blob(p.read_bytes());basepins[file]=blob(b.read_bytes());assert pins[file]==expect
old=(src/'base/desktop'/names[0]).read_text();new=(src/'candidate/desktop'/names[0]).read_text()
assert new==old.replace('    static bool InventoryChain(','    internal static bool InventoryChain(')
for f in names[1:3]:
 old=(src/'base/desktop'/f).read_text();new=(src/'candidate/desktop'/f).read_text()
 diff=[l for l in __import__('difflib').unified_diff(old.splitlines(keepends=True),new.splitlines(keepends=True),n=0)]
 removals=[l for l in diff if l.startswith('-') and not l.startswith('---')]
 adds=[l[1:] for l in diff if l.startswith('+') and not l.startswith('+++')]
 assert not removals
 for row in adds:new=new.replace(row,'',1) if new.count(row)==1 else new # exact reconstruction checked via difflib below
 old=(src/'base/desktop'/f).read_text();new=(src/'candidate/desktop'/f).read_text()
 assert len(adds)==7
 anchor='if(!legacy)' if 'External' in f else ''
 chain=anchor+'Need(WorkStore.InventoryChain(securities,rows,p.Holdings.Where(h=>h.Code==code).ToArray(),'
 assert chain in new
 assert anchor+'p=p with {Securities=p.Securities.ToArray(),Rows=p.Rows.ToArray(),Holdings=p.Holdings.ToArray(),' in new
 assert 'Checks=p.Checks.ToArray(),CheckIssues=p.CheckIssues.ToArray()};' in new
 assert new.index('p=p with {Securities')<new.index('var securities=p.Securities.Where')<new.index(chain)<new.index('var events=new List<SecurityEvent>')
 assert 'checkpoints.Length==dates.Length-1&&checkpoints.Select(x=>x.Date).SequenceEqual(dates.Skip(1))' in new
 assert 'Need(cp.Prior==prior&&cp.Delta==delta&&cp.Closing==prior+delta' in new
 assert ('SpecialCalculation.Run(key,general,specific,events.OrderBy(e=>e.Date).ThenBy(e=>e.Sequence))' in new or 'SpecialCalculation.Run(key,general,specific,events.OrderBy(x=>x.Date).ThenBy(x=>x.Sequence))' in new)
 if 'External' in f:
  assert 'RunCore(p,code,general,specific,confirmedLegs,confirmed,new FxTable([]),true).History' in new
  assert 'RunCore(p,code,general,specific,confirmedLegs,confirmed,table,false,overrides)' in new
 # Every insertion is exactly the capture + guard; no removal to existing
 # FX, approval, basis, event ordering or result checks.
program=(src/'candidate/desktop'/names[-1]).read_text()
assert program.count('raw selected holdings must agree with independent quantity chain')==2
assert 'Holdings=[missingInternalYen.Holdings[0],missingInternalYen.Holdings[1] with {Quantity=130}]' in program
for text in ['fxExternalPreview.Holdings[0] with {Quantity=21}','fxExternalPreview.Holdings[1] with {Quantity=51}','fxExternalPreview.Holdings[1] with {Code="OTHER"}','fxExternalPreview.Holdings[1] with {Quantity=-1}','..fxExternalPreview.Holdings,fxExternalPreview.Holdings[1]',
'internalPreview.Holdings[0] with {Quantity=121}','internalPreview.Holdings[1] with {Quantity=111}','internalPreview.Holdings[0] with {Code="OTHER"}','internalPreview.Holdings[1] with {Quantity=-1}','..internalPreview.Holdings,internalPreview.Holdings[0]']:assert text in program
# Read candidate-minus-base as a standalone patch, replay without fuzzy
# modifications in new scratch; no repository/index writes.
diff=subprocess.run(['git','diff','--no-index','--','base/desktop','candidate/desktop'],cwd=src,capture_output=True)
assert diff.returncode==1
patch=diff.stdout.replace(b'a/base/desktop/',b'a/desktop/').replace(b'b/candidate/desktop/',b'b/desktop/')
indpatch=root/'INDEPENDENT_REPLAY.patch';indpatch.write_bytes(patch)
with tempfile.TemporaryDirectory(dir=root) as d:
 r=Path(d)/'cold';shutil.copytree(src/'base',r)
 subprocess.run(['git','apply','--check',indpatch],cwd=r,check=True);subprocess.run(['git','apply',indpatch],cwd=r,check=True)
 for f in names:assert blob((r/'desktop'/f).read_bytes())==pins[f]
e=dict(review='REVIEWED_LIMITED_STRICT_NATIVE_HOLDINGS_CHAIN',fixed_parent='56d757a24990432c2ba70f1e7c65dcdca28d859c',independent_patch_sha256=hashlib.sha256(patch).hexdigest(),basepins=basepins,pins=pins,cases=dict(counts),scope='Selected-code raw holdings vs index opening/closing, every existing strict checkpoint, actual dated rows. Existing modern FX/JPY and internal reference guard only. Independent arrays copied before use; not a proof of atomic concurrent input or genuine source.',limitations=['ExternalHistory.Run legacy JPY route intentionally unchanged and not claimed corrected','No whole-source other-code authenticity proof; selected-code contract only','Source-bound independent synthetic model, not actual C# execution','Windows, DB, real originals, tax calculation NOT_RUN; no GitHub writes'])
(root/'D_FINAL.json').write_text(json.dumps(e,indent=2)+'\n');print(json.dumps(e))
