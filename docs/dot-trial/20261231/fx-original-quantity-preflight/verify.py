"""Independent synthetic predicate comparison. Not C#, a provider, or a database test."""
from collections import Counter
from dataclasses import dataclass,replace as rep
from fractions import Fraction as Q
from itertools import product
from pathlib import Path
import json, subprocess, sys
base=Path(__file__).parent
# With no args run in the original review workspace. From another checkout supply
# 4 exact files: old multiple, old mixed, new multiple, new regression fixture.
if len(sys.argv)==5:
    old_multiple,old_mixed,new_multiple,new_fixture=map(Path,sys.argv[1:])
elif len(sys.argv)==1:
    A=base.parent/'mmf-31-1205-intake-a'
    old_multiple,old_mixed,new_multiple,new_fixture=base/'Multiple',base/'Mixed',A/'FxMultipleTransferIntake.cs',A/'FxMultipleTransferIntakeTests.cs'
else:
    raise SystemExit("usage: python verify.py old_multiple old_mixed new_multiple new_fixture")
def gitid(p):
    return subprocess.check_output(['git','hash-object',p], text=True).strip()
assert gitid(old_multiple)=='cf5f6df5fd5f67b8c648d47d9c2570ac8891b863'
assert gitid(old_mixed)=='363ce7f299968640b8e42928b535b36671517915'
want='5e320aa19e4efa7070ba2ee5291afdf6423de737'
assert gitid(new_multiple)==want
assert gitid(new_fixture)=='c0b52b0696edfeeb8e84023fe63f943fb0933f3c'
s=new_multiple.read_text(); b=old_multiple.read_text()
p=s[s.index('    // A valid check'):s.index('    static (FxMultiplePeriodInputs')]
s0=s.replace(p,'').replace('        CheckSelectedInterval(mixed,s.Code,x.Opening,x.Closing);\n','').replace('            CheckSelectedInterval(original,s.Code,t.Before!,t.After!);\n','')
assert b==s0 and s.count('CheckSelectedInterval(')==3
assert s.index('var (x,slices)=Prepare(input);')<s.index('foreach(var z in slices)z.Store.AcquireFxReferenceRead')
@dataclass(frozen=True)
class Row:
    code:str; day:int; first:Q; delta:Q; last:Q; rfirst:Q; rdelta:Q; rlast:Q
def row(code,t,b,e):
    return Row(code,t,b,e-b,e,b,e-b,e)
def old(rows):
    return all(r.first+r.delta==r.last and (r.first,r.delta,r.last)==(r.rfirst,r.rdelta,r.rlast) for r in rows)
def patched(rows,opening,closing,code,t):
    if not old(rows): return False
    one=[r for r in rows if r.code==code][:2]
    return len(one)==1 and (one[0].day,one[0].first,one[0].last,one[0].delta)==(t,sum(opening),sum(closing),sum(closing)-sum(opening))
def oracle(rows,opening,closing,code,t):
    # Independent formulation matching downstream selected observations, only after all rows reconcile.
    return old(rows) and Counter((r.code,r.day,r.first,r.last) for r in rows if r.code==code)==Counter([(code,t,sum(opening),sum(closing))])
def cases(o,c,t):
    b,e=sum(o),sum(c);r=row('selected',t,b,e); p=row('peer',t,3,4);badp=rep(p,rdelta=99)
    return {
     'single':[r], 'peer-before':[p,r],'peer-after':[r,p],'two-duplicated-unselected':[p,p,r],
     'empty':[],'peer-only':[p],'duplicated':[r,p,r],'wrong-code':[rep(r,code='other')],
     'wrong-date':[rep(r,day=t-1)],'shifted-prior-and-closing':[row('selected',t,b+1,e+1)],
     'shifted-delta-and-closing':[row('selected',t,b,e+1)],'shifted-prior-and-delta':[row('selected',t,b+Q(1,10**12),e)],
     'reported-mismatch':[rep(r,rfirst=b+1)],'bad-other-row':[r,badp],
     'valid-row-on-other-date-too':[r,rep(r,day=t+1)],'exact-row-plus-invalid-amount':[r,rep(p,rfirst=99)]}
C=Counter(); joint=Counter();variants={}
for o,c,t in [((0,0),(1,0),366),((7,2),(3,6),1),((0,1000000000000),(1000000000000,0),17),
 ((1000000000000,1000000000000),(0,0),360),((Q(1,10**12),4),(1,Q(31,10**12)),201)]:
    data=cases(o,c,t); coll=[]
    for name,rows in data.items():
        pred=patched(rows,o,c,'selected',t); orig=old(rows); truth=oracle(rows,o,c,'selected',t)
        assert pred==truth and not(pred and not orig)
        state='preserved_ready' if pred else ('newly_held' if orig else 'already_held')
        C[state]+=1;variants[name]=state;coll.append((orig,pred,truth))
    # Each 3-observation combination simulates one mixed and two distinct journals.
    for obs in product(coll,repeat=3):
        initial,actual,gold=(all(c) for c in zip(*obs))
        assert actual==gold
        joint['ready' if actual else ('newly_held' if initial else 'already_held')]+=1
print(json.dumps({'single_observations':dict(C),'three_slots':dict(joint),'controls':variants,'product_blob':want},sort_keys=True))
