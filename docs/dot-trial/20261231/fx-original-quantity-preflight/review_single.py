"""Incremental single-journal review; pass four old/new source files to reuse elsewhere."""
from pathlib import Path
from subprocess import check_output
from collections import Counter
from itertools import product
from fractions import Fraction as F
import sys,json
d=Path(__file__).parent
a=d.parent/'mmf-31-1205-intake-a'/'single'
paths=[d/'Single',a/'FxSingleTransferIntake.cs',a/'FxMultipleTransferIntake.cs',a/'FxMixedProductPeriodTests.cs'] if len(sys.argv)==1 else list(map(Path,sys.argv[1:]))
ids=['f8ae6169f3f54dab29826f5bf09c58f24498a9ac','0e4f02e6679fcf05d64d0928164ea55169336d5c','ab04b38110130910241f1b0d0827016adbe0ed2a','3b74e7a1b16047eff4166320a88728d5a647b696']
assert [check_output(['git','hash-object',p],text=True).strip() for p in paths]==ids
old,new,helper,test=[p.read_text() for p in paths]
beg=new.index('\n            // The two independently valid cutoff windows')
end=new.index('\n        }\n        if(!Receipt',beg)
assert new[:beg-1]+new[end:]==old
assert 'if(transferWindowValid)' in new[beg:end] and new[beg:end].count('CheckSelectedInterval')==2
assert new.index('var x=Capture(input);')<new.index('var missing=MissingOrConflictingInputs(x);')<new.index('if(missing.Count!=0)throw new InvalidDataException')<new.index('var probe=explicitlySelectedExistingStore.InspectFxReviewForEdit')
assert 'internal static void CheckSelectedInterval(' in helper
assert 'Block(bad,"対象銘柄の原本数量照合")&&BeforeJournal(bad,"対象銘柄の原本数量照合")' in test
def one(b,e):
    # fixed date = day 5; (ticker,end day,reported previous,movement,ending)
    def row(code='X',day=5,p=b,q=e):
        return (code,day,p,q-p,q)
    r=row(); other=row('Y',5,7,8)
    return [[],[other],[r],[other,r],[r,other],[r,r],[r,row(day=2)],
            [row(day=2)],[row(p=b+1,q=e+1)],[row(q=e+F(1,10**12))],
            [('X',5,b,e-b,e+1)],[('Y',5,2,0,3),r]]
def classify(rs,b,e):
    algebra=bool(rs) and all(p+delta==q for _,_,p,delta,q in rs)
    selected=[r for r in rs if r[0]=='X']
    # Candidate order independent (source global checks first, then interval helper).
    new=algebra and len(selected)==1 and selected[0][1:]==(5,b,e-b,e)
    # Derive independent gold: find exactly one selected observation, with no extras
    # at any date, of both endpoints; posted delta follows from reconciliation.
    g=algebra and sum('X'==r[0] for r in rs)==1 and any((r[0],r[1],r[2],r[4])==('X',5,b,e) for r in rs)
    return algebra,new,g
count=Counter()
for b,e in [(0,0),(100,0),(0,100),(F(1,10**12),1),(2*10**12,2*10**12-1)]:
    p=[classify(rs,b,e) for rs in one(b,e)]
    for mixed,transfer in product(p,p):
        oldv,newv,gold=(x and y for x,y in zip(mixed,transfer))
        assert newv==gold and not(newv and not oldv)
        count['retained_ready' if newv else 'newly_held' if oldv else 'retained_hold']+=1
print(json.dumps(dict(count),sort_keys=True))
