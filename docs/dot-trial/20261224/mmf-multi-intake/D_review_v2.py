"""Source-contract and independent arithmetic/schedule models; not C#/Windows or SQLite execution."""
from fractions import Fraction as F
from itertools import product, permutations
from pathlib import Path
from hashlib import sha1
import json
root=Path(__file__).resolve().parent.parent/'mmf-multi-intake-20261224-1105'
core=root/'candidate/desktop/Mmf.Core'
names=['FxMultipleTransferIntake.cs','FxSingleTransferIntake.cs','FxMixedProductPeriod.cs','ManualFxReviewStore.cs','FxProductPeriodReplay.cs','FxMixedPeriodPreview.cs']
t={n:(core/n).read_text() for n in names}
M,S,V,DB,P,Q=(t[n] for n in names)
def order(src,*need):
    pos=0
    for s in need: pos=src.index(s,pos)+len(s)
order(M,'Prepare(input)','new Stack<IDisposable>(checked(2*slices.Length))','z.Store.AcquireFxReferenceRead(x.Selection,z,locks);','return FxMixedPeriodPreview.FromOriginals','catch{failed=true;throw;}','finally','while(locks.TryPop(out var held))','try{held.Dispose();}catch(Exception){closeFailed=true;}','if(closeFailed&&!failed)throw new InvalidDataException')
order(M,'!OperatingSystem.IsWindows()','InspectFxReviewForEdit','if(inspection!=null)locks.Push(inspection)','!state.Active.ContainsKey(z.ActiveId)','locks.Push(new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read,128))','ProbeFxReview(','again.Head!=z.PinnedHead')
order(DB,'var fingerprint=FxLedger(','FileAttributes.ReparsePoint','new[]{"-wal","-shm","-journal"}','FileShare.Read,128','header[18]!=1||header[19]!=1','retained=new FileStream','FxOpen(false)','var s=schema?FxScan','if(knownHead!=null&&s.Head!=knownHead)')
order(V,'var snapshot=z.Store.RestoreFxReview','snapshot.Active.ContainsKey(z.ActiveId)','o.Date==e.Basis.Date','o.Units==e.Basis.Units','o.ForeignCarry==e.Basis.ForeignProof!.Carried','o.YenCarry==e.Basis.Yen','t.Receipt!.Value<z.Before.Cut.Date||t.Date>z.After.Cut.Date','general==z.Before.General&&specific==z.Before.Specific','new TransferEvent','general==z.After.General&&specific==z.After.Specific','general==closing.General&&specific==closing.Specific','foreach(var z in slices)Need(z.Store.RestoreFxReview','return new(closing.Cut.Date')
assert S.replace('internal static bool Receipt','static bool Receipt')==(root/'base/desktop/Mmf.Core/FxSingleTransferIntake.cs').read_text()
assert all(x in M for x in ['MixedOwnerAndCustodianChecked&&x.IndependentSettlementsChecked','x.CompleteIndependentInventoryChecked','j.OriginalOwnerAndCustodianChecked','Receipt(t,out var head,out var id)&&moves.Remove(id,out var movement)','movement.Date>t.Before!.Cut.Date&&movement.Date<=t.After!.Cut.Date','last<z.Before.Cut.Date','x.Product.TransferHeader==ordered[0].Header'])
assert all(x not in M for x in ['FxOpen(true)','AppendFxReview(','.Save(','new TransferEvent(', 'FileAccess.ReadWrite', 'Task.Run(', 'Directory.Create'])
assert all(x in V for x in ['Add(o.InventorySource)','Add(e.Basis.Source)','Add(e.Debit.Source)','Add(e.Credit.Source)','Add(e.Basis.ForeignProof!.ContinuitySource!)'])
assert '参考照合のみ・申告未採用' in Q
# Independent time predicates: closed settlement intervals must share no day with either full proof window.
wins=[(1,3),(8,10)]
guard=lambda trade,settle: 0<trade<=settle<=16 and all(settle<a or trade>b for a,b in wins)
n_ok=n_bad=0
for t0,t1 in product(range(-2,19),repeat=2):
    expected=(0<t0<=t1<=16 and not set(range(t0,t1+1)).intersection({1,2,3,8,9,10}))
    assert guard(t0,t1)==expected
    if expected:n_ok+=1
    else:n_bad+=1
# Independent ownership per stable transfer ID, never pair by array position or shared path.
# Each vault has one current active id per selected owner+code; journal copies cannot add a second ID.
receipt_ok=receipt_hold=0
for r in (2,3):
    ids=range(r)
    for rs in permutations(ids):
        for inv in permutations(ids):
            for stores in product(ids,repeat=r):
                for cancelled in (None,*ids):
                    actual=len(set(inv))==r and all(stores[k]==rs[k] and cancelled!=rs[k] and rs[k] in inv for k in range(r))
                    expect=rs==stores and cancelled is None
                    assert actual==expect
                    if actual:receipt_ok+=1
                    else:receipt_hold+=1
# Multiple distinct historical carry amounts (never market replacements). Compare per-step ledgers and
# account totals in the 3 dimensions with direct contribution arithmetic across two product quote units.
def add(a,b):return tuple(x+y for x,y in zip(a,b))
def sub(a,b):return tuple(x-y for x,y in zip(a,b))
n=mut=0
for unit,q1,q2,rate1,rate2,y1,y2,sold in product([1,100],[2,4],[1,2],[10,12],[14,16],[100,111],[136,141],[1,2]):
    g=(F(0),)*3;s=(F(20*unit),F(300),F(3000));o=s
    e1=(F(q1*unit),F(q1*rate1),F(q1*y1))
    e2=(F(q2*unit),F(q2*rate2),F(q2*y2))
    buy=(F(3*unit),F(53),F(599))
    for e in (e1,buy,e2):
        total=add(g,s)
        if e==buy:s=add(s,buy);assert add(g,s)==add(total,buy)
        else:g=add(g,e);s=sub(s,e);assert add(g,s)==total
    ratio=F(sold*unit,g[0]);g2=tuple(v*(1-ratio) for v in g)
    expected_g=tuple((a+b)*F(q1+q2-sold,q1+q2) for a,b in zip(e1,e2))
    expected_s=tuple(i+j-a-b for i,j,a,b in zip(o,buy,e1,e2))
    assert (g2,s)==(expected_g,expected_s)
    for i in range(6):
        bad=list((*g2,*s));bad[i]+=F(1,100)
        assert tuple(bad)!=(*expected_g,*expected_s)
        mut+=1
    n+=1
def blob(path):
    b=path.read_bytes()
    return sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
print(json.dumps(dict(snapshot={n:blob(core/n) for n in names},test_pins={p.name:blob(p) for p in sorted((core.parent/'Mmf.Tests').glob('*.cs'))},time_intervals=[n_ok,n_bad],receipt_combinations=[receipt_ok,receipt_hold],quantity_foreign_yen_scenarios=n,independent_final_mutations=mut,limits='source + independent Python only; no C#/Windows/SQLite/GUI/customer data'),indent=2))
