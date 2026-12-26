"""Independent source binding + all shuffle orders of managed Append/Dispose, not native C#."""
from pathlib import Path
from itertools import combinations
from hashlib import sha1
from collections import Counter
import json
here=Path(__file__).resolve().parent
src=here.parent/'mmf-lease-race-20261224-1105'
def blob(x):
    return sha1(b'blob '+str(len(x)).encode()+b'\0'+x).hexdigest()
def data(p):return p.read_bytes()
def braces(s,start):
    opening=s.index('{',start);level=0
    for i,c in enumerate(s[opening:],opening):
        level+=(c=='{')-(c=='}')
        if level==0:return s[opening+1:i]
    raise ValueError
expected={'ManualFxProbeFixture.cs':'93f6342c04e4bd2af4350416ec527f93544f211d','ManualFxReviewStore.cs':'c0afdafd810d995d0654f547399615e0dfd0bbc4'}
assert {p:blob(data(src/'candidate'/p)) for p in expected}==expected
old,new=[(src/v/'ManualFxReviewStore.cs').read_text() for v in ['base','candidate']]
s=braces(new,new.index('lock(lease!.SyncRoot)'))
assert s.index('lease.Open')<s.index('AppendFxCore(') and 'return new(false' in s
d=braces(new,new.index('lock(SyncRoot)'));assert d.index('handle=null')<d.index('held?.Dispose()')
core='    FxReviewReceipt AppendFxCore('
assert old[old.index(core):]==new[new.index(core):]
f=(src/'candidate'/'ManualFxProbeFixture.cs').read_text();assert f.index('using(held)')<f.index('held!.Dispose()')<f.index('var closed=')<f.index('closed.Receipt==null')
def schedules(protected):
    A=['enterA','validate','openDb','commit','exitA'];D=['enterD',*(['detach','close'] if protected else ['close','detach']),'exitD']
    c=Counter()
    for ai in combinations(range(len(A)+len(D)),len(A)):
        ga=iter(A);gd=iter(D);seq=[next(ga) if j in ai else next(gd) for j in range(9)]
        owner=None;field=True;handle=True;ok=None;stale=False
        for step in seq:
            if step.startswith('enter') and protected:
                if owner is not None:break
                owner=step[-1]
            elif step.startswith('exit') and protected:owner=None
            elif step=='detach':field=False
            elif step=='close':handle=False
            elif step=='validate':ok=field
            elif step in ('openDb','commit') and ok and not handle:stale=True
        else:c['stale_commit' if stale else ('valid_commit' if ok else 'rejected')]+=1
    return dict(sorted(c.items()))
v0,v1=schedules(False),schedules(True)
assert v0['stale_commit']>0 and 'stale_commit' not in v1 and v1=={'rejected':1,'valid_commit':1}
report={'scope':'read-only source diff plus Python competing-thread schedule model; fixture NOT_RUN','candidate_git_blob':expected,'valid_completed_schedules_pre':v0,'valid_completed_schedules_post':v1,'native_CSharp_SQLite_Windows':'NOT_RUN','sequential_fixture_detects_original_race':False,'same_thread_reentrancy_tested':False}
print(json.dumps(report,indent=2))
