"""Synthetic disposal fault matrix. This is a specification oracle and NOT C#/Windows file I/O."""
from itertools import product
from collections import Counter
import json
stats=Counter()
for n in [2,3,4]:
    for progress in range(2*n+1):
        # 1 inspection then 1 pinned read handle per source, all acquired so far are owned.
        for fail_body in [False,True]:
            if progress!=2*n and not fail_body:continue
            for faults in product([False,True],repeat=progress):
                held=list(range(progress));calls=[];faults_seen=[]
                while held:
                    i=held.pop()
                    try:
                        calls.append(i)
                        if faults[i]:raise ValueError(i)
                    except ValueError as e:
                        faults_seen.append(e.args[0])
                err='primary' if fail_body else (faults_seen[0] if faults_seen else None)
                view=not fail_body and not faults_seen
                assert calls==list(reversed(range(progress))) and len(set(calls))==progress
                assert view==(not fail_body and not any(faults) and progress==2*n)
                assert err==('primary' if fail_body else next((i for i in reversed(range(progress)) if faults[i]),None))
                stats['cases']+=1;stats['views' if view else 'holds']+=1
                stats['dispose_attempts']+=len(calls)
                if sum(faults)>1:stats['multiple_dispose_failures']+=1
                if fail_body and any(faults):stats['primary_and_cleanup_failure']+=1
print(json.dumps(stats,indent=2))
