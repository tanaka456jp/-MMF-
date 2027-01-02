# Root independent limited selected holdings comparison, no CLR or real records.
from itertools import product
import json
normal=reject=old_accepted=0
for opening,deltas in product(range(4),product(range(-2,3),repeat=2)):
    q0=opening;q1=q0+deltas[0];q2=q1+deltas[1]
    if min(q1,q2)<0: continue
    expected=(q0,q1,q2)
    for actual in product(range(-1,8),repeat=3):
        # Old reported selected checkpoint/index/carry are self-consistent,
        # actual source holding numbers are not bound to them.
        old=True
        new=all(x>=0 for x in actual) and actual[0]==q0 and all(actual[i]+deltas[i]==actual[i+1] for i in range(2)) and actual[-1]==q2 and actual==expected
        assert new==(actual==expected)
        normal+=new; reject+=not new; old_accepted+=old and not new
print(json.dumps(dict(normal=normal,rejected=reject,old_accepted_invalid=old_accepted,scope="synthetic comparison only, no .NET")))
