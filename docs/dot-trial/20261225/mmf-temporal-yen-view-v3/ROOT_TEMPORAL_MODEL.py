"""Independent source-model comparison; no C#/Windows or DB access."""
from itertools import combinations,product,permutations
from collections import Counter
import json
# Boundary integer day representation of DateOnly order, not a tax calculator.
from_day,through=0,8
intervals=[(a,b) for a in range(1,through+1) for b in range(a,through+1)]
windows=[(a,b) for a in range(1,through) for b in range(a+1,through)]
two_windows=[(a,b) for a,b in combinations(windows,2) if a[1]<b[0]]
def final_old(rows,ws):
    last=from_day
    for row,trade,receipt in sorted(rows,key=lambda r:(r[1],r[0])):
        if not (trade>last and receipt>=trade and receipt<=through):return False
        if not all(receipt<before or trade>after for before,after in ws):return False
        last=receipt
    return True
def diagnostic(rows,ws):
    order=[];move=[];last=from_day
    for row,trade,receipt in sorted(rows,key=lambda r:(r[1],r[0])):
        if not (trade>last and receipt>=trade and receipt<=through):order.append(row)
        if any(not (receipt<before or trade>after) for before,after in ws):move.append(row)
        last=max(last,receipt)
    return order,move
counts=Counter()
for ws in [(w,) for w in windows]+two_windows:
    for pairs in product(intervals, repeat=2):
        rows=[(90,*pairs[0]),(91,*pairs[1])]
        old=final_old(rows,ws);o,m=diagnostic(rows,ws)
        assert old==(not o and not m)
        assert diagnostic(list(reversed(rows)),ws)==(o,m)
        counts['cases']+=1;counts['valid' if old else 'held']+=1
        if o and m:counts['both']+=1
        elif o:counts['ordinary_only']+=1
        elif m:counts['transfer_only']+=1
        if len(ws)==2:counts['two_windows']+=1
# Independent exhaustive all-earlier interval comparison (three valid rows).
for pairs in product(intervals,repeat=3):
    rows=[(90+i,*pair) for i,pair in enumerate(pairs)]
    sorted_rows=sorted(rows,key=lambda r:(r[1],r[0]))
    expected=[row for i,(row,trade,receipt) in enumerate(sorted_rows)
              if any(trade<=older_receipt for _,_,older_receipt in sorted_rows[:i])]
    o,m=diagnostic(rows,[])
    assert o==expected and not m
    assert final_old(rows,[])==(not expected)
    counts['all_earlier']+=1
# Explicit single day and endpoint behavior, robust to malformed intervals
# (the real caller validates individual source rows first).
for row in [(90,1,1),(90,2,2),(90,3,3),(90,4,4),(90,5,5),(90,6,6),
            (90,0,1),(90,3,2),(90,8,9),(90,8,8)]:
    old=final_old([row],[(3,5)]);o,m=diagnostic([row],[(3,5)])
    assert old==(not o and not m)
    counts['boundary']+=1
# Dense report never prints more than twelve row IDs sorted; input remains unchanged.
rows=[(i,1,1) for i in range(1,30)]
o,m=diagnostic(rows,[(1,2)])
assert sorted(o)[:12]==list(range(2,14)) and sorted(m)[:12]==list(range(1,13))
print(json.dumps(dict(counts,modelOnly=True,CSharp="NOT_RUN",Windows="NOT_RUN",authority="NONE"),sort_keys=True))
