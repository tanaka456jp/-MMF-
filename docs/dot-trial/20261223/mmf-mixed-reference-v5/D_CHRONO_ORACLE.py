import pathlib
SOURCE=pathlib.Path("FxMixedProductPeriod.cs").read_text(encoding="utf-8")
HELPER=pathlib.Path("FxProductPeriodReplay.cs").read_text(encoding="utf-8")
from itertools import product
from collections import Counter
import re
# Do not execute production C#. Verify the candidate's source predicates before applying a small exhaustive independent day-set test.
assert 't.Receipt!.Value<z.Before.Cut.Date||t.Date>z.After.Cut.Date' in SOURCE
assert 'z.Before.Cut.Date>last&&z.After.Cut.Date<closing.Cut.Date' in SOURCE
assert 'f.TradeDate>settled&&f.SettlementDate>=f.TradeDate&&f.SettlementDate<=through' in HELPER
c=Counter()
for st1,en1,st2,en2 in [(1,3,8,10),(4,5,8,9),(2,6,7,11)]:
 for buy,sb,sell,ss in product(range(14),repeat=4):
  # C# sorts by TradeDate, then enforces last settlement. Market time cannot be reconstructed on same days.
  dates=sorted([(buy,sb),(sell,ss)])
  source=(0<dates[0][0]<=dates[0][1]<=13 and dates[0][1]<dates[1][0]<=dates[1][1]<=13
        and all(r<a or t>b for t,r in dates for a,b in [(st1,en1),(st2,en2)]))
  receipt_period={(j) for j in range(st1,en1+1)}|set(range(st2,en2+1))
  oracle=(all(1<=t<=r<=13 for t,r in dates)
    and not set(range(dates[0][0],dates[0][1]+1)).intersection(range(dates[1][0],dates[1][1]+1))
    and not receipt_period.intersection(set(range(buy,sb+1))|set(range(sell,ss+1))))
  assert source==oracle,(dates,st1,en1,st2,en2)
  c['ordered_disjoint' if source else 'unresolved_or_overlapping']+=1
print(dict(c))
