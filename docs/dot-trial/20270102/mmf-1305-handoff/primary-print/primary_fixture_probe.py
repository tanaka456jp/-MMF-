"""Actual fixed C# source/date contract model, no CLR or Excel execution."""
from datetime import date
from fractions import Fraction
from pathlib import Path
import json
s=Path(__file__).with_name("fixed-base-PrintFixture.cs").read_text()
scope=Path(__file__).with_name("failed-Scope.cs").read_text()
assert 'p.Trades.Max(t=>t.Date)' in scope and 'end>range.End' in scope
assert 'new DateOnly(2024,1,1)' in s and 'new DateOnly(2025,9,30)' in s and 'new DateOnly(2025,1,9)' in s
start=date(2024,1,1); cutoff=date(2025,9,30)
trades=[(start,"general",300,45000),(start,"specific",50,8000),(date(2025,1,9),"general",-100,17000)]
range_end=max(x[0] for x in trades)
assert cutoff>range_end
selected=[x for x in trades if start<=x[0]<=range_end]
assert selected==trades
quantity={"general":Fraction(0),"specific":Fraction(0)}
basis=quantity.copy()
for _,account,q,amount in selected:
    if q>0:
        quantity[account]+=q
        basis[account]+=amount
    else:
        basis[account]-=basis[account]*(-q)/quantity[account]
        quantity[account]+=q
assert sum(quantity.values())==250 and basis["general"]/quantity["general"]==150
print(json.dumps({"old_scope_admission":False,"fixture_selection_end":str(range_end),
"reconciled_report_cutoff":str(cutoff),"new_scope_date_admission_model":True,
"transaction_count":len(selected),"total_closing_quantity":str(sum(quantity.values())),
"general_reference_yen_unit":str(basis["general"]/quantity["general"]),
"CLR":"NOT_RUN","Windows":"NOT_RUN","Excel":"NOT_RUN","PDF":"NOT_RUN"},indent=2))
