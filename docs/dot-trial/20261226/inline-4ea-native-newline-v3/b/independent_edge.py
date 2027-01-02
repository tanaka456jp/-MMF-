"""Bounded signed display boundary oracle. Fractions + separate decimal quantizer, not native CLR."""
from fractions import Fraction as F
from decimal import Decimal as D, localcontext, ROUND_HALF_EVEN
from pathlib import Path
import json
h=Path(__file__).resolve().parent
base=(h/'base/desktop/Mmf.Core/ReferenceReports.cs').read_text()
candidate=(h/'cold/desktop/Mmf.Core/ReferenceReports.cs').read_text()
assert candidate==base.replace('value==0&&balance.YenCost>0?', 'value==0&&balance.YenCost!=0?')
assert base.count('value==0&&balance.YenCost>0?')==1
tick=F(1,10**28); mx=2**96-1
cases=[
 ('neg-under',-tick,4,'sub'),('neg-half',-2*tick,4,'sub'),('neg-over-half',-3*tick,4,-tick),
 ('neg-one',-tick,1,-tick),('pos-under',tick,4,'sub'),('pos-half',2*tick,4,'sub'),('pos-over-half',3*tick,4,tick),('pos-one',tick,1,tick),
 ('true-zero',0,4,0),('signed-zero',D('-0E-28'),4,0),('zero-quantity',-tick,0,'missing'),
 ('neg-overflow',-mx,F(1,10),'overflow'),('pos-overflow',mx,F(1,10),'overflow'),
 ('ordinary',12345,8,F(12345,8)),('post-sale-residual',-3*tick,F(1001,100),'sub')]
def judge(y,q,old):
    y,q=F(y),F(q)
    if not q:return 'missing'
    a=y/q
    if abs(a)>mx:
        assert abs(a)==10*mx # restrict oracle to indisputable overflow
        return 'overflow'
    k=round(a/tick)
    with localcontext() as ct:
        ct.prec=120
        x=D(a.numerator)/D(a.denominator)
        v=x.quantize(D('1e-28'),rounding=ROUND_HALF_EVEN)
        assert F(v)==k*tick
    if k==0 and (y>0 if old else y!=0):return 'sub'
    return k*tick
out=[];fixed=[]
for n,y,q,exp in cases:
    was=judge(y,q,True);now=judge(y,q,False);assert now==exp
    if now!=was:fixed.append(n);assert was==0 and now=='sub' and y<0
    out.append(dict(case=n,before=str(was),after=str(now)))
assert fixed==['neg-under','neg-half','post-sale-residual'] 
inline=(h/'base/desktop/Mmf.Core/InlineReportAmount.cs').read_text()
assert 'Secondary + "\\n" + Primary' in inline and 'PrimaryPoints = 11;' in inline and 'SecondaryPoints = 8;' in inline
assert 'rich.AddText(Secondary + "\\n")' in inline and 'rich.AddText(Primary)' in inline and inline.index('rich.AddText(Secondary')<inline.index('rich.AddText(Primary)')
assert 'amounts.Add((pending.Count,2),balanceAmount)' in base and 'amounts.Add((pending.Count,1),amount)' in base
assert 'balanceAmount.Text,\n                        "残高 "' in base
## Bounded source residue with separate decimal rounding (two operations) versus exact rational.
sale_cost=round(F(round(F(6*9,100))*100,10)); rem=6-sale_cost; end=rem+1
assert (sale_cost,rem,end)==(10,-4,-3); assert F(6,1)*(1-F(9,10))+1==F(8,5)
print(json.dumps(dict(scope='source and bounded arithmetic model, not CLR, no tax correctness claim',cases=out,corrected=fixed,
  arithmetic='one synthetic positive-input sale: final raw basis -3 ticks; mathematically unrounded +8/5 ticks; difference remains',
  unrelated_renderer_preserved=True,real_tests='NOT_RUN'),ensure_ascii=False,indent=2))
