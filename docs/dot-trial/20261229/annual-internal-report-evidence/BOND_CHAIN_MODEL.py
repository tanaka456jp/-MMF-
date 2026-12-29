"""Synthetic selected-bond settlement evidence model, not CLR or tax acceptance."""
from collections import Counter
from itertools import product
from bisect import bisect_left
import decimal
D=decimal.Decimal
# Independently known transaction quantities: face amounts, not consideration.
counts=Counter()
for opening,buy,sell,qmid,finish,cmode,holding_mode in product(
        (0,50),(0,50,100),(0,50,100),(-1,0,50,100,150),(0,50,100,150),
        ('consistent-reported','actual','missing-middle','duplicate-middle','missing-end'),
        ('normal','missing-middle','duplicate-middle')):
    if buy==0 or sell==0: continue
    if opening+buy-sell!=finish: continue
    # Only baseline-eligible input: nonnegative endpoints and no missing transaction dates.
    days=[1,6,12]
    tx=[(3,buy,0),(9,0,sell)]
    expected=[opening,opening+buy,finish]
    holdings=[(1,opening),(12,finish)]
    if holding_mode!='missing-middle':holdings.append((6,qmid))
    if holding_mode=='duplicate-middle':holdings.append((6,qmid))
    if cmode=='actual':checks=[(6,opening,buy,opening+buy),(12,opening+buy,-sell,finish)]
    else:checks=[(6,opening,qmid-opening,qmid),(12,qmid,finish-qmid,finish)]
    if cmode=='missing-middle':checks=checks[1:]
    if cmode=='duplicate-middle':checks=checks+checks[:1]
    if cmode=='missing-end':checks=checks[:1]
    # Old accepted internally self-consistent report rows and end-to-end arithmetic.
    old=all(p+d==c for _,p,d,c in checks)
    # New follows raw event buckets and report assertions, not report values to compute ending balance.
    h=dict(holdings); chk={d:(p,delta,c) for d,p,delta,c in checks}
    ok=(len(h)==len(holdings) and len(chk)==len(checks) and min(h.values())>=0 and h[1]==opening)
    prior=opening
    for t in days[1:]:
        pday=days[days.index(t)-1]
        delta=sum(b-s for sd,b,s in tx if pday<sd<=t)
        closing=h.get(t,0)
        ok &= prior+delta==closing and (chk.get(t)==(prior,delta,closing) if t in chk else prior==closing==0 and not any(pday<sd<=t for sd,_,_ in tx))
        prior=closing
    ok &= prior==finish
    counts['total']+=1
    counts['new_accept' if ok else 'old_false' if old else 'prior_hold']+=1
    if ok:assert h.get(6,0)==expected[1]
print(dict(counts))
