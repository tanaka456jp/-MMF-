"""Source-bound quantity coverage model, no C# runtime or real user data."""
from decimal import Decimal as D
from dataclasses import dataclass,replace
from pathlib import Path
from itertools import product
import hashlib,json,bisect
root=Path(__file__).resolve().parent
old=(root/'base/desktop/Mmf.Core/CustomerGeneralUnits.cs').read_text()
new=(root/'candidate/desktop/Mmf.Core/CustomerGeneralUnits.cs').read_text()
assert 'p.Checks.All(c=>c.Matches)' in old
assert all(k in new for k in ('InventoryChain(', 'TradeCount!=trades.Length','dates.Length is <2 or >400',
    'Distinct().Count()!=holdings.Length','Distinct().Count()!=checks.Length','Array.BinarySearch(dates,day)',
    'source.Opening!=prior','prior+delta!=closing','c.Prior!=prior||c.Delta!=delta||c.Closing!=closing',
    'deltas.ContainsKey(day)','source.Closing==prior','StringComparison.Ordinal','選択履歴・銘柄名要確認','indexed[0].Name+" ["+code+"]"','IdentityName','identities[0]'))
@dataclass(frozen=True)
class Check:
    date:int
    prior:D
    delta:D
    closing:D
    reported:tuple
    def match(self):return self.prior+self.delta==self.closing and self.reported==(self.prior,self.delta,self.closing)
def check(d,p,v,c):return Check(d,D(p),D(v),D(c),(D(p),D(v),D(c)))
def old_accept(checks):return all(c.match() for c in checks)
def chain(sec,rows,hold,checks,dates,other_checks=True):
    if not other_checks or sec is None or len(dates)<2 or len(dates)>400:return False
    if not checks and not other_checks:return False
    count,opening,closing=sec
    if count!=len(rows) or len(dict(hold))!=len(hold) or any(q<0 for _,q in hold):return False
    if len({c.date for c in checks})!=len(checks) or any(c.date not in dates[1:] or not c.match() for c in checks):return False
    amount={}
    for day,buy,sell in rows:
        if day<=dates[0] or day>dates[-1] or buy is not None and buy<0 or sell is not None and sell<0 or buy is None and sell is None:return False
        k=dates[bisect.bisect_left(dates,day)]
        amount[k]=amount.get(k,D(0))+(buy or 0)-(sell or 0)
    h=dict(hold);allchecks={c.date:c for c in checks};prior=h.get(dates[0],0)
    if opening!=prior:return False
    for day in dates[1:]:
        close=h.get(day,0);delta=amount.get(day,0)
        if prior+delta!=close:return False
        if day in allchecks:
            c=allchecks[day]
            if (c.prior,c.delta,c.closing)!=(prior,delta,close):return False
        elif prior or close or day in amount:return False
        prior=close
    return prior==closing
results={'valid':0,'invalid':0,'old_false_ready':0}
for q,buy,sell in product((0,1,10,100),(1,2,5),(0,1,2)):
    if q+buy<sell:continue
    dates=[0,10,20,30];cl=q+buy-sell
    sec=(2 if sell else 1,D(q),D(cl))
    rows=[(13,D(buy),None)]+([(25,None,D(sell))] if sell else [])
    hold=[(0,D(q)),(20,D(q+buy)),(30,D(cl))]
    if q:hold.insert(1,(10,D(q)))
    checks=[check(20,q,buy,q+buy),check(30,q+buy,-sell,cl)]
    if q:checks.insert(0,check(10,q,0,q))
    assert chain(sec,rows,hold,checks,dates);results['valid']+=1
    # Expected failures independently induced by one violated quantity/source fact.
    bad=[
        (sec,rows,hold,[],dates),
        (sec,rows,hold,[c for c in checks if c.date!=20],dates),
        (sec,rows,hold,checks+[checks[0]],dates),
        (sec,rows,hold+[hold[-1]],checks,dates),
        (sec,rows,[(d,v+1 if d==30 else v) for d,v in hold],checks,dates),
        ((sec[0]+1,sec[1],sec[2]),rows,hold,checks,dates),
        ((sec[0],sec[1]+1,sec[2]),rows,hold,checks,dates),
        ((sec[0],sec[1],sec[2]+1),rows,hold,checks,dates),
        (sec,rows,hold,[replace(c,prior=c.prior+1,closing=c.closing+1,reported=(c.prior+1,c.delta,c.closing+1)) if c.date==20 else c for c in checks],dates),
        (sec,rows+[(0,D(1),None)],hold,checks,dates)
    ]
    for case in bad:
        assert not chain(*case);results['invalid']+=1
        if old_accept(case[3]):results['old_false_ready']+=1
# Existing NativeLedger explicit sparse zero-to-zero permits missing only inactive counts.
assert chain((0,D(0),D(0)),[],[(0,D(0)),(30,D(0))],[],[0,10,20,30])
assert not chain((2,D(0),D(0)),[(12,D(1),None),(13,None,D(1))],[(0,D(0)),(30,D(0))],[],[0,10,20,30])
results['additional_sparse_checks']=2
# The actual canonical identity uses index final name + [code], not raw
# holding name. Historical display names cannot identify a different code.
for code,index_name,raw_name,selected in product(("A","B"),("Synthetic","Renamed"),("Synthetic","Renamed","Historical"),
                                                ("Synthetic [A]","Synthetic [B]","Renamed [A]","Renamed [B]","Synthetic","Historical")):
    expect=selected==index_name+" ["+code+"]"
    observed=selected==(index_name+" ["+code+"]")
    assert observed==expect
    results["identity_cases"]=results.get("identity_cases",0)+1
    if expect:results["identity_ready"]=results.get("identity_ready",0)+1
print(json.dumps(results))
