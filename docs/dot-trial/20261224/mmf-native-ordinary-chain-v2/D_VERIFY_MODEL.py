from itertools import product
from collections import Counter
from bisect import bisect_left
from dataclasses import dataclass
from decimal import Decimal
import json
from pathlib import Path
@dataclass(frozen=True)
class Case:
    cuts:tuple
    opening:int
    closing:int
    trade:tuple
    raw:tuple
    checks:tuple
    complete:bool=True
    issue:bool=False
    sibling_checks:tuple=()
    index_count:int=1

def matches(c):
    _,p,d,e,rp,rd,re=c
    return p+d==e and (p,d,e)==(rp,rd,re)
def old(x):
    return (x.complete and not x.issue and all(map(matches,x.checks+x.sibling_checks))
        and len(x.trade)>0 and x.opening>=0 and x.closing>=0 and len(x.cuts)>=2
        and all(x.cuts[0]<d<=x.cuts[-1] and q!=0 for d,q in x.trade)
        and x.opening+sum(q for _,q in x.trade)==x.closing)
def proposed(x):
    """Source translation of InventoryChain, not native CLR."""
    if not old(x) or x.index_count!=1 or not 2<=len(x.cuts)<=400 or len({d for d,q in x.raw})!=len(x.raw) or any(q<0 for d,q in x.raw):
        return False
    if len({c[0] for c in x.checks})!=len(x.checks) or any(c[0] not in x.cuts[1:] or not matches(c) for c in x.checks):
        return False
    holdings=dict(x.raw);bydate={c[0]:c for c in x.checks};periods={}
    for d,q in x.trade:
        cut=x.cuts[bisect_left(x.cuts,d)]
        periods[cut]=periods.get(cut,0)+q
    prior=holdings.get(x.cuts[0],0)
    if x.opening!=prior:return False
    for d in x.cuts[1:]:
        closing=holdings.get(d,0);delta=periods.get(d,0)
        if prior+delta!=closing:return False
        if d in bydate:
            if bydate[d][1:4]!=(prior,delta,closing):return False
        elif prior!=0 or closing!=0 or d in periods:return False
        prior=closing
    return x.closing==prior
def independently_reconciled(x):
    """Rebuild ledger via cumulative receipt quantity at each cut from opening.
    Raw holding omission legitimate only for zero. Matches reported separately."""
    if not old(x) or x.index_count!=1 or len(x.cuts)>400:return False
    for day in x.cuts:
        qty=x.opening+sum(q for settle,q in x.trade if settle<=day)
        rows=[q for d,q in x.raw if day==d]
        if qty<0 or len(rows)>1 or (rows and rows[0]!=qty) or (not rows and qty!=0):return False
    if any(c[0] not in x.cuts[1:] for c in x.checks):return False
    for a,b in zip(x.cuts,x.cuts[1:]):
        opening=x.opening+sum(q for day,q in x.trade if day<=a)
        inside=[q for day,q in x.trade if a<day<=b]
        net=sum(inside);closing=opening+net
        rows=[c[1:] for c in x.checks if c[0]==b]
        expected=(opening,net,closing)*2
        if not rows:
            if opening or closing or inside:return False
        elif len(rows)!=1 or rows[0]!=expected:return False
    return True

def variant(cases, x, tag):
    n=proposed(x); o=old(x); ref=independently_reconciled(x)
    assert n==ref,(tag,x,n,ref)
    cases['total']+=1
    cases['old_accept']+=o;cases['new_accept']+=n
    if o and not n:cases['old_false_accept']+=1
    cases[tag+'_pass' if n else tag+'_hold']+=1
    if n and not o:raise AssertionError('unexpected loosening')

def test():
    cases=Counter();cuts=(0,2,4,6);sibling=((6,0,1,1,0,1,1),)
    for initial,day1,day2,q1,q2 in product(range(3),range(1,7),range(1,7),(-2,-1,1,2),(-2,-1,1,2)):
        trade=((day1,q1),(day2,q2));quantities=[initial+sum(q for t,q in trade if t<=d) for d in cuts]
        if min(quantities)<0:continue
        cp=[]
        for i,day in enumerate(cuts[1:],1):
            delta=quantities[i]-quantities[i-1]
            if quantities[i-1]!=0 or quantities[i]!=0 or any(cuts[i-1]<t<=day for t,q in trade):
                cp.append((day,quantities[i-1],delta,quantities[i])*1+(quantities[i-1],delta,quantities[i]))
        for zero_mask in range(16):
            raw=tuple((d,q) for i,(d,q) in enumerate(zip(cuts,quantities)) if q!=0 or zero_mask>>i&1)
            # A second code defines all global cut dates, independently of X.
            x=Case(cuts,initial,quantities[-1],trade,raw,tuple(cp),sibling_checks=sibling)
            variant(cases,x,'valid_normal');assert proposed(x),x
        x=Case(cuts,initial,quantities[-1],trade,tuple(zip(cuts,quantities)),tuple(cp),sibling_checks=sibling)
        for i,(d,q) in enumerate(x.raw):
            variant(cases,Case(**{**x.__dict__,'raw':x.raw[:i]+((d,q+1),)+x.raw[i+1:]}),'wrong_holding')
            variant(cases,Case(**{**x.__dict__,'raw':x.raw+((d,q),)}),'duplicate_holding')
            variant(cases,Case(**{**x.__dict__,'raw':x.raw[:i]+x.raw[i+1:]}),'missing_holding')
            variant(cases,Case(**{**x.__dict__,'raw':x.raw[:i]+((d,-1),)+x.raw[i+1:]}),'negative_holding')
        for i,c in enumerate(cp):
            d,p,delta,e,*_=c
            variants=[('wrong_matching_check',(d,p+1,delta,e+1,p+1,delta,e+1)),('wrong_reported_check',(d,p,delta,e,p+1,delta,e+1)),('wrong_check_date',(1,p,delta,e,p,delta,e)),('opening_check',(0,p,delta,e,p,delta,e))]
            for label,value in variants:
                variant(cases,Case(**{**x.__dict__,'checks':tuple(cp[:i]+[value]+cp[i+1:])}),label)
            variant(cases,Case(**{**x.__dict__,'checks':tuple(cp[:i]+cp[i+1:])}),'missing_active_check')
            variant(cases,Case(**{**x.__dict__,'checks':tuple(cp+[c])}),'duplicate_check')
        variant(cases,Case(**{**x.__dict__,'checks':()}),'missing_all_selected_checks')
        variant(cases,Case(**{**x.__dict__,'complete':False}),'global_incomplete')
        variant(cases,Case(**{**x.__dict__,'issue':True}),'global_issue')
        variant(cases,Case(**{**x.__dict__,'sibling_checks':((6,0,1,1,2,1,1),)}),'global_sibling_invalid_report')
        variant(cases,Case(**{**x.__dict__,'index_count':2}),'duplicate_selected_code')
    return cases
if __name__=='__main__':
    c=test();print(json.dumps(c,sort_keys=True,indent=2))
