"""Synthetic rational/lattice witnesses; does not execute the C# assembly or validate taxation."""
from fractions import Fraction as F
from collections import Counter
import json
CAP=2**96-1
def exact96(x):
    for s in range(29):
        z=x*10**s
        if z.denominator==1 and abs(z.numerator)<=CAP:return True
    return False
def nearest96(x):
    # Enumerate the nearest point at *every* allowed scale, then choose globally.
    # No implementation of decimal addition or of candidate's Decimal.GetBits helper used.
    choices=set()
    for s in range(29):
        n=10**s; z=x*n; floor=z.numerator//z.denominator
        for a in [floor,floor+1]:
            choices.add(F(max(-CAP,min(CAP,a)),n))
    dist=min(abs(c-x) for c in choices)
    near=[c for c in choices if abs(x-c)==dist]
    assert len(near)==1, "witness must not depend on a midpoint rounding rule"
    return near[0]
def up(x):
    return -(-x.numerator//x.denominator)
def trial(q0,cost,sell,delta,sgn,case):
    gref=cost*(q0-sell)/q0
    gba=up(cost/q0)*(q0-sell)
    assert exact96(gref+sgn*delta) and exact96(gref) and exact96(F(gba)) and exact96(delta)
    assert gref+sgn*delta>0 and q0-sell+sgn>0
    expected=gba+sgn*delta
    actual=nearest96(expected)
    old=actual.denominator==1 and 0<actual<=999999999999999
    desired=expected.denominator==1 and 0<expected<=999999999999999
    candidate=actual==expected and old
    assert candidate==desired
    if case=='masked':assert old and not desired and actual==gba
    elif case=='exact_normal':assert old and desired and actual==expected
    elif case=='visible_fraction':assert not old and not desired and actual==expected
    return dict(reference_before=str(gref),comparison_before=str(gba),sign=sgn,amount=str(delta),reference_after=str(gref+sgn*delta),comparison_after=str(actual),expected_comparison_after=str(expected),old_model=old,new_model=candidate)
def run():
    evidence={};counter=Counter()
    # Chosen so the unrounded reference book can actually represent the move.
    for q0,c,sale in [(F(1000),F(1),500),(F(200),F(1),100),(F(20),F(3),10),(F(1000),F(5),500)]:
        for sgn in [-1,1]:
            for k in [1,2,3]:
                d=F(k,10**28)
                trial(q0,c,sale,d,sgn,'masked');counter['masked']+=1
            trial(q0,c,sale,F(1,10),sgn,'visible_fraction');counter['visible_fraction']+=1
    for q0,c,sale in [(F(1000),F(2001),500),(F(40),F(2001),20),(F(8),F(9),4)]:
        for sgn in [-1,1]:
            trial(q0,c,sale,F(1),sgn,'exact_normal');counter['exact_normal']+=1
    evidence['example']=trial(F(1000),F(1),500,F(1,10**28),1,'masked')
    evidence['totals']=dict(counter)
    print(json.dumps(evidence,ensure_ascii=False,indent=2))
if __name__=='__main__':run()
