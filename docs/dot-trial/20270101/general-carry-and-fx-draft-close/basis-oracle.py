"""Synthetic reference/comparison arithmetic only, NOT a CLR or Windows execution."""
from fractions import Fraction as F
from collections import Counter
import json

MAX=(1<<96)-1

def round_even(n,d):
    q,r=divmod(n,d)
    return q+int(2*r>d or 2*r==d and q%2)

def decimal96(x):
    s=-1 if x<0 else 1
    a,b=abs(x).as_integer_ratio()
    for scale in range(28,-1,-1):
        ten=10**scale
        n=round_even(a*ten,b)
        if n<=MAX:
            return s*F(n,ten)
    raise OverflowError

def ceiling(x):
    return -(-x.numerator//x.denominator)

def verdicts(ref,comp,move,sign,precision):
    # Exact confirmed movement at reference balance is a precondition,
    # not assumed for every parameter. The legacy close-unit range also stays.
    r=ref+move*sign; exact=comp+move*sign
    if r<=0 or decimal96(r)!=r:
        return 'reference_not_eligible'
    got=decimal96(exact)
    old=got>0 and got<=999999999999999 and (got*precision).denominator==1
    new=old and got==exact
    if new:
        assert got-comp==sign*move
        return 'normal_unchanged'
    if old:
        assert got!=exact
        return 'rounded_false_admit_removed'
    return 'preexisting_hold'

def run():
    summary=Counter()
    for opening_qty in (100,1000,10000,100000):
        for opening_yen in (1,3,5,7,12,50,255):
            for sold in (opening_qty//2,3*opening_qty//4,opening_qty-1):
                left=opening_qty-sold
                ref=F(opening_yen*left,opening_qty)
                comp=F(ceiling(F(opening_yen,opening_qty))*left)
                for sign in (-1,1):
                    for precision in (1,10000):
                        for move in (F(1),F(1,2),F(1,10000), F(1,10**10),F(1,10**24),F(1,10**26),F(1,10**27),F(1,10**28),F(5,10**28),F(9,10**28)):
                            summary[verdicts(ref,comp,move,sign,precision)]+=1
    fixture=Counter()
    for currency in ('JPY','USD'):
        for paired in (False,True):
            for sign in (-1,1):
                for move in (F(1,10**28),F(1)):
                    v=verdicts(F(3,2),F(500),move,sign,1 if currency=='JPY' else 10000)
                    assert v==('rounded_false_admit_removed' if move<1 else 'normal_unchanged')
                    fixture[v]+=1
    assert all(summary[x]>0 for x in ('normal_unchanged','preexisting_hold','reference_not_eligible','rounded_false_admit_removed'))
    return {'model':'exact rational vs 96-bit decimal lattice at comparison carry; no replay of C# or real statements',
            'conditions':sum(summary.values()),'matrix':dict(summary),'prospective_fixture_conditions':dict(fixture)}
if __name__=='__main__':
    print(json.dumps(run(),indent=2))
