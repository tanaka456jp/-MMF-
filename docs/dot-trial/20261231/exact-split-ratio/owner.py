"""Independent Fraction oracle, 96-bit coefficient limb model, and .NET decimal
scale/nearest-even multiplication model. No actual CLR or native data."""
from fractions import Fraction as F
from itertools import product
from collections import Counter
import json
M=(1<<96)-1
def parts(co,scale):
    assert 0<=co<=M and 0<=scale<=28
    lo,mi,hi=co&0xffffffff,(co>>32)&0xffffffff,(co>>64)&0xffffffff
    # Equivalent unsigned 32-bit widening (including high sign-bit limbs).
    return lo | (mi<<32) | (hi<<64),scale
def frac(v): return F(v[0],10**v[1])
def nearest(co,scale):
    for target in range(min(scale,28),-1,-1):
        denom=10**(scale-target);q,r=divmod(co,denom)
        if 2*r>denom or (2*r==denom and q%2):q+=1
        if q<=M:return q,target
    raise OverflowError
def representables(value):
    # Independent candidate quantities bracketing exact rational target:
    # choose the most precise coefficient fitting 96 bits, then neighbors.
    out=set()
    for scale in range(29):
        base=(value.numerator*10**scale)//value.denominator
        for delta in (-1,0,1,2):
            c=base+delta
            if 0<=c<=M:out.add((c,scale))
    return out
def multiply(a,b):return frac(nearest(a[0]*b[0],a[1]+b[1]))
def exact(a,b,c,d):
    ac,asc=parts(*a);bc,bsc=parts(*b);cc,csc=parts(*c);dc,dsc=parts(*d)
    left=asc+bsc;right=csc+dsc;scale=max(left,right)
    return ac*bc*10**(scale-left)==cc*dc*10**(scale-right)
stats=Counter(); witness=[]; coefficients=[0,1,2,3,5,7,8,9,10,11,10**9-1,2**32,2**63+1,
    2**64-1,10**27-1,10**27+1,10**28,10**28+1,M//8,M//2,M//2+1,M-2,M-1,M]
for co,sc,n,d in product(coefficients,(0,1,3,9,18,26,27,28),(1,2,3,7,8,10,97),(1,2,3,7,8,10,97)):
    if n==d:continue
    a=(co,sc);b=(n,0);den=(d,0);ratio=frac(a)*F(n,d)
    for c in representables(ratio):
        # account opening validation already handles quantity zero and cost;
        # isolate numeric equality here, independently preserving overflow.
        actual=frac(a)*n==frac(c)*d
        x=exact(a,b,c,den)
        assert actual==x
        try:old=multiply(a,b)==multiply(c,den)
        except OverflowError:
            stats['overflow_preexisting_retained']+=1;continue
        new=old and x;stats['cases_no_overflow']+=1
        if old:stats['old_accept']+=1
        if new:stats['new_accept']+=1
        if old and not actual:
            stats['old_false_accept']+=1
            if len(witness)<5:witness.append({'before':a,'numerator':n,'after':c,'denominator':d})
        if new and not actual:stats['new_false_accept']+=1
        if actual and old:stats['exact_old_accept_retained']+=1
        if not old:stats['old_rejection_retained']+=1
        assert not new or actual, (a,b,c,den)
# User-facing witness numeric strings are decimal representable but multiplication rounds.
a=(10**28+1,28); b=(8,0); c=(8*10**27+1,27); den=(1,0)
assert multiply(a,b)==multiply(c,den) and not exact(a,b,c,den)
assert multiply(c,den)==multiply(a,b) and not exact(c,den,a,b)
print(json.dumps({'scope':'integer/96-bit limb comparison vs independent Fraction, .NET decimal scale reduction/half-even model only; CLR/Windows NOT_RUN','stats':stats,'first_witness':witness,'fixed_witness':{'before':str(frac(a)),'exact_product':str(frac(a)*8),'rounded_after':str(frac(c))}},indent=2))
