"""Pure integer 96-bit decimal addition / half-even scale model versus independent
Fraction oracle. No CLR/Windows/real data; each quantity/cost dimension separate."""
from fractions import Fraction as F
from itertools import product
from collections import Counter
import json
M=(1<<96)-1
def val(x):return F(x[0],10**x[1])
def add(a,b,sign=1):
    sc=max(a[1],b[1]);n=a[0]*10**(sc-a[1])+sign*b[0]*10**(sc-b[1])
    if n<0:raise ValueError
    for target in range(sc,-1,-1):
        factor=10**(sc-target);q,r=divmod(n,factor)
        if r*2>factor or r*2==factor and q%2:q+=1
        if q<=M:return q,target
    raise OverflowError
def coeff(a):
    x,s=a
    assert 0<=x<=M and 0<=s<=28
    return (x&0xffffffff)|((x>>32&0xffffffff)<<32)|((x>>64&0xffffffff)<<64),s
def guard(a,b,c,sign):
    x,xs=coeff(a);y,ys=coeff(b);z,zs=coeff(c);s=max(xs,ys,zs)
    return x*10**(s-xs)+sign*y*10**(s-ys)==z*10**(s-zs)
# Include full range 0..28 scales, tiny/large values, max limb values and
# exact trailing zeros (multiple representations of the same rational).
coefs=[0,1,2,10,2**32+1,2**64+1,10**28,10**28+1,M-1,M]
seeds=[(c,s) for c,s in product(coefs,(0,5,14,25,27,28))]
moves=[(c,s) for c,s in product((1,2,5,7,10,2**32+1,10**28,M),(0,5,14,25,27,28))]
stats={'internal':Counter(),'external':Counter()};witness={}
for a,b,m in product(seeds,seeds,moves):
    if val(m)>val(a):stats['internal']['source_insufficient']+=1;continue
    try:
        oa,ob=add(a,m,-1),add(b,m)
        old=val(add(oa,ob))==val(add(a,b))
    except OverflowError:stats['internal']['old_overflow_preserved']+=1;continue
    valid=val(a)-val(m)==val(oa) and val(b)+val(m)==val(ob)
    own=guard(a,m,oa,-1) and guard(b,m,ob,1)
    assert own==valid
    now=old and own
    c=stats['internal'];c['nonoverflow']+=1;c['old_ready']+=old;c['new_ready']+=now
    c['old_false_ready']+=old and not valid;c['new_false_ready']+=now and not valid;c['old_hold_preserved']+=not old
    if old and not valid and 'internal' not in witness:witness['internal']=[a,b,m,oa,ob]
for a,m,sign in product(seeds,moves,(1,-1)):
    if sign<0 and val(m)>val(a):stats['external']['source_insufficient']+=1;continue
    try:r=add(a,m,sign)
    except OverflowError:stats['external']['old_overflow_preserved']+=1;continue
    valid=(val(a)+sign*val(m)==val(r));now=guard(a,m,r,sign);assert valid==now
    c=stats['external'];c['nonoverflow']+=1;c['old_ready']+=1;c['new_ready']+=now;c['old_false_ready']+=not valid;c['new_false_ready']+=now and not valid
    if not valid and 'external' not in witness:witness['external']=[a,m,sign,r]
a,b,m=(1,0),(10**28,0),(1,28)
oa,ob=add(a,m,-1),add(b,m);assert val(oa)!=1 and val(ob)==val(b) and val(add(oa,ob))==val(add(a,b))
assert guard(a,m,oa,-1) and not guard(b,m,ob,1)
print(json.dumps({'scope':'coefficient/96-bit decimal operation model vs independent exact rational arithmetic; individual dimension controls; positivity/product/account validations not reimplemented; CLR NOT_RUN','stats':stats,'first_witnesses':witness},indent=2))
