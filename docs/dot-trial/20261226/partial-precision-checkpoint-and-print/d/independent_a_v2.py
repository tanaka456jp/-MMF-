"""Second review. Independently reconstructed rational/96-bit model (not CLR)."""
from fractions import Fraction as Q
from collections import Counter
from random import Random
import json
MAX=2**96-1;P=[10**i for i in range(29)]
def rnd(a,b):
    f,r=divmod(a,b);return f+(2*r>b or 2*r==b and f%2==1)
def represent(x):
    for v in reversed(P):
        n=rnd(x.numerator*v,x.denominator)
        if abs(n)<=MAX:return Q(n,v)
    raise OverflowError
def precise(t):
    if t.denominator!=1 or t<=0:return None
    n=t.numerator;s=28
    while s and n%10==0:n//=10;s-=1
    return Q(n,P[s]) if n<=MAX else None
def calc(b,s,h):
    if s==h:return (b,0),(b,0)
    w=represent(b*s);u=represent(w/h);v=represent(b-u)
    old=(u,v);db=b*P[28];pq=db*s*P[28]
    if w*P[28]*P[28]!=pq:
        t=pq/(h*P[28]);a=precise(t);r=precise(db-t)
        if a is not None and r is not None:return old,(a,r)
    return old,old if u>0 and v>0 else None
def oracle(b,s,h,old):
    if s==h:return old
    x=b*s/h;y=b-x
    if represent(b*s)!=b*s and represent(x)==x and represent(y)==y:
        return x,y
    return old if min(old)>0 else None
cases=set()
for b in (Q(1),Q(3),Q(13),Q(10**12),Q(MAX),Q(7,10**28),Q(8,10**28),Q(27,10**27),Q(6,10**28),Q(MAX,10**12)):
    for h in [2,3,7,11,15,199,366,599]:
        for s in [1,2,h//2,h-1,h]:
            if s<=h and s>0:
              for unit in [1,10,100,10**15]:cases.add((b,Q(s,unit),Q(h,unit)))
rng=Random(8831)
for i in range(3200):
    h=rng.randint(2,999);s=rng.randint(1,h);den=P[rng.randrange(0,12)]
    b=Q(rng.randint(1,2**42),P[rng.randrange(0,29)])
    cases.add((b,Q(s,den),Q(h,den)))
counts=Counter()
for b,s,h in cases:
    try:old,val=calc(b,s,h)
    except OverflowError:counts['existing_overflow_preserved']+=1;continue
    assert val==oracle(b,s,h,old)
    if val is None:assert s<h and min(old)<=0;counts['hold']+=1
    elif val!=old:
        assert represent(val[0])==val[0] and represent(val[1])==val[1] and val[0]+val[1]==b and val[0]==b*s/h;counts['exact_recovered']+=1
    else:counts['unchanged']+=1
b=Q(1);old1,new1=calc(b,Q(1),Q(3));old2,new2=calc(new1[1],Q(1,10),Q(2));assert new2==old2 and min(new2)>0
for s,h,bv,expected in [(1,2,6,(3,3)),(9,10,6,None),(2,4,26,(13,13))]:
    _,out=calc(Q(bv,P[28]),Q(s,100),Q(h,100));assert (None if out is None else tuple(int(x*P[28]) for x in out))==expected
_,n=calc(Q(13),Q(1),Q(3));assert sum(n)==13+Q(3,P[28])
print(json.dumps({'independent_pairs':len(cases),'outcomes':counts,'positive_second_sale_preserved':True,'tiny_fixtures':3,'unresolved_prior_exact_conservation_difference_ticks':3}))
