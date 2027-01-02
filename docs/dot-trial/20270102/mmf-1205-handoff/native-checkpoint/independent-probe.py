"""Independent conservative 96-bit Decimal arithmetic model, not CLR execution.
No native/app admission claim: model of the direct NativeUnitCheckpoint arithmetic.
"""
from fractions import Fraction
from itertools import product
from decimal import Decimal
import json
MAX=(1<<96)-1
def encode(x):
    """Represent accepted exact input at a scale<=28."""
    x=Fraction(x)
    for s in range(29):
        n=x*(10**s)
        if n.denominator==1:
            if abs(n.numerator)>MAX:raise OverflowError()
            return n.numerator,s
    raise OverflowError()
def rn(x): return round(x) # Fraction rounds exact nearest, ties-even
def add(a,b):
    na,sa=a;nb,sb=b
    exact=Fraction(na,10**sa)+Fraction(nb,10**sb)
    for s in range(max(sa,sb),-1,-1):
        n=rn(exact*10**s)
        if abs(n)<=MAX:return n,s
    raise OverflowError()
def frac(a):return Fraction(a[0],10**a[1])
zero=encode(0)
def reduced(nums):
    acc=zero
    for n in nums:acc=add(acc,encode(n))
    return frac(acc)
records=[]
for e,scale,sign,prior in product([24,25,26,27],[1,2,3,4,5,6,7],[1,-1],[0,1,100]):
 big=10**e; small=Fraction(sign,10**scale)
 movements=[big,small,-big]
 delta=reduced(movements)
 exactdelta=sum(movements)
 # Fixed synthetic source asserts quantity unchanged and reported delta=0.
 old=delta==0 and frac(add(encode(prior),encode(delta)))==prior
 exact=exactdelta==0
 # Formal NativeCheck.Matches can still be true on reported (prior,0,prior).
 assert frac(add(encode(prior),zero))==prior
 records.append(dict(e=e,s=scale,sign=sign,prior=prior,mode='period',old=old,exact=exact,computed=str(delta),true_delta=str(exactdelta)))
for e,scale,leg in product([24,25,26,27],[1,2,3,4,5,6,7],['opening','closing']):
 big=10**e; small=Fraction(1,10**scale)
 old=reduced([big,small])==big
 records.append(dict(e=e,s=scale,leg=leg,mode='account_sum',old=old,exact=False,computed=str(reduced([big,small])),true_total=str(big+small)))
for e,scale in product([24,25,26,27],[1,2,3,4,5,6,7]):
 big=10**e; small=Fraction(1,10**scale)
 movements=[big,-big,small,-small]
 assert reduced(movements)==sum(movements)==0
 records.append(dict(e=e,s=scale,mode='control',old=True,exact=True))
print(json.dumps(records,indent=2))
