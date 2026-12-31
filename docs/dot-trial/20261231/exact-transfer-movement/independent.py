from fractions import Fraction as Q
from pathlib import Path
from itertools import product
from collections import Counter
import json,hashlib,re
P=Path(__file__).resolve().parent;A=P.parent/'mmf-31-1411-transfer-a'/'SpecialCalculation.cs';B=P.parent/'mmf-31-1410-exact-a'/'SpecialCalculation.cs'
def oid(p):
 x=p.read_bytes();return hashlib.sha1(b'blob '+str(len(x)).encode()+b'\0'+x).hexdigest()
assert oid(A)=='18e0ce58a422b52c60c6e98602227e01efdba09d';assert oid(B)=='660f7f1e7574ade6111012afa023d12b87c232c7'
a=A.read_text();b=B.read_text()
oldpart=b[b.index('        static (BigInteger Coefficient,int Scale) Parts'):b.index('        var (ac,ascl)=Parts(a)')]
newpart=a[a.index('    static (BigInteger Coefficient,int Scale) Parts'):a.index('    // Per-account movements')]
assert newpart==''.join(x[4:] for x in oldpart.splitlines(keepends=True))
assert a[a.index('    static void Validate'):a.index('                    Need(MovementMatches(from')].replace('','')==b[b.index('    static void Validate'):b.index('                    holdings[transfer.From]=outAfter;')]
assert 'ExactMovement(before.Quantity,quantity,after.Quantity,incoming)' in a and 'ExactMovement(before.ForeignCost,foreign,after.ForeignCost,incoming)' in a and 'ExactMovement(before.YenCost,yen,after.YenCost,incoming)' in a
M=2**96-1
def to_fraction(r):return Q(r[0],10**r[1])
def parts(q):
 n,s=q
 assert abs(n)<=M and 0<=s<=28
 # Simulate a real decimal GetBits coefficient split, then reconstruct independent oracle.
 mask=2**32-1;u=abs(n);words=(u&mask,(u>>32)&mask,(u>>64)&mask)
 return (-1 if n<0 else 1)*sum(w*(2**32)**i for i,w in enumerate(words)),s
def identity(x,y,z,incoming):
 a,sa=parts(x);b,sb=parts(y);c,sc=parts(z)
 scale=max(sa,sb,sc);return a*10**(scale-sa)+(1 if incoming else -1)*b*10**(scale-sb)==c*10**(scale-sc)
def nearest(v):
 # Decimal-like rounding model; actual CLR boundary rounding is NOT_RUN.
 for s in range(28,-1,-1):
  n=round(v*10**s)
  if abs(n)<=M:return n,s
 return None
def exact(v):
 for s in range(29):
  n=v*10**s
  if n.denominator==1 and abs(n)<=M:return int(n),s
 return None
counter=Counter();err=0
def verify(x,y,z,inc):
 global err
 expected=to_fraction(x)+(1 if inc else -1)*to_fraction(y)==to_fraction(z)
 got=identity(x,y,z,inc);counter['coefficient_Fraction_comparisons']+=1;err+=(got!=expected)
 return got

for c,s,d,t,inc in product((0,1,2,2**31,2**32-1,2**64-1,M//10,M-1,M),range(29),(1,2,2**32-1,10**18,M-1),range(0,29,4),(True,False)):
 x,y=(c,s),(d,t)
 ex=to_fraction(x)+(1 if inc else -1)*to_fraction(y)
 z=nearest(ex)
 if z is None:counter['helper_overflow']+=1;continue
 if verify(x,y,z,inc):counter['helper_old_exact']+=1
 else:counter['helper_rounded']+=1
 for dx in (-1,1):
  if abs(z[0]+dx)<=M:verify(x,y,(z[0]+dx,z[1]),inc)
counter['comparison_mismatches']=err
# Product-event models hold nonpositive or quantity-zero/positive-cost openings unchanged.
def valid(qs):
 return qs is not None and all(to_fraction(x)>=0 for x in qs) and (all(to_fraction(x)==0 for x in qs) if to_fraction(qs[0])==0 else all(to_fraction(x)>0 for x in qs[1:]))
def apply(qs,mv,inc):
 rs=[nearest(to_fraction(x)+(1 if inc else -1)*to_fraction(y)) for x,y in zip(qs,mv)]
 return rs if not any(x is None for x in rs) else None
def internal(before_s,before_d,mv,currency):
 if not valid(before_s) or not valid(before_d) or any(to_fraction(x)<=0 for x in mv) or any(to_fraction(x)>to_fraction(y) for x,y in zip(mv,before_s)):return 'pre-HOLD'
 if currency=='JPY' and any(to_fraction(x[1])!=to_fraction(x[2]) for x in (before_s,before_d)):return 'pre-HOLD'
 ss=apply(before_s,mv,False);dd=apply(before_d,mv,True)
 if not valid(ss) or not valid(dd):return 'pre-HOLD'
 if currency=='JPY' and any(to_fraction(x[1])!=to_fraction(x[2]) for x in (ss,dd)):return 'pre-HOLD'
 for f,t,fa,ta in zip(before_s,before_d,ss,dd):
  pre=nearest(to_fraction(f)+to_fraction(t));post=nearest(to_fraction(fa)+to_fraction(ta))
  if pre is None or post is None or to_fraction(pre)!=to_fraction(post):return 'pre-HOLD'
 ok=all(verify(x,y,z,inc) for ar,target,inc in ((before_s,ss,False),(before_d,dd,True)) for x,y,z in zip(ar,mv,target))
 return 'equal-retained' if ok else 'false-aggregate-admission'
def external(before,mv,inc,currency):
 if not valid(before) or any(to_fraction(x)<=0 for x in mv):return 'pre-HOLD'
 if currency=='JPY' and (to_fraction(before[1])!=to_fraction(before[2]) or to_fraction(mv[1])!=to_fraction(mv[2])):return 'pre-HOLD'
 after=apply(before,mv,inc)
 if not valid(after):return 'pre-HOLD'
 if currency=='JPY' and to_fraction(after[1])!=to_fraction(after[2]):return 'pre-HOLD'
 return 'equal-retained' if all(verify(x,y,z,inc) for x,y,z in zip(before,mv,after)) else 'false-admission'
D=(0,0);small=(1,28);big=(10**25,0)
# independently varied one dimension; other dimensions hold standard representable totals;
# include JPY amount parity and foreign currencies' independent cost dimensions.
magnitude=[D,(1,0),(1,28),(10,0),(1000,0),big,(M//2,0),(M,0)]
moves=[(1,0),(1,28),(1,12),(99999,18),(1,2),(1000,0),(M,0)]
for source,dest,move,axis,ccy in product(magnitude,magnitude,moves,range(3),('JPY','USD')):
 bs=[(1000,0)]*3;bd=[(1000,0)]*3;mv=[(1,0)]*3
 # fully empty opening instead of invalid single-axis zero.
 if source==D:bs=[D]*3
 if dest==D:bd=[D]*3
 bs[axis]=source;bd[axis]=dest;mv[axis]=move
 if ccy=='JPY' and axis in (1,2):
  bs[3-axis]=source;bd[3-axis]=dest;mv[3-axis]=move
 counter['internal_events']+=1;counter['internal_'+internal(bs,bd,mv,ccy)]+=1
 for inc in (True,False):
  counter['external_events']+=1;counter['external_'+external(bd,mv,inc,ccy)]+=1
root_s=[(1,0)]*3;root_d=[big]*3;mv=[small]*3
assert internal(root_s,root_d,mv,'JPY')=='false-aggregate-admission'
assert external(root_d,mv,True,'JPY')=='false-admission'
assert external(root_d,mv,False,'JPY')=='false-admission'
assert err==0
counter['comparison_mismatches']=err
r=dict(candidate=oid(A),base=oid(B),counts=dict(counter),scope='Exact coefficient/Fraction comparison and modeled old Decimal arithmetic, no actual CLR/Windows')
(P/'result.json').write_text(json.dumps(r,ensure_ascii=False,indent=2)+'\n');print(json.dumps(r,ensure_ascii=False))
