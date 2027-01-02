# Independent mathematical comparison and a conservative Decimal-rounding model, not CLR.
from fractions import Fraction as Q
from itertools import product
from collections import Counter
from pathlib import Path
import hashlib,json
P=Path(__file__).resolve().parent
A=P.parent/'mmf-31-1410-exact-a'/'SpecialCalculation.cs';B=P.parent/'mmf-31-1105-page-a'/'SpecialCalculation.cs'
def oid(p):
 x=p.read_bytes();return hashlib.sha1(b'blob '+str(len(x)).encode()+b'\0'+x).hexdigest()
assert oid(A)=='660f7f1e7574ade6111012afa023d12b87c232c7' and oid(B)=='365b124b82df2ec754c882149aff51cbaaab1d7b'
a=A.read_text();b=B.read_text()
f=a[a.index('    // Decimal multiplication'):a.index('    static void Validate')]
assert a.replace('using System.Numerics;\n\n','').replace(f,'').replace(' &&\n                            ExactCrossProduct(before.Quantity,split.Numerator,after,split.Denominator)','')==b
assert '(uint)bits[0]' in f and '(uint)bits[1]<<32' in f and '(uint)bits[2]<<64' in f
M=2**96-1;MASK=2**32-1
def encode(c,s):
 assert abs(c)<=M and 0<=s<=28
 n=abs(c);return (n&MASK,(n>>32)&MASK,(n>>64)&MASK,((s<<16)|(2**31 if c<0 else 0)))
def signed(n):return n if n<2**31 else n-2**32
def reconstruct(x):
 b=[signed(y) for y in encode(*x)]
 c=(b[0]&MASK)+((b[1]&MASK)<<32)+((b[2]&MASK)<<64)
 return (-c if b[3]&(2**31) else c,(b[3]>>16)&255)
def val(r):return Q(r[0],10**r[1])
def prod_exact(x,y,z,w):
 (a,s),(b,t),(c,u),(d,v)=map(reconstruct,(x,y,z,w));limit=max(s+t,u+v)
 return a*b*10**(limit-s-t)==c*d*10**(limit-u-v)
def encoded_number(q):
 # Exact representability in decimal's 96-bit coefficient and <=28 scale.
 for s in range(29):
  n=q*10**s
  if n.denominator==1 and abs(n)<=M:return int(n),s
 return None
def modeled_round(q):
 # Single nearest-even reduction to highest available scale <=28; CLR unverified at overflow boundary.
 for s in range(28,-1,-1):
  n=round(q*10**s)
  if abs(n)<=M:return Q(n,10**s)
 return None
counter=Counter();mismatch=[];examples=[]
def test(x,y,z,w,name):
 for r in (x,y,z,w):assert reconstruct(r)==r
 left=val(x)*val(y);right=val(z)*val(w);expected=left==right
 got=prod_exact(x,y,z,w);counter['cross_product']+=1
 if got!=expected:mismatch.append((name,x,y,z,w))
 old1=modeled_round(left);old2=modeled_round(right)
 old=(old1 is not None and old2 is not None and old1==old2)
 new=old and got
 if old and not expected:
  counter['modeled_round_collision']+=1
  if len(examples)<4:examples.append((name,*map(str,(val(x),val(y),val(z),val(w))),str(old1),str(left-right)))
 if old and expected:counter['modeled_old_valid_retained']+=1;assert new
 if not old and expected:counter['modeled_old_overflow_equal_retained_hold']+=1;assert not new
 if not old and not expected:counter['modeled_prior_reject_retained']+=1
 if new and not expected:counter['modeled_new_false_equal']+=1
 counter[name]+=1

# Root's known in-range collision.
q=(10**28+1,28)
z=(8000000000000000000000000001,27)
test(q,(8,0),z,(1,0),'root_boundary')
assert Q(q[0],10**q[1])*8!=val(z) and modeled_round(val(q)*8)==val(z)
# Ratio denominators positive integers, some represented redundantly at nonzero scale.
rvs=(1,2,3,7,8,10,11,25,99,101,2**32-1,2**32,2**64,10**20,M)
# Construct both exactly representable quotient and nearest representable false counterpart.
for s,n in product(range(29), (0,1,2,2**31-1,2**32-1,2**32,2**63-1,2**64,M//10,M-2,M-1,M)):
 x=(n,s)
 for num,den in ((8,1),(3,2),(2,3),(7,3),(99,101),(1,8),(1,10),(M,1),(M,M-1),(M-1,M),(2**64,2**32),(1,1)):
  y=(num,0);w=(den,0)
  ex=encoded_number(val(x)*val(y)/val(w))
  if ex is not None:
   test(x,y,ex,w,'exact_quotient')
   for dx in (-1,1):
    if 0<=ex[0]+dx<=M:test(x,y,(ex[0]+dx,ex[1]),w,'quantity_neighbor')
  else:
   approx=modeled_round(val(x)*val(y)/val(w))
   if approx is not None:
    z=encoded_number(approx)
    if z is not None:test(x,y,z,w,'inexact_quotient')
# Ensure additive veto's mathematical identity independent of redundant representation.
for n,d,c,s,t in product((1,2,7,99,1000),(1,2,5,8,101),(0,1,8,10**10,2**31,2**63,10**24),range(0,29,4),range(0,29,7)):
 if n*10**s<=M and d*10**t<=M:
  x=(c*d,0);z=(c*n,0)
  if max(x[0],z[0])<=M:test(x,(n*10**s,s),z,(d*10**t,t),'redundant_integer_scale')
# Overflow-equal but not previously admitted, ratio distinct positive.
test((M,0),(2,0),(M//2,0),(4,0),'overflow_neighbor')
test(((M-1)//2,0),(4,0),(M-1,0),(2,0),'overflow_equal')
# Full-signed coefficient/sign bit probe directly; not all are eligible SplitEvent operands.
for x,y,z,w in product(((1,28),(-1,28),(0,28),(M,0),(-M,0),(2**32,13),(-2**64,11)),repeat=4):
 test(x,y,z,w,'signed_helper')
assert not mismatch and not counter['modeled_new_false_equal']
r={'base':oid(B),'candidate':oid(A),'counts':dict(counter),'mismatches':len(mismatch),'sample_old_collisions':examples,'scope':'Independent exact integer/Fraction plus illustrative Decimal round/overflow model, not CLR'}
(P/'result.json').write_text(json.dumps(r,ensure_ascii=False,indent=2)+'\n');print(json.dumps(r,ensure_ascii=False))
