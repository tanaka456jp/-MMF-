from fractions import Fraction as F
from itertools import permutations,product
MAX=(1<<96)-1
def to_dotnet(x):
 for s in range(28,-1,-1):
  scaled=abs(x)*10**s
  q,r=divmod(scaled.numerator,scaled.denominator)
  q+=2*r>scaled.denominator or (2*r==scaled.denominator and q%2)
  if q<=MAX:return F(q if x>=0 else -q,10**s)
 raise OverflowError
def fold(xs):
 d=F(0)
 for x in xs:d=to_dotnet(d+x)
 return d
ordinary=oldfalse=priorreject=0
for h,exp,sign in product([100,1000,10000,100000],[24,25,26,27,28],[1,-1]):
 eps=sign*F(1,10**exp)
 for a,b in product(set(permutations((F(h),eps,-F(h)))),set(permutations((F(h),-eps,-F(h))))):
  old=(fold(a)==0 and fold(b)==0)
  new=(old and sum(a)==0 and sum(b)==0)
  assert not new
  if old:oldfalse+=1
  else:priorreject+=1
for h,exp in product([100,1000,10000,100000],[1,2,3,4]):
 eps=F(1,10**exp)
 for a in set(permutations((F(h),eps,-F(h),-eps))):
  assert fold(a)==0 and sum(a)==0
  ordinary+=1
print({'old_false_intermediate_two_periods':oldfalse,'previous_reject':priorreject,'normal_exact_cancellations':ordinary})
