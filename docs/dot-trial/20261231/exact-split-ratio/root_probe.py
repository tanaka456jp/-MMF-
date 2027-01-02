from decimal import Decimal, localcontext, ROUND_HALF_EVEN
from fractions import Fraction
import json
M=(1<<96)-1
def coeff(value):
 d=Decimal(value); t=d.as_tuple(); c=int(''.join(map(str,t.digits)) or '0')*(-1 if t.sign else 1)
 return (c*10**max(0,t.exponent),max(0,-t.exponent))
def frac(v):
 c,s=coeff(v);return Fraction(c,10**s)
def pack(q):
 # Model only: nearest-even reduction to representable signed 96-bit coefficient and scale<=28;
 # actual CLR decimal multiplication has not been executed.
 for scale in range(28,-1,-1):
  v=q*10**scale; n,d=divmod(abs(v.numerator),v.denominator)
  if d*2>v.denominator or (d*2==v.denominator and n%2):n+=1
  if n<=M:return Fraction((-n if v<0 else n),10**scale)
 return None
cases=[('fractional_split_round','1.0000000000000000000000000001','8','8.000000000000000000000000001','1'),
 ('fractional_split_exact','1.0000000000000000000000000000','8','8','1'),
 ('large_tie','7922816251426433759354395033.5','3','23768448754279301278063185100','1'),
 ('integer_control','123456789','3','370370367','1'),
 ('ordinary_consolidation','20','1','10','2'),
 ('exact_fractional_counter','0.001','3','0.003','1'),
 ('overflow','79228162514264337593543950335','2','79228162514264337593543950335','2')]
report=[]
for name,b,n,a,d in cases:
 l=frac(b)*frac(n);r=frac(a)*frac(d); old=pack(l),pack(r)
 report.append({'case':name,'before':b,'after':a,'numerator':n,'denominator':d,'exact_equal':l==r,'modeled_old_equal':old[0] is not None and old[0]==old[1], 'modeled_overflow':None in old,'exact_left':str(l),'exact_right':str(r), 'modeled_left':str(old[0]),'modeled_right':str(old[1])})
assert not report[0]['exact_equal'] and report[0]['modeled_old_equal']
assert not report[2]['exact_equal'] and report[2]['modeled_old_equal']
print(json.dumps(report,indent=1))
