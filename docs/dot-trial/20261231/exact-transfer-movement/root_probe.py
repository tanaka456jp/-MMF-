from fractions import Fraction
from decimal import Decimal
import json
M=(1<<96)-1
def v(x):return Fraction(Decimal(x))
def pack(q):
 for scale in range(28,-1,-1):
  z=q*10**scale; a,r=divmod(abs(z.numerator),z.denominator)
  if r*2>z.denominator or r*2==z.denominator and a%2:a+=1
  if a<=M:return Fraction((-a if z<0 else a),10**scale)
 return None
rows=[]
for label,fr,to,m in (
 ('tiny quantities','1','10000000000000000000000000','0.0000000000000000000000000001'),
 ('ordinary','100','200','0.125'),
 ('tiny yen','10','10000000000000000000000000','0.000000000000000000000000001'),
 ('equal no issue','1000000','1000000','1000'),
 ('reverse external tiny','10000000000000000000000000','0','0.0000000000000000000000000001')):
 a,b,d=map(v,(fr,to,m));o=pack(a-d);i=pack(b+d)
 old=(o is not None and i is not None and pack(o+i)==pack(a+b))
 exact=(o==a-d and i==b+d)
 ext_in=pack(a+d);ext_out=pack(a-d)
 rows.append({'label':label,'before_from':fr,'before_to':to,'movement':m,'old_aggregate_equal_model':old,'exact_both':exact,'actual_loss_in_model':str((b+d)-i) if i is not None else 'overflow','exact_external_in':ext_in==a+d,'exact_external_out':ext_out==a-d})
assert rows[0]['old_aggregate_equal_model'] and not rows[0]['exact_both']
assert rows[2]['old_aggregate_equal_model'] and not rows[2]['exact_both']
print(json.dumps(rows,indent=1))
