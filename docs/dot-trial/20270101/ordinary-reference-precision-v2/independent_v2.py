"""Independent Fraction model for narrowed reference candidate; no CLR execution."""
from independent_decimal import F,exact_store,nearest_store,M,ordinary_sale_model
from pathlib import Path
import json,hashlib,itertools
p=Path("../mmf-01-1205-native-a/desktop/Mmf.Core/ReferenceCalculation.cs")
s=p.read_text();blob=lambda b:hashlib.sha1(b"blob "+str(len(b)).encode()+b"\0"+b).hexdigest()
identity=blob(p.read_bytes())
assert "if(after<=before)return false;" in s
assert "if(coefficient<=limit)return Units(after)==total;" in s
assert "if(coefficient%10!=0)return true;" in s
assert "coefficient/=10;" in s and "shift<=28" in s
assert "proportional?RetainedAddition(old,movement,after)" in s
assert "SpecialCalculation.ExactMovement(before.Quantity,t.Quantity,row.Quantity,incoming)" in s
assert "row.ForeignCost<before.ForeignCost&&row.YenCost<before.YenCost&&row.Gain.HasValue" in s
assert "proportional=t.Quantity!=before.Quantity;" in s
assert "calculated.Sum(b=>b.SaleCost??0),calculated.Sum(b=>b.Gain??0)" in s
assert "catch(OverflowException ex){throw new InvalidDataException" in s

def candidate_add(before,amount,after,proportional):
 if after is None:return False # modeled CLR overflow
 if not proportional:return after==before+amount
 if after<=before:return False
 # Implement tested source's integer scale reduction, compare to denominator oracle.
 coeff=(before+amount)*10**28
 assert coeff.denominator==1;coeff=int(coeff)
 total=coeff
 for _ in range(29):
  if coeff<=M:return after*10**28==total
  if coeff%10:return True
  coeff//=10
 return True

start_amts=[F(0),F(1),F(10),F(1000),F(10000),F(M),F(M-1),F(M,10),F(M,10**28),
 F(1,10**28),F(1,10**27),F(5,10**28),F(125,10**3),F(1,10**12),F(10**18)]
n=0;blocked_exact=0;blocked_round_after_sale=0;normal_after_sale=0;complete_loss=0;overflow=0
for a,b in itertools.product(start_amts,start_amts[1:]):
 for proportional in (False,True):
  possible=exact_store(a+b) is not None
  after=nearest_store(a+b)
  allowed=candidate_add(a,b,after,proportional)
  expected=(after is not None and (after==a+b if not proportional else after>a and (not possible or after==a+b)))
  assert allowed==expected
  if proportional:
   if allowed:normal_after_sale+=1
   else:
    if after==a:complete_loss+=1
    elif after is None:overflow+=1
    else:blocked_round_after_sale+=1
  elif not allowed:blocked_exact+=1
  n+=1
sales=0;ordinary_repurchase=0
for amount in (1,10,100,1000,10000,1234,987654):
 for qty in (3,7,9,11,30,100):
  for sold in (1,2,3):
   if sold>=qty:continue
   x=F(amount);basis=nearest_store(x*sold/qty);left=nearest_store(x-basis)
   assert basis is not None and basis>0 and basis<=x and 0<left<x
   # Prior C# reference ordinary sale including repeating division; no exact
   # residual test remains. Quantity residual is integer and exact.
   sales+=1
   for price in (1,100,10000,987654):
    purchase=F(price)
    assert candidate_add(left,purchase,nearest_store(left+purchase),True)
    ordinary_repurchase+=1
assert candidate_add(F(1000),F(1,10**28),F(1000),False) is False
assert candidate_add(F(1000),F(1,10**28),F(1000),True) is False
assert candidate_add(F(M),F(1),None,True) is False
assert candidate_add(F(0),F(1,10**28),F(1,10**28),False)
print(json.dumps({"blob":identity,"comparison_conditions":n,
 "strict_direct_blocked":blocked_exact,"after_partial_sale_admitted":normal_after_sale,"after_partial_sale_direct_amount_erased_blocked":complete_loss,
 "after_partial_sale_overflow_blocked":overflow,"after_partial_other_reject":blocked_round_after_sale,
 "ordinary_partial_sales":sales,"ordinary_repurchases":ordinary_repurchase,
 "v1_residual_new_HOLD_now_preserved":len(ordinary_sale_model()),
 "unverified":"partial-sale approximation, fractional gain and account amount aggregate; CLR/Windows/real data NOT_RUN"},ensure_ascii=False,indent=2))
