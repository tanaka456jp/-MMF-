"""Independent exact rational model of the specific guarded operation, no CLR claim."""
from fractions import Fraction
from itertools import product
import json,hashlib
from pathlib import Path
F=Fraction
M=(1<<96)-1
MAX_SCALE=28

def round_coeff(n,d):
    """Round an exact integer ratio to nearest with ties to even, independent of Python round()."""
    sign=-1 if n<0 else 1
    q,r=divmod(abs(n),d)
    if r*2>d or r*2==d and q%2:q+=1
    return q*sign

def bounded_decimal(v):
    for scale in range(MAX_SCALE,-1,-1):
        c=round_coeff(v.numerator*10**scale,v.denominator)
        if abs(c)<=M:return F(c,10**scale)
    raise OverflowError()

def cost_according_to_original(q,basis,sold):
    if sold==q:return basis
    return bounded_decimal(bounded_decimal(basis*sold)/q)

def admitted_opening(q,f,y):
    return q>=0 and f>=0 and y>=0 and ((q==0 and f==0 and y==0) or (q>0 and f>0 and y>0))

def admitted_sale(q,sold): return 0<sold<=q

def test(q,f,y,sold):
    if not admitted_opening(q,f,y) or not admitted_sale(q,sold):return "PRIOR_HOLD"
    try:
        fc,yc=cost_according_to_original(q,f,sold),cost_according_to_original(q,y,sold)
        remain=(bounded_decimal(q-sold),bounded_decimal(f-fc),bounded_decimal(y-yc))
    except OverflowError:return "PRIOR_OVERFLOW"
    # Existing final SpecialCalculation.Validate runs before the proposed guard.
    if not admitted_opening(*remain): return "PRIOR_HOLD"
    proposed=(q>0 and sold>0 and ((f>0 and fc==0) or (y>0 and yc==0)))
    mathematically_lost=(f*sold/q>0 and fc==0) or (y*sold/q>0 and yc==0)
    assert proposed==mathematically_lost
    if proposed:return "NEW_HOLD"
    return "RETAIN_FULL" if sold==q else "RETAIN_ROUNDED_POSITIVE" if fc!=f*sold/q or yc!=y*sold/q else "RETAIN_EXACT"

qs=[F(s) for s in ("0","0.000000000002","0.000000000003","1","3","9999999999","100000000000","1000000000000")]
sources=[F(s) for s in ("0","0.000000000001","0.000000000002","0.0000000000010000000000000001","0.000000000000000000000000001","0.0000000000000000000000000001","1","3","9","100000000000","1000000000000")]
sales=[F(s) for s in ("0","0.000000000001","0.000000000002","0.00004","0.00005","0.00006","1","2","3","100000000000")]
counts={}
for q,f,y,sold in product(qs,sources,sources,sales):
    k=test(q,f,y,sold);counts[k]=counts.get(k,0)+1
# Confirm half-unit and intermediate-product guards separately.
q=F(10**12);f=F(1,10**12)
boundary=[]
for sale in [F(4,10**5),F(5,10**5),F(6,10**5),F(1,10**4)]:
 c=cost_according_to_original(q,f,sale)
 boundary.append((str(sale),str(c),test(q,f,F(10**12),sale)))
assert boundary[0][1]==boundary[1][1]=="0"
assert boundary[2][1]==str(F(1,10**28))
# A positive intermediate can disappear before division, with a nonzero exact final allocation.
q=F(2,10**12);f=F(1,10**27);sale=F(1,10**12)
assert cost_according_to_original(q,f,sale)==0 and f*sale/q==F(1,2*10**27)
assert test(q,f,F(1),sale)=="NEW_HOLD"
# Genuine zero opening basis is never an originally eligible positive-quantity sale.
assert test(F(1),F(0),F(1),F(1))=="PRIOR_HOLD"
assert test(F(0),F(0),F(0),F(1))=="PRIOR_HOLD"
assert test(F(3),F(2),F(7),F(3))=="RETAIN_FULL"
# Replay source quantity domain: every admitted cut and trade/transfer ≤1e12
# and scale ≤12; even a loose cumulative bound stays below the 96-bit limit.
max_quantity=(1+4096+64)*10**12
assert max_quantity*10**12<M
print(json.dumps({"model_total":sum(counts.values()),"categories":counts,"tie_even_boundary":boundary,
                  "intermediate_underflow_positive_exact_final_proven":True,"total_quantity_scaled_ceiling":max_quantity*10**12,
                  "decimal96_limit":M,"CLR":"NOT_RUN","Windows":"NOT_RUN"}))
