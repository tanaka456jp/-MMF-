"""Two independent exact oracles for bounded synthetic decimal branches. Not native CLR."""
from fractions import Fraction as F
from decimal import Decimal as D,localcontext,ROUND_HALF_EVEN
from pathlib import Path
import json,subprocess,collections,itertools
p=Path(__file__).parent;out=collections.Counter()
def blob(file):return subprocess.check_output(['git','hash-object',str(file)],text=True).strip()
assert all(blob(p/k/'Ledger.cs')=='8659be8e73ea2197b94ec32e79cc089bb2764d55' and blob(p/k/'ReferenceCalculation.cs')=='56a0d99dffe106a9843019f835d5b70809bcb21d' for k in ('base0','base1'))
base=(p/'base0/Ledger.cs').read_text();can=(p/'candidate/desktop/Mmf.Core/Ledger.cs').read_text()
assert 't.Quantity == q ? y : y * t.Quantity / q' in base
assert 'SplitReferenceBasis(f,t.Quantity,q)' in can and 'SplitReferenceBasis(y,t.Quantity,q)' in can
assert 'if(rest.IsZero && TryExactPositive(debit,out var exactDebit)' in can and 'if(allocated<=0 || remaining<=0)' in can
def old_new(b,s,q):
 if s==q:return b,(b,0)
 prod=F(b*s,100); w=round(prod); a=round(F(w*100,q))
 if w!=prod:
  debit,rest=divmod(b*s,q)
  if not rest:return a,(debit,b-debit)
 return a,(a,b-a) if 0<a<b else None
def independent(b,s,q):
 if s==q:return b,(b,0)
 exact1=D(b)*D(s)/100
 olds=int((exact1.to_integral_value(rounding=ROUND_HALF_EVEN)*100/D(q)).to_integral_value(rounding=ROUND_HALF_EVEN))
 if exact1!=int(exact1) and not (b*s)%q:
  a=(b*s)//q
  return olds,(a,b-a)
 return olds,(olds,b-olds) if 0<olds<b else None
with localcontext() as c:
 c.prec=95
 for q in range(2,61):
  for s in range(1,q+1):
   for b in range(1,41):
    o,n=old_new(b,s,q);assert (o,n)==independent(b,s,q)
    out['all']+=1
    if n is None:
     out['hold']+=1;assert not 0<o<b
    elif s==q:out['full_unchanged']+=1
    else:
     assert 0<n[0]<b and 0<n[1]<b and sum(n)==b
     if n[0]!=o:
      out['exact_recovered_different']+=1;assert F(b*s,q)==n[0]
     else:out['partial_unchanged']+=1
    if s!=q and o>b:out['old_negative']+=1;assert n is None or n[1]>0
    if s!=q and not 0<o<b:out['old_invalid']+=1;assert n is None or n[1]>0
    if s!=q and 0<o<b: assert n is not None
witnesses=[]
for b,s,q,expected in [(6,9,10,(10,None)),(6,1,2,(0,(3,3))),(26,2,4,(25,(13,13))),(1,55,60,(2,None)),(6,10,10,(6,(6,0)))]:
 assert old_new(b,s,q)==expected
 witnesses.append(dict(basis_ticks=b,sold_100=s,held_100=q,old_debit=expected[0],new_pair=expected[1],exact_quota=str(F(b*s,q))))
# Wider coefficient-model boundaries, including D's ordinary repeated sale witness;
# each arithmetic conversion uses largest representable scale (precision sufficient for the selected cases).
mx=2**96-1
def nearest(x):
 for scale in range(28,-1,-1):
  coeff=round(x*10**scale)
  if abs(coeff)<=mx:return F(coeff,10**scale)
 raise OverflowError
def nearest_decimal(x):
 with localcontext() as c:
  c.prec=240
  n=D(x.numerator)/D(x.denominator)
  for scale in range(28,-1,-1):
   coeff=(n*10**scale).to_integral_value(rounding=ROUND_HALF_EVEN)
   if abs(coeff)<=mx:return F(int(coeff),10**scale)
 raise OverflowError
def run(b,s,q):
 if s==q:return (b,F(0)),(b,F(0))
 w=nearest(b*s); a=nearest(w/q); rem=nearest(b-a)
 assert (w,a,rem)==(nearest_decimal(b*s),nearest_decimal(w/q),nearest_decimal(b-a))
 pair=(a,rem); exact=b*s/q
 if w!=b*s and nearest(exact)==exact and nearest(b-exact)==b-exact:
  return pair,(exact,b-exact)
 if a>0 and rem>0:return pair,pair
 return pair,None
b=F(1);q=F(3)
old,new=run(b,F(1),q);assert old==new
first=new;b=new[1];q-=1
old,new=run(b,F(1,10),q);assert old==new and all(z>0 for z in new)
normal=dict(first=list(map(str,first)),second=list(map(str,new)),exact=str(b/20))
coeff=[1,6,26,2**32-1,2**32,2**64-1,2**64,2**95,mx-1,mx]
fra=[F(1),F(1,10),F(5,100),F(3),F(55,100),F(4),F(1000),F(3,1000),F(1,10**28)]
wide=collections.Counter()
for n,scale,s,q in itertools.product(coeff,[0,1,7,14,21,28],fra,fra):
 if not 0<s<=q:continue
 b=F(n,10**scale)
 try: old,new=run(b,s,q)
 except OverflowError:
  wide['overflow_model']+=1;continue
 wide['assessed_model']+=1
 if new is None:
  wide['guard_hold']+=1;assert not all(z>0 for z in old)
 elif new!=old:
  wide['exact_recovered']+=1
  assert new==(b*s/q,b-b*s/q) and all(z>0 for z in new)
 else:
  wide['unchanged']+=1
  if s!=q:assert all(z>0 for z in new)
 if new is not None and s!=q and sum(new)!=b:
  wide['positive_legacy_conservation_unresolved']+=1
print(json.dumps(dict(scope='synthetic bounded integer/decimal model; native not run',counts=dict(out),witnesses=witnesses,
 normal_repeated_sale=normal,wider_coefficient_model=dict(wide),candidate_blob=blob(p/'candidate/desktop/Mmf.Core/Ledger.cs')),indent=2))
