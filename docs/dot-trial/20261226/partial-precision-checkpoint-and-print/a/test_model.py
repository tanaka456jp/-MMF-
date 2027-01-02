"""Bounded CLR decimal (tiny positive basis integer units of 1e-28; all quantities cents)."""
from fractions import Fraction as F
from decimal import Decimal as D,localcontext,ROUND_HALF_EVEN
from pathlib import Path
import json,subprocess,collections
p=Path(__file__).parent;out=collections.Counter()
def blob(file):return subprocess.check_output(['git','hash-object',str(file)],text=True).strip()
assert all(blob(p/k/'Ledger.cs')=='8659be8e73ea2197b94ec32e79cc089bb2764d55' and blob(p/k/'ReferenceCalculation.cs')=='56a0d99dffe106a9843019f835d5b70809bcb21d' for k in ('base0','base1'))
base=(p/'base0/Ledger.cs').read_text();can=(p/'candidate/desktop/Mmf.Core/Ledger.cs').read_text()
assert 't.Quantity == q ? y : y * t.Quantity / q' in base
assert 'SplitReferenceBasis(f,t.Quantity,q)' in can and 'SplitReferenceBasis(y,t.Quantity,q)' in can
def old_new(b,s,q):
 if s==q:return b,(b,0)
 prod=F(b*s,100); w=round(prod); a=round(F(w*100,q))
 if w!=prod:
  debit,rest=divmod(b*s,q)
  return a,None if rest else (debit,b-debit)
 return a,(a,b-a) if 0<a<b else None
def independent(b,s,q):
 # Decimal multiplication exact in high precision, competing one-step exact quota.
 exact1=D(b)*D(s)/100
 quotient=D(b)*D(s)/q
 olds=(exact1.to_integral_value(rounding=ROUND_HALF_EVEN)*100/D(q)).to_integral_value(rounding=ROUND_HALF_EVEN)
 if s==q:return b,(b,0)
 if exact1==int(exact1):
  a=int(quotient.to_integral_value(rounding=ROUND_HALF_EVEN))
  return int(olds),(a,b-a) if 0<a<b else None
 if (b*s)%q:return int(olds),None
 a=(b*s)//q
 return int(olds),(a,b-a)
with localcontext() as c:
 c.prec=95
 for q in range(2,61):
  for s in range(1,q+1):
   for b in range(1,41):
    o,n=old_new(b,s,q);assert (o,n)==independent(b,s,q)
    out['all']+=1
    if n is None:out['hold']+=1
    elif s==q:out['full_unchanged']+=1
    else:
     assert 0<n[0]<b and 0<n[1]<b and sum(n)==b
     if n[0]!=o:out['exact_recovered_different']+=1
     else:out['partial_unchanged']+=1
    if s!=q and o>b:out['old_negative_retained']+=1;assert n is None or n[1]>0
witnesses=[]
for b,s,q,expected in [(6,9,10,(10,None)),(6,1,2,(0,(3,3))),(26,2,4,(25,(13,13))),(1,55,60,(2,None)),(6,10,10,(6,(6,0)))]:
 assert old_new(b,s,q)==expected
 witnesses.append(dict(basis_ticks=b,sold_100=s,held_100=q,old_debit=expected[0],new_pair=expected[1],exact_quota=str(F(b*s,q))))
# independently derive C# constructor bit joins positive+large; host C# not run
print(json.dumps(dict(scope='synthetic tiny input grid; not native .NET',counts=dict(out),witnesses=witnesses,candidate_blob=blob(p/'candidate/desktop/Mmf.Core/Ledger.cs')),indent=2))
