"""Narrow rational source model: exact-vs-approximate foreign/yen history.
No CLR, no tax policy, no real data; ordinary legal decimal storage limits only.
"""
from fractions import Fraction as F
from pathlib import Path
import json,hashlib
MAX=(1<<96)-1

def rep(x):
 return any((v:=x*10**s).denominator==1 and abs(v.numerator)<=MAX for s in range(29))

def nearest(x):
 for s in reversed(range(29)):
  k=round(x*10**s)
  if abs(k)<=MAX:return F(k,10**s)
 raise OverflowError

def v2_retained(before,amount,after,proportional):
 if not proportional:return before+amount==after
 if after<=before:return False
 total=before+amount
 return after==total if rep(total) else True

rows=[]
for currency,q,f,y in [('JPY',2,F(2000),F(2000)),('USD',3,F(3000),F(1)),('USD',3,F(1),F(3000))]:
 for account in ('General','Specific'):
  allocf=f/q;allocy=y/q;df=nearest(allocf);dy=nearest(allocy)
  rf=nearest(f-df);ry=nearest(y-dy)
  precise_f=(df==allocf and rf==f-df);precise_y=(dy==allocy and ry==y-dy)
  # Attack only the exactly preserved denomination; the other gets a
  # normal representable positive explicit amount. JPY remains equal.
  for multiplier in (11,15,19):
   tiny=F(multiplier,10**26)
   incoming_f=tiny if precise_f else F(1)
   incoming_y=tiny if precise_y else F(1)
   endf,endy=nearest(rf+incoming_f),nearest(ry+incoming_y)
   # V2 after partial sale is approximate irrespective of denomination.
   v2=v2_retained(rf,incoming_f,endf,True) and v2_retained(ry,incoming_y,endy,True)
   # Conserve each independently still-exact dimension, but allow preexisting
   # nonterminating reference approximation of the other. This is a design
   # suggestion only, not product code or legal rounding authority.
   strict_dim=v2_retained(rf,incoming_f,endf,not precise_f) and v2_retained(ry,incoming_y,endy,not precise_y)
   assert v2 and not strict_dim
   assert (precise_f and endf-rf!=incoming_f and endf>rf) or (precise_y and endy-ry!=incoming_y and endy>ry)
   rows.append(dict(currency=currency,account=account,q=q,foreign_before=str(f),yen_before=str(y),foreign_previous_exact=precise_f,yen_previous_exact=precise_y,foreign_incoming=str(incoming_f),yen_incoming=str(incoming_y),foreign_retained=str(endf-rf),yen_retained=str(endy-ry),v2=v2,per_dimension_fence=strict_dim))
print(json.dumps({'cases':len(rows),'v2_preserves_independent_exact_basis':0,'v2_approximately_admitted':len(rows),'dimension_fence_rejects':len(rows),'scope':'reference arithmetic residual before and after partial sale; not new regression from old; NOT_RUN CLR'},indent=2))
(Path(__file__).parent/'arithmetic_result.json').write_text(json.dumps(rows,indent=2)+'\n')
