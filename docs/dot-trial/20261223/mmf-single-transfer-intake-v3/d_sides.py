"""Pure synthetic row examples. No DB/real original accessed. Compare legacy sum with documented product side."""
from itertools import product
from collections import Counter
from decimal import Decimal as D
K={'買付':'buy','買':'buy','定期買付':'buy','再投資':'reinvest','累投':'reinvest','売':'sell','売付':'sell','売却':'sell','償還':'other','配当':'other','?':'other'}
def required(k,q,b,s,u):
 side=K[k]
 if side=='other' or side=='reinvest' and u=='bond' or q<=0:return False
 a,z=(s,b) if side=='sell' else (b,s)
 return a==q and (z or 0)==0
def v1(k,q,b,s,u):
 return q>0 and (b or 0)+(s or 0)==q
stats=Counter()
for k,q,b,s,u in product(K,(0,1,2,3,4),(None,0,1,2,3,4),(None,0,1,2,3,4),('stock','bond')):
 a=v1(k,q,b,s,u);o=required(k,q,b,s,u)
 assert not o or a;stats['cases']+=1
 if a and not o:stats['sum_false_ready']+=1
 if o:stats['genuine_normal']+=1
print(dict(stats))
def v2(k,q,b,s,u):
 if k in ('買','買付','定期買付'): side=0
 elif k in ('売','売付','売却'):side=1
 elif k in ('再投資','累投') and u=='stock':side=0
 else:return False
 qr=[b,s]
 return bool(q and qr[side]==q and (qr[1-side] or 0)==0)
n=fixed=0
for k,q,b,s,u in product(K,(0,1,2,3,4),(None,0,1,2,3,4),(None,0,1,2,3,4),('stock','bond')):
 a=v2(k,q,b,s,u);o=required(k,q,b,s,u);assert a==o
 if q>0 and v1(k,q,b,s,u) and not a: fixed+=1
 n+=1
print('V2 bounded side/kind model',n,'v1 false ready rejected; normal preserved',fixed,stats['genuine_normal'])
n=0; mismatch=0;ok=0
for k,q,pp,delta,orig in product((1,100),(1,2,100,250),(D('0.1234'),D('2.1400'),D('10.01')),(-1,0,1),(None,'same','different')):
 foreign=(D(q)*pp/D(k))+D(delta)/100000
 native_price=pp if orig=='same' else pp+D(1) if orig=='different' else None
 accepted=(native_price is None or native_price==pp) and q*pp==foreign*k and foreign>0
 should_be=delta==0 and orig!='different'
 assert accepted==should_be;n+=1;ok+=int(accepted);mismatch+=int(not accepted)
print('Original quote principal cross-check:',n,'accepted:',ok,'rejected:',mismatch)
