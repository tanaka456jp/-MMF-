from dataclasses import dataclass,replace
from decimal import Decimal as D
from itertools import product
from collections import Counter
from fractions import Fraction
@dataclass(frozen=True)
class Trade:
    security:str; currency:str; account:str; day:int; kind:str
    qty:D; foreign:D; yen:D|None; rate:D|None; source:str; row:int; receipt:int|None
def original_valid(o):
    q,f,y=o
    return q>=0 and f>=0 and y>=0 and ((q==0 and f==0 and y==0) or(q>0 and f>0 and y>0))
def gate(row,converted,fx_yen,fx_rate,issue,amount):
    route=(fx_rate is None and fx_yen==row.yen) if row.yen is not None else (fx_rate is not None and fx_rate>0 and (row.currency!='JPY' or fx_rate==1) and fx_yen==row.foreign*fx_rate)
    return amount>0 and row.qty>0 and row.foreign>0 and abs(fx_yen-amount)<=D('0.00000001') and fx_yen>0 and issue is None and route and converted==replace(row,yen=fx_yen,rate=fx_rate)
stats=Counter()
for kind,account,foreign,rate,day,receipt in product(['buy','sell','reinvest'],['general','specific'],map(D,['0.001','1','13.5']),map(D,['0.8','1.005','150.23']),[1,20,28],[None,31]):
    q=D(1);amount=foreign*rate
    row=Trade('S','USD',account,day,kind,q,foreign,None,None,'synthetic',5,receipt)
    correct=replace(row,yen=amount,rate=rate)
    assert gate(row,correct,amount,rate,None,amount)
    stats['normal']+=1
    mutants={'security':'Other','currency':'EUR','account':'specific' if account=='general' else 'general','day':day+1,'kind':'sell' if kind!='sell' else 'buy','qty':q+1,'foreign':foreign+1,'yen':amount+1,'rate':rate+1,'source':'other','row':6,'receipt':30}
    for k,v in mutants.items():
        bad=replace(correct,**{k:v})
        assert not gate(row,bad,amount,rate,None,amount)
        stats['old_binding_false_pass']+=1
    for issue in ('unresolved',''):
        assert not gate(row,correct,amount,rate,issue,amount)
        stats['old_issue_false_pass']+=1
    for bad in (None,D(0),D(-1),rate+1):
        assert not gate(row,replace(correct,rate=bad),amount,bad,None,amount)
        stats['old_coupled_rate_false_pass']+=1
    stated=replace(row,yen=amount)
    assert gate(stated,replace(stated,rate=None),amount,None,None,amount)
    assert not gate(stated,replace(stated,rate=rate),amount,rate,None,amount)
    stats['direct_valid']+=1;stats['old_manufactured_rate_false_pass']+=1
for q,f,y in product(map(D,[-1,0,1,10]),repeat=3):
    # no rows and exact account summary: old audit accepted any opening.
    expected=(q==0 and f==0 and y==0) or all(Fraction(x)>0 for x in [q,f,y])
    assert original_valid((q,f,y))==expected
    stats['valid_empty' if expected else 'old_opening_false_pass']+=1
r=Trade('tiny','USD','general',1,'buy',D(1),D(1),None,None,'synthetic',1,None)
for amt in map(D,['0.000000001','0.00000001']):
    for bad in (D(0),-amt):
        if abs(bad-amt)<=D('0.00000001'):
            assert not gate(r,replace(r,yen=bad,rate=None),bad,None,None,amt)
            stats['old_nonpositive_near_false_pass']+=1
print(dict(stats))
