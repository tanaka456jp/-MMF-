"""Independent exact fraction / 96-bit decimal arithmetic model of stock/bond
ordinary partial sale, with endpoint representability and documented fill
scalar bounds. Not a native C# replay or source-authenticity test.
"""
from fractions import Fraction as F
import itertools,json,collections
MAX=(1<<96)-1
Q=F(1,10**28)
def rounded96(x):
    for scale in range(28,-1,-1):
        n=round(x*10**scale)
        if abs(n)<=MAX:return F(n,10**scale)
    raise OverflowError
def bound_amount(x):return 0<=x<=10**12 and (x*10**12).denominator==1
def balance(q,f,y):
    return all(bound_amount(v) for v in [q,f,y]) and (f==y==0 if q==0 else f>0 and y>0)
def alloc(b,s,q):
    return b if s==q else rounded96(rounded96(b*s)/q)
def small(v):return 0<v<=10**8 and (v*10**6).denominator==1
counts=collections.Counter(); examples={}
bases=[F(1,10**12),F(2,10**12),F(10,10**12),F(1,10**8),F(1,10**4),F(1),F(100),F(200000),F(100000000)]
for route,unit,account,q,s,f,y in itertools.product(['sequential','mixed'],['share','face100'],['general','specific'],map(F,[100,10**6,10**9,10**11,10**12]),[F(1,10**6),F(1,10**5),F(1,1000),F(1,10),F(1),F(100)],bases,bases):
    if s>q:continue
    quote=1 if unit=='share' else 100; price=F(quote); foreign_total=s; yen_total=s*100
    assert small(s) and small(price) and bound_amount(foreign_total) and bound_amount(yen_total)
    assert s*price==foreign_total*quote and balance(q,f,y)
    fa,ya=alloc(f,s,q),alloc(y,s,q)
    exactf,exacty=f*s/q,y*s/q
    assert exactf>0 and exacty>0
    end=rounded96(q-s),rounded96(f-fa),rounded96(y-ya)
    old_endpoint=balance(*end)
    new_endpoint=old_endpoint and fa>0 and ya>0
    label='old_endpoint_held' if not old_endpoint else 'new_held' if not new_endpoint else 'preserved'
    counts[(route,unit,account,label)]+=1
    if label=='new_held':
        reason='both' if fa==ya==0 else 'foreign' if fa==0 else 'yen'
        counts[(route,unit,account,'zero_'+reason)]+=1
        examples.setdefault(reason,dict(q=str(q),sold=str(s),f=str(f),y=str(y),fa=str(fa),ya=str(ya),exactf=str(exactf),exacty=str(exacty),end=list(map(str,end))))
# Full sale of positive starting bases never zero; valid sizes include normal fill limits.
assert alloc(F(1,10**12),F(100),F(100))==F(1,10**12)
print(json.dumps(dict(counts=[(*k,v) for k,v in sorted(counts.items())],examples=examples),indent=2))
