from decimal import Decimal
from fractions import Fraction
from itertools import product,permutations
import json
from pathlib import Path
from openpyxl import Workbook,load_workbook
LIMIT=(1<<96)-1
def frac(x):return Fraction(Decimal(str(x)))
def round_decimal(x):
    # Model nearest/even finite decimal; not a CLR execution.
    for scale in range(28,-1,-1):
        z=x*10**scale
        a,b=divmod(abs(z.numerator),z.denominator)
        if 2*b>z.denominator or 2*b==z.denominator and a%2:a+=1
        if a<=LIMIT:return Fraction(a if z>=0 else -a,10**scale)
    raise OverflowError
def exact_decimal(x):return round_decimal(x)==x
def old_match(target,parts):
    rem=target
    for p in parts:
        if p>rem:return False
        rem=round_decimal(rem-p)
    return not rem
def exact_match(target,parts):return sum(parts)==target
def old_total(parts):
    v=Fraction()
    for p in parts:v=round_decimal(v+p)
    return v
rows=[]
for magnitude,scale,reverse,kind in product([1,10**6,10**12,10**16,10**20,10**24,10**28],[1,6,12,18,24,28],[False,True],['tiny_extra','exact_split','equal_unrepresentable','mismatched_large']):
    big=frac(magnitude);tiny=Fraction(1,10**scale)
    if kind=='tiny_extra':
        outs=[big];ins=[big,tiny]
    elif kind=='exact_split':
        outs=[big];ins=[big/2,big/2]
    elif kind=='equal_unrepresentable':
        outs=[big,tiny];ins=[big,tiny]
    else:
        outs=[big,tiny];ins=[big,2*tiny]
    if not all(exact_decimal(v) for v in outs+ins):continue
    if reverse:outs=outs[::-1];ins=ins[::-1]
    def lex(v):
        return f"{Decimal(v.numerator)/Decimal(v.denominator):f}"
    # str exact via numerator denominator, not Decimal context which could round sums:
    def exact_text(v):
        for n in range(29):
            i=v*10**n
            if i.denominator==1:
                a=str(i.numerator).zfill(n+1)
                return a if n==0 else a[:-n]+'.'+a[-n:]
        raise ValueError
    rows.append((kind,reverse,','.join(exact_text(v) for v in outs),','.join(exact_text(v) for v in ins)))
for n in (10**20,10**24,10**28):
    big=Fraction(n)
    for vals in set(permutations([big-1,Fraction(1,2),Fraction(1,2)])):
        rows.append(('interim_carry',False,str(n),','.join(str(float(x)) if x.denominator!=1 else str(x.numerator) for x in vals)))
wb=Workbook();ws=wb.active;ws.append(['kind','reverse','out','in'])
for r in rows:ws.append(r)
path=Path('synthetic_group_quantities.xlsx');wb.save(path);wb.close()
result=[]
for kind,reverse,os,is_ in list(load_workbook(path,read_only=True).active.values)[1:]:
    o=[frac(x) for x in os.split(',')];i=[frac(x) for x in is_.split(',')]
    try:old=old_total(o)==old_total(i)
    except OverflowError:old=False
    new=sum(o)==sum(i) and exact_decimal(sum(o))
    if len(o)==1:search_old=old_match(o[0],i);search_new=exact_match(o[0],i)
    elif len(i)==1:search_old=old_match(i[0],o);search_new=exact_match(i[0],o)
    else: search_old=search_new=None
    result.append(dict(kind=kind,reverse=reverse,out=os,inc=is_,old=old,new=new,old_search=search_old,new_search=search_new))
print(json.dumps(dict(total=len(result),old_false_accept=sum(r['old'] and not r['new'] for r in result),
 old_false_reject=sum(not r['old'] and r['new'] for r in result),normal_accepted=sum(r['old'] and r['new'] for r in result),
 old_rejected=sum(not r['old'] and not r['new'] for r in result),
 old_search_false=sum(r['old_search'] is True and r['new_search'] is False for r in result),
 old_search_miss=sum(r['old_search'] is False and r['new_search'] is True for r in result),cases=result),indent=2))
