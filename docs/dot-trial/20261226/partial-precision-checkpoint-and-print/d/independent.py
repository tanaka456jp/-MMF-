"""Offline only. Mathematical Decimal(96-bit, maximum scale 28) model, not .NET."""
import re,json,sys
from fractions import Fraction as F
from pathlib import Path
from itertools import product
from datetime import date
from io import BytesIO
from openpyxl import Workbook,load_workbook
root=Path(__file__).resolve().parents[1]
MAX=(1<<96)-1
def dec(x):
    x=F(x)
    for k in reversed(range(29)):
        n=round(x*10**k)
        if abs(n)<=MAX:return F(n,10**k)
    raise OverflowError
def old(b,s,h):
    if s==h:return b,F(0)
    d=dec(dec(b*s)/h);return d,dec(b-d)
def new(b,s,h):
    if s==h:return b,F(0)
    w=dec(b*s)
    if w!=b*s:
        d=b*s/h;r=b-d
        return (d,r) if d>0 and r>0 and dec(d)==d and dec(r)==r else None
    d=dec(w/h);r=dec(b-d)
    return (d,r) if d>0 and r>0 else None
a={'synthetic_rounding_model':{},'witnesses':{}}
def tick(v):return int(v*10**28)
for h,s,b in product(range(2,20),range(1,19),[1,3,6,9,13,27,41]):
    if s>=h:continue
    bv=F(b,10**28);sv=F(s,100);hv=F(h,100);ans=new(bv,sv,hv)
    tag='hold' if ans==None else 'unchanged' if ans==old(bv,sv,hv) else 'changed'
    a['synthetic_rounding_model'][tag]=a['synthetic_rounding_model'].get(tag,0)+1
    if ans:assert min(ans)>0 and sum(ans)==bv
bv=F(1);first=new(bv,F(1),F(3));second=new(first[1],F(1,10),F(2));o=old(first[1],F(1,10),F(2))
assert second is None and min(o)>0
a['witnesses']['positive_two_sales']={'initial':1,'held_initial':3,'sold1':1,'sold2':'0.1','first_retained_ticks':tick(first[1]),'old_second_pair_ticks':list(map(tick,o)),'candidate_second':'HOLD'}
n=new(F(13),F(1),F(3));assert sum(n)-13==F(3,10**28)
a['witnesses']['limits_of_exactness']={'initial':13,'held':3,'sold':1,'pair_ticks':list(map(tick,n)),'raw_excess_ticks':3}
a['witnesses']['tiny_exact']=list(map(tick,new(F(6,10**28),F(1,100),F(2,100))))
assert a['witnesses']['tiny_exact']==[3,3]
def ident(s,k,d):
    # Independent supported-language model, NOT DateOnly.TryParseExact execution.
    m=re.fullmatch(k+'数量（([0-9]{4})(?:/([0-9]{1,2})/([0-9]{1,2})|-([0-9]{2})-([0-9]{2}))）',s.strip())
    if not m:return False
    try:return date(int(m[1]),int(m[2] or m[4]),int(m[3] or m[5]))==d
    except ValueError:return False
b={'accepted':0,'rejected':0,'old_false_ready':0}
header= ['銘柄コード','銘柄名（最終確認名）','台帳シート名','取引件数']
s0,s1=date(2024,2,29),date(2025,1,1)
op=['2024/2/29','2024/02/29','2024-02-29','2024/3/01','2025/2/29','R6.2.29','2024/02/29 12:00']
cl=['2025/1/1','2025/01/01','2025-01-01','2024/2/29','2025/1/2','2025-1-1','']
for rot,i,j in product(range(3),range(7),range(7)):
    labels=header+['期首数量（'+op[i]+'）','期末数量（'+cl[j]+'）'];labels=labels[rot:]+labels[:rot]
    wb=Workbook();ws=wb.active;ws.append(['decoy']);ws.append(labels);stream=BytesIO();wb.save(stream);stream.seek(0)
    wb2=load_workbook(stream,read_only=True);values=next(wb2.active.iter_rows(min_row=2,max_row=2,values_only=True));wb2.close()
    x=next(s for s in values if s.startswith('期首数量'));y=next(s for s in values if s.startswith('期末数量'))
    tag=ident(x,'期首',s0) and ident(y,'期末',s1)
    assert tag==(i<3 and j<3)
    b['accepted' if tag else 'rejected']+=1
    if not tag and y.endswith('）') and x.endswith('）'):b['old_false_ready']+=1
print(json.dumps({'A':a,'B':b},indent=2))
