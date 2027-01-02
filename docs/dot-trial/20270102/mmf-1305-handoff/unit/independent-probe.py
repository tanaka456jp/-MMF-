"""Independent exact rational / CLR decimal-representability model of report/UI
unit display. NOT actual CLR or WPF; source call-binding reviewed separately."""
from fractions import Fraction as F
import itertools,json,collections
MAX=(1<<96)-1
def rounded(x):
 for scale in range(28,-1,-1):
  coefficient=round(x*(10**scale))
  if abs(coefficient)<=MAX:return F(coefficient,10**scale)
 raise OverflowError()
def format_n(value):
 if value is None:return '—'
 sign='-' if value<0 else '';value=abs(value)
 whole=value.numerator//value.denominator;frac=value-whole
 text=f'{whole:,}';digits=[]
 while frac and len(digits)<28:
  frac*=10;d=frac.numerator//frac.denominator;digits.append(str(d));frac-=d
 return sign+text+('.'+''.join(digits) if digits else '')
def representable(x):
 return any((x*(10**s)).denominator==1 and abs(x*(10**s))<=MAX for s in range(29))
qs=[F(0),F(1,10**28),F(1,10**12),F(1,1000),F(1,10),F(1,2),F(1),F(2),F(3),F(10),F(10**10),F(10**20),F(MAX)]
ys=[F(0),F(1,10**28),F(2,10**28),F(3,10**28),F(1,10**12),F(1,100),F(1),F(246912,100),F(10**12),F(10**20),F(MAX-1),F(MAX)]
records=[]
for route,q,y in itertools.product(['account_grid','detail_grid','sample_projection'],qs,ys):
 assert representable(q) and representable(y)
 # Actual valid zero holding carries zero basis; nonzero holdings positive.
 if (q==0)!=(y==0):continue
 if q==0:old='—';new='—';out='zero_holding'
 else:
  try:
   ratio=rounded(y/q);old=format_n(ratio);new='表示精度未満' if ratio==0 and y>0 else old
   out='underflow' if ratio==0 else 'positive'
  except OverflowError:old='OverflowException';new='表示範囲超過';out='overflow'
 records.append(dict(route=route,q=str(q),y=str(y),old=old,new=new,kind=out))
assert {r['new'] for r in records if r['q']=='2' and r['y']=='61728/25'}=={'1,234.56'}
assert {r['new'] for r in records if r['q']=='3' and r['y']=='1'}=={'0.3333333333333333333333333333'}
print(json.dumps(records,ensure_ascii=False,indent=2))
