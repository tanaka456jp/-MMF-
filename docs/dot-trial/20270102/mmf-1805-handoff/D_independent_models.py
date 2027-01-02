import json,sqlite3,unicodedata,itertools,re,hashlib,collections
from fractions import Fraction as F
from pathlib import Path
ROOT=Path(__file__).resolve().parent
up=ROOT.parent
def A():
 code=(up/'mmf-jan2-1805-a/dedicated/desktop/Mmf.Core/FxProductPeriodReplay.cs').read_text()
 old=(ROOT/'base-0/desktop/Mmf.Core/FxProductPeriodReplay.cs').read_text()
 assert 'CheckDistinctSequentialReceiptPages(fills);' in code and 'CheckDistinctSequentialReceiptPages' not in old
 def ident(s):return ' '.join(unicodedata.normalize('NFKC',s).strip().upper().split())
 def folio(s):
  n=s[2:] if s.startswith('P.') else (s[1:] if s.startswith('P') else s)
  n=n.lstrip(' ')
  return n.lstrip('0') or None if re.fullmatch('[0-9]{1,32}',n) else None
 def gate(a,b):
  if len(set(map(ident,(a,b))))!=2:return 'prior_hold'
  parts=[[s.strip() for s in ident(x).split('/')] for x in (a,b)]
  for p in parts:
   if len(p)!=2 or not p[0]:return 'ok'
  if all(folio(p[1]) for p in parts) and (parts[0][0],folio(parts[0][1]))==(parts[1][0],folio(parts[1][1])):return 'new_hold'
  return 'ok'
 p=ROOT/'a_fiction.db';p.unlink(missing_ok=True)
 con=sqlite3.connect(p);con.execute('create table fills (case_id integer, source text, first_q integer, usd integer, yen integer)')
 cases=[]
 for base in ['Independent Slip A','Synthetic-Slip 98','分配資料甲']:
  for page in [3,28,999]:
   variants=[str(page),f'p{page}',f'P. {page:03d}',f'Ｐ．{str(page).translate(str.maketrans("0123456789","０１２３４５６７８９"))}',f'{page:06d}']
   for a,b in itertools.product(variants, variants):
    cases.append((base+' / '+a,base.upper()+'／'+b,'alias'))
   for a,b in [(f'{base}/p{page}',f'{base}/p{page+1}'),(f'{base}/p{page}',f'{base}-2/p{page}'),(f'{base}/p{page}/r1',f'{base}/p{page}/r2'),(f'{base}-receipt A',f'{base}-receipt B'),(f'{base}/p0',f'{base}/p.0'),(f'{base}/abc',f'{base}/def')]:cases.append((a,b,'control'))
 for i,(a,b,k) in enumerate(cases):
  for s in (a,b):con.execute('insert into fills values(?,?,?,?,?)',(i,s,2,23,3000))
 con.commit();con.close();before=p.read_bytes()
 con=sqlite3.connect(f'file:{p}?mode=ro',uri=True)
 out=[]
 for i,(a,b,k) in enumerate(cases):
  vals=con.execute('select source,first_q,usd,yen from fills where case_id=? order by rowid',(i,)).fetchall()
  x,y=[v[0] for v in vals]; result=gate(x,y)
  if k=='alias':assert result in ('new_hold','prior_hold')
  else:assert result=='ok'
  assert [v[1:] for v in vals]==[(2,23,3000)]*2
  out.append(dict(case=i,kind=k,result=result))
 con.close();assert p.read_bytes()==before
 (ROOT/'a_review.json').write_text(json.dumps(out))
 print('A',len(out),collections.Counter(v['result'] for v in out))
def C():
 code=(up/'mmf-jan2-1805-c/dedicated/desktop/Mmf.Core/ReferenceReports.cs').read_text()
 assert 'Calculator.Calculate(account.Opening,rows.Select(x=>x.Balance.Trade))' in code and 'replay.SequenceEqual(rows.Select(x=>x.Balance))' in code
 def calc(initial,rows):
  q,f,y=map(F,initial);result=[]
  for d,r,s,k,n,fx,jpy in rows:
   cost=gain=None
   if k=='sell':
    avgf=f/q;avgy=y/q;f-=avgf*n;cost=avgy*n;y-=cost;q-=n;gain=jpy-cost
   else:q+=n;f+=fx;y+=jpy
   result.append((q,f,y,cost,gain))
  return result
 def oldgate(o,rows,balances,summary):
  if any(a[0]>b[0] for a,b in zip(rows,rows[1:])):return False
  fin=balances[-1][:3] if balances else o
  return tuple(fin)==summary[:3] and sum((b[3] or 0) for b in balances)==summary[3] and sum((b[4] or 0) for b in balances)==summary[4]
 def newgate(o,rows,bal,summary):
  return oldgate(o,rows,bal,summary) and all((a[0],a[1])<=(b[0],b[1]) for a,b in zip(rows,rows[1:])) and calc(o,rows)==bal
 cases=[]
 for currency,m in itertools.product(['USD','AUD'],[1,2,7]):
  initial=(4,8,1200*m)
  rows=[(1,2,'source_A','buy',4,8,1200*m),(1,2,'source_B','sell',2,6,720*m),(1,3,'source_B','sell',2,8,890*m),(2,1,'source_C','buy',4,8,1200*m)]
  balances=calc(initial,rows);summary=(*balances[-1][:3],sum(b[3] or 0 for b in balances),sum(b[4] or 0 for b in balances))
  cases.append((initial,rows,balances,summary,'valid'))
  for ix,jx in itertools.product(range(3),range(3)):
   mut=list(balances);v=list(mut[ix]);v[jx]+=1;mut[ix]=tuple(v);cases.append((initial,rows,mut,summary,'intermediate'))
  for ix in (3,4):
   mut=list(balances);a=list(mut[1]);b=list(mut[2]);a[ix]+=1;b[ix]-=1;mut[1]=tuple(a);mut[2]=tuple(b);cases.append((initial,rows,mut,summary,'offset'))
  # same-date Row descending, but same opening/final aggregate and correct row math
  reord=[rows[0],rows[2],rows[1],rows[3]];bal=calc(initial,reord);su=(*bal[-1][:3],sum(b[3] or 0 for b in bal),sum(b[4] or 0 for b in bal));cases.append((initial,reord,bal,su,'order'))
  # exact valid equal-date+equal-row distinct sources, empty account, true zero no trades
  cases.append((initial,[],[],(*initial,0,0),'valid'))
  cases.append(((0,0,0),[],[],(0,0,0,0,0),'valid'))
 records=[]
 for o,r,b,s,k in cases:
  old=oldgate(o,r,b,s);new=newgate(o,r,b,s)
  assert old and new==(k=='valid')
  records.append(dict(initial=o,rows=r,balances=b,summary=s,case=k,old=old,new=new))
 # Preserve synthetic physical fixture and exact rational data separately.
 p=ROOT/'c_review.json';p.write_text(json.dumps(records,default=str,indent=2))
 print('C',len(records),collections.Counter((x['case'],x['old'],x['new']) for x in records))
A();C()
