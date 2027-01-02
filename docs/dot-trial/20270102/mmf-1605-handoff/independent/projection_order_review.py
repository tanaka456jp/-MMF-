from collections import namedtuple
from datetime import date
from itertools import product, permutations
from pathlib import Path
E=namedtuple('E','account date row kind quantity foreign yen')
D=lambda y,m,d:date(y,m,d)
fixture=[E('G',D(2024,1,1),12,'buy',300,300,45000),E('G',D(2025,9,30),14,'sell',200,200,30000),E('S',D(2024,1,1),13,'buy',50,50,8000)]

def ordered(xs): return all(a.date<=b.date for a,b in zip(xs,xs[1:]))
def old(events):
 if not ordered(events):raise ValueError('取引順序不一致')
 return project(events)
def stable(events):
 if any(e.account not in ('G','S') for e in events):raise ValueError('口座不明')
 if len({(e.account,e.row) for e in events})!=len(events):raise ValueError('duplicate source/row')
 if any(any((x.date,x.row)>(y.date,y.row) for x,y in zip(a,a[1:])) for a in ([e for e in events if e.account==account] for account in ['G','S'])):raise ValueError('取引順序不一致')
 return project(sorted(events,key=lambda e:e.date))
def project(events):
 g=s=(0,0,0); year=2024;rows=[]
 buys=[]
 def flush():
  if buys:rows.append(('buy',buys[0].date,buys[-1].date,g,s));buys.clear()
 for e in events:
  while year<e.date.year:
   flush();rows.append(('year',year,g,s));year+=1
  if e.kind!='buy':flush()
  if e.account=='G':g=e.quantity,e.foreign,e.yen
  else:s=e.quantity,e.foreign,e.yen
  if e.kind=='buy':buys.append(e)
  else:rows.append((e.kind,e.date,g,s))
 flush();rows.append(('end',g,s));return rows

def attempt(fn,x):
 try:return fn(x)
 except ValueError:return 'HOLD'
print('actual fixed fixture model',attempt(old,fixture),attempt(stable,fixture))
assert attempt(old,fixture)=='HOLD' and attempt(stable,fixture)[-1]==('end',(200,200,30000),(50,50,8000))
assert attempt(stable,fixture)[-1][1][-1]/attempt(stable,fixture)[-1][1][0]==150
# Enumerate canonical per-account source date orders, all interleavings; sorted
# date merge must preserve within-account calculated state, not recompute balances.
counts=[0,0,0,0]
for dates in product((D(2024,1,1),D(2024,12,31),D(2025,1,1)),repeat=4):
 g=[E('G',dates[i],i,'buy' if i==0 else 'sell',300-100*i,300-100*i,45000-15000*i) for i in range(2)]
 s=[E('S',dates[i+2],i,'buy',25*(i+1),25*(i+1),4000*(i+1)) for i in range(2)]
 if not ordered(g) or not ordered(s):continue
 for xs in permutations(g+s):
  original=attempt(old,xs); candidate=attempt(stable,xs)
  account_order=all([e.row for e in xs if e.account==a]==[0,1] for a in ['G','S'])
  if account_order:
   assert candidate!='HOLD' and candidate[-1]==('end',(200,200,30000),(50,50,8000))
   if original=='HOLD': counts[0]+=1
   else:assert original==candidate;counts[1]+=1
  elif not ordered([e for e in xs if e.account=='G']) or not ordered([e for e in xs if e.account=='S']):
   assert candidate=='HOLD';counts[2]+=1
  else: assert candidate=='HOLD';counts[3]+=1 # same day within account row reversal also rejected
print('correct canonical merged, old good unchanged, bad per-account date HOLD, equal-date row inversion HOLD',counts)

for bad in (fixture+[fixture[0]], fixture+[fixture[-1]._replace(account="UNKNOWN")]): assert attempt(stable,bad)=="HOLD"
print("duplicate row / unknown account HOLD both")
