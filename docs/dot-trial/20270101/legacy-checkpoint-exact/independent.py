"""Independent source-only rational vs value-level Decimal check, not CLR."""
from fractions import Fraction as F
from itertools import product
from pathlib import Path
from collections import Counter
import json

LIMIT=2**96-1
T=F(1,10**28)
M=F(LIMIT)

def decimal_value(x):
    # Value-level nearest 96-bit decimal, ties to even, scale <=28.
    x=F(x)
    sign=-1 if x<0 else 1
    x=abs(x)
    for s in range(28,-1,-1):
        n,r=divmod(x.numerator*10**s,x.denominator)
        if r*2>x.denominator or (r*2==x.denominator and n%2): n+=1
        if n<=LIMIT:return F(sign*n,10**s)
    raise OverflowError()

def exact_decimal(x):
    return any((x*10**s).denominator==1 and abs(x*10**s)<=LIMIT for s in range(29))

def old_sum(xs):
    total=F()
    for x in xs:total=decimal_value(total+x)
    return total

def rec(rows,points,exact):
    # rows=(selected-key, day, kind, positive parsed qty)
    # points=(matching-key, day, closing, prior/None, buys, sells)
    rows=[r for r in rows if r[0]]
    points=sorted(points,key=lambda p:p[1])
    if (not points or any(not p[0] or p[2]<0 or (p[3] is not None and p[3]<0)
        or p[4]<0 or p[5]<0 for p in points)
        or len(set(p[1] for p in points))!=len(points)
        or (rows and max(r[1] for r in rows)>points[-1][1])):return None
    if not rows:
        y=points[-1][1]//10000
        if (points[-1][1]%10000!=1231 or points[0][3] is None or any(
                p[1]//10000!=y or p[4] or p[5] or p[2]!=points[0][3] or p[3]!=p[2]
                for p in points)):return None
        return points[0][3]
    try:
        p=points[0]
        if exact:
            first=p[2]-p[4]+p[5]
            if not exact_decimal(first):return None
        else:first=decimal_value(decimal_value(p[2]-p[4])+p[5])
        if first<0:return None
        prior=first
        for i,p in enumerate(points):
            t=[r for r in rows if r[1]<=p[1] and (i==0 or r[1]>points[i-1][1])]
            total=sum if exact else old_sum
            buy=total(r[3] for r in t if r[2]!='S')
            sell=total(r[3] for r in t if r[2]=='S')
            if buy!=p[4] or sell!=p[5]:return None
            balance=prior+buy-sell if exact else decimal_value(decimal_value(prior+buy)-sell)
            if balance!=p[2] or (p[3] is not None and p[3]!=prior):return None
            prior=p[2]
        return first
    except OverflowError:return None

d=20250131;e=20250228;z=20251231
def r(day,k,q):return (True,day,k,F(q))
def p(day,c,prior,b,s):return (True,day,F(c),F(prior) if prior is not None else None,F(b),F(s))

def main():
    src=Path('Scope.cs').read_text();oldsrc=Path('Scope.orig.cs').read_text()
    # Exact source change only inside Reconcile, no-trade/point checks unchanged.
    a='        if(rows.Length==0)';b='        decimal first=';c='        // A checkpoint describes'
    assert oldsrc[oldsrc.index(a):oldsrc.index(b)]==src[src.index(a):src.index(c)]
    after='    public static IReadOnlyList<OpeningRequirement> Requirements'
    assert oldsrc[oldsrc.index(after):]==src[src.index(after):]
    assert 'NativeQuantityExact.TryDecimal(firstUnits,out decimal first)' in src
    assert src.count('Aggregate(BigInteger.Zero')==2
    assert 'NativeQuantityExact.Units(prior)+buy-sell' in src

    cases=[
      ([r(d,'B',1000),r(d,'B',T)],[p(d,2000,1000,1000,0)],False),
      ([r(d,'S',1000),r(d,'S',T)],[p(d,1000,2000,0,1000)],False),
      ([r(d,'B',T)],[p(d,1000,1000,T,0)],False),
      ([r(d,'B',1),r(e,'B',T)],[p(d,1000,999,1,0),p(e,1000,1000,T,0)],False),
      ([r(d,'B',T)],[p(d,2*T,T,T,0)],True),
      ([r(d,'B',20),r(e,'S',7)],[p(d,120,100,20,0),p(e,113,120,0,7)],True),
      ([r(d,'S',M),r(d,'B',M)],[p(d,M,M,M,M)],True),
    ]
    for rows,points,valid in cases:
        assert (rec(rows,points,True) is not None)==valid
    negatives=[
      ([r(d,'B',1)],[]),
      ([r(d,'B',1)],[p(d,2,1,1,0),p(d,2,1,1,0)]),
      ([r(e,'B',1)],[p(d,2,1,1,0)]),
      ([r(d,'B',1)],[p(d,2,-1,1,0)]),
      ([r(d,'B',1)],[p(d,-2,1,1,0)]),
      ([r(d,'B',1)],[p(d,2,1,-1,0)]),
      ([r(d,'B',1)],[(False,d,F(2),F(1),F(1),F(0))]),
      ([],[p(z,2,None,0,0)]),
      ([],[p(z,2,2,1,1)]),
      ([],[p(e,2,2,0,0)]),
      ([],[p(d,1,1,0,0),p(z,2,2,0,0)]),
      ([],[p(20241231,2,2,0,0),p(z,2,2,0,0)]),
    ]
    for rows,points in negatives:assert rec(rows,points,False) is None and rec(rows,points,True) is None
    for qty in (F(0),T,F(700),M):
      assert rec([], [p(z,qty,qty,0,0)], True)==qty
      assert rec([], [p(z,qty,qty,0,0)], False)==qty
      assert rec([(False,e,'B',F(1))],[p(z,qty,qty,0,0)],True)==qty

    values=[F(0),T,2*T,F('0.000000000001'),F('0.1'),F(1),F(1000),M-1,M]
    counts=Counter()
    # Independent source report generation: exact totals and rounded variants
    # across one checkpoint. All parsed trade quantities are positive.
    for prior,b1,b2,s1,s2 in product(values,values,values,values,values):
      rows=[r(d,k,q) for k,q in [('B',b1),('B',b2),('S',s1),('S',s2)] if q>0]
      if not rows:continue
      bt=b1+b2;st=s1+s2
      exact_close=prior+bt-st
      report=set()
      if 0<=exact_close<=M and exact_decimal(bt) and exact_decimal(st) and exact_decimal(exact_close):
        report.add((bt,st,exact_close))
      try:
        rb=old_sum([r[3] for r in rows if r[2]=='B'])
        rs=old_sum([r[3] for r in rows if r[2]=='S'])
        rc=decimal_value(decimal_value(prior+rb)-rs)
        if rc>=0:report.add((rb,rs,rc))
      except OverflowError:pass
      for rb,rs,rc in report:
        for explicit in [None,prior]:
          points=[p(d,rc,explicit,rb,rs)]
          before=rec(rows,points,False);after=rec(rows,points,True)
          # Independent mathematical criterion even when prior omitted.
          implied=rc-rb+rs
          correct=(rb==bt and rs==st and implied>=0 and exact_decimal(implied) and
                   (explicit is None or implied==prior))
          assert (after is not None)==correct
          if after is not None:assert after==implied
          if before is not None and not correct:counts['old_false_new_rejected']+=1
          elif before is None and correct:counts['old_rejected_exact_restored']+=1
          elif before is not None and correct:
            counts['valid_preserved' if before==after else 'old_wrong_opening_corrected']+=1
          else:counts['both_hold']+=1
    print(json.dumps({'fixed_fixture_cases':len(cases),'invalid_source_controls':len(negatives),
     'no_trade_controls':12,'matrix':sum(counts.values()),**counts,'CLR':'NOT_RUN'},indent=2))

if __name__=='__main__':main()
