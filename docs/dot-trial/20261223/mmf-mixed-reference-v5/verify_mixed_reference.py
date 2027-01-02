"""Synthetic independent balance oracle for registered mixed windows; not a C# execution.
No network, database, native documents, prices, users, FX estimation or filing.
Run: python3 verify_mixed_reference.py (Python 3; standard library).
"""
from fractions import Fraction as Q
from itertools import product
from collections import Counter
from dataclasses import dataclass, replace

@dataclass(frozen=True)
class Pos:
    q:Q; f:Q; y:Q
    def __add__(self,b): return Pos(self.q+b.q,self.f+b.f,self.y+b.y)
    def __sub__(self,b): return Pos(self.q-b.q,self.f-b.f,self.y-b.y)
    def scale(self,k): return Pos(self.q*k,self.f*k,self.y*k)
    def valid(self): return min(self.q,self.f,self.y)>=0 and ((self.q==self.f==self.y==0) or min(self.q,self.f,self.y)>0)
@dataclass(frozen=True)
class Cut:
    g:Pos; s:Pos
@dataclass(frozen=True)
class Slice:
    lo:int; day:int; hi:int; before:Cut; after:Cut; actual:Pos; reported:Pos; id:int; revision:int

zero=Pos(Q(0),Q(0),Q(0))
def need(x):
    if not x: raise ValueError
def replay(start,finish,ts,buysell):
    seen=set(); state=start; trades=list(buysell); j=0
    need(all(0<t[0]<=t[1]<=16 and (i==0 or t[0]>trades[i-1][1]) for i,t in enumerate(trades)))
    def ordinary(c,t):
        day,receipt,who,kind,qty,fx,yen,quote_qty,quoted,closed=t
        need(qty>0 and fx>0 and yen>0 and quote_qty in (1,100) and qty*quoted==fx*quote_qty and closed)
        p=c.g if who=='G' else c.s
        if kind=='B': vals=p+Pos(qty,fx,yen)
        else:
            need(kind=='S' and qty<=p.q)
            # The sale receipt is not the basis of the units remaining.
            vals=p.scale((p.q-qty)/p.q)
        need(vals.valid())
        return Cut(vals,c.s) if who=='G' else Cut(c.g,vals)
    last=0
    for sl in ts:
        need(last<sl.lo<sl.day<=sl.hi<16 and sl.actual==sl.reported and sl.actual.valid() and sl.actual.q>0 and sl.id not in seen and sl.revision>0)
        seen.add(sl.id);last=sl.hi
        need(all(t[1]<sl.lo or t[0]>sl.hi for t in trades))
        while j<len(trades) and trades[j][0]<sl.lo:state=ordinary(state,trades[j]);j+=1
        need(state==sl.before)
        transferred=Cut(state.g+sl.actual,state.s-sl.actual)
        need(transferred.g.valid() and transferred.s.valid() and transferred==sl.after and state.g+state.s==transferred.g+transferred.s)
        state=transferred
    while j<len(trades):state=ordinary(state,trades[j]);j+=1
    need(state==finish)
    return state

def run():
    stats=Counter()
    for k,n,f,y in product([1,100],[1,2,5],[1,3,7],[1,2,11]):
        # Currency amounts are independent of the statement's share/face convention.
        def P(q,fx,yn):return Pos(Q(q*k*n),Q(fx*f*n),Q(yn*y*n))
        start=Cut(zero,P(10,100,1000));t1=P(2,20,200);t2=P(3,45,500)
        b=Cut(P(2,20,200),P(8,80,800));c=Cut(b.g,P(12,180,2000));d=Cut(P(5,65,700),P(9,135,1500));end=Cut(P(3,39,420),d.s)
        sl=[Slice(1,2,3,start,b,t1,t1,1,1),Slice(8,9,10,c,d,t2,t2,2,1)]
        def T(day,receipt,acc,kind,q,fx,yn,price):return (day,receipt,acc,kind,Q(q*k*n),Q(fx*f*n),Q(yn*y*n),k,Q(price*f),True)
        row=[T(5,6,'S','B',4,100,1200,25),T(12,13,'G','S',2,36,432,18)]
        assert replay(start,end,sl,row)==end
        stats['normal']+=1
        # Counterexamples include observations whose endpoints/global totals look valid.
        variants=[(sl[:1],row,end),(sl+[sl[-1]],row,end),
          ([sl[0],replace(sl[1],id=1)],row,end),([sl[0],replace(sl[1],revision=0)],row,end),
          ([sl[0],replace(sl[1],reported=P(3,45,501))],row,end),
          ([sl[0],replace(sl[1],before=Cut(c.g+P(0,1,1),c.s-P(0,1,1)))],row,end),
          (sl,row,Cut(end.g+P(0,1,1),end.s-P(0,1,1))),
          (sl,[row[0][:1]+(8,)+row[0][2:],row[1]],end),
          (sl,[row[0][:9]+(False,),row[1]],end),(sl,[row[0],row[1][:9]+(False,)],end),
          (sl,[row[0][:7]+(101,)+row[0][8:],row[1]],end),
          (sl,row[::-1],end),(sl,row[:1],end),(sl,row[1:],end),
          (sl,[row[0],row[1][:4]+(row[1][4]*10,)+row[1][5:]],end)]
        for tc,rc,ec in variants:
            try: replay(start,ec,tc,rc)
            except ValueError: stats['rejected_mutation']+=1
            else: raise AssertionError('expected HOLD')
    print('fraction_oracle',dict(stats))
if __name__=='__main__': run()
