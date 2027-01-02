"""Synthetic Python Fraction model only. Never reads private accounts or instructions.
Ref branch is an explicit producer; the independent verifier uses retained fraction
instead of sale-cost subtraction. Mutations keep every supplied balance unchanged."""
from fractions import Fraction as F
from itertools import product
from dataclasses import dataclass,replace
from collections import Counter
from datetime import date,timedelta
from pathlib import Path
import json,sys,hashlib

@dataclass(frozen=True)
class Trade:
    security:str;currency:str;account:str;date:date;kind:str
    qty:F;foreign:F;yen:F|None;rate:F|None;src:str;row:int;receipt:date|None
@dataclass(frozen=True)
class Resolution:
    orig:Trade;rate:F|None;yen:F|None;issue:str|None
@dataclass(frozen=True)
class Out:
    fx:Resolution;converted:Trade;q:F;f:F;y:F;s:F|None;g:F|None

def close(a,b):
    if a is None or b is None:return a is b
    return abs(a-b)<=F(1,10**8)

def open_ok(x):
    # Independent canonical positives: (all-zero) or (all strictly positive)
    return all(i==0 for i in x) or all(i>0 for i in x)

def producer(opening,rs):
    q,f,y=opening
    outs=[];sb=gg=F(0)
    for x in rs:
        row=x.orig
        cv=replace(row,rate=x.rate,yen=x.yen)
        s=g=None
        if row.kind=='sell':
            s=y*row.qty/q;g=x.yen-s
            y-=s;f-=f*row.qty/q;q-=row.qty
            sb+=s;gg+=g
        else:
            q+=row.qty; f+=row.foreign; y+=x.yen
        outs.append(Out(x,cv,q,f,y,s,g))
    return tuple(outs),(q,f,y,sb,gg)

def auditor(version,opening,ref,outs,tot):
    if version and not open_ok(opening):return False
    q,f,y=opening;sb=gg=F(0)
    if len(ref)!=len(outs):return False
    for x,o in zip(ref,outs):
        row=x.orig
        if x.yen is None or x.yen<=0 or row.qty<=0 or row.foreign<=0 or o.fx.orig!=row or not close(o.fx.yen,x.yen):return False
        if version and (o.fx.issue is not None or o.fx.yen is None or o.fx.yen<=0 or
                        o.converted!=replace(row,rate=o.fx.rate,yen=o.fx.yen)):return False
        if version>=2 and o.fx.rate is not None and o.fx.rate<=0:return False
        s=g=None
        if row.kind=='sell':
            if q<=0 or row.qty>q:return False
            remaining=q-row.qty
            factor=remaining/q
            newY=y*factor
            f*=factor;s=y-newY;g=x.yen-s;y=newY;q=remaining;sb+=s;gg+=g
        elif row.kind in ('buy','reinvest'):
            q+=row.qty;f+=row.foreign;y+=x.yen
        else:return False
        if o.q!=q or not all(close(a,b) for a,b in zip((o.f,o.y,o.s,o.g),(f,y,s,g))):return False
    return q==tot[0] and all(close(a,b) for a,b in zip(tot[1:],(f,y,sb,gg)))

results={}
def case(group,opening,refs,outs,tot,expect):
    got=tuple(auditor(v,opening,refs,outs,tot) for v in (0,1,2))
    assert got==expect,(group,got,expect,opening)
    cnt=results.setdefault(group,[0,0,0,0]);cnt[0]+=1
    for i,b in enumerate(got):cnt[i+1]+=int(b)
def swapped(seq,i,new):return seq[:i]+(new,)+seq[i+1:]

def run():
    for scenario,account,with_receipt,opening_currency in product(['source_yen','JPY','table','manual'],['G','S'],[False,True],['USD','AUD']):
        cc='JPY' if scenario=='JPY' else opening_currency
        opening=(F(6),F(12),F(1800))
        refs=[]
        for i,(kind,q,f) in enumerate([('buy',7,15),('sell',3,7),('reinvest',2,6),('sell',12,21)]):
            d=date(2025,2,10)+timedelta(days=i);foreign=F(f)
            conv={'source_yen':None,'JPY':F(1),'table':F(145+i),'manual':F(750+i,5)}[scenario]
            yen=F(f*142+i) if conv is None else foreign*conv
            t=Trade('X',cc,account,d,kind,F(q),foreign,yen if scenario=='source_yen' else None,
                    conv if scenario=='manual' else None,'sheet',i+1,d+timedelta(days=2) if with_receipt else None)
            refs.append(Resolution(t,conv,yen,None))
        refs=tuple(refs);outs,tot=producer(opening,refs)
        case('canonical ledgers',opening,refs,outs,tot,(True,True,True))
        for i,o in enumerate(outs):
            cv=o.converted
            changes=dict(security='Y',currency='GBP',account='G' if cv.account=='S' else 'S',
                         date=cv.date+timedelta(days=3),kind='buy' if cv.kind=='sell' else 'sell',
                         qty=cv.qty+1,foreign=cv.foreign+1,yen=cv.yen+F(1,10**9),
                         rate=F(17) if cv.rate is None else cv.rate+F(1,10**9),
                         src='other sheet',row=cv.row+1,receipt=None if cv.receipt else cv.date)
            for field,val in changes.items():
                changed=replace(o,converted=replace(cv,**{field:val}))
                case('independent single-field converted row mutations',opening,refs,swapped(outs,i,changed),tot,(True,False,False))
            for issue in ('', 'unresolved'):
                case('issue set with amounts unchanged',opening,refs,swapped(outs,i,replace(o,fx=replace(o.fx,issue=issue))),tot,(True,False,False))
            for x in (-1,0):
                changed=replace(o,fx=replace(o.fx,rate=F(x)),converted=replace(cv,rate=F(x)))
                case('jointly forged non-positive rate',opening,refs,swapped(outs,i,changed),tot,(True,True,False))
            # This provenance claim is deliberately beyond E review. Illustrative residual:
            changed=replace(o,fx=replace(o.fx,rate=F(457)),converted=replace(cv,rate=F(457)))
            case('jointly forged positive rate [residual]',opening,refs,swapped(outs,i,changed),tot,(True,True,True))
            # Ensure change to an actual money result beyond tolerance continues to fail
            changed=replace(o,y=o.y+F(101,10**10))
            case('balance over tolerance',opening,refs,swapped(outs,i,changed),tot,(False,False,False))
            changed=replace(o,y=o.y+F(1,10**8))
            case('balance at tolerance',opening,refs,swapped(outs,i,changed),tot,(True,True,True))
    for opening in product(map(F,[-2,-1,0,1,2]),repeat=3):
        ok=open_ok(opening)
        case('valid empty opening' if ok else 'invalid empty opening',opening,(),(),opening+(F(0),F(0)),(True,ok,ok))
    for mag in (9,10,14,25,28):
        pos=F(1,10**mag)
        t=Trade('X','USD','G',date(2025,1,1),'buy',F(1),F(1),pos,None,'A',1,None)
        fx=Resolution(t,None,pos,None); refs=(fx,);opening=(F(0),)*3;outs,tot=producer(opening,refs)
        for amt in (F(0),-pos):
            fake=replace(outs[0],fx=replace(fx,yen=amt),converted=replace(outs[0].converted,yen=amt))
            case('nonpositive resolved yen in tolerance of positive oracle',opening,refs,(fake,),tot,(True,False,False))
    return {'count_columns':['cases','old_pass','v1_pass','recommended_rate_guard_pass'],'groups':results,'total':sum(v[0] for v in results.values()),'source_scope':'independent synthetic CPython Fraction model; all expected/excluded outcomes asserted; no CLR or real inputs'}
if __name__=='__main__':print(json.dumps(run(),indent=2))
