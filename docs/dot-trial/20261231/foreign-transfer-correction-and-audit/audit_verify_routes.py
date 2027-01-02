"""Independent resolver shape challenger. Canonical document uses row evidence for direct
JPY amount; derived-yen shapes carry either JPY=1, positive exchange rate with amount,
or unresolved. All tested rational operands and products here are exactly
representable .NET decimals except a separately labelled deliberate overflow."""
from verify import *
from decimal import Decimal
D=F
MAX=(1<<96)-1
G={}
def checkshape(o):
    t=o.fx.orig; fx=o.fx
    if t.yen is not None:
        return fx.rate is None and fx.yen==t.yen
    if t.currency=='JPY':
        return fx.rate==1 and fx.yen==t.foreign
    return fx.rate is not None and fx.rate>0 and abs(t.foreign*fx.rate)<=MAX and fx.yen==t.foreign*fx.rate

def eval1(group,opening,refs,outs,tot,expect):
    v=[auditor(ver,opening,refs,outs,tot) for ver in (0,1,2)]
    v.append(v[-1] and all(checkshape(o) for o in outs))
    expected=expect if isinstance(expect,tuple) else (True,True,True,expect)
    assert tuple(v)==expected,(group,v,expected,refs)
    cnt=G.setdefault(group,[0]*5);cnt[0]+=1
    for i,b in enumerate(v):cnt[i+1]+=int(b)
def test_one(base,rate,amount,group,expected):
    # Amount oracle and numerical balance independently held at their original values
    row=base.orig
    opening=(D(0),)*3
    outs,tot=producer(opening,(base,))
    o=outs[0]
    altered=replace(o,fx=replace(o.fx,rate=rate,yen=amount),
                    converted=replace(o.converted,rate=rate,yen=amount))
    eval1(group,opening,(base,),(altered,),tot,expected)
def base_row(cc,fx_yen,fx_rate,orig_yen,orig_rate,foreign):
    t=Trade('X',cc,'G',date(2025,1,1),'buy',D(1),foreign,orig_yen,orig_rate,'sheet',1,None)
    return Resolution(t,fx_rate,fx_yen,None)
def run2():
    # Null vs positive includes original literal yen with ALSO an original rate,
    # overridden manual rate, public market rate, JPY=1 and fractional small amounts.
    for curr,foreign in product(('JPY','USD','AUD'),(D(1,100),D(1),D(37),D(20001,100))):
        r=base_row(curr,foreign*D(17),None,foreign*D(17),D(3),foreign)
        test_one(r,None,r.yen,'literal yen permits null rate (even source raw rate present)',True)
        for val in (D(1),D(5),D(1003,10)):
            test_one(r,val,r.yen,'literal yen rejects joint positive rate',False)
        for delta in (D(-1,10**9),D(1,10**9)):
            test_one(r,None,r.yen+delta,'literal yen altered within tolerance',False)
        if curr=='JPY':
            r=base_row(curr,foreign,D(1),None,None,foreign)
            test_one(r,D(1),r.yen,'JPY passthrough',True)
            for val in (None,D(2),D(99,100)):
                test_one(r,val,r.yen,'JPY incorrect rate shape',False)
            test_one(r,D(1),r.yen+D(1,10**9),'JPY altered amount within tolerance',False)
        else:
            for rr,orig in [(D(7),None),(D(85,10),D(85,10)),(D(9234,100),D(2))]:
                r=base_row(curr,foreign*rr,rr,None,orig,foreign)
                test_one(r,rr,r.yen,'derived-rate conversion (public/specified/override)',True)
                for val in (None,rr+D(1),rr-D(1)):
                    test_one(r,val,r.yen,'derived wrong rate, amount retained',False)
                test_one(r,rr,r.yen+D(1,10**9),'derived altered amount within tolerance',False)
                # Distinct conversion rates may both be plausible from local inputs; when
                # their monetary outputs differ within audit tolerance, true market/source
                # identity cannot be authenticated by a callback providing only the amount.
                tiny=D(1,10**12)
                test_one(r,rr+tiny,foreign*(rr+tiny),'joint consistent small positive FX shift (limited oracle)',True)
    r=base_row('USD',D(2),D(1),None,None,D(2))
    test_one(r,D(MAX),r.yen,'forged overflow product rejected rather than exception',False)
    return {'columns':['cases','old_pass','bound_only_v1_pass','plus_nonpositive_guard_pass','source_shape_pass'],'groups':G,'total':sum(x[0] for x in G.values())}
if __name__=='__main__':print(json.dumps(run2(),indent=2))
