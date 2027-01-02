"""Offline synthetic acceptance oracle, independent of .NET execution; no files opened except named source files."""
import argparse, json, re
from datetime import date
from decimal import Decimal as D
from fractions import Fraction as F
from hashlib import sha256
from itertools import product
from pathlib import Path
from random import Random

def text(n):
    a,b=(format(n,"f")+".").split(".")[:2]
    return f'{int(a):,}'+(("."+b.rstrip("0")) if b.rstrip("0") else "")
def coeff(n):
    c=n.as_tuple()
    return int(''.join(map(str,c.digits)))*10**max(0,c.exponent),max(0,-c.exponent)
def projected(y,q,currency,bond):
    # Unrounded original coefficients, fixed width only for nonterminating/long display.
    if not q:return "算出なし（残高ゼロ）"
    unit="額面1 "+currency if bond else "1株"; qty="額面"+currency if bond else "株"
    yn,ys=coeff(y);qn,qs=coeff(q)
    den=qn*(10**ys); integer,rem=divmod(yn*(10**qs),den); frac=""
    while rem and len(frac)<8:
        d,rem=divmod(10*rem,den);frac+=str(d)
    digits=f"{integer:,}"+(("."+frac) if frac else "")
    if not rem:return digits+" 円／"+unit
    ratio=text(y)+" 円 ÷ "+text(q)+" "+qty
    if not integer and all(x=="0" for x in frac):return "正確な比："+ratio+"（"+unit+"当たり）"
    return digits+"… 円／"+unit+"（正確な比："+ratio+"）"

def verify(result,y,q,currency,bond):
    # Alternate oracle does not reproduce the rendering algorithm: read the rendered values,
    # compare to exact Fraction, optionally verify the strict truncation interval and both operands.
    if not q:assert result=="算出なし（残高ゼロ）";return "empty"
    per="額面1 "+currency if bond else "1株"; qty="額面"+currency if bond else "株"
    expected=F(y)/F(q)
    if "正確な比：" not in result:
        assert result.endswith(" 円／"+per)
        n=result.split(" ")[0].replace(",","")
        assert F(n)==expected
        return "exact"
    ratio=result.split("正確な比：")[1]
    rr=ratio.split("（")[0].split("）")[0]
    a,b=rr.split(" 円 ÷ "); b,u=b.split(" ")
    assert u==qty and F(a.replace(",",""))==F(y) and F(b.replace(",",""))==F(q)
    if result.startswith("正確な比："):
        assert result.endswith("（"+per+"当たり）") and 0<expected<F(1,10**8)
        return "tiny"
    fraction=result.split("…")[0]
    shown=F(fraction.replace(",",""))
    assert len(fraction.rsplit(".",1)[1])==8 and shown<expected<shown+F(1,10**8)
    assert "… 円／"+per+"（" in result
    return "bounded"

def fixture(bond):
    k=100 if bond else 1
    # separate balance-sheet identities for source & destination; does not reuse V5 product source.
    g=[F(0),F(0),F(0)]; s=list(map(F,(10*k,100,1000)))
    def add(q,x,sign=1):
        for i,a in enumerate(x):q[i]+=sign*a
    def transfer(v):add(g,v);add(s,v,-1)
    transfer((2*k,20,200)); add(s,(4*k,100,1200));transfer((3*k,45,500))
    assert g==[5*k,65,700] and s==[9*k,135,1500]
    sold=F(2,5);g=[x*(1-sold) for x in g]
    assert g==[3*k,39,420] and s==[9*k,135,1500]
    assert g[2]/g[0] == F(140,k) and s[2]/s[0]==F(500,3*k)
    assert (g[2]+s[2])/(g[0]+s[0]) != g[2]/g[0]

def main():
    ap=argparse.ArgumentParser();ap.add_argument("candidate",type=Path,nargs="?",default=Path(__file__).parent/"candidate")
    root=ap.parse_args().candidate
    src=(root/"desktop/Mmf.Core/FxMixedPeriodPreview.cs").read_text()
    tests=(root/"desktop/Mmf.Tests/FxMixedProductPeriodTests.cs").read_text()
    bounds=["product.Scope!=selection","opening.Scope!=selection","closing.Scope!=selection","selectedName!=product.SecurityName",
        "selectedFrom!=opening.Cut.Date","selectedThrough!=closing.Cut.Date","!completeSeparateOriginalsChecked",
        "registrations==null","inventory==null","return new(observed,selection,selectedFrom)","General=new(\"一般口座\",r.General",
        "Specific=new(\"特定口座\",r.Specific","r.QuantityPerQuote==1m","r.QuantityPerQuote==100m","ReferenceReports.N(balance.Quantity)",
        "ReferenceReports.N(balance.ForeignCost)","ReferenceReports.N(balance.YenCost)","UnitPrice(balance.YenCost,balance.Quantity",
        "if(quantity==0m)","if(rem==0)","frac.All(x=>x=='0')","BigInteger.DivRem", "算出なし（残高ゼロ）","正確な比",
        "原本の価格表示：","参考照合のみ・申告未採用"]
    for token in bounds:assert token in src,token
    assert src.count("CrossCheckRegisteredSlices(")==1
    for disallowed in ["AppendFxReview(","FxReviewCursor.Empty","WorkStore.DefaultPath","new FxReviewCursor","new FxRegisteredSlice",
        "ReportPrint","XLWorkbook","SaveAs(","RestoreFxReview(","File.Write","new FxMixedReference","new TransferEvent"," catch(",
        "public FxMixedPeriodPreview(","public static FxMixedPeriodPreview FromResult","SelectionChanged","set;","init;","Math.Round"]:
        assert disallowed not in src,disallowed
    assert all(k in tests for k in ["zero general balance","read-only presentation must re-read","display cannot hide","recurring unit quotient"])
    rng=Random(20261223);n={}
    fixed=[(D(420),D(3)),(D(420),D(300)),(D(1500),D(9)),(D(1500),D(900)),(D(0),D(0)),
        (D("0.000000000001"),D("1000000000000")),(D("1000000000000"),D("0.000000000001")),
        (D("1.2345"),D("0.0003")),(D("123456789012.987654321"),D("1000000000000")),
        (D("0.000000009999"),D(1)),(D("0.000000010001"),D(1)),(D("1.999999999999"),D(1))]
    for i in range(2500):
        fixed.append((D(rng.randrange(1,10**15)).scaleb(-rng.randrange(3,13)),
                      D(rng.randrange(1,10**15)).scaleb(-rng.randrange(3,13))))
    for b,c in product((False,True),("USD","AUD","EUR")):
        fixture(b)
        for y,q in fixed:
            for val in [y,q]:assert 0<=val<=10**12
            v=projected(y,q,c,b); cls=verify(v,y,q,c,b);n[cls]=n.get(cls,0)+1
    bad=0
    for wrong,y,q in [("1.4 円／1株",D(420),D(3)),("0 円／1株",D(0),D(0)),
        ("166.66666667… 円／1株（正確な比：1,500 円 ÷ 9 株）",D(1500),D(9)),
        ("0.00000000 円／1株",D("0.000000000001"),D(1)),("140 円／1株",D(1500),D(9)),
        ("166.66666666… 円／1株（正確な比：1,499 円 ÷ 9 株）",D(1500),D(9))]:
        try:verify(wrong,y,q,"USD",False)
        except AssertionError:bad+=1
    assert bad==6
    print(json.dumps({"fixture_ledger_scenarios":2,"currency_product_variations":6,"view_model_count":sum(n.values()),"numeric":n,
        "mutated_projection_rejected":bad,"required_source_guards":len(bounds),"csharp_runtime":"NOT_RUN","WPF":"NOT_RUN"},sort_keys=True))
if __name__=="__main__":main()
