"""Exact Fraction decimal-range independent MODEL, physical synthetic OOXML output.
The production WPF/CLR smoke is added separately, not executed by this script."""
from pathlib import Path
from fractions import Fraction as F
from decimal import Decimal as D
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
import hashlib, json, tempfile
ROOT=Path(__file__).resolve().parent
MAX=2**96-1
SCALE=10**28

def rounded_integer(value):
    q,r=divmod(abs(value.numerator),value.denominator)
    ans=q+int(r*2>value.denominator or (r*2==value.denominator and q%2))
    return -ans if value<0 else ans

def dec_model(value):
    # Only numerical result, not native decimal scale metadata.
    for scale in range(28,-1,-1):
        coefficient=rounded_integer(value*10**scale)
        if abs(coefficient)<=MAX:return F(coefficient,10**scale)
    raise OverflowError

def fmt(value):
    if value is None:return "—"
    value=F(value)
    if value<0:return "-"+fmt(-value)
    q,r=divmod(value.numerator,value.denominator)
    out=f"{q:,}"
    if r:
        digits=[]
        while r:
            r*=10
            z,r=divmod(r,value.denominator)
            digits.append(str(z))
        out+="."+"".join(digits)
    return out

def reference(q,y):
    if not q:return "—"
    try:v=dec_model(y/q)
    except OverflowError:return "表示範囲超過"
    if v==0 and y>0:return "表示精度未満"
    return fmt(v)

def old_ui(q,y):
    if not q:return "" # original DisplayValue handles null as blank
    try:return fmt(dec_model(y/q))
    except OverflowError:return "GETTER_OVERFLOW" # not a WPF rendering claim
def actual_input(x):
    f=F(D(x))
    assert any(f*10**s==int(f*10**s) and abs(f*10**s)<=MAX for s in range(29))
    return f
NUM=["0","0.0000000000000000000000000001","0.0000000000000000000000000002",
     "0.000000000000000000000001","0.1","0.5","1","2","3","9","1234.5678",
     "1000000000000","10000000000000000000000000000",str(MAX)]
QUANT=["0","0.0000000000000000000000000001","0.000000000000000000000001","0.1","0.5",
       "1","2","3","9","1234.5678","1000000000000","10000000000000000000000000000",str(MAX)]

def hash(p):
    r=p.read_bytes()
    return hashlib.sha1(b"blob "+str(len(r)).encode()+b"\0"+r).hexdigest()

def source(k):
    b=ROOT/k/'base/desktop';c=ROOT/k/'candidate/desktop'
    gp=b/'Mmf.App/DetailGridLayout.cs'; gn=c/'Mmf.App/DetailGridLayout.cs'
    pp=b/'Mmf.App/Program.cs';pn=c/'Mmf.App/Program.cs'
    sp=b/'Mmf.App/CurrencyDetailSmoke.cs';sn=c/'Mmf.App/CurrencyDetailSmoke.cs'
    old=pp.read_text();new=pn.read_text();grid=gn.read_text();smoke=sn.read_text()
    assert old.count('("参考単価（円／1数量）","UnitCost")')==2
    assert new.count('("参考単価（円／1数量）","ReferenceUnitText")')==2
    assert 'balances.Select(b=>new { b.Trade.AccountName,b.Trade.KindName,b.Trade.Date,b.Quantity,b.YenCost,b.UnitCost' in old
    assert 'PerQuantityUnitText=ReferenceReports.PerQuantityYen(new(b.Quantity,b.ForeignCost,b.YenCost))' in new
    assert 'Mmf.Core.AccountSummary row => Mmf.Core.ReferenceReports.PerQuantityYen(' in grid
    assert 'new Mmf.Core.Opening(row.Quantity,row.ForeignCost,row.YenCost)' in grid
    assert 'Mmf.Core.CalculatedTrade row => Mmf.Core.ReferenceReports.PerQuantityYen(' in grid
    assert 'new Mmf.Core.Opening(row.Quantity,row.Balance.ForeignCost,row.YenCost)' in grid
    assert 'Binding=path=="ReferenceUnitText"' in grid and 'new Binding("."){Mode=BindingMode.OneWay,Converter=referenceUnit}' in grid
    assert 'CanUserSort=path is not ("ReferenceUnitText"' in grid
    assert 'path is "YenCost" or "UnitCost" or "ReferenceUnitText" or "PerQuantityUnitText"' in grid
    assert 'Calculator.Calculate(new Opening(0,0,0),[buy]).Single()' in smoke
    assert 'Shown(accountUnit,summary)!=expected||Shown(detailUnit,movement)!=expected' in smoke
    core=['Mmf.Core/ReferenceCalculation.cs','Mmf.Core/Ledger.cs','Mmf.Core/ReferenceReports.cs','Mmf.Core/InlineReportAmount.cs']
    for path in core:assert (b/path).read_bytes()==(c/path).read_bytes()
    r=(b/'Mmf.Core/ReferenceReports.cs').read_text()
    assert 'value==0&&balance.YenCost>0?"表示精度未満":N(value)' in r
    assert 'catch(OverflowException){return "表示範囲超過";}' in r
    assert 'if(balance.Quantity==0)return N(null);' in r
    l=(b/'Mmf.Core/Ledger.cs').read_text()
    assert 'Quantity == 0 ? null : YenCost / Quantity' in l
    return {str(p.relative_to(b)):[hash(p),hash(q)] for p,q in [(gp,gn),(pp,pn),(sp,sn)]}

def run(k):
    pins=source(k)
    counts=dict(underflow=0,overflow=0,empty=0,unchanged=0,ordinary_calculator_buy_inputs=0)
    rows=[]
    for q_ in QUANT:
      for y_ in NUM:
        q,y=actual_input(q_),actual_input(y_)
        # zero/no holdings has zero cost; positive buys must carry positive cost.
        if not q and y:continue
        ref=reference(q,y);old=old_ui(q,y);new=reference(q,y)
        assert new==ref
        if ref=="表示精度未満":
            assert old=="0";counts['underflow']+=1
        elif ref=="表示範囲超過":
            assert old=="GETTER_OVERFLOW";counts['overflow']+=1
        elif not q:
            assert old=="";counts['empty']+=1
        else:
            assert old==ref;counts['unchanged']+=1
        if q and y:counts['ordinary_calculator_buy_inputs']+=1
        # Different currency/same label witness: preserve exact foreign and
        # yen text separately; don't convert the cost or infer a source amount.
        for cur in ("USD","AUD","JPY"):
            foreign=y if cur=="JPY" else (F(1) if q else F(0))
            rows.append((cur,fmt(q),fmt(y),fmt(foreign),ref,old,new))
    with tempfile.TemporaryDirectory(prefix="mmf-unit-ui-model-") as td:
        p=Path(td)/"synthetic.xlsx";wb=Workbook()
        sh=wb.active;sh.title='SYN'
        sh.append(["通貨","数量","取得費（円・外貨）","参照単価（円）","旧UIモデル","新UIモデル"])
        for cur,q,y,f,ref,old,new in rows:
            sh.append([cur,q,None,ref,old,new])
            rich=CellRichText()
            if cur!="JPY":rich.append(TextBlock(InlineFont(sz=8,b=False),f"({f})\n"))
            rich.append(TextBlock(InlineFont(sz=11,b=True),y))
            sh.cell(sh.max_row,3).value=rich
        wb.save(p)
        check=load_workbook(p,rich_text=True);ws=check['SYN']
        for i,(cur,q,y,f,ref,old,new) in enumerate(rows,2):
            assert ws.cell(i,1).value==cur and ws.cell(i,2).value==q
            assert ws.cell(i,4).value==ref and ws.cell(i,6).value==new
            actual=ws.cell(i,3).value
            if cur=="JPY":
                assert str(actual)==y
                if isinstance(actual,CellRichText):assert actual[0].font.sz==11 and actual[0].font.b
            else:
                assert isinstance(actual,CellRichText) and str(actual)==f"({f})\n{y}"
                assert actual[0].font.sz==8 and not actual[0].font.b and actual[1].font.sz==11 and actual[1].font.b
            assert all(ws.cell(i,j).data_type!="f" for j in range(1,7))
        check.close()
    return {"pins":pins,"counts":counts,"physical_model_xlsx_rows":len(rows)}
out={k:run(k) for k in ('dedicated','formal')}
out['limitation']="Exact Fraction bounded decimal numerical model + physical independent OOXML, NOT actual C#/ClosedXML/WPF/Windows. Decimal scale metadata and native rendering not certified. Added source-bound WPF smoke is NOT_RUN."
print(json.dumps(out,ensure_ascii=False,indent=2))
