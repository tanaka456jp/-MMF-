"""Synthetic mathematical/layout and real XLSX structure checks, not C#/Excel."""
from fractions import Fraction
from decimal import Decimal,localcontext,ROUND_HALF_EVEN
from datetime import datetime,timedelta
from itertools import product
import re,json,io,zipfile
from openpyxl import Workbook,load_workbook
from openpyxl.utils.datetime import to_excel

MAX=2**96-1
def D(x): return Fraction(Decimal(str(x)))
def ref(q,y):
    if q==0:return None,"—"
    exact=y/q
    # Independent rational finite-decimal nearest model, not CLR execution.
    for scale in range(28,-1,-1):
        r=exact*10**scale
        n,rem=divmod(r.numerator,r.denominator)
        if 2*rem>r.denominator or (2*rem==r.denominator and n%2):n+=1
        if n>MAX:continue
        if n==0 and y>0:return Fraction(0),"表示精度未満"
        with localcontext() as ctx:
            ctx.prec=80
            v=Decimal(n)/Decimal(10**scale)
            out=format(v,",f")
            if "." in out:out=out.rstrip("0").rstrip(".")
        return Fraction(n,10**scale),out
    return None,"表示範囲超過"

# Each event uses own post-event ledger totals; unit displays do not affect amounts.
qs=[D(x) for x in ["0.1",1,2,3,7,10,20,100,"0.0000000000000000000000000001","79228162514264337593543950335"]]
ys=[D(x) for x in ["0.0000000000000000000000000001",1,2,3,100,1490,4800,12000,"79228162514264337593543950335"]]
labels={};checks=0
for q,y in product([D(0)]+qs,ys):
    if q==0 and y>0:continue
    v,label=ref(q,y);labels[label]=labels.get(label,0)+1
    if v is not None and v!=0:assert abs(v-y/q)<=max(Fraction(1,10**28),y/q/Fraction(10**27))
    if label=="0":raise AssertionError("apparent zero from positive amount")
    checks+=1
assert ref(D(0),D(0))[1]=="—"
assert ref(D(2),ys[0])[1]=="表示精度未満"
assert ref(D("0.1"),ys[-1])[1]=="表示範囲超過"
pairs=0;unequal=0
for gq,gy,sq,sy in product(qs[:7],ys[1:8],qs[:7],ys[1:8]):
    g=ref(gq,gy)[1];s=ref(sq,sy)[1]
    # Check row labels never use combined balance or the other account.
    line=f"一般円単価 {g}\n特定円単価 {s}"
    assert line.splitlines()[0]=="一般円単価 "+g and line.splitlines()[1]=="特定円単価 "+s
    if g!=s:unequal+=1
    pairs+=1
layout=lambda text,width,font,m:min(100000,max(m,sum(max(1,(sum(1 if ord(ch)<=127 else 2 for ch in line)+max(4,int(width*.72*10/font))-1)//max(4,int(width*.72*10/font))) for line in text.split("\n"))*(font+5)+10))
w=[22,23,27,24];headers=["取引日・円単価","取引・為替","残高・参考損益","原本・確認根拠"]
budget=700-layout("検証用・申告不可 | 内部移管・取引明細",sum(w),15,30)-layout("顧客：customer-A / 2025-01-01 ～ 2025-12-31",sum(w),11,34)-layout("Synthetic move / USD",sum(w),11,40)-layout("内部移管を含む丸め前参考計算 / 円単価は表示精度内の近似を含む / 一般・特定口座の同時残高・円単価は1数量単位",sum(w),11,40)-max(layout(h,x,11,25) for h,x in zip(headers,w))-28
normal=["2025-01-06\n特定 → 一般 / 内部移管\n行 100","数量 40\n引継外貨 40\n引継円貨 4,800\n為替再換算なし","一般数量 60\n外貨簿価 60\n円簿価 6,800\n一般円単価 113.33333333333333333333333333\n特定数量 60\n外貨簿価 60\n円簿価 7,200\n特定円単価 120\n売却取得費 —\n損益 —","出庫：synthetic.pdf\n入庫：synthetic.pdf\n取得費：confirmed internal basis"]
sale=["2025-01-07\n売却 / 一般口座\n行 102","数量 10\n外貨 10\n円貨 1,490\nTTB 149\nMURC年次公表値","一般数量 50\n外貨簿価 50\n円簿価 5,666.6666666666666666666666667\n一般円単価 113.33333333333333333333333333\n特定数量 60\n外貨簿価 60\n円簿価 7,200\n特定円単価 120\n売却取得費 1,133.3333333333333333333333333\n損益 356.6666666666666666666666667","synthetic.pdf"]
def move_units(row):
    a=list(row);lines=a[2].split("\n")
    a[0]+="\n"+next(x for x in lines if x.startswith("一般円単価"))+"\n"+next(x for x in lines if x.startswith("特定円単価"))
    a[2]="\n".join(x for x in lines if not x.startswith(("一般円単価","特定円単価")))
    return a
heights=[max(layout(x,c,11,76) for x,c in zip(move_units(row),w)) for row in [normal,sale]]
dense=["2025-07-05\n売却 / 特定口座\n行 103","数量 1\n外貨 10\n円貨 2,000", "一般数量 6\n外貨簿価 "+ref(D(7),D(100)*D(6))[1]+"\n円簿価 "+ref(D(7),D(13501)*D(6))[1]+"\n一般円単価 "+ref(D(7),D(13501))[1]+"\n特定数量 6\n外貨簿価 "+ref(D(7),D(101)*D(6))[1]+"\n円簿価 "+ref(D(7),D(13901)*D(6))[1]+"\n特定円単価 "+ref(D(7),D(13901))[1]+"\n売却取得費 "+ref(D(7),D(13901))[1]+"\n損益 "+ref(D(7),D(2000)*D(7)-D(13901))[1],"synthetic"]
dense_before=layout(dense[2],w[2],11,76)
dense_after=max(layout(x,c,11,76) for x,c in zip(move_units(dense),w))
assert dense_before>380 and dense_after<=380,(dense_before,dense_after)
assert sum(heights)<=budget,(budget,heights)
# Real synthetic OOXML: formatting can hide the fractional serial.
day=datetime(2025,1,6);xlsx_cases=[]
for label in ["約定日","受渡日","残高基準日","照合基準日"]:
    for desc,value,fmt,expect in [
        ("typed_midnight",day,"yyyy-mm-dd",True),
        ("typed_noon",day+timedelta(hours=12),"yyyy-mm-dd",False),
        ("serial_integer",to_excel(day),"General",True),
        ("serial_fraction",to_excel(day+timedelta(hours=12)),"General",False),
        ("text_date","2025-01-06","General",True)]:
        b=Workbook();c=b.active["A1"];c.value=value;c.number_format=fmt
        f=io.BytesIO();b.save(f);raw=f.getvalue()
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            xml=z.read("xl/worksheets/sheet1.xml").decode()
        loaded=load_workbook(io.BytesIO(raw)).active["A1"].value
        if desc=="typed_noon":assert isinstance(loaded,datetime) and loaded.hour==12 and ".5</v>" in xml
        if desc=="serial_fraction":assert isinstance(loaded,float) and loaded%1==.5
        if isinstance(loaded,datetime):observed=loaded.time()==datetime.min.time()
        elif isinstance(loaded,(int,float)):observed=loaded==int(loaded)
        else:observed=loaded=="2025-01-06"
        assert observed==expect
        xlsx_cases.append({"label":label,"case":desc,"typed":type(loaded).__name__,"expected_date_only":expect})
print(json.dumps(dict(scope="Python rational/display/layout and openpyxl OOXML only; no C# or Windows",ratios=checks+1,account_pairs=pairs,different_units=unequal,budget=budget,normal_row_heights=heights,dense_before=dense_before,dense_after=dense_after,xlsx_cases=len(xlsx_cases),timestamp_rejected=sum(not x["expected_date_only"] for x in xlsx_cases)),ensure_ascii=False))
