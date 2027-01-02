"""Synthetic Program native ledger, persisted XLSX. Evidence for OOXML input, not .NET processing."""
import io,re,zipfile,ast,datetime
from decimal import Decimal
from xml.etree import ElementTree as E
import openpyxl as x
from openpyxl.styles.cell_style import StyleArray
from openpyxl.utils.datetime import to_excel
M="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
BASE=[
("銘柄一覧",3,["銘柄コード","銘柄名（最終確認名）","台帳シート名","取引件数","期首数量（2025/1/1）","期末数量（2025/12/31）"],[["A","Synthetic A","A","2","10","11"],["B","Synthetic B","B","0","20","20"]]),
("取引一覧（統合）",4,["通貨","銘柄コード","銘柄名","口座区分","約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日","原本の金額欄","備考","出典PDF","PDF頁"],[["JPY","A","Old A","一般口座","2025-01-06","買","2","100",None,None,"200","2025-01-08",None,None,"synthetic.pdf","1"],["JPY","A","Synthetic A","NISA",None,"お引出し",None,None,"1",None,None,"2025-01-09",None,None,"synthetic.pdf","2"]]),
("残高明細",5,["基準日","銘柄コード","銘柄名","保有数量","原本数量","原本銘柄名","原本記載（参考）","出典PDF","PDF頁"],[["2025-12-31","B","Synthetic B","20","20","Synthetic B",None,"synthetic.pdf","3"],["2025-01-01","A","Synthetic A","10","10","Synthetic A",None,"synthetic.pdf","1"],["2025-01-01","B","Synthetic B","20","20","Synthetic B",None,"synthetic.pdf","2"],["2025-12-31","A","Synthetic A","11","11","Synthetic A",None,"synthetic.pdf","3"]]),
("残高照合",5,["基準日","銘柄コード","前期残高","増減数量","原本期末残高","差異","判定"],[["2025-12-31","A","10","1","11"],["2025-12-31","B","20","0","20"]])]
cases=[]
# Keep all quantities and settlement dates equal to known matching native opening/closing.
for si,coord,num in [(0,"D4",2),(0,"E4",10),(0,"F4",11),(1,"G5",2),(1,"H5",100),(1,"I6",1),(1,"J5",123.45),(1,"K5",200),(2,"D7",10),(3,"C6",10),(3,"D6",1),(3,"E6",11)]:
    for fmt in ["general",9,13,"custom_fraction"]:
        cases.append((si,coord,num,fmt,"quantity_or_amount"))
for si,coord,datestr in [(1,"E5","2025-01-06"),(1,"L5","2025-01-08"),(2,"A6","2025-12-31"),(3,"A6","2025-12-31")]:
    serial=int(to_excel(datetime.datetime.fromisoformat(datestr)))
    for fmt in ["general",10,12,"custom_fraction"]:
        cases.append((si,coord,serial,fmt,"serial_date"))
for tiny in [1e-40,-1e-40]:
    cases.append((1,"J5",tiny,"general","underflow"))
counts={"unchanged_valid":0,"styled_numeric_refused":0,"styled_date_refused":0,"tiny_refused":0}
for si,coord,n,fmt,kind in cases:
    b=x.Workbook();b.remove(b.active)
    for sh,head,h,rows in BASE:
        s=b.create_sheet(sh)
        for col,v in enumerate(h,1):s.cell(head,col).value=v
        for row,r in enumerate(rows,head+1):
            for col,v in enumerate(r,1):
                if v is not None:s.cell(row,col).value=v
    b.worksheets[3]["F6"]="=C6+D6-E6";b.create_sheet("銘柄別重複明細")
    c=b.worksheets[si][coord];c.value=n
    if isinstance(fmt,int):c._style=StyleArray();c._style.numFmtId=fmt
    if fmt=="custom_fraction":c.number_format="[Blue]0/16"
    buf=io.BytesIO();b.save(buf);b.close()
    with zipfile.ZipFile(buf) as z:
        xc=E.fromstring(z.read(f"xl/worksheets/sheet{si+1}.xml")).find(f".//{M}c[@r='{coord}']")
        xs=E.fromstring(z.read("xl/styles.xml"));fid=int(xs.find(M+"cellXfs")[int(xc.get("s",0))].get("numFmtId"))
        assert xc.get("t","n")=="n";v=Decimal(xc.findtext(M+"v"))
        if kind=="underflow":assert v.is_signed()==(n<0) and Decimal("0.9e-40")<abs(v)<Decimal("1.1e-40")
        else:assert v==Decimal(str(n))
        if isinstance(fmt,int):assert fid==fmt
        elif fmt=="custom_fraction":assert [a.get("formatCode") for a in xs.find(M+"numFmts") if int(a.get("numFmtId"))==fid]==["[Blue]0/16"]
        else:assert fid==0
        # Independent fixed oracle: formats selected above are unambiguously semantic. Old source accepts raw numeric;
        # 1e-40 would convert to zero if successful. No .NET or Windows is run.
        if kind=="underflow": assert 0<abs(v)<Decimal("0.5e-28"); k="tiny_refused"
        elif fmt=="general": k="unchanged_valid"
        elif kind=="serial_date":assert int(v)==v and 61<=v<=80000;k="styled_date_refused"
        else: k="styled_numeric_refused"
        counts[k]+=1
assert counts=={'unchanged_valid':16,'styled_numeric_refused':36,'styled_date_refused':12,'tiny_refused':2}
print(len(cases),"persisted synthetic native XLSX packages:",counts)
print("12 numeric/amount + 4 dated source coordinates. OOXML values, styles and date serials measured; C# outcomes are source-model expectations, not CLR execution.")
