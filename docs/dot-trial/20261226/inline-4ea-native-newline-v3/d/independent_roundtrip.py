"""Nonproduct synthetic XLSX. Exercise an independent matrix against the scoped style checker."""
from pathlib import Path
import sys, io, itertools
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/"root/parity_new"))
from review_stacked_amount import inspect_amount
from openpyxl import Workbook,load_workbook, __version__
from openpyxl.cell.rich_text import CellRichText,TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment
cases=[]
for foreign in (None,"0","-32.25"):
    for yp,yb in itertools.product((10.5,11,11.5),(False,True)):
        for fp,fb in ([(None,None)] if foreign is None else itertools.product((7.5,8,8.5),(False,True))):
            cases.append((foreign,yp,yb,fp,fb))
wb=Workbook();ws=wb.active
for i,(f,yp,yb,fp,fb) in enumerate(cases,1):
    cell=ws.cell(i,1);runs=[] if f is None else [TextBlock(InlineFont(sz=fp,b=fb),"("+f+")\n")]
    runs += [TextBlock(InlineFont(sz=yp,b=yb),"-1,025.25")]
    cell.value=CellRichText(*runs);cell.alignment=Alignment(horizontal="right",wrap_text=True,shrink_to_fit=False)
out=io.BytesIO();wb.save(out);wb.close();out.seek(0)
with_wb=load_workbook(out,rich_text=True);actual=[]
for i,(f,yp,yb,fp,fb) in enumerate(cases,1):
    good=not inspect_amount(with_wb.active.cell(i,1),"-1,025.25",f)
    expect=yp==11 and yb and (f is None or (fp==8 and not fb))
    assert good==expect,(i,good,expect);actual.append(good)
with_wb.close();print("openpyxl",__version__,"synthetic XLSX cells",len(cases),"accepted",sum(actual),"rejected",len(cases)-sum(actual))
from decimal import Decimal as D,ROUND_HALF_EVEN
t=D("1e-28")
def ticks(n):return (n/t).to_integral_value(rounding=ROUND_HALF_EVEN)
# Operands and per-step results as exact fractions in ticks. One-tick product before division.
from fractions import Fraction as F
def rnd(x):return round(x)
mul=rnd(6*F(9,100)); cost=mul/F(1,10); after=6-cost+1;qty=F(1,10)-F(9,100)+10;raw=rnd(after/qty)
assert (mul,cost,after,qty,raw)==(1,10,-3,F(1001,100),0)
print("reference partial-sale tick model: rounded_product",mul,"cost",cost,"final_YenCost_ticks",after,"qty",qty,"round_unit_ticks",raw)
