"""Independent physical synthetic XLSX styles; no native Excel renderer."""
import io,itertools,json
from pathlib import Path
from openpyxl import Workbook,load_workbook
from openpyxl.cell.rich_text import CellRichText,TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment,Font
from review_stacked_amount import inspect_amount

result=[]
yen="123,456,789,012,345.0000000000001"
foreign="0.0000000000000000000000000001"
# Full factorial independent of author's set, including exact styles/alignments.
for has,ps,pb,ss,sb,vertical,wrap,shrink,horizontal in itertools.product(
    (False,True),(11,10,12),(True,False,None),(8,7,9),(False,True,None),
    ("center","top"),(True,False),(False,True),("right","left")):
 if not has and (ss!=8 or sb is not False):continue
 w=Workbook();c=w.active["A1"];args=[]
 if has:args.append(TextBlock(InlineFont(sz=ss,b=sb),"("+foreign+")\n"))
 args.append(TextBlock(InlineFont(sz=ps,b=pb),yen))
 c.value=CellRichText(*args);c.alignment=Alignment(horizontal=horizontal,vertical=vertical,wrap_text=wrap,shrink_to_fit=shrink)
 f=io.BytesIO();w.save(f);w.close();f.seek(0);r=load_workbook(f,rich_text=True)
 try:
  v=r.active["A1"]
  errors=inspect_amount(v,yen,foreign if has else None)
  # Readback central and wrap semantics unaffected by raw bool None for b
  # except a regular secondary may serialize omitted b.
  want=ps==11 and pb is True and vertical=="center" and wrap and not shrink and horizontal=="right" and (not has or (ss==8 and sb is not True))
  assert (not errors)==want,(has,ps,pb,ss,sb,vertical,wrap,shrink,horizontal,errors)
  result.append(bool(want))
 finally:r.close()
print(json.dumps({"product_marker_conditions":len(result),"expected_admit":sum(result),"expected_reject":len(result)-sum(result),"all_matched":True}))
# Record scope boundaries not checked by the parent verifier; no renderer
# can be certified by these style-only tests. Actual physical files retained
# only in memory for each synthetic condition.
for desc,extra in (("normal",{}),("superscript",{"vertAlign":"superscript"}),("strike",{"strike":True}),("white",{"color":"FFFFFF"})):
 w=Workbook();c=w.active["A1"]
 c.value=CellRichText(TextBlock(InlineFont(sz=8,b=False),"("+foreign+")\n"),TextBlock(InlineFont(sz=11,b=True,**extra),yen))
 c.alignment=Alignment(horizontal="right",vertical="center",wrap_text=True,shrink_to_fit=False)
 f=io.BytesIO();w.save(f);w.close();f.seek(0);r=load_workbook(f,rich_text=True)
 try:
  v=r.active["A1"];err=inspect_amount(v,yen,foreign)
  print(json.dumps({"scope_boundary":desc,"accepted":not err,"actual_font":str(v.value[-1].font)}))
 finally:r.close()
