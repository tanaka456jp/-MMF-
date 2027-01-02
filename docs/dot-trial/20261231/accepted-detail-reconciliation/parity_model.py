"""Offline, synthetic presentation only; never reads a customer file or invokes a C# workflow."""
import sys, json
from pathlib import Path
from io import BytesIO
from openpyxl import Workbook,load_workbook
from openpyxl.cell.rich_text import CellRichText,TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment
here=Path(__file__).resolve().parent
sys.path.insert(0,str(here/'merged'))
from review_stacked_amount import inspect_amount
donor=(here/'theirs/ReferenceReports.cs').read_text()
candidate=Path(sys.argv[1]).read_text()
contract=[
 'new InlineReportAmount(x.YenAmount,key.Currency=="JPY"?null:x.Trade.ForeignAmount)',
 'new InlineReportAmount(t.YenCost,result.Key.Currency=="JPY"?null:t.ForeignCost)',
 'new InlineReportAmount(o.Trade.Yen,result.Key.Currency=="JPY"||snapshot.Version<2?null:o.Trade.ForeignAmount)',
 'new InlineReportAmount(tExternal.YenCost,result.Key.Currency=="JPY"?null:tExternal.ForeignCost)',
 'new InlineReportAmount(fx.Yen,result.Key.Currency=="JPY"?null:o.Trade.ForeignAmount)',
 'if(display!=null)amounts.Add((pending.Count,1),display)',
 'else if(e is SplitEvent split)',
 'amount="比率 "+N(split.Numerator)+" : "+N(split.Denominator)',
 'amounts.Add((pending.Count,1),display);pending.Add(row)',
 'page.Rows[r][c]!=entry.Value.Text',
 'entry.Value.WriteExcel(ws.Cell(r+6,c+1))',
]
assert all(t in donor and t in candidate for t in contract)
writer=(here/'theirs/InlineReportAmount.cs').read_text()
writer_contract=['Secondary.Length == 0 ? Primary : Secondary + "\\n" + Primary','Secondary+"\\r\\n"+Primary','rich.AddText(Secondary + "\\n").SetFontSize(SecondaryPoints).SetBold(false)','rich.AddText(Primary).SetFontSize(PrimaryPoints).SetBold()','PrimaryPoints = 11','SecondaryPoints = 8','cell.Style.Alignment.WrapText = true','XLAlignmentHorizontalValues.Right','ShrinkToFit = false']
assert all(t in writer for t in writer_contract)
# Check per-row expected text using independent amounts, keeping one row per synthetic event.
book=Workbook(); book.remove(book.active)
pairs=[]
groups={
 '比較': [('外国株買付','93,061.125','601.5'),('円貨売却','31,041',None)],
 '外部': [('外貨入庫','139,075','841.25'),('外貨出庫','10,013','72'),('旧形式通常','19,047',None),('円貨通常','24,006',None),('外貨通常','24,901','129.25')],
 '内部複合': [('内部移管','70,103','499.75'),('外部移管','70,167','389.125'),('外貨通常','72,107.5','489.25'),('分割',None,None),('円貨移管','99,047',None),('外貨明示ゼロ','0','0'),('未知の円価','—','150.25')]}
for family, events in groups.items():
 sh=book.create_sheet(family)
 for i,(label,y,f) in enumerate(events,6):
  sh.cell(i,1).value=label; cell=sh.cell(i,2)
  if y is None:
   cell.value='比率 2 : 1\n取得費総額維持・譲渡損益なし';continue
  runs=[] if f is None else [TextBlock(InlineFont(sz=8,b=False),'('+f+')'+('\r\n' if i%2 else '\n'))]
  cell.value=CellRichText(*runs,TextBlock(InlineFont(sz=11,b=True),y));cell.alignment=Alignment(horizontal='right',vertical='center',wrap_text=True,shrink_to_fit=False)
  pairs.append((sh.title,i,y,f))
with BytesIO() as b:
 book.save(b);book.close();b.seek(0);w=load_workbook(b,rich_text=True)
 for title,r,y,f in pairs:
  cell=w[title].cell(r,2)
  assert inspect_amount(cell,y,f)==[]
  assert inspect_amount(cell,'9,999,097',f)
  assert inspect_amount(cell,y,'99,097')
 assert w['内部複合'].cell(9,2).value=='比率 2 : 1\n取得費総額維持・譲渡損益なし'
 w.close()
print(json.dumps({'family_count':len(groups),'CSharp_reference_contracts_in_both':len(contract),'InlineReportAmount_contracts':len(writer_contract),'roundtrip_positive_amounts':len(pairs),'wrong_yen_or_fx_expected_rejected':len(pairs)*2,'plain_split_preserved':1,'scope':'offline synthetic presentation and static mapping, not execution of merged C# or Windows'},ensure_ascii=False))
