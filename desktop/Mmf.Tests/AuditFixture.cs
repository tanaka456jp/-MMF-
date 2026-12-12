using Mmf.Core;
using ClosedXML.Excel;
internal static class AuditFixture
{
    public static void Write(string path)
    {
        using(var wb=new XLWorkbook())
        {
            void Row(IXLWorksheet sheet,int r,params string[] cells){for(int c=0;c<cells.Length;c++)sheet.Cell(r,c+1).Value=cells[c];}
            var idx=wb.AddWorksheet(NativeLedger.Index);
            Row(idx,5,"銘柄コード","銘柄名（最終確認名）","台帳シート名","取引件数","期首数量（2024/12/31）","期末数量（2025/12/31）");
            Row(idx,6,"A","Synthetic USD MMF","A","3","0","250");
            Row(idx,7,"B","Synthetic domestic","B","2","0","10");
            var tx=wb.AddWorksheet(NativeLedger.Integrated);
            Row(tx,5,"約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日","原本の金額欄","備考","出典PDF","PDF頁","銘柄コード","銘柄名","口座区分","通貨");
            Row(tx,6,"2025-01-06","買","300","","","300","","2025-01-08","","","synthetic.pdf","1","A","Synthetic USD MMF","一般口座","USD");
            Row(tx,7,"2025-01-06","買","50","","","50","","2025-01-08","","","synthetic.pdf","1","A","Synthetic USD MMF","特定口座","USD");
            Row(tx,8,"2025-01-09","売","","","100","100","","2025-01-13","","","synthetic.pdf","2","A","Synthetic USD MMF","一般口座","USD");
            Row(tx,9,"2025-01-06","買","20","","","","2000","2025-01-08","","","synthetic.pdf","1","B","Synthetic domestic","一般口座","JPY");
            Row(tx,10,"2025-01-09","売","","","10","","1200","2025-01-13","","","synthetic.pdf","2","B","Synthetic domestic","一般口座","JPY");
            var h=wb.AddWorksheet(NativeLedger.Holdings);
            Row(h,5,"基準日","銘柄コード","銘柄名","保有数量","原本数量","原本銘柄名","原本記載（参考）","出典PDF","PDF頁");
            Row(h,6,"2024-12-31","A","Synthetic USD MMF","0","0","Synthetic USD MMF","","synthetic.pdf","1");
            Row(h,7,"2024-12-31","B","Synthetic domestic","0","0","Synthetic domestic","","synthetic.pdf","1");
            Row(h,8,"2025-12-31","A","Synthetic USD MMF","250","250","Synthetic USD MMF","","synthetic.pdf","3");
            Row(h,9,"2025-12-31","B","Synthetic domestic","10","10","Synthetic domestic","","synthetic.pdf","3");
            var c=wb.AddWorksheet(NativeLedger.CheckSheet);
            Row(c,5,"基準日","銘柄コード","前期残高","増減数量","原本期末残高","差異","判定");
            Row(c,6,"2025-12-31","A","0","250","250");
            Row(c,7,"2025-12-31","B","0","10","10");
            c.Cell("F6").FormulaA1="C6+D6-E6";c.Cell("F7").FormulaA1="C7+D7-E7";
            wb.SaveAs(path);
        }
    
    }
}
