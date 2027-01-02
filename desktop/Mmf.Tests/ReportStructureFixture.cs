using Mmf.Core;
using ClosedXML.Excel;

// Synthetic common Excel/print structural admission. Native WPF execution
// remains a separate Windows test; it invokes the same public gate.
internal static class ReportStructureFixture
{
    public static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
        var amount=new InlineReportAmount(1234567.890123m,1234.56m);
        var rows=new[]{new[]{"synthetic",amount.Text,"note"}};
        var meta=new Dictionary<(int Row,int Column),InlineReportAmount>{{(0,1),amount}};
        var page=new ReportPage("synthetic","Synthetic","USD","reference",
            new[]{"source","amount","note"},rows){Amounts=meta};
        ReportBook Book(params ReportPage[] pages)=>new("synthetic","synthetic","synthetic",pages);
        void RejectBoth(ReportBook bad,string label)
        {
            reject(()=>ReferenceReports.ValidateStructure(bad),"shared structural gate "+label);
            using var stream=new MemoryStream();
            reject(()=>ReferenceReports.WriteExcel(bad,stream),"Excel preflight "+label);
            check(stream.Length==0,"Excel invalid book has no emitted bytes "+label);
        }
        RejectBoth(Book(),"empty");
        RejectBoth(Book(Enumerable.Repeat(page,501).ToArray()),"too many");
        RejectBoth(Book(page with {Rows=[["short","row"]],Amounts=null}),"two-column row under three-column heading");
        RejectBoth(Book(page with {Rows=[["long","row","under","heading"]],Amounts=null}),"four-column row under three-column heading");
        RejectBoth(Book(page with {Headers=["invalid"]}),"unsupported heading width");
        foreach(var (key,label) in new[]{((-1,1),"negative row"),((1,1),"missing row"),
            ((0,-1),"negative column"),((0,3),"missing column")})
            RejectBoth(Book(page with {Amounts=new Dictionary<(int,int),InlineReportAmount>{{key,amount}}}),"unused amount "+label);
        RejectBoth(Book(page with {Amounts=new Dictionary<(int,int),InlineReportAmount>{{(0,1),new(1,2)}}}),"amount mismatch");
        // Validate all pages before writing anything, including a bad late page.
        RejectBoth(Book(page,page with {Rows=[["short","row"]],Amounts=null}),"bad last page");
        ReferenceReports.ValidateStructure(Book(Enumerable.Repeat(page,500).ToArray()));
        check(true,"maximum 500 pages accepted by structure gate");
        var plain2=page with {Headers=["source","note"],Rows=[["source","note"]],Amounts=null};
        var plain4=page with {Headers=["source","amount","note","date"],Rows=[["A","1","B","C"]],Amounts=null};
        var good=Book(plain2,page,plain4);
        ReferenceReports.ValidateStructure(good);
        using var valid=new MemoryStream();
        ReferenceReports.WriteExcel(good,valid);
        valid.Position=0;
        using var wb=new XLWorkbook(valid);
        check(wb.Worksheets.Count==3,"valid 2/3/4-column sheets preserve page count");
        check(amount.MatchesExcelText(wb.Worksheet("P002").Cell(6,2).GetString()),"exact rich amount retained");
        check(wb.Worksheet("P003").Cell(6,4).GetString()=="C","valid final-column value retained");
    }
}
