using ClosedXML.Excel;
using Mmf.Core;

internal static class ExternalUnitReportChecks
{
    internal static void Run(ExternalSnapshot seed,Action<bool,string> check)
    {
        // Existing synthetic fixture: 20 units initially, 40 received into General, 10 then sold.
        var empty=ReferenceReports.BuildExternal(seed);
        var original=empty.Pages.Skip(1).SelectMany(p=>p.Rows).ToArray();
        check(original.Length==2 && original.All(row=>row[2].Split('\n').Contains("一般円単価 100") &&
            row[2].Split('\n').Contains("特定円単価 —")),"external detail never falls back to general, zero or combined units for an empty specific account");

        // The mathematical ratio may be out of decimal's representable range;
        // holdings are still real and must not appear as zero or as a missing account.
        foreach(var (q,yen,label) in new[]{(2m,0.0000000000000000000000000001m,"表示精度未満"),
                                             (0.1m,decimal.MaxValue,"表示範囲超過")})
        foreach(var generalEdge in new[]{false,true})
        {
            var pv=generalEdge?seed.Preview with {Rows=seed.Preview.Rows.Select(x=>x with {Account="特定口座"}).ToArray()}:seed.Preview;
            var normal=new Opening(20m-q,20m-q,2000m);var extreme=new Opening(q,q,yen);
            var edge=ExternalSnapshot.CaptureWithFx("SYN-EXT-BOUND",pv,seed.Code,
                generalEdge?extreme:normal,generalEdge?normal:extreme,seed.Bases,seed.Quotes,true);
            var eb=ReferenceReports.BuildExternal(edge);
            var account=generalEdge?"一般円単価 ":"特定円単価 ";
            check(eb.Pages[0].Rows.Single(row=>row[0]=="1数量単位あたり参考単価（円）")[generalEdge?1:2]==label &&
                eb.Pages.Skip(1).SelectMany(page=>page.Rows).All(row=>row[2].Split('\n').Contains(account+label)),
                "external summary and detail mark unrepresentable unit explicitly: "+account+label);
        }

        const string approximation="円単価は表示精度内の近似を含む";
        // 1/3 is positive but not finitely representable in decimal.
        var thirds=ExternalSnapshot.CaptureWithFx("SYN-EXT-THIRDS",seed.Preview,seed.Code,
            new(17m,17m,2000m),new(3m,3m,1m),seed.Bases,seed.Quotes,true);
        var thirdsBook=ReferenceReports.BuildExternal(thirds);
        const string third="0.3333333333333333333333333333";
        check(thirdsBook.Mode.Contains(approximation) &&
            thirdsBook.Pages[0].Rows.Single(row=>row[0]=="1数量単位あたり参考単価（円）")[2]==third &&
            thirdsBook.Pages.Skip(1).SelectMany(page=>page.Rows).All(row=>row[2].Split('\n').Contains("特定円単価 "+third)),
            "external finite non-zero, non-exact quotient uses explicit approximation mode on the whole book");

        // Two account prices, plus a second event that changes only General's price.
        var p=seed.Preview;
        var last=p.Checks.Single() with {Delta=50,ReportedDelta=50,Closing=70,ReportedClosing=70};
        var buy=p.Rows[1] with {Kind="買",Buy=10,Sell=null,ForeignAmount=10,YenAmount=5400};
        var input=p with {Securities=[p.Securities.Single() with {Closing=70}],
            Rows=[p.Rows[0],buy],Holdings=[p.Holdings[0],p.Holdings[1] with {Quantity=70}],Checks=[last]};
        var snap=ExternalSnapshot.CaptureWithFx("SYN-EXT-UNITS",input,seed.Code,
            new(8,8,8000),new(12,12,15000),seed.Bases,[],true);
        var book=ReferenceReports.BuildExternal(snap);
        var detail=book.Pages.Skip(1).SelectMany(page=>page.Rows).ToArray();
        check(detail.Length==2 && detail[0][2].Split('\n').Contains("一般円単価 250") &&
            detail[1][2].Split('\n').Contains("一般円単価 300") &&
            detail.All(row=>row[2].Split('\n').Contains("特定円単価 1,250")),
            "external unit uses each row's own post-event yen and quantity, not the closing, other account or market rate");
        var closing=book.Pages[0].Rows.Single(row=>row[0]=="1数量単位あたり参考単価（円）");
        check(closing.SequenceEqual(new[]{"1数量単位あたり参考単価（円）","300","1,250"}) &&
            book.Pages.Skip(1).All(page=>page.Scope.Contains("1数量単位")&&page.Scope.Contains("商品別丸め前・申告不可")),
            "external closing and details use the same per-quantity reference basis only");
        using var stream=new MemoryStream();ReferenceReports.WriteExcel(book,stream);stream.Position=0;
        using var wb=new XLWorkbook(stream);
        check(wb.Worksheets.Count==3 && wb.Worksheets.All(ws=>ws.Cell("A4").GetString().Contains(approximation)) &&
            wb.Worksheet("P002").Cell("C6").GetString()==detail[0][2] &&
            wb.Worksheet("P003").Cell("C6").GetString()==detail[1][2] &&
            wb.Worksheet("P002").Cell("D6").GetString().Contains(seed.Bases.Single().CounterpartyEvidence),
            "external synthetic workbook retains both per-account values and exact counterparty evidence");
    }
}
