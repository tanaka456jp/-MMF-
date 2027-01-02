using System.IO;
using Mmf.Core;
internal static class PrintFixture
{
    public static void Write(string path)=>ReferenceReports.SaveExcel(Build(),path);
    // Dedicated primary artifacts, separate from the six-page legacy fixture.
    public static void WritePrimary(string directory)
    {
        Directory.CreateDirectory(directory);
        var key=new SecurityKey("Synthetic MMF","USD");
        var start=new DateOnly(2024,1,1);var end=new DateOnly(2025,9,30);
        var trades=new Trade[]{
            new(key.Name,key.Currency,Account.General,start,Kind.Buy,300,300,45000,null,"SYNBUY",12),
            new(key.Name,key.Currency,Account.Specific,start,Kind.Buy,50,50,8000,null,"SYNSPEC",13),
            new(key.Name,key.Currency,Account.General,end,Kind.Sell,100,100,17000,null,"SYNSELL",14)};
        var preview=new Preview(trades,[]){References=[Scope.Reconcile(key,trades,[new(key,end,250,0,350,100)])]};
        var selection=Scope.Select(preview,start,end,[key]);
        var openings=Scope.Requirements(preview,selection).ToDictionary(x=>x.Key,_=>new Opening(0,0,0));
        var snapshot=WorkSnapshot.Capture("SYNPRIMARY",preview,selection,openings,[],new Dictionary<(string,int),FxOverride>());
        var result=snapshot.Replay();
        var detail=ReferenceReports.BuildPrimaryDetail(snapshot.CustomerCode,start,end,result,key);
        var summary=ReferenceReports.BuildPrimarySummary(snapshot.CustomerCode,start,end,result,key);
        if(detail.Pages.Sum(p=>p.Rows.Length)!=3||summary.Pages.Last().Rows.Last()[5]!="150")
            throw new InvalidDataException("Primary fixture expected values");
        var detailPath=Path.Combine(directory,"primary-detail.xlsx");
        ReferenceReports.SaveExcel(detail,detailPath);
        // The native fixture must retain every date as text and reserve the
        // wider date column. Actual Excel PDF readability is separately
        // checked on the generated PDF; this is not a print acceptance test.
        using(var check=new ClosedXML.Excel.XLWorkbook(detailPath))
        {
            if(check.Worksheets.Count!=detail.Pages.Count)
                throw new InvalidDataException("Primary detail fixture page count mismatch");
            for(int i=0;i<detail.Pages.Count;i++)
            {
                var sheet=check.Worksheet(i+1);
                if(sheet.Column(1).Width<11.2d)
                    throw new InvalidDataException("Primary detail date column too narrow");
                for(int row=0;row<detail.Pages[i].Rows.Length;row++)
                    if(sheet.Cell(row+6,1).GetString()!=detail.Pages[i].Rows[row][0])
                        throw new InvalidDataException("Primary detail date text mismatch");
            }
        }
        ReferenceReports.SaveExcel(summary,Path.Combine(directory,"primary-summary.xlsx"));
    }
    public static ReportBook Build()
    {
        var key=new SecurityKey("Synthetic MMF","USD");
        var d=new DateOnly(2025,1,6);
        var trades=new Trade[]{
            new(key.Name,key.Currency,Account.General,d,Kind.Buy,300,300,45123,null,"SYNBUY",12){Receipt=d.AddDays(2)},
            new(key.Name,key.Currency,Account.Specific,d,Kind.Buy,50,50,7891,null,"SYNSPEC",13){Receipt=d.AddDays(2)},
            new(key.Name,key.Currency,Account.General,d.AddDays(3),Kind.Sell,100,100,16789,null,"SYNSELL",14){Receipt=d.AddDays(5)}};
        var preview=new Preview(trades,[]){References=[Scope.Reconcile(key,trades,[new(key,new(2025,12,31),250,0,350,100)])]};
        var selection=Scope.Select(preview,d,d.AddDays(3),[key]);
        var openings=Scope.Requirements(preview,selection).ToDictionary(x=>x.Key,_=>new Opening(0,0,0));
        var snapshot=WorkSnapshot.Capture("SYNPRINT",preview,selection,openings,[],new Dictionary<(string,int),FxOverride>())
            .WithBasis(new(key,Account.General),new BasisRule(BasisProfile.GeneralMmf,100,2){RequireVbaEvidence=true},true);
        var result=snapshot.Replay();
        var basis=snapshot.BasisComparisons.Single();
        var account=result.Accounts.Single(a=>a.Key==basis.Key);
        var normal=ReferenceReports.Build(snapshot.CustomerCode,snapshot.Start,snapshot.End,result);
        var comparison=ReferenceReports.BuildComparison(snapshot.CustomerCode,snapshot.Start,snapshot.End,account,basis.Result());
        var list=ReferenceReports.BuildGeneralUnits(snapshot);
        var pages=normal.Pages.Concat(comparison.Pages).Concat(list.Pages).ToArray();
        if(pages.Length!=6||account.YenCost!=30082||account.Gain!=1748||basis.ClosingUnit!=15041)throw new InvalidDataException("Print fixture expected values");
        return new ReportBook(snapshot.CustomerCode,normal.Period,"SYNTHETIC PRINT",pages);
    }
}
