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
        if(detail.Pages.Where(p=>p.Headers.Length==10).Sum(p=>p.Rows.Length)!=3||detail.Pages.Where(p=>p.Headers.Length==3).Sum(p=>p.Rows.Length)!=3||summary.Pages.Last().Rows.Last()[5]!="150")
            throw new InvalidDataException("Primary fixture expected values");
        foreach(var scope in detail.Pages.GroupBy(p=>p.Scope))
        {
            var main=scope.Where(p=>p.Headers.Length==10).SelectMany(p=>p.Rows).ToArray();
            var appendix=scope.Where(p=>p.Headers.Length==3).SelectMany(p=>p.Rows).ToArray();
            if(main.Length!=appendix.Length||main.Select(x=>x[9]).Distinct().Count()!=main.Length)
                throw new InvalidDataException("Primary evidence count or identifier mismatch");
            foreach(var row in main)
            {
                var evidence=appendix.Single(x=>x[0]==row[9]);
                if(evidence[1]!=row[0]||string.IsNullOrWhiteSpace(evidence[2]))
                    throw new InvalidDataException("Primary evidence date or content mismatch");
            }
        }
        var allEvidence=detail.Pages.Where(p=>p.Headers.Length==3).SelectMany(p=>p.Rows).Select(x=>x[2]).ToArray();
        foreach(var source in new[]{"SYNBUY","SYNSPEC","SYNSELL"})
            if(allEvidence.Count(x=>x.Contains(source,StringComparison.Ordinal))!=1)
                throw new InvalidDataException("Primary evidence source missing or duplicated");
        ReferenceReports.SaveExcel(detail,Path.Combine(directory,"primary-detail.xlsx"));
        ReferenceReports.SaveExcel(summary,Path.Combine(directory,"primary-summary.xlsx"));
        CheckDensePrimary();
    }
    static void CheckDensePrimary()
    {
        var key=new SecurityKey("Synthetic Dense MMF","USD");
        var start=new DateOnly(2025,1,1);
        const int count=96;
        var end=start.AddDays(count-1);
        var trades=Enumerable.Range(0,count).Select(i=>new Trade(key.Name,key.Currency,Account.General,start.AddDays(i),Kind.Buy,100,100,15000,null,"DENSE"+i.ToString("D4"),i+12)).ToArray();
        var preview=new Preview(trades,[]){References=[Scope.Reconcile(key,trades,[new(key,end,count*100,0,count*100,0)])]};
        var selection=Scope.Select(preview,start,end,[key]);
        var openings=Scope.Requirements(preview,selection).ToDictionary(x=>x.Key,_=>new Opening(0,0,0));
        var result=WorkSnapshot.Capture("SYNDENSE",preview,selection,openings,[],new Dictionary<(string,int),FxOverride>()).Replay();
        var detail=ReferenceReports.BuildPrimaryDetail("SYNDENSE",start,end,result,key);
        var main=detail.Pages.Where(p=>p.Headers.Length==10&&p.Rows.Length>0).ToArray();
        var appendix=detail.Pages.Where(p=>p.Headers.Length==3).SelectMany(p=>p.Rows).ToArray();
        var rows=main.SelectMany(p=>p.Rows).ToArray();
        if(main.Length<2||rows.Length!=count||appendix.Length!=count||rows.Select(x=>x[9]).Distinct().Count()!=count)
            throw new InvalidDataException("Dense primary pagination or count mismatch");
        for(int i=0;i<count;i++)
        {
            var evidence=appendix.Single(x=>x[0]==rows[i][9]);
            if(evidence[1]!=rows[i][0]||!evidence[2].Contains("DENSE"+i.ToString("D4"),StringComparison.Ordinal))
                throw new InvalidDataException("Dense primary evidence order mismatch");
        }
        if(result.Accounts.Single(x=>x.Key.Account==Account.General).YenCost!=count*15000)
            throw new InvalidDataException("Dense primary closing cost mismatch");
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
