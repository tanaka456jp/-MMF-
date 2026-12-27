using ClosedXML.Excel;
using Mmf.Core;

internal static class ComparisonReportBindingFixture
{
    public static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
        var day=new DateOnly(2026,1,7);
        var key=new AccountKey(new SecurityKey("Synthetic binding","USD"),Account.General);
        var rule=new BasisRule(BasisProfile.GeneralMmf,100,2){ConversionRounding=YenRounding.NearestAwayFromZero};
        var opening=new Opening(0,0,0);
        FxResolution Fill(AccountKey k,int row=1)
        {
            var t=new Trade(k.Security.Name,k.Security.Currency,k.Account,day,Kind.Buy,100,1.01m,null,null,"synthetic.pdf",row){Receipt=day.AddDays(2)};
            return new FxTable([]).Resolve(t,specified:150m);
        }
        var basis=VbaBasis.Run(key,opening,rule,[Fill(key)]);
        var account=new AccountSummary(key,opening,100,1.01m,151.5m,0,0);
        ReportBook Book(AccountSummary a,BasisResult r,BasisCarry? c=null)=>
            ReferenceReports.BuildComparison("SYNTHETIC",day,day,a,r,c);
        var book=Book(account,basis);
        var detail=book.Pages[1].Rows.Single();
        check(basis.YenCost==152m&&detail[1].Contains("円貨 152")&&detail[1].Contains("換算前 151.5")&&
              detail[0].Contains("2026-01-09")&&detail[3]=="synthetic.pdf\n原本行 1",
              "comparison report accepts same-account rounding and later settlement");
        using(var stream=new MemoryStream())
        {
            ReferenceReports.WriteExcel(book,stream);stream.Position=0;
            using var wb=new XLWorkbook(stream);
            check(wb.Worksheet("P002").Cell("B6").GetString()==detail[1]&&wb.Worksheet("P002").Cell("D6").GetString()==detail[3],
                "comparison report XLSX preserves associated yen and source");
        }
        foreach(var other in new[]{key with {Security=new SecurityKey("Other synthetic","USD")},
                                   key with {Security=new SecurityKey(key.Security.Name,"AUD")}})
            reject(()=>Book(account,VbaBasis.Run(other,opening,rule,[Fill(other)])),
                "comparison report rejects another security or currency even at same quantity");
        var specific=key with {Account=Account.Specific};
        var specificRule=new BasisRule(BasisProfile.NomuraSpecificMmf,100,2){ConversionRounding=YenRounding.NearestAwayFromZero};
        reject(()=>Book(account,VbaBasis.Run(specific,opening,specificRule,[Fill(specific)])),
            "comparison report rejects another account with same closing quantity");
        reject(()=>Book(account with {Quantity=101},basis),"comparison report rejects unrelated reference closing quantity");
        reject(()=>Book(account,basis with {YenCost=153}),"comparison report rejects different summary yen from the last row");
        reject(()=>Book(account,basis with {ClosingUnit=basis.ClosingUnit+1m}),"comparison report rejects conflicting closing unit");
        reject(()=>Book(account,basis with {ClosingUnit=null}),"comparison report rejects missing positive closing unit");
        reject(()=>Book(account,basis with {Rows=[basis.Rows[0] with {Quantity=101}]}),"comparison report rejects inconsistent row quantity");
        reject(()=>ReferenceReports.BuildComparison("SYNTHETIC",day.AddDays(1),day.AddDays(1),account,basis),
            "comparison report rejects trade outside the displayed period");
        var twice=VbaBasis.Run(key,opening,rule,[Fill(key,1),Fill(key,2)]);
        var doubleAccount=account with {Quantity=200,ForeignCost=2.02m,YenCost=303m};
        check(Book(doubleAccount,twice).Pages.Skip(1).Sum(p=>p.Rows.Length)==2,"comparison report accepts distinct source rows");
        reject(()=>Book(doubleAccount,twice with {Rows=[twice.Rows[0],twice.Rows[1] with {Trade=twice.Rows[1].Trade with {Row=1}}]}),
            "comparison report rejects duplicate source row identity");
        var carriedOpening=new Opening(20,20,2000m);
        var carry=new BasisCarry(key,rule,20,2100m);
        var idleAccount=new AccountSummary(key,carriedOpening,20,20,2000m,0,0);
        var idle=VbaBasis.Run(key,carriedOpening with {YenCost=carry.YenCost},rule,[]);
        check(Book(idleAccount,idle,carry).Pages.Count==1,"comparison report accepts explicit no-trade carry");
        reject(()=>Book(idleAccount,idle),"comparison report holds unexplained no-trade yen change");
    }
}
