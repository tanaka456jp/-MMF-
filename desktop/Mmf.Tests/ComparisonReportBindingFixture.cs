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
        var bought=Fill(key);
        var sold=new FxTable([]).Resolve(bought.Trade with {Kind=Kind.Sell,Quantity=33,ForeignAmount=2m,Row=2},specified:100m);
        var traded=VbaBasis.Run(key,opening,rule,[bought,sold]);
        var remaining=account with {Quantity=67};
        var buy=traded.Rows[0];var sale=traded.Rows[1];
        check(Book(remaining,traded).Pages.Count==2&&sale.SaleCost==50.16m&&sale.Gain==149.84m,
            "comparison accepts rounded partial sale");
        foreach(var invalid in new[]{sale with {SaleUnit=null},sale with {SaleCost=null},sale with {Gain=null},
            sale with {SaleUnit=sale.SaleUnit+0.01m},sale with {SaleCost=sale.SaleCost+1m},sale with {Gain=sale.Gain-1m},
            sale with {YenAmount=sale.YenAmount+1m}})
            reject(()=>Book(remaining,traded with {Rows=[buy,invalid]}),"comparison rejects inconsistent sale arithmetic");
        foreach(var invalid in new[]{buy with {SaleUnit=0m},buy with {SaleCost=0m},buy with {Gain=0m},
            buy with {YenCost=buy.YenCost-1m},buy with {YenAmount=buy.YenAmount+0.1m},buy with {YenAmount=0m},
            buy with {BeforeYenRounding=99.5m},buy with {BeforeYenRounding=152m},
            buy with {Trade=buy.Trade with {Yen=153m}}})
            reject(()=>Book(remaining,traded with {Rows=[invalid,sale]}),"comparison rejects inconsistent buy arithmetic");
        // 100 yen / 3 shares rounds UP to 34: the two remaining shares carry 68, not 100-34.
        var jpyKey=new AccountKey(new SecurityKey("Synthetic shares","JPY"),Account.General);
        var shares=new BasisRule(BasisProfile.GeneralShares,1,0);
        var lotOpening=new Opening(3,100,100);
        var shareTrade=new Trade(jpyKey.Security.Name,"JPY",Account.General,day,Kind.Sell,1,30,30,null,"shares.pdf",1);
        var shareFx=new FxTable([]).Resolve(shareTrade);
        var partial=VbaBasis.Run(jpyKey,lotOpening,shares,[shareFx]);
        var shareAccount=new AccountSummary(jpyKey,lotOpening,2,0,0,0,0);
        check(partial.YenCost==68m&&partial.Rows[0].Gain==-4m&&Book(shareAccount,partial).Pages.Count==2,
            "comparison accepts VBA rounded residual instead of subtracting sale basis from prior yen");
        var carriedOpening=new Opening(20,20,2000m);
        var carry=new BasisCarry(key,rule,20,2100m);
        var idleAccount=new AccountSummary(key,carriedOpening,20,20,2000m,0,0);
        var idle=VbaBasis.Run(key,carriedOpening with {YenCost=carry.YenCost},rule,[]);
        check(Book(idleAccount,idle,carry).Pages.Count==1,"comparison report accepts explicit no-trade carry");
        reject(()=>Book(idleAccount,idle),"comparison report holds unexplained no-trade yen change");
    }
}
