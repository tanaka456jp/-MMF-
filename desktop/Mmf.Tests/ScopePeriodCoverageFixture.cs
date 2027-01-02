using ClosedXML.Excel;
using Mmf.Core;

internal static class ScopePeriodCoverageFixture
{
    public static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
        // Physical synthetic workbook: two traded securities (one with a
        // shorter independently reconciled period) and one explicit no-trade
        // security. No customer's records or rate requests are needed.
        var a=new SecurityKey("SYN-A","USD");var b=new SecurityKey("SYN-B","AUD");var z=new SecurityKey("SYN-Z","USD");
        DateOnly D(int day)=>new(2026,1,day);
        string[] tradeHeads=["約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額",
            "受渡日","原本の金額欄","備考","出典PDF","PDF頁"];
        string[] balanceHeads=["基準日","銘柄","通貨","期末数量（原本）","前期末数量","当期買付数量","当期売付数量"];
        var dir=Directory.CreateTempSubdirectory("MMF-scope-coverage-");
        try
        {
            foreach(int cutoff in new[]{8,10,12})
            {
                var file=Path.Combine(dir.FullName,$"coverage-{cutoff}.xlsx");
                using(var wb=new XLWorkbook())
                {
                    IXLWorksheet Security(SecurityKey key)
                    {
                        var ws=wb.AddWorksheet(key.Name);
                        ws.Cell("A2").Value="SYN｜"+key.Currency;
                        for(int i=0;i<tradeHeads.Length;i++)ws.Cell(5,i+1).Value=tradeHeads[i];
                        return ws;
                    }
                    void Put(IXLWorksheet ws,int row,int day,bool sell,decimal quantity,decimal foreign,decimal yen,string account)
                    {
                        ws.Cell(row,1).Value=D(day).ToDateTime(TimeOnly.MinValue);
                        ws.Cell(row,2).Value=sell?"売付":"買付";
                        ws.Cell(row,sell?5:3).Value=quantity;
                        ws.Cell(row,6).Value=foreign;ws.Cell(row,7).Value=yen;
                        ws.Cell(row,8).Value=D(day).ToDateTime(TimeOnly.MinValue);
                        ws.Cell(row,10).Value=account;ws.Cell(row,11).Value="synthetic.pdf";ws.Cell(row,12).Value=row;
                    }
                    var wa=Security(a);Put(wa,6,6,false,2,40,6000,"一般口座");
                    Put(wa,7,7,true,1,25,3750,"一般口座");
                    var wb2=Security(b);Put(wb2,6,6,false,2,60,9000,"特定口座");
                    Put(wb2,7,10,false,1,40,6000,"特定口座");
                    _=Security(z);
                    var bal=wb.AddWorksheet("残高照合");
                    for(int i=0;i<balanceHeads.Length;i++)bal.Cell(5,i+1).Value=balanceHeads[i];
                    void Balance(int row,SecurityKey key,DateOnly date,decimal prior,decimal buys,decimal sells,decimal closing)
                    {
                        bal.Cell(row,1).Value=date.ToDateTime(TimeOnly.MinValue);
                        bal.Cell(row,2).Value=key.Name;bal.Cell(row,3).Value=key.Currency;
                        bal.Cell(row,4).Value=closing;bal.Cell(row,5).Value=prior;
                        bal.Cell(row,6).Value=buys;bal.Cell(row,7).Value=sells;
                    }
                    Balance(6,a,D(cutoff),0,2,1,1);Balance(7,b,D(12),0,3,0,3);
                    Balance(8,z,new DateOnly(2026,12,31),5,0,0,5);
                    wb.SaveAs(file);
                }
                var hash=System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(file));
                var p=LedgerReader.Read(file);
                check(p.Issues.Count==0&&p.Trades.Count==4&&p.References.Count==3&&
                    p.References.Single(r=>r.Key==a).LastCheckpoint==D(cutoff)&&
                    p.References.Single(r=>r.Key==b).LastCheckpoint==D(12)&&
                    p.References.Single(r=>r.Key==z).NoTradeYear==2026,
                    "physical ledger retains independent per-security last checkpoints");
                check(Scope.DateRange(p)==(D(6),D(10)),"overall traded dates still available");

                var cases=new (SecurityKey[] Keys,DateOnly Start,DateOnly End)[]
                {
                    ([a],D(6),D(8)),([a],D(6),D(10)),([a,b],D(6),D(8)),([a,b],D(6),D(10)),
                    ([a,z],D(6),D(10)),([b,z],D(6),D(10)),([b],D(6),D(10)),([z],D(6),D(10)),
                    ([a,b],D(8),D(10))
                };
                foreach(var c in cases)
                {
                    var s=Scope.Select(p,c.Start,c.End,c.Keys);
                    var req=Scope.Requirements(p,s);
                    bool uncovered=c.Keys.Contains(a)&&c.End>D(cutoff);
                    check(req.Count==2*c.Keys.Length&&req.All(r=>
                        (r.ReferenceTotal==null)==(uncovered&&r.Key.Security==a)),
                        "only selected security beyond last checkpoint loses reconciled opening/period eligibility");
                    if(uncovered)
                        check(Scope.OpeningRanges(req).Where(r=>r.Key.Security==a).All(r=>r.Maximum==null),
                            "incomplete period must not advertise a proven opening range");
                    var openings=req.ToDictionary(r=>r.Key,r=>r.Key.Security==z?
                        r.Key.Account==Account.General?new Opening(2,20,3000):new Opening(3,30,4500):
                        c.Start>D(7)&&r.Key.Security==a&&r.Key.Account==Account.General?new Opening(1,20,3000):
                        c.Start>D(6)&&r.Key.Security==b&&r.Key.Account==Account.Specific?new Opening(2,60,9000):
                        new Opening(0,0,0));
                    var quotes=new FxTable([]);var overrides=new Dictionary<(string,int),FxOverride>();
                    if(uncovered)
                    {
                        reject(()=>ReferenceCalculation.Run(p,s,openings,quotes,overrides),
                            "ordinary reference cannot calculate an unsupported selected tail");
                        reject(()=>WorkSnapshot.Capture("SYN",p,s,openings,[],overrides),
                            "unsupported selected tail cannot become a saved reference snapshot");
                    }
                    else
                    {
                        var result=ReferenceCalculation.Run(p,s,openings,quotes,overrides);
                        check(result.Accounts.Count==2*c.Keys.Length&&result.Details.Count==s.Trades.Count,
                            "in-range and explicitly no-trade selections preserve reference calculation");
                        foreach(var key in c.Keys)
                        {
                            var total=result.Accounts.Where(r=>r.Key.Security==key).Sum(r=>r.Quantity);
                            var expected=key==a?1m:key==b?(c.End>=D(10)?3m:2m):5m;
                            check(total==expected,"per-security independent expected quantity unchanged");
                            if(key==a)
                            {
                                var general=result.Accounts.Single(r=>r.Key==new AccountKey(a,Account.General));
                                check(general.Quantity==1m&&general.ForeignCost==20m&&general.YenCost==3000m,
                                    "covered general-account balance preserves exact foreign and yen basis");
                            }
                        }
                    }
                }
                check(hash.SequenceEqual(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(file))),
                    "physical synthetic source unchanged by reference/hold");
            }
        }
        finally { Directory.Delete(dir.FullName,true); }
    }
}
