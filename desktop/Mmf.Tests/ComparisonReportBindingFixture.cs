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
        // The rounded-report arithmetic can still be internally consistent with
        // an unsupported product currency. Bind the same domain as VbaBasis.
        var unsupported=key with {Security=new SecurityKey(key.Security.Name,"EUR")};
        var unsupportedBasis=basis with {Rows=basis.Rows.Select(x=>x with {Trade=x.Trade with {Currency="EUR"}}).ToArray()};
        reject(()=>Book(account with {Key=unsupported},unsupportedBasis),"comparison report rejects unsupported foreign MMF currency");
        var domesticForeign=jpyKey with {Security=new SecurityKey(jpyKey.Security.Name,"USD")};
        var domesticForeignBasis=partial with {Rows=partial.Rows.Select(x=>x with {Trade=x.Trade with {Currency="USD"}}).ToArray()};
        reject(()=>Book(shareAccount with {Key=domesticForeign},domesticForeignBasis),"comparison report rejects foreign currency under domestic rule");
        foreach(var missingOrEarly in new DateOnly?[]{null,day.AddDays(-1)})
            reject(()=>Book(account,basis with {Rows=[basis.Rows[0] with {Trade=basis.Rows[0].Trade with {Receipt=missingOrEarly}}]}),
                "comparison report rejects missing or pre-trade required receipt");
        // Non-Nomura comparison accepts the supplied same-day input order;
        // no new row sort and no forced same-day receipt equality there.
        var generalReverse=VbaBasis.Run(key,opening,rule,[Fill(key,2),Fill(key,1)]);
        check(Book(doubleAccount,generalReverse).Pages.Skip(1).Sum(p=>p.Rows.Length)==2,"comparison report preserves general same-day descending row input order");
        var separateReceipt=new FxTable([]).Resolve(Fill(key,2).Trade with {Receipt=day.AddDays(3)},specified:150m);
        var looseGeneral=VbaBasis.Run(key,opening,rule,[Fill(key),separateReceipt]);
        check(Book(doubleAccount,looseGeneral).Pages.Skip(1).Sum(p=>p.Rows.Length)==2,"general MMF same-day distinct ordered settlement remains valid");
        var later=new FxTable([]).Resolve(Fill(key,2).Trade with {Date=day.AddDays(1),Receipt=day.AddDays(3)},specified:150m);
        var twoDays=VbaBasis.Run(key,opening,rule,[Fill(key),later]);
        var backward=twoDays with {Rows=[twoDays.Rows[0],twoDays.Rows[1] with {Trade=twoDays.Rows[1].Trade with {Receipt=day.AddDays(1)}}]};
        reject(()=>ReferenceReports.BuildComparison("SYNTHETIC",day,day.AddDays(1),doubleAccount,backward),"comparison report rejects settlement reversal across trade dates");
        // Build an internally consistent same-day chain in a rule which does
        // not impose Nomura priority, then relabel it. The closing arithmetic
        // remains valid but the producer could never emit that priority.
        var nomuraMmf=new BasisRule(BasisProfile.NomuraSpecificMmf,1,4);
        var sbi=new BasisRule(BasisProfile.SbiSpecificMmf,1,4);
        var nomuraOpening=new Opening(100,100,10000);
        var nb=new Trade(specific.Security.Name,specific.Security.Currency,Account.Specific,day,Kind.Buy,50,100,15000,null,"nomura.pdf",1){Receipt=day.AddDays(2)};
        var ns=new Trade(specific.Security.Name,specific.Security.Currency,Account.Specific,day,Kind.Sell,10,20,2000,null,"nomura.pdf",2){Receipt=day.AddDays(2)};
        FxResolution Fx(Trade t)=>new FxTable([]).Resolve(t);
        var mmfAccount=new AccountSummary(specific,nomuraOpening,140,0,0,0,0);
        var wrongMmf=VbaBasis.Run(specific,nomuraOpening,sbi,[Fx(nb),Fx(ns)]) with {Rule=nomuraMmf};
        reject(()=>Book(mmfAccount,wrongMmf),"comparison report rejects Nomura MMF buy before same-day sale");
        var rightMmf=VbaBasis.Run(specific,nomuraOpening,nomuraMmf,[Fx(nb),Fx(ns)]);
        check(rightMmf.Rows[0].Trade.Kind==Kind.Sell&&Book(mmfAccount,rightMmf).Pages.Count==2,"Nomura MMF emitted sell-first priority preserved");
        reject(()=>Book(mmfAccount,rightMmf with {Rows=[rightMmf.Rows[0],rightMmf.Rows[1] with {Trade=rightMmf.Rows[1].Trade with {Receipt=day.AddDays(3)}}]}),
            "Nomura same trade day with split settlement days rejected");
        var nextBuy=nb with {Date=day.AddDays(1),Receipt=day.AddDays(3)};
        var successiveMmf=VbaBasis.Run(specific,nomuraOpening,nomuraMmf,[Fx(ns),Fx(nextBuy)]);
        reject(()=>ReferenceReports.BuildComparison("SYNTHETIC",day,day.AddDays(1),mmfAccount,successiveMmf with
            {Rows=[successiveMmf.Rows[0],successiveMmf.Rows[1] with {Trade=successiveMmf.Rows[1].Trade with {Receipt=day.AddDays(2)}}]}),
            "Nomura different trade days with merged settlement day rejected");
        var domesticSpecific=jpyKey with {Account=Account.Specific};
        var nomuraShares=new BasisRule(BasisProfile.NomuraSpecificShares,1,0);
        var gs=shareTrade with {Receipt=day.AddDays(2)};
        var gb=gs with {Kind=Kind.Buy,Row=2,ForeignAmount=80,Yen=80};
        var wrongShares=VbaBasis.Run(jpyKey,lotOpening,shares,[Fx(gs),Fx(gb)]);
        wrongShares=wrongShares with {Rule=nomuraShares,Rows=wrongShares.Rows.Select(x=>x with {Trade=x.Trade with {Account=Account.Specific}}).ToArray()};
        var domesticSpecificAccount=shareAccount with {Key=domesticSpecific,Quantity=3};
        reject(()=>Book(domesticSpecificAccount,wrongShares),"comparison report rejects Nomura shares sale before same-day buy");
        var rightShares=VbaBasis.Run(domesticSpecific,lotOpening,nomuraShares,[Fx(gs with {Account=Account.Specific}),Fx(gb with {Account=Account.Specific})]);
        check(rightShares.Rows[0].Trade.Kind==Kind.Buy&&Book(domesticSpecificAccount,rightShares).Pages.Count==2,"Nomura shares emitted buy-first priority preserved");
        // RequireVbaEvidence evidence is not reconstructed from a report.
        // But known contradictions with the producer's original-input contract
        // cannot be labelled VBA-input-conditioned reference values.
        var specificConverted=VbaBasis.Run(specific,opening,specificRule,[Fill(specific)]);
        var specificConvertedAccount=account with {Key=specific};
        reject(()=>Book(specificConvertedAccount,specificConverted with {Rule=specificRule with {RequireVbaEvidence=true}}),"foreign specific VBA condition lacks recorded original yen");
        var integerRule=rule with {ConversionRounding=YenRounding.RequireInteger};
        var exactFx=new FxTable([]).Resolve(Fill(key).Trade with {ForeignAmount=1m},specified:150m);
        var integerOnly=VbaBasis.Run(key,opening,integerRule,[exactFx]);
        reject(()=>Book(account,integerOnly with {Rule=integerRule with {RequireVbaEvidence=true}}),"foreign general VBA condition lacks explicit nearest rounding");
        var verifiedRule=rule with {RequireVbaEvidence=true};
        var verified=VbaBasis.Run(key,opening,verifiedRule,[Fill(key)]);
        check(Book(account,verified).Pages.Count==2,"actual VBA conditioned general conversion result remains valid");
        var specificOriginalYen=VbaBasis.Run(specific,opening,specificRule with {RequireVbaEvidence=true},
            [Fx(Fill(specific).Trade with {Yen=152m})]);
        check(Book(specificConvertedAccount,specificOriginalYen).Pages.Count==2,"specific VBA recorded original yen result remains valid");
        reject(()=>Book(idleAccount with {Key=unsupported},idle,carry with {Key=unsupported}),"no-trade comparison still binds supported product currency");
        // Reject a coherent rounded chain carrying source values that the
        // actual FxTable.Resolve path could not emit. Explicit yen does not
        // excuse a nonpositive source amount or input rate.
        var originalForeign=VbaBasis.Run(key,opening,rule,[Fx(Fill(key).Trade with {Yen=152m})]);
        foreach(var badAmount in new[]{0m,-1m})
        {
            var altered=originalForeign.Rows[0].Trade with {ForeignAmount=badAmount};
            reject(()=>Fx(altered),"FX resolver rejects nonpositive original foreign amount");
            reject(()=>Book(account,originalForeign with {Rows=[originalForeign.Rows[0] with {Trade=altered}]}),
                "comparison rejects nonpositive foreign amount despite equal original yen");
        }
        foreach(var badRate in new[]{0m,-1m})
        {
            var altered=originalForeign.Rows[0].Trade with {Rate=badRate};
            reject(()=>Fx(altered),"FX resolver rejects nonpositive original rate");
            reject(()=>Book(account,originalForeign with {Rows=[originalForeign.Rows[0] with {Trade=altered}]}),
                "comparison rejects nonpositive input rate despite equal original yen");
        }
        reject(()=>Book(account,basis with {Rows=[basis.Rows[0] with {Trade=basis.Rows[0].Trade with {ForeignAmount=0m}}]}),
            "conversion-rounded result still needs positive original foreign amount");
        var invalidJpy=shareTrade with {Yen=null,Rate=150m};
        reject(()=>Fx(invalidJpy),"FX resolver rejects rate on domestic amount without explicit yen");
        reject(()=>Book(shareAccount,partial with {Rows=[partial.Rows[0] with {Trade=invalidJpy}]}),
            "comparison rejects rate on domestic original amount without explicit yen");
        var domesticExplicit=VbaBasis.Run(jpyKey,lotOpening,shares,[Fx(shareTrade with {Rate=150m})]);
        check(Book(shareAccount,domesticExplicit).Pages.Count==2,"explicit original JPY amount retains existing positive rate behavior");
        var explicitRate=VbaBasis.Run(key,opening,rule,[Fx(Fill(key).Trade with {Yen=152m,Rate=149m})]);
        check(Book(account,explicitRate).Pages.Count==2,"positive stored rate with explicit foreign original yen retains existing behavior");
        var overridingRate=new FxTable([]).Resolve(Fill(key).Trade with {Rate=149m},specified:150m);
        check(Book(account,VbaBasis.Run(key,opening,rule,[overridingRate])).Pages.Count==2,
            "comparison does not infer effective FX rate from superseded stored rate");

    }
}
