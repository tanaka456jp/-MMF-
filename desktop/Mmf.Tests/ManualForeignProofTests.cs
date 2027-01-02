using Mmf.Core;

// Fictional originals only. Registration is not conversion to a taxable event or filing acceptance.
internal static class ManualForeignProofTests
{
    public static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
        var start=new DateOnly(2025,1,1); const string code="TEST-FX";
        const ManualForeignCostOrigin direct=ManualForeignCostOrigin.DirectDocumentedAcquisitionCost;
        const ManualForeignQuantityUnit fund=ManualForeignQuantityUnit.FundUnits;
        NativePreview Preview(string name="Synthetic foreign MMF",bool buy=false)
        {
            decimal end=buy?106m:100m;
            NativeTrade[] trades=buy?[new(code,name,"特定口座","USD",start.AddDays(7),start.AddDays(9),"買付",
                6m,null,null,8m,1177m,"","","synthetic buy","p1",1)]:[];
            return new([new(code,name,"test sheet",trades.Length,100m,end)],trades,
                [new(start,code,name,100m,"","","","cut","0"),new(start.AddDays(10),code,name,end,"","","","cut","1"),
                 new(start.AddDays(20),code,name,end,"","","","cut","2")])
                {CheckComplete=true,Checks=[new(start.AddDays(10),code,100m,end-100,end,100m,end-100,end),
                    new(start.AddDays(20),code,end,0,end,end,0,end)]};
        }
        ManualTransferEvidence Make(int index=0,ManualForeignQuantityUnit unit=fund,string currency="USD",bool buy=false)
        {
            var d=start.AddDays(10*index+3);bool first=index==0;
            decimal g=first?10:40,s=100-g,q=first?30:10;
            decimal outFx=first?113.75m:78.25m,inFx=first?19m:54.5m,carryFx=first?35.5m:10.75m;
            decimal outY=first?14525:9869,inY=first?2701:7357,carryY=first?4656:1390;
            ManualForeignSideProof Side(decimal before,decimal after)=>new(before,after,direct,unit){CustodianKey="SYN-C"};
            return new(new(start.AddDays(index*10),g,s,"cut "+index),
                new(start.AddDays((index+1)*10),g+q,s-q+(buy?6:0),"cut "+(index+1)),
                new("out "+index,"owner",code,currency,Account.Specific,d,s,s-q,outY,outY-carryY){ForeignProof=Side(outFx,outFx-carryFx)},
                new("in "+index,"owner",code,currency,Account.General,d,g,g+q,inY,inY+carryY){ForeignProof=Side(inFx,inFx+carryFx)},
                new("basis "+index,"owner",code,currency,Account.Specific,Account.General,d,q,carryY)
                {ForeignProof=new(carryFx,direct,unit){CustodianKey="SYN-C",ContinuitySource="carry terms "+index,
                    NoFeesOrAdjustments=true,TaxableInternalTransfer=true,HistoricalCarryConfirmed=true}});
        }
        var p=Preview();var e=Make();var k=e.Basis.ForeignProof!;var a=e.Debit.ForeignProof!;var b=e.Credit.ForeignProof!;
        void Held(ManualTransferEvidence bad,string why,NativePreview? source=null)
        {
            var isolated=new ManualTransferDraftBook(source??p,code);
            reject(()=>isolated.RegisterForeign(bad,true,true),"FX original-proof HOLD "+why);
            check(isolated.Count==0,"FX original-proof rejection is atomic: "+why);
        }
        ManualTransferEvidence WithK(ManualForeignCarryProof? proof)=>e with {Basis=e.Basis with {ForeignProof=proof}};
        ManualTransferEvidence WithA(ManualForeignSideProof? proof)=>e with {Debit=e.Debit with {ForeignProof=proof}};
        ManualTransferEvidence WithB(ManualForeignSideProof? proof)=>e with {Credit=e.Credit with {ForeignProof=proof}};
        foreach(var (name,unit,currency) in new[]{
            ("Synthetic foreign MMF",fund,"USD"),("Synthetic foreign equity",ManualForeignQuantityUnit.EquityShares,"AUD"),
            ("Synthetic foreign bond",ManualForeignQuantityUnit.BondFaceCurrencyUnits,"GBP")})
        {
            var book=new ManualTransferDraftBook(Preview(name),code);var example=Make(0,unit,currency);
            check(book.RegisterForeign(example,true,true)==ManualDraftResult.RegisteredForReviewOnly&&book.Count==1,
                "FX explicitly documented evidence only: "+name);
            check(book.RegisterForeign(example,true,true)==ManualDraftResult.AlreadyRecordedForReviewOnly&&book.Count==1,
                "FX replay of identical evidence is idempotent: "+name);
        }
        var good=new ManualTransferDraftBook(p,code);good.RegisterForeign(e,true,true);
        reject(()=>good.RegisterForeign(WithK(k with {ContinuitySource="other source"}),true,true),"conflicting source for same FX transfer");
        check(good.Count==1,"conflicting source leaves originally recorded proof unchanged");
        reject(()=>new ManualTransferDraftBook(p,code).Register(e,true,true),"old yen-only entry cannot opt into foreign proof");
        reject(()=>new ManualTransferDraftBook(p,code).RegisterForeign(e,false,true),"foreign proof requires original review");
        reject(()=>new ManualTransferDraftBook(p,code).RegisterForeign(e,true,false),"foreign proof requires no unaccounted changes");
        Held(WithK(null),"missing basis proof");Held(WithA(null),"missing debit proof");Held(WithB(null),"missing credit proof");
        Held(WithA(a with {Before=null}),"unreported foreign total");Held(WithB(b with {After=null}),"unknown after transfer total");
        Held(WithK(k with {Carried=null}),"missing carried basis");Held(WithK(k with {Carried=0}),"unresolved zero cost");
        Held(WithK(k with {Carried=35.51m}),"foreign transfer amount mismatch");Held(WithA(a with {After=78.24m}),"foreign outflow mismatch");
        Held(WithB(b with {After=54.51m}),"foreign inflow mismatch");Held(WithA(a with {Before=-1}),"negative foreign cost");
        Held(WithK(k with {Carried=0.0000000000001m}),"foreign cost beyond precision");
        Held(WithB(b with {After=1000000000001m}),"foreign cost beyond range");
        Held(WithK(k with {Origin=ManualForeignCostOrigin.ConvertedAtTransferRate}),"transfer date FX substitution");
        Held(WithA(a with {Origin=ManualForeignCostOrigin.MarketValue}),"fair value substituted for basis");
        Held(WithB(b with {Origin=ManualForeignCostOrigin.Unknown}),"unknown origin");
        Held(WithB(b with {Unit=ManualForeignQuantityUnit.BondFaceCurrencyUnits}),"unit disagreement");
        Held(Make(0,(ManualForeignQuantityUnit)99),"invalid unit");Held(Make(0,ManualForeignQuantityUnit.Unknown),"missing unit");
        Held(WithA(a with {CustodianKey="another bank"}),"different custodian");Held(WithK(k with {CustodianKey=null}),"unknown institution");
        Held(WithK(k with {TaxableInternalTransfer=false}),"unverified taxable internal transfer");
        Held(WithK(k with {HistoricalCarryConfirmed=false}),"tax treatment on return not proved");
        Held(WithK(k with {NoFeesOrAdjustments=false}),"unknown fees");
        Held(WithK(k with {ContinuitySource=null}),"missing continuity source");
        Held(WithK(k with {ContinuitySource="ＢＡＳＩＳ ０"}),"duplicate continuity citation");
        Held(WithK(k with {ContinuitySource="basis    0"}),"duplicate locator disguised using repeated spaces");
        Held(WithK(k with {ContinuitySource="broken "+(char)0xD800}),"malformed citation");
        Held(e with {Basis=e.Basis with {Currency="CAD"}},"currency disagreement");Held(Make(0,fund,"JPY"),"domestic currency contamination");
        Held(e with {Basis=e.Basis with {Yen=4657}},"yen amount mismatch");Held(e with {Basis=e.Basis with {Units=29}},"quantity mismatch");
        Held(e with {Debit=e.Debit with {OwnerKey="other"}},"owner mismatch");
        Held(e with {Debit=e.Debit with {Date=e.Debit.Date.AddDays(1)}},"inferred date");
        Held(e with {Debit=e.Debit with {Account=Account.General},Credit=e.Credit with {Account=Account.Specific},
            Basis=e.Basis with {From=Account.General,To=Account.Specific}},"reverse direction not in contracted scope");
        Held(WithB(b with {Before=0,After=35.5m}),"positive units with unresolved zero foreign cost");
        Held(e with {Debit=e.Debit with {BeforeYen=4656m,AfterYen=0m}},"nonzero units with unresolved zero yen basis");
        foreach(var hidden in new[]{"\u200b","\ufeff","\u202e","\ufe0f",char.ConvertFromUtf32(0xe0100),"\u034f","\u2800"})
        {
            Held(WithK(k with {ContinuitySource="ba"+hidden+"sis 0"}),"hidden character cannot generate a new evidence identity");
            Held(WithK(k with {ContinuitySource=hidden}),"invisible evidence is not a document");
            Held(e with {Debit=e.Debit with {OwnerKey=hidden},Credit=e.Credit with {OwnerKey=hidden},Basis=e.Basis with {OwnerKey=hidden}},
                "invisible owner key");
            Held(e with {Debit=e.Debit with {ForeignProof=a with {CustodianKey=hidden}},
                Credit=e.Credit with {ForeignProof=b with {CustodianKey=hidden}},Basis=e.Basis with {ForeignProof=k with {CustodianKey=hidden}}},
                "invisible custodian key");
        }
        check(new ManualTransferDraftBook(p,code).RegisterForeign(WithK(k with {ContinuitySource="原本第３頁カ\u3099欄"}),true,true)
            ==ManualDraftResult.RegisteredForReviewOnly,"Japanese original locator and valid combining dakuten accepted");
        var later=Make(1);var laterA=later.Debit.ForeignProof!;
        foreach(bool reverse in new[]{true,false})
        {
            var adjacent=new ManualTransferDraftBook(p,code);var pair=reverse?new[]{later,e}:new[]{e,later};
            foreach(var x in pair)check(adjacent.RegisterForeign(x,true,true)==ManualDraftResult.RegisteredForReviewOnly,"adjacent FX transfer conservation");
            var mismatch=later with {Debit=later.Debit with {ForeignProof=laterA with {Before=laterA.Before+1,After=laterA.After+1}}};
            var conflict=new ManualTransferDraftBook(p,code);conflict.RegisterForeign(reverse?mismatch:e,true,true);
            reject(()=>conflict.RegisterForeign(reverse?e:mismatch,true,true),"intermediate foreign cost conflict in either insertion order");
            check(conflict.Count==1,"cross-transfer mismatch is atomic");
        }
        var withBuy=Make(buy:true);
        check(new ManualTransferDraftBook(Preview(buy:true),code).RegisterForeign(withBuy,true,true)==ManualDraftResult.RegisteredForReviewOnly,
            "subsequent specific-account repurchase remains a separate real MMF trade");
        Held(withBuy with {End=withBuy.End with {General=46,Specific=60}},"repurchase attributed to wrong account",Preview(buy:true));
        Held(Make(0,ManualForeignQuantityUnit.EquityShares,buy:true),"foreign equity with ordinary row not silently skipped",Preview("Synthetic equity",true));
        Held(Make(0,ManualForeignQuantityUnit.BondFaceCurrencyUnits,buy:true),"foreign bond with ordinary row not silently skipped",Preview("Synthetic bond",true));
        var native=Preview(buy:true);
        Held(withBuy with {Basis=withBuy.Basis with {Currency="AUD"}},"native MMF ledger currency preserved",native);
        var bridge=new ManualForeignPurchaseProof("purchase terms p4","synthetic buy","p1",1,"owner","SYN-C",code,"USD",
            start.AddDays(7),start.AddDays(9),6m,8m,1177m,true);
        var afterBuy=later with {Begin=later.Begin with {Specific=66m},End=later.End with {Specific=56m},
            Debit=later.Debit with {BeforeUnits=66m,AfterUnits=56m,BeforeYen=later.Debit.BeforeYen+1177m,AfterYen=later.Debit.AfterYen+1177m,
                ForeignProof=laterA with {Before=laterA.Before+8m,After=laterA.After+8m}},
            Basis=later.Basis with {ForeignProof=later.Basis.ForeignProof! with {PriorSpecificPurchase=bridge}}};
        ManualTransferEvidence ChangeBridge(ManualForeignPurchaseProof? replacement)=>
            afterBuy with {Basis=afterBuy.Basis with {ForeignProof=afterBuy.Basis.ForeignProof! with {PriorSpecificPurchase=replacement}}};
        var chronology=new ManualTransferDraftBook(native,code);
        reject(()=>chronology.RegisterForeign(afterBuy,true,true),"orphaned prior purchase may not certify a lone transfer");
        check(chronology.Count==0,"rejected orphan purchase is not recorded");
        foreach(var x in new[]{withBuy,afterBuy})
            check(chronology.RegisterForeign(x,true,true)==ManualDraftResult.RegisteredForReviewOnly,"chronological adjacent transfers with independently confirmed specific-account repurchase");
        check(chronology.RegisterForeign(afterBuy,true,true)==ManualDraftResult.AlreadyRecordedForReviewOnly&&chronology.Count==2,
            "chronological bridging purchase not applied twice on duplicate register");
        foreach(var bad in new[]{ChangeBridge(null),ChangeBridge(bridge with {OwnerKey="another owner"}),
            ChangeBridge(bridge with {LedgerRow=2}),ChangeBridge(bridge with {Source=afterBuy.Credit.Source}),ChangeBridge(bridge with {LedgerSource="different"}),
            ChangeBridge(bridge with {Source="ＳＹＮＴＨＥＴＩＣ　ＢＵＹ"}),ChangeBridge(bridge with {LedgerPage="other"}),ChangeBridge(bridge with {TradeDate=bridge.TradeDate.AddDays(-1)}),
            ChangeBridge(bridge with {AcquisitionCostsVerified=false}),ChangeBridge(bridge with {ForeignPaid=8.01m}),
            ChangeBridge(bridge with {YenPaid=1178m}),ChangeBridge(bridge with {Units=7m}),
            afterBuy with {Debit=afterBuy.Debit with {BeforeYen=afterBuy.Debit.BeforeYen+1,AfterYen=afterBuy.Debit.AfterYen+1}},
            afterBuy with {Debit=afterBuy.Debit with {ForeignProof=afterBuy.Debit.ForeignProof! with {
                Before=afterBuy.Debit.ForeignProof!.Before+1,After=afterBuy.Debit.ForeignProof!.After+1}}}})
        {
            var book=new ManualTransferDraftBook(native,code);book.RegisterForeign(withBuy,true,true);
            reject(()=>book.RegisterForeign(bad,true,true),"unconfirmed intervening trade or document mismatch");
            check(book.Count==1,"failed bridge check preserves first transfer");
        }
        Held(withBuy,"explicit custody movement is not a missing-row transfer",native with {Rows=[native.Rows[0] with {Kind="お預り"}]});
        ManualFxReviewStoreFixture.Run(p,e,check,reject);
        ManualFxProbeFixture.Run(p,e,check);
    }
}
