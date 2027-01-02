using Mmf.Core;

// Fictional exact original quantities, book costs and endpoints. Deliberately
// exercise the Decimal precision boundary already inside the supported input
// domain, not market data or a suggested real accounting treatment.
internal static class FxProductSaleAllocationFixture
{
    public static void Run(Action<bool,string> check)
    {
        const decimal tiny=0.000000000001m, sold=0.000001m, huge=100000000000m;
        const decimal high=200000m;
        const string reason="通常売付の正の取得費が計算精度で0になりました。両通貨の原本金額・精度を確認してください。";
        foreach(var bond in new[]{false,true})
        foreach(var sellSpecific in new[]{false,true})
        foreach(var zeroForeign in new[]{false,true})
        foreach(var zeroYen in new[]{false,true})
        {
            var unit=bond?ManualForeignQuantityUnit.BondFaceCurrencyUnits:ManualForeignQuantityUnit.EquityShares;
            decimal quote=bond?100m:1m;
            string name=bond?"Synthetic precision bond":"Synthetic precision stock";
            const string owner="SYNOWNER",code="SYNQ",bank="SYNBANK";
            var scope=new ManualFxReferenceScope(owner,code,"USD",bank,unit);
            DateOnly D(int n)=>new DateOnly(2026,1,1).AddDays(n);
            ManualFxReferenceCut Cut(int day,Opening general,Opening specific)=>new(scope,
                new(D(day),general.Quantity,specific.Quantity,"independent quantity "+day),
                general,specific,"independent foreign and yen G "+day,"independent foreign and yen S "+day);
            decimal carryF=zeroForeign?tiny:1m,carryY=zeroYen?tiny:1m;
            var target=new Opening(huge,zeroForeign?2m*tiny:high,zeroYen?2m*tiny:high);
            var afterG=sellSpecific?new Opening(2m,10m+carryF,20m+carryY):target;
            var afterS=sellSpecific?target:new Opening(1m,10m,20m);
            var beforeG=new Opening(afterG.Quantity-1m,afterG.ForeignCost-carryF,afterG.YenCost-carryY);
            var beforeS=new Opening(afterS.Quantity+1m,afterS.ForeignCost+carryF,afterS.YenCost+carryY);
            var start=Cut(0,beforeG,beforeS);var before=Cut(1,beforeG,beforeS);var after=Cut(3,afterG,afterS);
            // Old Decimal allocation uses f*sold/huge and y*sold/huge. The
            // independent exact low-axis ratio is 2e-29; CLR rounds it to 0.
            // High-axis ratio is exactly 2e-12, retained without new rounding.
            var legacyTarget=new Opening(huge-sold,target.ForeignCost-(zeroForeign?0m:2m*tiny),
                target.YenCost-(zeroYen?0m:2m*tiny));
            var close=Cut(8,sellSpecific?afterG:legacyTarget,sellSpecific?legacyTarget:afterS);
            decimal foreign=sold/quote;
            string account=sellSpecific?"特定口座":"一般口座";
            var row=new NativeTrade(code,name,account,"USD",D(5),D(6),"売",null,null,sold,foreign,1m,
                FormattableString.Invariant($"{foreign}"),"","TRADE SOURCE R","7",9);
            var fill=new DocumentedFxFill(row.Row,row.Source,row.Page,D(5),D(6),account,"売",sold,1m,foreign,1m,
                "SEPARATE SETTLEMENT E",true,true,scope,name);
            NativePreview Ledger(ManualFxReferenceCut l,ManualFxReferenceCut r,NativeTrade[] rows,string document)
            {
                decimal Total(ManualFxReferenceCut c)=>c.General.Quantity+c.Specific.Quantity;
                NativeHolding H(ManualFxReferenceCut c,string page)=>new(c.Cut.Date,code,name,Total(c),
                    bond?FormattableString.Invariant($"額面 USD {Total(c)}"):FormattableString.Invariant($"{Total(c)} 株"),
                    name,"",document,page);
                var first=Total(l);var last=Total(r);
                return new([new(code,name,"fixture",rows.Length,first,last)],rows,[H(l,"1"),H(r,"2")])
                    {CheckComplete=true,Checks=[new(r.Cut.Date,code,first,last-first,last,first,last-first,last)]};
            }
            DocumentedFxLedgerHeader Header(NativePreview p,string label)=>new(scope,name,
                p.Holdings[0].Date,p.Holdings[^1].Date,p.Holdings[0].Source,p.Holdings[0].Page,
                p.Holdings[^1].Source,p.Holdings[^1].Page,label,true);
            var prior=Ledger(before,after,[],"TRANSFER SOURCE Q");
            var next=Ledger(after,close,[row],"ORDINARY SOURCE T");
            next=next with {Holdings=[prior.Holdings[^1],next.Holdings[^1]]};
            var mixed=Ledger(start,close,[row],"MIXED SOURCE Z");
            var terms=new DocumentedFxProduct(scope,name,"independent purchase terms",quote,true,
                Header(prior,"owner prior header"),Header(next,"owner next header"));
            const ManualForeignCostOrigin origin=ManualForeignCostOrigin.DirectDocumentedAcquisitionCost;
            ManualForeignSideProof Side(decimal left,decimal right)=>new(left,right,origin,unit){CustodianKey=bank};
            var transfer=new ManualTransferEvidence(before.Cut,after.Cut,
                new("debit independent proof",owner,code,"USD",Account.Specific,D(2),
                    beforeS.Quantity,afterS.Quantity,beforeS.YenCost,afterS.YenCost){ForeignProof=Side(beforeS.ForeignCost,afterS.ForeignCost)},
                new("credit independent proof",owner,code,"USD",Account.General,D(2),
                    beforeG.Quantity,afterG.Quantity,beforeG.YenCost,afterG.YenCost){ForeignProof=Side(beforeG.ForeignCost,afterG.ForeignCost)},
                new("carried independent proof",owner,code,"USD",Account.Specific,Account.General,D(2),1m,carryY)
                    {ForeignProof=new(carryF,origin,unit){CustodianKey=bank,ContinuitySource="original acquisition proof",
                        NoFeesOrAdjustments=true,TaxableInternalTransfer=true,HistoricalCarryConfirmed=true}});
            var dir=Directory.CreateTempSubdirectory("MMF-product-sale-precision-");
            string file=Path.Combine(dir.FullName,"fictional.sqlite");
            try
            {
                var store=new WorkStore(file);_=store.List();var id=Guid.NewGuid();
                var head=store.AppendFxReview(owner,code,prior,new(Guid.NewGuid(),id,FxReviewCursor.Empty,
                    FxReviewChange.Register,transfer,"fictional acquisition proof"),true,true).Current;
                var slice=new FxRegisteredSlice(store,prior,terms.TransferHeader,before,after,head,id);
                var move=new FxObservedMove(id,D(2),1m,carryF,carryY,"independent movement inventory",scope,name);
                var mixedTerms=terms with {OrdinaryHeader=Header(mixed,"owner mixed header")};
                var key=new SecurityKey(name+" ["+code+"]","USD");
                var trade=new Trade(key.Name,key.Currency,sellSpecific?Account.Specific:Account.General,D(5),Kind.Sell,
                    sold,foreign,1m,null,NativeLedger.Integrated+" / "+row.Source+" / p."+row.Page,row.Row){Receipt=D(6)};
                var legacy=Calculator.Calculate(target,[trade]).Single();
                check(legacy.Quantity==legacyTarget.Quantity&&legacy.ForeignCost==legacyTarget.ForeignCost&&
                    legacy.YenCost==legacyTarget.YenCost&&legacy.SaleCost==(zeroYen?0m:2m*tiny),
                    "legacy decimal boundary evidence");
                FxProductPeriodReference Sequential()=>FxProductPeriodReplay.Replay(store,prior,scope,head,[before,after],
                    terms,next,after,close,[fill],true);
                FxMixedReference Mixed()=>FxProductPeriodReplay.CrossCheckRegisteredSlices(mixed,mixedTerms,scope,start,
                    close,[fill],[slice],[move],true);
                FxMixedPeriodPreview View()=>FxMixedPeriodPreview.FromOriginals(scope,name,start.Cut.Date,close.Cut.Date,
                    mixed,mixedTerms,start,close,[fill],[slice],[move],true);
                if(zeroForeign||zeroYen)
                {
                    foreach(Action call in new Action[]{()=>{_=Sequential();},()=>{_=Mixed();},()=>{_=View();}})
                    {
                        bool held=false;try{call();}
                        catch(InvalidDataException ex) when(ex.Message==reason){held=true;}
                        check(held,"positive proportional acquisition cost cannot be rounded to zero in either currency");
                    }
                }
                else
                {
                    var seq=Sequential();var mx=Mixed();var view=View();
                    check(seq.General==close.General&&seq.Specific==close.Specific&&seq.OrdinaryRows==1&&seq.ConfirmedTransfers==1&&seq.Head==head,
                        "positive acquisition allocations preserve exact stock/bond sequential balances");
                    check(mx.General==close.General&&mx.Specific==close.Specific&&mx.OrdinaryCount==1&&mx.TransferCount==1&&mx.Currency=="USD",
                        "positive acquisition allocations preserve exact stock/bond mixed balances");
                    check(view.Status==FxMixedPeriodPreview.Notice&&view.Currency=="USD"&&view.SecurityCode==code,
                        "normal read-only reference display remains scoped");
                }
                var current=store.RestoreFxReview(owner,code,prior,true,head);
                check(current.Head==head&&current.Active.Count==1&&current.Active[id]==transfer,
                    "read-only evaluation never changes the confirmed transfer or revision");
            }
            finally{if(File.Exists(file))File.Delete(file);dir.Delete();}
        }
    }
}
