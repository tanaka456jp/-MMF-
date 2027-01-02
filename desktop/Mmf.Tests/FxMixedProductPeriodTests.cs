using Mmf.Core;

// Entirely fictional native previews, independent cutoffs, receipts and distinct original work journals.
internal static class FxMixedProductPeriodTests
{
    // No scheduler or threads: successive enumerations observe different snapshots.
    sealed class SwitchingRows(NativeTrade[] first,NativeTrade[] later):IReadOnlyList<NativeTrade>
    {
        public int Reads {get;private set;}
        public int Count=>first.Length;
        public NativeTrade this[int i]=>first[i];
        public IEnumerator<NativeTrade> GetEnumerator()=>((IEnumerable<NativeTrade>)(++Reads==1?first:later)).GetEnumerator();
        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator()=>GetEnumerator();
    }
    public static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
        foreach(var bond in new[]{false,true})
        {
            const string owner="SYNOWNER",bank="SYNBANK",code="SYNX",book="SYN original transactions";var name=bond?"SYN Test Bond":"SYN Test Shares";
            var unit=bond?ManualForeignQuantityUnit.BondFaceCurrencyUnits:ManualForeignQuantityUnit.EquityShares;decimal k=bond?100m:1m;
            var scope=new ManualFxReferenceScope(owner,code,"USD",bank,unit);
            DateOnly Day(int n)=>new DateOnly(2023,12,20).AddDays(n);
            Opening O(int q,int f,int y)=>new(q*k,f,y);
            ManualFxReferenceCut C(int t,Opening g,Opening s)=>new(scope,new(Day(t),g.Quantity,s.Quantity,"count at "+t),g,s,"G basis at "+t,"S basis at "+t);
            var start=C(0,O(0,0,0),O(10,100,1000));var a=C(1,start.General,start.Specific);var b=C(3,O(2,20,200),O(8,80,800));
            var c=C(8,b.General,O(12,180,2000));var d=C(10,O(5,65,700),O(9,135,1500));var end=C(16,O(3,39,420),d.Specific);
            NativePreview Ledger(ManualFxReferenceCut l,ManualFxReferenceCut r,NativeTrade[] rows,string document)
            {
                var q=l.General.Quantity+l.Specific.Quantity;var z=r.General.Quantity+r.Specific.Quantity;
                NativeHolding Holding(ManualFxReferenceCut x,decimal n,string pg)=>new(x.Cut.Date,code,name,n,
                    bond?FormattableString.Invariant($"額面 USD {n}"):FormattableString.Invariant($"{n} 株"),name,"",document,pg);
                return new([new(code,name,"fixture",rows.Length,q,z)],rows,[Holding(l,q,"1"),Holding(r,z,"2")])
                    {CheckComplete=true,Checks=[new(r.Cut.Date,code,q,z-q,z,q,z-q,z)]};
            }
            DocumentedFxLedgerHeader H(NativePreview p,string label)=>new(scope,name,p.Holdings[0].Date,p.Holdings[1].Date,
                p.Holdings[0].Source,p.Holdings[0].Page,p.Holdings[1].Source,p.Holdings[1].Page,label,true);
            var ls=Ledger(a,b,[],"first transfer records");var rs=Ledger(c,d,[],"second transfer records");
            NativeTrade Buy()=>new(code,name,"特定口座","USD",Day(5),Day(6),"買付",4*k,25,null,100,1200,"","","Trades","10",90);
            NativeTrade Sell()=>new(code,name,"一般口座","USD",Day(12),Day(13),"売",null,null,2*k,36,432,"","","Trades","11",92);
            var native=Ledger(start,end,[Buy(),Sell()],book);var terms=new DocumentedFxProduct(scope,name,"printed quote unit",k,true,H(ls,"first header"),H(native,"mixed header"));
            DocumentedFxFill[] fill=[new(90,"Trades","10",Day(5),Day(6),"特定口座","買付",4*k,25,100,1200,"buy settlement",true,true,scope,name),
                new(92,"Trades","11",Day(12),Day(13),"一般口座","売",2*k,18,36,432,"sell settlement",true,true,scope,name)];
            ManualTransferEvidence Move(ManualFxReferenceCut l,ManualFxReferenceCut r,int dt,string id)
            {
                var origin=ManualForeignCostOrigin.DirectDocumentedAcquisitionCost;
                ManualForeignSideProof Side(decimal x,decimal y)=>new(x,y,origin,unit){CustodianKey=bank};
                return new(l.Cut,r.Cut,new("debit "+id,owner,code,"USD",Account.Specific,Day(dt),l.Specific.Quantity,r.Specific.Quantity,l.Specific.YenCost,r.Specific.YenCost)
                    {ForeignProof=Side(l.Specific.ForeignCost,r.Specific.ForeignCost)},new("credit "+id,owner,code,"USD",Account.General,Day(dt),l.General.Quantity,r.General.Quantity,l.General.YenCost,r.General.YenCost)
                    {ForeignProof=Side(l.General.ForeignCost,r.General.ForeignCost)},new("carry "+id,owner,code,"USD",Account.Specific,Account.General,Day(dt),
                    r.General.Quantity-l.General.Quantity,r.General.YenCost-l.General.YenCost)
                    {ForeignProof=new(r.General.ForeignCost-l.General.ForeignCost,origin,unit){CustodianKey=bank,ContinuitySource="historical origin "+id,
                    NoFeesOrAdjustments=true,TaxableInternalTransfer=true,HistoricalCarryConfirmed=true}});
            }
            var dir=Directory.CreateTempSubdirectory("MMF-mixed-reference-");
            try
            {
                FxRegisteredSlice Add(string file,NativePreview l,ManualTransferEvidence e,ManualFxReferenceCut x,ManualFxReferenceCut y,string hdr)
                {
                    var store=new WorkStore(Path.Combine(dir.FullName,file));_=store.List();var id=Guid.NewGuid();
                    var head=store.AppendFxReview(owner,code,l,new(Guid.NewGuid(),id,FxReviewCursor.Empty,FxReviewChange.Register,e,"synthetic custody original"),true,true).Current;
                    return new(store,l,H(l,hdr),x,y,head,id);
                }
                var left=Add("first.db",ls,Move(a,b,2,"alpha"),a,b,"first header");
                var right=Add("second.db",rs,Move(c,d,9,"beta"),c,d,"second header");
                var m1=new FxObservedMove(left.ActiveId,Day(2),2*k,20,200,"independent inventory A",scope,name);
                var m2=new FxObservedMove(right.ActiveId,Day(9),3*k,45,500,"independent inventory B",scope,name);
                FxMixedReference Go(NativePreview? p=null,DocumentedFxProduct? ct=null,FxRegisteredSlice[]? zs=null,FxObservedMove[]? ms=null,
                    DocumentedFxFill[]? ff=null,ManualFxReferenceCut? close=null,bool all=true)=>FxProductPeriodReplay.CrossCheckRegisteredSlices(
                    p??native,ct??terms,scope,start,close??end,ff??fill,zs??[right,left],ms??[m1,m2],all);
                var ok=Go();check(ok.General==end.General&&ok.Specific==end.Specific&&ok.TransferCount==2&&ok.OrdinaryCount==2&&
                    ok.ReferenceYenPerSingleQuantity==140m/k&&ok.SecurityCode==code&&ok.SecurityName==name&&ok.Currency==scope.Currency&&ok.QuantityUnit==unit&&ok.QuantityPerQuote==k,"two transfers bracketing specific-account buy, partial general sale, both currency axes: "+name);
                // Exercise the display entry with original ledgers, independent confirmations,
                // pinned journals and matching current selection, never with a cached result.
                FxMixedPeriodPreview View(ManualFxReferenceScope? sel=null,string? label=null,DateOnly? from=null,
                    DateOnly? thru=null,NativePreview? input=null,ManualFxReferenceCut? close=null,
                    DocumentedFxFill[]? ff=null,FxObservedMove[]? moves=null,bool complete=true)=>
                    FxMixedPeriodPreview.FromOriginals(sel??scope,label??name,from??start.Cut.Date,thru??end.Cut.Date,
                        input??native,terms,start,close??end,ff??fill,[right,left],moves??[m1,m2],complete);
                var view=View();var quantityUnit=bond?"額面USD":"株";var per=bond?"額面1 USD":"1株";
                check(view.Status.Contains("参考照合のみ・申告未採用")&&view.General.AccountLabel=="一般口座（参考・申告未採用）"&&
                    view.Specific.AccountLabel=="特定口座（参考・申告未採用）"&&view.Currency=="USD"&&view.OwnerKey==owner&&
                    view.CustodianKey==bank&&view.SecurityCode==code&&view.SecurityName==name&&view.Period=="2023-12-20 ～ 2024-01-05",
                    "read-only presentation keeps account, scope, currency and cross-year boundaries: "+name);
                check(view.General.Quantity==(bond?"300":"3")+" "+quantityUnit&&view.Specific.Quantity==(bond?"900":"9")+" "+quantityUnit&&
                    view.General.ForeignBasis=="39 USD"&&view.General.YenBasis=="420 円"&&view.Specific.ForeignBasis=="135 USD"&&
                    view.Specific.YenBasis=="1,500 円"&&view.General.YenPerSingleUnit==(bond?"1.4":"140")+" 円／"+per&&
                    view.QuoteConvention.Contains(bond?"額面100 USD":"1株当たり"),"book cost, face units versus quoted 100, no pooling");
                check(view.Specific.YenPerSingleUnit==(bond?"1.66666666…":"166.66666666…")+" 円／"+per+
                    "（正確な比：1,500 円 ÷ "+(bond?"900":"9")+" "+quantityUnit+"）","recurring unit quotient keeps original ratio");
                reject(()=>View(sel:scope with {OwnerKey="other"}),"display selection: owner");
                reject(()=>View(sel:scope with {CustodianKey="other"}),"display selection: institution");
                reject(()=>View(sel:scope with {Code="other"}),"display selection: security");
                reject(()=>View(label:"alias"),"display selection: name");
                reject(()=>View(sel:scope with {Currency="EUR"}),"display selection: currency");
                reject(()=>View(sel:scope with {Unit=ManualForeignQuantityUnit.FundUnits}),"display selection: quantity unit");
                reject(()=>View(from:Day(1)),"display selection: start");reject(()=>View(thru:Day(15)),"display selection: end");
                reject(()=>View(complete:false),"display cannot promote unchecked originals");
                reject(()=>View(ff:[fill[0]]),"display cannot hide missing settlement");
                reject(()=>View(moves:[m1,m2 with {ForeignCarry=46}]),"display cannot hide a changed foreign carry");
                var zero=C(16,O(0,0,0),end.Specific);
                var flat=Ledger(start,zero,[Buy(),Sell() with {Sell=5*k,ForeignAmount=90,YenAmount=1080}],book);
                var cleared=View(input:flat,close:zero,ff:[fill[0],fill[1] with {Quantity=5*k,ForeignTotal=90,YenTotal=1080}]);
                check(cleared.General.Quantity=="0 "+quantityUnit&&cleared.General.YenBasis=="0 円"&&
                    cleared.General.YenPerSingleUnit=="算出なし（残高ゼロ）"&&cleared.Specific.YenPerSingleUnit==view.Specific.YenPerSingleUnit,
                    "zero general balance has no unit price and cannot erase specific account");
                reject(()=>Go(all:false),"unverified independent originals");
                reject(()=>Go(ct:terms with {QuantityPerQuote=bond?1:100}),"quote-unit mismatch");
                reject(()=>Go(ms:[m1,m2 with {YenCarry=499}]),"transfer market value or wrong historical carry");
                reject(()=>Go(ms:[m1,m1]),"duplicate transfer inventory");
                reject(()=>Go(zs:[left,right with {ActiveId=left.ActiveId}]),"duplicated registration");
                reject(()=>Go(zs:[left,right with {PinnedHead=left.PinnedHead}]),"wrong external pinned revision");
                reject(()=>Go(zs:[left,right with {TransferOriginal=ls}]),"substituted native source does not bind to journal");
                foreach(string ambiguous in new[]{"p.1","01","１","第1頁","one"})
                {
                    var duplicate=native with {Holdings=[native.Holdings[0],native.Holdings[1] with {Page=ambiguous}]};
                    reject(()=>Go(p:duplicate,ct:terms with {OrdinaryHeader=H(duplicate,"mixed header")}),"ambiguous raw holding page must not become another source");
                }
                reject(()=>Go(ms:[m1,m2 with {Scope=scope with {CustodianKey="elsewhere"}}]),"wrong custody identity");
                reject(()=>Go(ff:[fill[0] with {ConfirmationSource="ｃｒｅｄｉｔ－ＡＬＰＨＡ"},fill[1]]),"punctuation/width alias with a transfer proof");
                // Same independent document, same numeric page, different
                // spelling is not another independent proof across roles.
                // These citations are deliberately not any selected primary
                // document. All transfer data and three currency axes remain fixed.
                {
                    const string why="異なる照合役割に同じ原本資料・数値頁が使われています。別の照合箇所を確認してください。";
                    const string doc="fiction independent evidence";
                    void Held(Func<FxMixedReference> action,string label)
                    {
                        bool held=false;try{_=action();}
                        catch(InvalidDataException ex) when(ex.Message==why){held=true;}
                        check(held,label);
                    }
                    foreach(var pair in new[]{("9","P.009"),("p9","００９"),("P. 9","p.0009"),("12","ｐ．００１２")})
                    foreach(bool swap in new[]{false,true})
                    {
                        var first=doc+" / "+pair.Item1;
                        var second="ＦＩＣＴＩＯＮ－ＩＮＤＥＰＥＮＤＥＮＴ－ＥＶＩＤＥＮＣＥ／"+pair.Item2;
                        var x=swap?second:first;var y=swap?first:second;
                        Held(()=>Go(ff:[fill[0] with {ConfirmationSource=x},fill[1] with {ConfirmationSource=y}]),
                            "mixed settlement receipts cannot recycle page-only source aliases");
                        Held(()=>Go(ms:[m1,m2 with {InventorySource=x}],ff:[fill[0] with {ConfirmationSource=y},fill[1]]),
                            "inventory and settlement roles cannot use the same explicit source folio");
                        Held(()=>Go(ct:terms with {TermsSource=x},ff:[fill[0] with {ConfirmationSource=y},fill[1]]),
                            "product terms and settlement cannot use the same explicit source folio");
                        Held(()=>Go(close:end with {GeneralCostSource=x},ms:[m1,m2 with {InventorySource=y}]),
                            "closing acquisition cost and transfer inventory cannot use the same explicit source folio");
                    }
                    foreach(var pair in new[]{(doc+" / p.9",doc+" / P.10"),
                        (doc+" / p.9",doc+" different / P.009"),
                        (doc+" / p.9 / row 1",doc+" / P.009 / row 2"),
                        ("fiction independent note A","fiction independent note B")})
                    {
                        check(Go(ff:[fill[0] with {ConfirmationSource=pair.Item1},fill[1] with {ConfirmationSource=pair.Item2}])==ok,
                            "different explicit page, document or separately identified row keeps all balances");
                        check(Go(ms:[m1,m2 with {InventorySource=pair.Item1}],ff:[fill[0] with {ConfirmationSource=pair.Item2},fill[1]])==ok,
                            "separately identified independent inventory and receipt keep all balances");
                    }
                    check(Go()==ok,"rejected evidence aliases never modify the pinned reference or books");
                }
                reject(()=>Go(ms:[m1,m2 with {InventorySource="Trades.10.row90"}]),"abbreviated source reference alias");
                foreach(string alias in new[]{"first transfer records","1","first transfer records / 1",
                    "first transfer records / p.1","残高明細 / first transfer records / 1","first transfer records / 1 / row 8",
                    "first transfer records / 1 / 8","first transfer records / p.01","first transfer records / p.1 / arbitrary field"})
                {
                    reject(()=>Go(ff:[fill[0] with {ConfirmationSource=alias},fill[1]]),"holding page cannot prove a settlement");
                    reject(()=>Go(ms:[m1,m2 with {InventorySource=alias}]),"holding page cannot prove the transfer register");
                }
                check(Go(ff:[fill[0] with {ConfirmationSource="first transfer records / p.18"},fill[1]]).General==end.General,"other independent page of the same source retained");
                foreach(string alias in new[]{"Trades / p.010 / 90","Trades / 10 / 90","Trades / p.10 / arbitrary field",
                    "first transfer records / p.1A","Trades / p.010","Trades / p.X"})
                    reject(()=>Go(ms:[m1,m2 with {InventorySource=alias}]),"ambiguous or known ordinary/holding page cannot stand as independent proof");
                check(Go(ff:[fill[0] with {ConfirmationSource="Trades / p.18"},fill[1]]).General==end.General,"distinct documented page in ordinary source");
                reject(()=>Go(ff:[fill[0],fill[1] with {PrincipalOnlyAndZeroFeesTaxesInterest=false}]),"undocumented fees or accrued interest");
                reject(()=>Go(ff:[fill[0],fill[1] with {ConfirmationScope=scope with {Code="other"}}]),"wrong issue");
                reject(()=>Go(ff:[fill[0]]),"one source row omitted");
                reject(()=>Go(p:native with {Rows=[Buy() with {SettlementDate=c.Cut.Date},Sell()]},
                    ff:[fill[0] with {SettlementDate=c.Cut.Date},fill[1]]),"unsettled ordinary trade touches a transfer window");
                reject(()=>Go(close:end with {General=O(3,39,421),Specific=O(9,135,1499)}),"offsetting cost cross-account drift");
                // One independent source window with a post-return specific-account purchase.
                // Uses one existing journal, not a copy/split of the mixed original.
                var oneEnd=C(7,b.General,O(12,180,2000));var single=Ledger(start,oneEnd,[Buy()],"mixed one-transfer original");
                var onlyTerms=terms with {OrdinaryHeader=H(single,"one-period header"),TransferHeader=left.Header};
                string pin=left.PinnedHead.Revision.ToString(System.Globalization.CultureInfo.InvariantCulture)+":"+left.PinnedHead.Digest;
                var original=new FxSingleTransferOriginal(ls,left.Header,a,b,pin,left.ActiveId.ToString("D"));
                var intake=new FxSinglePeriodInputs(scope,name,start.Cut.Date,oneEnd.Cut.Date,single,onlyTerms,start,oneEnd,
                    original,[fill[0]],[m1],true,true,true);
                bool Block(FxSinglePeriodInputs x,string part)=>FxSingleTransferIntake.MissingOrConflictingInputs(x).Any(v=>v.Contains(part,StringComparison.Ordinal));
                check(FxSingleTransferIntake.MissingOrConflictingInputs(intake).Count==0,"single-transfer prepared for verification, not yet reviewed");
                var absentSnapshot=Path.Combine(dir.FullName,"unopened-snapshot");
                bool BeforeJournal(FxSinglePeriodInputs request,string expected)
                {
                    try{_=FxSingleTransferIntake.ReadVerified(new WorkStore(Path.Combine(absentSnapshot,"not-selected.db")),request);}
                    catch(InvalidDataException ex){return ex.Message.Contains(expected,StringComparison.Ordinal)&&!Directory.Exists(absentSnapshot);}
                    return false;
                }
                var changingMixed=new SwitchingRows([Buy() with {YenAmount=1201}],[Buy()]);
                check(BeforeJournal(intake with {Mixed=single with {Rows=changingMixed}},"90")&&changingMixed.Reads==1,
                    "first captured mixed observation cannot be replaced by a later matching currency amount");
                var changingTransfer=new SwitchingRows([Buy()],[]);
                check(BeforeJournal(intake with {Transfer=original with {Original=ls with {Rows=changingTransfer}}},"別の")&&changingTransfer.Reads==1,
                    "transfer original with an ordinary row cannot become a rowless original on the next read");
                foreach(var invalid in new[]{single with {CheckComplete=false},single with {CheckIssues=["synthetic mismatch"]},
                    single with {Checks=[]},single with {Checks=[single.Checks[0] with {ReportedClosing=999m}]}})
                    check(BeforeJournal(intake with {Mixed=invalid},"数量照合"),"invalid source checks held before journal inspection");
                check(BeforeJournal(intake with {Transfer=original with {Original=single}},"別の"),
                    "known identical mixed/transfer original rejected before independent clones");
                var overflowing=single.Checks[0] with {Prior=decimal.MaxValue,Delta=1m};
                var overflowingMixed=intake with {Mixed=single with {Checks=[overflowing]}};
                var overflowingMove=intake with {Transfer=original with {Original=ls with {Checks=[overflowing]}}};
                check(Block(overflowingMixed,"数量照合")&&Block(overflowingMove,"数量照合")&&
                    BeforeJournal(overflowingMixed,"数量照合")&&BeforeJournal(overflowingMove,"数量照合"),
                    "overflowing native checks in either ledger produce diagnostic and hold before journal");
                // Two matched purchases in their own original rows and confirmations.
                // Keep actual three-axis endpoint amounts consistent with both purchases.
                FxSinglePeriodInputs Two(int trade1,int receipt1,int trade2,int receipt2,bool reverse)
                {
                    var endTwo=C(7,b.General,O(16,280,3200));
                    var row1=Buy() with {TradeDate=Day(trade1),SettlementDate=Day(receipt1)};
                    var row2=Buy() with {Row=91,Page="12",TradeDate=Day(trade2),SettlementDate=Day(receipt2)};
                    var firstFill=fill[0] with {TradeDate=Day(trade1),SettlementDate=Day(receipt1)};
                    var secondFill=fill[0] with {Row=91,Page="12",TradeDate=Day(trade2),SettlementDate=Day(receipt2),
                        ConfirmationSource="second independent purchase"};
                    NativeTrade[] r=reverse?[row2,row1]:[row1,row2];
                    DocumentedFxFill[] f2=reverse?[secondFill,firstFill]:[firstFill,secondFill];
                    return intake with {Mixed=Ledger(start,endTwo,r,"mixed one-transfer original"),Closing=endTwo,Settlements=f2};
                }
                foreach(var reverse in new[]{false,true})
                {
                    check(FxSingleTransferIntake.MissingOrConflictingInputs(Two(4,4,5,6,reverse)).Count==0,
                        "nonoverlapping ordinary intervals after transfer, original and confirmations reverse order accepted for verification");
                    foreach(var days in new[]{(4,5,5,6),(4,6,5,6),(4,4,4,5)})
                    {
                        var conflict=Two(days.Item1,days.Item2,days.Item3,days.Item4,reverse);
                        var problem=FxSingleTransferIntake.MissingOrConflictingInputs(conflict);
                        check(problem.Any(v=>v.Contains("通常売買の約定～受渡区間が重複",StringComparison.Ordinal)&&
                            v.Contains("91",StringComparison.Ordinal)&&v.Contains("根拠日付は変更しない",StringComparison.Ordinal)),
                            "same-day contact or overlap quotes the offending later original row without date repair");
                        var absent=Path.Combine(dir.FullName,"unopened-temporal");
                        bool exactReason=false;
                        try{_=FxSingleTransferIntake.ReadVerified(new WorkStore(Path.Combine(absent,"test.db")),conflict);}
                        catch(InvalidDataException ex){exactReason=ex.Message.Contains("通常売買の約定～受渡区間が重複",StringComparison.Ordinal);}
                        check(exactReason&&!Directory.Exists(absent),"read verified rejects temporal contradiction before accessing nonexistent database");
                    }
                }
                // Pairwise admission does not authorize another primary
                // page, or two spellings of the same receipt, in the whole set.
                foreach(var reverse in new[]{false,true})
                {
                    var two=Two(4,4,5,6,reverse);
                    var receipts=two.Settlements!;
                    var firstReceipt=receipts.Single(f=>f.Row==90);
                    foreach(var separate in new[]{false,true})
                    {
                        var primary=two.Mixed.Rows.Single(r=>r.Row==91);
                        if(separate)primary=primary with {Source="other primary trade document"};
                        var secondReceipt=receipts.Single(f=>f.Row==91) with {LedgerSource=primary.Source};
                        var updated=two with {Mixed=two.Mixed with {Rows=two.Mixed.Rows.Select(r=>r.Row==91?primary:r).ToArray()},
                            Settlements=[firstReceipt,secondReceipt]};
                        check(FxSingleTransferIntake.MissingOrConflictingInputs(updated).Count==0,"two valid receipts retain unchanged reference amounts");
                        foreach(var cite in new[]{primary.Source+"/"+primary.Page,primary.Source+" / P.0"+primary.Page,
                            NativeLedger.Integrated+"／"+primary.Source.ToUpperInvariant()+"／ｐ．"+primary.Page})
                        {
                            var conflict=updated with {Settlements=[firstReceipt with {ConfirmationSource=cite},secondReceipt]};
                            check(Block(conflict,"別の通常取引原本")&&BeforeJournal(conflict,"別の通常取引原本"),
                                "single-transfer multiple-fill precheck blocks a different primary row's page before local journal access");
                        }
                        check(FxSingleTransferIntake.MissingOrConflictingInputs(updated with {Settlements=[firstReceipt with
                            {ConfirmationSource=primary.Source+" / P.18"},secondReceipt]}).Count==0,"different physical receipt page retained");
                    }
                    foreach(var duplicate in new[]{"BUY SETTLEMENT","ｂｕｙ－ｓｅｔｔｌｅｍｅｎｔ","buy/settlement"})
                        check(Block(two with {Settlements=receipts.Select(f=>f.Row==91?f with {ConfirmationSource=duplicate}:f).ToArray()},"根拠箇所が重複"),
                            "duplicate receipt locator detected across selected fills");
                }
                // A nested interval cannot hide a later overlapping row in the diagnostic.
                var long1=Buy() with {TradeDate=Day(4),SettlementDate=Day(7)};
                var short2=Buy() with {Row=91,Page="12",TradeDate=Day(5),SettlementDate=Day(5)};
                var short3=Buy() with {Row=93,Page="13",TradeDate=Day(6),SettlementDate=Day(6)};
                var longFill=fill[0] with {TradeDate=Day(4),SettlementDate=Day(7)};
                var shortFill2=fill[0] with {Row=91,Page="12",TradeDate=Day(5),SettlementDate=Day(5),ConfirmationSource="nested synthetic receipt"};
                var shortFill3=fill[0] with {Row=93,Page="13",TradeDate=Day(6),SettlementDate=Day(6),ConfirmationSource="later synthetic receipt"};
                var nestedEnd=C(7,b.General,O(20,380,4400));
                var nested=intake with {Mixed=Ledger(start,nestedEnd,[short3,long1,short2],"mixed one-transfer original"),
                    Closing=nestedEnd,Settlements=[shortFill3,longFill,shortFill2]};
                check(Block(nested,"91, 93"),"all later rows touching an earlier long settled interval are diagnosed, even after a nested earlier receipt");
                foreach(var datePair in new[]{(1,2),(2,3),(3,4)})
                {
                    var match=fill[0] with {TradeDate=Day(datePair.Item1),SettlementDate=Day(datePair.Item2)};
                    var row=Buy() with {TradeDate=match.TradeDate,SettlementDate=match.SettlementDate};
                    var conflict=intake with {Mixed=single with {Rows=[row]},Settlements=[match]};
                    check(Block(conflict,"移管資料の期間と重複")&&Block(conflict,"90"),
                        "whole transfer window and both endpoints are excluded, not only transfer day");
                }
                var actualDate=fill[0] with {TradeDate=Day(4),SettlementDate=Day(4)};
                check(FxSingleTransferIntake.MissingOrConflictingInputs(intake with {
                    Mixed=single with {Rows=[Buy() with {TradeDate=Day(4),SettlementDate=Day(4)}]},Settlements=[actualDate]}).Count==0,
                    "strictly after transfer end, same-day ordinary settlement is valid in this reference gate");

                check(Block(intake with {Transfer=null},"別保管")&&Block(intake with {Transfer=original with {Original=single}},"別の"),"no source slicing or missing external receipt");
                check(Block(intake with {Settlements=[]},"90")&&Block(intake with {Settlements=[fill[1]]},"92"),"identify missing and extra original settlement rows");
                check(Block(intake with {Settlements=[fill[0],fill[0]]},"重複")&&Block(intake with {Settlements=[fill[0] with {YenTotal=1201}]},"90"),"duplicate or incorrect independent fill");
                foreach(var malformed in new[]{Buy() with {Buy=0m,Sell=4*k},Buy() with {Buy=2*k,Sell=2*k},
                    Buy() with {Buy=decimal.MaxValue,Sell=decimal.MaxValue}})
                    check(Block(intake with {Mixed=single with {Rows=[malformed]}},"90"),"reversed, split or huge source quantity cannot pass the checklist");
                check(Block(intake with {Mixed=single with {Rows=[Buy() with {Kind="配当"}]},
                    Settlements=[fill[0] with {NativeKind="配当"}]},"90"),"matching unsupported kind is not an actual supported purchase");
                check(Block(intake with {Settlements=[fill[0] with {Price=26}]},"90"),"incorrect per-quote-unit independent price");
                var sellClose=C(7,b.General,O(4,40,400));var sellWithoutPrice=Buy() with {Kind="売",Buy=null,Sell=4*k,UnitPrice=null};
                var sellInput=intake with {Mixed=Ledger(start,sellClose,[sellWithoutPrice],"mixed one-transfer original"),
                    Closing=sellClose,Settlements=[fill[0] with {NativeKind="売"}]};
                check(FxSingleTransferIntake.MissingOrConflictingInputs(sellInput).Count==0&&
                    Block(sellInput with {Settlements=[fill[0] with {NativeKind="売",Price=26}]},"90"),
                    "missing printed sale price needs independent exact share/face quote equation, not guessing");
                foreach(var badBalance in new[]{new Opening(decimal.MaxValue,1m,1m),new Opening(-1m,1m,1m),new Opening(2*k,0m,200m)})
                    check(Block(intake with {Closing=oneEnd with {General=badBalance}},"両端"),"malformed cutoff amounts are actionable before local DB or decimal addition");
                check(Block(intake with {FullInventory=[m1,m2]},"1件")&&Block(intake with {FullInventory=[m2]},"移管ID"),"multiple moves and mismatched active ID cannot use this narrow input");
                check(Block(intake with {BothOriginalOwnersAndCustodiansChecked=false},"所有者")&&
                    Block(intake with {AllIndependentSettlementsChecked=false},"通常売買")&&
                    Block(intake with {CompleteIndependentMoveInventoryChecked=false},"全件表"),"three separate confirmations required");
                check(Block(intake with {Transfer=original with {ExternalPin="01:"+left.PinnedHead.Digest}},"固定版")&&
                    Block(intake with {Transfer=original with {ExternalTransferId=Guid.Empty.ToString("D")}},"有効移管ID"),"strict out-of-band receipt");
                check(Block(intake with {Mixed=single with {Holdings=[single.Holdings[0],single.Holdings[1] with {OriginalQuantity="裸の数値"}]}},"額面"),
                    "bad raw quantity label fails before opening a DB");
                if(OperatingSystem.IsWindows())
                {
                    var oneView=FxSingleTransferIntake.ReadVerified(left.Store,intake);
                    check(oneView.General.ForeignBasis=="20 USD"&&oneView.General.YenBasis=="200 円"&&
                        oneView.Specific.ForeignBasis=="180 USD"&&oneView.Specific.YenBasis=="2,000 円","one verified transfer plus ordinary buy by the other account");
                    reject(()=>FxSingleTransferIntake.ReadVerified(right.Store,intake),"other journal cannot supply the same head");
                    var altered=original with {ExternalPin="1:"+new string('0',64)};
                    reject(()=>FxSingleTransferIntake.ReadVerified(left.Store,intake with {Transfer=altered}),"syntactically valid unverified pin never becomes current head");
                }
                var checkCancelled=FxMultipleTransferIntakeTests.Run(check,reject,dir.FullName,left,right,m1,m2,
                    new(scope,name,start.Cut.Date,end.Cut.Date,native,terms,start,end,fill,[],[],true,true,true),view);
                var receipt=right.Store.AppendFxReview(owner,code,rs,new(Guid.NewGuid(),right.ActiveId,right.PinnedHead,FxReviewChange.Cancel,null,"synthetic cancel"),true,true);
                checkCancelled(receipt.Current);
                reject(()=>Go(),"old head rejected after cancel");
                reject(()=>View(),"read-only presentation must re-read and refuse a cancelled receipt");
                reject(()=>Go(zs:[left,right with {PinnedHead=receipt.Current}]),"cancelled transfer not counted against new head");
            }
            finally{Directory.Delete(dir.FullName,true);}
        }
    }
}
