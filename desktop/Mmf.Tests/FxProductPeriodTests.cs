using Mmf.Core;

// Fictional source records. Tests only reference bookkeeping; they do not exercise filing.
internal static class FxProductPeriodTests
{
    public static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
        FxProductSaleAllocationFixture.Run(check);
        FxMixedProductPeriodTests.Run(check,reject);
        foreach(bool bond in new[]{false,true})
        {
            var unit=bond?ManualForeignQuantityUnit.BondFaceCurrencyUnits:ManualForeignQuantityUnit.EquityShares;
            decimal k=bond?100m:1m;string name=bond?"SYN documented note":"SYN documented stock";
            const string code="SYN-X",owner="SYN-owner",bank="SYN-bank";var scope=new ManualFxReferenceScope(owner,code,"USD",bank,unit);
            DateOnly D(int i)=>new DateOnly(2025,12,21).AddDays(i);
            DocumentedFxLedgerHeader Header(int i,int j,string evidence)=>new(scope,name,D(i),D(j),"synthetic holdings",D(i).DayNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                "synthetic holdings",D(j).DayNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),evidence,true);
            var terms=new DocumentedFxProduct(scope,name,"independent product terms",k,true,Header(0,8,"prior account header"),Header(8,20,"next account header"));
            Opening O(decimal q,decimal f,decimal y)=>new(q*k,f,y);
            ManualFxReferenceCut Cut(int i,Opening g,Opening s)=>new(scope,new(D(i),g.Quantity,s.Quantity,"quantity cut "+i),g,s,"general cost "+i,"specific cost "+i);
            var cuts=new[]{Cut(0,O(0,0,0),O(100,1000,120000)),Cut(4,O(20,200,24000),O(80,800,96000)),
                Cut(8,O(40,400,48000),O(60,600,72000))};
            var close=Cut(20,bond?O(30,300,36000):O(40,420,54000),O(70,800,102000));
            NativePreview Period(ManualFxReferenceCut[] obs,NativeTrade[] rows)
            {
                decimal Q(ManualFxReferenceCut c)=>c.General.Quantity+c.Specific.Quantity;
                return new([new(code,name,"fixture",rows.Length,Q(obs[0]),Q(obs[^1]))],rows,
                    obs.Select((x,i)=>new NativeHolding(x.Cut.Date,code,name,Q(x),bond?FormattableString.Invariant($"額面 USD {Q(x)}"):FormattableString.Invariant($"{Q(x)} 株"),name,"","synthetic holdings",x.Cut.Date.DayNumber.ToString(System.Globalization.CultureInfo.InvariantCulture))).ToArray())
                    {CheckComplete=true,Checks=obs.Skip(1).Select((x,i)=>new NativeCheck(x.Cut.Date,code,Q(obs[i]),Q(x)-Q(obs[i]),Q(x),Q(obs[i]),Q(x)-Q(obs[i]),Q(x))).ToArray()};
            }
            var prior=Period(cuts,[]);ManualTransferEvidence Ev(int i)
            {
                var l=cuts[i];var r=cuts[i+1];var date=l.Cut.Date.AddDays(2);const ManualForeignCostOrigin origin=ManualForeignCostOrigin.DirectDocumentedAcquisitionCost;
                ManualForeignSideProof Side(decimal left,decimal right)=>new(left,right,origin,unit){CustodianKey=bank};
                return new(l.Cut,r.Cut,new("debit "+i,owner,code,"USD",Account.Specific,date,l.Specific.Quantity,r.Specific.Quantity,l.Specific.YenCost,r.Specific.YenCost)
                    {ForeignProof=Side(l.Specific.ForeignCost,r.Specific.ForeignCost)},
                    new("credit "+i,owner,code,"USD",Account.General,date,l.General.Quantity,r.General.Quantity,l.General.YenCost,r.General.YenCost)
                    {ForeignProof=Side(l.General.ForeignCost,r.General.ForeignCost)},new("basis "+i,owner,code,"USD",Account.Specific,Account.General,date,20*k,24000)
                    {ForeignProof=new(200,origin,unit){CustodianKey=bank,ContinuitySource="historical source "+i,NoFeesOrAdjustments=true,TaxableInternalTransfer=true,HistoricalCarryConfirmed=true}});
            }
            var rows=new List<NativeTrade>();var fills=new List<DocumentedFxFill>();
            void Add(int i,int day,string account,string kind,decimal quantity,decimal price,decimal foreign,decimal yen)
            {
                bool sell=kind=="売";var q=quantity*k;
                rows.Add(new(code,name,account,"USD",D(day),D(day+1),kind,sell?null:q,sell?null:price,sell?q:null,foreign,yen,"","","row-source","p9",i));
                fills.Add(new(i,"row-source","p9",D(day),D(day+1),account,kind,q,price,foreign,yen,"separate confirmation "+i,true,true,scope,name));
            }
            Add(101,9,"特定口座","買付",10,20,200,30000);
            Add(102,12,"一般口座","売",10,13,130,16000);
            if(!bond)Add(103,15,"一般口座","累投",10,12,120,18000);
            var ordinary=Period([cuts[^1],close],rows.ToArray());var doc=fills.ToArray();
            var dir=Directory.CreateTempSubdirectory("MMF-product-ref-");var file=Path.Combine(dir.FullName,"fictional.sqlite");
            try
            {
                var store=new WorkStore(file);_=store.List();var id1=Guid.NewGuid();var id2=Guid.NewGuid();
                FxReviewCursor Put(FxReviewCursor head,Guid id,FxReviewChange op,ManualTransferEvidence? e)=>
                    store.AppendFxReview(owner,code,prior,new(Guid.NewGuid(),id,head,op,e,"fictional review"),true,true).Current;
                var h1=Put(FxReviewCursor.Empty,id1,FxReviewChange.Register,Ev(0));var h2=Put(h1,id2,FxReviewChange.Register,Ev(1));
                FxProductPeriodReference Go(DocumentedFxProduct? contract=null,DocumentedFxFill[]? proof=null,NativePreview? ledger=null,
                    ManualFxReferenceCut? last=null,FxReviewCursor? head=null)=>
                    FxProductPeriodReplay.Replay(store,prior,scope,head??h2,cuts,contract??terms,ledger??ordinary,cuts[^1],last??close,proof??doc,true);
                var ok=Go();check(ok.General==close.General&&ok.Specific==close.Specific&&ok.Unit==unit&&ok.Head==h2&&ok.ConfirmedTransfers==2&&
                    ok.OrdinaryRows==doc.Length&&ok.Through.Year==2026,"account-specific three-axis cross-calendar reference: "+name);
                // A new cutoff date cannot reuse the same physical folio across two
                // periods. Only source locators and the matching header change here;
                // the active transfers, both currencies and all row balances stay intact.
                {
                    FxProductPeriodReference WithLast(string source,string page)
                    {
                        var changed=ordinary with {Holdings=[ordinary.Holdings[0],ordinary.Holdings[1] with {Source=source,Page=page}]};
                        return Go(contract:terms with {OrdinaryHeader=terms.OrdinaryHeader with {LastSource=source,LastPage=page}},ledger:changed);
                    }
                    const string reason="基準日ごとに異なる原本資料・正の数値頁が必要です。表記だけ異なる同一頁は使用できません。";
                    foreach(var observed in prior.Holdings)
                    foreach(var alias in new[]{"0"+observed.Page,"p"+observed.Page,"P.0"+observed.Page,"ｐ．００"+observed.Page,"P.  "+observed.Page})
                    {
                        bool held=false;try{_=WithLast(observed.Source,alias);}
                        catch(InvalidDataException ex) when(ex.Message==reason){held=true;}
                        check(held,"sequential physical cutoff: alias of prior or shared page cannot evidence a later date");
                    }
                    foreach(var unknown in new[]{"0","P.000","表紙","10/20","1a","⑫","¹²","P.⓪⑨",new string('0',32)+"1"})
                    {
                        bool held=false;try{_=WithLast("different fixture document",unknown);}
                        catch(InvalidDataException ex) when(ex.Message==reason){held=true;}
                        check(held,"unreadable or zero physical folio cannot establish independent dated evidence");
                    }
                    check(WithLast("different fixture document","P.0"+prior.Holdings[0].Page)==ok,"same folio number on a distinct document is preserved");
                    check(WithLast(prior.Holdings[0].Source,"p.099999")==ok,"different physical folio in the same document preserves balances");
                }
                FxSequentialConfirmationPageTests.Run(prior,ordinary,doc,proof=>Go(proof:proof),ok,check);
                // Same physical receipt page cannot double as the independent
                // product terms or identity proof solely via a folio alias.
                {
                    const string source="fiction separate cross-role document";
                    const string reason="異なる役割の証跡に同じ原本資料・数値頁は使えません。";
                    DocumentedFxFill[] Bind(string receipt)=>doc.Select((x,i)=>i==0?x with {ConfirmationSource=receipt}:x).ToArray();
                    foreach(var pair in new[]{("p9","P.009"),("9","p.09"),("Ｐ．９","0009"),("12","p00012")})
                    foreach(bool header in new[]{false,true})
                    {
                        var role=source+" / "+pair.Item1;var receipt=source.ToUpperInvariant()+"／"+pair.Item2;
                        var contract=header?terms with {OrdinaryHeader=terms.OrdinaryHeader with {IdentitySource=role}}:
                            terms with {TermsSource=role};
                        bool held=false;
                        try{_=Go(contract:contract,proof:Bind(receipt));}
                        catch(InvalidDataException e) when(e.Message==reason){held=true;}
                        check(held,"independent sequential roles cannot recycle a numerically identical page");
                    }
                    foreach(var pair in new[]{(source+" / p9",source+" / p.10"),
                        (source+" / p9",source+"-other / p.9"),
                        (source+" / p9 / row 1",source+" / p.9 / row 2"),
                        ("fiction separate terms quote","fiction separate receipt quote")})
                        check(Go(contract:terms with {TermsSource=pair.Item1},proof:Bind(pair.Item2))==ok,
                            "different physical pages, documents and separately identified rows remain usable");
                }
                // Bind the first receipt to the last row's primary page in a different
                // document: changing only the citation must invalidate a cross-currency
                // reference despite unchanged USD/JPY/share/face balances.
                {
                    var lastDoc="separate-primary-statement";
                    var ss=ordinary with {Rows=ordinary.Rows.Select((r,i)=>i==doc.Length-1?r with {Source=lastDoc,Page="p9"}:r).ToArray()};
                    var ff=doc.Select((f,i)=>i==doc.Length-1?f with {LedgerSource=lastDoc,Page="p9"}:f).ToArray();
                    check(Go(ledger:ss,proof:ff)==ok,"separate primary document keeps all balances and revision");
                    FxProductPeriodReference With(string cite)=>Go(ledger:ss,proof:[ff[0] with {ConfirmationSource=cite},..ff.Skip(1)]);
                    foreach(var d in new[]{"row-source",lastDoc})
                    {
                        foreach(var cite in new[]{d+" / 9",d+"/P.009",NativeLedger.Integrated+"／"+d.ToUpperInvariant()+"／ｐ９",
                            d+" / p.9 / row 101",d+" / folio unknown"})
                        {
                            bool held=false;
                            try{_=With(cite);}
                            catch(InvalidDataException ex) when(ex.Message.StartsWith("約定確認票が取引原本",StringComparison.Ordinal)){held=true;}
                            check(held,"receipt cannot reuse a selected ordinary trade page or an ambiguous folio");
                        }
                        foreach(var cite in new[]{d+" / p.10",d+"-independent / p.9"})
                            check(With(cite)==ok,"identifiable different page/document preserves reference balances");
                    }
                }
                reject(()=>Go(contract:terms with {QuantityPerQuote=bond?1:100}),"foreign face/share quantity unit mismatch");
                foreach(var alt in new[]{"999 枚","2口","ABC","",bond?"額面 EUR 10000":"1.1 株","10,,000 株"})
                    reject(()=>Go(ledger:ordinary with {Holdings=[ordinary.Holdings[0] with {OriginalQuantity=alt},ordinary.Holdings[1]]}),"raw unit/quantity cannot contradict normalized row");
                reject(()=>Go(ledger:ordinary with {Holdings=[ordinary.Holdings[0] with {OriginalName="another security"},ordinary.Holdings[1]]}),"original name differs");
                reject(()=>FxProductPeriodReplay.Replay(store,prior with {Holdings=prior.Holdings.Select((x,j)=>j==1?x with {OriginalQuantity="999 枚"}:x).ToArray()},scope,h2,cuts,terms,ordinary,cuts[^1],close,doc,true),"transfer original quantity differs");
                foreach(var text in new[]{"200."+new string('0',40)+"1","200.0000000000001","200.","+200"," 200","200 ","2e2","200\u0000"," "})
                    reject(()=>Go(ledger:ordinary with {Rows=[rows[0] with {OriginalAmount=text},..rows.Skip(1)]}),"source amount text not exactly representable in the admitted domain");
                check(Go(ledger:ordinary with {Rows=[rows[0] with {OriginalAmount="200.000000000000"},..rows.Skip(1)]}).General==ok.General,"canonical source amount at maximum accepted precision");
                reject(()=>Go(contract:terms with {ProductAndUnitsChecked=false}),"missing product terms");
                reject(()=>Go(contract:terms with {TermsSource="ＣＲＥＤＩＴ ０"}),"reuse of prior transfer leg");
                reject(()=>Go(head:h1),"stale head");
                foreach(var wrong in new[]{scope with {OwnerKey="other owner"},scope with {CustodianKey="other bank"},scope with {Code="other code"},
                    scope with {Currency="EUR"},scope with {Unit=bond?ManualForeignQuantityUnit.EquityShares:ManualForeignQuantityUnit.BondFaceCurrencyUnits}})
                {
                    reject(()=>Go(proof:[doc[0] with {ConfirmationScope=wrong},..doc.Skip(1)]),"confirmation from different owner, bank, product, currency or quantity unit");
                    reject(()=>Go(contract:terms with {OrdinaryHeader=terms.OrdinaryHeader with {SourceScope=wrong}}),"independent original header scope mismatch");
                    reject(()=>Go(contract:terms with {TransferHeader=terms.TransferHeader with {SourceScope=wrong}}),"transfer-period original header scope mismatch");
                }
                reject(()=>Go(proof:[doc[0] with {ConfirmationSecurityName="different name"},..doc.Skip(1)]),"trade confirmation name mismatch");
                reject(()=>Go(contract:terms with {OrdinaryHeader=terms.OrdinaryHeader with {FirstPage="unbound"}}),"account header refers to another statement period");
                reject(()=>Go(proof:doc.Skip(1).ToArray()),"missing row coverage");
                reject(()=>Go(proof:[doc[0] with {ConfirmationSource="row-source / p.p9 / row 101"},..doc.Skip(1)]),"same original ledger row");
                reject(()=>Go(proof:[doc[0] with {Price=doc[0].Price+1},..doc.Skip(1)]),"contradictory price");
                reject(()=>Go(proof:[doc[0] with {YenTotal=doc[0].YenTotal+1},..doc.Skip(1)]),"unsupported yen settlement");
                reject(()=>Go(proof:[doc[0] with {PrincipalOnlyAndZeroFeesTaxesInterest=false},..doc.Skip(1)]),"unknown fees/interest");
                reject(()=>Go(proof:[doc[0] with {IsActualSecurityPurchaseOrSale=false},..doc.Skip(1)]),"cash income is not a security purchase");
                reject(()=>Go(proof:[doc[0] with {SettlementDate=D(14)},..doc.Skip(1)]),"unbound settlement date");
                reject(()=>Go(last:close with {General=close.General with {YenCost=close.General.YenCost+1},
                    Specific=close.Specific with {YenCost=close.Specific.YenCost-1}}),"preserved totals cannot hide wrong account yen");
                reject(()=>Go(last:close with {General=close.General with {ForeignCost=close.General.ForeignCost+1},
                    Specific=close.Specific with {ForeignCost=close.Specific.ForeignCost-1}}),"preserved totals cannot hide wrong account forex");
                reject(()=>ManualFxReferenceReplay.ReplayCurrent(store,prior,scope,h2,cuts,true),"legacy MMF method remains closed");
                var corrected=Ev(1);corrected=corrected with {Basis=corrected.Basis with {Source="corrected documentary locator"}};
                var h3=Put(h2,id2,FxReviewChange.Correct,corrected);
                reject(()=>Go(head:h2),"superseded report after correction with equal amounts");
                check(Go(head:h3).General==ok.General,"recalculated corrected head (not a second transfer)");
                var h4=Put(h3,id2,FxReviewChange.Cancel,null);
                reject(()=>Go(head:h4),"cancellation no longer accounts for original transfers");
            }
            finally{if(File.Exists(file))File.Delete(file);dir.Delete();}
        }
    }
}
