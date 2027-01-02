using Mmf.Core;

// Reuses existing independently registered synthetic share/bond fixtures. No user files.
internal static class FxMultipleTransferIntakeTests
{
    public static Action<FxReviewCursor> Run(Action<bool,string> check,Action<Action,string> reject,string dir,
        FxRegisteredSlice left,FxRegisteredSlice right,FxObservedMove m1,FxObservedMove m2,FxMultiplePeriodInputs scaffold,
        FxMixedPeriodPreview existingView)
    {
        static FxSelectedMoveJournal Source(FxRegisteredSlice z)=>new(z.Store,new(z.TransferOriginal,z.Header,z.Before,z.After,
            z.PinnedHead.Revision.ToString(System.Globalization.CultureInfo.InvariantCulture)+":"+z.PinnedHead.Digest,z.ActiveId.ToString("D")),true);
        var a=Source(left);var b=Source(right);var x=scaffold with {Journals=[b,a],Inventory=[m1,m2]};
        var accepted=true;
        try{FxMultipleTransferIntake.CheckSelectedInputs(x);}
        catch(InvalidDataException){accepted=false;}
        check(accepted,"two selected originals with reverse input order, external receipts and full independent inventory");
        // A locator for the same ordinary source page, rather than independent
        // settlement evidence, must fail this input-only entry before opening DBs.
        var own=x.Mixed.Rows.Single(r=>r.Row==x.Settlements[0].Row);
        var folio=own.Page;var source=own.Source;
        foreach(var d in new[]{source,NativeLedger.Integrated+" / "+source})
        foreach(var alias in new[]{d+"/"+folio,d+" / 0"+folio,d+" / p."+folio,d+" / p0"+folio,d+" / p."+folio+" / row "+own.Row})
        {
            var altered=x with {Settlements=[x.Settlements[0] with {ConfirmationSource=alias},..x.Settlements.Skip(1)]};
            reject(()=>FxMultipleTransferIntake.CheckSelectedInputs(altered),"same physical page cannot satisfy independent input receipt");
        }
        foreach(var alias in new[]{source+" / p.18",source+"-independent / p."+folio})
        {
            FxMultipleTransferIntake.CheckSelectedInputs(x with {Settlements=[x.Settlements[0] with {ConfirmationSource=alias},..x.Settlements.Skip(1)]});
            check(true,"different physical page/document still satisfies input check");
        }
        FxMultipleTransferIntake.CheckSelectedInputs(x with {Mixed=x.Mixed with {Rows=x.Mixed.Rows.Reverse().ToArray()},
            Settlements=x.Settlements.Reverse().ToArray()});
        check(true,"chronological precheck sorts original matched dates, not input array order");
        // Cross-row receipts are not independent evidence, even though each
        // fill itself exactly matches its own primary row and both currencies.
        var other=x.Mixed.Rows.Single(r=>r.Row==x.Settlements[1].Row);
        var absentPopulation=Path.Combine(dir,"unopened-receipt-population");
        foreach(var separate in new[]{false,true})
        {
            var primary=separate?other with {Source="other primary trade document"}:other;
            var changed=x with {Mixed=x.Mixed with {Rows=x.Mixed.Rows.Select(r=>r.Row==primary.Row?primary:r).ToArray()},
                Settlements=[x.Settlements[0],x.Settlements[1] with {LedgerSource=primary.Source}]};
            FxMultipleTransferIntake.CheckSelectedInputs(changed);
            foreach(var cite in new[]{primary.Source+"/"+primary.Page,primary.Source+" / P.0"+primary.Page,
                NativeLedger.Integrated+"／"+primary.Source.ToUpperInvariant()+"／ｐ．"+primary.Page})
            {
                var contradiction=changed with {Settlements=[changed.Settlements[0] with {ConfirmationSource=cite},changed.Settlements[1]],
                    Journals=[a with {Store=new WorkStore(Path.Combine(absentPopulation,"A.db"))},
                        b with {Store=new WorkStore(Path.Combine(absentPopulation,"B.db"))}]};
                bool held=false;
                try{_=FxMultipleTransferIntake.ReadVerified(contradiction);}
                catch(InvalidDataException ex){held=ex.Message.Contains("別の通常取引原本",StringComparison.Ordinal);}
                check(held&&!Directory.Exists(absentPopulation),"multi-row primary page conflict blocks before local journal access");
            }
            FxMultipleTransferIntake.CheckSelectedInputs(changed with {Settlements=[changed.Settlements[0] with
                {ConfirmationSource=primary.Source+" / P.18"},changed.Settlements[1]]});
        }
        foreach(var duplicate in new[]{"BUY SETTLEMENT","ｂｕｙ－ｓｅｔｔｌｅｍｅｎｔ","buy/settlement"})
            reject(()=>FxMultipleTransferIntake.CheckSelectedInputs(x with {Settlements=[x.Settlements[0],x.Settlements[1] with
                {ConfirmationSource=duplicate}]}),"duplicate independent receipt locator normalized across all selected rows");
        var first=x.Settlements[0] with {SettlementDate=b.Transfer.Before.Cut.Date};
        var changedRows=x.Mixed.Rows.Select(row=>row.Row==first.Row?row with {SettlementDate=first.SettlementDate}:row).Reverse().ToArray();
        var tooClose=x with {Mixed=x.Mixed with {Rows=changedRows},Settlements=[x.Settlements[1],first]};
        bool specificReason=false;
        try{FxMultipleTransferIntake.CheckSelectedInputs(tooClose);}
        catch(InvalidDataException ex){specificReason=ex.Message.Contains("移管資料の期間と重複",StringComparison.Ordinal)&&
            ex.Message.Contains(first.Row.ToString(System.Globalization.CultureInfo.InvariantCulture),StringComparison.Ordinal);}
        check(specificReason,"multiple transfer input rejects settlement touching the next transfer window");
        var noReadDir=Path.Combine(dir,"unopened-overlap");
        var noRead=tooClose with {Journals=[a with {Store=new WorkStore(Path.Combine(noReadDir,"A.db"))},
            b with {Store=new WorkStore(Path.Combine(noReadDir,"B.db"))}]};
        bool early=false;
        try{_=FxMultipleTransferIntake.ReadVerified(noRead);}
        catch(InvalidDataException ex){early=ex.Message.Contains("移管資料の期間と重複",StringComparison.Ordinal);}
        check(early&&!Directory.Exists(noReadDir),"multiple reference precheck rejects before trying to lock a missing database");

        void Bad(FxMultiplePeriodInputs bad,string why)=>reject(()=>FxMultipleTransferIntake.CheckSelectedInputs(bad),why);
        Bad(x with {Journals=[a]},"no silent fallback from multiple to one");
        // These contradictions must fail without opening/detecting a DB (also on Linux).
        Bad(x with {Journals=[a,b with {Store=a.Store}]},"one store selected for two distinct active IDs");
        Bad(x with {Journals=[a,b with {Store=new WorkStore(Path.Combine(dir,".","first.db"))}]},"separate object, same normalized path");
        Bad(x with {Journals=[a,b with {Store=new WorkStore(Path.Combine(dir,"FIRST.DB"))}]},"Windows case alias cannot be a second journal");
        Bad(x with {Journals=[a,b with {Transfer=b.Transfer with {ExternalPin=a.Transfer.ExternalPin}}]},"same external journal head with different active IDs");
        var nested=new WorkStore(Path.Combine(dir,"not-an-opened-journal","first.db"));
        FxMultipleTransferIntake.CheckSelectedInputs(x with {Journals=[a,b with {Store=nested}]});
        check(!Directory.Exists(Path.Combine(dir,"not-an-opened-journal")),"different directories can share a basename; input validation never creates/open DBs");
        Bad(x with {Inventory=[m1]},"incomplete independent move list");
        Bad(x with {Journals=[a,a]},"same selected receipt repeated");
        Bad(x with {Inventory=[m1,m1]},"duplicate independent ID");
        Bad(x with {Journals=[a,b with {OriginalOwnerAndCustodianChecked=false}]},"each move owner and custodian independently checked");
        Bad(x with {IndependentSettlementsChecked=false},"unverified settlement list");
        Bad(x with {CompleteIndependentInventoryChecked=false},"unverified whole-period inventory");
        Bad(x with {MixedOwnerAndCustodianChecked=false},"unverified complete ordinary original");
        Bad(x with {Inventory=[m1,m2 with {Date=a.Transfer.Before.Cut.Date}]},"move date outside its own independent proof interval");
        Bad(x with {Journals=[a,b with {Transfer=b.Transfer with {ExternalPin="1:abc"}}]},"invalid external receipt");
        Bad(x with {Journals=[a,b with {Transfer=b.Transfer with {ExternalTransferId=a.Transfer.ExternalTransferId}}]},"wrong original active ID");
        Bad(x with {Journals=[a,b with {Transfer=b.Transfer with {Original=x.Mixed}}]},"never split the mixed ledger to manufacture a transfer");
        Bad(x with {Product=x.Product with {TransferHeader=b.Transfer.Header}},"initial product header cannot silently change");
        Bad(x with {Settlements=[x.Settlements[0],x.Settlements[0]]},"duplicate settlement row");
        Bad(x with {Settlements=[x.Settlements[0],x.Settlements[1] with {ForeignTotal=x.Settlements[1].ForeignTotal+1m}]},"sale principal drift");
        Bad(x with {Inventory=[m1,m2 with {Scope=m2.Scope with {Currency="EUR"}}]},"wrong currency scope");
        if(OperatingSystem.IsWindows())
        {
            var view=FxMultipleTransferIntake.ReadVerified(x);
            check(view.General.Quantity==existingView.General.Quantity&&view.Specific.Quantity==existingView.Specific.Quantity&&
                view.General.ForeignBasis==existingView.General.ForeignBasis&&view.General.YenBasis==existingView.General.YenBasis&&
                view.Specific.ForeignBasis==existingView.Specific.ForeignBasis&&view.Specific.YenBasis==existingView.Specific.YenBasis&&
                view.General.YenPerSingleUnit==existingView.General.YenPerSingleUnit&&view.Specific.YenPerSingleUnit==existingView.Specific.YenPerSingleUnit&&
                view.Status==FxMixedPeriodPreview.Notice,"two pinned journals, partial sale and both account-specific reference unit costs");
            reject(()=>FxMultipleTransferIntake.ReadVerified(x with {Journals=[a,b with {Store=a.Store}]}),"same database cannot stand in for another receipt");
            reject(()=>FxMultipleTransferIntake.ReadVerified(x with {Inventory=[m1,m2 with {YenCarry=m2.YenCarry+1m}]}),"receipt syntax alone never validates carried yen");
            using(var otherWriter=new FileStream(Path.Combine(dir,"second.db"),FileMode.Open,FileAccess.ReadWrite,FileShare.ReadWrite))
                reject(()=>FxMultipleTransferIntake.ReadVerified(x),"prior writable handle on second DB prevents a mixed read");
            using(var firstReleased=new FileStream(Path.Combine(dir,"first.db"),FileMode.Open,FileAccess.ReadWrite,FileShare.ReadWrite))
                check(firstReleased.CanWrite,"failure on the second original releases the first read guard");
        }
        else reject(()=>FxMultipleTransferIntake.ReadVerified(x),"multi-journal locking must not be simulated as a qualified Windows run");
        return current=>{
            if(!OperatingSystem.IsWindows())return;
            reject(()=>FxMultipleTransferIntake.ReadVerified(x),"cancellation invalidates externally pinned older head");
            var pin=current.Revision.ToString(System.Globalization.CultureInfo.InvariantCulture)+":"+current.Digest;
            reject(()=>FxMultipleTransferIntake.ReadVerified(x with {Journals=[a,b with {Transfer=b.Transfer with {ExternalPin=pin}}]}),
                "fresh receipt with no active transfer cannot validate a cancelled transfer");
        };
    }
}
