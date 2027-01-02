namespace Mmf.Core;

// Opt-in reference input for a complete mixed ledger and independently selected transfer journals.
// Each source has its own explicit receipt and original. Never split the mixed ledger or use
// the DB to discover/choose a receipt. Neither tax adoption nor any persistence is exposed here.
public sealed record FxSelectedMoveJournal(WorkStore Store,FxSingleTransferOriginal Transfer,bool OriginalOwnerAndCustodianChecked);
public sealed record FxMultiplePeriodInputs(ManualFxReferenceScope Selection,string SelectedName,DateOnly From,DateOnly Through,
    NativePreview Mixed,DocumentedFxProduct Product,ManualFxReferenceCut Opening,ManualFxReferenceCut Closing,
    IReadOnlyList<DocumentedFxFill> Settlements,IReadOnlyList<FxSelectedMoveJournal> Journals,IReadOnlyList<FxObservedMove> Inventory,
    bool MixedOwnerAndCustodianChecked,bool IndependentSettlementsChecked,bool CompleteIndependentInventoryChecked);

public static class FxMultipleTransferIntake
{
    static void Need(bool condition,string reason){if(!condition)throw new InvalidDataException(reason);}
    // NativeCheck.Matches evaluates decimal arithmetic; an untrusted
    // overflowing check is a failed source observation, not a usable result.
    internal static bool AllChecksMatch(IReadOnlyList<NativeCheck> checks)
    {
        try{return checks.All(x=>x!=null&&x.Matches);}
        catch(OverflowException){return false;}
    }
    internal static NativePreview Freeze(NativePreview p)
    {
        Need(p?.Securities!=null&&p.Rows!=null&&p.Holdings!=null&&p.Checks!=null&&p.CheckIssues!=null,"原本の全項目が必要です。");
        var result=p! with {Securities=p.Securities.ToArray(),Rows=p.Rows.ToArray(),Holdings=p.Holdings.ToArray(),
            Checks=p.Checks.ToArray(),CheckIssues=p.CheckIssues.ToArray()};
        Need(result.Rows.All(x=>x!=null)&&result.Holdings.All(x=>x!=null)&&result.Securities.All(x=>x!=null)&&
            result.CheckComplete&&result.CheckIssues.Count==0&&AllChecksMatch(result.Checks),
            "原本の数量照合が未完了です。");
        return result;
    }
    static (FxMultiplePeriodInputs Input,FxRegisteredSlice[] Slices) Prepare(FxMultiplePeriodInputs x)
    {
        Need(x?.Selection!=null&&x.Product!=null&&x.MixedOwnerAndCustodianChecked&&x.IndependentSettlementsChecked&&
            x.CompleteIndependentInventoryChecked,"所有者・金融機関、独立した全件表及び売買確認票の照合が必要です。");
        var s=x!.Selection;
        Need(x.Product.Scope==s&&x.Product.SecurityName==x.SelectedName&&x.Opening?.Scope==s&&x.Closing?.Scope==s&&
            FxProductPeriodReplay.SingleEntryCutMatches(x.Opening)&&FxProductPeriodReplay.SingleEntryCutMatches(x.Closing)&&
            x.From==x.Opening!.Cut.Date&&x.Through==x.Closing!.Cut.Date&&x.From<x.Through,"開始・終了の両口座の根拠資料が一致しません。");
        Need(x.Journals is {Count:>=2 and <=64}&&x.Inventory!=null&&x.Inventory.Count==x.Journals.Count&&
            x.Settlements is {Count:>=1 and <=4096},"この受付は独立した2～64件の移管と1～4096行の通常取引に限定します。");
        var journals=x.Journals.ToArray();var inventory=x.Inventory.ToArray();var fills=x.Settlements.ToArray();
        Need(journals.Length is >=2 and <=64&&inventory.Length==journals.Length&&fills.Length is >=1 and <=4096&&
            inventory.All(y=>y!=null&&y.Scope==s&&y.SecurityName==x.SelectedName&&y.ActiveId!=Guid.Empty&&
            !string.IsNullOrWhiteSpace(y.InventorySource))&&inventory.Select(y=>y.ActiveId).Distinct().Count()==inventory.Length&&
            fills.All(y=>y!=null&&y.ConfirmationScope==s&&y.ConfirmationSecurityName==x.SelectedName)&&
            fills.Select(y=>y.Row).Distinct().Count()==fills.Length,"次元又は資料の一致しない移管・約定があります。");
        var mixed=Freeze(x.Mixed);var nativeRows=mixed.Rows.Where(y=>y.Code==s.Code).Take(4097).ToArray();
        var sec=mixed.Securities.Where(y=>y.Code==s.Code).Take(2).ToArray();
        Need(sec.Length==1&&sec[0].Name==x.SelectedName&&sec[0].TradeCount==nativeRows.Length&&nativeRows.Length==fills.Length&&
            nativeRows.Select(y=>y.Row).Distinct().Count()==nativeRows.Length,"混在原本の銘柄・行または取引件数が一致しません。");
        FxProductPeriodReplay.CheckTerms(x.Product,s,x.SelectedName);
        FxProductPeriodReplay.CheckHeader(mixed,s,x.SelectedName,x.Product.OrdinaryHeader);
        FxProductPeriodReplay.CheckOriginalCutoffs(mixed,x.Product,s,[x.Opening,x.Closing]);
        var byRow=fills.ToDictionary(y=>y.Row);
        foreach(var r in nativeRows)Need(byRow.TryGetValue(r.Row,out var fill)&&
            FxProductPeriodReplay.SingleEntryFillMatches(r,fill,s,x.Product,x.From,x.Through),"原本の取引行と独立した確認票が一致しません。");
        FxProductPeriodReplay.CheckEntryConfirmationPopulation(nativeRows,fills);
        var moves=inventory.ToDictionary(y=>y.ActiveId);var slices=new List<FxRegisteredSlice>();
        // This entry is the independent-file variant. One v1 head binds one full ledger per
        // owner/code, not one raw original per active ID. Reject a known duplicate before I/O.
        // Case aliases are rejected conservatively for the Windows-only verified read; distinct
        // text is not proof of distinct OS file IDs. The pinned DB/active-ID checks still apply.
        var paths=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var heads=new HashSet<FxReviewCursor>();
        foreach(var j in journals)
        {
            Need(j?.Store!=null&&j.Transfer!=null&&j.OriginalOwnerAndCustodianChecked,"各移管の保存先と別原本の所有者・金融機関を指定してください。");
            Need(j!.Store.ReserveIndependentFxJournalPath(paths),"移管ごとに別の既存DBを選んでください。同じDBの複数移管はこの受付の対象外です。");
            var t=j.Transfer;
            Need(t.Original!=null&&!ReferenceEquals(t.Original,x.Mixed)&&t.Header?.SourceScope==s&&t.Header.OriginalSecurityName==x.SelectedName&&
                t.Before?.Scope==s&&t.After?.Scope==s&&FxProductPeriodReplay.SingleEntryCutMatches(t.Before)&&
                FxProductPeriodReplay.SingleEntryCutMatches(t.After),"独立した移管前後の原本・両口座の根拠資料が必要です。");
            Need(FxSingleTransferIntake.Receipt(t,out var head,out var id)&&heads.Add(head!)&&moves.Remove(id,out var movement)&&
                movement.Date>t.Before!.Cut.Date&&movement.Date<=t.After!.Cut.Date,"外部受領票が重複しているか、全件表のID・日付が一致しません。");
            var original=Freeze(t.Original);
            Need(!original.Rows.Any(y=>y.Code==s.Code),"移管原本に対象銘柄の通常取引があります。");
            FxProductPeriodReplay.CheckHeader(original,s,x.SelectedName,t.Header!);
            FxProductPeriodReplay.CheckOriginalCutoffs(original,x.Product,s,[t.Before!,t.After!]);
            slices.Add(new(j.Store,original,t.Header!,t.Before!,t.After!,head!,id));
        }
        var ordered=slices.OrderBy(z=>z.Before.Cut.Date).ToArray();var last=x.From;
        Need(moves.Count==0&&x.Product.TransferHeader==ordered[0].Header,"最初の移管原本の見出し又は独立した全件表が一致しません。");
        foreach(var z in ordered)
        {
            Need(last<z.Before.Cut.Date&&z.Before.Cut.Date<z.After.Cut.Date&&z.After.Cut.Date<x.Through,
                "各移管の根拠期間は重複・接触せず、選択期間内に完全に収まる必要があります。");
            last=z.After.Cut.Date;
        }
        var conflicts=FxProductPeriodReplay.MixedTemporalDiagnostics(fills,x.From,x.Through,
            ordered.Select(z=>(z.Before.Cut.Date,z.After.Cut.Date)).ToArray());
        Need(conflicts.Count==0,string.Join(" ",conflicts));
        return (x with {Mixed=mixed,Settlements=fills,Inventory=inventory,Journals=journals},ordered);
    }
    // Input-only check. Success does NOT verify journals, validate output balances or authorize use.
    public static void CheckSelectedInputs(FxMultiplePeriodInputs input)=>_=Prepare(input);
    public static FxMixedPeriodPreview ReadVerified(FxMultiplePeriodInputs input)
    {
        var (x,slices)=Prepare(input);
        // Reserve both slots for every journal before opening any handle. The stack owns each
        // inspection and read guard as soon as it is acquired, including partial failures.
        var locks=new Stack<IDisposable>(checked(2*slices.Length));bool failed=false;
        try
        {
            foreach(var z in slices)z.Store.AcquireFxReferenceRead(x.Selection,z,locks);
            return FxMixedPeriodPreview.FromOriginals(x.Selection,x.SelectedName,x.From,x.Through,x.Mixed,x.Product,
                x.Opening,x.Closing,x.Settlements,slices,x.Inventory,true);
        }
        catch{failed=true;throw;}
        finally
        {
            bool closeFailed=false;
            while(locks.TryPop(out var held))
                try{held.Dispose();}catch(Exception){closeFailed=true;}
            // Drain every guard, keep the primary failure if there was one, and never return a
            // preview after a cleanup failure. No path, evidence or provider exception is logged.
            if(closeFailed&&!failed)throw new InvalidDataException("すべての読取固定を正常に解放できませんでした。");
        }
    }
}

public sealed partial class WorkStore
{
    // Non-I/O input-only check: the public constructor already normalized the file path.
    // No listing, inspection, creation or journal/edit authority is granted by this step.
    internal bool ReserveIndependentFxJournalPath(HashSet<string> selectedPaths)=>
        memoryConnectionString==null&&selectedPaths.Add(path);

    // Validate an explicitly selected file with the existing Windows local path/sidecar checks,
    // then retain both its inspection lease and a read-only, no-write/no-delete main-file guard.
    // Main-file sharing is not a proof of directory/sidecar/file-ID immutability under out-of-band
    // modification. This is not an inter-DB write transaction or source PDF authentication.
    internal void AcquireFxReferenceRead(ManualFxReferenceScope selection,FxRegisteredSlice z,Stack<IDisposable> locks)
    {
        if(!OperatingSystem.IsWindows())throw new InvalidDataException("複数DBの固定読取はWindows実機に限定します。");
        var first=InspectFxReviewForEdit(selection.OwnerKey,selection.Code,z.TransferOriginal,true,z.PinnedHead,out var state,out var inspection);
        if(inspection!=null)locks.Push(inspection);
        if(inspection==null||first.Status!=FxReviewProbeStatus.ValidActive||first.Head!=z.PinnedHead||first.ActiveCount!=1||
            state?.Head!=z.PinnedHead||state!.Active.Count!=1||!state.Active.ContainsKey(z.ActiveId))
            throw new InvalidDataException("移管別の原本・既存DB・外部固定版を照合できません。");
        try
        {
            locks.Push(new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read,128));
            var again=ProbeFxReview(selection.OwnerKey,selection.Code,z.TransferOriginal,true,z.PinnedHead);
            if(again.Status!=FxReviewProbeStatus.ValidActive||again.Head!=z.PinnedHead||again.ActiveCount!=1)
                throw new InvalidDataException("固定読取中に移管履歴が変わりました。");
        }
        catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or System.Security.SecurityException)
        {throw new InvalidDataException("移管原本の保存DBを安全に固定できません。他の操作の終了後に再確認してください。");}
    }
}
