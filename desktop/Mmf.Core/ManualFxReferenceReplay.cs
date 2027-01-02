namespace Mmf.Core;

// All complete cutoffs are independently read from original account records.
// Source locators, opening amounts and active revisions stay local; outputs are for comparison only.
public sealed record ManualFxReferenceScope(string OwnerKey,string Code,string Currency,string CustodianKey,ManualForeignQuantityUnit Unit);
public sealed record ManualFxReferenceCut(ManualFxReferenceScope Scope,AccountCut Cut,Opening General,Opening Specific,
    string GeneralCostSource,string SpecificCostSource);
public sealed record ManualFxReferenceResult(FxReviewCursor Head,DateOnly Through,Opening General,Opening Specific,
    int OriginalTrades,int ConfirmedTransfers)
{
    // Display only at Decimal precision, before product rounding (not a tax unit or quote per 100/10000).
    // Recalculate from General.YenCost and General.Quantity, never from this quotient.
    public decimal? ReferenceYenPerSingleUnit=>General.Quantity==0?null:General.YenCost/General.Quantity;
}
public static class ManualFxReferenceReplay
{
    static void Need(bool ok,string message){if(!ok)throw new InvalidDataException(message);}
    static string Key(string? s)
    {
        if(!ManualTransferDraftBook.TryForeignIdentityKey(s,out var key))throw new InvalidDataException("資料の識別情報が不足、または不可視文字を含んでいます。");
        return key;
    }
    // Same native source identifiers at persistence admission and independent replay.
    // Do not invent extra punctuation aliases or conflate distinct documents by prefix.
    internal static (string Page,string FullPage,string RelativeRow,string FullRow,string CompactRow)
        NativeEvidenceLocators(NativeTrade row,string? projectedSource=null)
    {
        string page=$"{row.Source} / p.{row.Page}";
        string full=projectedSource??(NativeLedger.Integrated+" / "+page);
        return (page,full,FormattableString.Invariant($"{page} / row {row.Row}"),
            FormattableString.Invariant($"{full} / row {row.Row}"),
            FormattableString.Invariant($"{row.Source} / {row.Page} / {row.Row}"));
    }
    static bool Amount(decimal n)=>n>=0&&n<=1000000000000m&&n==decimal.Round(n,12);
    static bool Valid(Opening o)=>o!=null&&Amount(o.Quantity)&&Amount(o.ForeignCost)&&Amount(o.YenCost)&&
        (o.Quantity==0?o.ForeignCost==0&&o.YenCost==0:o.ForeignCost>0&&o.YenCost>0);

    // No caller-supplied active event list, FX lookup, journal mutation, or authority to post to filing.
    public static ManualFxReferenceResult ReplayCurrent(WorkStore store,NativePreview original,ManualFxReferenceScope scope,
        FxReviewCursor expectedHead,IReadOnlyList<ManualFxReferenceCut> sourceCuts,bool allOriginalsAndCoverageChecked)
        =>ReplayCore(store,original,scope,expectedHead,sourceCuts,allOriginalsAndCoverageChecked,null);

    // Explicit opt-in: only complete rowless transfer periods, never the ordinary MMF preparation.
    internal static ManualFxReferenceResult ReplayProductTransfers(WorkStore store,NativePreview original,ManualFxReferenceScope scope,
        FxReviewCursor expectedHead,IReadOnlyList<ManualFxReferenceCut> sourceCuts,DocumentedFxProduct product,bool allOriginalsAndCoverageChecked)
        =>ReplayCore(store,original,scope,expectedHead,sourceCuts,allOriginalsAndCoverageChecked,product??throw new InvalidDataException("商品根拠が必要です。"));

    static ManualFxReferenceResult ReplayCore(WorkStore store,NativePreview original,ManualFxReferenceScope scope,
        FxReviewCursor expectedHead,IReadOnlyList<ManualFxReferenceCut> sourceCuts,bool allOriginalsAndCoverageChecked,DocumentedFxProduct? product)
    {
        ArgumentNullException.ThrowIfNull(store);ArgumentNullException.ThrowIfNull(original);
        ArgumentNullException.ThrowIfNull(scope);ArgumentNullException.ThrowIfNull(sourceCuts);
        Need(allOriginalsAndCoverageChecked&&expectedHead!=null&&expectedHead.Revision>0,"確認済み版と全期間・全口座の原本確認が必要です。");
        _=Key(scope.OwnerKey);_=Key(scope.Code);_=Key(scope.CustodianKey);
        Need((product!=null||scope.Unit==ManualForeignQuantityUnit.FundUnits)&&scope.Currency!="JPY"&&MurcAnnual.SupportedCurrencies.Contains(scope.Currency),
            "この参考再計算は確認済みの外貨MMF口数に限ります。外国株式や債券の単位を推定しません。");
        // Freeze the supplied preview collections once for all reads, including both journal-head checks.
        var p=original with {Securities=original.Securities.ToArray(),Rows=original.Rows.ToArray(),
            Holdings=original.Holdings.ToArray(),Checks=original.Checks.ToArray(),CheckIssues=original.CheckIssues.ToArray()};
        var state=store.RestoreFxReviewForReference(scope.OwnerKey,scope.Code,p,true,expectedHead);
        Need(state.Head==expectedHead,"保存履歴が変更されています。最新の確認済み版を読み直してください。");
        Need(state.Active.Count is >0 and <=64,"有効な確認済み移管がありません。取消前の結果は使用できません。");
        var cuts=sourceCuts.ToArray();
        var securities=p.Securities.Where(s=>s.Code==scope.Code).ToArray();
        Need(securities.Length==1&&p.CheckComplete&&p.CheckIssues.Count==0&&p.Checks.All(c=>c.Matches),"銘柄・原本残高照合が未完了です。");
        var security=securities[0];var rows=p.Rows.Where(r=>r.Code==scope.Code).ToArray();
        if(product!=null)
        {
            FxProductPeriodReplay.CheckTerms(product,scope,security.Name);
            Need(rows.Length==0,"株・債券の移管基準期間に通常取引が混在しています。");
        }
        Need(!string.IsNullOrEmpty(security.Name)&&(product!=null||security.Name.Contains("MMF",StringComparison.OrdinalIgnoreCase))&&
            rows.Length==security.TradeCount&&rows.Length<=4096&&rows.All(r=>r.Name==security.Name&&r.Currency==scope.Currency),
            "原本銘柄・通貨・取引件数が一致する外貨MMFだけを参考再計算できます。");
        var dates=p.Holdings.Select(h=>h.Date).Distinct().Order().ToArray();
        Need(cuts.Length is >=2 and <=65&&cuts.All(c=>c!=null&&c.Scope==scope&&c.Cut!=null&&Valid(c.General)&&Valid(c.Specific))&&
            cuts.Select(c=>c.Cut.Date).SequenceEqual(dates),"全基準日の同一所有者・機関・通貨・単位の両口座資料を日順で指定してください。");
        if(product!=null)
        {
            FxProductPeriodReplay.CheckOriginalCutoffs(p,product,scope,cuts);
            FxProductPeriodReplay.CheckHeader(p,scope,security.Name,product.TransferHeader);
        }
        var proof=new HashSet<string>(StringComparer.Ordinal);
        if(product!=null)Need(proof.Add(Key(product.TermsSource))&&proof.Add(Key(product.TransferHeader.IdentitySource)),"商品条件の資料が必要です。");
        foreach(var cut in cuts)
        {
            Need(proof.Add(Key(cut.Cut.Evidence))&&proof.Add(Key(cut.GeneralCostSource))&&proof.Add(Key(cut.SpecificCostSource))&&
                cut.Cut.General==cut.General.Quantity&&cut.Cut.Specific==cut.Specific.Quantity,
                "各基準日の口座別数量・外貨簿価・円貨簿価と異なる照合箇所が必要です。");
        }
        var checks=p.Checks.Where(c=>c.Code==scope.Code).OrderBy(c=>c.Date).ToArray();
        Need(checks.Select(c=>c.Date).SequenceEqual(dates.Skip(1))&&
            security.Opening==cuts[0].Cut.General+cuts[0].Cut.Specific&&security.Closing==cuts[^1].Cut.General+cuts[^1].Cut.Specific,
            "原本の全基準日・期首・期末の照合が不足しています。");
        var active=state.Active.Values.OrderBy(e=>e.Basis.Date).ToArray();
        var book=new ManualTransferDraftBook(p,scope.Code);
        var byEnd=new Dictionary<DateOnly,ManualTransferEvidence>();
        var purchaseBindings=new HashSet<int>();
        foreach(var e in active)
        {
            Need(e.Basis.OwnerKey==scope.OwnerKey&&e.Basis.Code==scope.Code&&e.Basis.Currency==scope.Currency&&
                e.Basis.From==Account.Specific&&e.Basis.To==Account.General&&e.Basis.ForeignProof?.Unit==scope.Unit&&
                e.Basis.ForeignProof.CustodianKey==scope.CustodianKey&&
                book.RegisterForeign(e,true,true)==ManualDraftResult.RegisteredForReviewOnly&&byEnd.TryAdd(e.End.Date,e),
                "移管の重複、対象外口座、機関・通貨・単位・期間の不一致を確認してください。");
            foreach(var s in new[]{e.Basis.Source,e.Debit.Source,e.Credit.Source,e.Basis.ForeignProof!.ContinuitySource})
                Need(proof.Add(Key(s)),"異なる証跡の役割で同じ箇所を再利用できません。");
            if(e.Basis.ForeignProof!.PriorSpecificPurchase is {} purchase)
            {
                var matching=rows.Where(r=>r.Row==purchase.LedgerRow).ToArray();
                var prior=active.Where(other=>other.Basis.Date<e.Basis.Date).OrderBy(other=>other.Basis.Date).LastOrDefault();
                Need(prior!=null&&prior.End==e.Begin&&matching.Length==1&&proof.Add(Key(purchase.Source))&&purchaseBindings.Add(purchase.LedgerRow),
                    "追加買付の原本行・独立した根拠・直前の移管が一意ではありません。");
                var r=matching[0];
                Need(purchase.AcquisitionCostsVerified&&purchase.OwnerKey==scope.OwnerKey&&purchase.Code==scope.Code&&
                    purchase.CustodianKey==scope.CustodianKey&&purchase.Currency==scope.Currency&&
                    purchase.LedgerSource==r.Source&&purchase.LedgerPage==r.Page&&r.Account=="特定口座"&&
                    r.Kind is ("買" or "買付" or "自動買付" or "定期買付")&&purchase.TradeDate==r.TradeDate&&purchase.SettlementDate==r.SettlementDate&&
                    purchase.TradeDate>prior!.Basis.Date&&purchase.SettlementDate<e.Basis.Date&&
                    purchase.Units==r.Buy&&purchase.ForeignPaid==r.ForeignAmount&&purchase.YenPaid==r.YenAmount,
                    "帰国後等の特定口座買付が、同一の独立資料と台帳の実支払額に一致しません。");
            }
        }
        var key=new SecurityKey(security.Name+" ["+security.Code+"]",scope.Currency);
        // A rowless period is not a made-up transaction and never establishes currency by itself.
        var trades=rows.Length==0?Array.Empty<Trade>():NativeCalculation.Prepare(p,[scope.Code],true).Trades.ToArray();
        Need(trades.Length==rows.Length&&trades.All(t=>t.Currency==scope.Currency&&t.Security==key.Name&&t.Yen is >0&&
            Amount(t.Yen.Value)&&Amount(t.ForeignAmount)&&Amount(t.Quantity)&&t.Receipt.HasValue)&&
            trades.Select(t=>t.Row).ToHashSet().SetEquals(rows.Select(r=>r.Row))&&rows.Select(r=>r.Row).Distinct().Count()==rows.Length,
            "全明細の数量・原本記載の両通貨金額・行番号・受渡日が必要です。推計換算はしません。");
        // The ordinary parser's full source locator is "取引一覧（統合） / <source> / p.<page>".
        // Reserve both its fully qualified and source-relative row locators before applying ANY event.
        var rawByNumber=rows.ToDictionary(r=>r.Row);
        foreach(var t in trades)
        {
            var r=rawByNumber[t.Row];
            var loc=NativeEvidenceLocators(r,t.Source);
            Need(!proof.Contains(Key(r.Source))&&!proof.Contains(Key(r.Page))&&!proof.Contains(Key(loc.Page))&&!proof.Contains(Key(loc.FullPage))&&
                proof.Add(Key(loc.RelativeRow))&&proof.Add(Key(loc.FullRow))&&proof.Add(Key(loc.CompactRow)),"通常取引と別の処理で同じ原本行が使われています。");
        }
        var timeline=trades.OrderBy(t=>t.Date).ThenBy(t=>t.Row).ToArray();
        for(int j=1;j<timeline.Length;j++)Need(timeline[j].Date>timeline[j-1].Receipt!.Value,
            "同日取引または約定・受渡の期間が重複しています。順序を推定しません。");
        Opening general=cuts[0].General,specific=cuts[0].Specific;
        int tradeIndex=0,transferCount=0;
        void Ordinary(Trade t)
        {
            var entry=new OrdinaryEvent(t.Date,t.Row,FormattableString.Invariant($"{t.Source} / row {t.Row}"),t);
            var result=SpecialCalculation.Run(key,general,specific,[entry]);general=result.General;specific=result.Specific;
        }
        for(int ix=1;ix<cuts.Length;ix++)
        {
            var begin=cuts[ix-1].Cut;var end=cuts[ix].Cut;
            var movement=TransferBalanceEvidence.Assess(p,scope.Code,begin,end,true);
            bool has=byEnd.TryGetValue(end.Date,out var manual);
            Need(has==(movement.From.HasValue)&&(!has||(manual!.Begin==begin&&manual.End==end)),
                "証跡のない残高変動、または保存版と基準日の不一致があります。");
            bool applied=false;
            void Transfer()
            {
                var e=manual!;var b=e.Basis;var f=b.ForeignProof!;
                Opening Before(ManualStockSide side)=>new(side.BeforeUnits,side.ForeignProof!.Before!.Value,side.BeforeYen);
                Opening After(ManualStockSide side)=>new(side.AfterUnits,side.ForeignProof!.After!.Value,side.AfterYen);
                Need(specific==Before(e.Debit)&&general==Before(e.Credit),"移管直前の口座別数量・外貨簿価・円貨簿価が原本と一致しません。");
                // The fixed sequence is used only after independently excluding ALL other events on this day.
                var ev=new TransferEvent(b.Date,1,b.Source,Account.Specific,Account.General,b.Units,f.Carried!.Value,b.Yen,e.Debit.Source,e.Credit.Source);
                var result=SpecialCalculation.Run(key,general,specific,[ev]);general=result.General;specific=result.Specific;
                Need(specific==After(e.Debit)&&general==After(e.Credit)&&result.Details.Single().Gain==null&&result.Details.Single().SaleCost==null,
                    "移管直後の両口座簿価・数量または損益区分が一致しません。");
                applied=true;transferCount++;
            }
            while(tradeIndex<timeline.Length&&timeline[tradeIndex].Date<=end.Date)
            {
                var t=timeline[tradeIndex++];
                Need(t.Date>begin.Date&&t.Receipt!.Value<=end.Date,"約定・受渡が基準日をまたぎます。");
                if(has&&!applied)
                {
                    Need(t.Receipt.Value<manual!.Basis.Date||t.Date>manual.Basis.Date,"移管時に同日・未受渡の通常取引があります。");
                    if(t.Date>manual.Basis.Date)Transfer();
                }
                Ordinary(t);
            }
            if(has&&!applied)Transfer();
            Need(general==cuts[ix].General&&specific==cuts[ix].Specific,"独立した期末資料に両口座の数量・両通貨簿価が一致しません。");
        }
        Need(tradeIndex==rows.Length&&transferCount==active.Length,"未処理の原本行または確認済み移管があります。");
        Need(store.RestoreFxReviewForReference(scope.OwnerKey,scope.Code,p,true,expectedHead).Head==expectedHead,"再計算中に履歴版が変わりました。");
        return new(expectedHead,dates[^1],general,specific,tradeIndex,transferCount);
    }
}
