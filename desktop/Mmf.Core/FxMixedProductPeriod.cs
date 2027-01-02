namespace Mmf.Core;

// The mixed statement is the complete ordinary ledger, NOT a filtered version of a saved journal.
// Each transfer must already have its OWN independently observed and registered transfer-only
// statement interval. No attempt to mint a v1 history from the mixed ledger, infer a transfer from
// quantity deltas, or use a caller-supplied active event. Missing evidence is a hard stop.
public sealed record FxRegisteredSlice(WorkStore Store, NativePreview TransferOriginal, DocumentedFxLedgerHeader Header,
    ManualFxReferenceCut Before, ManualFxReferenceCut After, FxReviewCursor PinnedHead, Guid ActiveId);
public sealed record FxObservedMove(Guid ActiveId,DateOnly Date,decimal Units,decimal ForeignCarry,decimal YenCarry,
    string InventorySource,ManualFxReferenceScope Scope,string SecurityName);
public sealed record FxMixedReference(DateOnly Through,string SecurityCode,string SecurityName,string Currency,
    ManualForeignQuantityUnit QuantityUnit,decimal QuantityPerQuote,Opening General,Opening Specific,int OrdinaryCount,int TransferCount)
{
    // Local cross-check only; no persistence, accounting entry, filing calculation or output/export.
    // Per single documented share or single face-currency unit, NOT per lot or per quoted 100.
    // Multiple independent DB heads were rechecked individually, not held in a global transaction.
    // Do not cache as a current revision; recompute before each separate use.
    public decimal? ReferenceYenPerSingleQuantity=>General.Quantity==0?null:General.YenCost/General.Quantity;
}
public static partial class FxProductPeriodReplay
{
    // Restrict unstructured citations more severely in this path. A citation cannot be disambiguated
    // from an alternate spelling of another row by inserting/removing punctuation, whitespace or case.
    static string MixedKey(string s)=>string.Concat(Id(s).Where(char.IsLetterOrDigit));
    // Closed transfer window, inclusive at both ends. An ordinary interval must
    // be strictly outside it, not merely before/after the actual transfer day.
    static bool OutsideTransferWindow(DateOnly trade,DateOnly receipt,DateOnly before,DateOnly after)=>
        receipt<before||trade>after;

    // Input-only diagnosis: use only the independently matched fill dates and
    // already validated windows. Replay still repeats all guards and balance checks.
    // No dates, evidence, account state, or database values are supplied or repaired here.
    internal static IReadOnlyList<string> MixedTemporalDiagnostics(IReadOnlyList<DocumentedFxFill> fills,
        DateOnly from,DateOnly through,IReadOnlyList<(DateOnly Before,DateOnly After)> windows)
    {
        var order=new List<int>();var transfer=new List<int>();var last=from;
        foreach(var f in fills.OrderBy(f=>f.TradeDate).ThenBy(f=>f.Row))
        {
            if(!OrdinaryDatesInOrder(f.TradeDate,f.SettlementDate,last,through))order.Add(f.Row);
            if(windows.Any(w=>!OutsideTransferWindow(f.TradeDate,f.SettlementDate,w.Before,w.After)))transfer.Add(f.Row);
            // For a valid sequence this equals replay's last-settled update. After
            // an invalid nested interval retain the maximum earlier receipt so a
            // later row touching an earlier longer interval is also diagnosed.
            // Replay still stops at its original first violation; no rule is relaxed.
            if(f.SettlementDate>last)last=f.SettlementDate;
        }
        static string Rows(IEnumerable<int> ids)=>string.Join(", ",ids.Order().Take(12)
            .Select(v=>v.ToString(System.Globalization.CultureInfo.InvariantCulture)));
        var found=new List<string>();
        if(order.Count!=0)found.Add("対応範囲外：通常売買の約定～受渡区間が重複または接触しています。原本行（先頭12件）："+Rows(order)+"。根拠日付は変更しないでください。");
        if(transfer.Count!=0)found.Add("対応範囲外：通常売買の約定～受渡区間が移管資料の期間と重複または接触しています。原本行（先頭12件）："+Rows(transfer)+"。根拠日付は変更しないでください。");
        return found.AsReadOnly();
    }

    public static FxMixedReference CrossCheckRegisteredSlices(NativePreview mixed,DocumentedFxProduct product,
        ManualFxReferenceScope scope,ManualFxReferenceCut opening,ManualFxReferenceCut closing,
        IReadOnlyList<DocumentedFxFill> confirmations,IReadOnlyList<FxRegisteredSlice> registrations,
        IReadOnlyList<FxObservedMove> inventory,bool completeSeparateOriginalsChecked)
    {
        Need(completeSeparateOriginalsChecked&&scope!=null&&product!=null&&opening!=null&&closing!=null,"独立した原本と全件表の確認が必要です。");
        var p=Freeze(mixed);var fills=confirmations.ToArray();var slices=registrations.ToArray();
        var moves=inventory.ToArray();
        Need(slices.Length is >=1 and <=64&&moves.Length==slices.Length&&moves.All(x=>x!=null&&x.ActiveId!=Guid.Empty)&&
            moves.Select(x=>x.ActiveId).Distinct().Count()==moves.Length&&slices.All(x=>x!=null&&x.Store!=null&&x.TransferOriginal!=null&&
            x.Header!=null&&x.Before!=null&&x.After!=null&&x.PinnedHead!=null&&x.PinnedHead.Revision>0&&x.ActiveId!=Guid.Empty)&&
            slices.Select(x=>x.ActiveId).ToHashSet().SetEquals(moves.Select(x=>x.ActiveId)),"移管原本の全件表、保存済み版、移管IDが対応しません。");
        slices=slices.Select(x=>x with {TransferOriginal=Freeze(x.TransferOriginal)}).OrderBy(x=>x.Before.Cut.Date).ToArray();
        var sec=p.Securities.Where(x=>x.Code==scope.Code).ToArray();var h=p.Holdings.Where(x=>x.Code==scope.Code).OrderBy(x=>x.Date).ToArray();
        var checks=p.Checks.Where(x=>x.Code==scope.Code).ToArray();
        Need(sec.Length==1&&h.Length==2&&p.CheckComplete&&p.CheckIssues.Count==0&&p.Checks.All(x=>x.Matches)&&
            opening.Scope==scope&&closing.Scope==scope&&opening.Cut.Date<closing.Cut.Date&&
            h[0].Date==opening.Cut.Date&&h[1].Date==closing.Cut.Date&&sec[0].Opening==h[0].Quantity&&sec[0].Closing==h[1].Quantity&&
            checks.Length==1&&checks[0].Date==h[1].Date&&checks[0].Prior==h[0].Quantity&&checks[0].Closing==h[1].Quantity&&
            checks[0].Delta==h[1].Quantity-h[0].Quantity,"同一基準期間の全残高・明細照合が必要です。");
        CheckTerms(product,scope,sec[0].Name);CheckHeader(p,scope,sec[0].Name,product.OrdinaryHeader);
        CheckOriginalCutoffs(p,product,scope,[opening,closing]);
        var ids=new HashSet<string>(StringComparer.Ordinal);var canonical=new HashSet<string>(StringComparer.Ordinal);
        var explicitRolePages=new HashSet<(string Document,string Page)>();
        void Add(string raw)
        {
            var id=Id(raw);var key=MixedKey(raw);
            Need(key.Length>0&&ids.Add(id)&&canonical.Add(key),"資料箇所が重複または識別不能です。");
            // Existing compact identity detects punctuation/case aliases but
            // not numeric folio aliases (P9 vs P.009). Across all independent
            // roles, an explicit page-only locator cannot identify more than
            // one distinct source merely by spelling the page differently.
            // Opaque citations and expressly separate row/field locators are
            // not collapsed or interpreted as a physical folio here.
            var parts=id.Split('/').Select(x=>x.Trim()).ToArray();
            if(parts.Length==2)
            {
                // Same document normalization as the existing mixed role
                // collision check, without inventing an identifier for a
                // document part lacking visible alphanumeric characters.
                var document=string.Concat(parts[0].Where(char.IsLetterOrDigit));
                var page=Folio(parts[1]);
                if(document.Length>0&&page!=null)
                    Need(explicitRolePages.Add((document,page)),
                        "異なる照合役割に同じ原本資料・数値頁が使われています。別の照合箇所を確認してください。");
            }
        }
        Add(product.TermsSource);Add(product.OrdinaryHeader.IdentitySource);
        void CheckCut(ManualFxReferenceCut c)
        {
            Need(c.Scope==scope&&Balance(c.General)&&Balance(c.Specific)&&c.Cut.General==c.General.Quantity&&
                c.Cut.Specific==c.Specific.Quantity,"基準日の口座別数量・二通貨の取得簿価が一致しません。");
            Add(c.Cut.Evidence);Add(c.GeneralCostSource);Add(c.SpecificCostSource);
        }
        CheckCut(opening);CheckCut(closing);
        var rawPages=new HashSet<string>(StringComparer.Ordinal);
        var pageRoles=new HashSet<string>(StringComparer.Ordinal);
        var pageLocations=new HashSet<string>(StringComparer.Ordinal);
        var pagesByDocument=new Dictionary<string,HashSet<string>>(StringComparer.Ordinal);
        static bool PhysicalPage(string? token)=>token!=null&&token.Length is >=1 and <=8&&token[0]!='0'&&token.All(char.IsAsciiDigit);
        void Page(NativeHolding x)
        {
            // This opt-in can compare only unambiguous, canonical page numbers for balance statements.
            // Do not treat "1", "p.1", "01" or printed-page aliases as distinct original observations.
            Need(PhysicalPage(x.Page),
                "混在照合は原本で確認した正規の正整数頁に限定します。頁別名は推定しません。");
            var k=MixedKey(x.Source);var v=MixedKey(x.Page);
            Need(k.Length>0&&v.Length>0&&rawPages.Add(k+"/"+v),"異なる残高資料の基準日又は資料頁が重複しています。");
            // Block both complete and source-relative citations independently of which
            // role was read first. A source alone or a page alone proves no independent role.
            pageRoles.Add(k);pageRoles.Add(v);
            if(!pagesByDocument.TryGetValue(k,out var known)) pagesByDocument.Add(k,known=new(StringComparer.Ordinal));
            Need(known.Add(v),"同じ文書の頁番号が数字の表記だけ異なっています。");
            foreach(var relative in new[]{x.Source+" / "+x.Page,x.Source+" / p."+x.Page})
                foreach(var citation in new[]{relative,NativeLedger.Holdings+" / "+relative}) {
                    var alias=MixedKey(citation);pageRoles.Add(alias);pageLocations.Add(alias);
                }
        }
        foreach(var x in h)Page(x);
        var byId=moves.ToDictionary(x=>x.ActiveId);var evidence=new List<ManualTransferEvidence>();
        DateOnly last=opening.Cut.Date;
        foreach(var z in slices)
        {
            // Deliberately require interior, disjoint and independently identified windows. No inferred
            // before/after snapshots, manufactured rowless copy, adjacent shared proof or same-day ordering.
            Need(z.Before.Cut.Date>last&&z.After.Cut.Date<closing.Cut.Date&&z.Before.Cut.Date<z.After.Cut.Date,
                "独立照合した移管区間が期間外、重複、または端点で接触しています。");
            last=z.After.Cut.Date;CheckCut(z.Before);CheckCut(z.After);Add(z.Header.IdentitySource);
            var l=z.TransferOriginal;Need(!l.Rows.Any(r=>r.Code==scope.Code),"移管資料は混在明細から切り出さず、別の原本で確認してください。");
            var contract=product with {TransferHeader=z.Header};
            var beforeAfter=ManualFxReferenceReplay.ReplayProductTransfers(z.Store,l,scope,z.PinnedHead,[z.Before,z.After],contract,true);
            var snapshot=z.Store.RestoreFxReviewForReference(scope.OwnerKey,scope.Code,l,true,z.PinnedHead);
            Need(beforeAfter.ConfirmedTransfers==1&&snapshot.Head==z.PinnedHead&&snapshot.Active.Count==1&&snapshot.Active.ContainsKey(z.ActiveId),"保存版の有効移管1件と全件表が一致しません。");
            var e=snapshot.Active[z.ActiveId];var o=byId[z.ActiveId];
            Need(o.Date==e.Basis.Date&&o.Units==e.Basis.Units&&o.ForeignCarry==e.Basis.ForeignProof!.Carried&&o.YenCarry==e.Basis.Yen&&
                o.Scope==scope&&o.SecurityName==product.SecurityName&&e.Begin==z.Before.Cut&&e.End==z.After.Cut,"独立した移管資料・金額・期間が一致しません。");
            foreach(var x in l.Holdings.Where(x=>x.Code==scope.Code))Page(x);
            Add(o.InventorySource);Add(e.Basis.Source);Add(e.Debit.Source);Add(e.Credit.Source);Add(e.Basis.ForeignProof!.ContinuitySource!);
            evidence.Add(e);
        }
        var rows=p.Rows.Where(x=>x.Code==scope.Code).OrderBy(x=>x.TradeDate).ThenBy(x=>x.Row).ToArray();
        Need(rows.Length is >0 and <=4096&&rows.Length==sec[0].TradeCount&&fills.Length==rows.Length&&
            fills.All(x=>x!=null)&&fills.Select(x=>x.Row).Distinct().Count()==fills.Length&&
            rows.Select(x=>x.Row).ToHashSet().SetEquals(fills.Select(x=>x.Row)),"通常取引の原本行と確認票が1対1で対応しません。");
        foreach(var r in rows)
        {
            Need(PhysicalPage(r.Page),"通常原本も原資料に記載された正規の正整数頁に限ります。");
            var source=MixedKey(r.Source);Need(source.Length>0,"原本資料を識別できません。");
            if(!pagesByDocument.TryGetValue(source,out var pages))pagesByDocument.Add(source,pages=new(StringComparer.Ordinal));
            pages.Add(r.Page);pageRoles.Add(source);pageRoles.Add(r.Page);
        }
        foreach(var f in fills)Add(f.ConfirmationSource);
        bool OnHoldingPage(string normalized)=>pageRoles.Contains(normalized)||pageLocations.Any(a=>normalized.StartsWith(a+"ROW",StringComparison.Ordinal)&&
            normalized.Length>a.Length+3&&normalized[(a.Length+3)..].All(char.IsAsciiDigit));
        bool HoldingCollision(string role)
        {
            var compact=MixedKey(role);
            if(OnHoldingPage(compact))return true;
            foreach(var (doc,known) in pagesByDocument)
            {
                if(!compact.Contains(doc,StringComparison.Ordinal))continue;
                // A locator mentioning a holdings document is ambiguous unless it is exactly
                // "document / p.<different canonical physical page number>". Reject compact row aliases,
                // display-name variants, extra path segments and a more precise field on the same page.
                var parts=Id(role).Split('/');
                if(parts.Length!=2||string.IsNullOrWhiteSpace(parts[0])||MixedKey(parts[0].Trim())!=doc)return true;
                var token=parts[1].Trim();
                if(!token.StartsWith("P.",StringComparison.Ordinal)||!PhysicalPage(token[2..])||known.Contains(token[2..]))return true;
            }
            return false;
        }
        Need(!ids.Any(HoldingCollision),"原本の残高資料・頁を独立証拠として再使用しています。");
        var sourceRoles=new HashSet<string>(canonical,StringComparer.Ordinal);
        var rowAliases=new HashSet<string>(StringComparer.Ordinal);
        var fByRow=fills.ToDictionary(x=>x.Row);
        var key2=new SecurityKey(product.SecurityName+" ["+scope.Code+"]",scope.Currency);
        var trades=new List<Trade>();last=opening.Cut.Date;
        foreach(var r in rows)
        {
            var f=fByRow[r.Row];var loc=NativeLedger.Integrated+" / "+r.Source+" / p."+r.Page;
            string[] broad=[r.Source,r.Page,r.Source+" / p."+r.Page,r.Source+" / "+r.Page,loc];
            string[] keys=[FormattableString.Invariant($"{loc} / row {r.Row}"),FormattableString.Invariant($"{r.Source} / p.{r.Page} / row {r.Row}"),
                FormattableString.Invariant($"{r.Source} / {r.Page} / {r.Row}"),FormattableString.Invariant($"{r.Source} / p.{r.Page} / {r.Row}"),
                FormattableString.Invariant($"{r.Source} / {r.Page} / row {r.Row}"),FormattableString.Invariant($"{loc} / {r.Row}")];
            var aliases=keys.Select(MixedKey).Distinct().ToArray();
            Need(!rawPages.Contains(MixedKey(r.Source)+"/"+MixedKey(r.Page))&&
                broad.Concat(keys).All(x=>!sourceRoles.Contains(MixedKey(x)))&&aliases.All(rowAliases.Add),"通常明細と移管・確認資料が同じ原本箇所を指しています。");
            var t=ReadFill(r,f,scope,product,key2,last,closing.Cut.Date,ids);
            Need(slices.All(z=>OutsideTransferWindow(t.Date,t.Receipt!.Value,z.Before.Cut.Date,z.After.Cut.Date)),
                "約定・受渡と移管資料区間の順序が独立していません。");
            trades.Add(t);last=t.Receipt!.Value;
        }
        Opening general=opening.General,specific=opening.Specific;int j=0;
        void Ordinary(Trade t)
        {
            var result=ApplyDocumentedOrdinary(key2,general,specific,t);
            general=result.General;specific=result.Specific;
        }
        for(int i=0;i<slices.Length;i++)
        {
            var z=slices[i];var b=evidence[i].Basis;var e=evidence[i];
            while(j<trades.Count&&trades[j].Date<z.Before.Cut.Date)Ordinary(trades[j++]);
            Need(general==z.Before.General&&specific==z.Before.Specific,"途中の口座別数量・外貨取得簿価・円貨取得簿価が不一致です。");
            var result=SpecialCalculation.Run(key2,general,specific,[new TransferEvent(b.Date,1,b.Source,Account.Specific,Account.General,b.Units,
                b.ForeignProof!.Carried!.Value,b.Yen,e.Debit.Source,e.Credit.Source)]);
            general=result.General;specific=result.Specific;
            Need(general==z.After.General&&specific==z.After.Specific&&result.Details.Single().Gain==null&&result.Details.Single().SaleCost==null,"移管後に口座別三軸が一致しません。");
        }
        while(j<trades.Count)Ordinary(trades[j++]);
        Need(general==closing.General&&specific==closing.Specific,"期末両口座の独立資料が一致しません。");
        foreach(var z in slices)Need(z.Store.RestoreFxReviewForReference(scope.OwnerKey,scope.Code,z.TransferOriginal,true,z.PinnedHead).Head==z.PinnedHead,"証跡の版が変更されています。");
        return new(closing.Cut.Date,scope.Code,product.SecurityName,scope.Currency,scope.Unit,product.QuantityPerQuote,
            general,specific,rows.Length,slices.Length);
    }
}
