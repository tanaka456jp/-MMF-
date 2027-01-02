namespace Mmf.Core;

// Isolated, unrounded bookkeeping reference. No filing, storage, or export promotion.
public sealed record DocumentedFxProduct(ManualFxReferenceScope Scope,string SecurityName,string TermsSource,
    decimal QuantityPerQuote,bool ProductAndUnitsChecked,DocumentedFxLedgerHeader TransferHeader,DocumentedFxLedgerHeader OrdinaryHeader);
// Values independently transcribed from the account statement/attached custody evidence, not
// copied from the selected account or inferred from its holdings. No customer documents leave the device.
public sealed record DocumentedFxLedgerHeader(ManualFxReferenceScope SourceScope,string OriginalSecurityName,
    DateOnly From,DateOnly Through,string FirstSource,string FirstPage,string LastSource,string LastPage,
    string IdentitySource,bool ScopeAndCoverageVerified);
public sealed record DocumentedFxFill(int Row,string LedgerSource,string Page,DateOnly TradeDate,DateOnly SettlementDate,
    string AccountName,string NativeKind,decimal Quantity,decimal Price,decimal ForeignTotal,decimal YenTotal,
    string ConfirmationSource,bool PrincipalOnlyAndZeroFeesTaxesInterest,bool IsActualSecurityPurchaseOrSale,
    ManualFxReferenceScope ConfirmationScope,string ConfirmationSecurityName);
public sealed record FxProductPeriodReference(FxReviewCursor Head,DateOnly Through,Opening General,Opening Specific,
    int ConfirmedTransfers,int OrdinaryRows,ManualForeignQuantityUnit Unit)
{
    public decimal? GeneralYenPerQuantity=>General.Quantity==0?null:General.YenCost/General.Quantity;
}
public static partial class FxProductPeriodReplay
{
    static void Need(bool ok,string why){if(!ok)throw new InvalidDataException(why);}
    static string Id(string value)
    {
        if(!ManualTransferDraftBook.TryForeignIdentityKey(value,out var result))throw new InvalidDataException("A visible original locator is required.");
        return result;
    }
    internal static void CheckTerms(DocumentedFxProduct p,ManualFxReferenceScope scope,string name)
    {
        ArgumentNullException.ThrowIfNull(p);
        Need(p.Scope==scope&&p.ProductAndUnitsChecked&&p.SecurityName==name&&Id(name).Length>0&&
            !name.Contains("MMF",StringComparison.OrdinalIgnoreCase)&&scope.Currency!="JPY"&&
            MurcAnnual.SupportedCurrencies.Contains(scope.Currency)&&Id(p.TermsSource).Length>0&&
            (scope.Unit==ManualForeignQuantityUnit.EquityShares&&p.QuantityPerQuote==1m||
             scope.Unit==ManualForeignQuantityUnit.BondFaceCurrencyUnits&&p.QuantityPerQuote==100m),
            "原本の株数・1株当たり、または額面通貨単位・額面100当たりの表示根拠が必要です。枚数換算・銘柄名からの推測はしません。");
    }
    static bool Small(decimal x)=>x>0&&x<=100000000m&&decimal.Round(x,6)==x;
    static bool Amount(decimal x)=>x>=0&&x<=1000000000000m&&decimal.Round(x,12)==x;
    static bool Special(string? x)=>x==null||new[]{"移管","振替","分割","併合","交換","現物","出庫","入庫","お預り","お引出し","訂正","取消","資本払戻","元本払戻"}.Any(s=>x.Contains(s,StringComparison.Ordinal));
    // A source quantity is not interchangeable with a transcribed/normalized number. V1 supports
    // only explicit share or currency-face unit text; arbitrary punctuation, lot counts and bare
    // numbers stay HOLD. An archived source that omits these original cells cannot qualify.
    static bool OriginalQuantity(string? raw, decimal quantity, ManualFxReferenceScope scope)
    {
        if(raw==null||raw.Length>90||quantity<0m||!Amount(quantity))return false;
        string token;
        if(scope.Unit==ManualForeignQuantityUnit.EquityShares&&raw.EndsWith("株",StringComparison.Ordinal))
            token=raw[..^1].TrimEnd(' ');
        else if(scope.Unit==ManualForeignQuantityUnit.BondFaceCurrencyUnits&&raw.StartsWith("額面 "+scope.Currency+" ",StringComparison.Ordinal))
            token=raw[("額面 "+scope.Currency+" ").Length..];
        else return false;
        if(!System.Text.RegularExpressions.Regex.IsMatch(token,@"\A(?:0|[1-9][0-9]{0,12}|[1-9][0-9]{0,2}(?:,[0-9]{3}){1,4})(?:\.[0-9]{1,12})?\z"))return false;
        return decimal.TryParse(token,System.Globalization.NumberStyles.AllowDecimalPoint|System.Globalization.NumberStyles.AllowThousands,
            System.Globalization.CultureInfo.InvariantCulture,out var observed)&&observed==quantity;
    }
    internal static void CheckOriginalCutoffs(NativePreview ledger,DocumentedFxProduct p,ManualFxReferenceScope scope,
        IReadOnlyList<ManualFxReferenceCut> cuts)
    {
        var originals=ledger.Holdings.Where(x=>x.Code==scope.Code).OrderBy(x=>x.Date).ToArray();
        Need(originals.Length==cuts.Count&&originals.Select(x=>x.Date).SequenceEqual(cuts.Select(x=>x.Cut.Date)),
            "銘柄ごとの全基準日に、原本の残高行が1件ずつ必要です。");
        var locators=new HashSet<(string,string)>();
        for(int i=0;i<originals.Length;i++)
        {
            var h=originals[i];var c=cuts[i];
            Need(h.Name==p.SecurityName&&h.OriginalName==p.SecurityName&&h.Quantity==c.General.Quantity+c.Specific.Quantity&&
                OriginalQuantity(h.OriginalQuantity,h.Quantity,scope)&&string.IsNullOrWhiteSpace(h.Note)&&
                locators.Add((Id(h.Source),Id(h.Page))),"原本の銘柄名、株数／通貨付き額面、または資料頁が一致しません。");
        }
    }
    internal static void CheckHeader(NativePreview ledger, ManualFxReferenceScope scope,string name,DocumentedFxLedgerHeader b)
    {
        var h=ledger.Holdings.Where(x=>x.Code==scope.Code).OrderBy(x=>x.Date).ToArray();
        Need(b!=null&&b.ScopeAndCoverageVerified&&b.SourceScope==scope&&b.OriginalSecurityName==name&&h.Length>=2&&
            b.From==h[0].Date&&b.Through==h[^1].Date&&b.FirstSource==h[0].Source&&b.FirstPage==h[0].Page&&
            b.LastSource==h[^1].Source&&b.LastPage==h[^1].Page&&Id(b.IdentitySource).Length>0,
            "原本から確認した所有者、金融機関、銘柄、通貨、単位と対象期間・頁が一致しません。");
    }
    static bool Balance(Opening o)=>o!=null&&Amount(o.Quantity)&&Amount(o.ForeignCost)&&Amount(o.YenCost)&&
        (o.Quantity==0?o.ForeignCost==0&&o.YenCost==0:o.ForeignCost>0&&o.YenCost>0);
    static NativePreview Freeze(NativePreview p)=>p with {Securities=p.Securities.ToArray(),Rows=p.Rows.ToArray(),
        Holdings=p.Holdings.ToArray(),Checks=p.Checks.ToArray(),CheckIssues=p.CheckIssues.ToArray()};
    // Exact existing temporal gate; both replay and input-only diagnosis use it.
    static bool OrdinaryDatesInOrder(DateOnly trade,DateOnly receipt,DateOnly settled,DateOnly through)=>
        trade>settled&&receipt>=trade&&receipt<=through;
    // One source-bound ordinary fill; shared by sequential-period and mixed-period reference paths.
    static Trade ReadFill(NativeTrade r,DocumentedFxFill f,ManualFxReferenceScope scope,DocumentedFxProduct product,
        SecurityKey key,DateOnly settled,DateOnly through,HashSet<string> protectedSources)
    {
        void Add(string x)=>Need(protectedSources.Add(Id(x)),"異なる役割の証跡に同じ原本箇所は使えません。");
        var loc=NativeLedger.Integrated+" / "+r.Source+" / p."+r.Page;
            Need(r.Row>0&&Id(r.Source).Length>0&&Id(r.Page).Length>0&&
                !new[]{r.Source,r.Page,r.Source+" / p."+r.Page,loc}.Any(v=>protectedSources.Contains(Id(v))),"通常取引資料と別の証跡の使い回しがあります。");
            Add(FormattableString.Invariant($"{loc} / row {r.Row}"));
            Add(FormattableString.Invariant($"{r.Source} / p.{r.Page} / row {r.Row}"));
            Add(FormattableString.Invariant($"{r.Source} / {r.Page} / {r.Row}"));
            Need(f.ConfirmationScope==scope&&f.ConfirmationSecurityName==product.SecurityName&&
                r.Name==product.SecurityName&&r.Currency==scope.Currency&&r.TradeDate==f.TradeDate&&r.SettlementDate==f.SettlementDate&&
                OrdinaryDatesInOrder(f.TradeDate,f.SettlementDate,settled,through)&&
                r.Source==f.LedgerSource&&r.Page==f.Page&&r.Account==f.AccountName&&r.Kind==f.NativeKind&&
                f.PrincipalOnlyAndZeroFeesTaxesInterest&&f.IsActualSecurityPurchaseOrSale,"根拠・決済日・口座・費用内訳が未確定です。");
            var account=r.Account switch {"一般口座"=>Account.General,"特定口座"=>Account.Specific,_=>throw new InvalidDataException("対象外口座。")};
            var kind=r.Kind switch {"買" or "買付" or "定期買付"=>Kind.Buy,"売" or "売付" or "売却"=>Kind.Sell,
                "再投資" or "累投" when scope.Unit==ManualForeignQuantityUnit.EquityShares=>Kind.Reinvest,
                _=>throw new InvalidDataException("利払、配当、償還、特殊取引は自動で売買にしません。")};
            Need(string.IsNullOrWhiteSpace(r.Note)||kind==Kind.Reinvest&&r.Note=="利金・分配金等からの振替","原本備考を個別確認してください。");
            Need(string.IsNullOrEmpty(r.OriginalAmount)||(r.OriginalAmount.Length<=26&&
                System.Text.RegularExpressions.Regex.IsMatch(r.OriginalAmount,@"\A(?:0|[1-9][0-9]{0,12})(?:\.[0-9]{1,12})?\z")&&decimal.TryParse(r.OriginalAmount,
                System.Globalization.NumberStyles.AllowDecimalPoint,System.Globalization.CultureInfo.InvariantCulture,out var recorded)&&
                recorded==f.ForeignTotal),"原本金額欄に未分類の記載があります。");
            var qty=kind==Kind.Sell?r.Sell:r.Buy;var other=kind==Kind.Sell?r.Buy:r.Sell;
            Need(qty==f.Quantity&&(other??0m)==0m&&Small(f.Quantity)&&Small(f.Price)&&
                decimal.Round(f.Price,4)==f.Price&&r.UnitPrice is not <0&&(!r.UnitPrice.HasValue||r.UnitPrice==f.Price)&&
                f.ForeignTotal>0&&Amount(f.ForeignTotal)&&f.YenTotal>0&&Amount(f.YenTotal)&&
                r.ForeignAmount==f.ForeignTotal&&r.YenAmount==f.YenTotal&&
                f.Quantity*f.Price==f.ForeignTotal*product.QuantityPerQuote,"額面／株数・実際の両通貨額・単価表示が一致しません。");
            return new Trade(key.Name,key.Currency,account,f.TradeDate,kind,f.Quantity,f.ForeignTotal,f.YenTotal,null,loc,r.Row){Receipt=f.SettlementDate};
    }
    static string? Folio(string s)
    {
        // Normalize P.10 / p10 / 010 only to detect ambiguity, never to supply a missing page.
        var n=s.StartsWith("P.",StringComparison.Ordinal)?s[2..]:s.StartsWith("P",StringComparison.Ordinal)?s[1..]:s;
        n=n.TrimStart(' ');
        if(n.Length is <1 or >32||!n.All(char.IsAsciiDigit))return null;
        var canonical=n.TrimStart('0');return canonical.Length==0?null:canonical;
    }

    // Each fill already requires a unique confirmation locator. Two explicit
    // page-only citations cannot establish different evidence by spelling the
    // same physical folio differently. Do not infer a page from a free-form
    // locator or collapse separately identified rows/fields on a page.
    static void CheckDistinctSequentialReceiptPages(IEnumerable<DocumentedFxFill> fills)
    {
        var pages=new HashSet<(string Document,string Page)>();
        foreach(var f in fills)
        {
            var parts=Id(f.ConfirmationSource).Split('/').Select(x=>x.Trim()).ToArray();
            if(parts.Length!=2||parts[0].Length==0)continue;
            var page=Folio(parts[1]);
            if(page!=null)Need(pages.Add((parts[0],page)),
                "異なる約定確認票に同じ原本資料・数値頁が使われています。頁の表記だけで区別せず、独立した照合箇所を指定してください。");
        }
    }

    // Primary observations and independent settlement receipts cannot be the same page.
    // Compare only named documents in this already-selected sequence. No source is opened here.
    // Same-document reuse requires an explicitly different numeric page; unreadable folios HOLD.
    static void CheckSequentialConfirmationPages(IEnumerable<(string Source,string Page)> observations,string worksheet,
        IEnumerable<DocumentedFxFill> fills,string conflict)
    {
        static string Locator(string s)=>string.Join("/",Id(s).Split('/').Select(part=>part.Trim()));
        var sources=new Dictionary<string,HashSet<string?>>(StringComparer.Ordinal);
        var sheet=Locator(worksheet);
        foreach(var h in observations)
        {
            var doc=Locator(h.Source);var page=Folio(Locator(h.Page));
            foreach(var key in new[]{doc,sheet+"/"+doc})
            {
                if(!sources.TryGetValue(key,out var pages))sources.Add(key,pages=new());
                pages.Add(page);
            }
        }
        foreach(var f in fills)
        {
            var role=Locator(f.ConfirmationSource);
            // Only a full name or a prefix ending at a slash can designate a primary
            // document. Look those keys up directly; do not scan up to 8,192 keys per fill.
            Need(!sources.ContainsKey(role),conflict);
            for(int i=role.IndexOf('/');i>=0;i=role.IndexOf('/',i+1))
            {
                if(!sources.TryGetValue(role[..i],out var pages))continue;
                var page=Folio(role[(i+1)..]);
                Need(page!=null&&!pages.Contains(null)&&!pages.Contains(page),conflict);
            }
        }
    }
    // The underlying moving-average reference can round a positive exact
    // partial-sale allocation down to Decimal zero. Matching endpoint book
    // balances do not prove that either currency had zero acquisition cost.
    // Keep all existing positive allocations and the exact documented inputs;
    // do not invent an alternative rounding policy or promote a filing result.
    static EventResult ApplyDocumentedOrdinary(SecurityKey key,Opening general,Opening specific,Trade t)
    {
        var before=t.Account==Account.General?general:specific;
        var result=SpecialCalculation.Run(key,general,specific,
            [new OrdinaryEvent(t.Date,t.Row,FormattableString.Invariant($"{t.Source} / row {t.Row}"),t)]);
        if(t.Kind==Kind.Sell)
        {
            decimal foreignBasis=t.Quantity==before.Quantity?before.ForeignCost:
                before.ForeignCost*t.Quantity/before.Quantity;
            Need(foreignBasis>0m&&result.Details.Single().SaleCost is >0m,
                "通常売付の正の取得費が計算精度で0になりました。両通貨の原本金額・精度を確認してください。");
        }
        return result;
    }

    // Prior period: confirmed transfer(s) only. Following period: ordinary trades only, two adjacent
    // independently observed cutoffs. Interleaving a transfer and a trade in one period is NOT supported.
    public static FxProductPeriodReference Replay(WorkStore store,NativePreview transferPeriod,ManualFxReferenceScope scope,
        FxReviewCursor expectedHead,IReadOnlyList<ManualFxReferenceCut> transferCuts,DocumentedFxProduct product,
        NativePreview ordinaryPeriod,ManualFxReferenceCut opening,ManualFxReferenceCut closing,
        IReadOnlyList<DocumentedFxFill> confirmations,bool allSourceRecordsAndNoOtherMovementsChecked)
    {
        Need(allSourceRecordsAndNoOtherMovementsChecked,"全口座・対象期間の原本と未記載取引がないことを確認してください。");
        var prior=Freeze(transferPeriod);var p=Freeze(ordinaryPeriod);var cuts=transferCuts.ToArray();var fills=confirmations.ToArray();
        var openingResult=ManualFxReferenceReplay.ReplayProductTransfers(store,prior,scope,expectedHead,cuts,product,true);
        Need(opening==cuts[^1]&&opening.Cut.Date==openingResult.Through&&opening.Scope==scope&&
            opening.General==openingResult.General&&opening.Specific==openingResult.Specific&&
            closing.Scope==scope&&closing.Cut.Date>opening.Cut.Date&&Balance(closing.General)&&Balance(closing.Specific)&&
            closing.Cut.General==closing.General.Quantity&&closing.Cut.Specific==closing.Specific.Quantity,
            "連続する同一銘柄・同一口座の期首・期末資料と保存済み移管後の三軸が必要です。");
        var securities=p.Securities.Where(s=>s.Code==scope.Code).ToArray();
        Need(securities.Length==1&&securities[0].Name==product.SecurityName&&p.CheckComplete&&p.CheckIssues.Count==0&&
            p.Checks.All(c=>c.Matches),"対象銘柄と独立した全数量照合が必要です。");
        var dates=p.Holdings.Select(h=>h.Date).Distinct().Order().ToArray();
        Need(dates.SequenceEqual(new[]{opening.Cut.Date,closing.Cut.Date}),"次期間の2基準日に限定します。");
        CheckOriginalCutoffs(p,product,scope,[opening,closing]);
        CheckHeader(p,scope,product.SecurityName,product.OrdinaryHeader);
        var priorEndpoint=prior.Holdings.Single(x=>x.Code==scope.Code&&x.Date==opening.Cut.Date);
        var nextEndpoint=p.Holdings.Single(x=>x.Code==scope.Code&&x.Date==opening.Cut.Date);
        Need(priorEndpoint==nextEndpoint,"前期間の最終原本と次期間の開始原本が同じ観測行ではありません。");
        var uniqueCutSources=new HashSet<(string,string)>();
        // The shared opening row was compared in full above. All other selected dates
        // must map to distinct physical pages, not distinct spellings of the same page.
        // Normalize only locator separators and positive decimal folios; never infer
        // a page from an opaque label or from the holding date/amount.
        foreach(var cutRow in prior.Holdings.Where(x=>x.Code==scope.Code).Concat(p.Holdings.Where(x=>x.Code==scope.Code&&x.Date!=opening.Cut.Date)))
        {
            var doc=string.Join("/",Id(cutRow.Source).Split('/').Select(part=>part.Trim()));
            // FormKC also folds circled/superscript digits. They are not evidence of a
            // physical folio. Permit only plain decimal tokens and their width forms.
            var raw=cutRow.Page;
            var plain=raw!=null&&raw.All(ch=>char.IsAsciiDigit(ch)||ch is >= '０' and <= '９'
                or 'P' or 'p' or 'Ｐ' or 'ｐ' or '.' or '．' or ' ' or '　');
            var page=plain?Folio(Id(raw!)):null;
            Need(page!=null&&uniqueCutSources.Add((doc,page)),"基準日ごとに異なる原本資料・正の数値頁が必要です。表記だけ異なる同一頁は使用できません。");
        }
        var h=p.Holdings.Where(x=>x.Code==scope.Code).OrderBy(x=>x.Date).ToArray();
        var s=securities[0];var checks=p.Checks.Where(c=>c.Code==scope.Code).ToArray();
        Need(h.Length==2&&h.Select(x=>x.Date).SequenceEqual(dates)&&
            h.All(x=>x.Name==product.SecurityName&&Id(x.Source).Length>0&&Id(x.Page).Length>0&&string.IsNullOrWhiteSpace(x.Note)&&!Special(x.OriginalQuantity))&&
            h[0].Quantity==opening.General.Quantity+opening.Specific.Quantity&&h[1].Quantity==closing.General.Quantity+closing.Specific.Quantity&&
            s.Opening==h[0].Quantity&&s.Closing==h[1].Quantity&&checks.Length==1&&checks[0].Date==dates[1]&&
            checks[0].Prior==s.Opening&&checks[0].Closing==s.Closing,"全体残高・独立残高明細の連続性が不足しています。");
        var rows=p.Rows.Where(r=>r.Code==scope.Code).OrderBy(r=>r.TradeDate).ThenBy(r=>r.Row).ToArray();
        Need(rows.Length is >0 and <=4096&&rows.Length==s.TradeCount&&rows.Length==fills.Length&&
            fills.All(f=>f!=null)&&fills.Select(f=>f.Row).Distinct().Count()==fills.Length&&
            rows.Select(r=>r.Row).Distinct().Count()==rows.Length&&rows.Select(r=>r.Row).ToHashSet().SetEquals(fills.Select(f=>f.Row)),
            "各原本行に独立した約定確認が1対1で必要です。");
        var protectedSources=new HashSet<string>(StringComparer.Ordinal){Id(product.TermsSource)};
        void Add(string x)=>Need(protectedSources.Add(Id(x)),"異なる役割の証跡に同じ原本箇所は使えません。");
        Add(product.TransferHeader.IdentitySource);Add(product.OrdinaryHeader.IdentitySource);
        foreach(var cut in cuts.Append(closing)){ Add(cut.Cut.Evidence);Add(cut.GeneralCostSource);Add(cut.SpecificCostSource); }
        var state=store.RestoreFxReviewForReference(scope.OwnerKey,scope.Code,prior,true,expectedHead);
        foreach(var e in state.Active.Values){ Add(e.Basis.Source);Add(e.Debit.Source);Add(e.Credit.Source);Add(e.Basis.ForeignProof!.ContinuitySource!); }
        CheckSequentialConfirmationPages(prior.Holdings.Where(x=>x.Code==scope.Code).Concat(h).Select(x=>(x.Source,x.Page)),
            NativeLedger.Holdings,fills,"約定確認票が残高資料と同じ頁、または別の頁として識別できません。独立した確認箇所を指定してください。");
        // Bind every selected ordinary source page before applying any documented fill.
        CheckSequentialConfirmationPages(rows.Select(x=>(x.Source,x.Page)),NativeLedger.Integrated,fills,
            "約定確認票が取引原本と同じ頁、または別の頁として識別できません。独立した確認箇所を指定してください。");
        var byId=fills.ToDictionary(f=>f.Row);
        foreach(var f in fills)Add(f.ConfirmationSource);
        CheckDistinctSequentialReceiptPages(fills);
        // All independently required roles above already have distinct
        // exact IDs. An explicit document/page-only citation also cannot
        // be reused across terms, account identity, basis, costs or receipt
        // by spelling its positive numeric page differently.
        // Opaque or explicitly row-qualified citations are not interpreted.
        var rolePages=new HashSet<(string Document,string Page)>();
        foreach(var id in protectedSources)
        {
            var parts=id.Split('/').Select(x=>x.Trim()).ToArray();
            if(parts.Length!=2||parts[0].Length==0)continue;
            var page=Folio(parts[1]);
            if(page!=null)Need(rolePages.Add((parts[0],page)),
                "異なる役割の証跡に同じ原本資料・数値頁は使えません。");
        }
        var key=new SecurityKey(product.SecurityName+" ["+scope.Code+"]",scope.Currency);
        Opening general=opening.General,specific=opening.Specific;DateOnly settled=opening.Cut.Date;
        foreach(var r in rows)
        {
            var f=byId[r.Row];var t=ReadFill(r,f,scope,product,key,settled,closing.Cut.Date,protectedSources);
            var r2=ApplyDocumentedOrdinary(key,general,specific,t);
            general=r2.General;specific=r2.Specific;settled=f.SettlementDate;
        }
        Need(general==closing.General&&specific==closing.Specific,"両口座の数量・外貨簿価・円貨簿価が期末原本と一致しません。");
        Need(store.RestoreFxReviewForReference(scope.OwnerKey,scope.Code,prior,true,expectedHead).Head==expectedHead,"履歴版が変わりました。再計算してください。");
        return new(expectedHead,closing.Cut.Date,general,specific,openingResult.ConfirmedTransfers,rows.Length,scope.Unit);
    }
}
