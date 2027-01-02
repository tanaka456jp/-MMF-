namespace Mmf.Core;

public record ExternalBasis(int Row,DateOnly Date,decimal YenCost,string BasisEvidence,string CounterpartyEvidence)
{
    public decimal? ForeignCost {get;init;}
}
public record ExternalRateOverride(int Row,FxType Type,decimal? Specified,string Evidence);
public record ExternalFxResult(ExternalHistoryResult History,IReadOnlyList<FxResolution> Rates);
public record ExternalHistoryResult(SecurityKey Key,DateOnly Start,DateOnly End,EventResult Result);
public static class ExternalHistory
{
    // Ordinary trades and explicitly verified same-owner external custody transfers; legacy Run remains JPY-only.
    // Every original row must be consumed. No skipped transactions, inferred dates, or tax determination.
    public static ExternalHistoryResult Run(NativePreview p,string code,Opening general,Opening specific,
        IEnumerable<ExternalBasis> confirmedLegs,bool confirmed)=>
        RunCore(p,code,general,specific,confirmedLegs,confirmed,new FxTable([]),true).History;
    static bool EligibleRate(NativeTrade t)=>t.Kind is not ("お預り" or "お引出し")&&t.Currency!="JPY"&&t.YenAmount==null;
    static Dictionary<int,ExternalRateOverride> OverrideMap(NativePreview p,string code,IEnumerable<ExternalRateOverride>? overrides)
    {
        var items=(overrides??[]).ToArray();
        var eligible=p.Rows.Where(t=>t.Code==code&&EligibleRate(t)).Select(t=>t.Row).ToHashSet();
        if(items.Select(x=>x.Row).Distinct().Count()!=items.Length||items.Any(x=>!eligible.Contains(x.Row)||
            !Enum.IsDefined(x.Type)||x.Specified is <=0||string.IsNullOrWhiteSpace(x.Evidence)||x.Evidence.Length>500))
            throw new InvalidDataException("個別為替の対象行・区分・正のレート・根拠資料を確認してください。原本円貨額と移管取得費は変更できません。");
        return items.ToDictionary(x=>x.Row);
    }
    public static int[] RequiredYears(NativePreview p,string code,IEnumerable<ExternalRateOverride>? overrides=null)
    {
        var map=OverrideMap(p,code,overrides);
        return p.Rows.Where(t=>t.Code==code&&EligibleRate(t)&&map.GetValueOrDefault(t.Row)?.Specified==null)
            .Select(t=>(t.TradeDate??throw new InvalidDataException("約定日を確認してください。")).Year).Distinct().Order().ToArray();
    }
    public static ExternalFxResult RunWithFx(NativePreview p,string code,Opening general,Opening specific,
        IEnumerable<ExternalBasis> confirmedLegs,bool confirmed,FxTable table,IEnumerable<ExternalRateOverride>? overrides=null)=>
        RunCore(p,code,general,specific,confirmedLegs,confirmed,table,false,overrides);
    static ExternalFxResult RunCore(NativePreview p,string code,Opening general,Opening specific,
        IEnumerable<ExternalBasis> confirmedLegs,bool confirmed,FxTable table,bool legacy,IEnumerable<ExternalRateOverride>? overrides=null)
    {
        void Need(bool ok,string message){if(!ok)throw new InvalidDataException(message);}
        // Use a single array snapshot for source checks and subsequent replay.
        // Legacy JPY snapshots remain on their historical reference route.
        if(!legacy)p=p with {Securities=p.Securities.ToArray(),Rows=p.Rows.ToArray(),Holdings=p.Holdings.ToArray(),
            Checks=p.Checks.ToArray(),CheckIssues=p.CheckIssues.ToArray()};
        Need(confirmed && p.CheckComplete && p.CheckIssues.Count==0 && p.Checks.All(x=>x.Matches),"原本数量・金額・手数料・日付・同日順序を確認してください。");
        var securities=p.Securities.Where(s=>s.Code==code).ToArray();
        Need(securities.Length==1,"銘柄コードを確認してください。");
        var s=securities.Single();
        var rows=p.Rows.Where(t=>t.Code==code).ToArray();
        var dates=p.Holdings.Select(h=>h.Date).Distinct().Order().ToArray();
        var currencies=rows.Select(t=>t.Currency).Distinct().ToArray();
        Need(dates.Length>=2 && rows.Length>0 && rows.Length==s.TradeCount &&
            currencies.Length==1 && rows.Select(t=>t.Row).Distinct().Count()==rows.Length,
            "単一通貨・全明細の一意性・原本期間を確認してください。");
        var currency=currencies.Single();var map=OverrideMap(p,code,overrides);
        Need(currency=="JPY"||(!legacy&&MurcAnnual.SupportedCurrencies.Contains(currency)),"未対応通貨です。");
        if(!legacy)Need(rows.All(t=>t.Row>0&&!string.IsNullOrWhiteSpace(t.Source)&&!string.IsNullOrWhiteSpace(t.Page)),"原本行・出典を確認してください。");
        Need(s.Opening.HasValue && s.Closing.HasValue && general.Quantity+specific.Quantity==s.Opening,
            "原本期首数量と口座別入力の合計が一致しません。");
        if(!legacy)Need(WorkStore.InventoryChain(securities,rows,p.Holdings.Where(h=>h.Code==code).ToArray(),
            p.Checks.Where(c=>c.Code==code).ToArray(),dates),
            "原本基準日ごとの残高明細と取引・照合結果が一致しません。");
        var legRows=rows.Where(t=>t.Kind is "お預り" or "お引出し").Select(t=>t.Row).ToHashSet();
        Need(legRows.Count>0,"外部入出庫の明細がありません。");
        var input=confirmedLegs.ToArray();
        Need(input.Select(x=>x.Row).Distinct().Count()==input.Length && legRows.SetEquals(input.Select(x=>x.Row)),
            "すべての入出庫明細について確認済み簿価を入力してください。");
        var byRow=input.ToDictionary(x=>x.Row);
        var key=new SecurityKey(s.Name+" ["+s.Code+"]",currency);
        var events=new List<SecurityEvent>();var rates=new List<FxResolution>();
        foreach(var t in rows)
        {
            InvalidDataException Error(string msg)=>new($"{t.Row}行：{msg}");
            if(t.SettlementDate is not DateOnly settlement || settlement<=dates[0] || settlement>dates[^1])
                throw Error("原本期間・受渡日不明");
            if(byRow.TryGetValue(t.Row,out var basis))
            {
                var foreignCost=currency=="JPY"?basis.YenCost:basis.ForeignCost??throw Error("確認済み外貨取得費が必要です。");
                if(currency=="JPY"&&basis.ForeignCost.HasValue&&basis.ForeignCost!=basis.YenCost)throw Error("円建て取得費が一致しません。");
                events.Add(TransferReviewService.ConfirmExternal(p,t.Row,basis.Date,t.Row,foreignCost,basis.YenCost,basis.BasisEvidence,basis.CounterpartyEvidence,confirmed));
                continue;
            }
            if(t.TradeDate is not DateOnly day || day<=dates[0] || day>settlement)
                throw Error("約定日を確認");
            if(!legacy&&input.Any(x=>x.Date>=day&&x.Date<=settlement))throw Error("外部移管日と約定・受渡期間が重複。別途確認");
            var account=t.Account switch {"一般口座"=>Account.General,"特定口座"=>Account.Specific,_=>throw Error("未対応口座")};
            var kind=t.Kind switch {"買" or "買付" or "自動買付" or "定期買付"=>Kind.Buy,"再投資" or "累投"=>Kind.Reinvest,
                "売" or "売付" or "売却" or "自動解約"=>Kind.Sell,_=>throw Error("未対応特殊取引："+t.Kind)};
            var note=t.Note.Replace("利金・分配金等からの振替","",StringComparison.Ordinal);
            if(new[]{"移管","振替","分割","併合","交換","現物","出庫","入庫","訂正","取消","資本払戻","元本払戻"}.Any(note.Contains))
                throw Error("特殊取引の備考");
            var buy=t.Buy??0;var sell=t.Sell??0;
            var foreign=currency=="JPY"?t.YenAmount:t.ForeignAmount;
            if((kind==Kind.Sell?(sell<=0||buy!=0):(buy<=0||sell!=0)) || foreign is null or <=0 ||t.YenAmount is <=0||
                (currency=="JPY"&&t.ForeignAmount!=null&&t.ForeignAmount!=t.YenAmount))throw Error("数量・確認済み取引額不明");
            string evidence=$"{NativeLedger.Integrated} / {t.Source} / p.{t.Page} / row {t.Row}";
            var trade=new Trade(key.Name,currency,account,day,kind,kind==Kind.Sell?sell:buy,foreign.Value,t.YenAmount,null,evidence,t.Row);
            var choice=map.GetValueOrDefault(t.Row);
            var resolved=table.Resolve(trade,choice?.Type,choice?.Specified);
            if(choice!=null)resolved=resolved with {Source=resolved.Source+" / 指定根拠："+choice.Evidence};
            if(resolved.Issue!=null||resolved.Yen is not >0)throw Error("当日の公表為替または原本円貨額を確認してください。");
            rates.Add(resolved);
            events.Add(new OrdinaryEvent(day,t.Row,evidence,trade with {Yen=resolved.Yen}));
        }
        if(!legacy)
        {
            var checkpoints=p.Checks.Where(x=>x.Code==code).OrderBy(x=>x.Date).ToArray();
            Need(checkpoints.Length==dates.Length-1&&checkpoints.Select(x=>x.Date).SequenceEqual(dates.Skip(1)),"原本残高照合期間が不足しています。");
            decimal prior=s.Opening!.Value;var from=dates[0];
            foreach(var cp in checkpoints)
            {
                var delta=rows.Where(x=>x.SettlementDate>from&&x.SettlementDate<=cp.Date).Sum(x=>(x.Buy??0)-(x.Sell??0));
                Need(cp.Prior==prior&&cp.Delta==delta&&cp.Closing==prior+delta,"期間別原本残高が一致しません。");
                prior=cp.Closing;from=cp.Date;
            }
            Need(prior==s.Closing,"原本期末数量が一致しません。");
        }
        var result=SpecialCalculation.Run(key,general,specific,events.OrderBy(e=>e.Date).ThenBy(e=>e.Sequence));
        Need(result.General.Quantity+result.Specific.Quantity==s.Closing,"計算後の数量が原本期末と一致しません。");
        return new(new(key,dates[0],dates[^1],result),rates.OrderBy(x=>x.Trade.Date).ThenBy(x=>x.Trade.Row).ToArray());
    }
}
