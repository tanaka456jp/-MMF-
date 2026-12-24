namespace Mmf.Core;

// Only same-owner, explicitly confirmed carryover basis. Not a tax determination.
// Ordinary foreign trades use explicit ledger yen first, otherwise exact-day confirmed public FX.
public record InternalBasis(int OutRow,int InRow,DateOnly Date,decimal ForeignCost,decimal YenCost,string BasisEvidence);
public record InternalGroupBasis(int[] OutRows,int[] InRows,DateOnly Date,decimal ForeignCost,decimal YenCost,string BasisEvidence);
public record InternalRateOverride(int Row,FxType Type,decimal? Specified,string Evidence);
public record CorporateActionBasis(DateOnly Date,int[] Rows,decimal Numerator,decimal Denominator,decimal GeneralAfter,decimal SpecificAfter,string RatioEvidence);
public record InternalFxResult(ExternalHistoryResult History,IReadOnlyList<FxResolution> Rates);
public static class InternalHistory
{
    static bool EligibleRate(NativeTrade t)=>t.Kind is not ("お預り" or "お引出し")&&t.Currency!="JPY"&&t.YenAmount==null;
    static Dictionary<int,InternalRateOverride> OverrideMap(NativePreview p,string code,IEnumerable<InternalRateOverride>? overrides)
    {
        var items=(overrides??[]).ToArray();
        var eligible=p.Rows.Where(t=>t.Code==code&&EligibleRate(t)).Select(t=>t.Row).ToHashSet();
        if(items.Select(x=>x.Row).Distinct().Count()!=items.Length||items.Any(x=>!eligible.Contains(x.Row)||
            !Enum.IsDefined(x.Type)||x.Specified is <=0||string.IsNullOrWhiteSpace(x.Evidence)||x.Evidence.Length>500))
            throw new InvalidDataException("個別為替の対象行・区分・正のレート・根拠資料を確認してください。原本円貨額と移管取得費は変更できません。");
        return items.ToDictionary(x=>x.Row);
    }
    public static int[] RequiredYears(NativePreview p,string code,IEnumerable<InternalRateOverride>? overrides=null)
    {
        var map=OverrideMap(p,code,overrides);
        return p.Rows.Where(t=>t.Code==code&&EligibleRate(t)&&map.GetValueOrDefault(t.Row)?.Specified==null)
            .Select(t=>(t.TradeDate??throw new InvalidDataException("約定日を確認してください。")).Year).Distinct().Order().ToArray();
    }
    public static ExternalHistoryResult Run(NativePreview p,string code,Opening general,Opening specific,
        IEnumerable<InternalBasis> confirmedPairs,bool confirmed)=>
        RunWithFx(p,code,general,specific,confirmedPairs,confirmed,new FxTable([])).History;
    public static InternalFxResult RunWithFx(NativePreview p,string code,Opening general,Opening specific,
        IEnumerable<InternalBasis> confirmedPairs,bool confirmed,FxTable table,IEnumerable<InternalRateOverride>? overrides=null,IEnumerable<InternalGroupBasis>? confirmedGroups=null,IEnumerable<ExternalBasis>? confirmedExternal=null,IEnumerable<CorporateActionBasis>? confirmedCorporateActions=null)
    {
        void Need(bool ok,string message){if(!ok)throw new InvalidDataException(message);}
        // A reported reconciliation row is not proof of the selected code's
        // independently observed quantities. Retain the same captured input for replay.
        p=p with {Securities=p.Securities.ToArray(),Rows=p.Rows.ToArray(),Holdings=p.Holdings.ToArray(),
            Checks=p.Checks.ToArray(),CheckIssues=p.CheckIssues.ToArray()};
        Need(confirmed&&p.CheckComplete&&p.CheckIssues.Count==0&&p.Checks.All(x=>x.Matches),
            "同一所有者・取得費引継ぎの適否・原本金額・日付・順序を確認してください。");
        var securities=p.Securities.Where(x=>x.Code==code).ToArray();
        Need(securities.Length==1,"銘柄を一意に選択してください。");
        var s=securities.Single();
        var rows=p.Rows.Where(x=>x.Code==code).ToArray();
        var dates=p.Holdings.Select(x=>x.Date).Distinct().Order().ToArray();
        var currencies=rows.Select(x=>x.Currency).Distinct().ToArray();
        Need(rows.Length>0&&rows.Length==s.TradeCount&&rows.Select(x=>x.Row).Distinct().Count()==rows.Length&&
            rows.All(x=>x.Row>0&&!string.IsNullOrWhiteSpace(x.Source)&&!string.IsNullOrWhiteSpace(x.Page))&&
            dates.Length>=2&&currencies.Length==1,"全明細・期間・通貨・出典を確認してください。");
        var map=OverrideMap(p,code,overrides);
        var currency=currencies.Single();
        Need(currency=="JPY"||MurcAnnual.SupportedCurrencies.Contains(currency),"未対応通貨です。");
        Need(s.Opening.HasValue&&s.Closing.HasValue&&general.Quantity+specific.Quantity==s.Opening,"原本期首数量が一致しません。");
        Need(WorkStore.InventoryChain(securities,rows,p.Holdings.Where(h=>h.Code==code).ToArray(),
            p.Checks.Where(c=>c.Code==code).ToArray(),dates),
            "原本基準日ごとの残高明細と取引・照合結果が一致しません。");
        var legs=rows.Where(x=>x.Kind is "お預り" or "お引出し").Select(x=>x.Row).ToHashSet();
        var candidates=TransferReviewService.Assess(p).Pairs.Where(x=>x.Code==code).ToArray();
        var input=confirmedPairs.ToArray();
        var groups=(confirmedGroups??[]).ToArray();var external=(confirmedExternal??[]).ToArray();
        var corporate=(confirmedCorporateActions??[]).ToArray();
        Need(corporate.All(x=>x.Rows!=null&&x.Rows.Length>0)&&corporate.Select(x=>x.Date).Distinct().Count()==corporate.Length,"分割・併合の原本行と効力日を確認してください。");
        Need(groups.All(x=>x.OutRows!=null&&x.InRows!=null&&x.OutRows.Length>0&&x.InRows.Length>0),"手動移管の原本行を確認してください。");
        var consumed=input.SelectMany(x=>new[]{x.OutRow,x.InRow}).Concat(groups.SelectMany(x=>x.OutRows.Concat(x.InRows))).Concat(external.Select(x=>x.Row)).Concat(corporate.SelectMany(x=>x.Rows)).ToArray();
        Need(legs.Count>0&&consumed.Length==consumed.Distinct().Count()&&legs.SetEquals(consumed)&&
            (groups.Length>0||candidates.Length==input.Length)&&input.Length+groups.Length+corporate.Length>0,"すべての入出庫・分割併合を重複なく確認してください。");
        // A manually aggregated transfer is an atomic event. Do not assume
        // ordering if its raw row interval interleaves with another transfer.
        var spans=input.Select(x=>(x.Date,First:Math.Min(x.OutRow,x.InRow),Last:Math.Max(x.OutRow,x.InRow),Manual:false))
            .Concat(groups.Select(x=>(x.Date,First:x.OutRows.Concat(x.InRows).Min(),Last:x.OutRows.Concat(x.InRows).Max(),Manual:true)))
            .Concat(external.Select(x=>(x.Date,First:x.Row,Last:x.Row,Manual:true)))
            .Concat(corporate.Select(x=>(x.Date,First:x.Rows.Min(),Last:x.Rows.Max(),Manual:true))).ToArray();
        for(int a=0;a<spans.Length;a++)for(int b=a+1;b<spans.Length;b++)
            if((spans[a].Manual||spans[b].Manual)&&spans[a].Date==spans[b].Date&&spans[a].First<=spans[b].Last&&spans[b].First<=spans[a].Last)
                throw new InvalidDataException("同日移管の原本行順序が交錯しています。移管順序を別途確認してください。");
        var key=new SecurityKey(s.Name+" ["+s.Code+"]",currency);
        var events=new List<SecurityEvent>();var rates=new List<FxResolution>();
        foreach(var x in input)
        {
            var pair=candidates.SingleOrDefault(y=>y.OutRow==x.OutRow&&y.InRow==x.InRow);
            Need(pair!=null,"一意の移管候補ではありません。");
            Need((pair!.Out.TradeDate==null||pair.Out.TradeDate==x.Date)&&(pair.In.TradeDate==null||pair.In.TradeDate==x.Date),
                "移管日と原本約定日の相違を確認してください。");
            events.Add(TransferReviewService.Confirm(p,x.OutRow,x.InRow,x.Date,Math.Min(x.OutRow,x.InRow),x.ForeignCost,x.YenCost,x.BasisEvidence,confirmed));
        }
        foreach(var x in groups)
            events.Add(TransferReviewService.ConfirmGroup(p,x.OutRows,x.InRows,x.Date,x.ForeignCost,x.YenCost,x.BasisEvidence,confirmed));
        foreach(var x in external)
        {
            var foreignCost=currency=="JPY"?x.YenCost:x.ForeignCost??throw new InvalidDataException("外部移管の外貨取得費が必要です。");
            Need(currency!="JPY"||x.ForeignCost==null||x.ForeignCost==x.YenCost,"円建て外部移管の取得費が一致しません。");
            events.Add(TransferReviewService.ConfirmExternal(p,x.Row,x.Date,x.Row,foreignCost,x.YenCost,x.BasisEvidence,x.CounterpartyEvidence,confirmed));
        }
        foreach(var t in rows)
        {
            InvalidDataException Error(string msg)=>new($"{t.Row}行：{msg}");
            if(t.SettlementDate is not DateOnly settlement||settlement<=dates[0]||settlement>dates[^1])throw Error("受渡日・収録期間を確認");
            if(legs.Contains(t.Row))continue;
            if(t.TradeDate is not DateOnly day||day<=dates[0]||day>settlement)throw Error("約定日を確認");
            // Avoid inventing the order between a transfer and an unsettled trade.
            if(spans.Any(x=>x.Date>=day&&x.Date<=settlement))throw Error("移管日と約定・受渡期間が重複。別途確認");
            var account=t.Account switch {"一般口座"=>Account.General,"特定口座"=>Account.Specific,_=>throw Error("未対応口座")};
            var kind=t.Kind switch {"買" or "買付" or "自動買付" or "定期買付"=>Kind.Buy,"再投資" or "累投"=>Kind.Reinvest,
                "売" or "売付" or "売却" or "自動解約"=>Kind.Sell,_=>throw Error("未対応特殊取引")};
            var note=t.Note.Replace("利金・分配金等からの振替","",StringComparison.Ordinal);
            if(new[]{"移管","振替","分割","併合","交換","現物","出庫","入庫","訂正","取消","資本払戻","元本払戻"}.Any(note.Contains))throw Error("特殊取引の備考");
            var buy=t.Buy??0;var sell=t.Sell??0;
            var foreign=currency=="JPY"?t.YenAmount:t.ForeignAmount;
            if((kind==Kind.Sell?(sell<=0||buy!=0):(buy<=0||sell!=0))||t.YenAmount is <=0||foreign is null or <=0||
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
        // Resolve each corporate action using the balance immediately before its
        // effective date. Replay disjoint intervening segments; the complete
        // final replay below independently checks global ordering and evidence.
        var ordered=events.OrderBy(x=>x.Date).ThenBy(x=>x.Sequence).ToArray();
        int next=0;var priorGeneral=general;var priorSpecific=specific;
        foreach(var action in corporate.OrderBy(x=>x.Date))
        {
            int first=next;
            while(next<ordered.Length&&ordered[next].Date<action.Date)next++;
            var preceding=SpecialCalculation.Run(key,priorGeneral,priorSpecific,ordered.Skip(first).Take(next-first));
            var split=CorporateActionReview.Confirm(p,code,action.Date,action.Rows,preceding.General,preceding.Specific,
                action.Numerator,action.Denominator,action.GeneralAfter,action.SpecificAfter,action.RatioEvidence,confirmed);
            events.Add(split);
            priorGeneral=preceding.General with {Quantity=split.GeneralAfter};
            priorSpecific=preceding.Specific with {Quantity=split.SpecificAfter};
        }
        Need(events.Count+consumed.Length-input.Length-groups.Length-external.Length-corporate.Length==rows.Length,"未処理明細があります。");
        // Independently reconcile every settlement checkpoint against raw rows,
        // not the tax/contract-date cost calculation.
        var checkpoints=p.Checks.Where(x=>x.Code==code).OrderBy(x=>x.Date).ToArray();
        Need(checkpoints.Length==dates.Length-1&&checkpoints.Select(x=>x.Date).SequenceEqual(dates.Skip(1)),"原本残高照合期間が不足しています。");
        decimal prior=s.Opening!.Value;
        var from=dates[0];
        foreach(var cp in checkpoints)
        {
            var delta=rows.Where(x=>x.SettlementDate>from&&x.SettlementDate<=cp.Date).Sum(x=>(x.Buy??0)-(x.Sell??0));
            Need(cp.Prior==prior&&cp.Delta==delta&&cp.Closing==prior+delta,"期間別原本残高が一致しません。");
            prior=cp.Closing;from=cp.Date;
        }
        var result=SpecialCalculation.Run(key,general,specific,events.OrderBy(x=>x.Date).ThenBy(x=>x.Sequence));
        Need(prior==s.Closing&&result.General.Quantity+result.Specific.Quantity==s.Closing,"計算後の数量が原本期末と一致しません。");
        return new(new(key,dates[0],dates[^1],result),rates.OrderBy(x=>x.Trade.Date).ThenBy(x=>x.Trade.Row).ToArray());
    }
}
