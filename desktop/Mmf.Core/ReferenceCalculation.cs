namespace Mmf.Core;

// Reference only. No tax rounding or unsupported corporate actions.
public record CalculatedTrade(FxResolution Fx, Balance Balance)
{
    public string Security=>Fx.Trade.Security;
    public string Currency=>Fx.Trade.Currency;
    public string AccountName=>Fx.Trade.AccountName;
    public DateOnly Date=>Fx.Trade.Date;
    public string KindName=>Fx.Trade.KindName;
    public decimal Quantity=>Balance.Quantity;
    public decimal YenCost=>Balance.YenCost;
    public decimal? UnitCost=>Balance.UnitCost;
    public decimal? SaleCost=>Balance.SaleCost;
    public decimal? Gain=>Balance.Gain;
    public decimal? Rate=>Fx.Rate;
    public decimal? Yen=>Fx.Yen;
    public string FxSource=>Fx.Source;
}
public record AccountSummary(AccountKey Key,Opening Opening,decimal Quantity,decimal ForeignCost,decimal YenCost,decimal SaleCost,decimal Gain)
{
    public string Security=>Key.Security.Name;
    public string Currency=>Key.Security.Currency;
    public string AccountName=>Key.Account==Account.General?"一般口座":"特定口座";
    public decimal? UnitCost=>Quantity==0?null:YenCost/Quantity;
}
public record ReferenceResult(IReadOnlyList<AccountSummary> Accounts,IReadOnlyList<CalculatedTrade> Details);
public static class ReferenceCalculation
{
    public static ReferenceResult Run(Preview preview, Selection selection, IReadOnlyDictionary<AccountKey,Opening> openings,
        FxTable table,IReadOnlyDictionary<(string Source,int Row),FxOverride> overrides)
    {
        if(preview.Issues.Count>0 || preview.Native!=null || (preview.RequestId!=null && !preview.RequestVerified))
            throw new InvalidDataException("取込・依頼照合の要確認事項を解消してください。");
        BondPreparation.Verify(preview);
        NativeCalculation.Verify(preview);
        var verified=Scope.Select(preview,selection.Start,selection.End,selection.Keys);
        if(!verified.Keys.SequenceEqual(selection.Keys) || !verified.Trades.SequenceEqual(selection.Trades))
            throw new InvalidDataException("選択明細が原本と一致しません。");
        var reqs=Scope.Requirements(preview,verified);
        if(reqs.Any(x=>x.ReferenceTotal==null))
            throw new InvalidDataException("原本数量の独立照合が完了していません。");
        Scope.ValidateOpenings(reqs,openings);
        if(verified.Trades.Select(t=>(t.Source,t.Row)).Distinct().Count()!=verified.Trades.Count)
            throw new InvalidDataException("取引識別情報が重複しています。");
        var resolved=new Dictionary<(string,int),FxResolution>();
        foreach(var trade in verified.Trades)
        {
            var o=overrides.GetValueOrDefault((trade.Source,trade.Row));
            var fx=table.Resolve(trade,o?.Type,o?.Specified);
            if(fx.Issue!=null || fx.Yen is null or <=0)
                throw new InvalidDataException(trade.Security+"："+trade.Date+" の為替・円貨額が未確定です。");
            resolved.Add((trade.Source,trade.Row),fx);
        }
        var summaries=new List<AccountSummary>();var details=new List<CalculatedTrade>();
        foreach(var req in reqs)
        {
            var key=req.Key;var opening=openings[key];
            var rows=verified.Trades.Where(t=>t.Security==key.Security.Name && t.Currency==key.Security.Currency && t.Account==key.Account)
                .OrderBy(t=>t.Date).ThenBy(t=>t.Row).ToArray();
            var converted=rows.Select(t=>t with {Yen=resolved[(t.Source,t.Row)].Yen,Rate=resolved[(t.Source,t.Row)].Rate});
            var calculated=Calculator.Calculate(opening,converted);
            details.AddRange(calculated.Select(b=>new CalculatedTrade(resolved[(b.Trade.Source,b.Trade.Row)],b)));
            var last=calculated.LastOrDefault();
            summaries.Add(new(key,opening,last?.Quantity??opening.Quantity,last?.ForeignCost??opening.ForeignCost,last?.YenCost??opening.YenCost,
                calculated.Sum(b=>b.SaleCost??0),calculated.Sum(b=>b.Gain??0)));
        }
        foreach(var group in summaries.GroupBy(x=>x.Key.Security))
        {
            var reference=reqs.First(x=>x.Key.Security==group.Key).ReferenceTotal!.Value;
            var delta=verified.Trades.Where(t=>t.Security==group.Key.Name && t.Currency==group.Key.Currency).Sum(t=>t.Kind==Kind.Sell?-t.Quantity:t.Quantity);
            if(group.Sum(a=>a.Quantity)!=reference+delta)
                throw new InvalidDataException("計算後の数量が独立照合と一致しません。");
        }
        return new(summaries,details);
    }
}
