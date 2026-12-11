namespace Mmf.Core;

// Only a reference calculation, with user confirmation of units and actual consideration.
// No inference of tax categories, fees, NISA acquisition costs, or transfer basis.
public record NativeCandidate(string Code,string Name,int Count,string? Issue)
{
    public bool Eligible=>Issue==null;
    public string Status=>Issue??"通常売買・参考計算候補";
}
public static class NativeCalculation
{
    public static IReadOnlyList<NativeCandidate> Assess(NativePreview p)
    {
        return p.Securities.Select(s=>{
            try { _=ConvertSecurity(p,s);return new NativeCandidate(s.Code,s.Name,s.TradeCount,null); }
            catch(InvalidDataException ex){return new NativeCandidate(s.Code,s.Name,s.TradeCount,ex.Message);}
        }).ToArray();
    }
    public static Preview Prepare(NativePreview p,IEnumerable<string> codes,bool amountsConfirmed)
    {
        if(!amountsConfirmed)throw new InvalidDataException("原本の数量単位・実際の支払/受取金額・手数料の反映状況を確認してください。");
        var requested=codes.ToHashSet(StringComparer.Ordinal);
        if(requested.Count==0 || requested.Any(c=>p.Securities.Count(s=>s.Code==c)!=1))
            throw new InvalidDataException("計算対象銘柄を選択してください。");
        var rows=new List<Trade>();var references=new List<QuantityReference>();
        foreach(var s in p.Securities.Where(s=>requested.Contains(s.Code)))
        {
            var (trades,reference)=ConvertSecurity(p,s);
            rows.AddRange(trades);references.Add(reference);
        }
        return new Preview(rows,[]){References=references,IsNativeSubset=true};
    }
    static (Trade[] Trades,QuantityReference Reference) ConvertSecurity(NativePreview p,NativeSecurity s)
    {
        if(!p.CheckComplete || p.CheckIssues.Count>0 || p.Checks.Any(x=>!x.Matches))
            throw new InvalidDataException("原本数量照合が未完了");
        var rows=p.Rows.Where(t=>t.Code==s.Code).ToArray();
        if(rows.Length==0 || rows.Length!=s.TradeCount)
            throw new InvalidDataException("取引なし・件数不一致");
        if(s.Opening is null or <0 || s.Closing is null or <0)
            throw new InvalidDataException("期首・期末数量が不明");
        var dates=p.Holdings.Select(h=>h.Date).Distinct().Order().ToArray();
        if(dates.Length<2)throw new InvalidDataException("原本の残高期間が不明");
        var currencies=rows.Select(t=>t.Currency).Distinct().ToArray();
        if(currencies.Length!=1)throw new InvalidDataException("同一銘柄の通貨が複数");
        var currency=currencies[0];
        if(currency!="JPY" && (!MurcAnnual.SupportedCurrencies.Contains(currency) ||
            !s.Name.Contains("MMF",StringComparison.OrdinalIgnoreCase) ||
            rows.Any(t=>!t.Name.Contains("MMF",StringComparison.OrdinalIgnoreCase))))
            throw new InvalidDataException("外貨MMF以外の外貨商品は未対応");
        var key=new SecurityKey(s.Name+" ["+s.Code+"]",currency);
        var trades=new List<Trade>();
        foreach(var t in rows)
        {
            InvalidDataException Error(string issue)=>new($"{t.Row}行：{issue}");
            if(t.TradeDate is not DateOnly day || t.SettlementDate is not DateOnly settlement ||
                day<=dates[0] || day>dates[^1] || settlement<day || settlement>dates[^1])
                throw Error("日付・原本期間を確認");
            var account=t.Account switch {"一般口座"=>Account.General,"特定口座"=>Account.Specific,_=>throw Error("NISA等の未対応口座")};
            var kind=t.Kind switch
            {
                "買" or "買付" or "自動買付" or "定期買付"=>Kind.Buy,
                "再投資" or "累投"=>Kind.Reinvest,
                "売" or "売付" or "売却" or "自動解約"=>Kind.Sell,
                _=>throw Error("特殊取引："+t.Kind)
            };
            var note=t.Note.Replace("利金・分配金等からの振替","",StringComparison.Ordinal);
            if(new[]{"移管","振替","分割","併合","交換","現物","出庫","入庫","訂正","取消","資本払戻","元本払戻"}.Any(note.Contains))
                throw Error("特殊取引の備考");
            var buy=t.Buy??0;var sell=t.Sell??0;
            if(kind==Kind.Sell?(sell<=0||buy!=0):(buy<=0||sell!=0))throw Error("数量不一致");
            decimal? amount=currency=="JPY"?t.YenAmount:t.ForeignAmount;
            if(amount is null or <=0 || t.YenAmount is <=0 ||
                (currency=="JPY" && t.ForeignAmount!=null && t.ForeignAmount!=amount))
                throw Error("約定金額不明・不一致");
            trades.Add(new(key.Name,currency,account,day,kind,kind==Kind.Sell?sell:buy,amount.Value,t.YenAmount,null,
                NativeLedger.Integrated+" / "+t.Source+" / p."+t.Page,t.Row){Receipt=t.SettlementDate});
        }
        if(trades.Select(t=>(t.Source,t.Row)).Distinct().Count()!=trades.Count)
            throw new InvalidDataException("取引位置の重複");
        var delta=trades.Sum(t=>t.Kind==Kind.Sell?-t.Quantity:t.Quantity);
        if(s.Opening.Value+delta!=s.Closing.Value)throw new InvalidDataException("原本期首・期末と数量増減が不一致");
        // All trade and settlement dates lie strictly after the first checkpoint and at/before the last.
        // For an interim trade-date scope, the reference is a trade-date projection, not a settlement holding.
        return (trades.ToArray(),new(key,dates[^1],s.Opening.Value));
    }
}
