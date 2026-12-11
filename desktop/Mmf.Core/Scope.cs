namespace Mmf.Core;
public record SecurityKey(string Name,string Currency);
public record AccountKey(SecurityKey Security, Account Account);
public record Checkpoint(SecurityKey Key,DateOnly Day,decimal Closing,decimal? Prior,decimal Buys,decimal Sells);
public record QuantityReference(SecurityKey Key,DateOnly LastCheckpoint,decimal BeforeFirstTrade);
public record Selection(DateOnly Start,DateOnly End,IReadOnlyList<SecurityKey> Keys,IReadOnlyList<Trade> Trades);
public record OpeningRequirement(AccountKey Key,decimal? ReferenceTotal,decimal MinimumQuantity);
public static class Scope
{
    static SecurityKey Key(Trade t)=>new(t.Security,t.Currency);
    static decimal Delta(Trade t)=>t.Kind==Kind.Sell?-t.Quantity:t.Quantity;
    public static Selection Select(Preview p,DateOnly start,DateOnly end,IEnumerable<SecurityKey> keys)
    {
        var selected=keys.Distinct().ToArray();
        if(start>end || selected.Length==0 || selected.Any(k=>!p.Trades.Any(t=>Key(t)==k)))
            throw new InvalidDataException("対象期間と銘柄を確認してください。");
        if(p.Trades.Count==0 || start<p.Trades.Min(t=>t.Date) || end>p.Trades.Max(t=>t.Date))
            throw new InvalidDataException("取引の収録日範囲内を選んでください。");
        var rows=p.Trades.Where(t=>selected.Contains(Key(t)) && t.Date>=start && t.Date<=end).ToArray();
        if(rows.Length==0) throw new InvalidDataException("選択期間に取引がありません。");
        return new(start,end,selected,rows);
    }
    public static QuantityReference Reconcile(SecurityKey key,IEnumerable<Trade> trades,IEnumerable<Checkpoint> checkpoints)
    {
        var rows=trades.Where(t=>Key(t)==key).ToArray();
        var points=checkpoints.OrderBy(p=>p.Day).ToArray();
        if(rows.Length==0 || points.Length==0 || points.Any(p=>p.Key!=key || p.Closing<0 || p.Buys<0 || p.Sells<0 || p.Prior is <0)
            || points.Select(p=>p.Day).Distinct().Count()!=points.Length || rows.Max(t=>t.Date)>points[^1].Day)
            throw new InvalidDataException("残高照合の範囲が不正です。");
        decimal first=points[0].Closing-points[0].Buys+points[0].Sells;
        if(first<0) throw new InvalidDataException("原本の期首数量が不正です。");
        decimal prior=first;
        for(int i=0;i<points.Length;i++)
        {
            var point=points[i];
            var period=rows.Where(t=>t.Date<=point.Day && (i==0 || t.Date>points[i-1].Day)).ToArray();
            decimal buy=period.Where(t=>t.Kind!=Kind.Sell).Sum(t=>t.Quantity);
            decimal sell=period.Where(t=>t.Kind==Kind.Sell).Sum(t=>t.Quantity);
            if(buy!=point.Buys || sell!=point.Sells || prior+buy-sell!=point.Closing || (point.Prior.HasValue && point.Prior!=prior))
                throw new InvalidDataException("原本残高が不一致です。");
            prior=point.Closing;
        }
        return new(key,points[^1].Day,first);
    }
    public static IReadOnlyList<OpeningRequirement> Requirements(Preview p,Selection selection)
    {
        var list=new List<OpeningRequirement>();
        foreach(var k in selection.Keys)
        {
            var reference=p.Issues.Count==0?p.References.SingleOrDefault(x=>x.Key==k):null;
            decimal? total=null;
            if(reference!=null && selection.Start>=p.Trades.Min(t=>t.Date) && selection.Start<=reference.LastCheckpoint)
                total=reference.BeforeFirstTrade+p.Trades.Where(t=>Key(t)==k && t.Date<selection.Start).Sum(Delta);
            foreach(var account in new[]{Account.General,Account.Specific})
            {
                decimal net=0, min=0;
                foreach(var t in selection.Trades.Where(t=>Key(t)==k && t.Account==account).OrderBy(t=>t.Date).ThenBy(t=>t.Row))
                { net+=Delta(t); min=Math.Min(net,min); }
                list.Add(new(new(k,account),total,-min));
            }
        }
        return list;
    }
    public static void ValidateOpenings(IReadOnlyList<OpeningRequirement> requirements,IReadOnlyDictionary<AccountKey,Opening> entries)
    {
        if(entries.Count!=requirements.Count) throw new InvalidDataException("全口座の期首情報を入力してください。");
        foreach(var req in requirements)
        {
            if(!entries.TryGetValue(req.Key,out var value)) throw new InvalidDataException("未入力の口座があります。");
            Calculator.Calculate(value,[]);
            if(req.Key.Security.Currency=="JPY" && value.ForeignCost!=value.YenCost)
                throw new InvalidDataException("日本円取引の外貨簿価欄と円貨簿価欄は同額にしてください。");
            if(value.Quantity<req.MinimumQuantity) throw new InvalidDataException(req.Key.Security.Name+"：売却に必要な数量が不足しています。未記録移管を確認してください。");
        }
        foreach(var group in requirements.GroupBy(x=>x.Key.Security))
            if(group.First().ReferenceTotal is decimal expected && group.Sum(x=>entries[x.Key].Quantity)!=expected)
                throw new InvalidDataException(group.Key.Name+"：一般・特定の期首数量合計が原本参考数量と一致しません。");
    }
}
