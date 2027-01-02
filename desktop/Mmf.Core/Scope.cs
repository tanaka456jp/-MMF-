namespace Mmf.Core;
public record SecurityKey(string Name,string Currency);
public record AccountKey(SecurityKey Security, Account Account);
public record Checkpoint(SecurityKey Key,DateOnly Day,decimal Closing,decimal? Prior,decimal Buys,decimal Sells);
public record QuantityReference(SecurityKey Key,DateOnly LastCheckpoint,decimal BeforeFirstTrade)
{
    // Only a verified zero-transaction calendar year; never inferred from a missing sheet.
    public int? NoTradeYear {get;init;}
    public bool ExplicitOpeningQuantity {get;init;}
}
public record Selection(DateOnly Start,DateOnly End,IReadOnlyList<SecurityKey> Keys,IReadOnlyList<Trade> Trades);
public record OpeningRequirement(AccountKey Key,decimal? ReferenceTotal,decimal MinimumQuantity);
public record OpeningRange(AccountKey Key,decimal Minimum,decimal? Maximum)
{
    public bool Impossible=>Maximum.HasValue&&Maximum.Value<Minimum;
    public decimal? UniqueQuantity=>Maximum==Minimum?Minimum:null;
}
public static class Scope
{
    static SecurityKey Key(Trade t)=>new(t.Security,t.Currency);
    static decimal Delta(Trade t)=>t.Kind==Kind.Sell?-t.Quantity:t.Quantity;
    static bool StandaloneZero(Preview p,QuantityReference r)=>p.NativeEvidence is {StandaloneNoTrade:true} n &&
        n.Identities.Count(i=>i.Key==r.Key)==1&&r.NoTradeYear==null&&r.ExplicitOpeningQuantity&&
        n.Start<n.End&&r.LastCheckpoint==n.End&&r.BeforeFirstTrade>=0&&p.Trades.Count==0;
    static bool ZeroReference(Preview p,QuantityReference r)=>StandaloneZero(p,r)||(r.NoTradeYear is int year &&
        year>=1&&year<=9999&&r.LastCheckpoint==new DateOnly(year,12,31)&&r.BeforeFirstTrade>=0&&!p.Trades.Any(t=>Key(t)==r.Key));
    public static SecurityKey[] Keys(Preview p)=>p.Trades.Select(Key).Concat(p.References.Where(r=>ZeroReference(p,r)).Select(r=>r.Key)).Distinct().ToArray();
    public static (DateOnly Start,DateOnly End) DateRange(Preview p)
    {
        if(p.Trades.Count>0)return (p.Trades.Min(t=>t.Date),p.Trades.Max(t=>t.Date));
        if(p.NativeEvidence is {StandaloneNoTrade:true} n&&p.References.Count>0&&p.References.All(r=>StandaloneZero(p,r)))return (n.Start.AddDays(1),n.End);
        var years=p.References.Where(r=>ZeroReference(p,r)).Select(r=>r.NoTradeYear!.Value).Distinct().ToArray();
        if(years.Length!=1)throw new InvalidDataException("収録期間を確認してください。");
        return (new(years[0],1,1),new(years[0],12,31));
    }
    public static Selection Select(Preview p,DateOnly start,DateOnly end,IEnumerable<SecurityKey> keys)
    {
        var selected=keys.Distinct().ToArray();
        if(start>end || selected.Length==0 || selected.Any(k=>!Keys(p).Contains(k)))
            throw new InvalidDataException("対象期間と銘柄を確認してください。");
        var range=DateRange(p);
        if(start<range.Start||end>range.End)throw new InvalidDataException("原本の収録期間内を選んでください。");
        foreach(var key in selected.Where(k=>!p.Trades.Any(t=>Key(t)==k)))
            if(!p.References.Any(r=>r.Key==key&&ZeroReference(p,r)&&(StandaloneZero(p,r)?start==range.Start&&end==range.End:r.NoTradeYear==start.Year&&r.NoTradeYear==end.Year)))
                throw new InvalidDataException("無取引銘柄の原本照合対象年と一致しません。");
        var rows=p.Trades.Where(t=>selected.Contains(Key(t)) && t.Date>=start && t.Date<=end).ToArray();
        if(rows.Length==0 && selected.Any(k=>p.Trades.Any(t=>Key(t)==k)))throw new InvalidDataException("選択期間に取引がありません。");
        return new(start,end,selected,rows);
    }
    public static QuantityReference Reconcile(SecurityKey key,IEnumerable<Trade> trades,IEnumerable<Checkpoint> checkpoints)
    {
        var rows=trades.Where(t=>Key(t)==key).ToArray();
        var points=checkpoints.OrderBy(p=>p.Day).ToArray();
        if(points.Length==0 || points.Any(p=>p.Key!=key || p.Closing<0 || p.Buys<0 || p.Sells<0 || p.Prior is <0)
            || points.Select(p=>p.Day).Distinct().Count()!=points.Length || (rows.Length>0&&rows.Max(t=>t.Date)>points[^1].Day))
            throw new InvalidDataException("残高照合の範囲が不正です。");
        if(rows.Length==0)
        {
            var year=points[^1].Day.Year;
            if(points[^1].Day!=new DateOnly(year,12,31)||points[0].Prior==null||points.Any(p=>p.Day.Year!=year||p.Buys!=0||p.Sells!=0||p.Closing!=points[0].Prior||p.Prior!=p.Closing))
                throw new InvalidDataException("無取引銘柄は同一年の明示済み期首・期末残高と売買ゼロの照合が必要です。");
            return new(key,points[^1].Day,points[0].Prior!.Value){NoTradeYear=year,ExplicitOpeningQuantity=true};
        }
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
        return new(key,points[^1].Day,first){ExplicitOpeningQuantity=points[0].Prior.HasValue};
    }
    public static IReadOnlyList<OpeningRequirement> Requirements(Preview p,Selection selection)
    {
        var list=new List<OpeningRequirement>();
        foreach(var k in selection.Keys)
        {
            var reference=p.Issues.Count==0?p.References.SingleOrDefault(x=>x.Key==k):null;
            decimal? total=null;
            // Global transaction dates may extend beyond this security's
            // independent checkpoint. No later trades in the imported rows
            // is not proof of complete coverage through the chosen end.
            if(reference!=null && selection.Start<=reference.LastCheckpoint && selection.End<=reference.LastCheckpoint && (ZeroReference(p,reference)?(StandaloneZero(p,reference)?selection.Start==p.NativeEvidence!.Start.AddDays(1)&&selection.End==reference.LastCheckpoint:reference.NoTradeYear==selection.Start.Year&&reference.NoTradeYear==selection.End.Year):p.Trades.Count>0&&selection.Start>=p.Trades.Min(t=>t.Date)))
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
    // Quantity-only feasibility under the recorded trade order. This does not
    // certify the actual account allocation or the acquisition cost.
    public static IReadOnlyList<OpeningRange> OpeningRanges(IReadOnlyList<OpeningRequirement> requirements)
    {
        var ranges=new List<OpeningRange>();
        foreach(var group in requirements.GroupBy(x=>x.Key.Security))
        {
            var pair=group.ToArray();
            if(pair.Length!=2||pair.Count(x=>x.Key.Account==Account.General)!=1||pair.Count(x=>x.Key.Account==Account.Specific)!=1||
                pair.Any(x=>x.MinimumQuantity<0)||pair[0].ReferenceTotal!=pair[1].ReferenceTotal)
                throw new InvalidDataException("口座別期首数量の照合条件が不正です。");
            foreach(var req in pair)
            {
                var other=pair.Single(x=>x.Key!=req.Key);
                ranges.Add(new(req.Key,req.MinimumQuantity,req.ReferenceTotal-other.MinimumQuantity));
            }
        }
        return ranges;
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
