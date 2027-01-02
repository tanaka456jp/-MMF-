namespace Mmf.Core;

// Amounts are explicitly confirmed acquisition/disposal consideration, excluding coupons
// and any separately identified non-basis interest. No tax treatment is inferred.
public record BondAmount(int Row,DateOnly Date,decimal ForeignAmount,decimal? YenAmount,string Evidence);
public record BondBasis(NativePreview Source,string Code,BondAmount[] Amounts);
public static class BondPreparation
{
    public static Preview Prepare(NativePreview p,string code,IEnumerable<BondAmount> amounts,bool confirmed)
    {
        void Need(bool ok,string msg){if(!ok)throw new InvalidDataException(msg);}
        Need(confirmed && p.CheckComplete && p.CheckIssues.Count==0 && p.Checks.All(x=>x.Matches),"債券であること・原本残高・金額の区分を確認してください。");
        var securities=p.Securities.Where(s=>s.Code==code).ToArray();
        Need(securities.Length==1,"銘柄コードを確認してください。");
        var s=securities.Single();
        Need(!string.IsNullOrWhiteSpace(s.Name),"債券の銘柄名を原本で確認してください。");
        Need(!s.Name.Contains("MMF",StringComparison.OrdinalIgnoreCase),"MMFは債券として処理できません。");
        var rows=p.Rows.Where(t=>t.Code==code).ToArray();
        // The integrated transaction and balance rows also carry the
        // normalized security name, not just the selected code. A reconciled
        // quantity and documented consideration do not resolve contradictory
        // identity. Do not infer a rename or compare the optional verbatim
        // historical holding name; absent zero holdings remain supported.
        Need(rows.All(t=>string.Equals(t.Name,s.Name,StringComparison.Ordinal))&&
            p.Holdings.Where(h=>h.Code==code).All(h=>string.Equals(h.Name,s.Name,StringComparison.Ordinal)),
            "債券の銘柄一覧・取引一覧・残高明細の銘柄名が一致しません。銘柄コード・名称変更を原本で確認してください。");
        var dates=p.Holdings.Select(h=>h.Date).Distinct().Order().ToArray();
        var input=amounts.ToArray();
        Need(rows.Length>0 && rows.Length==s.TradeCount && dates.Length>=2 &&
            rows.Select(t=>t.Row).Distinct().Count()==rows.Length && input.Select(t=>t.Row).Distinct().Count()==input.Length &&
            rows.Select(t=>t.Row).ToHashSet().SetEquals(input.Select(t=>t.Row)),
            "全原本取引について確認金額を入力してください。");
        var currencies=rows.Select(t=>t.Currency).Distinct().ToArray();
        Need(currencies.Length==1 && MurcAnnual.SupportedCurrencies.Contains(currencies[0]) &&
            rows.All(t=>!t.Name.Contains("MMF",StringComparison.OrdinalIgnoreCase)),"対応外貨・債券銘柄を確認してください。");
        Need(s.Opening is >=0 && s.Closing is >=0,"原本期首・期末数量が不明です。");
        var key=new SecurityKey(s.Name+" ["+s.Code+"]",currencies[0]);
        var byRow=input.ToDictionary(x=>x.Row);var trades=new List<Trade>();
        foreach(var t in rows)
        {
            InvalidDataException Error(string msg)=>new($"{t.Row}行：{msg}");
            var b=byRow[t.Row];
            if(t.SettlementDate is not DateOnly settlement || settlement<=dates[0] || settlement>dates[^1] ||
                b.Date<=dates[0] || b.Date>settlement || (t.TradeDate is DateOnly day && day!=b.Date) ||
                (t.TradeDate==null && (t.Kind!="償還" || b.Date!=settlement)))
                throw Error("約定日・償還日・受渡日を確認してください。");
            var account=t.Account switch {"一般口座"=>Account.General,"特定口座"=>Account.Specific,_=>throw Error("未対応口座")};
            var kind=t.Kind switch {"買" or "買付" or "募集"=>Kind.Buy,"売" or "売付" or "売却" or "償還"=>Kind.Sell,_=>throw Error("未対応の債券取引："+t.Kind)};
            var note=t.Note;
            if(new[]{"移管","振替","分割","併合","交換","現物","出庫","入庫","訂正","取消","資本払戻","元本払戻"}.Any(note.Contains))
                throw Error("特殊取引の備考を確認してください。");
            var buy=t.Buy??0;var sell=t.Sell??0;
            if(kind==Kind.Sell?(sell<=0||buy!=0):(buy<=0||sell!=0))throw Error("額面数量不一致");
            if(b.ForeignAmount<=0 || b.YenAmount is <=0 || (t.YenAmount.HasValue && !b.YenAmount.HasValue) ||
                string.IsNullOrWhiteSpace(b.Evidence) || b.Evidence!=b.Evidence.Trim() || b.Evidence.Length>500)
                throw Error("確認済み取得・売却金額と根拠資料を入力してください。");
            trades.Add(new(key.Name,key.Currency,account,b.Date,kind,kind==Kind.Sell?sell:buy,b.ForeignAmount,b.YenAmount,null,
                NativeLedger.Integrated+" / "+t.Source+" / p."+t.Page,t.Row));
        }
        Need(s.Opening!.Value+trades.Sum(t=>t.Kind==Kind.Sell?-t.Quantity:t.Quantity)==s.Closing!.Value,"原本期首・期末数量と増減が一致しません。");
        return new Preview(trades,[]){References=[new(key,dates[^1],s.Opening.Value)],IsNativeSubset=true,Bond=new(p,code,input)};
    }
    public static void Verify(Preview preview)
    {
        if(preview.Bond is not BondBasis basis)return;
        var rebuilt=Prepare(basis.Source,basis.Code,basis.Amounts,true);
        if(!preview.IsNativeSubset || !rebuilt.Trades.SequenceEqual(preview.Trades) || !rebuilt.References.SequenceEqual(preview.References))
            throw new InvalidDataException("債券確認金額と計算明細が一致しません。");
    }
}
