namespace Mmf.Core;

// Local review only. Two dated, account-specific quantity observations are required.
// No event, unit cost, tax status, filing value or persistence operation is returned.
public sealed record AccountCut(DateOnly Date,decimal General,decimal Specific,string Evidence);
public sealed record BalanceMovementReview(DateOnly After,DateOnly Through,Account? From,Account? To,decimal NetQuantity)
{
    public string Summary=>From is null
        ? "通常取引控除後の口座別純差は0です。往復移管などの有無、個別の取得費は判断できません。"
        : FormattableString.Invariant($"候補期間：{After:yyyy-MM-dd} の残高確定後 ～ {Through:yyyy-MM-dd} の残高確定時まで。")+
          (From==Account.Specific?"特定 → 一般":"一般 → 特定")+
          FormattableString.Invariant($" の純移動と整合する数量：{NetQuantity:#,0.############################}。")+
          "移管の発生・回数・実日付・個々の移管数量・取得費・税務上の取扱いは未確定です。他の入出庫や往復移管でも同じ差になり得ます。";
}
public static class TransferBalanceEvidence
{
    // Closed domain with enough headroom for intermediate sums and exact decimal differences.
    static bool Quantity(decimal q)=>q>=0 && q<=1000000000000m && q==decimal.Round(q,12);
    static bool SpecialMarker(string field,bool reinvestment=false)
    {
        var value=reinvestment?field.Replace("利金・分配金等からの振替","",StringComparison.Ordinal):field;
        return new[]{"移管","振替","分割","併合","交換","現物","出庫","入庫","お預り","お引出し","訂正","取消","資本払戻","元本払戻"}
            .Any(w=>value.Contains(w,StringComparison.Ordinal));
    }
    static bool Citation(string s)=>!string.IsNullOrWhiteSpace(s)&&s==s.Trim()&&s.Length<=500;
    public static BalanceMovementReview Assess(NativePreview p,string code,AccountCut begin,AccountCut end,bool verified)
    {
        static InvalidDataException Stop(string s)=>new(s);
        if(!verified||begin.Date>=end.Date||!Citation(begin.Evidence)||!Citation(end.Evidence)||
            string.Equals(begin.Evidence,end.Evidence,StringComparison.Ordinal))
            throw Stop("前後2時点の基準日と、各口座の原本照合箇所を別々に確認してください。");
        if(!new[]{begin.General,begin.Specific,end.General,end.Specific}.All(Quantity))
            throw Stop("口座別数量は省略せず、0以上・12桁小数以内の確認済み数量を指定してください。");
        var securities=p.Securities.Where(s=>s.Code==code).ToArray();
        if(securities.Length!=1||!p.CheckComplete||p.CheckIssues.Count!=0||
            !p.Checks.Any(c=>c.Code==code)||p.Checks.Any(c=>!c.Matches))
            throw Stop("銘柄・台帳の数量照合を先に完了してください。");
        var dates=p.Holdings.Select(h=>h.Date).Distinct().Order().ToArray();
        int a=Array.IndexOf(dates,begin.Date),b=Array.IndexOf(dates,end.Date);
        if(a<0||b!=a+1)throw Stop("原本残高の連続した2基準日を選んでください。");
        decimal Total(AccountCut cut)
        {
            var h=p.Holdings.Where(x=>x.Code==code&&x.Date==cut.Date).ToArray();
            if(h.Length!=1||!Citation(h[0].Source)||!Citation(h[0].Page)||h[0].Quantity!=cut.General+cut.Specific)
                throw Stop("口座別残高の合計と出典付きの原本残高が一致していません。欠落をゼロとはみなしません。");
            if(SpecialMarker(h[0].OriginalQuantity)||SpecialMarker(h[0].Note))
                throw Stop("残高原本に特殊取引の記載があります。口座別の内訳を確認してください。");
            return h[0].Quantity;
        }
        var before=Total(begin);var after=Total(end);
        var checks=p.Checks.Where(c=>c.Code==code&&c.Date==end.Date).ToArray();
        if(checks.Length!=1||checks[0].Prior!=before||checks[0].Closing!=after||checks[0].Delta!=after-before)
            throw Stop("指定期間の独立数量照合を確認してください。");
        var rows=p.Rows.Where(t=>t.Code==code).ToArray();
        if(rows.Length!=securities[0].TradeCount||rows.Any(t=>!t.SettlementDate.HasValue||
            t.Row<=0||!Citation(t.Source)||!Citation(t.Page))||rows.Select(t=>t.Row).Distinct().Count()!=rows.Length)
            throw Stop("受渡日・明細件数・原本行を確認してください。");
        if(rows.Any(t=>t.TradeDate is DateOnly day && t.SettlementDate is DateOnly receipt &&
            (day<=begin.Date&&begin.Date<receipt||day<=end.Date&&end.Date<receipt)))
            throw Stop("約定日と受渡日が残高基準日をまたぎます。口座残高の計上基準を確認してください。");
        decimal general=0,specific=0;
        if(rows.Length>0)
        {
            // Reuse the existing native ordinary-trade, amount and currency checks.
            // Special/external/unknown rows cannot silently disappear into a balancing transfer.
            if(rows.Any(t=>SpecialMarker(t.OriginalAmount,t.Kind is "再投資" or "累投")||SpecialMarker(t.Note,t.Kind is "再投資" or "累投")))
                throw Stop("原本金額欄・備考に特殊取引の記載があります。個別の資料照合が必要です。");
            var trades=NativeCalculation.Prepare(p,[code],true).Trades;
            foreach(var t in trades.Where(t=>t.Receipt>begin.Date&&t.Receipt<=end.Date))
            {
                if(!Quantity(t.Quantity))throw Stop("数量が照合対象の精度・範囲を超えています。");
                var delta=t.Kind==Kind.Sell?-t.Quantity:t.Quantity;
                if(t.Account==Account.General)general+=delta;
                else if(t.Account==Account.Specific)specific+=delta;
                else throw Stop("未対応の口座があります。");
                if(Math.Abs(general)>1000000000000m||Math.Abs(specific)>1000000000000m)
                    throw Stop("期間内の数量増減が照合範囲を超えています。");
            }
        }
        if(general+specific!=after-before)throw Stop("通常売買と残高増減が一致しません。");
        var g=end.General-begin.General-general;var s=end.Specific-begin.Specific-specific;
        if(g!=-s)throw Stop("口座別の増減差が反対方向・同数量になっていません。");
        return g==0?new(begin.Date,end.Date,null,null,0):
            new(begin.Date,end.Date,g>0?Account.Specific:Account.General,g>0?Account.General:Account.Specific,Math.Abs(g));
    }
}
