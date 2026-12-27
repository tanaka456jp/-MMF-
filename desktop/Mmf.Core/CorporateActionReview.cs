namespace Mmf.Core;

// Explicit source-bound stock split/consolidation confirmation.
// No ratio inference, no cash in lieu, no automatic tax determination.
public static class CorporateActionReview
{
    static void Need(bool ok,string message){if(!ok)throw new InvalidDataException(message);}
    static bool HasMark(NativeTrade t,string word)=>t.Note.Contains(word,StringComparison.Ordinal)||t.OriginalAmount.Contains(word,StringComparison.Ordinal);
    static bool Marked(NativeTrade t)=>HasMark(t,"分割")||HasMark(t,"併合");
    public static SplitEvent Confirm(NativePreview p,string code,DateOnly day,IEnumerable<int> sourceRows,
        Opening general,Opening specific,decimal numerator,decimal denominator,decimal generalAfter,decimal specificAfter,
        string ratioEvidence,bool confirmed)
    {
        Need(confirmed&&p.CheckComplete&&p.CheckIssues.Count==0&&p.Checks.All(c=>c.Matches),"原本残高・分割比率・効力発生日を確認してください。");
        Need(!string.IsNullOrWhiteSpace(ratioEvidence)&&ratioEvidence==ratioEvidence.Trim()&&ratioEvidence.Length<=500,"分割・併合比率の根拠資料を記入してください。");
        var securities=p.Securities.Where(s=>s.Code==code).ToArray();
        Need(securities.Length==1,"銘柄を一意に選択してください。");
        var all=p.Rows.Where(t=>t.Code==code).ToArray();
        var dates=p.Holdings.Select(h=>h.Date).Distinct().Order().ToArray();
        Need(dates.Length>=2&&day>dates[0]&&day<=dates[^1]&&all.Length==securities[0].TradeCount,"原本の全明細・基準日を確認してください。");
        var ids=sourceRows.ToArray();
        Need(ids.Length>0&&ids.All(x=>x>0)&&ids.Distinct().Count()==ids.Length,"原本行を重複なく選択してください。");
        var rows=all.Where(t=>Marked(t)&&t.SettlementDate==day).ToArray();
        Need(rows.Length==ids.Length&&rows.Select(t=>t.Row).ToHashSet().SetEquals(ids)&&ids.All(id=>p.Rows.Count(t=>t.Row==id)==1),"同一銘柄・効力日の分割明細をすべて選択してください。");
        // Numeric conservation alone cannot distinguish a mistyped split from a consolidation.
        // Do not infer the ratio from text: the independently confirmed ratio remains mandatory.
        Need(numerator!=denominator&&rows.All(t=>numerator>denominator
            ? HasMark(t,"分割")&&!HasMark(t,"併合")
            : HasMark(t,"併合")&&!HasMark(t,"分割")),
            "原本の分割・併合の記載と確認比率の増減方向が一致しません。両方の記載がある場合も個別確認してください。");
        Need(rows.All(t=>t.Currency=="JPY"&&(t.Account is "一般口座" or "特定口座")&&
            (t.TradeDate==null||t.TradeDate==day)&&t.ForeignAmount==null&&t.YenAmount==null&&
            !string.IsNullOrWhiteSpace(t.Source)&&!string.IsNullOrWhiteSpace(t.Page)&&
            (t.Kind=="お預り"?t.Buy>0&&(t.Sell??0)==0:t.Kind=="お引出し"&&t.Sell>0&&(t.Buy??0)==0)),"分割明細の口座・数量・日付・金額・出典を確認してください。端数精算は未対応です。");
        // Do not assume the event order if another trade may overlap this date.
        Need(!all.Any(t=>!ids.Contains(t.Row)&&((t.TradeDate.HasValue&&t.SettlementDate.HasValue&&t.TradeDate<=day&&t.SettlementDate>=day)||t.SettlementDate==day||t.TradeDate==day)),"同日・未受渡取引との順序を別途確認してください。");
        foreach(var (account,before,after) in new[]{("一般口座",general.Quantity,generalAfter),("特定口座",specific.Quantity,specificAfter)})
        {
            var a=rows.Where(t=>t.Account==account).ToArray();
            var incoming=a.Sum(t=>t.Buy??0);var outgoing=a.Sum(t=>t.Sell??0);
            Need(before+incoming-outgoing==after,"口座別の原本数量増減と分割後数量が一致しません。");
            if(incoming>0&&outgoing>0)
                Need(outgoing==before&&incoming==after,"全数出庫・再入庫以外の混在明細は別途確認してください。");
        }
        var evidence=ratioEvidence+" / "+string.Join(" | ",rows.OrderBy(t=>t.Row).Select(t=>$"{NativeLedger.Integrated} / {t.Source} / p.{t.Page} / row {t.Row}"));
        var result=new SplitEvent(day,ids.Min(),evidence,numerator,denominator,generalAfter,specificAfter);
        // Reuse the existing calculation engine to reject inconsistent ratios and preserve both costs.
        _=SpecialCalculation.Run(new SecurityKey(securities[0].Name,"JPY"),general,specific,[result]);
        return result;
    }
}
