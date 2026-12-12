namespace Mmf.Core;

public record ExternalBasis(int Row,DateOnly Date,decimal YenCost,string BasisEvidence,string CounterpartyEvidence);
public record ExternalHistoryResult(SecurityKey Key,DateOnly Start,DateOnly End,EventResult Result);
public static class ExternalHistory
{
    // Limited to domestic currency, ordinary trades and explicitly verified same-owner external custody transfers.
    // Every original row must be consumed. No skipped transactions, inferred dates, or tax determination.
    public static ExternalHistoryResult Run(NativePreview p,string code,Opening general,Opening specific,
        IEnumerable<ExternalBasis> confirmedLegs,bool confirmed)
    {
        void Need(bool ok,string message){if(!ok)throw new InvalidDataException(message);}
        Need(confirmed && p.CheckComplete && p.CheckIssues.Count==0 && p.Checks.All(x=>x.Matches),"原本数量・金額・手数料・日付・同日順序を確認してください。");
        var securities=p.Securities.Where(s=>s.Code==code).ToArray();
        Need(securities.Length==1,"銘柄コードを確認してください。");
        var s=securities.Single();
        var rows=p.Rows.Where(t=>t.Code==code).ToArray();
        var dates=p.Holdings.Select(h=>h.Date).Distinct().Order().ToArray();
        Need(dates.Length>=2 && rows.Length>0 && rows.Length==s.TradeCount &&
            rows.All(t=>t.Currency=="JPY") && rows.Select(t=>t.Row).Distinct().Count()==rows.Length,
            "日本円・全明細の一意性・原本期間を確認してください。");
        Need(s.Opening.HasValue && s.Closing.HasValue && general.Quantity+specific.Quantity==s.Opening,
            "原本期首数量と口座別入力の合計が一致しません。");
        var legRows=rows.Where(t=>t.Kind is "お預り" or "お引出し").Select(t=>t.Row).ToHashSet();
        Need(legRows.Count>0,"外部入出庫の明細がありません。");
        var input=confirmedLegs.ToArray();
        Need(input.Select(x=>x.Row).Distinct().Count()==input.Length && legRows.SetEquals(input.Select(x=>x.Row)),
            "すべての入出庫明細について確認済み簿価を入力してください。");
        var byRow=input.ToDictionary(x=>x.Row);
        var key=new SecurityKey(s.Name+" ["+s.Code+"]","JPY");
        var events=new List<SecurityEvent>();
        foreach(var t in rows)
        {
            InvalidDataException Error(string msg)=>new($"{t.Row}行：{msg}");
            if(t.SettlementDate is not DateOnly settlement || settlement<=dates[0] || settlement>dates[^1])
                throw Error("原本期間・受渡日不明");
            if(byRow.TryGetValue(t.Row,out var basis))
            {
                events.Add(TransferReviewService.ConfirmExternal(p,t.Row,basis.Date,t.Row,basis.YenCost,basis.YenCost,basis.BasisEvidence,basis.CounterpartyEvidence,confirmed));
                continue;
            }
            if(t.TradeDate is not DateOnly day || day<=dates[0] || day>settlement)
                throw Error("約定日を確認");
            var account=t.Account switch {"一般口座"=>Account.General,"特定口座"=>Account.Specific,_=>throw Error("未対応口座")};
            var kind=t.Kind switch {"買" or "買付" or "自動買付" or "定期買付"=>Kind.Buy,"再投資" or "累投"=>Kind.Reinvest,
                "売" or "売付" or "売却" or "自動解約"=>Kind.Sell,_=>throw Error("未対応特殊取引："+t.Kind)};
            var note=t.Note.Replace("利金・分配金等からの振替","",StringComparison.Ordinal);
            if(new[]{"移管","振替","分割","併合","交換","現物","出庫","入庫","訂正","取消","資本払戻","元本払戻"}.Any(note.Contains))
                throw Error("特殊取引の備考");
            var buy=t.Buy??0;var sell=t.Sell??0;
            if((kind==Kind.Sell?(sell<=0||buy!=0):(buy<=0||sell!=0)) || t.YenAmount is null or <=0 ||
                (t.ForeignAmount!=null && t.ForeignAmount!=t.YenAmount))throw Error("数量・円貨金額不明");
            string evidence=$"{NativeLedger.Integrated} / {t.Source} / p.{t.Page} / row {t.Row}";
            var trade=new Trade(key.Name,"JPY",account,day,kind,kind==Kind.Sell?sell:buy,t.YenAmount.Value,t.YenAmount,null,evidence,t.Row);
            events.Add(new OrdinaryEvent(day,t.Row,evidence,trade));
        }
        var result=SpecialCalculation.Run(key,general,specific,events.OrderBy(e=>e.Date).ThenBy(e=>e.Sequence));
        Need(result.General.Quantity+result.Specific.Quantity==s.Closing,"計算後の数量が原本期末と一致しません。");
        return new(key,dates[0],dates[^1],result);
    }
}
