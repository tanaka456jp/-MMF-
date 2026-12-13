namespace Mmf.Core;

// Local-only preparation checklist; quantities are from the ledger and must
// never be included in the anonymous acceptance result. No tax approval,
// FX request, guessed opening cost or modification of the source.
public record ReadinessItem(string Security,string Currency,string Account,int Trades,
    decimal? OpeningMinimum,decimal? OpeningMaximum,string OpeningEvidence,
    int? PublicFxRequired,int? SpecificYenMissing,string NextAction,bool Ordinary);
public static class AcceptanceReadiness
{
    public static IReadOnlyList<ReadinessItem> Read(string path,string? requestZip=null)=>
        Build(LedgerReader.Read(path,requestZip==null?null:RequestReference.Read(requestZip)));
    public static IReadOnlyList<ReadinessItem> Build(Preview source)
    {
        if(source.Issues.Count!=0||(source.RequestId!=null&&!source.RequestVerified))
            throw new InvalidDataException("台帳の取込・依頼照合の要確認事項を解消してください。");
        var items=new List<ReadinessItem>();
        void Ordinary(Preview p)
        {
            foreach(var key in Scope.Keys(p))
            {
                var rows=p.Trades.Where(t=>t.Security==key.Name&&t.Currency==key.Currency).ToArray();
                var reference=p.References.SingleOrDefault(r=>r.Key==key);
                var range=rows.Length>0?(rows.Min(t=>t.Date),rows.Max(t=>t.Date)):Scope.DateRange(p);
                var selection=Scope.Select(p,range.Item1,range.Item2,[key]);
                var ranges=Scope.OpeningRanges(Scope.Requirements(p,selection));
                foreach(var opening in ranges)
                {
                    var account=opening.Key.Account;
                    var trades=rows.Where(t=>t.Account==account).ToArray();
                    int fx=trades.Count(t=>t.Currency!="JPY"&&t.Yen==null&&t.Rate==null);
                    int strict=account==Mmf.Core.Account.Specific?trades.Count(t=>t.Currency!="JPY"&&t.Yen==null):0;
                    string evidence=reference==null?"期首合計の原本照合なし":
                        reference.ExplicitOpeningQuantity?"原本の期首合計明示あり":"期首合計は参考・明示残高なし";
                    var needs=new List<string>();
                    if(opening.Impossible)needs.Add("取引順・数量・移管を再照合");
                    else if(opening.Maximum==null)needs.Add("原本期首合計・口座別数量・取得費を確認");
                    else
                    {
                        if(opening.UniqueQuantity==null)needs.Add("一般・特定の期首数量配分を確認");
                        else needs.Add("一意の期首数量を確認");
                        if(opening.Maximum>0)needs.Add(key.Currency=="JPY"?"期首取得費（円）を準備":"期首取得費（外貨・円）を準備");
                        else needs.Add("期首ゼロを原本で確認");
                    }
                    if(reference?.ExplicitOpeningQuantity!=true)needs.Add("期首合計の根拠資料を確認");
                    if(fx>0)needs.Add("当日公表為替を取得・照合");
                    if(strict>0)needs.Add("厳格VBA特定口座方式用の確認済み円貨額を準備");
                    if(trades.Length>0)needs.Add("取引額・数量単位・手数料を確認");
                    items.Add(new(key.Name,key.Currency,account==Mmf.Core.Account.General?"一般口座":"特定口座",
                        trades.Length,opening.Minimum,opening.Maximum,evidence,fx,strict,string.Join("／",needs),true));
                }
            }
        }
        if(source.Native is NativePreview native)
        {
            foreach(var candidate in NativeCalculation.Assess(native))
            {
                if(candidate.Eligible)Ordinary(NativeCalculation.Prepare(native,[candidate.Code],true));
                else items.Add(new(candidate.Name+" ["+candidate.Code+"]","—","—",candidate.Count,null,null,
                    "通常計算候補外",null,null,candidate.Status,false));
            }
        }
        else Ordinary(source);
        return items;
    }
    // Only fixed labels; no names, quantities, amounts, dates, or counts.
    public static AcceptanceResult Anonymous(IReadOnlyList<ReadinessItem> items)
    {
        var ordinary=items.Where(x=>x.Ordinary).ToArray();
        string Flag(bool condition)=>condition?"PASS":"NOT_RUN";
        return new([
            new("READINESS_LIST",items.Count>0?"PASS":"BLOCKED"),
            new("READINESS_ORDINARY_CANDIDATES",Flag(ordinary.Length>0)),
            new("READINESS_OPENING_RANGES",ordinary.Any(x=>x.OpeningMaximum.HasValue&&x.OpeningMaximum<x.OpeningMinimum)?"BLOCKED":Flag(ordinary.Length>0&&ordinary.All(x=>x.OpeningMaximum.HasValue))),
            new("READINESS_ALL_OPENING_QUANTITIES_UNIQUE",Flag(ordinary.Length>0&&ordinary.All(x=>x.OpeningMaximum.HasValue&&x.OpeningMinimum==x.OpeningMaximum))),
            new("READINESS_ALL_OPENING_UPPER_BOUNDS_ZERO",Flag(ordinary.Length>0&&ordinary.All(x=>x.OpeningMaximum==0))),
            new("READINESS_NO_PUBLIC_FX_REQUIRED",Flag(ordinary.Length>0&&ordinary.All(x=>x.PublicFxRequired==0))),
            new("READINESS_NO_STRICT_SPECIFIC_YEN_GAP",Flag(ordinary.Length>0&&ordinary.All(x=>x.SpecificYenMissing==0))),
            new("OPENING_AND_AMOUNT_EVIDENCE","NOT_RUN"),new("TAX_ACCEPTANCE","NOT_RUN")
        ]);
    }
}
