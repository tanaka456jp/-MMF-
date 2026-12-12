namespace Mmf.Core;

public record AnnualPlan(Selection Selection,Dictionary<AccountKey,Opening> Openings)
{
    public BasisCarry[] BasisCarryOpenings {get;init;}=[];
}
public static class AnnualContinuation
{
    // A narrow, auditable continuation: same complete set of MMF securities,
    // explicit calendar year-end checkpoints, no overlapping transactions.
    public static AnnualPlan Prepare(WorkSnapshot previous,Preview next)
    {
        if(previous.Preview.IsNativeSubset || next.IsNativeSubset)throw new InvalidDataException("全銘柄形式からの部分計算は翌年自動引継ぎ未対応です。");
        var previousResult=previous.Replay();
        int year=previous.End.Year;
        if(year>=9999)throw new InvalidDataException("翌年の範囲が不正です。");
        var boundary=new DateOnly(year,12,31);
        var nextBoundary=new DateOnly(year+1,12,31);
        var priorKeys=previous.Keys.ToHashSet();
        var allPrior=previous.Preview.Trades.Select(t=>new SecurityKey(t.Security,t.Currency)).ToHashSet();
        if(!priorKeys.SetEquals(allPrior) || previous.Preview.Trades.Any(t=>t.Date>previous.End) ||
            previous.Preview.References.Count!=priorKeys.Count ||
            previous.Preview.References.Any(r=>r.LastCheckpoint!=boundary))
            throw new InvalidDataException("前回履歴は全対象銘柄の年末残高まで照合済みである必要があります。");
        if(next.Issues.Count!=0 || next.Native!=null || (next.RequestId!=null&&!next.RequestVerified) ||
           next.Trades.Count==0 || next.Trades.Any(t=>t.Date.Year!=year+1) ||
           next.References.Count!=priorKeys.Count || next.References.Any(r=>r.LastCheckpoint!=nextBoundary))
            throw new InvalidDataException("翌年1年分の取引のみ・年末原本残高照合済みの台帳を選択してください。");
        var nextKeys=next.Trades.Select(t=>new SecurityKey(t.Security,t.Currency)).ToHashSet();
        if(!priorKeys.SetEquals(nextKeys) || !priorKeys.SetEquals(next.References.Select(r=>r.Key)))
            throw new InvalidDataException("銘柄構成が異なります。新規銘柄・取引なし銘柄を含む継続処理は未対応です。");
        var selection=Scope.Select(next,next.Trades.Min(t=>t.Date),next.Trades.Max(t=>t.Date),previous.Keys);
        var openings=previousResult.Accounts.ToDictionary(a=>a.Key,a=>new Opening(a.Quantity,a.ForeignCost,a.YenCost));
        var requirements=Scope.Requirements(next,selection);
        if(requirements.Any(r=>r.ReferenceTotal==null))throw new InvalidDataException("翌年の期首数量が未照合です。");
        Scope.ValidateOpenings(requirements,openings);
        var carries=previous.BasisComparisons.Select(b=>new BasisCarry(b.Key,b.Rule,b.Quantity,b.YenCost)).ToArray();
        foreach(var carry in carries)
        {
            var previousRows=previousResult.Details.Where(d=>d.Fx.Trade.Security==carry.Key.Security.Name&&d.Currency==carry.Key.Security.Currency&&d.Fx.Trade.Account==carry.Key.Account).Select(d=>d.Fx.Trade);
            var nextRows=selection.Trades.Where(t=>t.Security==carry.Key.Security.Name&&t.Currency==carry.Key.Security.Currency&&t.Account==carry.Key.Account);
            if(previousRows.Any(t=>t.Receipt==null||t.Receipt<t.Date||t.Receipt>boundary) ||
                nextRows.Any(t=>t.Receipt==null||t.Receipt<t.Date||t.Receipt>nextBoundary))
                throw new InvalidDataException("商品別引継ぎには原本受渡日と年末未受渡取引の確認が必要です。");
            if(openings[carry.Key].Quantity!=carry.Quantity)throw new InvalidDataException("商品別引継ぎ数量が一致しません。");
        }
        return new(selection,openings){BasisCarryOpenings=carries};
    }
    public static void Verify(WorkSnapshot previous,WorkSnapshot next)
    {
        if(previous.CustomerCode!=next.CustomerCode)throw new InvalidDataException("前年度と翌年度の顧客が一致しません。");
        var plan=Prepare(previous,next.Preview);
        var selection=next.Selection();
        if(selection.Start!=plan.Selection.Start || selection.End!=plan.Selection.End ||
           !selection.Keys.SequenceEqual(plan.Selection.Keys) || !selection.Trades.SequenceEqual(plan.Selection.Trades) ||
           !next.BasisCarryOpenings.OrderBy(c=>c.Key.Security.Name,StringComparer.Ordinal).ThenBy(c=>c.Key.Security.Currency,StringComparer.Ordinal).ThenBy(c=>c.Key.Account).SequenceEqual(plan.BasisCarryOpenings.OrderBy(c=>c.Key.Security.Name,StringComparer.Ordinal).ThenBy(c=>c.Key.Security.Currency,StringComparer.Ordinal).ThenBy(c=>c.Key.Account)) ||
           next.Openings.Length!=plan.Openings.Count || next.Openings.Any(x=>!plan.Openings.TryGetValue(x.Key,out var opening)||opening!=x.Value))
            throw new InvalidDataException("翌年の取引範囲または引継期首が変更されています。");
    }
}
