namespace Mmf.Core;

public record AnnualPlan(Selection Selection,Dictionary<AccountKey,Opening> Openings)
{
    public BasisCarry[] BasisCarryOpenings {get;init;}=[];
}
public static class AnnualContinuation
{
    // An auditable continuation: retain prior securities and admit explicitly zero-opening new securities,
    // explicit calendar year-end checkpoints, no overlapping transactions.
    public static AnnualPlan Prepare(WorkSnapshot previous,Preview next)
    {
        bool native=previous.Preview.IsNativeSubset||next.IsNativeSubset;
        if(native)
        {
            if(previous.Preview.NativeEvidence is not NativeProvenance priorEvidence||next.NativeEvidence is not NativeProvenance nextEvidence||
                previous.Preview.Bond!=null||next.Bond!=null||!priorEvidence.Identities.SequenceEqual(nextEvidence.Identities))
                throw new InvalidDataException("全銘柄形式の年度引継ぎは同一選択銘柄の原本情報が必要です。旧履歴は再取込してください。");
            NativeCalculation.Verify(next);
        }
        var previousResult=previous.Replay();
        int year=previous.End.Year;
        if(year>=9999)throw new InvalidDataException("翌年の範囲が不正です。");
        var boundary=new DateOnly(year,12,31);
        var nextBoundary=new DateOnly(year+1,12,31);
        if(native && (previous.Preview.NativeEvidence!.End!=boundary||next.NativeEvidence!.Start!=boundary||next.NativeEvidence.End!=nextBoundary))
            throw new InvalidDataException("全銘柄形式の原本基準日が前年12月31日から翌年12月31日までと一致しません。");
        var priorKeys=previous.Keys.ToHashSet();
        var allPrior=Scope.Keys(previous.Preview).ToHashSet();
        if(!priorKeys.SetEquals(allPrior) || previous.Preview.Trades.Any(t=>t.Date>previous.End) ||
            previous.Preview.References.Count!=priorKeys.Count || !priorKeys.SetEquals(previous.Preview.References.Select(r=>r.Key)) ||
            previous.Preview.References.Any(r=>r.LastCheckpoint!=boundary))
            throw new InvalidDataException("前回履歴は全対象銘柄の年末残高まで照合済みである必要があります。");
        if(next.Issues.Count!=0 || next.Native!=null || (next.RequestId!=null&&!next.RequestVerified) ||
           Scope.Keys(next).Length==0 || next.Trades.Any(t=>t.Date.Year!=year+1) ||
           next.References.Any(r=>r.LastCheckpoint!=nextBoundary))
            throw new InvalidDataException("翌年1年分の取引のみ・年末原本残高照合済みの台帳を選択してください。");
        var nextKeys=Scope.Keys(next).ToHashSet();
        if(!priorKeys.IsSubsetOf(nextKeys)||next.References.Count!=nextKeys.Count||!nextKeys.SetEquals(next.References.Select(r=>r.Key)))
            throw new InvalidDataException("前年銘柄の省略または翌年の原本残高照合不足があります。売却済み銘柄も明示してください。");
        var added=nextKeys.Except(priorKeys).OrderBy(k=>k.Name,StringComparer.Ordinal).ThenBy(k=>k.Currency,StringComparer.Ordinal).ToArray();
        foreach(var key in added)
        {
            var reference=next.References.Single(r=>r.Key==key);
            if(!reference.ExplicitOpeningQuantity||reference.BeforeFirstTrade!=0)
                throw new InvalidDataException("新規銘柄は原本で期首数量ゼロを明示確認してください。");
            if(priorKeys.Any(k=>k.Name==key.Name&&k.Currency!=key.Currency))
                throw new InvalidDataException("同一名称の通貨変更は自動引継ぎできません。");
        }
        var range=Scope.DateRange(next);
        var selection=Scope.Select(next,range.Start,range.End,previous.Keys.Concat(added));
        var openings=previousResult.Accounts.ToDictionary(a=>a.Key,a=>new Opening(a.Quantity,a.ForeignCost,a.YenCost));
        foreach(var key in added)
            foreach(var account in new[]{Account.General,Account.Specific})
                openings.Add(new(key,account),new(0,0,0));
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
