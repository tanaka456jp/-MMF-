namespace Mmf.Core;

// Calculate a next-year comparison from two independently replayable histories.
// No inference of opening quantities, no reuse across customers or securities.
public record SpecialGeneralAnnualPlan(DateOnly Boundary,Opening GeneralReference,Opening SpecificReference,
    decimal GeneralComparisonOpeningYen,SpecialGeneralComparison Comparison);
public static class SpecialGeneralContinuation
{
    record Prior(string Customer,string Code,ExternalHistoryResult History,SpecialGeneralComparison? Comparison);
    static Prior From(InternalSnapshot s)=>new(s.CustomerCode,s.Code,s.Replay().History,s.GeneralComparison);
    static Prior From(ExternalSnapshot s)=>new(s.CustomerCode,s.Code,s.Replay(),s.GeneralComparison);
    public static SpecialGeneralAnnualPlan Prepare(InternalSnapshot previous,InternalSnapshot next)=>Prepare(From(previous),next);
    public static SpecialGeneralAnnualPlan Prepare(ExternalSnapshot previous,InternalSnapshot next)=>Prepare(From(previous),next);
    public static SpecialGeneralAnnualPlan Prepare(InternalSnapshot previous,ExternalSnapshot next)=>Prepare(From(previous),next);
    public static SpecialGeneralAnnualPlan Prepare(ExternalSnapshot previous,ExternalSnapshot next)=>Prepare(From(previous),next);
    // Only the local history store calls these after independently verifying every prior link.
    internal static SpecialGeneralAnnualPlan PrepareLinked(string customer,string code,ExternalHistoryResult previous,SpecialGeneralComparison comparison,InternalSnapshot next)
        =>Prepare(new Prior(customer,code,previous,comparison),next);
    internal static SpecialGeneralAnnualPlan PrepareLinked(string customer,string code,ExternalHistoryResult previous,SpecialGeneralComparison comparison,ExternalSnapshot next)
        =>Prepare(new Prior(customer,code,previous,comparison),next);
    internal static SpecialGeneralAnnualPlan PrepareLinked(string customer,string code,ExternalHistoryResult previous,SpecialGeneralComparison comparison,OrdinaryAnnualBridge next)
        =>Build(new Prior(customer,code,previous,comparison),next.Snapshot.CustomerCode,next.Code,next.History,next.General,next.Specific,next.Comparison,next.Calculate);
    static SpecialGeneralAnnualPlan Prepare(Prior previous,InternalSnapshot next)
    {
        var result=next.Replay();
        return Build(previous,next.CustomerCode,next.Code,result.History,next.General,next.Specific,next.GeneralComparison,
            (rule,carry)=>SpecialGeneralBasis.CalculateVerified(next,result,rule,carry));
    }
    static SpecialGeneralAnnualPlan Prepare(Prior previous,ExternalSnapshot next)
    {
        var result=next.Replay();
        return Build(previous,next.CustomerCode,next.Code,result,next.General,next.Specific,next.GeneralComparison,
            (rule,carry)=>SpecialGeneralBasis.CalculateVerified(next,result,rule,carry));
    }
    static SpecialGeneralAnnualPlan Build(Prior previous,string customer,string code,ExternalHistoryResult next,Opening general,Opening specific,
        SpecialGeneralComparison? existing,Func<BasisRule,decimal,SpecialGeneralComparison> calculate)
    {
        var prior=previous.History;
        var comparison=previous.Comparison??throw new InvalidDataException("前年の一般口座商品別比較を保存してください。");
        if(previous.Customer!=customer||previous.Code!=code||prior.Key!=next.Key)
            throw new InvalidDataException("顧客・銘柄コード・銘柄名・通貨が一致しません。");
        var boundary=prior.End;
        if(boundary.Year>=9999||boundary!=new DateOnly(boundary.Year,12,31)||next.Start!=boundary||
            next.End!=new DateOnly(boundary.Year+1,12,31))
            throw new InvalidDataException("前年12月31日と翌年1年分の原本基準日が必要です。");
        if(prior.Result.General!=general||prior.Result.Specific!=specific)
            throw new InvalidDataException("前年参考簿価と翌年口座別期首が一致しません。");
        if(comparison.Checkpoints.Length==0||comparison.Checkpoints[^1].AsOf!=boundary||
            comparison.Quantity!=general.Quantity||comparison.Checkpoints[^1].Quantity!=general.Quantity||
            comparison.Checkpoints[^1].YenCost!=comparison.YenCost)
            throw new InvalidDataException("前年商品別取得費の年末照合が不足しています。");
        if(next.Result.Details.Any(x=>x.Event.Date<=boundary||x.Event.Date>next.End))
            throw new InvalidDataException("翌年の取引期間が重複または範囲外です。");
        var rebuilt=calculate(comparison.Rule,comparison.YenCost);
        if(existing!=null)SpecialGeneralBasis.Verify(existing,rebuilt);
        return new(boundary,general,specific,comparison.YenCost,rebuilt);
    }
}
