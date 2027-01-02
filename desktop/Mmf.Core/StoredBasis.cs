namespace Mmf.Core;

// A versioned product-rule comparison attached to an immutable ordinary reference snapshot.
// It is not a replacement for the unrounded calculation or a tax approval.
public record StoredBasis(AccountKey Key,BasisRule Rule,decimal Quantity,decimal YenCost,decimal? ClosingUnit,BasisRow[] Rows)
{
    public BasisResult Result()=>new(Rule,Quantity,YenCost,ClosingUnit,Rows);
    public static StoredBasis Calculate(ReferenceResult source,AccountKey key,BasisRule rule,decimal? carriedYen=null)
    {
        var account=source.Accounts.SingleOrDefault(a=>a.Key==key)??throw new InvalidDataException("商品別計算の対象口座がありません。");
        var input=source.Details.Where(x=>x.Fx.Trade.Security==key.Security.Name&&x.Fx.Trade.Currency==key.Security.Currency&&x.Fx.Trade.Account==key.Account).Select(x=>x.Fx);
        var result=VbaBasis.Run(key,carriedYen.HasValue?account.Opening with {YenCost=carriedYen.Value}:account.Opening,rule,input);
        if(result.Quantity!=account.Quantity)throw new InvalidDataException("商品別計算の残高数量が一致しません。");
        return new(key,rule,result.Quantity,result.YenCost,result.ClosingUnit,result.Rows.ToArray());
    }
    public void Verify(ReferenceResult source,decimal? carriedYen=null)
    {
        var rebuilt=Calculate(source,Key,Rule,carriedYen);
        if(Quantity!=rebuilt.Quantity||YenCost!=rebuilt.YenCost||ClosingUnit!=rebuilt.ClosingUnit||!Rows.SequenceEqual(rebuilt.Rows))
            throw new InvalidDataException("商品別丸めの保存値が再計算と一致しません。");
    }
}

public record BasisCarry(AccountKey Key,BasisRule Rule,decimal Quantity,decimal YenCost);
public record BasisYear(DateOnly AsOf,string Status,decimal Quantity,decimal YenCost,decimal Gain,decimal SaleCost);
public static class BasisYears
{
    // Explicit grouping convention, not a legal choice of recognition date.
    public static IReadOnlyList<BasisYear> Summarize(StoredBasis basis,Opening opening,bool receipt,DateOnly? noTradeAsOf=null)
    {
        var result=new List<BasisYear>();var rows=basis.Rows;
        if(rows.Length==0)
        {
            if(noTradeAsOf.HasValue)result.Add(new(noTradeAsOf.Value,"無取引・原本基準日",opening.Quantity,opening.YenCost,0,0));
            return result;
        }
        int year=rows[0].Date.Year;
        decimal q=opening.Quantity,y=opening.YenCost,gain=0,cost=0;
        DateOnly? last=null;
        foreach(var row in rows)
        {
            var date=receipt?(row.Receipt??throw new InvalidDataException("受渡日が未確認です。")):row.Date;
            if(date<row.Date||(last.HasValue&&date<last.Value))throw new InvalidDataException("年次集計の日付順を確認してください。");
            while(year<date.Year)
            {
                result.Add(new(new(year,12,31),"年末参考残高",q,y,gain,cost));year++;gain=0;cost=0;
            }
            q=row.Quantity;y=row.YenCost;gain+=row.Gain??0;cost+=row.SaleCost??0;last=date;
        }
        result.Add(new(last!.Value,receipt?"最終受渡日現在":"最終約定日現在",q,y,gain,cost));
        return result;
    }
}

public record GeneralUnitEntry(string Security,string Currency,DateOnly? AsOf,decimal Quantity,decimal? YenCost,int? Quote,int? Decimals,decimal? Unit,string Status);
public static class GeneralUnitList
{
    // Domestic product comparisons do not require settlement dates. Receipt
    // presence alone therefore cannot justify a settlement-date reference.
    // Use saved calculation order (as for BasisYears); never sort by receipt,
    // change a receipt or infer one from the trade date.
    static (DateOnly AsOf,string Status) DisplayDate(BasisRow[] rows,DateOnly noTradeEnd)
    {
        if(rows.Length==0)return (noTradeEnd,"無取引・対象終了日");
        DateOnly? priorReceipt=null;
        bool missing=false,inconsistent=false;
        foreach(var row in rows)
        {
            if(row.Receipt is not DateOnly day){missing=true;continue;}
            if(day<row.Date||(priorReceipt.HasValue&&day<priorReceipt.Value))inconsistent=true;
            priorReceipt=day; // compare known dates even across a missing receipt
        }
        if(!missing&&!inconsistent&&priorReceipt.HasValue)return (priorReceipt.Value,"最終受渡日");
        var reason=missing&&inconsistent?"受渡未確認・受渡日不整合":missing?"受渡未確認":"受渡日不整合";
        return (rows.Max(row=>row.Date),"最終約定日（参考・"+reason+"）");
    }

    public static IReadOnlyList<GeneralUnitEntry> Build(WorkSnapshot snapshot)
    {
        var result=snapshot.Replay();
        return result.Accounts.Where(a=>a.Key.Account==Account.General).Select(a=>{
            var b=snapshot.BasisComparisons.SingleOrDefault(x=>x.Key==a.Key);
            if(b==null)return new GeneralUnitEntry(a.Security,a.Currency,null,a.Quantity,null,null,null,null,"商品別規則未保存");
            var (asOf,dateStatus)=DisplayDate(b.Rows,snapshot.End);
            return new GeneralUnitEntry(a.Security,a.Currency,asOf,b.Quantity,b.YenCost,b.Rule.Quote,b.Rule.Decimals,
                VbaBasis.ClosingUnit(b.Quantity,b.YenCost,b.Rule),
                dateStatus+" / "+(b.Rule.RequireVbaEvidence?"VBA入力条件確認":"比較条件")+" / "+b.Rule.ConversionLabel);
        }).ToArray();
    }
}
