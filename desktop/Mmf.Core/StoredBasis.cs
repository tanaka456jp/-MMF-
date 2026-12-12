namespace Mmf.Core;

// A versioned product-rule comparison attached to an immutable ordinary reference snapshot.
// It is not a replacement for the unrounded calculation or a tax approval.
public record StoredBasis(AccountKey Key,BasisRule Rule,decimal Quantity,decimal YenCost,decimal? ClosingUnit,BasisRow[] Rows)
{
    public BasisResult Result()=>new(Rule,Quantity,YenCost,ClosingUnit,Rows);
    public static StoredBasis Calculate(ReferenceResult source,AccountKey key,BasisRule rule)
    {
        var account=source.Accounts.SingleOrDefault(a=>a.Key==key)??throw new InvalidDataException("商品別計算の対象口座がありません。");
        var input=source.Details.Where(x=>x.Fx.Trade.Security==key.Security.Name&&x.Fx.Trade.Currency==key.Security.Currency&&x.Fx.Trade.Account==key.Account).Select(x=>x.Fx);
        var result=VbaBasis.Run(key,account.Opening,rule,input);
        if(result.Quantity!=account.Quantity)throw new InvalidDataException("商品別計算の残高数量が一致しません。");
        return new(key,rule,result.Quantity,result.YenCost,result.ClosingUnit,result.Rows.ToArray());
    }
    public void Verify(ReferenceResult source)
    {
        var rebuilt=Calculate(source,Key,Rule);
        if(Quantity!=rebuilt.Quantity||YenCost!=rebuilt.YenCost||ClosingUnit!=rebuilt.ClosingUnit||!Rows.SequenceEqual(rebuilt.Rows))
            throw new InvalidDataException("商品別丸めの保存値が再計算と一致しません。");
    }
}
