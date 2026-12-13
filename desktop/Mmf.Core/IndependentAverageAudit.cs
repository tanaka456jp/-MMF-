namespace Mmf.Core;

// Independent numerical cross-check of the unrounded reference computation.
// Compute the REMAINING basis using the retained quantity fraction, not the
// production calculator's sold-cost subtraction. Not a tax rounding policy.
public static class IndependentAverageAudit
{
    const decimal Tolerance=0.00000001m;
    static bool Near(decimal? a,decimal? b)=>a.HasValue==b.HasValue&&
        (!a.HasValue||Math.Abs(a.Value-b!.Value)<=Tolerance);
    public static bool Matches(IReadOnlyList<Trade> trades,IReadOnlyDictionary<AccountKey,Opening> openings,
        ReferenceResult result,Func<Trade,decimal?> yenAmount)
    {
        if(result.Details.Count!=trades.Count||result.Accounts.Count!=openings.Count||
            result.Accounts.Select(a=>a.Key).Distinct().Count()!=openings.Count||
            trades.Select(t=>(t.Source,t.Row)).Distinct().Count()!=trades.Count)return false;
        foreach(var (key,opening) in openings)
        {
            var account=result.Accounts.SingleOrDefault(a=>a.Key==key);
            if(account==null||account.Opening!=opening)return false;
            var rows=trades.Where(t=>t.Security==key.Security.Name&&t.Currency==key.Security.Currency&&t.Account==key.Account)
                .OrderBy(t=>t.Date).ThenBy(t=>t.Row).ToArray();
            var actual=result.Details.Where(x=>x.Fx.Trade.Security==key.Security.Name&&x.Fx.Trade.Currency==key.Security.Currency&&x.Fx.Trade.Account==key.Account).ToArray();
            if(rows.Length!=actual.Length)return false;
            decimal quantity=opening.Quantity,foreign=opening.ForeignCost,yen=opening.YenCost,salesBasis=0,gains=0;
            for(int i=0;i<rows.Length;i++)
            {
                var row=rows[i];var calc=actual[i];var amount=yenAmount(row);
                if(amount is not >0||row.Quantity<=0||row.ForeignAmount<=0||calc.Fx.Trade!=row||!Near(calc.Yen,amount))return false;
                decimal? sold=null,gain=null;
                if(row.Kind==Kind.Sell)
                {
                    if(quantity<=0||row.Quantity>quantity)return false;
                    var remaining=quantity-row.Quantity;
                    var retained=remaining/quantity;
                    var nextYen=yen*retained;
                    var nextForeign=foreign*retained;
                    sold=yen-nextYen;gain=amount.Value-sold.Value;
                    salesBasis+=sold.Value;gains+=gain.Value;
                    quantity=remaining;yen=nextYen;foreign=nextForeign;
                }
                else if(row.Kind is Kind.Buy or Kind.Reinvest)
                {
                    quantity+=row.Quantity;foreign+=row.ForeignAmount;yen+=amount.Value;
                }
                else return false;
                if(calc.Quantity!=quantity||!Near(calc.YenCost,yen)||!Near(calc.Balance.ForeignCost,foreign)||
                    !Near(calc.SaleCost,sold)||!Near(calc.Gain,gain))return false;
            }
            if(account.Quantity!=quantity||!Near(account.YenCost,yen)||!Near(account.ForeignCost,foreign)||
                !Near(account.SaleCost,salesBasis)||!Near(account.Gain,gains))return false;
        }
        return trades.All(t=>openings.ContainsKey(new(new(t.Security,t.Currency),t.Account)));
    }
}
