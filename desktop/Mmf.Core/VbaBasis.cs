namespace Mmf.Core;

// Port of ModuleMMFCalc.bas at be4764c: reference parity, not a tax-law determination.
public enum BasisProfile { GeneralShares, NomuraSpecificShares, GeneralFund10000, GeneralMmf, NomuraSpecificMmf, SbiSpecificMmf }
public record BasisRule(BasisProfile Profile,int Quote,int Decimals)
{
    public int Scale=>Decimals switch {0=>1,1=>10,2=>100,3=>1000,4=>10000,_=>throw new InvalidDataException("単価小数桁が不正です。")};
    public bool NeedsReceipt=>Profile is BasisProfile.GeneralMmf or BasisProfile.NomuraSpecificMmf or BasisProfile.NomuraSpecificShares;
    public int CostScale=>Profile is BasisProfile.GeneralShares or BasisProfile.NomuraSpecificShares?1:Math.Max(10000,Quote*Scale);
    public void Validate(Account account)
    {
        var general=Profile is BasisProfile.GeneralShares or BasisProfile.GeneralFund10000 or BasisProfile.GeneralMmf;
        bool correct=Profile switch {
            BasisProfile.GeneralShares or BasisProfile.NomuraSpecificShares=>Quote==1&&Decimals==0,
            BasisProfile.GeneralFund10000=>Quote==10000&&Decimals==0,
            BasisProfile.GeneralMmf or BasisProfile.NomuraSpecificMmf=>(Quote is 1 or 100 or 10000)&&Decimals>=0&&Decimals<=4,
            BasisProfile.SbiSpecificMmf=>Quote==1&&Decimals==4,
            _=>false
        };
        if(!Enum.IsDefined(account)||!correct||general!=(account==Account.General))
            throw new InvalidDataException("商品・口座・単価表示単位を確認してください。");
    }
}
public record BasisRow(Trade Trade,decimal YenAmount,decimal? SaleUnit,decimal? SaleCost,decimal? Gain,decimal Quantity,decimal YenCost)
{
    public DateOnly Date=>Trade.Date;
    public DateOnly? Receipt=>Trade.Receipt;
    public string Kind=>Trade.KindName;
}
public record BasisResult(BasisRule Rule,decimal Quantity,decimal YenCost,decimal? ClosingUnit,IReadOnlyList<BasisRow> Rows);
public static class VbaBasis
{
    const decimal Max=999999999999999m;
    static void Need(bool ok,string message){if(!ok)throw new InvalidDataException(message);}
    static void Number(decimal value,int scale=1)
    {
        Need(value>=0&&value<=Max&&decimal.Truncate(value*scale)==value*scale,"数量・確定円貨額・小数桁が既存VBA仕様の範囲外です。");
    }
    static decimal Unit(decimal q,decimal y,BasisRule rule)
    {
        var scaled=y*rule.Quote*rule.Scale;
        var unit=decimal.Truncate(scaled/q);
        if(unit*q<scaled)unit++;
        return unit/rule.Scale;
    }
    public static BasisResult Run(AccountKey key,Opening opening,BasisRule rule,IEnumerable<FxResolution> source)
    {
        rule.Validate(key.Account);
        if(rule.Profile is BasisProfile.GeneralMmf or BasisProfile.NomuraSpecificMmf or BasisProfile.SbiSpecificMmf)
            Need(MurcAnnual.SupportedCurrencies.Contains(key.Security.Currency),"外貨MMFの通貨を確認してください。");
        if(rule.Profile is BasisProfile.GeneralShares or BasisProfile.NomuraSpecificShares or BasisProfile.GeneralFund10000)
            Need(key.Security.Currency=="JPY","国内商品用の規則です。");
        decimal q=opening.Quantity,y=opening.YenCost;
        Number(q);Number(y,rule.CostScale);Need((q==0)==(y==0),"期首数量と円貨取得費が一致しません。");
        var input=source.ToArray();var seen=new HashSet<(string,int)>();
        DateOnly? prior=null,priorReceipt=null;
        bool nomura=rule.Profile is BasisProfile.NomuraSpecificShares or BasisProfile.NomuraSpecificMmf;
        foreach(var x in input)
        {
            var t=x.Trade;
            Need(t.Security==key.Security.Name&&t.Currency==key.Security.Currency&&t.Account==key.Account&&Enum.IsDefined(t.Kind)&&
                t.Row>0&&!string.IsNullOrWhiteSpace(t.Source)&&seen.Add((t.Source,t.Row))&&x.Issue==null&&x.Yen is >0&&t.Quantity>0,
                "対象明細・確定円貨額を確認してください。");
            Number(t.Quantity);Number(x.Yen!.Value);
            Need(prior==null||t.Date>=prior,"約定日順が不正です。");
            if(rule.NeedsReceipt)
            {
                Need(t.Receipt!=null&&t.Receipt>=t.Date&&(priorReceipt==null||t.Receipt>=priorReceipt),"原本受渡日・日付順を確認してください。");
                if(nomura&&priorReceipt!=null)Need((prior==t.Date)==(priorReceipt==t.Receipt),"約定日と受渡日の同日取引が異なります。");
                priorReceipt=t.Receipt;
            }
            prior=t.Date;
        }
        var ordered=nomura?input.GroupBy(x=>x.Trade.Date).SelectMany(g=>g.OrderBy(x=>rule.Profile==BasisProfile.NomuraSpecificShares?(x.Trade.Kind==Kind.Sell?1:0):(x.Trade.Kind==Kind.Sell?0:1))).ToArray():input;
        var rows=new List<BasisRow>();
        foreach(var x in ordered)
        {
            var t=x.Trade;decimal amount=x.Yen!.Value;
            decimal? unit=null,basis=null,gain=null;
            if(t.Kind==Kind.Sell)
            {
                Need(t.Quantity<=q&&y>0,"売却数量が保有残高を超えています。");
                unit=Unit(q,y,rule);
                basis=unit.Value*t.Quantity/rule.Quote;
                q-=t.Quantity;y=unit.Value*q/rule.Quote;gain=amount-basis.Value;
                Need(basis<=Max&&y<=Max,"売却取得費が数値上限を超えています。");
            }
            else {q+=t.Quantity;y+=amount;}
            Number(q);Number(y,rule.CostScale);
            rows.Add(new(t,amount,unit,basis,gain,q,y));
        }
        return new(rule,q,y,q>0?Unit(q,y,rule):null,rows);
    }
}
