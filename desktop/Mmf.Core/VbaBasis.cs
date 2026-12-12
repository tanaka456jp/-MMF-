namespace Mmf.Core;

// Port of ModuleMMFCalc.bas at be4764c: reference parity, not a tax-law determination.
public enum BasisProfile { GeneralShares, NomuraSpecificShares, GeneralFund10000, GeneralMmf, NomuraSpecificMmf, SbiSpecificMmf }
public enum YenRounding { RequireInteger, Truncate, NearestAwayFromZero, Ceiling }
public record BasisRule(BasisProfile Profile,int Quote,int Decimals)
{
    public bool RequireVbaEvidence {get;init;}
    public YenRounding ConversionRounding {get;init;}=YenRounding.RequireInteger;
    public string ConversionLabel=>ConversionRounding switch {
        YenRounding.RequireInteger=>"整数円のみ",YenRounding.Truncate=>"換算額切捨て",
        YenRounding.NearestAwayFromZero=>"換算額四捨五入",YenRounding.Ceiling=>"換算額切上げ",
        _=>throw new InvalidDataException("円貨換算端数処理が不正です。")};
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
        if(!Enum.IsDefined(account)||!Enum.IsDefined(ConversionRounding)||!correct||general!=(account==Account.General))
            throw new InvalidDataException("商品・口座・単価表示単位を確認してください。");
    }
}
public record BasisRow(Trade Trade,decimal YenAmount,decimal? SaleUnit,decimal? SaleCost,decimal? Gain,decimal Quantity,decimal YenCost)
{
    public decimal? BeforeYenRounding {get;init;}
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
    public static decimal? ClosingUnit(decimal q,decimal y,BasisRule rule)
    {
        Number(q);Number(y,rule.CostScale);Need((q==0)==(y==0),"残高数量と取得費を確認してください。");
        return q==0?null:Unit(q,y,rule);
    }
    static decimal Unit(decimal q,decimal y,BasisRule rule)
    {
        var scaled=y*rule.Quote*rule.Scale;
        var unit=decimal.Truncate(scaled/q);
        if(unit*q<scaled)unit++;
        return unit/rule.Scale;
    }
    static decimal ResolveInteger(FxResolution x,BasisRule rule)
    {
        var value=x.Yen??throw new InvalidDataException("円貨額が未確認です。");
        if(value<=0||value>Max)throw new InvalidDataException("円貨額が範囲外です。");
        if(rule.RequireVbaEvidence)
        {
            if(x.Trade.Account==Account.Specific&&x.Trade.Currency!="JPY"&&x.Trade.Yen==null)
                throw new InvalidDataException("既存VBAの特定口座方式には資料で確認した円貨額が必要です。");
            if(x.Trade.Account==Account.General&&x.Trade.Currency!="JPY"&&x.Trade.Yen==null)
            {
                if(rule.ConversionRounding!=YenRounding.NearestAwayFromZero||x.Rate is not decimal verifiedRate||verifiedRate<=0||
                    x.Trade.ForeignAmount*verifiedRate!=value||(x.Source!="指定レート"&&x.Source!="MURC年次公表値"))
                    throw new InvalidDataException("既存VBAの一般口座換算は確認済みレートと四捨五入を指定してください。");
            }
        }
        if(decimal.Truncate(value)==value)return value;
        // Only explicit, reproducible conversion results may be rounded. Never change
        // original yen amounts or JPY transactions.
        if(rule.ConversionRounding==YenRounding.RequireInteger||x.Trade.Yen!=null||x.Trade.Currency=="JPY"||
            x.Rate is not decimal rate||rate<=0||x.Trade.ForeignAmount*rate!=value||
            (x.Source!="指定レート"&&x.Source!="MURC年次公表値"))
            throw new InvalidDataException("小数円の原本額または換算根拠を確認してください。換算額の丸めは明示選択が必要です。");
        var rounded=rule.ConversionRounding switch {
            YenRounding.Truncate=>decimal.Truncate(value),
            YenRounding.NearestAwayFromZero=>decimal.Round(value,0,MidpointRounding.AwayFromZero),
            YenRounding.Ceiling=>decimal.Ceiling(value),
            _=>throw new InvalidDataException("円貨換算端数処理が不正です。")
        };
        if(rounded<=0||rounded>Max)throw new InvalidDataException("丸め後の円貨額がゼロまたは上限超過です。");
        return rounded;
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
            Number(t.Quantity);Number(ResolveInteger(x,rule));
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
            var t=x.Trade;decimal amount=ResolveInteger(x,rule);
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
            rows.Add(new(t,amount,unit,basis,gain,q,y){BeforeYenRounding=amount!=x.Yen?x.Yen:null});
        }
        return new(rule,q,y,q>0?Unit(q,y,rule):null,rows);
    }
}
