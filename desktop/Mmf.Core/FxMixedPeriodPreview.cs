using System.Globalization;
using System.Numerics;

namespace Mmf.Core;

// Transient, local, display-only projection. The caller MUST provide separately obtained
// evidence, including each out-of-band head; neither a stored output nor FxMixedReference
// supplied by the caller can be displayed through this entry point. No export/filing type.
public sealed class FxMixedPeriodPreview
{
    public const string Notice="参考照合のみ・申告未採用。照合時点の表示です。再表示時は原本と保存版を再照合してください。";
    public sealed class AccountLine
    {
        public string AccountLabel{get;}
        public string Quantity{get;}
        public string ForeignBasis{get;}
        public string YenBasis{get;}
        public string YenPerSingleUnit{get;}
        internal AccountLine(string label,Opening balance,string currency,string quantityUnit,string perUnit)
        {
            AccountLabel=label+"（参考・申告未採用）";
            Quantity=ReferenceReports.N(balance.Quantity)+" "+quantityUnit;
            ForeignBasis=ReferenceReports.N(balance.ForeignCost)+" "+currency;
            YenBasis=ReferenceReports.N(balance.YenCost)+" 円";
            YenPerSingleUnit=UnitPrice(balance.YenCost,balance.Quantity,perUnit,quantityUnit);
        }
    }
    public string Status=>Notice;
    public string OwnerKey{get;}
    public string CustodianKey{get;}
    public string SecurityCode{get;}
    public string SecurityName{get;}
    public string Currency{get;}
    public string Period{get;}
    public string QuoteConvention{get;}
    public AccountLine General{get;}
    public AccountLine Specific{get;}

    FxMixedPeriodPreview(FxMixedReference r,ManualFxReferenceScope selection,DateOnly from)
    {
        OwnerKey=selection.OwnerKey;CustodianKey=selection.CustodianKey;SecurityCode=r.SecurityCode;
        SecurityName=r.SecurityName;Currency=r.Currency;
        Period=FormattableString.Invariant($"{from:yyyy-MM-dd} ～ {r.Through:yyyy-MM-dd}");
        var (quantityUnit,perUnit,quoted)=r.QuantityUnit switch
        {
            ManualForeignQuantityUnit.EquityShares when r.QuantityPerQuote==1m=>("株","1株","1株当たり"),
            ManualForeignQuantityUnit.BondFaceCurrencyUnits when r.QuantityPerQuote==100m=>
                ("額面"+r.Currency,"額面1 "+r.Currency,"額面100 "+r.Currency+" 当たり"),
            _=>throw new InvalidDataException("原本の数量単位と表示単位を確認してください。")
        };
        QuoteConvention="原本の価格表示："+quoted+"。下記の円貨取得単価は"+perUnit+"当たりの参考値です。";
        General=new("一般口座",r.General,r.Currency,quantityUnit,perUnit);
        Specific=new("特定口座",r.Specific,r.Currency,quantityUnit,perUnit);
    }

    public static FxMixedPeriodPreview FromOriginals(ManualFxReferenceScope selection,string selectedName,
        DateOnly selectedFrom,DateOnly selectedThrough,NativePreview mixed,DocumentedFxProduct product,
        ManualFxReferenceCut opening,ManualFxReferenceCut closing,IReadOnlyList<DocumentedFxFill> confirmations,
        IReadOnlyList<FxRegisteredSlice> registrations,IReadOnlyList<FxObservedMove> inventory,
        bool completeSeparateOriginalsChecked)
    {
        if(selection==null||mixed==null||product==null||opening?.Cut==null||closing?.Cut==null||
            confirmations==null||registrations==null||inventory==null||!completeSeparateOriginalsChecked||
            product.Scope!=selection||opening.Scope!=selection||closing.Scope!=selection||
            selectedName!=product.SecurityName||selectedFrom!=opening.Cut.Date||selectedThrough!=closing.Cut.Date)
            throw new InvalidDataException("選択した所有者・金融機関・銘柄・表示期間と独立原本一式を再確認してください。");
        var observed=FxProductPeriodReplay.CrossCheckRegisteredSlices(mixed,product,selection,opening,closing,
            confirmations,registrations,inventory,completeSeparateOriginalsChecked);
        return new(observed,selection,selectedFrom);
    }

    // Compute display digits from the two ORIGINAL decimal coefficients. Comparing a rounded
    // decimal quotient times quantity to the numerator can incorrectly suggest exact division.
    static (BigInteger value,int scale) Parts(decimal d)
    {
        int[] b=decimal.GetBits(d);
        return (((BigInteger)(uint)b[2]<<64)|((BigInteger)(uint)b[1]<<32)|(uint)b[0],(b[3]>>16)&255);
    }
    static string UnitPrice(decimal yen,decimal quantity,string perUnit,string quantityUnit)
    {
        if(quantity==0m)return "算出なし（残高ゼロ）";
        var a=Parts(yen);var b=Parts(quantity);
        BigInteger den=b.value*BigInteger.Pow(10,a.scale);
        var integer=BigInteger.DivRem(a.value*BigInteger.Pow(10,b.scale),den,out var rem);
        string frac="";
        for(int i=0;i<8&&rem!=0;i++){
            var digit=BigInteger.DivRem(rem*10,den,out rem);
            frac+=(char)('0'+(int)digit);
        }
        var digits=integer.ToString("N0",CultureInfo.InvariantCulture)+(frac.Length==0?"":"."+frac);
        string unit=" 円／"+perUnit;
        if(rem==0)return digits+unit;
        string exact=ReferenceReports.N(yen)+" 円 ÷ "+ReferenceReports.N(quantity)+" "+quantityUnit;
        return integer==0&&frac.All(x=>x=='0')?"正確な比："+exact+"（"+perUnit+"当たり）":
            digits+"…"+unit+"（正確な比："+exact+"）";
    }
}
