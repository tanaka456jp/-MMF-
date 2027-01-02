using Mmf.Core;
using System.Globalization;

// Native fixture to run only in a separately approved candidate.
static class ExactUiDecimalRegression
{
    public static void Run(Action<bool,string> check)
    {
        foreach(var (text,value) in new (string,decimal)[]{
            ("0",0m),("-0.000",0m),("+1,234.5000",1234.5m),("-1,234.5",-1234.5m),
            ("79,228,162,514,264,337,593,543,950,335",decimal.MaxValue),
            ("0.0000000000000000000000000001",0.0000000000000000000000000001m),
            (".5",0.5m),("1.",1m),("0000.5000",0.5m),(" 12,345 ",12345m)})
            check(AcceptancePresentation.TryParseUiDecimal(text,out var actual)&&actual==value,"manual UI exact numeric accepted");
        foreach(var text in new[]{"1,2","1,,234","1234,567","1,234.5,6","1,234-","-1,,234",
            "1.00000000000000000000000000001","0.00000000000000000000000000001", "79228162514264337593543950336",
            "1e3","１．２",""," ","1,234.","NaN"})
            check(!AcceptancePresentation.TryParseUiDecimal(text,out var actual)&&actual==0,"manual UI malformed or inexact numeric rejected");
        var hidden="1.00000000000000000000000000001";
        check(decimal.TryParse(hidden,NumberStyles.Number,CultureInfo.InvariantCulture,out var previous)&&previous==1m&&
            !AcceptancePresentation.TryParseUiDecimal(hidden,out _),"existing input formerly rounded equal is not compatible now");
        var nearZero="0.00000000000000000000000000001";
        check(decimal.TryParse(nearZero,NumberStyles.Number,CultureInfo.InvariantCulture,out var zero)&&zero==0m&&
            !AcceptancePresentation.TryParseUiDecimal(nearZero,out _),"nonzero text cannot satisfy verified zero-opening check");
        check(AcceptancePresentation.TryParseUiDecimal("150.125",out var rate,allowGrouping:false)&&rate==150.125m&&
            !AcceptancePresentation.TryParseUiDecimal("1,234",out _,allowGrouping:false)&&
            !AcceptancePresentation.TryParseUiDecimal("+150",out _,allowGrouping:false)&&
            !AcceptancePresentation.TryParseUiDecimal(" 150",out _,allowGrouping:false),"manual FX rate exact without grouping");
    }
}
