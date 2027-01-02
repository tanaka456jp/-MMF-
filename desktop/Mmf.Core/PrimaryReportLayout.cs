namespace Mmf.Core;

// Layout contract only. Existing report rendering remains unchanged until
// both primary formats have independent acceptance evidence.
public static class PrimaryReportLayout
{
    public static string[] DetailHeaders()=>["取引日","区分","数量","売買額","売取得費","売損益","残数量","残高取得費","為替","備考・確認"];
    public static string[] SummaryHeaders()=>["取引開始日","終了日","備考／取引区分","特定口座数量","一般口座数量","一般口座取得単価（円）","合計残高数量","合計残高（外貨）"];
    public const bool DetailLandscape=false;
    public const bool SummaryLandscape=true;
    public const double ForeignFontPoints=8;
    public const double YenFontPoints=11;
    public static double[] DetailWeights()=>[15,7,8,13,9,9,8,14,7,10];
    public static double[] SummaryWeights()=>[11,11,25,11,11,13,10,8];
}
