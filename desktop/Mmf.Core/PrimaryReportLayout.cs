namespace Mmf.Core;

// Layout contract only. Existing report rendering remains unchanged until
// both primary formats have independent acceptance evidence.
public static class PrimaryReportLayout
{
    public static string[] DetailHeaders()=>["取引日","区分","売買数量","売買額（円・外貨）","売取得費（円）","売損益（円）","残数量","残高取得費（円・外貨）","換算レート","備考・確認"];
    public static string[] SummaryHeaders()=>["取引開始日","終了日","備考／取引区分","特定口座数量","一般口座数量","一般口座取得単価（円）","合計残高数量","合計残高（外貨）"];
    public const bool DetailLandscape=false;
    public const bool SummaryLandscape=true;
    public const double ForeignFontPoints=8;
    public const double YenFontPoints=11;
    // Keep the complete yyyy/MM/dd date on one printed baseline. The
    // previous first-column weight 10 split even the fixed synthetic dates
    // at the final digit in the actual A4 portrait Excel PDF.
    // Increase that column's share, retaining all other relative weights
    // and the existing two-baseline yen/foreign amount rendering.
    public static double[] DetailWeights()=>[12,6,10,13,10,10,10,14,8,9];
    public static double[] SummaryWeights()=>[11,11,25,11,11,13,10,8];
}
