using ClosedXML.Excel;

namespace Mmf.Core;

// Presentation only. One transaction row, two baselines within its amount cell.
// Callers establish currency identity and evidence; no conversion or rounding.
public sealed record InlineReportAmount(decimal? Yen, decimal? Foreign)
{
    public string Primary => ReferenceReports.N(Yen);
    public string Secondary => Foreign.HasValue ? "(" + ReferenceReports.N(Foreign) + ")" : "";
    public string Text => Secondary.Length == 0 ? Primary : Secondary + "\n" + Primary;
    // ClosedXML on Windows can reopen a rich-text LF as CRLF.
    // Accept only the exact canonical text or the single intended separator variant.
    public bool MatchesExcelText(string actual) =>
        string.Equals(actual,Text,StringComparison.Ordinal) ||
        (Secondary.Length!=0 && string.Equals(actual,Secondary+"\r\n"+Primary,StringComparison.Ordinal));
    public const double PrimaryPoints = 11;
    public const double SecondaryPoints = 8;
    public void WriteExcel(IXLCell cell)
    {
        cell.Value = "";
        var rich = cell.CreateRichText();
        if (Secondary.Length != 0)
            rich.AddText(Secondary + "\n").SetFontSize(SecondaryPoints).SetBold(false);
        rich.AddText(Primary).SetFontSize(PrimaryPoints).SetBold();
        cell.Style.Alignment.WrapText = true;
        cell.Style.Alignment.ShrinkToFit = false;
        cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
        cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
    }
}
