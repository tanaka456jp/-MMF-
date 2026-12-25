using ClosedXML.Excel;

namespace Mmf.Core;

// Presentation only. No currency conversion, rounding or account aggregation.
// Candidate component; callers must establish the currency and amount evidence.
public sealed record InlineReportAmount(decimal? Yen, decimal? Foreign)
{
    public string Primary => ReferenceReports.N(Yen);
    public string Secondary => Foreign.HasValue ? " (" + ReferenceReports.N(Foreign) + ")" : "";
    public string Text => Primary + Secondary;
    public const double PrimaryPoints = 11;
    public const double SecondaryPoints = 8;
    public void WriteExcel(IXLCell cell)
    {
        cell.Value = "";
        var rich = cell.CreateRichText();
        rich.AddText(Primary).SetFontSize(PrimaryPoints).SetBold();
        if (Secondary.Length != 0)
            rich.AddText(Secondary).SetFontSize(SecondaryPoints);
        cell.Style.Alignment.WrapText = false;
        cell.Style.Alignment.ShrinkToFit = false;
        cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;
    }
}
