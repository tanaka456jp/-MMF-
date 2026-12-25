using ClosedXML.Excel;

namespace Mmf.Core;

// Presentation only. One transaction row, two baselines within its amount cell.
// Callers establish currency identity and evidence; no conversion or rounding.
public sealed record InlineReportAmount(decimal? Yen, decimal? Foreign)
{
    public string Primary => ReferenceReports.N(Yen);
    public string Secondary => Foreign.HasValue ? "(" + ReferenceReports.N(Foreign) + ")" : "";
    public string Text => Secondary.Length == 0 ? Primary : Secondary + "\n" + Primary;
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
