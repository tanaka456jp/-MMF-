namespace Mmf.Core;

// Presentation-only projection for a future compact transfer detail layout.
// Keep the two accounts independent and never derive foreign basis from yen.
internal sealed record TransferBalancePresentation(
    string Quantity, InlineReportAmount Basis, string YenUnit)
{
    public static TransferBalancePresentation From(Opening balance, string currency)
    {
        return new(
            ReferenceReports.N(balance.Quantity),
            new InlineReportAmount(balance.YenCost, currency == "JPY" ? null : balance.ForeignCost),
            ReferenceReports.PerQuantityYen(balance));
    }
}
