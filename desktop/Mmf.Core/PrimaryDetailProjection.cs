namespace Mmf.Core;

// Presentation-only projection. Preserve original calculation order and evidence.
// No renderer integration or tax acceptance is implied.
public static class PrimaryDetailProjection
{
    public static ReportPage Build(AccountSummary account, ReferenceResult result)
    {
        var key=account.Key.Security;
        var rows=new List<string[]>();
        var amounts=new Dictionary<(int Row,int Column),InlineReportAmount>();
        foreach(var x in result.Details.Where(x=>x.Security==key.Name&&x.Currency==key.Currency&&x.Fx.Trade.Account==account.Key.Account))
        {
            var trade=new InlineReportAmount(x.Yen,key.Currency=="JPY"?null:x.Fx.Trade.ForeignAmount);
            var balance=new InlineReportAmount(x.YenCost,key.Currency=="JPY"?null:x.Balance.ForeignCost);
            amounts.Add((rows.Count,3),trade);
            amounts.Add((rows.Count,7),balance);
            rows.Add([x.Date.ToString("yyyy/MM/dd",System.Globalization.CultureInfo.InvariantCulture),x.KindName,
                ReferenceReports.N(x.Fx.Trade.Quantity),trade.Text,ReferenceReports.N(x.SaleCost),
                ReferenceReports.N(x.Gain),ReferenceReports.N(x.Quantity),balance.Text,
                ReferenceReports.N(x.Rate),x.Fx.Type+" / "+x.FxSource+" / "+x.Fx.Trade.Source+" / 原本行 "+x.Fx.Trade.Row+" / 受渡 "+x.Fx.Trade.Receipt]);
        }
        var scope=account.AccountName+" / 期首数量 "+ReferenceReports.N(account.Opening.Quantity)
            +" / 期首円貨 "+ReferenceReports.N(account.Opening.YenCost)
            +(key.Currency=="JPY"?"":" / 期首外貨 "+ReferenceReports.N(account.Opening.ForeignCost));
        return new ReportPage("取得費計算明細表",key.Name,key.Currency,scope,PrimaryReportLayout.DetailHeaders(),rows.ToArray()){Amounts=amounts,PrimaryLayout=true,Landscape=false};
    }
}
