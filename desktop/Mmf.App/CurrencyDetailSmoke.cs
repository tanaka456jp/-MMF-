using System;
using System.Linq;
using System.Windows.Controls;
using System.Windows.Data;
using Mmf.Core;
namespace Mmf.App;

internal static class CurrencyDetailSmoke
{
    // Audit the actual result screens' WPF display bindings, not a replacement grid.
    // This is not a pixel, mouse, or physical monitor test.
    static Binding Column(DataGrid grid,string label,string field)
    {
        var matches=grid.Columns.OfType<DataGridTextColumn>().Where(c=>Equals(c.Header,label)).ToArray();
        if(matches.Length!=1 || matches[0].Binding is not Binding b || b.Path?.Path!=field)
            throw new InvalidOperationException($"Result column {label}: expected unique {field} binding");
        return b;
    }
    static string Shown(Binding binding,object row)
    {
        var text=new TextBlock{DataContext=row};
        text.SetBinding(TextBlock.TextProperty,binding);
        text.GetBindingExpression(TextBlock.TextProperty)!.UpdateTarget();
        return text.Text;
    }

    internal static void Ordinary(StackPanel page,CalculatedTrade row)
    {
        var detail=page.Children.OfType<DataGrid>().Single(g=>g.Columns.Any(c=>Equals(c.Header,"為替出典")));
        var currency=Column(detail,"通貨","Currency");
        _=Column(detail,"参考単価（円／1数量）","UnitCost");
        var source=Column(detail,"原本出典","Fx.Trade.Source");var sourceRow=Column(detail,"原本行","Fx.Trade.Row");
        var origin=row with {Fx=row.Fx with {Trade=row.Fx.Trade with {Source="SYN-ORIGINAL",Row=71}}};
        if(Shown(source,origin)!="SYN-ORIGINAL"||Shown(sourceRow,origin)!="71")throw new InvalidOperationException("Ordinary source locator not shown");
        var security=Column(detail,"銘柄","Security");
        foreach(var code in new[]{"USD","AUD"})
        {
            // Same symbol and row, different quote currency. No database/calculation mutation.
            var probe=row with {Fx=row.Fx with {Trade=row.Fx.Trade with {Currency=code}}};
            if(Shown(currency,probe)!=code || Shown(security,probe)!=row.Security)
                throw new InvalidOperationException("Different currencies indistinguishable in ordinary detail");
        }
    }

    internal static void Transfer(StackPanel page,string expected)
    {
        var grids=page.Children.OfType<DataGrid>().ToArray();
        var accounts=grids.Single(g=>g.Columns.Any(c=>Equals(c.Header,"期末数量")));
        var events=grids.Single(g=>g.Columns.Any(c=>Equals(c.Header,"一般数量")));
        _=Column(accounts,"外貨取得費","ForeignCost");_=Column(accounts,"円貨取得費","YenCost");
        _=Column(events,"一般簿価（円）","GeneralCost");_=Column(events,"特定簿価（円）","SpecificCost");
        foreach(var grid in new[]{accounts,events})
        {
            var binding=Column(grid,"通貨","Currency");var rows=grid.ItemsSource.Cast<object>().ToArray();
            if(rows.Length==0 || rows.Any(r=>Shown(binding,r)!=expected))
                throw new InvalidOperationException("Missing or wrong security currency in transfer results");
        }
    }
}
