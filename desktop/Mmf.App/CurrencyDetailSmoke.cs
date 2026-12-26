using System;
using System.Linq;
using System.Windows;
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

    static void YenFirst(DataGrid grid,string yenLabel,string unitLabel,string unitField,string foreignLabel)
    {
        _=Column(grid,yenLabel,"YenCost");_=Column(grid,unitLabel,unitField);_=Column(grid,foreignLabel,"ForeignCost");
        var yen=grid.Columns.OfType<DataGridTextColumn>().Single(c=>Equals(c.Header,yenLabel));
        var unit=grid.Columns.OfType<DataGridTextColumn>().Single(c=>Equals(c.Header,unitLabel));
        var foreign=grid.Columns.OfType<DataGridTextColumn>().Single(c=>Equals(c.Header,foreignLabel));
        var currency=grid.Columns.Single(c=>Equals(c.Header,"通貨"));
        // The production screen can be built before its first layout, when
        // WPF DisplayIndex is not initialized. Verify intended column order
        // here; the separate compact layout test checks actual DisplayIndex.
        if(grid.Columns.IndexOf(currency)>2||grid.Columns.IndexOf(currency)>=grid.Columns.IndexOf(yen)||
            grid.Columns.IndexOf(yen)>=grid.Columns.IndexOf(unit)||grid.Columns.IndexOf(unit)>=grid.Columns.IndexOf(foreign))
            throw new InvalidOperationException("Currency identity stays leading; yen and unit before foreign amount");
        static object Value(DataGridTextColumn c,DependencyProperty prop)
            => c.ElementStyle.Setters.OfType<Setter>().Single(s=>s.Property==prop).Value;
        if(Value(yen,TextBlock.FontWeightProperty) is not FontWeight yw||yw!=FontWeights.SemiBold||
            Value(unit,TextBlock.FontWeightProperty) is not FontWeight uw||uw!=FontWeights.SemiBold||
            Value(foreign,TextBlock.FontWeightProperty) is not FontWeight fw||fw!=FontWeights.Normal||
            Value(yen,TextBlock.FontSizeProperty) is not double ys||Value(foreign,TextBlock.FontSizeProperty) is not double fs||
            fs!=Math.Min(ys,Math.Max(12d,ys-2d))||!foreign.CanUserResize||!foreign.CanUserSort)
            throw new InvalidOperationException("Yen emphasis on actual result grid");
    }

    internal static void Ordinary(StackPanel page,CalculatedTrade row)
    {
        var accounts=page.Children.OfType<DataGrid>().Single(g=>g.Columns.Any(c=>Equals(c.Header,"外貨簿価")));
        YenFirst(accounts,"円貨簿価","参考単価（円／1数量）","UnitCost","外貨簿価");
        var identity=accounts.ItemsSource.Cast<AccountSummary>().First();
        var accountCurrency=Column(accounts,"通貨","Currency");var accountName=Column(accounts,"銘柄","Security");
        foreach(var code in new[]{"USD","AUD"})
        {
            var distinct=identity with {Key=identity.Key with {Security=identity.Key.Security with {Currency=code}}};
            if(Shown(accountCurrency,distinct)!=code||Shown(accountName,distinct)!=identity.Security)
                throw new InvalidOperationException("Same-name currencies must remain distinguishable in account list");
        }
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
        YenFirst(accounts,"円貨取得費","参考円単価（1数量）","PerQuantityUnitText","外貨取得費");
        _=Column(events,"一般簿価（円）","GeneralCost");_=Column(events,"特定簿価（円）","SpecificCost");
        foreach(var grid in new[]{accounts,events})
        {
            var binding=Column(grid,"通貨","Currency");var rows=grid.ItemsSource.Cast<object>().ToArray();
            if(rows.Length==0 || rows.Any(r=>Shown(binding,r)!=expected))
                throw new InvalidOperationException("Missing or wrong security currency in transfer results");
        }
    }
}
