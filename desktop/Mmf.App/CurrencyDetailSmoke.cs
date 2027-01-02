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

    internal static void Raw(DataGrid grid,string yenLabel,string foreignLabel,double size)
    {
        var currency=Column(grid,"通貨","Currency");
        var yen=Column(grid,yenLabel,"YenAmount");var foreign=Column(grid,foreignLabel,"ForeignAmount");
        DataGridTextColumn Find(Binding b)=>grid.Columns.OfType<DataGridTextColumn>().Single(c=>ReferenceEquals(c.Binding,b));
        var y=Find(yen);var f=Find(foreign);
        if(grid.Columns.IndexOf(Find(currency))>=grid.Columns.IndexOf(y)||grid.Columns.IndexOf(y)+1!=grid.Columns.IndexOf(f)||
            !grid.IsReadOnly||grid.HorizontalScrollBarVisibility!=ScrollBarVisibility.Auto||
            new[]{y,f}.Any(c=>!c.CanUserResize||!c.CanUserSort||c.MinWidth<152||c.SortMemberPath!=((Binding)c.Binding).Path.Path))
            throw new InvalidOperationException("Native amount order, width, sort or scroll");
        var template=grid.ItemsSource.Cast<NativeTrade>().First();
        // The actual screen's columns, styles and bindings are reused. Inherited baseline is
        // intentionally distinct from either opt-in style; restoring data must restore the baseline.
        TextBlock Cell(DataGridTextColumn col)
        {
            var text=new TextBlock{Style=col.ElementStyle};
            text.SetBinding(TextBlock.TextProperty,col.Binding);
            return text;
        }
        var a=Cell(y);var b=Cell(f);
        var host=new StackPanel();
        host.SetValue(TextBlock.FontSizeProperty,19d);host.SetValue(TextBlock.FontWeightProperty,FontWeights.Medium);
        host.Children.Add(a);host.Children.Add(b);
        foreach(var (code,ya,fa,ey,ef,pair) in new (string,decimal?,decimal?,string,string,bool)[]{
            ("USD",1234567.010200m,-1234.00000001m,"1,234,567.010200","-1,234.00000001",true),
            ("USD",null,1234.500m,"","1,234.500",false),("AUD",0m,0.000m,"0","0.000",true),
            ("JPY",1500m,null,"1,500","",false),("JPY",1400m,700m,"1,400","700",false),
            ("",null,null,"","",false),("UNKNOWN",1234m,10m,"1,234","10",false)})
        {
            var row=template with {Currency=code,YenAmount=ya,ForeignAmount=fa};host.DataContext=row;
            host.Dispatcher.Invoke(()=>{},System.Windows.Threading.DispatcherPriority.DataBind);
            if(Shown(currency,row)!=code||a.Text!=ey||b.Text!=ef||a.ToolTip?.ToString()!=ey||b.ToolTip?.ToString()!=ef||
                a.TextAlignment!=TextAlignment.Right||b.TextAlignment!=TextAlignment.Right||
                a.TextWrapping!=TextWrapping.Wrap||b.TextWrapping!=TextWrapping.Wrap||
                a.FontSize!=(pair?size:19d)||b.FontSize!=(pair?Math.Min(size,Math.Max(12d,size-2d)):19d)||
                a.FontWeight!=(pair?FontWeights.SemiBold:FontWeights.Medium)||b.FontWeight!=(pair?FontWeights.Normal:FontWeights.Medium))
                throw new InvalidOperationException("Native amount binding, tooltip or row priority: "+code);
        }
    }

    internal static void Ordinary(StackPanel page,CalculatedTrade row)
    {
        var accounts=page.Children.OfType<DataGrid>().Single(g=>g.Columns.Any(c=>Equals(c.Header,"外貨簿価")));
        YenFirst(accounts,"円貨簿価","参考単価（円／1数量）",".","外貨簿価");
        var accountUnit=Column(accounts,"参考単価（円／1数量）",".");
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
        var detailUnit=Column(detail,"参考単価（円／1数量）",".");
        foreach(var (grid,binding) in new[]{(accounts,accountUnit),(detail,detailUnit)})
        {
            var col=grid.Columns.OfType<DataGridTextColumn>().Single(c=>ReferenceEquals(c.Binding,binding));
            if(col.CanUserSort||!col.CanUserResize||col.SortMemberPath!="ReferenceUnitText")
                throw new InvalidOperationException("Reference-unit display must not sort an overflowing decimal getter");
        }
        // Use actual calculator buy outputs; no theoretical value is
        // substituted for a quantity or for either currency's cost.
        foreach(var (q,y,expected) in new (decimal,decimal,string)[]{
            (2m,0.0000000000000000000000000001m,"表示精度未満"),
            (0.1m,decimal.MaxValue,"表示範囲超過"),
            (3m,1m,"0.3333333333333333333333333333"),
            (2m,2469.12m,"1,234.56"),
            (1m,0.0000000000000000000000000001m,"0.0000000000000000000000000001")})
        {
            var buy=row.Fx.Trade with {Kind=Kind.Buy,Quantity=q,ForeignAmount=1m,Yen=y,Rate=null};
            var balance=Calculator.Calculate(new Opening(0,0,0),[buy]).Single();
            var movement=row with {Fx=row.Fx with {Trade=buy,Yen=y,Rate=null},Balance=balance};
            var summary=identity with {Quantity=balance.Quantity,ForeignCost=balance.ForeignCost,YenCost=balance.YenCost};
            if(Shown(accountUnit,summary)!=expected||Shown(detailUnit,movement)!=expected||
                ReferenceReports.PerQuantityYen(new Opening(balance.Quantity,balance.ForeignCost,balance.YenCost))!=expected)
                throw new InvalidOperationException("Ordinary account/detail unit and report diverge: "+expected);
        }
        var empty=identity with {Quantity=0,ForeignCost=0,YenCost=0};
        var emptyMovement=row with {Balance=row.Balance with {Quantity=0,ForeignCost=0,YenCost=0}};
        if(Shown(accountUnit,empty)!="—"||Shown(detailUnit,emptyMovement)!="—"||
            Shown(accountUnit,new object())!="表示対象不明")
            throw new InvalidOperationException("Missing reference-unit display state");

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
