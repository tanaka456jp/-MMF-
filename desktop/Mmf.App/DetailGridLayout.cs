using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Media;

namespace Mmf.App;

/// <summary>Display policy only. Never parses source text or changes the underlying value.</summary>
internal static class DetailGridLayout
{
    internal readonly record struct Column(double Preferred,double Minimum,bool Numeric=false,bool GroupValue=false);
    internal static Column Policy(string path) => path.Split('.')[^1] switch
    {
        "Date" or "Receipt" or "AsOf" or "TradeDate" or "SettlementDate" or "Settlement" or "Start" or "End" => new(128,116),
        "SavedAt" => new(224,184),
        "Name" or "Security" => new(224,160),
        "Source" or "FxSource" or "Evidence" or "OpeningEvidence" or "Note" or "NextAction" or "Issue" or "Label" or "Status" => new(248,176),
        "Currency" => new(84,70),
        "Account" or "AccountName" or "From" or "To" => new(120,96),
        "Code" or "CustomerCode" or "Category" or "Kind" or "KindName" or "Profile" or "Type" or "RateType" or "OutRows" or "InRows" => new(152,112),
        "Row" or "OutRow" or "InRow" or "Sequence" or "Page" or "TradeCount" or "Trades" or "Count" or "Decimals" or "PublicFxRequired" or "SpecificYenMissing" => new(100,76,true),
        "Quantity" or "TotalQuantity" or "OriginalQuantity" or "Quote" or "Opening" or "Closing" or "OpeningMinimum" or "OpeningMaximum" or "Buy" or "Sell" or "Prior" or "Delta" or "Difference" or "General" or "Specific" => new(162,136,true,true),
        "ReferenceUnitText" or "PerQuantityUnitText" or "GeneralUnitText" or "SpecificUnitText" => new(192,160,true),
        "BeforeYenRounding" or "ForeignAmount" or "ForeignCost" or "Gain" or "GeneralCost" or "SpecificCost" or "Rate" or "SaleCost" or "SaleUnit" or "Unit" or "UnitCost" or "Yen" or "YenAmount" or "YenCost" => new(184,152,true,true),
        _ => new(160,112)
    };

    private sealed class DisplayValue : IValueConverter
    {
        public object Convert(object value,Type targetType,object parameter,CultureInfo culture) => value switch
        {
            null => "",
            // Use the decimal's own scale, not N0/N2 or a conversion to binary floating-point.
            decimal d when parameter is true => d.ToString("N"+((decimal.GetBits(d)[3]>>16)&0xff),CultureInfo.InvariantCulture),
            int i when parameter is true => i.ToString("N0",CultureInfo.InvariantCulture),
            long l when parameter is true => l.ToString("N0",CultureInfo.InvariantCulture),
            DateOnly date => date.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture),
            _ => value  // identifiers, raw statement quantities/pages, held-status text: verbatim
        };
        public object ConvertBack(object value,Type targetType,object parameter,CultureInfo culture) => Binding.DoNothing;
    }

    // The ordinary result UnitCost getter divides directly. A positive
    // quotient can round to zero or overflow decimal; the report already
    // distinguishes those display limits from a real zero/no holdings.
    // Bind the whole typed row only for this display column. No persistent
    // properties, tax math or account/currency selection are changed.
    private sealed class ReferenceUnitValue : IValueConverter
    {
        public object Convert(object value,Type targetType,object parameter,CultureInfo culture) => value switch
        {
            Mmf.Core.AccountSummary row => Mmf.Core.ReferenceReports.PerQuantityYen(
                new Mmf.Core.Opening(row.Quantity,row.ForeignCost,row.YenCost)),
            Mmf.Core.CalculatedTrade row => Mmf.Core.ReferenceReports.PerQuantityYen(
                new Mmf.Core.Opening(row.Quantity,row.Balance.ForeignCost,row.YenCost)),
            _ => "表示対象不明"
        };
        public object ConvertBack(object value,Type targetType,object parameter,CultureInfo culture) => Binding.DoNothing;
    }
    static readonly ReferenceUnitValue referenceUnit=new();

    // Source amount emphasis is per immutable raw trade; never infer a missing side or
    // de-emphasize the only available amount. Unrecognized currencies use ordinary typography.
    private sealed class HasSourcePair : IValueConverter
    {
        public object Convert(object value,Type targetType,object parameter,CultureInfo culture)
            => value is Mmf.Core.NativeTrade {YenAmount:not null,ForeignAmount:not null} row
                && !string.IsNullOrWhiteSpace(row.Currency) && row.Currency!="JPY"
                && Mmf.Core.MurcAnnual.SupportedCurrencies.Contains(row.Currency);
        public object ConvertBack(object value,Type targetType,object parameter,CultureInfo culture) => Binding.DoNothing;
    }
    static readonly HasSourcePair sourcePair=new();

    private sealed class AvailableWidth : IValueConverter
    {
        public object Convert(object value,Type targetType,object parameter,CultureInfo culture)
            => value is double d && double.IsFinite(d) ? Math.Max(1,d-(double)parameter) : 1d;
        public object ConvertBack(object value,Type targetType,object parameter,CultureInfo culture) => Binding.DoNothing;
    }
    private sealed class AvailableHeight : IValueConverter
    {
        public object Convert(object value,Type targetType,object parameter,CultureInfo culture)
            => value is double d && double.IsFinite(d) ? Math.Clamp(d-20d,110d,360d) : 110d;
        public object ConvertBack(object value,Type targetType,object parameter,CultureInfo culture) => Binding.DoNothing;
    }
    static readonly AvailableHeight height=new();
    static readonly DisplayValue formatter=new();
    static readonly AvailableWidth bounds=new();

    static Binding ViewportWidth(ScrollViewer outer,Thickness bodyMargin) =>
        new(nameof(ScrollViewer.ViewportWidth)){Source=outer,Mode=BindingMode.OneWay,
            Converter=bounds,ConverterParameter=bodyMargin.Left+bodyMargin.Right};

    internal static TabControl Tabs(ScrollViewer outer,Thickness bodyMargin,params (string Header,FrameworkElement View)[] pages)
    {
        // Bound the tab *before* its template measures its selected content. Tab padding/borders
        // are then deducted by the real template, including for StackPanels of multiple tables.
        var tabs=new TabControl{Margin=new Thickness(0,12,0,0),HorizontalAlignment=HorizontalAlignment.Left,
            HorizontalContentAlignment=HorizontalAlignment.Stretch};
        tabs.SetBinding(FrameworkElement.WidthProperty,ViewportWidth(outer,bodyMargin));
        foreach(var (header,view) in pages)
            tabs.Items.Add(new TabItem{Header=header,Content=view,HorizontalContentAlignment=HorizontalAlignment.Stretch});
        return tabs;
    }

    internal static void Configure(DataGrid grid, ScrollViewer outer, Thickness bodyMargin, FontFamily font, double size,
        IEnumerable<(string Header,string Property)> columns,bool yenPriority=false)
    {
        // The page intentionally allows wider non-table controls; don't let its infinite measure
        // force the user to move the entire page to read a distant table column.
        grid.SetBinding(FrameworkElement.MaxWidthProperty,ViewportWidth(outer,bodyMargin));
        // A 360-DIP table can be taller than the whole page viewport on a scaled laptop.
        // Keep the column headers and bottom horizontal bar reachable together when the table is in view.
        grid.SetBinding(FrameworkElement.MaxHeightProperty,new Binding(nameof(ScrollViewer.ViewportHeight))
            {Source=outer,Mode=BindingMode.OneWay,Converter=height});
        grid.CanUserResizeColumns=true;
        grid.HorizontalScrollBarVisibility=ScrollBarVisibility.Auto;
        grid.VerticalScrollBarVisibility=ScrollBarVisibility.Auto;
        grid.HorizontalAlignment=HorizontalAlignment.Left;
        foreach(var (header,path) in columns)
        {
            var spec=Policy(path);
            var title=new TextBlock { Text=header, FontSize=size, FontFamily=font, FontWeight=FontWeights.SemiBold };
            title.Measure(new Size(double.PositiveInfinity,double.PositiveInfinity));
            // Include header padding, sort indicator and column grip even at minimum user size.
            var minimum=Math.Max(spec.Minimum,Math.Ceiling(title.DesiredSize.Width)+32);
            var cell=new Style(typeof(TextBlock),DataGridTextColumn.DefaultElementStyle);
            cell.Setters.Add(new Setter(TextBlock.TextAlignmentProperty,spec.Numeric?TextAlignment.Right:TextAlignment.Left));
            cell.Setters.Add(new Setter(TextBlock.TextWrappingProperty,TextWrapping.Wrap));
            if(yenPriority&&(path is "YenAmount" or "ForeignAmount"))
            {
                // General accounts, currencies and amounts stay bound to their original fields.
                var pair=new DataTrigger{Binding=new Binding {Mode=BindingMode.OneWay,Converter=sourcePair},Value=true};
                bool yen=path=="YenAmount";
                pair.Setters.Add(new Setter(TextBlock.FontSizeProperty,yen?size:Math.Min(size,Math.Max(12d,size-2d))));
                pair.Setters.Add(new Setter(TextBlock.FontWeightProperty,yen?FontWeights.SemiBold:FontWeights.Normal));
                cell.Triggers.Add(pair);
            }
            else if(yenPriority&&path=="ForeignCost")
            {
                // Keep the source value, full formatter, Tooltip and width;
                // only secondary typography changes. Never shrink an already small font.
                cell.Setters.Add(new Setter(TextBlock.FontSizeProperty,Math.Min(size,Math.Max(12d,size-2d))));
                cell.Setters.Add(new Setter(TextBlock.FontWeightProperty,FontWeights.Normal));
            }
            else if(yenPriority&&(path is "YenCost" or "UnitCost" or "ReferenceUnitText" or "PerQuantityUnitText"))
            {
                cell.Setters.Add(new Setter(TextBlock.FontSizeProperty,size));
                cell.Setters.Add(new Setter(TextBlock.FontWeightProperty,FontWeights.SemiBold));
            }
            cell.Setters.Add(new Setter(FrameworkElement.ToolTipProperty,new Binding(nameof(TextBlock.Text)){RelativeSource=RelativeSource.Self}));
            grid.Columns.Add(new DataGridTextColumn
            {
                Header=header,MinWidth=minimum,Width=new DataGridLength(Math.Max(spec.Preferred,minimum)),
                CanUserResize=true,CanUserSort=path is not ("ReferenceUnitText" or "PerQuantityUnitText" or "GeneralUnitText" or "SpecificUnitText"),ElementStyle=cell,SortMemberPath=path,
                Binding=path=="ReferenceUnitText"
                    ?new Binding("."){Mode=BindingMode.OneWay,Converter=referenceUnit}
                    :new Binding(path){Mode=BindingMode.OneWay,Converter=formatter,ConverterParameter=spec.GroupValue}
            });
        }
    }
}
