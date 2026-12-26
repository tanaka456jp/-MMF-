using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;

namespace Mmf.App;

// Exercises the production Grid factory and WPF bindings/inner ScrollViewer, not a layout mock.
// Called by the existing --smoke entry. No private input, customer window, disk, Runner or network.
internal static class DetailGridSmoke
{
    static IEnumerable<T> Descendants<T>(DependencyObject element) where T:DependencyObject
    {
        for(int i=0;i<VisualTreeHelper.GetChildrenCount(element);i++)
        {
            var child=VisualTreeHelper.GetChild(element,i);
            if(child is T found)yield return found;
            foreach(var nested in Descendants<T>(child))yield return nested;
        }
    }
    internal static void Check(ContentControl host,ScrollViewer outer,Thickness bodyMargin,Panel root,Size viewport,
        Func<object,(string Header,string Property)[],DataGrid> factory,bool tabbed)
    {
        var before=host.Content;
        var sample=Enumerable.Range(0,50).Select(i=>new {
            Date=new DateOnly(2004,2,29), Name="架空長銘柄名・明細表示専用", Account="一般口座", Currency="USD",
            Quantity=-1234567.010200m,Yen=1000000m,Unit=0.0000000000000000000000000001m,
            OriginalQuantity="000001.2000",Row=1001+i, Status="架空の確認状態", Note="表示試験のみ", SpecificYenMissing=2
        }).ToArray();
        var table=factory(sample,[("日付","Date"),("銘柄名","Name"),("口座","Account"),("通貨","Currency"),
            ("数量","Quantity"),("金額","Yen"),("取得単価","Unit"),("原本表示","OriginalQuantity"),
            ("原本行","Row"),("状態","Status"),("備考","Note"),("厳格特定・円貨額不足件数","SpecificYenMissing")]);
        void Layout()
        {
            root.Measure(viewport);root.Arrange(new Rect(new Point(),viewport));root.UpdateLayout();
            root.Dispatcher.Invoke(()=>{},System.Windows.Threading.DispatcherPriority.DataBind);
            root.UpdateLayout();
        }
        try
        {
            if(tabbed)
            {
                var nested=new StackPanel();nested.Children.Add(new TextBlock{Text="合成取引明細"});nested.Children.Add(table);
                var tabs=DetailGridLayout.Tabs(outer,bodyMargin,("統合取引明細",new TextBlock()),("入出庫・移管確認",nested));
                tabs.SelectedIndex=1;host.Content=tabs;
            }
            else host.Content=table;
            Layout();Layout();
            var inner=Descendants<ScrollViewer>(table).First();
            if(table.ActualWidth<=200||table.ActualWidth>outer.ViewportWidth+1||table.ActualHeight>outer.ViewportHeight+1||inner.ScrollableWidth<=100||inner.ScrollableHeight<=0)
                throw new InvalidOperationException("Detail table must scroll internally in compact viewport");
            if(table.Columns.Any(c=>!c.CanUserResize||c.ActualWidth+1<c.MinWidth)||!table.CanUserResizeColumns||!table.IsReadOnly)
                throw new InvalidOperationException("Detail column width/resize/read-only regression");
            void Cell(int index,string expected,bool right)
            {
                var column=(DataGridTextColumn)table.Columns[index];table.ScrollIntoView(sample[0],column);Layout();
                var text=column.GetCellContent(sample[0]) as TextBlock;
                if(text==null||text.Text!=expected||text.TextWrapping!=TextWrapping.Wrap||text.ToolTip?.ToString()!=expected||
                    right!=(text.TextAlignment==TextAlignment.Right)||text.ActualWidth<=0)
                    throw new InvalidOperationException("Detail cell display: "+column.Header);
                var probe=new TextBlock{Text=text.Text,FontSize=text.FontSize,FontFamily=text.FontFamily,FontWeight=text.FontWeight,
                    FontStyle=text.FontStyle,FontStretch=text.FontStretch,TextWrapping=TextWrapping.Wrap};
                probe.Measure(new Size(text.ActualWidth,double.PositiveInfinity));
                if(text.ActualHeight+2<probe.DesiredSize.Height)throw new InvalidOperationException("Truncated detail cell: "+column.Header);
            }
            Cell(0,"2004-02-29",false);Cell(1,sample[0].Name,false);Cell(4,"-1,234,567.010200",true);
            Cell(5,"1,000,000",true);Cell(6,"0.0000000000000000000000000001",true);
            Cell(7,"000001.2000",true);Cell(8,"1001",true);
            var header=Descendants<DataGridColumnHeadersPresenter>(table).Single();
            var port=Descendants<ScrollContentPresenter>(outer).First(p=>ReferenceEquals(p.TemplatedParent,outer));
            var bar=Descendants<ScrollBar>(inner).First(b=>b.Orientation==Orientation.Horizontal&&b.ActualWidth>0);
            // Align the outer page to the table, without scrolling horizontally. Locate the real bar
            // and headers in the *outer* viewport, not just within their own unclipped table.
            outer.ScrollToLeftEnd();
            outer.ScrollToVerticalOffset(outer.VerticalOffset+table.TranslatePoint(new Point(),port).Y);Layout();
            var barBox=bar.TransformToAncestor(port).TransformBounds(new Rect(new Point(),bar.RenderSize));
            var headerBox=header.TransformToAncestor(port).TransformBounds(new Rect(new Point(),header.RenderSize));
            if(outer.HorizontalOffset>1||barBox.Left< -1||barBox.Right>port.ActualWidth+1||barBox.Height<=0||
                headerBox.Top< -1||headerBox.Bottom>port.ActualHeight+1||barBox.Top< -1||barBox.Bottom>port.ActualHeight+1)
                throw new InvalidOperationException("Detail header and full horizontal scroll bar must share the outer viewport");
            // A static width floor alone does not prove that the actual themed header has enough content space.
            table.ScrollIntoView(sample[0],table.Columns[^1]);Layout();
            var longHead=Descendants<DataGridColumnHeader>(header).Single(h=>Equals(h.Content,"厳格特定・円貨額不足件数"));
            var label=Descendants<TextBlock>(longHead).FirstOrDefault(t=>t.Text==longHead.Content.ToString())
                ?? throw new InvalidOperationException("Detail header text presenter not measurable");
            var headerProbe=new TextBlock{Text=label.Text,FontSize=label.FontSize,FontFamily=label.FontFamily,FontWeight=label.FontWeight,
                FontStyle=label.FontStyle,FontStretch=label.FontStretch};
            headerProbe.Measure(new Size(double.PositiveInfinity,double.PositiveInfinity));
            var labelBox=label.TransformToAncestor(longHead).TransformBounds(new Rect(new Point(),label.RenderSize));
            if(label.ActualWidth+1<headerProbe.DesiredSize.Width||labelBox.Left< -1||labelBox.Right>longHead.ActualWidth+1||
                label.ActualHeight+1<headerProbe.DesiredSize.Height)
                throw new InvalidOperationException("Long Japanese detail header clipped");
            var y=header.TranslatePoint(new Point(),table).Y;
            inner.ScrollToBottom();inner.ScrollToRightEnd();Layout();
            if(inner.VerticalOffset<=0||inner.HorizontalOffset<=0||header.ActualHeight<=0||Math.Abs(y-header.TranslatePoint(new Point(),table).Y)>1)
                throw new InvalidOperationException("Detail header moved during table scroll");
            var name=table.Columns[1];name.Width=new DataGridLength(name.MinWidth+80);Layout();
            if(Math.Abs(name.ActualWidth-(name.MinWidth+80))>1)throw new InvalidOperationException("Manual column resizing lost");
        }
        finally{host.Content=before;Layout();}
    }
    // Exercise actual opted-in Grid factory cell rendering. No physical monitor,
    // separate source-table style remains unchanged and still fully formatted.
    internal static void CheckYenPriority(ContentControl host,Panel root,Size viewport,
        Func<object,(string Header,string Property)[],DataGrid> priority,
        Func<object,(string Header,string Property)[],DataGrid> ordinary,double size)
    {
        var before=host.Content;
        var rows=new[]{"USD","AUD"}.Select(currency=>new {Security="Synthetic same name",Account="一般口座",
            YenCost=1234567.010200m,PerQuantityUnitText="0.0000000000000000000000000001",
            Quantity=2.500m,Currency=currency,ForeignCost=-123456.00000001m}).ToArray();
        (string Header,string Property)[] columns=[("銘柄","Security"),("通貨","Currency"),("口座","Account"),("円貨取得費","YenCost"),
            ("参考円単価（1数量）","PerQuantityUnitText"),("期末数量","Quantity"),("外貨取得費","ForeignCost")];
        void Layout()
        {
            root.Measure(viewport);root.Arrange(new Rect(new Point(),viewport));root.UpdateLayout();
            root.Dispatcher.Invoke(()=>{},System.Windows.Threading.DispatcherPriority.DataBind);root.UpdateLayout();
        }
        TextBlock Cell(DataGrid table,int index,string expected)
        {
            var col=(DataGridTextColumn)table.Columns[index];
            table.ScrollIntoView(rows[0],col);Layout();
            var cell=col.GetCellContent(rows[0]) as TextBlock;
            if(cell==null||cell.Text!=expected||cell.ToolTip?.ToString()!=expected||cell.TextAlignment!=TextAlignment.Right||
                cell.TextWrapping!=TextWrapping.Wrap||!col.CanUserResize||col.ActualWidth+1<col.MinWidth||!table.IsReadOnly)
                throw new InvalidOperationException("Yen priority exact readable value / "+col.Header);
            var probe=new TextBlock{Text=cell.Text,FontSize=cell.FontSize,FontFamily=cell.FontFamily,FontWeight=cell.FontWeight,
                TextWrapping=TextWrapping.Wrap};
            probe.Measure(new Size(cell.ActualWidth,double.PositiveInfinity));
            if(cell.ActualWidth<=0||cell.ActualHeight+2<probe.DesiredSize.Height)
                throw new InvalidOperationException("Yen priority cell clipping");
            return cell;
        }
        try
        {
            var table=priority(rows,columns);host.Content=table;Layout();Layout();
            if(table.Columns[1].DisplayIndex!=1||table.Columns[1].ActualWidth<=0||
                table.Columns[3].DisplayIndex>=table.Columns[4].DisplayIndex||table.Columns[4].DisplayIndex>=table.Columns[6].DisplayIndex)
                throw new InvalidOperationException("Actual layout retains identity and yen priority");
            foreach(var row in rows)
            {
                var currency=(DataGridTextColumn)table.Columns[1];table.ScrollIntoView(row,currency);Layout();
                if(currency.GetCellContent(row) is not TextBlock text||text.Text!=row.Currency||text.ActualWidth<=0)
                    throw new InvalidOperationException("Same-name currencies not identifiable in compact grid");
            }
            var yen=Cell(table,3,"1,234,567.010200");
            if(yen.FontWeight!=FontWeights.SemiBold||Math.Abs(yen.FontSize-size)>0.1)throw new InvalidOperationException("Primary yen style");
            var unit=Cell(table,4,rows[0].PerQuantityUnitText);
            if(unit.FontWeight!=FontWeights.SemiBold||Math.Abs(unit.FontSize-size)>0.1)throw new InvalidOperationException("Primary unit style");
            var foreign=Cell(table,6,"-123,456.00000001");
            if(foreign.FontWeight!=FontWeights.Normal||Math.Abs(foreign.FontSize-Math.Min(size,Math.Max(12d,size-2d)))>0.1)
                throw new InvalidOperationException("Secondary foreign style");
            if(table.Columns[6].SortMemberPath!="ForeignCost"||!table.Columns[6].CanUserSort||
                table.Columns[4].CanUserSort)throw new InvalidOperationException("Yen priority sort key");
            var control=ordinary(rows,columns);host.Content=control;Layout();Layout();
            _=Cell(control,6,"-123,456.00000001");
            var ordinaryStyle=((DataGridTextColumn)control.Columns[6]).ElementStyle;
            if(ordinaryStyle.Setters.OfType<Setter>().Any(x=>x.Property==TextBlock.FontSizeProperty||x.Property==TextBlock.FontWeightProperty))
                throw new InvalidOperationException("Ordinary grid must retain its inherited/theme typography");
        }
        finally{host.Content=before;Layout();}
    }

}
