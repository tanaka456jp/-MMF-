using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Printing;
using Mmf.Core;
namespace Mmf.App;

public static class ReportPrint
{
    const double Width=793.7008,Height=1122.5197,Margin=45;
    public static FixedDocument Create(ReportBook book)
    {
        var document=new FixedDocument();
        document.DocumentPaginator.PageSize=new Size(Width,Height);
        for(int i=0;i<book.Pages.Count;i++)
        {
            var model=book.Pages[i];
            var fixedPage=new FixedPage{Width=Width,Height=Height,Background=Brushes.White};
            var panel=new StackPanel{Width=Width-2*Margin};
            TextBlock Text(string value,double size=13,bool bold=false)=>new(){Text=value,FontFamily=new FontFamily("Yu Gothic UI"),FontSize=size,
                Foreground=Brushes.Black,TextWrapping=TextWrapping.Wrap,FontWeight=bold?FontWeights.SemiBold:FontWeights.Normal,Margin=new Thickness(0,0,0,6)};
            panel.Children.Add(Text(ReportBook.Warning,15,true));panel.Children.Add(Text(model.Heading,22,true));
            panel.Children.Add(Text("顧客："+book.Customer+" / "+book.Period));
            panel.Children.Add(Text(model.Security+" / "+model.Currency,15,true));
            panel.Children.Add(Text(book.Mode+" / "+model.Scope,12));
            void AddRow(string[] values,bool header)
            {
                var grid=new Grid();
                var widths=ReferenceReports.ColumnWidths(values.Length);
                for(int c=0;c<values.Length;c++)grid.ColumnDefinitions.Add(new ColumnDefinition{Width=new GridLength(widths[c],GridUnitType.Star)});
                for(int c=0;c<values.Length;c++)
                {
                    var cell=Text(values[c],12,header);cell.Margin=new Thickness(0);
                    if(header)cell.Foreground=Brushes.White;
                    else if(ReferenceReports.NumericColumn(values.Length,c))cell.TextAlignment=TextAlignment.Right;
                    var border=new Border{Child=cell,BorderBrush=Brushes.LightGray,BorderThickness=new Thickness(.5),Padding=new Thickness(7),
                        Background=header?new SolidColorBrush(Color.FromRgb(24,51,78)):Brushes.White};
                    Grid.SetColumn(border,c);grid.Children.Add(border);
                }
                panel.Children.Add(grid);
            }
            AddRow(model.Headers,true);foreach(var row in model.Rows)AddRow(row,false);
            panel.Children.Add(Text(ReportBook.Warning+" / "+(i+1)+" / "+book.Pages.Count,12));
            panel.Measure(new Size(Width-2*Margin,double.PositiveInfinity));
            if(panel.DesiredSize.Height>Height-2*Margin)
                throw new System.IO.InvalidDataException("帳票の文字量がA4に収まりません。対象銘柄・出典の長さを確認し、Excel出力を使用してください。");
            FixedPage.SetLeft(panel,Margin);FixedPage.SetTop(panel,Margin);fixedPage.Children.Add(panel);
            var pageContent=new PageContent();((System.Windows.Markup.IAddChild)pageContent).AddChild(fixedPage);document.Pages.Add(pageContent);
        }
        return document;
    }
    public static void Print(FixedDocument document)
    {
        var dialog=new PrintDialog();
        if(dialog.ShowDialog()!=true)return;
        var ticket=dialog.PrintTicket??new PrintTicket();
        ticket.PageMediaSize=new PageMediaSize(PageMediaSizeName.ISOA4);
        ticket.PageOrientation=PageOrientation.Portrait;
        var queue=dialog.PrintQueue??throw new System.IO.InvalidDataException("プリンターを選択してください。");
        var validation=queue.MergeAndValidatePrintTicket(queue.DefaultPrintTicket,ticket);
        var validated=validation.ValidatedPrintTicket;
        if(validated.PageMediaSize?.PageMediaSizeName!=PageMediaSizeName.ISOA4 || validated.PageOrientation!=PageOrientation.Portrait)
            throw new System.IO.InvalidDataException("A4縦に対応したプリンターを選択してください。");
        var area=queue.GetPrintCapabilities(validated).PageImageableArea;
        if(area==null||area.OriginWidth>Margin||area.OriginHeight>Margin||
            area.OriginWidth+area.ExtentWidth<Width-Margin||area.OriginHeight+area.ExtentHeight<Height-Margin)
            throw new System.IO.InvalidDataException("印刷可能範囲が不足しています。別のA4プリンターを選択してください。");
        dialog.PrintTicket=validated;
        dialog.PrintDocument(document.DocumentPaginator,"有価証券取得費・検証用");
    }
}
