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
        if(book.Pages.Count==0||book.Pages.Any(p=>p.Landscape!=book.Pages[0].Landscape))
            throw new System.IO.InvalidDataException("印刷方向ごとに帳票を選択してください。");
        bool landscape=book.Pages[0].Landscape;
        double width=landscape?Height:Width,height=landscape?Width:Height;
        var document=new FixedDocument();
        document.DocumentPaginator.PageSize=new Size(width,height);
        for(int i=0;i<book.Pages.Count;i++)
        {
            var model=book.Pages[i];
            var fixedPage=new FixedPage{Width=width,Height=height,Background=Brushes.White};
            var panel=new StackPanel{Width=width-2*Margin};
            TextBlock Text(string value,double size=13,bool bold=false)=>new(){Text=value,FontFamily=new FontFamily("Yu Gothic UI"),FontSize=size,
                Foreground=Brushes.Black,TextWrapping=TextWrapping.Wrap,FontWeight=bold?FontWeights.SemiBold:FontWeights.Normal,Margin=new Thickness(0,0,0,6)};
            panel.Children.Add(Text(ReportBook.Warning,15,true));panel.Children.Add(Text(model.Heading,22,true));
            panel.Children.Add(Text("顧客："+book.Customer+" / "+book.Period));
            panel.Children.Add(Text(model.Security+" / "+model.Currency,15,true));
            panel.Children.Add(Text(book.Mode+" / "+model.Scope,12));
            void AddRow(string[] values,bool header,int rowIndex=-1)
            {
                var grid=new Grid();
                var widths=model.PrimaryLayout?(values.Length==3?new double[]{12,18,70}:model.Landscape?PrimaryReportLayout.SummaryWeights():PrimaryReportLayout.DetailWeights()):ReferenceReports.ColumnWidths(values.Length);
                if(widths.Length!=values.Length)throw new System.IO.InvalidDataException("帳票列数不一致");
                for(int c=0;c<values.Length;c++)grid.ColumnDefinitions.Add(new ColumnDefinition{Width=new GridLength(widths[c],GridUnitType.Star)});
                for(int c=0;c<values.Length;c++)
                {
                    var cell=Text(values[c],12,header);cell.Margin=new Thickness(0);
                    if(header)cell.Foreground=Brushes.White;
                    else if((model.PrimaryLayout?(model.Landscape?c>=3:values.Length==10&&c>=2&&c<=8):ReferenceReports.NumericColumn(values.Length,c)))cell.TextAlignment=TextAlignment.Right;
                    if(!header && model.Amounts is not null && model.Amounts.TryGetValue((rowIndex,c),out var amount))
                    {
                        if(values[c]!=amount.Text)
                            throw new System.IO.InvalidDataException("帳票金額の表示情報が一致しません。");
                        cell.Text="";
                        cell.TextAlignment=TextAlignment.Right;
                        if(amount.Secondary.Length!=0)
                        {
                            cell.Inlines.Add(new Run(amount.Secondary){FontSize=InlineReportAmount.SecondaryPoints*96/72,FontWeight=FontWeights.Normal});
                            cell.Inlines.Add(new LineBreak());
                        }
                        cell.Inlines.Add(new Run(amount.Primary){FontSize=InlineReportAmount.PrimaryPoints*96/72,FontWeight=FontWeights.SemiBold});
                    }
                    var border=new Border{Child=cell,BorderBrush=Brushes.LightGray,BorderThickness=new Thickness(.5),Padding=model.PrimaryLayout?new Thickness(2,2,2,2):values.Length==8?new Thickness(3,4,3,4):new Thickness(7),
                        Background=header?new SolidColorBrush(Color.FromRgb(24,51,78)):model.PrimaryLayout&&model.Landscape&&(values[2].StartsWith("年末現在")||values[2].StartsWith("確認基準日現在")||values[2]=="期首残高")?new SolidColorBrush(Color.FromRgb(205,224,239)):model.PrimaryLayout&&rowIndex%2==0?new SolidColorBrush(Color.FromRgb(239,245,249)):Brushes.White};
                    Grid.SetColumn(border,c);grid.Children.Add(border);
                }
                panel.Children.Add(grid);
            }
            AddRow(model.Headers,true);for(int row=0;row<model.Rows.Length;row++)AddRow(model.Rows[row],false,row);
            panel.Children.Add(Text(ReportBook.Warning+" / "+(i+1)+" / "+book.Pages.Count,12));
            panel.Measure(new Size(width-2*Margin,double.PositiveInfinity));
            if(panel.DesiredSize.Height>height-2*Margin)
                throw new System.IO.InvalidDataException("帳票の文字量がA4に収まりません。対象銘柄・出典の長さを確認し、Excel出力を使用してください。");
            FixedPage.SetLeft(panel,Margin);FixedPage.SetTop(panel,Margin);fixedPage.Children.Add(panel);
            var pageContent=new PageContent();((System.Windows.Markup.IAddChild)pageContent).AddChild(fixedPage);document.Pages.Add(pageContent);
        }
        return document;
    }
    // Dedicated synthetic layout smoke: exercises the actual print renderer,
    // not the transfer calculation. No customer data or printer queue.
    internal static void CheckTransferLayout()
    {
        var trade=new InlineReportAmount(4800m,40m);
        var general=new InlineReportAmount(6800m,60m);
        var specific=new InlineReportAmount(7200m,60m);
        var page=new ReportPage("移管明細","SYNTRANSFER","USD","参考",
            ["取引日・口座","取引金額","一般数量・円単価","一般取得費","特定数量・円単価","特定取得費","売却取得費・損益","原本・確認根拠"],
            [["2025-01-06",trade.Text,"60\n113",general.Text,"60\n120",specific.Text,"—","SYN row 12"]])
            {Amounts=new Dictionary<(int Row,int Column),InlineReportAmount>{{(0,1),trade},{(0,3),general},{(0,5),specific}}};
        var doc=Create(new ReportBook("SYNPRINT","2025","SYNTHETIC PRINT",[page]));
        var paginator=doc.DocumentPaginator;
        paginator.ComputePageCount();
        if(paginator.PageCount!=1)throw new System.IO.InvalidDataException("移管帳票ページ数不一致");
        using var rendered=paginator.GetPage(0);
        if(Math.Abs(rendered.Size.Width-Width)>1||Math.Abs(rendered.Size.Height-Height)>1)
            throw new System.IO.InvalidDataException("移管帳票A4サイズ不一致");
    }
    // Test-only file serialization of the same FixedDocument used by the real
    // PrintDialog. No spool queue, driver selection, or physical print is invoked.
    internal static void WriteSyntheticXps(ReportBook book,string path)
    {
        if(book.Customer!="SYNPRINT"||book.Mode!="SYNTHETIC PRINT"||book.Pages.Count!=6||
            !string.Equals(System.IO.Path.GetExtension(path),".xps",StringComparison.OrdinalIgnoreCase))
            throw new System.IO.InvalidDataException("合成帳票のXPS試験専用です。");
        var full=System.IO.Path.GetFullPath(path);
        if(System.IO.File.Exists(full))throw new System.IO.IOException("既存ファイルは上書きしません。");
        var temp=System.IO.Path.Combine(System.IO.Path.GetDirectoryName(full)!,Guid.NewGuid().ToString("N")+".xps");
        try
        {
            var document=Create(book);
            using(var xps=new System.Windows.Xps.Packaging.XpsDocument(temp,System.IO.FileAccess.ReadWrite))
            {
                var writer=System.Windows.Xps.Packaging.XpsDocument.CreateXpsDocumentWriter(xps);
                writer.Write(document.DocumentPaginator);
            }
            using(var check=new System.Windows.Xps.Packaging.XpsDocument(temp,System.IO.FileAccess.Read))
            {
                var sequence=check.GetFixedDocumentSequence()??throw new System.IO.InvalidDataException("XPSの固定ページがありません。");
                var paginator=sequence.DocumentPaginator;
                paginator.ComputePageCount();
                if(paginator.PageCount!=6)throw new System.IO.InvalidDataException("XPSのページ数が一致しません。");
                for(int i=0;i<paginator.PageCount;i++)
                {
                    using var page=paginator.GetPage(i);
                    if(Math.Abs(page.Size.Width-Width)>1||Math.Abs(page.Size.Height-Height)>1)
                        throw new System.IO.InvalidDataException("XPSがA4縦ではありません。");
                }
            }
            System.IO.File.Move(temp,full,false);
        }
        finally{if(System.IO.File.Exists(temp))System.IO.File.Delete(temp);}
    }
    public static void Print(FixedDocument document)
    {
        var dialog=new PrintDialog();
        if(dialog.ShowDialog()!=true)return;
        var ticket=dialog.PrintTicket??new PrintTicket();
        ticket.PageMediaSize=new PageMediaSize(PageMediaSizeName.ISOA4);
        var size=document.DocumentPaginator.PageSize;
        var orientation=size.Width>size.Height?PageOrientation.Landscape:PageOrientation.Portrait;
        ticket.PageOrientation=orientation;
        var queue=dialog.PrintQueue??throw new System.IO.InvalidDataException("プリンターを選択してください。");
        var validation=queue.MergeAndValidatePrintTicket(queue.DefaultPrintTicket,ticket);
        var validated=validation.ValidatedPrintTicket;
        if(validated.PageMediaSize?.PageMediaSizeName!=PageMediaSizeName.ISOA4 || validated.PageOrientation!=orientation)
            throw new System.IO.InvalidDataException("A4縦に対応したプリンターを選択してください。");
        var area=queue.GetPrintCapabilities(validated).PageImageableArea;
        if(area==null||area.OriginWidth>Margin||area.OriginHeight>Margin||
            area.OriginWidth+area.ExtentWidth<size.Width-Margin||area.OriginHeight+area.ExtentHeight<size.Height-Margin)
            throw new System.IO.InvalidDataException("印刷可能範囲が不足しています。別のA4プリンターを選択してください。");
        dialog.PrintTicket=validated;
        dialog.PrintDocument(document.DocumentPaginator,"有価証券取得費・検証用");
    }
}
