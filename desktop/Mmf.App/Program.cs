using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Media;
using Microsoft.Win32;
using Mmf.Core;
namespace Mmf.App;
public static class Program
{
    [STAThread] public static void Main(string[] args)
    {
        var app = new Application();
        var window = new MainWindow();
        if (args.Contains("--smoke")) { window.RunSmoke(); return; }
        app.Run(window);
    }
}
public sealed class MainWindow : Window
{
    readonly StackPanel body = new() { Margin = new Thickness(32) };
    readonly TextBlock progress = new() { FontSize=15, Foreground=Brushes.White, Margin=new Thickness(28,14,20,14) };
    readonly TextBlock title = new() { FontSize=27, FontWeight=FontWeights.SemiBold, Margin=new Thickness(0,0,0,8), TextWrapping=TextWrapping.Wrap };
    readonly TextBlock guide = new() { FontSize=15, TextWrapping=TextWrapping.Wrap, Margin=new Thickness(0,0,0,20) };
    readonly StackPanel actions = new() { Orientation=Orientation.Horizontal, Margin=new Thickness(0,18,0,0) };
    readonly ContentControl content = new();
    Preview? preview; bool demo;
    int step;
    public MainWindow()
    {
        Title="有価証券取得費計算 — 開発試験版"; Width=1100; Height=760; MinWidth=760; MinHeight=560;
        FontFamily=new FontFamily("Yu Gothic UI"); FontSize=14; Background=new SolidColorBrush(Color.FromRgb(246,248,251));
        var dock=new DockPanel(); var header=new Border { Background=new SolidColorBrush(Color.FromRgb(23,45,71)), Child=progress };
        DockPanel.SetDock(header,Dock.Top); dock.Children.Add(header);
        var scroll=new ScrollViewer { VerticalScrollBarVisibility=ScrollBarVisibility.Auto, Content=body };
        dock.Children.Add(scroll); Content=dock;
        body.Children.Add(title); body.Children.Add(guide); body.Children.Add(content); body.Children.Add(actions);
        Home();
    }
    void Frame(int stage,string heading,string help)
    {
        step=stage; progress.Text="検証専用・申告不可    |    1 取込    →    2 明細確認    →    3 期首確認    →    4 計算結果     / 現在 "+stage;
        title.Text=heading; guide.Text=help; actions.Children.Clear(); content.Content=null;
    }
    Button Action(string label, Action run, bool primary=false)
    {
        var b=new Button { Content=label, Padding=new Thickness(22,12,22,12), Margin=new Thickness(0,0,12,0), FontWeight=FontWeights.SemiBold,
            Background=primary?new SolidColorBrush(Color.FromRgb(26,91,155)):Brushes.White, Foreground=primary?Brushes.White:Brushes.Black, MinHeight=44 };
        b.Click+=(_,_)=>run(); actions.Children.Add(b); return b;
    }
    void Home()
    {
        preview=null; demo=false;
        Frame(1,"まず、取引台帳を選択してください","Excel原本は変更しません。読み込んだ銘柄・口座・明細を次の画面で確認できます。");
        content.Content=new TextBlock { Text="対応：旧MMF形式の .xlsx（米ドル・豪ドル）\n新形式・特殊取引・自動為替取得・保存・印刷は開発中。実原本は現在確認のみです。", TextWrapping=TextWrapping.Wrap, FontSize=16 };
        Action("取引台帳を選ぶ",Choose,true); Action("サンプルで操作を試す",()=>{ demo=true; preview=new(Demo.Trades(),[]); Review(); });
    }
    async void Choose()
    {
        var dialog=new OpenFileDialog { Filter="Excel取引台帳 (*.xlsx)|*.xlsx", CheckFileExists=true, Multiselect=false };
        if(dialog.ShowDialog(this)!=true) return;
        Frame(1,"取引台帳を読み込んでいます","原本は読取専用で開いています。");
        try { preview=await Task.Run(()=>LedgerReader.Read(dialog.FileName)); demo=false; Review(); }
        catch { Frame(1,"取引台帳を読み込めませんでした","対応形式やファイルの状態を確認して、再度選択してください。原本は変更していません。"); Action("取引台帳を選び直す",Home,true); }
    }
    DataGrid Grid(object items, params (string Header,string Property)[] columns)
    {
        var grid=new DataGrid { AutoGenerateColumns=false, IsReadOnly=true, CanUserAddRows=false, ItemsSource=(System.Collections.IEnumerable)items,
            MaxHeight=360, MinHeight=110, AlternatingRowBackground=Brushes.AliceBlue, HeadersVisibility=DataGridHeadersVisibility.Column };
        foreach(var c in columns) grid.Columns.Add(new DataGridTextColumn { Header=c.Header, Binding=new Binding(c.Property), Width=new DataGridLength(1,DataGridLengthUnitType.Star) });
        return grid;
    }
    void Review()
    {
        var p=preview!;
        Frame(2,"取込内容を確認してください",$"銘柄 {p.Trades.Select(t=>t.Security).Distinct().Count()} 件、取引 {p.Trades.Count} 件、要確認 {p.Issues.Count} 件。");
        var stack=new StackPanel();
        stack.Children.Add(Grid(p.Trades,("銘柄","Security"),("通貨","Currency"),("口座","AccountName"),("日付","Date"),("取引","KindName"),("数量","Quantity"),("外貨額","ForeignAmount"),("為替区分","RateType")));
        if(p.Issues.Count>0) stack.Children.Add(new ListBox { ItemsSource=p.Issues, MaxHeight=140, Margin=new Thickness(0,12,0,0) });
        if(!demo) stack.Children.Add(new TextBlock { Text="この版は原本確認までです。口座別期首・為替・税務計算の確認機能が完成するまで計算はできません。",TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,12,0,0) });
        content.Content=stack;
        if(demo) Action("期首残高の確認へ",OpeningStep,true);
        Action("最初に戻る",Home);
    }
    void OpeningStep()
    {
        Frame(3,"期首残高を確認してください","サンプルのみ：一般口座・特定口座の期首数量と簿価は0です。為替は説明用の固定値で、公表値ではありません。");
        content.Content=new TextBlock { Text="一般口座　数量 0 ／ 外貨簿価 0 ／ 円貨簿価 0\n特定口座　数量 0 ／ 外貨簿価 0 ／ 円貨簿価 0", FontSize=18 };
        Action("サンプルを計算する",Results,true); Action("明細に戻る",Review);
    }
    void Results()
    {
        if(!demo) throw new InvalidOperationException("sample only");
        var balances=preview!.Trades.GroupBy(t=>(t.Security,t.Currency,t.Account)).SelectMany(g=>Calculator.Calculate(new(0,0,0),g)).ToArray();
        var items=balances.Select(b=>new { b.Trade.AccountName,b.Trade.KindName,b.Trade.Date,b.Quantity,b.YenCost,b.UnitCost,b.SaleCost,b.Gain }).ToArray();
        Frame(4,"サンプル計算が完了しました","一般・特定を分けて表示します。取得費は丸め前の参考値です。申告・印刷への使用はできません。");
        content.Content=Grid(items,("口座","AccountName"),("取引","KindName"),("日付","Date"),("残高数量","Quantity"),("取得費 円","YenCost"),("単価 円","UnitCost"),("売却取得費","SaleCost"),("損益","Gain"));
        Action("最初に戻る",Home,true); Action("期首確認に戻る",OpeningStep);
    }
    public void RunSmoke()
    {
        if(step!=1) throw new InvalidOperationException();
        demo=true; preview=new(Demo.Trades(),[]); Review(); if(step!=2) throw new InvalidOperationException();
        OpeningStep(); if(step!=3) throw new InvalidOperationException();
        Results(); if(step!=4 || content.Content is not DataGrid) throw new InvalidOperationException();
        Home(); if(step!=1) throw new InvalidOperationException();
    }
}
