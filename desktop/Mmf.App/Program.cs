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
        // Check the actual native DLL before opening a customer's saved database.
        try{SqliteRuntime.Verify();}
        catch(Exception)
        {
            Environment.ExitCode=1;
            if(args.Length==0)MessageBox.Show("安全なSQLiteを読み込めませんでした。配布ZIPを新しいフォルダに展開し直してください。保存履歴は開いていません。","起動できません",MessageBoxButton.OK,MessageBoxImage.Error);
            return;
        }
        if(args.Length==2&&args[0]=="--xps-smoke")
        {
            ReportPrint.WriteSyntheticXps(PrintFixture.Build(),args[1]);
            return;
        }
        var window = new MainWindow();
        if (args.Contains("--smoke"))
        {
            string? log=args.Length==2&&args[0]=="--smoke"?args[1]:null;
            try
            {
                window.RunSmoke();
                if(log!=null)using(var writer=new System.IO.StreamWriter(new System.IO.FileStream(log,System.IO.FileMode.CreateNew)))writer.WriteLine("PASS");
            }
            catch(Exception ex)
            {
                Environment.ExitCode=1;
                if(log!=null)using(var writer=new System.IO.StreamWriter(new System.IO.FileStream(log,System.IO.FileMode.CreateNew)))writer.WriteLine(ex.ToString());
            }
            return;
        }
        app.Run(window);
    }
}
public sealed class MainWindow : Window
{
    readonly StackPanel body = new() { Margin = new Thickness(20) };
    readonly TextBlock progress = new() { FontSize=14, Foreground=Brushes.White, Margin=new Thickness(16,8,16,8), TextWrapping=TextWrapping.Wrap };
    readonly TextBlock title = new() { FontSize=27, FontWeight=FontWeights.SemiBold, Margin=new Thickness(0,0,0,8), TextWrapping=TextWrapping.Wrap };
    readonly TextBlock guide = new() { FontSize=15, TextWrapping=TextWrapping.Wrap, Margin=new Thickness(0,0,0,20) };
    readonly WrapPanel actions = new() { Orientation=Orientation.Horizontal, Margin=new Thickness(0) };
    readonly ContentControl content = new();
    readonly ScrollViewer pageScroll;
    Preview? preview; bool demo;
    Selection? selection;
    Dictionary<AccountKey,Opening> openings=new();
    OpeningEvidenceEntry[] openingEvidence=[];
    int step;
    readonly Dictionary<int,IReadOnlyList<FxQuote>> fxCache=new();
    readonly Dictionary<(string Source,int Row),FxOverride> fxOverrides=new();
    FxTable? currentFx;
    string fxNotice="";
    string? requestZip;
    string? loadedLedgerPath,loadedLedgerZip;
    string customerCode="";
    FxQuote[] savedQuotes=[];
    readonly WorkStore workStore=new(WorkStore.DefaultPath);
    Guid? savedWorkId,continuationParent;
    WorkSnapshot? savedWork;
    BasisCarry[] basisCarry=[];
    public MainWindow()
    {
        Title="有価証券取得費計算 — 開発試験版";
        var area=SystemParameters.WorkArea;
        var size=FitWindow(area.Width,area.Height);
        MinWidth=Math.Min(640,size.Width); MinHeight=Math.Min(360,size.Height);
        Width=size.Width; Height=size.Height; WindowStartupLocation=WindowStartupLocation.CenterScreen;
        FontFamily=new FontFamily("Yu Gothic UI"); FontSize=14; Background=new SolidColorBrush(Color.FromRgb(246,248,251));
        var dock=new DockPanel(); var header=new Border { Background=new SolidColorBrush(Color.FromRgb(23,45,71)), Child=progress };
        DockPanel.SetDock(header,Dock.Top); dock.Children.Add(header);
        var scroll=pageScroll=new ScrollViewer { VerticalScrollBarVisibility=ScrollBarVisibility.Auto, HorizontalScrollBarVisibility=ScrollBarVisibility.Auto, Content=body };
        // Constrain the home instructions to the visible width while retaining wide-table scrolling elsewhere.
        body.SizeChanged+=(_,_)=>{ if(content.Content is StackPanel panel && panel.Tag is string tag && tag=="home-guide") panel.MaxWidth=Math.Max(1,scroll.ViewportWidth-40); };
        scroll.ScrollChanged+=(_,_)=>{ if(content.Content is StackPanel panel && panel.Tag is string tag && tag=="home-guide" && scroll.ViewportWidth>40) panel.MaxWidth=scroll.ViewportWidth-40; };
        var footerScroll=new ScrollViewer{Content=actions,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled,MaxHeight=Math.Min(180,size.Height*0.36)};
        var footer=new Border{Child=footerScroll,Background=Brushes.White,Padding=new Thickness(12,4,12,4),BorderBrush=Brushes.LightGray,BorderThickness=new Thickness(0,1,0,0)};
        DockPanel.SetDock(footer,Dock.Bottom);dock.Children.Add(footer);dock.Children.Add(scroll); Content=dock;
        body.Children.Add(title); body.Children.Add(guide); body.Children.Add(content);
        Home();
    }
    void Frame(int stage,string heading,string help)
    {
        step=stage; progress.Text="検証専用・申告不可    |    1 取込  →  2 対象選択  →  3 明細確認  →  4 期首確認  →  5 計算結果     / 現在 "+stage;
        title.Text=heading; guide.Text=help; actions.Children.Clear(); content.Content=null;
        if(Content is DockPanel root && root.Children.Count==3 && root.Children[2] is ScrollViewer mainScroll && root.Children[1] is Border footer && footer.Child is ScrollViewer footerScroll)
        { mainScroll.ScrollToTop();mainScroll.ScrollToLeftEnd();footerScroll.ScrollToTop(); }
    }
    Button Action(string label, Action run, bool primary=false)
    {
        var b=new Button { Content=label, Padding=new Thickness(22,12,22,12), Margin=new Thickness(0,0,8,6), FontWeight=FontWeights.SemiBold,
            Background=primary?new SolidColorBrush(Color.FromRgb(26,91,155)):Brushes.White, Foreground=primary?Brushes.White:Brushes.Black, MinHeight=44 };
        b.Click+=(_,_)=>run(); actions.Children.Add(b); return b;
    }
    void Home()
    {
        preview=null; demo=false; selection=null; openings.Clear();openingEvidence=[]; requestZip=null; loadedLedgerPath=null; loadedLedgerZip=null; fxOverrides.Clear(); currentFx=null; fxNotice=""; customerCode=""; savedQuotes=[]; savedWorkId=null; continuationParent=null;basisCarry=[]; savedWork=null;
        Frame(1,"有価証券の取得費を計算する","新規計算は青い「取引台帳を選ぶ」から開始してください。保存済みの計算は「保存履歴を開く」、申告準備の一覧は「一般口座の取得単価一覧」へ進みます。");
        var homePanel=new StackPanel{Tag="home-guide",MaxWidth=Math.Max(1,Width-80)};
        void HomeSection(string heading,string description)
        {
            var section=new StackPanel{Margin=new Thickness(0,0,0,12)};
            section.Children.Add(new TextBlock{Text=heading,FontSize=18,FontWeight=FontWeights.SemiBold,TextWrapping=TextWrapping.Wrap});
            section.Children.Add(new TextBlock{Text=description,FontSize=14,TextWrapping=TextWrapping.Wrap});
            homePanel.Children.Add(section);
        }
        HomeSection("1  新規計算","取引台帳を選ぶ → 対象銘柄・期間を選ぶ → 期首確認 → 計算結果");
        HomeSection("2  継続・確認","保存履歴、特殊取引の年度引継ぎ、一般口座の取得単価一覧");
        HomeSection("3  補助機能","台帳がない場合はChatGPT依頼ZIPを作成。サンプル操作や実務資料のローカル検証も利用できます。");
        HomeSection("対応形式と注意","共通台帳規格1.0、旧MMF形式 .xlsx、全銘柄形式。参考計算・ローカル保存・A4帳票に対応。申告用の確定計算ではありません。");
        content.Content=homePanel;
        Action("取引台帳を選ぶ",Choose,true);
        Action("保存履歴を開く（通常・特殊）",SavedList);
        Action("サンプルで操作を試す",()=>{ demo=true; preview=new(Demo.Trades(),[]); ScopeStep(); });
        Action("一般口座の取得単価一覧",()=>CustomerUnitsScreen());
        Action("特殊取引の年度引継ぎ",()=>SpecialAnnualScreen());
        Action("ChatGPTで取引台帳を作成する",RequestPack);
        Action("実務資料のローカル検証",AcceptanceScreen);
    }


    void AcceptanceScreen()
    {
        Frame(1,"実務資料のローカル検証","原本を変更せず、取込・数量照合・通常外貨取引の為替を検証します。公表為替の取得時は年次ファイルだけを要求し、原本・顧客情報・金額は送信しません。税務確定計算とは別の検証です。");
        var panel=new StackPanel();content.Content=panel;
        var useZip=new CheckBox{Content="共通台帳規格の依頼ZIPも照合する",Margin=new Thickness(0,0,0,8)};panel.Children.Add(useZip);
        var output=new TextBox{IsReadOnly=true,TextWrapping=TextWrapping.Wrap,MinHeight=220,VerticalScrollBarVisibility=ScrollBarVisibility.Auto};panel.Children.Add(output);
        AcceptanceResult? latest=null;
        void ClearResult(){latest=null;output.Clear();}
        useZip.Checked+=(_,_)=>ClearResult();useZip.Unchecked+=(_,_)=>ClearResult();
        var cancel=new Button{Content="為替取得を中止",IsEnabled=false,HorizontalAlignment=HorizontalAlignment.Left,Margin=new Thickness(0,8,0,0),Padding=new Thickness(10,6,10,6)};
        panel.Children.Add(cancel);
        System.Threading.CancellationTokenSource? active=null;
        cancel.Click+=(_,_)=>{active?.Cancel();cancel.IsEnabled=false;output.Text="為替取得の中止処理中…";};
        async Task Verify(int mode)
        {
            var open=new OpenFileDialog{Filter="Excel (*.xlsx)|*.xlsx",CheckFileExists=true};
            if(open.ShowDialog(this)!=true)return;
            string? zip=null,folder=null;
            if(useZip.IsChecked==true)
            {
                var request=new OpenFileDialog{Filter="依頼ZIP (*.zip)|*.zip",CheckFileExists=true};
                if(request.ShowDialog(this)!=true)return;zip=request.FileName;
            }
            if(mode==2)
            {
                var files=new OpenFolderDialog{Title="murc_年.xls を保存したフォルダを選択"};
                if(files.ShowDialog(this)!=true)return;folder=files.FolderName;
            }
            latest=null;actions.IsEnabled=false;useZip.IsEnabled=false;
            using var stop=new System.Threading.CancellationTokenSource();
            active=stop;cancel.IsEnabled=mode==1;
            output.Text=mode==1?"公表為替を取得して検証中…（取得全体の上限25秒）":"検証中…";
            try
            {
                if(mode==3)
                {
                    var checklist=await Task.Run(()=>AcceptanceReadiness.Read(open.FileName,zip));
                    ReadinessScreen(checklist,open.FileName,zip,AcceptanceScreen);return;
                }
                var result=await Task.Run(()=>{
                    if(mode==1)
                    {
                        using var client=new System.Net.Http.HttpClient{Timeout=TimeSpan.FromSeconds(30)};
                        return OfflineFxAudit.RunPublic(open.FileName,client,zip,stop.Token);
                    }
                    if(mode==2)return OfflineFxAudit.Run(open.FileName,folder!,zip);
                    return OfflineAudit.Run(open.FileName,zip);
                });
                latest=result;output.Text=AcceptancePresentation.Japanese(result);
            }
            catch(Exception){output.Text="検証を完了できませんでした。";}
            finally{active=null;cancel.IsEnabled=false;actions.IsEnabled=true;useZip.IsEnabled=true;}
        }
        Action("原本台帳を検証する",async ()=>await Verify(0),true);
        Action("計算前に必要な資料を確認する",async ()=>await Verify(3));
        Action("公表為替を取得して外貨取引を検証",async ()=>await Verify(1));
        Action("保存済み年次為替ファイルで検証",async ()=>await Verify(2));
        Action("匿名の検証結果をコピー",()=>{if(latest!=null)Clipboard.SetText(latest.Text);});
        Action("最初に戻る",Home);
    }
    void ReadinessScreen(IReadOnlyList<ReadinessItem> items,string? sourcePath,string? zip,Action back)
    {
        Frame(2,"計算前に必要な資料","銘柄・口座ごとの必要資料を確認します。数量範囲は取引順から求めた参考範囲です。口座配分・取得費・税務上の適用為替は確定していません。この一覧は端末内だけで表示します。");
        var panel=new StackPanel();content.Content=panel;
        var ordinary=items.Where(x=>x.Ordinary).ToArray();
        panel.Children.Add(new TextBlock{Text="通常計算候補の口座 "+ordinary.Length+" 件／通常計算候補外の銘柄 "+items.Count(x=>!x.Ordinary)+" 件",
            TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,0,0,8)});
        var grid=Grid(ordinary,("銘柄","Security"),("通貨","Currency"),("口座","Account"),("取引件数","Trades"),
            ("期首最小","OpeningMinimum"),("期首最大","OpeningMaximum"),("期首根拠","OpeningEvidence"),
            ("公表為替対象件数","PublicFxRequired"),("厳格特定・円貨額不足件数","SpecificYenMissing"),("必要資料・操作","NextAction"));
        panel.Children.Add(grid);
        var details=new TextBlock{Text="対象口座を選択すると必要資料が表示されます。",TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,8,0,12)};
        panel.Children.Add(details);
        grid.SelectionMode=DataGridSelectionMode.Single;
        grid.SelectionChanged+=(_,_)=>{details.Text=grid.SelectedItem is ReadinessItem item?item.NextAction:"対象口座を選択すると必要資料が表示されます。";};
        if(items.Any(x=>!x.Ordinary))
        {
            panel.Children.Add(new TextBlock{Text="通常計算候補外（別途確認・特殊取引対応が必要）",TextWrapping=TextWrapping.Wrap});
            panel.Children.Add(Grid(items.Where(x=>!x.Ordinary).ToArray(),("銘柄","Security"),("取引件数","Trades"),("理由","NextAction")));
        }
        var status=new TextBlock{TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,8,0,0)};
        panel.Children.Add(status);
        if(sourcePath!=null)
            Action("期首・移管資料確認表をExcel保存",async ()=>{
                if(MessageBox.Show("顧客情報を含む確認表です。同期・共有されない安全なローカルフォルダへ保存してください。申告用ではありません。","ローカル保存の確認",MessageBoxButton.OKCancel,MessageBoxImage.Warning)!=MessageBoxResult.OK)return;
                var dialog=new SaveFileDialog{Title="期首・移管資料確認表を保存",Filter="Excel (*.xlsx)|*.xlsx",FileName="期首・移管資料確認表.xlsx",AddExtension=true,DefaultExt=".xlsx",OverwritePrompt=false};
                if(dialog.ShowDialog(this)!=true)return;
                actions.IsEnabled=false;
                try
                {
                    await Task.Run(()=>AcceptanceReadiness.ExportLocal(sourcePath,dialog.FileName,zip));
                    status.Text="確認表を保存しました。移管がある場合は内部移管候補・全入出庫明細・移管銘柄期首確認も含みます。根拠資料で確認して空欄を記入してください。計算結果には反映していません。";
                }
                catch(Exception){status.Text="保存できませんでした。既存ファイルは上書きしません。未使用のファイル名と保存先を確認してください。";}
                finally{actions.IsEnabled=true;}
            },true);
        Action("匿名の検証結果をコピー",()=>Clipboard.SetText(AcceptanceReadiness.Anonymous(items).Text));
        Action("前の画面に戻る",back);
        Action("最初に戻る",Home);
    }
    void CustomerUnitsScreen(string initialCustomer="",DateOnly? initialDate=null,CustomerUnitChoice[]? initialChoices=null)
    {
        Frame(2,"一般口座の取得単価一覧","顧客と原本基準日を指定し、銘柄ごとに一般口座の保存履歴を選択します。単価は基準数量あたりの商品別参考値で、申告用ではありません。商品別比較未保存・期間不一致の履歴は出力できません。全保有銘柄の網羅性は別途確認してください。");
        var panel=new StackPanel();content.Content=panel;
        var customer=new TextBox{Text=initialCustomer,MaxLength=80};
        panel.Children.Add(new TextBlock{Text="顧客識別コード"});panel.Children.Add(customer);
        var date=new DatePicker{Width=170,HorizontalAlignment=HorizontalAlignment.Left,SelectedDate=initialDate?.ToDateTime(TimeOnly.MinValue)};
        panel.Children.Add(new TextBlock{Text="原本基準日"});panel.Children.Add(date);
        var search=new Button{Content="保存履歴を表示",Padding=new Thickness(8),HorizontalAlignment=HorizontalAlignment.Left,Margin=new Thickness(0,8,0,4)};panel.Children.Add(search);
        var candidates=Grid(Array.Empty<CustomerUnitRow>(),("銘柄","Security"),("通貨","Currency"),("基準日","AsOf"),("数量","Quantity"),("円貨取得費","YenCost"),("基準数量","Quote"),("単価","Unit"),("状態","Status"),("保存履歴","Choice.Label"));
        candidates.SelectionMode=DataGridSelectionMode.Extended;candidates.SelectionUnit=DataGridSelectionUnit.FullRow;
        panel.Children.Add(new TextBlock{Text="採用する履歴を銘柄ごとに1件選択（複数選択 Ctrl / Shift）",TextWrapping=TextWrapping.Wrap});panel.Children.Add(candidates);
        var unique=new Button{Content="候補が1件だけの銘柄をまとめて選択",IsEnabled=false,HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(8),Margin=new Thickness(0,4,0,8)};panel.Children.Add(unique);
        var confirm=new CheckBox{Content=new TextBlock{Text="対象銘柄・基準日・選択履歴・原本照合の要確認事項を確認しました",TextWrapping=TextWrapping.Wrap}};panel.Children.Add(confirm);
        var status=new TextBlock{TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DarkRed};panel.Children.Add(status);
        var inventory=new StackPanel();panel.Children.Add(inventory);
        var output=new StackPanel();panel.Children.Add(output);
        string? loaded=null;CustomerUnitRow[]? verified=null;CustomerUnitInventoryRow[]? verifiedInventory=null;Button check=null!,report=null!;
        void ShowInventory(CustomerUnitInventoryRow[] rows)
        {
            inventory.Children.Clear();
            inventory.Children.Add(new TextBlock{Text="保存済み全銘柄原本の残高照合（全口座数量・参考）",FontWeight=FontWeights.Bold,TextWrapping=TextWrapping.Wrap});
            inventory.Children.Add(new TextBlock{Text=rows.Length==0?"基準日の保有銘柄を確認できる原本残高なし。原本と別途照合してください。":
                "照合対象 "+rows.Length+"件 / 選択済・数量範囲内 "+rows.Count(x=>x.Status=="選択済・全口座数量範囲内"||x.Status=="一般口座数量ゼロ・選択済")+"銘柄。全口座数量との範囲確認であり、口座別残高・別原本は別途確認してください。",TextWrapping=TextWrapping.Wrap});
            if(rows.Length>0)inventory.Children.Add(Grid(rows,("銘柄コード","Code"),("銘柄","Security"),("全口座数量","TotalQuantity"),("照合状態","Status")));
        }
        void Refresh(){unique.IsEnabled=loaded!=null&&candidates.Items.Count>0;check.IsEnabled=loaded!=null&&date.SelectedDate!=null&&candidates.SelectedItems.Count>0;report.IsEnabled=check.IsEnabled&&verified!=null&&verifiedInventory!=null&&confirm.IsChecked==true;}
        void Reset(){verified=null;verifiedInventory=null;output.Children.Clear();inventory.Children.Clear();confirm.IsChecked=false;status.Text="";Refresh();}
        check=Action("選択銘柄の取得単価を照合",async ()=>{
            if(loaded==null||date.SelectedDate==null)return;
            Reset();var chosen=candidates.SelectedItems.Cast<CustomerUnitRow>().Select(x=>x.Choice).ToArray();var day=DateOnly.FromDateTime(date.SelectedDate.Value);var code=loaded;
            actions.IsEnabled=false;panel.IsEnabled=false;
            try
            {
                var checkedRows=await Task.Run(()=>workStore.PrepareCustomerGeneralUnits(code,day,chosen));
                var inventoryRows=await Task.Run(()=>workStore.CustomerGeneralUnitInventory(code,day,checkedRows));
                ShowInventory(inventoryRows);
                output.Children.Add(Grid(checkedRows,("銘柄","Security"),("通貨","Currency"),("数量","Quantity"),("取得費（円）","YenCost"),("基準数量","Quote"),("小数桁","Decimals"),("参考単価（円／基準数量）","Unit"),("商品別規則","Status"),("保存履歴","Choice.Label")));
                var pending=inventoryRows.Count(x=>x.Status!="選択済・全口座数量範囲内"&&x.Status!="一般口座数量ゼロ・選択済");
                status.Text=checkedRows.Length+"銘柄の取得単価照合が完了しました。"+(inventoryRows.Length==0?"原本残高なし。別途確認してください。":pending>0?"原本照合の要確認 "+pending+"件。別途確認してください。":"全口座数量の範囲確認済み。口座別残高は別途確認してください。")+" 確認後にA4帳票・Excelを出力できます。";
                verified=checkedRows;verifiedInventory=inventoryRows;
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="照合できません："+ex.Message;}
            finally{actions.IsEnabled=true;panel.IsEnabled=true;Refresh();}
        },true);
        report=Action("一般口座取得単価一覧 A4・Excel",async ()=>{
            if(loaded==null||date.SelectedDate==null||verified==null||verifiedInventory==null||confirm.IsChecked!=true)return;
            var code=loaded;var day=DateOnly.FromDateTime(date.SelectedDate.Value);
            var reviewedRows=verified;var reviewedInventory=verifiedInventory;
            var chosen=reviewedRows.Select(x=>x.Choice).ToArray();
            actions.IsEnabled=false;panel.IsEnabled=false;
            try{var book=await Task.Run(()=>workStore.BuildReviewedCustomerGeneralUnitReport(code,day,reviewedRows,reviewedInventory));ReportPreview(book,()=>CustomerUnitsScreen(code,day,chosen));}
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){Reset();status.Text="帳票を作成できません："+ex.Message;}
            finally{actions.IsEnabled=true;panel.IsEnabled=true;Refresh();}
        });
        void Clear(){loaded=null;candidates.ItemsSource=Array.Empty<CustomerUnitRow>();Reset();}
        customer.TextChanged+=(_,_)=>Clear();date.SelectedDateChanged+=(_,_)=>Clear();candidates.SelectionChanged+=(_,_)=>Reset();
        confirm.Checked+=(_,_)=>Refresh();confirm.Unchecked+=(_,_)=>Refresh();
        unique.Click+=(_,_)=>{
            candidates.SelectedItems.Clear();
            var all=candidates.Items.Cast<CustomerUnitRow>().ToArray();
            var choices=WorkStore.UniqueCustomerUnitChoices(all,DateOnly.FromDateTime(date.SelectedDate!.Value));
            foreach(var row in all.Where(x=>choices.Contains(x.Choice)))candidates.SelectedItems.Add(row);
            status.Text="選択候補 "+candidates.SelectedItems.Count+"銘柄。複数履歴がある銘柄は手動選択してください。";
        };
        async Task Search(CustomerUnitChoice[]? restore=null){
            Clear();if(date.SelectedDate==null){status.Text="原本基準日を指定してください。";return;}
            actions.IsEnabled=false;panel.IsEnabled=false;
            try
            {
                var code=WorkSnapshot.Customer(customer.Text);var day=DateOnly.FromDateTime(date.SelectedDate.Value);
                var rows=await Task.Run(()=>workStore.CustomerGeneralUnitOptions(code));
                loaded=code;candidates.ItemsSource=rows.Where(x=>x.AsOf==day||x.AsOf==null).ToArray();
                if(restore!=null)foreach(var row in candidates.Items.Cast<CustomerUnitRow>().Where(x=>restore.Any(y=>y.Reference==x.Choice.Reference&&y.Key==x.Choice.Key)))candidates.SelectedItems.Add(row);
                ShowInventory(await Task.Run(()=>workStore.CustomerGeneralUnitInventory(code,day,Array.Empty<CustomerUnitRow>())));
                status.Text=restore!=null?"直前の選択を復元しました。再照合・確認が必要です。":"対象基準日の履歴から選択してください。基準日未確認の履歴は参考表示のみです。";
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="履歴を取得できません："+ex.Message;}
            finally{actions.IsEnabled=true;panel.IsEnabled=true;Refresh();}
        }
        search.Click+=async (_,_)=>await Search();
        Refresh();Action("最初に戻る",Home);
        if(initialChoices!=null&&initialDate!=null)_=Search(initialChoices);
    }
    void SpecialAnnualScreen(string initialCustomer="")
    {
        Frame(2,"特殊取引の年度引継ぎ","前年の保存済み一般口座商品別比較と翌年の保存履歴を選択してください。通常売買・内部移管・外部入出庫を連続管理できます（通常売買は単一銘柄の全銘柄台帳形式・明示期首期末残高が必要）。原本履歴は変更せず、新しい年度引継ぎ履歴に保存します。");
        var panel=new StackPanel();content.Content=panel;
        panel.Children.Add(new TextBlock{Text="顧客識別コード"});var customer=new TextBox{Text=initialCustomer,MaxLength=80};panel.Children.Add(customer);
        var search=new Button{Content="この顧客の保存履歴を表示",HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(8),Margin=new Thickness(0,8,0,8)};panel.Children.Add(search);
        var previous=new ComboBox{DisplayMemberPath="Label",IsEnabled=false};var next=new ComboBox{DisplayMemberPath="Label",IsEnabled=false};
        panel.Children.Add(new TextBlock{Text="前年の比較保存済み履歴・年度引継ぎ履歴"});panel.Children.Add(previous);
        panel.Children.Add(new TextBlock{Text="翌年の原本確認済み保存履歴",Margin=new Thickness(0,8,0,0)});panel.Children.Add(next);
        var confirm=new CheckBox{Content=new TextBlock{Text="両履歴が同一顧客・同一銘柄の連続年度であり、引継取得費の根拠を確認しました",TextWrapping=TextWrapping.Wrap},Margin=new Thickness(0,12,0,0)};panel.Children.Add(confirm);
        var status=new TextBlock{TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DarkRed};panel.Children.Add(status);
        var output=new StackPanel();panel.Children.Add(output);
        string? loadedCustomer=null;SpecialGeneralAnnualPlan? plan=null;
        Button previewButton=null!,save=null!,open=null!,expectedButton=null!;
        previewButton=Action("年度引継ぎを照合する",async ()=>{
            if(loadedCustomer==null||previous.SelectedItem is not SpecialAnnualOption p||next.SelectedItem is not SpecialAnnualOption n)return;
            plan=null;output.Children.Clear();confirm.IsChecked=false;actions.IsEnabled=false;panel.IsEnabled=false;
            try
            {
                plan=await Task.Run(()=>workStore.PrepareSpecialAnnual(loadedCustomer,p.Reference,n.Reference));
                output.Children.Add(new TextBlock{Text="前年末 "+plan.Boundary+" / 一般期首数量 "+ReferenceReports.N(plan.GeneralReference.Quantity)+
                    " / 参考円貨簿価 "+ReferenceReports.N(plan.GeneralReference.YenCost)+" / 商品別円貨簿価 "+ReferenceReports.N(plan.GeneralComparisonOpeningYen),TextWrapping=TextWrapping.Wrap});
                output.Children.Add(Grid(plan.Comparison.Checkpoints,("基準日","AsOf"),("一般口座数量","Quantity"),("円貨取得費","YenCost"),("取得単価","Unit"),("期間取得費","SaleCost"),("期間損益","Gain")));
                status.Text="履歴照合が完了しました。商品別計算の参考値です。確認欄をチェックして保存できます。";
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="照合できません："+ex.Message;}
            finally{actions.IsEnabled=true;panel.IsEnabled=true;Refresh();}
        },true);
        save=Action("年度引継ぎ結果を顧客別保存",async ()=>{
            if(plan==null||confirm.IsChecked!=true||loadedCustomer==null||previous.SelectedItem is not SpecialAnnualOption p||next.SelectedItem is not SpecialAnnualOption n)return;
            actions.IsEnabled=false;panel.IsEnabled=false;
            try
            {
                var item=await Task.Run(()=>workStore.SaveSpecialAnnual(loadedCustomer,p.Reference,n.Reference));
                var link=await Task.Run(()=>workStore.LoadSpecialAnnual(item.Id,item.CustomerCode));
                SpecialAnnualResult(item.Id,link);
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or UnauthorizedAccessException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="保存できません："+ex.Message;}
            finally{actions.IsEnabled=true;panel.IsEnabled=true;Refresh();}
        });
        open=Action("選択した年度引継ぎ履歴を開く",async ()=>{
            if(loadedCustomer==null||previous.SelectedItem is not SpecialAnnualOption p||p.Reference.Kind!=SpecialHistoryKind.Annual)return;
            actions.IsEnabled=false;panel.IsEnabled=false;
            try{var link=await Task.Run(()=>workStore.LoadSpecialAnnual(p.Reference.Id,loadedCustomer));SpecialAnnualResult(p.Reference.Id,link);}
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="復元できません："+ex.Message;}
            finally{actions.IsEnabled=true;panel.IsEnabled=true;Refresh();}
        });
        expectedButton=Action("選択した比較履歴を別資料と照合",()=>{
            if(loadedCustomer==null||previous.SelectedItem is not SpecialAnnualOption p)return;
            try{var code=loadedCustomer;SpecialExpectedScreen(code,p.Reference,()=>SpecialAnnualScreen(code));}
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="比較履歴を復元できません："+ex.Message;}
        });
        void Refresh()
        {
            expectedButton.IsEnabled=loadedCustomer!=null&&previous.SelectedItem is SpecialAnnualOption;
            previewButton.IsEnabled=loadedCustomer!=null&&previous.SelectedItem is SpecialAnnualOption p&&next.SelectedItem is SpecialAnnualOption n&&p.Reference!=n.Reference;
            save.IsEnabled=previewButton.IsEnabled&&plan!=null&&confirm.IsChecked==true;
            open.IsEnabled=loadedCustomer!=null&&previous.SelectedItem is SpecialAnnualOption o&&o.Reference.Kind==SpecialHistoryKind.Annual;
        }
        void Invalidate(){plan=null;output.Children.Clear();confirm.IsChecked=false;status.Text="";Refresh();}
        customer.TextChanged+=(_,_)=>{loadedCustomer=null;previous.ItemsSource=next.ItemsSource=null;previous.IsEnabled=next.IsEnabled=false;Invalidate();};
        previous.SelectionChanged+=(_,_)=>Invalidate();next.SelectionChanged+=(_,_)=>Invalidate();
        confirm.Checked+=(_,_)=>Refresh();confirm.Unchecked+=(_,_)=>Refresh();
        search.Click+=async (_,_)=>{
            loadedCustomer=null;previous.ItemsSource=next.ItemsSource=null;previous.IsEnabled=next.IsEnabled=false;Invalidate();
            actions.IsEnabled=false;panel.IsEnabled=false;
            try
            {
                var code=WorkSnapshot.Customer(customer.Text);
                var choices=await Task.Run(()=>workStore.SpecialAnnualOptions(code));
                loadedCustomer=code;previous.ItemsSource=choices.Where(x=>x.CanBePrevious).ToArray();next.ItemsSource=choices.Where(x=>x.CanBeNext).ToArray();
                previous.IsEnabled=next.IsEnabled=true;status.Text=choices.Count==0?"引継ぎ対象の保存履歴がありません。":"前年と翌年の履歴を選択してください。";
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="履歴を取得できません："+ex.Message;}
            finally{actions.IsEnabled=true;panel.IsEnabled=true;Refresh();}
        };
        var batch=new Button{Content="複数銘柄を一括引継ぎ",HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(8),Margin=new Thickness(0,8,0,0)};
        batch.Click+=(_,_)=>SpecialAnnualBatchScreen(customer.Text);panel.Children.Add(batch);
        Refresh();Action("最初に戻る",Home);
    }
    void SpecialAnnualBatchScreen(string initialCustomer)
    {
        Frame(2,"複数銘柄の年度引継ぎ","同一顧客・同一年度の前年と翌年の保存履歴を銘柄ごとに組み合わせます。全件照合後に一括保存し、元の履歴は変更しません。");
        var panel=new StackPanel();content.Content=panel;
        var customer=new TextBox{Text=initialCustomer,MaxLength=80};
        panel.Children.Add(new TextBlock{Text="顧客識別コード"});panel.Children.Add(customer);
        var search=new Button{Content="保存履歴を表示",HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(8),Margin=new Thickness(0,4,0,8)};panel.Children.Add(search);
        var previous=new ComboBox{DisplayMemberPath="Label",IsEnabled=false};
        var next=new ComboBox{DisplayMemberPath="Label",IsEnabled=false};
        panel.Children.Add(new TextBlock{Text="前年の比較保存済み履歴"});panel.Children.Add(previous);
        panel.Children.Add(new TextBlock{Text="翌年の保存履歴"});panel.Children.Add(next);
        var add=new Button{Content="この組合せを追加",IsEnabled=false,HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(8),Margin=new Thickness(0,4,0,4)};
        var remove=new Button{Content="選択した組合せを解除",IsEnabled=false,HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(8)};
        panel.Children.Add(add);
        var pairs=new List<(SpecialAnnualPair Pair,string Label)>();
        var list=new ListBox{MaxHeight=180,DisplayMemberPath="Label",Margin=new Thickness(0,4,0,4)};
        // ValueTuple fields are not WPF binding properties; display strings instead.
        list.DisplayMemberPath="";panel.Children.Add(list);panel.Children.Add(remove);
        var confirm=new CheckBox{Content=new TextBlock{Text="選択した全銘柄の原本・取得費引継ぎ根拠を確認しました",TextWrapping=TextWrapping.Wrap},Margin=new Thickness(0,8,0,4)};
        panel.Children.Add(confirm);
        var status=new TextBlock{TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DarkRed};panel.Children.Add(status);
        var output=new StackPanel();panel.Children.Add(output);
        string? loadedCustomer=null;SpecialAnnualBatchItem[]? plans=null;
        Button check=null!,save=null!;
        void Refresh()
        {
            add.IsEnabled=loadedCustomer!=null&&pairs.Count<100&&previous.SelectedItem is SpecialAnnualOption p&&next.SelectedItem is SpecialAnnualOption n&&p.Reference!=n.Reference;
            remove.IsEnabled=list.SelectedIndex>=0;
            check.IsEnabled=loadedCustomer!=null&&pairs.Count>0;
            save.IsEnabled=check.IsEnabled&&plans!=null&&confirm.IsChecked==true;
        }
        void Invalidate(){plans=null;output.Children.Clear();confirm.IsChecked=false;status.Text="";Refresh();}
        void RefreshPairs(){list.ItemsSource=pairs.Select(x=>x.Label).ToArray();Invalidate();}
        check=Action("全銘柄の引継ぎを照合",async ()=>{
            if(loadedCustomer==null||pairs.Count==0)return;
            Invalidate();actions.IsEnabled=false;panel.IsEnabled=false;
            try
            {
                plans=await Task.Run(()=>workStore.PrepareSpecialAnnualBatch(loadedCustomer,pairs.Select(x=>x.Pair)));
                output.Children.Add(Grid(plans,("銘柄","Security"),("通貨","Currency"),("一般数量","Quantity"),("円貨取得費","YenCost"),("単価基準数量","Quote"),("参考単価","Unit")));
                status.Text=plans.Length+"銘柄の照合が完了しました。確認欄をチェックして保存できます。";
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="照合できません："+ex.Message;}
            finally{actions.IsEnabled=true;panel.IsEnabled=true;Refresh();}
        },true);
        save=Action("全銘柄の年度引継ぎを一括保存",async ()=>{
            if(loadedCustomer==null||plans==null||confirm.IsChecked!=true)return;
            actions.IsEnabled=false;panel.IsEnabled=false;
            try
            {
                var saved=await Task.Run(()=>workStore.SaveSpecialAnnualBatch(loadedCustomer,pairs.Select(x=>x.Pair),true));
                pairs.Clear();RefreshPairs();
                status.Text=saved.Length+"銘柄を一括保存しました。各銘柄の引継ぎ履歴は年度引継ぎの選択画面から開けます。";
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="保存できません："+ex.Message;}
            finally{actions.IsEnabled=true;panel.IsEnabled=true;Refresh();}
        });
        customer.TextChanged+=(_,_)=>{loadedCustomer=null;previous.ItemsSource=next.ItemsSource=null;previous.IsEnabled=next.IsEnabled=false;pairs.Clear();RefreshPairs();};
        previous.SelectionChanged+=(_,_)=>Refresh();next.SelectionChanged+=(_,_)=>Refresh();
        list.SelectionChanged+=(_,_)=>Refresh();confirm.Checked+=(_,_)=>Refresh();confirm.Unchecked+=(_,_)=>Refresh();
        add.Click+=(_,_)=>{
            if(previous.SelectedItem is not SpecialAnnualOption p||next.SelectedItem is not SpecialAnnualOption n)return;
            if(pairs.Count>=100||p.Reference==n.Reference||pairs.Any(x=>x.Pair.Previous==p.Reference||x.Pair.Next==n.Reference)){status.Text="重複する履歴は追加できません。";return;}
            pairs.Add((new(p.Reference,n.Reference),p.Label+" → "+n.Label));RefreshPairs();
        };
        remove.Click+=(_,_)=>{if(list.SelectedIndex>=0){pairs.RemoveAt(list.SelectedIndex);RefreshPairs();}};
        search.Click+=async (_,_)=>{
            loadedCustomer=null;previous.ItemsSource=next.ItemsSource=null;previous.IsEnabled=next.IsEnabled=false;pairs.Clear();RefreshPairs();
            actions.IsEnabled=false;panel.IsEnabled=false;
            try
            {
                var code=WorkSnapshot.Customer(customer.Text);
                var options=await Task.Run(()=>workStore.SpecialAnnualOptions(code));
                loadedCustomer=code;previous.ItemsSource=options.Where(x=>x.CanBePrevious).ToArray();next.ItemsSource=options.Where(x=>x.CanBeNext).ToArray();
                previous.IsEnabled=next.IsEnabled=true;status.Text="前年と翌年の履歴を銘柄ごとに追加してください。";
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="履歴を取得できません："+ex.Message;}
            finally{actions.IsEnabled=true;panel.IsEnabled=true;Refresh();}
        };
        Refresh();Action("年度引継ぎの選択へ戻る",()=>SpecialAnnualScreen(customer.Text));Action("最初に戻る",Home);
    }
    void SpecialAnnualResult(Guid id,SpecialAnnualLink link)
    {
        var plan=link.Plan;
        Frame(5,"一般口座・年度引継ぎ結果","顧客："+link.CustomerCode+" / 前年末からの引継ぎを再検証済み。商品別比較の参考値・申告不可。");
        var panel=new StackPanel();content.Content=panel;
        panel.Children.Add(new TextBlock{Text="前年末基準日 "+plan.Boundary+" / 引継数量 "+ReferenceReports.N(plan.GeneralReference.Quantity)+" / 商品別期首円貨取得費 "+ReferenceReports.N(plan.GeneralComparisonOpeningYen)+" / 丸め前期首参考簿価 "+ReferenceReports.N(plan.GeneralReference.YenCost),TextWrapping=TextWrapping.Wrap});
        panel.Children.Add(Grid(plan.Comparison.Checkpoints,("原本基準日","AsOf"),("一般数量","Quantity"),("円貨取得費","YenCost"),("円貨取得単価","Unit"),("期間売却取得費","SaleCost"),("期間損益","Gain")));
        panel.Children.Add(new TextBlock{Text="取得単価基準："+plan.Comparison.Rule.Quote+"数量単位 / 小数"+plan.Comparison.Rule.Decimals+"桁",TextWrapping=TextWrapping.Wrap});
        panel.Children.Add(Grid(plan.Comparison.Rows,("取引日","Date"),("受渡日","Receipt"),("原本行","Sequence"),("区分","Kind"),("一般数量","Quantity"),("円貨取得費","YenCost"),("単価","Unit"),("売却取得費","SaleCost"),("損益","Gain")));
        var status=new TextBlock{TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DarkRed};panel.Children.Add(status);
        Action("年度引継ぎA4帳票・Excel",async ()=>{
            actions.IsEnabled=false;
            try{var book=await Task.Run(()=>workStore.BuildSpecialAnnualReport(id,link.CustomerCode));ReportPreview(book,()=>SpecialAnnualResult(id,link));}
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="帳票を作成できません："+ex.Message;}
            finally{actions.IsEnabled=true;}
        },true);
        Action("別資料の一般口座取得費と照合",()=>SpecialExpectedScreen(link.CustomerCode,new(id,SpecialHistoryKind.Annual),()=>SpecialAnnualResult(id,link)));
        Action("年度引継ぎの選択へ戻る",()=>SpecialAnnualScreen(link.CustomerCode));Action("最初に戻る",Home);
    }

    void SpecialExpectedScreen(string customer,SpecialHistoryRef reference,Action back)
    {
        var info=workStore.SpecialExpectedInfo(customer,reference);
        Frame(5,"別資料との一般口座取得費照合","独立した証券会社資料・別計算結果の数値を入力してください。対象期間全体・最終原本基準日で比較します。ソフトの出力を転記しても独立検証にはなりません。");
        var panel=new StackPanel();content.Content=panel;
        panel.Children.Add(new TextBlock{Text=info.Security+" / "+info.Currency+" / 一般口座 / "+info.Start+" ～ "+info.End+" / 基準数量 "+info.Quote+" / 小数 "+info.Decimals+"桁",TextWrapping=TextWrapping.Wrap});
        var date=new DatePicker{Width=170,HorizontalAlignment=HorizontalAlignment.Left};
        panel.Children.Add(new TextBlock{Text="別資料の基準日"});panel.Children.Add(date);
        var fields=new Dictionary<string,TextBox>();
        foreach(var name in new[]{"基準数量","単価の小数桁","残高数量","円貨取得費","取得単価（残高ゼロなら空欄）","期間内譲渡取得費","期間内譲渡損益"})
        {
            panel.Children.Add(new TextBlock{Text=name});
            var box=new TextBox{Width=220,HorizontalAlignment=HorizontalAlignment.Left,MaxLength=50,Margin=new Thickness(0,2,0,5)};
            fields.Add(name,box);panel.Children.Add(box);
        }
        var confirmed=new CheckBox{Content=new TextBlock{Text="同一銘柄・一般口座・期間全体の独立資料で確認しました",TextWrapping=TextWrapping.Wrap},Margin=new Thickness(0,8,0,8)};panel.Children.Add(confirmed);
        var output=new TextBox{IsReadOnly=true,MinHeight=120,TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=ScrollBarVisibility.Auto};panel.Children.Add(output);
        AcceptanceResult? latest=null;
        void Invalidate(){latest=null;output.Clear();confirmed.IsChecked=false;}
        foreach(var field in fields.Values)field.TextChanged+=(_,_)=>Invalidate();
        date.SelectedDateChanged+=(_,_)=>Invalidate();confirmed.Unchecked+=(_,_)=>{latest=null;output.Clear();};
        decimal Parse(string key)=>AcceptancePresentation.ParseExact(fields[key].Text);
        Action("独立値との照合を実行",async ()=>{
            latest=null;output.Clear();
            try
            {
                if(date.SelectedDate==null||confirmed.IsChecked!=true)throw new System.IO.InvalidDataException("別資料の基準日と確認欄を入力してください。");
                var quote=Parse("基準数量");var digits=Parse("単価の小数桁");
                if(quote!=decimal.Truncate(quote)||digits!=decimal.Truncate(digits)||quote is <1 or >10000||digits is <0 or >4)throw new System.IO.InvalidDataException("基準数量・小数桁を確認してください。");
                decimal? unit=string.IsNullOrWhiteSpace(fields["取得単価（残高ゼロなら空欄）"].Text)?null:Parse("取得単価（残高ゼロなら空欄）");
                var expected=new ExpectedSpecialGeneral(info.Start,info.End,DateOnly.FromDateTime(date.SelectedDate.Value),(int)quote,(int)digits,Parse("残高数量"),Parse("円貨取得費"),unit,Parse("期間内譲渡取得費"),Parse("期間内譲渡損益"));
                panel.IsEnabled=false;actions.IsEnabled=false;
                latest=await Task.Run(()=>workStore.CompareSpecialExpected(customer,reference,expected,true));
                output.Text=AcceptancePresentation.Japanese(latest);
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or ArgumentException or OverflowException){output.Text=ex.Message;}
            finally{panel.IsEnabled=true;actions.IsEnabled=true;}
        },true);
        Action("匿名の検証結果をコピー",()=>{if(latest!=null)Clipboard.SetText(latest.Text);});
        Action("戻る",back);
    }

    void SavedAcceptance(Guid id,string customer,bool external,Action back)
    {
        Frame(5,"保存済み計算の検証","原本台帳との照合、保存済み計算の再計算を行えます。期首取得費の根拠・税務上の正しさ・実印刷は別途確認が必要です。");
        var panel=new StackPanel();content.Content=panel;
        var output=new TextBox{IsReadOnly=true,MinHeight=220,TextWrapping=TextWrapping.Wrap};panel.Children.Add(output);
        var useZip=new CheckBox{Content="共通台帳規格の依頼ZIPも照合する",Margin=new Thickness(0,8,0,4)};panel.Children.Add(useZip);
        AcceptanceResult? latest=null;
        void ClearResult(){latest=null;output.Clear();}
        void ShowResult(AcceptanceResult result){latest=result;output.Text=AcceptancePresentation.Japanese(result);}
        useZip.Checked+=(_,_)=>ClearResult();useZip.Unchecked+=(_,_)=>ClearResult();
        Action("原本台帳と保存計算を照合する",async ()=>{
            var open=new OpenFileDialog{Filter="Excel (*.xlsx)|*.xlsx",CheckFileExists=true};
            if(open.ShowDialog(this)!=true)return;
            string? zip=null;
            if(useZip.IsChecked==true)
            {
                var request=new OpenFileDialog{Filter="依頼ZIP (*.zip)|*.zip",CheckFileExists=true};
                if(request.ShowDialog(this)!=true)return;zip=request.FileName;
            }
            ClearResult();actions.IsEnabled=false;useZip.IsEnabled=false;
            try{ShowResult(await Task.Run(()=>LocalAcceptance.VerifyOriginal(workStore,id,customer,external,open.FileName,zip)));}
            catch(Exception){output.Text="原本照合を完了できませんでした。";}
            finally{actions.IsEnabled=true;useZip.IsEnabled=true;}
        },true);
        Action("保存済み計算を検証する",async ()=>{
            ClearResult();actions.IsEnabled=false;
            try{ShowResult(await Task.Run(()=>LocalAcceptance.VerifySaved(workStore,id,customer,external)));}
            catch(Exception){output.Text="検証を完了できませんでした。";}
            finally{actions.IsEnabled=true;}
        },true);
        if(!external)Action("別資料の取得費・単価と照合する",async ()=>{
            ClearResult();actions.IsEnabled=false;
            try
            {
                var snapshot=await Task.Run(()=>workStore.Load(id,customer));
                ExpectedBasisScreen(snapshot,()=>SavedAcceptance(id,customer,false,back));
            }
            catch(Exception){output.Text="保存履歴を読み込めませんでした。";}
            finally{actions.IsEnabled=true;}
        });
        Action("匿名の検証結果をコピー",()=>{if(latest!=null)Clipboard.SetText(latest.Text);});
        Action("計算結果へ戻る",back);
    }

    void ExpectedBasisScreen(WorkSnapshot snapshot,Action back)
    {
        Frame(5,"別資料との取得費照合","既存VBAや証券会社資料など、別途計算・確認した数値を入力します。ソフトの出力を転記しても独立検証になりません。期間全体の譲渡取得費・損益を比較します。");
        var panel=new StackPanel();content.Content=panel;
        panel.Children.Add(new TextBlock{Text="対象期間（約定日で選択）："+snapshot.Start+" ～ "+snapshot.End,TextWrapping=TextWrapping.Wrap});
        var basis=snapshot.BasisComparisons;
        if(basis.Length==0)
        {
            panel.Children.Add(new TextBlock{Text="商品別計算の保存がありません。計算結果に戻り、対象口座の規則を確認・保存してください。",TextWrapping=TextWrapping.Wrap});
            Action("戻る",back,true);return;
        }
        var choose=new ComboBox{ItemsSource=basis.Select(b=>b.Key.Security.Name+" / "+b.Key.Security.Currency+" / "+(b.Key.Account==Account.General?"一般口座":"特定口座")).ToArray(),SelectedIndex=0};
        panel.Children.Add(choose);
        var info=new TextBlock{TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,6,0,8)};panel.Children.Add(info);
        var date=new DatePicker{Width=170,HorizontalAlignment=HorizontalAlignment.Left};
        panel.Children.Add(new TextBlock{Text="別資料の基準日（最終取引日／受渡日。無取引は対象終了日）"});panel.Children.Add(date);
        var receipt=new CheckBox{Content="受渡日基準（未チェックは約定日基準）",IsChecked=true,Margin=new Thickness(0,8,0,8)};panel.Children.Add(receipt);
        var fields=new Dictionary<string,TextBox>();
        foreach(var name in new[]{"基準数量","単価の小数桁","残高数量","円貨取得費","取得単価（残高ゼロなら空欄）","期間内譲渡取得費","期間内譲渡損益"})
        {
            panel.Children.Add(new TextBlock{Text=name});
            var box=new TextBox{Width=220,HorizontalAlignment=HorizontalAlignment.Left,MaxLength=50,Margin=new Thickness(0,2,0,5)};fields.Add(name,box);panel.Children.Add(box);
        }
        var confirmed=new CheckBox{Content="同じ期間・口座・基準数量の別資料で数値を確認しました",Margin=new Thickness(0,8,0,8)};panel.Children.Add(confirmed);
        var output=new TextBox{IsReadOnly=true,MinHeight=120,TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=ScrollBarVisibility.Auto};panel.Children.Add(output);
        AcceptanceResult? latest=null;
        void Invalidate(){latest=null;output.Clear();confirmed.IsChecked=false;}
        foreach(var field in fields.Values)field.TextChanged+=(_,_)=>Invalidate();
        date.SelectedDateChanged+=(_,_)=>Invalidate();
        receipt.Checked+=(_,_)=>Invalidate();receipt.Unchecked+=(_,_)=>Invalidate();
        confirmed.Unchecked+=(_,_)=>{latest=null;output.Clear();};
        void Context()
        {
            if(choose.SelectedIndex<0)return;
            latest=null;var b=basis[choose.SelectedIndex];
            info.Text="保存済み規則："+ReferenceReports.ProfileLabel(b.Rule.Profile)+" / 基準数量 "+b.Rule.Quote+" / 小数 "+b.Rule.Decimals+" 桁 / "+b.Rule.ConversionLabel;
            foreach(var f in fields.Values)f.Clear();date.SelectedDate=null;confirmed.IsChecked=false;output.Clear();
        }
        choose.SelectionChanged+=(_,_)=>Context();Context();
        decimal Parse(string key)=>AcceptancePresentation.ParseExact(fields[key].Text);
        Action("独立値との照合を実行",()=>{
            latest=null;output.Clear();
            try
            {
                if(date.SelectedDate==null||confirmed.IsChecked!=true)throw new System.IO.InvalidDataException("別資料の基準日と確認欄を入力してください。");
                var quote=Parse("基準数量");var digits=Parse("単価の小数桁");
                if(quote!=decimal.Truncate(quote)||digits!=decimal.Truncate(digits)||quote is <1 or >10000||digits is <0 or >4)throw new System.IO.InvalidDataException("基準数量・小数桁を確認してください。");
                decimal? unit=string.IsNullOrWhiteSpace(fields["取得単価（残高ゼロなら空欄）"].Text)?null:Parse("取得単価（残高ゼロなら空欄）");
                var expected=new ExpectedBasis(basis[choose.SelectedIndex].Key,snapshot.Start,snapshot.End,DateOnly.FromDateTime(date.SelectedDate.Value),receipt.IsChecked==true,(int)quote,(int)digits,Parse("残高数量"),Parse("円貨取得費"),unit,Parse("期間内譲渡取得費"),Parse("期間内譲渡損益"));
                latest=LocalAcceptance.CompareExpected(snapshot,expected,true);output.Text=AcceptancePresentation.Japanese(latest);
            }
            catch(System.IO.InvalidDataException ex){output.Text=ex.Message;}
        },true);
        Action("匿名の検証結果をコピー",()=>{if(latest!=null)Clipboard.SetText(latest.Text);});
        Action("戻る",back);
    }
    void RequestPack()
    {
        Frame(1,"ChatGPTで取引台帳を作成する","証券会社の原本を選び、依頼ZIPを作成します。APIキー・追加API課金は不要です。");
        var panel=new StackPanel();
        panel.Children.Add(new TextBlock {Text="1. 原本を選択　→　2. ZIPを保存　→　3. ChatGPTに添付",FontWeight=FontWeights.Bold,TextWrapping=TextWrapping.Wrap});
        panel.Children.Add(new TextBlock {Text="原本・ファイル名に顧客情報が含まれる場合があります。必要なマスキングを先に行ってください。ZIPは暗号化されません。ソフトは自動送信しません。",TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,12,0,12)});
        var confirm=new CheckBox {Content="外部サービスへの送信可否を確認した原本のみ選びます",Margin=new Thickness(0,8,0,8)};
        panel.Children.Add(confirm);
        var status=new TextBlock {TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DarkRed};
        panel.Children.Add(status); content.Content=panel;
        Action("原本を選んで依頼ZIPを作る",async ()=>{
            if(confirm.IsChecked!=true){status.Text="送信可否の確認欄をチェックしてください。";return;}
            var open=new OpenFileDialog {Multiselect=true,CheckFileExists=true,Filter="取引残高明細書|*.pdf;*.xlsx;*.xls;*.csv;*.png;*.jpg;*.jpeg"};
            if(open.ShowDialog(this)!=true)return;
            var save=new SaveFileDialog {Filter="依頼ZIP (*.zip)|*.zip",FileName="有価証券取引台帳作成依頼_"+DateTime.Now.ToString("yyyyMMdd_HHmmss")+".zip",AddExtension=true,OverwritePrompt=true};
            if(save.ShowDialog(this)!=true)return;
            Frame(1,"依頼ZIPを作成しています","原本を変更せず、規格・指示文・検証プログラムと一緒に保存します。");
            try
            {
                await Task.Run(()=>LedgerExchange.CreatePackage(save.FileName,open.FileNames));
                PackReady(save.FileName);
            }
            catch(Exception ex) when(ex is System.IO.IOException or UnauthorizedAccessException or ArgumentException or System.IO.InvalidDataException)
            { RequestPack(); MessageBox.Show(this,"ZIPを作成できませんでした。保存先・原本・容量を確認してください。","依頼ZIP",MessageBoxButton.OK,MessageBoxImage.Warning); }
        },true);
        Action("最初に戻る",Home);
    }
    void PackReady(string path)
    {
        requestZip=path;
        Frame(1,"依頼ZIPができました","ChatGPTを開き、ZIPを添付して依頼文を貼り付けて送信してください。完成したExcelはこのソフトで取り込めます。");
        content.Content=new TextBlock {Text=path+"\n\n"+LedgerExchange.Prompt,TextWrapping=TextWrapping.Wrap};
        Action("依頼文をコピーしてChatGPTを開く",()=>{
            try { Clipboard.SetText(LedgerExchange.Prompt); System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("https://chatgpt.com/"){UseShellExecute=true}); }
            catch(Exception) { MessageBox.Show(this,"ChatGPTを手動で開き、画面の依頼文を使用してください。"); }
        },true);
        Action("保存フォルダを開く",()=>{
            try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(System.IO.Path.GetDirectoryName(path)!){UseShellExecute=true}); }
            catch(Exception) { MessageBox.Show(this,"表示された保存先をエクスプローラーで開いてください。"); }
        });
        Action("完成台帳を取り込む",Choose); Action("最初に戻る",Home);
    }

    async void Choose()
    {
        var dialog=new OpenFileDialog { Filter="Excel取引台帳 (*.xlsx)|*.xlsx", CheckFileExists=true, Multiselect=false };
        if(dialog.ShowDialog(this)!=true) return;
        Frame(1,"取引台帳を読み込んでいます","原本は読取専用で開いています。");
        try
        {
            var localZip=requestZip;
            var p=await Task.Run(()=>LedgerReader.Read(dialog.FileName,localZip==null?null:RequestReference.Read(localZip)));
            if(p.RequestId!=null && !p.RequestVerified)
            {
                var zipDialog=new OpenFileDialog {Title="この台帳を依頼したZIPを選択してください",Filter="依頼ZIP (*.zip)|*.zip",CheckFileExists=true};
                if(zipDialog.ShowDialog(this)!=true){Home();return;}
                localZip=zipDialog.FileName;
                p=await Task.Run(()=>LedgerReader.Read(dialog.FileName,RequestReference.Read(localZip)));
            }
            loadedLedgerPath=dialog.FileName;loadedLedgerZip=localZip;
            preview=p; demo=false; selection=null; openings.Clear();openingEvidence=[]; fxOverrides.Clear(); currentFx=null; fxNotice=""; customerCode=""; savedQuotes=[]; savedWorkId=null; continuationParent=null;basisCarry=[]; savedWork=null; if(p.Native is NativePreview native) NativeStep(native); else ScopeStep();
        }
        catch { Frame(1,"取引台帳を読み込めませんでした","対応形式やファイルの状態を確認して、再度選択してください。原本は変更していません。"); Action("取引台帳を選び直す",Home,true); }
    }

    void NativeStep(NativePreview p)
    {
        Frame(2,"全銘柄台帳の取込内容を確認する",$"{p.Securities.Count} 銘柄 / {p.Rows.Count} 取引 / {p.Holdings.Count} 残高明細。銘柄一覧と統合明細の件数を照合済みです。");
        var panel=new StackPanel();
        panel.Children.Add(new TextBlock {Text=p.CheckComplete?$"独立数量照合：{p.Checks.Count} 件一致（受渡日・銘柄合計、残高記載なしはゼロ）":$"独立数量照合：要確認 {p.CheckIssues.Count} 件。",Foreground=p.CheckComplete?Brushes.DarkGreen:Brushes.DarkRed,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,0,0,8)});
        if(p.CheckIssues.Count>0)panel.Children.Add(new ListBox{ItemsSource=p.CheckIssues,MaxHeight=120});
        panel.Children.Add(new TextBlock {Text="原本の情報を表示しています。通常取引のみの対象銘柄は参考計算候補にできます。円建ての外部入出庫は銘柄選択後に確認入力できます。一意に照合できる内部移管は確認入力できます。円建ての分割・併合は専用確認へ進めます。端数精算や移管との混在は別途確認が必要です。NISA・未対応外貨商品も対象外です。",TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,0,0,12)});
        var list=Grid(p.Securities,("銘柄コード","Code"),("銘柄名","Name"),("取引件数","TradeCount"),("期首数量","Opening"),("期末数量","Closing"));
        list.SelectionMode=DataGridSelectionMode.Single;
        panel.Children.Add(new TextBlock{Text="銘柄を選択すると明細を絞り込めます。",Margin=new Thickness(0,0,0,6)});
        panel.Children.Add(list);
        var tx=YenPriorityGrid(p.Rows,("銘柄コード","Code"),("約定日","TradeDate"),("受渡日","SettlementDate"),("口座","Account"),("取引","Kind"),("通貨","Currency"),("買付数量","Buy"),("売付数量","Sell"),("円貨金額","YenAmount"),("外貨金額","ForeignAmount"),("備考","Note"),("出典","Source"),("頁","Page"));
        var balances=Grid(p.Holdings,("銘柄コード","Code"),("基準日","Date"),("原本数量","OriginalQuantity"),("保有数量","Quantity"),("出典","Source"),("頁","Page"));
        var checks=Grid(p.Checks,("銘柄コード","Code"),("基準日","Date"),("前期残高","Prior"),("増減","Delta"),("原本残高","Closing"),("差異","Difference"),("判定","Status"));
        var transferReview=TransferReviewService.Assess(p);
        var legs=Grid(transferReview.Legs,("銘柄コード","Code"),("行","Row"),("受渡日","Settlement"),("区分","Kind"),("口座","Account"),("数量","Quantity"),("判定","Status"),("出典","Source"),("頁","Page"));
        var pairs=Grid(transferReview.Pairs,("銘柄コード","Code"),("受渡日","Settlement"),("移管元","From"),("移管先","To"),("数量","Quantity"),("出庫行","OutRow"),("入庫行","InRow"),("判定","Status"));
        var transferPanel=new StackPanel();
        transferPanel.Children.Add(new TextBlock{Text=$"入出庫 {transferReview.Legs.Count} 明細 / 一意の反対口座候補 {transferReview.Pairs.Count} 組。候補は未確定です。片側だけの入出庫は相手先資料と取得費の確認が必要です。自動計算には反映しません。",TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,0,0,8)});
        transferPanel.Children.Add(legs);transferPanel.Children.Add(pairs);
        var grouped=Grid(transferReview.Groups,("銘柄コード","Code"),("受渡日","Settlement"),("移管元","From"),("移管先","To"),("一致数量","Quantity"),("出庫行一覧","OutRows"),("入庫行一覧","InRows"),("判定","Status"));
        if(transferReview.Groups.Count>0||transferReview.GroupSearchLimited)
        {
            transferPanel.Children.Add(new TextBlock{Text="複数明細の数量一致候補（未確定・計算対象外）"+(transferReview.GroupSearchLimited?" / 探索上限到達：全候補を網羅していません。":""),TextWrapping=TextWrapping.Wrap,FontWeight=FontWeights.Bold,Margin=new Thickness(0,8,0,4)});
            transferPanel.Children.Add(grouped);
        }
        var tabs=DetailGridLayout.Tabs(pageScroll,body.Margin,("統合取引明細",tx),("原本残高",balances),
            ("独立数量照合",checks),("入出庫・移管確認",transferPanel));
        panel.Children.Add(tabs);
        list.SelectionChanged+=(_,_)=>{
            var selected=list.SelectedItem as NativeSecurity;
            tx.ItemsSource=selected==null?p.Rows:p.Rows.Where(t=>t.Code==selected.Code).ToArray();
            balances.ItemsSource=selected==null?p.Holdings:p.Holdings.Where(t=>t.Code==selected.Code).ToArray();
            checks.ItemsSource=selected==null?p.Checks:p.Checks.Where(t=>t.Code==selected.Code).ToArray();
            legs.ItemsSource=selected==null?transferReview.Legs:transferReview.Legs.Where(t=>t.Code==selected.Code).ToArray();
            pairs.ItemsSource=selected==null?transferReview.Pairs:transferReview.Pairs.Where(t=>t.Code==selected.Code).ToArray();
            grouped.ItemsSource=selected==null?transferReview.Groups:transferReview.Groups.Where(t=>t.Code==selected.Code).ToArray();
        };
        var reset=new Button{Content="全銘柄を表示",HorizontalAlignment=HorizontalAlignment.Left,Margin=new Thickness(0,6,0,0)};
        reset.Click+=(_,_)=>list.SelectedItem=null;panel.Children.Add(reset);
        content.Content=panel;
        Action("参考計算できる銘柄を選ぶ",()=>NativeCandidates(p),true);
        Action("口座別残高から移管候補期間を照合する",()=>{if(list.SelectedItem is NativeSecurity selected)TransferBalanceDialog.Show(this,p,selected,ManualFxReviewPersistenceDialog.Show,ManualFxReviewPersistenceDialog.ShowExisting);else MessageBox.Show(this,"照合する銘柄を選択してください。");});
        if(p.CheckComplete&&p.CheckIssues.Count==0)AddReadinessAction(()=>NativeStep(p));
        var internalMove=Action("選択銘柄の内部移管を確認する",()=>{if(list.SelectedItem is NativeSecurity s)InternalInput(p,s.Code);});internalMove.IsEnabled=false;
        list.SelectionChanged+=(_,_)=>internalMove.IsEnabled=list.SelectedItem is NativeSecurity s&&p.CheckComplete&&
            transferReview.Pairs.Any(x=>x.Code==s.Code)&&transferReview.Legs.Where(x=>x.Code==s.Code).All(x=>x.Status=="候補あり・未確定");
        var manualMove=Action("選択銘柄の移管明細を手動で組み合わせる",()=>{if(list.SelectedItem is NativeSecurity s)InternalInput(p,s.Code,previousGroups:[]);});manualMove.IsEnabled=false;
        list.SelectionChanged+=(_,_)=>manualMove.IsEnabled=list.SelectedItem is NativeSecurity s&&p.CheckComplete&&p.CheckIssues.Count==0&&
            transferReview.Legs.Any(o=>o.Code==s.Code&&o.Kind=="お引出し"&&o.Settlement.HasValue&&
                transferReview.Legs.Any(i=>i.Code==s.Code&&i.Kind=="お預り"&&i.Account!=o.Account&&i.Settlement==o.Settlement&&i.Trade.Currency==o.Trade.Currency));
        var mixedMove=Action("選択銘柄の内部・外部移管を確認する",()=>{if(list.SelectedItem is NativeSecurity s)InternalInput(p,s.Code,previousExternal:[]);});mixedMove.IsEnabled=false;
        list.SelectionChanged+=(_,_)=>mixedMove.IsEnabled=list.SelectedItem is NativeSecurity s&&p.CheckComplete&&p.CheckIssues.Count==0&&
            transferReview.Pairs.Any(x=>x.Code==s.Code)&&transferReview.Legs.Any(x=>x.Code==s.Code&&TransferReviewService.ExternalEligible(x))&&
            transferReview.Legs.Where(x=>x.Code==s.Code).All(x=>x.Status=="候補あり・未確定"||TransferReviewService.ExternalEligible(x));
        var external=Action("選択銘柄の外部入出庫を確認する",()=>{if(list.SelectedItem is NativeSecurity s)ExternalInput(p,s.Code);});external.IsEnabled=false;
        list.SelectionChanged+=(_,_)=>external.IsEnabled=list.SelectedItem is NativeSecurity s && p.CheckComplete && transferReview.Legs.Any(x=>x.Code==s.Code)&&transferReview.Legs.Where(x=>x.Code==s.Code).All(TransferReviewService.ExternalEligible) && p.Rows.Where(t=>t.Code==s.Code).Select(t=>t.Currency).Distinct().Count()==1 && p.Rows.Where(t=>t.Code==s.Code).All(t=>t.Currency=="JPY"||MurcAnnual.SupportedCurrencies.Contains(t.Currency));
        var bond=Action("選択銘柄の外国債券を確認する",()=>{if(list.SelectedItem is NativeSecurity s)BondInput(p,s.Code);});bond.IsEnabled=false;
        list.SelectionChanged+=(_,_)=>bond.IsEnabled=list.SelectedItem is NativeSecurity s && p.CheckComplete && !s.Name.Contains("MMF",StringComparison.OrdinalIgnoreCase) && p.Rows.Any(t=>t.Code==s.Code) && p.Rows.Where(t=>t.Code==s.Code).All(t=>MurcAnnual.SupportedCurrencies.Contains(t.Currency));
        var holding=Action("選択銘柄の無取引残高・取得単価を確認する",()=>{
            if(list.SelectedItem is not NativeSecurity s)return;
            if(MessageBox.Show(this,"対象銘柄が円建てであり、全期間の売買・その他数量異動がないことを根拠資料で確認しましたか？ 取得費と口座別数量は次の画面で入力します。","無取引銘柄の確認",MessageBoxButton.YesNo,MessageBoxImage.Question)!=MessageBoxResult.Yes)return;
            try
            {
                preview=NativeCalculation.PrepareHolding(p,s.Code,"JPY",true);
                selection=null;openings.Clear();openingEvidence=[];fxOverrides.Clear();savedQuotes=[];currentFx=null;fxNotice="";customerCode="";savedWorkId=null;savedWork=null;continuationParent=null;basisCarry=[];
                ScopeStep();
            }
            catch(System.IO.InvalidDataException ex){MessageBox.Show(this,ex.Message,"原本確認");}
        });holding.IsEnabled=false;
        list.SelectionChanged+=(_,_)=>holding.IsEnabled=list.SelectedItem is NativeSecurity s&&s.TradeCount==0&&s.Opening>0&&p.CheckComplete&&p.CheckIssues.Count==0;
        Action("無取引保有銘柄をまとめて確認する",()=>{
            Frame(2,"無取引保有銘柄を選ぶ","円建て・取得費に変動がないことを資料で確認できる銘柄だけ選択してください。");
            var panel=new StackPanel();content.Content=panel;
            var choices=p.Securities.Where(s=>s.TradeCount==0&&s.Opening>0).Select(s=>(Security:s,Box:new CheckBox{Content=s.Name+" ["+s.Code+"]",Margin=new Thickness(0,5,0,5)})).ToArray();
            foreach(var x in choices)panel.Children.Add(x.Box);
            var confirm=new CheckBox{Content=new TextBlock{Text="選択した全銘柄の円建て・無取引・取得費変動なしを資料で確認しました",TextWrapping=TextWrapping.Wrap}};panel.Children.Add(confirm);
            foreach(var x in choices){x.Box.Checked+=(_,_)=>confirm.IsChecked=false;x.Box.Unchecked+=(_,_)=>confirm.IsChecked=false;}
            var error=new TextBlock{Foreground=Brushes.DarkRed,TextWrapping=TextWrapping.Wrap};panel.Children.Add(error);
            Action("選択銘柄の期首確認へ",()=>{try{
                preview=NativeCalculation.PrepareHoldings(p,choices.Where(x=>x.Box.IsChecked==true).Select(x=>x.Security.Code),"JPY",confirm.IsChecked==true);
                selection=null;openings.Clear();openingEvidence=[];fxOverrides.Clear();savedQuotes=[];currentFx=null;fxNotice="";customerCode="";savedWorkId=null;savedWork=null;continuationParent=null;basisCarry=[];ScopeStep();
            }catch(System.IO.InvalidDataException ex){error.Text=ex.Message;}},true);
            Action("全銘柄に戻る",()=>NativeStep(p));
        }).IsEnabled=p.CheckComplete&&p.CheckIssues.Count==0&&p.Securities.Any(s=>s.TradeCount==0&&s.Opening>0);
        var corporate=Action("選択銘柄の株式分割・併合を確認する",()=>{if(list.SelectedItem is NativeSecurity s)InternalInput(p,s.Code,previousCorporate:[]);});corporate.IsEnabled=false;
        list.SelectionChanged+=(_,_)=>corporate.IsEnabled=list.SelectedItem is NativeSecurity s&&p.CheckComplete&&p.CheckIssues.Count==0&&
            transferReview.Legs.Any(x=>x.Code==s.Code&&x.Status=="分割・併合の数量異動・移管対象外")&&
            transferReview.Legs.Where(x=>x.Code==s.Code).All(x=>x.Status=="分割・併合の数量異動・移管対象外"&&x.Settlement.HasValue)&&p.Rows.Where(x=>x.Code==s.Code).All(x=>x.Currency=="JPY");
        Action("別の台帳を選ぶ",Choose);Action("最初に戻る",Home);
        // Only the currently loaded real local native ledger can open this separate, read-only path.
        var capturedPath=loadedLedgerPath;
        var guided=Action("外株・外債の1件移管を別原本と照合（参考のみ）",()=>{
            if(!demo&&p.CheckComplete&&p.CheckIssues.Count==0&&capturedPath!=null&&loadedLedgerPath==capturedPath&&ReferenceEquals(preview?.Native,p)&&
                preview!.Issues.Count==0&&(preview.RequestId==null||preview.RequestVerified)&&list.SelectedItem is NativeSecurity s)
                GuidedFxSingleDialog.Show(this,p,s,capturedPath);
        });
        guided.IsEnabled=false;
        list.SelectionChanged+=(_,_)=>guided.IsEnabled=!demo&&capturedPath!=null&&loadedLedgerPath==capturedPath&&ReferenceEquals(preview?.Native,p)&&
            preview!.Issues.Count==0&&(preview.RequestId==null||preview.RequestVerified)&&p.CheckComplete&&p.CheckIssues.Count==0&&list.SelectedItem is NativeSecurity;
    }




    void BondInput(NativePreview p,string code,BondBasis? previous=null)
    {
        var s=p.Securities.Single(x=>x.Code==code);
        Frame(3,"外国債券の取得・償還金額を確認する",s.Name+" ["+code+"]。額面数量と実際の支払・受取額は別です。利金・経過利息等を区分し、取得費に含める金額・売却償還対価を根拠資料で確認してください。申告用税務判定は未完成です。");
        var panel=new StackPanel();content.Content=panel;
        var rows=p.Rows.Where(t=>t.Code==code).ToArray();
        panel.Children.Add(YenPriorityGrid(rows,("行","Row"),("約定日","TradeDate"),("受渡日","SettlementDate"),("取引","Kind"),("口座","Account"),("通貨","Currency"),("買付額面","Buy"),("売付額面","Sell"),("原本円貨額","YenAmount"),("原本外貨額","ForeignAmount"),("出典","Source"),("頁","Page")));
        TextBox Field(string label,string value="")
        {
            panel.Children.Add(new TextBlock{Text=label,Margin=new Thickness(0,6,0,2),TextWrapping=TextWrapping.Wrap});
            var box=new TextBox{Text=value,MaxLength=500};panel.Children.Add(box);return box;
        }
        string F(decimal? value)=>value?.ToString(System.Globalization.CultureInfo.InvariantCulture)??"";
        decimal? Num(TextBox b,bool optional=false)
        {
            if(optional && string.IsNullOrWhiteSpace(b.Text))return null;
            if(!AcceptancePresentation.TryParseUiDecimal(b.Text,out var n)||n<=0)
                throw new System.IO.InvalidDataException("確認金額を正の数値で入力してください。");
            return n;
        }
        var fields=rows.Select(t=>{
            var old=previous?.Amounts.SingleOrDefault(x=>x.Row==t.Row);
            panel.Children.Add(new TextBlock{Text=t.Row+"行 "+t.Kind+" "+t.Account+" "+t.Currency,FontWeight=FontWeights.Bold,Margin=new Thickness(0,14,0,0)});
            var date=new DatePicker{SelectedDate=(old?.Date??t.TradeDate??(t.Kind=="償還"?t.SettlementDate:null))?.ToDateTime(TimeOnly.MinValue),IsEnabled=t.TradeDate==null};
            panel.Children.Add(new TextBlock{Text="確認済み取引日（約定日なしの償還は受渡日と一致する場合のみ）"});panel.Children.Add(date);
            return (Row:t,Date:date,Foreign:Field("確認済み取得・売却償還金額（外貨）",F(old?.ForeignAmount)),
                Yen:Field("確認済み円貨額（原本円貨記載ありなら必須、なしなら為替確認へ）",F(old?.YenAmount)),
                Evidence:Field("金額・利息等の区分の根拠資料",old?.Evidence??""));
        }).ToArray();
        var confirm=new CheckBox{Content="外国債券であること、全明細の額面単位、取得・売却償還金額、手数料・利息等の区分、日付・取引順を根拠資料で確認しました",Margin=new Thickness(0,12,0,0)};
        panel.Children.Add(confirm);
        var error=new TextBlock{Foreground=Brushes.DarkRed,TextWrapping=TextWrapping.Wrap};panel.Children.Add(error);
        Action("確認済み債券を参考計算へ",()=>{
            try
            {
                var amounts=fields.Select(x=>new BondAmount(x.Row.Row,DateOnly.FromDateTime(x.Date.SelectedDate??throw new System.IO.InvalidDataException("取引日を確認してください。")),Num(x.Foreign)!.Value,Num(x.Yen,true),x.Evidence.Text.Trim())).ToArray();
                preview=BondPreparation.Prepare(p,code,amounts,confirm.IsChecked==true);
                selection=null;openings.Clear();openingEvidence=[];fxOverrides.Clear();savedQuotes=[];currentFx=null;fxNotice="";customerCode="";savedWorkId=null;savedWork=null;continuationParent=null;basisCarry=[];
                ScopeStep();
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or ArgumentException or OverflowException){error.Text=ex.Message;}
        },true);
        Action("原本確認へ戻る",()=>NativeStep(p));Action("最初に戻る",Home);
    }

    record TransferSheetField(TransferEvidenceTarget Target,TextBox Fx,TextBox Yen,TextBox Basis,TextBox? Other);
    void AddTransferSheetTools(StackPanel panel,NativePreview p,string code,Func<TransferSheetField[]> fields,CheckBox confirm,TextBlock error)
    {
        var export=new Button{Content="選択銘柄の移管資料確認表をExcel保存",Padding=new Thickness(8),HorizontalAlignment=HorizontalAlignment.Left,Margin=new Thickness(0,8,0,4)};
        var import=new Button{Content="記入済み移管資料確認表を読み込む",Padding=new Thickness(8),HorizontalAlignment=HorizontalAlignment.Left,Margin=new Thickness(0,4,0,4)};
        panel.Children.Add(export);panel.Children.Add(import);
        export.Click+=(_,_)=>{
            if(MessageBox.Show(this,"顧客情報を含む確認表です。非共有・非同期のローカルフォルダへ保存してください。","ローカル保存",MessageBoxButton.OKCancel,MessageBoxImage.Warning)!=MessageBoxResult.OK)return;
            var dialog=new SaveFileDialog{Filter="Excel (*.xlsx)|*.xlsx",FileName="選択銘柄の移管資料確認表.xlsx",AddExtension=true,DefaultExt=".xlsx",OverwritePrompt=false};
            if(dialog.ShowDialog(this)!=true)return;
            try{TransferEvidenceSheet.Export(p,code,fields().Select(x=>x.Target).ToArray(),dialog.FileName);error.Text="I～L列を文字列で記入し、同じ原本と組合せで読み込んでください。";}
            catch(Exception ex) when(ex is System.IO.IOException or System.IO.InvalidDataException or UnauthorizedAccessException or ArgumentException or InvalidOperationException or OverflowException){error.Text="確認表を保存できません："+ex.Message;}
        };
        import.Click+=(_,_)=>{
            var dialog=new OpenFileDialog{Filter="Excel (*.xlsx)|*.xlsx",CheckFileExists=true};
            if(dialog.ShowDialog(this)!=true)return;
            try
            {
                var current=fields();
                var verified=TransferEvidenceSheet.Read(p,code,current.Select(x=>x.Target).ToArray(),dialog.FileName);
                bool Compatible(TextBox box,decimal value)=>string.IsNullOrWhiteSpace(box.Text)||
                    AcceptancePresentation.TryParseUiDecimal(box.Text,out var entered)&&entered==value;
                bool TextCompatible(TextBox? box,string value)=>box==null?value=="":string.IsNullOrWhiteSpace(box.Text)||box.Text.Trim()==value;
                for(int i=0;i<current.Length;i++)
                {
                    var x=current[i];var v=verified[i];
                    if(!Compatible(x.Fx,v.ForeignCost)||!Compatible(x.Yen,v.YenCost)||!TextCompatible(x.Basis,v.BasisEvidence)||!TextCompatible(x.Other,v.CounterpartyEvidence))
                        throw new System.IO.InvalidDataException("入力済みの値と確認表が異なります。既存入力は変更していません。");
                }
                for(int i=0;i<current.Length;i++)
                {
                    var x=current[i];var v=verified[i];
                    x.Fx.Text=v.ForeignCost.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    x.Yen.Text=v.YenCost.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    x.Basis.Text=v.BasisEvidence;if(x.Other!=null)x.Other.Text=v.CounterpartyEvidence;
                }
                confirm.IsChecked=false;error.Text="移管取得費と根拠を反映しました。原本と確認欄を再確認してください。";
            }
            catch(Exception ex) when(ex is System.IO.IOException or System.IO.InvalidDataException or UnauthorizedAccessException or ArgumentException or InvalidOperationException or OverflowException or System.IO.FileFormatException){error.Text="確認表を読み込めません："+ex.Message;}
        };
    }

    void InternalInput(NativePreview p,string code,Opening? previousGeneral=null,Opening? previousSpecific=null,IReadOnlyList<InternalBasis>? previous=null,IReadOnlyList<FxQuote>? previousQuotes=null,string? previousCustomer=null,IReadOnlyList<InternalRateOverride>? previousOverrides=null,IReadOnlyList<InternalGroupBasis>? previousGroups=null,IReadOnlyList<ExternalBasis>? previousExternal=null,IReadOnlyList<CorporateActionBasis>? previousCorporate=null)
    {
        var security=p.Securities.Single(x=>x.Code==code);
        var rows=p.Rows.Where(x=>x.Code==code).ToArray();
        var review=TransferReviewService.Assess(p);
        var pairs=review.Pairs.Where(x=>x.Code==code).ToArray();
        var legs=review.Legs.Where(x=>x.Code==code).ToArray();
        bool jpy=rows.All(x=>x.Currency=="JPY");
        bool corporateMode=previousCorporate!=null;
        Frame(4,corporateMode?"株式分割・併合を確認する":"内部移管の取得費を確認する",security.Name+" / 全収録期間・参考計算。移管元と移管先の同一所有者・引継ぎの適否を資料で確認してください。外貨売買は原本円貨額を優先し、空欄の場合は確認済みの当日公表為替を使用します。移管取得費は自動算定しません。");
        var panel=new StackPanel();content.Content=panel;
        panel.Children.Add(Grid(pairs,("移管日候補","Settlement"),("移管元","From"),("移管先","To"),("数量","Quantity"),("出庫行","OutRow"),("入庫行","InRow")));
        panel.Children.Add(YenPriorityGrid(rows,("原本行","Row"),("約定日","TradeDate"),("受渡日","SettlementDate"),("区分","Kind"),("口座","Account"),("通貨","Currency"),("円貨額","YenAmount"),("外貨額","ForeignAmount"),("出典","Source"),("頁","Page")));
        TextBox Field(StackPanel parent,string label,string value="")
        {
            var col=new StackPanel{Margin=new Thickness(0,4,10,4)};
            col.Children.Add(new TextBlock{Text=label,TextWrapping=TextWrapping.Wrap});
            var box=new TextBox{Text=value,Width=170,MaxLength=500};col.Children.Add(box);parent.Children.Add(col);return box;
        }
        string F(decimal? n)=>n?.ToString(System.Globalization.CultureInfo.InvariantCulture)??"";
        decimal Num(TextBox b)=>AcceptancePresentation.TryParseUiDecimal(b.Text,out var n)?n:throw new System.IO.InvalidDataException("数量・取得費を数値で入力してください。");
        panel.Children.Add(new TextBlock{Text="原本期首合計数量："+security.Opening,FontWeight=FontWeights.Bold,Margin=new Thickness(0,12,0,0)});
        (TextBox Q,TextBox Fx,TextBox Y) OpeningFields(string account,Opening? old)
        {
            panel.Children.Add(new TextBlock{Text=account,FontWeight=FontWeights.Bold});
            var line=new StackPanel{Orientation=Orientation.Horizontal};panel.Children.Add(line);
            var q=Field(line,"期首数量",F(old?.Quantity));
            var y=Field(line,"期首円貨取得費",F(old?.YenCost));
            var fx=jpy?y:Field(line,"期首外貨取得費",F(old?.ForeignCost));
            return (q,fx,y);
        }
        var g=OpeningFields("一般口座",previousGeneral);var s=OpeningFields("特定口座",previousSpecific);
        bool manual=previousGroups!=null;bool mixed=previousExternal!=null;
        var inputs=(manual?pairs.Where(pair=>previous?.Any(x=>x.OutRow==pair.OutRow&&x.InRow==pair.InRow)==true).ToArray():pairs).Select(pair=>{
            var old=previous?.SingleOrDefault(x=>x.OutRow==pair.OutRow&&x.InRow==pair.InRow);
            panel.Children.Add(new TextBlock{Text=pair.Settlement+" / "+pair.From+" → "+pair.To+" / 数量 "+pair.Quantity,FontWeight=FontWeights.Bold,Margin=new Thickness(0,12,0,0)});
            var line=new StackPanel{Orientation=Orientation.Horizontal};panel.Children.Add(line);
            var yen=Field(line,"確認済み引継円貨取得費",F(old?.YenCost));
            var fx=jpy?yen:Field(line,"確認済み引継外貨取得費",F(old?.ForeignCost));
            var evidence=Field(panel,"取得費・同一所有者の根拠資料",old?.BasisEvidence??"");evidence.Width=400;
            return (Pair:pair,Yen:yen,Fx:fx,Evidence:evidence);
        }).ToArray();
        var externalFields=(mixed?legs.Where(x=>TransferReviewService.ExternalEligible(x)&&(!manual||previousExternal!.Any(b=>b.Row==x.Row))).ToArray():Array.Empty<TransferReviewRow>()).Select(l=>{
            var old=previousExternal?.SingleOrDefault(x=>x.Row==l.Row);
            panel.Children.Add(new TextBlock{Text="外部移管として確認する明細 "+l.Row+"行 / "+l.Kind+" / "+l.Account+" / "+l.Settlement+" / 数量 "+l.Quantity,FontWeight=FontWeights.Bold,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,12,0,0)});
            var line=new StackPanel{Orientation=Orientation.Horizontal};panel.Children.Add(line);
            var yen=Field(line,"確認済み引継円貨取得費",F(old?.YenCost));
            var fx=jpy?yen:Field(line,"確認済み引継外貨取得費",F(old?.ForeignCost));
            var basis=Field(panel,"取得費の根拠資料",old?.BasisEvidence??"");basis.Width=400;
            var counterparty=Field(panel,"外部保管先・同一所有者・引継適否の根拠資料",old?.CounterpartyEvidence??"");counterparty.Width=400;
            return (Leg:l,Yen:yen,Fx:fx,Basis:basis,Other:counterparty);
        }).ToArray();
        var corporateFields=new List<(DateOnly Day,int[] Rows,TextBox Numerator,TextBox Denominator,TextBox General,TextBox Specific,TextBox Evidence)>();
        if(corporateMode)
        {
            panel.Children.Add(new TextBlock{Text="分割・併合の比率は新株数：旧株数で入力。各口座の異動後数量を資料から確認してください。金銭による端数精算は対象外です。",TextWrapping=TextWrapping.Wrap});
            foreach(var bucket in legs.Where(x=>x.Status=="分割・併合の数量異動・移管対象外"&&x.Settlement.HasValue).GroupBy(x=>x.Settlement!.Value).OrderBy(x=>x.Key))
            {
                var old=previousCorporate!.SingleOrDefault(x=>x.Date==bucket.Key);
                panel.Children.Add(new TextBlock{Text=bucket.Key+" / 原本行 "+string.Join(", ",bucket.Select(x=>x.Row)),FontWeight=FontWeights.Bold,TextWrapping=TextWrapping.Wrap});
                panel.Children.Add(Grid(bucket.ToArray(),("原本行","Row"),("口座","Account"),("区分","Kind"),("数量","Quantity"),("出典","Source"),("頁","Page")));
                var fields=new WrapPanel();panel.Children.Add(fields);
                var holder=new StackPanel{Orientation=Orientation.Horizontal};fields.Children.Add(holder);
                var n=Field(holder,"新株数（比率）",F(old?.Numerator));var d=Field(holder,"旧株数（比率）",F(old?.Denominator));
                var amounts=new StackPanel{Orientation=Orientation.Horizontal};fields.Children.Add(amounts);
                var ga=Field(amounts,"一般口座 異動後数量",F(old?.GeneralAfter));var sa=Field(amounts,"特定口座 異動後数量",F(old?.SpecificAfter));
                var evidence=Field(panel,"比率・効力日の根拠資料",old?.RatioEvidence??"");evidence.Width=400;
                corporateFields.Add((bucket.Key,bucket.Select(x=>x.Row).Order().ToArray(),n,d,ga,sa,evidence));
            }
        }
        var confirm=new CheckBox{Content=new TextBlock{Text=corporateMode?"分割比率・効力日・口座別数量・全取引金額と順序を根拠資料で確認しました":"同一所有者・取得費引継ぎの適否、移管日、全明細の金額・手数料・取引順を根拠資料で確認しました",TextWrapping=TextWrapping.Wrap},Margin=new Thickness(0,12,0,0)};
        panel.Children.Add(confirm);
        foreach(var field in corporateFields.SelectMany(x=>new[]{x.Numerator,x.Denominator,x.General,x.Specific,x.Evidence}))field.TextChanged+=(_,_)=>confirm.IsChecked=false;
        var error=new TextBlock{Foreground=Brushes.DarkRed,TextWrapping=TextWrapping.Wrap};panel.Children.Add(error);
        var groupFields=new List<(int[] Out,int[] In,DateOnly Day,TextBox Fx,TextBox Yen,TextBox Evidence,StackPanel Panel)>();
        if(manual)
        {
            var groupPanel=new StackPanel{Margin=new Thickness(0,12,0,0)};
            panel.Children.Insert(panel.Children.IndexOf(confirm),groupPanel);
            groupPanel.Children.Add(new TextBlock{Text="手動移管：出庫・入庫を選択し、組合せを追加してください（複数選択は Ctrl / Shift）。すべての入出庫を重複なく組み合わせる必要があります。",TextWrapping=TextWrapping.Wrap,FontWeight=FontWeights.Bold});
            var outGrid=Grid(Array.Empty<TransferReviewRow>(),("原本行","Row"),("口座","Account"),("受渡日","Settlement"),("数量","Quantity"),("資料","Source"),("頁","Page"));
            var inGrid=Grid(Array.Empty<TransferReviewRow>(),("原本行","Row"),("口座","Account"),("受渡日","Settlement"),("数量","Quantity"),("資料","Source"),("頁","Page"));
            foreach(var (label,grid) in new[]{("出庫明細を選択",outGrid),("入庫明細を選択",inGrid)})
            {
                grid.SelectionMode=DataGridSelectionMode.Extended;grid.SelectionUnit=DataGridSelectionUnit.FullRow;
                groupPanel.Children.Add(new TextBlock{Text=label,Margin=new Thickness(0,8,0,0)});groupPanel.Children.Add(grid);
            }
            var groupStatus=new TextBlock{TextWrapping=TextWrapping.Wrap,Foreground=Brushes.DarkRed};
            var add=new Button{Content="選択した明細を1組にする",Padding=new Thickness(8),HorizontalAlignment=HorizontalAlignment.Left,Margin=new Thickness(0,8,0,0)};
            groupPanel.Children.Add(add);groupPanel.Children.Add(groupStatus);
            var entries=new StackPanel();groupPanel.Children.Add(entries);
            void Refresh()
            {
                var used=groupFields.SelectMany(x=>x.Out.Concat(x.In)).Concat(inputs.SelectMany(x=>new[]{x.Pair.OutRow,x.Pair.InRow})).Concat(externalFields.Select(x=>x.Leg.Row)).ToHashSet();
                outGrid.ItemsSource=legs.Where(x=>x.Kind=="お引出し"&&!used.Contains(x.Row)).ToArray();
                inGrid.ItemsSource=legs.Where(x=>x.Kind=="お預り"&&!used.Contains(x.Row)).ToArray();
                groupStatus.Text="未組合せ明細："+legs.Count(x=>!used.Contains(x.Row))+"件（全明細の確認が必要）";
                confirm.IsChecked=false;
            }
            void AddGroup(int[] outs,int[] ins,DateOnly day,InternalGroupBasis? old=null)
            {
                var entry=new StackPanel{Margin=new Thickness(0,8,0,8)};
                entry.Children.Add(new TextBlock{Text=day+" / 出庫行 "+string.Join(", ",outs)+" → 入庫行 "+string.Join(", ",ins),FontWeight=FontWeights.Bold,TextWrapping=TextWrapping.Wrap});
                var line=new StackPanel{Orientation=Orientation.Horizontal};entry.Children.Add(line);
                var yen=Field(line,"確認済み引継円貨取得費",F(old?.YenCost));
                var fx=jpy?yen:Field(line,"確認済み引継外貨取得費",F(old?.ForeignCost));
                var evidence=Field(entry,"取得費・同一所有者の根拠資料",old?.BasisEvidence??"");evidence.Width=400;
                foreach(var field in new[]{yen,fx,evidence}.Distinct())field.TextChanged+=(_,_)=>confirm.IsChecked=false;
                var remove=new Button{Content="この組合せを解除",HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(6)};
                entry.Children.Add(remove);entries.Children.Add(entry);
                groupFields.Add((outs,ins,day,fx,yen,evidence,entry));
                remove.Click+=(_,_)=>{groupFields.RemoveAll(x=>x.Panel==entry);entries.Children.Remove(entry);Refresh();};
                Refresh();
            }
            add.Click+=(_,_)=>{
                try
                {
                    var outs=outGrid.SelectedItems.Cast<TransferReviewRow>().ToArray();var ins=inGrid.SelectedItems.Cast<TransferReviewRow>().ToArray();
                    if(outs.Length==0||ins.Length==0||outs[0].Settlement is not DateOnly day||
                        outs.Any(x=>x.Account!=outs[0].Account)||ins.Any(x=>x.Account!=ins[0].Account)||outs[0].Account==ins[0].Account||
                        outs.Concat(ins).Any(x=>x.Settlement!=day||x.Trade.Currency!=outs[0].Trade.Currency||x.Quantity is null or <=0)||
                        outs.Sum(x=>x.Quantity)!=ins.Sum(x=>x.Quantity))
                        throw new System.IO.InvalidDataException("同じ受渡日・通貨・反対口座で、出入庫合計数量が一致する明細を選択してください。");
                    AddGroup(outs.Select(x=>x.Row).Order().ToArray(),ins.Select(x=>x.Row).Order().ToArray(),day);
                }
                catch(Exception ex) when(ex is System.IO.InvalidDataException or OverflowException){groupStatus.Text=ex.Message;}
            };
            foreach(var old in previousGroups!)AddGroup(old.OutRows,old.InRows,old.Date,old);
            Refresh();
        }
        foreach(var field in new[]{g.Q,g.Y,g.Fx,s.Q,s.Y,s.Fx}.Concat(inputs.SelectMany(x=>new[]{x.Yen,x.Fx,x.Evidence})).Concat(externalFields.SelectMany(x=>new[]{x.Yen,x.Fx,x.Basis,x.Other})).Distinct())
            field.TextChanged+=(_,_)=>confirm.IsChecked=false;
        var eligible=rows.Where(t=>t.Kind is not ("お預り" or "お引出し")&&t.Currency!="JPY"&&t.YenAmount==null).ToArray();
        var editors=new StackPanel();
        var rateFields=eligible.Select(t=>{
            var old=previousOverrides?.SingleOrDefault(x=>x.Row==t.Row);
            editors.Children.Add(new TextBlock{Text="原本 "+t.Row+"行 / "+t.TradeDate+" / "+t.Kind+" / "+t.Currency,FontWeight=FontWeights.Bold,Margin=new Thickness(0,6,0,0)});
            var line=new StackPanel{Orientation=Orientation.Horizontal};editors.Children.Add(line);
            var type=new ComboBox{ItemsSource=new[]{"自動","TTS","TTB","TTM"},Width=95,Margin=new Thickness(0,4,8,4),SelectedItem=old==null?"自動":old.Type.ToString()};
            line.Children.Add(type);
            var rate=Field(line,"指定レート（任意）",F(old?.Specified));
            var evidence=Field(editors,"指定根拠資料",old?.Evidence??"");
            evidence.Width=400;
            void Changed()
            {
                rate.IsEnabled=evidence.IsEnabled=type.SelectedIndex>0;
                confirm.IsChecked=false;
            }
            type.SelectionChanged+=(_,_)=>Changed();
            rate.TextChanged+=(_,_)=>confirm.IsChecked=false;
            evidence.TextChanged+=(_,_)=>confirm.IsChecked=false;
            Changed();
            return (Row:t.Row,Type:type,Rate:rate,Evidence:evidence);
        }).ToArray();
        if(rateFields.Length>0)
        {
            var expander=new Expander{Header="個別為替指定（TTM・TTS・TTB・指定レート）",Content=editors,IsExpanded=previousOverrides?.Count>0};
            panel.Children.Add(expander);
            panel.Children.Add(new TextBlock{Text="初期設定は買付TTS・売却TTBです。個別指定には根拠資料が必要です。指定レートを入力した明細は年次為替不要です。",TextWrapping=TextWrapping.Wrap});
        }
        InternalRateOverride[] Choices()=>rateFields.Where(x=>x.Type.SelectedIndex>0).Select(x=>new InternalRateOverride(x.Row,
            Enum.Parse<FxType>((string)x.Type.SelectedItem),string.IsNullOrWhiteSpace(x.Rate.Text)?null:Num(x.Rate),x.Evidence.Text.Trim())).ToArray();
        int[] years=[];
        string? yearsIssue=null;
        try{years=InternalHistory.RequiredYears(p,code);}
        catch(System.IO.InvalidDataException ex){yearsIssue=ex.Message;error.Text=yearsIssue;}
        var quotes=previousQuotes?.ToArray()??Array.Empty<FxQuote>();
        bool loaded=years.All(y=>quotes.Any(q=>q.Date.Year==y))&&yearsIssue==null;
        var rateStatus=new TextBlock{Text=yearsIssue??(years.Length==0?"年次為替の取得は不要です。":loaded?"取得済み年次為替を保持しています。":"必要な年次為替："+string.Join("、",years)),TextWrapping=TextWrapping.Wrap};
        panel.Children.Add(rateStatus);
        if(eligible.Length>0)
        {
            var tools=new StackPanel{Orientation=Orientation.Horizontal};
            var acquire=new Button{Content="公表為替を自動取得",Padding=new Thickness(8),Margin=new Thickness(0,4,8,4)};
            var local=new Button{Content="年次為替ファイルを読込",Padding=new Thickness(8),Margin=new Thickness(0,4,8,4)};
            var cancel=new Button{Content="中止",Padding=new Thickness(8),IsEnabled=false};
            tools.Children.Add(acquire);tools.Children.Add(local);tools.Children.Add(cancel);panel.Children.Add(tools);
            System.Threading.CancellationTokenSource? active=null;
            cancel.Click+=(_,_)=>{active?.Cancel();cancel.IsEnabled=false;};
            async Task Load(string? folder)
            {
                int[] requested;
                try{requested=InternalHistory.RequiredYears(p,code,Choices());}
                catch(System.IO.InvalidDataException ex){rateStatus.Text=ex.Message;return;}
                if(requested.Length==0){rateStatus.Text="全明細の公表為替取得は不要です。";return;}
                quotes=[];confirm.IsChecked=false;editors.IsEnabled=false;
                acquire.IsEnabled=false;local.IsEnabled=false;actions.IsEnabled=false;
                using var stop=new System.Threading.CancellationTokenSource();
                active=stop;cancel.IsEnabled=true;rateStatus.Text="年次公表為替を確認しています。";
                try
                {
                    using var client=new System.Net.Http.HttpClient{Timeout=TimeSpan.FromSeconds(30)};
                    var result=await Task.Run(()=>FxYearAcquisition.Load(requested,new Dictionary<int,IReadOnlyList<FxQuote>>(),
                        (year,token)=>folder==null?MurcAnnual.FetchAsync(client,year,token).GetAwaiter().GetResult():MurcAnnual.ReadFile(folder,year),stop.Token,folder==null));
                    if(!stop.IsCancellationRequested&&requested.All(result.ContainsKey))
                    {
                        quotes=result.Values.SelectMany(x=>x).ToArray();
                        rateStatus.Text="必要年の公表為替を取得しました。買付・再投資TTS、売却TTBを適用します。原本円貨額は優先します。";
                    }
                    else rateStatus.Text="未取得・中止の年があります。再取得または年次ファイルを読み込んでください。旧データは補完しません。";
                }
                catch(Exception){rateStatus.Text="為替を取得できませんでした。";}
                finally{active=null;cancel.IsEnabled=false;acquire.IsEnabled=true;local.IsEnabled=true;actions.IsEnabled=true;editors.IsEnabled=true;}
            }
            acquire.Click+=async (_,_)=>await Load(null);
            local.Click+=async (_,_)=>{
                var folder=new OpenFolderDialog{Title="公表元から取得した murc_年.xls のフォルダを選択"};
                if(folder.ShowDialog(this)!=true)return;
                if(MessageBox.Show(this,"MURCから取得した未編集の公表ファイルですか？真正性はソフトだけでは確認できません。","年次為替の確認",MessageBoxButton.YesNo,MessageBoxImage.Question)!=MessageBoxResult.Yes)return;
                await Load(folder.FolderName);
            };
        }
        if(!corporateMode)AddTransferSheetTools(panel,p,code,()=>inputs.Select(x=>new TransferSheetField(new("内部",[x.Pair.OutRow],[x.Pair.InRow],x.Pair.Settlement??throw new System.IO.InvalidDataException("移管日不明")),x.Fx,x.Yen,x.Evidence,null))
            .Concat(groupFields.Select(x=>new TransferSheetField(new("手動",x.Out,x.In,x.Day),x.Fx,x.Yen,x.Evidence,null)))
            .Concat(externalFields.Select(x=>new TransferSheetField(new("外部",x.Leg.Kind=="お引出し"?[x.Leg.Row]:[],x.Leg.Kind=="お預り"?[x.Leg.Row]:[],x.Leg.Settlement??throw new System.IO.InvalidDataException("移管日不明")),x.Fx,x.Yen,x.Basis,x.Other))).ToArray(),confirm,error);
        Action(corporateMode?"確認済み株式分割・併合を参考計算する":"確認済み内部移管を参考計算する",()=>{
            try
            {
                var general=new Opening(Num(g.Q),Num(g.Fx),Num(g.Y));var specific=new Opening(Num(s.Q),Num(s.Fx),Num(s.Y));
                var bases=inputs.Select(x=>new InternalBasis(x.Pair.OutRow,x.Pair.InRow,x.Pair.Settlement??throw new System.IO.InvalidDataException("移管日不明"),Num(x.Fx),Num(x.Yen),x.Evidence.Text.Trim())).ToArray();
                var groups=groupFields.Select(x=>new InternalGroupBasis(x.Out,x.In,x.Day,Num(x.Fx),Num(x.Yen),x.Evidence.Text.Trim())).ToArray();
                var ext=externalFields.Select(x=>new ExternalBasis(x.Leg.Row,x.Leg.Settlement??throw new System.IO.InvalidDataException("移管日不明"),Num(x.Yen),x.Basis.Text.Trim(),x.Other.Text.Trim()){ForeignCost=jpy?null:Num(x.Fx)}).ToArray();
                var choices=Choices();
                var required=InternalHistory.RequiredYears(p,code,choices);
                if(required.Any(y=>!quotes.Any(q=>q.Date.Year==y)))throw new System.IO.InvalidDataException("必要年の公表為替を取得してください。");
                var corporate=corporateFields.Select(x=>new CorporateActionBasis(x.Day,x.Rows,Num(x.Numerator),Num(x.Denominator),Num(x.General),Num(x.Specific),x.Evidence.Text.Trim())).ToArray();
                var result=InternalHistory.RunWithFx(p,code,general,specific,bases,confirm.IsChecked==true,new FxTable(quotes),choices,groups,ext,corporate);
                InternalResults(result,p,code,general,specific,bases,quotes,previousCustomer,overrides:choices,groups:manual?groups:null,external:mixed?ext:null,corporate:corporateMode?corporate:null);
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or OverflowException or ArgumentException){error.Text=ex.Message;}
        },true).IsEnabled=p.CheckComplete&&(corporateMode?corporateFields.Count>0:manual?legs.Length>0:pairs.Length>0&&legs.All(x=>x.Status=="候補あり・未確定"||(mixed&&TransferReviewService.ExternalEligible(x))));
        Action("原本確認へ戻る",()=>NativeStep(p));Action("最初に戻る",Home);
    }
    void InternalResults(InternalFxResult calculation,NativePreview p,string code,Opening general,Opening specific,IReadOnlyList<InternalBasis> bases,IReadOnlyList<FxQuote> quotes,string? existingCustomer=null,string? draftCustomer=null,IReadOnlyList<InternalRateOverride>? overrides=null,IReadOnlyList<InternalGroupBasis>? groups=null,IReadOnlyList<ExternalBasis>? external=null,SpecialGeneralComparison? storedComparison=null,IReadOnlyList<CorporateActionBasis>? corporate=null)
    {
        var result=calculation.History;
        Frame(5,corporate?.Count>0?"株式分割・併合を含む参考計算結果":external?.Count>0?"内部・外部移管を含む参考計算結果":"内部移管を含む参考計算結果","申告不可 / "+result.Key.Name+" / "+result.Start+" ～ "+result.End+"。原本数量照合済み。円単価は1数量の丸め前参考値（近似含む）。顧客別保存・A4参考帳票に対応します。");
        var panel=new StackPanel();content.Content=panel;
        panel.Children.Add(YenPriorityGrid(new[]{new {Account="一般口座",result.Key.Currency,result.Result.General.Quantity,result.Result.General.ForeignCost,result.Result.General.YenCost,PerQuantityUnitText=ReferenceReports.PerQuantityYen(result.Result.General)},new {Account="特定口座",result.Key.Currency,result.Result.Specific.Quantity,result.Result.Specific.ForeignCost,result.Result.Specific.YenCost,PerQuantityUnitText=ReferenceReports.PerQuantityYen(result.Result.Specific)}},
            ("口座","Account"),("通貨","Currency"),("円貨取得費","YenCost"),("参考円単価（1数量）","PerQuantityUnitText"),("期末数量","Quantity"),("外貨取得費","ForeignCost")));
        panel.Children.Add(Grid(result.Result.Details.Select(x=>new {x.Event.Date,x.Event.Sequence,result.Key.Currency,Kind=x.Event is TransferEvent t?(t.From==Account.General?"一般 → 特定":"特定 → 一般"):x.Event is ExternalTransferEvent et?(et.Incoming?"外部入庫":"外部出庫"):x.Event is SplitEvent split?(split.Numerator>split.Denominator?"株式分割":"株式併合"):((OrdinaryEvent)x.Event).Trade.KindName,General=x.General.Quantity,GeneralCost=x.General.YenCost,GeneralUnitText=ReferenceReports.PerQuantityYen(x.General),Specific=x.Specific.Quantity,SpecificCost=x.Specific.YenCost,SpecificUnitText=ReferenceReports.PerQuantityYen(x.Specific),x.SaleCost,x.Gain,x.Event.Evidence}).ToArray(),
            ("日付","Date"),("原本行","Sequence"),("区分","Kind"),("通貨","Currency"),("一般数量","General"),("一般簿価（円）","GeneralCost"),("一般参考円単価（1数量）","GeneralUnitText"),("特定数量","Specific"),("特定簿価（円）","SpecificCost"),("特定参考円単価（1数量）","SpecificUnitText"),("売却取得費","SaleCost"),("参考損益","Gain"),("根拠","Evidence")));
        if(calculation.Rates.Count>0)
        {
            panel.Children.Add(new TextBlock{Text="適用為替・円貨額の根拠（参考計算）",FontWeight=FontWeights.Bold,Margin=new Thickness(0,12,0,0)});
            panel.Children.Add(Grid(calculation.Rates,("原本行","Trade.Row"),("約定日","Trade.Date"),("通貨","Trade.Currency"),("区分","Type"),("レート","Rate"),("円貨額","Yen"),("出典","Source")));
        }
        var customer=new TextBox{Text=draftCustomer??existingCustomer??"",MaxLength=80,IsReadOnly=existingCustomer!=null,Width=240,HorizontalAlignment=HorizontalAlignment.Left};
        panel.Children.Add(new TextBlock{Text="顧客識別コード（ローカル保存・暗号化なし）",Margin=new Thickness(0,12,0,0)});
        panel.Children.Add(customer);
        var status=new TextBlock{TextWrapping=TextWrapping.Wrap};panel.Children.Add(status);
        if(storedComparison!=null)panel.Children.Add(new TextBlock{Text="保存済み一般口座比較単価（"+storedComparison.Rule.Quote+"数量単位）："+ReferenceReports.N(storedComparison.ClosingUnit)+" 円 / 参考値",TextWrapping=TextWrapping.Wrap});
        InternalSnapshot Capture(string name)
        {
            var snapshot=InternalSnapshot.Capture(name,p,code,general,specific,bases,quotes,true,overrides,groups,external,corporate);
            return storedComparison==null?snapshot:snapshot.WithGeneralComparison(storedComparison.Rule);
        }
        Action("顧客別に保存する",async ()=>{
            actions.IsEnabled=false;
            try
            {
                var name=WorkSnapshot.Customer(customer.Text);
                var saved=await Task.Run(()=>workStore.SaveInternal(Capture(name)));
                customer.Text=saved.CustomerCode;customer.IsReadOnly=true;status.Text="新しい内部移管履歴を保存しました。";
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or UnauthorizedAccessException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="保存できませんでした。顧客コード・保存先・入力を確認してください。";}
            finally{actions.IsEnabled=true;}
        },true);
        Action("A4まとめ表・明細／Excel",()=>{
            try
            {
                var draft=WorkSnapshot.Customer(customer.Text);
                var snapshot=Capture(draft);
                ReportPreview(ReferenceReports.BuildInternal(snapshot),()=>InternalResults(calculation,p,code,general,specific,bases,quotes,customer.IsReadOnly?draft:existingCustomer,draft,overrides,groups,external,storedComparison,corporate));
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or OverflowException or ArgumentException){status.Text=ex.Message;}
        });
        Action("一般口座の取得単価を比較する",()=>{
            try
            {
                var draft=WorkSnapshot.Customer(customer.Text);
                var snapshot=Capture(draft);
                SpecialBasisScreen(result.Key,rule=>SpecialGeneralBasis.Calculate(snapshot,rule),rule=>ReferenceReports.BuildSpecialGeneral(snapshot,rule),
                    ()=>InternalResults(calculation,p,code,general,specific,bases,quotes,customer.IsReadOnly?draft:existingCustomer,draft,overrides,groups,external,storedComparison,corporate),
                    async rule=>{var compared=snapshot.WithGeneralComparison(rule);await Task.Run(()=>workStore.SaveInternal(compared));storedComparison=compared.GeneralComparison;customer.IsReadOnly=true;},
                    storedComparison?.Rule);
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or ArgumentException or OverflowException){status.Text=ex.Message;}
        });
        Action("確認入力へ戻る",()=>InternalInput(p,code,general,specific,bases,quotes,customer.IsReadOnly?customer.Text:existingCustomer,overrides,groups,external,corporate));
        Action("最初に戻る",Home);
    }

    void SpecialBasisScreen(SecurityKey key,Func<BasisRule,SpecialGeneralComparison> calculate,Func<BasisRule,ReportBook> report,Action back,Func<BasisRule,Task> save,BasisRule? initial=null)
    {
        Frame(5,"一般口座の取得単価比較",key.Name+" / "+key.Currency+"。移管簿価を確認済み金額で引き継ぎ、既存VBAの商品別規則による一般口座のみの参考値を計算します。税務上の規則確定・申告用ではありません。");
        var panel=new StackPanel();content.Content=panel;
        var profiles=key.Currency=="JPY"?new[]{BasisProfile.GeneralShares,BasisProfile.GeneralFund10000}:new[]{BasisProfile.GeneralMmf};
        var profile=new ComboBox{ItemsSource=profiles.Select(ReferenceReports.ProfileLabel).ToArray(),SelectedIndex=-1};
        var quote=new ComboBox{ItemsSource=new[]{1,100,10000},SelectedIndex=-1};
        var digits=new ComboBox{ItemsSource=new[]{0,1,2,3,4},SelectedIndex=-1};
        var yenModes=Enum.GetValues<YenRounding>();
        var rounding=new ComboBox{ItemsSource=yenModes.Select(m=>new BasisRule(BasisProfile.GeneralMmf,1,0){ConversionRounding=m}.ConversionLabel).ToArray(),SelectedIndex=0};
        foreach(var (label,box) in new[]{("商品別規則",profile),("取得単価の基準数量",quote),("取得単価の小数桁",digits),("外貨換算額の端数処理",rounding)})
        {panel.Children.Add(new TextBlock{Text=label,Margin=new Thickness(0,8,0,2)});panel.Children.Add(box);}
        var strict=new CheckBox{Content="既存VBAの円貨入力条件も適用する",Margin=new Thickness(0,8,0,0)};
        var confirm=new CheckBox{Content=new TextBlock{Text="商品・口数単位・丸め規則・移管取得費の根拠を確認しました",TextWrapping=TextWrapping.Wrap},Margin=new Thickness(0,8,0,0)};
        panel.Children.Add(strict);panel.Children.Add(confirm);
        var error=new TextBlock{Foreground=Brushes.DarkRed,TextWrapping=TextWrapping.Wrap};panel.Children.Add(error);
        var output=new StackPanel();panel.Children.Add(output);
        BasisRule? selectedRule=null;BasisRule? savedRule=initial;
        var saveComparison=Action("一般口座の商品別比較を顧客別保存",async ()=>{
            if(selectedRule==null||confirm.IsChecked!=true)return;
            actions.IsEnabled=false;panel.IsEnabled=false;
            try{await save(selectedRule);savedRule=selectedRule;error.Text="商品別比較を新しい顧客別履歴に保存しました。";}
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or UnauthorizedAccessException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){error.Text="比較結果を保存できませんでした。";}
            finally{actions.IsEnabled=true;panel.IsEnabled=true;}
        });saveComparison.IsEnabled=false;
        var print=Action("一般口座比較帳票・Excel",()=>{
            if(selectedRule==null)return;
            try{ReportPreview(report(selectedRule),()=>SpecialBasisScreen(key,calculate,report,back,save,savedRule??selectedRule));}
            catch(Exception ex) when(ex is System.IO.InvalidDataException or ArgumentException or OverflowException){error.Text=ex.Message;}
        });print.IsEnabled=false;
        void Reset(){selectedRule=null;output.Children.Clear();print.IsEnabled=false;saveComparison.IsEnabled=false;confirm.IsChecked=false;error.Text="";}
        profile.SelectionChanged+=(_,_)=>{
            if(profile.SelectedIndex<0)return;
            var chosen=profiles[profile.SelectedIndex];bool flexible=chosen==BasisProfile.GeneralMmf;
            quote.IsEnabled=digits.IsEnabled=flexible;
            quote.SelectedItem=flexible?null:(object)(chosen==BasisProfile.GeneralFund10000?10000:1);
            digits.SelectedItem=flexible?null:(object)0;Reset();
        };
        quote.SelectionChanged+=(_,_)=>Reset();digits.SelectionChanged+=(_,_)=>Reset();rounding.SelectionChanged+=(_,_)=>Reset();
        strict.Checked+=(_,_)=>{if(key.Currency!="JPY")rounding.SelectedIndex=Array.IndexOf(yenModes,YenRounding.NearestAwayFromZero);Reset();};
        strict.Unchecked+=(_,_)=>Reset();
        confirm.Unchecked+=(_,_)=>{selectedRule=null;output.Children.Clear();print.IsEnabled=false;saveComparison.IsEnabled=false;};
        Action("一般口座の商品別比較を計算する",()=>{
            selectedRule=null;output.Children.Clear();print.IsEnabled=false;saveComparison.IsEnabled=false;error.Text="";
            try
            {
                if(confirm.IsChecked!=true||profile.SelectedIndex<0||quote.SelectedItem is not int q||digits.SelectedItem is not int d||rounding.SelectedIndex<0)
                    throw new System.IO.InvalidDataException("商品・基準数量・小数桁・端数処理を確認してください。");
                var rule=new BasisRule(profiles[profile.SelectedIndex],q,d){RequireVbaEvidence=strict.IsChecked==true,ConversionRounding=yenModes[rounding.SelectedIndex]};
                var result=calculate(rule);
                output.Children.Add(new TextBlock{Text="一般口座の期末円貨取得単価（"+q+"数量単位）："+ReferenceReports.N(result.ClosingUnit)+" 円",FontWeight=FontWeights.Bold,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,12,0,8)});
                output.Children.Add(Grid(result.Checkpoints,("原本基準日","AsOf"),("数量","Quantity"),("円貨取得費","YenCost"),("円貨取得単価","Unit"),("期間売却取得費","SaleCost"),("期間損益","Gain")));
                output.Children.Add(Grid(result.Rows,("取引日","Date"),("受渡日","Receipt"),("原本行","Sequence"),("区分","Kind"),("一般数量","Quantity"),("円貨取得費","YenCost"),("円貨取得単価","Unit"),("売却取得費","SaleCost"),("損益","Gain")));
                selectedRule=rule;print.IsEnabled=true;saveComparison.IsEnabled=true;
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or ArgumentException or OverflowException){error.Text=ex.Message;}
        },true);
        if(initial!=null)
        {
            profile.SelectedIndex=Array.IndexOf(profiles,initial.Profile);quote.SelectedItem=initial.Quote;digits.SelectedItem=initial.Decimals;
            strict.IsChecked=initial.RequireVbaEvidence;rounding.SelectedIndex=Array.IndexOf(yenModes,initial.ConversionRounding);
            error.Text="保存済みまたは直前の比較条件を復元しました。再計算には確認が必要です。";
        }
        Action("計算結果へ戻る",back);
    }

    void ExternalInput(NativePreview p,string code,ExternalSnapshot? previous=null)
    {
        var s=p.Securities.Single(x=>x.Code==code);
        var rows=p.Rows.Where(t=>t.Code==code).ToArray();
        bool jpy=rows.All(t=>t.Currency=="JPY");
        Frame(4,"外部入出庫の取得費を確認する",s.Name+" ["+code+"] / "+string.Join(" / ",rows.Select(t=>t.Currency).Distinct())+"。同一所有者間の外部移管であること、取得費引継ぎの適否、金額・日付・順序を原本で確認してください。片側の記録だけでは外部移管と確定できません。相続・贈与・内部移管・取得費変更は対象外です。");
        var panel=new StackPanel();content.Content=panel;
        var legs=TransferReviewService.Assess(p).Legs.Where(x=>x.Code==code).ToArray();
        panel.Children.Add(Grid(legs,("行","Row"),("受渡日","Settlement"),("区分","Kind"),("口座","Account"),("数量","Quantity"),("判定","Status"),("出典","Source"),("頁","Page")));
        TextBox Field(string label,string value="")
        {
            panel.Children.Add(new TextBlock{Text=label,Margin=new Thickness(0,8,0,2),TextWrapping=TextWrapping.Wrap});
            var box=new TextBox{Text=value,MaxLength=500};panel.Children.Add(box);return box;
        }
        string F(decimal? n)=>n?.ToString(System.Globalization.CultureInfo.InvariantCulture)??"";
        decimal Number(TextBox b)=>AcceptancePresentation.TryParseUiDecimal(b.Text,out var n)?n:throw new System.IO.InvalidDataException("数値を入力してください。");
        panel.Children.Add(new TextBlock{Text="原本期首合計数量："+s.Opening,FontWeight=FontWeights.Bold,Margin=new Thickness(0,12,0,0)});
        var gq=Field("一般口座 期首数量",previous==null?"":F(previous.General.Quantity));
        var gy=Field("一般口座 期首円貨取得費",previous==null?"":F(previous.General.YenCost));
        var gf=jpy?gy:Field("一般口座 期首外貨取得費",F(previous?.General.ForeignCost));
        var sq=Field("特定口座 期首数量",previous==null?"":F(previous.Specific.Quantity));
        var sy=Field("特定口座 期首円貨取得費",previous==null?"":F(previous.Specific.YenCost));
        var sf=jpy?sy:Field("特定口座 期首外貨取得費",F(previous?.Specific.ForeignCost));
        var fields=legs.Select(l=>{
            var old=previous?.Bases.SingleOrDefault(x=>x.Row==l.Row);
            panel.Children.Add(new TextBlock{Text=l.Row+"行 "+l.Kind+" "+l.Settlement+" "+l.Account+" "+l.Quantity,FontWeight=FontWeights.Bold,Margin=new Thickness(0,16,0,0)});
            var cost=Field("確認済み引継取得費（円）",F(old?.YenCost));
            var foreign=jpy?cost:Field("確認済み引継取得費（外貨）",F(old?.ForeignCost));
            return (Leg:l,Cost:cost,Foreign:foreign,Basis:Field("取得費根拠資料（資料名・頁など）",old?.BasisEvidence??""),Other:Field("相手側保管先・同一所有者の確認資料",old?.CounterpartyEvidence??""));
        }).ToArray();
        var customer=Field("顧客識別コード",previous?.CustomerCode??"");customer.MaxLength=80;customer.IsReadOnly=previous!=null;
        var confirm=new CheckBox{Content=new TextBlock{Text="全明細の金額・手数料・日付・同日順序、同一所有者間で取得費を引き継ぐ外部移管であることを資料で確認しました",TextWrapping=TextWrapping.Wrap},Margin=new Thickness(0,12,0,0)};
        panel.Children.Add(confirm);
        var error=new TextBlock{Foreground=Brushes.DarkRed,TextWrapping=TextWrapping.Wrap};panel.Children.Add(error);
        foreach(var box in new[]{gq,gy,gf,sq,sy,sf,customer}.Concat(fields.SelectMany(x=>new[]{x.Cost,x.Foreign,x.Basis,x.Other})).Distinct())
            box.TextChanged+=(_,_)=>confirm.IsChecked=false;
        var eligible=rows.Where(t=>t.Kind is not ("お預り" or "お引出し")&&t.Currency!="JPY"&&t.YenAmount==null).ToArray();
        var editors=new StackPanel();
        var rateFields=eligible.Select(t=>{
            var old=previous?.Overrides.SingleOrDefault(x=>x.Row==t.Row);
            editors.Children.Add(new TextBlock{Text="原本 "+t.Row+"行 / "+t.TradeDate+" / "+t.Kind+" / "+t.Currency,FontWeight=FontWeights.Bold,Margin=new Thickness(0,8,0,0)});
            var type=new ComboBox{ItemsSource=new[]{"自動","TTS","TTB","TTM"},Width=95,HorizontalAlignment=HorizontalAlignment.Left,SelectedItem=old==null?"自動":old.Type.ToString()};
            editors.Children.Add(type);
            editors.Children.Add(new TextBlock{Text="指定レート（任意）"});
            var rate=new TextBox{Text=F(old?.Specified),MaxLength=40};editors.Children.Add(rate);
            editors.Children.Add(new TextBlock{Text="指定根拠資料"});
            var evidence=new TextBox{Text=old?.Evidence??"",MaxLength=500};editors.Children.Add(evidence);
            void Changed(){rate.IsEnabled=evidence.IsEnabled=type.SelectedIndex>0;confirm.IsChecked=false;}
            type.SelectionChanged+=(_,_)=>Changed();
            rate.TextChanged+=(_,_)=>confirm.IsChecked=false;evidence.TextChanged+=(_,_)=>confirm.IsChecked=false;
            Changed();
            return (Row:t.Row,Type:type,Rate:rate,Evidence:evidence);
        }).ToArray();
        if(rateFields.Length>0)
            panel.Children.Add(new Expander{Header="個別為替指定（通常売買のみ）",Content=editors,IsExpanded=previous?.Overrides.Length>0});
        ExternalRateOverride[] Choices()=>rateFields.Where(x=>x.Type.SelectedIndex>0).Select(x=>new ExternalRateOverride(x.Row,
            Enum.Parse<FxType>((string)x.Type.SelectedItem),string.IsNullOrWhiteSpace(x.Rate.Text)?null:Number(x.Rate),x.Evidence.Text.Trim())).ToArray();
        var quotes=previous?.Quotes.ToArray()??Array.Empty<FxQuote>();
        int[] years=[];string? issue=null;
        try{years=ExternalHistory.RequiredYears(p,code);}
        catch(System.IO.InvalidDataException ex){issue=ex.Message;error.Text=issue;}
        if(!jpy)
        {
            var rateStatus=new TextBlock{Text=issue??(years.Length==0?"年次公表為替は不要です。原本円貨額を優先します。":"必要年："+string.Join("、",years)),TextWrapping=TextWrapping.Wrap};
            panel.Children.Add(rateStatus);
            if(years.Length>0)
            {
                var tools=new StackPanel{Orientation=Orientation.Horizontal};panel.Children.Add(tools);
                var acquire=new Button{Content="公表為替を自動取得",Padding=new Thickness(8),Margin=new Thickness(0,4,8,4)};
                var local=new Button{Content="年次為替ファイルを読込",Padding=new Thickness(8),Margin=new Thickness(0,4,8,4)};
                var cancel=new Button{Content="中止",Padding=new Thickness(8),IsEnabled=false};
                tools.Children.Add(acquire);tools.Children.Add(local);tools.Children.Add(cancel);
                System.Threading.CancellationTokenSource? active=null;
                cancel.Click+=(_,_)=>{active?.Cancel();cancel.IsEnabled=false;};
                async Task Load(string? folder)
                {
                    int[] requested;
                    try{requested=ExternalHistory.RequiredYears(p,code,Choices());}
                    catch(System.IO.InvalidDataException ex){rateStatus.Text=ex.Message;return;}
                    if(requested.Length==0){rateStatus.Text="指定レート・原本円貨額により公表為替取得は不要です。";return;}
                    quotes=[];confirm.IsChecked=false;editors.IsEnabled=false;
                    actions.IsEnabled=false;acquire.IsEnabled=false;local.IsEnabled=false;
                    using var stop=new System.Threading.CancellationTokenSource();active=stop;cancel.IsEnabled=true;
                    rateStatus.Text="年次公表為替を確認しています。";
                    try
                    {
                        using var client=new System.Net.Http.HttpClient{Timeout=TimeSpan.FromSeconds(30)};
                        var found=await Task.Run(()=>FxYearAcquisition.Load(requested,new Dictionary<int,IReadOnlyList<FxQuote>>(),
                            (year,token)=>folder==null?MurcAnnual.FetchAsync(client,year,token).GetAwaiter().GetResult():MurcAnnual.ReadFile(folder,year),stop.Token,folder==null));
                        if(!stop.IsCancellationRequested&&requested.All(found.ContainsKey))
                        {quotes=found.Values.SelectMany(x=>x).ToArray();rateStatus.Text="公表為替を取得しました。通常売買のみ換算します。";}
                        else rateStatus.Text="未取得・中止の年があります。再取得してください。";
                    }
                    catch(Exception){rateStatus.Text="為替を取得できませんでした。";}
                    finally{active=null;cancel.IsEnabled=false;acquire.IsEnabled=true;local.IsEnabled=true;actions.IsEnabled=true;editors.IsEnabled=true;}
                }
                acquire.Click+=async (_,_)=>await Load(null);
                local.Click+=async (_,_)=>{
                    var folder=new OpenFolderDialog{Title="公表元から取得した murc_年.xls のフォルダを選択"};
                    if(folder.ShowDialog(this)!=true)return;
                    if(MessageBox.Show(this,"MURCの未編集公表ファイルですか？真正性はソフトだけでは確認できません。","年次為替の確認",MessageBoxButton.YesNo,MessageBoxImage.Question)!=MessageBoxResult.Yes)return;
                    await Load(folder.FolderName);
                };
            }
        }
        AddTransferSheetTools(panel,p,code,()=>fields.Select(x=>new TransferSheetField(new("外部",x.Leg.Kind=="お引出し"?[x.Leg.Row]:[],x.Leg.Kind=="お預り"?[x.Leg.Row]:[],x.Leg.Settlement??throw new System.IO.InvalidDataException("移管日不明")),x.Foreign,x.Cost,x.Basis,x.Other)).ToArray(),confirm,error);
        Action("確認済みデータで参考計算する",()=>{
            try
            {
                var general=new Opening(Number(gq),Number(gf),Number(gy));var specific=new Opening(Number(sq),Number(sf),Number(sy));
                var bases=fields.Select(x=>new ExternalBasis(x.Leg.Row,x.Leg.Settlement??throw new System.IO.InvalidDataException("受渡日不明"),Number(x.Cost),x.Basis.Text.Trim(),x.Other.Text.Trim()){ForeignCost=jpy?null:Number(x.Foreign)}).ToArray();
                var choices=Choices();
                _=ExternalHistory.RequiredYears(p,code,choices);
                var snapshot=jpy&&(previous==null||previous.Version==1)
                    ?ExternalSnapshot.Capture(customer.Text,p,code,general,specific,bases,confirm.IsChecked==true)
                    :ExternalSnapshot.CaptureWithFx(customer.Text,p,code,general,specific,bases,quotes,confirm.IsChecked==true,choices);
                ExternalResults(snapshot);
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or OverflowException or ArgumentException){error.Text=ex.Message;}
        },true).IsEnabled=p.CheckComplete&&p.CheckIssues.Count==0&&legs.Length>0&&legs.All(TransferReviewService.ExternalEligible);
        Action("原本確認へ戻る",()=>NativeStep(p));Action("最初に戻る",Home);
    }

    void ExternalResults(ExternalSnapshot snapshot,Guid? restoredId=null)
    {
        var result=snapshot.Replay();
        Frame(5,"外部入出庫を含む参考計算結果","申告不可 / 顧客："+snapshot.CustomerCode+" / "+result.Key.Name+" / "+result.Start+" ～ "+result.End+"。原本期末数量照合済み。円単価は1数量の丸め前参考値（近似含む）。税務上の取得費引継ぎは利用者確認に基づきます。");
        var panel=new StackPanel();content.Content=panel;
        panel.Children.Add(YenPriorityGrid(new[]{new {Account="一般口座",result.Key.Currency,result.Result.General.Quantity,result.Result.General.ForeignCost,result.Result.General.YenCost,PerQuantityUnitText=ReferenceReports.PerQuantityYen(result.Result.General)},new {Account="特定口座",result.Key.Currency,result.Result.Specific.Quantity,result.Result.Specific.ForeignCost,result.Result.Specific.YenCost,PerQuantityUnitText=ReferenceReports.PerQuantityYen(result.Result.Specific)}},
            ("口座","Account"),("通貨","Currency"),("円貨取得費","YenCost"),("参考円単価（1数量）","PerQuantityUnitText"),("期末数量","Quantity"),("外貨取得費","ForeignCost")));
        panel.Children.Add(Grid(result.Result.Details.Select(x=>new {x.Event.Date,x.Event.Sequence,result.Key.Currency,Kind=x.Event is ExternalTransferEvent e?(e.Incoming?"外部入庫":"外部出庫"):((OrdinaryEvent)x.Event).Trade.KindName,General=x.General.Quantity,GeneralCost=x.General.YenCost,GeneralUnitText=ReferenceReports.PerQuantityYen(x.General),Specific=x.Specific.Quantity,SpecificCost=x.Specific.YenCost,SpecificUnitText=ReferenceReports.PerQuantityYen(x.Specific),x.SaleCost,x.Gain,x.Event.Evidence}).ToArray(),
            ("日付","Date"),("原本行","Sequence"),("区分","Kind"),("通貨","Currency"),("一般数量","General"),("一般簿価（円）","GeneralCost"),("一般参考円単価（1数量）","GeneralUnitText"),("特定数量","Specific"),("特定簿価（円）","SpecificCost"),("特定参考円単価（1数量）","SpecificUnitText"),("売却取得費","SaleCost"),("参考損益","Gain"),("根拠","Evidence")));
        if(snapshot.Rates.Length>0)
            panel.Children.Add(Grid(snapshot.Rates,("原本行","Trade.Row"),("約定日","Trade.Date"),("通貨","Trade.Currency"),("区分","Type"),("レート","Rate"),("円貨額","Yen"),("出典","Source")));
        var status=new TextBlock{Text="ローカル保存（暗号化なし）。新しい履歴として保存します。",TextWrapping=TextWrapping.Wrap};panel.Children.Add(status);
        Guid? externalId=restoredId;
        var verifyExternal=Action("保存済み計算の検証",()=>{if(externalId is Guid id)SavedAcceptance(id,snapshot.CustomerCode,true,()=>ExternalResults(snapshot,externalId));});verifyExternal.IsEnabled=externalId!=null;
        Action("顧客別に保存する",async ()=>{
            actions.IsEnabled=false;
            try{var saved=await Task.Run(()=>workStore.SaveExternal(snapshot));status.Text="保存しました："+saved.CustomerCode+" / "+saved.Id;externalId=saved.Id;verifyExternal.IsEnabled=true;}
            catch(Exception ex) when(ex is System.IO.IOException or System.IO.InvalidDataException or UnauthorizedAccessException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException){status.Text="保存できませんでした。保存先・入力内容を確認してください。";}
            finally{actions.IsEnabled=true;}
        },true);
        Action("A4まとめ表・明細／Excel",()=>{try{ReportPreview(ReferenceReports.BuildExternal(snapshot),()=>ExternalResults(snapshot,externalId));}catch(System.IO.InvalidDataException ex){status.Text=ex.Message;}});
        Action("一般口座の取得単価を比較する",()=>SpecialBasisScreen(result.Key,rule=>SpecialGeneralBasis.Calculate(snapshot,rule),
            rule=>ReferenceReports.BuildSpecialGeneral(snapshot,rule),()=>ExternalResults(snapshot,externalId),
            async rule=>{var compared=snapshot.WithGeneralComparison(rule);var saved=await Task.Run(()=>workStore.SaveExternal(compared));snapshot=compared;externalId=saved.Id;},
            snapshot.GeneralComparison?.Rule));
        Action("確認入力へ戻る",()=>ExternalInput(snapshot.Preview,snapshot.Code,snapshot));Action("最初に戻る",Home);
    }

    void NativeCandidates(NativePreview p)
    {
        var candidates=NativeCalculation.Assess(p);
        Frame(2,"参考計算する銘柄を選ぶ",$"全 {candidates.Count} 銘柄のうち候補 {candidates.Count(c=>c.Eligible)} 銘柄。税務分類・手数料は原本で確認が必要です。");
        var panel=new StackPanel();
        panel.Children.Add(Grid(candidates,("コード","Code"),("銘柄","Name"),("取引件数","Count"),("判定","Status")));
        var selected=candidates.Where(c=>c.Eligible).Select(c=>(c.Code,Box:new CheckBox{Content=c.Name+" ["+c.Code+"]",IsChecked=true,Margin=new Thickness(0,4,0,4)})).ToArray();
        foreach(var item in selected)panel.Children.Add(item.Box);
        var confirmation=new CheckBox{Content="全選択銘柄の数量単位、実際の支払・受取金額、手数料の反映状況を原本で確認しました",Margin=new Thickness(0,12,0,0)};
        panel.Children.Add(confirmation);
        var error=new TextBlock{Foreground=Brushes.DarkRed,TextWrapping=TextWrapping.Wrap};panel.Children.Add(error);content.Content=panel;
        Action("選択銘柄の参考計算へ",()=>{
            try
            {
                preview=NativeCalculation.Prepare(p,selected.Where(x=>x.Box.IsChecked==true).Select(x=>x.Code),confirmation.IsChecked==true);
                selection=null;openings.Clear();openingEvidence=[];fxOverrides.Clear();savedQuotes=[];currentFx=null;fxNotice="";customerCode="";savedWorkId=null;savedWork=null;continuationParent=null;basisCarry=[];
                ScopeStep();
            }
            catch(System.IO.InvalidDataException ex){error.Text=ex.Message;}
        },true).IsEnabled=selected.Length>0;
        Action("全銘柄の確認に戻る",()=>NativeStep(p));
    }

    DataGrid Grid(object items, params (string Header,string Property)[] columns)
        => GridWithDisplay(items,false,columns);

    // Only computed account summaries / carry review opt into this style.
    // Original statement fields, amounts and editable evidence are unchanged.
    DataGrid YenPriorityGrid(object items, params (string Header,string Property)[] columns)
        => GridWithDisplay(items,true,columns);

    DataGrid GridWithDisplay(object items,bool yenPriority,(string Header,string Property)[] columns)
    {
        var grid=new DataGrid { AutoGenerateColumns=false, IsReadOnly=true, CanUserAddRows=false, ItemsSource=(System.Collections.IEnumerable)items,
            MaxHeight=360, MinHeight=110, AlternatingRowBackground=Brushes.AliceBlue, HeadersVisibility=DataGridHeadersVisibility.Column };
        DetailGridLayout.Configure(grid,pageScroll,body.Margin,FontFamily,FontSize,columns,yenPriority);
        return grid;
    }
    void ScopeStep()
    {
        var p=preview!;
        var holdingOnly=p.NativeEvidence is {StandaloneNoTrade:true};
        Frame(2,holdingOnly?"無取引保有銘柄の対象期間":"計算対象を選んでください",holdingOnly?"原本の期首から最終残高確認日までの全期間・選択銘柄で固定します。取引明細と為替の確認は不要です。":"初期状態は全銘柄・全収録取引日です。必要に応じて期間と銘柄を絞り込みます。");
        if(Scope.Keys(p).Length==0) { content.Content=new ListBox { ItemsSource=p.Issues }; Action("取引台帳を選び直す",Home,true); return; }
        var range=Scope.DateRange(p);
        var start=new DatePicker { SelectedDate=selection?.Start.ToDateTime(TimeOnly.MinValue) ?? range.Start.ToDateTime(TimeOnly.MinValue), Width=170, HorizontalAlignment=HorizontalAlignment.Left };
        var end=new DatePicker { SelectedDate=selection?.End.ToDateTime(TimeOnly.MinValue) ?? range.End.ToDateTime(TimeOnly.MinValue), Width=170, HorizontalAlignment=HorizontalAlignment.Left };
        var panel=new StackPanel();
        panel.Children.Add(new TextBlock { Text="開始日（この日の取引を含む）" }); panel.Children.Add(start);
        panel.Children.Add(new TextBlock { Text="終了日（この日の取引を含む）",Margin=new Thickness(0,12,0,0) }); panel.Children.Add(end);
        panel.Children.Add(new TextBlock { Text="対象銘柄",FontWeight=FontWeights.Bold,Margin=new Thickness(0,18,0,8) });
        var boxes=Scope.Keys(p).Select(k=>(Key:k,Box:new CheckBox{Content=k.Name+"（"+k.Currency+"）  "+p.Trades.Count(t=>t.Security==k.Name&&t.Currency==k.Currency)+"件",IsChecked=selection==null||selection.Keys.Contains(k),Margin=new Thickness(0,5,0,5)})).ToArray();
        if(holdingOnly){start.IsEnabled=false;end.IsEnabled=false;foreach(var b in boxes){b.Box.IsEnabled=false;b.Box.IsChecked=true;}}
        foreach(var b in boxes) panel.Children.Add(b.Box);
        var error=new TextBlock { Foreground=Brushes.DarkRed,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,10,0,0) }; panel.Children.Add(error);
        content.Content=panel;
        Action(holdingOnly?"期首残高の入力へ":"選択した明細を確認する",()=>{
            try {
                if(start.SelectedDate==null || end.SelectedDate==null) throw new System.IO.InvalidDataException("開始日・終了日を入力してください。");
                var next=Scope.Select(p,DateOnly.FromDateTime(start.SelectedDate.Value),DateOnly.FromDateTime(end.SelectedDate.Value),boxes.Where(b=>b.Box.IsChecked==true).Select(b=>b.Key));
                if(selection==null || selection.Start!=next.Start || selection.End!=next.End || !selection.Keys.SequenceEqual(next.Keys)) {openings.Clear();openingEvidence=[];}
                selection=next; if(holdingOnly)OpeningStep();else Review();
            } catch(System.IO.InvalidDataException ex) { error.Text=ex.Message; }
        },true);
        Action("最初に戻る",Home);
    }
    void Review()
    {
        var p=preview!; var selected=selection!;
        Frame(3,"取込内容を確認してください",$"対象銘柄 {selected.Keys.Count} 件、対象取引 {selected.Trades.Count} 件、原本全体の要確認 {p.Issues.Count} 件。"+(p.RequestVerified?" 依頼ZIP照合済（原本転記の正確性は別途確認）。":"")+"");
        var stack=new StackPanel();
        stack.Children.Add(Grid(selected.Trades,("銘柄","Security"),("通貨","Currency"),("口座","AccountName"),("日付","Date"),("取引","KindName"),("数量","Quantity"),("外貨額","ForeignAmount"),("為替区分","RateType")));
        if(p.Issues.Count>0) { stack.Children.Add(new ListBox { ItemsSource=p.Issues, MaxHeight=140, Margin=new Thickness(0,12,0,0) }); stack.Children.Add(new TextBlock {Text="未対応の明細があるため期首確認へ進めません。元の台帳を確認してください。",Foreground=Brushes.DarkRed,TextWrapping=TextWrapping.Wrap}); }
        content.Content=stack;
        if(p.Issues.Count==0) Action("期首残高の入力へ",OpeningStep,true);
        Action("対象選択に戻る",ScopeStep);
        if(p.Issues.Count==0)AddReadinessAction(Review);
    }
    // Show the full imported ledger checklist, not the currently selected date range.
    // Back preserves the selection and does not confirm or alter opening values.
    void AddReadinessAction(Action back)
    {
        var path=loadedLedgerPath;var zip=loadedLedgerZip;
        if(path==null||demo)return;
        Action("全収録期間の期首資料を確認",async ()=>{
            actions.IsEnabled=false;
            try
            {
                var items=await Task.Run(()=>AcceptanceReadiness.Read(path,zip));
                ReadinessScreen(items,path,zip,back);
            }
            catch(Exception){MessageBox.Show("確認表を作成できません。原本台帳を確認してください。","資料確認");}
            finally{actions.IsEnabled=true;}
        });
    }
    void OpeningStep()
    {
        savedWorkId=null;savedWork=null;
        if(continuationParent!=null){CarryConfirmation();return;}
        var holdingOnly=preview?.NativeEvidence is {StandaloneNoTrade:true};
        Frame(4,"開始時点の口座別残高を入力してください",holdingOnly?"一般口座・特定口座それぞれの数量と円貨取得費を根拠資料に基づいて入力してください。全期間に取得費の変動がない場合だけ計算できます。":"対象開始日の直前の数量・取得費を入力します。円建ては円貨取得費だけで入力できます。数量の範囲は収録売買順に基づく目安で、実際の口座内訳は原本で確認してください。");
        var reqs=Scope.Requirements(preview!,selection!);
        var ranges=Scope.OpeningRanges(reqs).ToDictionary(x=>x.Key);
        var panel=new StackPanel();
        var inputs=new List<(OpeningRequirement Req,TextBox Qty,TextBox Fx,TextBox Yen)>();
        TextBox Field(StackPanel container,string label,decimal? value) {
            var col=new StackPanel { Margin=new Thickness(0,0,12,0) };
            col.Children.Add(new TextBlock { Text=label });
            var box=new TextBox { Width=155,Padding=new Thickness(6),Text=value?.ToString(System.Globalization.CultureInfo.InvariantCulture)??"" };
            col.Children.Add(box); container.Children.Add(col); return box;
        }
        foreach(var req in reqs)
        {
            var key=req.Key;
            var old=openings.GetValueOrDefault(key);
            if(demo && old==null) old=new(0,0,0);
            panel.Children.Add(new TextBlock { Text=key.Security.Name+" / "+(key.Account==Account.General?"一般口座":"特定口座"),FontWeight=FontWeights.Bold,Margin=new Thickness(0,14,0,4) });
            var range=ranges[key];
            var interval=range.Impossible?"成立しない・未記録移管などを確認":range.UniqueQuantity.HasValue?"計算上の候補 "+range.UniqueQuantity.Value:
                range.Minimum+" ～ "+(range.Maximum?.ToString()??"上限未確認");
            panel.Children.Add(new TextBlock { Text="原本合計参考数量："+(req.ReferenceTotal?.ToString()??"未確認")+"　この口座の数量範囲："+interval,TextWrapping=TextWrapping.Wrap,
                Foreground=range.Impossible?Brushes.DarkRed:Brushes.Black });
            var row=new StackPanel { Orientation=Orientation.Horizontal,Margin=new Thickness(0,5,0,0) };
            var q=Field(row,"数量",old?.Quantity);
            TextBox f,y;
            if(key.Security.Currency=="JPY"){y=Field(row,"円貨取得費",old?.YenCost);f=y;}
            else{f=Field(row,"外貨取得費",old?.ForeignCost);y=Field(row,"円貨取得費",old?.YenCost);}
            panel.Children.Add(row); inputs.Add((req,q,f,y));
        }
        var confirm=new CheckBox { Content=holdingOnly?new TextBlock{Text="根拠資料で期首数量・取得費・口座配分と全期間の取得費不変を確認しました",TextWrapping=TextWrapping.Wrap}:"期首の数量・簿価・口座配分を確認しました",Margin=new Thickness(0,18,0,0),IsChecked=demo || (!holdingOnly&&openings.Count==reqs.Count) };
        panel.Children.Add(confirm);
        foreach(var input in inputs)
            foreach(var box in new[]{input.Qty,input.Fx,input.Yen}.Distinct())
                box.TextChanged+=(_,_)=>{confirm.IsChecked=false;openingEvidence=[];};
        var assist=new Button{Content="一意に絞れる数量・ゼロ残高の空欄を補助入力",HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(10,6,10,6),Margin=new Thickness(0,8,0,0),
            IsEnabled=!ranges.Values.Any(x=>x.Impossible)&&ranges.Values.Any(x=>x.UniqueQuantity.HasValue)};
        panel.Children.Add(assist);
        var error=new TextBlock { Foreground=Brushes.DarkRed,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,10,0,0) };panel.Children.Add(error);
        assist.Click+=(_,_)=>{
            int filled=0;
            void Fill(TextBox box,decimal value){if(string.IsNullOrWhiteSpace(box.Text)){box.Text=value.ToString(System.Globalization.CultureInfo.InvariantCulture);filled++;}}
            foreach(var input in inputs)
            {
                if(ranges[input.Req.Key].UniqueQuantity is not decimal qty)continue;
                Fill(input.Qty,qty);
                if(qty==0&&AcceptancePresentation.TryParseUiDecimal(input.Qty.Text,out var entered)&&entered==0)
                {Fill(input.Fx,0);Fill(input.Yen,0);}
            }
            confirm.IsChecked=false;
            error.Text=filled==0?"補助入力する空欄はありません。既存入力は変更していません。":"数量候補・ゼロ残高の空欄のみ入力しました。必ず原本と照合してください。";
        };
        if(!demo&&preview?.Bond==null)
        {
            var export=new Button{Content="選択期間の期首資料確認表をExcel保存",HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(8),Margin=new Thickness(0,8,0,4)};
            var import=new Button{Content="記入済みの期首資料確認表を読み込む",HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(8),Margin=new Thickness(0,4,0,4)};
            panel.Children.Add(export);panel.Children.Add(import);
            export.Click+=(_,_)=>{
                if(MessageBox.Show(this,"顧客情報を含む確認表です。非共有・非同期のローカルフォルダに保存してください。","ローカル保存",MessageBoxButton.OKCancel,MessageBoxImage.Warning)!=MessageBoxResult.OK)return;
                var dialog=new SaveFileDialog{Filter="Excel (*.xlsx)|*.xlsx",FileName="選択期間の期首資料確認表.xlsx",AddExtension=true,DefaultExt=".xlsx",OverwritePrompt=false};
                if(dialog.ShowDialog(this)!=true)return;
                try{OpeningEvidenceSheet.Export(preview!,selection!,dialog.FileName);error.Text="G～J列を文字列で記入し、同じ台帳・期間・銘柄の画面で読み込んでください。";}
                catch(Exception ex) when(ex is System.IO.IOException or System.IO.InvalidDataException or UnauthorizedAccessException or ArgumentException or InvalidOperationException or OverflowException){error.Text="確認表を保存できません。未使用のファイル名・対象範囲を確認してください。";}
            };
            import.Click+=(_,_)=>{
                var dialog=new OpenFileDialog{Filter="Excel (*.xlsx)|*.xlsx",CheckFileExists=true};
                if(dialog.ShowDialog(this)!=true)return;
                try
                {
                    var verified=OpeningEvidenceSheet.Read(preview!,selection!,dialog.FileName);
                    var entries=verified.ToDictionary(x=>x.Key);
                    bool Compatible(TextBox box,decimal value)=>string.IsNullOrWhiteSpace(box.Text)||
                        AcceptancePresentation.TryParseUiDecimal(box.Text,out var entered)&&entered==value;
                    if(inputs.Any(x=>!Compatible(x.Qty,entries[x.Req.Key].Value.Quantity)||!Compatible(x.Fx,entries[x.Req.Key].Value.ForeignCost)||!Compatible(x.Yen,entries[x.Req.Key].Value.YenCost)))
                        throw new System.IO.InvalidDataException("入力済みの値と確認表が異なります。既存入力を変更していません。");
                    string Format(decimal value)=>value.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    foreach(var x in inputs)
                    {
                        var v=entries[x.Req.Key].Value;
                        x.Qty.Text=Format(v.Quantity);x.Fx.Text=Format(v.ForeignCost);x.Yen.Text=Format(v.YenCost);
                    }
                    openingEvidence=verified;confirm.IsChecked=false;
                    error.Text="全口座の入力値を反映しました。根拠資料を確認し、確認欄をチェックしてください。";
                }
                catch(Exception ex) when(ex is System.IO.IOException or System.IO.InvalidDataException or UnauthorizedAccessException or ArgumentException or InvalidOperationException or OverflowException or System.IO.FileFormatException){error.Text="確認表を読み込めません："+ex.Message;}
            };
            if(openingEvidence.Length>0)panel.Children.Add(new TextBlock{Text="確認表から取得費根拠を読み込み済み。入力値を変更すると根拠の連携を解除します。",TextWrapping=TextWrapping.Wrap});
        }
        content.Content=panel;
        Action(demo?"サンプルを計算する":holdingOnly?"無取引保有の参考取得費を計算する":"入力内容を確認する",()=>{
            try {
                if(confirm.IsChecked!=true) throw new System.IO.InvalidDataException("確認チェックを入れてください。");
                decimal Read(TextBox box) => AcceptancePresentation.TryParseUiDecimal(box.Text,out var n)?n:throw new System.IO.InvalidDataException("全項目に数値を入力してください。");
                var next=inputs.ToDictionary(x=>x.Req.Key,x=>new Opening(Read(x.Qty),Read(x.Fx),Read(x.Yen)));
                Scope.ValidateOpenings(reqs,next);
                openings=next;
                if(demo) Results(); else if(holdingOnly)
                {
                    currentFx=new FxTable([]);savedQuotes=[];fxOverrides.Clear();fxNotice="無取引・円建てのため為替確認不要";
                    ReferenceResults(ReferenceCalculation.Run(preview!,selection!,openings,currentFx,fxOverrides));
                }
                else PendingFx();
            } catch(Exception ex) when(ex is System.IO.InvalidDataException or OverflowException) { error.Text=ex.Message; }
        },true).IsEnabled=!ranges.Values.Any(x=>x.Impossible);
        if(holdingOnly)Action("対象選択に戻る",ScopeStep);else Action("明細に戻る",Review);
    }
    int[] NeededFxYears()=>selection!.Trades.Where(t=>t.Currency!="JPY"&&t.Yen==null&&t.Rate==null)
        .Select(t=>t.Date.Year).Distinct().Order().ToArray();

    void PendingFx()
    {
        if(NeededFxYears().Length==0&&!demo){currentFx=new FxTable([]);savedQuotes=[];fxNotice="公表為替の取得が必要な取引はありません。原本円貨額または指定レートを確認してください。";FxReview();return;}
        Frame(5,"期首入力の確認が完了しました","年次為替を確認し、選択した銘柄の参考計算へ進みます。計算後に顧客別保存・商品別比較・帳票出力ができます。正式申告には使用できません。");
        content.Content=new TextBlock { Text="入力は現在の画面内だけで保持しています。終了すると失われます。",TextWrapping=TextWrapping.Wrap };
        Action("年次為替を取得・確認する",()=>AcquireFx(),true);
        Action("保存済み年次為替ファイルを読み込む",ChooseLocalFx);
        Action("期首入力に戻る",OpeningStep); Action("最初に戻る",Home);
    }

    void ApplyLoadedFx(IReadOnlyDictionary<int,IReadOnlyList<FxQuote>> loaded,int[] requested,string notice)
    {
        // Failed or unrequested years must not silently use previous cache values.
        // Unrelated cached years remain available for a later separate selection.
        foreach(var year in requested)
        {
            if(loaded.TryGetValue(year,out var values))fxCache[year]=values;
            else fxCache.Remove(year);
        }
        savedQuotes=loaded.Values.SelectMany(v=>v).ToArray();
        currentFx=new FxTable(savedQuotes);
        fxNotice=notice;
        FxReview();
    }

    async void AcquireFx(bool refresh=false)
    {
        Frame(5,"年次為替を取得しています","MURCの公表ファイルだけを取得します。取引明細・顧客情報は送信しません。");
        var requested=NeededFxYears();
        var cached=requested.Where(y=>!refresh&&fxCache.ContainsKey(y)).ToDictionary(y=>y,y=>fxCache[y]);
        using var stop=new System.Threading.CancellationTokenSource();
        var panel=new StackPanel();
        var status=new TextBlock{Text="公表為替を取得中（通信全体25秒の中止設定）",TextWrapping=TextWrapping.Wrap};panel.Children.Add(status);
        var cancel=new Button{Content="取得を中止",HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(12,6,12,6),Margin=new Thickness(0,8,0,0)};
        panel.Children.Add(cancel);content.Content=panel;
        cancel.Click+=(_,_)=>{stop.Cancel();cancel.IsEnabled=false;status.Text="中止処理中…";};
        using var client=new System.Net.Http.HttpClient{Timeout=TimeSpan.FromSeconds(30)};
        var loaded=await Task.Run(()=>FxYearAcquisition.Load(requested,cached,
            (year,token)=>MurcAnnual.FetchAsync(client,year,token).GetAwaiter().GetResult(),stop.Token,true));
        cancel.IsEnabled=false;
        var missing=requested.Where(y=>!loaded.ContainsKey(y)).ToArray();
        ApplyLoadedFx(loaded,requested,missing.Length==0?"公表値を取得・確認しました（起動中のキャッシュを含む）。":
            "未取得年："+string.Join("、",missing)+"。通信中止・エラーまたは未取得です。年次ファイル読込・再取得・指定レートを使用できます。");
    }

    async void ChooseLocalFx()
    {
        var folder=new OpenFolderDialog{Title="公表元から取得した murc_年.xls のフォルダを選択"};
        if(folder.ShowDialog(this)!=true)return;
        if(MessageBox.Show(this,"公表元MURCから取得した未編集の年次xlsであることを確認しましたか？ファイルの真正性はソフトだけでは確認できません。","年次為替の確認",MessageBoxButton.YesNo,MessageBoxImage.Question)!=MessageBoxResult.Yes)return;
        var requested=NeededFxYears();
        Frame(5,"保存済み年次為替を確認しています","年・日付・通貨・見出し・数値の整合性を検査します。元ファイルは変更しません。");
        var loaded=await Task.Run(()=>FxYearAcquisition.Load(requested,new Dictionary<int,IReadOnlyList<FxQuote>>(),
            (year,_)=>MurcAnnual.ReadFile(folder.FolderName,year),default,false));
        var missing=requested.Where(y=>!loaded.ContainsKey(y)).ToArray();
        ApplyLoadedFx(loaded,requested,missing.Length==0?"選択した年次ファイルを読み込みました。原本の公表元を確認済みとして扱います。":
            "未読込年："+string.Join("、",missing)+"。ファイル名・年・形式を確認してください。未読込年は旧キャッシュで補完しません。");
    }
    void FxReview()
    {
        savedWorkId=null;savedWork=null;
        var rows=selection!.Trades;
        var table=currentFx??new FxTable([]);
        FxResolution Resolve(Trade t)
        {
            var o=fxOverrides.GetValueOrDefault((t.Source,t.Row));
            return table.Resolve(t,o?.Type,o?.Specified);
        }
        var results=rows.Select(Resolve).ToArray();
        int missing=results.Count(x=>x.Issue!=null);
        Frame(5,"為替の確認・指定レート設定",$"対象 {results.Length} 件 / 換算可能 {results.Length-missing} 件 / 要確認 {missing} 件。"+fxNotice+" 申告用取得費計算は未完成です。");
        var panel=new StackPanel();
        var grid=Grid(results,("銘柄","Trade.Security"),("日付","Trade.Date"),("通貨","Trade.Currency"),("区分","Type"),("レート","Rate"),("参考円貨額","Yen"),("出典","Source"),("要確認","Issue"));
        grid.SelectionMode=DataGridSelectionMode.Single;
        panel.Children.Add(grid);
        panel.Children.Add(new TextBlock{Text="明細を1件選択して、TTS・TTB・TTMまたは確認済み指定レートを設定します。指定欄を空にすると選択区分の公表値に戻ります。原本円貨額は変更しません。",TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,12,0,6)});
        var editor=new StackPanel{Orientation=Orientation.Horizontal};
        var type=new ComboBox{ItemsSource=Enum.GetValues<FxType>(),MinWidth=100,SelectedItem=FxType.TTS,Margin=new Thickness(0,0,8,0)};
        var rate=new TextBox{MinWidth=120,Margin=new Thickness(0,0,8,0)};
        var apply=new Button{Content="選択明細に反映",Padding=new Thickness(10,6,10,6),IsEnabled=false};
        var reset=new Button{Content="自動設定に戻す",Padding=new Thickness(10,6,10,6),Margin=new Thickness(8,0,0,0),IsEnabled=false};
        editor.Children.Add(type);editor.Children.Add(rate);editor.Children.Add(apply);editor.Children.Add(reset);panel.Children.Add(editor);
        var note=new TextBlock{Text="指定レートは円／外貨1単位です。入力は現在の起動中のみ保持します。",TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,6,0,0)};
        panel.Children.Add(note);content.Content=panel;
        grid.SelectionChanged+=(_,_)=>{
            var chosen=grid.SelectedItem as FxResolution;
            bool enabled=chosen!=null && chosen.Trade.Yen==null && chosen.Trade.Currency!="JPY";
            apply.IsEnabled=enabled;reset.IsEnabled=enabled;type.IsEnabled=enabled;rate.IsEnabled=enabled;
            if(chosen==null)return;
            type.SelectedItem=chosen.Type;
            var o=fxOverrides.GetValueOrDefault((chosen.Trade.Source,chosen.Trade.Row));
            rate.Text=o?.Specified?.ToString(System.Globalization.CultureInfo.InvariantCulture)??"";
        };
        apply.Click+=(_,_)=>{
            if(grid.SelectedItem is not FxResolution chosen || chosen.Trade.Yen!=null || chosen.Trade.Currency=="JPY" || type.SelectedItem is not FxType selected)return;
            decimal? value=null;
            if(!string.IsNullOrWhiteSpace(rate.Text))
            {
                if(!AcceptancePresentation.TryParseUiDecimal(rate.Text,out var parsed,allowGrouping:false) || parsed<=0)
                {note.Text="正の数値を半角で入力してください。";return;}
                value=parsed;
            }
            try {_=table.Resolve(chosen.Trade,selected,value);}
            catch(Exception ex) when(ex is OverflowException or System.IO.InvalidDataException){note.Text="レートまたは換算額を確認してください。";return;}
            fxOverrides[(chosen.Trade.Source,chosen.Trade.Row)]=new(selected,value);
            FxReview();
        };
        reset.Click+=(_,_)=>{
            if(grid.SelectedItem is FxResolution chosen){fxOverrides.Remove((chosen.Trade.Source,chosen.Trade.Row));FxReview();}
        };
        var confirmed=new CheckBox {Content="表示された為替区分・適用レート・円貨額を確認しました",Margin=new Thickness(0,12,0,0)};
        panel.Children.Add(confirmed);
        var error=new TextBlock{Foreground=Brushes.DarkRed,TextWrapping=TextWrapping.Wrap};panel.Children.Add(error);
        var calculate=Action("参考取得費を計算する",()=>{
            try
            {
                if(confirmed.IsChecked!=true)throw new System.IO.InvalidDataException("為替確認欄をチェックしてください。");
                ReferenceResults(ReferenceCalculation.Run(preview!,selection!,openings,table,fxOverrides));
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or OverflowException){error.Text=ex.Message;}
        },true);
        calculate.IsEnabled=missing==0;
        Action("公表値を再取得する",()=>AcquireFx(true)); Action("保存済み年次為替ファイルを読み込む",ChooseLocalFx); Action("期首入力に戻る",OpeningStep);
    }




    async void BeginAnnual()
    {
        if(savedWorkId is not Guid parent || savedWork==null)return;
        var previous=savedWork;
        var dialog=new OpenFileDialog{Title="翌年1年分の取引台帳を選択",Filter="Excel取引台帳 (*.xlsx)|*.xlsx",CheckFileExists=true};
        if(dialog.ShowDialog(this)!=true)return;
        if(MessageBox.Show(this,"顧客："+previous.CustomerCode+"\n対象年："+(previous.End.Year+1)+"年\n同一顧客・全対象銘柄の翌年分原本であることを確認しましたか？","翌年追加",MessageBoxButton.YesNo,MessageBoxImage.Question)!=MessageBoxResult.Yes)return;
        Frame(1,"翌年台帳を照合しています","前回履歴と新台帳の銘柄、年末・期首数量、対象年を照合します。");
        try
        {
            var p=await Task.Run(()=>LedgerReader.Read(dialog.FileName));
            if(p.RequestId!=null&&!p.RequestVerified)
            {
                var zip=new OpenFileDialog{Title="翌年台帳の依頼ZIPを選択",Filter="依頼ZIP (*.zip)|*.zip",CheckFileExists=true};
                if(zip.ShowDialog(this)!=true){ReferenceResults(previous.Result);return;}
                p=await Task.Run(()=>LedgerReader.Read(dialog.FileName,RequestReference.Read(zip.FileName)));
            }
            if(previous.Preview.IsNativeSubset)
            {
                if(p.Native is not NativePreview source)throw new System.IO.InvalidDataException("翌年の全銘柄形式原本を選択してください。");
                if(MessageBox.Show(this,"前年の計算対象銘柄だけを引き継ぎます。翌年の原本数量単位・実際の支払受取金額・手数料の反映状況・無取引銘柄の同一性を確認しましたか？","原本確認",MessageBoxButton.YesNo,MessageBoxImage.Question)!=MessageBoxResult.Yes)
                {ReferenceResults(previous.Result);return;}
                p=NativeCalculation.PrepareNext(previous,source,true);
            }
            var plan=AnnualContinuation.Prepare(previous,p);
            preview=p;selection=plan.Selection;openings=plan.Openings;openingEvidence=[];customerCode=previous.CustomerCode;continuationParent=parent;basisCarry=plan.BasisCarryOpenings;
            savedWork=null;savedWorkId=null;requestZip=null;fxOverrides.Clear();savedQuotes=[];currentFx=null;fxNotice="";demo=false;
            CarryConfirmation();
        }
        catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or UnauthorizedAccessException or ArgumentException or OverflowException or InvalidOperationException or System.Text.Json.JsonException)
        {
            ReferenceResults(previous.Result);
            MessageBox.Show(this,"翌年追加を中止しました。\n"+(ex is System.IO.InvalidDataException?ex.Message:"台帳・依頼ZIPを確認してください。"),"翌年追加",MessageBoxButton.OK,MessageBoxImage.Warning);
        }
    }
    void CarryConfirmation()
    {
        Frame(4,"前年の口座別残高を引き継ぎます","顧客："+customerCode+"。前回保存の丸め前参考残高と、原本で期首ゼロを確認した新規銘柄です。新台帳の原本合計数量と照合済みですが、口座別の原本証明ではありません。");
        var panel=new StackPanel();
        panel.Children.Add(YenPriorityGrid(openings.Select(x=>new {Security=x.Key.Security.Name,Currency=x.Key.Security.Currency,Account=x.Key.Account==Account.General?"一般口座":"特定口座",x.Value.Quantity,x.Value.ForeignCost,x.Value.YenCost}).ToArray(),
            ("銘柄","Security"),("通貨","Currency"),("口座","Account"),("円貨簿価","YenCost"),("期首数量","Quantity"),("外貨簿価","ForeignCost")));
        if(basisCarry.Length>0)
        {
            panel.Children.Add(new TextBlock{Text="商品別丸め後の引継ぎ（上表の丸め前簿価とは別）",FontWeight=FontWeights.Bold,Margin=new Thickness(0,10,0,4)});
            panel.Children.Add(Grid(basisCarry.Select(c=>new{Security=c.Key.Security.Name,Account=c.Key.Account==Account.General?"一般口座":"特定口座",c.Rule.Profile,c.Quantity,c.YenCost}).ToArray(),("銘柄","Security"),("口座","Account"),("規則","Profile"),("数量","Quantity"),("商品別円貨簿価","YenCost")));
        }
        var confirm=new CheckBox{Content="同一顧客の前年残高・新規銘柄の期首ゼロ・翌年の全収録取引と口座配分を確認しました",Margin=new Thickness(0,10,0,0)};
        panel.Children.Add(confirm);content.Content=panel;
        var next=Action("為替確認へ進む",PendingFx,true);next.IsEnabled=false;
        confirm.Checked+=(_,_)=>next.IsEnabled=true;confirm.Unchecked+=(_,_)=>next.IsEnabled=false;
        Action("保存履歴に戻る",Home);
    }

    async void SavedList()
    {
        Frame(1,"保存履歴を開く","通常・債券と外部入出庫・内部移管を一つの一覧から選べます。顧客・種類・期間を確認して復元してください。");
        try
        {
            var items=await Task.Run(()=>workStore.History());
            var panel=new StackPanel();
            var filter=new TextBox{Width=240,HorizontalAlignment=HorizontalAlignment.Left,Margin=new Thickness(0,4,0,8)};
            panel.Children.Add(new TextBlock{Text="顧客識別コードで絞り込み"});panel.Children.Add(filter);
            var list=Grid(items,("顧客コード","CustomerCode"),("種類","Category"),("銘柄","Security"),("保存日時 UTC","SavedAt"),("開始日","Start"),("終了日","End"),("取引件数","Trades"));
            list.SelectionMode=DataGridSelectionMode.Single;panel.Children.Add(list);content.Content=panel;
            filter.TextChanged+=(_,_)=>list.ItemsSource=items.Where(x=>x.CustomerCode.Contains(filter.Text,StringComparison.OrdinalIgnoreCase)).ToArray();
            var status=new TextBlock{Text=items.Count==0?"保存履歴がありません。":"",TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,8,0,0)};panel.Children.Add(status);
            var open=Action("選択した履歴を復元する",async ()=>{
                if(list.SelectedItem is not HistoryEntry item)return;
                if(MessageBox.Show(this,"顧客："+item.CustomerCode+"\n種類："+item.Category+" / "+item.Security+"\n対象期間："+item.Start+" ～ "+item.End+"\nこの保存履歴を開きますか？","顧客確認",MessageBoxButton.YesNo,MessageBoxImage.Question)!=MessageBoxResult.Yes)return;
                Frame(1,"保存履歴を復元しています","保存データの整合性と再計算結果を確認しています。");
                try
                {
                    if(item.Internal)
                    {
                        var move=await Task.Run(()=>workStore.LoadInternal(item.Id,item.CustomerCode));
                        InternalResults(move.Replay(),move.Preview,move.Code,move.General,move.Specific,move.Bases,move.Quotes,move.CustomerCode,overrides:move.Overrides,groups:move.GroupBases.Length>0?move.GroupBases:null,external:move.ExternalBases.Length>0?move.ExternalBases:null,storedComparison:move.GeneralComparison,corporate:move.CorporateActions.Length>0?move.CorporateActions:null);return;
                    }
                    if(item.Special){var ext=await Task.Run(()=>workStore.LoadExternal(item.Id,item.CustomerCode));ExternalResults(ext,item.Id);return;}
                    var snapshot=await Task.Run(()=>workStore.Load(item.Id,item.CustomerCode));
                    var result=snapshot.Replay();
                    savedWork=snapshot;savedWorkId=item.Id;continuationParent=snapshot.PreviousWorkId;basisCarry=snapshot.BasisCarryOpenings;
                    preview=snapshot.Preview;selection=snapshot.Selection();openings=snapshot.OpeningMap();openingEvidence=snapshot.OpeningEvidence.ToArray();
                    fxOverrides.Clear();foreach(var pair in snapshot.OverrideMap())fxOverrides.Add(pair.Key,pair.Value);
                    savedQuotes=snapshot.Quotes;currentFx=new FxTable(savedQuotes);customerCode=snapshot.CustomerCode;demo=false;requestZip=null;
                    fxNotice="保存時点の為替・原本照合情報を使用しています。原本ファイル自体の再照合はしていません。";
                    ReferenceResults(result);
                }
                catch(Exception ex) when(ex is System.IO.IOException or System.IO.InvalidDataException or UnauthorizedAccessException or ArgumentException or InvalidOperationException or OverflowException or Microsoft.Data.Sqlite.SqliteException or System.Text.Json.JsonException)
                {Frame(1,"保存履歴を復元できませんでした","保存データの整合性または規格を確認してください。");Action("保存履歴へ戻る",SavedList,true);Action("最初に戻る",Home);}
            },true);
            open.IsEnabled=false;
            list.SelectionChanged+=(_,_)=>open.IsEnabled=list.SelectedItem is HistoryEntry;
            Action("最初に戻る",Home);
        }
        catch(Exception ex) when(ex is System.IO.IOException or System.IO.InvalidDataException or UnauthorizedAccessException or ArgumentException or Microsoft.Data.Sqlite.SqliteException)
        {Frame(1,"保存履歴を読み込めませんでした","ローカル保存先を確認してください。");Action("最初に戻る",Home,true);}
    }



    void ReportPreview(ReportBook book,Action back)
    {
        Frame(5,"A4縦の帳票プレビュー","検証用・申告不可。印刷／PDFはWindowsの印刷ダイアログからプリンターを選択します。Excelは別ファイルとして出力します。");
        var panel=new StackPanel();content.Content=panel;
        var status=new TextBlock{Text=book.Pages.Count+"ページ / "+book.Mode,TextWrapping=TextWrapping.Wrap};panel.Children.Add(status);
        System.Windows.Documents.FixedDocument? doc=null;
        try
        {
            doc=ReportPrint.Create(book);
            panel.Children.Add(new System.Windows.Controls.DocumentViewer{Document=doc,Height=540});
        }
        catch(System.IO.InvalidDataException ex){status.Text=ex.Message;}
        Action("印刷／PDF（Windows）",()=>{
            try{if(doc!=null)ReportPrint.Print(doc);}
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.Printing.PrintSystemException or InvalidOperationException){status.Text="印刷できません："+ex.Message;}
        },true).IsEnabled=doc!=null;
        Action("Excel出力",()=>{
            var file=new SaveFileDialog{Title="参考帳票の保存先",Filter="Excel (*.xlsx)|*.xlsx",FileName="取得費_検証用.xlsx",AddExtension=true,OverwritePrompt=true};
            if(file.ShowDialog(this)!=true)return;
            try{ReferenceReports.SaveExcel(book,file.FileName);status.Text="Excelを保存しました。";}
            catch(Exception ex) when(ex is System.IO.IOException or System.IO.InvalidDataException or UnauthorizedAccessException or ArgumentException){status.Text="Excelを保存できませんでした。別のファイル名・保存先を確認してください。";}
        });
        Action("計算結果へ戻る",back);
    }

    void BasisComparison(ReferenceResult result,AccountSummary account,string? draftCode=null)
    {
        Frame(5,"既存VBAの商品別取得費との比較",account.Security+" / "+account.AccountName+"。既存VBA規則の再現試験です。申告不可。商品・証券会社・口数単位を原本で確認してください。");
        var panel=new StackPanel();content.Content=panel;
        var reportCode=new TextBox{Text=draftCode??customerCode,MaxLength=80,IsReadOnly=customerCode.Length>0};panel.Children.Add(new TextBlock{Text="顧客識別コード（帳票用）"});panel.Children.Add(reportCode);
        var profiles=account.Key.Account==Account.General
            ?new[]{BasisProfile.GeneralShares,BasisProfile.GeneralFund10000,BasisProfile.GeneralMmf}
            :new[]{BasisProfile.NomuraSpecificShares,BasisProfile.NomuraSpecificMmf,BasisProfile.SbiSpecificMmf};
        string Name(BasisProfile p)=>p switch {
            BasisProfile.GeneralShares=>"株式・一般口座",BasisProfile.GeneralFund10000=>"投資信託・1万口・一般口座",
            BasisProfile.GeneralMmf=>"外貨MMF・一般口座",BasisProfile.NomuraSpecificShares=>"野村上場株式・特定口座",
            BasisProfile.NomuraSpecificMmf=>"野村外貨MMF・特定口座",_=>"SBI外貨MMF・特定口座"};
        var profile=new ComboBox{ItemsSource=profiles.Select(p=>Name(p)).ToArray(),SelectedIndex=-1};
        panel.Children.Add(new TextBlock{Text="商品別規則を選択"});panel.Children.Add(profile);
        var quote=new ComboBox{ItemsSource=new[]{1,100,10000},SelectedIndex=-1};panel.Children.Add(new TextBlock{Text="単価の基準数量（1・100・10000）"});panel.Children.Add(quote);
        var digits=new ComboBox{ItemsSource=new[]{0,1,2,3,4},SelectedIndex=-1};panel.Children.Add(new TextBlock{Text="単価の小数桁（0～4）"});panel.Children.Add(digits);
        profile.SelectionChanged+=(_,_)=>{
            if(profile.SelectedIndex<0)return;
            var selected=profiles[profile.SelectedIndex];
            bool flexible=selected is BasisProfile.GeneralMmf or BasisProfile.NomuraSpecificMmf;
            quote.IsEnabled=flexible;digits.IsEnabled=flexible;
            quote.SelectedItem=flexible?null:(object)(selected==BasisProfile.GeneralFund10000?10000:1);
            digits.SelectedItem=flexible?null:(object)(selected==BasisProfile.SbiSpecificMmf?4:0);
        };
        var yenModes=Enum.GetValues<YenRounding>();
        var yenMode=new ComboBox{ItemsSource=yenModes.Select(m=>new BasisRule(BasisProfile.GeneralMmf,1,0){ConversionRounding=m}.ConversionLabel).ToArray(),SelectedIndex=0};
        panel.Children.Add(new TextBlock{Text="円貨換算額に小数円がある場合の処理（参考比較）"});panel.Children.Add(yenMode);
        var vbaEvidence=new CheckBox{Content="既存VBAの円貨額入力条件も適用（一般：四捨五入、外貨特定：確認済み円貨額）",Margin=new Thickness(0,6,0,0)};
        panel.Children.Add(vbaEvidence);
        vbaEvidence.Checked+=(_,_)=>{if(account.Key.Account==Account.General&&account.Currency!="JPY")yenMode.SelectedItem=new BasisRule(BasisProfile.GeneralMmf,1,0){ConversionRounding=YenRounding.NearestAwayFromZero}.ConversionLabel;};
        var confirm=new CheckBox{Content="商品・口座・口数単位・証券会社・円貨換算端数処理・期首取得費・原本順を確認しました",Margin=new Thickness(0,12,0,0)};panel.Children.Add(confirm);
        var info=new TextBlock{Text="初期設定は整数円のみ。換算額の端数処理を明示選択すると比較できます（税務上の方式は未確定）。原本円貨額は丸めません。受渡日未保存の履歴は再取込してください。",TextWrapping=TextWrapping.Wrap};panel.Children.Add(info);
        var output=new StackPanel();panel.Children.Add(output);
        var error=new TextBlock{Foreground=Brushes.DarkRed,TextWrapping=TextWrapping.Wrap};panel.Children.Add(error);
        BasisResult? reportResult=null;
        var reportButton=Action("比較帳票の印刷・Excel",()=>{if(reportResult!=null && selection!=null)try{var draft=reportCode.Text;ReportPreview(ReferenceReports.BuildComparison(draft,selection.Start,selection.End,account,reportResult,savedWork?.BasisCarryOpenings.SingleOrDefault(c=>c.Key==account.Key)),()=>ReferenceResults(result,draft,account.Key));}catch(System.IO.InvalidDataException ex){error.Text=ex.Message;}});reportButton.IsEnabled=false;
        var saveBasis=Action("商品別計算を顧客別保存",async ()=>{
            if(reportResult==null||selection==null||preview==null||confirm.IsChecked!=true)return;
            actions.IsEnabled=false;panel.IsEnabled=false;
            try
            {
                var draft=WorkSnapshot.Customer(reportCode.Text);
                var snapshot=savedWork??WorkSnapshot.Capture(draft,preview,selection,openings,savedQuotes,fxOverrides).WithOpeningEvidence(openingEvidence);
                if(snapshot.CustomerCode!=draft)throw new System.IO.InvalidDataException("顧客コードが一致しません。");
                var computed=snapshot.WithBasis(account.Key,reportResult.Rule,true);
                var saved=await Task.Run(()=>workStore.Save(computed));
                savedWork=computed;savedWorkId=saved.Id;customerCode=saved.CustomerCode;reportCode.Text=customerCode;reportCode.IsReadOnly=true;
                error.Text="商品別比較を保存しました。丸め前参考計算も保持しています。";
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or UnauthorizedAccessException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException)
            {error.Text="保存できませんでした。顧客コード・確認内容・保存先を確認してください。";}
            finally{actions.IsEnabled=true;panel.IsEnabled=true;}
        });saveBasis.IsEnabled=false;
        void InvalidateComparison()
        {
            reportResult=null;reportButton.IsEnabled=false;saveBasis.IsEnabled=false;output.Children.Clear();error.Text="";
        }
        // Confirmation covers the selected rule and evidence conditions, not this screen forever.
        // Restoring a verified saved result still explicitly confirms it after restoring its controls.
        void ComparisonConditionsChanged()
        {
            confirm.IsChecked=false;
            InvalidateComparison();
        }
        profile.SelectionChanged+=(_,_)=>ComparisonConditionsChanged();
        quote.SelectionChanged+=(_,_)=>ComparisonConditionsChanged();
        digits.SelectionChanged+=(_,_)=>ComparisonConditionsChanged();
        yenMode.SelectionChanged+=(_,_)=>ComparisonConditionsChanged();
        vbaEvidence.Checked+=(_,_)=>ComparisonConditionsChanged();vbaEvidence.Unchecked+=(_,_)=>ComparisonConditionsChanged();
        confirm.Checked+=(_,_)=>InvalidateComparison();
        confirm.Unchecked+=(_,_)=>InvalidateComparison();
        void DisplayBasis(BasisResult calculated)
        {
            output.Children.Clear();
            reportResult=calculated;reportButton.IsEnabled=selection!=null;saveBasis.IsEnabled=selection!=null&&confirm.IsChecked==true;
            output.Children.Add(new TextBlock{Text=$"基準数量 {calculated.Rule.Quote} あたりの期末参考単価：{calculated.ClosingUnit?.ToString()??"残高なし"} 円 / 円貨取得費 {calculated.YenCost} 円",FontWeight=FontWeights.Bold,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,12,0,6)});
            output.Children.Add(Grid(calculated.Rows,("約定日","Date"),("受渡日","Receipt"),("取引","Kind"),("丸め前換算額","BeforeYenRounding"),("円貨額","YenAmount"),("譲渡単価","SaleUnit"),("譲渡取得費","SaleCost"),("参考損益","Gain"),("残高数量","Quantity"),("円貨簿価","YenCost")));
        }
        Action("商品別参考計算を実行",()=>{
            InvalidateComparison();
            try
            {
                if(confirm.IsChecked!=true||profile.SelectedIndex<0||quote.SelectedItem is not int q||digits.SelectedItem is not int d)
                    throw new System.IO.InvalidDataException("規則・単価単位・確認欄を入力してください。");
                var input=result.Details.Where(x=>x.Security==account.Security&&x.Currency==account.Currency&&x.Fx.Trade.Account==account.Key.Account).Select(x=>x.Fx);
                var calculated=VbaBasis.Run(account.Key,account.Opening,new BasisRule(profiles[profile.SelectedIndex],q,d){ConversionRounding=yenModes[yenMode.SelectedIndex],RequireVbaEvidence=vbaEvidence.IsChecked==true},input);
                DisplayBasis(calculated);
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or OverflowException){error.Text=ex.Message;}
        },true);
        var stored=savedWork?.BasisComparisons.SingleOrDefault(x=>x.Key==account.Key);
        if(stored!=null)
        {
            profile.SelectedIndex=Array.IndexOf(profiles,stored.Rule.Profile);
            quote.SelectedItem=stored.Rule.Quote;digits.SelectedItem=stored.Rule.Decimals;vbaEvidence.IsChecked=stored.Rule.RequireVbaEvidence;yenMode.SelectedIndex=Array.IndexOf(yenModes,stored.Rule.ConversionRounding);
            confirm.IsChecked=true;DisplayBasis(stored.Result());
            var carried=savedWork!.BasisCarryOpenings.SingleOrDefault(c=>c.Key==account.Key);
            var yearOpening=carried==null?account.Opening:account.Opening with {YenCost=carried.YenCost};
            if(carried!=null){profile.IsEnabled=false;quote.IsEnabled=false;digits.IsEnabled=false;yenMode.IsEnabled=false;vbaEvidence.IsEnabled=false;confirm.IsEnabled=false;saveBasis.IsEnabled=false;actions.Children.OfType<Button>().Single(b=>b.Content.ToString()=="商品別参考計算を実行").IsEnabled=false;}
            output.Children.Add(new TextBlock{Text="年次参考集計（約定日基準）",FontWeight=FontWeights.Bold,Margin=new Thickness(0,8,0,4)});
            output.Children.Add(Grid(BasisYears.Summarize(stored,yearOpening,false,selection?.End),("基準日","AsOf"),("区分","Status"),("数量","Quantity"),("円貨簿価","YenCost"),("売却取得費","SaleCost"),("参考損益","Gain")));
            if(stored.Rows.All(x=>x.Receipt.HasValue)){output.Children.Add(new TextBlock{Text="年次参考集計（受渡日基準）",FontWeight=FontWeights.Bold,Margin=new Thickness(0,8,0,4)});output.Children.Add(Grid(BasisYears.Summarize(stored,yearOpening,true,selection?.End),("基準日","AsOf"),("区分","Status"),("数量","Quantity"),("円貨簿価","YenCost"),("売却取得費","SaleCost"),("参考損益","Gain")));}
            error.Text="保存済み商品別比較を再計算照合済みです。";
        }
        Action("参考計算結果へ戻る",()=>ReferenceResults(result,reportCode.Text,account.Key));
    }

    void GeneralUnitsScreen(WorkSnapshot snapshot,Action back)
    {
        Frame(5,"一般口座の取得単価一覧","保存済み商品別参考値のみ。未設定の銘柄は単価空欄です。基準数量・日付・円貨額条件を確認してください。申告不可。");
        var panel=new StackPanel();content.Content=panel;
        panel.Children.Add(Grid(GeneralUnitList.Build(snapshot),("銘柄","Security"),("通貨","Currency"),("基準日","AsOf"),("数量","Quantity"),("円貨取得費","YenCost"),("基準数量","Quote"),("小数桁","Decimals"),("参考取得単価","Unit"),("状態","Status")));
        var error=new TextBlock{TextWrapping=TextWrapping.Wrap};panel.Children.Add(error);
        Action("A4一覧・Excel",()=>{try{ReportPreview(ReferenceReports.BuildGeneralUnits(snapshot),()=>GeneralUnitsScreen(snapshot,back));}catch(System.IO.InvalidDataException ex){error.Text=ex.Message;}},true);
        Action("計算結果へ戻る",back);
    }
    void ReferenceResults(ReferenceResult result,string? draftCode=null,AccountKey? selectedKey=null)
    {
        Frame(5,"参考取得費の計算結果","申告不可：移動平均法の丸め前参考値です。一般・特定を別表示します。税務丸め・特殊取引は限定対応です。参考計算結果の保存・A4帳票出力ができます。銘柄を選ぶとその銘柄のみ出力します。");
        var panel=new StackPanel();
        panel.Children.Add(new TextBlock{Text="口座別の期末取得費・単価（円）",FontWeight=FontWeights.Bold,Margin=new Thickness(0,0,0,6)});
        var accounts=YenPriorityGrid(result.Accounts,("銘柄","Security"),("通貨","Currency"),("口座","AccountName"),("円貨簿価","YenCost"),("参考単価（円／1数量）","ReferenceUnitText"),("残高数量","Quantity"),("売却取得費","SaleCost"),("参考損益","Gain"),("外貨簿価","ForeignCost"));
        accounts.SelectionMode=DataGridSelectionMode.Single;panel.Children.Add(accounts);
        if(savedWork?.BasisComparisons.Length>0)panel.Children.Add(new TextBlock{Text="商品別丸め比較の保存済み口座："+savedWork.BasisComparisons.Length+" 件。口座を選択して商品別比較を開くと、保存結果を確認できます。翌年は商品別簿価と丸め前簿価を別々に引き継ぎます。",TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,6,0,6)});
        var holdingOnly=preview?.NativeEvidence is {StandaloneNoTrade:true};
        panel.Children.Add(new TextBlock{Text=holdingOnly?"原本全期間に取引なし。取得費は確認した期首取得費を引き継いでいます。":"取引別明細（銘柄・口座を選択すると絞り込み）",Margin=new Thickness(0,12,0,6),TextWrapping=TextWrapping.Wrap});
        var detail=Grid(result.Details,("日付","Date"),("取引","KindName"),("銘柄","Security"),("通貨","Currency"),("口座","AccountName"),("為替","Rate"),("換算額","Yen"),("残高数量","Quantity"),("円貨簿価","YenCost"),("参考単価（円／1数量）","ReferenceUnitText"),("売却取得費","SaleCost"),("参考損益","Gain"),("為替出典","FxSource"),("原本出典","Fx.Trade.Source"),("原本行","Fx.Trade.Row"));
        if(!holdingOnly)panel.Children.Add(detail);
        accounts.SelectionChanged+=(_,_)=>{
            var account=accounts.SelectedItem as AccountSummary;
            detail.ItemsSource=account==null?result.Details:result.Details.Where(x=>x.Security==account.Security&&x.Currency==account.Currency&&x.Fx.Trade.Account==account.Key.Account).ToArray();
        };
        var reset=new Button{Content="全明細を表示",HorizontalAlignment=HorizontalAlignment.Left,Margin=new Thickness(0,6,0,0)};
        reset.Click+=(_,_)=>accounts.SelectedItem=null;if(!holdingOnly)panel.Children.Add(reset);
        content.Content=panel;

        panel.Children.Add(new TextBlock{Text="顧客識別コード（氏名等ではなく事務所内の管理番号を推奨）",Margin=new Thickness(0,12,0,4)});
        var code=new TextBox{Text=draftCode??customerCode,MaxLength=80,Width=250,HorizontalAlignment=HorizontalAlignment.Left,IsReadOnly=continuationParent!=null || customerCode.Length>0};panel.Children.Add(code);
        var saveStatus=new TextBlock{Text="保存先：このPCのローカルデータベース。暗号化なし。保存ごとに新しい履歴を作成します。",TextWrapping=TextWrapping.Wrap};panel.Children.Add(saveStatus);
        var saveButton=new Button{Content="顧客別に保存する",HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(12,8,12,8),Margin=new Thickness(0,6,0,0)};
        panel.Children.Add(saveButton);
        var compare=Action("選択口座の商品別丸めを比較",()=>{if(accounts.SelectedItem is AccountSummary a)BasisComparison(result,a,code.Text);});compare.IsEnabled=false;
        accounts.SelectionChanged+=(_,_)=>compare.IsEnabled=accounts.SelectedItem is AccountSummary a && preview?.Bond==null && (continuationParent==null || savedWork?.BasisComparisons.Any(b=>b.Key==a.Key)==true || savedWork?.CanSetBasis(a.Key)==true);
        Action("A4まとめ表・明細／Excel",()=>{
            try
            {
                var chosen=(accounts.SelectedItem as AccountSummary)?.Key.Security;
                var draft=code.Text;var selected=(accounts.SelectedItem as AccountSummary)?.Key;
                ReportPreview(ReferenceReports.Build(draft,selection!.Start,selection.End,result,chosen),()=>ReferenceResults(result,draft,selected));
            }
            catch(System.IO.InvalidDataException ex){saveStatus.Text=ex.Message;}
        });
        var generalUnits=Action("一般口座の取得単価一覧",()=>{
            if(savedWork is not WorkSnapshot snapshot)return;
            try{GeneralUnitsScreen(snapshot,()=>ReferenceResults(result,code.Text,(accounts.SelectedItem as AccountSummary)?.Key));}
            catch(System.IO.InvalidDataException ex){saveStatus.Text=ex.Message;}
        });
        generalUnits.IsEnabled=savedWork!=null;
        var verifySaved=Action("保存済み計算の検証",()=>{if(savedWorkId is Guid id)SavedAcceptance(id,customerCode,false,()=>ReferenceResults(result,code.Text,(accounts.SelectedItem as AccountSummary)?.Key));});
        verifySaved.IsEnabled=savedWorkId!=null;
        var append=Action("翌年の台帳を追加する",BeginAnnual);append.IsEnabled=savedWorkId!=null && (preview?.IsNativeSubset!=true||preview?.NativeEvidence!=null);
        saveButton.Click+=async (_,_)=>{
            saveButton.IsEnabled=false;actions.IsEnabled=false;code.IsReadOnly=true;
            try
            {
                var codeValue=code.Text;
                var snapshot=savedWork??WorkSnapshot.Capture(codeValue,preview!,selection!,openings,savedQuotes,fxOverrides).WithOpeningEvidence(openingEvidence);
                if(savedWork==null&&continuationParent is Guid parent) snapshot=snapshot.WithCarry(parent,basisCarry);
                if(snapshot.CustomerCode!=WorkSnapshot.Customer(codeValue))throw new System.IO.InvalidDataException("顧客コードが一致しません。");
                var saved=await Task.Run(()=>workStore.Save(snapshot));
                customerCode=saved.CustomerCode;code.Text=customerCode; savedWorkId=saved.Id;savedWork=snapshot;
                append.IsEnabled=preview?.IsNativeSubset!=true||preview?.NativeEvidence!=null;verifySaved.IsEnabled=true;generalUnits.IsEnabled=true;
                saveStatus.Text="保存しました："+customerCode+" / "+saved.Id.ToString("D");
                if(snapshot.BasisComparisons.Length>0)ReferenceResults(snapshot.Result,customerCode,(accounts.SelectedItem as AccountSummary)?.Key);
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or System.IO.IOException or UnauthorizedAccessException or ArgumentException or OverflowException or Microsoft.Data.Sqlite.SqliteException)
            {saveStatus.Text="保存できませんでした。顧客コード・保存先・計算内容を確認してください。";}
            finally{saveButton.IsEnabled=true;actions.IsEnabled=true;code.IsReadOnly=continuationParent!=null || customerCode.Length>0;}
        };
        if(selectedKey!=null)accounts.SelectedItem=result.Accounts.SingleOrDefault(x=>x.Key==selectedKey);
        if(preview?.NativeEvidence is not {StandaloneNoTrade:true})Action("為替確認に戻る",FxReview);Action("期首入力に戻る",OpeningStep);Action("最初に戻る",Home);
    }

    void Results()
    {
        if(!demo) throw new InvalidOperationException("sample only");
        var balances=selection!.Trades.GroupBy(t=>new AccountKey(new(t.Security,t.Currency),t.Account)).SelectMany(g=>Calculator.Calculate(openings[g.Key],g.OrderBy(t=>t.Date).ThenBy(t=>t.Row))).ToArray();
        var items=balances.Select(b=>new { b.Trade.AccountName,b.Trade.KindName,b.Trade.Date,b.Quantity,b.YenCost,PerQuantityUnitText=ReferenceReports.PerQuantityYen(new(b.Quantity,b.ForeignCost,b.YenCost)),b.SaleCost,b.Gain }).ToArray();
        Frame(5,"サンプル計算が完了しました","一般・特定を分けて表示します。取得費は丸め前の参考値です。為替は説明用固定値で、公表値ではありません。申告・印刷への使用はできません。");
        content.Content=Grid(items,("口座","AccountName"),("取引","KindName"),("日付","Date"),("残高数量","Quantity"),("取得費 円","YenCost"),("単価 円","PerQuantityUnitText"),("売却取得費","SaleCost"),("損益","Gain"));
        Action("最初に戻る",Home,true); Action("期首確認に戻る",OpeningStep);
    }
    internal static Size FitWindow(double width,double height)=>new(Math.Min(1100,Math.Max(1,width-16)),Math.Min(760,Math.Max(1,height-16)));
    public void RunSmoke()
    {
        var compact=FitWindow(1366d/1.5,480);
        if(compact.Width>1366d/1.5||compact.Height>480||compact.Height<360)throw new InvalidOperationException("Compact window bounds");
        var normal=FitWindow(1920,1040);
        if(normal.Width!=1100||normal.Height!=760)throw new InvalidOperationException("Normal window bounds");
        // Exercise actual WPF layout at a compact logical viewport without changing desktop DPI.
        void CheckCompactLayout()
        {
            var root=(DockPanel)Content;
            root.Measure(compact);root.Arrange(new Rect(new Point(0,0),compact));root.UpdateLayout();
            var footer=(Border)root.Children[1];
            var footerScroll=(ScrollViewer)footer.Child;
            var mainScroll=(ScrollViewer)root.Children[2];
            if(mainScroll.ActualHeight<=0||footerScroll.ActualHeight<=0||footerScroll.ActualHeight>180.1)
                throw new InvalidOperationException("Compact layout must retain content and action viewports");
            foreach(var button in actions.Children.OfType<Button>())
            {
                button.BringIntoView();root.UpdateLayout();
                if(button.ActualHeight<=0||button.ActualWidth<=0)
                    throw new InvalidOperationException("Compact action layout");
            }
            footerScroll.ScrollToTop();mainScroll.ScrollToTop();
        }
        CheckCompactLayout();
        ManualForeignTransferSmoke.Check(compact);
        GuidedFxSingleSmoke.Check(compact);
        DetailGridSmoke.Check(content,pageScroll,body.Margin,(DockPanel)Content,compact,Grid,false);
        DetailGridSmoke.Check(content,pageScroll,body.Margin,(DockPanel)Content,compact,Grid,true);
        DetailGridSmoke.CheckYenPriority(content,(DockPanel)Content,compact,YenPriorityGrid,Grid,FontSize);
        var homeLabels=actions.Children.OfType<Button>().Select(b=>b.Content.ToString()).ToArray();
        if(!homeLabels.SequenceEqual(new[]{"取引台帳を選ぶ","保存履歴を開く（通常・特殊）","サンプルで操作を試す","一般口座の取得単価一覧","特殊取引の年度引継ぎ","ChatGPTで取引台帳を作成する","実務資料のローカル検証"}))
            throw new InvalidOperationException("Home action order");
        void Click(int index=0)
        {
            ((Button)actions.Children[index]).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            CheckCompactLayout();
        }
        if(step!=1) throw new InvalidOperationException();
        Click(5); if(step!=1 || actions.Children.Count!=2) throw new InvalidOperationException();
        Click(1); if(step!=1) throw new InvalidOperationException();
        Click(2); if(step!=2) throw new InvalidOperationException();
        Click(); if(step!=3) throw new InvalidOperationException();
        Click(); if(step!=4) throw new InvalidOperationException();
        Click(); if(step!=5 || content.Content is not DataGrid) throw new InvalidOperationException();
        Click(1); if(step!=4) throw new InvalidOperationException();
        Click(1); if(step!=3) throw new InvalidOperationException();
        Click(1); if(step!=2) throw new InvalidOperationException();
        Click(1); if(step!=1) throw new InvalidOperationException();
        if(actions.Children.OfType<Button>().Count(b=>b.Content.ToString()!.Contains("保存履歴"))!=1)throw new InvalidOperationException("history entry");
        var sample=new ReportBook("smoke","2025-01-01 ～ 2025-12-31","reference",
            [new("まとめ表","Synthetic","JPY","一般・特定",["項目","一般口座","特定口座"],[["数量","100","0"],["円貨取得費","10000","0"]])]);
        var doc=ReportPrint.Create(sample);
        if(doc.Pages.Count!=1||Math.Abs(doc.DocumentPaginator.PageSize.Width-793.7)>1)throw new InvalidOperationException("A4 layout");
        ReportPreview(sample,Home);
        if(step!=5||actions.Children.Count!=3||!((Button)actions.Children[0]).IsEnabled)throw new InvalidOperationException("report preview");
        Click(2);if(step!=1)throw new InvalidOperationException("report back");
        var fixtureKey=new SecurityKey("Synthetic UI","JPY");
        var fixtureTrades=new Trade[]{
            new(fixtureKey.Name,"JPY",Account.General,new(2025,1,6),Kind.Buy,20,2000,2000,null,"synthetic",1){Receipt=new(2025,1,8)},
            new(fixtureKey.Name,"JPY",Account.General,new(2025,1,9),Kind.Sell,10,1200,1200,null,"synthetic",2){Receipt=new(2025,1,13)}};
        preview=new Preview(fixtureTrades,[]){References=[Scope.Reconcile(fixtureKey,fixtureTrades,[new(fixtureKey,new(2025,12,31),10,0,20,10)])]};
        selection=Scope.Select(preview,new(2025,1,6),new(2025,1,9),[fixtureKey]);
        openings=Scope.Requirements(preview,selection).ToDictionary(x=>x.Key,_=>new Opening(0,0,0));
        currentFx=new FxTable([]);
        var fixtureResult=ReferenceCalculation.Run(preview,selection,openings,currentFx,fxOverrides);
        ReferenceResults(fixtureResult);
        var resultsPanel=(StackPanel)content.Content;
        var accountGrid=resultsPanel.Children.OfType<DataGrid>().First();
        CurrencyDetailSmoke.Ordinary(resultsPanel,fixtureResult.Details[0]);
        accountGrid.SelectedItem=fixtureResult.Accounts[0];
        resultsPanel.Children.OfType<TextBox>().Single().Text="synthetic-ui";
        void ClickLabel(string label)
        {
            var button=actions.Children.OfType<Button>().Single(b=>b.Content.ToString()==label);
            if(!button.IsEnabled)throw new InvalidOperationException("disabled "+label);
            button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        }
        ClickLabel("A4まとめ表・明細／Excel");
        if(!((Button)actions.Children[0]).IsEnabled||((StackPanel)content.Content).Children.OfType<DocumentViewer>().Single().Document is not System.Windows.Documents.FixedDocument doc2||doc2.Pages.Count!=2)
            throw new InvalidOperationException("reference report preview");
        ClickLabel("計算結果へ戻る");
        var returned=(StackPanel)content.Content;
        if(returned.Children.OfType<TextBox>().Single().Text!="synthetic-ui"||returned.Children.OfType<DataGrid>().First().SelectedItem is not AccountSummary chosen||chosen.Key!=fixtureResult.Accounts[0].Key)
            throw new InvalidOperationException("report navigation state");
        // Synthetic, no export/save/print. Exercise the actual controls, calculate handler
        // and report/save button states. Existing tests continue with their original inputs.
        {
            var previousSelection=selection;var previousPreview=preview;
            try
            {
                var key=new SecurityKey("SYN-CONFIRM","USD");
                var day=new DateOnly(2026,1,12);
                var trade=new Trade(key.Name,key.Currency,Account.Specific,day,Kind.Buy,1,1,150,null,"SYN",1){Receipt=day};
                var synthetic=new Preview([trade],[]){References=[Scope.Reconcile(key,[trade],[new(key,day,1,0,1,0)])]};
                preview=synthetic;
                var sel=Scope.Select(synthetic,day,day,[key]);selection=sel;
                var starts=Scope.Requirements(synthetic,sel).ToDictionary(x=>x.Key,_=>new Opening(0,0,0));
                var confirmationResult=ReferenceCalculation.Run(synthetic,sel,starts,new FxTable([]),new Dictionary<(string,int),FxOverride>());
                var account=confirmationResult.Accounts.Single(x=>x.Key.Account==Account.Specific);
                BasisComparison(confirmationResult,account,"SYN-CONFIRM");
                var controls=((StackPanel)content.Content).Children;
                var combos=controls.OfType<ComboBox>().ToArray();
                var checks=controls.OfType<CheckBox>().ToArray();
                var box=checks[1];var evidence=checks[0];
                var output=controls.OfType<StackPanel>().Single();
                Button Get(string label)=>actions.Children.OfType<Button>().Single(x=>x.Content.ToString()==label);
                var report=Get("比較帳票の印刷・Excel");var save=Get("商品別計算を顧客別保存");
                var calc=Get("商品別参考計算を実行");
                void Calculate()=>calc.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                void Reconfirm()
                {
                    box.IsChecked=true;Calculate();
                    if(!report.IsEnabled||!save.IsEnabled||output.Children.Count==0)
                        throw new InvalidOperationException("synthetic current rule should calculate after confirmation");
                }
                void Change(System.Action change)
                {
                    change();
                    if(box.IsChecked!=false||report.IsEnabled||save.IsEnabled||output.Children.Count!=0)
                        throw new InvalidOperationException("changed rule kept previous confirmation or stale result");
                    Calculate();
                    if(report.IsEnabled||save.IsEnabled||output.Children.Count!=0)
                        throw new InvalidOperationException("changed rule recalculated without reconfirmation");
                    Reconfirm();  // controls and legitimate calculation must recover.
                }
                combos[0].SelectedIndex=1; // NomuraSpecificMmf, flexible quote and decimals
                combos[1].SelectedItem=1;combos[2].SelectedItem=0;
                Reconfirm();
                Change(()=>combos[1].SelectedItem=100);
                Change(()=>combos[2].SelectedItem=2);
                Change(()=>combos[3].SelectedIndex=1);
                Change(()=>evidence.IsChecked=true);
                Change(()=>evidence.IsChecked=false);
                Change(()=>combos[0].SelectedIndex=2); // SBI: both derived fields change too.
                if(combos[1].IsEnabled||combos[2].IsEnabled||!Equals(combos[1].SelectedItem,1)||!Equals(combos[2].SelectedItem,4))
                    throw new InvalidOperationException("SBI profile constraints changed");
            }
            finally{selection=previousSelection;preview=previousPreview;}
        }
        var readiness=AcceptanceReadiness.Build(preview!);
        ReadinessScreen(readiness,"synthetic.xlsx",null,Home);
        if(step!=2||actions.Children.OfType<Button>().Count(b=>b.Content.ToString()=="期首・移管資料確認表をExcel保存")!=1)
            throw new InvalidOperationException("readiness export entry");
        ClickLabel("前の画面に戻る");if(step!=1)throw new InvalidOperationException("readiness back");
        var moveDay=new DateOnly(2025,7,1);
        var nativeMove=new NativePreview([new("X","Synthetic move","X",2,100,100)],
            [new("X","Synthetic move","特定口座","JPY",null,moveDay,"お引出し",null,null,40,null,null,"","","synthetic.pdf","1",100),
             new("X","Synthetic move","一般口座","JPY",null,moveDay,"お預り",40,null,null,null,null,"","","synthetic.pdf","2",101)],
            [new(new(2025,1,1),"X","Synthetic move",100,"","","","synthetic.pdf","1"),
             new(new(2025,12,31),"X","Synthetic move",100,"","","","synthetic.pdf","3")])
            {CheckComplete=true,Checks=[new(new(2025,12,31),"X",100,0,100,100,0,100)]};
        var compactMove=nativeMove with {
            Securities=[nativeMove.Securities[0] with {TradeCount=3,Closing=90}],
            Rows=nativeMove.Rows.Append(new NativeTrade("X","Synthetic move","一般口座","JPY",moveDay.AddDays(1),moveDay.AddDays(2),"売",null,null,10,null,1500,"","","synthetic.pdf","3",102)).ToArray(),
            Holdings=[nativeMove.Holdings[0],nativeMove.Holdings[1] with {Quantity=90}],
            Checks=[new(new(2025,12,31),"X",100,-10,90,100,-10,90)]};
        var compactSnapshot=InternalSnapshot.Capture("synthetic-compact",compactMove,"X",new(0,0,0),new(100,12000,12000),
            [new(100,101,moveDay,4800,4800,"synthetic confirmed basis")],[],true);
        var compactBook=ReferenceReports.BuildInternal(compactSnapshot);
        var compactDocument=ReportPrint.Create(compactBook);
        if(compactBook.Pages.Count!=2||compactBook.Pages[1].Rows.Length!=2||compactDocument.Pages.Count!=2)
            throw new InvalidOperationException("internal compact pagination");
        for(int i=0;i<compactDocument.Pages.Count;i++)
        {
            var page=compactDocument.Pages[i].GetPageRoot(false);
            if(page==null||Math.Abs(page.Width-793.7008)>1||Math.Abs(page.Height-1122.5197)>1)
                throw new InvalidOperationException("internal compact A4 dimensions");
        }
        var bondSource=nativeMove with {Rows=nativeMove.Rows.Select(t=>t with {Currency="USD"}).ToArray()};
        NativeStep(bondSource);
        ((StackPanel)content.Content).Children.OfType<DataGrid>().First().SelectedItem=bondSource.Securities[0];
        ClickLabel("選択銘柄の外国債券を確認する");
        if(step!=3)throw new InvalidOperationException("Source amount display: bond input navigation");
        CurrencyDetailSmoke.Raw(((StackPanel)content.Content).Children.OfType<DataGrid>().Single(),"原本円貨額","原本外貨額",FontSize);
        NativeStep(nativeMove);
        var nativePanel=(StackPanel)content.Content;
        var rawTab=nativePanel.Children.OfType<TabControl>().Single().Items.OfType<TabItem>().Single(t=>Equals(t.Header,"統合取引明細"));
        CurrencyDetailSmoke.Raw((DataGrid)rawTab.Content,"円貨金額","外貨金額",FontSize);
        var moveButton=actions.Children.OfType<Button>().Single(x=>x.Content.ToString()=="選択銘柄の内部移管を確認する");
        if(moveButton.IsEnabled)throw new InvalidOperationException("internal transfer selection gate");
        nativePanel.Children.OfType<DataGrid>().First().SelectedItem=nativeMove.Securities[0];
        ClickLabel("選択銘柄の内部移管を確認する");
        if(step!=4)throw new InvalidOperationException("internal transfer input");
        IEnumerable<TextBox> Fields(Panel panel)
        {
            foreach(var child in panel.Children)
            {
                if(child is TextBox box)yield return box;
                if(child is StackPanel or WrapPanel)foreach(var field in Fields((Panel)child))yield return field;
            }
        }
        var fields=Fields((StackPanel)content.Content).ToArray();
        if(fields.Length!=6||fields.Any(x=>x.Text.Length!=0))throw new InvalidOperationException("internal evidence fields must start blank");
        string[] values=["0","0","100","12000","4800","synthetic confirmed basis"];
        for(int i=0;i<values.Length;i++)fields[i].Text=values[i];
        ClickLabel("確認済み内部移管を参考計算する");
        if(step!=4)throw new InvalidOperationException("internal confirmation gate");
        ((StackPanel)content.Content).Children.OfType<CheckBox>().Single().IsChecked=true;
        ClickLabel("確認済み内部移管を参考計算する");
        if(step!=5||((StackPanel)content.Content).Children.OfType<DataGrid>().Count()!=2)throw new InvalidOperationException("internal transfer result");
        var transferGrids=((StackPanel)content.Content).Children.OfType<DataGrid>().ToArray();
        var summaryUnit=transferGrids[0].Columns.OfType<DataGridTextColumn>().Single(c=>c.SortMemberPath=="PerQuantityUnitText");
        var detailGeneral=transferGrids[1].Columns.OfType<DataGridTextColumn>().Single(c=>c.SortMemberPath=="GeneralUnitText");
        var detailSpecific=transferGrids[1].Columns.OfType<DataGridTextColumn>().Single(c=>c.SortMemberPath=="SpecificUnitText");
        string UnitText(object row,string property)=>(string)(row.GetType().GetProperty(property)?.GetValue(row)??throw new InvalidOperationException("missing reference unit"));
        var displayRows=transferGrids[0].ItemsSource.Cast<object>().ToArray();
        var eventRows=transferGrids[1].ItemsSource.Cast<object>().ToArray();
        if(summaryUnit.CanUserSort||detailGeneral.CanUserSort||detailSpecific.CanUserSort||
           UnitText(displayRows[0],"PerQuantityUnitText")!="120"||UnitText(displayRows[1],"PerQuantityUnitText")!="120"||
           UnitText(eventRows[0],"GeneralUnitText")!="120"||UnitText(eventRows[0],"SpecificUnitText")!="120")
            throw new InvalidOperationException("internal account reference unit columns");

        ((StackPanel)content.Content).Children.OfType<TextBox>().Single().Text="synthetic-move";
        ClickLabel("A4まとめ表・明細／Excel");
        if(step!=5||title.Text!="A4縦の帳票プレビュー"||!((Button)actions.Children[0]).IsEnabled)
            throw new InvalidOperationException("internal transfer report preview: "+string.Join(" / ",((StackPanel)content.Content).Children.OfType<TextBlock>().Select(x=>x.Text)));
        var moveDoc=((StackPanel)content.Content).Children.OfType<DocumentViewer>().Single().Document as System.Windows.Documents.FixedDocument
            ??throw new InvalidOperationException("internal transfer fixed document missing");
        if(moveDoc.Pages.Count!=2)throw new InvalidOperationException("internal transfer page count "+moveDoc.Pages.Count);
        // DocumentViewer can negotiate paginator PageSize. The actual fixed pages,
        // not the viewer's suggested pagination size, must remain ISO A4 portrait.
        for(int i=0;i<moveDoc.Pages.Count;i++)
        {
            var fixedPage=moveDoc.Pages[i].GetPageRoot(false);
            if(fixedPage==null||Math.Abs(fixedPage.Width-793.7008)>1||Math.Abs(fixedPage.Height-1122.5197)>1)
                throw new InvalidOperationException("internal transfer fixed A4 page dimensions");
        }
        ClickLabel("計算結果へ戻る");
        if(((StackPanel)content.Content).Children.OfType<TextBox>().Single().Text!="synthetic-move")
            throw new InvalidOperationException("internal report customer draft preserved");
        ClickLabel("確認入力へ戻る");
        if(step!=4||!Fields((StackPanel)content.Content).Select(x=>x.Text).SequenceEqual(values)||((StackPanel)content.Content).Children.OfType<CheckBox>().Single().IsChecked==true)
            throw new InvalidOperationException("internal transfer back preserves fields without confirmation");
        var foreignMove=compactMove with {Rows=compactMove.Rows.Select(t=>t with {Currency="USD",ForeignAmount=t.Kind=="売"?10:null,YenAmount=null}).ToArray()};
        var foreignBasis=new InternalBasis[]{new(100,101,moveDay,40,4800,"synthetic transfer evidence")};
        var publicQuotes=new FxQuote[]{new(moveDay.AddDays(1),"USD",151,149,150)};
        InternalInput(foreignMove,"X",new(0,0,0),new(100,100,12000),foreignBasis,publicQuotes);
        var fxPanel=(StackPanel)content.Content;
        CurrencyDetailSmoke.Raw(fxPanel.Children.OfType<DataGrid>().Single(g=>g.Columns.Any(c=>Equals(c.Header,"円貨額"))),"円貨額","外貨額",FontSize);
        var editor=(StackPanel)fxPanel.Children.OfType<Expander>().Single().Content;
        var selector=editor.Children.OfType<StackPanel>().SelectMany(x=>x.Children.OfType<ComboBox>()).Single();
        var rateInputs=Fields(editor).ToArray();
        if(selector.SelectedIndex!=0||rateInputs.Length!=2||rateInputs.Any(x=>x.IsEnabled))
            throw new InvalidOperationException("internal FX default auto and protected fields");
        var fxConfirm=fxPanel.Children.OfType<CheckBox>().Single();
        fxConfirm.IsChecked=true;selector.SelectedItem="TTM";
        if(fxConfirm.IsChecked==true||rateInputs.Any(x=>!x.IsEnabled))
            throw new InvalidOperationException("internal FX editing resets confirmation");
        fxConfirm.IsChecked=true;ClickLabel("確認済み内部移管を参考計算する");
        if(step!=4)throw new InvalidOperationException("internal FX missing evidence gate");
        rateInputs[1].Text="synthetic TTM evidence";fxConfirm.IsChecked=true;
        ClickLabel("確認済み内部移管を参考計算する");
        if(step!=5)throw new InvalidOperationException("internal TTM navigation");
        CurrencyDetailSmoke.Transfer((StackPanel)content.Content,"USD");
        var fxResult=((StackPanel)content.Content).Children.OfType<DataGrid>().Last().ItemsSource.Cast<FxResolution>().Single();
        if(fxResult.Type!=FxType.TTM||fxResult.Rate!=150||fxResult.Yen!=1500||!fxResult.Source.Contains("synthetic TTM evidence"))
            throw new InvalidOperationException("internal TTM displayed calculation");
        ClickLabel("確認入力へ戻る");
        fxPanel=(StackPanel)content.Content;editor=(StackPanel)fxPanel.Children.OfType<Expander>().Single().Content;
        selector=editor.Children.OfType<StackPanel>().SelectMany(x=>x.Children.OfType<ComboBox>()).Single();
        rateInputs=Fields(editor).ToArray();fxConfirm=fxPanel.Children.OfType<CheckBox>().Single();
        if(selector.SelectedItem?.ToString()!="TTM"||rateInputs[1].Text!="synthetic TTM evidence"||fxConfirm.IsChecked==true)
            throw new InvalidOperationException("internal FX back restores choices not confirmation");
        rateInputs[0].Text="145.25";rateInputs[1].Text="synthetic manual evidence";fxConfirm.IsChecked=true;
        ClickLabel("確認済み内部移管を参考計算する");
        if(step!=5)throw new InvalidOperationException("internal manual FX navigation");
        fxResult=((StackPanel)content.Content).Children.OfType<DataGrid>().Last().ItemsSource.Cast<FxResolution>().Single();
        if(fxResult.Yen!=1452.5m||fxResult.Rate!=145.25m||!fxResult.Source.Contains("synthetic manual evidence"))
            throw new InvalidOperationException("internal manual FX displayed calculation");
        ((StackPanel)content.Content).Children.OfType<TextBox>().Single().Text="synthetic-fx-move";
        ClickLabel("A4まとめ表・明細／Excel");
        if(title.Text!="A4縦の帳票プレビュー"||!((Button)actions.Children[0]).IsEnabled)
            throw new InvalidOperationException("internal manual FX report preview");
        ClickLabel("計算結果へ戻る");ClickLabel("確認入力へ戻る");
        fxPanel=(StackPanel)content.Content;editor=(StackPanel)fxPanel.Children.OfType<Expander>().Single().Content;
        rateInputs=Fields(editor).ToArray();
        if(rateInputs[0].Text!="145.25"||rateInputs[1].Text!="synthetic manual evidence")
            throw new InvalidOperationException("internal manual FX report roundtrip");
        var groupedMove=compactMove with {
            Securities=[compactMove.Securities[0] with {TradeCount=5}],
            Rows=[compactMove.Rows[0] with {Sell=15},compactMove.Rows[1] with {Buy=10},
                compactMove.Rows[0] with {Row=103,Sell=25},compactMove.Rows[1] with {Row=104,Buy=30},compactMove.Rows[2]]};
        NativeStep(groupedMove);
        var manualButton=actions.Children.OfType<Button>().Single(x=>x.Content.ToString()=="選択銘柄の移管明細を手動で組み合わせる");
        if(manualButton.IsEnabled)throw new InvalidOperationException("manual grouping selection gate");
        ((StackPanel)content.Content).Children.OfType<DataGrid>().First().SelectedItem=groupedMove.Securities[0];
        ClickLabel("選択銘柄の移管明細を手動で組み合わせる");
        if(step!=4)throw new InvalidOperationException("manual grouping screen");
        StackPanel GroupPanel()=>((StackPanel)content.Content).Children.OfType<StackPanel>().Single(x=>x.Children.OfType<DataGrid>().Count()==2);
        var groupPanel=GroupPanel();
        var groupGrids=groupPanel.Children.OfType<DataGrid>().ToArray();
        var groupAdd=groupPanel.Children.OfType<Button>().Single(x=>x.Content.ToString()=="選択した明細を1組にする");
        var groupConfirm=((StackPanel)content.Content).Children.OfType<CheckBox>().Single();
        var openingFields=Fields((StackPanel)content.Content).ToArray();
        if(openingFields.Length!=4||openingFields.Any(x=>x.Text!=""))throw new InvalidOperationException("manual grouping blank opening");
        string[] groupOpening=["0","0","100","12000"];
        for(int i=0;i<4;i++)openingFields[i].Text=groupOpening[i];
        groupConfirm.IsChecked=true;
        ClickLabel("確認済み内部移管を参考計算する");
        if(step!=4)throw new InvalidOperationException("manual grouping incomplete coverage blocked");
        groupGrids[0].SelectedItems.Add(groupGrids[0].Items[0]);
        groupGrids[1].SelectedItems.Add(groupGrids[1].Items[0]);
        groupAdd.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        if(groupGrids.Any(x=>x.Items.Count!=2)||Fields(groupPanel).Any())
            throw new InvalidOperationException("manual grouping mismatch rejected");
        foreach(var grid in groupGrids){grid.SelectedItems.Clear();foreach(var item in grid.Items)grid.SelectedItems.Add(item);}
        groupAdd.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        if(groupGrids.Any(x=>x.Items.Count!=0)||groupConfirm.IsChecked==true||Fields(groupPanel).Count()!=2)
            throw new InvalidOperationException("manual grouping selected rows reserved");
        var remove=groupPanel.Children.OfType<StackPanel>().SelectMany(x=>x.Children.OfType<StackPanel>()).SelectMany(x=>x.Children.OfType<Button>()).Single(x=>x.Content.ToString()=="この組合せを解除");
        remove.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        if(groupGrids.Any(x=>x.Items.Count!=2)||Fields(groupPanel).Any())throw new InvalidOperationException("manual grouping release returns rows");
        foreach(var grid in groupGrids)foreach(var item in grid.Items)grid.SelectedItems.Add(item);
        groupAdd.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        var groupCosts=Fields(groupPanel).ToArray();
        groupCosts[0].Text="4800";groupCosts[1].Text="synthetic group evidence";groupConfirm.IsChecked=true;
        ClickLabel("確認済み内部移管を参考計算する");
        if(step!=5||title.Text!="内部移管を含む参考計算結果")throw new InvalidOperationException("manual grouping calculation navigation");
        ((StackPanel)content.Content).Children.OfType<TextBox>().Single().Text="synthetic-group-move";
        ClickLabel("A4まとめ表・明細／Excel");
        if(title.Text!="A4縦の帳票プレビュー"||!((Button)actions.Children[0]).IsEnabled)throw new InvalidOperationException("manual grouping report");
        ClickLabel("計算結果へ戻る");ClickLabel("確認入力へ戻る");
        groupPanel=GroupPanel();
        if(!Fields(groupPanel).Select(x=>x.Text).SequenceEqual(new[]{"4800","synthetic group evidence"})||
            groupPanel.Children.OfType<DataGrid>().Any(x=>x.Items.Count!=0)||((StackPanel)content.Content).Children.OfType<CheckBox>().Single().IsChecked==true)
            throw new InvalidOperationException("manual grouping report back retains rows and basis without confirmation");
        var mixedMoveFixture=compactMove with {
            Securities=[compactMove.Securities[0] with {TradeCount=4,Closing=110}],
            Rows=[..compactMove.Rows,compactMove.Rows[1] with {Row=105,Buy=20,SettlementDate=moveDay.AddDays(10)}],
            Holdings=[compactMove.Holdings[0],compactMove.Holdings[1] with {Quantity=110}],
            Checks=[new(new(2025,12,31),"X",100,10,110,100,10,110)]};
        NativeStep(mixedMoveFixture);
        var mixedButton=actions.Children.OfType<Button>().Single(x=>x.Content.ToString()=="選択銘柄の内部・外部移管を確認する");
        if(mixedButton.IsEnabled)throw new InvalidOperationException("mixed transfer selection gate");
        ((StackPanel)content.Content).Children.OfType<DataGrid>().First().SelectedItem=mixedMoveFixture.Securities[0];
        ClickLabel("選択銘柄の内部・外部移管を確認する");
        if(step!=4)throw new InvalidOperationException("mixed transfer input navigation");
        var mixedPanel=(StackPanel)content.Content;
        var mixedFields=Fields(mixedPanel).ToArray();
        string[] mixedValues=["0","0","100","12000","4800","synthetic internal basis","2200","synthetic external basis","synthetic external counterparty"];
        if(mixedFields.Length!=mixedValues.Length||mixedFields.Any(x=>x.Text!=""))throw new InvalidOperationException("mixed transfer blank evidence");
        for(int i=0;i<mixedValues.Length-1;i++)mixedFields[i].Text=mixedValues[i];
        var mixedConfirm=mixedPanel.Children.OfType<CheckBox>().Single();mixedConfirm.IsChecked=true;
        ClickLabel("確認済み内部移管を参考計算する");
        if(step!=4)throw new InvalidOperationException("mixed missing counterparty blocked");
        mixedFields[^1].Text=mixedValues[^1];mixedConfirm.IsChecked=true;
        ClickLabel("確認済み内部移管を参考計算する");
        if(step!=5||title.Text!="内部・外部移管を含む参考計算結果")throw new InvalidOperationException("mixed transfer result navigation");
        ((StackPanel)content.Content).Children.OfType<TextBox>().Single().Text="synthetic-mixed";
        ClickLabel("A4まとめ表・明細／Excel");
        if(title.Text!="A4縦の帳票プレビュー")throw new InvalidOperationException("mixed report preview");
        ClickLabel("計算結果へ戻る");ClickLabel("確認入力へ戻る");
        mixedPanel=(StackPanel)content.Content;
        if(!Fields(mixedPanel).Select(x=>x.Text).SequenceEqual(mixedValues)||mixedPanel.Children.OfType<CheckBox>().Single().IsChecked==true)
            throw new InvalidOperationException("mixed input and report round trip");
        mixedPanel.Children.OfType<CheckBox>().Single().IsChecked=true;
        ClickLabel("確認済み内部移管を参考計算する");
        if(step!=5)throw new InvalidOperationException("mixed general comparison source result");
        ((StackPanel)content.Content).Children.OfType<TextBox>().Single().Text="synthetic-mixed";
        ClickLabel("一般口座の取得単価を比較する");
        if(title.Text!="一般口座の取得単価比較")throw new InvalidOperationException("mixed general comparison navigation");
        var comparisonPanel=(StackPanel)content.Content;
        var comparisonSelectors=comparisonPanel.Children.OfType<ComboBox>().ToArray();
        var comparisonConfirm=comparisonPanel.Children.OfType<CheckBox>().Last();
        comparisonSelectors[0].SelectedIndex=0;
        var comparisonPrint=actions.Children.OfType<Button>().Single(x=>x.Content.ToString()=="一般口座比較帳票・Excel");
        ClickLabel("一般口座の商品別比較を計算する");
        if(comparisonPrint.IsEnabled)throw new InvalidOperationException("mixed general comparison confirmation required");
        comparisonConfirm.IsChecked=true;ClickLabel("一般口座の商品別比較を計算する");
        var comparisonGrid=comparisonPanel.Children.OfType<StackPanel>().SelectMany(x=>x.Children.OfType<DataGrid>()).First();
        var comparisonYear=comparisonGrid.ItemsSource.Cast<SpecialGeneralYear>().Single();
        if(comparisonYear.Quantity!=50||comparisonYear.YenCost!=5800||comparisonYear.Unit!=116||!comparisonPrint.IsEnabled)
            throw new InvalidOperationException("mixed general comparison displayed unit");
        comparisonSelectors[3].SelectedIndex=1;
        if(comparisonConfirm.IsChecked==true||comparisonPrint.IsEnabled)throw new InvalidOperationException("mixed general comparison change invalidates result");
        comparisonConfirm.IsChecked=true;ClickLabel("一般口座の商品別比較を計算する");
        ClickLabel("一般口座比較帳票・Excel");
        if(title.Text!="A4縦の帳票プレビュー")throw new InvalidOperationException("mixed general comparison report");
        ClickLabel("計算結果へ戻る");
        if(title.Text!="一般口座の取得単価比較")throw new InvalidOperationException("mixed general comparison report return");
        comparisonPanel=(StackPanel)content.Content;
        comparisonSelectors=comparisonPanel.Children.OfType<ComboBox>().ToArray();
        if(comparisonSelectors[0].SelectedIndex!=0||comparisonSelectors[3].SelectedIndex!=1||
            comparisonPanel.Children.OfType<CheckBox>().Last().IsChecked==true||
            actions.Children.OfType<Button>().Single(x=>x.Content.ToString()=="一般口座の商品別比較を顧客別保存").IsEnabled)
            throw new InvalidOperationException("general comparison report restores rule but requires renewed confirmation");
        var corporateFixture=compactMove with {
            Securities=[compactMove.Securities[0] with {Opening=120,Closing=230}],
            Rows=[compactMove.Rows[0] with {Kind="お預り",Buy=100,Sell=null,Note="株式分割追加発行"},compactMove.Rows[1] with {Buy=20,Note="株式分割追加発行"},compactMove.Rows[2]],
            Holdings=[compactMove.Holdings[0] with {Quantity=120},compactMove.Holdings[1] with {Quantity=230}],
            Checks=[new(new(2025,12,31),"X",120,110,230,120,110,230)]};
        NativeStep(corporateFixture);
        var corporateButton=actions.Children.OfType<Button>().Single(x=>x.Content.ToString()=="選択銘柄の株式分割・併合を確認する");
        if(corporateButton.IsEnabled)throw new InvalidOperationException("corporate action selection gate");
        ((StackPanel)content.Content).Children.OfType<DataGrid>().First().SelectedItem=corporateFixture.Securities[0];
        ClickLabel("選択銘柄の株式分割・併合を確認する");
        if(step!=4||title.Text!="株式分割・併合を確認する")throw new InvalidOperationException("corporate action input navigation");
        var corporatePanel=(StackPanel)content.Content;var corporateBoxes=Fields(corporatePanel).ToArray();
        string[] corporateValues=["20","2000","100","12000","2","1","40","200","synthetic ratio notice"];
        if(corporateBoxes.Length!=corporateValues.Length||corporateBoxes.Any(x=>x.Text!=""))throw new InvalidOperationException("corporate action evidence starts blank");
        for(int i=0;i<corporateValues.Length;i++)corporateBoxes[i].Text=corporateValues[i];
        ClickLabel("確認済み株式分割・併合を参考計算する");
        if(step!=4)throw new InvalidOperationException("corporate action confirmation required");
        var corporateConfirm=corporatePanel.Children.OfType<CheckBox>().Single();corporateConfirm.IsChecked=true;
        corporateBoxes[4].Text="3";if(corporateConfirm.IsChecked==true)throw new InvalidOperationException("corporate action edit resets confirmation");
        corporateConfirm.IsChecked=true;ClickLabel("確認済み株式分割・併合を参考計算する");
        if(step!=4)throw new InvalidOperationException("corporate action wrong ratio blocked");
        corporateBoxes[4].Text="2";corporateConfirm.IsChecked=true;ClickLabel("確認済み株式分割・併合を参考計算する");
        if(step!=5||title.Text!="株式分割・併合を含む参考計算結果")throw new InvalidOperationException("corporate action result navigation");
        ((StackPanel)content.Content).Children.OfType<TextBox>().Single().Text="synthetic-corporate-ui";
        ClickLabel("A4まとめ表・明細／Excel");
        if(title.Text!="A4縦の帳票プレビュー")throw new InvalidOperationException("corporate action report preview");
        ClickLabel("計算結果へ戻る");ClickLabel("確認入力へ戻る");
        corporatePanel=(StackPanel)content.Content;
        if(!Fields(corporatePanel).Select(x=>x.Text).SequenceEqual(corporateValues)||corporatePanel.Children.OfType<CheckBox>().Single().IsChecked==true)throw new InvalidOperationException("corporate action report back retains evidence without confirmation");
        var externalMove=compactMove with {
            Securities=[compactMove.Securities[0] with {TradeCount=2,Opening=20,Closing=50}],
            Rows=[compactMove.Rows[1] with {Currency="USD"},compactMove.Rows[2] with {Currency="USD",ForeignAmount=10,YenAmount=null}],
            Holdings=[compactMove.Holdings[0] with {Quantity=20},compactMove.Holdings[1] with {Quantity=50}],
            Checks=[new(new(2025,12,31),"X",20,30,50,20,30,50)]};
        NativeStep(externalMove);
        var externalButton=actions.Children.OfType<Button>().Single(x=>x.Content.ToString()=="選択銘柄の外部入出庫を確認する");
        if(externalButton.IsEnabled)throw new InvalidOperationException("external FX selection gate");
        ((StackPanel)content.Content).Children.OfType<DataGrid>().First().SelectedItem=externalMove.Securities[0];
        ClickLabel("選択銘柄の外部入出庫を確認する");
        if(step!=4)throw new InvalidOperationException("external FX input navigation");
        var extPanel=(StackPanel)content.Content;
        var extFields=Fields(extPanel).ToArray();
        if(extFields.Length!=11||extFields.Any(x=>x.Text!=""))throw new InvalidOperationException("external FX evidence fields blank");
        string[] extValues=["20","2000","20","0","0","0","4000","40","synthetic basis document","synthetic counterparty document","synthetic-external"];
        for(int i=0;i<extValues.Length;i++)extFields[i].Text=extValues[i];
        var extConfirm=extPanel.Children.OfType<CheckBox>().Single();extConfirm.IsChecked=true;
        ClickLabel("確認済みデータで参考計算する");
        if(step!=4)throw new InvalidOperationException("external FX missing public quote gate");
        var extFixture=ExternalSnapshot.CaptureWithFx("synthetic-external",externalMove,"X",new(20,20,2000),new(0,0,0),
            [new ExternalBasis(101,moveDay,4000,"synthetic basis document","synthetic counterparty document"){ForeignCost=40}],publicQuotes,true);
        ExternalInput(externalMove,"X",extFixture);
        extPanel=(StackPanel)content.Content;extFields=Fields(extPanel).ToArray();
        extConfirm=extPanel.Children.OfType<CheckBox>().Single();
        if(!extFields.Select(x=>x.Text).SequenceEqual(extValues)||extConfirm.IsChecked==true)
            throw new InvalidOperationException("external FX restore source fields");
        extConfirm.IsChecked=true;extFields[9].Text="";
        if(extConfirm.IsChecked==true)throw new InvalidOperationException("external FX evidence edit resets confirmation");
        extConfirm.IsChecked=true;ClickLabel("確認済みデータで参考計算する");
        if(step!=4)throw new InvalidOperationException("external FX missing counterparty evidence gate");
        extFields[9].Text=extValues[9];extConfirm.IsChecked=true;
        ClickLabel("確認済みデータで参考計算する");
        if(step!=5||title.Text!="外部入出庫を含む参考計算結果")throw new InvalidOperationException("external FX result navigation");
        CurrencyDetailSmoke.Transfer((StackPanel)content.Content,"USD");
        var extRate=((StackPanel)content.Content).Children.OfType<DataGrid>().Last().ItemsSource.Cast<FxResolution>().Single();
        if(extRate.Rate!=149||extRate.Yen!=1490)throw new InvalidOperationException("external FX displayed result");
        ClickLabel("A4まとめ表・明細／Excel");
        if(title.Text!="A4縦の帳票プレビュー"||!((Button)actions.Children[0]).IsEnabled)
            throw new InvalidOperationException("external FX report preview");
        ClickLabel("計算結果へ戻る");ClickLabel("確認入力へ戻る");
        extPanel=(StackPanel)content.Content;
        if(!Fields(extPanel).Select(x=>x.Text).SequenceEqual(extValues)||extPanel.Children.OfType<CheckBox>().Single().IsChecked==true)
            throw new InvalidOperationException("external FX report input round trip");
        var extEditor=(StackPanel)extPanel.Children.OfType<Expander>().Single().Content;
        var extSelector=extEditor.Children.OfType<ComboBox>().Single();
        var extRateFields=Fields(extEditor).ToArray();
        extConfirm=extPanel.Children.OfType<CheckBox>().Single();
        if(extSelector.SelectedIndex!=0||extRateFields.Any(x=>x.IsEnabled))throw new InvalidOperationException("external override auto default");
        extConfirm.IsChecked=true;extSelector.SelectedItem="TTM";
        if(extConfirm.IsChecked==true||extRateFields.Any(x=>!x.IsEnabled))throw new InvalidOperationException("external TTM confirmation reset");
        extConfirm.IsChecked=true;ClickLabel("確認済みデータで参考計算する");
        if(step!=4)throw new InvalidOperationException("external TTM missing evidence blocked");
        extRateFields[1].Text="synthetic external TTM";extConfirm.IsChecked=true;
        ClickLabel("確認済みデータで参考計算する");
        if(step!=5)throw new InvalidOperationException("external TTM navigation");
        extRate=((StackPanel)content.Content).Children.OfType<DataGrid>().Last().ItemsSource.Cast<FxResolution>().Single();
        if(extRate.Type!=FxType.TTM||extRate.Yen!=1500||!extRate.Source.Contains("synthetic external TTM"))throw new InvalidOperationException("external TTM calculation");
        ClickLabel("確認入力へ戻る");
        extPanel=(StackPanel)content.Content;extEditor=(StackPanel)extPanel.Children.OfType<Expander>().Single().Content;
        extSelector=extEditor.Children.OfType<ComboBox>().Single();extRateFields=Fields(extEditor).ToArray();extConfirm=extPanel.Children.OfType<CheckBox>().Single();
        if(extSelector.SelectedItem?.ToString()!="TTM"||extRateFields[1].Text!="synthetic external TTM"||extConfirm.IsChecked==true)throw new InvalidOperationException("external TTM restored");
        extRateFields[0].Text="145.25";extRateFields[1].Text="synthetic external manual";extConfirm.IsChecked=true;
        ClickLabel("確認済みデータで参考計算する");
        if(step!=5)throw new InvalidOperationException("external manual navigation");
        extRate=((StackPanel)content.Content).Children.OfType<DataGrid>().Last().ItemsSource.Cast<FxResolution>().Single();
        if(extRate.Rate!=145.25m||extRate.Yen!=1452.5m||!extRate.Source.Contains("synthetic external manual"))throw new InvalidOperationException("external manual calculation");
        ClickLabel("A4まとめ表・明細／Excel");
        if(title.Text!="A4縦の帳票プレビュー")throw new InvalidOperationException("external manual report");
        ClickLabel("計算結果へ戻る");ClickLabel("確認入力へ戻る");
        extPanel=(StackPanel)content.Content;extEditor=(StackPanel)extPanel.Children.OfType<Expander>().Single().Content;
        extRateFields=Fields(extEditor).ToArray();extConfirm=extPanel.Children.OfType<CheckBox>().Single();
        if(!extRateFields.Select(x=>x.Text).SequenceEqual(new[]{"145.25","synthetic external manual"})||extConfirm.IsChecked==true)throw new InvalidOperationException("external manual input round trip");
        extConfirm.IsChecked=true;ClickLabel("確認済みデータで参考計算する");
        if(step!=5)throw new InvalidOperationException("external manual replay without public quotes");
        // Standalone no-trade flow after explicit original-source confirmation.
        var holdStart=new DateOnly(2023,6,30);var holdEnd=new DateOnly(2026,9,30);
        var holdNative=new NativePreview([new("Z","Synthetic holding","Z",0,100,100)],[],
            [new(holdStart,"Z","Synthetic holding",100,"100","","","synthetic.pdf","1"),new(holdEnd,"Z","Synthetic holding",100,"100","","","synthetic.pdf","2")])
            {CheckComplete=true,Checks=[new(holdEnd,"Z",100,0,100,100,0,100)]};
        preview=NativeCalculation.PrepareHolding(holdNative,"Z","JPY",true);
        selection=null;openings.Clear();openingEvidence=[];continuationParent=null;basisCarry=[];demo=false;
        ScopeStep();
        var holdingScope=(StackPanel)content.Content;
        if(holdingScope.Children.OfType<DatePicker>().Any(x=>x.IsEnabled)||holdingScope.Children.OfType<CheckBox>().Any(x=>x.IsEnabled||x.IsChecked!=true))
            throw new InvalidOperationException("holding scope fixed");
        ClickLabel("期首残高の入力へ");
        if(step!=4)throw new InvalidOperationException("holding bypasses empty trade preview");
        var holdPanel=(StackPanel)content.Content;var holdFields=Fields(holdPanel).ToArray();
        var holdConfirm=holdPanel.Children.OfType<CheckBox>().Single();
        if(holdFields.Length!=4||holdConfirm.IsChecked==true)throw new InvalidOperationException("holding inputs not confirmed");
        string[] holdValues=["40","8000","60","9000"];
        for(int i=0;i<holdValues.Length;i++)holdFields[i].Text=holdValues[i];
        ClickLabel("無取引保有の参考取得費を計算する");
        if(step!=4)throw new InvalidOperationException("holding confirmation required");
        holdConfirm.IsChecked=true;ClickLabel("無取引保有の参考取得費を計算する");
        if(step!=5||title.Text!="参考取得費の計算結果"||actions.Children.OfType<Button>().Any(x=>x.Content.ToString()=="為替確認に戻る"))
            throw new InvalidOperationException("holding bypasses FX");
        var holdAccounts=((StackPanel)content.Content).Children.OfType<DataGrid>().First().ItemsSource.Cast<AccountSummary>().ToArray();
        if(holdAccounts.Single(x=>x.Key.Account==Account.General).UnitCost!=200||holdAccounts.Single(x=>x.Key.Account==Account.Specific).Quantity!=60)
            throw new InvalidOperationException("holding account allocation");
        ClickLabel("期首入力に戻る");
        if(((StackPanel)content.Content).Children.OfType<CheckBox>().Single().IsChecked==true||!Fields((StackPanel)content.Content).Select(x=>x.Text).SequenceEqual(holdValues))
            throw new InvalidOperationException("holding back preserves inputs and renews confirmation");
        ClickLabel("対象選択に戻る");
        if(step!=2)throw new InvalidOperationException("holding back scope");
        Home();
        ClickLabel("特殊取引の年度引継ぎ");
        if(title.Text!="特殊取引の年度引継ぎ"||step!=2)throw new InvalidOperationException("special annual home navigation");
        var annualPanel=(StackPanel)content.Content;
        var annualSelectors=annualPanel.Children.OfType<ComboBox>().ToArray();
        var annualActions=actions.Children.OfType<Button>().Where(x=>x.Content.ToString()!="最初に戻る").ToArray();
        if(annualSelectors.Length!=2||annualSelectors.Any(x=>x.IsEnabled)||annualActions.Length!=4||annualActions.Any(x=>x.IsEnabled))
            throw new InvalidOperationException("special annual no history selection gate");
        annualPanel.Children.OfType<TextBox>().Single().Text="synthetic-annual";
        annualPanel.Children.OfType<CheckBox>().Single().IsChecked=true;
        if(annualActions.Any(x=>x.IsEnabled))throw new InvalidOperationException("special annual confirmation alone cannot save");
        annualPanel.Children.OfType<Button>().Single(x=>x.Content.ToString()=="複数銘柄を一括引継ぎ").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        if(title.Text!="複数銘柄の年度引継ぎ"||step!=2)throw new InvalidOperationException("multi security annual navigation");
        var batchPanel=(StackPanel)content.Content;
        var batchCheck=actions.Children.OfType<Button>().Single(x=>x.Content.ToString()=="全銘柄の引継ぎを照合");
        var batchSave=actions.Children.OfType<Button>().Single(x=>x.Content.ToString()=="全銘柄の年度引継ぎを一括保存");
        batchPanel.Children.OfType<CheckBox>().Single().IsChecked=true;
        if(batchCheck.IsEnabled||batchSave.IsEnabled||batchPanel.Children.OfType<ComboBox>().Any(x=>x.IsEnabled))
            throw new InvalidOperationException("multi security annual empty selection blocked");
        ClickLabel("年度引継ぎの選択へ戻る");
        if(title.Text!="特殊取引の年度引継ぎ")throw new InvalidOperationException("multi security annual back");
        ClickLabel("最初に戻る");
        if(step!=1)throw new InvalidOperationException("special annual home back");
        ClickLabel("一般口座の取得単価一覧");
        if(title.Text!="一般口座の取得単価一覧"||step!=2)throw new InvalidOperationException("customer units home navigation");
        var unitsPanel=(StackPanel)content.Content;
        var unitsCheck=actions.Children.OfType<Button>().Single(x=>x.Content.ToString()=="選択銘柄の取得単価を照合");
        var unitsReport=actions.Children.OfType<Button>().Single(x=>x.Content.ToString()=="一般口座取得単価一覧 A4・Excel");
        unitsPanel.Children.OfType<DatePicker>().Single().SelectedDate=new DateTime(2025,12,31);
        unitsPanel.Children.OfType<TextBox>().Single().Text="synthetic-units";
        unitsPanel.Children.OfType<CheckBox>().Single().IsChecked=true;
        if(unitsCheck.IsEnabled||unitsReport.IsEnabled||unitsPanel.Children.OfType<Button>().Single(x=>x.Content.ToString()=="候補が1件だけの銘柄をまとめて選択").IsEnabled)
            throw new InvalidOperationException("customer units without verified selection cannot report");
        ClickLabel("最初に戻る");
        if(step!=1)throw new InvalidOperationException("customer units home back");

    }
}
