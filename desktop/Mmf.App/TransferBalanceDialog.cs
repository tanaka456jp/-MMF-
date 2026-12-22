using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Mmf.Core;
namespace Mmf.App;

internal static class TransferBalanceDialog
{
    internal static void Show(Window owner,NativePreview ledger,NativeSecurity security,
        Action<Window,NativePreview,string,ManualTransferEvidence>? reviewStorage=null,Action<Window,NativePreview,string>? inspectStorage=null)
    {
        var window=new Window{Owner=owner,Title="口座間移管の候補期間（原本照合専用）",Width=Math.Min(630,SystemParameters.WorkArea.Width),
            Height=Math.Min(655,SystemParameters.WorkArea.Height),WindowStartupLocation=WindowStartupLocation.CenterOwner};
        var body=new StackPanel{Margin=new Thickness(14)};
        var scroll=new ScrollViewer{Content=body,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled};
        var frame=new DockPanel();window.Content=frame;
        var close=new Button{Content="閉じる",HorizontalAlignment=HorizontalAlignment.Right,Padding=new Thickness(8,4,8,4),Margin=new Thickness(8),IsCancel=true};
        DockPanel.SetDock(close,Dock.Bottom);frame.Children.Add(close);frame.Children.Add(scroll);
        var drafts=new ManualTransferDraftBook(ledger,security.Code);
        TextBlock Label(string text)
        {
            var b=new TextBlock{Text=text,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,2,0,4)};
            body.Children.Add(b);return b;
        }
        Label(security.Name+" ["+security.Code+"]").FontWeight=FontWeights.Bold;
        Label("銘柄の合計残高だけでは移管を判別できません。本人・同一銘柄・同一単位の口座別資料で、受渡ベースの期末数量を前後2時点とも確認してください。実日付や簿価の登録ではありません。参照照合だけでは入力内容を保存・送信しません。");
        var dates=ledger.Holdings.Where(h=>h.Code==security.Code).Select(h=>h.Date).Distinct().Order().ToArray();
        (ComboBox Day,TextBox General,TextBox Specific,TextBox Ref) Cut(string caption,int defaultIndex)
        {
            Label(caption).FontWeight=FontWeights.Bold;
            var row=new WrapPanel();body.Children.Add(row);
            void Item(string name,Control value)
            {
                var col=new StackPanel{Margin=new Thickness(0,0,8,4)};
                col.Children.Add(new TextBlock{Text=name});col.Children.Add(value);row.Children.Add(col);
            }
            var day=new ComboBox{ItemsSource=dates,Width=135,SelectedIndex=defaultIndex};
            var general=new TextBox{MinWidth=120,MaxLength=32};var specific=new TextBox{MinWidth=120,MaxLength=32};
            Item("原本基準日",day);Item("一般口座の数量",general);Item("特定口座の数量",specific);
            Label("両口座を確認した資料・頁・欄（この画面だけの照合用）");
            var citation=new TextBox{MaxLength=500};body.Children.Add(citation);
            return(day,general,specific,citation);
        }
        var begin=Cut("① 前の基準日",dates.Length>=2?dates.Length-2:-1);
        var end=Cut("② 次の基準日",dates.Length>=2?dates.Length-1:-1);
        Label("数量は半角数字で入力してください（小数点可、桁区切り不要）。空欄を0とはみなしません。");
        var confirm=new CheckBox{Content=new TextBlock{Text="前後両日の一般・特定口座の数量、銘柄・数量単位、取引資料の範囲と、通常売買の実際の支払額・受取額・手数料の反映状況を原本で照合しました。",TextWrapping=TextWrapping.Wrap},
            Margin=new Thickness(0,5,0,4)};body.Children.Add(confirm);
        var button=new Button{Content="候補期間と数量差を確認",Padding=new Thickness(8,4,8,4),HorizontalAlignment=HorizontalAlignment.Left};body.Children.Add(button);
        var result=Label("");result.FontWeight=FontWeights.SemiBold;
        const string pending="現在選択中の区間は未照合です。下の全区間一覧にある仮登録は今回の照合結果ではありません。";
        result.Text=pending;
        Action? clearHistorySelection=null;
        void Reset(){confirm.IsChecked=false;clearHistorySelection?.Invoke();result.Foreground=Brushes.DarkSlateBlue;result.Text=pending;}
        foreach(var cut in new[]{begin,end})
        {
            cut.Day.SelectionChanged+=(_,_)=>Reset();cut.General.TextChanged+=(_,_)=>Reset();cut.Specific.TextChanged+=(_,_)=>Reset();cut.Ref.TextChanged+=(_,_)=>Reset();
        }
        confirm.Unchecked+=(_,_)=>{clearHistorySelection?.Invoke();result.Foreground=Brushes.DarkSlateBlue;result.Text=pending;};
        AccountCut Read((ComboBox Day,TextBox General,TextBox Specific,TextBox Ref) x)
        {
            static decimal Q(string input)
            {
                if(input.Length==0||input.Length>26||input=="."
                    ||input.Any(c=>c!='.'&&(c<'0'||c>'9'))||input.Count(c=>c=='.')>1
                    ||(input.Contains('.')&&input.Length-input.IndexOf('.')-1>12)||
                    !decimal.TryParse(input,NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out var q))
                    throw new System.IO.InvalidDataException("各口座の数量を半角数字で入力してください。小数は12桁までです。");
                return q;
            }
            if(x.Day.SelectedItem is not DateOnly day)throw new System.IO.InvalidDataException("前後の基準日を選択してください。");
            return new(day,Q(x.General.Text),Q(x.Specific.Text),x.Ref.Text);
        }
        button.Click+=(_,_)=>{
            result.Text="";
            try{var entry=drafts.InspectEntry(Read(begin),Read(end),confirm.IsChecked==true);
                result.Foreground=entry.HoldReason==null?Brushes.DarkSlateBlue:Brushes.DarkRed;
                result.Text=entry.Review.Summary+(entry.HoldReason==null?"":Environment.NewLine+"円建て仮登録保留："+entry.HoldReason+(drafts.CurrencyEntryHoldReason!=null?" 外貨建ての資料は下の外貨仮登録で照合してください。":""));}
            catch(Exception ex) when(ex is System.IO.InvalidDataException or OverflowException){
                result.Foreground=Brushes.DarkRed;result.Text="保留："+(ex is OverflowException?"数量が照合範囲を超えています。":ex.Message);}
        };
        Label("申告用取得費は確定しません。両側の移管明細・正確な日付・引継簿価の根拠が揃った場合だけ、既存の移管確認表／手動組み合わせで確認してください。");
        var manual=new Button{Content="円建ての移管を原本から仮登録（この画面内のみ）",HorizontalAlignment=HorizontalAlignment.Left,Padding=new Thickness(8,4,8,4)};
        if(drafts.CurrencyEntryHoldReason is string currencyWarning){manual.IsEnabled=false;Label("仮登録保留："+currencyWarning).Foreground=Brushes.DarkRed;}
        body.Children.Add(manual);
        var foreign=new Button{Content="外貨建ての移管を原本から仮登録（この画面内のみ）",HorizontalAlignment=HorizontalAlignment.Left,
            Margin=new Thickness(0,4,0,4),Padding=new Thickness(8,4,8,4)};
        body.Children.Add(foreign);
        if(ManualForeignTransferDraftDialog.NativeCurrencyHold(ledger,security.Code) is string foreignWarning)
        {foreign.IsEnabled=false;Label("外貨仮登録保留："+foreignWarning).Foreground=Brushes.DarkRed;}
        if(inspectStorage!=null)
        {
            var existing=new Button{Content="保存済みの外貨移管を照合…",HorizontalAlignment=HorizontalAlignment.Left,
                Margin=new Thickness(0,2,0,4),Padding=new Thickness(8,4,8,4),
                IsEnabled=ManualForeignTransferDraftDialog.NativeCurrencyHold(ledger,security.Code)==null&&ledger.CheckComplete&&
                    ledger.CheckIssues.Count==0&&ledger.Checks.Any(c=>c.Code==security.Code)&&ledger.Checks.All(c=>c.Matches)&&
                    ledger.Securities.Count(s=>s.Code==security.Code)==1};
            body.Children.Add(existing);
            existing.Click+=(_,_)=>inspectStorage(window,ledger,security.Code);
        }
        var registered=Label("全区間の仮登録済み一覧：0件。現在選択中の区間だけの一覧ではありません。画面を閉じると消去されます。");
        var table=new DataGrid{AutoGenerateColumns=false,IsReadOnly=true,CanUserAddRows=false,CanUserDeleteRows=false,
            ClipboardCopyMode=DataGridClipboardCopyMode.None,HeadersVisibility=DataGridHeadersVisibility.Column,
            MinHeight=110,Height=205,Visibility=Visibility.Collapsed,AlternatingRowBackground=Brushes.AliceBlue};
        DetailGridLayout.Configure(table,scroll,body.Margin,window.FontFamily,window.FontSize,
            [("区間開始（直後から）","Start"),("区間終了（当日まで）","End"),("資料記載移管日","Date"),("銘柄コード","Code"),
             ("移管元","From"),("移管先","To"),("資料記載数量","Quantity"),("記載簿価（円）","Yen")]);
        body.Children.Add(table);
        var foreignRows=new List<ManualForeignDraftRow>();
        var localProofs=new Dictionary<ManualForeignDraftRow,ManualTransferEvidence>(ReferenceEqualityComparer.Instance);
        var foreignStatus=Label("");foreignStatus.Visibility=Visibility.Collapsed;
        var foreignTable=new DataGrid{IsSynchronizedWithCurrentItem=false,SelectionMode=DataGridSelectionMode.Single,SelectionUnit=DataGridSelectionUnit.FullRow,AutoGenerateColumns=false,IsReadOnly=true,CanUserAddRows=false,CanUserDeleteRows=false,
            ClipboardCopyMode=DataGridClipboardCopyMode.None,HeadersVisibility=DataGridHeadersVisibility.Column,Height=205,
            MinHeight=110,Visibility=Visibility.Collapsed,AlternatingRowBackground=Brushes.AliceBlue};
        DetailGridLayout.Configure(foreignTable,scroll,body.Margin,window.FontFamily,window.FontSize,
            [("区間開始","Start"),("区間終了","End"),("資料記載移管日","Date"),("銘柄コード","Code"),("通貨","Currency"),
             ("数量単位","QuantityUnit"),("資料記載数量","Quantity"),("外貨取得簿価","ForeignCost"),("円貨取得簿価","Yen")]);
        body.Children.Add(foreignTable);
        var history=new Button{Content="選択した外貨移管のローカル履歴を確認・保存…",HorizontalAlignment=HorizontalAlignment.Left,
            IsEnabled=false,Visibility=Visibility.Collapsed,Padding=new Thickness(8,4,8,4)};
        body.Children.Add(history);
        clearHistorySelection=()=>{foreignTable.SelectedItem=null;history.IsEnabled=false;};
        foreignTable.SelectionChanged+=(_,_)=>history.IsEnabled=reviewStorage!=null&&
            foreignTable.SelectedItem is ManualForeignDraftRow selected&&localProofs.ContainsKey(selected);
        history.Click+=(_,_)=>{
            if(reviewStorage!=null&&foreignTable.SelectedItem is ManualForeignDraftRow selected&&localProofs.TryGetValue(selected,out var proof))
                reviewStorage(window,ledger,security.Code,proof);
        };
        foreign.Click+=(_,_)=>{
            try
            {
                var first=Read(begin);var last=Read(end);
                ManualForeignTransferDraftDialog.CheckCanOpen(ledger,security.Code,first,last,confirm.IsChecked==true);
                var answer=ManualForeignTransferDraftDialog.Show(window,security.Code,first,last,drafts);
                if(answer is null)return;
                if(answer.Result==ManualDraftResult.RegisteredForReviewOnly){foreignRows.Add(answer.Row);localProofs.Add(answer.Row,answer.LocalEvidence);}
                foreignTable.ItemsSource=foreignRows.OrderBy(row=>row.Start).ThenBy(row=>row.End).ToArray();
                foreignTable.SelectedItem=null;history.IsEnabled=false;history.Visibility=reviewStorage==null?Visibility.Collapsed:Visibility.Visible;
                foreignStatus.Visibility=Visibility.Visible;foreignTable.Visibility=Visibility.Visible;
                registered.Visibility=Visibility.Collapsed;manual.IsEnabled=false;
                foreignStatus.Text=$"全区間の外貨仮登録一覧：{foreignRows.Count}件／上限64件。現在の区間の照合結果ではありません。特定→一般、申告未採用。仮登録だけでは保存されず、この画面を閉じると一覧は消えます。"+
                    (reviewStorage==null?"":" 履歴に残すには行を選択し、別の「ローカル履歴を確認・保存」を使用してください。");
                result.Foreground=Brushes.DarkSlateBlue;result.Text=answer.Result==ManualDraftResult.AlreadyRecordedForReviewOnly
                    ?"現在の区間：同じ外貨原本は既に仮登録済みです。":"現在の区間：外貨移管を仮登録しました。申告用には確定していません。";
            }
            catch(Exception ex) when(ex is System.IO.InvalidDataException or OverflowException or ArgumentException)
            {result.Foreground=Brushes.DarkRed;result.Text="外貨仮登録保留："+(ex is System.IO.InvalidDataException?ex.Message:"照合値を原本どおりに確認してください。");}
        };
        manual.Click+=(_,_)=>{
            try{var first=Read(begin);var last=Read(end);var entry=drafts.InspectEntry(first,last,confirm.IsChecked==true);
                if(entry.HoldReason is string reason){result.Foreground=Brushes.DarkRed;result.Text=entry.Review.Summary+Environment.NewLine+"仮登録保留："+reason;return;}
                ManualTransferDraftDialog.Show(window,security.Code,first,last,drafts);
                if(drafts.Count>0)foreign.IsEnabled=false; // A single book must not mix evidence currencies.
                table.ItemsSource=drafts.ReviewRows();table.Visibility=drafts.Count>0?Visibility.Visible:Visibility.Collapsed;
                registered.Text=$"全区間の仮登録済み一覧：{drafts.Count}件／上限64件。現在選択中の区間に限定しません。参照専用・申告未採用。画面を閉じると消去されます。";}
            catch(Exception ex) when(ex is System.IO.InvalidDataException or OverflowException){result.Foreground=Brushes.DarkRed;result.Text="保留："+(ex is OverflowException?"数量が照合範囲を超えています。":ex.Message);}
        };
        window.ShowDialog();
    }
}
