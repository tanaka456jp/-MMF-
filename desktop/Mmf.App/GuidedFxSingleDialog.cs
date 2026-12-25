using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using Microsoft.Win32;
using Mmf.Core;

namespace Mmf.App;

// Transient evidence entry. The row numbers alone are navigation hints from the mixed
// original. No prices, basis, units, flags or independent source identities are prefilled.
internal static class GuidedFxSingleDialog
{
    sealed class InputFault(string reason):Exception(reason){}
    static readonly CultureInfo Inv=CultureInfo.InvariantCulture;
    static string Required(string? s,string label)
    {
        if(string.IsNullOrWhiteSpace(s)||s!=s.Trim()||s.Length>300||s.Any(char.IsControl))
            throw new InputFault(label+"を原資料で確認して入力してください。");
        return s;
    }
    internal static decimal Amount(string s,string label)
    {
        if(!System.Text.RegularExpressions.Regex.IsMatch(s,@"\A(?:0|[1-9][0-9]{0,12})(?:\.[0-9]{1,12})?\z")||
            !decimal.TryParse(s,NumberStyles.AllowDecimalPoint,Inv,out var value))
            throw new InputFault(label+"はカンマ・指数を含まない半角の非負数で入力してください。");
        return value;
    }
    static DateOnly Date(string s,string label)=>DateOnly.TryParseExact(s,"yyyy-MM-dd",Inv,DateTimeStyles.None,out var d)
        ?d:throw new InputFault(label+"は yyyy-MM-dd で入力してください。");
    static ManualForeignQuantityUnit Unit(string s,string label)=>s switch {
        "株"=>ManualForeignQuantityUnit.EquityShares,"額面"=>ManualForeignQuantityUnit.BondFaceCurrencyUnits,
        _=>throw new InputFault(label+"は「株」又は「額面」を原本どおり指定してください。")};
    static Guid Id(string s,string label)=>Guid.TryParseExact(s,"D",out var id)&&id!=Guid.Empty?id:throw new InputFault(label+"を原本で確認してください。");
    // Indexer binding updates on each keystroke, not on focus loss. Empty cells never mean zero.
    public sealed class Entry:IEditableObject,INotifyPropertyChanged
    {
        readonly string[] values;readonly IReadOnlyList<string> captions;readonly Action changed;string[]? saved;
        public event PropertyChangedEventHandler? PropertyChanged;
        public void BeginEdit()=>saved??=(string[])values.Clone();
        public void EndEdit()=>saved=null;
        public void CancelEdit(){if(saved==null)return;Array.Copy(saved,values,values.Length);saved=null;PropertyChanged?.Invoke(this,new PropertyChangedEventArgs("Item[]"));changed();}
        public string Label{get;} public int Row{get;}
        public bool TransferSource=>Label is "移管専用原本" or "移管直前" or "移管直後" or "全件表";
        internal Entry(string label,int row,IReadOnlyList<string> captions,Action changed){Label=label;Row=row;this.captions=captions;values=new string[captions.Count];Array.Fill(values,"");this.changed=changed;}
        public string this[int i]{get=>values[i];set{if(values[i]==value)return;values[i]=value??"";PropertyChanged?.Invoke(this,new PropertyChangedEventArgs("Item[]"));changed();}}
        // A new original must not inherit a prior edit, even via a later row-Escape.
        internal void DiscardSource(){saved=null;Array.Fill(values,"");PropertyChanged?.Invoke(this,new PropertyChangedEventArgs("Item[]"));}
        string Field(int i)=>Label+"："+captions[i];
        internal string T(int i)=>Required(values[i],Field(i));
        internal decimal N(int i)=>Amount(T(i),Field(i));
        internal DateOnly D(int i)=>Date(T(i),Field(i));
        internal Guid TransferId(int i)=>Id(T(i),Field(i));
        internal ManualFxReferenceScope Scope(int i)=>new(T(i),T(i+2),T(i+4),T(i+1),Unit(T(i+5),Field(i+5)));
    }
    static readonly string[] Identity=["所有者符号","金融機関符号","銘柄コード","正式銘柄名","通貨","数量単位（株／額面）"];
    internal readonly record struct DisplayLine(string AccountLabel,string Quantity,string ForeignBasis,string YenBasis,string YenPerSingleUnit)
    {
        internal static DisplayLine From(FxMixedPeriodPreview.AccountLine l)=>new(AccountLabel:l.AccountLabel,Quantity:l.Quantity,
            ForeignBasis:l.ForeignBasis,YenBasis:l.YenBasis,YenPerSingleUnit:l.YenPerSingleUnit);
    }
    internal static string FormatAccounts(DisplayLine general,DisplayLine specific)
    {
        // The local text view remains copyable and wraps long exact ratios. Yen
        // cost and per-unit value are the primary lines; quantity and foreign
        // cost are retained as supporting information without reformatting values.
        static string Line(DisplayLine l)=>string.Join(Environment.NewLine,l.AccountLabel,"円貨取得費："+l.YenBasis,"円貨単価："+l.YenPerSingleUnit,"数量："+l.Quantity,"外貨取得費："+l.ForeignBasis);
        return Line(general)+Environment.NewLine+Line(specific);
    }
    internal const string CopiedReferenceNotice="参考照合・申告未採用（再表示時は再照合）";
    internal static string FormatResult(string code,string name,string period,string quote,DisplayLine general,DisplayLine specific)=>
        CopiedReferenceNotice+"｜"+code+" "+name+" ／ "+period+Environment.NewLine+quote+Environment.NewLine+FormatAccounts(general,specific);
    static string LocalPath(string s)
    {
        var path=Path.GetFullPath(s);var root=Path.GetPathRoot(path);
        if(root==null||root.Length!=3||root[1]!=':'||path[2]!='\\'||path.AsSpan(3).IndexOf(':')>=0||
            new DriveInfo(root).DriveType!=DriveType.Fixed)throw new InvalidDataException("ローカル固定ドライブ上の原本に限定します。");
        for(string? cur=path;cur!=null;cur=Path.GetDirectoryName(cur))
            if((File.GetAttributes(cur)&FileAttributes.ReparsePoint)!=0)throw new InvalidDataException("リンク経由の資料は参照しません。");
        return path;
    }
    internal static void Show(Window owner,NativePreview mixed,NativeSecurity selected,string mixedPath)
    {
        try{var path=LocalPath(mixedPath);Build(owner,mixed,selected,path).ShowDialog();}
        catch(Exception e) when(e is not OutOfMemoryException and not AccessViolationException)
        {MessageBox.Show(owner,"選択した全銘柄台帳またはローカルの読取り条件を確認してください。原本や保存履歴は変更していません。");}
    }
    // WPF documents that disabling IsUndoEnabled clears the undo/redo stack.
    // Clear while disabled as well, then preserve the previous edit preference.
    static void DiscardReceiptText(TextBox field)
    {
        bool enabled=field.IsUndoEnabled;
        field.IsUndoEnabled=false;
        try{field.Clear();}
        finally{field.IsUndoEnabled=enabled;}
    }
    static Style SourceSafeEditorStyle()
    {
        var style=new Style(typeof(TextBox),DataGridTextColumn.DefaultEditingElementStyle);
        var sourceRow=new DataTrigger{Binding=new Binding(nameof(Entry.TransferSource)),Value=true};
        sourceRow.Setters.Add(new Setter(TextBox.IsUndoEnabledProperty,false));
        style.Triggers.Add(sourceRow);
        return style;
    }
    static string? ChooseOriginal(Window owner)
    {
        var f=new OpenFileDialog{Title="移管専用の別原本を選択",Filter="Excel取引台帳 (*.xlsx)|*.xlsx",CheckFileExists=true};
        return f.ShowDialog(owner)==true?f.FileName:null;
    }
    internal static Window Build(Window? owner,NativePreview mixed,NativeSecurity selected,string mixedPath,Func<Window,string?>? chooseOriginal=null)
    {
        var rows=mixed.Rows.Where(x=>x.Code==selected.Code).Take(4097).ToArray();
        if(!mixed.CheckComplete||mixed.CheckIssues.Count!=0||mixed.Checks.Count==0||mixed.Checks.Any(c=>!c.Matches)||rows.Length is 0 or >4096||
            rows.Any(x=>x.Row<=0)||rows.Select(x=>x.Row).Distinct().Count()!=rows.Length||
            mixed.Securities.Count(s=>s.Code==selected.Code)!=1||!mixed.Securities.Contains(selected))
            throw new InvalidDataException("原本の通常明細と独立数量照合を確認してください。");
        var w=new Window{Title="外株・外債｜単一移管の参考照合",Width=Math.Min(920,SystemParameters.WorkArea.Width),
            Height=Math.Min(720,SystemParameters.WorkArea.Height),WindowStartupLocation=owner==null?WindowStartupLocation.CenterScreen:WindowStartupLocation.CenterOwner};
        if(owner!=null)w.Owner=owner;
        var outer=new DockPanel{Margin=new Thickness(10)};w.Content=outer;
        TextBlock Text(string s)=>new(){Text=s,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(2,3,2,3)};
        var status=Text("未照合。原本・確認表を開いていても、ボタンを押すまでは作業DBを読みません。");
        var outcome=new TextBox{IsReadOnly=true,TextWrapping=TextWrapping.Wrap,MaxHeight=125,VerticalScrollBarVisibility=ScrollBarVisibility.Auto};
        // Keep reason text available in full without letting a multi-line HOLD consume the tab viewport.
        var statusView=new ScrollViewer{Content=status,MaxHeight=84,Focusable=true,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,
            HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled};
        void SetStatus(string reason){status.Text=reason;statusView.ScrollToTop();}
        var buttons=new WrapPanel();var lower=new StackPanel();lower.Children.Add(buttons);lower.Children.Add(statusView);lower.Children.Add(outcome);
        DockPanel.SetDock(lower,Dock.Bottom);outer.Children.Add(lower);var tabs=new TabControl();outer.Children.Add(tabs);
        StackPanel Page(string title)
        {var p=new StackPanel{Margin=new Thickness(7)};tabs.Items.Add(new TabItem{Header=title,Content=new ScrollViewer{Content=p,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled}});return p;}
        Button Button(Panel p,string s){var b=new Button{Content=s,Margin=new Thickness(2),Padding=new Thickness(5,2,5,2)};p.Children.Add(b);return b;}
        var verify=Button(buttons,"原本と既存履歴を読み取り照合");var close=Button(buttons,"閉じる");close.Click+=(_,_)=>w.Close();
        bool busy=false,closed=false;long version=0;NativePreview? transfer=null;
        var flags=new List<CheckBox>();var grids=new List<DataGrid>();
        void Forget(){version++;outcome.Clear();SetStatus("未照合。変更後の入力と根拠を確認してください。");}
        void Changed(){Forget();foreach(var flag in flags)flag.IsChecked=false;}
        TextBox Box(StackPanel p,string label,int max)
        {p.Children.Add(Text(label));var b=new TextBox{MaxLength=max,Margin=new Thickness(2)};b.TextChanged+=(_,_)=>Changed();p.Children.Add(b);return b;}
        void Flag(StackPanel p,string label)
        {var b=new CheckBox{Content=Text(label),IsChecked=false};b.Checked+=(_,_)=>Forget();b.Unchecked+=(_,_)=>Forget();p.Children.Add(b);flags.Add(b);}
        var editStyle=SourceSafeEditorStyle();
        Entry[] Table(StackPanel p,string caption,string[] cols,(string label,int row)[] keys)
        {
            p.Children.Add(Text(caption+"（横スクロール可・数値はカンマなし）"));
            var captions=Array.AsReadOnly(cols);
            var entries=keys.Select(k=>new Entry(k.label,k.row,captions,Changed)).ToArray();
            var grid=new DataGrid{ItemsSource=entries,AutoGenerateColumns=false,CanUserAddRows=false,CanUserDeleteRows=false,
                CanUserResizeColumns=true,CanUserReorderColumns=false,CanUserSortColumns=false,FrozenColumnCount=0,EnableRowVirtualization=true,
                MaxHeight=Math.Min(290,SystemParameters.WorkArea.Height/3),HorizontalScrollBarVisibility=ScrollBarVisibility.Auto};
            grid.Columns.Add(new DataGridTextColumn{Header="対象",Binding=new Binding("Label"),IsReadOnly=true,MinWidth=104});
            for(int i=0;i<cols.Length;i++)grid.Columns.Add(new DataGridTextColumn{Header=captions[i],MinWidth=145,Width=DataGridLength.SizeToHeader,EditingElementStyle=editStyle,
                Binding=new Binding("["+i.ToString(Inv)+"]"){Mode=BindingMode.TwoWay,UpdateSourceTrigger=UpdateSourceTrigger.PropertyChanged}});
            grid.FrozenColumnCount=1;grids.Add(grid);p.Children.Add(grid);return entries;
        }
        var a=Page("① 原本・対象");a.Children.Add(Text("混在台帳："+Path.GetFileName(mixedPath)+" ／ "+selected.Code+" "+selected.Name+
            "。申告・保存・出力は行いません。別に保管した移管専用台帳と独立した確認資料を用意してください。"));
        var original=Text("移管専用原本：未選択");a.Children.Add(original);var pick=Button(a,"別の移管専用原本（Excel）を選択");
        a.Children.Add(Text("原本を選び直すと、その移管の表頭・前後残高・全件表・受領票だけを消去します（元に戻せません）。混在原本と約定の入力は残ります。"));
        var key=Table(a,"選択対象を原本から転記",Identity,[("選択対象",0)])[0];
        var pickedFrom=Box(a,"今回照合したい期間の開始日（yyyy-MM-dd）",10);var pickedThrough=Box(a,"今回照合したい期間の終了日（yyyy-MM-dd）",10);
        var terms=Box(a,"商品条件及び単価の表示単位を確認した資料箇所",300);
        var quote=Box(a,"価格表示の基準数量（株は1、額面表示は100。資料のない場合は入力しない）",12);
        var pin=Box(a,"別保管した固定版（版番号:照合値）",68);var extId=Box(a,"別保管の受領票にある有効移管ID",36);
        var b=Page("② 原本の表頭");var heads=Table(b,"各資料の表頭をそれぞれ転記",
            [..Identity,"開始日","終了日","最初の資料名","最初の物理頁","最後の資料名","最後の物理頁","本人・金融機関の照合箇所"],
            [("混在原本",0),("移管専用原本",0)]);
        var c=Page("③ 残高・簿価");var cuts=Table(c,"各基準日の口座別数量と取得簿価を転記。数量資料と簿価資料を別々に照合",
            [..Identity,"基準日","一般・残高数量","特定・残高数量","数量資料箇所","一般・簿価資料数量","一般・外貨簿価","一般・円簿価","一般・簿価資料箇所",
            "特定・簿価資料数量","特定・外貨簿価","特定・円簿価","特定・簿価資料箇所"],[("混在期首",0),("移管直前",0),("移管直後",0),("混在期末",0)]);
        var e=Page("④ 全件表・約定");var inv=Table(e,"独立した移管全件表を転記（1件限定・受領票から転記しない）",
            [..Identity,"全件表の移管ID","移管日","数量","引継外貨取得費","引継円貨取得費","全件表の資料箇所"],[("全件表",0)])[0];
        var fills=Table(e,"通常明細行ごとに別の約定確認票を転記。対象行は索引で、数量・金額等は原本から自動補完しません",
            [..Identity,"対応する原本資料","物理頁","約定日","受渡日","口座名","取引種別","数量","約定単価","外貨総額","円貨総額","確認票の資料箇所"],
            rows.OrderBy(r=>r.Row).Select(r=>("原本行 "+r.Row,r.Row)).ToArray());
        var last=Page("⑤ 照合");last.Children.Add(Text("入力変更・原本再選択で確認と前回結果を解除します。照合はこの端末の既存の顧客用作業DBだけを読み、初期化や追記はしません。"));
        Flag(last,"両方の原本の所有者・金融機関・銘柄・通貨・数量単位、期間、各口座の数量・両通貨取得簿価と商品条件を資料で確認しました。");
        Flag(last,"全ての通常行に別の確認票があり、実際の売買・累投で、元本以外の費用・税・利息がゼロであることを1行ずつ確認しました。");
        Flag(last,"独立した全期間の移管全件表の異動がこの1件だけであり、他に未説明の取引・入出庫等がないことを確認しました。");
        Flag(last,"別保管の受領票を使い、この端末の既存作業DB（標準保存先）との読み取り照合を今回だけ行います。");
        w.Closed+=(_,_)=>{closed=true;outcome.Clear();};
        void Busy(bool v){busy=v;tabs.IsEnabled=!v;verify.IsEnabled=!v;close.IsEnabled=!v;}
        pick.Click+=async(_,_)=>{
            if(busy)return;Busy(true);
            try{
                Changed();
                string? chosen=chooseOriginal==null?ChooseOriginal(w):chooseOriginal(w);
                if(chosen==null){SetStatus("選択を取り消しました。資料と入力は変更していません。照合するには⑤で再確認してください。");return;}
                // Includes a same-path reselection: its contents may have changed. Do this
                // before I/O, so a failed replacement cannot revive the old input.
                transfer=null;original.Text="移管専用原本：未選択";
                Entry[] reset=[heads[1],cuts[1],cuts[2],inv];
                DiscardReceiptText(pin);DiscardReceiptText(extId);
                foreach(var grid in grids)
                {
                    var editing=(IEditableCollectionView)grid.Items;
                    bool currentIsSource=grid.CurrentItem is Entry current&&current.TransferSource;
                    bool pendingIsSource=editing.CurrentEditItem is Entry pending&&pending.TransferSource;
                    if(!currentIsSource&&!pendingIsSource)continue;
                    // Never cancel an unrelated mixed/ordinary row. A retained or
                    // inconsistent edit must prevent the new source from being loaded.
                    if(editing.IsEditingItem&&(!currentIsSource||!pendingIsSource||!ReferenceEquals(grid.CurrentItem,editing.CurrentEditItem))||
                        !grid.CancelEdit(DataGridEditingUnit.Cell)||!grid.CancelEdit(DataGridEditingUnit.Row)||editing.IsEditingItem)
                        throw new InputFault("移管行の編集中の状態を解除できません。該当行を確認してから原本を選び直してください。");
                }
                foreach(var row in reset)row.DiscardSource();
                Changed();
                var path=LocalPath(chosen);if(string.Equals(path,mixedPath,StringComparison.OrdinalIgnoreCase))throw new InvalidDataException();
                var doc=await Task.Run(()=>LedgerReader.Read(path,null));
                if(closed)return;
                if(doc.RequestId!=null&&!doc.RequestVerified){
                    var z=new OpenFileDialog{Title="移管専用原本に対応する依頼ZIPを選択",Filter="依頼ZIP (*.zip)|*.zip",CheckFileExists=true};
                    if(z.ShowDialog(w)!=true)return;var zp=LocalPath(z.FileName);
                    doc=await Task.Run(()=>LedgerReader.Read(path,RequestReference.Read(zp)));
                }
                if(closed)return;
                if(doc.Issues.Count!=0||(doc.RequestId!=null&&!doc.RequestVerified)||doc.Native is not NativePreview n||!n.CheckComplete||
                    n.CheckIssues.Count!=0||n.Securities.Count(v=>v.Code==selected.Code&&v.Name==selected.Name)!=1||
                    n.Rows.Any(v=>v.Code==selected.Code))throw new InvalidDataException();
                transfer=n;Changed();original.Text="移管専用原本："+Path.GetFileName(path);SetStatus("移管専用原本を読みました。移管や取得費はまだ照合していません。");
            }catch(InputFault err){if(!closed)SetStatus("保留："+err.Message);}
            catch(Exception err) when(err is not OutOfMemoryException and not AccessViolationException)
            {if(!closed)SetStatus("保留：対応する独立した移管専用原本・数量照合・依頼ZIPを確認してください。");}
            finally{if(!closed)Busy(false);}
        };
        verify.Click+=async(_,_)=>{
            if(busy)return;Forget();
            if(grids.Any(g=>!g.CommitEdit(DataGridEditingUnit.Cell,true)||!g.CommitEdit(DataGridEditingUnit.Row,true)))
            {SetStatus("保留：編集中の値を確定してから再度確認してください。");return;}
            if(transfer==null||flags.Any(x=>x.IsChecked!=true)){SetStatus("保留：別原本を選択し、⑤の確認事項をすべて照合してください。");return;}
            Busy(true);
            try{
                var s=key.Scope(0);string name=key.T(3);
                if(s.Code!=selected.Code||name!=selected.Name)throw new InputFault("選択した銘柄のコード・名称が原本と異なります。");
                DocumentedFxLedgerHeader Header(Entry h)=>new(h.Scope(0),h.T(3),h.D(6),h.D(7),h.T(8),h.T(9),h.T(10),h.T(11),h.T(12),flags[0].IsChecked==true);
                ManualFxReferenceCut Cut(Entry h)
                {
                    if(h.T(3)!=name)throw new InputFault(h.Label+"の銘柄名が一致しません。");
                    return new(h.Scope(0),new(h.D(6),h.N(7),h.N(8),h.T(9)),
                        new(h.N(10),h.N(11),h.N(12)),new(h.N(14),h.N(15),h.N(16)),h.T(13),h.T(17));
                }
                var first=Header(heads[0]);var second=Header(heads[1]);var t=new FxSingleTransferOriginal(transfer,second,Cut(cuts[1]),Cut(cuts[2]),pin.Text,extId.Text);
                bool checkedFills=flags[1].IsChecked==true;
                var input=new FxSinglePeriodInputs(s,name,Date(pickedFrom.Text,"選択開始日"),Date(pickedThrough.Text,"選択終了日"),mixed,
                    new(s,name,Required(terms.Text,"商品条件資料"),Amount(quote.Text,"価格表示の基準数量"),flags[0].IsChecked==true,second,first),
                    Cut(cuts[0]),Cut(cuts[3]),t,fills.Select(j=>new DocumentedFxFill(j.Row,j.T(6),j.T(7),j.D(8),j.D(9),j.T(10),j.T(11),
                    j.N(12),j.N(13),j.N(14),j.N(15),j.T(16),checkedFills,checkedFills,j.Scope(0),j.T(3))).ToArray(),
                    [new(inv.TransferId(6),inv.D(7),inv.N(8),inv.N(9),inv.N(10),inv.T(11),inv.Scope(0),inv.T(3))],
                    flags[0].IsChecked==true,checkedFills,flags[2].IsChecked==true);
                var missing=FxSingleTransferIntake.MissingOrConflictingInputs(input);
                if(missing.Count!=0){SetStatus("保留："+string.Join(" ／ ",missing));return;}
                var tick=version;var captured=transfer;
                var result=await Task.Run(()=>FxSingleTransferIntake.ReadVerified(new WorkStore(WorkStore.DefaultPath),input));
                if(closed||version!=tick||!ReferenceEquals(captured,transfer)||flags.Any(f=>f.IsChecked!=true))return;
                outcome.Text=FormatResult(result.SecurityCode,result.SecurityName,result.Period,result.QuoteConvention,DisplayLine.From(result.General),DisplayLine.From(result.Specific));
                outcome.ScrollToHome();SetStatus(result.Status);
            }catch(InputFault err){if(!closed)SetStatus("保留："+err.Message);}
            catch(Exception err) when(err is not OutOfMemoryException and not AccessViolationException)
            {if(!closed)SetStatus("保留：資料・入力値・既存の保存履歴を読み取り照合できません。取得費は確定していません。");}
            finally{if(!closed)Busy(false);}
        };
        return w;
    }
}
