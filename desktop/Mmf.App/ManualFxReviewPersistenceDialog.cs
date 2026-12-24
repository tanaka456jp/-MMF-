using System.Globalization;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using Mmf.Core;

namespace Mmf.App;

// All material remains local. Creating/opening this window does not access a DB.
// A draft is never an instruction to persist, or to replace a previously saved transfer.
internal static class ManualFxReviewPersistenceDialog
{
    internal static void Show(Window owner,NativePreview ledger,string code,ManualTransferEvidence selected)=>
        Build(owner,ledger,code,selected,new WorkStore(WorkStore.DefaultPath)).ShowDialog();
    internal static void ShowExisting(Window owner,NativePreview ledger,string code)=>
        Build(owner,ledger,code,null,new WorkStore(WorkStore.DefaultPath)).ShowDialog();

    sealed record Row(Guid Id,DateOnly Date,decimal Units,string Currency)
    {
        public override string ToString()=>FormattableString.Invariant($"{Date:yyyy-MM-dd} ｜ {Units:#,0.############} 単位 ｜ {Currency} ｜ ID {Id:D}");
    }
    static string Pin(FxReviewCursor h)=>h.Revision.ToString(CultureInfo.InvariantCulture)+":"+h.Digest;
    // Both confirmation paths retain the external operation AND transfer IDs. A
    // cancellation receipt refers to the retired ID; it is not an active transfer.
    internal static string VerifiedReceipt(FxReviewRequest q,FxReviewCursor expected,bool reconciled)=>
        (reconciled?"読み戻しで保存確認済み":"保存確認済み")+"　操作ID："+q.OperationId.ToString("D")+
        "　移管ID："+q.TransferId.ToString("D")+(q.Change==FxReviewChange.Cancel?"（取消済み・有効移管として使用不可）":"")+
        Environment.NewLine+"固定版："+Pin(expected);
    static FxReviewCursor? ParsePin(string s)
    {
        if(s=="")return null;var a=s.Split(':');
        if(a.Length!=2||!int.TryParse(a[0],NumberStyles.None,CultureInfo.InvariantCulture,out int n)||n<1||n>128||
            n.ToString(CultureInfo.InvariantCulture)!=a[0]||a[1].Length!=64||a[1].Any(x=>!(x is >= '0' and <= '9' or >= 'A' and <= 'F')))
            throw new InvalidDataException();
        return new(n,a[1]);
    }
    internal static Window Build(Window? owner,NativePreview ledger,string code,ManualTransferEvidence? selected,WorkStore store)
    {
        ledger=ledger with {Securities=ledger.Securities.ToArray(),Rows=ledger.Rows.ToArray(),Holdings=ledger.Holdings.ToArray(),Checks=ledger.Checks.ToArray(),CheckIssues=ledger.CheckIssues.ToArray()};
        var win=new Window{Title="外貨移管の照合履歴（この端末のみ・申告未採用）",
            Width=Math.Min(740,SystemParameters.WorkArea.Width),Height=Math.Min(730,SystemParameters.WorkArea.Height),
            WindowStartupLocation=owner==null?WindowStartupLocation.CenterScreen:WindowStartupLocation.CenterOwner};
        if(owner!=null)win.Owner=owner;
        var panel=new StackPanel{Margin=new Thickness(14)};
        win.Content=new ScrollViewer{Content=panel,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled};
        TextBlock L(string s){var v=new TextBlock{Text=s,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,2,0,3)};panel.Children.Add(v);return v;}
        TextBox Box(string caption,int max,bool output=false)
        {
            L(caption);var t=new TextBox{MaxLength=max,Margin=new Thickness(0,0,0,3),IsReadOnly=output,
                AcceptsReturn=output,TextWrapping=TextWrapping.Wrap,VerticalScrollBarVisibility=output?ScrollBarVisibility.Auto:ScrollBarVisibility.Disabled,
                MaxHeight=output?140:30};panel.Children.Add(t);return t;
        }
        CheckBox Flag(string s){var c=new CheckBox{Content=new TextBlock{Text=s,TextWrapping=TextWrapping.Wrap},Margin=new Thickness(0,3,0,3)};panel.Children.Add(c);return c;}
        Button Btn(string s,Panel? parent=null){var b=new Button{Content=s,Margin=new Thickness(1,2,5,2),Padding=new Thickness(6,3,6,3),HorizontalAlignment=HorizontalAlignment.Left};(parent??panel).Children.Add(b);return b;}
        L("銘柄 "+code+"。画面を開くだけでは読み書きしません。既存の顧客用作業DBは暗号化されていません。照合後はこの画面を閉じるまでファイルの入替えを防ぎます（通常のDB更新は可能）。根拠資料の転記値・照合箇所を保存する機能で、原本PDFや申告用取得費を保存・変更する機能ではありません。");
        var who=Box("① 原本で確認した事務所内の所有者照合符号（氏名や口座番号ではありません）",80);
        var pin=Box("② 既存履歴の場合：最後に別保管した受領票の「固定版」（版番号:照合値）。新規だけ空欄。",68);
        var reread=Flag("選択した原本台帳・所有者・銘柄・全期間の取引／残高と目の前の出典を再確認し、未説明の異動はありません。");
        var inspect=Btn("現在の照合状態を読み取る");
        var status=L("まだ作業DBを開いていません。");
        var targets=new ComboBox{MaxDropDownHeight=180};L("訂正・取消する保存履歴（自動選択しません）");panel.Children.Add(targets);
        var reason=Box("③ 新規・訂正・取消の理由（個人情報は記載しないでください）",300);
        var first=Flag("初回のみ：この所有者・銘柄には既存の履歴も保管済み受領票もないことを確認しました。");
        var group=new WrapPanel();panel.Children.Add(group);
        var add=Btn("新規登録を準備",group);var amend=Btn("選択した履歴の訂正を準備",group);var cancel=Btn("選択した履歴の取消を準備",group);
        var diff=Box("④ この端末で確認する変更内容（根拠の項目名は保存規格の表記）",0,true);
        var receipt=Box("操作控え／受領票（外部サービスへは送らず、安全なローカルの場所に保管してください）",0,true);
        var consent=Flag("対象・操作・変更前後を確認しました。上の操作控えをDBとは別に保管し、この端末の作業DBに今回の1操作だけを記録します。");
        var commit=Btn("確認した1操作をローカルDBに記録");var reconcile=Btn("結果不明の操作を読み取り照合（再実行なし）");
        var close=Btn("閉じる");
        bool busy=false,frozen=false;FxReviewEditLease? lease=null;FxReviewProbeResult? probe=null;FxReviewState? current=null;
        FxReviewRequest? pending=null;FxReviewCursor? predicted=null;string pendingOwner="";
        bool Scope()=>reread.IsChecked==true&&who.Text.Length>0&&who.Text==who.Text.Trim()&&
            (selected==null||selected.Basis.OwnerKey==who.Text&&selected.Basis.Code==code);
        void Buttons()
        {
            inspect.IsEnabled=!frozen;
            bool missing=probe?.Status==FxReviewProbeStatus.MissingScope,valid=probe?.Status is FxReviewProbeStatus.ValidActive or FxReviewProbeStatus.ValidEmpty;
            bool editable=!frozen&&lease!=null&&Scope()&&((missing&&first.IsChecked==true)||valid&&current!=null);
            add.IsEnabled=editable&&selected!=null;amend.IsEnabled=editable&&selected!=null&&targets.SelectedItem is Row;cancel.IsEnabled=editable&&targets.SelectedItem is Row;
            commit.IsEnabled=!frozen&&pending!=null&&consent.IsChecked==true&&Scope();
            reconcile.IsEnabled=frozen&&pending!=null&&predicted!=null;
        }
        void ForgetPrepared(){if(frozen)return;pending=null;predicted=null;pendingOwner="";diff.Clear();receipt.Clear();consent.IsChecked=false;Buttons();}
        void Invalidate(){if(frozen)return;lease?.Dispose();lease=null;probe=null;current=null;targets.ItemsSource=null;targets.SelectedIndex=-1;first.IsChecked=false;
            ForgetPrepared();status.Text="入力が変わりました。原本を再確認して、もう一度読み取ってください。";}
        void Freeze()
        {
            frozen=true;who.IsReadOnly=true;pin.IsReadOnly=true;reason.IsReadOnly=true;reread.IsEnabled=false;
            targets.IsEnabled=false;first.IsEnabled=false;consent.IsEnabled=false;Buttons();
        }
        async Task Operation(Func<Task> body)
        {
            if(busy)return;busy=true;panel.IsEnabled=false;
            try{await body();}catch(Exception ex) when(ex is not OutOfMemoryException and not AccessViolationException)
            {
                status.Text=frozen?"書込み結果は未確認です。新しい操作を作成せず、控えの予定固定版を原本で読み取り照合してください。":
                    "保留：対象・原本・受領票・根拠・DBの状態を確認してください。読み取り失敗を新規扱いにはしません。";
            }
            finally{busy=false;panel.IsEnabled=true;Buttons();}
        }
        async Task Inspect()
        {
            Invalidate();if(!Scope()){status.Text="所有者を一致させ、原本再確認にチェックしてください。";return;}
            var user=who.Text;var known=ParsePin(pin.Text);
            var read=await Task.Run(()=>{var result=store.InspectFxReviewForEdit(user,code,ledger,true,known,out var scoped,out var held);return(result,scoped,held);});
            var observed=read.result;probe=observed;lease=read.held;current=read.scoped;
            switch(observed.Status)
            {
                case FxReviewProbeStatus.Uninitialized:status.Text="正規の作業DBがありません。この画面は初期化せず、何も保存しません。";return;
                case FxReviewProbeStatus.MissingScope:status.Text="既存作業DBに、この所有者・銘柄の照合履歴はありません。新規だけを明示して進められます。";return;
                case FxReviewProbeStatus.ValidActive:
                case FxReviewProbeStatus.ValidEmpty:
                    if(known==null){status.Text="既存履歴があります。以前に別保管した固定版を入力してください。DBから自動補完しません。";return;}
                    if(current==null||lease==null)throw new InvalidDataException();
                    targets.ItemsSource=current.Active.Select(x=>new Row(x.Key,x.Value.Basis.Date,x.Value.Basis.Units,x.Value.Basis.Currency)).OrderBy(x=>x.Date).ToArray();
                    targets.SelectedIndex=-1;status.Text="原本・所有者・固定版が一致しました。有効な移管 "+current.Active.Count+" 件。";return;
                default:status.Text="保留：原本・固定版・DBのいずれかが一致しないか、読み取れません。新規登録はできません。";return;
            }
        }
        inspect.Click+=async(_,_)=>await Operation(Inspect);
        static string ShowDoc(ManualTransferEvidence? e)=>e==null?"（なし）":JsonSerializer.Serialize(e,new JsonSerializerOptions{WriteIndented=true,Encoder=System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping});
        static string Summary(ManualTransferEvidence? e)=>e==null?"（なし）":
            FormattableString.Invariant($"{e.Basis.Code} ／ {e.Basis.Currency} ／ {e.Basis.ForeignProof?.Unit} ／ 特定→一般 ／ {e.Basis.Date:yyyy-MM-dd} ／ 数量 {e.Basis.Units:#,0.############} ／ 外貨取得費 {e.Basis.ForeignProof?.Carried:#,0.############} {e.Basis.Currency} ／ 円貨取得費 {e.Basis.Yen:#,0.############} 円");
        async Task Prepare(FxReviewChange change)
        {
            ForgetPrepared();
            if(!Scope()||string.IsNullOrWhiteSpace(reason.Text))throw new InvalidDataException();
            bool fresh=probe?.Status==FxReviewProbeStatus.MissingScope&&first.IsChecked==true&&pin.Text==""&&change==FxReviewChange.Register;
            var previous=fresh?FxReviewCursor.Empty:ParsePin(pin.Text);
            if(previous==null||!fresh&&current?.Head!=previous)throw new InvalidDataException();
            var oldId=targets.SelectedItem is Row row?row.Id:(Guid?)null;
            if(change!=FxReviewChange.Register&&!oldId.HasValue)throw new InvalidDataException();
            var old=change==FxReviewChange.Register?null:current!.Active[oldId!.Value];
            var next=change==FxReviewChange.Cancel?null:selected??throw new InvalidDataException();
            if(change==FxReviewChange.Correct&&old==next){status.Text="訂正内容が保存済みの根拠と同一です。書込みは不要です。";return;}
            if(change==FxReviewChange.Register&&current!=null&&current.Active.Values.Any(e=>e==next||
                next!=null&&e.Begin.Date==next.Begin.Date&&e.End.Date==next.End.Date)){
                status.Text="同じ移管または同一期間の履歴があります。二重登録せず、必要な場合だけ対象を選んで訂正してください。";return;}
            var q=new FxReviewRequest(Guid.NewGuid(),change==FxReviewChange.Register?Guid.NewGuid():oldId!.Value,previous,change,next,reason.Text);
            string user=who.Text;
            var candidate=await Task.Run(()=>WorkStore.PreviewFxReviewCursor(user,code,ledger,q,true));
            diff.Text=(change==FxReviewChange.Register?"新規登録":change==FxReviewChange.Correct?"訂正（履歴は追記）":"取消（旧記録は残す）")+
                " ／ 移管ID "+q.TransferId+" ／ 理由 "+q.Reason+Environment.NewLine+"変更前："+Summary(old)+Environment.NewLine+"変更後："+Summary(next)+Environment.NewLine+"根拠の全項目（前）："+Environment.NewLine+ShowDoc(old)+Environment.NewLine+"根拠の全項目（後）："+Environment.NewLine+ShowDoc(next);
            receipt.Text="未保存・操作控え　操作ID："+q.OperationId+"　移管ID："+q.TransferId+Environment.NewLine+"確定した場合の予定固定版："+Pin(candidate);
            pending=q;predicted=candidate;pendingOwner=user;status.Text="まだ保存していません。内容と控えを確認してください。";
        }
        add.Click+=async(_,_)=>await Operation(()=>Prepare(FxReviewChange.Register));
        amend.Click+=async(_,_)=>await Operation(()=>Prepare(FxReviewChange.Correct));
        cancel.Click+=async(_,_)=>await Operation(()=>Prepare(FxReviewChange.Cancel));
        commit.Click+=async(_,_)=>await Operation(async()=>{
            if(frozen||!Scope()||pending==null||predicted==null||consent.IsChecked!=true||who.Text!=pendingOwner)throw new InvalidDataException();
            var q=pending;var expected=predicted;string user=pendingOwner;var prior=q.Previous==FxReviewCursor.Empty?null:q.Previous;
            var latest=await Task.Run(()=>store.ProbeFxReview(user,code,ledger,true,prior));
            if(prior==null?latest.Status!=FxReviewProbeStatus.MissingScope||first.IsChecked!=true:
               latest.Status is not (FxReviewProbeStatus.ValidActive or FxReviewProbeStatus.ValidEmpty)||latest.Head!=prior)
            {Invalidate();status.Text="保存直前に状態を再確認できませんでした。書込みはしていません。";return;}
            // Keep exactly this operation and receipt even when SQLite's result is unknown. No automatic retry.
            Freeze();
            var write=await Task.Run(()=>store.AppendPinnedFxReview(lease,user,code,ledger,q,expected,true,true));
            if(write.RejectedBeforeCommit)
            {
                frozen=false;who.IsReadOnly=pin.IsReadOnly=reason.IsReadOnly=false;reread.IsEnabled=targets.IsEnabled=first.IsEnabled=consent.IsEnabled=true;
                Invalidate();status.Text="根拠・識別・版の検証で確定前に拒否されました。記録は変更していません。原本と固定版を再確認してください。";return;
            }
            var result=write.Receipt??throw new InvalidDataException();
            if(result.Operation!=expected||result.Current!=expected)throw new InvalidDataException();
            var verified=await Task.Run(()=>store.ProbeFxReview(user,code,ledger,true,expected));
            if(verified.Head!=expected||verified.Status is not (FxReviewProbeStatus.ValidActive or FxReviewProbeStatus.ValidEmpty))throw new InvalidDataException();
            receipt.Text=VerifiedReceipt(q,expected,false);
            status.Text="選択した1操作を保存し、同じ原本と固定版で読み戻しました。申告計算は変更していません。";pending=null;
        });
        reconcile.Click+=async(_,_)=>await Operation(async()=>{
            if(!frozen||pending==null||predicted==null)throw new InvalidDataException();
            var q=pending;var expected=predicted;var r=await Task.Run(()=>store.ProbeFxReview(pendingOwner,code,ledger,true,expected));
            if(r.Head!=expected||r.Status is not (FxReviewProbeStatus.ValidActive or FxReviewProbeStatus.ValidEmpty))
            {status.Text="結果不明のままです。再送・新規登録はしないでください。";return;}
            receipt.Text=VerifiedReceipt(q,expected,true);
            status.Text="予定固定版の記録を原本から再照合しました。再送はしていません。";pending=null;
        });
        who.TextChanged+=(_,_)=>{if(frozen)return;reread.IsChecked=false;Invalidate();};
        pin.TextChanged+=(_,_)=>Invalidate();reread.Unchecked+=(_,_)=>Invalidate();reread.Checked+=(_,_)=>Buttons();
        reason.TextChanged+=(_,_)=>ForgetPrepared();first.Checked+=(_,_)=>ForgetPrepared();first.Unchecked+=(_,_)=>ForgetPrepared();
        targets.SelectionChanged+=(_,_)=>ForgetPrepared();consent.Checked+=(_,_)=>Buttons();consent.Unchecked+=(_,_)=>Buttons();
        close.Click+=(_,_)=>win.Close();win.Closing+=(_,a)=>{if(busy){a.Cancel=true;return;}if(frozen&&pending!=null)
            a.Cancel=MessageBox.Show(win,"結果は未確認です。操作控えを保管し、新しい操作を作らず、予定固定版だけを再照合してください。閉じますか？",
                "結果不明・再送禁止",MessageBoxButton.YesNo,MessageBoxImage.Warning)!=MessageBoxResult.Yes;};
        win.Closed+=(_,_)=>{lease?.Dispose();lease=null;};
        Buttons();return win;
    }
}
