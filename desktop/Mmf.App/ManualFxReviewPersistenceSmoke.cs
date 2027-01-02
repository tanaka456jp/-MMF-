using System.Diagnostics;
using System.IO;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using Mmf.Core;

namespace Mmf.App;

// Windows-only --smoke case for ACTUAL product controls against a new disposable
// synthetic work file. Never opens a default DB, real originals, network or Runner.
internal static class ManualFxReviewPersistenceSmoke
{
    internal static void Check(NativePreview original,ManualTransferEvidence evidence,Size compact)
    {
        var tmp=Directory.CreateTempSubdirectory("mmf-synthetic-wpf-fx-");
        string file=Path.Combine(tmp.FullName,"only-test.sqlite");var store=new WorkStore(file);
        var oldContext=SynchronizationContext.Current;var disp=Dispatcher.CurrentDispatcher;
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(disp));
        Window? active=null;bool retainOnUncertain=false;
        void Need(bool condition,string code){if(!condition)throw new InvalidOperationException("synthetic FX local history smoke: "+code);}
        StackPanel Panel()=>(StackPanel)((ScrollViewer)active!.Content).Content;
        IEnumerable<DependencyObject> Nodes(DependencyObject d)
        {
            yield return d;foreach(var child in LogicalTreeHelper.GetChildren(d).OfType<DependencyObject>())
                foreach(var sub in Nodes(child))yield return sub;
        }
        Button FindButton(string text)=>Nodes(active!).OfType<Button>().Single(x=>Equals(x.Content,text));
        TextBox Input(string prefix)=>Panel().Children.OfType<TextBox>().Single(x=>Panel().Children[Panel().Children.IndexOf(x)-1] is TextBlock t&&t.Text.StartsWith(prefix,StringComparison.Ordinal));
        CheckBox Flag(string prefix)=>Panel().Children.OfType<CheckBox>().Single(x=>x.Content is TextBlock t&&t.Text.StartsWith(prefix,StringComparison.Ordinal));
        ComboBox Targets()=>Panel().Children.OfType<ComboBox>().Single();
        void Click(string text)
        {
            var b=FindButton(text);Need(b.IsEnabled,"action unavailable "+text);b.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            if(Panel().IsEnabled)return;
            var watch=Stopwatch.StartNew();var frame=new DispatcherFrame();var timer=new DispatcherTimer(DispatcherPriority.Background,disp){Interval=TimeSpan.FromMilliseconds(15)};
            timer.Tick+=(_,_)=>{if(Panel().IsEnabled||watch.Elapsed>TimeSpan.FromSeconds(20))frame.Continue=false;};
            timer.Start();try{Dispatcher.PushFrame(frame);}finally{timer.Stop();}
            Need(Panel().IsEnabled,"bounded completion "+text);
        }
        void Open(ManualTransferEvidence? selected)
        {
            active=ManualFxReviewPersistenceDialog.Build(null,original,evidence.Basis.Code,selected,store);
            active.Measure(compact);active.Arrange(new Rect(new Point(0,0),compact));active.UpdateLayout();
            Need(!FindButton("確認した1操作をローカルDBに記録").IsEnabled,"opening never arms save");
            Need(Input("①").Text==""&&Input("②").Text==""&&Targets().SelectedIndex==-1,"no inherited owner, pin, target");
        }
        void Shut(){active!.Close();active=null;}
        void Inspect(string pin="")
        {
            Input("①").Text=evidence.Basis.OwnerKey;Input("②").Text=pin;Flag("選択した原本").IsChecked=true;
            Click("現在の照合状態を読み取る");
        }
        string Save(string action)
        {
            Click(action);string proposal=Input("操作控え").Text;
            Need(proposal.StartsWith("未保存",StringComparison.Ordinal)&&proposal.Contains("予定固定版："),"separate precommit receipt");
            Need(!FindButton("確認した1操作をローカルDBに記録").IsEnabled,"preview alone cannot commit");
            string predicted=proposal.Split("固定版：",StringSplitOptions.None)[^1];
            Flag("対象・操作").IsChecked=true;Click("確認した1操作をローカルDBに記録");
            string saved=Input("操作控え").Text;
            Need(saved.StartsWith("保存確認済み",StringComparison.Ordinal)&&saved.EndsWith(predicted,StringComparison.Ordinal),"exact reread after explicit commit");
            var opLabel="操作ID：";var moveLabel="移管ID：";
            string Identity(string receipt,string label){
                int at=receipt.IndexOf(label,StringComparison.Ordinal);Need(at>=0,"ID label on receipt");
                var raw=receipt.Substring(at+label.Length,36);
                Need(Guid.TryParseExact(raw,"D",out var id)&&id!=Guid.Empty,"exact external ID");return raw;}
            Need(Identity(proposal,opLabel)==Identity(saved,opLabel)&&Identity(proposal,moveLabel)==Identity(saved,moveLabel),"proposal and saved identity match");
            Need(saved.Contains("取消済み・有効移管として使用不可",StringComparison.Ordinal)==action.Contains("取消",StringComparison.Ordinal),"cancelled receipt is not active");
            Need(!FindButton("確認した1操作をローカルDBに記録").IsEnabled,"no second submission");
            return predicted;
        }
        try{
            // Exercise both render paths and two separate IDs without retrying or
            // introducing uncertainty into a live transaction.
            var seen=new HashSet<string>(StringComparer.Ordinal);
            foreach(var change in new[]{FxReviewChange.Register,FxReviewChange.Correct,FxReviewChange.Cancel}){
                var q=new FxReviewRequest(Guid.NewGuid(),Guid.NewGuid(),FxReviewCursor.Empty,change,null,"synthetic");
                var fixedHead=new FxReviewCursor(2,new string('B',64));
                foreach(bool reconciled in new[]{false,true}){
                    string r=ManualFxReviewPersistenceDialog.VerifiedReceipt(q,fixedHead,reconciled);
                    Need(r.StartsWith(reconciled?"読み戻しで保存確認済み":"保存確認済み",StringComparison.Ordinal)&&
                        r.Contains("操作ID："+q.OperationId.ToString("D"),StringComparison.Ordinal)&&
                        r.Contains("移管ID："+q.TransferId.ToString("D"),StringComparison.Ordinal)&&
                        r.EndsWith("固定版：2:"+new string('B',64),StringComparison.Ordinal)&&
                        r.Contains("取消済み・有効移管として使用不可",StringComparison.Ordinal)==(change==FxReviewChange.Cancel)&&seen.Add(r),
                        "distinct exact receipt after either kind of verification");
                }
            }
            Open(evidence);Need(!File.Exists(file),"constructing a screen never initializes a DB");Inspect();
            Need(!File.Exists(file)&&!FindButton("新規登録を準備").IsEnabled,"missing DB held without creating one");Shut();
            _=store.List(); // create ONLY this test's synthetic v1 base DB, not part of the UI
            Open(evidence);Inspect();Input("③").Text="synthetic original confirmation";
            Need(!FindButton("新規登録を準備").IsEnabled,"new stream requires no-previous-history attestation");
            Flag("初回のみ").IsChecked=true;var first=Save("新規登録を準備");Shut();
            Open(null);Inspect();
            Need(Targets().Items.Count==0&&!FindButton("選択した履歴の取消を準備").IsEnabled,"no self-issued pin/target on discovery");
            Inspect(first);Need(Targets().Items.Count==1&&Targets().SelectedIndex==-1,"verified saved row but no automatic selection");Shut();
            var corrected=evidence with {Basis=evidence.Basis with {Source=evidence.Basis.Source+" synthetic revised page"}};
            Open(corrected);Inspect(first);Targets().SelectedIndex=0;Input("③").Text="synthetic citation correction";
            var second=Save("選択した履歴の訂正を準備");Need(first!=second,"correction changed fixed head");Shut();
            Open(null);Inspect(first);Need(Targets().Items.Count==0,"stale external receipt discloses no row");Inspect(second);
            Targets().SelectedIndex=0;Input("③").Text="synthetic cancellation";var third=Save("選択した履歴の取消を準備");
            Need(second!=third,"cancellation changed fixed head");Shut();
            Open(null);Inspect(third);Need(Targets().Items.Count==0&&!FindButton("選択した履歴の取消を準備").IsEnabled,"cancelled revision reopens without active row");Shut();
        }finally{
            // If the operation was actually uncertain, do not invoke a user-facing
            // modal or delete an in-flight database to force the smoke to pass.
            if(active!=null){
                retainOnUncertain=!Panel().IsEnabled||FindButton("結果不明の操作を読み取り照合（再実行なし）").IsEnabled;
                if(!retainOnUncertain)Shut();
            }
            SynchronizationContext.SetSynchronizationContext(oldContext);
            if(!retainOnUncertain)tmp.Delete(recursive:true);
        }
    }
}
