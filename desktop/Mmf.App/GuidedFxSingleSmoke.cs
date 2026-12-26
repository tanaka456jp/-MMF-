using System.Windows;
using System.Windows.Controls;
using Mmf.Core;

namespace Mmf.App;

// Exercised only by the existing Windows --smoke. Does not touch files or a database.
internal static class GuidedFxSingleSmoke
{
    internal static void Check(Size compact)
    {
        void Test(bool b,string reason){if(!b)throw new InvalidOperationException("Guided FX intake: "+reason);}
        var security=new NativeSecurity("SYN","Synthetic shares","sheet",1,0,4);
        var mixed=new NativePreview([security],[new("SYN","Synthetic shares","一般口座","USD",new DateOnly(2024,1,2),
            new DateOnly(2024,1,4),"買付",4,10,null,40,5000,"","","fiction", "3",11)],[])
            {CheckComplete=true,Checks=[new(new DateOnly(2024,1,4),"SYN",0,4,4,0,4,4)]};
        string? nextTestChoice=null;
        var form=GuidedFxSingleDialog.Build(null,mixed,security,"C:\\fiction\\mixed.xlsx",_=>nextTestChoice);
        try{
            var dock=(DockPanel)form.Content;var tabs=dock.Children.OfType<TabControl>().Single();
            var foot=dock.Children.OfType<StackPanel>().Single();var statusView=foot.Children.OfType<ScrollViewer>().Single();
            var status=(TextBlock)statusView.Content;var answer=foot.Children.OfType<TextBox>().Single();
            var actions=foot.Children.OfType<WrapPanel>().Single().Children.OfType<Button>().ToArray();
            var verify=actions[0];var close=actions[1];
            StackPanel Page(int i)=>(StackPanel)((ScrollViewer)((TabItem)tabs.Items[i]).Content).Content;
            var flags=Page(4).Children.OfType<CheckBox>().ToArray();
            var grids=Enumerable.Range(0,4).SelectMany(i=>Page(i).Children.OfType<DataGrid>()).ToArray();
            Test(tabs.Items.Count==5&&flags.Length==4&&grids.Length==5,"pages and independent source grids");
            Test(grids.Select(x=>x.Columns.Count-1).SequenceEqual(new[]{6,13,18,12,17}),"named input columns");
            Test(grids.All(g=>g.IsReadOnly==false&&!g.CanUserAddRows&&!g.CanUserDeleteRows&&g.FrozenColumnCount==1),"fixed row identities");
            foreach(var g in grids)foreach(var row in g.Items.OfType<GuidedFxSingleDialog.Entry>())
                for(int i=0;i<g.Columns.Count-1;i++)Test(row[i]=="","no copied confirmation");
            Test(answer.IsReadOnly&&flags.All(c=>c.IsChecked!=true),"starts empty and unconfirmed");
            static string Fault(Action read)
            {try{read();}catch(Exception e){return e.Message;}return "";}
            foreach(var grid in grids)foreach(var row in grid.Items.OfType<GuidedFxSingleDialog.Entry>())
                for(int i=0;i<grid.Columns.Count-1;i++)
                    Test(Fault(()=>row.T(i))==row.Label+"："+grid.Columns[i+1].Header+"を原資料で確認して入力してください。","missing cell names visible row and header");
            var fill=(GuidedFxSingleDialog.Entry)grids[4].Items[0];
            var inventory=(GuidedFxSingleDialog.Entry)grids[3].Items[0];
            const string privateInput="SYNTHETIC-SECRET";
            for(int i=0;i<6;i++)fill[i]=privateInput;
            fill[8]=fill[12]=inventory[6]=privateInput;
            Test(Fault(()=>fill.Scope(0))=="原本行 11：数量単位（株／額面）は「株」又は「額面」を原本どおり指定してください。","unit names correct field, no value");
            Test(Fault(()=>fill.D(8))=="原本行 11：約定日は yyyy-MM-dd で入力してください。","invalid date names field, no value");
            Test(Fault(()=>fill.N(12))=="原本行 11：数量はカンマ・指数を含まない半角の非負数で入力してください。","invalid amount names field, no value");
            Test(Fault(()=>inventory.TransferId(6))=="全件表：全件表の移管IDを原本で確認してください。","inventory ID does not blame receipt or reveal value");
            for(int i=0;i<6;i++)fill[i]="";
            fill[8]=fill[12]=inventory[6]="";
            // Select/cancel without accessing documents. An empty selected path fails
            // immediately in Path.GetFullPath; no disk, SQLite or external traffic.
            var firstInputs=Page(0).Children.OfType<TextBox>().ToArray();
            var pick=Page(0).Children.OfType<Button>().Single();
            var allRows=grids.SelectMany(g=>g.Items.OfType<GuidedFxSingleDialog.Entry>()).ToArray();
            var scopeRows=new[]{allRows[2],allRows[4],allRows[5],allRows[7]};
            Test(scopeRows.Select(r=>r.Label).SequenceEqual(new[]{"移管専用原本","移管直前","移管直後","全件表"}),"replacement scope is explicit");
            for(int i=0;i<allRows.Length;i++){
                allRows[i][0]="row-"+i;allRows[i].BeginEdit();allRows[i][0]+="-edit";}
            foreach(var input in firstInputs)input.Text="source";
            foreach(var f in flags)f.IsChecked=true;
            pick.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Test(flags.All(f=>f.IsChecked!=true)&&firstInputs.All(x=>x.Text=="source")&&allRows.All(x=>x[0].EndsWith("-edit",StringComparison.Ordinal)),"cancel preserves sources but revokes confirmation");
            nextTestChoice="";
            foreach(var f in flags)f.IsChecked=true;
            pick.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            foreach(var row in scopeRows){row.CancelEdit();Test(row[0]=="","old row edit snapshot cannot revive removed source");}
            Test(allRows.Where(r=>!scopeRows.Contains(r)).All(r=>r[0].EndsWith("-edit",StringComparison.Ordinal)),"independent mixed source values untouched");
            Test(flags.All(f=>f.IsChecked!=true)&&answer.Text==""&&status.Text.StartsWith("保留",StringComparison.Ordinal)&&firstInputs.Take(4).All(x=>x.Text=="source")&&firstInputs.Skip(4).Count()==2&&firstInputs.Skip(4).All(x=>x.Text==""),"new unreadable original cannot inherit receipt, flags or result");
            foreach(var r in allRows)r.EndEdit();
            foreach(var f in flags)f.IsChecked=true;
            var entry=(GuidedFxSingleDialog.Entry)grids[^1].Items[0];
            entry.BeginEdit();entry[5]="株";Test(flags.All(f=>f.IsChecked!=true)&&answer.Text=="","all edits revoke checks");
            foreach(var f in flags)f.IsChecked=true;
            entry.CancelEdit();Test(entry[5]==""&&flags.All(f=>f.IsChecked!=true),"cancel restores original cells, does not restore confirmation");
            foreach(var f in flags)f.IsChecked=true;
            verify.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Test(status.Text.StartsWith("保留",StringComparison.Ordinal)&&answer.Text=="","no transfer original, no result");
            // An unshown Window has no presentation source. Its standalone Measure/Arrange
            // is not a layout of the product dialog. Show only this synthetic instance, off
            // screen without activation, then let WPF load its real controls and templates.
            var expectedChecks=flags.Select(f=>f.IsChecked).ToArray();
            form.WindowStartupLocation=WindowStartupLocation.Manual;form.ShowActivated=false;form.ShowInTaskbar=false;
            form.Left=SystemParameters.VirtualScreenLeft-compact.Width-64;form.Top=SystemParameters.VirtualScreenTop;
            form.Width=compact.Width;form.Height=compact.Height;form.Show();
            void Layout()
            {
                form.Dispatcher.Invoke(new Action(()=>{}),System.Windows.Threading.DispatcherPriority.Background,
                    System.Threading.CancellationToken.None,TimeSpan.FromSeconds(5));
                form.UpdateLayout();
            }
            Layout();
            string Geometry()=>$"tab={tabs.SelectedIndex} window={form.ActualWidth:F1}x{form.ActualHeight:F1} "+
                $"root={dock.ActualWidth:F1}x{dock.ActualHeight:F1} tabs={tabs.ActualWidth:F1}x{tabs.ActualHeight:F1} "+
                $"verify={verify.ActualWidth:F1}x{verify.ActualHeight:F1} enabled={verify.IsEnabled} "+
                $"close={close.ActualWidth:F1}x{close.ActualHeight:F1} loaded={form.IsLoaded}";
            void Require(bool ok,string condition){if(!ok)throw new InvalidOperationException("Guided FX intake: "+condition+"; "+Geometry());}
            Require(form.IsLoaded&&PresentationSource.FromVisual(dock)!=null,"compact loaded dialog");
            // Exercise actual loaded TextBox undo/redo stacks, not just Text assignment.
            tabs.SelectedIndex=0;Layout();
            var pinBox=firstInputs[4];var idBox=firstInputs[5];
            void SeedUndo(TextBox box,string value)
            {
                box.IsUndoEnabled=false;box.Clear();box.IsUndoEnabled=true;
                box.AppendText(value);
                Require(box.Text==value&&box.CanUndo,"synthetic receipt must have real undo history");
            }
            SeedUndo(pinBox,"prior-pin");SeedUndo(idBox,"prior-id");
            Require(idBox.Undo()&&idBox.CanRedo,"synthetic receipt must have real redo history");
            string previousPin=pinBox.Text,previousId=idBox.Text;
            var history=new[]{pinBox.CanUndo,pinBox.CanRedo,idBox.CanUndo,idBox.CanRedo};
            nextTestChoice=null;foreach(var f in flags)f.IsChecked=true;
            pick.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Require(pinBox.Text==previousPin&&idBox.Text==previousId&&
                history.SequenceEqual(new[]{pinBox.CanUndo,pinBox.CanRedo,idBox.CanUndo,idBox.CanRedo})&&
                flags.All(f=>f.IsChecked!=true)&&answer.Text=="","cancel preserves receipt history but clears confirmation");
            Require(idBox.Redo()&&idBox.Text=="prior-id","cancel retained a usable redo history");
            Require(idBox.Undo()&&idBox.CanRedo,"prepare both old undo and redo before replacement");
            nextTestChoice="";foreach(var f in flags)f.IsChecked=true;
            pick.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Layout();
            Require(pinBox.IsUndoEnabled&&idBox.IsUndoEnabled&&pinBox.Text==""&&idBox.Text==""&&
                !pinBox.CanUndo&&!pinBox.CanRedo&&!idBox.CanUndo&&!idBox.CanRedo&&
                !pinBox.Undo()&&!idBox.Redo()&&flags.All(f=>f.IsChecked!=true)&&answer.Text=="",
                "reselect discards old receipt undo and redo units");
            // On a loaded grid, the editing TextBox for a transfer-only row cannot
            // retain text undo history. Adjacent mixed and settlement rows keep it.
            foreach(var grid in grids)
            {
                var page=Enumerable.Range(0,4).Single(i=>Page(i).Children.Contains(grid));
                tabs.SelectedIndex=page;Layout();
                foreach(var row in grid.Items.OfType<GuidedFxSingleDialog.Entry>())
                {
                    var column=grid.Columns[1];
                    grid.ScrollIntoView(row,column);Layout();
                    grid.CurrentCell=new DataGridCellInfo(row,column);
                    Require(grid.BeginEdit(),"grid entered editable source cell");
                    Layout();
                    var editor=column.GetCellContent(row) as TextBox;
                    Require(editor!=null&&editor.IsUndoEnabled!=row.TransferSource,"source-specific editor undo policy");
                    if(row.TransferSource){
                        editor!.AppendText("temporary");
                        Require(!editor.CanUndo&&!editor.CanRedo,"no source-cell text undo units");}
                    Require(grid.CancelEdit(DataGridEditingUnit.Cell)&&grid.CancelEdit(DataGridEditingUnit.Row),"close grid editor safely");
                }
            }
            foreach(var f in flags)f.IsChecked=true;
            verify.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Layout();
            Require(status.Text.StartsWith("保留",StringComparison.Ordinal)&&answer.Text==""&&flags.Select(f=>f.IsChecked).SequenceEqual(expectedChecks),"undo checks leave the missing-original HOLD unchanged");
            // DPI rounding can affect an edge by one device-independent pixel.
            const double tol=1;
            Require(dock.ActualWidth>0&&dock.ActualHeight>0&&form.ActualWidth<=compact.Width+tol&&form.ActualHeight<=compact.Height+tol,"compact viewport");
            Rect Bounds(FrameworkElement control,string label)
            {
                Require(control.IsLoaded&&control.IsVisible&&control.IsEnabled&&control.IsDescendantOf(dock),label+" active");
                var box=control.TransformToAncestor(dock).TransformBounds(new Rect(control.RenderSize));
                Require(box.Width>0&&box.Height>0&&box.Left>=-tol&&box.Top>=-tol&&
                    box.Right<=dock.ActualWidth+tol&&box.Bottom<=dock.ActualHeight+tol,label+" visible bounds "+box);
                return box;
            }
            void CheckHit(FrameworkElement control,Rect box,string label)
            {
                // A positive/clipped rectangle or an inert/covered control is not an actionable target.
                Require(control.IsHitTestVisible&&box.Width>=20&&box.Height>=16,label+" target size/hit testing");
                DependencyObject? hit=dock.InputHitTest(new Point(box.X+box.Width/2,box.Y+box.Height/2)) as DependencyObject;
                while(hit!=null)
                {
                    if(ReferenceEquals(hit,control))return;
                    hit=hit switch {
                        System.Windows.Media.Visual visual=>System.Windows.Media.VisualTreeHelper.GetParent(visual),
                        ContentElement content=>ContentOperations.GetParent(content)??(content as FrameworkContentElement)?.Parent,
                        _=>LogicalTreeHelper.GetParent(hit)};
                }
                Require(false,label+" center is obscured");
            }
            void CheckPage(int i)
            {
                tabs.SelectedIndex=i;Layout();
                var tab=(TabItem)tabs.Items[i];var view=(ScrollViewer)tab.Content;
                Require(tabs.SelectedItem==tab&&tabs.SelectedContent==view,"selected page");
                var area=Bounds(tabs,"tabs");CheckHit(tab,Bounds(tab,"selected header"),"selected header");
                var viewport=Bounds(view,"selected page");
                Require(viewport.Width>=120&&viewport.Height>=48,"usable selected page viewport");
                var submitBox=Bounds(verify,"verify");var closeBox=Bounds(close,"close");
                CheckHit(verify,submitBox,"verify");CheckHit(close,closeBox,"close");
                Require(tabs.ActualHeight>0&&verify.ActualHeight>0&&verify.IsEnabled&&area.Bottom<=Math.Min(submitBox.Top,closeBox.Top)+tol,
                    "compact navigation");
            }
            // Scroll to a long header in each grid. Validate WPF's arranged width at the current
            // display font, not an assumed pixel count based on the number of Japanese characters.
            static System.Windows.Controls.Primitives.DataGridColumnHeader? HeaderFor(DependencyObject visual,DataGridColumn column)
            {
                if(visual is System.Windows.Controls.Primitives.DataGridColumnHeader header&&header.Column==column)return header;
                for(int i=0;i<System.Windows.Media.VisualTreeHelper.GetChildrenCount(visual);i++)
                    if(HeaderFor(System.Windows.Media.VisualTreeHelper.GetChild(visual,i),column) is {} match)return match;
                return null;
            }
            foreach(var grid in grids){
                tabs.SelectedIndex=Enumerable.Range(0,4).Single(i=>Page(i).Children.Contains(grid));Layout();
                var column=grid.Columns.Skip(1).OrderByDescending(c=>((string)c.Header).Length).First();
                grid.ScrollIntoView(grid.Items[0],column);Layout();
                var header=HeaderFor(grid,column);
                Require(header!=null&&header.Column==column&&grid.CanUserResizeColumns&&column.CanUserResize&&
                    column.Width.IsSizeToHeader&&grid.FrozenColumnCount==1&&grid.HorizontalScrollBarVisibility==ScrollBarVisibility.Auto,"resizable, reachable named header");
                var sample=new TextBlock{Text=(string)column.Header,FontFamily=header!.FontFamily,FontSize=header.FontSize,
                    FontStyle=header.FontStyle,FontWeight=header.FontWeight,FontStretch=header.FontStretch,Language=header.Language};
                sample.Measure(new Size(double.PositiveInfinity,double.PositiveInfinity));
                Require(header.ActualWidth+tol>=sample.DesiredSize.Width+header.Padding.Left+header.Padding.Right,"complete visible column label");
            }
            for(int i=0;i<tabs.Items.Count;i++)CheckPage(i);
            // Presentation proof only: this synthetic output does not exercise or authorize real data access.
            string held=status.Text;
            // The UI formatter receives display strings already produced by Core; no private constructor,
            // duplicate numeric formatting, database or evidence admission is needed in this synthetic fixture.
            GuidedFxSingleDialog.DisplayLine general=new("一般口座（参考・申告未採用）","3,000 株","1,234.123456789012 USD","3,001,000 円","1,000.33333333… 円／1株（正確な比：3,001,000 円 ÷ 3,000 株）");
            GuidedFxSingleDialog.DisplayLine specific=new("特定口座（参考・申告未採用）","0 株","0 USD","0 円","算出なし（残高ゼロ）");
            string formatted=GuidedFxSingleDialog.FormatAccounts(general,specific);
            const string lastLine="外貨取得費：0 USD";
            var expected=new[]{"一般口座（参考・申告未採用）","円貨取得費：3,001,000 円",
                "円貨単価：1,000.33333333… 円／1株（正確な比：3,001,000 円 ÷ 3,000 株）","数量：3,000 株","外貨取得費：1,234.123456789012 USD",
                "特定口座（参考・申告未採用）","円貨取得費：0 円","円貨単価：算出なし（残高ゼロ）","数量：0 株",lastLine};
            Require(formatted==string.Join(Environment.NewLine,expected),"both actual formatted accounts, yen first and exact secondary values");
            string copied=GuidedFxSingleDialog.FormatResult("SYN","Synthetic","2023-12-20 ～ 2023-12-27","原本の価格表示：1株当たり",general,specific);
            Require(copied=="参考照合・申告未採用（再表示時は再照合）｜SYN Synthetic ／ 2023-12-20 ～ 2023-12-27"+Environment.NewLine+
                "原本の価格表示：1株当たり"+Environment.NewLine+formatted,"copyable result includes its warning and unchanged exact account view");
            answer.Text=copied;
            CheckPage(4);Bounds(answer,"wrapped result");
            Require(answer.TextWrapping==TextWrapping.Wrap&&answer.ExtentHeight>answer.ViewportHeight,"long account blocks remain scrollable");
            answer.ScrollToEnd();Layout();
            Require(answer.VerticalOffset>0&&answer.VerticalOffset+tol>=answer.ExtentHeight-answer.ViewportHeight&&answer.Text.EndsWith(lastLine,StringComparison.Ordinal),"complete secondary foreign cost remains reachable");
            answer.Clear();Layout();
            status.Text=string.Join(Environment.NewLine,Enumerable.Repeat("保留：資料箇所と両口座の残高を再確認してください。",48));
            CheckPage(0);Bounds(statusView,"scrollable status");
            Require(statusView.ScrollableHeight>0,"long HOLD reasons remain scrollable");
            statusView.ScrollToEnd();Layout();Require(statusView.VerticalOffset>0&&statusView.VerticalOffset+tol>=statusView.ScrollableHeight,"long HOLD reasons reachable");
            // Keep the extent long across the next dispatcher turn. A long-to-short
            // transition alone would auto-clamp offset to zero, even if SetStatus forgot
            // to reset it. Drive the actual fail-closed action; do not scroll to top in the test.
            string longReason=status.Text;
            verify.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Require(status.Text==held&&answer.Text=="","missing original still returns original HOLD without a result");
            status.Text=longReason;Layout();
            Require(statusView.ScrollableHeight>0&&statusView.VerticalOffset==0,"new reason resets scroll position");
            verify.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));Layout();
            Require(status.Text==held&&answer.Text==""&&flags.Select(f=>f.IsChecked).SequenceEqual(expectedChecks),"layout did not change held evidence");
        }finally{form.Close();}
    }
}
