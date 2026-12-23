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
        var form=GuidedFxSingleDialog.Build(null,mixed,security,"C:\\fiction\\mixed.xlsx");
        try{
            var dock=(DockPanel)form.Content;var tabs=dock.Children.OfType<TabControl>().Single();
            var foot=dock.Children.OfType<StackPanel>().Single();var status=foot.Children.OfType<TextBlock>().Single();
            var answer=foot.Children.OfType<TextBox>().Single();var verify=foot.Children.OfType<WrapPanel>().Single().Children.OfType<Button>().First();
            StackPanel Page(int i)=>(StackPanel)((ScrollViewer)((TabItem)tabs.Items[i]).Content).Content;
            var flags=Page(4).Children.OfType<CheckBox>().ToArray();
            var grids=Enumerable.Range(0,4).SelectMany(i=>Page(i).Children.OfType<DataGrid>()).ToArray();
            Test(tabs.Items.Count==5&&flags.Length==4&&grids.Length==5,"pages and independent source grids");
            Test(grids.Select(x=>x.Columns.Count-1).SequenceEqual(new[]{6,13,18,12,17}),"named input columns");
            Test(grids.All(g=>g.IsReadOnly==false&&!g.CanUserAddRows&&!g.CanUserDeleteRows&&g.FrozenColumnCount==1),"fixed row identities");
            foreach(var g in grids)foreach(var row in g.Items.OfType<GuidedFxSingleDialog.Entry>())
                for(int i=0;i<g.Columns.Count-1;i++)Test(row[i]=="","no copied confirmation");
            Test(answer.IsReadOnly&&flags.All(c=>c.IsChecked!=true),"starts empty and unconfirmed");
            foreach(var f in flags)f.IsChecked=true;
            var entry=(GuidedFxSingleDialog.Entry)grids[^1].Items[0];
            entry.BeginEdit();entry[5]="株";Test(flags.All(f=>f.IsChecked!=true)&&answer.Text=="","all edits revoke checks");
            foreach(var f in flags)f.IsChecked=true;
            entry.CancelEdit();Test(entry[5]==""&&flags.All(f=>f.IsChecked!=true),"cancel restores original cells, does not restore confirmation");
            foreach(var f in flags)f.IsChecked=true;
            verify.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Test(status.Text.StartsWith("保留",StringComparison.Ordinal)&&answer.Text=="","no transfer original, no result");
            form.Measure(compact);form.Arrange(new Rect(new Point(0,0),compact));form.UpdateLayout();
            Test(verify.ActualHeight>0&&tabs.ActualHeight>0&&verify.IsEnabled,"compact navigation");
        }finally{form.Close();}
    }
}
