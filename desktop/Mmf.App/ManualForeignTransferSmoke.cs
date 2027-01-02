using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using Mmf.Core;

namespace Mmf.App;

// Runs inside existing --smoke only. It drives product WPF controls without an OS modal dialog,
// file access, SQLite, original documents or a new workflow.
internal static class ManualForeignTransferSmoke
{
    static IEnumerable<DependencyObject> Nodes(DependencyObject node)
    {
        yield return node;
        foreach(var child in LogicalTreeHelper.GetChildren(node).OfType<DependencyObject>())
            foreach(var next in Nodes(child))yield return next;
    }
    internal static void Check(Size compact)
    {
        void Need(bool ok,string label){if(!ok)throw new InvalidOperationException("FX manual evidence smoke: "+label);}
        var d=new DateOnly(2025,1,1);var z=d.AddDays(20);const string id="SYN-FX";
        var last=z.AddDays(20);
        var ledger=new NativePreview([new(id,"Synthetic MMF","sheet",1,100,106)],
            [new(id,"Synthetic MMF","特定口座","USD",d.AddDays(7),d.AddDays(9),"買付",6m,null,null,8.117m,1177.22m,"","","synthetic ledger","1",17)],
            [new(d,id,"Synthetic MMF",100,"","","","source","1"),new(z,id,"Synthetic MMF",106,"","","","source","2"),
             new(last,id,"Synthetic MMF",106,"","","","source","3")])
            {CheckComplete=true,Checks=[new(z,id,100,6,106,100,6,106),new(last,id,106,0,106,106,0,106)]};
        var start=new AccountCut(d,0,100,"cut 1");var end=new AccountCut(z,40,66,"cut 2");
        var book=new ManualTransferDraftBook(ledger,id);
        ManualForeignTransferDraftDialog.CheckCanOpen(ledger,id,start,end,true);
        bool blocked=false;try{ManualForeignTransferDraftDialog.CheckCanOpen(ledger,id,start,end,false);}
        catch(System.IO.InvalidDataException){blocked=true;}Need(blocked,"unverified source cannot open");
        foreach(var bad in new[]{"ＣＵＴ　１","cut    1","cut"+(char)0x200b+" 1"})
        {
            bool stopped=false;
            try{ManualForeignTransferDraftDialog.CheckCanOpen(ledger,id,start,end with {Evidence=bad},true);}
            catch(System.IO.InvalidDataException){stopped=true;}
            Need(stopped,"invisible or equivalent sources stopped before the long form opens");
        }
        var replies=new List<ManualForeignDraftReply>();
        var form=ManualForeignTransferDraftDialog.Build(id,start,end,book,replies.Add);
        form.Measure(compact);form.Arrange(new Rect(new Point(0,0),compact));form.UpdateLayout();
        var all=Nodes(form).ToArray();
        T Field<T>(string group,string label) where T:Control=>all.OfType<T>().Single(x=>AutomationProperties.GetName(x)==group+" "+label);
        void Text(string g,string k,string v)=>Field<TextBox>(g,k).Text=v;
        void Select(string g,string k,string v)=>Field<ComboBox>(g,k).SelectedItem=v;
        var submit=all.OfType<Button>().Single(b=>Equals(b.Content,"原本を照合して仮登録"));
        var close=all.OfType<Button>().Single(b=>b.IsCancel);
        Need(submit.ActualHeight>0&&close.ActualHeight>0,"compact fixed action buttons");
        void Click()=>submit.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        var optional=all.OfType<CheckBox>().Single(b=>b.Content is TextBlock t&&t.Text.StartsWith("⑤",StringComparison.Ordinal));
        var checks=all.OfType<CheckBox>().Where(b=>b!=optional).ToArray();Need(checks.Length==6,"all explicit attestations present");
        void Confirm(){foreach(var c in checks)c.IsChecked=true;}
        var g0="① 出庫側の原本";var g1="② 入庫側の原本";var g2="③ 引継額を明記した独立原本";var g3="④ 費用・課税区分・従前簿価継承の記載";
        const string original="原本に明記された取得簿価（両通貨）";
        Need(all.OfType<TextBox>().All(x=>x.Text=="")&&all.OfType<ComboBox>().All(x=>x.SelectedIndex==-1),"never infer document fields");
        Click();Need(book.Count==0&&replies.Count==0,"blank input rejects");
        foreach(var (g,source) in new[]{(g0,"orig out"),(g1,"orig in"),(g2,"orig basis")})
        {
            Text(g,"資料／頁／欄",source);Text(g,"名義照合符号","SYN-O");Text(g,"金融機関照合符号","SYN-C");Text(g,"銘柄コード",id);
            Text(g,"原本の移管日","2025-01-05");Select(g,"原本通貨","USD");Select(g,"原本数量の単位","投資口数");Select(g,"外貨・円貨の金額の性質",original);
        }
        Select(g0,"記載口座","特定口座");Select(g1,"記載口座","一般口座");
        void Bal(string g,string prefix,string qty,string fx,string yen)
        {Text(g,prefix+"数量",qty);Text(g,prefix+"簿価（外貨）",fx);Text(g,prefix+"簿価（円）",yen);}
        Bal(g0,"直前","100","1500.500","198000");Bal(g0,"直後","60","900.375","118499.99");
        Bal(g1,"直前","0","0","0");Bal(g1,"直後","40","600.125","79500.01");
        Select(g2,"移管元","特定口座");Select(g2,"移管先","一般口座");Text(g2,"記載移管数量","40");
        Text(g2,"記載引継額（外貨）","600.125");Text(g2,"記載引継額（円）","79500.01");
        Text(g3,"上記3資料の記載位置とは異なる資料／頁／欄","orig tax");
        Confirm();optional.IsChecked=true;Need(checks.All(c=>c.IsChecked!=true),"enabling purchase revokes attestations");
        Confirm();optional.IsChecked=false;Need(checks.All(c=>c.IsChecked!=true),"hiding purchase revokes attestations");
        Confirm();Select(g0,"外貨・円貨の金額の性質","時価");Need(checks.All(c=>c.IsChecked!=true),"selection invalidates confirmation");
        Confirm();Click();Need(book.Count==0&&replies.Count==0,"market value cannot register");
        Select(g0,"外貨・円貨の金額の性質",original);Confirm();Text(g2,"記載引継額（外貨）","600.126");
        Need(checks.All(c=>c.IsChecked!=true),"editing a decimal invalidates confirmations");
        Confirm();Click();Need(book.Count==0&&replies.Count==0,"foreign evidence mismatch cannot register");
        Text(g2,"記載引継額（外貨）","600.125");Confirm();Click();Click();
        Need(book.Count==1&&replies.Count==2&&replies[0].Result==ManualDraftResult.RegisteredForReviewOnly&&
            replies[1].Result==ManualDraftResult.AlreadyRecordedForReviewOnly,"in-memory idempotent registration only");
        var row=replies[0].Row;
        Need(row.Currency=="USD"&&row.QuantityUnit=="投資口数"&&row.Quantity==40&&row.ForeignCost==600.125m&&row.Yen==79500.01m,"two-currency masked projection");

        var finalCut=new AccountCut(last,50,56,"cut 3");
        ManualForeignTransferDraftDialog.CheckCanOpen(ledger,id,end,finalCut,true);
        form=ManualForeignTransferDraftDialog.Build(id,end,finalCut,book,replies.Add);
        form.Measure(compact);form.Arrange(new Rect(new Point(0,0),compact));form.UpdateLayout();
        all=Nodes(form).ToArray();
        submit=all.OfType<Button>().Single(b=>Equals(b.Content,"原本を照合して仮登録"));
        optional=all.OfType<CheckBox>().Single(b=>b.Content is TextBlock t&&t.Text.StartsWith("⑤",StringComparison.Ordinal));
        checks=all.OfType<CheckBox>().Where(b=>b!=optional).ToArray();optional.IsChecked=true;
        foreach(var (g,source) in new[]{(g0,"later out"),(g1,"later in"),(g2,"later basis")})
        {
            Text(g,"資料／頁／欄",source);Text(g,"名義照合符号","SYN-O");Text(g,"金融機関照合符号","SYN-C");Text(g,"銘柄コード",id);
            Text(g,"原本の移管日","2025-01-25");Select(g,"原本通貨","USD");Select(g,"原本数量の単位","投資口数");Select(g,"外貨・円貨の金額の性質",original);
        }
        Select(g0,"記載口座","特定口座");Select(g1,"記載口座","一般口座");
        Bal(g0,"直前","66","908.492","119677.21");Bal(g0,"直後","56","798.259","104277.15");
        Bal(g1,"直前","40","600.125","79500.01");Bal(g1,"直後","50","710.358","94900.07");
        Select(g2,"移管元","特定口座");Select(g2,"移管先","一般口座");Text(g2,"記載移管数量","10");
        Text(g2,"記載引継額（外貨）","110.233");Text(g2,"記載引継額（円）","15400.06");
        Text(g3,"上記3資料の記載位置とは異なる資料／頁／欄","later tax");
        const string g4="⑤ 直前に登録した移管との間にある特定口座の通常買付（任意）";
        Text(g4,"買付資料／頁／欄","purchase terms p4");Text(g4,"台帳原本の資料","synthetic ledger");
        Text(g4,"台帳頁","1");Text(g4,"統合台帳行番号","17");Text(g4,"名義照合符号","SYN-O");Text(g4,"金融機関照合符号","SYN-C");
        Text(g4,"銘柄コード",id);Select(g4,"支払通貨","USD");Text(g4,"約定日 yyyy-MM-dd","2025-01-08");Text(g4,"受渡日 yyyy-MM-dd","2025-01-10");
        Text(g4,"買付数量","6");Text(g4,"実支払額（外貨）","8.117");Text(g4,"実支払額（円）","1177.20");
        Confirm();Click();Need(book.Count==1&&replies.Count==2,"incorrect purchase yen cannot alter the first transfer");
        Text(g4,"実支払額（円）","1177.22");Need(checks.All(c=>c.IsChecked!=true),"purchase edit revokes attestations");
        Confirm();Click();Need(book.Count==2&&replies.Count==3&&replies[2].Row.ForeignCost==110.233m&&replies[2].Row.Yen==15400.06m&&
            replies[2].LocalEvidence.Basis.ForeignProof?.PriorSpecificPurchase?.LedgerRow==17,"documented intervening purchase and second transfer");
        ManualFxReviewPersistenceSmoke.Check(ledger,replies[0].LocalEvidence,compact);

    }
}
