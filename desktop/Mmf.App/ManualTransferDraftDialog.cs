using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using Mmf.Core;
namespace Mmf.App;

internal static class ManualTransferDraftDialog
{
    internal static void Show(Window owner,string code,AccountCut start,AccountCut end,ManualTransferDraftBook book)
    {
        var w=new Window{Owner=owner,Title="資料に明記された移管の仮登録（参考照合のみ）",Width=Math.Min(750,SystemParameters.WorkArea.Width),
            Height=Math.Min(735,SystemParameters.WorkArea.Height),WindowStartupLocation=WindowStartupLocation.CenterOwner};
        var body=new StackPanel{Margin=new Thickness(14)};
        var frame=new DockPanel();w.Content=frame;
        var close=new Button{Content="戻る",IsCancel=true,HorizontalAlignment=HorizontalAlignment.Right,Margin=new Thickness(8),Padding=new Thickness(8,4,8,4)};
        DockPanel.SetDock(close,Dock.Bottom);frame.Children.Add(close);
        frame.Children.Add(new ScrollViewer{Content=body,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled});
        void Header(string s){body.Children.Add(new TextBlock{Text=s,TextWrapping=TextWrapping.Wrap,FontWeight=FontWeights.SemiBold,Margin=new Thickness(0,6,0,3)});}
        Header($"銘柄 {code} ／ 残高区間 {start.Date:yyyy-MM-dd} の直後 ～ {end.Date:yyyy-MM-dd} 時点");
        Header("取引一覧に移管行がない場合の照合用です。金額や移管日を推定せず、独立した出庫側・入庫側・引継簿価の資料から各欄へ転記してください。実氏名や口座番号は不要です。確認済みの同一人物に付けたローカル符号を使ってください。");
        var proof=new CheckBox{Content=new TextBlock{Text="前後残高及び3資料の該当欄・同一所有者・銘柄・単位・通貨・移管日・引継簿価と、通常取引の実額・手数料を原本で確認しました。",TextWrapping=TextWrapping.Wrap},Margin=new Thickness(0,5,0,3)};
        var excluded=new CheckBox{Content=new TextBlock{Text="区間内に他の未記載移管、外部入出庫、分割・併合、数量単位変更等がないことを資料で確認しました。",TextWrapping=TextWrapping.Wrap}};
        var status=new TextBlock{TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,6,0,6)};
        void Reset(){status.Text="";proof.IsChecked=false;excluded.IsChecked=false;}
        TextBox Field(Panel row,string label,int width=130)
        {
            var col=new StackPanel{Margin=new Thickness(0,0,8,3)};
            var box=new TextBox{MinWidth=width,MaxLength=500};
            col.Children.Add(new TextBlock{Text=label});col.Children.Add(box);row.Children.Add(col);
            box.TextChanged+=(_,_)=>Reset();return box;
        }
        ComboBox Side(Panel row,string label)
        {
            var col=new StackPanel{Margin=new Thickness(0,0,8,3)};col.Children.Add(new TextBlock{Text=label});
            var box=new ComboBox{ItemsSource=new[]{"一般","特定"},MinWidth=90,SelectedIndex=-1};
            col.Children.Add(box);row.Children.Add(col);box.SelectionChanged+=(_,_)=>Reset();return box;
        }
        Account Which(ComboBox s)=>s.SelectedIndex switch {0=>Account.General,1=>Account.Specific,_=>throw new System.IO.InvalidDataException("資料の口座区分を選択してください。")};
        WrapPanel Row(){var panel=new WrapPanel();body.Children.Add(panel);return panel;}
        decimal Num(TextBox t)
        {
            string s=t.Text;int dot=s.IndexOf('.');
            if(s.Length==0||s.Length>26||s[0]=='.'||s[^1]=='.'||s.Any(c=>c!='.'&&(c<'0'||c>'9'))||s.Count(c=>c=='.')>1||
                (dot>=0&&s.Length-dot-1>12)||!decimal.TryParse(s,NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out var n))
                throw new System.IO.InvalidDataException("数量・簿価は桁区切りなしの半角数値、小数12桁以内で、資料どおりに入力してください。");
            return n;
        }
        DateOnly Day(TextBox t)=>DateOnly.TryParseExact(t.Text,"yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out var d)?d:
            throw new System.IO.InvalidDataException("移管日は各資料に明記された年月日を yyyy-MM-dd 形式で入力してください。");
        (TextBox Ref,TextBox Owner,TextBox Code,TextBox Currency,TextBox Date) Common()
        {
            var line=Row();var reference=Field(line,"資料／頁／欄",210);var id=Field(line,"所有者照合符号",95);
            var security=Field(line,"銘柄コード",95);var currency=Field(line,"通貨（JPYのみ）",80);var date=Field(line,"実日付 yyyy-MM-dd",120);
            return(reference,id,security,currency,date);
        }
        Func<ManualStockSide> Entry(string label)
        {
            Header(label);var c=Common();var r=Row();var account=Side(r,"口座");
            var units0=Field(r,"直前数量");var units1=Field(r,"直後数量");var yen0=Field(r,"直前簿価（円）");var yen1=Field(r,"直後簿価（円）");
            return ()=>new(c.Ref.Text,c.Owner.Text,c.Code.Text,c.Currency.Text,Which(account),Day(c.Date),Num(units0),Num(units1),Num(yen0),Num(yen1));
        }
        var debit=Entry("① 独立した出庫側資料");var credit=Entry("② 独立した入庫側資料");
        Header("③ 引継簿価を明記した資料（差額を算定して転記することは不可）");
        var cert=Common();var cr=Row();var from=Side(cr,"移管元");var to=Side(cr,"移管先");var units=Field(cr,"記載移管数量");var basis=Field(cr,"記載引継簿価（円）");
        body.Children.Add(proof);body.Children.Add(excluded);
        var submit=new Button{Content="資料を照合して参照専用で仮登録",Padding=new Thickness(8,4,8,4),
            HorizontalAlignment=HorizontalAlignment.Left,Margin=new Thickness(0,6,0,0)};body.Children.Add(submit);body.Children.Add(status);
        proof.Unchecked+=(_,_)=>status.Text="";excluded.Unchecked+=(_,_)=>status.Text="";
        submit.Click+=(_,_)=>{
            status.Text="";
            try
            {
                var certValue=new ManualCarryBasis(cert.Ref.Text,cert.Owner.Text,cert.Code.Text,cert.Currency.Text,Which(from),Which(to),Day(cert.Date),Num(units),Num(basis));
                var result=book.Register(new(start,end,debit(),credit(),certValue),proof.IsChecked==true,excluded.IsChecked==true);
                status.Text=(result==ManualDraftResult.RegisteredForReviewOnly?"仮登録しました。":"同じ資料は既に仮登録済みです。")+
                    " この残高照合画面内："+book.Count+"件。申告用取得費・計算・保存履歴には反映していません。";
            }catch(Exception ex) when(ex is System.IO.InvalidDataException or OverflowException or ArgumentException)
            {status.Text="保留："+(ex is System.IO.InvalidDataException?ex.Message:"照合値の形式または範囲を確認してください。");}
        };
        Header("前の残高照合画面を閉じると仮登録は消えます。証跡の真正性、出国・帰国に関する税務上の適格性はこの画面では認定しません。");
        w.ShowDialog();
    }
}
