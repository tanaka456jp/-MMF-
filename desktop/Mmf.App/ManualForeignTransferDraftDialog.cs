using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using Mmf.Core;

namespace Mmf.App;

// Project no private source locator, owner/institution code, or customer name into the overview.
internal sealed record ManualForeignDraftRow(DateOnly Start,DateOnly End,DateOnly Date,string Code,string Currency,
    string QuantityUnit,decimal Quantity,decimal ForeignCost,decimal Yen);
internal sealed record ManualForeignDraftReply(ManualDraftResult Result,ManualForeignDraftRow Row,ManualTransferEvidence LocalEvidence);

internal static class ManualForeignTransferDraftDialog
{
    internal static string? NativeCurrencyHold(NativePreview ledger,string code)
    {
        var currencies=ledger.Rows.Where(r=>r.Code==code).Select(r=>r.Currency).Distinct(StringComparer.Ordinal).ToArray();
        return currencies.Length==0||currencies.Length==1&&MurcAnnual.SupportedCurrencies.Contains(currencies[0])?null:
            "対象銘柄の通常取引が対応する単一の外貨ではありません。円建ては円建て用の操作をご利用ください。";
    }
    // This only opens the entry form. It neither fabricates an event nor validates acquisition cost.
    internal static void CheckCanOpen(NativePreview ledger,string code,AccountCut start,AccountCut end,bool originalChecked)
    {
        if(!ManualForeignEntrySources.AreDistinct(start.Evidence,end.Evidence))
            throw new InvalidDataException("開始・終了の原本は、それぞれ別の資料／頁／欄を入力してください。不可視文字や表記ゆれだけの違いは認めません。");
        var review=TransferBalanceEvidence.Assess(ledger,code,start,end,originalChecked);
        if(NativeCurrencyHold(ledger,code) is string why)throw new InvalidDataException(why);
        if(review.From!=Account.Specific||review.To!=Account.General||review.NetQuantity<=0)
            throw new InvalidDataException("特定→一般の正の純移動を確認できません。差額から個別移管を推定しません。");
    }
    static string UnitLabel(ManualForeignQuantityUnit unit)=>unit switch
    {
        ManualForeignQuantityUnit.FundUnits=>"投資口数",ManualForeignQuantityUnit.EquityShares=>"株数",
        ManualForeignQuantityUnit.BondFaceCurrencyUnits=>"額面通貨単位",_=>throw new InvalidDataException("数量単位を確認してください。")
    };
    internal static decimal Number(string input,string label)
    {
        int dot=input.IndexOf('.');
        if(input.Length is 0 or >26||input[0]=='.'||input[^1]=='.'||input.Count(c=>c=='.')>1||
           input.Any(c=>c!='.'&&(c<'0'||c>'9'))||dot>=0&&input.Length-dot-1>12||
           !decimal.TryParse(input,NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out var value)||value>1000000000000m)
            throw new InvalidDataException(label+"：半角数字、小数12桁以内、桁区切りなしで記入してください。未記載と0は区別します。");
        return value;
    }
    static DateOnly Day(string input,string label)=>DateOnly.TryParseExact(input,"yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out var d)
        ?d:throw new InvalidDataException(label+"：原本に記載された日付を yyyy-MM-dd で入力してください。");
    static int RowNumber(string s)=>s.Length is >0 and <=10&&s.All(c=>c is >= '0' and <= '9')&&
        int.TryParse(s,NumberStyles.None,CultureInfo.InvariantCulture,out int n)&&n>0?n:throw new InvalidDataException("統合台帳の行番号を正の整数で入力してください。");

    internal static ManualForeignDraftReply? Show(Window owner,string code,AccountCut start,AccountCut end,ManualTransferDraftBook book)
    {
        var window=new Window{Owner=owner,Title="外貨建て移管｜原本照合・画面内の仮登録",Width=Math.Min(850,SystemParameters.WorkArea.Width),
            Height=Math.Min(760,SystemParameters.WorkArea.Height),WindowStartupLocation=WindowStartupLocation.CenterOwner};
        ManualForeignDraftReply? reply=null;
        window.Content=Build(code,start,end,book,value=>{reply=value;window.DialogResult=true;});
        window.ShowDialog();return reply;
    }
    // Used by the product dialog and its offline WPF smoke test, with identical controls and event handlers.
    internal static DockPanel Build(string code,AccountCut start,AccountCut end,ManualTransferDraftBook book,Action<ManualForeignDraftReply> accepted)
    {
        var frame=new DockPanel();
        var commands=new StackPanel{Margin=new Thickness(10,3,10,6)};
        DockPanel.SetDock(commands,Dock.Bottom);frame.Children.Add(commands);
        var status=new TextBlock{TextWrapping=TextWrapping.Wrap,MaxHeight=60};commands.Children.Add(status);
        var commandRow=new WrapPanel();commands.Children.Add(commandRow);
        var submit=new Button{Content="原本を照合して仮登録",Padding=new Thickness(8,4,8,4)};
        var close=new Button{Content="登録せず戻る",IsCancel=true,Padding=new Thickness(8,4,8,4),Margin=new Thickness(6,0,0,0)};
        commandRow.Children.Add(submit);commandRow.Children.Add(close);
        var body=new StackPanel{Margin=new Thickness(12)};
        frame.Children.Add(new ScrollViewer{Content=body,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled});
        void Heading(Panel parent,string text)=>parent.Children.Add(new TextBlock{Text=text,FontWeight=FontWeights.SemiBold,
            TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,8,0,4)});
        void Note(Panel parent,string text)=>parent.Children.Add(new TextBlock{Text=text,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,1,0,4)});
        Heading(body,$"{code}　{start.Date:yyyy-MM-dd} の直後から {end.Date:yyyy-MM-dd} まで");
        Note(body,"対象は同一名義・同一金融機関の特定→一般への移管です。各原本の記載を別々に入力してください。移管日・数量・簿価の自動補完はしません。時価や移管日の為替換算額は使えません。");
        Note(body,"この画面で仮登録しても保存・申告用計算は行いません。資料欄には頁・欄などの識別位置を、名義・金融機関にはローカルの照合符号を使ってください。実氏名・口座番号は不要です。");

        var attestations=new List<CheckBox>();
        CheckBox Attestation(string label)
        {
            var check=new CheckBox{Content=new TextBlock{Text=label,TextWrapping=TextWrapping.Wrap},Margin=new Thickness(0,3,0,2)};
            attestations.Add(check);check.Unchecked+=(_,_)=>status.Text="";return check;
        }
        void Invalidate(){foreach(var check in attestations)check.IsChecked=false;status.Text="";}
        WrapPanel Line(Panel parent){var row=new WrapPanel();parent.Children.Add(row);return row;}
        void AddControl(Panel row,string label,string group,Control field)
        {
            AutomationProperties.SetName(field,group+" "+label);
            var box=new StackPanel{Margin=new Thickness(0,0,8,4)};box.Children.Add(new TextBlock{Text=label,TextWrapping=TextWrapping.Wrap});
            box.Children.Add(field);row.Children.Add(box);
        }
        TextBox Field(Panel row,string label,string group,int width=115)
        {
            var field=new TextBox{Width=width,MaxLength=500};AddControl(row,label,group,field);field.TextChanged+=(_,_)=>Invalidate();return field;
        }
        ComboBox Choice(Panel row,string label,string group,IEnumerable<string> options,int width=128)
        {
            var field=new ComboBox{ItemsSource=options.ToArray(),SelectedIndex=-1,Width=width};AddControl(row,label,group,field);
            field.SelectionChanged+=(_,_)=>Invalidate();return field;
        }
        static InvalidDataException PointTo(Control control,string message)
        {control.BringIntoView();control.Focus();return new InvalidDataException(message);}
        string Required(TextBox field,string label)=>!string.IsNullOrWhiteSpace(field.Text)?field.Text:
            throw PointTo(field,label+"：原本の記載位置または照合符号を入力してください。");
        decimal Amount(TextBox field,string label)
        {try{return Number(field.Text,label);}catch(InvalidDataException ex){throw PointTo(field,ex.Message);}}
        DateOnly Date(TextBox field,string label)
        {try{return Day(field.Text,label);}catch(InvalidDataException ex){throw PointTo(field,ex.Message);}}
        int OriginalRow(TextBox field)
        {try{return RowNumber(field.Text);}catch(InvalidDataException ex){throw PointTo(field,ex.Message);}}
        string Pick(ComboBox c,string label)=>c.SelectedItem is string value?value:throw PointTo(c,label+"を原本で確認して選択してください。");
        Account ReadAccount(ComboBox c,string label)=>Pick(c,label) switch{"特定口座"=>Account.Specific,"一般口座"=>Account.General,
            _=>throw new InvalidDataException(label+"：対象外の口座です。")};
        ManualForeignQuantityUnit ReadUnit(ComboBox c,string label)=>Pick(c,label) switch{
            "投資口数"=>ManualForeignQuantityUnit.FundUnits,"株数"=>ManualForeignQuantityUnit.EquityShares,"額面通貨単位"=>ManualForeignQuantityUnit.BondFaceCurrencyUnits,
            _=>throw new InvalidDataException(label+"：対応する単位を確認できません。")};
        ManualForeignCostOrigin ReadOrigin(ComboBox c,string label)=>Pick(c,label) switch{
            "原本に明記された取得簿価（両通貨）"=>ManualForeignCostOrigin.DirectDocumentedAcquisitionCost,"時価"=>ManualForeignCostOrigin.MarketValue,
            "移管日レートによる換算"=>ManualForeignCostOrigin.ConvertedAtTransferRate,_=>ManualForeignCostOrigin.Unknown};

        (TextBox Doc,TextBox Owner,TextBox Bank,TextBox Code,ComboBox Ccy,TextBox Date,ComboBox Unit,ComboBox Origin) Common(Panel pane,string group)
        {
            var a=Line(pane);var doc=Field(a,"資料／頁／欄",group,185);var who=Field(a,"名義照合符号",group);var bank=Field(a,"金融機関照合符号",group);
            var security=Field(a,"銘柄コード",group);var b=Line(pane);
            return (doc,who,bank,security,Choice(b,"原本通貨",group,MurcAnnual.SupportedCurrencies,82),Field(b,"原本の移管日",group),
                Choice(b,"原本数量の単位",group,["投資口数","株数","額面通貨単位"]),Choice(b,"外貨・円貨の金額の性質",group,
                ["原本に明記された取得簿価（両通貨）","時価","移管日レートによる換算","不明"],245));
        }
        Func<ManualStockSide> Side(string title)
        {
            Heading(body,title);var c=Common(body,title);var accounts=Line(body);
            var account=Choice(accounts,"記載口座",title,["特定口座","一般口座"]);var before=Line(body);var after=Line(body);
            var q0=Field(before,"直前数量",title);var f0=Field(before,"直前簿価（外貨）",title);var y0=Field(before,"直前簿価（円）",title);
            var q1=Field(after,"直後数量",title);var f1=Field(after,"直後簿価（外貨）",title);var y1=Field(after,"直後簿価（円）",title);
            return ()=>new ManualStockSide(Required(c.Doc,title+"の資料"),Required(c.Owner,title+"の名義"),Required(c.Code,title+"の銘柄コード"),Pick(c.Ccy,title+"の通貨"),ReadAccount(account,title+"の口座"),Date(c.Date,title+"の移管日"),
                Amount(q0,title+"の直前数量"),Amount(q1,title+"の直後数量"),Amount(y0,title+"の直前円簿価"),Amount(y1,title+"の直後円簿価"))
                {ForeignProof=new(Amount(f0,title+"の直前外貨簿価"),Amount(f1,title+"の直後外貨簿価"),ReadOrigin(c.Origin,title+"の金額の性質"),ReadUnit(c.Unit,title+"の数量単位"))
                    {CustodianKey=Required(c.Bank,title+"の金融機関")}};
        }
        var debit=Side("① 出庫側の原本");var credit=Side("② 入庫側の原本");
        const string third="③ 引継額を明記した独立原本";Heading(body,third);var basis=Common(body,third);
        var line=Line(body);var from=Choice(line,"移管元",third,["特定口座","一般口座"]);var to=Choice(line,"移管先",third,["特定口座","一般口座"]);
        var am=Line(body);var q=Field(am,"記載移管数量",third);var f=Field(am,"記載引継額（外貨）",third);var y=Field(am,"記載引継額（円）",third);
        const string terms="④ 費用・課税区分・従前簿価継承の記載";Heading(body,terms);
        var termsRef=Field(Line(body),"上記3資料の記載位置とは異なる資料／頁／欄",terms,270);
        var fees=Attestation("費用・手数料・簿価調整がないことを、この欄で確認しました。");
        var taxable=Attestation("同一名義・同一金融機関内の課税口座間の移管であることを確認しました。");
        var carry=Attestation("出国・帰国の影響を含め、従前の取得簿価を引き継ぐことを確認しました。");

        const string buyTitle="⑤ 直前に登録した移管との間にある特定口座の通常買付（任意）";
        var useBuy=new CheckBox{Content=new TextBlock{Text=buyTitle,TextWrapping=TextWrapping.Wrap},Margin=new Thickness(0,8,0,3)};
        body.Children.Add(useBuy);var buyPane=new StackPanel{Visibility=Visibility.Collapsed};body.Children.Add(buyPane);
        useBuy.Checked+=(_,_)=>{buyPane.Visibility=Visibility.Visible;Invalidate();};
        useBuy.Unchecked+=(_,_)=>{buyPane.Visibility=Visibility.Collapsed;Invalidate();};
        Note(buyPane,"対象は隣接する2回の移管の間にある外貨MMFの買付1件です。先の移管を先に仮登録してください。独立した買付資料と台帳原本の明細行を照合します。");
        var p1=Line(buyPane);var bDoc=Field(p1,"買付資料／頁／欄",buyTitle,170);var bLedger=Field(p1,"台帳原本の資料",buyTitle);var bPage=Field(p1,"台帳頁",buyTitle);var bRow=Field(p1,"統合台帳行番号",buyTitle);
        var p2=Line(buyPane);var bWho=Field(p2,"名義照合符号",buyTitle);var bBank=Field(p2,"金融機関照合符号",buyTitle);var bCode=Field(p2,"銘柄コード",buyTitle);
        var bCurrency=Choice(p2,"支払通貨",buyTitle,MurcAnnual.SupportedCurrencies,82);
        var p3=Line(buyPane);var bTrade=Field(p3,"約定日 yyyy-MM-dd",buyTitle);var bSettle=Field(p3,"受渡日 yyyy-MM-dd",buyTitle);
        var p4=Line(buyPane);var bQ=Field(p4,"買付数量",buyTitle);var bF=Field(p4,"実支払額（外貨）",buyTitle);var bY=Field(p4,"実支払額（円）",buyTitle);
        var bFee=Attestation("買付の取得費用を含む両通貨の実支払額を、原本の同一明細で確認しました。");buyPane.Children.Add(bFee);
        ManualForeignPurchaseProof? Buy()=>useBuy.IsChecked!=true?null:new(Required(bDoc,"買付資料"),Required(bLedger,"買付の台帳資料"),Required(bPage,"買付の台帳頁"),OriginalRow(bRow),Required(bWho,"買付の名義"),Required(bBank,"買付の金融機関"),
            Required(bCode,"買付銘柄"),Pick(bCurrency,"買付の支払通貨"),Date(bTrade,"約定日"),Date(bSettle,"受渡日"),Amount(bQ,"買付数量"),
            Amount(bF,"買付の外貨実支払額"),Amount(bY,"買付の円貨実支払額"),bFee.IsChecked==true);

        Heading(body,"⑥ 入力後に確認");Note(body,"日付は yyyy-MM-dd、数値は半角・桁区切りなしで入力します。各欄を変更すると確認済みチェックは解除されます。");
        body.Children.Add(fees);body.Children.Add(taxable);body.Children.Add(carry);
        var original=Attestation("口座別残高・3資料・簿価継承資料を原本と照合し、名義・金融機関・銘柄・日付・単位及び通常売買の実額を確認しました。");
        var excluded=Attestation("期間内の他の移管・外部入出庫・分割・併合・単位変更など、未説明の異動はありません。");
        body.Children.Add(original);body.Children.Add(excluded);
        submit.Click+=(_,_)=>{
            status.Text="";
            try
            {
                var outSide=debit();var inSide=credit();
                var cert=new ManualCarryBasis(Required(basis.Doc,third+"の資料"),Required(basis.Owner,third+"の名義"),Required(basis.Code,third+"の銘柄コード"),Pick(basis.Ccy,third+"の通貨"),
                    ReadAccount(from,"移管元"),ReadAccount(to,"移管先"),Date(basis.Date,third+"の移管日"),Amount(q,"記載移管数量"),Amount(y,"記載引継額（円）"))
                    {ForeignProof=new(Amount(f,"記載引継額（外貨）"),ReadOrigin(basis.Origin,third+"の金額の性質"),ReadUnit(basis.Unit,third+"の数量単位"))
                    {CustodianKey=Required(basis.Bank,third+"の金融機関"),ContinuitySource=Required(termsRef,terms+"の資料"),NoFeesOrAdjustments=fees.IsChecked==true,TaxableInternalTransfer=taxable.IsChecked==true,
                    HistoricalCarryConfirmed=carry.IsChecked==true,PriorSpecificPurchase=Buy()}};
                var evidence=new ManualTransferEvidence(start,end,outSide,inSide,cert);
                var result=book.RegisterForeign(evidence,original.IsChecked==true,excluded.IsChecked==true);
                var proof=cert.ForeignProof!;
                accepted(new(result,new(start.Date,end.Date,cert.Date,cert.Code,cert.Currency,UnitLabel(proof.Unit),cert.Units,proof.Carried!.Value,cert.Yen),evidence));
            }
            catch(Exception ex) when(ex is InvalidDataException or OverflowException or ArgumentException)
            {status.Text="保留："+(ex is InvalidDataException?ex.Message:"値・日付・桁数を原本どおりに確認してください。");}
        };
        return frame;
    }
}
