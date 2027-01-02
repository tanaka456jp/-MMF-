using System.Globalization;
using ClosedXML.Excel;
namespace Mmf.Core;

public record ReportPage(string Heading,string Security,string Currency,string Scope,string[] Headers,string[][] Rows)
{
    // Optional presentation metadata, indexed by zero-based data row and column.
    public IReadOnlyDictionary<(int Row,int Column),InlineReportAmount>? Amounts { get; init; }
    public bool Landscape { get; init; }
    public bool PrimaryLayout { get; init; }
}
public record ReportBook(string Customer,string Period,string Mode,IReadOnlyList<ReportPage> Pages)
{
    public const string Warning="検証用・申告不可";
}
public static class ReferenceReports
{
    public static string N(decimal? x)=>x?.ToString("#,##0.############################",CultureInfo.InvariantCulture)??"—";
    // Presentation only: same pre-product-rounding yen per one quantity unit
    // for both accounts, all report/UI paths. Real calculations remain unchanged.
    public static string PerQuantityYen(Opening balance)
    {
        if(balance.Quantity==0)return N(null);
        try
        {
            var value=balance.YenCost/balance.Quantity;
            return value==0&&balance.YenCost>0?"表示精度未満":N(value);
        }
        catch(OverflowException){return "表示範囲超過";}
    }
    static string Day(DateOnly? d)=>d?.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture)??"—";
    public static string ProfileLabel(BasisProfile p)=>p switch {
        BasisProfile.GeneralShares=>"株式・一般",
        BasisProfile.GeneralFund10000=>"円建投信・一般",
        BasisProfile.GeneralMmf=>"外貨MMF・一般",
        BasisProfile.NomuraSpecificShares=>"野村株式・特定",
        BasisProfile.NomuraSpecificMmf=>"野村外貨MMF・特定",
        BasisProfile.SbiSpecificMmf=>"SBI外貨MMF・特定",
        _=>throw new InvalidDataException("商品別規則が不正です。")};
    public static double[] ColumnWidths(int cols)=>cols switch {
        2=>[50,46],3=>[40,28,28],4=>[22,23,27,24],8=>[15,12,10,12,10,12,12,24],
        _=>throw new InvalidDataException("帳票列数が不正です。")};
    // Conservative estimate for explicit line breaks and wide Japanese glyphs.
    // The Excel renderer is checked separately with real PDF output.
    static double TextHeight(string value,double width,double fontSize,double minimum)
    {
        int capacity=Math.Max(4,(int)(width*0.72*10/fontSize));
        int lines=value.Replace("\r\n","\n").Replace('\r','\n').Split('\n')
            .Sum(line=>Math.Max(1,(line.Sum(ch=>ch<=127?1:2)+capacity-1)/capacity));
        var height=Math.Max(minimum,lines*(fontSize+5)+10);
        if(height>380)throw new InvalidDataException("帳票の出典・説明が長すぎます。原本情報を確認してください。");
        return height;
    }
    // Compact only the primary banner minima; retain the full text estimator
    // and identical pagination/export budgets for long customer/scope strings.
    static double PrimaryBannerMinimum(int row)=>row switch {1=>25,2=>20,3=>20,4=>20,_=>28};
    // Keep wrapped text at its estimated height; only remove the old
    // unconditional 30-point floor for short, single-line primary rows.
    // Paired amounts retain the existing floor and full text estimate.
    static double PrimaryRowHeight(ReportPage page,int row,double[] widths)
    {
        bool paired=page.Amounts!=null&&page.Amounts.Keys.Any(k=>k.Row==row);
        return page.Rows[row].Select((v,c)=>TextHeight(v,widths[c],11,paired?30:26)).Max();
    }
    // Split primary projections before rendering, using the same Excel height
    // estimator and preserving every row and its rich-text amount metadata.
    // Keep the complete evidence in the same report book, with stable
    // account-local identifiers assigned before pagination.
    static IEnumerable<ReportPage> SeparatePrimaryEvidence(ReportPage page)
    {
        if(!page.PrimaryLayout||page.Landscape||page.Headers.Length!=10||page.Rows.Length==0)
        { yield return page; yield break; }
        var rows=new string[page.Rows.Length][];
        var evidence=new string[page.Rows.Length][];
        for(int i=0;i<rows.Length;i++)
        {
            if(page.Rows[i].Length!=10)throw new InvalidDataException("帳票列数が不正です。");
            var id="R"+(i+1).ToString("D6",CultureInfo.InvariantCulture);
            rows[i]=(string[])page.Rows[i].Clone();
            evidence[i]=[id,rows[i][0],rows[i][9]];
            rows[i][9]=id;
        }
        yield return page with {Rows=rows};
        yield return new ReportPage("明細表・確認根拠別表",page.Security,page.Currency,page.Scope,
            ["参照番号","取引日","原本・確認根拠"],evidence){PrimaryLayout=true};
    }
    public static ReportBook PaginatePrimary(ReportBook book)
    {
        var pages=new List<ReportPage>();
        foreach(var page in book.Pages.SelectMany(SeparatePrimaryEvidence))
        {
            if(!page.PrimaryLayout)throw new InvalidDataException("主要帳票専用です。");
            var weights=page.Headers.Length==3?new double[]{12,18,70}:page.Landscape?PrimaryReportLayout.SummaryWeights():PrimaryReportLayout.DetailWeights();
            var widths=weights.Select(w=>w/weights.Sum()*(page.Landscape?135d:96d)).ToArray();
            if(widths.Length!=page.Headers.Length||page.Rows.Any(r=>r.Length!=widths.Length))
                throw new InvalidDataException("帳票列数が不正です。");
            if(page.Amounts!=null&&page.Amounts.Any(e=>e.Key.Row<0||e.Key.Row>=page.Rows.Length||e.Key.Column<0||e.Key.Column>=widths.Length||page.Rows[e.Key.Row][e.Key.Column]!=e.Value.Text))
                throw new InvalidDataException("帳票金額の表示情報が一致しません。");
            double width=widths.Sum();
            double budget=(page.Landscape?500:740)
                -TextHeight(ReportBook.Warning+" | "+page.Heading,width,15,PrimaryBannerMinimum(1))
                -TextHeight("顧客："+book.Customer+" / "+book.Period,width,11,PrimaryBannerMinimum(2))
                -TextHeight(page.Security+" / "+page.Currency,width,11,PrimaryBannerMinimum(3))
                -TextHeight(book.Mode+" / "+page.Scope,width,11,PrimaryBannerMinimum(4))
                -page.Headers.Select((v,i)=>TextHeight(v,widths[i],11,25)).Max()
                -TextHeight("検証用・申告不可 / 数値は精度保持の文字列 / 500 / 500",width,11,28);
            if(budget<=0)throw new InvalidDataException("帳票見出しがA4に収まりません。");
            int start=0;double used=0;
            void Flush(int end)
            {
                if(pages.Count>=500)throw new InvalidDataException("帳票ページ数を確認してください。");
                var amounts=page.Amounts?.Where(e=>e.Key.Row>=start&&e.Key.Row<end)
                    .ToDictionary(e=>(e.Key.Row-start,e.Key.Column),e=>e.Value);
                pages.Add(page with {Rows=page.Rows[start..end],Amounts=amounts});
                start=end;used=0;
            }
            for(int i=0;i<page.Rows.Length;i++)
            {
                double height=PrimaryRowHeight(page,i,widths);
                if(height>budget)throw new InvalidDataException("明細1行がA4に収まりません。");
                if(used+height>budget)Flush(i);
                used+=height;
            }
            if(start<page.Rows.Length||page.Rows.Length==0)Flush(page.Rows.Length);
        }
        if(pages.Count==0)throw new InvalidDataException("帳票がありません。");
        return book with {Pages=pages};
    }
    public static bool NumericColumn(int count,int index)=>(count is 2 or 3&&index>0)||(count==8&&index>=1&&index<=6);
    static string AccountName(Account a)=>a==Account.General?"一般口座":"特定口座";
    static string Period(DateOnly start,DateOnly end)
    {
        if(start>end)throw new InvalidDataException("対象期間が不正です。");
        return Day(start)+" ～ "+Day(end);
    }
    static ReportBook Book(string customer,string period,string mode,List<ReportPage> pages)
    {
        if(pages.Count is <1 or >500)throw new InvalidDataException("帳票は1～500ページの範囲で銘柄を選択してください。");
        return new(WorkSnapshot.Customer(customer),period,mode,pages);
    }
    internal static ReportBook BuildCustomerGeneralUnits(string customer,DateOnly asOf,CustomerUnitRow[] rows,CustomerUnitInventoryRow[] inventory)
    {
        if(rows.Length is <1 or >100||rows.Any(x=>x.AsOf!=asOf||!x.Choice.Ready||x.YenCost==null||x.Quote==null||x.Decimals==null))
            throw new InvalidDataException("基準日の確認済み一般口座比較を選択してください。");
        var matched=inventory.Count(x=>x.Status is "選択済・全口座数量範囲内" or "一般口座数量ゼロ・選択済");
        var coverage=inventory.Length==0?"原本残高照合対象なし・別途確認":
            $"原本残高照合：対象{inventory.Length}件・範囲確認{matched}件・要確認{inventory.Length-matched}件";
        // Persist coverage on EVERY output page without suggesting that an
        // all-account quantity range certifies the general-account basis.
        var scope="一般口座のみ・選択履歴の参考比較\n"+coverage+"（全保有銘柄・口座別残高は別途確認）";
        var pages=new List<ReportPage>();
        foreach(var chunk in rows.Chunk(4))
            pages.Add(new("選択銘柄・一般口座円貨取得単価一覧","基準日 "+Day(asOf),"銘柄別通貨",scope,
                ["銘柄・通貨","数量・円貨取得費","円貨単価・基準数量","商品別規則・履歴ID"],
                chunk.Select(x=>new[]{
                    x.Security+"\n"+x.Currency,
                    "数量 "+N(x.Quantity)+"\n円貨 "+N(x.YenCost),
                    N(x.Unit)+" 円\n基準数量 "+x.Quote+"\n小数 "+x.Decimals+" 桁",
                    x.Status+"\n"+x.Choice.Reference.Kind+"\n"+x.Choice.Reference.Id.ToString("D")
                }).ToArray()));
        return Book(customer,Day(asOf),"一般口座・選択銘柄の取得単価参考一覧",pages);
    }
    // Explicit opt-in for the two primary formats; do not replace legacy
    // reports or infer verified coverage from the last transaction.
    public static ReportBook BuildPrimaryDetail(string customer,DateOnly start,DateOnly confirmedEnd,ReferenceResult result,SecurityKey selected)
    {
        var accounts=result.Accounts.Where(a=>a.Key.Security==selected).ToArray();
        if(accounts.Length!=2||accounts.Count(a=>a.Key.Account==Account.General)!=1||accounts.Count(a=>a.Key.Account==Account.Specific)!=1)
            throw new InvalidDataException("口座構成不一致");
        if(result.Details.Any(x=>x.Security==selected.Name&&x.Currency==selected.Currency&&(x.Date<start||x.Date>confirmedEnd)))
            throw new InvalidDataException("確認期間外の取引");
        return PaginatePrimary(Book(customer,Period(start,confirmedEnd),"通常取引・丸め前参考計算",accounts.Select(a=>PrimaryDetailProjection.Build(a,result)).ToList()));
    }
    public static ReportBook BuildPrimarySummary(string customer,DateOnly start,DateOnly confirmedEnd,ReferenceResult result,SecurityKey selected)
    {
        var accounts=result.Accounts.Where(a=>a.Key.Security==selected).ToArray();
        if(accounts.Length!=2||accounts.Count(a=>a.Key.Account==Account.General)!=1||accounts.Count(a=>a.Key.Account==Account.Specific)!=1)
            throw new InvalidDataException("口座構成不一致");
        var page=PrimarySummaryProjection.Build(accounts.Single(a=>a.Key.Account==Account.General),accounts.Single(a=>a.Key.Account==Account.Specific),result,start,confirmedEnd);
        return PaginatePrimary(Book(customer,Period(start,confirmedEnd),"通常取引・丸め前参考計算",[page]));
    }
    public static ReportBook Build(string customer,DateOnly start,DateOnly end,ReferenceResult result,SecurityKey? selected=null)
    {
        var accounts=result.Accounts.Where(a=>selected==null||a.Key.Security==selected).ToArray();
        var pages=new List<ReportPage>();
        foreach(var group in accounts.GroupBy(a=>a.Key.Security))
        {
            var g=group.Single(a=>a.Key.Account==Account.General);
            var s=group.Single(a=>a.Key.Account==Account.Specific);
            var key=group.Key;
            string[] Line(string label,decimal? left,decimal? right)=>[label,N(left),N(right)];
            var openingG=new InlineReportAmount(g.Opening.YenCost,key.Currency=="JPY"?null:g.Opening.ForeignCost);
            var openingS=new InlineReportAmount(s.Opening.YenCost,key.Currency=="JPY"?null:s.Opening.ForeignCost);
            var closingG=new InlineReportAmount(g.YenCost,key.Currency=="JPY"?null:g.ForeignCost);
            var closingS=new InlineReportAmount(s.YenCost,key.Currency=="JPY"?null:s.ForeignCost);
            pages.Add(new ReportPage("銘柄別・口座別まとめ表",key.Name,key.Currency,"口座合算単価は表示しません。",
                ["項目","一般口座","特定口座"],[
                    Line("期首数量",g.Opening.Quantity,s.Opening.Quantity),
                    ["期首取得費（円・外貨）",openingG.Text,openingS.Text],
                    Line("期末数量",g.Quantity,s.Quantity),
                    ["期末取得費（円・外貨）",closingG.Text,closingS.Text],
                    ["1数量単位あたり参考単価（円）",PerQuantityYen(new(g.Quantity,g.ForeignCost,g.YenCost)),PerQuantityYen(new(s.Quantity,s.ForeignCost,s.YenCost))],
                    Line("期間内売却取得費（円）",g.SaleCost,s.SaleCost),
                    Line("期間内参考損益（円）",g.Gain,s.Gain)]) {
                    Amounts=new Dictionary<(int Row,int Column),InlineReportAmount> {
                        [(1,1)]=openingG,[(1,2)]=openingS,[(3,1)]=closingG,[(3,2)]=closingS
                    }
                });
            foreach(var account in group)
            {
                var rows=result.Details.Where(x=>x.Security==key.Name&&x.Currency==key.Currency&&x.Fx.Trade.Account==account.Key.Account).ToArray();
                if(rows.Length==0)continue;
                const string heading="取引明細";
                var scope=account.AccountName+"・参考単価は1数量単位あたりの円額（商品別丸め前・申告不可）";
                string[] headers=["約定日・取引","約定額（円・外貨）","残高簿価（円・外貨）","残高数量・単価・損益・為替・出典"];
                var widths=ColumnWidths(headers.Length);
                var chrome=TextHeight(ReportBook.Warning+" | "+heading,widths.Sum(),15,30)
                    +TextHeight("顧客："+customer+" / "+Period(start,end),widths.Sum(),11,34)
                    +TextHeight(key.Name+" / "+key.Currency,widths.Sum(),11,40)
                    +TextHeight("丸め前参考計算 / "+scope,widths.Sum(),11,40)
                    +headers.Select((v,i)=>TextHeight(v,widths[i],11,25)).Max()+28;
                var budget=700-chrome;
                var pending=new List<string[]>();double used=0;
                var amounts=new Dictionary<(int Row,int Column),InlineReportAmount>();
                void Flush()
                {
                    if(pending.Count==0)return;
                    pages.Add(new ReportPage(heading,key.Name,key.Currency,scope,headers,pending.ToArray()) { Amounts=new Dictionary<(int Row,int Column),InlineReportAmount>(amounts) });
                    pending.Clear();amounts.Clear();used=0;
                }
                foreach(var x in rows)
                {
                    var amount=new InlineReportAmount(x.Yen,key.Currency=="JPY"?null:x.Fx.Trade.ForeignAmount);
                    var balanceAmount=new InlineReportAmount(x.YenCost,key.Currency=="JPY"?null:x.Balance.ForeignCost);
                    string[] row=[
                        Day(x.Date)+"\n"+x.KindName+"\n数量 "+N(x.Fx.Trade.Quantity)+"\n受渡 "+Day(x.Fx.Trade.Receipt),
                        amount.Text,
                        balanceAmount.Text,
                        "残高 "+N(x.Quantity)+"\n参考単価 "+PerQuantityYen(new(x.Quantity,x.Balance.ForeignCost,x.YenCost))+"\n売却取得費 "+N(x.SaleCost)+"\n損益 "+N(x.Gain)+"\n"+x.Fx.Type+" "+N(x.Rate)+"\n"+x.FxSource+"\n"+x.Fx.Trade.Source+"\n原本行 "+x.Fx.Trade.Row];
                    // Use the same width/height model as XLSX and the existing transfer report.
                    // Refuse an oversized row; never crop its source, round its unit, or emit a partial book.
                    var height=row.Select((v,i)=>TextHeight(v,widths[i],11,76)).Max();
                    if(height>budget)throw new InvalidDataException("通常取引明細の1行がA4に収まりません。原本出典と数値を確認してください。");
                    if(pending.Count>=5||used+height>budget)Flush();
                    amounts.Add((pending.Count,1),amount);
                    amounts.Add((pending.Count,2),balanceAmount);
                    pending.Add(row);used+=height;
                }
                Flush();
            }
        }
        return Book(customer,Period(start,end),"丸め前参考計算",pages);
    }
    public static ReportBook BuildComparison(string customer,DateOnly start,DateOnly end,AccountSummary account,BasisResult result,BasisCarry? carry=null)
    {
        var key=account.Key.Security;var rule=result.Rule;
        if(carry!=null&&(carry.Key!=account.Key||carry.Rule!=rule||carry.Quantity!=account.Opening.Quantity))throw new InvalidDataException("商品別帳票の引継ぎ情報が一致しません。");
        var openingYen=carry?.YenCost??account.Opening.YenCost;
        var scope=account.AccountName+" / "+ProfileLabel(rule.Profile)+" / 基準数量 "+rule.Quote+" / 小数 "+rule.Decimals+" 桁 / "+rule.ConversionLabel+(rule.RequireVbaEvidence?" / VBA入力条件確認":" / 比較条件");
        var pages=new List<ReportPage>{
            new("商品別取得費・比較表",key.Name,key.Currency,scope,["項目","既存VBA方式の参考値"],[
                ["期首数量",N(account.Opening.Quantity)],["期首円貨取得費",N(openingYen)],["期末数量",N(result.Quantity)],
                ["期末円貨取得費",N(result.YenCost)],["基準数量あたり参考単価（円）",N(result.ClosingUnit)],
                ["期間内売却取得費（円）",N(result.Rows.Sum(x=>x.SaleCost??0))],["期間内参考損益（円）",N(result.Rows.Sum(x=>x.Gain??0))]])};
        // Preserve each transaction, including its exact evidence, on one worksheet
        // row. A fixed group of five may overflow Excel's page-height guard even
        // when each member fits on its own; measure before admitting another row.
        const string heading="商品別取得費・比較明細";
        string[] headers=["約定・受渡日・取引","約定額（円・外貨）","参考取得費・損益","原本出典・換算前円額"];
        var mode=rule.ConversionRounding==YenRounding.RequireInteger?"既存VBA商品別丸め比較・通常参考計算とは別":"選択式円貨換算端数処理・商品別参考比較";
        var period=Period(start,end);
        if(result.Rows.Count==0)return Book(customer,period,mode,pages);
        customer=WorkSnapshot.Customer(customer);
        var widths=ColumnWidths(headers.Length);var width=widths.Sum();
        // Match the existing PopulateExcel hard limit exactly, rather than
        // reject previously valid singletons using a tighter guessed margin.
        // 500 is the existing maximum page count; this bounds the footer.
        var budget=850-TextHeight(ReportBook.Warning+" | "+heading,width,15,30)
            -TextHeight("顧客："+customer+" / "+period,width,11,34)-TextHeight(key.Name+" / "+key.Currency,width,11,40)
            -TextHeight(mode+" / "+scope,width,11,40)-headers.Select((v,i)=>TextHeight(v,widths[i],11,25)).Max()
            -TextHeight("検証用・申告不可 / 数値は精度保持の文字列 / 500 / 500",width,11,28);
        var pending=new List<string[]>();var amounts=new Dictionary<(int Row,int Column),InlineReportAmount>();double used=0;
        void Flush()
        {
            if(pending.Count==0)return;
            pages.Add(new ReportPage(heading,key.Name,key.Currency,scope,headers,pending.ToArray()){Amounts=new Dictionary<(int Row,int Column),InlineReportAmount>(amounts)});
            pending.Clear();amounts.Clear();used=0;
        }
        foreach(var x in result.Rows)
        {
            var display=new InlineReportAmount(x.YenAmount,key.Currency=="JPY"?null:x.Trade.ForeignAmount);
            string[] row=[Day(x.Date)+"\n受渡 "+Day(x.Receipt)+"\n"+x.Kind+"\n数量 "+N(x.Trade.Quantity),display.Text,
                "単価 "+N(x.SaleUnit)+"\n売却取得費 "+N(x.SaleCost)+"\n損益 "+N(x.Gain)+"\n残高 "+N(x.Quantity)+"\n円簿価 "+N(x.YenCost),
                x.Trade.Source+"\n原本行 "+x.Trade.Row+(x.BeforeYenRounding.HasValue?"\n換算前 "+N(x.BeforeYenRounding):"")];
            var height=row.Select((v,i)=>TextHeight(v,widths[i],11,76)).Max();
            if(height>budget)throw new InvalidDataException("商品別比較明細の1行がA4に収まりません。原本出典と数値を確認してください。");
            if(pending.Count>=5||used+height>budget)Flush();
            amounts.Add((pending.Count,1),display);pending.Add(row);used+=height;
        }
        Flush();
        return Book(customer,period,mode,pages);
    }
    public static ReportBook BuildGeneralUnits(WorkSnapshot snapshot)
    {
        var pages=new List<ReportPage>();
        foreach(var chunk in GeneralUnitList.Build(snapshot).Chunk(5))
            pages.Add(new("一般口座・商品別参考取得単価一覧","選択銘柄","各銘柄の通貨","基準数量あたり・特定口座は含めません",
                ["銘柄・通貨","基準日・数量","取得費・単価（円）","計算条件・状態"],
                chunk.Select(x=>new[]{x.Security+"\n"+x.Currency,Day(x.AsOf)+"\n数量 "+N(x.Quantity),
                    "簿価 "+N(x.YenCost)+"\n単価 "+N(x.Unit)+"\n基準数量 "+N(x.Quote)+"\n小数桁 "+N(x.Decimals),x.Status}).ToArray()));
        return Book(snapshot.CustomerCode,Period(snapshot.Start,snapshot.End),"保存済み一般口座・商品別参考値",pages);
    }
    public static ReportBook BuildExternal(ExternalSnapshot snapshot)
    {
        var result=snapshot.Replay();var g=result.Result.General;var s=result.Result.Specific;
        string[] Line(string label,decimal? a,decimal? b)=>[label,N(a),N(b)];
        decimal Gain(Account account)=>result.Result.Details.Where(x=>x.Event is OrdinaryEvent e&&e.Trade.Account==account).Sum(x=>x.Gain??0);
        decimal Sold(Account account)=>result.Result.Details.Where(x=>x.Event is OrdinaryEvent e&&e.Trade.Account==account).Sum(x=>x.SaleCost??0);
        var openingG=new InlineReportAmount(snapshot.General.YenCost,result.Key.Currency=="JPY"?null:snapshot.General.ForeignCost);
        var openingS=new InlineReportAmount(snapshot.Specific.YenCost,result.Key.Currency=="JPY"?null:snapshot.Specific.ForeignCost);
        var closingG=new InlineReportAmount(g.YenCost,result.Key.Currency=="JPY"?null:g.ForeignCost);
        var closingS=new InlineReportAmount(s.YenCost,result.Key.Currency=="JPY"?null:s.ForeignCost);
        var pages=new List<ReportPage>{new ReportPage("外部入出庫・口座別まとめ表",result.Key.Name,result.Key.Currency,"確認済み外部移管を含む参考値",
            ["項目","一般口座","特定口座"],[
                Line("期首数量",snapshot.General.Quantity,snapshot.Specific.Quantity),["期首取得費（円・外貨）",openingG.Text,openingS.Text],
                Line("期末数量",g.Quantity,s.Quantity),["期末取得費（円・外貨）",closingG.Text,closingS.Text],
                ["1数量単位あたり参考単価（円）",PerQuantityYen(g),PerQuantityYen(s)],
                Line("期間内売却取得費（円）",Sold(Account.General),Sold(Account.Specific)),Line("期間内参考損益（円）",Gain(Account.General),Gain(Account.Specific))]) { Amounts=new Dictionary<(int Row,int Column),InlineReportAmount> { [(1,1)]=openingG,[(1,2)]=openingS,[(3,1)]=closingG,[(3,2)]=closingS } }};
        const string heading="外部入出庫・取引明細", mode="外部入出庫を含む丸め前参考計算 / 円単価は表示精度内の近似を含む";
        const string scope="取引後の口座別参考単価：1数量単位あたりの円額（商品別丸め前・申告不可）";
        string[] headers=["取引日・口座","取引金額","一般数量・円単価","一般取得費","特定数量・円単価","特定取得費","売却取得費・損益","原本・確認根拠"];
        var widths=ColumnWidths(headers.Length);
        var period=Period(result.Start,result.End);
        var budget=700-TextHeight(ReportBook.Warning+" | "+heading,widths.Sum(),15,30)
            -TextHeight("顧客："+snapshot.CustomerCode+" / "+period,widths.Sum(),11,34)
            -TextHeight(result.Key.Name+" / "+result.Key.Currency,widths.Sum(),11,40)
            -TextHeight(mode+" / "+scope,widths.Sum(),11,40)-headers.Select((v,i)=>TextHeight(v,widths[i],11,25)).Max()-28;
        var pending=new List<string[]>();var amounts=new Dictionary<(int Row,int Column),InlineReportAmount>();double used=0;
        void Flush()
        {
            if(pending.Count==0)return;
            pages.Add(new ReportPage(heading,result.Key.Name,result.Key.Currency,scope,headers,pending.ToArray()){Amounts=new Dictionary<(int Row,int Column),InlineReportAmount>(amounts)});
            pending.Clear();amounts.Clear();used=0;
        }
        foreach(var x in result.Result.Details)
        {
            var e=x.Event;string label,amount,evidence;InlineReportAmount display;
            if(e is ExternalTransferEvent t)
            {label=(t.Incoming?"外部入庫":"外部出庫")+" / "+AccountName(t.Account);display=new InlineReportAmount(t.YenCost,result.Key.Currency=="JPY"?null:t.ForeignCost);amount=display.Text;label+="\n数量 "+N(t.Quantity);evidence="引継簿価・為替再換算なし\n"+t.LegEvidence+"\n取得費："+t.Evidence+"\n相手側："+t.CounterpartyEvidence;}
            else if(e is OrdinaryEvent o)
            {label=o.Trade.KindName+" / "+o.Trade.AccountName;display=new InlineReportAmount(o.Trade.Yen,result.Key.Currency=="JPY"||snapshot.Version<2?null:o.Trade.ForeignAmount);amount=display.Text;label+="\n数量 "+N(o.Trade.Quantity);evidence=o.Evidence;
                if(snapshot.Version>=2){var fx=snapshot.Rates.Single(q=>q.Trade.Row==o.Trade.Row&&q.Trade.Source==o.Trade.Source);evidence+="\n"+fx.Type+" "+N(fx.Rate)+"\n"+fx.Source;}}
            else throw new InvalidDataException("未対応の帳票イベントです。");
            var generalBalance=TransferBalancePresentation.From(x.General,result.Key.Currency);
            var specificBalance=TransferBalancePresentation.From(x.Specific,result.Key.Currency);
            string[] row=[Day(e.Date)+"\n"+label+"\n行 "+e.Sequence,amount,
                generalBalance.Quantity+"\n"+generalBalance.YenUnit,
                generalBalance.Basis.Text,
                specificBalance.Quantity+"\n"+specificBalance.YenUnit,
                specificBalance.Basis.Text,
                "売却取得費 "+N(x.SaleCost)+"\n損益 "+N(x.Gain),evidence];
            var height=row.Select((v,i)=>TextHeight(v,widths[i],11,76)).Max();
            if(height>budget)throw new InvalidDataException("外部移管明細の1行がA4に収まりません。原本出典と数値を確認してください。");
            if(pending.Count>=(result.Key.Currency=="JPY"?4:1)||used+height>budget)Flush();
            amounts.Add((pending.Count,1),display);amounts.Add((pending.Count,3),generalBalance.Basis);amounts.Add((pending.Count,5),specificBalance.Basis);pending.Add(row);used+=height;
        }
        Flush();
        return Book(snapshot.CustomerCode,period,mode,pages);
    }
    // Transfer summary uses replayed simultaneous balances, never market values.
    // Only the final confirmed cutoff is labelled; intermediate year-end
    // coverage must be established separately before adding annual checkpoints.
    public static ReportBook BuildPrimaryTransferDetail(InternalSnapshot snapshot)
    {
        var calculation=snapshot.Replay();var history=calculation.History;var key=history.Key;
        var pages=new List<ReportPage>();
        foreach(var account in new[]{Account.General,Account.Specific})
        {
            var opening=account==Account.General?snapshot.General:snapshot.Specific;
            var rows=new List<string[]>();var amounts=new Dictionary<(int Row,int Column),InlineReportAmount>();
            foreach(var x in history.Result.Details)
            {
                string label,evidence,rate="—";decimal? quantity=null;InlineReportAmount? trade=null;
                bool sale=false;
                switch(x.Event)
                {
                    case TransferEvent t when t.From==account||t.To==account:
                        label=t.From==account?"内部出庫":"内部入庫";quantity=t.Quantity;
                        trade=new InlineReportAmount(t.YenCost,key.Currency=="JPY"?null:t.ForeignCost);
                        evidence=t.OutEvidence+" / "+t.InEvidence+" / "+t.Evidence;break;
                    case ExternalTransferEvent t when t.Account==account:
                        label=t.Incoming?"外部入庫":"外部出庫";quantity=t.Quantity;
                        trade=new InlineReportAmount(t.YenCost,key.Currency=="JPY"?null:t.ForeignCost);
                        evidence=t.LegEvidence+" / "+t.Evidence+" / "+t.CounterpartyEvidence;break;
                    case OrdinaryEvent o when o.Trade.Account==account:
                        var fx=calculation.Rates.Single(q=>q.Trade.Row==o.Trade.Row&&q.Trade.Source==o.Trade.Source);
                        label=o.Trade.KindName;quantity=o.Trade.Quantity;sale=o.Trade.Kind==Kind.Sell;
                        trade=new InlineReportAmount(fx.Yen,key.Currency=="JPY"?null:o.Trade.ForeignAmount);
                        rate=fx.Type+" "+N(fx.Rate);evidence=o.Evidence+" / "+fx.Source;break;
                    case SplitEvent t:
                        label=t.Numerator>t.Denominator?"株式分割":"株式併合";
                        evidence=t.Evidence+" / 比率 "+N(t.Numerator)+":"+N(t.Denominator);break;
                    case TransferEvent:case ExternalTransferEvent:case OrdinaryEvent:continue;
                    default:throw new InvalidDataException("未対応の帳票イベント");
                }
                var balance=account==Account.General?x.General:x.Specific;
                var basis=new InlineReportAmount(balance.YenCost,key.Currency=="JPY"?null:balance.ForeignCost);
                if(trade!=null)amounts.Add((rows.Count,3),trade);
                amounts.Add((rows.Count,7),basis);
                rows.Add([Day(x.Event.Date),label,N(quantity),trade?.Text??"—",N(sale?x.SaleCost:null),N(sale?x.Gain:null),N(balance.Quantity),basis.Text,rate,"行 "+x.Event.Sequence+" / "+evidence]);
            }
            pages.Add(new ReportPage("取得費計算明細表",key.Name,key.Currency,AccountName(account)+" / 期首数量 "+N(opening.Quantity)+" / 期首円貨 "+N(opening.YenCost)+(key.Currency=="JPY"?"":" / 期首外貨 "+N(opening.ForeignCost)),PrimaryReportLayout.DetailHeaders(),rows.ToArray()){PrimaryLayout=true,Amounts=amounts});
        }
        return PaginatePrimary(Book(snapshot.CustomerCode,Period(history.Start,history.End),"移管含む丸め前参考計算",pages));
    }
    public static ReportBook BuildPrimaryTransferSummary(InternalSnapshot snapshot)
    {
        var history=snapshot.Replay().History;
        var key=history.Key;
        var g=snapshot.General;var s=snapshot.Specific;
        var rows=new List<string[]>();
        void Add(DateOnly day,string label,decimal gd,decimal sd)
        {
            rows.Add([Day(day),"",label,N(sd),N(gd),PerQuantityYen(g),
                N(g.Quantity+s.Quantity),key.Currency=="JPY"?"—":N(g.ForeignCost+s.ForeignCost)]);
        }
        Add(history.Start,"期首残高",g.Quantity,s.Quantity);
        foreach(var x in history.Result.Details)
        {
            var gd=x.General.Quantity-g.Quantity;var sd=x.Specific.Quantity-s.Quantity;
            string label=x.Event switch
            {
                TransferEvent t=>AccountName(t.From)+" → "+AccountName(t.To)+" / 内部移管",
                ExternalTransferEvent t=>AccountName(t.Account)+(t.Incoming?" / 外部入庫":" / 外部出庫"),
                OrdinaryEvent o=>o.Trade.KindName,
                SplitEvent t=>t.Numerator>t.Denominator?"株式分割":"株式併合",
                _=>throw new InvalidDataException("未対応の帳票イベント")
            };
            g=x.General;s=x.Specific;
            Add(x.Event.Date,label,gd,sd);
        }
        if(g!=history.Result.General||s!=history.Result.Specific)
            throw new InvalidDataException("期末残高不一致");
        Add(history.End,"対象期間末（参考）",g.Quantity,s.Quantity);
        var page=new ReportPage("口座別保有・取得費まとめ表",key.Name,key.Currency,
            "移管含む参考計算 / 取引行は増減・残高行は保有数量 / 一般口座円単価のみ",
            PrimaryReportLayout.SummaryHeaders(),rows.ToArray()){PrimaryLayout=true,Landscape=true};
        return PaginatePrimary(Book(snapshot.CustomerCode,Period(history.Start,history.End),"移管含む丸め前参考計算",[page]));
    }
    public static ReportBook BuildInternal(InternalSnapshot snapshot)
    {
        var calculation=snapshot.Replay();var result=calculation.History;
        var g=result.Result.General;var s=result.Result.Specific;
        var mixed=snapshot.ExternalBases.Length>0;
        var corporate=snapshot.CorporateActions.Length>0;
        string[] Line(string label,decimal? a,decimal? b)=>[label,N(a),N(b)];
        decimal Gain(Account account)=>result.Result.Details.Where(x=>x.Event is OrdinaryEvent e&&e.Trade.Account==account).Sum(x=>x.Gain??0);
        decimal Sold(Account account)=>result.Result.Details.Where(x=>x.Event is OrdinaryEvent e&&e.Trade.Account==account).Sum(x=>x.SaleCost??0);
        var openingG=new InlineReportAmount(snapshot.General.YenCost,result.Key.Currency=="JPY"?null:snapshot.General.ForeignCost);
        var openingS=new InlineReportAmount(snapshot.Specific.YenCost,result.Key.Currency=="JPY"?null:snapshot.Specific.ForeignCost);
        var closingG=new InlineReportAmount(g.YenCost,result.Key.Currency=="JPY"?null:g.ForeignCost);
        var closingS=new InlineReportAmount(s.YenCost,result.Key.Currency=="JPY"?null:s.ForeignCost);
        var pages=new List<ReportPage>{new ReportPage(corporate?"分割・併合を含む口座別まとめ表":mixed?"内部・外部移管・口座別まとめ表":"内部移管・口座別まとめ表",result.Key.Name,result.Key.Currency,"確認済み簿価引継ぎ・口座合算単価なし",
            ["項目","一般口座","特定口座"],[
                Line("期首数量",snapshot.General.Quantity,snapshot.Specific.Quantity),
                ["期首取得費（円・外貨）",openingG.Text,openingS.Text],
                Line("期末数量",g.Quantity,s.Quantity),["期末取得費（円・外貨）",closingG.Text,closingS.Text],
                ["1数量単位あたり参考単価（円）",PerQuantityYen(g),PerQuantityYen(s)],
                Line("期間内売却取得費（円）",Sold(Account.General),Sold(Account.Specific)),
                Line("期間内参考損益（円）",Gain(Account.General),Gain(Account.Specific))]) { Amounts=new Dictionary<(int Row,int Column),InlineReportAmount> { [(1,1)]=openingG,[(1,2)]=openingS,[(3,1)]=closingG,[(3,2)]=closingS } }};
        // Keep the original residual/gain cell at eight lines: two very long
        // decimal ratios there could exceed the established A4 per-cell limit.
        // Dates, labels and sequence numbers in the first column are bounded.
        string[] headers=["取引日・口座","取引金額","一般数量・円単価","一般取得費","特定数量・円単価","特定取得費","売却取得費・損益","原本・確認根拠"];
        var widths=ColumnWidths(headers.Length);
        var period=Period(result.Start,result.End);
        string mode=(corporate?"分割・併合を含む丸め前参考計算":mixed?"内部・外部移管を含む丸め前参考計算":"内部移管を含む丸め前参考計算")+" / 円単価は表示精度内の近似を含む", scope="一般・特定口座の同時残高・円単価は1数量単位", heading=corporate?"特殊取引・取引明細":mixed?"内部・外部移管・取引明細":"内部移管・取引明細";
        // Shared conservative page budget; no truncation of evidence.
        var chrome=TextHeight(ReportBook.Warning+" | "+heading,widths.Sum(),15,30)
            +TextHeight("顧客："+snapshot.CustomerCode+" / "+period,widths.Sum(),11,34)
            +TextHeight(result.Key.Name+" / "+result.Key.Currency,widths.Sum(),11,40)
            +TextHeight(mode+" / "+scope,widths.Sum(),11,40)
            +headers.Select((v,i)=>TextHeight(v,widths[i],11,25)).Max()+28;
        var budget=700-chrome;
        var pending=new List<string[]>();var amounts=new Dictionary<(int Row,int Column),InlineReportAmount>();double used=0;
        void Flush()
        {
            if(pending.Count==0)return;
            pages.Add(new ReportPage(heading,result.Key.Name,result.Key.Currency,scope,headers,pending.ToArray()){Amounts=new Dictionary<(int Row,int Column),InlineReportAmount>(amounts)});
            pending.Clear();amounts.Clear();used=0;
        }
        foreach(var x in result.Result.Details)
        {
            var e=x.Event;string label,amount,evidence;InlineReportAmount? display=null;
            if(e is TransferEvent t)
            {
                label=AccountName(t.From)+" → "+AccountName(t.To)+" / 内部移管";
                display=new InlineReportAmount(t.YenCost,result.Key.Currency=="JPY"?null:t.ForeignCost);amount=display.Text;label+="\n数量 "+N(t.Quantity);
                label+="\n為替再換算なし";
                evidence="出庫："+t.OutEvidence+"\n入庫："+t.InEvidence+"\n取得費："+t.Evidence;
            }
            else if(e is ExternalTransferEvent tExternal)
            {
                label=(tExternal.Incoming?"外部入庫":"外部出庫")+" / "+AccountName(tExternal.Account);
                display=new InlineReportAmount(tExternal.YenCost,result.Key.Currency=="JPY"?null:tExternal.ForeignCost);amount=display.Text;label+="\n数量 "+N(tExternal.Quantity);
                label+="\n為替再換算なし";
                evidence="原本："+tExternal.LegEvidence+"\n取得費："+tExternal.Evidence+"\n相手側："+tExternal.CounterpartyEvidence;
            }
            else if(e is OrdinaryEvent o)
            {
                var fx=calculation.Rates.Single(q=>q.Trade.Row==o.Trade.Row&&q.Trade.Source==o.Trade.Source);
                label=o.Trade.KindName+" / "+o.Trade.AccountName;
                display=new InlineReportAmount(fx.Yen,result.Key.Currency=="JPY"?null:o.Trade.ForeignAmount);amount=display.Text;label+="\n数量 "+N(o.Trade.Quantity);
                label+="\n"+fx.Type+" "+N(fx.Rate);
                evidence=o.Evidence+"\n"+fx.Source;
            }
            else if(e is SplitEvent split)
            {
                label=split.Numerator>split.Denominator?"株式分割":"株式併合";
                amount="比率 "+N(split.Numerator)+" : "+N(split.Denominator)+"\n取得費総額維持・譲渡損益なし";
                evidence=split.Evidence;
            }
            else throw new InvalidDataException("未対応の内部移管帳票イベントです。");
            var generalBalance=TransferBalancePresentation.From(x.General,result.Key.Currency);
            var specificBalance=TransferBalancePresentation.From(x.Specific,result.Key.Currency);
            string[] row=[Day(e.Date)+"\n"+label+"\n行 "+e.Sequence,amount,
                generalBalance.Quantity+"\n"+generalBalance.YenUnit,
                generalBalance.Basis.Text,
                specificBalance.Quantity+"\n"+specificBalance.YenUnit,
                specificBalance.Basis.Text,
                "売却取得費 "+N(x.SaleCost)+"\n損益 "+N(x.Gain),evidence];
            var height=row.Select((v,i)=>TextHeight(v,widths[i],11,76)).Max();
            if(height>budget)throw new InvalidDataException("内部移管明細がA4の判読可能範囲を超えています。根拠資料名の長さを確認してください。");
            if(pending.Count>=3||used+height>budget)Flush();
            if(display!=null)amounts.Add((pending.Count,1),display);amounts.Add((pending.Count,3),generalBalance.Basis);amounts.Add((pending.Count,5),specificBalance.Basis);pending.Add(row);used+=height;
        }
        Flush();
        return Book(snapshot.CustomerCode,Period(result.Start,result.End),mode,pages);
    }
    public static ReportBook BuildSpecialGeneral(InternalSnapshot snapshot,BasisRule rule)
    {
        var history=snapshot.Replay().History;
        return BuildSpecialGeneral(snapshot.CustomerCode,history,SpecialGeneralBasis.Calculate(snapshot,rule));
    }
    public static ReportBook BuildSpecialGeneral(ExternalSnapshot snapshot,BasisRule rule)
        =>BuildSpecialGeneral(snapshot.CustomerCode,snapshot.Replay(),SpecialGeneralBasis.Calculate(snapshot,rule));
    static ReportBook BuildSpecialGeneral(string customer,ExternalHistoryResult history,SpecialGeneralComparison comparison)
    {
        var key=history.Key;var rule=comparison.Rule;
        string scope="一般口座のみ / "+ProfileLabel(rule.Profile)+" / "+rule.Quote+"数量単位・小数"+rule.Decimals+"桁 / "+rule.ConversionLabel;
        var pages=new List<ReportPage>{new("一般口座・移管を含む取得費比較",key.Name,key.Currency,scope,["項目","比較結果"],[
            ["基準日",Day(history.End)],["期末数量",N(comparison.Quantity)],["期末円貨取得費",N(comparison.YenCost)],
            ["円貨取得単価（"+rule.Quote+"数量単位）",N(comparison.ClosingUnit)],["期間内売却取得費",N(comparison.Rows.Sum(x=>x.SaleCost??0))],
            ["期間内参考損益",N(comparison.Rows.Sum(x=>x.Gain??0))],
            ["比較条件",rule.RequireVbaEvidence?"既存VBA入力条件適用":"選択した比較条件"],["移管処理","確認済み引継円貨取得費を反映。申告用確定値ではありません。"]])};
        foreach(var chunk in comparison.Checkpoints.Chunk(4))
            pages.Add(new("一般口座・原本基準日別比較",key.Name,key.Currency,scope,["基準日","数量・円貨取得費","円貨取得単価","期間内売却取得費・損益"],
                chunk.Select(x=>new[]{Day(x.AsOf),"数量 "+N(x.Quantity)+"\n円貨 "+N(x.YenCost),N(x.Unit),"取得費 "+N(x.SaleCost)+"\n損益 "+N(x.Gain)}).ToArray()));
        foreach(var chunk in comparison.Rows.Chunk(3))
            pages.Add(new("一般口座・商品別比較明細",key.Name,key.Currency,scope,["取引日・原本行","区分・受渡日","一般口座残高・単価","売却取得費・損益"],
                chunk.Select(x=>new[]{Day(x.Date)+"\n行 "+x.Sequence,x.Kind+"\n受渡 "+Day(x.Receipt),"数量 "+N(x.Quantity)+"\n円貨 "+N(x.YenCost)+"\n単価 "+N(x.Unit),"取得費 "+N(x.SaleCost)+"\n損益 "+N(x.Gain)}).ToArray()));
        return Book(customer,Period(history.Start,history.End),"移管を含む一般口座の商品別参考比較",pages);
    }
    internal static ReportBook BuildSpecialAnnual(SpecialAnnualLink link,ExternalHistoryResult next)
    {
        var book=BuildSpecialGeneral(link.CustomerCode,next,link.Plan.Comparison);
        var pages=book.Pages.ToArray();
        pages[0]=pages[0] with {Heading="一般口座・年度引継ぎ比較",Rows=[
            ["前年末基準日",Day(link.Plan.Boundary)],
            ["引継期首数量",N(link.Plan.GeneralReference.Quantity)],
            ["期首参考円貨簿価",N(link.Plan.GeneralReference.YenCost)],
            ["期首商品別円貨簿価",N(link.Plan.GeneralComparisonOpeningYen)],
            ..pages[0].Rows]};
        // Keep summary under the A4 height budget by splitting the carry evidence onto its own page.
        var carryPage=pages[0] with {Heading="一般口座・年度引継ぎ根拠",Rows=pages[0].Rows.Take(4).ToArray()};
        pages[0]=pages[0] with {Rows=pages[0].Rows.Skip(4).ToArray()};
        return Book(book.Customer,book.Period,"検証済み履歴からの一般口座年度引継ぎ参考比較",[carryPage,..pages]);
    }
    public static void SaveExcel(ReportBook book,string path)
    {
        if(!string.Equals(Path.GetExtension(path),".xlsx",StringComparison.OrdinalIgnoreCase))throw new InvalidDataException(".xlsxを指定してください。");
        if(File.Exists(path))throw new IOException("既存ファイルは上書きしません。");
        var full=Path.GetFullPath(path);var temp=Path.Combine(Path.GetDirectoryName(full)!,Guid.NewGuid().ToString("N")+".xlsx");
        try
        {
            using(var wb=new XLWorkbook())
            {
                PopulateExcel(book,wb);
                wb.SaveAs(temp);
            }
            File.Move(temp,full,false);
        }
        finally{if(File.Exists(temp))File.Delete(temp);}
    }
    // Same worksheet population as the file export; no temporary customer file.
    public static void WriteExcel(ReportBook book,Stream destination)
    {
        if(!destination.CanWrite||!destination.CanSeek||destination.Length!=0||destination.Position!=0)
            throw new InvalidDataException("空の書込可能ストリームが必要です。");
        using var wb=new XLWorkbook();
        PopulateExcel(book,wb);
        wb.SaveAs(destination);
    }
    static void PopulateExcel(ReportBook book,XLWorkbook wb)
    {
        if(book.Pages.Count is <1 or >500)throw new InvalidDataException("帳票ページ数を確認してください。");
        int pageNumber=0;
        foreach(var page in book.Pages)
        {
            pageNumber++;
            var ws=wb.AddWorksheet("P"+pageNumber.ToString("000",CultureInfo.InvariantCulture));
            int cols=page.Headers.Length;
            var weights=page.PrimaryLayout?(cols==3?new double[]{12,18,70}:page.Landscape?PrimaryReportLayout.SummaryWeights():PrimaryReportLayout.DetailWeights()):ColumnWidths(cols);
            var widths=page.PrimaryLayout?weights.Select(w=>w/weights.Sum()*(page.Landscape?135d:96d)).ToArray():weights;
            if(widths.Length!=cols)throw new InvalidDataException("帳票列数が不正です。");
            const double font=11;
            void Banner(int row,string value,double height)
            {
                var range=ws.Range(row,1,row,cols);range.Merge();
                ws.Cell(row,1).Value=value;ws.Row(row).Height=TextHeight(value,widths.Sum(),row==1?15:font,page.PrimaryLayout?PrimaryBannerMinimum(row):height);
                range.Style.Alignment.WrapText=true;
            }
            Banner(1,ReportBook.Warning+" | "+page.Heading,30);
            Banner(2,"顧客："+book.Customer+" / "+book.Period,34);
            Banner(3,page.Security+" / "+page.Currency,40);
            Banner(4,book.Mode+" / "+page.Scope,40);
            for(int i=0;i<cols;i++)
            {
                ws.Column(i+1).Width=widths[i];
                ws.Cell(5,i+1).Value=page.Headers[i];
            }
            ws.Row(5).Height=page.Headers.Select((value,i)=>TextHeight(value,widths[i],font,25)).Max();
            var header=ws.Range(5,1,5,cols);header.Style.Fill.BackgroundColor=XLColor.FromHtml("#18334E");header.Style.Font.FontColor=XLColor.White;header.Style.Font.Bold=true;
            for(int row=0;row<page.Rows.Length;row++)
            {
                if(page.Rows[row].Length!=cols)throw new InvalidDataException("帳票列数が不正です。");
                for(int c=0;c<cols;c++)
                {
                    // Literal strings: preserve decimal precision, never interpret formula-like sources.
                    var cell=ws.Cell(row+6,c+1);cell.Value=page.Rows[row][c];
                    if(page.PrimaryLayout?(page.Landscape?c>=3:cols==10&&c>=2&&c<=8):NumericColumn(cols,c))cell.Style.Alignment.Horizontal=XLAlignmentHorizontalValues.Right;
                }
                ws.Row(row+6).Height=page.PrimaryLayout?PrimaryRowHeight(page,row,widths):page.Rows[row].Select((value,i)=>TextHeight(value,widths[i],font,cols is 4 or 8?76:30)).Max();
            }
            if(page.PrimaryLayout)
                for(int row=0;row<page.Rows.Length;row++)
                {
                    var range=ws.Range(row+6,1,row+6,cols);
                    bool checkpoint=page.Landscape&&(page.Rows[row][2].StartsWith("年末現在")||page.Rows[row][2].StartsWith("確認基準日現在")||page.Rows[row][2]=="期首残高");
                    if(checkpoint){range.Style.Fill.BackgroundColor=XLColor.FromHtml("#CDE0EF");range.Style.Font.Bold=true;}
                    else if(row%2==0)range.Style.Fill.BackgroundColor=XLColor.FromHtml("#EFF5F9");
                }
            int last=5+page.Rows.Length;
            var data=ws.Range(1,1,last,cols);data.Style.Font.FontName="Yu Gothic UI";data.Style.Font.FontSize=font;
            data.Style.Alignment.WrapText=true;data.Style.Alignment.Vertical=XLAlignmentVerticalValues.Center;
            // Apply rich text after the common range font and wrap settings.
            if(page.Amounts is not null)
                foreach(var entry in page.Amounts)
                {
                    var (r,c)=entry.Key;
                    if(r<0||r>=page.Rows.Length||c<0||c>=cols||
                       page.Rows[r][c]!=entry.Value.Text)
                        throw new InvalidDataException("帳票金額の表示情報が一致しません。");
                    entry.Value.WriteExcel(ws.Cell(r+6,c+1));
                }
            ws.Range(1,1,1,cols).Style.Font.Bold=true;ws.Range(1,1,1,cols).Style.Font.FontSize=15;
            ws.Range(6,1,last,cols).Style.Border.InsideBorder=XLBorderStyleValues.Thin;
            ws.Range(6,1,last,cols).Style.Border.OutsideBorder=XLBorderStyleValues.Thin;
            Banner(last+1,"検証用・申告不可 / 数値は精度保持の文字列 / "+pageNumber+" / "+book.Pages.Count,28);
            // Reject extreme pages rather than shrink a dense page to illegible print.
            if(Enumerable.Range(1,last+1).Sum(r=>ws.Row(r).Height)>(page.PrimaryLayout?(page.Landscape?500:740):850))
                throw new InvalidDataException("帳票の文字量が多いためA4で判読可能な範囲を超えます。対象銘柄・原本出典を確認してください。");
            ws.PageSetup.PaperSize=XLPaperSize.A4Paper;
            ws.PageSetup.PageOrientation=page.Landscape?XLPageOrientation.Landscape:XLPageOrientation.Portrait;
            ws.PageSetup.FitToPages(1,1);
            ws.PageSetup.PrintAreas.Add(ws.Range(1,1,last+1,cols).RangeAddress.ToString());
            ws.SheetView.FreezeRows(5);
        }

    }

}
