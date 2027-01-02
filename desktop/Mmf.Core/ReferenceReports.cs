using System.Globalization;
using ClosedXML.Excel;
namespace Mmf.Core;

public record ReportPage(string Heading,string Security,string Currency,string Scope,string[] Headers,string[][] Rows)
{
    // Optional presentation metadata, indexed by zero-based data row and column.
    public IReadOnlyDictionary<(int Row,int Column),InlineReportAmount>? Amounts { get; init; }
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
        2=>[50,46],3=>[40,28,28],4=>[22,23,27,24],
        _=>throw new InvalidDataException("帳票列数が不正です。")};
    // All renderer entry points share the same structural publication gate.
    // A row with its own valid width is still invalid when its heading uses
    // another width. Unreferenced rich amount metadata is never discarded.
    public static void ValidateStructure(ReportBook book)
    {
        if(book==null||book.Pages==null||book.Pages.Count is <1 or >500)
            throw new InvalidDataException("帳票ページ数を確認してください。");
        foreach(var page in book.Pages)
        {
            if(page==null||page.Headers==null||page.Rows==null)
                throw new InvalidDataException("帳票の見出し・明細が不正です。");
            var cols=page.Headers.Length;
            _=ColumnWidths(cols);
            if(page.Rows.Any(row=>row==null||row.Length!=cols))
                throw new InvalidDataException("帳票列数が不正です。");
            if(page.Amounts is not null)
                foreach(var entry in page.Amounts)
                {
                    var (r,c)=entry.Key;
                    if(r<0||r>=page.Rows.Length||c<0||c>=cols||
                       entry.Value==null||page.Rows[r][c]!=entry.Value.Text)
                        throw new InvalidDataException("帳票金額の表示情報が一致しません。");
                }
        }
    }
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
    public static bool NumericColumn(int count,int index)=>count is 2 or 3&&index>0;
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
    // The customer list is a publication boundary, not another calculation
    // or evidence source. Verify the displayed per-quote unit independently
    // by the exact ceiling interval; do not infer a missing amount or rule.
    static bool ConsistentCustomerUnitRow(CustomerUnitRow row,DateOnly asOf)
    {
        try
        {
            if(row==null||row.Choice==null||row.AsOf!=asOf||!row.Choice.Ready||
                row.YenCost is not decimal yen||row.Quote is not int quote||
                row.Decimals is not int decimals||quote is not (1 or 100 or 10000)||
                decimals is <0 or >4)return false;
            const decimal max=999999999999999m;
            var q=row.Quantity;
            var scale=decimals switch{0=>1,1=>10,2=>100,3=>1000,_=>10000};
            var costScale=Math.Max(10000,quote*scale);
            if(q<0||q>max||decimal.Truncate(q)!=q||yen<0||yen>max||
                decimal.Truncate(yen*costScale)!=yen*costScale||(q==0)!=(yen==0))
                return false;
            if(q==0)return row.Unit==null;
            if(row.Unit is not decimal unit||unit<=0)return false;
            var ticks=unit*scale;
            if(decimal.Truncate(ticks)!=ticks)return false;
            var price=yen*quote*scale;
            return (ticks-1)*q<price&&price<=ticks*q;
        }
        catch(OverflowException){return false;}
    }
    internal static ReportBook BuildCustomerGeneralUnits(string customer,DateOnly asOf,CustomerUnitRow[] rows,CustomerUnitInventoryRow[] inventory)
    {
        if(rows.Length is <1 or >100||rows.Any(x=>!ConsistentCustomerUnitRow(x,asOf))||
            rows.Select(x=>x.Choice.Key).Distinct().Count()!=rows.Length||
            rows.Where(x=>!string.IsNullOrEmpty(x.Choice.Code)).GroupBy(x=>x.Choice.Code,StringComparer.Ordinal).Any(g=>g.Count()!=1))
            throw new InvalidDataException("基準日・数量・円貨取得費・参考単価が整合する一般口座比較を重複なく選択してください。");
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
    public static ReportBook Build(string customer,DateOnly start,DateOnly end,ReferenceResult result,SecurityKey? selected=null)
    {
        var period=Period(start,end);
        if(result==null||result.Accounts==null||result.Details==null||
            result.Accounts.Any(a=>a==null||a.Key==null||a.Key.Security==null||a.Opening==null)||
            result.Details.Any(x=>x==null||x.Fx==null||x.Fx.Trade==null||x.Balance==null||x.Balance.Trade==null))
            throw new InvalidDataException("通常帳票の計算結果を確認してください。");
        var accounts=result.Accounts.Where(a=>selected==null||a.Key.Security==selected).ToArray();
        // A mismatched row must not disappear merely because one side has
        // been relabelled to an unselected security. Inspect either identity;
        // only a genuinely unrelated pair lies outside this report.
        var details=result.Details.Where(x=>selected==null||
            (x.Security==selected.Name&&x.Currency==selected.Currency)||
            (x.Balance.Trade.Security==selected.Name&&x.Balance.Trade.Currency==selected.Currency)).ToArray();
        // A presentation row joins the original FX evidence and post-trade
        // balance. Bind the same converted trade, scope and summary before
        // constructing rich cells; neither side may relabel the other.
        var keys=accounts.Select(a=>a.Key).ToHashSet();
        if(keys.Count!=accounts.Length||accounts.GroupBy(a=>a.Key.Security).Any(g=>
            g.Count()!=2||!g.Any(a=>a.Key.Account==Account.General)||!g.Any(a=>a.Key.Account==Account.Specific)))
            throw new InvalidDataException("通常帳票の銘柄別口座情報が一致しません。");
        var seen=new HashSet<(string,int)>();
        foreach(var x in details)
        {
            var t=x.Fx.Trade;
            var key=new AccountKey(new SecurityKey(t.Security,t.Currency),t.Account);
            if(!keys.Contains(key)||t.Date<start||t.Date>end||!Enum.IsDefined(t.Kind)||
                string.IsNullOrWhiteSpace(t.Source)||t.Row<=0||!seen.Add((t.Source,t.Row))||
                x.Fx.Issue!=null||x.Fx.Yen is null or <=0||
                x.Balance.Trade!=(t with {Yen=x.Fx.Yen,Rate=x.Fx.Rate}))
                throw new InvalidDataException("通常帳票の原本行・対象期間・口座または換算明細が一致しません。");
        }
        var grouped=details.ToLookup(x=>new AccountKey(new SecurityKey(x.Security,x.Currency),x.Fx.Trade.Account));
        try
        {
            foreach(var account in accounts)
            {
                var rows=grouped[account.Key].ToArray();
                // ReferenceCalculation emits date then original row order per account.
                // Equal date/row ties from distinct sources retain their existing order.
                if(rows.Zip(rows.Skip(1),(a,b)=>a.Date>b.Date||
                    (a.Date==b.Date&&a.Fx.Trade.Row>b.Fx.Trade.Row)).Any(v=>v))
                    throw new InvalidDataException("通常帳票の取引日順が一致しません。");
                // The final balance and aggregate sales alone do not certify
                // any intermediate printed quantity, cost or gain. Replay the
                // already bound converted trades with the SAME reference
                // calculator, and compare every balance before rendering.
                // This is an integrity check, not a new tax calculation rule.
                var replay=Calculator.Calculate(account.Opening,rows.Select(x=>x.Balance.Trade));
                if(!replay.SequenceEqual(rows.Select(x=>x.Balance)))
                    throw new InvalidDataException("通常帳票の取引ごとの残高・取得費・損益が一致しません。");
                var last=rows.LastOrDefault();
                if(account.Quantity!=(last?.Quantity??account.Opening.Quantity)||
                    account.ForeignCost!=(last?.Balance.ForeignCost??account.Opening.ForeignCost)||
                    account.YenCost!=(last?.YenCost??account.Opening.YenCost)||
                    account.SaleCost!=rows.Sum(x=>x.SaleCost??0)||account.Gain!=rows.Sum(x=>x.Gain??0))
                    throw new InvalidDataException("通常帳票の明細と口座別残高・取得費または損益の合計が一致しません。");
            }
        }
        catch(OverflowException){throw new InvalidDataException("通常帳票の口座別集計が表示可能範囲を超えています。");}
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
                var rows=grouped[account.Key].ToArray();
                if(rows.Length==0)continue;
                const string heading="取引明細";
                var scope=account.AccountName+"・参考単価は1数量単位あたりの円額（商品別丸め前・申告不可）";
                string[] headers=["約定日・取引","約定額（円・外貨）","残高簿価（円・外貨）","残高数量・単価・損益・為替・出典"];
                var widths=ColumnWidths(headers.Length);
                var chrome=TextHeight(ReportBook.Warning+" | "+heading,widths.Sum(),15,30)
                    +TextHeight("顧客："+customer+" / "+period,widths.Sum(),11,34)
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
        return Book(customer,period,"丸め前参考計算",pages);
    }
    public static ReportBook BuildComparison(string customer,DateOnly start,DateOnly end,AccountSummary account,BasisResult result,BasisCarry? carry=null)
    {
        var key=account.Key.Security;var rule=result.Rule;
        if(carry!=null&&(carry.Key!=account.Key||carry.Rule!=rule||carry.Quantity!=account.Opening.Quantity))throw new InvalidDataException("商品別帳票の引継ぎ情報が一致しません。");
        var openingYen=carry?.YenCost??account.Opening.YenCost;
        // A rounded comparison must still describe this same source account.
        // Freeze one row sequence for validation, summary, and every detail page.
        rule.Validate(account.Key.Account);
        // Bind the same known product/currency domain as VbaBasis.Run. The
        // correct arithmetic alone cannot identify a domestic vs foreign rule.
        bool foreignMmf=rule.Profile is BasisProfile.GeneralMmf or BasisProfile.NomuraSpecificMmf or BasisProfile.SbiSpecificMmf;
        if(foreignMmf?!MurcAnnual.SupportedCurrencies.Contains(key.Currency):key.Currency!="JPY")
            throw new InvalidDataException("商品別帳票の通貨と計算条件が一致しません。");
        bool nomura=rule.Profile is BasisProfile.NomuraSpecificShares or BasisProfile.NomuraSpecificMmf;
        var rows=result.Rows.ToArray();
        var seen=new HashSet<(string,int)>();
        var quantity=account.Opening.Quantity;
        var yen=openingYen;
        const decimal maxBasisNumber=999999999999999m; // VbaBasis numeric domain
        _=VbaBasis.ClosingUnit(quantity,yen,rule);
        DateOnly? prior=null,priorReceipt=null;
        int? priorPriority=null;
        foreach(var x in rows)
        {
            var t=x.Trade;
            if(t.Security!=key.Name||t.Currency!=key.Currency||t.Account!=account.Key.Account||
                t.Date<start||t.Date>end||(prior.HasValue&&t.Date<prior.Value)||
                !Enum.IsDefined(t.Kind)||t.Quantity<=0||t.Row<=0||string.IsNullOrWhiteSpace(t.Source)||
                !seen.Add((t.Source,t.Row)))
                throw new InvalidDataException("商品別比較明細の銘柄・口座・対象期間・原本行が一致しません。");
            // The actual comparison engine requires settlement evidence and
            // Nomura's per-day buy/sell priority. Check its emitted order; do
            // not sort or invent missing dates, or impose row order on ties.
            if(rule.NeedsReceipt)
            {
                if(t.Receipt is not DateOnly receipt||receipt<t.Date||
                    (priorReceipt.HasValue&&receipt<priorReceipt.Value)||
                    (nomura&&priorReceipt.HasValue&&((prior==t.Date)!=(priorReceipt==receipt))))
                    throw new InvalidDataException("商品別比較明細の受渡日・日付順が計算条件と一致しません。");
                priorReceipt=receipt;
            }
            if(nomura)
            {
                var priority=rule.Profile==BasisProfile.NomuraSpecificShares?(t.Kind==Kind.Sell?1:0):(t.Kind==Kind.Sell?0:1);
                if(prior==t.Date&&priorPriority.HasValue&&priority<priorPriority.Value)
                    throw new InvalidDataException("商品別比較明細の同日取引順が計算条件と一致しません。");
                priorPriority=priority;
            }
            // Preserve only the evidence requirements observable in BasisRow.
            // Rate/source provenance is a separate VbaBasis/StoredBasis gate;
            // never certify unknown evidence from the printed result alone.
            if(rule.RequireVbaEvidence&&t.Currency!="JPY"&&t.Yen==null&&
                (t.Account==Account.Specific||rule.ConversionRounding!=YenRounding.NearestAwayFromZero))
                throw new InvalidDataException("商品別比較明細のVBA入力条件と円貨記載額が一致しません。");
            if(t.Quantity>maxBasisNumber||decimal.Truncate(t.Quantity)!=t.Quantity||
                x.YenAmount<=0||x.YenAmount>maxBasisNumber||decimal.Truncate(x.YenAmount)!=x.YenAmount)
                throw new InvalidDataException("商品別比較明細の数量または円貨額が範囲外です。");
            // Match the original-input preconditions of FxTable.Resolve. A
            // consistent rounded yen chain cannot justify a nonpositive
            // source amount or rate (or a rate on non-explicit JPY conversion).
            if(t.ForeignAmount<=0||t.Rate is <=0||
                (t.Currency=="JPY"&&t.Yen==null&&t.Rate!=null))
                throw new InvalidDataException("商品別比較明細の原本額または為替指定が不正です。");
            // Compare only evidence already present; no lookup/inference of an unavailable FX rate.
            var explicitYen=t.Yen??(t.Currency=="JPY"?t.ForeignAmount:(decimal?)null);
            if(explicitYen.HasValue&&explicitYen.Value!=x.YenAmount)
                throw new InvalidDataException("商品別比較明細の円貨額と原本記載額が一致しません。");
            if(x.BeforeYenRounding is decimal raw)
            {
                if(explicitYen.HasValue||raw<=0||raw>maxBasisNumber||decimal.Truncate(raw)==raw||
                    rule.ConversionRounding==YenRounding.RequireInteger)
                    throw new InvalidDataException("商品別比較明細の換算前金額が計算条件と一致しません。");
                var rounded=rule.ConversionRounding switch {
                    YenRounding.Truncate=>decimal.Truncate(raw),
                    YenRounding.NearestAwayFromZero=>decimal.Round(raw,0,MidpointRounding.AwayFromZero),
                    YenRounding.Ceiling=>decimal.Ceiling(raw),
                    _=>throw new InvalidDataException("商品別比較明細の換算端数処理が不正です。")};
                if(rounded!=x.YenAmount)throw new InvalidDataException("商品別比較明細の換算前後の金額が一致しません。");
            }
            // Check arithmetic, not source provenance. Replay in the supplied (including Nomura) order.
            if(t.Kind==Kind.Sell)
            {
                if(t.Quantity>quantity||yen<=0)throw new InvalidDataException("商品別比較明細の売却前残高が不足しています。");
                var unit=VbaBasis.ClosingUnit(quantity,yen,rule)!.Value;
                var basis=unit*t.Quantity/rule.Quote;
                quantity-=t.Quantity;
                yen=unit*quantity/rule.Quote; // VBA reprices the remaining balance at the rounded sale unit.
                if(basis>maxBasisNumber||x.SaleUnit!=unit||x.SaleCost!=basis||x.Gain!=x.YenAmount-basis)
                    throw new InvalidDataException("商品別比較明細の売却単価・取得費・損益が一致しません。");
            }
            else
            {
                if(x.SaleUnit.HasValue||x.SaleCost.HasValue||x.Gain.HasValue)
                    throw new InvalidDataException("商品別比較明細の買付・再投資に売却情報が含まれています。");
                quantity+=t.Quantity;yen+=x.YenAmount;
            }
            if(quantity>maxBasisNumber||yen>maxBasisNumber||x.Quantity!=quantity||x.YenCost!=yen)
                throw new InvalidDataException("商品別比較明細の数量または円貨簿価の推移が一致しません。");
            prior=t.Date;
        }
        if(quantity!=account.Quantity||quantity!=result.Quantity||
            (rows.Length==0?result.YenCost!=openingYen:rows[^1].YenCost!=result.YenCost))
            throw new InvalidDataException("商品別比較の期首・期末数量または円貨簿価が一致しません。");
        if(result.ClosingUnit!=VbaBasis.ClosingUnit(result.Quantity,result.YenCost,rule))
            throw new InvalidDataException("商品別比較の期末参考単価が計算条件と一致しません。");
        var scope=account.AccountName+" / "+ProfileLabel(rule.Profile)+" / 基準数量 "+rule.Quote+" / 小数 "+rule.Decimals+" 桁 / "+rule.ConversionLabel+(rule.RequireVbaEvidence?" / VBA入力条件指定":" / 比較条件");
        var pages=new List<ReportPage>{
            new("商品別取得費・比較表",key.Name,key.Currency,scope,["項目",rule.RequireVbaEvidence?"VBA入力条件指定の参考値":"選択条件での参考値"],[
                ["期首数量",N(account.Opening.Quantity)],["期首円貨取得費",N(openingYen)],["期末数量",N(result.Quantity)],
                ["期末円貨取得費",N(result.YenCost)],["基準数量あたり参考単価（円）",N(result.ClosingUnit)],
                ["期間内売却取得費（円）",N(rows.Sum(x=>x.SaleCost??0))],["期間内参考損益（円）",N(rows.Sum(x=>x.Gain??0))]])};
        // Preserve each transaction, including its exact evidence, on one worksheet
        // row. A fixed group of five may overflow Excel's page-height guard even
        // when each member fits on its own; measure before admitting another row.
        const string heading="商品別取得費・比較明細";
        string[] headers=["約定・受渡日","取引・円貨額","参考取得費・損益","原本出典"];
        // The rounding choice describes arithmetic, not whether the VBA input-evidence gate ran.
        const string mode="商品別丸め比較・通常参考計算とは別";
        var period=Period(start,end);
        if(rows.Length==0)return Book(customer,period,mode,pages);
        customer=WorkSnapshot.Customer(customer);
        var widths=ColumnWidths(headers.Length);var width=widths.Sum();
        // Match the existing PopulateExcel hard limit exactly, rather than
        // reject previously valid singletons using a tighter guessed margin.
        // 500 is the existing maximum page count; this bounds the footer.
        var budget=850-TextHeight(ReportBook.Warning+" | "+heading,width,15,30)
            -TextHeight("顧客："+customer+" / "+period,width,11,34)-TextHeight(key.Name+" / "+key.Currency,width,11,40)
            -TextHeight(mode+" / "+scope,width,11,40)-headers.Select((v,i)=>TextHeight(v,widths[i],11,25)).Max()
            -TextHeight("検証用・申告不可 / 数値は精度保持の文字列 / 500 / 500",width,11,28);
        var pending=new List<string[]>();double used=0;
        void Flush()
        {
            if(pending.Count==0)return;
            pages.Add(new(heading,key.Name,key.Currency,scope,headers,pending.ToArray()));
            pending.Clear();used=0;
        }
        foreach(var x in rows)
        {
            string[] row=[Day(x.Date)+"\n受渡 "+Day(x.Receipt),x.Kind+"\n数量 "+N(x.Trade.Quantity)+"\n円貨 "+N(x.YenAmount)+(x.BeforeYenRounding.HasValue?"\n換算前 "+N(x.BeforeYenRounding):""),
                "単価 "+N(x.SaleUnit)+"\n売却取得費 "+N(x.SaleCost)+"\n損益 "+N(x.Gain)+"\n残高 "+N(x.Quantity)+"\n円簿価 "+N(x.YenCost),
                x.Trade.Source+"\n原本行 "+x.Trade.Row];
            var height=row.Select((v,i)=>TextHeight(v,widths[i],11,76)).Max();
            if(height>budget)throw new InvalidDataException("商品別比較明細の1行がA4に収まりません。原本出典と数値を確認してください。");
            if(pending.Count>=5||used+height>budget)Flush();
            pending.Add(row);used+=height;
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
        var pages=new List<ReportPage>{new("外部入出庫・口座別まとめ表",result.Key.Name,result.Key.Currency,"確認済み外部移管を含む参考値",
            ["項目","一般口座","特定口座"],[
                Line("期首数量",snapshot.General.Quantity,snapshot.Specific.Quantity),Line("期首外貨取得費",snapshot.General.ForeignCost,snapshot.Specific.ForeignCost),Line("期首円貨取得費",snapshot.General.YenCost,snapshot.Specific.YenCost),
                Line("期末数量",g.Quantity,s.Quantity),Line("期末外貨取得費",g.ForeignCost,s.ForeignCost),Line("期末円貨取得費",g.YenCost,s.YenCost),
                ["1数量単位あたり参考単価（円）",PerQuantityYen(g),PerQuantityYen(s)],
                Line("期間内売却取得費（円）",Sold(Account.General),Sold(Account.Specific)),Line("期間内参考損益（円）",Gain(Account.General),Gain(Account.Specific))])};
        const string heading="外部入出庫・取引明細", mode="外部入出庫を含む丸め前参考計算 / 円単価は表示精度内の近似を含む";
        const string scope="取引後の口座別参考単価：1数量単位あたりの円額（商品別丸め前・申告不可）";
        string[] headers=["取引日・口座","取引数量・金額","残高・参考損益","原本・確認根拠"];
        var widths=ColumnWidths(headers.Length);
        var period=Period(result.Start,result.End);
        var budget=700-TextHeight(ReportBook.Warning+" | "+heading,widths.Sum(),15,30)
            -TextHeight("顧客："+snapshot.CustomerCode+" / "+period,widths.Sum(),11,34)
            -TextHeight(result.Key.Name+" / "+result.Key.Currency,widths.Sum(),11,40)
            -TextHeight(mode+" / "+scope,widths.Sum(),11,40)-headers.Select((v,i)=>TextHeight(v,widths[i],11,25)).Max()-28;
        var pending=new List<string[]>();double used=0;
        void Flush()
        {
            if(pending.Count==0)return;
            pages.Add(new(heading,result.Key.Name,result.Key.Currency,scope,headers,pending.ToArray()));
            pending.Clear();used=0;
        }
        foreach(var x in result.Result.Details)
        {
            var e=x.Event;string label,amount,evidence;
            if(e is ExternalTransferEvent t)
            {label=(t.Incoming?"外部入庫":"外部出庫")+" / "+AccountName(t.Account);amount=result.Key.Currency=="JPY"?"数量 "+N(t.Quantity)+"\n引継簿価 "+N(t.YenCost):"数量 "+N(t.Quantity)+"\n引継外貨 "+N(t.ForeignCost)+"\n引継円貨 "+N(t.YenCost)+"\n為替再換算なし";evidence=t.LegEvidence+"\n取得費："+t.Evidence+"\n相手側："+t.CounterpartyEvidence;}
            else if(e is OrdinaryEvent o)
            {label=o.Trade.KindName+" / "+o.Trade.AccountName;amount="数量 "+N(o.Trade.Quantity)+"\n円貨 "+N(o.Trade.Yen);
                if(snapshot.Version>=2){var fx=snapshot.Rates.Single(q=>q.Trade.Row==o.Trade.Row&&q.Trade.Source==o.Trade.Source);amount+="\n外貨 "+N(o.Trade.ForeignAmount)+"\n"+fx.Type+" "+N(fx.Rate)+"\n"+fx.Source;}
                evidence=o.Evidence;}
            else throw new InvalidDataException("未対応の帳票イベントです。");
            string[] row=[Day(e.Date)+"\n"+label+"\n行 "+e.Sequence,amount,"一般 "+N(x.General.Quantity)+" / "+N(x.General.YenCost)+(result.Key.Currency=="JPY"?"":"\n外貨簿価 "+N(x.General.ForeignCost))+"\n一般円単価 "+PerQuantityYen(x.General)+"\n特定 "+N(x.Specific.Quantity)+" / "+N(x.Specific.YenCost)+(result.Key.Currency=="JPY"?"":"\n外貨簿価 "+N(x.Specific.ForeignCost))+"\n特定円単価 "+PerQuantityYen(x.Specific)+"\n売却取得費 "+N(x.SaleCost)+"\n損益 "+N(x.Gain),evidence];
            var height=row.Select((v,i)=>TextHeight(v,widths[i],11,76)).Max();
            if(height>budget)throw new InvalidDataException("外部移管明細の1行がA4に収まりません。原本出典と数値を確認してください。");
            if(pending.Count>=(result.Key.Currency=="JPY"?4:1)||used+height>budget)Flush();
            pending.Add(row);used+=height;
        }
        Flush();
        return Book(snapshot.CustomerCode,period,mode,pages);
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
        var pages=new List<ReportPage>{new(corporate?"分割・併合を含む口座別まとめ表":mixed?"内部・外部移管・口座別まとめ表":"内部移管・口座別まとめ表",result.Key.Name,result.Key.Currency,"確認済み簿価引継ぎ・口座合算単価なし",
            ["項目","一般口座","特定口座"],[
                Line("期首数量",snapshot.General.Quantity,snapshot.Specific.Quantity),
                Line("期首外貨取得費",snapshot.General.ForeignCost,snapshot.Specific.ForeignCost),
                Line("期首円貨取得費",snapshot.General.YenCost,snapshot.Specific.YenCost),
                Line("期末数量",g.Quantity,s.Quantity),Line("期末外貨取得費",g.ForeignCost,s.ForeignCost),
                Line("期末円貨取得費",g.YenCost,s.YenCost),
                ["1数量単位あたり参考単価（円）",PerQuantityYen(g),PerQuantityYen(s)],
                Line("期間内売却取得費（円）",Sold(Account.General),Sold(Account.Specific)),
                Line("期間内参考損益（円）",Gain(Account.General),Gain(Account.Specific))])};
        // Keep the original residual/gain cell at eight lines: two very long
        // decimal ratios there could exceed the established A4 per-cell limit.
        // Dates, labels and sequence numbers in the first column are bounded.
        var headers=new[]{"取引日・円単価","取引・為替","残高・参考損益","原本・確認根拠"};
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
        var pending=new List<string[]>();double used=0;
        void Flush()
        {
            if(pending.Count==0)return;
            pages.Add(new(heading,result.Key.Name,result.Key.Currency,scope,headers,pending.ToArray()));
            pending.Clear();used=0;
        }
        foreach(var x in result.Result.Details)
        {
            var e=x.Event;string label,amount,evidence;
            if(e is TransferEvent t)
            {
                label=AccountName(t.From)+" → "+AccountName(t.To)+" / 内部移管";
                amount="数量 "+N(t.Quantity)+"\n引継外貨 "+N(t.ForeignCost)+"\n引継円貨 "+N(t.YenCost)+"\n為替再換算なし";
                evidence="出庫："+t.OutEvidence+"\n入庫："+t.InEvidence+"\n取得費："+t.Evidence;
            }
            else if(e is ExternalTransferEvent tExternal)
            {
                label=(tExternal.Incoming?"外部入庫":"外部出庫")+" / "+AccountName(tExternal.Account);
                amount="数量 "+N(tExternal.Quantity)+"\n引継外貨 "+N(tExternal.ForeignCost)+"\n引継円貨 "+N(tExternal.YenCost)+"\n為替再換算なし";
                evidence="原本："+tExternal.LegEvidence+"\n取得費："+tExternal.Evidence+"\n相手側："+tExternal.CounterpartyEvidence;
            }
            else if(e is OrdinaryEvent o)
            {
                var fx=calculation.Rates.Single(q=>q.Trade.Row==o.Trade.Row&&q.Trade.Source==o.Trade.Source);
                label=o.Trade.KindName+" / "+o.Trade.AccountName;
                amount="数量 "+N(o.Trade.Quantity)+"\n外貨 "+N(o.Trade.ForeignAmount)+"\n円貨 "+N(fx.Yen)+"\n"+fx.Type+" "+N(fx.Rate)+"\n"+fx.Source;
                evidence=o.Evidence;
            }
            else if(e is SplitEvent split)
            {
                label=split.Numerator>split.Denominator?"株式分割":"株式併合";
                amount="比率 "+N(split.Numerator)+" : "+N(split.Denominator)+"\n取得費総額維持・譲渡損益なし";
                evidence=split.Evidence;
            }
            else throw new InvalidDataException("未対応の内部移管帳票イベントです。");
            string[] row=[Day(e.Date)+"\n"+label+"\n行 "+e.Sequence+
                    "\n一般円単価 "+PerQuantityYen(x.General)+"\n特定円単価 "+PerQuantityYen(x.Specific),amount,
                    "一般数量 "+N(x.General.Quantity)+"\n外貨簿価 "+N(x.General.ForeignCost)+"\n円簿価 "+N(x.General.YenCost)+
                    "\n特定数量 "+N(x.Specific.Quantity)+"\n外貨簿価 "+N(x.Specific.ForeignCost)+"\n円簿価 "+N(x.Specific.YenCost)+
                    "\n売却取得費 "+N(x.SaleCost)+"\n損益 "+N(x.Gain),evidence];
            var height=row.Select((v,i)=>TextHeight(v,widths[i],11,76)).Max();
            if(height>budget)throw new InvalidDataException("内部移管明細がA4の判読可能範囲を超えています。根拠資料名の長さを確認してください。");
            if(pending.Count>=3||used+height>budget)Flush();
            pending.Add(row);used+=height;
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
        var full=Path.GetFullPath(path);
        var temp=Path.Combine(Path.GetDirectoryName(full)!,Guid.NewGuid().ToString("N")+".xlsx");
        SaveExcelToOwnedStage(book,full,temp);
    }
    // The staged file must be created by this operation. A name collision
    // must neither overwrite a peer file nor delete it in cleanup.
    internal static void SaveExcelToOwnedStage(ReportBook book,string full,string temp)
    {
        full=Path.GetFullPath(full);temp=Path.GetFullPath(temp);
        var comparison=OperatingSystem.IsWindows()?StringComparison.OrdinalIgnoreCase:StringComparison.Ordinal;
        if(string.Equals(full,temp,comparison)||
            !string.Equals(Path.GetDirectoryName(full),Path.GetDirectoryName(temp),comparison))
            throw new InvalidDataException("帳票の一時ファイルは出力先と同じフォルダの別名にしてください。");
        if(File.Exists(full))throw new IOException("既存ファイルは上書きしません。");
        var ownsStage=false;
        try
        {
            using(var stage=new FileStream(temp,FileMode.CreateNew,FileAccess.ReadWrite,FileShare.None))
            {
                ownsStage=true;
                WriteExcel(book,stage);
            }
            File.Move(temp,full,false);
            ownsStage=false;
        }
        finally{if(ownsStage&&File.Exists(temp))File.Delete(temp);}
    }
    // Same worksheet population as the file export; no temporary customer file.
    public static void WriteExcel(ReportBook book,Stream destination)
    {
        if(!destination.CanWrite||!destination.CanSeek||destination.Length!=0||destination.Position!=0)
            throw new InvalidDataException("空の書込可能ストリームが必要です。");
        ValidateStructure(book);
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
            int cols=page.Headers.Length;var widths=ColumnWidths(cols);
            const double font=11;
            void Banner(int row,string value,double height)
            {
                var range=ws.Range(row,1,row,cols);range.Merge();
                ws.Cell(row,1).Value=value;ws.Row(row).Height=TextHeight(value,widths.Sum(),row==1?15:font,height);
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
                    if(NumericColumn(cols,c))cell.Style.Alignment.Horizontal=XLAlignmentHorizontalValues.Right;
                }
                ws.Row(row+6).Height=page.Rows[row].Select((value,i)=>TextHeight(value,widths[i],font,cols==4?76:30)).Max();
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
            if(Enumerable.Range(1,last+1).Sum(r=>ws.Row(r).Height)>850)
                throw new InvalidDataException("帳票の文字量が多いためA4で判読可能な範囲を超えます。対象銘柄・原本出典を確認してください。");
            ws.PageSetup.PaperSize=XLPaperSize.A4Paper;
            ws.PageSetup.PageOrientation=XLPageOrientation.Portrait;
            ws.PageSetup.FitToPages(1,1);
            ws.PageSetup.PrintAreas.Add(ws.Range(1,1,last+1,cols).RangeAddress.ToString());
            ws.SheetView.FreezeRows(5);
        }

    }

}
