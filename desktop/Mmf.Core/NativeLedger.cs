using ClosedXML.Excel;
using System.Globalization;
namespace Mmf.Core;

// Preserve the original ledger facts; no trade classification or tax amount inference.
public record NativeSecurity(string Code,string Name,string Sheet,int TradeCount,decimal? Opening,decimal? Closing);
public record NativeTrade(string Code,string Name,string Account,string Currency,DateOnly? TradeDate,DateOnly? SettlementDate,string Kind,
    decimal? Buy,decimal? UnitPrice,decimal? Sell,decimal? ForeignAmount,decimal? YenAmount,string OriginalAmount,string Note,string Source,string Page,int Row);
public record NativeHolding(DateOnly Date,string Code,string Name,decimal Quantity,string OriginalQuantity,string OriginalName,string Note,string Source,string Page);
public record NativeCheck(DateOnly Date,string Code,decimal Prior,decimal Delta,decimal Closing,decimal ReportedPrior,decimal ReportedDelta,decimal ReportedClosing)
{
    public decimal Difference=>Prior+Delta-Closing;
    public bool Matches=>Difference==0 && Prior==ReportedPrior && Delta==ReportedDelta && Closing==ReportedClosing;
    public string Status=>Matches?"一致":"要確認";
}
public record NativePreview(IReadOnlyList<NativeSecurity> Securities,IReadOnlyList<NativeTrade> Rows,IReadOnlyList<NativeHolding> Holdings)
{
    public IReadOnlyList<NativeCheck> Checks {get;init;}=[];
    public IReadOnlyList<string> CheckIssues {get;init;}=[];
    public bool CheckComplete {get;init;}
}
public static class NativeLedger
{
    public const string Index="銘柄一覧", Integrated="取引一覧（統合）", Holdings="残高明細";
    static readonly string[] IndexColumns=["銘柄コード","銘柄名（最終確認名）","台帳シート名","取引件数","期首数量（2019/6/28）","期末数量（2026/9/30）"];
    static readonly string[] TradeColumns=["約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日","原本の金額欄","備考","出典PDF","PDF頁","銘柄コード","銘柄名","口座区分","通貨"];
    public const string CheckSheet="残高照合";
    static readonly string[] CheckColumns=["基準日","銘柄コード","前期残高","増減数量","原本期末残高"];
    static readonly string[] HoldingColumns=["基準日","銘柄コード","銘柄名","保有数量","原本数量","原本銘柄名","原本記載（参考）","出典PDF","PDF頁"];
    public static bool Recognizes(XLWorkbook wb)=>wb.TryGetWorksheet(Index,out _) || wb.TryGetWorksheet(Holdings,out _)
        || (wb.TryGetWorksheet(Integrated,out var ws) && Enumerable.Range(1,12).Any(r=>Enumerable.Range(1,40).Any(c=>!ws.Cell(r,c).HasFormula && ws.Cell(r,c).GetString()=="銘柄コード")));
    public static Preview Read(XLWorkbook wb)
    {
        try { return ReadStrict(wb); }
        catch(Exception ex) when(ex is InvalidDataException or FormatException or OverflowException or ArgumentException)
        {return new Preview([],["全銘柄台帳の検証に失敗しました。"+ex.Message]);}
    }
    static void Need(bool ok,string msg){if(!ok)throw new InvalidDataException(msg);}
    // Select one header row; recognize columns by exact label, not by position.
    static List<Row> Table(XLWorkbook wb,string name,string[] columns,bool flexibleIndex=false,Action<string,string>? selectedIndexHeaders=null)
    {
        Need(wb.TryGetWorksheet(name,out var ws),name+"シートがありません。");
        var last=ws!.LastRowUsed()?.RowNumber()??0;
        var width=ws.LastColumnUsed()?.ColumnNumber()??0;
        Need(last<=100012 && width<=80,name+"の行列数が上限を超えました。");
        var candidates=new List<(int Row,Dictionary<string,int> Map)>();
        for(int r=1;r<=Math.Min(last,12);r++)
        {
            var map=new Dictionary<string,int>();bool duplicate=false;
            for(int c=1;c<=width;c++)
            {
                var cell=ws.Cell(r,c); if(cell.HasFormula)continue;
                var label=cell.GetString().Trim();
                if(flexibleIndex)
                {
                    if(label.StartsWith("期首数量（",StringComparison.Ordinal) && label.EndsWith("）",StringComparison.Ordinal)) label=columns[4];
                    if(label.StartsWith("期末数量（",StringComparison.Ordinal) && label.EndsWith("）",StringComparison.Ordinal)) label=columns[5];
                }
                if(columns.Contains(label) && !map.TryAdd(label,c))duplicate=true;
            }
            if(!duplicate && map.Count==columns.Length)candidates.Add((r,map));
        }
        Need(candidates.Count==1,name+"の見出しを一意に確認できません。");
        var head=candidates[0];
        if(selectedIndexHeaders!=null)
            selectedIndexHeaders(ws.Cell(head.Row,head.Map[columns[4]]).GetString().Trim(),
                                 ws.Cell(head.Row,head.Map[columns[5]]).GetString().Trim());
        var rows=new List<Row>();
        for(int r=head.Row+1;r<=last;r++)
        {
            if(Enumerable.Range(1,width).All(c=>ws.Cell(r,c).IsEmpty()))continue;
            Need(!head.Map.Values.Any(c=>ws.Cell(r,c).HasFormula),name+" "+r+"行に数式があります。");
            rows.Add(new Row(ws,r,head.Map));
        }
        return rows;
    }
    sealed record Row(IXLWorksheet Sheet,int Number,Dictionary<string,int> Map)
    {
        IXLCell Cell(string label)=>Sheet.Cell(Number,Map[label]);
        public string Text(string label)=>Cell(label).GetString().Trim();
        public string Required(string label){var s=Text(label);Need(s!="",Sheet.Name+" "+Number+"行： "+label+" が空です。");return s;}
        public decimal? Num(string label)
        {
            var cell=Cell(label);if(cell.IsEmpty())return null;
            var message=Sheet.Name+" "+Number+"行： "+label+" の数値が不正です。";
            // ClosedXML's generic numeric conversion also coerces Boolean,
            // date/time and percentage/fraction/date text to a double.
            // A ledger amount or quantity must not acquire that meaning.
            if(cell.DataType==XLDataType.Text)
            {
                var text=cell.GetText().Trim();
                if(text.Contains(','))
                {
                    Need(System.Text.RegularExpressions.Regex.IsMatch(text,
                        @"^[+-]?[0-9]{1,3}(?:,[0-9]{3})+(?:\.[0-9]+)?$"),message);
                    text=text.Replace(",","",StringComparison.Ordinal);
                }
                try{return AcceptancePresentation.ParseExact(text);}
                catch(InvalidDataException){throw new InvalidDataException(message);}
            }
            Need(cell.DataType==XLDataType.Number,message);
            Need(cell.TryGetValue<decimal>(out var n),message);
            return n;
        }
        public DateOnly? Day(string label)
        {
            var cell=Cell(label);if(cell.IsEmpty())return null;
            if(cell.DataType==XLDataType.DateTime && cell.TryGetValue<DateTime>(out var dt))
            {
                // All of these source columns are date-only. Excel's date
                // formatting must not hide a fractional-day value that the
                // equivalent unformatted serial would reject.
                Need(dt.TimeOfDay==TimeSpan.Zero,Sheet.Name+" "+Number+"行： "+label+" に時刻が含まれています。日付だけの原本値を確認してください。");
                return DateOnly.FromDateTime(dt);
            }
            if(cell.DataType==XLDataType.Number && cell.TryGetValue<double>(out var serial) && serial>=61 && serial<=80000 && Math.Truncate(serial)==serial)
                return DateOnly.FromDateTime(DateTime.FromOADate(serial));
            if(DateOnly.TryParseExact(cell.GetString(),["yyyy-MM-dd","yyyy/MM/dd","yyyy/M/d"],CultureInfo.InvariantCulture,DateTimeStyles.None,out var day))return day;
            throw new InvalidDataException(Sheet.Name+" "+Number+"行：日付が不正です。");
        }
    }
    static Preview ReadStrict(XLWorkbook wb)
    {
        Need(!wb.Use1904DateSystem,"1904日付方式の原本は未対応です。");
        var securities=new List<NativeSecurity>();var codes=new HashSet<string>(StringComparer.Ordinal);
        (string Opening,string Closing) indexPeriod=default;
        foreach(var row in Table(wb,Index,IndexColumns,true,(o,c)=>indexPeriod=(o,c)))
        {
            var code=row.Required("銘柄コード");var count=row.Num("取引件数");
            Need(codes.Add(code),"銘柄コードが重複しています。");
            Need(count.HasValue && count>=0 && count<=100000 && decimal.Truncate(count.Value)==count,"取引件数が不正です。");
            securities.Add(new(code,row.Required("銘柄名（最終確認名）"),row.Required("台帳シート名"),(int)count.Value,row.Num(IndexColumns[4]),row.Num(IndexColumns[5])));
        }
        Need(securities.Count>0,"銘柄一覧が空です。");
        var trades=new List<NativeTrade>();
        foreach(var row in Table(wb,Integrated,TradeColumns))
        {
            var code=row.Required("銘柄コード");Need(codes.Contains(code),"銘柄一覧に存在しない取引があります。");
            var trade=row.Day("約定日");var settlement=row.Day("受渡日");
            Need(trade.HasValue || settlement.HasValue,"約定日・受渡日がともに空です。");
            trades.Add(new(code,row.Required("銘柄名"),row.Required("口座区分"),row.Required("通貨"),trade,settlement,row.Required("取引区分"),
                row.Num("買付数量"),row.Num("買付単価"),row.Num("売付数量"),row.Num("外貨約定額"),row.Num("円貨約定額"),
                row.Text("原本の金額欄"),row.Text("備考"),row.Required("出典PDF"),row.Required("PDF頁"),row.Number));
        }
        var counts=trades.GroupBy(t=>t.Code).ToDictionary(g=>g.Key,g=>g.Count());
        Need(securities.All(s=>s.TradeCount==counts.GetValueOrDefault(s.Code)),"銘柄一覧と統合取引の件数が一致しません。");
        var holdings=new List<NativeHolding>();var seen=new HashSet<(string,DateOnly)>();
        foreach(var row in Table(wb,Holdings,HoldingColumns))
        {
            var code=row.Required("銘柄コード");var day=row.Day("基準日");var qty=row.Num("保有数量");
            Need(codes.Contains(code) && day.HasValue && qty.HasValue && qty>=0,"残高の銘柄・日付・数量が不正です。");
            Need(seen.Add((code,day!.Value)),"同一銘柄・基準日の残高が重複しています。");
            holdings.Add(new(day.Value,code,row.Required("銘柄名"),qty!.Value,row.Text("原本数量"),row.Text("原本銘柄名"),row.Text("原本記載（参考）"),row.Required("出典PDF"),row.Required("PDF頁")));
        }
        var result=new NativePreview(securities,trades,holdings);
        if(wb.TryGetWorksheet(CheckSheet,out _))
            result=Reconcile(wb,result,indexPeriod);
        else result=result with {CheckIssues=["残高照合シートがありません。数量照合は未実施です。"]};
        return new Preview([],result.CheckIssues) {Native=result};
    }
    static bool IndexDayMatches(string? label,string prefix,DateOnly expected)
    {
        if(label==null||!label.StartsWith(prefix,StringComparison.Ordinal)||!label.EndsWith("）",StringComparison.Ordinal))return false;
        return DateOnly.TryParseExact(label[prefix.Length..^1],
            ["yyyy/M/d","yyyy/M/dd","yyyy/MM/d","yyyy/MM/dd","yyyy-MM-dd"],CultureInfo.InvariantCulture,
            DateTimeStyles.None,out var parsed)&&parsed==expected;
    }
    static NativePreview Reconcile(XLWorkbook wb,NativePreview p,(string Opening,string Closing) indexPeriod)
    {
        var issues=new List<string>();var checks=new List<NativeCheck>();
        var dates=p.Holdings.Select(x=>x.Date).Distinct().Order().ToArray();
        var positions=dates.Select((d,i)=>(d,i)).ToDictionary(x=>x.d,x=>x.i);
        var holdings=p.Holdings.ToDictionary(x=>(x.Date,x.Code),x=>x.Quantity);
        var codes=p.Securities.Select(s=>s.Code).ToHashSet(StringComparer.Ordinal);
        Need(dates.Length>=2 && dates.Length<=400,"残高照合には期首・期末基準日が必要です。");
        if(!IndexDayMatches(indexPeriod.Opening,"期首数量（",dates[0]))
            issues.Add("銘柄一覧の期首数量の基準日を残高明細の最初の基準日と照合できません。原本の見出しを確認してください。");
        if(!IndexDayMatches(indexPeriod.Closing,"期末数量（",dates[^1]))
            issues.Add("銘柄一覧の期末数量の基準日を残高明細の最後の基準日と照合できません。原本の見出しを確認してください。");
        // The source format explicitly treats absent holdings as zero; never infer account-level balances.
        decimal Holding(DateOnly d,string code)=>holdings.GetValueOrDefault((d,code));
        var changes=new Dictionary<(DateOnly,string),decimal>();
        foreach(var t in p.Rows)
        {
            if(t.SettlementDate is not DateOnly day || day<=dates[0] || day>dates[^1] ||
                t.Buy is <0 || t.Sell is <0 || (t.Buy==null && t.Sell==null))
            {issues.Add("統合取引 "+t.Row+"行：受渡日または数量を確認してください。");continue;}
            int pos=Array.BinarySearch(dates,day);
            if(pos<0)pos=~pos;
            var key=(dates[pos],t.Code);
            changes[key]=changes.GetValueOrDefault(key)+(t.Buy??0)-(t.Sell??0);
        }
        var seen=new HashSet<(DateOnly,string)>();
        foreach(var row in Table(wb,CheckSheet,CheckColumns))
        {
            var day=row.Day("基準日");var code=row.Required("銘柄コード");
            Need(day.HasValue && positions.TryGetValue(day.Value,out _) && day!=dates[0] && codes.Contains(code),"残高照合の基準日・銘柄が不正です。");
            var d=day!.Value;int pos=positions[d];
            Need(seen.Add((d,code)),"残高照合の銘柄・基準日が重複しています。");
            var prior=row.Num("前期残高");var delta=row.Num("増減数量");var closing=row.Num("原本期末残高");
            Need(prior.HasValue && delta.HasValue && closing.HasValue,"残高照合の数値欄が空です。");
            checks.Add(new(d,code,Holding(dates[pos-1],code),changes.GetValueOrDefault((d,code)),Holding(d,code),prior!.Value,delta!.Value,closing!.Value));
        }
        foreach(var s in p.Securities)
        {
            if(s.Opening!=Holding(dates[0],s.Code) || s.Closing!=Holding(dates[^1],s.Code))
                issues.Add(s.Code+"：銘柄一覧と原本期首・期末残高が一致しません。");
            for(int i=1;i<dates.Length;i++)
            {
                var key=(dates[i],s.Code);
                if((Holding(dates[i-1],s.Code)!=0 || Holding(dates[i],s.Code)!=0 || changes.ContainsKey(key)) && !seen.Contains(key))
                    issues.Add(s.Code+" "+dates[i]+"：残高照合行が不足しています。");
            }
        }
        int mismatches=checks.Count(x=>!x.Matches);
        if(mismatches>0)issues.Add($"独立数量照合で {mismatches} 件の不一致があります。");
        if(checks.Count==0)issues.Add("残高照合行がありません。");
        return p with {Checks=checks,CheckIssues=issues,CheckComplete=issues.Count==0};
    }
}
