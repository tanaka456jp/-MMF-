using ClosedXML.Excel;
using System.Globalization;
namespace Mmf.Core;
public enum Account { General, Specific }
public enum Kind { Buy, Reinvest, Sell }
public record Trade(string Security, string Currency, Account Account, DateOnly Date, Kind Kind,
    decimal Quantity, decimal ForeignAmount, decimal? Yen, decimal? Rate, string Source, int Row)
{
    public DateOnly? Receipt { get; init; }
    public string RateType => Kind == Kind.Sell ? "TTB" : "TTS";
    public string AccountName => Account == Account.General ? "一般口座" : "特定口座";
    public string KindName => Kind switch { Kind.Buy => "買付", Kind.Reinvest => "再投資", _ => "売付" };
}
public record Opening(decimal Quantity, decimal ForeignCost, decimal YenCost);
public record Balance(Trade Trade, decimal Quantity, decimal ForeignCost, decimal YenCost,
    decimal? SaleCost, decimal? Gain)
{
    public decimal? UnitCost => Quantity == 0 ? null : YenCost / Quantity;
}
public static class Calculator
{
    // Unrounded moving-average reference only; not a tax rounding policy.
    public static IReadOnlyList<Balance> Calculate(Opening opening, IEnumerable<Trade> trades)
    {
        if (opening.Quantity < 0 || opening.ForeignCost < 0 || opening.YenCost < 0 ||
            (opening.Quantity == 0 ? opening.ForeignCost != 0 || opening.YenCost != 0 : opening.ForeignCost <= 0 || opening.YenCost <= 0))
            throw new InvalidDataException("期首数量と取得費を確認してください。");
        decimal q = opening.Quantity, f = opening.ForeignCost, y = opening.YenCost;
        var rows = new List<Balance>();
        var seen = new HashSet<(string,int)>();
        foreach (var t in trades)
        {
            if (rows.Count > 0 && (t.Security != rows[0].Trade.Security || t.Currency != rows[0].Trade.Currency ||
                t.Account != rows[0].Trade.Account || t.Date < rows[^1].Trade.Date))
                throw new InvalidDataException("銘柄・口座・日付順が一致しません。");
            if (!seen.Add((t.Source,t.Row))) throw new InvalidDataException("取引行が重複しています。");
            if (t.Quantity <= 0 || t.ForeignAmount <= 0 || t.Yen is <= 0 || t.Rate is <= 0 ||
                !Enum.IsDefined(t.Kind) || !Enum.IsDefined(t.Account))
                throw new InvalidDataException("取引数量・金額を確認してください。");
            decimal yen = t.Yen ?? (t.ForeignAmount * (t.Rate ?? throw new InvalidDataException("為替レートが未確認です。")));
            decimal? cost = null, gain = null;
            if (t.Kind == Kind.Sell)
            {
                if (t.Quantity > q) throw new InvalidDataException("売付数量が保有残高を超えています。");
                var foreignCost = t.Quantity == q ? f : f * t.Quantity / q;
                cost = t.Quantity == q ? y : y * t.Quantity / q;
                gain = yen - cost.Value;
                q -= t.Quantity; f -= foreignCost; y -= cost.Value;
            }
            else { q += t.Quantity; f += t.ForeignAmount; y += yen; }
            rows.Add(new(t,q,f,y,cost,gain));
        }
        return rows;
    }
}
public record Preview(IReadOnlyList<Trade> Trades, IReadOnlyList<string> Issues)
{
    public IReadOnlyList<QuantityReference> References { get; init; } = [];
    public Guid? RequestId { get; init; }
    public bool RequestVerified { get; init; }
    public NativePreview? Native { get; init; }
    public bool IsNativeSubset { get; init; }
    public NativeProvenance? NativeEvidence { get; init; }
    public BondBasis? Bond { get; init; }
}
public static class LedgerReader
{
    static readonly string[] Headers = ["約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日","原本の金額欄","備考","出典PDF","PDF頁"];
    static readonly HashSet<string> Skip = ["取引一覧（統合）","分配金（参考）","残高照合","資料収録状況","原本検証","集計・注記"];
    // Percent and fraction are distinct numeric display meanings: a stored
    // 1.0 displayed as 100% is not documented evidence of one unit/currency.
    // ClosedXML 0.105 returns an empty Format for predefined formats, so
    // check the stable built-in IDs as well as semantic custom tokens.
    // Per-import snapshot of supported worksheet-local differential number formats.
    // Never evaluates conditional formulas or expands a range into individual cells.
    internal sealed class ConditionalNumberStyles
    {
        readonly List<(int Left,int Right,int Top,int Bottom)> rectangles=[];
        readonly Dictionary<int,List<(int Top,int Bottom)>> columns=[];
        internal ConditionalNumberStyles(IXLWorksheet sheet)
        {
            foreach(var rule in sheet.ConditionalFormats)
            {
                if(!AmbiguousNumberFormat(rule.Style.NumberFormat))continue;
                foreach(var range in rule.Ranges)
                {
                    var addr=range.RangeAddress;
                    rectangles.Add((addr.FirstAddress.ColumnNumber,addr.LastAddress.ColumnNumber,
                        addr.FirstAddress.RowNumber,addr.LastAddress.RowNumber));
                }
            }
        }
        internal bool MayChange(IXLCell cell)
        {
            if(rectangles.Count==0)return false;
            int col=cell.Address.ColumnNumber,row=cell.Address.RowNumber;
            if(!columns.TryGetValue(col,out var intervals))
            {
                intervals=[];
                foreach(var r in rectangles.Where(x=>x.Left<=col && col<=x.Right).OrderBy(x=>x.Top))
                {
                    if(intervals.Count==0 || intervals[^1].Bottom+1<r.Top)intervals.Add((r.Top,r.Bottom));
                    else if(r.Bottom>intervals[^1].Bottom)intervals[^1]=(intervals[^1].Top,r.Bottom);
                }
                columns.Add(col,intervals);
            }
            int lo=0,hi=intervals.Count-1;
            while(lo<=hi)
            {
                int mid=lo+(hi-lo)/2;var x=intervals[mid];
                if(row<x.Top)hi=mid-1;else if(row>x.Bottom)lo=mid+1;else return true;
            }
            return false;
        }
    }
    internal static bool LegacyAmbiguousNumericStyle(IXLCell cell,ConditionalNumberStyles conditional)
        =>AmbiguousNumberFormat(cell.Style.NumberFormat) || conditional.MayChange(cell);
    static bool AmbiguousNumberFormat(IXLNumberFormat format)
    {
        // 67-70 are the localized Thai percentage/fraction IDs in OOXML.
        if(format.NumberFormatId is 9 or 10 or 12 or 13 or 67 or 68 or 69 or 70)return true;
        var code=format.Format;
        if(string.IsNullOrEmpty(code))return false;
        if(code.Length>2048)return true;
        var tokens=new System.Text.StringBuilder(code.Length);
        int section=0;
        for(int i=0;i<code.Length;i++)
        {
            char ch=code[i];
            if(ch is '"' or '[')
            {
                char end=ch=='"'?'"':']';
                while(++i<code.Length&&code[i]!=end){}
                if(i==code.Length)return true;
                tokens.Append('|'); // a literal/condition cannot connect format tokens
                continue;
            }
            if(ch is '\\' or '_' or '*')
            {
                if(++i==code.Length)return true;
                tokens.Append('|');
                continue;
            }
            if(ch==';')
            {
                // Validate section structure through the text-only fourth
                // section, but ignore its numeric display semantics.
                if(++section>=4)return true;
                tokens.Append('|');
                continue;
            }
            if(section==3)continue;
            if(ch=='%')return true;
            tokens.Append(ch);
        }
        // An unescaped comma following a digit placeholder can scale by
        // 1,000 (or its powers). A comma between digit placeholders is
        // ordinary grouping. Inspect numeric sections only; literal commas
        // have already become separators in the token buffer.
        // https://support.microsoft.com/en-us/excel/review-guidelines-for-customizing-a-number-format
        return System.Text.RegularExpressions.Regex.IsMatch(tokens.ToString(),
            @"[0#?] */ *[0-9#?]|[0#?],(?![0#?])");
    }
    // The ordinary legacy reader must not let ClosedXML's generic conversion
    // reinterpret Boolean/date/time cells or percentage/fraction text as quantities.
    internal static decimal? LegacyNumber(IXLCell cell,ConditionalNumberStyles conditional)
    {
        if(cell.HasFormula)throw new InvalidDataException();
        if(cell.IsEmpty())return null;
        if(cell.DataType==XLDataType.Number)
        {
            if(LegacyAmbiguousNumericStyle(cell,conditional))throw new InvalidDataException();
            if(!cell.TryGetValue<double>(out var raw)||!double.IsFinite(raw)||
                !cell.TryGetValue<decimal>(out var n)||(raw!=0d&&n==0m))throw new InvalidDataException();
            return n;
        }
        if(cell.DataType!=XLDataType.Text)throw new InvalidDataException();
        var text=cell.GetText().Trim();
        if(text.Contains(','))
        {
            if(!System.Text.RegularExpressions.Regex.IsMatch(text,@"\A[+-]?[0-9]{1,3}(?:,[0-9]{3})+(?:\.[0-9]+)?\z"))
                throw new InvalidDataException();
            text=text.Replace(",","",StringComparison.Ordinal);
        }
        return AcceptancePresentation.ParseExact(text);
    }
    static DateOnly LegacyDay(IXLCell cell,ConditionalNumberStyles conditional)
    {
        if(cell.HasFormula||cell.IsEmpty())throw new InvalidDataException();
        if(cell.DataType is XLDataType.Number or XLDataType.DateTime)
            if(LegacyAmbiguousNumericStyle(cell,conditional))throw new InvalidDataException();
        if(cell.DataType==XLDataType.DateTime&&cell.TryGetValue<DateTime>(out var dt)&&dt.TimeOfDay==TimeSpan.Zero)
            return DateOnly.FromDateTime(dt);
        if(cell.DataType==XLDataType.Number&&cell.TryGetValue<double>(out var serial)&&
            serial>=61&&serial<=80000&&Math.Truncate(serial)==serial)
            return DateOnly.FromDateTime(DateTime.FromOADate(serial));
        if(cell.DataType==XLDataType.Text&&DateOnly.TryParseExact(cell.GetText(),
            ["yyyy-MM-dd","yyyy/MM/dd","yyyy/M/d"],CultureInfo.InvariantCulture,DateTimeStyles.None,out var day))
            return day;
        throw new InvalidDataException();
    }
    public static Preview Read(string path,RequestReference? expected=null)
    {
        if (!string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("Excelの .xlsx ファイルを選択してください。");
        using var stream = File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read);
        if (stream.Length > 30_000_000) throw new InvalidDataException("30MBを超える原本は未対応です。");
        using var wb = new XLWorkbook(stream);
        if(LedgerExchange.HasReservedSheets(wb)) return LedgerExchange.Read(wb,expected);
        if(expected!=null) return new Preview([], ["依頼ZIPの納品台帳に共通規格がありません。再作成してください。"]);
        if(NativeLedger.Recognizes(wb)) return NativeLedger.Read(wb);
        if(wb.Use1904DateSystem)return new Preview([],["1904日付方式の原本は未対応です。"]);
        var trades = new List<Trade>(); var issues = new List<string>(); var catalog=new HashSet<SecurityKey>();
        foreach(var ws in wb.Worksheets)
        {
            if (Skip.Contains(ws.Name)) continue;
            if (ws.Name.StartsWith("今回追加（",StringComparison.Ordinal) && ws.Name.EndsWith("）",StringComparison.Ordinal)) continue; // supplemental listing, never append
            if (Headers.Where((h,i) => ws.Cell(5,i+1).HasFormula || ws.Cell(5,i+1).GetString() != h).Any())
            { issues.Add("未対応のシート形式: " + ws.Name); continue; }
            var meta = ws.Cell("A2").GetString().Split('｜');
            if (ws.Cell("A2").HasFormula || meta.Length < 2 || (meta[1].Trim() != "USD" && meta[1].Trim() != "AUD"))
            { issues.Add("未対応の通貨・形式: " + ws.Name); continue; }
            catalog.Add(new(ws.Name,meta[1].Trim()));
            var last = ws.LastRowUsed()?.RowNumber() ?? 5;
            if (last > 100005) throw new InvalidDataException("明細が上限を超えています。");
            var conditional=new ConditionalNumberStyles(ws);
            for(int r=6;r<=last;r++)
            {
                try
                {
                    if (Enumerable.Range(1,12).Any(c=>ws.Cell(r,c).HasFormula)) throw new InvalidDataException();
                    if (Enumerable.Range(1,12).All(c=>ws.Cell(r,c).IsEmpty())) continue;
                    DateOnly day=LegacyDay(ws.Cell(r,1),conditional);
                    var kind = ws.Cell(r,2).GetString() switch {
                        "買" or "買付" => Kind.Buy, "累投" or "再投資" => Kind.Reinvest,
                        "売" or "売付" or "売却" => Kind.Sell, _ => throw new InvalidDataException() };
                    decimal Num(int c) => LegacyNumber(ws.Cell(r,c),conditional)??0;
                    var buy=Num(3); var sell=Num(5); var amount=Num(6); var yen=Num(7);
                    if (buy<0 || sell<0 || amount<=0 || yen<0 || (kind==Kind.Sell ? sell<=0 || buy!=0 : buy<=0 || sell!=0)) throw new InvalidDataException();
                    var note=ws.Cell(r,10).GetString();
                    var classification = note.Replace("利金・分配金等からの振替","",StringComparison.Ordinal);
                    if (classification.Contains("移管") || classification.Contains("振替") || classification.Contains("NISA",StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException();
                    var account = note.StartsWith("一般口座",StringComparison.Ordinal) || note.Contains("特定対象記載なし") || !note.Contains("特定")
                        ? Account.General : Account.Specific;
                    DateOnly? receipt=null;
                    if(!ws.Cell(r,8).IsEmpty())
                    {
                        receipt=LegacyDay(ws.Cell(r,8),conditional);
                        if(receipt<day)throw new InvalidDataException();
                    }
                    trades.Add(new(ws.Name,meta[1].Trim(),account,day,kind,kind==Kind.Sell?sell:buy,amount,yen==0?null:yen,null,ws.Name,r){Receipt=receipt});
                }
                catch (Exception ex) when (ex is InvalidDataException or FormatException or OverflowException or InvalidCastException)
                { issues.Add(ws.Name + " " + r + "行：取引形式・口座・金額の確認が必要です。"); }
            }
        }
        var references = new List<QuantityReference>();
        if (wb.TryGetWorksheet("残高照合",out var balance))
        {
            string[] heads = ["基準日","銘柄","通貨","期末数量（原本）","前期末数量","当期買付数量","当期売付数量"];
            if (heads.Where((h,i)=>balance.Cell(5,i+1).HasFormula || balance.Cell(5,i+1).GetString()!=h).Any())
                issues.Add("残高照合表の形式が未対応です。");
            else
            {
                var checkpoints = new List<Checkpoint>();
                int last = balance.LastRowUsed()?.RowNumber() ?? 5;
                if(last>100005) throw new InvalidDataException("残高照合表が上限を超えています。");
                var conditional=new ConditionalNumberStyles(balance);
                for(int row=6;row<=last;row++)
                {
                    if(Enumerable.Range(1,7).All(c=>balance.Cell(row,c).IsEmpty())) continue;
                    try
                    {
                        if(Enumerable.Range(1,7).Any(c=>balance.Cell(row,c).HasFormula))throw new InvalidDataException();
                        var day=LegacyDay(balance.Cell(row,1),conditional);
                        var closing=LegacyNumber(balance.Cell(row,4),conditional)??throw new InvalidDataException();
                        var buys=LegacyNumber(balance.Cell(row,6),conditional)??throw new InvalidDataException();
                        var sells=LegacyNumber(balance.Cell(row,7),conditional)??throw new InvalidDataException();
                        var key=new SecurityKey(balance.Cell(row,2).GetString(),balance.Cell(row,3).GetString());
                        var prior=LegacyNumber(balance.Cell(row,5),conditional);
                        checkpoints.Add(new(key,day,closing,prior,buys,sells));
                    }
                    catch(Exception ex) when(ex is InvalidDataException or FormatException or OverflowException or InvalidCastException)
                    {issues.Add("残高照合表 "+row+"行：原本の日付・数値を確認してください。");}
                }
                if(issues.Count==0)
                    foreach(var key in catalog)
                    {
                        var points=checkpoints.Where(x=>x.Key==key).ToArray();
                        if(points.Length==0)
                        {
                            if(!trades.Any(t=>t.Security==key.Name&&t.Currency==key.Currency))issues.Add(key.Name+"：無取引銘柄の原本残高照合がありません。");
                            continue;
                        }
                        try { references.Add(Scope.Reconcile(key,trades,points)); }
                        catch(InvalidDataException) { issues.Add(key.Name+"：原本残高と売買数量の照合が不一致です。"); }
                    }
            }
        }
        if(trades.Count==0&&references.Count==0)issues.Add("読み込める取引・照合済み無取引銘柄がありません。");
        if(catalog.Any(k=>!trades.Any(t=>t.Security==k.Name&&t.Currency==k.Currency)&&!references.Any(r=>r.Key==k&&r.NoTradeYear.HasValue)))
            issues.Add("明細がない銘柄の原本残高確認が不足しています。");
        return new(trades,issues) { References=issues.Count==0?references:[] };
    }
}
public static class Demo
{
    public static Trade[] Trades() => [
        new("サンプル米ドルMMF","USD",Account.General,new(2025,1,6),Kind.Buy,100,100,null,150,"sample",1),
        new("サンプル米ドルMMF","USD",Account.General,new(2025,2,3),Kind.Reinvest,10,10,null,151,"sample",2),
        new("サンプル米ドルMMF","USD",Account.General,new(2025,3,3),Kind.Sell,20,20,null,149,"sample",3),
        new("サンプル米ドルMMF","USD",Account.Specific,new(2025,1,6),Kind.Buy,50,50,null,150,"sample",4)];
}
