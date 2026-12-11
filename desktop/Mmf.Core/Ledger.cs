using ClosedXML.Excel;
namespace Mmf.Core;
public enum Account { General, Specific }
public enum Kind { Buy, Reinvest, Sell }
public record Trade(string Security, string Currency, Account Account, DateOnly Date, Kind Kind,
    decimal Quantity, decimal ForeignAmount, decimal? Yen, decimal? Rate, string Source, int Row)
{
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
public record Preview(IReadOnlyList<Trade> Trades, IReadOnlyList<string> Issues);
public static class LedgerReader
{
    static readonly string[] Headers = ["約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日","原本の金額欄","備考","出典PDF","PDF頁"];
    static readonly HashSet<string> Skip = ["取引一覧（統合）","分配金（参考）","残高照合","資料収録状況","原本検証","集計・注記"];
    public static Preview Read(string path)
    {
        if (!string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("Excelの .xlsx ファイルを選択してください。");
        using var stream = File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read);
        if (stream.Length > 30_000_000) throw new InvalidDataException("30MBを超える原本は未対応です。");
        using var wb = new XLWorkbook(stream);
        var trades = new List<Trade>(); var issues = new List<string>();
        foreach(var ws in wb.Worksheets)
        {
            if (Skip.Contains(ws.Name)) continue;
            if (ws.Name.StartsWith("今回追加（",StringComparison.Ordinal)) { issues.Add("追加専用シートは未対応です。"); continue; }
            if (Headers.Where((h,i) => ws.Cell(5,i+1).HasFormula || ws.Cell(5,i+1).GetString() != h).Any())
            { issues.Add("未対応のシート形式: " + ws.Name); continue; }
            var meta = ws.Cell("A2").GetString().Split('｜');
            if (ws.Cell("A2").HasFormula || meta.Length < 2 || (meta[1].Trim() != "USD" && meta[1].Trim() != "AUD"))
            { issues.Add("未対応の通貨・形式: " + ws.Name); continue; }
            var last = ws.LastRowUsed()?.RowNumber() ?? 5;
            if (last > 100005) throw new InvalidDataException("明細が上限を超えています。");
            for(int r=6;r<=last;r++)
            {
                try
                {
                    if (Enumerable.Range(1,12).Any(c=>ws.Cell(r,c).HasFormula)) throw new InvalidDataException();
                    if (Enumerable.Range(1,12).All(c=>ws.Cell(r,c).IsEmpty())) continue;
                    var dateCell = ws.Cell(r,1);
                    DateOnly day = dateCell.TryGetValue<DateTime>(out var dt) ? DateOnly.FromDateTime(dt) : throw new InvalidDataException();
                    var kind = ws.Cell(r,2).GetString() switch {
                        "買" or "買付" => Kind.Buy, "累投" or "再投資" => Kind.Reinvest,
                        "売" or "売付" or "売却" => Kind.Sell, _ => throw new InvalidDataException() };
                    decimal Num(int c) => ws.Cell(r,c).IsEmpty() ? 0 : ws.Cell(r,c).TryGetValue<decimal>(out var n) ? n : throw new InvalidDataException();
                    var buy=Num(3); var sell=Num(5); var amount=Num(6); var yen=Num(7);
                    if (buy<0 || sell<0 || amount<=0 || yen<0 || (kind==Kind.Sell ? sell<=0 || buy!=0 : buy<=0 || sell!=0)) throw new InvalidDataException();
                    var note=ws.Cell(r,10).GetString();
                    if (note.Contains("移管") || note.Contains("振替") || note.Contains("NISA",StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException();
                    var account = note.StartsWith("一般口座",StringComparison.Ordinal) || note.Contains("特定対象記載なし") || !note.Contains("特定")
                        ? Account.General : Account.Specific;
                    trades.Add(new(ws.Name,meta[1].Trim(),account,day,kind,kind==Kind.Sell?sell:buy,amount,yen==0?null:yen,null,ws.Name,r));
                }
                catch (Exception ex) when (ex is InvalidDataException or FormatException or OverflowException or InvalidCastException)
                { issues.Add(ws.Name + " " + r + "行：取引形式・口座・金額の確認が必要です。"); }
            }
        }
        if(trades.Count==0) issues.Add("読み込める取引がありません。");
        return new(trades,issues);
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
