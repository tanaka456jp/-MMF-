using System.Globalization;
using System.Text;
using ExcelDataReader;
namespace Mmf.Core;

public enum FxType { TTS, TTB, TTM }
public record FxQuote(DateOnly Date,string Currency,decimal? Tts,decimal? Ttb,decimal? Ttm)
{
    public decimal? Rate(FxType type)=>type switch { FxType.TTS=>Tts,FxType.TTB=>Ttb,FxType.TTM=>Ttm,_=>throw new InvalidDataException("為替区分が不正です。") };
}
public record FxResolution(Trade Trade, FxType Type, decimal? Rate, decimal? Yen, string Source, string? Issue);
public record FxOverride(FxType Type,decimal? Specified);
public sealed class FxTable
{
    readonly Dictionary<(DateOnly,string),FxQuote> quotes=new();
    public FxTable(IEnumerable<FxQuote> rows)
    {
        foreach(var row in rows)
        {
            if(!MurcAnnual.SupportedCurrencies.Contains(row.Currency) || row.Tts is <=0 || row.Ttb is <=0 || row.Ttm is <=0 ||
               row.Tts<row.Ttb || row.Tts<row.Ttm || row.Ttm<row.Ttb)
                throw new InvalidDataException("為替公表値の大小関係を確認してください。");
            var key=(row.Date,row.Currency);
            if(quotes.TryGetValue(key,out var old) && old!=row)
                throw new InvalidDataException("同日同通貨の公表値が競合しています。");
            quotes[key]=row;
        }
    }
    public FxResolution Resolve(Trade trade,FxType? type=null,decimal? specified=null)
    {
        var selected=type??(trade.Kind==Kind.Sell?FxType.TTB:FxType.TTS);
        if(!Enum.IsDefined(selected) || specified is <=0 || trade.Rate is <=0 || trade.Yen is <=0 || trade.ForeignAmount<=0)
            throw new InvalidDataException("換算レート・円貨額・外貨額を確認してください。");
        if(trade.Yen is decimal yen) return new(trade,selected,null,yen,"原本円貨額",null);
        if(trade.Currency=="JPY")
        {
            if(specified is not null || trade.Rate is not null)
                throw new InvalidDataException("日本円取引には為替レートを指定できません。");
            return new(trade,selected,1,trade.ForeignAmount,"日本円・換算不要",null);
        }
        var manual=specified??trade.Rate;
        if(manual is decimal fixedRate) return new(trade,selected,fixedRate,trade.ForeignAmount*fixedRate,"指定レート",null);
        var rate=quotes.GetValueOrDefault((trade.Date,trade.Currency))?.Rate(selected);
        return rate is decimal value
            ? new(trade,selected,value,trade.ForeignAmount*value,"MURC年次公表値",null)
            : new(trade,selected,null,null,"未取得","当日の公表値がありません。原本・指定レートを確認してください。");
    }
}
public static class MurcAnnual
{
    // Rates are quoted in JPY per one unit for these five currencies.
    public static IReadOnlyList<string> SupportedCurrencies { get; }=Array.AsReadOnly(new[]{"USD","AUD","CAD","GBP","NZD"});
    // Same independent 30-currency final reference as pinned VBA be4764c.
    static readonly Dictionary<string,(decimal Tts,decimal Ttb)> Final2024=new()
    {
        ["USD"]=(148.04m,146.04m),
        ["EUR"]=(162.20m,159.20m),
        ["CAD"]=(108.31m,105.11m),
        ["GBP"]=(190.77m,182.77m),
        ["CHF"]=(173.10m,171.30m),
        ["DKK"]=(21.83m,21.23m),
        ["NOK"]=(13.77m,13.17m),
        ["SEK"]=(14.36m,13.56m),
        ["AUD"]=(98.12m,94.12m),
        ["NZD"]=(90.19m,86.19m),
        ["HKD"]=(19.29m,18.43m),
        ["SGD"]=(111.78m,110.12m),
        ["SAR"]=(40.03m,38.43m),
        ["AED"]=(40.78m,39.42m),
        ["CNY"]=(20.83m,20.23m),
        ["THB"]=(4.22m,4.06m),
        ["INR"]=(1.91m,1.61m),
        ["PKR"]=(0.68m,0.38m),
        ["KWD"]=(489.94m,473.94m),
        ["QAR"]=(41.08m,39.72m),
        ["IDR"]=(1.03m,0.79m),
        ["MXN"]=(8.53m,6.53m),
        ["KRW"]=(10.91m,10.51m),
        ["PHP"]=(2.70m,2.42m),
        ["ZAR"]=(9.45m,6.45m),
        ["CZK"]=(6.49m,6.25m),
        ["RUB"]=(1.97m,1.47m),
        ["HUF"]=(0.42m,0.38m),
        ["PLN"]=(38.46m,36.06m),
        ["TRY"]=(6.88m,1.88m)
    };
    public static Uri Address(int year)
    {
        if(year<1900 || year>2100) throw new InvalidDataException("為替取得年が範囲外です。");
        return new($"https://www.murc-kawasesouba.jp/fx/xls/murc_{year}.xls");
    }
    public static async Task<IReadOnlyList<FxQuote>> FetchAsync(HttpClient client,int year,CancellationToken token=default)
        =>(await FetchWithBytesAsync(client,year,token)).Quotes;
    // Return the exact validated source bytes, without a second HTTP request.
    public static async Task<(IReadOnlyList<FxQuote> Quotes,byte[] Bytes)> FetchWithBytesAsync(HttpClient client,int year,CancellationToken token=default)
    {
        using var response=await client.GetAsync(Address(year),HttpCompletionOption.ResponseHeadersRead,token);
        response.EnsureSuccessStatusCode();
        using var input=await response.Content.ReadAsStreamAsync(token);
        using var data=new MemoryStream();
        var buffer=new byte[8192];
        int n;
        while((n=await input.ReadAsync(buffer.AsMemory(),token))>0)
        {
            if(data.Length+n>5_000_000) throw new InvalidDataException("年次為替ファイルが大きすぎます。");
            data.Write(buffer,0,n);
        }
        data.Position=0;
        var quotes=Read(data,year);
        return (quotes,data.ToArray());
    }
    // User-selected local public annual file, never written by this reader.
    public static IReadOnlyList<FxQuote> ReadFile(string directory,int year)
    {
        _=Address(year);
        using var input=File.OpenRead(Path.Combine(directory,$"murc_{year}.xls"));
        if(input.Length<=0||input.Length>5_000_000)throw new InvalidDataException("年次為替ファイルのサイズが不正です。");
        return Read(input,year);
    }
    public static IReadOnlyList<FxQuote> Read(Stream stream,int year)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var reader=ExcelReaderFactory.CreateReader(stream,new ExcelReaderConfiguration { LeaveOpen=true });
        var rows=new List<object?[]>();
        while(reader.Read())
        {
            if(rows.Count>=400 || reader.FieldCount>200) throw new InvalidDataException("年次為替ファイルの行列数が想定外です。");
            rows.Add(Enumerable.Range(0,reader.FieldCount).Select(reader.GetValue).ToArray());
        }
        return Parse(rows,year);
    }
    static string Label(object? v)=>(Convert.ToString(v,CultureInfo.InvariantCulture)??"").Trim().ToUpperInvariant();
    static string Code(object? v)
    {
        var s=Label(v).Replace('（','(').Replace('）',')');
        int a=s.IndexOf('('), b=s.IndexOf(')');
        if(a>=0 && b>a) s=s[(a+1)..b].Trim();
        return s.Length==3 && s.All(c=>c>='A' && c<='Z')?s:"";
    }
    static DateOnly? Day(object? value)
    {
        if(value is DateTime dt) return DateOnly.FromDateTime(dt);
        if(value is double serial && serial>=61 && serial<=80000 && Math.Truncate(serial)==serial)
            return DateOnly.FromDateTime(DateTime.FromOADate(serial));
        if(value is string s && DateTime.TryParse(s,CultureInfo.GetCultureInfo("ja-JP"),DateTimeStyles.None,out dt))
            return DateOnly.FromDateTime(dt);
        return null;
    }
    static decimal? Number(object? value)
    {
        // Excel stores numeric cells as Double; convert to its decimal significant digits.
        // Avoid retaining binary representation tails in a decimal exchange rate.
        if(value is double d && double.IsFinite(d))
        {
            var number=Convert.ToDecimal(d);
            if(number==0)return null;
            if(number>0)return number;
            throw new InvalidDataException("年次為替の数値形式が不正です。");
        }
        var s=Label(value);
        if(s is "" or "-" or "--" or "---" or "―" or "－" or "UNQUOTED" or "未公表" or "0") return null;
        if(decimal.TryParse(s,NumberStyles.Number,CultureInfo.InvariantCulture,out var n) && n>0) return n;
        throw new InvalidDataException("年次為替の数値形式が不正です。");
    }
    public static IReadOnlyList<FxQuote> Parse(IReadOnlyList<object?[]> rows,int year)
    {
        if(rows.Count<3 || rows.Count>400 || rows.Any(r=>r.Length>200))
            throw new InvalidDataException("年次為替の形式が不正です。");
        object? Cell(int r,int c)=>r<rows.Count && c<rows[r].Length?rows[r][c]:null;
        Dictionary<string,int>? Header(int r)
        {
            var map=new Dictionary<string,int>(); bool ended=false;
            for(int c=2;c<rows.Max(x=>x.Length);c+=3)
            {
                var code=Code(Cell(0,c));
                if(code=="") { ended=true; continue; }
                if(ended || !map.TryAdd(code,c) || Label(Cell(r,c))!="TTS" || Label(Cell(r,c+1))!="TTB" || Label(Cell(r,c+2))!="TTM") return null;
            }
            return map.ContainsKey("USD") && map.ContainsKey("AUD")?map:null;
        }
        var h2=Header(1); var h3=Header(2);
        if((h2==null)==(h3==null)) throw new InvalidDataException("通貨・TTS/TTB/TTM見出しを確認できません。");
        var map=(h2??h3)!; int header=h2!=null?1:2;
        var days=new SortedDictionary<DateOnly,FxQuote[]>(); DateOnly? last=null; bool footer=false,appendix=false,annualAverage=false;
        int correctionMain=-1;
        var correctionDay=new DateOnly(2024,8,7);
        bool FinalRow(int row)
        {
            if(!map.Keys.Where(c=>c!="MYR").ToHashSet().SetEquals(Final2024.Keys))return false;
            bool Near(decimal? value,decimal expected)=>value.HasValue&&Math.Abs(value.Value-expected)<=0.00000001m;
            try
            {
                foreach(var (code,c) in map)
                {
                    var tts=Number(Cell(row,c));var ttb=Number(Cell(row,c+1));var ttm=Number(Cell(row,c+2));
                    if(code=="MYR"){if(tts!=null||ttb!=null||ttm!=null)return false;continue;}
                    var e=Final2024[code];
                    if(!Near(tts,e.Tts)||!Near(ttb,e.Ttb)||!Near(ttm,(e.Tts+e.Ttb)/2m))return false;
                }
                return true;
            }
            catch(Exception ex) when(ex is InvalidDataException or OverflowException or FormatException){return false;}
        }
        FxQuote[] FinalQuotes()=>SupportedCurrencies.Select(code=>{
            var e=Final2024[code];return new FxQuote(correctionDay,code,e.Tts,e.Ttb,(e.Tts+e.Ttb)/2m);
        }).ToArray();
        for(int r=header+1;r<rows.Count;r++)
        {
            var date=Day(Cell(r,0));
            if(date==null)
            {
                var label=Label(Cell(r,0))+" "+Label(Cell(r,1));
                if(last.HasValue && Label(Cell(r,0))!="") footer=true;
                if(last.HasValue&&last.Value==new DateOnly(year,12,31)&&label.Contains("平均",StringComparison.Ordinal))
                {footer=true;annualAverage=true;}
                continue;
            }
            if(date.Value.Year!=year) throw new InvalidDataException("年次為替の日付が対象年と一致しません。");
            if(last==null && r>=10) throw new InvalidDataException("年次為替の開始行が不正です。");
            if(last.HasValue && date.Value<=last.Value)
            {
                // Do not trust the row order or a single currency. Match both
                // candidates to the independently published final full table.
                if(year!=2024||date.Value!=correctionDay||!annualAverage||appendix||correctionMain<0)
                    throw new InvalidDataException($"年次為替の重複・再掲行を確定できません（行 {r+1}、年末平均 {annualAverage}）。");
                var main=FinalRow(correctionMain);var repeat=FinalRow(r);
                if(!main&&!repeat)throw new InvalidDataException("2024年訂正再掲の30通貨公表値が一致しません。");
                if(main&&repeat&&Label(Cell(correctionMain,1))!=Label(Cell(r,1)))
                    throw new InvalidDataException("2024年訂正再掲の曜日欄が競合しています。");
                days[date.Value]=FinalQuotes();
                appendix=true;continue;
            }
            if(footer || appendix) throw new InvalidDataException("年次為替の集計後に予期しない日付があります。");
            if(year==2024&&date.Value==correctionDay)
            {
                // Defer numeric validation for the known corrected day only.
                // The final public row must be proven before returning quotes.
                correctionMain=r;
                days.Add(date.Value,[]);
            }
            else
            {
                var values=SupportedCurrencies.Where(map.ContainsKey).Select(code=>{
                    int c=map[code];return new FxQuote(date.Value,code,Number(Cell(r,c)),Number(Cell(r,c+1)),Number(Cell(r,c+2)));
                }).ToArray();
                _=new FxTable(values);
                days.Add(date.Value,values);
            }
            last=date.Value;
        }
        if(correctionMain>=0&&!appendix)
        {
            if(!FinalRow(correctionMain))throw new InvalidDataException("2024年8月7日の30通貨最終公表値を確定できません。");
            days[correctionDay]=FinalQuotes();
        }
        if(days.Count==0) throw new InvalidDataException("年次為替の日次データがありません。");
        return days.Values.SelectMany(x=>x).ToArray();
    }
}
