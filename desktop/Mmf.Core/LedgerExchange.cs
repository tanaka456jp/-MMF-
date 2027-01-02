using ClosedXML.Excel;
using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
namespace Mmf.Core;

public static class LedgerExchange
{
    public const string Prompt="添付ZIPを展開し、LedgerGenerationRules.md と LedgerSchema_v1.json に厳密に従い、全原本の取引台帳を作成してください。付属の生成・検証プログラムを実行し、検証済みのExcelファイルを納品してください。未確認事項は推定せず記録してください。";
    public const string Version="1.0";
    public const string SchemaId="securities-ledger";
    public const string Meta="_MMF_SCHEMA", Transactions="_MMF_TRANSACTIONS", Balances="_MMF_BALANCES", Issues="_MMF_ISSUES";
    static readonly string[] Resources=["LedgerSchema_v1.json","LedgerGenerationRules.md","LedgerGenerator.py","LedgerValidator.py"];
    static string Resource(string name)
    {
        using var stream=typeof(LedgerExchange).Assembly.GetManifestResourceStream("Mmf.Exchange."+name)
            ?? throw new InvalidDataException("台帳規格ファイルがありません。");
        using var reader=new StreamReader(stream);
        return reader.ReadToEnd();
    }
    static Dictionary<string,string[]> Headers()
    {
        using var doc=JsonDocument.Parse(Resource(Resources[0]));
        if(doc.RootElement.GetProperty("version").GetString()!=Version || doc.RootElement.GetProperty("schema_id").GetString()!=SchemaId)
            throw new InvalidDataException("内部台帳規格が一致しません。");
        return doc.RootElement.GetProperty("sheets").EnumerateObject().ToDictionary(p=>p.Name,p=>p.Value.EnumerateArray().Select(v=>v.GetString()!).ToArray());
    }
    public static XLWorkbook Template(Guid requestId)
    {
        var book=new XLWorkbook();
        foreach(var (name,heads) in Headers())
        {
            var sheet=book.AddWorksheet(name);
            for(int i=0;i<heads.Length;i++) sheet.Cell(1,i+1).Value=heads[i];
            sheet.Row(1).Style.Font.Bold=true;
            sheet.SheetView.FreezeRows(1);
        }
        var m=book.Worksheet(Meta);
        m.Cell(2,1).Value="schema_id"; m.Cell(2,2).Value=SchemaId;
        m.Cell(3,1).Value="schema_version"; m.Cell(3,2).Value=Version;
        m.Cell(4,1).Value="request_id"; m.Cell(4,2).Value=requestId.ToString("D");
        return book;
    }
    public static Guid CreatePackage(string destination,IEnumerable<string> inputs)
    {
        var sources=inputs.Select(Path.GetFullPath).Distinct(StringComparer.Ordinal).ToArray();
        // Windows directories can be case-sensitive. Never silently discard a selected
        // statement: aliases on insensitive volumes and distinct originals on sensitive
        // volumes cannot be distinguished from just their supplied path text.
        if(sources.Distinct(StringComparer.OrdinalIgnoreCase).Count()!=sources.Length)
            throw new InvalidDataException("大文字・小文字だけが異なる原本パスが複数選択されています。同じ原本なら1件だけ選択し、別原本なら区別できる名前の作業用コピーを選択してください。");
        var target=Path.GetFullPath(destination);
        if(!target.EndsWith(".zip",StringComparison.OrdinalIgnoreCase) || sources.Length==0 || sources.Length>100 ||
           sources.Contains(target,StringComparer.OrdinalIgnoreCase) || File.Exists(target))
            throw new InvalidDataException("原本と未使用のZIP保存先を確認してください。");
        var allowed=new HashSet<string>(StringComparer.OrdinalIgnoreCase){".pdf",".xlsx",".xls",".csv",".png",".jpg",".jpeg"};
        if(sources.Any(p=>!allowed.Contains(Path.GetExtension(p)))) throw new InvalidDataException("対応する原本形式を選択してください。");
        var id=Guid.NewGuid();
        var temp=Path.Combine(Path.GetDirectoryName(target)!,Guid.NewGuid()+".tmp");
        bool owned=false;
        try
        {
            using(var output=new FileStream(temp,FileMode.CreateNew,FileAccess.Write,FileShare.None))
            {
                owned=true;
                using var zip=new ZipArchive(output,ZipArchiveMode.Create,true);
                void Write(string name,string value)
                {
                    using var writer=new StreamWriter(zip.CreateEntry(name).Open()); writer.Write(value);
                }
                foreach(var name in Resources) Write(name,Resource(name));
                Write("prompt.txt",Prompt);
                using(var book=Template(id))
                using(var data=new MemoryStream())
                {
                    book.SaveAs(data); data.Position=0;
                    using var entry=zip.CreateEntry("LedgerTemplate_v1.xlsx").Open(); data.CopyTo(entry);
                }
                var manifest=new List<object>(); long total=0;
                for(int i=0;i<sources.Length;i++)
                {
                    using var src=File.Open(sources[i],FileMode.Open,FileAccess.Read,FileShare.Read);
                    if(src.Length<=0 || src.Length>100_000_000 || total+src.Length>200_000_000) throw new InvalidDataException("原本の容量上限を確認してください（1件100MB・合計200MB）。");
                    total+=src.Length;
                    var name=$"sources/{i+1:D4}{Path.GetExtension(sources[i]).ToLowerInvariant()}";
                    var hash=Convert.ToHexString(SHA256.HashData(src)); src.Position=0;
                    using(var entry=zip.CreateEntry(name).Open()) src.CopyTo(entry);
                    manifest.Add(new {archive_path=name,original_name=Path.GetFileName(sources[i]),sha256=hash,bytes=src.Length});
                }
                Write("request.json",JsonSerializer.Serialize(new {schema_id=SchemaId,schema_version=Version,request_id=id.ToString("D"),sources=manifest},new JsonSerializerOptions{WriteIndented=true}));
            }
            File.Move(temp,target,false); owned=false;
            return id;
        }
        finally { if(owned) File.Delete(temp); }
    }
    public static bool HasReservedSheets(XLWorkbook book)=>book.Worksheets.Any(w=>w.Name.StartsWith("_MMF_",StringComparison.OrdinalIgnoreCase));
    public static Preview Read(XLWorkbook book,RequestReference? expected=null)
    {
        try { return ReadStrict(book,expected); }
        catch(Exception ex) when(ex is InvalidDataException or FormatException or OverflowException or ArgumentException)
        { return new Preview([],["共通台帳規格の検証に失敗しました。"+ex.Message]); }
    }
    static Preview ReadStrict(XLWorkbook book,RequestReference? expected)
    {
        static void Need(bool ok,string message) { if(!ok) throw new InvalidDataException(message); }
        var heads=Headers();
        Need(book.Worksheets.Where(w=>w.Name.StartsWith("_MMF_",StringComparison.OrdinalIgnoreCase)).Select(w=>w.Name).ToHashSet(StringComparer.Ordinal).SetEquals(heads.Keys),"専用シートが不足、または未知の専用シートがあります。");
        var data=new Dictionary<string,List<Dictionary<string,string>>>();
        foreach(var (name,header) in heads)
        {
            var ws=book.Worksheet(name);
            int last=ws.LastRowUsed()?.RowNumber()??0;
            Need(last>=1 && last<=100001 && ws.LastColumnUsed()?.ColumnNumber()==header.Length,name+"：行列数が不正です。");
            string Literal(int row,int col)
            {
                var cell=ws.Cell(row,col);
                Need(!cell.HasFormula && (cell.IsEmpty() || cell.DataType==XLDataType.Text),name+"：文字列以外または数式があります。");
                var s=cell.GetString();
                Need(s.Length<=4000 && s==s.Trim(),name+"：文字列の形式が不正です。");
                return s;
            }
            for(int i=0;i<header.Length;i++) Need(Literal(1,i+1)==header[i],name+"：見出し不一致。");
            var list=new List<Dictionary<string,string>>();
            for(int row=2;row<=last;row++)
            {
                var item=header.Select((h,i)=>(h,v:Literal(row,i+1))).ToDictionary(x=>x.h,x=>x.v);
                if(item.Values.Any(v=>v!="")) list.Add(item);
            }
            data.Add(name,list);
        }
        var meta=data[Meta].ToDictionary(x=>x["key"],x=>x["value"]);
        Need(meta.Count==3 && meta.GetValueOrDefault("schema_id")==SchemaId && meta.GetValueOrDefault("schema_version")==Version &&
             Guid.TryParseExact(meta.GetValueOrDefault("request_id"),"D",out _),"規格バージョンまたは依頼IDが不正です。対応する依頼パックで再作成してください。");
        var requestId=Guid.ParseExact(meta["request_id"],"D");
        Need(expected==null || expected.Id==requestId,"納品台帳の依頼IDが一致しません。正しい依頼ZIPを選択してください。");
        var covered=new HashSet<string>(StringComparer.Ordinal);
        DateOnly Day(string s)=>DateOnly.TryParseExact(s,"yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out var day)?day:throw new InvalidDataException("日付形式が不正です。");
        decimal? Number(string s)
        {
            if(s=="") return null;
            Need(s.Length<=28 && Regex.IsMatch(s,@"^[0-9]+(?:\.[0-9]+)?$") && decimal.TryParse(s,NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out _),"数値形式が不正です。");
            return decimal.Parse(s,CultureInfo.InvariantCulture);
        }
        string Source(Dictionary<string,string> row)
        {
            Need(Regex.IsMatch(row["source_file"],@"^sources/[0-9]{4}\.(pdf|xlsx|xls|csv|png|jpg|jpeg)$") && row["source_page"]!="" && row["source_row"]!="","出典情報が不正です。");
            Need(expected==null || expected.SourcePaths.Contains(row["source_file"]),"依頼ZIPに存在しない原本が参照されています。");
            covered.Add(row["source_file"]);
            return string.Join("\u001f",row["source_file"],row["source_page"],row["source_row"]);
        }
        var trades=new List<Trade>(); var issues=new List<string>(); var ids=new HashSet<string>(); var locations=new HashSet<string>();
        var securities=new Dictionary<string,(SecurityKey Key,string Type)>(); var reverse=new Dictionary<SecurityKey,string>();
        foreach(var row in data[Issues])
        {
            Source(row); Need(row["description"]!="","要確認事項が空です。");
            issues.Add("原本の要確認事項："+row["description"]);
        }
        int line=1;
        foreach(var row in data[Transactions])
        {
            line++;
            string source=Source(row), sid=row["security_id"], type=row["security_type"], account=row["account_type"], kind=row["transaction_type"];
            var key=new SecurityKey(row["security_name"],row["currency"]);
            Need(row["trade_id"]!="" && ids.Add(row["trade_id"]) && locations.Add(source),"取引IDまたは原本位置が重複しています。");
            Need(sid!="" && key.Name!="" && Regex.IsMatch(key.Currency,"^[A-Z]{3}$"),"銘柄情報が不正です。");
            if(!securities.TryAdd(sid,(key,type))) Need(securities[sid]==(key,type),"銘柄IDが競合しています。");
            if(!reverse.TryAdd(key,sid)) Need(reverse[key]==sid,"同名・同通貨の別銘柄は未対応です。");
            var day=Day(row["trade_date"]); DateOnly? receipt=row["settlement_date"]==""?null:Day(row["settlement_date"]);
            var qty=Number(row["quantity"]); var amount=Number(row["foreign_amount"]); var yen=Number(row["yen_amount"]);
            var ff=Number(row["fee_foreign"]); var fy=Number(row["fee_yen"]);
            // A supplied settlement date may not precede its contract date.
            // Keep unknown (blank) settlement dates unknown; never replace
            // contradictory date evidence with the trade date or infer an amount.
            if(receipt.HasValue && receipt.Value<day)
            { issues.Add($"共通取引 {line}行：受渡日が約定日より前です。原本の日付を確認してください。"); continue; }
            if(type!="MMF" || key.Currency is not ("USD" or "AUD") || account is not ("GENERAL" or "SPECIFIC") ||
               kind is not ("BUY" or "SELL" or "REINVEST") || qty is null or <=0 || amount is null or <=0 || yen is <=0 || ff!=0 || fy!=0)
            { issues.Add($"共通取引 {line}行：未対応商品・特殊取引・口座・数量・手数料等を確認してください。"); continue; }
            trades.Add(new(key.Name,key.Currency,account=="GENERAL"?Account.General:Account.Specific,day,
                kind=="BUY"?Kind.Buy:kind=="SELL"?Kind.Sell:Kind.Reinvest,qty.Value,amount.Value,yen,null,source,line){Receipt=receipt});
        }
        var points=new List<Checkpoint>(); var balanceIds=new HashSet<(string,DateOnly,string)>();
        foreach(var row in data[Balances])
        {
            Source(row); Need(securities.TryGetValue(row["security_id"],out var info),"残高の銘柄IDが不明です。");
            var day=Day(row["as_of"]); var account=row["account_type"];
            Need(balanceIds.Add((row["security_id"],day,account)),"残高が重複しています。");
            var closing=Number(row["closing_quantity"]); var prior=Number(row["prior_quantity"]); var buy=Number(row["buy_quantity"]); var sell=Number(row["sell_quantity"]);
            if(account!="ALL" || closing==null || buy==null || sell==null)
            { issues.Add("原本残高の区分または数量が未確認・未対応です。"); continue; }
            points.Add(new(info.Key,day,closing.Value,prior,buy.Value,sell.Value));
        }
        if(expected!=null && !covered.SetEquals(expected.SourcePaths))
            issues.Add("依頼ZIPの原本の一部が納品台帳に記録されていません。取引・残高または要確認事項への記録を依頼してください。");
        var refs=new List<QuantityReference>();
        if(trades.Count==0) issues.Add("計算対象として読み込める取引がありません。");
        if(issues.Count==0)
            foreach(var key in securities.Values.Select(x=>x.Key).Distinct())
            {
                try { refs.Add(Scope.Reconcile(key,trades,points.Where(p=>p.Key==key))); }
                catch(InvalidDataException) { issues.Add(key.Name+"：原本残高が不足、または数量照合が不一致です。"); }
            }
        return new(trades,issues){References=issues.Count==0?refs:[],RequestId=requestId,RequestVerified=expected!=null};
    }
}
