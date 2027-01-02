using Mmf.Core;
using ClosedXML.Excel;
static void Check(bool value,string name) { if(!value) throw new Exception(name); Console.WriteLine("PASS "+name); }
static void Reject(Action a,string name) { try { a(); } catch(InvalidDataException) { Check(true,name); return; } throw new Exception(name); }
if(args.Length==1 && args[0]=="--vba-parity-fixture"){VbaParityFixture.Write();return;}
if(args.Length==2 && args[0]=="--print-fixture"){PrintFixture.Write(args[1]);return;}
if(args.Length==2 && args[0]=="--audit-fixture"){AuditFixture.Write(args[1]);return;}
if(args.Length==3 && args[0]=="--make-exchange-fixture")
{
    File.WriteAllText(args[1],"synthetic source only\n");
    LedgerExchange.CreatePackage(args[2],[args[1]]);
    return;
}
if(args.Length==3 && args[0]=="--verify-exchange-fixture")
{
    var p=LedgerReader.Read(args[1],RequestReference.Read(args[2]));
    Check(p.RequestVerified && p.Issues.Count==0 && p.Trades.Count==1 && p.References.Count==1 && p.Trades[0].Quantity==100 && p.Trades[0].Yen==null,"Python generated workbook imported by C#");
    return;
}

OrdinaryReportBindingFixture.Run(Check,Reject);
ReportStructureFixture.Run(Check,Reject);
ExactUiDecimalRegression.Run(Check);
LegacyLedgerCellFixture.Run(Check);
ComparisonReportBindingFixture.Run(Check,Reject);
Check(ReferenceReports.N(1234567.123456789m)=="1,234,567.123456789","report grouping retains decimal precision");
Check(ReferenceReports.N(-12345.67m)=="-12,345.67","report grouping retains negative sign");
Check(ReferenceReports.N(0m)=="0"&&ReferenceReports.N(null)=="—"&&ReferenceReports.N(0.0000000000000000000000000001m)=="0.0000000000000000000000000001","report grouping retains zero null and tiny values");
Check(ReferenceReports.N(decimal.MaxValue)=="79,228,162,514,264,337,593,543,950,335","report grouping retains full decimal range");
FxReviewScopeAliasFixture.Run(Check,Reject);
var trades=Demo.Trades();
var general=Calculator.Calculate(new(0,0,0),trades.Take(3));
Check(general[0].YenCost==15000 && general[1].YenCost==16510,"buy reinvest");
Check(general[2].Quantity==90 && general[2].SaleCost==16510m*20/110 && general[2].Gain==2980-general[2].SaleCost,"sale");
Check(Calculator.Calculate(new(0,0,0),trades.Skip(3))[0].Quantity==50,"specific");
Reject(()=>Calculator.Calculate(new(0,0,0),trades),"mixed account rejected");
Reject(()=>Calculator.Calculate(new(0,0,0),[trades[2]]),"negative rejected");
Reject(()=>Calculator.Calculate(new(0,0,0),[trades[0] with {Rate=null}]),"missing fx rejected");
Reject(()=>Calculator.Calculate(new(1,0,0),[]),"unconfirmed cost rejected");
Reject(()=>Calculator.Calculate(new(0,0,0),[trades[0],trades[0]]),"duplicate rejected");
var path=Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".xlsx");
try {
    using(var wb=new XLWorkbook()) {
        var ws=wb.AddWorksheet("SyntheticUSD"); ws.Cell("A2").Value="synthetic｜USD｜fixture";
        string[] headers=["約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日","原本の金額欄","備考","出典PDF","PDF頁"];
        for(int i=0;i<headers.Length;i++) ws.Cell(5,i+1).Value=headers[i];
        ws.Cell("A6").Value=new DateTime(2025,1,6); ws.Cell("B6").Value="買付"; ws.Cell("C6").Value=100; ws.Cell("F6").Value=123.44999999999999d;
        ws.Cell("J6").Value="一般口座（特定対象記載なし）／利金・分配金等からの振替";
        ws.Cell("A7").Value=new DateTime(2025,1,7); ws.Cell("B7").Value="売付"; ws.Cell("E7").Value=10; ws.Cell("F7").Value=12.36d; ws.Cell("J7").Value="特定口座";
        ws.Cell("A8").Value=new DateTime(2025,1,8); ws.Cell("B8").Value="移管";
        ws.Cell("A9").FormulaA1="1+1";
        wb.SaveAs(path);
    }
    var before=System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(path));
    var p=LedgerReader.Read(path);
    Check(p.Trades.Count==2 && p.Issues.Count==2,"read legacy and reject unsupported");
    Check(p.Trades[0].Account==Account.General && p.Trades[1].Account==Account.Specific && p.Trades[0].Yen==null,"account and blank yen");
    Check(decimal.Round(p.Trades[0].ForeignAmount,2)==123.45m && decimal.Round(p.Trades[1].ForeignAmount,2)==12.36m && decimal.Round(p.Trades[1].ForeignAmount,2)!=12.35m,"legacy Excel numeric representation does not imply a cent mismatch");
    Check(before.SequenceEqual(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(path))),"source unchanged");
} finally { File.Delete(path); }

var key=new SecurityKey(trades[0].Security,"USD");
var checkpoints=new[]{new Checkpoint(key,new(2025,1,31),180,30,150,0),new Checkpoint(key,new(2025,3,31),170,180,10,20)};
var reference=Scope.Reconcile(key,trades,checkpoints);
Check(reference.BeforeFirstTrade==30,"quarter reference");
Reject(()=>Scope.Reconcile(key,trades,[checkpoints[0],checkpoints[1] with {Closing=171}]),"quarter mismatch");
var full=new Preview(trades,[]){References=[reference]};
var sel=Scope.Select(full,new(2025,2,1),new(2025,3,3),[key]);
var req=Scope.Requirements(full,sel);
Check(sel.Trades.Count==2 && req.Count==2 && req.All(x=>x.ReferenceTotal==180) && req[0].MinimumQuantity==10,"scope and nonzero opening reference");
var openingRanges=Scope.OpeningRanges(req);
Check(openingRanges[0].Minimum==10&&openingRanges[0].Maximum==180&&openingRanges[0].UniqueQuantity==null&&openingRanges[1].Maximum==170,"opening assist nonunique account ranges");
var uniqueRanges=Scope.OpeningRanges(req.Select(x=>x with {ReferenceTotal=10}).ToArray());
Check(uniqueRanges[0].UniqueQuantity==10&&uniqueRanges[1].UniqueQuantity==0&&!uniqueRanges.Any(x=>x.Impossible),"opening assist unique quantity only");
Check(Scope.OpeningRanges(req.Select(x=>x with {ReferenceTotal=9}).ToArray()).All(x=>x.Impossible),"opening assist infeasible split");
Check(Scope.OpeningRanges(req.Select(x=>x with {ReferenceTotal=null}).ToArray()).All(x=>x.Maximum==null&&x.UniqueQuantity==null&&!x.Impossible),"opening assist missing reference never guesses");
Reject(()=>Scope.OpeningRanges([req[0]]),"opening assist rejects incomplete account pair");
var entries=new Dictionary<AccountKey,Opening>{{req[0].Key,new(130,130,19500)},{req[1].Key,new(50,50,7500)}};
Scope.ValidateOpenings(req,entries); Check(true,"both account opening validated");
Reject(()=>Scope.ValidateOpenings(req,new Dictionary<AccountKey,Opening>()),"missing openings");
entries[req[1].Key]=new(40,40,6000);
Reject(()=>Scope.ValidateOpenings(req,entries),"opening sum mismatch");
Reject(()=>Scope.Select(full,new(2025,3,4),new(2025,3,3),[key]),"inverted date");
Reject(()=>Scope.Select(full,new(2025,1,6),new(2025,3,3),[]),"no selected security");

var fxTrade=trades[0] with {Rate=null};
var quote=new FxQuote(fxTrade.Date,"USD",151,149,150);
var table=new FxTable([quote,quote]);
Check(table.Resolve(fxTrade).Yen==15100 && table.Resolve(fxTrade with {Kind=Kind.Sell}).Yen==14900,"default TTS TTB");
Check(table.Resolve(fxTrade,FxType.TTM).Rate==150 && table.Resolve(fxTrade,specified:152).Rate==152,"TTM and specified");
Check(table.Resolve(fxTrade with {Yen=12345},specified:152).Yen==12345,"original yen priority");
Check(table.Resolve(fxTrade with {Date=fxTrade.Date.AddDays(1)}).Issue!=null,"no silent previous rate");
Reject(()=>new FxTable([quote,quote with {Tts=152}]),"conflicting quote rejected");
Reject(()=>table.Resolve(fxTrade,specified:0),"invalid specified rejected");
object?[] CurrencyHeader()=>[null,null,"米ドル（USD）",null,null,"豪ドル(AUD)",null,null];
object?[] RateHeader()=>[null,null,"TTS","TTB","TTM","TTS","TTB","TTM"];
object?[] Daily(DateTime day,decimal usd=151,decimal aud=98)=>[day,null,usd,usd-2,usd-1,aud,aud-4,aud-2];
var annual=MurcAnnual.Parse([CurrencyHeader(),RateHeader(),Daily(new(2025,1,6))],2025);
Check(annual.Count==2 && annual[1].Ttb==94,"annual headers row2");
Check(MurcAnnual.Parse([CurrencyHeader(),[null],RateHeader(),Daily(new(2025,1,6))],2025).Count==2,"annual headers row3");
Reject(()=>MurcAnnual.Parse([CurrencyHeader(),RateHeader(),RateHeader(),Daily(new(2025,1,6))],2025),"ambiguous headers");
Reject(()=>MurcAnnual.Parse([CurrencyHeader(),RateHeader(),Daily(new(2025,1,6)),Daily(new(2025,1,6))],2025),"duplicate annual date");
Reject(()=>MurcAnnual.Parse([CurrencyHeader(),RateHeader(),Daily(new(2024,1,6))],2025),"wrong year rejected");
// Full public reference fixture, independent of the parser's dictionary.
var publicCorrection="USD:148.04:146.04|EUR:162.20:159.20|CAD:108.31:105.11|GBP:190.77:182.77|CHF:173.10:171.30|DKK:21.83:21.23|NOK:13.77:13.17|SEK:14.36:13.56|AUD:98.12:94.12|NZD:90.19:86.19|HKD:19.29:18.43|SGD:111.78:110.12|SAR:40.03:38.43|AED:40.78:39.42|CNY:20.83:20.23|THB:4.22:4.06|INR:1.91:1.61|PKR:0.68:0.38|KWD:489.94:473.94|QAR:41.08:39.72|IDR:1.03:0.79|MXN:8.53:6.53|KRW:10.91:10.51|PHP:2.70:2.42|ZAR:9.45:6.45|CZK:6.49:6.25|RUB:1.97:1.47|HUF:0.42:0.38|PLN:38.46:36.06|TRY:6.88:1.88".Split('|').Select(x=>x.Split(':')).ToArray();
var correctionCodes=publicCorrection.Select(x=>x[0]).Append("MYR").ToArray();
object?[] CorrectionHeader()=>new object?[]{null,null}.Concat(correctionCodes.SelectMany(c=>new object?[]{c,null,null})).ToArray();
object?[] CorrectionTypes()=>new object?[]{null,null}.Concat(correctionCodes.SelectMany(_=>new object?[]{"TTS","TTB","TTM"})).ToArray();
object?[] CorrectionRow(DateTime day,bool wrong=false,bool binary=false)
{
    var result=new List<object?>{day,"水"};
    foreach(var c in publicCorrection)
    {
        var t=decimal.Parse(c[1],System.Globalization.CultureInfo.InvariantCulture);var b=decimal.Parse(c[2],System.Globalization.CultureInfo.InvariantCulture);
        if(wrong&&c[0]=="EUR")t+=1;
        result.Add(t);result.Add(b);result.Add(binary?(object)((double)(t+b)/2d+0.00000000000001d):(t+b)/2m);
    }
    result.AddRange(new object?[]{"unquoted","unquoted","unquoted"});return result.ToArray();
}
var correctionDate=new DateTime(2024,8,7);
var yearEndCorrection=new DateTime(2024,12,31);
var appendix=MurcAnnual.Parse([CorrectionHeader(),CorrectionTypes(),CorrectionRow(correctionDate,true),CorrectionRow(yearEndCorrection),[null,"年間平均"],CorrectionRow(correctionDate,false,true)],2024);
Check(appendix.First().Tts==148.04m&&appendix.Single(x=>x.Currency=="AUD"&&x.Date==new DateOnly(2024,8,7)).Ttb==94.12m,"2024 published appendix full reference and column B average");
Reject(()=>MurcAnnual.Parse([CorrectionHeader(),CorrectionTypes(),CorrectionRow(correctionDate,true),CorrectionRow(yearEndCorrection),["年間平均"],CorrectionRow(correctionDate,true)],2024),"unverified appendix rejected even when supported five currencies match");
Reject(()=>MurcAnnual.Parse([CorrectionHeader(),CorrectionTypes(),CorrectionRow(correctionDate,true),CorrectionRow(yearEndCorrection),["other footer"],CorrectionRow(correctionDate)],2024),"2024 correction requires annual average");
Reject(()=>MurcAnnual.Parse([CurrencyHeader(),RateHeader(),Daily(correctionDate),Daily(yearEndCorrection),["年間平均"],Daily(correctionDate,148.04m,98.12m)],2024),"2024 correction incomplete currency evidence rejected");
Check(MurcAnnual.Parse([CorrectionHeader(),CorrectionTypes(),CorrectionRow(correctionDate,false,true),CorrectionRow(yearEndCorrection)],2024).First().Tts==148.04m,"2024 normalized final row without appendix");

var exchangePath=Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".xlsx");
var packPath=Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".zip");
try
{
    using(var book=LedgerExchange.Template(Guid.NewGuid()))
    {
        var ws=book.Worksheet(LedgerExchange.Transactions);
        string[] values=["t1","s1","Synthetic MMF","MMF","GENERAL","2025-01-06","","BUY","USD","100","100","","0","0","sources/0001.pdf","1","1",""];
        for(int i=0;i<values.Length;i++)ws.Cell(2,i+1).Value=values[i];
        var b=book.Worksheet(LedgerExchange.Balances);
        string[] balance=["s1","2025-03-31","ALL","100","0","100","0","sources/0001.pdf","1","2"];
        for(int i=0;i<balance.Length;i++)b.Cell(2,i+1).Value=balance[i];
        book.AddWorksheet("自由な表示様式");
        book.SaveAs(exchangePath);
        var p=LedgerReader.Read(exchangePath);
        Check(p.Issues.Count==0 && p.Trades.Count==1 && p.References.Count==1 && p.Trades[0].Yen==null,"exchange standard and arbitrary display sheets");
        ws.Cell(2,13).Clear();
        Check(LedgerExchange.Read(book).Issues.Count>0,"exchange unknown fee blocks");
        ws.Cell(2,13).Value="0";
        ws.Cell(2,8).Value="TRANSFER_IN";
        Check(LedgerExchange.Read(book).Issues.Count>0,"exchange unsupported transfer blocks");
        ws.Cell(2,8).Value="BUY";
        b.Cell(2,4).Value="101";
        Check(LedgerExchange.Read(book).Issues.Count>0,"exchange balance mismatch");
        b.Cell(2,4).Value="100";
        ws.Cell(2,10).FormulaA1="50+50";
        Check(LedgerExchange.Read(book).Issues.Count>0,"exchange formula rejected");
        ws.Cell(2,10).Value="100";
        for(int i=0;i<values.Length;i++)ws.Cell(3,i+1).Value=values[i];
        Check(LedgerExchange.Read(book).Issues.Count>0,"exchange duplicate rejected");
        ws.Row(3).Clear();
        book.Worksheet(LedgerExchange.Meta).Cell(3,2).Value="9.0";
        Check(LedgerExchange.Read(book).Issues.Count>0,"exchange unknown version rejected");
    }
    var hash=System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(exchangePath));
    LedgerExchange.CreatePackage(packPath,[exchangePath]);
    using(var zip=System.IO.Compression.ZipFile.OpenRead(packPath))
    {
        Check(new[]{"LedgerSchema_v1.json","LedgerGenerationRules.md","LedgerGenerator.py","LedgerValidator.py","LedgerTemplate_v1.xlsx","prompt.txt","request.json","sources/0001.xlsx"}.All(n=>zip.GetEntry(n)!=null),"exchange package entries");
        using var source=zip.GetEntry("sources/0001.xlsx")!.Open();
        Check(hash.SequenceEqual(System.Security.Cryptography.SHA256.HashData(source)),"exchange source exact bytes");
    }
    var requestReference= RequestReference.Read(packPath);
    Check(requestReference.SourcePaths.SetEquals(["sources/0001.xlsx"]),"local request source verified");
    RequestReferenceChecks.Run(Check);
    ExchangeReceiptFixture.Run(Check);
    Check(LedgerReader.Read(exchangePath,requestReference).Issues.Count>0,"wrong request id rejected");
    using(var book=LedgerExchange.Template(requestReference.Id))
    {
        var ws=book.Worksheet(LedgerExchange.Issues);
        string[] row=["sources/0001.pdf","1","1","synthetic"];
        for(int i=0;i<row.Length;i++)ws.Cell(2,i+1).Value=row[i];
        Check(LedgerExchange.Read(book,requestReference).Issues.Any(x=>x.Contains("存在しない原本")),"foreign source rejected");
        ws.Row(2).Clear();
        Check(LedgerExchange.Read(book,requestReference).Issues.Any(x=>x.Contains("一部")),"missing source rejected");
    }
    var tampered=Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".zip");
    try
    {
        File.Copy(packPath,tampered);
        using(var zip=System.IO.Compression.ZipFile.Open(tampered,System.IO.Compression.ZipArchiveMode.Update))
        {
            var entry=zip.GetEntry("sources/0001.xlsx")!;
            using var data=entry.Open();
            data.WriteByte(0);
        }
        Reject(()=>RequestReference.Read(tampered),"tampered request source rejected");
    } finally {File.Delete(tampered);}
    Check(hash.SequenceEqual(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(exchangePath))),"exchange original unchanged");
    Reject(()=>LedgerExchange.CreatePackage(packPath,[exchangePath]),"exchange refuses overwrite");
}
finally { File.Delete(exchangePath); File.Delete(packPath); }

var nativePath=Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".xlsx");
try
{
    // Keep the save target alive until ClosedXML disposes the workbook.
    using var dateStream=new MemoryStream();
    using var book=new XLWorkbook();
    void Row(IXLWorksheet sheet,int row,params string[] cells){for(int i=0;i<cells.Length;i++)sheet.Cell(row,i+1).Value=cells[i];}
    var index=book.AddWorksheet(NativeLedger.Index);
    Row(index,3,"銘柄コード","銘柄名（最終確認名）","台帳シート名","取引件数","期首数量（2025/1/1）","期末数量（2025/12/31）");
    Row(index,4,"A","Synthetic A","A", "2","10","11");
    Row(index,5,"B","Synthetic B","B","0","20","20");
    var tx=book.AddWorksheet(NativeLedger.Integrated);
    Row(tx,4,"通貨","銘柄コード","銘柄名","口座区分","約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日","原本の金額欄","備考","出典PDF","PDF頁");
    Row(tx,5,"JPY","A","Old A","一般口座","2025-01-06","買","2","100","","","200","2025-01-08","","","synthetic.pdf","1");
    Row(tx,6,"JPY","A","Synthetic A","NISA","","お引出し","","","1","","","2025-01-09","","","synthetic.pdf","2");
    var balances=book.AddWorksheet(NativeLedger.Holdings);
    Row(balances,5,"基準日","銘柄コード","銘柄名","保有数量","原本数量","原本銘柄名","原本記載（参考）","出典PDF","PDF頁");
    Row(balances,6,"2025-12-31","B","Synthetic B","20","20","Synthetic B","","synthetic.pdf","3");
    Row(balances,7,"2025-01-01","A","Synthetic A","10","10","Synthetic A","","synthetic.pdf","1");
    Row(balances,8,"2025-01-01","B","Synthetic B","20","20","Synthetic B","","synthetic.pdf","1");
    Row(balances,9,"2025-12-31","A","Synthetic A","11","11","Synthetic A","","synthetic.pdf","3");
    var check=book.AddWorksheet(NativeLedger.CheckSheet);
    Row(check,5,"基準日","銘柄コード","前期残高","増減数量","原本期末残高","差異","判定");
    Row(check,6,"2025-12-31","A","10","1","11");
    Row(check,7,"2025-12-31","B","20","0","20");
    check.Cell(6,6).FormulaA1="C6+D6-E6";
    book.AddWorksheet("銘柄別重複明細");
    book.SaveAs(nativePath);
    var p=LedgerReader.Read(nativePath);
    Check(p.Issues.Count==0 && p.Native?.Securities.Count==2 && p.Native.Rows.Count==2 && p.Native.Holdings.Count==4 && p.Trades.Count==0,"native catalog including zero trades and no tax inference");
    Check(p.Native!.Rows[1].TradeDate==null && p.Native.Rows[1].SettlementDate==new DateOnly(2025,1,9) && p.Native.Rows[1].Account=="NISA" && p.Native.Rows[0].Currency=="JPY","native preserves dates and account");
    Check(p.Native!.CheckComplete && p.Native.Checks.Count==2 && p.Native.Checks.All(x=>x.Matches),"native independent settlement reconciliation");
    // A source header date is evidence, not merely a column-name suffix.
    var nativeIndexOpeningHeader=index.Cell(3,5);var nativeIndexClosingHeader=index.Cell(3,6);var nativeIndexOpeningOriginal=nativeIndexOpeningHeader.Value;var nativeIndexClosingOriginal=nativeIndexClosingHeader.Value;
    try
    {
        foreach(var (headerOpeningText,headerClosingText,headerDatesValid) in new[]{
            ("2025/1/1","2025/12/31",true),("2025-01-01","2025-12-31",true),
            ("2025/01/01","2025/12/31",true),("2024/1/1","2025/12/31",false),
            ("2025/1/1","2026/12/31",false),("2025/12/31","2025/1/1",false),
            ("","2025/12/31",false),("2025/2/29","2025/12/31",false),
            ("2025/1/1","未確定",false),("2025/1/1","2025/12/31 00:00",false)})
        {
            nativeIndexOpeningHeader.Value="期首数量（"+headerOpeningText+"）";nativeIndexClosingHeader.Value="期末数量（"+headerClosingText+"）";
            var headerDateReview=NativeLedger.Read(book);
            Check(headerDateReview.Native is { } headerNativePreview&&headerNativePreview.CheckComplete==headerDatesValid&&headerNativePreview.Checks.Count==2&&
                  headerNativePreview.Checks.All(headerDateCheck=>headerDateCheck.Matches)&&headerNativePreview.CheckIssues.Any(headerDateIssue=>headerDateIssue.Contains("基準日を残高明細"))==!headerDatesValid,
                  "native index checkpoint dates: "+headerOpeningText+" / "+headerClosingText);
        }
    }
    finally{nativeIndexOpeningHeader.Value=nativeIndexOpeningOriginal;nativeIndexClosingHeader.Value=nativeIndexClosingOriginal;}
    // A typed DateTime and an unformatted Excel serial describe the same
    // source day. Reject explicit time on all four date-only paths, including
    // when the xlsx cell formatting hides the time, without changing the sheet.
    foreach(var (cell,day,label) in new[]{
        (tx.Cell(5,5),new DateTime(2025,1,6),"約定日"),
        (tx.Cell(5,12),new DateTime(2025,1,8),"受渡日"),
        (balances.Cell(6,1),new DateTime(2025,12,31),"基準日"),
        (check.Cell(6,1),new DateTime(2025,12,31),"基準日")})
    {
        var oldValue=cell.Value;var oldFormat=cell.Style.NumberFormat.Format;
        try
        {
            cell.Value=day;cell.Style.NumberFormat.Format="yyyy-mm-dd";
            Check(NativeLedger.Read(book).Native?.CheckComplete==true,"native date-only typed midnight: "+label);
            cell.Value=day.AddHours(12);
            var invalid=NativeLedger.Read(book);
            Check(invalid.Native==null&&invalid.Issues.Any(x=>x.Contains(label+" に時刻")),
                "native rejects typed timestamp even with date-only display: "+label);
            // Reuse the live backing stream across all four round trips.
            
            {
                book.SaveAs(dateStream);
                using var readStream=new MemoryStream(dateStream.ToArray());
                using var reopenedDate=new XLWorkbook(readStream);
                var disk=NativeLedger.Read(reopenedDate);
                Check(disk.Native==null&&disk.Issues.Count>0,"native rejects timestamp saved/reopened: "+label);
            }
            cell.Style.NumberFormat.Format="General";cell.Value=day.ToOADate();
            Check(NativeLedger.Read(book).Native?.CheckComplete==true,"native integer serial date: "+label);
            cell.Value=day.AddHours(12).ToOADate();
            Check(NativeLedger.Read(book).Native==null,"native fractional serial rejected: "+label);
        }
        finally{cell.Value=oldValue;cell.Style.NumberFormat.Format=oldFormat;}
    }
    NativeNumberCellFixture.Run(book,dateStream,Check);
    tx.Cell(5,10).Value=123.44999999999999d;
    Check(decimal.Round(NativeLedger.Read(book).Native!.Rows[0].ForeignAmount!.Value,2)==123.45m,"native Excel numeric representation preserves cents");
    tx.Cell(5,10).Value=123.46d;
    Check(decimal.Round(NativeLedger.Read(book).Native!.Rows[0].ForeignAmount!.Value,2)==123.46m,"native Excel genuine cent difference preserved");
    tx.Cell(5,10).Clear(XLClearOptions.Contents);
    check.Cell(6,4).Value="2";
    Check(NativeLedger.Read(book).Native?.CheckComplete==false,"native reported delta mismatch");
    check.Cell(6,4).Value="1";
    check.Row(7).Clear();
    Check(NativeLedger.Read(book).Native?.CheckIssues.Any(x=>x.Contains("不足"))==true,"native missing nonzero checkpoint");
    Row(check,7,"2025-12-31","B","20","0","20");
    tx.Cell(5,7).Value="3";
    Check(NativeLedger.Read(book).Native?.CheckComplete==false,"native independent quantity mismatch");
    tx.Cell(5,7).Value="2";
    index.Cell(4,4).Value="3";
    Check(NativeLedger.Read(book).Issues.Count>0,"native counts mismatch rejected");
    index.Cell(4,4).Value="2";
    tx.Cell(5,7).FormulaA1="1+1";
    Check(NativeLedger.Read(book).Issues.Count>0,"native formula rejected");
}
finally {File.Delete(nativePath);}

var extendedHeader=new object?[]{null,null,"米ドル（USD）",null,null,"豪ドル(AUD)",null,null,"カナダドル(CAD)",null,null,"英ポンド(GBP)",null,null,"NZドル(NZD)",null,null};
var extendedRates=new object?[]{null,null,"TTS","TTB","TTM","TTS","TTB","TTM","TTS","TTB","TTM","TTS","TTB","TTM","TTS","TTB","TTM"};
object?[] ExtendedDaily(DateTime date,decimal cad=108.31m)=>[date,null,148.04m,146.04m,147.04m,98.12m,94.12m,96.12m,cad,105.11m,(cad+105.11m)/2m,190.77m,182.77m,186.77m,90.19m,86.19m,88.19m];
var extended=MurcAnnual.Parse([extendedHeader,extendedRates,ExtendedDaily(new(2025,1,6))],2025);
Check(extended.Count==5 && extended.Single(q=>q.Currency=="CAD").Tts==108.31m && extended.Single(q=>q.Currency=="GBP").Ttm==186.77m && extended.Single(q=>q.Currency=="NZD").Ttb==86.19m,"five supported FX currencies");
var extendedTable=new FxTable(extended);
Check(extendedTable.Resolve(fxTrade with {Currency="JPY",Yen=null,Rate=null}).Yen==fxTrade.ForeignAmount,"JPY needs no conversion");
Reject(()=>extendedTable.Resolve(fxTrade with {Currency="JPY",Yen=null,Rate=null},specified:2),"JPY manual FX rejected");
Reject(()=>MurcAnnual.Parse([extendedHeader,extendedRates,ExtendedDaily(new(2024,8,7),109m),ExtendedDaily(new(2024,12,31)),["年間平均"],ExtendedDaily(new(2024,8,7))],2024),"five-currency appendix lacks full public evidence");
Check(appendix.Single(q=>q.Date==new DateOnly(2024,8,7)&&q.Currency=="CAD").Tts==108.31m,"full reference CAD appendix correction");
var wrongCad=CorrectionRow(correctionDate);wrongCad[2+Array.IndexOf(correctionCodes,"CAD")*3]=110m;
Reject(()=>MurcAnnual.Parse([CorrectionHeader(),CorrectionTypes(),CorrectionRow(correctionDate,true),CorrectionRow(yearEndCorrection),["年間平均"],wrongCad],2024),"nonmatching CAD full appendix rejected");
Check(new FxTable(annual).Resolve(fxTrade with {Currency="CAD",Yen=null,Rate=null}).Issue!=null,"missing CAD never inferred");

var refTrades=new[]{
    new Trade("Synthetic reference","USD",Account.General,new(2025,1,6),Kind.Buy,100,100,null,null,"ref",1),
    new Trade("Synthetic reference","USD",Account.General,new(2025,1,7),Kind.Sell,40,40,null,null,"ref",2),
};
var refKey=new SecurityKey("Synthetic reference","USD");
var refPoint=new Checkpoint(refKey,new(2025,1,31),80,20,100,40);
var refPreview=new Preview(refTrades,[]){References=[Scope.Reconcile(refKey,refTrades,[refPoint])]};
var rangeChecklist=AcceptanceReadiness.Build(refPreview);
Check(rangeChecklist.Count==2&&rangeChecklist.All(x=>x.OpeningMinimum==0&&x.OpeningMaximum==20)&&rangeChecklist.All(x=>x.NextAction.Contains("期首取得費")),"readiness nonunique positive opening requires evidence");
var unknownChecklist=AcceptanceReadiness.Anonymous(AcceptanceReadiness.Build(refPreview with {References=[]}));
Check(unknownChecklist.Steps.Any(x=>x.Check=="READINESS_OPENING_RANGES"&&x.Status=="NOT_RUN"),"readiness unknown opening range not reported as pass");
var refSelection=Scope.Select(refPreview,new(2025,1,6),new(2025,1,7),[refKey]);
var refOpen=new Dictionary<AccountKey,Opening>{{new(refKey,Account.General),new(0,0,0)},{new(refKey,Account.Specific),new(20,20,2800)}};
var refFx=new FxTable([new(new(2025,1,6),"USD",150,148,149),new(new(2025,1,7),"USD",152,150,151)]);
var refOverrides=new Dictionary<(string,int),FxOverride>();
var referenceResult=ReferenceCalculation.Run(refPreview,refSelection,refOpen,refFx,refOverrides);
Check(IndependentAverageAudit.Matches(refSelection.Trades,refOpen,referenceResult,t=>refFx.Resolve(t).Yen),"independent retained-basis calculation");
var tamperedRows=referenceResult.Details.Select(x=>x.Fx.Trade.Kind==Kind.Sell?x with {Balance=x.Balance with {SaleCost=x.Balance.SaleCost+1,Gain=x.Balance.Gain-1}}:x).ToArray();
Check(!IndependentAverageAudit.Matches(refSelection.Trades,refOpen,referenceResult with {Details=tamperedRows},t=>refFx.Resolve(t).Yen),"independent audit rejects changed sale cost even with unchanged proceeds");
Check(referenceResult.Accounts.Count==2 && referenceResult.Accounts[0].Quantity==60 && referenceResult.Accounts[0].YenCost==9000 && referenceResult.Accounts[0].SaleCost==6000 && referenceResult.Accounts[0].Gain==0 && referenceResult.Accounts[0].UnitCost==150,"reference complete calculation");
Check(referenceResult.Accounts[1].Quantity==20 && referenceResult.Accounts[1].YenCost==2800 && referenceResult.Accounts[1].UnitCost==140 && referenceResult.Details.Count==2,"no-trade specific account retained");
refOverrides[("ref",2)]=new(FxType.TTM,155);
var overrideResult=ReferenceCalculation.Run(refPreview,refSelection,refOpen,refFx,refOverrides);
Check(overrideResult.Accounts[0].Gain==200 && overrideResult.Details[1].FxSource=="指定レート" && refTrades[1].Yen==null,"manual fx reflected without source mutation");
Reject(()=>ReferenceCalculation.Run(refPreview,refSelection,refOpen,new FxTable([]),refOverrides),"reference missing fx blocks all");
Reject(()=>ReferenceCalculation.Run(refPreview with {References=[]},refSelection,refOpen,refFx,refOverrides),"reference no quantity evidence blocks");
Reject(()=>ReferenceCalculation.Run(refPreview with {Issues=["synthetic issue"]},refSelection,refOpen,refFx,refOverrides),"reference unresolved input blocks");
Reject(()=>ReferenceCalculation.Run(refPreview,refSelection with {Trades=[refTrades[0]]},refOpen,refFx,refOverrides),"reference edited selection rejected");
Reject(()=>ReferenceCalculation.Run(refPreview with {RequestId=Guid.NewGuid()},refSelection,refOpen,refFx,refOverrides),"reference unverified request rejected");
refOpen[new(refKey,Account.Specific)]=new(19,19,2660);
Reject(()=>ReferenceCalculation.Run(refPreview,refSelection,refOpen,refFx,refOverrides),"reference opening mismatch rejected");

refOpen[new(refKey,Account.Specific)]=new(20,20,2800);
var storeDir=Path.Combine(Path.GetTempPath(),"mmf-store-"+Guid.NewGuid());
var storePath=Path.Combine(storeDir,"fixture.sqlite");
try
{
    var quotes=new FxQuote[]{new(new(2025,1,6),"USD",150,148,149),new(new(2025,1,7),"USD",152,150,151)};
    var snapshot=WorkSnapshot.Capture("customer-A",refPreview,refSelection,refOpen,quotes,refOverrides);
    WorkStoreCaptureFixture.Ordinary(snapshot);
    StoredTradeCountFixture.Ordinary(snapshot);
    var store=new WorkStore(storePath);
    var first=store.Save(snapshot);
    var second=store.Save(snapshot with {CustomerCode="customer-B"});
    var third=store.Save(snapshot);
    var reopened=new WorkStore(storePath);
    Check(reopened.List().Count==3 && first.Id!=third.Id,"sqlite append only history");
    StoredPayloadDuplicateFixture.Run(storePath,"work",first.Id,"Preview","Trades",()=>reopened.Load(first.Id,"customer-A"));
    var loaded=reopened.Load(first.Id,"customer-A");
    Check(loaded.Replay().Accounts.SequenceEqual(snapshot.Result.Accounts) && loaded.Replay().Details.SequenceEqual(snapshot.Result.Details),"sqlite exact decimal and calculation replay");
    Check(loaded.Overrides.Single().Value.Specified==155 && loaded.Openings.Length==2 && loaded.Preview.Trades.SequenceEqual(refTrades),"sqlite restore input and override");
    Reject(()=>reopened.Load(first.Id,"customer-B"),"sqlite customer isolation");
    Check(reopened.Load(second.Id,"customer-B").CustomerCode=="customer-B","sqlite second customer restore");
    Reject(()=>store.Save(snapshot with {Result=new ReferenceResult([],[])}),"sqlite inconsistent result rejected before write");
    Check(reopened.List().Count==3,"sqlite failed save does not add record");
    using(var db=new Microsoft.Data.Sqlite.SqliteConnection("Data Source="+storePath+";Pooling=False"))
    {
        db.Open();using var cmd=db.CreateCommand();cmd.CommandText="UPDATE work SET digest='invalid' WHERE id=$id";cmd.Parameters.AddWithValue("$id",first.Id.ToString("D"));cmd.ExecuteNonQuery();
    }
    Reject(()=>reopened.Load(first.Id,"customer-A"),"sqlite corrupted digest rejected");
    Check(reopened.Load(third.Id,"customer-A").Replay().Accounts.Count==2,"sqlite other history preserved");
}finally{if(Directory.Exists(storeDir))Directory.Delete(storeDir,true);}

var carryDir=Path.Combine(Path.GetTempPath(),"mmf-carry-"+Guid.NewGuid());
try
{
    var oldPreview=refPreview with {References=[Scope.Reconcile(refKey,refTrades,[refPoint with {Day=new DateOnly(2025,12,31)}])]};
    var oldSelection=Scope.Select(oldPreview,new(2025,1,6),new(2025,1,7),[refKey]);
    var oldSnapshot=WorkSnapshot.Capture("customer-A",oldPreview,oldSelection,refOpen,
        [new(new(2025,1,6),"USD",150,148,149),new(new(2025,1,7),"USD",152,150,151)],refOverrides);
    var nextTrades=new[]{new Trade(refKey.Name,"USD",Account.General,new(2026,1,5),Kind.Sell,10,10,1600,null,"next",1)};
    var nextPoint=new Checkpoint(refKey,new(2026,12,31),70,80,0,10);
    var nextPreview=new Preview(nextTrades,[]){References=[Scope.Reconcile(refKey,nextTrades,[nextPoint])]};
    var plan=AnnualContinuation.Prepare(oldSnapshot,nextPreview);
    Check(plan.Openings[new(refKey,Account.General)]==new Opening(60,60,9000) && plan.Openings[new(refKey,Account.Specific)]==new Opening(20,20,2800),"carry both account opening values");
    var carryStore=new WorkStore(Path.Combine(carryDir,"fixture.sqlite"));
    var parent=carryStore.Save(oldSnapshot);
    var child=WorkSnapshot.Capture("customer-A",nextPreview,plan.Selection,plan.Openings,[],new Dictionary<(string,int),FxOverride>()) with {PreviousWorkId=parent.Id};
    Check(child.Result.Accounts[0].Quantity==50 && child.Result.Accounts[0].YenCost==7500 && child.Result.Accounts[0].Gain==100,"carry exact next year gain");
    var savedChild=carryStore.Save(child);
    Check(carryStore.Load(savedChild.Id,"customer-A").PreviousWorkId==parent.Id && carryStore.List().Count==2,"carry lineage and original history");
    Reject(()=>AnnualContinuation.Prepare(oldSnapshot,oldPreview),"carry duplicate year rejected");
    Reject(()=>AnnualContinuation.Prepare(oldSnapshot,nextPreview with {References=[nextPreview.References[0] with {BeforeFirstTrade=81}]}),"carry quantity mismatch rejected");
    Reject(()=>AnnualContinuation.Prepare(oldSnapshot,nextPreview with {References=[nextPreview.References[0] with {LastCheckpoint=new DateOnly(2026,9,30)}]}),"carry partial year rejected");
    Reject(()=>carryStore.Save(child with {CustomerCode="customer-B"}),"carry different customer rejected");
    var altered=plan.Openings.ToDictionary(x=>x.Key,x=>x.Value);
    altered[new(refKey,Account.General)]=new(60,60,9100);
    var changed=WorkSnapshot.Capture("customer-A",nextPreview,plan.Selection,altered,[],new Dictionary<(string,int),FxOverride>()) with {PreviousWorkId=parent.Id};
    WorkStoreCaptureFixture.Parent(oldSnapshot,child,changed);
    Reject(()=>carryStore.Save(changed),"carry opening cost alteration rejected");
    Check(carryStore.List().Count==2,"carry failed save leaves history unchanged");
}finally{if(Directory.Exists(carryDir))Directory.Delete(carryDir,true);}
WorkStoreAnnualBoundTests.Run(Check);

var nativeStart=new DateOnly(2025,1,1);var nativeEnd=new DateOnly(2025,12,31);
var candidateSecurities=new NativeSecurity[]{new("X","Synthetic fund","X",2,0,6),new("Y","Synthetic transfer","Y",1,0,1)};
var candidateRows=new NativeTrade[]{
    new("X","Synthetic fund","一般口座","JPY",new(2025,1,6),new(2025,1,8),"自動買付",10,100,null,null,1000,"","","synthetic.pdf","1",6),
    new("X","Synthetic fund","一般口座","JPY",new(2025,2,3),new(2025,2,5),"自動解約",null,null,4,null,600,"","","synthetic.pdf","2",7),
    new("Y","Synthetic transfer","一般口座","JPY",null,new(2025,2,5),"お預り",1,null,null,null,null,"","","synthetic.pdf","2",8)
};
var candidateHoldings=new NativeHolding[]{new(nativeStart,"X","Synthetic fund",0,"","","","synthetic.pdf","1"),new(nativeEnd,"X","Synthetic fund",6,"","","","synthetic.pdf","3")};
var candidatePreview=new NativePreview(candidateSecurities,candidateRows,candidateHoldings){CheckComplete=true,Checks=[new(nativeEnd,"X",0,6,6,0,6,6),new(nativeEnd,"Y",0,1,1,0,1,1)]};
var assessment=NativeCalculation.Assess(candidatePreview);
Check(assessment[0].Eligible && !assessment[1].Eligible,"native candidate segregates whole unsupported security");
Reject(()=>NativeCalculation.Prepare(candidatePreview,["X","Y"],true),"native special security never partially converted");
Reject(()=>NativeCalculation.Prepare(candidatePreview,["X"],false),"native amount confirmation required");
var initialZeroStart=new DateOnly(2023,6,30);var initialZeroEnd=new DateOnly(2026,9,30);
var initialZeroNative=new NativePreview([new("Z","Synthetic holding","Z",0,100,100)],[],
    [new(initialZeroStart,"Z","Synthetic holding",100,"100","","","synthetic.pdf","1"),new(initialZeroEnd,"Z","Synthetic holding",100,"100","","","synthetic.pdf","2")])
    {CheckComplete=true,Checks=[new(initialZeroEnd,"Z",100,0,100,100,0,100)]};
var batchNative=initialZeroNative with {Securities=[..initialZeroNative.Securities,..initialZeroNative.Securities.Select(x=>x with {Code="Y"})],Holdings=[..initialZeroNative.Holdings,..initialZeroNative.Holdings.Select(x=>x with {Code="Y"})],Checks=[..initialZeroNative.Checks,..initialZeroNative.Checks.Select(x=>x with {Code="Y"})]};
var batchHolding=NativeCalculation.PrepareHoldings(batchNative,["Z","Y"],"JPY",true);
NativeCalculation.Verify(batchHolding);
var batchRange=Scope.DateRange(batchHolding);
Check(Scope.Requirements(batchHolding,Scope.Select(batchHolding,batchRange.Start,batchRange.End,Scope.Keys(batchHolding))).Count==4,"batch holding two securities four account requirements");
Reject(()=>NativeCalculation.PrepareHoldings(batchNative,["Z","Z"],"JPY",true),"batch duplicate rejected");
Reject(()=>NativeCalculation.PrepareHoldings(batchNative,["Z","missing"],"JPY",true),"batch missing rejected");
Reject(()=>NativeCalculation.PrepareHoldings(batchNative,["Z","Y"],"JPY",false),"batch confirmation required");
var initialHoldingPreview=NativeCalculation.PrepareHolding(initialZeroNative,"Z","JPY",true);
var initialHoldingKey=Scope.Keys(initialHoldingPreview).Single();
var initialHoldingSelection=Scope.Select(initialHoldingPreview,initialZeroStart.AddDays(1),initialZeroEnd,[initialHoldingKey]);
var initialHoldingOpenings=new Dictionary<AccountKey,Opening>{{new(initialHoldingKey,Account.General),new(40,8000,8000)},{new(initialHoldingKey,Account.Specific),new(60,9000,9000)}};
var initialHoldingSnapshot=WorkSnapshot.Capture("synthetic-holding",initialHoldingPreview,initialHoldingSelection,initialHoldingOpenings,[],new Dictionary<(string,int),FxOverride>())
    .WithBasis(new(initialHoldingKey,Account.General),new(BasisProfile.GeneralShares,1,0),true);
Check(initialHoldingSnapshot.Replay().Details.Count==0&&initialHoldingSnapshot.Result.Accounts[0].Quantity==40&&initialHoldingSnapshot.BasisComparisons.Single().ClosingUnit==200&&WorkStore.VerifyMemoryRoundTrip(initialHoldingSnapshot),"initial zero-trade holding preserves general basis through SQLite");
Reject(()=>NativeCalculation.PrepareHolding(initialZeroNative,"Z","JPY",false),"initial zero-trade currency confirmation required");
Reject(()=>NativeCalculation.PrepareHolding(initialZeroNative,"Z","USD",true),"initial zero-trade unsupported currency rejected");
Reject(()=>NativeCalculation.PrepareHolding(initialZeroNative with {Holdings=[initialZeroNative.Holdings[0]]},"Z","JPY",true),"initial zero-trade boundary missing rejected");
Reject(()=>NativeCalculation.PrepareHolding(initialZeroNative with {Checks=[]},"Z","JPY",true),"initial zero-trade missing checkpoint rejected");
Reject(()=>Scope.Select(initialHoldingPreview,initialZeroStart.AddDays(2),initialZeroEnd,[initialHoldingKey]),"initial zero-trade period cannot be projected");
Reject(()=>NativeCalculation.Verify(initialHoldingPreview with {NativeEvidence=initialHoldingPreview.NativeEvidence! with {StandaloneNoTrade=false}}),"initial zero-trade replay rejects modified mode");
var candidate=NativeCalculation.Prepare(candidatePreview,["X"],true);
var midOrdinary=new DateOnly(2025,1,31);
var midHold=candidateHoldings[0] with {Date=midOrdinary,Quantity=10};
var midGood=candidatePreview with {Holdings=[..candidateHoldings,midHold],Checks=[
    new(midOrdinary,"X",0,10,10,0,10,10),new(nativeEnd,"X",10,-4,6,10,-4,6),candidatePreview.Checks[1]]};
var midPreview=NativeCalculation.Prepare(midGood,["X"],true);
NativeCalculation.Verify(midPreview);
NativeCalculation.Verify(initialHoldingPreview);
var midWrong=midGood with {Holdings=[..candidateHoldings,midHold with {Quantity=11}]};
var ambiguousRow=midGood with {Rows=[candidateRows[0],candidateRows[1],candidateRows[2] with {Row=candidateRows[0].Row}]};
foreach(var bad in new[]{midWrong,ambiguousRow,midGood with {Checks=[midGood.Checks[1],midGood.Checks[2]]},
    midGood with {Checks=[..midGood.Checks,midGood.Checks[0]]},
    midGood with {Checks=[midGood.Checks[0] with {Code="Y"},midGood.Checks[1],midGood.Checks[2]]}})
{
    Check(!NativeCalculation.Assess(bad).Single(x=>x.Code=="X").Eligible,"ordinary invalid chain not offered");
    Reject(()=>NativeCalculation.Prepare(bad,["X"],true),"ordinary selected custody chain must match");
    Reject(()=>NativeCalculation.Verify(midPreview with {NativeEvidence=midPreview.NativeEvidence! with {Source=bad}}),"ordinary replay refuses altered raw chain");
}

var candidateKey=new SecurityKey("Synthetic fund [X]","JPY");
var candidateSelection=Scope.Select(candidate,new(2025,1,6),new(2025,2,3),[candidateKey]);
var candidateOpening=new Dictionary<AccountKey,Opening>{{new(candidateKey,Account.General),new(0,0,0)},{new(candidateKey,Account.Specific),new(0,0,0)}};
var candidateResult=ReferenceCalculation.Run(candidate,candidateSelection,candidateOpening,new FxTable([]),new Dictionary<(string,int),FxOverride>());
Check(candidate.IsNativeSubset && candidateResult.Accounts[0].Quantity==6 && candidateResult.Accounts[0].YenCost==600 && candidateResult.Accounts[0].Gain==200,"native JPY reference calculation");
Reject(()=>NativeCalculation.Prepare(candidatePreview with {CheckComplete=false},["X"],true),"native unreconciled rejected");
Reject(()=>NativeCalculation.Prepare(candidatePreview with {Rows=[candidateRows[0] with {Account="NISA（成長）"},candidateRows[1],candidateRows[2]]},["X"],true),"native NISA security rejected");
Reject(()=>NativeCalculation.Prepare(candidatePreview with {Rows=[candidateRows[0] with {Note="移管"},candidateRows[1],candidateRows[2]]},["X"],true),"native transfer note rejected");
Reject(()=>NativeCalculation.Prepare(candidatePreview with {Rows=[candidateRows[0] with {ForeignAmount=999},candidateRows[1],candidateRows[2]]},["X"],true),"native conflicting JPY amount rejected");

candidateOpening[new(candidateKey,Account.General)]=new(0,0,0);
Reject(()=>Scope.ValidateOpenings([new OpeningRequirement(new(candidateKey,Account.General),null,0)],new Dictionary<AccountKey,Opening>{{new(candidateKey,Account.General),new(1,100,101)}}),"JPY opening currency cost mismatch rejected");

var eventKey=new SecurityKey("Synthetic corporate action","JPY");
var evDay=new DateOnly(2025,6,1);
var g0=new Opening(20,2000,2000);var s0=new Opening(100,12000,12000);
var move=new TransferEvent(evDay,1,"confirmed transfer basis",Account.Specific,Account.General,40,4800,4800,"out line","in line");
var moveResult=SpecialCalculation.Run(eventKey,g0,s0,[move]);
Check(moveResult.General==new Opening(60,6800,6800) && moveResult.Specific==new Opening(60,7200,7200) &&
    moveResult.Details[0].SaleCost==null && moveResult.Details[0].Gain==null,"special transfer no realization and basis conserved");
var splitEvent=new SplitEvent(evDay.AddDays(1),1,"split evidence",2,1,120,120);
var redeem=new RedemptionEvent(evDay.AddDays(2),1,"confirmed redemption proceeds",Account.General,120,8000,8000);
var mixed=SpecialCalculation.Run(eventKey,g0,s0,[move,splitEvent,redeem]);
Check(mixed.Details[1].General==new Opening(120,6800,6800) && mixed.Details[1].Specific==new Opening(120,7200,7200),"special split retains both costs");
Check(mixed.General==new Opening(0,0,0) && mixed.Details[2].SaleCost==6800 && mixed.Details[2].Gain==1200,"special redemption full liquidation");
var completeMove=move with {Quantity=100,ForeignCost=12000,YenCost=12000};
Check(SpecialCalculation.Run(eventKey,g0,s0,[completeMove]).Specific==new Opening(0,0,0),"special full transfer clears source");
Reject(()=>SpecialCalculation.Run(eventKey,g0,s0,[move with {Quantity=101}]),"special excessive quantity rejected");
Reject(()=>SpecialCalculation.Run(eventKey,g0,s0,[move with {ForeignCost=0,YenCost=0}]),"special unknown transfer basis rejected");
Reject(()=>SpecialCalculation.Run(eventKey,g0,s0,[completeMove with {ForeignCost=11999,YenCost=11999}]),"special full transfer residual cost rejected");
Reject(()=>SpecialCalculation.Run(eventKey,g0,s0,[move with {To=Account.Specific}]),"special same account rejected");
Reject(()=>SpecialCalculation.Run(eventKey,g0,s0,[move with {InEvidence="out line"}]),"special duplicate leg evidence rejected");
Reject(()=>SpecialCalculation.Run(eventKey,g0,s0,[move,move with {Sequence=2,Evidence="another"}]),"special duplicate source rejected");
Reject(()=>SpecialCalculation.Run(eventKey,g0,s0,[move,splitEvent with {SpecificAfter=119}]),"special inconsistent split rejected");
Reject(()=>SpecialCalculation.Run(eventKey,g0,s0,[splitEvent,move]),"special chronology rejected");
Reject(()=>SpecialCalculation.Run(eventKey,g0,s0,[redeem with {Quantity=21}]),"special redemption oversell rejected");
Reject(()=>SpecialCalculation.Run(eventKey,g0,s0,[redeem with {Quantity=20,YenProceeds=0}]),"special unknown redemption proceeds rejected");
var foreignKey=new SecurityKey("Synthetic MMF","USD");
var foreignTransfer=move with {ForeignCost=40,YenCost=6100};
var foreignMoved=SpecialCalculation.Run(foreignKey,new(20,20,3000),new(100,100,15000),[foreignTransfer]);
Check(foreignMoved.General==new Opening(60,60,9100) && foreignMoved.Specific==new Opening(60,60,8900),"special independently confirmed foreign and yen basis");
var ordinary=new OrdinaryEvent(evDay,1,"ordinary evidence",new Trade(eventKey.Name,"JPY",Account.Specific,evDay,Kind.Buy,10,1300,1300,null,"synthetic",1));
var chronological=SpecialCalculation.Run(eventKey,g0,s0,[ordinary,move with {Sequence=2}]);
Check(chronological.Specific==new Opening(70,8500,8500),"special ordinary and transfer sequence");

var transferDate=new DateOnly(2025,7,1);
var outLeg=new NativeTrade("X","Synthetic fund","特定口座","JPY",null,transferDate,"お引出し",null,null,40,null,null,"","","synthetic.pdf","1",100);
var inLeg=new NativeTrade("X","Synthetic fund","一般口座","JPY",null,transferDate,"お預り",40,null,null,null,null,"","","synthetic.pdf","2",101);
var transferFixture=candidatePreview with {Rows=[outLeg,inLeg]};
var splitSource=transferFixture with {Securities=[new("X","Synthetic fund","X",2,120,240)],Holdings=[new(transferDate.AddDays(-1),"X","Synthetic fund",120,"120","","","",""),new(transferDate.AddDays(1),"X","Synthetic fund",240,"240","","","","")],Rows=[outLeg with {Kind="お預り",Buy=100,Sell=null,Note="株式分割追加発行"},inLeg with {Buy=20,Note="株式分割追加発行"}]};
var sourceSplit=CorporateActionReview.Confirm(splitSource,"X",transferDate,[100,101],g0,s0,2,1,40,200,"synthetic ratio notice",true);
var sourceSplitResult=SpecialCalculation.Run(new("Synthetic fund","JPY"),g0,s0,[sourceSplit]);
Check(sourceSplitResult.General==new Opening(40,2000,2000)&&sourceSplitResult.Specific==new Opening(200,12000,12000)&&sourceSplitResult.Details[0].Gain==null&&sourceSplit.Evidence.Contains("row 101"),"original linked stock split preserves account costs and provenance");
Reject(()=>CorporateActionReview.Confirm(splitSource,"X",transferDate,[100],g0,s0,2,1,40,200,"synthetic ratio notice",true),"corporate action missing source row rejected");
Reject(()=>CorporateActionReview.Confirm(splitSource,"X",transferDate,[100,101],g0,s0,3,1,40,200,"synthetic ratio notice",true),"corporate action wrong ratio rejected");
Reject(()=>CorporateActionReview.Confirm(splitSource,"X",transferDate,[100,101],g0,s0,2,1,41,199,"synthetic ratio notice",true),"corporate action account allocation mismatch rejected");
Reject(()=>CorporateActionReview.Confirm(splitSource,"X",transferDate,[100,101],g0,s0,2,1,40,200,"",true),"corporate action ratio evidence required");
var consolidationSource=splitSource with {Securities=[new("X","Synthetic fund","X",2,120,60)],Rows=[outLeg with {Sell=50,Note="株式併合"},inLeg with {Kind="お引出し",Buy=null,Sell=10,Note="株式併合"}]};
var sourceConsolidation=CorporateActionReview.Confirm(consolidationSource,"X",transferDate,[100,101],g0,s0,1,2,10,50,"synthetic consolidation notice",true);
Check(SpecialCalculation.Run(new("Synthetic fund","JPY"),g0,s0,[sourceConsolidation]).General==new Opening(10,2000,2000),"original linked consolidation preserves cost");
Reject(()=>CorporateActionReview.Confirm(splitSource with {Rows=[splitSource.Rows[0] with {YenAmount=1},splitSource.Rows[1]]},"X",transferDate,[100,101],g0,s0,2,1,40,200,"synthetic ratio notice",true),"corporate action cash settlement blocked");
var actionBasis=new CorporateActionBasis(transferDate,[100,101],2,1,40,200,"synthetic ratio notice");
var historyStart=transferDate.AddDays(-3);var historyEnd=transferDate.AddDays(3);
var historySplit=splitSource with {
    Securities=[new("X","Synthetic fund","X",4,120,250)],
    Holdings=[new(historyStart,"X","Synthetic fund",120,"120","","","",""),new(historyEnd,"X","Synthetic fund",250,"250","","","","")],
    Checks=[new(historyEnd,"X",120,130,250,120,130,250)],
    Rows=[outLeg with {Row=99,Account="一般口座",Kind="買",Buy=10,Sell=null,YenAmount=1000,TradeDate=transferDate.AddDays(-2),SettlementDate=transferDate.AddDays(-1)},
        splitSource.Rows[0],splitSource.Rows[1] with {Buy=30},
        inLeg with {Row=102,Kind="売",Buy=null,Sell=10,YenAmount=700,TradeDate=transferDate.AddDays(1),SettlementDate=transferDate.AddDays(2)}]};
var historyBasis=actionBasis with {GeneralAfter=60};
var combinedSplit=InternalHistory.RunWithFx(historySplit,"X",g0,s0,[],true,new FxTable([]),confirmedCorporateActions:[historyBasis]).History.Result;
Check(combinedSplit.Details.Count==3&&combinedSplit.Details[1].Event is SplitEvent&&combinedSplit.Details[1].General==new Opening(60,3000,3000)&&combinedSplit.General==new Opening(50,2500,2500)&&combinedSplit.Specific==new Opening(200,12000,12000)&&combinedSplit.Details[2].SaleCost==500&&combinedSplit.Details[2].Gain==200,"corporate history buy split sell preserves basis and sale gain");
Reject(()=>InternalHistory.RunWithFx(historySplit,"X",g0,s0,[],true,new FxTable([])),"corporate history cannot skip split");
Reject(()=>InternalHistory.RunWithFx(historySplit,"X",g0,s0,[],true,new FxTable([]),confirmedCorporateActions:[historyBasis with {GeneralAfter=40}]),"corporate history uses actual preceding balance");
Reject(()=>InternalHistory.RunWithFx(historySplit,"X",g0,s0,[],true,new FxTable([]),confirmedCorporateActions:[historyBasis,historyBasis]),"corporate history rejects duplicate event");
Reject(()=>InternalHistory.RunWithFx(historySplit with {Checks=[new(historyEnd,"X",120,129,249,120,129,249)]},"X",g0,s0,[],true,new FxTable([]),confirmedCorporateActions:[historyBasis]),"corporate history independently checks raw checkpoint delta");
// Verify against the same complete history that otherwise replays successfully.
var wrongDirection=historySplit with {Rows=historySplit.Rows.Select(t=>t.Row is 100 or 101
    ? t with {Note="株式併合"} : t).ToArray()};
Reject(()=>InternalHistory.RunWithFx(wrongDirection,"X",g0,s0,[],true,new FxTable([]),confirmedCorporateActions:[historyBasis]),"corporate source consolidation contradicts increasing ratio");
var conflictingLeg=historySplit with {Rows=historySplit.Rows.Select(t=>t.Row==101
    ? t with {Note="",OriginalAmount="株式併合"} : t).ToArray()};
Reject(()=>InternalHistory.RunWithFx(conflictingLeg,"X",g0,s0,[],true,new FxTable([]),confirmedCorporateActions:[historyBasis]),"corporate conflicting direction across source legs");
var conflictingFields=splitSource with {Rows=splitSource.Rows.Select(t=>t.Row==101
    ? t with {OriginalAmount="株式併合"} : t).ToArray()};
Reject(()=>CorporateActionReview.Confirm(conflictingFields,"X",transferDate,[100,101],g0,s0,2,1,40,200,"synthetic ratio notice",true),"corporate contradictory note and amount direction");
var falseSplit=consolidationSource with {Rows=consolidationSource.Rows.Select(t=>t with {Note="株式分割"}).ToArray()};
Reject(()=>CorporateActionReview.Confirm(falseSplit,"X",transferDate,[100,101],g0,s0,1,2,10,50,"synthetic ratio notice",true),"corporate split contradicts decreasing ratio");
var amountOnlySplit=splitSource with {Rows=splitSource.Rows.Select(t=>t with {OriginalAmount="株式分割",Note=""}).ToArray()};
Check(CorporateActionReview.Confirm(amountOnlySplit,"X",transferDate,[100,101],g0,s0,2,1,40,200,"synthetic ratio notice",true).GeneralAfter==40,"corporate consistent amount-column mark remains supported");
var splitSnapshot=InternalSnapshot.Capture("synthetic-corporate",historySplit,"X",g0,s0,[],[],true,corporateActions:[historyBasis]);
Check(splitSnapshot.Version==6&&splitSnapshot.Replay().History.Result.General==new Opening(50,2500,2500),"corporate snapshot replays confirmed ratio");
var splitCompared=splitSnapshot.WithGeneralComparison(new BasisRule(BasisProfile.GeneralShares,1,0));
Check(splitCompared.Version==7&&splitCompared.GeneralComparison!.ClosingUnit==50&&splitCompared.GeneralComparison.YenCost==2500&&splitCompared.GeneralComparison.Rows[1].YenCost==3000&&splitCompared.GeneralComparison.Rows[2].Gain==200,"corporate general comparison preserves distinct rounded cost");
Reject(()=>(splitSnapshot with {CorporateActions=[]}).Replay(),"corporate snapshot missing confirmation rejected");
Reject(()=>(splitSnapshot with {Version=5}).Replay(),"corporate snapshot legacy version rejected");
Reject(()=>(splitSnapshot with {CorporateActions=[historyBasis with {Numerator=3}]}).Replay(),"corporate snapshot modified ratio rejected");
Check(ReferenceReports.BuildInternal(splitCompared).Pages.SelectMany(p=>p.Rows).SelectMany(r=>r).Any(v=>v.Contains("株式分割")),"corporate report retains event label");
var reviewed=TransferReviewService.Assess(transferFixture);
Check(reviewed.Pairs.Count==1 && reviewed.Legs.All(x=>x.Status=="候補あり・未確定"),"transfer unique candidate remains unconfirmed");
var corporateFixture=transferFixture with {Rows=[outLeg with {Note="合成 株式併合"},inLeg with {OriginalAmount="合成 株式分割追加発行"}]};
var corporateReview=TransferReviewService.Assess(corporateFixture);
Check(corporateReview.Pairs.Count==0&&corporateReview.Groups.Count==0&&corporateReview.Legs.Count==2&&corporateReview.Legs.All(x=>x.Status=="分割・併合の数量異動・移管対象外"&&!TransferReviewService.ExternalEligible(x)),"corporate action legs retained but excluded from transfer candidates");
Reject(()=>TransferReviewService.ConfirmExternal(corporateFixture with {Rows=[corporateFixture.Rows[1]]},101,transferDate,101,4800,4800,"basis","counterparty",true),"corporate action cannot be confirmed external");
Reject(()=>TransferReviewService.ConfirmGroup(corporateFixture,[100],[101],transferDate,4800,4800,"basis",true),"corporate action cannot be manually grouped as transfer");
Reject(()=>TransferReviewService.Confirm(corporateFixture,100,101,transferDate,1,4800,4800,"basis",true),"corporate action cannot be confirmed internal");
var splitIn=transferFixture with {Rows=[outLeg,inLeg with {Buy=15},inLeg with {Row=102,Buy=25}]};
var splitReview=TransferReviewService.Assess(splitIn);
Check(splitReview.Pairs.Count==0&&splitReview.Groups.Count==1&&splitReview.Groups[0].Quantity==40&&splitReview.Groups[0].OutRows=="100"&&splitReview.Groups[0].InRows=="101, 102","transfer one to many exact quantity");
Check(splitReview.Legs.All(x=>x.Status=="複数明細・要確認"),"transfer split never auto confirmed");
var splitOut=TransferReviewService.Assess(transferFixture with {Rows=[outLeg with {Sell=15},outLeg with {Row=102,Sell=25},inLeg]});
Check(splitOut.Groups.Count==1&&splitOut.Groups[0].OutRows=="100, 102"&&splitOut.Groups[0].InRows=="101","transfer many to one exact quantity");
var competing=TransferReviewService.Assess(transferFixture with {Rows=[outLeg,inLeg,inLeg with {Row=102,Buy=15},inLeg with {Row=103,Buy=25}]});
Check(competing.Pairs.Count==0&&competing.Groups.Count==2&&competing.Legs.All(x=>x.Status=="複数明細・要確認"),"transfer exact pair with competing split blocked");
Check(TransferReviewService.Assess(splitIn with {Rows=[outLeg,inLeg with {Buy=15},inLeg with {Row=102,Buy=25,SettlementDate=transferDate.AddDays(1)}]}).Groups.Count==0,"transfer split different dates not guessed");
Check(TransferReviewService.Assess(splitIn with {Rows=[outLeg,inLeg with {Buy=15},inLeg with {Row=102,Buy=25,Account="特定口座"}]}).Groups.Count==0,"transfer split same account excluded");
Check(TransferReviewService.Assess(splitIn with {Rows=[outLeg,inLeg with {Buy=15},inLeg with {Row=102,Buy=25,Currency="USD"}]}).Groups.Count==0,"transfer split different currencies excluded");
Check(TransferReviewService.Assess(splitIn with {Rows=[outLeg,inLeg with {Buy=15},inLeg with {Row=102,Buy=25,YenAmount=3000}]}).Groups.Count==0,"transfer split amount-bearing leg excluded");
var limitedReview=TransferReviewService.Assess(transferFixture with {Rows=new[]{outLeg}.Concat(Enumerable.Range(101,13).Select(row=>inLeg with {Row=row,Buy=1})).ToArray()});
Check(limitedReview.GroupSearchLimited&&limitedReview.Pairs.Count==0&&limitedReview.Legs.All(x=>x.Status=="候補探索上限・要確認"),"transfer search cap never silently confirms");
Reject(()=>TransferReviewService.ConfirmExternal(splitIn,100,transferDate,1,4800,4800,"basis","counterparty",true),"transfer split blocks external assumption");

Check(TransferReviewService.Assess(transferFixture with {Rows=[outLeg,inLeg with {Account="特定口座"}]}).Pairs.Count==0,"transfer same account not paired");
Check(TransferReviewService.Assess(transferFixture with {Rows=[outLeg,inLeg with {SettlementDate=transferDate.AddDays(1)}]}).Pairs.Count==0,"transfer different date not paired");
Check(TransferReviewService.Assess(transferFixture with {Rows=[outLeg,inLeg with {Buy=41}]}).Pairs.Count==0,"transfer quantity mismatch not paired");
Check(TransferReviewService.Assess(transferFixture with {Rows=[outLeg,inLeg,inLeg with {Row=102}]}).Pairs.Count==0,"transfer ambiguous multiple legs not paired");
Check(TransferReviewService.Assess(transferFixture with {Rows=[outLeg,inLeg with {YenAmount=4800}]}).Pairs.Count==0,"transfer amount-bearing leg not paired");
Check(TransferReviewService.Assess(transferFixture with {Rows=[outLeg,inLeg with {Row=100}]}).Pairs.Count==0,"transfer duplicate row blocked");
Reject(()=>TransferReviewService.Confirm(transferFixture,100,101,transferDate,1,4800,4800,"basis document",false),"transfer confirmation required");
Reject(()=>TransferReviewService.Confirm(transferFixture,100,101,transferDate,1,0,0,"basis document",true),"transfer unknown cost rejected");
Reject(()=>TransferReviewService.Confirm(transferFixture,100,101,transferDate.AddDays(1),1,4800,4800,"basis document",true),"transfer mismatched date rejected");
Reject(()=>TransferReviewService.Confirm(transferFixture with {CheckComplete=false},100,101,transferDate,1,4800,4800,"basis document",true),"transfer reconciliation required");
var confirmedTransfer=TransferReviewService.Confirm(transferFixture,100,101,transferDate,1,4800,4800,"basis document",true);
var confirmedResult=SpecialCalculation.Run(eventKey,g0,s0,[confirmedTransfer]);
Check(confirmedResult.General==new Opening(60,6800,6800) && confirmedResult.Specific==new Opening(60,7200,7200) &&
    confirmedResult.Details[0].Gain==null,"transfer confirmed candidate connects to special calculation");


ManualForeignProofTests.Run(Check,Reject);
ScopePeriodCoverageFixture.Run(Check,Reject);
ManualFxReferenceReplayTests.Run(Check,Reject);
CustomerUnitReportFixture.Run(Check,Reject);

// Account snapshot deltas never become confirmed transfers or tax basis.
var bal0=new DateOnly(2025,1,31);var bal1=new DateOnly(2025,2,28);
NativeTrade BalanceBuy(decimal units)=>new("SYN","Synthetic fund","特定口座","JPY",bal0.AddDays(4),bal0.AddDays(6),"買付",
    units,null,null,null,500m,"","","synthetic-trades","1",9);
NativePreview BalanceFixture(decimal opening,decimal closing,params NativeTrade[] tx)=>
    new([new("SYN","Synthetic fund","SYN",tx.Length,opening,closing)],tx,
        [new(bal0,"SYN","Synthetic fund",opening,"","","","synthetic-holdings","1"),
         new(bal1,"SYN","Synthetic fund",closing,"","","","synthetic-holdings","2")])
    {CheckComplete=true,Checks=[new(bal1,"SYN",opening,closing-opening,closing,opening,closing-opening,closing)]};
var bStart=new AccountCut(bal0,0m,100m,"synthetic A: general+specific");
var bEnd=new AccountCut(bal1,100m,50m,"synthetic B: general+specific");
var bPreview=BalanceFixture(100,150,BalanceBuy(50));
var movement=TransferBalanceEvidence.Assess(bPreview,"SYN",bStart,bEnd,true);
Check(movement.From==Account.Specific&&movement.To==Account.General&&movement.NetQuantity==100m&&
    movement.After==bal0&&movement.Through==bal1&&movement.Summary.Contains("未確定"),"candidate window nets post-return specific repurchase without guessing a transfer day or basis");
var neutral=TransferBalanceEvidence.Assess(bPreview,"SYN",bStart,bEnd with {General=0m,Specific=150m},true);
Check(neutral.From==null&&neutral.To==null&&neutral.NetQuantity==0m&&neutral.Summary.Contains("判断できません"),"zero net residual cannot rule out offsetting moves");
var reverse=TransferBalanceEvidence.Assess(BalanceFixture(100,100),"SYN",bStart with {General=75,Specific=25},bEnd with {General=60,Specific=40},true);
Check(reverse.From==Account.General&&reverse.To==Account.Specific&&reverse.NetQuantity==15m,"reverse balances show a review-only net residual");
var fraction=TransferBalanceEvidence.Assess(BalanceFixture(100,100),"SYN",bStart,bEnd with {General=0.000000000001m,Specific=99.999999999999m},true);
Check(fraction.NetQuantity==0.000000000001m,"preserve fractional residual");
Reject(()=>TransferBalanceEvidence.Assess(bPreview,"SYN",bStart,bEnd,false),"snapshot verification required");
Reject(()=>TransferBalanceEvidence.Assess(bPreview,"SYN",bStart,bEnd with {Evidence=""},true),"snapshot source required");
Reject(()=>TransferBalanceEvidence.Assess(bPreview,"SYN",bStart,bEnd with {Evidence=bStart.Evidence},true),"separate dated source locators required");
Reject(()=>TransferBalanceEvidence.Assess(bPreview,"SYN",bStart,bEnd with {General=99m},true),"account-specific sum differs from statement");
Reject(()=>TransferBalanceEvidence.Assess(bPreview,"SYN",bStart,bEnd with {General=-1m,Specific=151m},true),"negative account quantity blocked");
Reject(()=>TransferBalanceEvidence.Assess(bPreview,"SYN",bStart,bEnd with {Date=bal0},true),"single date does not establish a window");
Reject(()=>TransferBalanceEvidence.Assess(bPreview with {Checks=[]},"SYN",bStart,bEnd,true),"missing native check cannot establish a window");
Reject(()=>TransferBalanceEvidence.Assess(bPreview with {Holdings=[bPreview.Holdings[1]]},"SYN",bStart,bEnd,true),"absent opening holding is not assumed zero");
Reject(()=>TransferBalanceEvidence.Assess(bPreview with {Checks=[new(bal1,"SYN",100m,50m,150m,100m,49m,150m)]},"SYN",bStart,bEnd,true),"failed reconciliation blocks candidate");
Reject(()=>TransferBalanceEvidence.Assess(bPreview with {Holdings=[..bPreview.Holdings,bPreview.Holdings[0] with {Date=bal0.AddDays(1)}]},"SYN",bStart,bEnd,true),"intervening cutoff cannot be silently skipped");
Reject(()=>TransferBalanceEvidence.Assess(bPreview with {Rows=[bPreview.Rows[0] with {TradeDate=bal0}]},"SYN",bStart,bEnd,true),"trade date on prior cutoff but later settlement blocks candidate");
foreach(var kind in new[]{"お預り","お引出し","株式分割","株式併合","未確認"})
    Reject(()=>TransferBalanceEvidence.Assess(bPreview with {Rows=[bPreview.Rows[0] with {Kind=kind}]},"SYN",bStart,bEnd,true),"nonordinary event not netted: "+kind);
foreach(var note in new[]{"株式分割","株式併合","外部移管","振替","交換","資本払戻","元本払戻","お預り","お引出し"})
    Reject(()=>TransferBalanceEvidence.Assess(bPreview with {Rows=[bPreview.Rows[0] with {OriginalAmount=note}]},"SYN",bStart,bEnd,true),"special source marker not netted: "+note);
Reject(()=>TransferBalanceEvidence.Assess(bPreview with {Holdings=[bPreview.Holdings[0],bPreview.Holdings[1] with {OriginalQuantity="50 株式分割後"}]},"SYN",bStart,bEnd,true),"quantity field of statement marks corporate action");
Reject(()=>TransferBalanceEvidence.Assess(bPreview with {Holdings=[bPreview.Holdings[0] with {Note="現物入庫"},bPreview.Holdings[1]]},"SYN",bStart,bEnd,true),"statement note marks external movement");
var reinvested=bPreview with {Rows=[bPreview.Rows[0] with {Kind="再投資",OriginalAmount="利金・分配金等からの振替"}]};
Check(TransferBalanceEvidence.Assess(reinvested,"SYN",bStart,bEnd,true).NetQuantity==100m,"ordinary source-linked reinvestment remains a purchase");
Reject(()=>TransferBalanceEvidence.Assess(bPreview with {Rows=[bPreview.Rows[0] with {Kind="再投資",OriginalAmount="利金・分配金等からの振替・資本払戻"}]},"SYN",bStart,bEnd,true),"reinvestment exception cannot mask a second special marker");
Reject(()=>TransferBalanceEvidence.Assess(bPreview with {Rows=[bPreview.Rows[0] with {YenAmount=null}]},"SYN",bStart,bEnd,true),"unproven repurchase not netted");
Reject(()=>TransferBalanceEvidence.Assess(bPreview with {Rows=[bPreview.Rows[0] with {Row=0}]},"SYN",bStart,bEnd,true),"unlinked repurchase not netted");
Reject(()=>TransferReviewService.Confirm(transferFixture with {Rows=[outLeg with {TradeDate=transferDate.AddDays(-1)},inLeg]},100,101,transferDate,1,4800,4800,"basis dated",true),"single-pair import rejects conflicting debit effective date");
Reject(()=>TransferReviewService.Confirm(transferFixture with {Rows=[outLeg,inLeg with {TradeDate=transferDate.AddDays(1)}]},100,101,transferDate,1,4800,4800,"basis dated",true),"single-pair import rejects conflicting credit effective date");


{
// Missing-ledger-leg draft: never synthesize Original row IDs or enter the calculation/filing pipeline.
var unrecordedLegDate=bal0.AddDays(2);
var unrecordedLegEvidence=new ManualTransferEvidence(bStart,bEnd,
    new("synthetic:out p1","owner-S","SYN","JPY",Account.Specific,unrecordedLegDate,100,0,12000,0),
    new("synthetic:in p2","owner-S","SYN","JPY",Account.General,unrecordedLegDate,0,100,0,12000),
    new("synthetic:basis p3","owner-S","SYN","JPY",Account.Specific,Account.General,unrecordedLegDate,100,12000));
var unrecordedLegDraftBook=new ManualTransferDraftBook(bPreview,"SYN");
Check(unrecordedLegDraftBook.Register(unrecordedLegEvidence,true,true)==ManualDraftResult.RegisteredForReviewOnly&&unrecordedLegDraftBook.Count==1,
    "document-backed manual draft separated from same-account repurchase; no native leg generated");
Check(unrecordedLegDraftBook.Register(unrecordedLegEvidence,true,true)==ManualDraftResult.AlreadyRecordedForReviewOnly&&unrecordedLegDraftBook.Count==1,
    "replay of identical draft is idempotent in one dialog");
Reject(()=>unrecordedLegDraftBook.Register(unrecordedLegEvidence with {Basis=unrecordedLegEvidence.Basis with {Source="synthetic alternative"}},true,true),"same period conflicting draft not overwritten");
Check(unrecordedLegDraftBook.Count==1,"conflicting registration leaves draft count unchanged");
var draftUiNeutral=unrecordedLegDraftBook.InspectEntry(bStart,bEnd with {General=0m,Specific=150m},true);
Check(draftUiNeutral.Review.NetQuantity==0&&draftUiNeutral.HoldReason!=null,"no-positive residual must not open the long manual input form");
var draftUiValid=unrecordedLegDraftBook.InspectEntry(bStart,bEnd,true);
Check(draftUiValid.HoldReason==null&&draftUiValid.Review==movement&&unrecordedLegDraftBook.Count==1,"valid review preview neither inserts nor removes");
foreach(var draftUiInvalidChar in new[]{(char)0xD800,(char)0xDC00})
{
    var draftUiBadCut=bEnd with {Evidence="synthetic page "+draftUiInvalidChar};
    Check(unrecordedLegDraftBook.InspectEntry(bStart,draftUiBadCut,true).HoldReason!=null&&unrecordedLegDraftBook.Count==1,
        "unpaired UTF-16 source locator must HOLD before opening the manual form and leave the book unchanged");
}
Check(unrecordedLegDraftBook.InspectEntry(bStart,bEnd with {Evidence="synthetic page "+char.ConvertFromUtf32(0x20BB7)},true).HoldReason==null,
    "a valid supplementary character in a distinct source locator is not rejected");
Check(unrecordedLegDraftBook.InspectEntry(bStart with {Evidence="ＳＹＮ"},bEnd with {Evidence="syn"},true).HoldReason!=null,
    "case and compatibility-equivalent source locators stay HOLD");
var draftUiFxLedger=bPreview with {Rows=[bPreview.Rows[0] with {Currency="USD",ForeignAmount=500m}]};
var draftUiFxBook=new ManualTransferDraftBook(draftUiFxLedger,"SYN");
Check(draftUiFxBook.CurrencyEntryHoldReason?.Contains("JPY")==true&&draftUiFxBook.Count==0,
    "known non-JPY security blocked before collecting any fields or opening form");
Check(new ManualTransferDraftBook(bPreview with {Rows=[..bPreview.Rows,bPreview.Rows[0] with {Code="OTHER",Currency="USD"}]},"SYN").CurrencyEntryHoldReason==null,
    "foreign currency for another security must not block this JPY security");
var draftUiRows=unrecordedLegDraftBook.ReviewRows();
Check(draftUiRows is [{Start:var draftUiStart,End:var draftUiEnd,Date:var draftUiDay,From:"特定口座",To:"一般口座",Quantity:100m,Yen:12000m}]&&
    draftUiStart==bal0&&draftUiEnd==bal1&&draftUiDay==unrecordedLegDate,"registered review row preserves interval, actual day, direction and exact observed values");
draftUiRows[0]=draftUiRows[0] with {Yen=1m};Check(unrecordedLegDraftBook.ReviewRows()[0].Yen==12000m,"display snapshot changes do not mutate the draft");
Reject(()=>unrecordedLegDraftBook.InspectEntry(bStart,bEnd,false),"UI preview cannot bypass original confirmation");
var unrecordedLegSummaries=unrecordedLegDraftBook.ReviewSummaries();
Check(unrecordedLegSummaries.Length==1&&unrecordedLegSummaries[0].Contains("12,000")&&unrecordedLegSummaries[0].Contains("参照専用・申告未採用")&&!unrecordedLegSummaries[0].Contains("owner-S"),"local draft review shows observed values but no owner/evidence locator");
unrecordedLegSummaries[0]="changed copy";Check(unrecordedLegDraftBook.ReviewSummaries()[0]!="changed copy","external edits to display do not alter recorded draft");
void UnrecordedLegHeld(ManualTransferEvidence unrecordedLegInput,string unrecordedLegReason,NativePreview? unrecordedLegTestLedger=null)
{
    var unrecordedLegLocalBook=new ManualTransferDraftBook(unrecordedLegTestLedger??bPreview,"SYN");Reject(()=>unrecordedLegLocalBook.Register(unrecordedLegInput,true,true),unrecordedLegReason);
    Check(unrecordedLegLocalBook.Count==0,unrecordedLegReason+" leaves no draft");
}
UnrecordedLegHeld(unrecordedLegEvidence with {Debit=unrecordedLegEvidence.Debit with {OwnerKey="another"}},"distinct owner");
UnrecordedLegHeld(unrecordedLegEvidence with {Credit=unrecordedLegEvidence.Credit with {Code="other"}},"different instrument");
UnrecordedLegHeld(unrecordedLegEvidence with {Basis=unrecordedLegEvidence.Basis with {From=Account.General}},"independent transfer direction disagreement");
UnrecordedLegHeld(unrecordedLegEvidence with {Basis=unrecordedLegEvidence.Basis with {Date=unrecordedLegDate.AddDays(1)}},"independent exact dates differ");
UnrecordedLegHeld(unrecordedLegEvidence with {Basis=unrecordedLegEvidence.Basis with {Units=99}},"independent quantity disagreement");
UnrecordedLegHeld(unrecordedLegEvidence with {Basis=unrecordedLegEvidence.Basis with {Yen=11000}},"no basis estimated from balances");
UnrecordedLegHeld(unrecordedLegEvidence with {Credit=unrecordedLegEvidence.Credit with {AfterYen=11999}},"basis not conserved at destination");
UnrecordedLegHeld(unrecordedLegEvidence with {Debit=unrecordedLegEvidence.Debit with {BeforeUnits=105,AfterUnits=5}},"source before quantity not consistent with prior statement and ledger");
UnrecordedLegHeld(unrecordedLegEvidence with {Credit=unrecordedLegEvidence.Credit with {BeforeUnits=10,AfterUnits=110}},"destination quantities not linked to statement");
UnrecordedLegHeld(unrecordedLegEvidence with {Debit=unrecordedLegEvidence.Debit with {BeforeYen=12001,AfterYen=1}},"zero remaining units cannot retain carry basis");
UnrecordedLegHeld(unrecordedLegEvidence with {Basis=unrecordedLegEvidence.Basis with {Source="SYNTHETIC:OUT P1"}},"case variant of cited debit cannot be separate price evidence");
UnrecordedLegHeld(unrecordedLegEvidence with {Basis=unrecordedLegEvidence.Basis with {Source=""}},"missing basis reference");
UnrecordedLegHeld(unrecordedLegEvidence with {Credit=unrecordedLegEvidence.Credit with {Currency="USD"}},"cross currency not supported");
UnrecordedLegHeld(unrecordedLegEvidence with {Debit=unrecordedLegEvidence.Debit with {Date=bal0},Credit=unrecordedLegEvidence.Credit with {Date=bal0},Basis=unrecordedLegEvidence.Basis with {Date=bal0}},"start date is exclusive");
foreach(var unrecordedLegRange in new[]{(unrecordedLegDate,unrecordedLegDate),(unrecordedLegDate.AddDays(-1),unrecordedLegDate),(unrecordedLegDate,unrecordedLegDate.AddDays(1)),(unrecordedLegDate.AddDays(-1),unrecordedLegDate.AddDays(1))})
    UnrecordedLegHeld(unrecordedLegEvidence,"ordinary fill unsettled or coincides with actual transfer",
        bPreview with {Rows=[bPreview.Rows[0] with {TradeDate=unrecordedLegRange.Item1,SettlementDate=unrecordedLegRange.Item2}]});
UnrecordedLegHeld(unrecordedLegEvidence,"unresolved custody leg not treated as missing-leg manual unrecordedLegInput",
    bPreview with {Rows=[bPreview.Rows[0] with {Kind="お預り"}]});
UnrecordedLegHeld(unrecordedLegEvidence,"unknown cash amount for later repurchase blocks registration",
    bPreview with {Rows=[bPreview.Rows[0] with {YenAmount=null}]});
Reject(()=>new ManualTransferDraftBook(bPreview,"SYN").Register(unrecordedLegEvidence,false,true),"manual original attestation required");
Reject(()=>new ManualTransferDraftBook(bPreview,"SYN").Register(unrecordedLegEvidence,true,false),"unknown offsetting changes require hold");
// Two neighboring cuts must agree independently of registration order and cannot change owner scope.
var undatedCuts=new[]{bal0,bal0.AddDays(20),bal0.AddDays(40),bal0.AddDays(60),bal0.AddDays(80)};
var undatedLedger=new NativePreview([new("SYN","Synthetic fund","SYN",0,100m,100m)],[],
    undatedCuts.Select((d,k)=>new NativeHolding(d,"SYN","Synthetic fund",100m,"","","","synthetic-cuts",(k+1).ToString())).ToArray())
    {CheckComplete=true,Checks=undatedCuts.Skip(1).Select(d=>new NativeCheck(d,"SYN",100m,0m,100m,100m,0m,100m)).ToArray()};
ManualTransferEvidence UndatedExample(int undatedCutIndex,int undatedStartGeneral,int undatedEndGeneral,string undatedOwner="synthetic-undatedOwner")
{
    var undatedStartCut=new AccountCut(undatedCuts[undatedCutIndex],undatedStartGeneral,100-undatedStartGeneral,"cuts: "+undatedCutIndex);
    var undatedEndCut=new AccountCut(undatedCuts[undatedCutIndex+1],undatedEndGeneral,100-undatedEndGeneral,"cuts: "+(undatedCutIndex+1));
    var undatedDocDate=undatedStartCut.Date.AddDays(5);decimal undatedQuantity=undatedEndGeneral-undatedStartGeneral;var undatedSourceTag="period "+undatedCutIndex;
    return new(undatedStartCut,undatedEndCut,new(undatedSourceTag+" debit",undatedOwner,"SYN","JPY",Account.Specific,undatedDocDate,undatedStartCut.Specific,undatedEndCut.Specific,undatedStartCut.Specific*100m,undatedEndCut.Specific*100m),
        new(undatedSourceTag+" credit",undatedOwner,"SYN","JPY",Account.General,undatedDocDate,undatedStartCut.General,undatedEndCut.General,undatedStartCut.General*100m,undatedEndCut.General*100m),
        new(undatedSourceTag+" basis",undatedOwner,"SYN","JPY",Account.Specific,Account.General,undatedDocDate,undatedQuantity,undatedQuantity*100m));
}
var undatedFirst=UndatedExample(0,0,80);var undatedGood=UndatedExample(1,80,90);
foreach(var undatedReverse in new[]{false,true})
{
    var undatedOk=new ManualTransferDraftBook(undatedLedger,"SYN");
    var undatedGoodPair=undatedReverse?new[]{undatedGood,undatedFirst}:new[]{undatedFirst,undatedGood};
    foreach(var undatedItem in undatedGoodPair)Check(undatedOk.Register(undatedItem,true,true)==ManualDraftResult.RegisteredForReviewOnly,"adjacent exact shared cut accepted");
    Check(undatedOk.Count==2,"consistent pair of adjacent originals retained");
    var draftUiSorted=undatedOk.ReviewRows();
    Check(draftUiSorted.Length==2&&draftUiSorted[0].Start==undatedCuts[0]&&draftUiSorted[0].End==undatedCuts[1]&&
        draftUiSorted[1].Start==undatedCuts[1]&&draftUiSorted[1].End==undatedCuts[2],
        "all periods shown independently, ordered by actual interval, not selected period or insertion order");
    foreach(var undatedBad in new[]{UndatedExample(1,20,60),undatedGood with {Begin=undatedGood.Begin with {Evidence="different page/column"}},
        undatedGood with {Debit=undatedGood.Debit with {BeforeYen=2010m,AfterYen=1010m}},
        undatedGood with {Credit=undatedGood.Credit with {BeforeYen=8010m,AfterYen=9010m}},
        UndatedExample(1,80,90,"another-owner"),UndatedExample(3,10,25,"another-owner"),
        undatedGood with {Basis=undatedGood.Basis with {Source=undatedFirst.Begin.Evidence}}})
    {
        var undatedRejectBook=new ManualTransferDraftBook(undatedLedger,"SYN");
        var undatedBadPair=undatedReverse?new[]{undatedBad,undatedFirst}:new[]{undatedFirst,undatedBad};
        _=undatedRejectBook.Register(undatedBadPair[0],true,true);
        var undatedBefore=undatedRejectBook.ReviewSummaries();
        Reject(()=>undatedRejectBook.Register(undatedBadPair[1],true,true),"contradictory neighboring cut, owner, or reused evidence rejected");
        Check(undatedRejectBook.Count==1&&undatedBefore.SequenceEqual(undatedRejectBook.ReviewSummaries()),"rejection leaves local book unchanged");
    }
}
var undatedWithTrade=undatedLedger with {
    Securities=[undatedLedger.Securities[0] with {TradeCount=2}],
    Rows=[BalanceBuy(10) with {TradeDate=bal0.AddDays(8),SettlementDate=bal0.AddDays(9),Row=10},
        BalanceBuy(10) with {Kind="売",Buy=null,Sell=10,TradeDate=bal0.AddDays(10),SettlementDate=bal0.AddDays(11),Row=11}]};
var undatedTradeBook=new ManualTransferDraftBook(undatedWithTrade,"SYN");
_=undatedTradeBook.Register(undatedFirst,true,true);
Reject(()=>undatedTradeBook.Register(undatedGood,true,true),"intervening ordinary trades require a separate basis bridge; net zero units are insufficient");
Check(undatedTradeBook.Count==1,"unreconciled interim cost basis does not update book");
var undatedDisjoint=new ManualTransferDraftBook(undatedLedger,"SYN");
_=undatedDisjoint.Register(undatedFirst,true,true);_=undatedDisjoint.Register(UndatedExample(3,10,25),true,true);
Check(undatedDisjoint.Count==2,"disjoint valid intervals for the same owner admitted separately without inferring the gap");
}
var delayedOpposite=transferFixture with {Rows=[outLeg,inLeg with {SettlementDate=transferDate.AddDays(1)}]};
Check(TransferReviewService.Assess(delayedOpposite).Legs.All(x=>!TransferReviewService.ExternalEligible(x)),"unresolved cross-date opposite legs block external assumption");
Reject(()=>TransferReviewService.ConfirmExternal(delayedOpposite,100,transferDate,100,4800,4800,"basis","counterparty",true),"cross-date external bypass rejected");
var duplicateExternal=transferFixture with {Rows=[inLeg,inLeg with {Row=103}]};
var duplicateReview=TransferReviewService.Assess(duplicateExternal);
Check(duplicateReview.Pairs.Count==0&&duplicateReview.Legs.All(x=>x.Status=="外部候補・複数明細要確認"&&TransferReviewService.ExternalEligible(x)),"same-account duplicate external candidates require individual evidence");
var duplicateIncoming=TransferReviewService.ConfirmExternal(duplicateExternal,103,transferDate,103,4800,4800,"separate basis document","separate custody document",true);
Check(duplicateIncoming.Incoming&&duplicateIncoming.Account==Account.General&&duplicateIncoming.Quantity==40,"same-account duplicate separate confirmed leg");
Reject(()=>TransferReviewService.ConfirmExternal(duplicateExternal,103,transferDate,103,4800,4800,"basis","",true),"duplicate external counterparty mandatory");
var delayedDuplicate=duplicateExternal with {Rows=[..duplicateExternal.Rows,outLeg with {SettlementDate=transferDate.AddDays(1)}]};
Check(TransferReviewService.Assess(delayedDuplicate).Legs.All(x=>!TransferReviewService.ExternalEligible(x)),"duplicate external blocked by possible opposite account on other day");
var singleLeg=transferFixture with {Rows=[inLeg]};
var externalIn=TransferReviewService.ConfirmExternal(singleLeg,101,transferDate,101,4800,4800,"basis record","outside custody statement",true);
var extInResult=SpecialCalculation.Run(eventKey,g0,s0,[externalIn]);
Check(extInResult.General==new Opening(60,6800,6800) && extInResult.Specific==s0 && extInResult.Details[0].Gain==null,"external incoming confirmed basis");
var externalOut=TransferReviewService.ConfirmExternal(transferFixture with {Rows=[outLeg]},100,transferDate,100,4800,4800,"out basis","outside incoming record",true);
var extOutResult=SpecialCalculation.Run(eventKey,g0,s0,[externalOut]);
Check(extOutResult.Specific==new Opening(60,7200,7200) && extOutResult.General==g0 && extOutResult.Details[0].Gain==null,"external outgoing confirmed basis");
Reject(()=>TransferReviewService.ConfirmExternal(transferFixture,101,transferDate,101,4800,4800,"basis record","outside custody statement",true),"external cannot bypass internal candidate");
Reject(()=>TransferReviewService.ConfirmExternal(singleLeg,101,transferDate,101,4800,4800,"basis record","",true),"external counterparty evidence required");
Reject(()=>TransferReviewService.ConfirmExternal(singleLeg,101,transferDate,101,4800,4800,"basis record","outside custody statement",false),"external confirmation required");
Reject(()=>SpecialCalculation.Run(eventKey,g0,s0,[externalOut with {Quantity=101}]),"external excessive withdrawal rejected");
Reject(()=>SpecialCalculation.Run(eventKey,g0,s0,[externalOut with {Quantity=100}]),"external full withdrawal residual basis rejected");
var externalRows=new NativeTrade[]{inLeg with {Buy=40,Row=101},new("X","Synthetic fund","一般口座","JPY",transferDate.AddDays(1),transferDate.AddDays(2),"売",null,null,10,null,1500,"","","synthetic.pdf","3",102)};
var externalPreview=new NativePreview([new("X","Synthetic fund","X",2,20,50)],externalRows,
    [new(new(2025,1,1),"X","Synthetic fund",20,"","","","synthetic.pdf","1"),new(new(2025,12,31),"X","Synthetic fund",50,"","","","synthetic.pdf","4")])
    {CheckComplete=true,Checks=[new(new(2025,12,31),"X",20,30,50,20,30,50)]};
var externalInputs=new ExternalBasis[]{new(101,transferDate,4000,"confirmed basis record","confirmed external record")};
var fullExternal=ExternalHistory.Run(externalPreview,"X",g0,new(0,0,0),externalInputs,true);
Check(fullExternal.Result.General==new Opening(50,5000,5000) && fullExternal.Result.Details.Count==2 && fullExternal.Result.Details[1].Gain==500,"external full native history ordinary sale");
Reject(()=>ExternalHistory.Run(externalPreview,"X",g0,new(0,0,0),[],true),"external full history missing basis rejected");
Reject(()=>ExternalHistory.Run(externalPreview,"X",g0,new(0,0,0),[externalInputs[0],externalInputs[0]],true),"external full history duplicate basis rejected");
Reject(()=>ExternalHistory.Run(externalPreview,"X",new(19,1900,1900),new(0,0,0),externalInputs,true),"external full history opening mismatch");
Reject(()=>ExternalHistory.Run(externalPreview with {Securities=[externalPreview.Securities[0] with {Closing=51}]}, "X",g0,new(0,0,0),externalInputs,true),"external full history closing mismatch");
Reject(()=>ExternalHistory.Run(externalPreview with {Rows=[externalRows[0],externalRows[1] with {Kind="償還"}]},"X",g0,new(0,0,0),externalInputs,true),"external full history unsupported transaction not skipped");

var fxExternalPreview=externalPreview with {Rows=externalRows.Select(t=>t with {Currency="USD",ForeignAmount=t.Kind=="売"?10:null,YenAmount=null}).ToArray()};
var fxExternalBasis=externalInputs[0] with {ForeignCost=40};
var fxExternalOpening=new Opening(20,20,2000);
var fxExternalDay=transferDate.AddDays(1);
var fxExternalQuotes=new FxQuote[]{new(fxExternalDay,"USD",151,149,150)};
var fxExternal=ExternalHistory.RunWithFx(fxExternalPreview,"X",fxExternalOpening,new(0,0,0),[fxExternalBasis],true,new FxTable(fxExternalQuotes));
Check(fxExternal.History.Key.Currency=="USD"&&fxExternal.History.Result.General==new Opening(50,50,5000)&&fxExternal.History.Result.Details[0].Gain==null&&fxExternal.History.Result.Details[1].Gain==490,"external FX exact basis and sale gain");
Check(fxExternal.Rates.Single().Rate==149&&fxExternal.Rates.Single().Yen==1490&&ExternalHistory.RequiredYears(fxExternalPreview,"X").SequenceEqual(new[]{2025}),"external FX sale exact TTB and required year");
var fxExternalOriginal=ExternalHistory.RunWithFx(fxExternalPreview with {Rows=[fxExternalPreview.Rows[0],fxExternalPreview.Rows[1] with {YenAmount=1500}]},"X",fxExternalOpening,new(0,0,0),[fxExternalBasis],true,new FxTable([]));
Check(fxExternalOriginal.Rates.Single().Rate==null&&fxExternalOriginal.Rates.Single().Yen==1500,"external original yen priority");
Reject(()=>ExternalHistory.RunWithFx(fxExternalPreview,"X",fxExternalOpening,new(0,0,0),externalInputs,true,new FxTable(fxExternalQuotes)),"external FX missing foreign basis rejected");
Reject(()=>ExternalHistory.RunWithFx(fxExternalPreview,"X",fxExternalOpening,new(0,0,0),[fxExternalBasis with {CounterpartyEvidence=""}],true,new FxTable(fxExternalQuotes)),"external FX requires counterparty evidence");
Reject(()=>ExternalHistory.RunWithFx(fxExternalPreview,"X",fxExternalOpening,new(0,0,0),[fxExternalBasis],true,new FxTable([])),"external FX missing rate rejected");
foreach(var changed in new NativePreview[]{
    fxExternalPreview with {Holdings=[fxExternalPreview.Holdings[0] with {Quantity=21},fxExternalPreview.Holdings[1]]},
    fxExternalPreview with {Holdings=[fxExternalPreview.Holdings[0],fxExternalPreview.Holdings[1] with {Quantity=51}]},
    fxExternalPreview with {Holdings=[..fxExternalPreview.Holdings,fxExternalPreview.Holdings[1]]},
    fxExternalPreview with {Holdings=[fxExternalPreview.Holdings[0],fxExternalPreview.Holdings[1] with {Code="OTHER"}]},
    fxExternalPreview with {Holdings=[fxExternalPreview.Holdings[0],fxExternalPreview.Holdings[1] with {Quantity=-1}]}})
    Reject(()=>ExternalHistory.RunWithFx(changed,"X",fxExternalOpening,new(0,0,0),[fxExternalBasis],true,new FxTable(fxExternalQuotes)),"external FX raw selected holdings must agree with independent quantity chain");
Reject(()=>ExternalHistory.RunWithFx(fxExternalPreview with {Checks=[]},"X",fxExternalOpening,new(0,0,0),[fxExternalBasis],true,new FxTable(fxExternalQuotes)),"external FX independent checkpoint required");
Reject(()=>ExternalHistory.RunWithFx(fxExternalPreview with {Rows=[fxExternalPreview.Rows[0],fxExternalPreview.Rows[1] with {TradeDate=transferDate}]},"X",fxExternalOpening,new(0,0,0),[fxExternalBasis],true,new FxTable(fxExternalQuotes)),"external FX overlapping trade blocked");
var fxExternalSnapshot=ExternalSnapshot.CaptureWithFx("synthetic-FX",fxExternalPreview,"X",fxExternalOpening,new(0,0,0),[fxExternalBasis],fxExternalQuotes,true);
Check(fxExternalSnapshot.Version==2&&fxExternalSnapshot.Replay().Result.General==new Opening(50,50,5000)&&fxExternalSnapshot.Rates.Length==1,"external FX version two replay");
Reject(()=> (fxExternalSnapshot with {Rates=[]}).Replay(),"external FX missing rate evidence rejected");
var fxExternalBook=ReferenceReports.BuildExternal(fxExternalSnapshot);
ExternalUnitReportChecks.Run(fxExternalSnapshot,Check);
Check(fxExternalBook.Pages.All(x=>x.Currency=="USD")&&fxExternalBook.Pages[1].Rows[0][1].Contains("為替再換算なし")&&fxExternalBook.Pages[2].Rows[0][1].Contains("TTB 149"),"external FX report provenance");
using(var fxStream=new MemoryStream()){ReferenceReports.WriteExcel(fxExternalBook,fxStream);Check(fxStream.Length>0,"external FX report Excel export");}
var extTtm=new ExternalRateOverride(102,FxType.TTM,null,"synthetic external TTM");
var extManual=extTtm with {Specified=145.25m,Evidence="synthetic external specified"};
var extTtmResult=ExternalHistory.RunWithFx(fxExternalPreview,"X",fxExternalOpening,new(0,0,0),[fxExternalBasis],true,new FxTable(fxExternalQuotes),[extTtm]);
Check(extTtmResult.Rates.Single().Type==FxType.TTM&&extTtmResult.Rates.Single().Yen==1500&&extTtmResult.Rates.Single().Source.Contains(extTtm.Evidence),"external TTM evidence");
var extManualSnapshot=ExternalSnapshot.CaptureWithFx("synthetic-external-manual",fxExternalPreview,"X",fxExternalOpening,new(0,0,0),[fxExternalBasis],fxExternalQuotes,true,[extManual]);
Check(extManualSnapshot.Version==3&&extManualSnapshot.Quotes.Length==0&&extManualSnapshot.Rates.Single().Yen==1452.5m&&ExternalHistory.RequiredYears(fxExternalPreview,"X",[extManual]).Length==0,"external manual without public quote");
Check(extManualSnapshot.Replay().Result.Details[1].Gain==452.5m,"external manual gain replay");
Reject(()=>ExternalHistory.RequiredYears(fxExternalPreview,"X",[extManual with {Row=101}]),"external transfer override rejected");
Reject(()=>ExternalHistory.RequiredYears(fxExternalPreview with {Rows=[fxExternalPreview.Rows[0],fxExternalPreview.Rows[1] with {YenAmount=1500}]},"X",[extManual]),"external original yen override rejected");
Reject(()=>ExternalHistory.RequiredYears(fxExternalPreview,"X",[extManual with {Evidence=""}]),"external manual evidence mandatory");
Reject(()=>ExternalHistory.RequiredYears(fxExternalPreview,"X",[extManual with {Specified=0}]),"external invalid rate rejected");
Reject(()=>ExternalHistory.RequiredYears(fxExternalPreview,"X",[extManual,extTtm]),"external duplicate rate rejected");
Reject(()=>ExternalHistory.RunWithFx(fxExternalPreview,"X",fxExternalOpening,new(0,0,0),[fxExternalBasis],true,new FxTable([]),[extTtm]),"external TTM exact date mandatory");
Reject(()=>(extManualSnapshot with {Version=2}).Replay(),"external old version cannot contain overrides");
Reject(()=>(extManualSnapshot with {Overrides=[]}).Replay(),"external removed override rejected");
Check(ReferenceReports.BuildExternal(extManualSnapshot).Pages.Skip(1).SelectMany(x=>x.Rows).Any(x=>x[1].Contains("145.25")&&x[1].Contains(extManual.Evidence)),"external manual report provenance");
var extGeneralRule=new BasisRule(BasisProfile.GeneralMmf,1,0){RequireVbaEvidence=true,ConversionRounding=YenRounding.NearestAwayFromZero};
var extGeneral=SpecialGeneralBasis.Calculate(extManualSnapshot,extGeneralRule);
Check(extGeneral.Quantity==50&&extGeneral.YenCost==5000&&extGeneral.ClosingUnit==100&&extGeneral.Rows[1].Gain==453&&extGeneral.Rows[1].SaleCost==1000,"external general explicit FX evidence and VBA yen rounding");
Check(extGeneral.Rows[0].Gain==null&&extGeneral.Rows[0].YenCost==6000&&extGeneral.Checkpoints.Single().Gain==453,"external general carry no conversion and yearly gain");
Reject(()=>SpecialGeneralBasis.Calculate(extManualSnapshot,extGeneralRule with {ConversionRounding=YenRounding.RequireInteger}),"external general strict conversion choice required");
var legacyGeneral=SpecialGeneralBasis.Calculate(ExternalSnapshot.Capture("synthetic-legacy",externalPreview,"X",g0,new(0,0,0),externalInputs,true),new BasisRule(BasisProfile.GeneralShares,1,0));
Check(legacyGeneral.Quantity==50&&legacyGeneral.YenCost==5000&&legacyGeneral.ClosingUnit==100,"legacy external general calculation");
var internalRows=new NativeTrade[]{outLeg,inLeg,externalRows[1] with {YenAmount=1500}};
var internalPreview=new NativePreview([new("X","Synthetic fund","X",3,120,110)],internalRows,
    [new(new(2025,1,1),"X","Synthetic fund",120,"","","","synthetic.pdf","1"),new(new(2025,12,31),"X","Synthetic fund",110,"","","","synthetic.pdf","4")])
    {CheckComplete=true,Checks=[new(new(2025,12,31),"X",120,-10,110,120,-10,110)]};
var internalInputs=new InternalBasis[]{new(100,101,transferDate,4800,4800,"confirmed internal basis")};
var fullInternal=InternalHistory.Run(internalPreview,"X",g0,s0,internalInputs,true);
Check(fullInternal.Result.Details.Count==2&&fullInternal.Result.Details[0].Gain==null&&fullInternal.Result.General.Quantity==50&&fullInternal.Result.Specific.Quantity==60&&fullInternal.Result.Details[1].Gain==1500m-6800m/60m*10m,"internal full native history transfer then sale");
Reject(()=>InternalHistory.Run(internalPreview,"X",g0,s0,[],true),"internal missing pair rejected");
Reject(()=>InternalHistory.Run(internalPreview,"X",g0,s0,[internalInputs[0],internalInputs[0]],true),"internal duplicate pair rejected");
Reject(()=>InternalHistory.Run(internalPreview,"X",g0,s0,internalInputs,false),"internal confirmation required");
Reject(()=>InternalHistory.Run(internalPreview,"X",g0,s0,[internalInputs[0] with {YenCost=0}],true),"internal missing basis rejected");
foreach(var changed in new NativePreview[]{
    internalPreview with {Holdings=[internalPreview.Holdings[0] with {Quantity=121},internalPreview.Holdings[1]]},
    internalPreview with {Holdings=[internalPreview.Holdings[0],internalPreview.Holdings[1] with {Quantity=111}]},
    internalPreview with {Holdings=[..internalPreview.Holdings,internalPreview.Holdings[0]]},
    internalPreview with {Holdings=[internalPreview.Holdings[0] with {Code="OTHER"},internalPreview.Holdings[1]]},
    internalPreview with {Holdings=[internalPreview.Holdings[0],internalPreview.Holdings[1] with {Quantity=-1}]}})
    Reject(()=>InternalHistory.Run(changed,"X",g0,s0,internalInputs,true),"internal transfer raw selected holdings must agree with independent quantity chain");
Reject(()=>InternalHistory.Run(internalPreview with {Checks=[new(new(2025,12,31),"X",120,-9,111,120,-9,111)]},"X",g0,s0,internalInputs,true),"internal independent checkpoint mismatch rejected");
Reject(()=>InternalHistory.Run(internalPreview with {Rows=[outLeg,inLeg,internalRows[2] with {TradeDate=transferDate}]},"X",g0,s0,internalInputs,true),"internal unsettled overlapping trade rejected");
var groupedNative=internalPreview with {
    Securities=[internalPreview.Securities[0] with {TradeCount=5}],
    Rows=[outLeg with {Sell=15},inLeg with {Buy=10},outLeg with {Row=103,Sell=25},inLeg with {Row=104,Buy=30},internalRows[2]]};
var ambiguousMany=TransferReviewService.Assess(groupedNative);
Check(ambiguousMany.Pairs.Count==0&&ambiguousMany.Legs.All(x=>x.Status=="反対口座明細あり・要確認"),"unmatched many-to-many cannot be classified external");
Reject(()=>TransferReviewService.ConfirmExternal(groupedNative,100,transferDate,100,1800,1800,"basis","counterparty",true),"many-to-many external bypass rejected");
var unequalPair=transferFixture with {Rows=[outLeg,inLeg with {Buy=39}]};
Check(TransferReviewService.Assess(unequalPair).Legs.All(x=>x.Status=="反対口座明細あり・要確認"),"unmatched opposite same-day quantities require review");
Reject(()=>TransferReviewService.ConfirmExternal(unequalPair,101,transferDate,101,4680,4680,"basis","counterparty",true),"unequal pair external bypass rejected");
var malformedOpposite=transferFixture with {Rows=[outLeg,inLeg with {Buy=null}]};
Check(TransferReviewService.Assess(malformedOpposite).Legs.Single(x=>x.Row==100).Status=="反対口座明細あり・要確認","malformed opposite leg blocks external assumption");
var groupBasis=new InternalGroupBasis(new[]{100,103},new[]{101,104},transferDate,4800,4800,"confirmed group basis");
var groupedHistory=InternalHistory.RunWithFx(groupedNative,"X",g0,s0,[],true,new FxTable([]),confirmedGroups:[groupBasis]);
Check(groupedHistory.History.Result.General==fullInternal.Result.General&&groupedHistory.History.Result.Specific==fullInternal.Result.Specific&&groupedHistory.History.Result.Details[1].Gain==fullInternal.Result.Details[1].Gain,"manual many-to-many history conserves costs and quantity");
var groupEvent=(TransferEvent)groupedHistory.History.Result.Details[0].Event;
Check(groupEvent.Quantity==40&&groupEvent.OutEvidence.Contains("row 100")&&groupEvent.OutEvidence.Contains("row 103")&&groupEvent.InEvidence.Contains("row 101")&&groupEvent.InEvidence.Contains("row 104")&&groupedHistory.History.Result.Details[0].Gain==null,"manual group retains all original rows without disposal");
Reject(()=>InternalHistory.RunWithFx(groupedNative,"X",g0,s0,[],false,new FxTable([]),confirmedGroups:[groupBasis]),"manual group explicit confirmation required");
Reject(()=>InternalHistory.RunWithFx(groupedNative,"X",g0,s0,[],true,new FxTable([]),confirmedGroups:[groupBasis with {InRows=[101]}]),"manual group all legs required");
Reject(()=>InternalHistory.RunWithFx(groupedNative,"X",g0,s0,[],true,new FxTable([]),confirmedGroups:[groupBasis with {InRows=[101,104,104]}]),"manual group duplicate leg rejected");
Reject(()=>TransferReviewService.ConfirmGroup(groupedNative,[100],[101],transferDate,4800,4800,"basis",true),"manual group unequal quantity rejected");
Reject(()=>TransferReviewService.ConfirmGroup(groupedNative,[100,103],[101,104],transferDate.AddDays(1),4800,4800,"basis",true),"manual group different date rejected");
Reject(()=>TransferReviewService.ConfirmGroup(groupedNative,[100,103],[101,104],transferDate,4800,4800,"",true),"manual group basis mandatory");
Reject(()=>TransferReviewService.ConfirmGroup(groupedNative,[100,103],[101,104],transferDate,4800,4700,"basis",true),"manual group JPY costs equal");
Reject(()=>TransferReviewService.ConfirmGroup(groupedNative,[100,103],[101,104],transferDate,4800,4800,"basis",false),"manual group service confirmation required");
var mixedDay=transferDate.AddDays(10);
var mixedNative=internalPreview with {
    Securities=[internalPreview.Securities[0] with {TradeCount=4,Closing=130}],
    Rows=[..internalRows,inLeg with {Row=105,Buy=20,SettlementDate=mixedDay}],
    Holdings=[internalPreview.Holdings[0],internalPreview.Holdings[1] with {Quantity=130}],
    Checks=[new(new(2025,12,31),"X",120,10,130,120,10,130)]};
var mixedBasis=new ExternalBasis(105,mixedDay,2200,"synthetic mixed external basis","synthetic mixed counterparty");
var mixedResult=InternalHistory.RunWithFx(mixedNative,"X",g0,s0,internalInputs,true,new FxTable([]),confirmedExternal:[mixedBasis]);
Check(mixedResult.History.Result.General.Quantity==70&&mixedResult.History.Result.General.YenCost==fullInternal.Result.General.YenCost+2200&&mixedResult.History.Result.Specific==fullInternal.Result.Specific,"mixed internal and external quantity and basis");
Check(mixedResult.History.Result.Details.Count==3&&mixedResult.History.Result.Details[2].Event is ExternalTransferEvent&&mixedResult.History.Result.Details[2].Gain==null,"mixed external event has no disposal");
Reject(()=>InternalHistory.RunWithFx(mixedNative,"X",g0,s0,internalInputs,true,new FxTable([])),"mixed missing external row rejected");
Reject(()=>InternalHistory.RunWithFx(mixedNative,"X",g0,s0,internalInputs,true,new FxTable([]),confirmedExternal:[mixedBasis,mixedBasis]),"mixed duplicate external row rejected");
Reject(()=>InternalHistory.RunWithFx(mixedNative,"X",g0,s0,internalInputs,true,new FxTable([]),confirmedExternal:[mixedBasis with {CounterpartyEvidence=""}]),"mixed external counterparty mandatory");
Reject(()=>InternalHistory.RunWithFx(mixedNative,"X",g0,s0,[],true,new FxTable([]),confirmedGroups:[new InternalGroupBasis([100],[105],mixedDay,4800,4800,"wrong group")],confirmedExternal:[mixedBasis with {Row=101,Date=transferDate}]),"mixed incorrect grouping rejected");
var mixedSnapshot=InternalSnapshot.Capture("synthetic-mixed",mixedNative,"X",g0,s0,internalInputs,[],true,external:[mixedBasis]);
Check(mixedSnapshot.Version==4&&mixedSnapshot.ExternalBases.SequenceEqual(new[]{mixedBasis})&&mixedSnapshot.Replay().History.Result.General==mixedResult.History.Result.General,"mixed version four exact replay");
Reject(()=>(mixedSnapshot with {ExternalBases=[]}).Replay(),"mixed missing saved evidence rejected");
Reject(()=>(mixedSnapshot with {Version=3}).Replay(),"mixed legacy version rejected");
var mixedRule=new BasisRule(BasisProfile.GeneralShares,1,0);
var mixedGeneral=SpecialGeneralBasis.Calculate(mixedSnapshot,mixedRule);
Check(mixedGeneral.Quantity==70&&mixedGeneral.YenCost==7900&&mixedGeneral.ClosingUnit==113,"mixed general VBA style rounded unit independent of specific account");
Check(mixedGeneral.Rows[0].YenCost==6800&&mixedGeneral.Rows[0].Gain==null&&mixedGeneral.Rows[1].SaleCost==1140&&mixedGeneral.Rows[1].Gain==360&&mixedGeneral.Rows[2].Gain==null,"mixed general carried basis and rounded sale cost");
Check(mixedGeneral.Checkpoints.Single()==new SpecialGeneralYear(new(2025,12,31),70,7900,113,1140,360),"mixed general verified year-end summary");
Reject(()=>SpecialGeneralBasis.Calculate(mixedSnapshot,new BasisRule(BasisProfile.NomuraSpecificShares,1,0)),"mixed general rejects specific rule");
var mixedAnnualNative=mixedNative with {Holdings=[..mixedNative.Holdings,mixedNative.Holdings[^1] with {Date=new(2026,12,31)}],
    Checks=[..mixedNative.Checks,new(new(2026,12,31),"X",130,0,130,130,0,130)]};
var mixedAnnualSnapshot=InternalSnapshot.Capture("synthetic-mixed",mixedAnnualNative,"X",g0,s0,internalInputs,[],true,external:[mixedBasis]);
var mixedAnnual=SpecialGeneralBasis.Calculate(mixedAnnualSnapshot,mixedRule);
Check(mixedAnnual.Checkpoints.Length==2&&mixedAnnual.Checkpoints[1]==new SpecialGeneralYear(new(2026,12,31),70,7900,113,0,0),"mixed inactive year carries general basis without new gains");
var mixedCompared=mixedSnapshot.WithGeneralComparison(mixedRule);
Check(mixedCompared.Version==5&&mixedCompared.GeneralComparison!.ClosingUnit==113,"mixed saved general comparison version");
Reject(()=>(mixedCompared with {GeneralComparison=mixedCompared.GeneralComparison with {YenCost=1}}).Replay(),"mixed modified comparison rejected");
Reject(()=>(mixedCompared with {GeneralComparison=null}).Replay(),"mixed missing comparison rejected");
var externalCompared=extManualSnapshot.WithGeneralComparison(extGeneralRule);
Check(externalCompared.Version==4&&externalCompared.GeneralComparison!.Rows[1].Gain==453,"external saved general comparison version");
Reject(()=>(externalCompared with {GeneralComparison=externalCompared.GeneralComparison with {ClosingUnit=999}}).Replay(),"external modified comparison rejected");
var nextMoveDay=new DateOnly(2026,7,1);
var nextSpecialNative=mixedNative with {
    Securities=[mixedNative.Securities[0] with {TradeCount=1,Opening=130,Closing=140}],
    Rows=[inLeg with {Row=201,Buy=10,TradeDate=null,SettlementDate=nextMoveDay}],
    Holdings=[mixedNative.Holdings[^1],mixedNative.Holdings[^1] with {Date=new(2026,12,31),Quantity=140}],
    Checks=[new(new(2026,12,31),"X",130,10,140,130,10,140)]};
var nextSpecialBasis=new ExternalBasis(201,nextMoveDay,1200,"next synthetic basis","next synthetic counterparty");
var nextSpecial=ExternalSnapshot.CaptureWithFx("synthetic-mixed",nextSpecialNative,"X",mixedSnapshot.ClosingGeneral,mixedSnapshot.ClosingSpecific,[nextSpecialBasis],[],true);
var annualSpecial=SpecialGeneralContinuation.Prepare(mixedCompared,nextSpecial);
Check(annualSpecial.GeneralReference==mixedSnapshot.ClosingGeneral&&annualSpecial.GeneralComparisonOpeningYen==7900&&annualSpecial.Comparison.Quantity==80&&annualSpecial.Comparison.YenCost==9100&&annualSpecial.Comparison.ClosingUnit==114,"special annual carry preserves two different yen bases");
Reject(()=>SpecialGeneralContinuation.Prepare(mixedSnapshot,nextSpecial),"special annual prior comparison mandatory");
Reject(()=>SpecialGeneralContinuation.Prepare(mixedCompared,nextSpecial with {CustomerCode="different"}),"special annual customer mismatch");
Reject(()=>SpecialGeneralContinuation.Prepare(mixedCompared,nextSpecial.WithGeneralComparison(mixedRule)),"special annual independent comparison cannot replace carried basis");
var mixedGeneralBook=ReferenceReports.BuildSpecialGeneral(mixedSnapshot,mixedRule);
Check(mixedGeneralBook.Pages[0].Rows.Single(x=>x[0].StartsWith("円貨取得単価"))[1]=="113"&&mixedGeneralBook.Pages.All(x=>x.Scope.StartsWith("一般口座のみ")),"mixed general report explicit unit and scope");
Check(mixedGeneralBook.Pages[1].Rows.Single()[0]=="2025-12-31"&&mixedGeneralBook.Pages[1].Rows.Single()[2]=="113","mixed general checkpoint report");
using(var generalStream=new MemoryStream()){ReferenceReports.WriteExcel(mixedGeneralBook,generalStream);Check(generalStream.Length>0,"mixed general comparison Excel report");}
var mixedBook=ReferenceReports.BuildInternal(mixedSnapshot);
Check(mixedBook.Pages[0].Heading.Contains("内部・外部")&&mixedBook.Pages.Skip(1).SelectMany(x=>x.Rows).Any(x=>x[3].Contains(mixedBasis.CounterpartyEvidence)&&x[1].Contains("為替再換算なし")),"mixed report distinguishes external evidence");
using(var mixedStream=new MemoryStream()){ReferenceReports.WriteExcel(mixedBook,mixedStream);Check(mixedStream.Length>0,"mixed Excel report");}
var internalForeign=internalPreview with {Rows=internalRows.Select(t=>t with {Currency="USD",ForeignAmount=t.Kind=="売"?10:null}).ToArray()};
var foreignInternal=InternalHistory.Run(internalForeign,"X",new(20,20,2000),new(100,100,12000),[internalInputs[0] with {ForeignCost=40}],true);
Check(foreignInternal.Key.Currency=="USD"&&foreignInternal.Result.General.Quantity==50&&foreignInternal.Result.Specific==new Opening(60,60,7200),"internal foreign explicit yen and foreign basis");
Reject(()=>InternalHistory.Run(internalForeign with {Rows=internalForeign.Rows.Select(t=>t with {YenAmount=null}).ToArray()},"X",new(20,20,2000),new(100,100,12000),[internalInputs[0] with {ForeignCost=40}],true),"internal foreign missing actual yen amount rejected");
var missingInternalYen=internalForeign with {Rows=internalForeign.Rows.Select(t=>t with {YenAmount=null}).ToArray()};
var internalFxDay=transferDate.AddDays(1);
var publicInternalQuotes=new FxTable([new(internalFxDay,"USD",151,149,150)]);
Check(InternalHistory.RequiredYears(missingInternalYen,"X").SequenceEqual(new[]{2025}),"internal FX required years only ordinary missing yen");
var publicInternal=InternalHistory.RunWithFx(missingInternalYen,"X",new(20,20,2000),new(100,100,12000),[internalInputs[0] with {ForeignCost=40}],true,publicInternalQuotes);
Check(publicInternal.Rates.Count==1&&publicInternal.Rates[0].Type==FxType.TTB&&publicInternal.Rates[0].Rate==149&&publicInternal.Rates[0].Yen==1490&&publicInternal.Rates[0].Source=="MURC年次公表値","internal public sell exact TTB provenance");
Check(publicInternal.History.Result.Details[0].Gain==null&&publicInternal.History.Result.Details[1].Gain==1490m-6800m/60m*10m,"internal public FX disposal after carryover");
var explicitInternal=InternalHistory.RunWithFx(internalForeign,"X",new(20,20,2000),new(100,100,12000),[internalInputs[0] with {ForeignCost=40}],true,publicInternalQuotes);
Check(explicitInternal.Rates.Single().Yen==1500&&explicitInternal.Rates.Single().Rate==null&&explicitInternal.Rates.Single().Source=="原本円貨額","internal original yen overrides public FX");
Reject(()=>InternalHistory.RunWithFx(missingInternalYen,"X",new(20,20,2000),new(100,100,12000),[internalInputs[0] with {ForeignCost=40}],true,new FxTable([new(internalFxDay.AddDays(-1),"USD",151,149,150)])),"internal FX no previous day substitute");
var internalBuy=missingInternalYen with {Securities=[missingInternalYen.Securities[0] with {Closing=130}],Holdings=[missingInternalYen.Holdings[0],missingInternalYen.Holdings[1] with {Quantity=130}],Rows=missingInternalYen.Rows.Select(t=>t.Kind=="売"?t with {Kind="買",Buy=10,Sell=null}:t).ToArray(),Checks=[new(new(2025,12,31),"X",120,10,130,120,10,130)]};
var boughtInternal=InternalHistory.RunWithFx(internalBuy,"X",new(20,20,2000),new(100,100,12000),[internalInputs[0] with {ForeignCost=40}],true,publicInternalQuotes);
Check(boughtInternal.Rates.Single().Type==FxType.TTS&&boughtInternal.Rates.Single().Yen==1510&&boughtInternal.History.Result.General.YenCost==8310,"internal public buy exact TTS");
var ttmChoice=new InternalRateOverride(102,FxType.TTM,null,"synthetic TTM confirmation");
var manualChoice=ttmChoice with {Specified=145.25m,Evidence="synthetic specified rate evidence"};
var ttmInternal=InternalHistory.RunWithFx(missingInternalYen,"X",new(20,20,2000),new(100,100,12000),[internalInputs[0] with {ForeignCost=40}],true,publicInternalQuotes,[ttmChoice]);
Check(ttmInternal.Rates.Single().Rate==150&&ttmInternal.Rates.Single().Yen==1500&&ttmInternal.Rates.Single().Type==FxType.TTM&&ttmInternal.Rates.Single().Source.Contains(ttmChoice.Evidence),"internal explicit TTM provenance");
var specifiedInternal=InternalHistory.RunWithFx(missingInternalYen,"X",new(20,20,2000),new(100,100,12000),[internalInputs[0] with {ForeignCost=40}],true,new FxTable([]),[manualChoice]);
Check(specifiedInternal.Rates.Single().Yen==1452.5m&&specifiedInternal.Rates.Single().Source.Contains("指定レート")&&InternalHistory.RequiredYears(missingInternalYen,"X",[manualChoice]).Length==0,"internal manual rate needs no public year");
Reject(()=>InternalHistory.RequiredYears(internalForeign,"X",[manualChoice]),"internal override of original yen rejected");
Reject(()=>InternalHistory.RequiredYears(missingInternalYen,"X",[manualChoice with {Row=100}]),"internal override of transfer leg rejected");
Reject(()=>InternalHistory.RequiredYears(missingInternalYen,"X",[manualChoice with {Evidence=""}]),"internal override evidence mandatory");
Reject(()=>InternalHistory.RequiredYears(missingInternalYen,"X",[manualChoice with {Specified=0}]),"internal zero manual rate rejected");
Reject(()=>InternalHistory.RequiredYears(missingInternalYen,"X",[manualChoice,ttmChoice]),"internal duplicate override rejected");
Reject(()=>InternalHistory.RunWithFx(missingInternalYen,"X",new(20,20,2000),new(100,100,12000),[internalInputs[0] with {ForeignCost=40}],true,new FxTable([]),[ttmChoice]),"internal TTM missing exact quote rejected");



var externalStoreDir=Path.Combine(Path.GetTempPath(),"mmf-external-"+Guid.NewGuid());
try
{
    var fxStore=new WorkStore(Path.Combine(externalStoreDir,"fx-fixture.sqlite"));
    var fxSaved=fxStore.SaveExternal(fxExternalSnapshot);
    StoredPayloadDuplicateFixture.Run(Path.Combine(externalStoreDir,"fx-fixture.sqlite"),"external_work",fxSaved.Id,"Preview","Securities",()=>fxStore.LoadExternal(fxSaved.Id,"synthetic-FX"));
    var fxLoaded=new WorkStore(Path.Combine(externalStoreDir,"fx-fixture.sqlite")).LoadExternal(fxSaved.Id,"synthetic-FX");
    Check(fxLoaded.Rates.SequenceEqual(fxExternalSnapshot.Rates)&&fxLoaded.Bases.SequenceEqual(fxExternalSnapshot.Bases)&&fxLoaded.Replay().Result.General==fxExternalSnapshot.Replay().Result.General,"external FX SQLite roundtrip");
    var extManualSaved=fxStore.SaveExternal(extManualSnapshot);
    var extManualLoaded=new WorkStore(Path.Combine(externalStoreDir,"fx-fixture.sqlite")).LoadExternal(extManualSaved.Id,"synthetic-external-manual");
    Check(extManualLoaded.Overrides.SequenceEqual(extManualSnapshot.Overrides)&&extManualLoaded.Rates.SequenceEqual(extManualSnapshot.Rates)&&extManualLoaded.Replay().Result.Details[1].Gain==452.5m,"external manual SQLite replay");
    var mixedStore=new WorkStore(Path.Combine(externalStoreDir,"mixed-fixture.sqlite"));
    var corporateSaved=mixedStore.SaveInternal(splitCompared);
    StoredPayloadDuplicateFixture.Run(Path.Combine(externalStoreDir,"mixed-fixture.sqlite"),"internal_work",corporateSaved.Id,"Preview","Securities",()=>mixedStore.LoadInternal(corporateSaved.Id,"synthetic-corporate"));
    var corporateLoaded=mixedStore.LoadInternal(corporateSaved.Id,"synthetic-corporate");
    Check(corporateLoaded.Version==7&&corporateLoaded.CorporateActions.Single().Rows.SequenceEqual(historyBasis.Rows)&&corporateLoaded.GeneralComparison!.ClosingUnit==50&&corporateLoaded.Replay().History.Result.General.YenCost==2500,"corporate SQLite round trip and verified basis");
    Reject(()=>mixedStore.LoadInternal(corporateSaved.Id,"other-customer"),"corporate SQLite customer isolation");
    var comparedSaved=mixedStore.SaveInternal(mixedCompared);
    var comparedLoaded=mixedStore.LoadInternal(comparedSaved.Id,"synthetic-mixed");
    Check(comparedLoaded.GeneralComparison!.Rows.SequenceEqual(mixedCompared.GeneralComparison!.Rows)&&comparedLoaded.GeneralComparison.Checkpoints.SequenceEqual(mixedCompared.GeneralComparison.Checkpoints),"mixed saved general comparison SQLite replay");
    var externalComparedSaved=mixedStore.SaveExternal(externalCompared);
    Check(mixedStore.LoadExternal(externalComparedSaved.Id,"synthetic-external-manual").GeneralComparison!.ClosingUnit==100,"external saved general comparison SQLite replay");
    var nextSpecialSaved=mixedStore.SaveExternal(nextSpecial);
    var priorRef=new SpecialHistoryRef(comparedSaved.Id,SpecialHistoryKind.Internal);
    var nextRef=new SpecialHistoryRef(nextSpecialSaved.Id,SpecialHistoryKind.External);
    var previewAnnual=mixedStore.PrepareSpecialAnnual("synthetic-mixed",priorRef,nextRef);
    Check(previewAnnual.Comparison.YenCost==9100&&mixedStore.ListSpecialAnnual().Count==0,"special annual preview does not save");
    var annualSaved=mixedStore.SaveSpecialAnnual("synthetic-mixed",priorRef,nextRef);
    var annualStore=new WorkStore(Path.Combine(externalStoreDir,"mixed-fixture.sqlite"));
    StoredPayloadDuplicateFixture.Run(Path.Combine(externalStoreDir,"mixed-fixture.sqlite"),"special_annual",annualSaved.Id,"Previous","Id",()=>annualStore.LoadSpecialAnnual(annualSaved.Id,"synthetic-mixed"));
    var annualLoaded=annualStore.LoadSpecialAnnual(annualSaved.Id,"synthetic-mixed");
    Check(annualLoaded.Previous==priorRef&&annualLoaded.Next==nextRef&&annualLoaded.Plan.GeneralComparisonOpeningYen==7900&&annualLoaded.Plan.Comparison.YenCost==9100&&annualLoaded.Plan.Comparison.ClosingUnit==114,"special annual linked SQLite replay");
    Reject(()=>annualStore.LoadSpecialAnnual(annualSaved.Id,"different"),"special annual wrong customer");
    Reject(()=>annualStore.SaveSpecialAnnual("synthetic-mixed",nextRef,priorRef),"special annual backwards year rejected");
    var thirdDay=new DateOnly(2027,7,1);
    var thirdNative=nextSpecialNative with {
        Securities=[nextSpecialNative.Securities[0] with {Opening=140,Closing=145}],
        Rows=[inLeg with {Row=301,Buy=5,TradeDate=null,SettlementDate=thirdDay}],
        Holdings=[nextSpecialNative.Holdings[^1],nextSpecialNative.Holdings[^1] with {Date=new(2027,12,31),Quantity=145}],
        Checks=[new(new(2027,12,31),"X",140,5,145,140,5,145)]};
    var nextResult=nextSpecial.Replay().Result;
    var third=ExternalSnapshot.CaptureWithFx("synthetic-mixed",thirdNative,"X",nextResult.General,nextResult.Specific,
        [new ExternalBasis(301,thirdDay,600,"third synthetic basis","third synthetic counterparty")],[],true);
    var thirdSaved=annualStore.SaveExternal(third);
    var thirdAnnual=annualStore.SaveSpecialAnnual("synthetic-mixed",new(annualSaved.Id,SpecialHistoryKind.Annual),new(thirdSaved.Id,SpecialHistoryKind.External));
    var thirdLoaded=annualStore.LoadSpecialAnnual(thirdAnnual.Id,"synthetic-mixed");
    Check(thirdLoaded.Plan.GeneralComparisonOpeningYen==9100&&thirdLoaded.Plan.Comparison.Quantity==85&&thirdLoaded.Plan.Comparison.YenCost==9700&&thirdLoaded.Plan.Comparison.ClosingUnit==115&&annualStore.ListSpecialAnnual().Count==2,"special annual three years exact carried comparison");
    var annualBook=annualStore.BuildSpecialAnnualReport(thirdAnnual.Id,"synthetic-mixed");
    Check(annualBook.Pages[0].Rows.Single(x=>x[0]=="期首商品別円貨簿価")[1]=="9,100"&&annualBook.Pages.All(x=>x.Scope.StartsWith("一般口座のみ")),"special annual carry report basis");
    using(var annualStream=new MemoryStream()){ReferenceReports.WriteExcel(annualBook,annualStream);Check(annualStream.Length>0,"special annual A4 Excel");}
    var thirdReference=new SpecialHistoryRef(thirdAnnual.Id,SpecialHistoryKind.Annual);
    var expectedThird=new ExpectedSpecialGeneral(new(2026,12,31),new(2027,12,31),new(2027,12,31),1,0,85,9700,115,0,0);
    bool Matched(AcceptanceResult x)=>x.Steps.Any(s=>s.Check=="INDEPENDENT_VALUES_MATCH"&&s.Status=="PASS");
    var expectedMixed=new ExpectedSpecialGeneral(new(2025,1,1),new(2025,12,31),new(2025,12,31),1,0,70,7900,113,1140,360);
    Check(Matched(annualStore.CompareSpecialExpected("synthetic-mixed",priorRef,expectedMixed,true)),"mixed independent general values");
    var expectedExternal=new ExpectedSpecialGeneral(new(2025,1,1),new(2025,12,31),new(2025,12,31),1,0,50,5000,100,1000,453);
    var externalReference=new SpecialHistoryRef(externalComparedSaved.Id,SpecialHistoryKind.External);
    Check(Matched(annualStore.CompareSpecialExpected("synthetic-external-manual",externalReference,expectedExternal,true)),"external foreign independent general values");
    Check(!Matched(annualStore.CompareSpecialExpected("synthetic-mixed",priorRef,expectedMixed with {SaleCost=1139},true)),"mixed independent sale basis mismatch");
    var compareThird=annualStore.CompareSpecialExpected("synthetic-mixed",thirdReference,expectedThird,true);
    Check(Matched(compareThird)&&compareThird.Steps.Single(s=>s.Check=="TAX_ACCEPTANCE").Status=="NOT_RUN","special annual independent exact values without tax claim");
    Check(!compareThird.Text.Contains("9700")&&!compareThird.Text.Contains("synthetic-mixed")&&!compareThird.Text.Contains("2027"),"special anonymous diagnostic excludes customer dates and amounts");
    Check(!Matched(annualStore.CompareSpecialExpected("synthetic-mixed",thirdReference,expectedThird with {Unit=116},true)),"special independent unit mismatch");
    Check(!Matched(annualStore.CompareSpecialExpected("synthetic-mixed",thirdReference,expectedThird with {Gain=1},true)),"special independent gain mismatch");
    Check(!Matched(annualStore.CompareSpecialExpected("synthetic-mixed",thirdReference,expectedThird with {Quote=100},true)),"special independent quantity unit mismatch");
    Check(!Matched(annualStore.CompareSpecialExpected("synthetic-mixed",thirdReference,expectedThird with {AsOf=new(2027,7,1)},true)),"special independent checkpoint mismatch");
    Check(!Matched(annualStore.CompareSpecialExpected("synthetic-mixed",thirdReference,expectedThird,false)),"special independent confirmation required");
    Check(!Matched(annualStore.CompareSpecialExpected("wrong",thirdReference,expectedThird,true)),"special independent wrong customer rejected");
    var specialContext=annualStore.SpecialExpectedInfo("synthetic-mixed",thirdReference);
    Check(specialContext.Start==expectedThird.Start&&specialContext.End==expectedThird.End&&specialContext.Quote==1,"special independent verified context");
    Check(!Matched(annualStore.CompareSpecialExpected("synthetic-mixed",nextRef,expectedThird,true)),"special independent unsaved comparison rejected");
    // Cross-workflow annual chain: special 2025 -> ordinary 2026 -> external 2027.
    var bridgeNative=nextSpecialNative with {Rows=[nextSpecialNative.Rows[0] with {Kind="買",TradeDate=nextMoveDay,SettlementDate=nextMoveDay,YenAmount=1200}]};
    var bridgePreview=NativeCalculation.Prepare(bridgeNative,["X"],true);
    var bridgeKey=Scope.Keys(bridgePreview).Single();
    var bridgeSelection=Scope.Select(bridgePreview,nextMoveDay,nextMoveDay,[bridgeKey]);
    var bridgeOpenings=new Dictionary<AccountKey,Opening>{{new(bridgeKey,Account.General),mixedSnapshot.ClosingGeneral},{new(bridgeKey,Account.Specific),mixedSnapshot.ClosingSpecific}};
    var bridgeWork=WorkSnapshot.Capture("synthetic-mixed",bridgePreview,bridgeSelection,bridgeOpenings,[],new Dictionary<(string,int),FxOverride>());
    var ordinarySaved=annualStore.Save(bridgeWork);
    var ordinaryRef=new SpecialHistoryRef(ordinarySaved.Id,SpecialHistoryKind.Ordinary);
    var ordinaryPlan=annualStore.PrepareSpecialAnnual("synthetic-mixed",priorRef,ordinaryRef);
    Check(ordinaryPlan.GeneralComparisonOpeningYen==7900&&ordinaryPlan.Comparison.YenCost==9100&&ordinaryPlan.Comparison.ClosingUnit==114,"special to ordinary annual carry");
    var ordinaryAnnual=annualStore.SaveSpecialAnnual("synthetic-mixed",priorRef,ordinaryRef);
    var crossAnnual=annualStore.SaveSpecialAnnual("synthetic-mixed",new(ordinaryAnnual.Id,SpecialHistoryKind.Annual),new(thirdSaved.Id,SpecialHistoryKind.External));
    Check(annualStore.LoadSpecialAnnual(crossAnnual.Id,"synthetic-mixed").Plan.Comparison.YenCost==9700,"special ordinary special linked SQLite replay");
    Check(annualStore.BuildSpecialAnnualReport(ordinaryAnnual.Id,"synthetic-mixed").Pages[0].Rows.Single(x=>x[0]=="期首商品別円貨簿価")[1]=="7,900","ordinary annual report carry");
    Reject(()=>bridgeWork.WithBasis(new(bridgeKey,Account.General),mixedRule,true),"ordinary independent shares basis rejects fractional opening yen");
    // An independently confirmed integer opening is a separate scenario, not
    // an implicit rounding of the existing reference carry.
    var independentOpenings=new Dictionary<AccountKey,Opening>(bridgeOpenings);
    independentOpenings[new(bridgeKey,Account.General)]=new(70,7901,7901);
    var independentOrdinary=WorkSnapshot.Capture("synthetic-mixed",bridgePreview,bridgeSelection,independentOpenings,[],new Dictionary<(string,int),FxOverride>())
        .WithBasis(new(bridgeKey,Account.General),mixedRule,true);
    var independentOrdinarySaved=annualStore.Save(independentOrdinary);
    var independentOrdinaryRef=new SpecialHistoryRef(independentOrdinarySaved.Id,SpecialHistoryKind.Ordinary);
    var independentClosing=independentOrdinary.Result.Accounts.Single(a=>a.Key.Account==Account.General);
    var independentThird=ExternalSnapshot.CaptureWithFx("synthetic-mixed",thirdNative,"X",
        new(independentClosing.Quantity,independentClosing.ForeignCost,independentClosing.YenCost),nextResult.Specific,
        [new ExternalBasis(301,thirdDay,600,"independent third basis","independent third counterparty")],[],true);
    var independentThirdSaved=annualStore.SaveExternal(independentThird);
    var independentThirdRef=new SpecialHistoryRef(independentThirdSaved.Id,SpecialHistoryKind.External);
    var ordinaryToSpecial=annualStore.PrepareSpecialAnnual("synthetic-mixed",independentOrdinaryRef,independentThirdRef);
    Check(ordinaryToSpecial.GeneralComparisonOpeningYen==9101&&ordinaryToSpecial.Comparison.Quantity==85&&ordinaryToSpecial.Comparison.YenCost==9701,"standalone ordinary to special carry");
    var independentLink=annualStore.SaveSpecialAnnual("synthetic-mixed",independentOrdinaryRef,independentThirdRef);
    Check(annualStore.LoadSpecialAnnual(independentLink.Id,"synthetic-mixed").Plan.Comparison.YenCost==9701,"ordinary to special persisted replay");
    var options=annualStore.SpecialAnnualOptions("synthetic-mixed");
    Check(options.Any(x=>x.Reference==ordinaryRef&&!x.CanBePrevious&&x.CanBeNext)&&options.Any(x=>x.Reference==independentOrdinaryRef&&x.CanBePrevious&&x.CanBeNext),"ordinary eligible annual history options");
    Reject(()=>annualStore.PrepareSpecialAnnual("synthetic-mixed",ordinaryRef,new(thirdSaved.Id,SpecialHistoryKind.External)),"ordinary prior saved comparison required");
    Reject(()=>annualStore.PrepareSpecialAnnual("different",priorRef,ordinaryRef),"cross annual wrong customer rejected");
    Reject(()=>annualStore.PrepareSpecialAnnual("synthetic-mixed",priorRef,independentOrdinaryRef),"independent ordinary opening cannot replace carried amount");
    Reject(()=>annualStore.PrepareSpecialAnnual("synthetic-mixed",independentOrdinaryRef,new(thirdSaved.Id,SpecialHistoryKind.External)),"independent ordinary next reference opening mismatch");
    NativePreview RenameBatchSecurity(NativePreview p)=>p with {
        Securities=p.Securities.Select(x=>x with {Code="Y",Name="Synthetic second fund"}).ToArray(),
        Rows=p.Rows.Select(x=>x with {Code="Y",Name="Synthetic second fund"}).ToArray(),
        Holdings=p.Holdings.Select(x=>x with {Code="Y",Name="Synthetic second fund"}).ToArray(),
        Checks=p.Checks.Select(x=>x with {Code="Y"}).ToArray()};
    var secondPrior=InternalSnapshot.Capture("synthetic-mixed",RenameBatchSecurity(mixedNative),"Y",g0,s0,internalInputs,[],true,external:[mixedBasis]).WithGeneralComparison(mixedRule);
    var secondNext=ExternalSnapshot.CaptureWithFx("synthetic-mixed",RenameBatchSecurity(nextSpecialNative),"Y",secondPrior.ClosingGeneral,secondPrior.ClosingSpecific,[nextSpecialBasis],[],true);
    var secondPriorSaved=annualStore.SaveInternal(secondPrior);
    var secondNextSaved=annualStore.SaveExternal(secondNext);
    var batchPairs=new SpecialAnnualPair[]{new(priorRef,ordinaryRef),new(new(secondPriorSaved.Id,SpecialHistoryKind.Internal),new(secondNextSaved.Id,SpecialHistoryKind.External))};
    int beforeBatch=annualStore.ListSpecialAnnual().Count;
    var batchPreview=annualStore.PrepareSpecialAnnualBatch("synthetic-mixed",batchPairs);
    Check(batchPreview.Length==2&&batchPreview.Select(x=>x.Code).SequenceEqual(new[]{"X","Y"})&&batchPreview.All(x=>x.YenCost==9100&&x.Quantity==80&&x.Unit==114),"multi security annual preview exact per-security values");
    Check(annualStore.ListSpecialAnnual().Count==beforeBatch,"multi security preview read only");
    Reject(()=>annualStore.SaveSpecialAnnualBatch("synthetic-mixed",batchPairs,false),"multi security confirmation required");
    Reject(()=>annualStore.SaveSpecialAnnualBatch("synthetic-mixed",[batchPairs[0],new(priorRef,nextRef)],true),"multi security duplicate previous rejected");
    Reject(()=>annualStore.SaveSpecialAnnualBatch("synthetic-mixed",[batchPairs[0],new(independentOrdinaryRef,independentThirdRef)],true),"multi security duplicate code or year rejected");
    Reject(()=>annualStore.SaveSpecialAnnualBatch("synthetic-mixed",[batchPairs[0],new(batchPairs[1].Previous,nextRef)],true),"multi security crossed security rejected");
    Check(annualStore.ListSpecialAnnual().Count==beforeBatch,"invalid multi security batch saves nothing");
    // Force the second insert to fail, proving the first insert rolls back too.
    using(var batchDb=new Microsoft.Data.Sqlite.SqliteConnection("Data Source="+Path.Combine(externalStoreDir,"mixed-fixture.sqlite")+";Pooling=False"))
    {
        batchDb.Open();using var cmd=batchDb.CreateCommand();
        cmd.CommandText="CREATE TRIGGER synthetic_batch_abort BEFORE INSERT ON special_annual WHEN (SELECT COUNT(*) FROM special_annual)>="+(beforeBatch+1)+" BEGIN SELECT RAISE(ABORT,'synthetic second insert failure'); END;";
        cmd.ExecuteNonQuery();
        bool failed=false;
        try{_=annualStore.SaveSpecialAnnualBatch("synthetic-mixed",batchPairs,true);}
        catch(Microsoft.Data.Sqlite.SqliteException){failed=true;}
        Check(failed&&annualStore.ListSpecialAnnual().Count==beforeBatch,"multi security second insert rollback");
        cmd.CommandText="DROP TRIGGER synthetic_batch_abort";cmd.ExecuteNonQuery();
    }
    var batchSaved=annualStore.SaveSpecialAnnualBatch("synthetic-mixed",batchPairs,true);
    Check(batchSaved.Length==2&&annualStore.ListSpecialAnnual().Count==beforeBatch+2&&batchSaved.All(x=>annualStore.LoadSpecialAnnual(x.Id,"synthetic-mixed").Plan.Comparison.YenCost==9100),"multi security atomic saved replay");
    var batchHoldingKeys=Scope.Keys(batchHolding);
    var batchHoldingSelection=Scope.Select(batchHolding,batchRange.Start,batchRange.End,batchHoldingKeys);
    var batchHoldingOpenings=new Dictionary<AccountKey,Opening>();
    foreach(var batchHoldingSecurityKey in batchHoldingKeys)
    {
        var unit=batchHoldingSecurityKey.Name.EndsWith("[Z]")?200m:300m;
        batchHoldingOpenings.Add(new(batchHoldingSecurityKey,Account.General),new(40,40*unit,40*unit));
        batchHoldingOpenings.Add(new(batchHoldingSecurityKey,Account.Specific),new(60,9000,9000));
    }
    var batchHoldingSnapshot=WorkSnapshot.Capture("synthetic-batch-holding",batchHolding,batchHoldingSelection,batchHoldingOpenings,[],new Dictionary<(string,int),FxOverride>());
    foreach(var batchHoldingSecurityKey in batchHoldingKeys)
        batchHoldingSnapshot=batchHoldingSnapshot.WithBasis(new(batchHoldingSecurityKey,Account.General),new(BasisProfile.GeneralShares,1,0),true);
    Check(WorkStore.VerifyMemoryRoundTrip(batchHoldingSnapshot),"batch holding SQLite replay");
    annualStore.Save(batchHoldingSnapshot);
    var batchHoldingOptions=annualStore.CustomerGeneralUnitOptions("synthetic-batch-holding");
    Check(batchHoldingOptions.Count()==2&&batchHoldingOptions.All(x=>x.Choice.Ready&&x.Quantity==40)&&batchHoldingOptions.Select(x=>x.Unit).Order().SequenceEqual(new decimal?[]{200,300}),"batch holding general units exclude specific cost");
    var batchHoldingBook=annualStore.BuildCustomerGeneralUnitReport("synthetic-batch-holding",initialZeroEnd,batchHoldingOptions.Select(x=>x.Choice).ToArray());
    Check(batchHoldingBook.Pages.Sum(x=>x.Rows.Length)==2&&batchHoldingBook.Pages.All(x=>x.Scope.StartsWith("一般口座のみ")),"batch holding general-only A4 report");
    Check(batchHoldingBook.Pages.All(x=>x.Scope.Contains("対象2件・範囲確認2件・要確認0件")&&x.Scope.Contains("口座別残高は別途確認")),"general units report persists quantity coverage without basis certification");
    using(var batchHoldingExcel=new MemoryStream()){ReferenceReports.WriteExcel(batchHoldingBook,batchHoldingExcel);Check(batchHoldingExcel.Length>0,"batch holding Excel output");}
    var initialHoldingSaved=annualStore.Save(initialHoldingSnapshot);
    var initialHoldingOption=annualStore.CustomerGeneralUnitOptions("synthetic-holding").Single();
    Check(initialHoldingOption.Choice.Reference.Id==initialHoldingSaved.Id&&initialHoldingOption.Choice.Ready&&initialHoldingOption.AsOf==initialZeroEnd&&initialHoldingOption.Quantity==40&&initialHoldingOption.YenCost==8000&&initialHoldingOption.Unit==200,"initial holding general-only verified checkpoint listing");
    var initialHoldingBook=annualStore.BuildCustomerGeneralUnitReport("synthetic-holding",initialZeroEnd,[initialHoldingOption.Choice]);
    Check(initialHoldingBook.Pages.Count==1&&initialHoldingBook.Pages[0].Rows.Length==1&&initialHoldingBook.Pages[0].Scope.StartsWith("一般口座のみ"),"initial holding A4 general-only report");
    using(var initialHoldingExcel=new MemoryStream()){ReferenceReports.WriteExcel(initialHoldingBook,initialHoldingExcel);Check(initialHoldingExcel.Length>0,"initial holding Excel export");}
    Reject(()=>annualStore.PrepareCustomerGeneralUnits("synthetic-holding",initialZeroEnd.AddDays(-1),[initialHoldingOption.Choice]),"initial holding cannot project unit date");
    // Actual synthetic SQLite append between user review and publication.
    // A new unselected holding changes coverage without changing the original
    // selected history ID, and the prior choice-only API accepts that change.
    const string reviewCustomer="synthetic-reviewed-holding";
    annualStore.Save(initialHoldingSnapshot with {CustomerCode=reviewCustomer});
    var reviewOption=annualStore.CustomerGeneralUnitOptions(reviewCustomer).Single();
    var reviewRows=annualStore.PrepareCustomerGeneralUnits(reviewCustomer,initialZeroEnd,[reviewOption.Choice]);
    var reviewInventory=annualStore.CustomerGeneralUnitInventory(reviewCustomer,initialZeroEnd,reviewRows);
    Check(reviewInventory.Length==1&&reviewInventory[0].Status=="選択済・全口座数量範囲内","review actual one holding before concurrent append");
    var reviewedBook=annualStore.BuildReviewedCustomerGeneralUnitReport(reviewCustomer,initialZeroEnd,reviewRows,reviewInventory);
    Check(reviewedBook.Pages.All(x=>x.Scope.Contains("対象1件・範囲確認1件・要確認0件")),"unchanged review can publish");
    foreach(var altered in new[]{reviewRows[0] with {Quantity=41},reviewRows[0] with {YenCost=8001},
        reviewRows[0] with {Unit=201},reviewRows[0] with {Quote=100},reviewRows[0] with {Decimals=1},
        reviewRows[0] with {Status="synthetic stale status"}})
        Reject(()=>annualStore.BuildReviewedCustomerGeneralUnitReport(reviewCustomer,initialZeroEnd,[altered],reviewInventory),"changed reviewed row refuses publication");
    Reject(()=>annualStore.BuildReviewedCustomerGeneralUnitReport(reviewCustomer,initialZeroEnd,reviewRows,[]),"missing reviewed inventory refuses publication");
    Reject(()=>annualStore.BuildReviewedCustomerGeneralUnitReport(reviewCustomer,initialZeroEnd,reviewRows,
        [reviewInventory[0] with {TotalQuantity=99}]),"changed reviewed inventory quantity refuses publication");
    // Real supported save of a new, fully validated original source, through a
    // distinct store connection. No tampered or raw customer data is required.
    var peerReviewStore=new WorkStore(Path.Combine(externalStoreDir,"mixed-fixture.sqlite"));
    peerReviewStore.Save(batchHoldingSnapshot with {CustomerCode=reviewCustomer});
    var choiceOnlyBook=annualStore.BuildCustomerGeneralUnitReport(reviewCustomer,initialZeroEnd,[reviewOption.Choice]);
    Check(choiceOnlyBook.Pages.All(x=>x.Scope.Contains("対象2件・範囲確認1件・要確認1件")),"choice-only report can silently publish different inventory");
    Reject(()=>annualStore.BuildReviewedCustomerGeneralUnitReport(reviewCustomer,initialZeroEnd,reviewRows,reviewInventory),"stale confirmation held after valid peer append");
    var newReviewRows=annualStore.PrepareCustomerGeneralUnits(reviewCustomer,initialZeroEnd,[reviewOption.Choice]);
    var newReviewInventory=annualStore.CustomerGeneralUnitInventory(reviewCustomer,initialZeroEnd,newReviewRows);
    Check(newReviewRows.SequenceEqual(reviewRows)&&newReviewInventory.Length==2,"unchanged selected history does not certify new inventory");
    var newReviewedBook=annualStore.BuildReviewedCustomerGeneralUnitReport(reviewCustomer,initialZeroEnd,newReviewRows,newReviewInventory);
    using(var reviewedOutput=new MemoryStream())
    {
        ReferenceReports.WriteExcel(newReviewedBook,reviewedOutput);reviewedOutput.Position=0;
        using var reviewWorkbook=new XLWorkbook(reviewedOutput);
        Check(reviewWorkbook.Worksheet(1).Cell(4,1).GetString().Contains("対象2件・範囲確認1件・要確認1件"),"fresh review publishes current warning in actual XLSX");
    }

    var unitOptions=annualStore.CustomerGeneralUnitOptions("synthetic-mixed");
    var selectedUnits=batchSaved.Select(x=>unitOptions.Single(y=>y.Choice.Reference==new SpecialHistoryRef(x.Id,SpecialHistoryKind.Annual)).Choice).ToArray();
    var unitRows=annualStore.PrepareCustomerGeneralUnits("synthetic-mixed",new(2026,12,31),selectedUnits);
    Check(unitRows.Length==2&&unitRows.All(x=>x.Quantity==80&&x.YenCost==9100&&x.Unit==114&&x.Quote==1),"customer general units across annual histories");
    var unitBook=annualStore.BuildCustomerGeneralUnitReport("synthetic-mixed",new(2026,12,31),selectedUnits);
    Check(unitBook.Pages.Count==1&&unitBook.Pages[0].Rows.Length==2&&unitBook.Pages.All(x=>x.Scope.StartsWith("一般口座のみ")),"customer unit A4 report scope");
    using(var unitStream=new MemoryStream()){ReferenceReports.WriteExcel(unitBook,unitStream);Check(unitStream.Length>0,"customer unit Excel output");}
    Reject(()=>annualStore.PrepareCustomerGeneralUnits("synthetic-mixed",new(2025,12,31),selectedUnits),"customer units wrong checkpoint");
    Reject(()=>annualStore.PrepareCustomerGeneralUnits("wrong",new(2026,12,31),selectedUnits),"customer units wrong customer");
    var duplicateChoice=unitOptions.Single(x=>x.Choice.Reference==new SpecialHistoryRef(ordinaryAnnual.Id,SpecialHistoryKind.Annual)).Choice;
    Reject(()=>annualStore.PrepareCustomerGeneralUnits("synthetic-mixed",new(2026,12,31),[selectedUnits[0],duplicateChoice]),"customer units duplicate security history");
    var ordinaryMissing=unitOptions.Single(x=>x.Choice.Reference==ordinaryRef);
    Check(!ordinaryMissing.Choice.Ready&&ordinaryMissing.Unit==null,"customer units no inferred product rule");
    Reject(()=>annualStore.PrepareCustomerGeneralUnits("synthetic-mixed",new(2026,12,31),[ordinaryMissing.Choice]),"customer units missing comparison rejected");
    var ordinaryReady=unitOptions.Single(x=>x.Choice.Reference==independentOrdinaryRef);
    Check(ordinaryReady.AsOf==new DateOnly(2026,12,31)&&ordinaryReady.Choice.Ready&&ordinaryReady.YenCost==9101,"customer units ordinary checkpoint not last trade date");
    var mixedUnit=unitOptions.Single(x=>x.Choice.Reference==priorRef);
    Check(mixedUnit.YenCost==7900&&mixedUnit.Unit==113&&mixedUnit.Quantity==70,"customer units mixed history no specific account aggregation");
    var inventoryInternalCustomer="synthetic-inventory-internal";
    annualStore.SaveInternal(mixedCompared with {CustomerCode=inventoryInternalCustomer});
    var inventoryInternalRows=annualStore.CustomerGeneralUnitOptions(inventoryInternalCustomer);
    var inventoryInternal=annualStore.CustomerGeneralUnitInventory(inventoryInternalCustomer,new(2025,12,31),inventoryInternalRows).Single();
    Check(inventoryInternal.Code=="X"&&inventoryInternal.TotalQuantity==130&&inventoryInternal.Status=="選択済・全口座数量範囲内","customer inventory includes internal-only native source");
    Check(annualStore.CustomerGeneralUnitInventory(inventoryInternalCustomer,new(2025,12,31),[]).Single().Status.StartsWith("未照合"),"customer inventory includes unselected internal holding");
    var inventoryExternalCustomer="synthetic-inventory-external";
    annualStore.SaveExternal(nextSpecial with {CustomerCode=inventoryExternalCustomer});
    var inventoryExternal=annualStore.CustomerGeneralUnitInventory(inventoryExternalCustomer,new(2026,12,31),[]).Single();
    Check(inventoryExternal.Code=="X"&&inventoryExternal.TotalQuantity==140&&inventoryExternal.Status.StartsWith("未照合"),"customer inventory includes external-only native source");
    Check(annualStore.CustomerGeneralUnitInventory(inventoryExternalCustomer,new(2025,12,31),[]).Single().TotalQuantity==130,"customer inventory uses matching dated special source only");
    Check(annualStore.CustomerGeneralUnitInventory("synthetic-inventory-other",new(2026,12,31),[]).Length==0,"customer inventory cannot use another customer's special source");

    // Corrupt a predecessor, not the leaf: subsequent years must fail closed.
    using(var chainDb=new Microsoft.Data.Sqlite.SqliteConnection("Data Source="+Path.Combine(externalStoreDir,"mixed-fixture.sqlite")+";Pooling=False"))
    {chainDb.Open();using var cmd=chainDb.CreateCommand();cmd.CommandText="UPDATE special_annual SET digest='bad' WHERE id=$id";cmd.Parameters.AddWithValue("$id",annualSaved.Id.ToString("D"));cmd.ExecuteNonQuery();}
    Reject(()=>annualStore.LoadSpecialAnnual(thirdAnnual.Id,"synthetic-mixed"),"special annual damaged predecessor blocks leaf");
    Reject(()=>annualStore.BuildSpecialAnnualReport(thirdAnnual.Id,"synthetic-mixed"),"special annual damaged predecessor blocks report");
    Check(!Matched(annualStore.CompareSpecialExpected("synthetic-mixed",thirdReference,expectedThird,true)),"special independent damaged predecessor blocks comparison");
    var mixedSaved=mixedStore.SaveInternal(mixedSnapshot);
    var mixedLoaded=new WorkStore(Path.Combine(externalStoreDir,"mixed-fixture.sqlite")).LoadInternal(mixedSaved.Id,"synthetic-mixed");
    Check(mixedLoaded.ExternalBases.SequenceEqual(mixedSnapshot.ExternalBases)&&mixedLoaded.Replay().History.Result.General==mixedSnapshot.ClosingGeneral,"mixed SQLite exact replay");
    var extStore=new WorkStore(Path.Combine(externalStoreDir,"fixture.sqlite"));
    var normalSaved=extStore.Save(WorkSnapshot.Capture("customer-A",refPreview,refSelection,refOpen,[new(new(2025,1,6),"USD",150,148,149),new(new(2025,1,7),"USD",152,150,151)],refOverrides));
    var extSnapshot=ExternalSnapshot.Capture("customer-A",externalPreview,"X",g0,new(0,0,0),externalInputs,true);
    WorkStoreCaptureFixture.External(extSnapshot);
    StoredTradeCountFixture.External(extSnapshot);
    var extSaved=extStore.SaveExternal(extSnapshot);
    var extReopen=new WorkStore(Path.Combine(externalStoreDir,"fixture.sqlite"));
    Check(extReopen.ListExternal().Count==1 && extReopen.List().Count==1,"external and normal histories separated");
    var extLoaded=extReopen.LoadExternal(extSaved.Id,"customer-A");
    Check(extLoaded.Audit.SequenceEqual(extSnapshot.Audit) && extLoaded.Bases.SequenceEqual(externalInputs) && extLoaded.Replay().Result.General==new Opening(50,5000,5000),"external snapshot exact replay");
    Reject(()=>extReopen.LoadExternal(extSaved.Id,"customer-B"),"external customer mismatch rejected");
    Reject(()=>extStore.SaveExternal(extSnapshot with {Audit=[]}),"external altered result rejected");
    Check(extStore.ListExternal().Count==1 && extReopen.Load(normalSaved.Id,"customer-A").Result.Accounts.Count==2,"external failure preserves normal and special history");
    using(var db=new Microsoft.Data.Sqlite.SqliteConnection("Data Source="+Path.Combine(externalStoreDir,"fixture.sqlite")+";Pooling=False"))
    {db.Open();using var cmd=db.CreateCommand();cmd.CommandText="UPDATE external_work SET digest='bad'";cmd.ExecuteNonQuery();}
    Reject(()=>extReopen.LoadExternal(extSaved.Id,"customer-A"),"external corrupted digest rejected");
    var moveSnapshot=InternalSnapshot.Capture("customer-A",missingInternalYen,"X",new(20,20,2000),new(100,100,12000),[internalInputs[0] with {ForeignCost=40}],
        [new(internalFxDay,"USD",151,149,150),new(internalFxDay.AddDays(5),"USD",160,158,159)],true);
    Check(moveSnapshot.Quotes.Length==1&&moveSnapshot.Rates.Single().Yen==1490,"internal snapshot only applied date quotes");
    WorkStoreCaptureFixture.Internal(moveSnapshot);
    StoredTradeCountFixture.Internal(moveSnapshot);
    var moveSaved=extStore.SaveInternal(moveSnapshot);
    var moveLoaded=extReopen.LoadInternal(moveSaved.Id,"customer-A");
    Check(moveLoaded.Bases.SequenceEqual(moveSnapshot.Bases)&&moveLoaded.Rates.SequenceEqual(moveSnapshot.Rates)&&moveLoaded.Details.SequenceEqual(moveSnapshot.Details)&&moveLoaded.Replay().History.Result.Specific==new Opening(60,60,7200),"internal exact persisted FX and transfer replay");
    var moveBook=ReferenceReports.BuildInternal(moveLoaded);
    Check(moveBook.Pages.Count==2&&moveBook.Pages[1].Rows.Length==2&&moveBook.Pages[0].Rows.Single(x=>x[0]=="期末円貨取得費")[2]=="7,200"&&moveBook.Pages[0].Headers.SequenceEqual(new[]{"項目","一般口座","特定口座"}),"internal report account separated summary");
    Check(moveBook.Pages[1].Rows[0][1].Contains("為替再換算なし")&&moveBook.Pages[1].Rows[0][2].Contains("損益 —")&&moveBook.Pages[1].Rows[0][3].Contains("confirmed internal basis"),"internal report transfer provenance no realized gain");
    Check(moveBook.Pages[1].Rows[0][0].Split('\n').Length==5&&moveBook.Pages[1].Rows[0][1].Split('\n').Last()=="為替再換算なし"&&
        moveBook.Pages[1].Rows[0][2].Split('\n').Length==8&&moveBook.Pages[1].Rows[0][3].Split('\n').Last()=="取得費：confirmed internal basis"&&
        moveBook.Pages[1].Rows[1][1].Split('\n').Contains("TTB 149"),"internal report field separators are actual newlines before pagination");
    var moveHistory=moveLoaded.Replay().History.Result;
    var moveDetails=moveBook.Pages.Skip(1).SelectMany(page=>page.Rows).ToArray();
    string ExpectedUnit(Opening balance)=>balance.Quantity==0?"—":
        decimal.Divide(balance.YenCost,balance.Quantity).ToString("#,##0.############################",System.Globalization.CultureInfo.InvariantCulture);
    Check(moveDetails.Length==moveHistory.Details.Count&&moveDetails.Zip(moveHistory.Details).All(pair=>
        pair.First[0].Split('\n').Contains("一般円単価 "+ExpectedUnit(pair.Second.General))&&
        pair.First[0].Split('\n').Contains("特定円単価 "+ExpectedUnit(pair.Second.Specific))),
        "internal detail unit uses each post-event own-account balance, not closing or market rate");
    Check(moveBook.Pages[0].Rows.Single(row=>row[0]=="1数量単位あたり参考単価（円）")
        .SequenceEqual(new[]{"1数量単位あたり参考単価（円）",ExpectedUnit(moveHistory.General),ExpectedUnit(moveHistory.Specific)})&&
        moveBook.Mode.Contains("円単価は表示精度内の近似を含む")&&moveBook.Pages.Skip(1).All(page=>page.Scope.Contains("1数量単位")),
        "internal report and closing unit consistent with reference-only meaning");
    Check(ReferenceReports.PerQuantityYen(new Opening(0,0,0))=="—"&&
        ReferenceReports.PerQuantityYen(new Opening(2m,2m,0.0000000000000000000000000001m))=="表示精度未満"&&
        ReferenceReports.PerQuantityYen(new Opening(0.1m,0.1m,decimal.MaxValue))=="表示範囲超過"&&
        ReferenceReports.PerQuantityYen(new Opening(3m,3m,1m))=="0.3333333333333333333333333333",
        "shared reference display preserves zero, tiny, overflow and repeating ratio distinctions");
    // Both accounts have long repeating-decimal balances after partial sales.
    // Keep one row per event and all existing balance/evidence lines within A4.
    var denseInput=internalForeign with {
        Securities=[internalForeign.Securities[0] with {TradeCount=4,Opening=14,Closing=12}],
        Rows=[internalForeign.Rows[0] with {Sell=1},internalForeign.Rows[1] with {Buy=1},
              internalForeign.Rows[2] with {Sell=1,ForeignAmount=10,YenAmount=2000},
              internalForeign.Rows[2] with {Row=103,Account="特定口座",TradeDate=transferDate.AddDays(3),SettlementDate=transferDate.AddDays(4),Sell=1,ForeignAmount=10,YenAmount=2000,Page="4"}],
        Holdings=[internalForeign.Holdings[0] with {Quantity=14},internalForeign.Holdings[1] with {Quantity=12}],
        Checks=[new(new(2025,12,31),"X",14,-2,12,14,-2,12)]};
    var denseSnapshot=InternalSnapshot.Capture("synthetic-dense-units",denseInput,"X",new(6,99,13500),new(8,102,13902),
        [internalInputs[0] with {ForeignCost=1,YenCost=1}],[],true);
    var denseHistory=denseSnapshot.Replay().History.Result;
    var denseBook=ReferenceReports.BuildInternal(denseSnapshot);
    var denseRows=denseBook.Pages.Skip(1).SelectMany(page=>page.Rows).ToArray();
    Check(denseRows.Length==3&&denseHistory.General.Quantity==6&&denseHistory.Specific.Quantity==6&&
        denseRows[^1][0].Split('\n').Contains("一般円単価 "+ExpectedUnit(denseHistory.General))&&
        denseRows[^1][0].Split('\n').Contains("特定円単価 "+ExpectedUnit(denseHistory.Specific))&&
        denseRows.All(row=>row[2].Split('\n').Length==8),
        "internal repeated decimal partial sales preserve original eight balance lines and both units in one event row");
    using(var denseStream=new MemoryStream()){ReferenceReports.WriteExcel(denseBook,denseStream);Check(denseStream.Length>0,"internal dense account units Excel remains printable");}
    var changingSnapshot=InternalSnapshot.Capture("synthetic-changing-unit",internalBuy,"X",new(20,20,2000),new(100,100,12000),
        [internalInputs[0] with {ForeignCost=40}],[new(internalFxDay,"USD",151,149,150)],true);
    var changingBook=ReferenceReports.BuildInternal(changingSnapshot);
    var changingHistory=changingSnapshot.Replay().History.Result;
    var changingRows=changingBook.Pages.Skip(1).SelectMany(page=>page.Rows).ToArray();
    Check(changingRows.Length==2&&changingHistory.Details[0].General.YenCost==6800m&&changingHistory.General.YenCost==8310m&&
        ExpectedUnit(changingHistory.Details[0].General)!=ExpectedUnit(changingHistory.General)&&
        ExpectedUnit(changingHistory.General)!=ExpectedUnit(changingHistory.Specific)&&
        changingRows[0][0].Split('\n').Contains("一般円単価 "+ExpectedUnit(changingHistory.Details[0].General))&&
        !changingRows[0][0].Split('\n').Contains("一般円単価 "+ExpectedUnit(changingHistory.General))&&
        changingRows[1][0].Split('\n').Contains("一般円単価 "+ExpectedUnit(changingHistory.General))&&
        changingRows.All(row=>row[0].Split('\n').Contains("特定円単価 "+ExpectedUnit(changingHistory.Specific))),
        "internal ordinary buy changes only its own event-time unit, never substitutes closing or opposite account");
    var preservedPath=@"SYN\notes";
    var escapedProof=InternalSnapshot.Capture("synthetic-literal",missingInternalYen,"X",new(20,20,2000),new(100,100,12000),
        [internalInputs[0] with {ForeignCost=40,BasisEvidence=preservedPath}],[new(internalFxDay,"USD",151,149,150)],true);
    var escapedCell=ReferenceReports.BuildInternal(escapedProof).Pages.Skip(1).SelectMany(p=>p.Rows).First()[3];
    Check(escapedCell.Split('\n').Last()=="取得費："+preservedPath,"internal report keeps original backslash-n in evidence data");
    Check(moveBook.Pages[1].Rows[1][1].Contains("TTB 149")&&moveBook.Pages[1].Rows[1][1].Contains("円貨 1,490")&&moveBook.Pages[1].Rows[1][1].Contains("MURC年次公表値"),"internal report exact public FX evidence");
    using(var stream=new MemoryStream())
    {
        ReferenceReports.WriteExcel(moveBook,stream);stream.Position=0;
        using var wb=new XLWorkbook(stream);
        Check(wb.Worksheets.Count==2&&wb.Worksheets.All(ws=>ws.PageSetup.PaperSize==XLPaperSize.A4Paper&&ws.PageSetup.PageOrientation==XLPageOrientation.Portrait),"internal report A4 Excel all pages");
        Check(wb.Worksheets.SelectMany(ws=>ws.CellsUsed()).All(c=>!c.HasFormula)&&wb.Worksheet("P002").Cell("B7").GetString()==moveBook.Pages[1].Rows[1][1],"internal Excel exact literal data");
        Check(wb.Worksheet("P002").Cell("A6").GetString()==moveDetails[0][0]&&
            wb.Worksheet("P002").Cell("A7").GetString()==moveDetails[1][0]&&
            wb.Worksheet("P002").Cell("C6").GetString()==moveDetails[0][2]&&
            wb.Worksheet("P002").Cell("C7").GetString()==moveDetails[1][2]&&
            wb.Worksheets.All(ws=>ws.Cell("A4").GetString().Contains("円単価は表示精度内の近似を含む")),
            "internal Excel retains both event-time unit values and reference-only mode");
    }
    Reject(()=>ReferenceReports.BuildInternal(moveLoaded with {Details=[]}),"internal report rejects inconsistent replay");
    var longMove=InternalSnapshot.Capture("customer-A",missingInternalYen with {Rows=missingInternalYen.Rows.Select(t=>t.Kind=="売"?t with {Source=new string('証',125)}:t).ToArray()},
        "X",new(20,20,2000),new(100,100,12000),[internalInputs[0] with {ForeignCost=40,BasisEvidence=new string('根',100)}],
        [new(internalFxDay,"USD",151,149,150)],true);
    var longBook=ReferenceReports.BuildInternal(longMove);
    Check(longBook.Pages.Count==3&&longBook.Pages.Skip(1).SelectMany(x=>x.Rows).Count()==2&&longBook.Pages[1].Rows[0][3].Contains(new string('根',100))&&longBook.Pages[2].Rows[0][3].Contains(new string('証',125)),"internal report adaptive split retains long evidence");
    using(var stream=new MemoryStream()){ReferenceReports.WriteExcel(longBook,stream);Check(stream.Length>0,"internal adaptive long evidence Excel");}
    Check(extReopen.History().Count==3&&extReopen.History().Single(x=>x.Id==moveSaved.Id).Category=="内部移管","unified history retains existing categories");
    Reject(()=>extReopen.LoadInternal(moveSaved.Id,"customer-B"),"internal customer mismatch rejected");
    Reject(()=>extStore.SaveInternal(moveSnapshot with {Details=[]}),"internal changed calculation rejected");
    Reject(()=>extStore.SaveInternal(moveSnapshot with {Quotes=[]}),"internal absent saved FX rejected");
    Check(extReopen.ListInternal().Count==1&&extReopen.List().Count==1&&extReopen.ListExternal().Count==1,"internal failures preserve all histories");
    using(var db=new Microsoft.Data.Sqlite.SqliteConnection("Data Source="+Path.Combine(externalStoreDir,"fixture.sqlite")+";Pooling=False"))
    {db.Open();using var cmd=db.CreateCommand();cmd.CommandText="UPDATE internal_work SET digest='bad'";cmd.ExecuteNonQuery();}
    Reject(()=>extReopen.LoadInternal(moveSaved.Id,"customer-A"),"internal corrupted digest rejected");
    var groupSnapshot=InternalSnapshot.Capture("customer-G",groupedNative,"X",g0,s0,[],[],true,groups:[groupBasis]);
    Check(groupSnapshot.Version==3&&groupSnapshot.GroupBases.Length==1&&groupSnapshot.Bases.Length==0,"manual group version three snapshot");
    var groupSaved=extStore.SaveInternal(groupSnapshot);
    var groupLoaded=extReopen.LoadInternal(groupSaved.Id,"customer-G");
    Check(groupLoaded.GroupBases[0].OutRows.SequenceEqual(groupBasis.OutRows)&&groupLoaded.GroupBases[0].InRows.SequenceEqual(groupBasis.InRows)&&groupLoaded.Replay().History.Result.General==fullInternal.Result.General,"manual group SQLite replay all original row IDs");
    var groupBook=ReferenceReports.BuildInternal(groupLoaded);
    Check(groupBook.Pages.Skip(1).SelectMany(x=>x.Rows).Any(x=>x[3].Contains("row 103")&&x[3].Contains("row 104")&&x[3].Contains("confirmed group basis")),"manual group report all evidence");
    Reject(()=>extStore.SaveInternal(groupSnapshot with {GroupBases=[]}),"manual group missing saved selection rejected");
    Reject(()=>extStore.SaveInternal(groupSnapshot with {Version=2}),"manual group legacy version rejected");
    var manualSnapshot=InternalSnapshot.Capture("customer-B",missingInternalYen,"X",new(20,20,2000),new(100,100,12000),[internalInputs[0] with {ForeignCost=40}],
        [new(internalFxDay,"USD",151,149,150)],true,[manualChoice]);
    Check(manualSnapshot.Version==2&&manualSnapshot.Quotes.Length==0&&manualSnapshot.Overrides.SequenceEqual(new[]{manualChoice}),"internal version two manual stores only required evidence");
    var manualSaved=extStore.SaveInternal(manualSnapshot);
    var manualLoaded=extReopen.LoadInternal(manualSaved.Id,"customer-B");
    Check(manualLoaded.Overrides.SequenceEqual(manualSnapshot.Overrides)&&manualLoaded.Replay().Rates.Single().Yen==1452.5m,"internal manual exact SQLite replay");
    var manualBook=ReferenceReports.BuildInternal(manualLoaded);
    Check(manualBook.Pages.Skip(1).SelectMany(x=>x.Rows).Any(row=>row[1].Contains("145.25")&&row[1].Contains(manualChoice.Evidence)),"internal manual report evidence");
    Reject(()=>extStore.SaveInternal(manualSnapshot with {Overrides=[]}),"internal removed manual evidence rejected");
    Reject(()=>extStore.SaveInternal(manualSnapshot with {Version=1}),"legacy version cannot contain overrides");
    Check(moveSnapshot.Version==1&&moveSnapshot.Overrides.Length==0&&moveSnapshot.Replay().Rates.Single().Yen==1490,"legacy internal snapshot remains replayable");

}finally{if(Directory.Exists(externalStoreDir))Directory.Delete(externalStoreDir,true);}

var bondRows=new NativeTrade[]{
    new("B","Synthetic foreign bond","一般口座","USD",new(2025,1,6),new(2025,1,8),"募集",1000,98,null,985,null,"","","synthetic.pdf","1",201),
    new("B","Synthetic foreign bond","一般口座","USD",null,new(2025,12,15),"償還",null,null,1000,1000,null,"","","synthetic.pdf","2",202)
};
var bondNative=new NativePreview([new("B","Synthetic foreign bond","B",2,0,0)],bondRows,
    [new(new(2025,1,1),"B","Synthetic foreign bond",0,"","","","synthetic.pdf","1"),new(new(2025,12,31),"B","Synthetic foreign bond",0,"","","","synthetic.pdf","3")])
    {CheckComplete=true,Checks=[new(new(2025,12,31),"B",0,0,0,0,0,0)]};
var bondAmounts=new BondAmount[]{new(201,new(2025,1,6),980,null,"confirmed purchase consideration"),new(202,new(2025,12,15),1000,null,"confirmed redemption")};
var bondPreview=BondPreparation.Prepare(bondNative,"B",bondAmounts,true);
var bondKey=new SecurityKey("Synthetic foreign bond [B]","USD");
var bondSelection=Scope.Select(bondPreview,new(2025,1,6),new(2025,12,15),[bondKey]);
var bondOpen=new Dictionary<AccountKey,Opening>{{new(bondKey,Account.General),new(0,0,0)},{new(bondKey,Account.Specific),new(0,0,0)}};
var bondQuotes=new FxQuote[]{new(new(2025,1,6),"USD",150,148,149),new(new(2025,12,15),"USD",152,150,151)};
var bondOverrides=new Dictionary<(string,int),FxOverride>();
var bondResult=ReferenceCalculation.Run(bondPreview,bondSelection,bondOpen,new FxTable(bondQuotes),bondOverrides);
Check(bondResult.Accounts[0].Quantity==0 && bondResult.Accounts[0].YenCost==0 && bondResult.Accounts[0].SaleCost==147000 && bondResult.Accounts[0].Gain==3000,"bond confirmed consideration and redemption");
Check(bondPreview.Trades[0].Quantity==1000 && bondPreview.Trades[0].ForeignAmount==980 && bondPreview.Bond!.Source.Rows[0].ForeignAmount==985,"bond nominal and consideration kept separate");
Reject(()=>BondPreparation.Prepare(bondNative,"B",bondAmounts,false),"bond confirmation required");
Reject(()=>BondPreparation.Prepare(bondNative,"B",[bondAmounts[0]],true),"bond all rows required");
Reject(()=>BondPreparation.Prepare(bondNative,"B",[bondAmounts[0],bondAmounts[1] with {Date=new(2025,12,14)}],true),"bond unknown redemption date rejected");
Reject(()=>BondPreparation.Prepare(bondNative,"B",[bondAmounts[0] with {Evidence=""},bondAmounts[1]],true),"bond basis evidence required");
Reject(()=>BondPreparation.Prepare(bondNative with {Rows=[bondRows[0] with {YenAmount=147000},bondRows[1]]},"B",bondAmounts,true),"bond original yen requires confirmation");
Reject(()=>BondPreparation.Prepare(bondNative with {Rows=[bondRows[0] with {Kind="利金"},bondRows[1]]},"B",bondAmounts,true),"bond coupon not acquisition");
Reject(()=>ReferenceCalculation.Run(bondPreview with {Trades=[bondPreview.Trades[0] with {ForeignAmount=985},bondPreview.Trades[1]]},bondSelection,bondOpen,new FxTable(bondQuotes),bondOverrides),"bond edited consideration rejected");
var bondStoreDir=Path.Combine(Path.GetTempPath(),"mmf-bond-"+Guid.NewGuid());
try
{
    var bondSnapshot=WorkSnapshot.Capture("customer-bond",bondPreview,bondSelection,bondOpen,bondQuotes,bondOverrides);
    var bondStore=new WorkStore(Path.Combine(bondStoreDir,"fixture.sqlite"));var bondSaved=bondStore.Save(bondSnapshot);
    var bondRestored=bondStore.Load(bondSaved.Id,"customer-bond");
    Check(bondRestored.Preview.Bond!.Amounts.SequenceEqual(bondAmounts) && bondRestored.Replay().Accounts[0].Gain==3000,"bond source and confirmation persisted and replayed");
}finally{if(Directory.Exists(bondStoreDir))Directory.Delete(bondStoreDir,true);}

var parityDay=new DateOnly(2025,1,6);
FxResolution ParityFx(AccountKey k,Kind kind,decimal qty,decimal yen,int row,DateOnly day,DateOnly? receipt=null)
{
    var t=new Trade(k.Security.Name,k.Security.Currency,k.Account,day,kind,qty,qty,yen,null,"parity",row){Receipt=receipt};
    return new FxTable([]).Resolve(t);
}
var parityKey=new AccountKey(new("synthetic MMF parity","USD"),Account.General);
var parityRule=new BasisRule(BasisProfile.GeneralMmf,100,2);
var parityRows=new[]{ParityFx(parityKey,Kind.Buy,300,400,1,parityDay,parityDay.AddDays(1)),ParityFx(parityKey,Kind.Sell,100,150,2,parityDay.AddDays(1),parityDay.AddDays(2))};
var parity=VbaBasis.Run(parityKey,new(0,0,0),parityRule,parityRows);
Check(parity.Rows[1].SaleUnit==133.34m&&parity.Rows[1].SaleCost==133.34m&&parity.Rows[1].Gain==16.66m&&parity.YenCost==266.68m&&parity.ClosingUnit==133.34m,"VBA general MMF parity");
var parityFund=new AccountKey(new("synthetic fund parity","JPY"),Account.General);
var parityFundResult=VbaBasis.Run(parityFund,new(0,0,0),new(BasisProfile.GeneralFund10000,10000,0),[ParityFx(parityFund,Kind.Buy,10003,10000,1,parityDay),ParityFx(parityFund,Kind.Sell,3,4,2,parityDay.AddDays(1))]);
Check(parityFundResult.Rows[1].SaleUnit==9998&&parityFundResult.Rows[1].SaleCost==2.9994m&&parityFundResult.YenCost==9998,"VBA domestic fund parity");
var paritySpecific=parityKey with {Account=Account.Specific};
var sameDate=parityDay.AddDays(2);
var parityNomura=VbaBasis.Run(paritySpecific,new(300,3,400),new(BasisProfile.NomuraSpecificMmf,100,2),
    [ParityFx(paritySpecific,Kind.Buy,200,331,1,parityDay,sameDate),ParityFx(paritySpecific,Kind.Sell,100,150,2,parityDay,sameDate)]);
Check(parityNomura.Rows[0].Trade.Kind==Kind.Sell&&parityNomura.Rows[0].SaleCost==133.34m&&parityNomura.YenCost==597.68m,"VBA Nomura MMF sell first parity");
var paritySbi=VbaBasis.Run(paritySpecific,new(0,0,0),new(BasisProfile.SbiSpecificMmf,1,4),
    [ParityFx(paritySpecific,Kind.Buy,9999,15000,1,parityDay),ParityFx(paritySpecific,Kind.Sell,5000,7600,2,parityDay.AddDays(1))]);
Check(paritySbi.Rows[1].SaleUnit==1.5002m&&paritySbi.YenCost==7499.4998m&&paritySbi.Rows[1].Gain==99,"VBA SBI MMF parity");
var parityShares=new AccountKey(new("synthetic shares parity","JPY"),Account.Specific);
var shareResult=VbaBasis.Run(parityShares,new(100,1000,1000),new(BasisProfile.NomuraSpecificShares,1,0),
    [ParityFx(parityShares,Kind.Sell,50,1200,1,parityDay,sameDate),ParityFx(parityShares,Kind.Buy,100,3000,2,parityDay,sameDate)]);
Check(shareResult.Rows[0].Trade.Kind==Kind.Buy&&shareResult.Rows[1].SaleUnit==20&&shareResult.YenCost==3000,"VBA Nomura shares buy first parity");
Reject(()=>VbaBasis.Run(parityKey,new(0,0,0),parityRule,[parityRows[0] with {Trade=parityRows[0].Trade with {Receipt=null}}]),"VBA profile missing receipt rejected");
Reject(()=>VbaBasis.Run(parityKey,new(0,0,0),parityRule,[parityRows[0] with {Yen=400.01m}]),"VBA profile fractional confirmed yen rejected");
Reject(()=>VbaBasis.Run(parityKey,new(0,0,0),new(BasisProfile.GeneralMmf,10,2),parityRows),"VBA unsupported quote rejected");
Reject(()=>VbaBasis.Run(parityKey,new(0,0,0),new(BasisProfile.NomuraSpecificMmf,100,2),parityRows),"VBA account mismatch rejected");
Reject(()=>VbaBasis.Run(paritySpecific,new(300,3,400),new(BasisProfile.NomuraSpecificMmf,100,2),
    [ParityFx(paritySpecific,Kind.Buy,200,331,1,parityDay,sameDate),ParityFx(paritySpecific,Kind.Sell,100,150,2,parityDay.AddDays(1),sameDate)]),"VBA conflicting same-day receipt rejected");

var reportDir=Path.Combine(Path.GetTempPath(),"mmf-report-"+Guid.NewGuid());
Directory.CreateDirectory(reportDir);
try
{
    var reportBook=ReferenceReports.Build("report-customer",refSelection.Start,refSelection.End,referenceResult);
    Check(reportBook.Pages.Count==2 && reportBook.Pages[0].Headers.SequenceEqual(new[]{"項目","一般口座","特定口座"}),"report summary separates general and specific");
    Check(reportBook.Pages[0].Rows.Single(x=>x[0]=="1数量単位あたり参考単価（円）").SequenceEqual(new[]{"1数量単位あたり参考単価（円）","150","140"}),"report separate unit costs");
    Check(reportBook.Pages[1].Rows.Length==2 && reportBook.Pages[1].Rows[0][3].Contains("原本行 1"),"report trade source preserved");
    Check(reportBook.Pages[1].Scope.Contains("一般口座")&&reportBook.Pages[1].Scope.Contains("1数量単位")&&reportBook.Pages[1].Rows.All(r=>r[3].Split('\n').Contains("参考単価 150")),"report uses post-trade general yen unit not sale proceeds or specific basis");
    var mixedDisplay=PrintFixture.Build().Pages.Where(p=>p.Heading=="取引明細").ToArray();
    Check(mixedDisplay.Length==2&&mixedDisplay.Single(p=>p.Scope.StartsWith("一般口座")).Rows.All(r=>r[3].Split('\n').Contains("参考単価 150.41"))&&
        mixedDisplay.Single(p=>p.Scope.StartsWith("特定口座")).Rows.Single()[3].Split('\n').Contains("参考単価 157.82"),"ordinary unit stays account-specific through partial sale");
    var closeTrades=new[]{refTrades[0],refTrades[1] with {Quantity=100,ForeignAmount=100}};
    var closePreview=new Preview(closeTrades,[]){References=[Scope.Reconcile(refKey,closeTrades,[new(refKey,new(2025,1,31),20,20,100,100)])]};
    var closeSelection=Scope.Select(closePreview,refSelection.Start,refSelection.End,[refKey]);
    var closeResult=ReferenceCalculation.Run(closePreview,closeSelection,refOpen,refFx,new Dictionary<(string,int),FxOverride>());
    var displayOnly=ReferenceReports.Build("synthetic-display",refSelection.Start,refSelection.End,closeResult);
    Check(displayOnly.Pages[1].Rows.Last()[3].Split('\n').Contains("参考単価 —"),"zero holding detail does not show a zero or a prior unit");
    ReportBook OrdinaryLongUnitRows(string source)
    {
        var baseDay=new DateOnly(2025,2,1);
        var ts=Enumerable.Range(1,6).Select(i=>new Trade(refKey.Name,refKey.Currency,Account.General,baseDay.AddDays(i),Kind.Buy,1,1,
            1.2345678901234567890123456789m,null,source,i){Receipt=baseDay.AddDays(i)}).ToArray();
        var pp=new Preview(ts,[]){References=[Scope.Reconcile(refKey,ts,[new(refKey,baseDay.AddDays(6),6,0,6,0)])]};
        var sel=Scope.Select(pp,baseDay.AddDays(1),baseDay.AddDays(6),[refKey]);
        var reportOpenings=Scope.Requirements(pp,sel).ToDictionary(x=>x.Key,_=>new Opening(0,0,0));
        var rr=ReferenceCalculation.Run(pp,sel,reportOpenings,new FxTable([]),new Dictionary<(string,int),FxOverride>());
        return ReferenceReports.Build("synthetic-layout",sel.Start,sel.End,rr);
    }
    // Ordinary Run -> ReportBook path, not fabricated report DTOs. Exact positive
    // basis may have a ratio outside a System.Decimal presentation boundary.
    void OrdinaryUnitBoundary(Account acct,decimal qty,decimal yen,string expectedText)
    {
        var day=new DateOnly(2025,2,1);
        var t=new Trade(refKey.Name,refKey.Currency,acct,day,Kind.Buy,qty,1m,yen,null,"synthetic-unit",1){Receipt=day};
        var previewUnit=new Preview([t],[]){References=[Scope.Reconcile(refKey,[t],[new(refKey,day,qty,0,qty,0)])]};
        var selectionUnit=Scope.Select(previewUnit,day,day,[refKey]);
        var starts=Scope.Requirements(previewUnit,selectionUnit).ToDictionary(r=>r.Key,_=>new Opening(0,0,0));
        var rr=ReferenceCalculation.Run(previewUnit,selectionUnit,starts,new FxTable([]),new Dictionary<(string,int),FxOverride>());
        var b=ReferenceReports.Build("synthetic-unit",day,day,rr);
        var summary=b.Pages[0].Rows.Single(r=>r[0]=="1数量単位あたり参考単価（円）");
        int i=acct==Account.General?1:2;
        Check(summary[i]==expectedText&&summary[3-i]=="—"&&b.Pages[1].Rows.Single()[3].Split('\n').Contains("参考単価 "+expectedText)
            &&rr.Details.Single().YenCost==yen&&rr.Details.Single().Quantity==qty,"ordinary unit boundary: "+acct+" / "+expectedText);
    }
    foreach(var acct in new[]{Account.General,Account.Specific})
    {
        OrdinaryUnitBoundary(acct,2m,0.0000000000000000000000000001m,"表示精度未満");
        OrdinaryUnitBoundary(acct,0.1m,decimal.MaxValue,"表示範囲超過");
        OrdinaryUnitBoundary(acct,8m,12345m,"1,543.125");
    }
    var longSource=new string('根',100);
    var pagedDetails=OrdinaryLongUnitRows(longSource).Pages.Skip(1).ToArray();
    var outputRows=pagedDetails.SelectMany(p=>p.Rows).ToArray();
    Check(pagedDetails.Length>1&&outputRows.Length==6&&outputRows.Select(r=>string.Join("\n",r[3].Split('\n').TakeLast(2))).SequenceEqual(Enumerable.Range(1,6).Select(i=>longSource+"\n原本行 "+i))&&
        outputRows.All(r=>r[3].Split('\n').Contains("参考単価 1.2345678901234567890123456789")),"long source and decimal preserved once on ordinary detail pages");
    Reject(()=>OrdinaryLongUnitRows(new string('根',1000)),"oversized source held instead of shortening original evidence");
    var reportFile=Path.Combine(reportDir,"report.xlsx");ReferenceReports.SaveExcel(reportBook,reportFile);
    using(var wb=new XLWorkbook(reportFile))
    {
        Check(wb.Worksheet("P002").Cell("D7").GetString().Split('\n').Contains("参考単価 150")&&!wb.Worksheet("P002").Cell("D7").HasFormula&&wb.Worksheet("P002").Cell("D7").GetString().Contains("原本行 2"),"ordinary Excel unit and source preserved on same detail row");
        Check(wb.Worksheets.Count==2 && wb.Worksheet("P001").Cell("A1").GetString().Contains("申告不可"),"report workbook warning every page");
        Check(wb.Worksheet("P001").PageSetup.PaperSize==XLPaperSize.A4Paper && wb.Worksheet("P001").PageSetup.PageOrientation==XLPageOrientation.Portrait,"report workbook A4 portrait");
        Check(wb.Worksheet("P001").Cell("B10").GetString()=="150" && !wb.Worksheet("P001").Cell("B10").HasFormula,"report literal exact decimal");
    }
    bool reportExistsRejected=false;
    try{ReferenceReports.SaveExcel(reportBook,reportFile);}catch(IOException){reportExistsRejected=true;}
    Check(reportExistsRejected,"report no overwrite");
    var comparisonBook=ReferenceReports.BuildComparison("report-customer",parityDay,parityDay.AddDays(1),
        new AccountSummary(parityKey,new(0,0,0),200,2,266.666m,133.333m,16.667m),parity);
    Check(comparisonBook.Mode.Contains("丸め比較") && comparisonBook.Pages[0].Rows.Any(x=>x[1]=="133.34"),"report comparison isolated");
    // Five individually printable rows previously exceeded the whole-sheet guard.
    ReportBook ComparisonEvidence(string source,int count)
    {
        var buy=Enumerable.Range(1,count).Select(i=>ParityFx(parityKey,Kind.Buy,1,150,i,parityDay,parityDay))
            .Select(x=>x with {Trade=x.Trade with {Source=source}}).ToArray();
        var computed=VbaBasis.Run(parityKey,new(0,0,0),parityRule,buy);
        return ReferenceReports.BuildComparison("synthetic-layout",parityDay,parityDay,
            new AccountSummary(parityKey,new(0,0,0),count,count,150m*count,0,0),computed);
    }
    var comparisonLong=ComparisonEvidence(longSource,5);
    var comparisonPages=comparisonLong.Pages.Skip(1).ToArray();
    Check(comparisonPages.Length>1&&comparisonPages.SelectMany(p=>p.Rows).Select(r=>r[3])
        .SequenceEqual(Enumerable.Range(1,5).Select(i=>longSource+"\n原本行 "+i)),
        "comparison evidence retains one complete ordered row per transaction across page breaks");
    var comparisonFile=Path.Combine(reportDir,"comparison-evidence.xlsx");
    ReferenceReports.SaveExcel(comparisonLong,comparisonFile);
    using(var wb=new XLWorkbook(comparisonFile))
    {
        var actual=wb.Worksheets.Skip(1).SelectMany(w=>Enumerable.Range(6,w.LastRowUsed()!.RowNumber()-6)
            .Select(r=>(w.Cell(r,2).GetString(),w.Cell(r,3).GetString(),w.Cell(r,4).GetString()))).ToArray();
        Check(actual.SequenceEqual(comparisonPages.SelectMany(p=>p.Rows).Select(r=>(r[1],r[2],r[3])))&&actual.Length==5,
            "actual comparison workbook preserves yen and source cells once without cutting rows");
    }
    // A long but valid normalized customer/security/one-row combination
    // fits the former 850-point workbook guard and must not newly be refused
    // merely because another report uses a 700-point grouping budget.
    var longKey=parityKey with {Security=new SecurityKey(new string('銘',300),"USD")};
    var longBuyer=ParityFx(longKey,Kind.Buy,1,150,1,parityDay,parityDay);
    longBuyer=longBuyer with {Trade=longBuyer.Trade with {Source=new string('根',150)}};
    var longComparison=VbaBasis.Run(longKey,new(0,0,0),parityRule,[longBuyer]);
    var normalizedCustomer=new string('客',80);
    var formerlyFitting=ReferenceReports.BuildComparison("  "+normalizedCustomer+"  ",parityDay,parityDay,
        new AccountSummary(longKey,new(0,0,0),1,1,150,0,0),longComparison);
    var longChromeFile=Path.Combine(reportDir,"comparison-long-chrome.xlsx");
    ReferenceReports.SaveExcel(formerlyFitting,longChromeFile);
    using(var wb=new XLWorkbook(longChromeFile))
    {
        var sheet=wb.Worksheet("P002");
        Check(formerlyFitting.Customer==normalizedCustomer&&wb.Worksheets.Count==2&&
            sheet.Cell("D6").GetString()==longBuyer.Trade.Source+"\n原本行 1"&&
            Enumerable.Range(1,sheet.LastRowUsed()!.RowNumber()).Sum(r=>sheet.Row(r).Height)>700&&
            Enumerable.Range(1,sheet.LastRowUsed()!.RowNumber()).Sum(r=>sheet.Row(r).Height)<=850,
            "comparison preserves formerly fitting long-chrome singleton at the workbook guard");
    }
    // Count-only fixtures preserve the original 500-page cap and valid
    // five-row groups. Do not write thousands of workbook rows just to test
    // the grouping boundary.
    Check(ComparisonEvidence("unused",0).Pages.Count==1,"comparison with no transactions preserves summary only");
    foreach(var count in new[]{1996,1997,2000,2495})
    {
        var dense=ComparisonEvidence(new string('e',70),count);
        Check(dense.Pages.Count==(count+4)/5+1&&dense.Pages.Skip(1).Sum(p=>p.Rows.Length)==count,
            "comparison preserves valid fixed-five page count at "+count);
    }
    Reject(()=>ComparisonEvidence(new string('e',70),2496),"comparison retains total 500-page maximum including summary");
    Reject(()=>ComparisonEvidence(new string('根',1000),1),"comparison never truncates an oversized source");
    Reject(()=>ReferenceReports.Build("",refSelection.Start,refSelection.End,referenceResult),"report customer required");
}finally{Directory.Delete(reportDir,true);}

var unifiedDir=Path.Combine(Path.GetTempPath(),"mmf-unified-"+Guid.NewGuid());
try
{
    var unified=new WorkStore(Path.Combine(unifiedDir,"fixture.sqlite"));
    var normal=unified.Save(WorkSnapshot.Capture("customer-A",refPreview,refSelection,refOpen,[new(new(2025,1,6),"USD",150,148,149),new(new(2025,1,7),"USD",152,150,151)],refOverrides));
    var externalSnapshot=ExternalSnapshot.Capture("customer-B",externalPreview,"X",g0,new(0,0,0),externalInputs,true);
    var externalSaved=unified.SaveExternal(externalSnapshot);
    var history=unified.History();
    Check(history.Count==2&&history.Single(x=>x.Id==normal.Id).Special==false&&history.Single(x=>x.Id==externalSaved.Id).Special,"unified history typed identity");
    Check(history.Single(x=>x.Special).CustomerCode=="customer-B"&&history.Single(x=>!x.Special).CustomerCode=="customer-A","unified customer isolation");
    var externalBook=ReferenceReports.BuildExternal(externalSnapshot);
    Check(externalBook.Pages.Count==2&&externalBook.Pages[0].Rows.Single(x=>x[0]=="期末円貨取得費")[1]=="5,000","external report balances");
    Check(externalBook.Pages[1].Rows[0][3].Contains("confirmed external record")&&externalBook.Pages[1].Rows[0][2].Contains("損益 —"),"external report evidence and no transfer gain");
    var externalFile=Path.Combine(unifiedDir,"external.xlsx");ReferenceReports.SaveExcel(externalBook,externalFile);
    using var externalWb=new XLWorkbook(externalFile);
    Check(externalWb.Worksheets.Count==2&&externalWb.Worksheet("P002").Cell("D6").GetString().Contains("confirmed external record"),"external report Excel evidence");
}finally{if(Directory.Exists(unifiedDir))Directory.Delete(unifiedDir,true);}

var acceptanceDir=Path.Combine(Path.GetTempPath(),"mmf-acceptance-"+Guid.NewGuid());
try
{
    var acceptanceStore=new WorkStore(Path.Combine(acceptanceDir,"fixture.sqlite"));
    var accepted=acceptanceStore.Save(WorkSnapshot.Capture("private-marker-customer",refPreview,refSelection,refOpen,[new(new(2025,1,6),"USD",150,148,149),new(new(2025,1,7),"USD",152,150,151)],refOverrides));
    var verifiedAcceptance=LocalAcceptance.VerifySaved(acceptanceStore,accepted.Id,"private-marker-customer",false);
    Check(verifiedAcceptance.Steps.Any(x=>x.Check=="SAVED_REPLAY"&&x.Status=="PASS")&&verifiedAcceptance.Steps.Any(x=>x.Check=="SYNTHETIC_EXCEL"&&x.Status=="PASS"),"local saved acceptance replay and synthetic export");
    Check(!verifiedAcceptance.Text.Contains("private-marker")&&!verifiedAcceptance.Text.Contains("Synthetic reference")&&!verifiedAcceptance.Text.Contains("9000"),"local acceptance redacted");
    Check(verifiedAcceptance.Steps.Any(x=>x.Check=="TAX_ACCEPTANCE"&&x.Status=="NOT_RUN"),"local acceptance never claims tax validation");
    var wrongAcceptance=LocalAcceptance.VerifySaved(acceptanceStore,accepted.Id,"wrong-customer",false);
    Check(wrongAcceptance.Steps.Any(x=>x.Status=="BLOCKED")&&!wrongAcceptance.Text.Contains("wrong-customer"),"local acceptance wrong customer redacted");
    var extAcceptance=acceptanceStore.SaveExternal(ExternalSnapshot.Capture("private-external",externalPreview,"X",g0,new(0,0,0),externalInputs,true));
    Check(LocalAcceptance.VerifySaved(acceptanceStore,extAcceptance.Id,"private-external",true).Steps.Any(x=>x.Check=="SYNTHETIC_EXCEL"&&x.Status=="PASS"),"local external acceptance");
    var badPath=Path.Combine(acceptanceDir,"private-original.xlsx");File.WriteAllText(badPath,"not an xlsx");
    var bad=LocalAcceptance.Inspect(badPath);
    Check(bad.Steps.Any(x=>x.Status=="BLOCKED")&&!bad.Text.Contains("private-original")&&File.ReadAllText(badPath)=="not an xlsx","local invalid original unchanged and redacted");
}finally{if(Directory.Exists(acceptanceDir))Directory.Delete(acceptanceDir,true);}

var basisPersistTrades=parityRows.Select(x=>x.Trade).ToArray();
var basisPersistPreview=new Preview(basisPersistTrades,[]){References=[new(parityKey.Security,new(2025,12,31),0)]};
var basisPersistSelection=Scope.Select(basisPersistPreview,parityDay,parityDay.AddDays(1),[parityKey.Security]);
var basisPersistOpen=new Dictionary<AccountKey,Opening>{{parityKey,new(0,0,0)},{paritySpecific,new(0,0,0)}};
var basisPersistSnapshot=WorkSnapshot.Capture("basis-customer",basisPersistPreview,basisPersistSelection,basisPersistOpen,[],new Dictionary<(string,int),FxOverride>());
var basisWithRule=basisPersistSnapshot.WithBasis(parityKey,parityRule,true);
Check(basisWithRule.BasisComparisons.Single().YenCost==266.68m&&basisWithRule.Result.Accounts[0].YenCost!=266.68m,"basis saved separately from unrounded");
Reject(()=>basisPersistSnapshot.WithBasis(parityKey,parityRule,false),"basis save requires confirmation");
Reject(()=> (basisWithRule with {BasisComparisons=[basisWithRule.BasisComparisons[0] with {YenCost=266.67m}]}).Replay(),"basis tampered result rejected");
Reject(()=> (basisWithRule with {BasisComparisons=[basisWithRule.BasisComparisons[0],basisWithRule.BasisComparisons[0]]}).Replay(),"basis duplicate account rejected");
Reject(()=>AnnualContinuation.Prepare(basisWithRule,basisPersistPreview),"basis annual unrounded carry blocked");
var basisStoreDir=Path.Combine(Path.GetTempPath(),"mmf-basis-"+Guid.NewGuid());
try
{
    var basisStore=new WorkStore(Path.Combine(basisStoreDir,"fixture.sqlite"));
    var plain=basisStore.Save(basisPersistSnapshot);
    var savedBasis=basisStore.Save(basisWithRule);
    var loadedBasis=basisStore.Load(savedBasis.Id,"basis-customer");
    Check(loadedBasis.BasisComparisons.Single().Rows.SequenceEqual(basisWithRule.BasisComparisons.Single().Rows)&&loadedBasis.BasisComparisons.Single().ClosingUnit==133.34m,"basis persisted exact replay");
    Check(basisStore.Load(plain.Id,"basis-customer").BasisComparisons.Length==0,"basis prior unrounded history retained");
    Reject(()=>basisStore.Load(savedBasis.Id,"other-customer"),"basis customer isolation");
    Check(LocalAcceptance.VerifySaved(basisStore,savedBasis.Id,"basis-customer",false).Steps.Any(x=>x.Check=="PRODUCT_BASIS_REPLAY"&&x.Status=="PASS"),"basis acceptance replay label");
}finally{if(Directory.Exists(basisStoreDir))Directory.Delete(basisStoreDir,true);}

var roundedNextRows=new[]{new Trade(parityKey.Security.Name,"USD",Account.General,new(2026,1,5),Kind.Sell,100,1,150,null,"rounded-next",1){Receipt=new(2026,1,7)}};
var roundedNext=new Preview(roundedNextRows,[]){References=[new(parityKey.Security,new(2026,12,31),200)]};
var roundedPlan=AnnualContinuation.Prepare(basisWithRule,roundedNext);
Check(roundedPlan.BasisCarryOpenings.Single().YenCost==266.68m&&roundedPlan.Openings[parityKey].YenCost!=266.68m,"parallel basis and unrounded carry");
var roundedDir=Path.Combine(Path.GetTempPath(),"mmf-rounded-carry-"+Guid.NewGuid());
try
{
    var roundedStore=new WorkStore(Path.Combine(roundedDir,"fixture.sqlite"));
    var roundedParent=roundedStore.Save(basisWithRule);
    var roundedChild=WorkSnapshot.Capture("basis-customer",roundedNext,roundedPlan.Selection,roundedPlan.Openings,[],new Dictionary<(string,int),FxOverride>()).WithCarry(roundedParent.Id,roundedPlan.BasisCarryOpenings);
    Check(roundedChild.BasisComparisons.Single().YenCost==133.34m&&roundedChild.BasisComparisons.Single().Rows[0].Gain==16.66m,"rounded next year gain");
    var roundedSaved=roundedStore.Save(roundedChild);
    Check(roundedStore.Load(roundedSaved.Id,"basis-customer").BasisCarryOpenings.Single().YenCost==266.68m,"rounded carry verified on restore");
    Reject(()=>roundedStore.Save(roundedChild with {BasisCarryOpenings=[],BasisComparisons=[]}),"rounded carry cannot be dropped");
    Reject(()=>AnnualContinuation.Prepare(basisWithRule,roundedNext with {Trades=[roundedNextRows[0] with {Receipt=null}]}),"rounded carry missing receipt rejected");
    Reject(()=>AnnualContinuation.Prepare(basisWithRule,roundedNext with {Trades=[roundedNextRows[0] with {Receipt=new(2027,1,5)}]}),"rounded carry unsettled year rejected");
    var yearly=BasisYears.Summarize(roundedChild.BasisComparisons.Single(),new(200,2,266.68m),true);
    Check(yearly.Count==1&&yearly[0].AsOf==new DateOnly(2026,1,7)&&yearly[0].Gain==16.66m&&yearly[0].YenCost==133.34m,"yearly receipt basis");
    var crossing=basisWithRule.BasisComparisons.Single() with {Rows=[basisWithRule.BasisComparisons[0].Rows[0] with {Trade=basisWithRule.BasisComparisons[0].Rows[0].Trade with {Date=new(2025,12,30),Receipt=new(2026,1,5)}}]};
    var crossingYears=BasisYears.Summarize(crossing,new(0,0,0),true);
    Check(crossingYears.Count==2&&crossingYears[0].AsOf==new DateOnly(2025,12,31)&&crossingYears[0].Quantity==0&&crossingYears[1].Quantity==300,"yearly receipt crosses year");
}finally{if(Directory.Exists(roundedDir))Directory.Delete(roundedDir,true);}

var zeroKey=parityKey.Security;
var zeroPath=Path.Combine(Path.GetTempPath(),"mmf-zero-"+Guid.NewGuid()+".xlsx");
try
{
    using(var wb=new XLWorkbook())
    {
        var ws=wb.AddWorksheet(zeroKey.Name);ws.Cell("A2").Value="synthetic｜USD｜fixture";
        string[] heads=["約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日","原本の金額欄","備考","出典PDF","PDF頁"];
        for(int i=0;i<heads.Length;i++)ws.Cell(5,i+1).Value=heads[i];
        var bal=wb.AddWorksheet("残高照合");string[] bh=["基準日","銘柄","通貨","期末数量（原本）","前期末数量","当期買付数量","当期売付数量"];
        for(int i=0;i<bh.Length;i++)bal.Cell(5,i+1).Value=bh[i];
        bal.Cell(6,1).Value=new DateTime(2026,12,31);bal.Cell(6,2).Value=zeroKey.Name;bal.Cell(6,3).Value="USD";
        bal.Cell(6,4).Value=200;bal.Cell(6,5).Value=200;bal.Cell(6,6).Value=0;bal.Cell(6,7).Value=0;wb.SaveAs(zeroPath);
    }
    var zero=LedgerReader.Read(zeroPath);
    Check(zero.Issues.Count==0&&zero.Trades.Count==0&&Scope.Keys(zero).SequenceEqual(new[]{zeroKey})&&zero.References.Single().NoTradeYear==2026,"zero trade legacy import and explicit balance");
    var zp=AnnualContinuation.Prepare(basisWithRule,zero);
    Check(zp.Selection.Start==new DateOnly(2026,1,1)&&zp.Selection.End==new DateOnly(2026,12,31)&&zp.Selection.Trades.Count==0,"zero trade annual scope");
    var zdir=Path.Combine(Path.GetTempPath(),"mmf-zero-store-"+Guid.NewGuid());
    try
    {
        var zstore=new WorkStore(Path.Combine(zdir,"fixture.sqlite"));var zparent=zstore.Save(basisWithRule);
        var child=WorkSnapshot.Capture("basis-customer",zero,zp.Selection,zp.Openings,[],new Dictionary<(string,int),FxOverride>()).WithCarry(zparent.Id,zp.BasisCarryOpenings);
        Check(child.Result.Accounts[0].Quantity==200&&child.Result.Accounts[0].YenCost==basisWithRule.Result.Accounts[0].YenCost&&child.BasisComparisons.Single().YenCost==266.68m,"zero year preserves both bases");
        var saved=zstore.Save(child);var restored=zstore.Load(saved.Id,"basis-customer");
        Check(restored.BasisComparisons.Single().Rows.Length==0&&restored.Result.Details.Count==0,"zero year replay");
        var report=ReferenceReports.BuildComparison(restored.CustomerCode,restored.Start,restored.End,restored.Result.Accounts[0],restored.BasisComparisons.Single().Result(),restored.BasisCarryOpenings.Single());
        Check(report.Pages[0].Rows.Single(x=>x[0]=="期首円貨取得費")[1]=="266.68","carried report correct rounded opening");
        var yr=BasisYears.Summarize(restored.BasisComparisons.Single(),new(200,2,266.68m),true,restored.End);
        Check(yr.Single().YenCost==266.68m&&yr.Single().Gain==0&&yr.Single().AsOf==new DateOnly(2026,12,31),"zero year summary");
        var second=zero with {References=[zero.References.Single() with {NoTradeYear=2027,LastCheckpoint=new(2027,12,31)}]};
        Check(AnnualContinuation.Prepare(restored,second).BasisCarryOpenings.Single().YenCost==266.68m,"zero year consecutive carry");
    }finally{if(Directory.Exists(zdir))Directory.Delete(zdir,true);}
    Reject(()=>Scope.Reconcile(zeroKey,[],[new(zeroKey,new(2026,12,31),200,null,0,0)]),"zero trade missing opening evidence rejected");
    Reject(()=>Scope.Reconcile(zeroKey,[],[new(zeroKey,new(2026,12,31),200,200,1,1)]),"zero trade nonzero turnover rejected");
    Reject(()=>Scope.Select(zero,new(2025,1,1),new(2025,12,31),[zeroKey]),"zero trade wrong year rejected");
}finally{File.Delete(zeroPath);}

var addedKey=new SecurityKey("Synthetic new MMF","AUD");
var addedTrade=new Trade(addedKey.Name,addedKey.Currency,Account.General,new(2026,1,6),Kind.Buy,100,100,9800,null,"new-source",1){Receipt=new(2026,1,8)};
var addedRef=Scope.Reconcile(addedKey,[addedTrade],[new(addedKey,new(2026,12,31),100,0,100,0)]);
var retainedRef=Scope.Reconcile(parityKey.Security,[],[new(parityKey.Security,new(2026,12,31),200,200,0,0)]);
var addedPreview=new Preview([addedTrade],[]){References=[retainedRef,addedRef]};
var addedPlan=AnnualContinuation.Prepare(basisWithRule,addedPreview);
Check(addedPlan.Selection.Keys.SequenceEqual(new[]{parityKey.Security,addedKey})&&addedPlan.Openings.Count==4&&addedPlan.Openings[new(addedKey,Account.General)]==new Opening(0,0,0),"new security zero opening alongside inactive retained");
Check(addedPlan.BasisCarryOpenings.Single().YenCost==266.68m,"new security preserves old rounded basis");
Reject(()=>AnnualContinuation.Prepare(basisWithRule,addedPreview with {References=[retainedRef,addedRef with {ExplicitOpeningQuantity=false}]}),"new security inferred zero rejected");
Reject(()=>AnnualContinuation.Prepare(basisWithRule,addedPreview with {References=[retainedRef,addedRef with {BeforeFirstTrade=1}]}),"new security nonzero opening rejected");
Reject(()=>AnnualContinuation.Prepare(basisWithRule,addedPreview with {References=[addedRef]}),"missing prior security rejected");
Reject(()=>AnnualContinuation.Prepare(basisWithRule,addedPreview with {References=[retainedRef,addedRef,addedRef]}),"duplicate annual reference rejected");
var addedDir=Path.Combine(Path.GetTempPath(),"mmf-added-"+Guid.NewGuid());
try
{
    var addedStore=new WorkStore(Path.Combine(addedDir,"fixture.sqlite"));var addedParent=addedStore.Save(basisWithRule);
    var addedChild=WorkSnapshot.Capture("basis-customer",addedPreview,addedPlan.Selection,addedPlan.Openings,[],new Dictionary<(string,int),FxOverride>()).WithCarry(addedParent.Id,addedPlan.BasisCarryOpenings);
    Check(addedChild.Result.Accounts.Single(x=>x.Key==new AccountKey(addedKey,Account.General)).YenCost==9800,"new security calculated");
    var addedWithBasis=addedChild.WithBasis(new(addedKey,Account.General),new(BasisProfile.GeneralMmf,100,2),true);
    Check(addedWithBasis.BasisComparisons.Length==2&&addedWithBasis.BasisComparisons.Single(x=>x.Key.Security==addedKey).YenCost==9800,"new zero opening product rule saved");
    Reject(()=>addedWithBasis.WithBasis(parityKey,parityRule,true),"inherited rule locked");
    var addedSaved=addedStore.Save(addedWithBasis);
    Check(addedStore.Load(addedSaved.Id,"basis-customer").BasisComparisons.Length==2,"new security replay lineage");
    var dispose=new Trade(addedKey.Name,addedKey.Currency,Account.General,new(2027,1,5),Kind.Sell,100,100,10000,null,"dispose",1){Receipt=new(2027,1,7)};
    var disposePreview=new Preview([dispose],[]){References=[Scope.Reconcile(addedKey,[dispose],[new(addedKey,new(2027,12,31),0,100,0,100)]),Scope.Reconcile(parityKey.Security,[],[new(parityKey.Security,new(2027,12,31),200,200,0,0)])]};
    var disposePlan=AnnualContinuation.Prepare(addedWithBasis,disposePreview);
    var disposeChild=WorkSnapshot.Capture("basis-customer",disposePreview,disposePlan.Selection,disposePlan.Openings,[],new Dictionary<(string,int),FxOverride>()).WithCarry(addedSaved.Id,disposePlan.BasisCarryOpenings);
    Check(disposeChild.BasisComparisons.Single(x=>x.Key.Security==addedKey).YenCost==0&&disposeChild.BasisComparisons.Single(x=>x.Key.Security==addedKey).Rows[0].Gain==200,"new security later fully sold");
    var disposeSaved=addedStore.Save(disposeChild);
    Check(addedStore.Load(disposeSaved.Id,"basis-customer").Result.Accounts.Single(x=>x.Key==new AccountKey(addedKey,Account.General)).Quantity==0,"disposed security remains in history");
}finally{if(Directory.Exists(addedDir))Directory.Delete(addedDir,true);}

var nativeAnnualPrior=WorkSnapshot.Capture("native-annual",candidate,candidateSelection,candidateOpening,[],new Dictionary<(string,int),FxOverride>());
var nativeAnnualNextDay=new DateOnly(2026,12,31);
var nativeAnnualTrade=candidateRows[0] with {TradeDate=new(2026,1,6),SettlementDate=new(2026,1,8),Kind="売",Buy=null,Sell=2,YenAmount=300,Row=1};
var nativeAnnualSource=new NativePreview(
    [new("X","Synthetic fund","X",1,6,4)],
    [nativeAnnualTrade],
    [new(nativeEnd,"X","Synthetic fund",6,"","","","synthetic.pdf","1"),new(nativeAnnualNextDay,"X","Synthetic fund",4,"","","","synthetic.pdf","2")])
    {CheckComplete=true,Checks=[new(nativeAnnualNextDay,"X",6,-2,4,6,-2,4)]};
var nativeAnnualNext=NativeCalculation.PrepareNext(nativeAnnualPrior,nativeAnnualSource,true);
var nativeAnnualPlan=AnnualContinuation.Prepare(nativeAnnualPrior,nativeAnnualNext);
Check(nativeAnnualPlan.Openings[new(candidateKey,Account.General)]==new Opening(6,600,600),"native annual original code basis");
Reject(()=>NativeCalculation.PrepareNext(nativeAnnualPrior,nativeAnnualSource,false),"native annual confirmation required");
Reject(()=>NativeCalculation.PrepareNext(nativeAnnualPrior,nativeAnnualSource with {Securities=[nativeAnnualSource.Securities[0] with {Name="renamed"}]},true),"native annual name change blocked");
Reject(()=>NativeCalculation.PrepareNext(nativeAnnualPrior,nativeAnnualSource with {Rows=[nativeAnnualTrade with {Currency="USD"}]},true),"native annual currency change blocked");
Reject(()=>AnnualContinuation.Prepare(nativeAnnualPrior,nativeAnnualNext with {NativeEvidence=null}),"native annual old provenance blocked");
Reject(()=>AnnualContinuation.Prepare(nativeAnnualPrior,nativeAnnualNext with {Trades=[nativeAnnualNext.Trades[0] with {Yen=301}]}),"native annual converted amount tamper blocked");
var partialSource=nativeAnnualSource with {Holdings=[nativeAnnualSource.Holdings[0],nativeAnnualSource.Holdings[1] with {Date=new(2026,9,30)}],Checks=[new(new(2026,9,30),"X",6,-2,4,6,-2,4)]};
Reject(()=>AnnualContinuation.Prepare(nativeAnnualPrior,NativeCalculation.PrepareNext(nativeAnnualPrior,partialSource,true)),"native annual partial year blocked");
var naDir=Path.Combine(Path.GetTempPath(),"mmf-native-annual-"+Guid.NewGuid());
try
{
    var naStore=new WorkStore(Path.Combine(naDir,"fixture.sqlite"));var naParent=naStore.Save(nativeAnnualPrior);
    var naChild=WorkSnapshot.Capture("native-annual",nativeAnnualNext,nativeAnnualPlan.Selection,nativeAnnualPlan.Openings,[],new Dictionary<(string,int),FxOverride>()).WithCarry(naParent.Id,nativeAnnualPlan.BasisCarryOpenings);
    Check(naChild.Result.Accounts[0].YenCost==400&&naChild.Result.Accounts[0].Gain==100,"native annual next year sale");
    var naSaved=naStore.Save(naChild);var naRestored=naStore.Load(naSaved.Id,"native-annual");
    Check(naRestored.Preview.NativeEvidence!.Identities.Single().Code=="X","native annual provenance saved and replayed");
    var zeroNative=new NativePreview([new("X","Synthetic fund","X",0,4,4)],[],
        [new(nativeAnnualNextDay,"X","Synthetic fund",4,"","","","synthetic.pdf","1"),new(new(2027,12,31),"X","Synthetic fund",4,"","","","synthetic.pdf","2")])
        {CheckComplete=true,Checks=[new(new(2027,12,31),"X",4,0,4,4,0,4)]};
    var zeroNativeNext=NativeCalculation.PrepareNext(naRestored,zeroNative,true);
    var zeroNativePlan=AnnualContinuation.Prepare(naRestored,zeroNativeNext);
    var zeroNativeChild=WorkSnapshot.Capture("native-annual",zeroNativeNext,zeroNativePlan.Selection,zeroNativePlan.Openings,[],new Dictionary<(string,int),FxOverride>()).WithCarry(naSaved.Id,zeroNativePlan.BasisCarryOpenings);
    Check(zeroNativeChild.Result.Accounts[0].YenCost==400&&zeroNativeChild.Result.Details.Count==0,"native annual inactive retained from prior currency");
    var zeroNativeSaved=naStore.Save(zeroNativeChild);
    Check(naStore.Load(zeroNativeSaved.Id,"native-annual").Result.Accounts[0].Quantity==4,"native annual inactive replay");
    Reject(()=>NativeCalculation.PrepareNext(naRestored,zeroNative with {Checks=[]},true),"native annual inactive missing check rejected");
}finally{if(Directory.Exists(naDir))Directory.Delete(naDir,true);}

var e2eDir=Path.Combine(Path.GetTempPath(),"mmf-e2e-"+Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(e2eDir);
try
{
    var e2ePath=Path.Combine(e2eDir,"synthetic.xlsx");
    AuditFixture.Write(e2ePath);
    using(var sourceBook=new XLWorkbook(e2ePath))
    {
        sourceBook.Worksheet(NativeLedger.Holdings).Cell(6,7).Value="Synthetic source wording / 特定対象:0口";
        sourceBook.Save();
    }
    var beforeE2e=System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(e2ePath));
    var readiness=AcceptanceReadiness.Read(e2ePath);
    Check(readiness.Count(x=>x.Ordinary)==4&&readiness.Where(x=>x.Ordinary).All(x=>x.OpeningMinimum==0&&x.OpeningMaximum==0),"readiness explicit zero opening account ranges");
    Check(readiness.Any(x=>x.Currency=="USD"&&x.Account=="一般口座"&&x.PublicFxRequired>0)&&readiness.Any(x=>x.Currency=="USD"&&x.Account=="特定口座"&&x.SpecificYenMissing>0),"readiness FX and strict specific evidence separated");
    var evidenceFile=Path.Combine(e2eDir,"private-evidence.xlsx");
    AcceptanceReadiness.ExportLocal(e2ePath,evidenceFile);
    using(var evidenceBook=new ClosedXML.Excel.XLWorkbook(evidenceFile))
    {
        var evidenceSheet=evidenceBook.Worksheet(1);
        Check(evidenceSheet.Cell(4,11).GetString()=="確認済期首数量"&&evidenceSheet.Cell(5,11).IsEmpty()&&evidenceSheet.Cell(5,12).IsEmpty()&&evidenceSheet.Cell(5,13).IsEmpty(),"local checklist leaves unverified evidence blank");
        Check(evidenceSheet.Cell(5,1).GetString()==readiness[0].Security&&!evidenceSheet.Cell(5,1).HasFormula,"local checklist preserves source identity as text");
        var openingRef=evidenceBook.Worksheet("原本期首残高参考");
        Check(openingRef.LastRowUsed()!.RowNumber()==6&&openingRef.Cell(5,1).GetString()=="A"&&openingRef.Cell(5,3).GetString()=="2024-12-31"&&openingRef.Cell(5,5).GetString()=="0"&&openingRef.Cell(5,7).GetString()=="Synthetic source wording / 特定対象:0口"&&openingRef.Cell(5,8).GetString()=="synthetic.pdf"&&openingRef.Cell(5,9).GetString()=="1","local opening reference retains original wording date and provenance");
        Check(openingRef.Cell(5,10).GetString().Contains("未確定")&&openingRef.CellsUsed().All(c=>!c.HasFormula),"local opening reference never confirms account split or basis");
    }
    var evidenceBytes=File.ReadAllBytes(evidenceFile);
    Reject(()=>AcceptanceReadiness.ExportLocal(e2ePath,evidenceFile),"local checklist refuses overwrite");
    Reject(()=>AcceptanceReadiness.ExportLocal(e2ePath,e2ePath),"local checklist refuses source overwrite");
    Check(File.ReadAllBytes(evidenceFile).SequenceEqual(evidenceBytes)&&System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(e2ePath)).SequenceEqual(beforeE2e),"local checklist output and original protected");
    var transferLedger=Path.Combine(e2eDir,"synthetic-transfers.xlsx");
    using(var wb=new XLWorkbook(e2ePath))
    {
        var tx=wb.Worksheet(NativeLedger.Integrated);
        void TransferRow(int row,params string[] values){for(int i=0;i<values.Length;i++)tx.Cell(row,i+1).Value=values[i];}
        TransferRow(11,"","お引出し","","","20","","","2025-07-01","","","synthetic.pdf","3","A","Synthetic USD MMF","特定口座","USD");
        TransferRow(12,"","お預り","20","","","","","2025-07-01","","","synthetic.pdf","4","A","Synthetic USD MMF","一般口座","USD");
        wb.Worksheet(NativeLedger.Index).Cell(6,4).Value="5";
        wb.SaveAs(transferLedger);
    }
    var corporateLedger=Path.Combine(e2eDir,"synthetic-corporate-evidence.xlsx");
    using(var wb=new XLWorkbook(transferLedger))
    {
        var tx=wb.Worksheet(NativeLedger.Integrated);
        tx.Cell(11,10).Value="株式分割・併合";tx.Cell(12,10).Value="株式分割・併合";
        wb.SaveAs(corporateLedger);
    }
    var corporateHash=System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(corporateLedger));
    var corporateEvidence=Path.Combine(e2eDir,"corporate-evidence.xlsx");
    AcceptanceReadiness.ExportLocal(corporateLedger,corporateEvidence);
    using(var wb=new XLWorkbook(corporateEvidence))
    {
        var ws=wb.Worksheet("分割併合資料確認");
        Check(ws.LastRowUsed()!.RowNumber()==5&&ws.Cell(5,4).GetString()=="11, 12"&&ws.Cell(5,5).GetString()=="20"&&ws.Cell(5,6).GetString()=="-20"&&ws.Cell(5,7).GetString().Contains("synthetic.pdf"),"corporate checklist groups original rows and account deltas");
        Check(Enumerable.Range(9,7).All(col=>ws.Cell(5,col).IsEmpty())&&ws.CellsUsed().All(c=>!c.HasFormula),"corporate checklist never guesses confirmation facts");
    }
    Check(corporateHash.SequenceEqual(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(corporateLedger))),"corporate checklist source unchanged");
    var transferHash=System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(transferLedger));
    var transferEvidence=Path.Combine(e2eDir,"transfer-evidence.xlsx");
    AcceptanceReadiness.ExportLocal(transferLedger,transferEvidence);
    using(var wb=new XLWorkbook(transferEvidence))
    {
        Check(wb.Worksheets.Count==5,"local checklist includes opening reference and three transfer sheets");
        var pair=wb.Worksheet("内部移管候補");
        Check(pair.Cell(5,8).GetString()=="11"&&pair.Cell(5,9).GetString()=="12"&&pair.Cell(5,14).GetString()=="要原本・簿価確認","local transfer candidate original row and unconfirmed status");
        Check(Enumerable.Range(15,5).All(col=>pair.Cell(5,col).IsEmpty()),"local transfer basis evidence remains blank");
        var leg=wb.Worksheet("全入出庫明細");
        Check(leg.LastRowUsed()!.RowNumber()==6&&leg.Cell(5,14).GetString()=="候補あり・未確定"&&Enumerable.Range(15,4).All(col=>leg.Cell(5,col).IsEmpty()&&leg.Cell(6,col).IsEmpty()),"local checklist all legs with blank confirmation");
        var opening=wb.Worksheet("移管銘柄期首確認");
        Check(opening.Cell(5,6).GetString()=="一般口座"&&opening.Cell(6,6).GetString()=="特定口座"&&Enumerable.Range(7,4).All(col=>opening.Cell(5,col).IsEmpty()&&opening.Cell(6,col).IsEmpty()),"local transfer account opening evidence not inferred");
        Check(wb.Worksheets.SelectMany(ws=>ws.CellsUsed()).All(cell=>!cell.HasFormula),"local transfer checklist literal cells only");
    }
    Check(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(transferLedger)).SequenceEqual(transferHash),"local transfer source unchanged");
    var groupedLedger=Path.Combine(e2eDir,"synthetic-grouped-transfers.xlsx");
    using(var wb=new XLWorkbook(transferLedger))
    {
        var tx=wb.Worksheet(NativeLedger.Integrated);
        tx.Cell(12,3).Value="8";
        for(int i=1;i<=16;i++)tx.Cell(13,i).Value=tx.Cell(12,i).GetString();
        tx.Cell(13,3).Value="12";tx.Cell(13,12).Value="5";
        wb.Worksheet(NativeLedger.Index).Cell(6,4).Value="6";
        wb.SaveAs(groupedLedger);
    }
    var groupedEvidence=Path.Combine(e2eDir,"grouped-evidence.xlsx");
    AcceptanceReadiness.ExportLocal(groupedLedger,groupedEvidence);
    using(var wb=new XLWorkbook(groupedEvidence))
    {
        var group=wb.Worksheet("複数明細移管候補");
        Check(group.Cell(5,5).GetString()=="20"&&group.Cell(5,8).GetString()=="11"&&group.Cell(5,9).GetString()=="12, 13"&&group.Cell(5,10).GetString()=="数量一致候補・未確定","local grouped checklist exact rows and quantity");
        Check(Enumerable.Range(11,4).All(col=>group.Cell(5,col).IsEmpty())&&wb.Worksheets.SelectMany(ws=>ws.CellsUsed()).All(cell=>!cell.HasFormula),"local grouped evidence unconfirmed literal cells");
    }
    var readinessAnonymous=AcceptanceReadiness.Anonymous(readiness);
    Check(readinessAnonymous.Steps.Any(x=>x.Check=="READINESS_LIST"&&x.Status=="PASS")&&!readinessAnonymous.Text.Contains("Synthetic")&&readinessAnonymous.Steps.Any(x=>x.Check=="TAX_ACCEPTANCE"&&x.Status=="NOT_RUN"),"readiness anonymous output never approves tax");
    Reject(()=>AcceptanceReadiness.Build(new Preview([],["invalid"])),"readiness refuses unresolved source");
    var dryAudit=OfflineAudit.Run(e2ePath);
    Check(dryAudit.Steps.Any(s=>s.Check=="JPY_ZERO_OPENING_DRY_RUN"&&s.Status=="PASS")&&dryAudit.Steps.Any(s=>s.Check=="ALL_ORDINARY_CALCULATED"&&s.Status=="NOT_RUN"),"offline audit calculates only explicit JPY zero opening");
    Check(dryAudit.Steps.Any(s=>s.Check=="TAX_ACCEPTANCE"&&s.Status=="NOT_RUN")&&!dryAudit.Text.Contains("Synthetic domestic")&&!dryAudit.Text.Contains("2000"),"offline audit private values omitted");
    Check(dryAudit.Steps.Any(s=>s.Check=="OPENING_QUANTITY_FEASIBILITY"&&s.Status=="PASS")&&dryAudit.Steps.Any(s=>s.Check=="ALL_ACCOUNT_SPLITS_UNIQUE"&&s.Status=="PASS"),"offline independent opening split feasibility");
    Check(dryAudit.Steps.Any(s=>s.Check=="JPY_SNAPSHOT_MEMORY_REPLAY"&&s.Status=="PASS")&&dryAudit.Steps.Any(s=>s.Check=="JPY_REAL_VALUE_EXCEL_MEMORY"&&s.Status=="PASS"),"offline JPY in-memory actual value snapshot and workbook round trip");
    Check(dryAudit.Steps.Any(s=>s.Check=="REAL_SQLITE_SAVE"&&s.Status=="NOT_RUN")&&dryAudit.Steps.Any(s=>s.Check=="PRINT_VISUAL"&&s.Status=="NOT_RUN"),"offline memory verification is not SQLite or physical print");
    Check(dryAudit.Steps.Any(s=>s.Check=="JPY_INDEPENDENT_AVERAGE_ROWS"&&s.Status=="PASS"),"offline JPY alternate calculation checked");
    Check(dryAudit.Steps.Any(s=>s.Check=="JPY_SQLITE_MEMORY_ROUND_TRIP"&&s.Status=="PASS"),"offline JPY actual SQLite in memory");
    var catalogZeroPath=Path.Combine(e2eDir,"catalog-zero.xlsx");
    using(var wb=new XLWorkbook(e2ePath))
    {
        wb.Worksheet(NativeLedger.Holdings).Row(7).Delete();
        wb.SaveAs(catalogZeroPath);
    }
    var catalogAudit=OfflineAudit.Run(catalogZeroPath);
    Check(catalogAudit.Steps.Any(s=>s.Check=="JPY_CATALOG_ZERO_DRY_RUN"&&s.Status=="PASS")&&catalogAudit.Steps.Any(s=>s.Check=="JPY_ZERO_OPENING_DRY_RUN"&&s.Status=="NOT_RUN"),"offline catalog zero separate from explicit holding");
    Check(catalogAudit.Steps.Any(s=>s.Check=="ALL_ORDINARY_CALCULATED"&&s.Status=="NOT_RUN")&&catalogAudit.Steps.Any(s=>s.Check=="OPENING_AND_AMOUNT_EVIDENCE"&&s.Status=="NOT_RUN"),"catalog zero never upgrades evidence");
    Check(catalogAudit.Steps.Any(s=>s.Check=="JPY_SNAPSHOT_MEMORY_REPLAY"&&s.Status=="PASS")&&catalogAudit.Steps.Any(s=>s.Check=="JPY_REAL_VALUE_EXCEL_MEMORY"&&s.Status=="PASS"),"catalog zero memory replay and actual value workbook");
    using(var nonEmpty=new MemoryStream())
    {
        nonEmpty.WriteByte(1);
        Reject(()=>ReferenceReports.WriteExcel(new ReportBook("synthetic","synthetic","synthetic",[]),nonEmpty),"memory export refuses nonempty stream");
    }
    Check(catalogAudit.Steps.Any(s=>s.Check=="JPY_SQLITE_MEMORY_ROUND_TRIP"&&s.Status=="PASS"),"catalog zero actual SQLite in memory");
    var fxAuditMissing=OfflineFxAudit.Run(e2ePath,e2eDir);
    Check(fxAuditMissing.Steps.Any(x=>x.Check=="FX_ANNUAL_FILES"&&x.Status=="BLOCKED")&&fxAuditMissing.Steps.Any(x=>x.Check=="FX_PUBLIC_COVERAGE"&&x.Status=="BLOCKED"),"offline FX missing public files blocked");
    Check(fxAuditMissing.Steps.Any(x=>x.Check=="ORIGINAL_UNCHANGED"&&x.Status=="PASS")&&fxAuditMissing.Steps.Any(x=>x.Check=="TAX_ACCEPTANCE"&&x.Status=="NOT_RUN")&&!fxAuditMissing.Text.Contains("Synthetic USD"),"offline FX privacy and unchanged source");
    // ExcelDataReader detects the workbook format by bytes; the synthetic
    // workbook is OOXML, not a claim to reproduce the public BIFF file format.
    var rateFixture=Path.Combine(e2eDir,"rate-fixture.xlsx");
    var rateInput=Path.Combine(e2eDir,"murc_2025.xls");
    void RateFixture(bool includeSellDay)
    {
        using var wb=new XLWorkbook();var sheet=wb.AddWorksheet("synthetic");
        sheet.Cell("C1").Value="USD";sheet.Cell("F1").Value="AUD";
        for(int j=0;j<6;j++)sheet.Cell(2,j+3).Value=new[]{"TTS","TTB","TTM"}[j%3];
        void DayRow(int row,DateTime day)
        {
            sheet.Cell(row,1).Value=day;
            for(int j=0;j<6;j++)sheet.Cell(row,j+3).Value=new[]{150,148,149,98,94,96}[j];
        }
        DayRow(3,new(2025,1,6));
        if(includeSellDay)DayRow(4,new(2025,1,9));
        wb.SaveAs(rateFixture);File.Copy(rateFixture,rateInput,true);
    }
    RateFixture(true);
    var publicFileBefore=System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(rateInput));
    var selectedYearFiles=FxYearAcquisition.Load([2025,2026],new Dictionary<int,IReadOnlyList<FxQuote>>(),
        (year,_)=>MurcAnnual.ReadFile(e2eDir,year),default,false);
    Check(selectedYearFiles.Count==1&&selectedYearFiles.ContainsKey(2025)&&!selectedYearFiles.ContainsKey(2026),"local annual selection missing year stays missing");
    Check(publicFileBefore.SequenceEqual(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(rateInput))),"local annual file unchanged");
    var cachedFixture=selectedYearFiles[2025];
    var cachedYear=FxYearAcquisition.Load([2025],selectedYearFiles,(_,_)=>throw new Exception("should not fetch"),default,true);
    Check(cachedYear.Count==1,"selected annual cache avoids unnecessary request");
    var badYear=FxYearAcquisition.Load([2026],new Dictionary<int,IReadOnlyList<FxQuote>>(),(_,_)=>cachedFixture,default,false);
    Check(badYear.Count==0,"annual acquisition wrong year rejected");
    int publicRequests=0;
    var failedYears=FxYearAcquisition.Load([2025,2026],new Dictionary<int,IReadOnlyList<FxQuote>>(),(_,_)=>{
        publicRequests++;throw new HttpRequestException("synthetic failure");
    },default,true);
    Check(failedYears.Count==0&&publicRequests==1,"normal FX acquisition stops after network failure");
    using(var handler=new PublicFxFixtureHandler(File.ReadAllBytes(rateInput)))
    using(var client=new HttpClient(handler))
    {
        var online=OfflineFxAudit.RunPublic(e2ePath,client);
        Check(online.Steps.Any(x=>x.Check=="FX_PUBLIC_COVERAGE"&&x.Status=="PASS")&&online.Steps.Any(x=>x.Check=="FX_EXPLICIT_ZERO_OPENING_DRY_RUN"&&x.Status=="PASS"),"public FX audit integration with exact-day fixture");
        Check(handler.Requests.SequenceEqual(new[]{MurcAnnual.Address(2025).AbsoluteUri}),"public FX audit requests only annual URL");
        var fetched=MurcAnnual.FetchWithBytesAsync(client,2025).GetAwaiter().GetResult();
        Check(fetched.Bytes.SequenceEqual(File.ReadAllBytes(rateInput)),"public FX retained source bytes exactly");
        Check(fetched.Quotes.SequenceEqual(MurcAnnual.ReadFile(e2eDir,2025)),"public FX retained bytes reparse to identical quotes");
        Check(handler.Requests.Count==2&&handler.Requests.All(x=>x==MurcAnnual.Address(2025).AbsoluteUri),"public FX source retention makes exactly one additional annual request");
        handler.Fail=true;
        Check(OfflineFxAudit.RunPublic(e2ePath,client).Steps.Any(x=>x.Check=="FX_ANNUAL_FILES"&&x.Status=="BLOCKED"),"public FX audit network failure blocks");
        handler.Fail=false;handler.CancelResponse=true;
        var cancelled=OfflineFxAudit.RunPublic(e2ePath,client);
        Check(cancelled.Steps.Any(x=>x.Check=="FX_DOWNLOAD_COMPLETED"&&x.Status=="BLOCKED")&&cancelled.Steps.Any(x=>x.Check=="ORIGINAL_UNCHANGED"&&x.Status=="PASS"),"public FX cancelled response returns blocked diagnostic");
        using var preCancelled=new CancellationTokenSource();preCancelled.Cancel();
        var countBefore=handler.Requests.Count;
        var stopped=OfflineFxAudit.RunPublic(e2ePath,client,cancellationToken:preCancelled.Token);
        Check(handler.Requests.Count==countBefore&&stopped.Steps.Any(x=>x.Check=="FX_DOWNLOAD_COMPLETED"&&x.Status=="BLOCKED"),"public FX pre-cancel makes no request");
    }
    var separatorProbe=new InlineReportAmount(45123m,300m);
    Check(separatorProbe.MatchesExcelText("(300)\n45,123")&&separatorProbe.MatchesExcelText("(300)\r\n45,123"),"stacked amount LF and CRLF equivalence");
    foreach(var invalid in new[]{"(300)\r45,123","(300)\n\n45,123","(300)\r\r\n45,123","(301)\n45,123","(300)\n45,124","45,123\n(300)","300\n45,123","(300)\n45,123 ","(300)45,123"})
        Check(!separatorProbe.MatchesExcelText(invalid),"stacked amount rejects altered content or separator");
    Check(!new InlineReportAmount(45123m,null).MatchesExcelText("45,123\r\n"),"yen only rejects added separator");
    // Synthetic isolation of the rich-text writer before the full FX replay.
    foreach(var amount in new InlineReportAmount[]{new(45123m,300m),new(0m,0m),new(123.456m,0.123m),new(null,null),new(45123m,null)})
    {
        using var amountStream=new MemoryStream();
        using var amountBook=new ClosedXML.Excel.XLWorkbook();
        var amountCell=amountBook.AddWorksheet("Synthetic").Cell("A1");
        amountCell.Value=amount.Text;
        amount.WriteExcel(amountCell);
        Check(amountCell.GetString()==amount.Text,"stacked amount exact text before save");
        amountBook.SaveAs(amountStream);
        using var amountReadStream=new MemoryStream(amountStream.ToArray());
        using var amountReadBook=new ClosedXML.Excel.XLWorkbook(amountReadStream);
        var reopenedAmount=amountReadBook.Worksheet(1).Cell("A1");
        // These values are exclusively hard-coded synthetic fixtures above.
        // Inspect the serialized XML and exact reopened code units, not customer workbooks.
        if(!amount.MatchesExcelText(reopenedAmount.GetString()))
        {
            string Units(string value)=>string.Join(",",value.Select(ch=>((int)ch).ToString("X4")));
            Console.WriteLine("SYNTHETIC_STACK_EXPECTED="+Units(amount.Text));
            Console.WriteLine("SYNTHETIC_STACK_REOPENED="+Units(reopenedAmount.GetString()));
            using var zipStream=new MemoryStream(amountStream.ToArray());
            using var zip=new System.IO.Compression.ZipArchive(zipStream,System.IO.Compression.ZipArchiveMode.Read);
            foreach(var entry in zip.Entries.Where(e=>e.FullName=="xl/sharedStrings.xml"||e.FullName=="xl/worksheets/sheet1.xml"))
            {
                using var reader=new StreamReader(entry.Open());
                Console.WriteLine("SYNTHETIC_STACK_XML="+reader.ReadToEnd());
            }
        }
        Check(!reopenedAmount.HasFormula&&amount.MatchesExcelText(reopenedAmount.GetString()),"stacked amount exact text after reopen");
    }
    var fxAuditGood=OfflineFxAudit.RunDiagnostic(e2ePath,e2eDir,code=>Console.WriteLine("FX_WORKBOOK_DIAGNOSTIC="+code));
    Check(fxAuditGood.Steps.Any(x=>x.Check=="FX_PUBLIC_COVERAGE"&&x.Status=="PASS")&&fxAuditGood.Steps.Any(x=>x.Check=="FX_EXACT_DAY_DIRECTION_AMOUNT"&&x.Status=="PASS")&&fxAuditGood.Steps.Any(x=>x.Check=="FX_EXPLICIT_ZERO_OPENING_DRY_RUN"&&x.Status=="PASS"),"offline FX exact day direction and zero-opening calculation");
    Check(fxAuditGood.Steps.Any(s=>s.Check=="FX_INDEPENDENT_AVERAGE_ROWS"&&s.Status=="PASS"),"offline FX alternate calculation checked");
    Check(fxAuditGood.Steps.Any(s=>s.Check=="FX_SQLITE_MEMORY_ROUND_TRIP"&&s.Status=="PASS"),"offline FX actual SQLite in memory");
    Check(fxAuditGood.Steps.Any(s=>s.Check=="FX_REAL_VALUE_EXCEL_MEMORY"&&s.Status=="PASS"),"offline FX actual value Excel replay");
    Check(fxAuditGood.Steps.Any(s=>s.Check=="FX_REAL_SQLITE_SAVE"&&s.Status=="NOT_RUN"),"offline FX disk audit opt-in only");
    var fxAuditPresentation=AcceptancePresentation.Japanese(fxAuditGood);
    Check(fxAuditPresentation.Contains("合格　外貨・実額Excel帳票のメモリ内検証")
          &&fxAuditPresentation.Contains("未実施・対象外　外貨・実ディスクへの顧客DB保存")
          &&!fxAuditPresentation.Contains("未分類の検証項目"),"offline FX report preserves actual pass and disk not-run");
    var diskAuditDir=Path.Combine(e2eDir,"fx-disk-audit");
    Directory.CreateDirectory(diskAuditDir);
    var diskAudit=OfflineFxAudit.Run(e2ePath,e2eDir,diskDirectory:diskAuditDir);
    Check(diskAudit.Steps.Any(s=>s.Check=="FX_REAL_SQLITE_SAVE"&&s.Status=="PASS")&&!Directory.EnumerateFileSystemEntries(diskAuditDir).Any(),"offline FX disk round trip and cleanup");
    Check(AcceptancePresentation.Japanese(diskAudit).Contains("合格　外貨・実ディスクへの顧客DB保存"),
          "offline FX disk pass is labeled separately");
    var fxAuditDiskBlocked=OfflineFxAudit.Run(e2ePath,e2eDir,diskDirectory:Path.Combine(diskAuditDir,"absent"));
    Check(fxAuditDiskBlocked.Steps.Any(s=>s.Check=="FX_REAL_SQLITE_SAVE"&&s.Status=="BLOCKED"),"offline FX disk unavailable blocked");
    var fxAuditBlockedPresentation=AcceptancePresentation.Japanese(fxAuditDiskBlocked);
    Check(fxAuditBlockedPresentation.StartsWith("要確認：")
          &&fxAuditBlockedPresentation.Contains("要確認　外貨・実ディスクへの顧客DB保存"),
          "offline FX unavailable disk remains blocked in Japanese report");
    var fxCatalogPath=Path.Combine(e2eDir,"fx-catalog-zero.xlsx");
    using(var wb=new XLWorkbook(e2ePath))
    {
        wb.Worksheet(NativeLedger.Holdings).Row(6).Delete();
        wb.SaveAs(fxCatalogPath);
    }
    var fxCatalogHash=System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(fxCatalogPath));
    var fxCatalog=OfflineFxAudit.Run(fxCatalogPath,e2eDir,diskDirectory:diskAuditDir);
    bool FxCatalogStatus(string check,string status)=>fxCatalog.Steps.Any(x=>x.Check==check&&x.Status==status);
    Check(FxCatalogStatus("FX_CATALOG_ZERO_DRY_RUN","PASS")&&FxCatalogStatus("FX_EXPLICIT_ZERO_OPENING_DRY_RUN","NOT_RUN"),"foreign catalog zero remains distinct from explicit holding");
    Check(FxCatalogStatus("FX_INDEPENDENT_AVERAGE_ROWS","PASS")&&FxCatalogStatus("FX_REAL_VALUE_EXCEL_MEMORY","PASS")&&FxCatalogStatus("FX_SQLITE_MEMORY_ROUND_TRIP","PASS")&&FxCatalogStatus("FX_REAL_SQLITE_SAVE","PASS"),"foreign catalog zero technical end to end replay");
    Check(FxCatalogStatus("OPENING_AND_AMOUNT_EVIDENCE","NOT_RUN")&&FxCatalogStatus("INDEPENDENT_VALUES_MATCH","NOT_RUN")&&FxCatalogStatus("TAX_ACCEPTANCE","NOT_RUN"),"foreign catalog zero never upgrades evidence");
    Check(!Directory.EnumerateFileSystemEntries(diskAuditDir).Any()&&System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(fxCatalogPath)).SequenceEqual(fxCatalogHash),"foreign catalog zero cleans database and preserves original");
    RateFixture(false);
    Check(OfflineFxAudit.Run(fxCatalogPath,e2eDir).Steps.Any(x=>x.Check=="FX_PUBLIC_COVERAGE"&&x.Status=="BLOCKED"),"foreign catalog zero cannot bypass missing exact-day FX");
    Check(OfflineFxAudit.Run(e2ePath,e2eDir).Steps.Any(x=>x.Check=="FX_PUBLIC_COVERAGE"&&x.Status=="BLOCKED"),"offline FX never substitutes previous day");
    var imported=LedgerReader.Read(e2ePath);
    Check(imported.Issues.Count==0&&imported.Native?.CheckComplete==true&&imported.Native.Checks.Count==2,"E2E native file import and independent quantities");
    var prepared=NativeCalculation.Prepare(imported.Native!,["A","B"],true);
    var rangeE2e=Scope.DateRange(prepared);
    var selectedE2e=Scope.Select(prepared,rangeE2e.Start,rangeE2e.End,Scope.Keys(prepared));
    var openE2e=Scope.Requirements(prepared,selectedE2e).ToDictionary(x=>x.Key,_=>new Opening(0,0,0));
    var quotesE2e=new FxQuote[]{new(new(2025,1,6),"USD",150,148,149),new(new(2025,1,9),"USD",154,152,153)};
    var overridesE2e=new Dictionary<(string,int),FxOverride>{{(prepared.Trades.Single(x=>x.Row==8).Source,8),new(FxType.TTM,153)}};
    var transferTargets=new TransferEvidenceTarget[]{new("手動",[100,103],[101,104],transferDate)};
    var transferForm=Path.Combine(e2eDir,"selected-transfer.xlsx");
    TransferEvidenceSheet.Export(groupedNative,"X",transferTargets,transferForm);
    Reject(()=>TransferEvidenceSheet.Read(groupedNative,"X",transferTargets,transferForm),"transfer sheet blank costs rejected");
    Reject(()=>TransferEvidenceSheet.Export(groupedNative,"X",transferTargets,transferForm),"transfer sheet overwrite blocked");
    Reject(()=>TransferEvidenceSheet.Export(groupedNative,"X",[new("手動",[100],[101],transferDate)],Path.Combine(e2eDir,"incomplete-transfer.xlsx")),"transfer sheet incomplete group rejected");
    var filledTransfer=Path.Combine(e2eDir,"filled-transfer.xlsx");
    using(var wb=new XLWorkbook(transferForm))
    {
        var ws=wb.Worksheet(1);
        Check(ws.Cell(5,5).GetString()=="100, 103"&&ws.Cell(5,6).GetString()=="101, 104"&&ws.Cell(5,9).IsEmpty()&&ws.Cell(5,11).IsEmpty(),"transfer sheet exact rows no inferred costs");
        ws.Cell(5,9).Value="4800";ws.Cell(5,10).Value="4800";ws.Cell(5,11).Value="synthetic group source";wb.SaveAs(filledTransfer);
    }
    var readTransfer=TransferEvidenceSheet.Read(groupedNative,"X",transferTargets,filledTransfer).Single();
    Check(readTransfer.ForeignCost==4800&&readTransfer.YenCost==4800&&readTransfer.BasisEvidence=="synthetic group source","transfer sheet verified manual group");
    Reject(()=>TransferEvidenceSheet.Read(groupedNative,"X",[new("手動",[103,100],[101,104],transferDate)],filledTransfer),"transfer sheet different grouping order rejected");
    var changedTransfer=Path.Combine(e2eDir,"changed-transfer.xlsx");
    using(var wb=new XLWorkbook(filledTransfer)){wb.Worksheet(1).Cell(5,7).Value="41";wb.SaveAs(changedTransfer);}
    Reject(()=>TransferEvidenceSheet.Read(groupedNative,"X",transferTargets,changedTransfer),"transfer sheet changed quantity rejected");
    var formulaTransfer=Path.Combine(e2eDir,"formula-transfer.xlsx");
    using(var wb=new XLWorkbook(filledTransfer)){wb.Worksheet(1).Cell(5,9).FormulaA1="4800";wb.SaveAs(formulaTransfer);}
    Reject(()=>TransferEvidenceSheet.Read(groupedNative,"X",transferTargets,formulaTransfer),"transfer sheet formula rejected");
    var mixedTargets=new TransferEvidenceTarget[]{new("内部",[100],[101],transferDate),new("外部",[],[105],mixedDay)};
    var mixedForm=Path.Combine(e2eDir,"mixed-transfer.xlsx");
    TransferEvidenceSheet.Export(mixedNative,"X",mixedTargets,mixedForm);
    using(var wb=new XLWorkbook(mixedForm))
    {
        var ws=wb.Worksheet(1);
        ws.Cell(5,9).Value="4800";ws.Cell(5,10).Value="4800";ws.Cell(5,11).Value="synthetic internal source";
        ws.Cell(6,9).Value="2200";ws.Cell(6,10).Value="2200";ws.Cell(6,11).Value="synthetic external basis";wb.Save();
    }
    Reject(()=>TransferEvidenceSheet.Read(mixedNative,"X",mixedTargets,mixedForm),"transfer sheet missing external counterparty rejected");
    using(var wb=new XLWorkbook(mixedForm)){wb.Worksheet(1).Cell(6,12).Value="synthetic external counterparty";wb.Save();}
    var mixedEntries=TransferEvidenceSheet.Read(mixedNative,"X",mixedTargets,mixedForm);
    Check(mixedEntries.Length==2&&mixedEntries[1].CounterpartyEvidence=="synthetic external counterparty"&&mixedEntries[1].YenCost==2200,"transfer sheet mixed external evidence");
    var externalTargets=new TransferEvidenceTarget[]{new("外部",[],[101],transferDate)};
    var foreignForm=Path.Combine(e2eDir,"foreign-transfer.xlsx");
    TransferEvidenceSheet.Export(fxExternalPreview,"X",externalTargets,foreignForm);
    using(var wb=new XLWorkbook(foreignForm))
    {
        var ws=wb.Worksheet(1);ws.Cell(5,9).Value="40";ws.Cell(5,10).Value="4000";ws.Cell(5,11).Value="synthetic FX basis";ws.Cell(5,12).Value="synthetic outside evidence";wb.Save();
    }
    var foreignEntry=TransferEvidenceSheet.Read(fxExternalPreview,"X",externalTargets,foreignForm).Single();
    Check(foreignEntry.ForeignCost==40&&foreignEntry.YenCost==4000,"transfer sheet FX costs distinct");
    var openingForm=Path.Combine(e2eDir,"opening-form.xlsx");
    OpeningEvidenceSheet.Export(prepared,selectedE2e,openingForm);
    var openingFormBytes=File.ReadAllBytes(openingForm);
    Reject(()=>OpeningEvidenceSheet.Read(prepared,selectedE2e,openingForm),"opening form blank entries rejected");
    Reject(()=>OpeningEvidenceSheet.Export(prepared,selectedE2e,openingForm),"opening form refuses overwrite");
    Check(openingFormBytes.SequenceEqual(File.ReadAllBytes(openingForm)),"opening form unchanged after overwrite rejection");
    var completedForm=Path.Combine(e2eDir,"opening-completed.xlsx");
    using(var wb=new XLWorkbook(openingForm))
    {
        var ws=wb.Worksheet(1);
        Check(ws.CellsUsed().All(x=>!x.HasFormula)&&ws.Cell(5,7).IsEmpty()&&ws.Cell(5,10).IsEmpty(),"opening form no inferred values or formulas");
        for(int i=5;i<=8;i++){ws.Cell(i,7).Value="0";ws.Cell(i,8).Value="0";ws.Cell(i,9).Value="0";ws.Cell(i,10).Value="synthetic opening statement";}
        wb.SaveAs(completedForm);
    }
    var completed=OpeningEvidenceSheet.Read(prepared,selectedE2e,completedForm);
    Check(completed.Length==4&&completed.All(x=>x.Value==new Opening(0,0,0)&&x.Evidence=="synthetic opening statement"),"opening form exact validated account values");
    var reloadedPrepared=NativeCalculation.Prepare(LedgerReader.Read(e2ePath).Native!,["A","B"],true);
    Check(OpeningEvidenceSheet.Read(reloadedPrepared,Scope.Select(reloadedPrepared,rangeE2e.Start,rangeE2e.End,Scope.Keys(reloadedPrepared)),completedForm).SequenceEqual(completed),"opening form same ledger reimport accepted");
    Reject(()=>OpeningEvidenceSheet.Read(prepared,Scope.Select(prepared,rangeE2e.Start,rangeE2e.End,[Scope.Keys(prepared)[0]]),completedForm),"opening form wrong selection rejected");
    Reject(()=>OpeningEvidenceSheet.Read(prepared,Scope.Select(prepared,rangeE2e.Start,rangeE2e.Start,Scope.Keys(prepared)),completedForm),"opening form wrong period rejected");
    void BadOpening(string name,Action<IXLWorksheet> change)
    {
        var bad=Path.Combine(e2eDir,name+".xlsx");using(var wb=new XLWorkbook(completedForm)){change(wb.Worksheet(1));wb.SaveAs(bad);}
        Reject(()=>OpeningEvidenceSheet.Read(prepared,selectedE2e,bad),"opening form rejects "+name);
    }
    BadOpening("formula",w=>w.Cell(5,7).FormulaA1="0");
    BadOpening("wrong-account",w=>w.Cell(5,3).Value="別口座");
    BadOpening("quantity",w=>w.Cell(5,7).Value="1");
    BadOpening("no-evidence",w=>w.Cell(5,10).Value="");
    BadOpening("numeric-cell",w=>w.Cell(5,7).Value=0);
    BadOpening("digest",w=>w.Cell(2,2).Value="different");
    var snapshotE2e=WorkSnapshot.Capture("synthetic-e2e",prepared,selectedE2e,openE2e,quotesE2e,overridesE2e).WithOpeningEvidence(completed);
    Reject(()=>(snapshotE2e with {OpeningEvidence=[completed[0] with {Value=new Opening(1,1,1)},..completed.Skip(1)]}).Replay(),"saved opening evidence must match openings");
    var kA=new SecurityKey("Synthetic USD MMF [A]","USD");var kB=new SecurityKey("Synthetic domestic [B]","JPY");
    var aGeneral=snapshotE2e.Result.Accounts.Single(x=>x.Key==new AccountKey(kA,Account.General));
    var aSpecific=snapshotE2e.Result.Accounts.Single(x=>x.Key==new AccountKey(kA,Account.Specific));
    var bGeneral=snapshotE2e.Result.Accounts.Single(x=>x.Key==new AccountKey(kB,Account.General));
    Check(aGeneral.Quantity==200&&aGeneral.YenCost==30000&&aGeneral.Gain==300&&aSpecific.Quantity==50&&aSpecific.YenCost==7500,"E2E independent USD expected values");
    Check(bGeneral.Quantity==10&&bGeneral.YenCost==1000&&bGeneral.Gain==200,"E2E independent JPY expected values");
    var basisE2e=snapshotE2e.WithBasis(aGeneral.Key,new(BasisProfile.GeneralMmf,100,2),true);
    Check(basisE2e.BasisComparisons.Single().ClosingUnit==15000&&basisE2e.BasisComparisons.Single().Rows[1].Gain==300,"E2E product basis");
    var storeE2e=new WorkStore(Path.Combine(e2eDir,"synthetic.sqlite"));var savedE2e=storeE2e.Save(basisE2e);
    var restoredE2e=new WorkStore(Path.Combine(e2eDir,"synthetic.sqlite")).Load(savedE2e.Id,"synthetic-e2e");
    Check(restoredE2e.Result.Details.Count==5&&restoredE2e.BasisComparisons.Length==1&&restoredE2e.Preview.NativeEvidence!.Identities.Length==2,"E2E restore source and calculations");
    Check(restoredE2e.OpeningEvidence.SequenceEqual(completed),"opening evidence SQLite round trip");
    var e2eUnits=storeE2e.CustomerGeneralUnitOptions("synthetic-e2e");
    Check(e2eUnits.Length==2&&e2eUnits.Single(x=>x.Currency=="USD").Quote==100&&e2eUnits.Single(x=>x.Currency=="JPY").Unit==null,"customer units ordinary multi-security snapshot distinct product quotes");
    var usdChoice=e2eUnits.Single(x=>x.Currency=="USD");
    var jpyChoice=e2eUnits.Single(x=>x.Currency=="JPY");
    var uniqueDay=usdChoice.AsOf!.Value;
    Check(WorkStore.UniqueCustomerUnitChoices(e2eUnits,uniqueDay).SequenceEqual(new[]{usdChoice.Choice}),"customer units bulk selection unique ready history");
    Check(WorkStore.UniqueCustomerUnitChoices([usdChoice,usdChoice with {Choice=usdChoice.Choice with {Reference=new(Guid.NewGuid(),SpecialHistoryKind.Ordinary),Ready=false}}],uniqueDay).Length==0,"customer units bulk selection refuses alternate incomplete history");
    Check(WorkStore.UniqueCustomerUnitChoices([usdChoice,usdChoice with {Choice=usdChoice.Choice with {Key=new("Renamed security","USD"),AsOf=null}}],uniqueDay).Length==0,"customer units bulk selection refuses duplicate native code");
    var nativeEvidence=restoredE2e.Preview.NativeEvidence!;
    var auditPrior=uniqueDay.AddDays(-1);
    var auditRawName=nativeEvidence.Source.Securities.Single(s=>s.Code=="A").Name;
    var auditSource=new NativePreview([
        new("A",auditRawName,"A",0,10,10),
        new("UNSELECTED","Synthetic unselected","U",0,1,1),
        new("ZERO","Synthetic zero","Z",0,0,0)
    ],[],[
        new(uniqueDay,"A",auditRawName,10,"10","","","synthetic.pdf","2"),
        new(uniqueDay,"UNSELECTED","Synthetic unselected",1,"1","","","synthetic.pdf","2"),
        new(uniqueDay,"ZERO","Synthetic zero",0,"0","","","synthetic.pdf","2"),
        new(auditPrior,"A",auditRawName,10,"10","","","synthetic.pdf","1"),
        new(auditPrior,"UNSELECTED","Synthetic unselected",1,"1","","","synthetic.pdf","1")
    ]){CheckComplete=true,Checks=[new(uniqueDay,"A",10,0,10,10,0,10),new(uniqueDay,"UNSELECTED",1,0,1,1,0,1)]};
    var auditSelected=usdChoice with {Quantity=5};
    var coverage=WorkStore.AuditCustomerUnitInventory([auditSource],uniqueDay,[auditSelected]);
    Check(coverage.Length==2&&coverage.Single(x=>x.Code=="A").Status=="選択済・全口座数量範囲内"&&coverage.Single(x=>x.Code=="UNSELECTED").Status.StartsWith("未照合"),"customer inventory reveals omitted original holdings and excludes zero/other dates");
    Check(WorkStore.AuditCustomerUnitInventory([auditSource,auditSource with {Holdings=[auditSource.Holdings[0] with {Quantity=11}]}],uniqueDay,[auditSelected]).Single(x=>x.Code=="A").Status=="原本残高・照合要確認","customer inventory refuses conflicting original quantities");
    Check(WorkStore.AuditCustomerUnitInventory([auditSource],uniqueDay,[auditSelected with {Quantity=11}]).Single(x=>x.Code=="A").Status=="選択履歴・数量要確認","customer inventory refuses general quantity above all accounts");
    Check(WorkStore.AuditCustomerUnitInventory([auditSource],uniqueDay.AddDays(1),[auditSelected]).Length==0,"customer inventory does not project another date");
    Check(WorkStore.AuditCustomerUnitInventory([auditSource],uniqueDay,[auditSelected with {Choice=auditSelected.Choice with {Code="ZERO"}}]).Single(x=>x.Code=="ZERO").Status=="選択履歴・数量要確認","customer inventory reveals selected positive quantity against zero original");
    Check(WorkStore.AuditCustomerUnitInventory([auditSource],uniqueDay,[auditSelected with {Choice=auditSelected.Choice with {Code="MISSING"}}]).Single(x=>x.Code=="MISSING").Status=="同一基準日の原本残高なし・別途確認","customer inventory reveals missing selected code");
    Check(WorkStore.AuditCustomerUnitInventory([auditSource],uniqueDay,[auditSelected with {Choice=auditSelected.Choice with {Code=""}}]).Single(x=>x.Code=="").TotalQuantity==null,"customer inventory refuses name-only matching");
    Check(WorkStore.AuditCustomerUnitInventory([],uniqueDay,[auditSelected]).Single().Status=="同一基準日の原本残高なし・別途確認","customer inventory reveals positive selection without original sources");
    Check(WorkStore.AuditCustomerUnitInventory([auditSource],uniqueDay,[auditSelected with {Choice=auditSelected.Choice with {Code="OTHERDAY"}}]).Single(x=>x.Code=="OTHERDAY").TotalQuantity==null,"customer inventory refuses cross-date matching");
    CustomerUnitInventoryRow InventoryA(NativePreview source,CustomerUnitRow selected)
        =>WorkStore.AuditCustomerUnitInventory([source],uniqueDay,[selected]).Single(x=>x.Code=="A");
    var missingAuditA=auditSource with {Checks=auditSource.Checks.Where(x=>x.Code!="A").ToArray()};
    Check(InventoryA(missingAuditA,auditSelected).Status=="原本残高・照合要確認","inventory source flag and other-code check cannot replace selected code chain");
    Check(InventoryA(auditSource with {Checks=[]},auditSelected).Status=="原本残高・照合要確認","inventory refuses vacuous checked source");
    Check(InventoryA(auditSource with {Checks=[..auditSource.Checks,auditSource.Checks[0]]},auditSelected).Status=="原本残高・照合要確認","inventory duplicate code/date check held");
    Check(InventoryA(auditSource with {Holdings=[..auditSource.Holdings,auditSource.Holdings[0]]},auditSelected).Status=="原本残高・照合要確認","inventory duplicate code/date holding held");
    Check(InventoryA(auditSource with {Checks=[auditSource.Checks[0] with {Prior=11,Closing=11,ReportedPrior=11,ReportedClosing=11},auditSource.Checks[1]]},auditSelected).Status=="原本残高・照合要確認","inventory refuses internally matching check that contradicts original holdings");
    Check(InventoryA(auditSource,auditSelected with {Choice=auditSelected.Choice with {Key=new("Different synthetic name",auditSelected.Currency)}}).Status=="選択履歴・銘柄名要確認","inventory does not accept selected code with different name");
    Check(InventoryA(auditSource with {Holdings=auditSource.Holdings.Select(h=>h.Code=="A"?h with {Name="Historical synthetic title"}:h).ToArray()},auditSelected).Status=="選択済・全口座数量範囲内","inventory uses exact indexed calculation identity rather than historical display name");
    Check(InventoryA(auditSource with {Securities=auditSource.Securities.Select(x=>x.Code=="A"?x with {Name="Different indexed security"}:x).ToArray()},auditSelected).Status=="選択履歴・銘柄名要確認","inventory mismatched indexed calculation identity held");
    Check(WorkStore.AuditCustomerUnitInventory([missingAuditA],uniqueDay,[auditSelected]).Single(x=>x.Code=="UNSELECTED").Status.StartsWith("未照合"),"inventory missing one code check does not discard intact sibling source");
    Check(storeE2e.CustomerGeneralUnitInventory("synthetic-e2e",uniqueDay,[usdChoice]).Any(x=>x.Code=="A"),"customer inventory loads saved original source");
    var partialCoverageBook=storeE2e.BuildCustomerGeneralUnitReport("synthetic-e2e",uniqueDay,[usdChoice.Choice]);
    Check(partialCoverageBook.Pages.All(x=>x.Scope.Contains("対象2件・範囲確認1件・要確認1件")&&x.Scope.Contains("全保有銘柄")),"partial general units report persists unresolved holding count");
    using(var partialCoverageExcel=new MemoryStream())
    {
        ReferenceReports.WriteExcel(partialCoverageBook,partialCoverageExcel);partialCoverageExcel.Position=0;
        using var wb=new XLWorkbook(partialCoverageExcel);
        Check(wb.Worksheet(1).Cell(4,1).GetString().Contains("要確認1件"),"general units Excel retains coverage warning");
    }
    var alteredChecks=nativeEvidence.Source.Checks.Select(x=>x.Code=="A"?x with {Prior=x.Prior+1,Closing=x.Closing+1,ReportedPrior=x.ReportedPrior+1,ReportedClosing=x.ReportedClosing+1}:x).ToArray();
    var changedNative=nativeEvidence.Source with {Checks=alteredChecks};
    // Keep the downstream predicate tested, even though Prepare now rejects these
    // fixtures earlier. No production bypass flag and no corrupt record is saved.
    void InvalidUnitSource(NativePreview source,string label)
    {
        Reject(()=>NativeCalculation.Prepare(source,["A","B"],true),label+": intake");
        var forged=restoredE2e with {Preview=prepared with {NativeEvidence=nativeEvidence with {Source=source}}};
        Reject(()=>NativeCalculation.Verify(forged.Preview),label+": replay");
        var predicate=typeof(WorkStore).GetMethod("NativeUnitCheckpoint",System.Reflection.BindingFlags.NonPublic|System.Reflection.BindingFlags.Static)
            ?? throw new Exception("missing independent unit-checkpoint predicate");
        var id=nativeEvidence.Identities.Single(x=>x.Code=="A");
        Check(predicate.Invoke(null,[forged,aGeneral,id,uniqueDay]) is false,label+": independent downstream raw unit checkpoint");
    }
    InvalidUnitSource(changedNative,"customer units reject contradictory reported chain");
    // A real native layout may omit a security's check before its first trade,
    // but it must never omit a check in any period with holdings or trade activity.
    var unitSource=nativeEvidence.Source;
    var beforeTradeDay=new DateOnly(2025,1,2);
    var zeroMarker=unitSource.Holdings.First(x=>x.Code=="B") with {Date=beforeTradeDay,Quantity=0};
    var sparseUnitSource=unitSource with {Holdings=[..unitSource.Holdings,zeroMarker]};
    CustomerUnitRow UnitFromSource(NativePreview source,string customer)
    {
        var preview=NativeCalculation.Prepare(source,["A","B"],true);
        var work=WorkSnapshot.Capture(customer,preview,Scope.Select(preview,selectedE2e.Start,selectedE2e.End,selectedE2e.Keys),openE2e,quotesE2e,overridesE2e)
            .WithBasis(aGeneral.Key,new(BasisProfile.GeneralMmf,100,2),true);
        storeE2e.Save(work);
        return storeE2e.CustomerGeneralUnitOptions(customer).Single(x=>x.Currency=="USD");
    }
    var sparseUnit=UnitFromSource(sparseUnitSource,"sparse-zero-unit");
    Check(sparseUnit.Choice.Ready&&sparseUnit.AsOf==uniqueDay&&sparseUnit.Unit==usdChoice.Unit,"customer units accept omitted zero-to-zero no-trade checkpoint");
    var activeMarker=unitSource.Holdings.Single(x=>x.Code=="A"&&x.Date==uniqueDay) with {Date=new DateOnly(2025,3,31)};
    InvalidUnitSource(unitSource with {Holdings=[..unitSource.Holdings,activeMarker]},"customer units reject omitted active checkpoint");
    var finalHolding=unitSource.Holdings.Single(x=>x.Code=="A"&&x.Date==uniqueDay);
    InvalidUnitSource(unitSource with {Holdings=unitSource.Holdings.Select(x=>x==finalHolding?x with {Quantity=x.Quantity+1}:x).ToArray()},"customer units reject inconsistent original holding despite matching check chain");
    InvalidUnitSource(unitSource with {Holdings=[..unitSource.Holdings,finalHolding]},"customer units reject duplicate holding");
    var finalCheck=unitSource.Checks.Single(x=>x.Code=="A");
    InvalidUnitSource(unitSource with {Checks=[..unitSource.Checks,finalCheck]},"customer units reject duplicate checkpoint");
    InvalidUnitSource(unitSource with {Checks=[..unitSource.Checks,finalCheck with {Date=beforeTradeDay}]},"customer units reject checkpoint outside source dates");



    var bookE2e=ReferenceReports.Build(restoredE2e.CustomerCode,restoredE2e.Start,restoredE2e.End,restoredE2e.Replay());
    var xlsxE2e=Path.Combine(e2eDir,"report.xlsx");ReferenceReports.SaveExcel(bookE2e,xlsxE2e);
    using(var wb=new XLWorkbook(xlsxE2e))
    {
        Check(wb.Worksheets.Count==5&&wb.Worksheets.All(w=>w.PageSetup.PageOrientation==XLPageOrientation.Portrait&&w.PageSetup.PaperSize==XLPaperSize.A4Paper),"E2E A4 workbook pages");
        Check(wb.Worksheet("P001").Cell("A10").GetString()=="1数量単位あたり参考単価（円）"&&wb.Worksheet("P001").Cell("B5").GetString()=="一般口座"&&wb.Worksheet("P001").Cell("C5").GetString()=="特定口座"&&wb.Worksheet("P001").Cell("B10").GetString()=="150"&&wb.Worksheet("P001").Cell("C10").GetString()=="150","E2E general specific unit cost cells");
        Check(wb.Worksheet("P002").Cell("D7").GetString().Contains("原本行 8")&&wb.Worksheet("P002").Cell("D7").GetString().Contains("指定レート"),"E2E exported source and override");
    }
    Check(LocalAcceptance.Inspect(e2ePath).Steps.Any(x=>x.Check=="QUANTITY_CHECK"&&x.Status=="PASS")&&LocalAcceptance.VerifySaved(storeE2e,savedE2e.Id,"synthetic-e2e",false).Steps.Any(x=>x.Check=="PRODUCT_BASIS_REPLAY"&&x.Status=="PASS"),"E2E privacy diagnostic");
    var originalAudit=LocalAcceptance.VerifyOriginal(storeE2e,savedE2e.Id,"synthetic-e2e",false,e2ePath);
    Check(originalAudit.Steps.Any(x=>x.Check=="SOURCE_FACTS_MATCH"&&x.Status=="PASS")&&originalAudit.Steps.Any(x=>x.Check=="REFERENCE_CALCULATION"&&x.Status=="PASS")&&originalAudit.Steps.Any(x=>x.Check=="PRODUCT_BASIS_REPLAY"&&x.Status=="PASS"),"original reimport and basis replay");
    Check(originalAudit.Steps.Any(x=>x.Check=="OPENING_AND_AMOUNT_EVIDENCE"&&x.Status=="NOT_RUN")&&!originalAudit.Text.Contains("synthetic-e2e")&&!originalAudit.Text.Contains("Synthetic USD MMF")&&!originalAudit.Text.Contains("30000"),"original diagnostic redaction and evidence distinction");
    var modifiedE2e=Path.Combine(e2eDir,"modified.xlsx");
    using(var wb=new XLWorkbook(e2ePath)){wb.Worksheet(NativeLedger.Integrated).Cell("G9").Value="2001";wb.SaveAs(modifiedE2e);}
    var changedAudit=LocalAcceptance.VerifyOriginal(storeE2e,savedE2e.Id,"synthetic-e2e",false,modifiedE2e);
    Check(changedAudit.Steps.Any(x=>x.Check=="SOURCE_FACTS_MATCH"&&x.Status=="BLOCKED")&&changedAudit.Steps.Any(x=>x.Check=="REFERENCE_CALCULATION"&&x.Status=="NOT_RUN"),"original money modification blocked despite matching quantity");
    var wrongOriginal=LocalAcceptance.VerifyOriginal(storeE2e,savedE2e.Id,"wrong-customer",false,e2ePath);
    Check(wrongOriginal.Steps.Any(x=>x.Status=="BLOCKED")&&!wrongOriginal.Text.Contains("wrong-customer"),"original wrong customer blocked and redacted");
    Check(beforeE2e.SequenceEqual(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(e2ePath))),"E2E original unchanged throughout");
    Console.WriteLine("MMF_SYNTHETIC_END_TO_END=PASS");
}finally{Directory.Delete(e2eDir,true);}

var roundingDay=new DateOnly(2025,2,3);
var roundingKey=new AccountKey(new("synthetic fractional FX MMF","USD"),Account.General);
var roundingTrade=new Trade(roundingKey.Security.Name,"USD",Account.General,roundingDay,Kind.Buy,100,1.01m,null,null,"rounding",1){Receipt=roundingDay.AddDays(2)};
var roundingFx=new FxTable([]).Resolve(roundingTrade,specified:150m);
var roundingRule=new BasisRule(BasisProfile.GeneralMmf,100,2);
Check(roundingFx.Yen==151.5m,"fractional FX original calculation unchanged");
Reject(()=>VbaBasis.Run(roundingKey,new(0,0,0),roundingRule,[roundingFx]),"fractional default blocks");
var floorRule=roundingRule with {ConversionRounding=YenRounding.Truncate};
var nearestRule=roundingRule with {ConversionRounding=YenRounding.NearestAwayFromZero};
var ceilingRule=roundingRule with {ConversionRounding=YenRounding.Ceiling};
Check(VbaBasis.Run(roundingKey,new(0,0,0),floorRule,[roundingFx]).YenCost==151m,"explicit floor conversion");
Check(VbaBasis.Run(roundingKey,new(0,0,0),nearestRule,[roundingFx]).YenCost==152m,"explicit half up conversion");
var roundLow=new FxTable([]).Resolve(roundingTrade,specified:149m);
Check(VbaBasis.Run(roundingKey,new(0,0,0),ceilingRule,[roundLow]).YenCost==151m&&VbaBasis.Run(roundingKey,new(0,0,0),nearestRule,[roundLow]).YenCost==150m,"explicit ceiling differs from nearest");
Reject(()=>VbaBasis.Run(roundingKey,new(0,0,0),nearestRule,[new FxTable([]).Resolve(roundingTrade with {Yen=151.5m})]),"fractional original yen never rounded");
Reject(()=>VbaBasis.Run(roundingKey,new(0,0,0),floorRule,[new FxTable([]).Resolve(roundingTrade with {ForeignAmount=.001m},specified:150m)]),"rounded zero rejected");
Reject(()=>VbaBasis.Run(roundingKey,new(0,0,0),nearestRule,[roundingFx with {Yen=151.6m}]),"unreproducible conversion blocked");
var roundingPreview=new Preview([roundingTrade],[]){References=[Scope.Reconcile(roundingKey.Security,[roundingTrade],[new(roundingKey.Security,new(2025,12,31),100,0,100,0)])]};
var roundingSelection=Scope.Select(roundingPreview,roundingDay,roundingDay,[roundingKey.Security]);
var roundingOpen=Scope.Requirements(roundingPreview,roundingSelection).ToDictionary(x=>x.Key,_=>new Opening(0,0,0));
var roundingSnapshot=WorkSnapshot.Capture("synthetic-rounding",roundingPreview,roundingSelection,roundingOpen,[],new Dictionary<(string,int),FxOverride>{{("rounding",1),new(FxType.TTS,150)}}).WithBasis(roundingKey,nearestRule,true);
Check(roundingSnapshot.Result.Accounts[0].YenCost==151.5m&&roundingSnapshot.BasisComparisons[0].Rows[0].BeforeYenRounding==151.5m&&roundingSnapshot.BasisComparisons[0].YenCost==152m,"fractional reference and rounded stored separately");
var roundingDir=Path.Combine(Path.GetTempPath(),"mmf-rounding-"+Guid.NewGuid());
try
{
    var roundingStore=new WorkStore(Path.Combine(roundingDir,"fixture.sqlite"));var saved=roundingStore.Save(roundingSnapshot);
    var restored=roundingStore.Load(saved.Id,"synthetic-rounding");
    Check(restored.BasisComparisons[0].Rule.ConversionRounding==YenRounding.NearestAwayFromZero&&restored.BasisComparisons[0].Rows[0].BeforeYenRounding==151.5m,"rounding rule and audit replay");
    var report=ReferenceReports.BuildComparison(restored.CustomerCode,restored.Start,restored.End,restored.Result.Accounts[0],restored.BasisComparisons[0].Result());
    Check(report.Pages[0].Scope.Contains("四捨五入")&&report.Pages[1].Rows[0][1].Contains("換算前 151.5"),"rounding report discloses mode and original");
}finally{if(Directory.Exists(roundingDir))Directory.Delete(roundingDir,true);}

var strictGeneral=nearestRule with {RequireVbaEvidence=true};
// Workbook/WPF consume the same ReportBook. A user-selected rounding result
// must not acquire the VBA input-evidence label, even if it agrees numerically.
{
    var srcAccount=new AccountSummary(roundingKey,new(0,0,0),100,1.01m,151.5m,0,0);
    void CheckLabel(BasisRule rule,FxResolution source,decimal expectedYen)
    {
        var result=VbaBasis.Run(roundingKey,new(0,0,0),rule,[source]);
        var book=ReferenceReports.BuildComparison("SYN-LABEL",roundingDay,roundingDay,srcAccount,result);
        var label=rule.RequireVbaEvidence?"VBA入力条件指定の参考値":"選択条件での参考値";
        Check(result.YenCost==expectedYen && book.Pages[0].Rows.Single(r=>r[0]=="期末円貨取得費")[1]==ReferenceReports.N(expectedYen)
            && book.Mode=="商品別丸め比較・通常参考計算とは別" && book.Pages[0].Headers[1]==label
            && book.Pages.All(p=>p.Scope.Contains(rule.ConversionLabel)),"comparison provenance by evidence, not interval/rounding");
        using var stream=new MemoryStream();ReferenceReports.WriteExcel(book,stream);stream.Position=0;
        using var wb=new XLWorkbook(stream);
        Check(wb.Worksheet("P001").Cell("B5").GetString()==label && wb.Worksheets.All(w=>w.Cell("A4").GetString().Contains(rule.ConversionLabel)),
            "XLSX comparison provenance in summary and rounding scope on every page");
    }
    var documented=new FxTable([]).Resolve(roundingTrade with {Yen=152m});
    foreach(var rounding in Enum.GetValues<YenRounding>())
    foreach(bool evidence in new[]{false,true})
        CheckLabel(roundingRule with {ConversionRounding=rounding,RequireVbaEvidence=evidence},documented,152m);
    CheckLabel(floorRule,roundingFx,151m);
    CheckLabel(nearestRule,roundingFx,152m);
    CheckLabel(strictGeneral,roundingFx,152m);
    var emptyAccount=srcAccount with {Quantity=0,ForeignCost=0,YenCost=0};
    var empty=VbaBasis.Run(roundingKey,new(0,0,0),strictGeneral,[]);
    var emptyBook=ReferenceReports.BuildComparison("SYN-EMPTY",roundingDay,roundingDay,emptyAccount,empty);
    Check(empty.Rows.Count==0 && emptyBook.Pages[0].Headers[1]=="VBA入力条件指定の参考値" &&
        emptyBook.Pages.All(p=>p.Scope.Contains("VBA入力条件指定")&&!p.Scope.Contains("VBA入力条件確認")),
        "empty comparison never claims VBA input verification");
}

Check(VbaBasis.Run(roundingKey,new(0,0,0),strictGeneral,[roundingFx]).YenCost==152m,"VBA evidence general ROUND reference");
Reject(()=>VbaBasis.Run(roundingKey,new(0,0,0),floorRule with {RequireVbaEvidence=true},[roundingFx]),"VBA evidence general rejects truncate");
var strictSpecificKey=roundingKey with {Account=Account.Specific};
var strictSpecificRule=new BasisRule(BasisProfile.NomuraSpecificMmf,100,2){RequireVbaEvidence=true};
var strictSpecificTrade=roundingTrade with {Account=Account.Specific};
Reject(()=>VbaBasis.Run(strictSpecificKey,new(0,0,0),strictSpecificRule,[new FxTable([]).Resolve(strictSpecificTrade,specified:100)]),"VBA evidence specific rejects integer inferred amount");
Check(VbaBasis.Run(strictSpecificKey,new(0,0,0),strictSpecificRule,[new FxTable([]).Resolve(strictSpecificTrade with {Yen=152})]).YenCost==152m,"VBA evidence specific original yen");
var strictSnapshot=roundingSnapshot.WithBasis(roundingKey,strictGeneral,true);
var unitEntry=GeneralUnitList.Build(strictSnapshot).Single();
Check(unitEntry.Unit==152m&&unitEntry.Quote==100&&unitEntry.AsOf==roundingDay.AddDays(2)&&unitEntry.Status.Contains("VBA入力条件確認"),"general unit list strict saved receipt date");
var incompleteUnit=GeneralUnitList.Build(basisPersistSnapshot).Single();
Check(incompleteUnit.Unit==null&&incompleteUnit.YenCost==null&&incompleteUnit.Status=="商品別規則未保存","general unit list never substitutes raw value");
var generalReport=ReferenceReports.BuildGeneralUnits(strictSnapshot);
Check(generalReport.Pages.Count==1&&generalReport.Pages[0].Rows[0][2].Contains("単価 152")&&generalReport.Pages[0].Rows[0][2].Contains("基準数量 100"),"general unit report explicit quote");

var layoutDir=Path.Combine(Path.GetTempPath(),"mmf-layout-"+Guid.NewGuid());
Directory.CreateDirectory(layoutDir);
try
{
    var layoutPage=new ReportPage("まとめ表","Synthetic","JPY","一般・特定",["項目","一般口座","特定口座"],[["数量","123456789012345.123456789","0"]]);
    var layoutDetail=new ReportPage("明細","Synthetic","JPY","一般",["取引","金額","残高","出典"],
        [["2025-01-06","100","100",string.Concat(Enumerable.Repeat("原本出典",25))+"\nENDMARK"]]);
    var layoutBook=new ReportBook("synthetic","2025-01-01 ～ 2025-12-31","reference",[layoutPage,layoutDetail]);
    var layoutFile=Path.Combine(layoutDir,"layout.xlsx");ReferenceReports.SaveExcel(layoutBook,layoutFile);
    using(var wb=new XLWorkbook(layoutFile))
    {
        var s=wb.Worksheet("P001");
        Check(s.Cell("B6").Style.Alignment.Horizontal==XLAlignmentHorizontalValues.Right&&s.Cell("B6").GetString()=="123456789012345.123456789","layout numeric right alignment exact text");
        Check(s.Column(1).Width>s.Column(2).Width&&s.Cell("B6").Style.Font.FontSize==11,"layout wider label and increased font");
        var detail=wb.Worksheet("P002");
        Check(detail.Row(6).Height>105&&detail.Cell("D6").GetString().EndsWith("ENDMARK"),"layout long Japanese source wraps without truncation");
    }
    var excessive=layoutBook with {Pages=[layoutDetail with {Rows=[["2025-01-06","100","100",new string('原',4000)]]}]};
    var rejectedPath=Path.Combine(layoutDir,"rejected.xlsx");
    Reject(()=>ReferenceReports.SaveExcel(excessive,rejectedPath),"layout excessive page rejected");
    Check(!File.Exists(rejectedPath),"layout failed export never publishes partial workbook");
    Check(ReferenceReports.ProfileLabel(BasisProfile.GeneralMmf)=="外貨MMF・一般","layout Japanese profile");
}finally{Directory.Delete(layoutDir,true);}

var expectedStrict=new ExpectedBasis(roundingKey,strictSnapshot.Start,strictSnapshot.End,roundingDay.AddDays(2),true,100,2,100,152,152,0,0);
var publicIntegrationFixture=new FxQuote[]{
    new(new(2025,1,6),"USD",151.03m,149.03m,150.03m),
    new(new(2025,1,7),"USD",152.11m,150.11m,151.11m),
    new(new(2025,1,8),"USD",153.13m,151.13m,152.13m)};
Check(PublicFxIntegration.Verify(2025,"USD",publicIntegrationFixture),"public FX full synthetic integration including strict rules and reports");
Check(!PublicFxIntegration.Verify(2025,"USD",publicIntegrationFixture.Take(2).ToArray()),"public FX integration needs three distinct dates");
var expectedPass=LocalAcceptance.CompareExpected(strictSnapshot,expectedStrict,true);
var japaneseAcceptance=AcceptancePresentation.Japanese(expectedPass);
Check(japaneseAcceptance.Contains("合格　別資料の取得費・損益との一致")&&japaneseAcceptance.Contains("未実施・対象外　税務上の受入")&&!japaneseAcceptance.Contains("INDEPENDENT_VALUES_MATCH"),"acceptance presentation Japanese and incomplete tax status");
Check(AcceptancePresentation.Japanese(new AcceptanceResult([new("PRIVATE-MARKER","PRIVATE-STATUS")])).Contains("要確認　未分類の検証項目")&&!AcceptancePresentation.Japanese(new AcceptanceResult([new("PRIVATE-MARKER","PRIVATE-STATUS")])).Contains("PRIVATE"),"acceptance presentation unknown labels never echoed");
Check(AcceptancePresentation.Japanese(new AcceptanceResult([])).StartsWith("未実施："),"empty presentation cannot imply pass");
Check(AcceptancePresentation.Japanese(new AcceptanceResult([new("TAX_ACCEPTANCE","NOT_RUN")])).StartsWith("未実施："),"all-not-run presentation cannot imply pass");
var unknownPresentation=AcceptancePresentation.Japanese(new AcceptanceResult([new("PRIVATE-UNKNOWN-CHECK","PASS")]));
Check(unknownPresentation.StartsWith("要確認：")&&unknownPresentation.Contains("要確認　未分類の検証項目")&&!unknownPresentation.Contains("PRIVATE"),"unknown passing check cannot appear verified or disclose inputs");
var mixedPresentation=AcceptancePresentation.Japanese(new AcceptanceResult([new("IMPORT","PASS"),new("TAX_ACCEPTANCE","NOT_RUN"),new("PRINT_VISUAL","BLOCKED")]));
Check(mixedPresentation.StartsWith("要確認：")&&mixedPresentation.Contains("合格 1件 ／ 要確認 1件 ／ 未実施・対象外 1件"),"human summary separates passed, held and untested results");
Check(AcceptancePresentation.ParseExact(" +000152.000 ")==152m&&AcceptancePresentation.ParseExact("-.125")==-0.125m,"independent exact decimal accepts redundant zeroes");
Reject(()=>AcceptancePresentation.ParseExact("0.12345678901234567890123456789"),"independent exact decimal rejects silent rounding");
Reject(()=>AcceptancePresentation.ParseExact("1,000"),"independent exact decimal rejects grouped values");
Check(expectedPass.Steps.Any(x=>x.Check=="INDEPENDENT_VALUES_MATCH"&&x.Status=="PASS"),"independent expected exact values");
Check(!expectedPass.Text.Contains("synthetic-rounding")&&!expectedPass.Text.Contains("152")&&expectedPass.Steps.Any(x=>x.Check=="TAX_ACCEPTANCE"&&x.Status=="NOT_RUN"),"independent diagnostic excludes amounts and tax claim");
var expectedWrong=LocalAcceptance.CompareExpected(strictSnapshot,expectedStrict with {YenCost=151,Unit=151},true);
Check(expectedWrong.Steps.Any(x=>x.Check=="EXPECTED_YEN_COST"&&x.Status=="BLOCKED")&&expectedWrong.Steps.Any(x=>x.Check=="EXPECTED_UNIT"&&x.Status=="BLOCKED")&&expectedWrong.Steps.Any(x=>x.Check=="INDEPENDENT_VALUES_MATCH"&&x.Status=="BLOCKED"),"independent mismatches detected");
Check(LocalAcceptance.CompareExpected(strictSnapshot,expectedStrict with {Quote=1},true).Steps.Any(x=>x.Check=="INDEPENDENT_INPUT_CONTEXT"&&x.Status=="BLOCKED"),"independent wrong quote blocked");
Check(LocalAcceptance.CompareExpected(strictSnapshot,expectedStrict with {AsOf=roundingDay},true).Steps.Any(x=>x.Check=="AS_OF_DATE"&&x.Status=="BLOCKED"),"independent wrong date blocked");
Check(LocalAcceptance.CompareExpected(strictSnapshot,expectedStrict,false).Steps.Any(x=>x.Check=="INDEPENDENT_INPUT_CONTEXT"&&x.Status=="BLOCKED"),"independent confirmation required");
Check(LocalAcceptance.CompareExpected(roundingSnapshot with {BasisComparisons=[]},expectedStrict,true).Steps.Any(x=>x.Check=="INDEPENDENT_INPUT_CONTEXT"&&x.Status=="BLOCKED"),"independent missing basis blocked");
var expectedParity=new ExpectedBasis(parityKey,basisWithRule.Start,basisWithRule.End,parityDay.AddDays(1),false,100,2,200,266.68m,133.34m,133.34m,16.66m);
Check(LocalAcceptance.CompareExpected(basisWithRule,expectedParity,true).Steps.Any(x=>x.Check=="INDEPENDENT_VALUES_MATCH"&&x.Status=="PASS"),"independent sale cost and gain exact");
Check(LocalAcceptance.CompareExpected(basisWithRule,expectedParity with {Gain=16.65m},true).Steps.Any(x=>x.Check=="EXPECTED_GAIN"&&x.Status=="BLOCKED"),"independent gain mismatch");

using(var sqliteSecurityConnection=new Microsoft.Data.Sqlite.SqliteConnection("Data Source=:memory:"))
{
    sqliteSecurityConnection.Open();
    using var cmd=sqliteSecurityConnection.CreateCommand();
    cmd.CommandText="SELECT sqlite_version()";
    var nativeVersion=Convert.ToString(cmd.ExecuteScalar(),System.Globalization.CultureInfo.InvariantCulture);
    Check(Version.TryParse(nativeVersion,out var parsedNativeVersion)&&parsedNativeVersion>=new Version(3,53,3),"SQLite actual native version security floor");
    Console.WriteLine("MMF_SQLITE_NATIVE_VERSION="+nativeVersion);
}

Check(!SqliteRuntime.IsSupported("3.53.2")&&!SqliteRuntime.IsSupported("invalid")&&!SqliteRuntime.IsSupported(null),"SQLite startup guard rejects old or unknown versions");
Check(SqliteRuntime.IsSupported("3.53.3")&&SqliteRuntime.IsSupported("3.54.0"),"SQLite startup guard accepts security floor");
Check(SqliteRuntime.IsSupported(SqliteRuntime.Verify()),"SQLite startup guard actual runtime");
