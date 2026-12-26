using System.Security.Cryptography;
namespace Mmf.Core;

// Read-only diagnostic. No database, network, private output files or inferred FX.
// A dry run uses ledger amounts as a test assumption, not user-confirmed consideration.
public static class OfflineAudit
{
    static byte[] Hash(string path)
    {
        using var stream=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read);
        return SHA256.HashData(stream);
    }
    internal static bool CatalogZero(Preview preview,SecurityKey key)
    {
        if(preview.NativeEvidence is not NativeProvenance evidence)return false;
        var id=evidence.Identities.Single(x=>x.Key==key);
        var source=evidence.Source;
        var security=source.Securities.Single(s=>s.Code==id.Code);
        var checks=source.Checks.Where(c=>c.Code==id.Code).OrderBy(c=>c.Date).ToArray();
        // A literal catalog zero and earliest independent check zero are
        // required. No override to the actual explicit-opening evidence flag.
        return source.CheckComplete&&source.CheckIssues.Count==0&&security.Opening==0&&
            checks.Length>0&&checks[0].Prior==0&&checks[0].ReportedPrior==0&&checks.All(c=>c.Matches);
    }
    // Validate a private real-value report and persisted snapshot representation
    // entirely in memory. This is not a test of the on-disk SQLite database or PDF.
    internal static bool CheckExcel(ReportBook book)
    {
        using var stream=new MemoryStream();
        ReferenceReports.WriteExcel(book,stream);
        stream.Position=0;
        using var wb=new ClosedXML.Excel.XLWorkbook(stream);
        if(wb.Worksheets.Count!=book.Pages.Count)return false;
        for(int i=0;i<book.Pages.Count;i++)
        {
            var page=book.Pages[i];var ws=wb.Worksheet(i+1);
            if(ws.PageSetup.PaperSize!=ClosedXML.Excel.XLPaperSize.A4Paper||
                ws.PageSetup.PageOrientation!=ClosedXML.Excel.XLPageOrientation.Portrait||
                ws.Cell(1,1).GetString()!=ReportBook.Warning+" | "+page.Heading)return false;
            for(int c=0;c<page.Headers.Length;c++)
                if(ws.Cell(5,c+1).HasFormula||ws.Cell(5,c+1).GetString()!=page.Headers[c])return false;
            for(int row=0;row<page.Rows.Length;row++)
                for(int c=0;c<page.Headers.Length;c++)
                {
                    var cell=ws.Cell(row+6,c+1);
                    if(cell.HasFormula)return false;
                    var expected=page.Rows[row][c];
                    if(page.Amounts is { } amounts && amounts.TryGetValue((row,c),out var amount))
                    {
                        // ClosedXML 0.105.1 materializes each rich run using the host newline.
                        // Only the layout-owned separator changes; all ordinary strings remain exact.
                        if(!cell.HasRichText || expected!=amount.Text)return false;
                        var runs=cell.GetRichText().ToArray();
                        var alignment=cell.Style.Alignment;
                        if(!alignment.WrapText || alignment.ShrinkToFit ||
                           alignment.Horizontal!=ClosedXML.Excel.XLAlignmentHorizontalValues.Right ||
                           alignment.Vertical!=ClosedXML.Excel.XLAlignmentVerticalValues.Center ||
                           runs.Length!=(amount.Foreign.HasValue?2:1))return false;
                        if(amount.Foreign.HasValue)
                        {
                            var upper=runs[0];
                            if(upper.Text!=amount.Secondary+Environment.NewLine ||
                               upper.FontSize!=8 || upper.Bold)return false;
                        }
                        var lower=runs[^1];
                        if(lower.Text!=amount.Primary || lower.FontSize!=11 || !lower.Bold)return false;
                        expected=amount.Foreign.HasValue
                            ? amount.Secondary+Environment.NewLine+amount.Primary : amount.Primary;
                    }
                    if(cell.GetString()!=expected)return false;
                }
        }
        return true;
    }
    // Explicitly opt-in only. The caller must select a private, nonsynchronised local folder.
    // Never use the production database. A fresh directory is removed on normal completion.
    internal static bool VerifyDiskRoundTrip(WorkSnapshot snapshot,string directory)
    {
        var root=Path.GetFullPath(directory);
        if(!Directory.Exists(root))throw new DirectoryNotFoundException("Private audit directory must already exist.");
        var folder=Path.Combine(root,"mmf-private-audit-"+Guid.NewGuid().ToString("N"));
        if(Directory.Exists(folder)||File.Exists(folder))throw new IOException("Audit directory collision.");
        Directory.CreateDirectory(folder);
        try
        {
            var path=Path.Combine(folder,"audit.sqlite");
            var first=new WorkStore(path);
            if(first.List().Count!=0)return false;
            var saved=first.Save(snapshot);
            if(!File.Exists(path)||new FileInfo(path).Length==0)return false;
            // WorkStore uses non-pooled connections, so this opens the physical
            // database again after Save has committed and closed its connection.
            var second=new WorkStore(path);
            var listed=second.List();
            if(listed.Count!=1||listed[0]!=saved)return false;
            var restored=second.Load(saved.Id,snapshot.CustomerCode);
            var replayed=restored.Replay();
            if(restored.CustomerCode!=snapshot.CustomerCode||restored.Start!=snapshot.Start||restored.End!=snapshot.End||
                !restored.Openings.SequenceEqual(snapshot.Openings)||!restored.Quotes.SequenceEqual(snapshot.Quotes)||
                !restored.Overrides.SequenceEqual(snapshot.Overrides)||
                !replayed.Accounts.SequenceEqual(snapshot.Result.Accounts)||!replayed.Details.SequenceEqual(snapshot.Result.Details))return false;
            try{_=second.Load(saved.Id,snapshot.CustomerCode+"-OTHER");return false;}
            catch(InvalidDataException){return true;}
        }
        finally{Directory.Delete(folder,true);}
    }
    public static AcceptanceResult Run(string path,string? requestZip=null,string? diskDirectory=null)
    {
        var steps=new List<AcceptanceStep>();
        void Add(string check,string status)=>steps.Add(new(check,status));
        string status(bool ok)=>ok?"PASS":"BLOCKED";
        try
        {
            var hash=Hash(path);
            try
            {
                var request=requestZip==null?null:RequestReference.Read(requestZip);
                var report=LocalAcceptance.Inspect(path,request);
                steps.AddRange(report.Steps.Where(x=>x.Check!="REFERENCE_CALCULATION"&&x.Check!="TAX_ACCEPTANCE"&&x.Check!="PRINT_VISUAL"&&x.Check!="ORIGINAL_UNCHANGED"));
                var p=LedgerReader.Read(path,request);
                if(p.Issues.Count>0||(p.RequestId!=null&&!p.RequestVerified)||steps.Any(x=>x.Status=="BLOCKED"))
                    Add("JPY_ZERO_OPENING_DRY_RUN","NOT_RUN");
                else
                {
                    var prepared=new List<Preview>();
                    if(p.Native is NativePreview n)
                    {
                        foreach(var candidate in NativeCalculation.Assess(n).Where(c=>c.Eligible))
                            prepared.Add(NativeCalculation.Prepare(n,[candidate.Code],true));
                    }
                    else if(Scope.Keys(p).Length>0)prepared.Add(p);
                    int tried=0,passed=0,catalogTried=0,catalogPassed=0,quantityTried=0,quantityPassed=0,unique=0,snapshotPassed=0,reportPassed=0,independentPassed=0,sqlitePassed=0,diskPassed=0;
                    bool skipped=p.Native is NativePreview native&&NativeCalculation.Assess(native).Any(c=>!c.Eligible);
                    foreach(var preview in prepared)
                    {
                        foreach(var key in Scope.Keys(preview))
                        {
                            var reference=preview.References.SingleOrDefault(x=>x.Key==key);
                            var rows=preview.Trades.Where(t=>t.Security==key.Name&&t.Currency==key.Currency).ToArray();
                            if(reference==null||rows.Length==0){skipped=true;continue;}
                            // A feasible account split must cover the most negative prefix
                            // of each account's signed quantity sequence. Never guess costs.
                            var minima=new List<decimal>();
                            foreach(var account in new[]{Account.General,Account.Specific})
                            {
                                decimal net=0,min=0;
                                foreach(var t in rows.Where(t=>t.Account==account).OrderBy(t=>t.Date).ThenBy(t=>t.Row))
                                {net+=t.Kind==Kind.Sell?-t.Quantity:t.Quantity;min=Math.Min(min,net);}
                                minima.Add(-min);
                            }
                            quantityTried++;
                            var feasible=minima.Sum()<=reference.BeforeFirstTrade;
                            if(feasible)quantityPassed++;
                            if(feasible&&minima.Sum()==reference.BeforeFirstTrade)unique++;
                            if(key.Currency!="JPY"||reference.BeforeFirstTrade!=0||
                                rows.Any(t=>t.Yen is not >0||t.ForeignAmount!=t.Yen||t.Receipt==null))
                            {skipped=true;continue;}
                            // Native format explicitly has a literal index opening and
                            // independent reported-prior check. A missing holding is NOT
                            // an explicit holding. Keep this technical scenario separate.
                            bool catalogOnly=!reference.ExplicitOpeningQuantity&&CatalogZero(preview,key);
                            if(!reference.ExplicitOpeningQuantity&&!catalogOnly){skipped=true;continue;}
                            if(catalogOnly){catalogTried++;skipped=true;}else tried++;
                            try
                            {
                                var selection=Scope.Select(preview,rows.Min(t=>t.Date),rows.Max(t=>t.Date),[key]);
                                var requirements=Scope.Requirements(preview,selection);
                                if(!feasible||requirements.Any(x=>x.ReferenceTotal!=0||x.MinimumQuantity!=0))continue;
                                var openings=requirements.ToDictionary(x=>x.Key,_=>new Opening(0,0,0));
                                var result=ReferenceCalculation.Run(preview,selection,openings,new FxTable([]),new Dictionary<(string,int),FxOverride>());
                                if(result.Details.Count!=rows.Length)continue;
                                bool ok=true;
                                foreach(var a in result.Accounts)
                                {
                                    var ar=rows.Where(t=>t.Account==a.Key.Account).ToArray();
                                    var qty=ar.Sum(t=>t.Kind==Kind.Sell?-t.Quantity:t.Quantity);
                                    var buys=ar.Where(t=>t.Kind!=Kind.Sell).Sum(t=>t.Yen!.Value);
                                    var sales=ar.Where(t=>t.Kind==Kind.Sell).Sum(t=>t.Yen!.Value);
                                    if(a.Quantity!=qty||Math.Abs(a.YenCost+a.SaleCost-buys)>0.00000001m||
                                        Math.Abs(a.Gain+a.SaleCost-sales)>0.00000001m)ok=false;
                                }
                                if(ok)
                                {
                                    if(catalogOnly)catalogPassed++;else passed++;
                                    if(IndependentAverageAudit.Matches(rows,openings,result,t=>t.Yen))independentPassed++;
                                    // Separate diagnostics from the successful reference calculation.
                                    // The default mode never creates an on-disk customer database.
                                    var snapshot=WorkSnapshot.Capture("LOCAL-AUDIT",preview,selection,openings,[],new Dictionary<(string,int),FxOverride>());
                                    try{if(WorkStore.VerifyMemoryRoundTrip(snapshot))sqlitePassed++;}
                                    catch(Exception ex) when(ex is Microsoft.Data.Sqlite.SqliteException or InvalidDataException or IOException or ArgumentException or InvalidOperationException or OverflowException or System.Text.Json.JsonException){}
                                    if(diskDirectory!=null)
                                    {
                                        try{if(VerifyDiskRoundTrip(snapshot,diskDirectory))diskPassed++;}
                                        catch(Exception ex) when(ex is Microsoft.Data.Sqlite.SqliteException or InvalidDataException or IOException or UnauthorizedAccessException or ArgumentException or InvalidOperationException or OverflowException or System.Text.Json.JsonException){}
                                    }
                                    var bytes=System.Text.Json.JsonSerializer.SerializeToUtf8Bytes(snapshot);
                                    try
                                    {
                                        if(bytes.Length>40_000_000)throw new InvalidDataException("Snapshot size.");
                                        var restored=System.Text.Json.JsonSerializer.Deserialize<WorkSnapshot>(bytes)??throw new InvalidDataException("Snapshot.");
                                        var replayed=restored.Replay();
                                        if(!replayed.Accounts.SequenceEqual(result.Accounts)||!replayed.Details.SequenceEqual(result.Details))continue;
                                        snapshotPassed++;
                                        var book=ReferenceReports.Build(restored.CustomerCode,restored.Start,restored.End,replayed);
                                        if(CheckExcel(book))reportPassed++;
                                    }
                                    finally{System.Security.Cryptography.CryptographicOperations.ZeroMemory(bytes);}
                                }
                            }
                            catch(Exception ex) when(ex is InvalidDataException or ArgumentException or InvalidOperationException or OverflowException or IOException or System.Text.Json.JsonException or NotSupportedException){}
                        }
                    }
                    Add("OPENING_QUANTITY_FEASIBILITY",quantityTried==0?"NOT_RUN":status(quantityTried==quantityPassed));
                    Add("ALL_ACCOUNT_SPLITS_UNIQUE",quantityTried>0&&quantityTried==unique?"PASS":"NOT_RUN");
                    Add("JPY_ZERO_OPENING_DRY_RUN",tried==0?"NOT_RUN":status(tried==passed));
                    Add("JPY_CATALOG_ZERO_DRY_RUN",catalogTried==0?"NOT_RUN":status(catalogTried==catalogPassed));
                    Add("ALL_ORDINARY_CALCULATED",tried==0||skipped?"NOT_RUN":status(tried==passed));
                    int calculated=passed+catalogPassed;
                    Add("JPY_INDEPENDENT_AVERAGE_ROWS",calculated==0?"NOT_RUN":status(independentPassed==calculated));
                    Add("JPY_SNAPSHOT_MEMORY_REPLAY",calculated==0?"NOT_RUN":status(snapshotPassed==calculated));
                    Add("JPY_REAL_VALUE_EXCEL_MEMORY",calculated==0?"NOT_RUN":status(reportPassed==calculated));
                    Add("JPY_SQLITE_MEMORY_ROUND_TRIP",calculated==0?"NOT_RUN":status(sqlitePassed==calculated));
                    Add("REAL_SQLITE_SAVE",diskDirectory==null||calculated==0?"NOT_RUN":status(diskPassed==calculated));
                }
            }
            finally{Add("ORIGINAL_UNCHANGED",status(hash.SequenceEqual(Hash(path))));}
        }
        catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or InvalidDataException or ArgumentException or FormatException or OverflowException or InvalidOperationException or NotSupportedException)
        {Add("OFFLINE_PIPELINE","BLOCKED");}
        Add("OPENING_AND_AMOUNT_EVIDENCE","NOT_RUN");
        Add("INDEPENDENT_VALUES_MATCH","NOT_RUN");
        Add("TAX_ACCEPTANCE","NOT_RUN");
        Add("PRINT_VISUAL","NOT_RUN");
        return new(steps);
    }
}
