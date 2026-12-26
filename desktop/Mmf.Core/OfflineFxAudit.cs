using System.Security.Cryptography;
namespace Mmf.Core;

// Public-rate coverage is not evidence of the opening acquisition cost, actual
// consideration, applicable FX policy, or tax treatment. No ledger data leaves this process.
public static class OfflineFxAudit
{
    public static AcceptanceResult Run(string path,string directory,string? requestZip=null,string? diskDirectory=null)=>
        RunCore(path,requestZip,year=>MurcAnnual.ReadFile(directory,year),diskDirectory:diskDirectory);
    // Explicit diagnostic callback; only fixed category codes, never ledger values.
    public static AcceptanceResult RunDiagnostic(string path,string directory,Action<string> diagnostic)=>
        RunCore(path,null,year=>MurcAnnual.ReadFile(directory,year),reportDiagnostic:diagnostic);
    // Call on a background thread. Only a public annual URL is requested;
    // no ledger identifier, date within a year, quantity or amount is transmitted.
    public static AcceptanceResult RunPublic(string path,HttpClient client,string? requestZip=null,CancellationToken cancellationToken=default)
    {
        // The total download budget is shared by all annual requests. The
        // individual request budget covers the response body as well as headers.
        using var budget=CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        budget.CancelAfter(TimeSpan.FromSeconds(25));
        return RunCore(path,requestZip,year=>{
            using var single=CancellationTokenSource.CreateLinkedTokenSource(budget.Token);
            single.CancelAfter(TimeSpan.FromSeconds(8));
            return MurcAnnual.FetchAsync(client,year,single.Token).GetAwaiter().GetResult();
        },budget.Token,true);
    }
    static AcceptanceResult RunCore(string path,string? requestZip,Func<int,IReadOnlyList<FxQuote>> load,
        CancellationToken cancellationToken=default,bool online=false,string? diskDirectory=null,Action<string>? reportDiagnostic=null)
    {
        var steps=new List<AcceptanceStep>();
        void Add(string check,string status)=>steps.Add(new(check,status));
        string State(bool ok)=>ok?"PASS":"BLOCKED";
        byte[] Hash(){using var f=File.OpenRead(path);return SHA256.HashData(f);}
        try
        {
            var before=Hash();
            try
            {
                var request=requestZip==null?null:RequestReference.Read(requestZip);
                var inspected=LocalAcceptance.Inspect(path,request);
                if(inspected.Steps.Any(x=>x.Status=="BLOCKED"))throw new InvalidDataException("Original validation failed.");
                var p=LedgerReader.Read(path,request);
                if(p.Issues.Count!=0||(p.RequestId!=null&&!p.RequestVerified))throw new InvalidDataException("Original validation failed.");
                var prepared=new List<Preview>();
                if(p.Native is NativePreview n)
                {
                    foreach(var c in NativeCalculation.Assess(n).Where(c=>c.Eligible))
                        prepared.Add(NativeCalculation.Prepare(n,[c.Code],true));
                }
                else prepared.Add(p);
                var rows=prepared.SelectMany(x=>x.Trades).Where(t=>t.Currency!="JPY").ToArray();
                Add("FX_LEDGER_IMPORT", "PASS");
                if(rows.Length==0)
                {
                    Add("FX_ANNUAL_FILES","NOT_RUN");Add("FX_PUBLIC_COVERAGE","NOT_RUN");
                    Add("FX_EXACT_DAY_DIRECTION_AMOUNT","NOT_RUN");Add("FX_EXPLICIT_ZERO_OPENING_DRY_RUN","NOT_RUN");Add("FX_CATALOG_ZERO_DRY_RUN","NOT_RUN");Add("FX_INDEPENDENT_AVERAGE_ROWS","NOT_RUN");Add("FX_SQLITE_MEMORY_ROUND_TRIP","NOT_RUN");Add("FX_REAL_VALUE_EXCEL_MEMORY","NOT_RUN");Add("FX_REAL_SQLITE_SAVE","NOT_RUN");
                }
                else
                {
                var need=rows.Where(t=>t.Yen==null&&t.Rate==null).ToArray();
                var quotes=new List<FxQuote>();bool filesOk=true;
                foreach(var year in need.Select(t=>t.Date.Year).Distinct().Order())
                {
                    if(cancellationToken.IsCancellationRequested){filesOk=false;break;}
                    try{quotes.AddRange(load(year));}
                    catch(OperationCanceledException){filesOk=false; if(online)break;}
                    catch(HttpRequestException){filesOk=false; if(online)break;}
                    catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or ArgumentException or InvalidDataException or FormatException or OverflowException or NotSupportedException)
                    {filesOk=false;}
                }
                if(online)Add("FX_DOWNLOAD_COMPLETED",need.Length==0?"NOT_RUN":State(filesOk&&!cancellationToken.IsCancellationRequested));
                Add("FX_ANNUAL_FILES",need.Length==0?"NOT_RUN":State(filesOk));
                var table=new FxTable(quotes);
                var resolved=rows.Select(t=>table.Resolve(t)).ToArray();
                Add("FX_PUBLIC_COVERAGE",need.Length==0?"NOT_RUN":State(resolved.Where(x=>x.Trade.Yen==null&&x.Trade.Rate==null).All(x=>x.Source=="MURC年次公表値"&&x.Issue==null&&x.Rate>0&&x.Yen>0)));
                var lookup=quotes.ToDictionary(q=>(q.Date,q.Currency));
                bool consistent=resolved.All(x=>{
                    var t=x.Trade;
                    if(t.Yen.HasValue)return x.Yen==t.Yen&&x.Rate==null&&x.Source=="原本円貨額";
                    if(t.Rate.HasValue)return x.Rate==t.Rate&&x.Yen==t.ForeignAmount*t.Rate&&x.Source=="指定レート";
                    if(!lookup.TryGetValue((t.Date,t.Currency),out var q))return false;
                    var rate=t.Kind==Kind.Sell?q.Ttb:q.Tts;
                    return rate is >0&&x.Rate==rate&&x.Yen==t.ForeignAmount*rate&&x.Issue==null&&x.Type==(t.Kind==Kind.Sell?FxType.TTB:FxType.TTS);
                });
                Add("FX_EXACT_DAY_DIRECTION_AMOUNT",State(consistent));
                int tried=0,passed=0,catalogTried=0,catalogPassed=0,independentPassed=0,sqlitePassed=0,diskPassed=0,reportPassed=0;
                foreach(var preview in prepared)
                foreach(var key in Scope.Keys(preview).Where(k=>k.Currency!="JPY"))
                {
                    var reference=preview.References.SingleOrDefault(q=>q.Key==key);
                    var trades=preview.Trades.Where(t=>t.Security==key.Name&&t.Currency==key.Currency).ToArray();
                    if(reference==null||reference.BeforeFirstTrade!=0||trades.Length==0||trades.Any(t=>t.Receipt==null))continue;
                    bool catalogOnly=!reference.ExplicitOpeningQuantity&&OfflineAudit.CatalogZero(preview,key);
                    if(!reference.ExplicitOpeningQuantity&&!catalogOnly)continue;
                    if(trades.Any(t=>table.Resolve(t).Issue!=null))continue;
                    if(catalogOnly)catalogTried++;else tried++;
                    try
                    {
                        var selection=Scope.Select(preview,trades.Min(t=>t.Date),trades.Max(t=>t.Date),[key]);
                        var requirements=Scope.Requirements(preview,selection);
                        if(requirements.Any(q=>q.ReferenceTotal!=0||q.MinimumQuantity!=0))continue;
                        var openings=requirements.ToDictionary(q=>q.Key,_=>new Opening(0,0,0));
                        var result=ReferenceCalculation.Run(preview,selection,openings,table,new Dictionary<(string,int),FxOverride>());
                        bool ok=result.Details.Count==trades.Length;
                        foreach(var account in result.Accounts)
                        {
                            var ar=trades.Where(t=>t.Account==account.Key.Account).ToArray();
                            var buys=ar.Where(t=>t.Kind!=Kind.Sell).Sum(t=>table.Resolve(t).Yen!.Value);
                            var sales=ar.Where(t=>t.Kind==Kind.Sell).Sum(t=>table.Resolve(t).Yen!.Value);
                            var qty=ar.Sum(t=>t.Kind==Kind.Sell?-t.Quantity:t.Quantity);
                            var foreignBuys=ar.Where(t=>t.Kind!=Kind.Sell).Sum(t=>t.ForeignAmount);
                            // Independent conservation of yen, quantity and nonnegative foreign basis.
                            if(account.Quantity!=qty||Math.Abs(account.YenCost+account.SaleCost-buys)>0.00000001m||
                                Math.Abs(account.Gain+account.SaleCost-sales)>0.00000001m||
                                account.ForeignCost<0||account.ForeignCost>foreignBuys)ok=false;
                        }
                        if(ok)
                        {
                            if(catalogOnly)catalogPassed++;else passed++;
                            if(IndependentAverageAudit.Matches(trades,openings,result,t=>table.Resolve(t).Yen))independentPassed++;
                            try
                            {
                                var snapshot=WorkSnapshot.Capture("LOCAL-AUDIT",preview,selection,openings,quotes,new Dictionary<(string,int),FxOverride>());
                                if(WorkStore.VerifyMemoryRoundTrip(snapshot))sqlitePassed++;
                                var book=ReferenceReports.Build(snapshot.CustomerCode,snapshot.Start,snapshot.End,snapshot.Replay());
                                if(OfflineAudit.CheckExcel(book,out var reportCode))reportPassed++;
                                reportDiagnostic?.Invoke(reportCode);
                                if(diskDirectory!=null&&OfflineAudit.VerifyDiskRoundTrip(snapshot,diskDirectory))diskPassed++;
                            }
                            catch(Exception ex) when(ex is Microsoft.Data.Sqlite.SqliteException or InvalidDataException or IOException or UnauthorizedAccessException or NotSupportedException or ArgumentException or InvalidOperationException or OverflowException or System.Text.Json.JsonException){reportDiagnostic?.Invoke("REPLAY_OR_EXPORT_EXCEPTION");}
                        }
                    }
                    catch(Exception ex) when(ex is InvalidDataException or ArgumentException or InvalidOperationException or OverflowException){}
                }
                Add("FX_EXPLICIT_ZERO_OPENING_DRY_RUN",tried==0?"NOT_RUN":State(tried==passed));
                Add("FX_CATALOG_ZERO_DRY_RUN",catalogTried==0?"NOT_RUN":State(catalogTried==catalogPassed));
                int calculated=passed+catalogPassed;
                Add("FX_INDEPENDENT_AVERAGE_ROWS",calculated==0?"NOT_RUN":State(independentPassed==calculated));
                Add("FX_SQLITE_MEMORY_ROUND_TRIP",calculated==0?"NOT_RUN":State(sqlitePassed==calculated));
                Add("FX_REAL_VALUE_EXCEL_MEMORY",calculated==0?"NOT_RUN":State(reportPassed==calculated));
                Add("FX_REAL_SQLITE_SAVE",diskDirectory==null||calculated==0?"NOT_RUN":State(diskPassed==calculated));
                }
            }
            finally{Add("ORIGINAL_UNCHANGED",State(before.SequenceEqual(Hash())));}
        }
        catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or InvalidDataException or ArgumentException or FormatException or OverflowException or InvalidOperationException or NotSupportedException)
        {Add("FX_OFFLINE_PIPELINE","BLOCKED");}
        return Finish();
        AcceptanceResult Finish()
        {
            Add("OPENING_AND_AMOUNT_EVIDENCE","NOT_RUN");
            Add("INDEPENDENT_VALUES_MATCH","NOT_RUN");
            Add("TAX_ACCEPTANCE","NOT_RUN");
            return new(steps);
        }
    }
}
