using Mmf.Core;
using System.Text;
Console.OutputEncoding=new UTF8Encoding(false);
try
{
    SqliteRuntime.Verify();
    if((args.Length==1&&args[0]=="--public-fx-check")||(args.Length==2&&args[0] is "--public-fx-check-dir" or "--public-fx-export"))
    {
        // Fixed public-only range; no ledger path or customer facts are accepted.
        using var client=new HttpClient{Timeout=TimeSpan.FromSeconds(45)};
        bool export=args[0]=="--public-fx-export";
        if(export&&!Directory.Exists(args[1]))throw new DirectoryNotFoundException();
        bool all=true;
        foreach(var year in Enumerable.Range(2019,8))
        {
            try
            {
                byte[]? bytes=null;
                IReadOnlyList<FxQuote> q;
                if(export)
                {
                    using var timeout=new CancellationTokenSource(TimeSpan.FromSeconds(60));
                    var fetched=await MurcAnnual.FetchWithBytesAsync(client,year,timeout.Token);
                    q=fetched.Quotes;bytes=fetched.Bytes;
                }
                else q=args.Length==2?MurcAnnual.ReadFile(args[1],year):await MurcAnnual.FetchAsync(client,year);
                var ok=q.Select(x=>x.Currency).ToHashSet().SetEquals(MurcAnnual.SupportedCurrencies)&&q.Select(x=>x.Date).Distinct().Count()>=200;
                _=new FxTable(q);
                // Independent daily/year-end checkpoints from pinned VBA be4764c,
                // originally verified against MURC daily or year-end HTML.
                var checkpoints=new (DateOnly Day,decimal UsTts,decimal UsTtb,decimal AuTts,decimal AuTtb)[]{
                    (new(2019,12,30),110.56m,108.56m,78.52m,74.52m),
                    (new(2020,12,30),104.5m,102.5m,80.84m,76.84m),
                    (new(2021,12,30),116.02m,114.02m,85.42m,81.42m),
                    (new(2022,12,30),133.7m,131.7m,91.57m,87.57m),
                    (new(2023,12,29),142.83m,140.83m,98.94m,94.94m),
                    (new(2024,12,30),159.18m,157.18m,100.5m,96.5m),
                    (new(2024,8,7),148.04m,146.04m,98.12m,94.12m),
                    (new(2025,12,30),157.56m,155.56m,106.82m,102.82m)};
                bool Match(DateOnly day,string currency,decimal tts,decimal ttb)
                {
                    var rate=q.SingleOrDefault(x=>x.Date==day&&x.Currency==currency);
                    return rate!=null&&rate.Tts==tts&&rate.Ttb==ttb&&rate.Ttm==(tts+ttb)/2m;
                }
                var expected=checkpoints.Where(x=>x.Day.Year==year).ToArray();
                var matched=expected.All(x=>Match(x.Day,"USD",x.UsTts,x.UsTtb)&&Match(x.Day,"AUD",x.AuTts,x.AuTtb));
                Console.WriteLine($"PUBLIC_FX_CHECKPOINT_{year}="+(expected.Length==0?"NOT_RUN":matched?"PASS":"BLOCKED"));
                ok&=matched;
                foreach(var currency in MurcAnnual.SupportedCurrencies)
                {
                    bool integration=false;
                    try{integration=PublicFxIntegration.Verify(year,currency,q);}
                    catch(Exception ex) when(ex is InvalidDataException or ArgumentException or InvalidOperationException or OverflowException or IOException or Microsoft.Data.Sqlite.SqliteException)
                    {Console.WriteLine($"PUBLIC_FX_INTEGRATION_DETAIL_{year}_{currency}={ex.GetType().Name}: {ex.Message}");}
                    Console.WriteLine($"PUBLIC_FX_INTEGRATION_{year}_{currency}="+(integration?"PASS":"BLOCKED"));
                    ok&=integration;
                }
                if(ok&&export)
                {
                    var target=Path.Combine(args[1],$"murc_{year}.xls");
                    using(var output=new FileStream(target,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                        output.Write(bytes!);
                    ok=MurcAnnual.ReadFile(args[1],year).SequenceEqual(q);
                }
                Console.WriteLine($"PUBLIC_FX_{year}="+(ok?"PASS":"BLOCKED"));
                all&=ok;
            }
            catch(Exception ex) when(ex is HttpRequestException or IOException or InvalidDataException or ArgumentException or FormatException or OverflowException or OperationCanceledException)
            {Console.WriteLine($"PUBLIC_FX_{year}=BLOCKED");Console.WriteLine($"PUBLIC_FX_DETAIL_{year}={ex.GetType().Name}: {ex.Message}");all=false;}
        }
        return all?0:1;
    }
    AcceptanceResult result;
    if(args.Length is 2 or 3 && args[0]=="--readiness")
        result=AcceptanceReadiness.Anonymous(AcceptanceReadiness.Read(args[1],args.Length==3?args[2]:null));
    else if(args.Length is 3 or 4 && args[0]=="--readiness-local-xlsx")
    {
        AcceptanceReadiness.ExportLocal(args[2],args[1],args.Length==4?args[3]:null);
        result=new AcceptanceResult([new("LOCAL_EVIDENCE_CHECKLIST","PASS"),new("TAX_ACCEPTANCE","NOT_RUN")]);
    }
    else if(args.Length is 3 or 4 && args[0]=="--disk-dir")
        result=OfflineAudit.Run(args[2],args.Length==4?args[3]:null,args[1]);
    else if(args.Length is 2 or 3 && args[0]=="--fx-public")
    {
        using var client=new HttpClient{Timeout=TimeSpan.FromSeconds(30)};
        result=OfflineFxAudit.RunPublic(args[1],client,args.Length==3?args[2]:null);
    }
    else if(args.Length is 4 or 5 && args[0]=="--fx-disk-dir")
        result=OfflineFxAudit.Run(args[3],args[1],args.Length==5?args[4]:null,args[2]);
    else if(args.Length is 3 or 4 && args[0]=="--fx-dir")
        result=OfflineFxAudit.Run(args[2],args[1],args.Length==4?args[3]:null);
    else if(args.Length is 1 or 2)
        result=OfflineAudit.Run(args[0],args.Length==2?args[1]:null);
    else
    {
        Console.Error.WriteLine("Usage: Mmf.Audit ledger.xlsx [request.zip] OR --fx-dir directory ledger.xlsx [request.zip] OR --fx-public ledger.xlsx [request.zip] OR --readiness ledger.xlsx [request.zip] OR --readiness-local-xlsx private-output.xlsx ledger.xlsx [request.zip] OR --disk-dir private-local-directory ledger.xlsx [request.zip] OR --fx-disk-dir public-fx-directory private-local-directory ledger.xlsx [request.zip]");
        return 2;
    }
    Console.WriteLine(result.Text);
    return result.Steps.Any(x=>x.Status=="BLOCKED")?1:0;
}
catch
{
    Console.WriteLine(new AcceptanceResult([new("OFFLINE_RUNTIME","BLOCKED"),new("TAX_ACCEPTANCE","NOT_RUN")]).Text);
    return 1;
}
