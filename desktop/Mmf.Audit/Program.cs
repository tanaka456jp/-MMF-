using Mmf.Core;
using System.Text;
Console.OutputEncoding=new UTF8Encoding(false);
try
{
    SqliteRuntime.Verify();
    if(args.Length==1&&args[0]=="--public-fx-check")
    {
        // Fixed public-only range; no ledger path or customer facts are accepted.
        using var client=new HttpClient{Timeout=TimeSpan.FromSeconds(45)};
        bool all=true;
        foreach(var year in Enumerable.Range(2019,8))
        {
            try
            {
                var q=await MurcAnnual.FetchAsync(client,year);
                var ok=q.Select(x=>x.Currency).ToHashSet().SetEquals(MurcAnnual.SupportedCurrencies)&&q.Select(x=>x.Date).Distinct().Count()>=200;
                _=new FxTable(q);
                Console.WriteLine($"PUBLIC_FX_{year}="+(ok?"PASS":"BLOCKED"));
                all&=ok;
            }
            catch(Exception ex) when(ex is HttpRequestException or IOException or InvalidDataException or ArgumentException or FormatException or OverflowException or OperationCanceledException)
            {Console.WriteLine($"PUBLIC_FX_{year}=BLOCKED");Console.WriteLine($"PUBLIC_FX_DETAIL_{year}={ex.GetType().Name}: {ex.Message}");all=false;}
        }
        return all?0:1;
    }
    AcceptanceResult result;
    if(args.Length is 3 or 4 && args[0]=="--fx-dir")
        result=OfflineFxAudit.Run(args[2],args[1],args.Length==4?args[3]:null);
    else if(args.Length is 1 or 2)
        result=OfflineAudit.Run(args[0],args.Length==2?args[1]:null);
    else
    {
        Console.Error.WriteLine("Usage: Mmf.Audit ledger.xlsx [request.zip] OR --fx-dir directory ledger.xlsx [request.zip]");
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
