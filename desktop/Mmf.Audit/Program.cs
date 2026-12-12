using Mmf.Core;
using System.Text;
Console.OutputEncoding=new UTF8Encoding(false);
if(args.Length is not (1 or 2))
{
    Console.Error.WriteLine("Usage: Mmf.Audit ledger.xlsx [request.zip]");
    return 2;
}
try
{
    SqliteRuntime.Verify();
    var result=OfflineAudit.Run(args[0],args.Length==2?args[1]:null);
    Console.WriteLine(result.Text);
    return result.Steps.Any(x=>x.Status=="BLOCKED")?1:0;
}
catch
{
    Console.WriteLine(new AcceptanceResult([new("OFFLINE_RUNTIME","BLOCKED"),new("TAX_ACCEPTANCE","NOT_RUN")]).Text);
    return 1;
}
