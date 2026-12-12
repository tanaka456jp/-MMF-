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
    static bool CatalogZero(Preview preview,SecurityKey key)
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
    public static AcceptanceResult Run(string path,string? requestZip=null)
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
                    int tried=0,passed=0,catalogTried=0,catalogPassed=0,quantityTried=0,quantityPassed=0,unique=0;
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
                                if(ok){if(catalogOnly)catalogPassed++;else passed++;}
                            }
                            catch(Exception ex) when(ex is InvalidDataException or ArgumentException or InvalidOperationException or OverflowException){}
                        }
                    }
                    Add("OPENING_QUANTITY_FEASIBILITY",quantityTried==0?"NOT_RUN":status(quantityTried==quantityPassed));
                    Add("ALL_ACCOUNT_SPLITS_UNIQUE",quantityTried>0&&quantityTried==unique?"PASS":"NOT_RUN");
                    Add("JPY_ZERO_OPENING_DRY_RUN",tried==0?"NOT_RUN":status(tried==passed));
                    Add("JPY_CATALOG_ZERO_DRY_RUN",catalogTried==0?"NOT_RUN":status(catalogTried==catalogPassed));
                    Add("ALL_ORDINARY_CALCULATED",tried==0||skipped?"NOT_RUN":status(tried==passed));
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
