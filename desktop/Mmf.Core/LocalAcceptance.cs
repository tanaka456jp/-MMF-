using ClosedXML.Excel;
using System.Security.Cryptography;
using System.Text.Json;
namespace Mmf.Core;

// Local diagnostic only: fixed labels and statuses; never serialize names, paths,
// dates, quantities, money, source hashes, exception messages or customer IDs.
public record AcceptanceStep(string Check,string Status);
public record AcceptanceResult(IReadOnlyList<AcceptanceStep> Steps)
{
    [System.Text.Json.Serialization.JsonIgnore]
    public string Text=>JsonSerializer.Serialize(this,new JsonSerializerOptions{WriteIndented=true});
}
public record ExpectedBasis(AccountKey Key,DateOnly Start,DateOnly End,DateOnly AsOf,bool ReceiptBasis,int Quote,int Decimals,
    decimal Quantity,decimal YenCost,decimal? Unit,decimal SaleCost,decimal Gain);
public static class LocalAcceptance
{
    static string Digest(string path)
    {
        using var stream=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read);
        return Convert.ToHexString(SHA256.HashData(stream));
    }
    public static AcceptanceResult Inspect(string path,RequestReference? request=null)
    {
        var steps=new List<AcceptanceStep>();
        void Add(string name,bool ok)=>steps.Add(new(name,ok?"PASS":"BLOCKED"));
        try
        {
            var before=Digest(path);
            try
            {
                var p=LedgerReader.Read(path,request);
                Add("IMPORT",p.Native!=null||Scope.Keys(p).Length>0);
                Add("SOURCE_CHECK",p.Issues.Count==0&&(p.RequestId==null||p.RequestVerified));
                if(p.Native is NativePreview n)
                {
                    Add("QUANTITY_CHECK",n.CheckComplete&&n.CheckIssues.Count==0&&n.Checks.Count>0&&n.Checks.All(x=>x.Matches));
                    Add("ORDINARY_CANDIDATES",NativeCalculation.Assess(n).Any(x=>x.Eligible));
                }
                else
                {
                    Add("QUANTITY_CHECK",Scope.Keys(p).Length>0&&Scope.Keys(p).All(k=>p.References.Any(x=>x.Key==k)));
                    Add("ORDINARY_CANDIDATES",p.Trades.Count>0&&p.Issues.Count==0);
                }
            }
            finally{Add("ORIGINAL_UNCHANGED",before==Digest(path));}
        }
        catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or InvalidDataException or ArgumentException or FormatException or OverflowException or InvalidOperationException or NotSupportedException)
        {steps.Add(new("IMPORT_PIPELINE","BLOCKED"));}
        steps.Add(new("REFERENCE_CALCULATION","NOT_RUN"));
        steps.Add(new("TAX_ACCEPTANCE","NOT_RUN"));
        steps.Add(new("PRINT_VISUAL","NOT_RUN"));
        return new(steps);
    }
    // Compare imported facts, not workbook formatting or an original PDF.
    // No source identifiers or financial values enter the shareable result.
    static bool SameNative(NativePreview expected,NativePreview actual)=>
        expected.CheckComplete&&actual.CheckComplete&&expected.CheckIssues.Count==0&&actual.CheckIssues.Count==0&&
        expected.Securities.SequenceEqual(actual.Securities)&&expected.Rows.SequenceEqual(actual.Rows)&&
        expected.Holdings.SequenceEqual(actual.Holdings)&&expected.Checks.SequenceEqual(actual.Checks);
    public static AcceptanceResult VerifyOriginal(WorkStore store,Guid id,string customer,bool external,string path,string? requestZip=null)
    {
        var steps=new List<AcceptanceStep>();
        void Add(string name,bool ok)=>steps.Add(new(name,ok?"PASS":"BLOCKED"));
        bool facts=false,replayed=false,product=false,hasProduct=false;
        try
        {
            var before=Digest(path);
            try
            {
                var request=requestZip==null?null:RequestReference.Read(requestZip);
                var actual=LedgerReader.Read(path,request);
                if(actual.Issues.Count!=0||(actual.RequestId!=null&&!actual.RequestVerified))
                    throw new InvalidDataException("Original import or request verification failed.");
                Add("ORIGINAL_IMPORT",true);
                if(external)
                {
                    var saved=store.LoadExternal(id,customer);
                    Add("SAVED_REPLAY",true);
                    facts=actual.Native is NativePreview n&&SameNative(saved.Preview,n);
                    if(facts){_=(saved with {Preview=actual.Native!}).Replay();replayed=true;}
                }
                else
                {
                    var saved=store.Load(id,customer);
                    Add("SAVED_REPLAY",true);hasProduct=saved.BasisComparisons.Length>0;
                    var prior=saved.Preview;
                    Preview? rebuilt=null;
                    if(prior.Bond is BondBasis bond)
                    {
                        facts=actual.Native is NativePreview n&&SameNative(bond.Source,n);
                        if(facts)rebuilt=BondPreparation.Prepare(actual.Native!,bond.Code,bond.Amounts,true);
                    }
                    else if(prior.NativeEvidence is NativeProvenance evidence)
                    {
                        facts=actual.Native is NativePreview n&&SameNative(evidence.Source,n);
                        if(facts)rebuilt=prior with {NativeEvidence=evidence with {Source=actual.Native!}};
                    }
                    else if(!prior.IsNativeSubset)
                    {
                        facts=actual.Native==null&&actual.RequestId==prior.RequestId&&actual.RequestVerified==prior.RequestVerified&&
                            actual.Trades.SequenceEqual(prior.Trades)&&actual.References.SequenceEqual(prior.References);
                        if(facts)rebuilt=actual;
                    }
                    // Older native snapshots without saved raw facts cannot be verified.
                    if(rebuilt!=null)
                    {
                        _=(saved with {Preview=rebuilt}).Replay();replayed=true;product=hasProduct;
                    }
                }
            }
            finally{Add("ORIGINAL_UNCHANGED",before==Digest(path));}
        }
        catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or InvalidDataException or ArgumentException or FormatException or OverflowException or InvalidOperationException or NotSupportedException or Microsoft.Data.Sqlite.SqliteException or JsonException)
        {steps.Add(new("ORIGINAL_PIPELINE","BLOCKED"));}
        Add("SOURCE_FACTS_MATCH",facts);
        steps.Add(new("REFERENCE_CALCULATION",replayed?"PASS":facts?"BLOCKED":"NOT_RUN"));
        if(hasProduct)steps.Add(new("PRODUCT_BASIS_REPLAY",product?"PASS":"NOT_RUN"));
        steps.Add(new("OPENING_AND_AMOUNT_EVIDENCE","NOT_RUN"));
        steps.Add(new("TAX_ACCEPTANCE","NOT_RUN"));
        steps.Add(new("PRINT_VISUAL","NOT_RUN"));
        return new(steps);
    }
    // Independently supplied values are not persisted or echoed in shareable diagnostics.
    // Exact equality, with no automatic tolerance or substitution of unrounded balances.
    public static AcceptanceResult CompareExpected(WorkSnapshot snapshot,ExpectedBasis expected,bool independentConfirmed)
    {
        var steps=new List<AcceptanceStep>();
        void Add(string name,bool ok)=>steps.Add(new(name,ok?"PASS":"BLOCKED"));
        try
        {
            _=snapshot.Replay();
            Add("SAVED_REPLAY",true);
            var basis=snapshot.BasisComparisons.SingleOrDefault(x=>x.Key==expected.Key);
            bool valid=independentConfirmed&&basis!=null&&expected.Start==snapshot.Start&&expected.End==snapshot.End&&
                expected.Quote==basis.Rule.Quote&&expected.Decimals==basis.Rule.Decimals&&expected.Quantity>=0&&expected.YenCost>=0&&
                expected.SaleCost>=0&&(expected.Quantity==0?expected.YenCost==0&&expected.Unit==null:expected.YenCost>0&&expected.Unit is >0);
            Add("INDEPENDENT_INPUT_CONTEXT",valid);
            if(valid)
            {
                var b=basis!;
                var account=snapshot.Result.Accounts.Single(a=>a.Key==b.Key);
                var carry=snapshot.BasisCarryOpenings.SingleOrDefault(c=>c.Key==b.Key);
                var opening=account.Opening with {YenCost=carry?.YenCost??account.Opening.YenCost};
                var periods=BasisYears.Summarize(b,opening,expected.ReceiptBasis,snapshot.End);
                // The last recorded date, not an assumed calendar year end. Compare
                // period-wide gains and sale costs, not only the final year's totals.
                bool date=periods.Count>0&&periods[^1].AsOf==expected.AsOf;
                Add("AS_OF_DATE",date);
                if(date)
                {
                    Add("EXPECTED_QUANTITY",b.Quantity==expected.Quantity);
                    Add("EXPECTED_YEN_COST",b.YenCost==expected.YenCost);
                    Add("EXPECTED_UNIT",b.ClosingUnit==expected.Unit);
                    Add("EXPECTED_SALE_COST",b.Rows.Sum(x=>x.SaleCost??0)==expected.SaleCost);
                    Add("EXPECTED_GAIN",b.Rows.Sum(x=>x.Gain??0)==expected.Gain);
                    Add("INDEPENDENT_VALUES_MATCH",steps.All(x=>x.Status=="PASS"));
                }
            }
        }
        catch(Exception ex) when(ex is IOException or InvalidDataException or ArgumentException or InvalidOperationException or OverflowException or NotSupportedException)
        {steps.Add(new("EXPECTED_PIPELINE","BLOCKED"));}
        steps.Add(new("OPENING_AND_AMOUNT_EVIDENCE","NOT_RUN"));
        steps.Add(new("TAX_ACCEPTANCE","NOT_RUN"));
        steps.Add(new("PRINT_VISUAL","NOT_RUN"));
        return new(steps);
    }
    public static AcceptanceResult VerifySaved(WorkStore store,Guid id,string customer,bool external)
    {
        var steps=new List<AcceptanceStep>();
        void Add(string name,bool ok)=>steps.Add(new(name,ok?"PASS":"BLOCKED"));
        ReportBook? book=null;
        try
        {
            if(external)
            {
                var snapshot=store.LoadExternal(id,customer);
                _=snapshot.Replay();Add("SAVED_REPLAY",true);
                book=ReferenceReports.BuildExternal(snapshot);
            }
            else
            {
                var snapshot=store.Load(id,customer);
                var result=snapshot.Replay();Add("SAVED_REPLAY",true);
                if(snapshot.BasisComparisons.Length>0)Add("PRODUCT_BASIS_REPLAY",true);
                book=ReferenceReports.Build(snapshot.CustomerCode,snapshot.Start,snapshot.End,result);
            }
            Add("REPORT_MODEL",book.Pages.Count>0&&book.Pages.All(x=>x.Rows.Length>0));
            // In-memory Excel verification avoids writing another copy of private data.
            // Export test uses synthetic pages with identical shape, not actual source values.
            var dummy=new ReportBook("synthetic","2000-01-01 ～ 2000-12-31","reference",
                book.Pages.Select(p=>new ReportPage("synthetic","synthetic","JPY","synthetic",
                    p.Headers.Select(_=>"header").ToArray(),p.Rows.Select(row=>row.Select(_=>"1").ToArray()).ToArray())).ToArray());
            var folder=Path.Combine(Path.GetTempPath(),"mmf-accept-"+Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try
            {
                var file=Path.Combine(folder,"synthetic.xlsx");ReferenceReports.SaveExcel(dummy,file);
                using var wb=new XLWorkbook(file);
                Add("SYNTHETIC_EXCEL",wb.Worksheets.Count==dummy.Pages.Count&&wb.Worksheets.All(w=>w.PageSetup.PaperSize==XLPaperSize.A4Paper&&w.PageSetup.PageOrientation==XLPageOrientation.Portrait));
            }
            finally{Directory.Delete(folder,true);}
        }
        catch(Exception ex) when(ex is IOException or InvalidDataException or UnauthorizedAccessException or ArgumentException or InvalidOperationException or OverflowException or Microsoft.Data.Sqlite.SqliteException or JsonException)
        {steps.Add(new("SAVED_PIPELINE","BLOCKED"));}
        steps.Add(new("TAX_ACCEPTANCE","NOT_RUN"));
        steps.Add(new("PRINT_VISUAL","NOT_RUN"));
        return new(steps);
    }
}
