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
                Add("IMPORT",p.Native!=null||p.Trades.Count>0);
                Add("SOURCE_CHECK",p.Issues.Count==0&&(p.RequestId==null||p.RequestVerified));
                if(p.Native is NativePreview n)
                {
                    Add("QUANTITY_CHECK",n.CheckComplete&&n.CheckIssues.Count==0&&n.Checks.Count>0&&n.Checks.All(x=>x.Matches));
                    Add("ORDINARY_CANDIDATES",NativeCalculation.Assess(n).Any(x=>x.Eligible));
                }
                else
                {
                    Add("QUANTITY_CHECK",p.Trades.Count>0&&p.References.Count>0&&p.Trades.All(t=>p.References.Any(x=>x.Key==new SecurityKey(t.Security,t.Currency))));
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
