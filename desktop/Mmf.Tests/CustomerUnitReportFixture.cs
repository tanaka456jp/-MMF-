using System.Reflection;
using Mmf.Core;

// Direct report-boundary fixture. No stored records or customer material.
internal static class CustomerUnitReportFixture
{
    internal static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
        CheckOwnedStage(check);
        var day=new DateOnly(2026,12,31);
        var reference=new SpecialHistoryRef(Guid.Parse("01234567-89ab-4cde-8fab-0123456789ab"),SpecialHistoryKind.Ordinary);
        var choice=new CustomerUnitChoice(reference,new SecurityKey("Synthetic","USD"),"SYN-A","fixture",day,true);
        var row=new CustomerUnitRow(choice,3,10,1,2,3.34m,"比較条件");
        var method=typeof(ReferenceReports).GetMethod("BuildCustomerGeneralUnits",BindingFlags.NonPublic|BindingFlags.Static)
            ??throw new Exception("missing internal report boundary");
        ReportBook Build(params CustomerUnitRow[] rows)
        {
            try{return (ReportBook)method.Invoke(null,["SYN",day,rows,Array.Empty<CustomerUnitInventoryRow>()])!;}
            catch(TargetInvocationException ex) when(ex.InnerException is InvalidDataException error){throw error;}
        }
        check(Build(row).Pages.Single().Rows.Single()[2].StartsWith("3.34 円",StringComparison.Ordinal),"valid report keeps exact unit");
        var zero=row with {Quantity=0,YenCost=0,Unit=null};
        check(Build(zero).Pages.Single().Rows.Single()[2].StartsWith("— 円",StringComparison.Ordinal),"zero holdings have no inferred unit");
        foreach(var quote in new[]{1,100,10000})
            foreach(var decimals in Enumerable.Range(0,5))
            {
                var scale=decimals switch{0=>1,1=>10,2=>100,3=>1000,_=>10000};
                decimal y=19.1234m,q=7m;
                var unit=decimal.Ceiling(y*quote*scale/q)/scale;
                var valid=row with {Quantity=q,YenCost=y,Quote=quote,Decimals=decimals,Unit=unit};
                check(Build(valid).Pages.Single().Rows.Length==1,"per-quote valid "+quote+"/"+decimals);
                reject(()=>Build(valid with {Unit=unit-1m/scale}),"rounded too low "+quote+"/"+decimals);
                reject(()=>Build(valid with {Unit=unit+1m/scale}),"rounded too high "+quote+"/"+decimals);
            }
        foreach(var bad in new[]{
            row with {Unit=null},row with {Unit=0},row with {Unit=3.341m},row with {Unit=decimal.MaxValue},
            row with {Quantity=-1},row with {Quantity=0},row with {Quantity=3.1m},row with {Quantity=1000000000000000m},
            row with {YenCost=null},row with {YenCost=0},row with {YenCost=-1},row with {YenCost=10.00001m},
            row with {YenCost=1000000000000000m},row with {Quote=null},row with {Quote=10},row with {Decimals=null},
            row with {Decimals=5},row with {Decimals=-1},row with {Choice=choice with {Ready=false}},
            row with {Choice=choice with {AsOf=day.AddDays(-1)}},zero with {Unit=0},zero with {YenCost=1}
        })reject(()=>Build(bad),"invalid customer unit row");
        reject(()=>Build(row,row),"duplicate security cannot repeat report");
        reject(()=>Build(row,row with {Choice=choice with {Key=new SecurityKey("Other","EUR")}}),"duplicate original code cannot repeat report");
        check(Build(row,row with {Choice=choice with {Key=new SecurityKey("Other","EUR"),Code=""}}).Pages.Single().Rows.Length==2,
            "distinct key without code retains reference only");
    }
    static void CheckOwnedStage(Action<bool,string> check)
    {
        var dir=Path.Combine(Path.GetTempPath(),"mmf-stage-"+Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var book=new ReportBook("SYN","2026","fixture",[
                new ReportPage("Synthetic","SYN","USD","reference",["項目","参考値"],[["数量","3"]])
            ]);
            var method=typeof(ReferenceReports).GetMethod("SaveExcelToOwnedStage",BindingFlags.NonPublic|BindingFlags.Static)
                ??throw new Exception("missing stage ownership boundary");
            void Save(ReportBook value,string full,string staging)
            {
                try{method.Invoke(null,[value,full,staging]);}
                catch(TargetInvocationException ex) when(ex.InnerException is Exception error){throw error;}
            }
            bool Fails(Action action)
            {
                try{action();return false;}
                catch(Exception error) when(error is IOException||error is InvalidDataException){return true;}
            }
            var full=Path.Combine(dir,"report.xlsx");
            var stage=Path.Combine(dir,"stage.xlsx");
            File.WriteAllText(stage,"SYN peer original");
            check(Fails(()=>Save(book,full,stage))&&File.ReadAllText(stage)=="SYN peer original"&&!File.Exists(full),
                "stage collision must preserve exact peer file");
            File.Delete(stage);
            File.WriteAllText(full,"SYN established report");
            check(Fails(()=>Save(book,full,stage))&&File.ReadAllText(full)=="SYN established report"&&!File.Exists(stage),
                "existing destination must remain unchanged");
            File.Delete(full);
            var malformed=book with {Pages=[book.Pages[0] with {Rows=[["missing column"]]}]};
            check(Fails(()=>Save(malformed,full,stage))&&!File.Exists(stage)&&!File.Exists(full),
                "failed generation removes only its own staged file");
            check(Fails(()=>Save(book,full,full))&&!File.Exists(full),"stage and destination cannot alias by name");
            Save(book,full,stage);
            using var zip=System.IO.Compression.ZipFile.OpenRead(full);
            check(zip.GetEntry("xl/workbook.xml")!=null&&!File.Exists(stage),
                "ordinary XLSX complete and stage consumed");
        }
        finally{Directory.Delete(dir,true);}
    }
}
