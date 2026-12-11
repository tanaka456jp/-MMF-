using Mmf.Core;
using ClosedXML.Excel;
static void Check(bool value,string name) { if(!value) throw new Exception(name); Console.WriteLine("PASS "+name); }
static void Reject(Action a,string name) { try { a(); } catch(InvalidDataException) { Check(true,name); return; } throw new Exception(name); }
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
        ws.Cell("A6").Value=new DateTime(2025,1,6); ws.Cell("B6").Value="買付"; ws.Cell("C6").Value=100; ws.Cell("F6").Value=100;
        ws.Cell("J6").Value="一般口座（特定対象記載なし）";
        ws.Cell("A7").Value=new DateTime(2025,1,7); ws.Cell("B7").Value="売付"; ws.Cell("E7").Value=10; ws.Cell("F7").Value=10; ws.Cell("J7").Value="特定口座";
        ws.Cell("A8").Value=new DateTime(2025,1,8); ws.Cell("B8").Value="移管";
        ws.Cell("A9").FormulaA1="1+1";
        wb.SaveAs(path);
    }
    var before=System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(path));
    var p=LedgerReader.Read(path);
    Check(p.Trades.Count==2 && p.Issues.Count==2,"read legacy and reject unsupported");
    Check(p.Trades[0].Account==Account.General && p.Trades[1].Account==Account.Specific && p.Trades[0].Yen==null,"account and blank yen");
    Check(before.SequenceEqual(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(path))),"source unchanged");
} finally { File.Delete(path); }
