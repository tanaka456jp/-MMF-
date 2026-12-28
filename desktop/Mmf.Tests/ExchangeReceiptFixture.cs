using ClosedXML.Excel;
using Mmf.Core;
using System.Globalization;

internal static class ExchangeReceiptFixture
{
    // Direct shared-reader contract plus actual XLSX save/reopen through the
    // same reader. No original, account, network, or customer data is used.
    internal static void Run(Action<bool,string> check)
    {
        foreach(var tradeDate in new[]{new DateOnly(2025,1,1),new DateOnly(2024,2,29),new DateOnly(2025,12,31)})
        foreach(int? offset in new int?[]{-2,-1,0,1,2,null})
        foreach(string kind in new[]{"BUY","SELL","REINVEST"})
        {
            using var book=LedgerExchange.Template(Guid.NewGuid());
            string day(DateOnly d)=>d.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture);
            var receipt=offset.HasValue?day(tradeDate.AddDays(offset.Value)):"";
            var ws=book.Worksheet(LedgerExchange.Transactions);
            string[] a=["t1","s1","Synthetic receipt A","MMF","GENERAL",day(tradeDate),
                receipt,kind,"USD","10","100","","0","0","sources/0001.pdf","1","1",""];
            string[] b=["t2","s2","Synthetic receipt B","MMF","GENERAL",day(tradeDate),
                day(tradeDate),"BUY","AUD","20","200","","0","0","sources/0001.pdf","1","2",""];
            var s=book.Worksheet(LedgerExchange.Balances);
            bool sell=kind=="SELL";
            string[] c=["s1",day(tradeDate.AddDays(5)),"ALL",sell?"0":"10",
                sell?"10":"0",sell?"0":"10",sell?"10":"0","sources/0001.pdf","1","3"];
            string[] d=["s2",day(tradeDate.AddDays(5)),"ALL","20","0","20","0","sources/0001.pdf","1","4"];
            void Set(IXLWorksheet sheet,int row,string[] values)
            { for(int i=0;i<values.Length;i++)sheet.Cell(row,i+1).Value=values[i]; }
            Set(ws,2,a);Set(ws,3,b);Set(s,2,c);Set(s,3,d);
            string suffix=$" {tradeDate:yyyy-MM-dd}/{offset?.ToString()??"blank"}/{kind}";
            void Inspect(Preview p,string source)
            {
                if(offset is <0)
                    check(p.Issues.Any(x=>x.Contains("受渡日が約定日より前",StringComparison.Ordinal))
                        &&p.References.Count==0&&p.Trades.Count==1
                        &&p.Trades[0].Security=="Synthetic receipt B","reversed explicit receipt HOLD, sibling retained "+source+suffix);
                else
                    check(p.Issues.Count==0&&p.References.Count==2&&p.Trades.Count==2
                        &&p.Trades[0].Date==tradeDate
                        &&p.Trades[0].Receipt==(offset.HasValue?tradeDate.AddDays(offset.Value):(DateOnly?)null),
                        "valid or unknown receipt preserved "+source+suffix);
            }
            Inspect(LedgerExchange.Read(book),"in-memory");
            using var stream=new MemoryStream();book.SaveAs(stream);stream.Position=0;
            using var restored=new XLWorkbook(stream);Inspect(LedgerExchange.Read(restored),"roundtrip");
        }
    }
}
