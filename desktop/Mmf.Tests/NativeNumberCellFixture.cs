using ClosedXML.Excel;
using Mmf.Core;

// Synthetic native workbook only; typed cell contents never come from a customer.
static class NativeNumberCellFixture
{
    public static void Run(XLWorkbook book,Action<bool,string> check)
    {
        var tx=book.Worksheet(NativeLedger.Integrated);
        var index=book.Worksheet(NativeLedger.Index);
        var holdings=book.Worksheet(NativeLedger.Holdings);
        var checks=book.Worksheet(NativeLedger.CheckSheet);
        foreach(var (cell,label) in new[]{
            (tx.Cell(5,10),"外貨約定額"),(index.Cell(4,4),"取引件数"),
            (tx.Cell(5,7),"買付数量"),(holdings.Cell(7,4),"保有数量"),(checks.Cell(6,4),"増減数量")})
        {
            var old=cell.Value;var format=cell.Style.NumberFormat.Format;
            try
            {
                foreach(var (value,kind) in new (XLCellValue,string)[]{
                    (true,"Boolean true"),(false,"Boolean false"),
                    (new DateTime(2025,1,1),"DateTime"),(TimeSpan.FromHours(12),"TimeSpan"),
                    ("2025/1/1","date text"),("12:30","time text"),("1/2","fraction text"),
                    ("10%","percentage text"),("1,2","bad grouping"),
                    ("0.00000000000000000000000000001","precision underflow")})
                {
                    cell.Value=value;
                    var rejected=NativeLedger.Read(book);
                    check(rejected.Native==null&&rejected.Issues.Any(x=>x.Contains(label+" の数値が不正")),
                        "native source numeric type rejected: "+label+" / "+kind);
                }
            }
            finally{cell.Value=old;cell.Style.NumberFormat.Format=format;}
        }
        var amount=tx.Cell(5,10);var previous=amount.Value;var previousFormat=amount.Style.NumberFormat.Format;
        try
        {
            foreach(var (literal,expected) in new[]{("1,234.50",1234.50m),("0",0m),
                ("1234567890123456.78",1234567890123456.78m),("0.0000000000000000000000000001",0.0000000000000000000000000001m)})
            {
                amount.Value=literal;
                var actual=NativeLedger.Read(book);
                check(actual.Issues.Count==0&&actual.Native?.Rows[0].ForeignAmount==expected,
                    "native source explicit exact text: "+literal);
                using var stream=new MemoryStream();book.SaveAs(stream);stream.Position=0;
                using var replay=new XLWorkbook(stream);
                var readback=NativeLedger.Read(replay);
                check(readback.Issues.Count==0&&readback.Native?.Rows[0].ForeignAmount==expected,
                    "native source text save/open: "+literal);
            }
            amount.Value=123.45d;
            check(NativeLedger.Read(book).Native?.Rows[0].ForeignAmount==123.45m,"native numeric amount retained");
            amount.Clear(XLClearOptions.Contents);
            check(NativeLedger.Read(book).Native?.Rows[0].ForeignAmount==null,"native blank amount remains absent");
        }
        finally{amount.Value=previous;amount.Style.NumberFormat.Format=previousFormat;}
    }
}
