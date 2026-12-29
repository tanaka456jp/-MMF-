using ClosedXML.Excel;
using Mmf.Core;

// Synthetic native workbook only; typed cell contents never come from a customer.
static class NativeNumberCellFixture
{
    public static void Run(XLWorkbook book,MemoryStream liveBacking,Action<bool,string> check)
    {
        // ClosedXML retains the most recent SaveAs target as its next input.
        // The caller owns this expandable stream until after book.Dispose().
        byte[] Snapshot()
        {
            book.SaveAs(liveBacking);
            return liveBacking.ToArray();
        }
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
                using var stream=new MemoryStream(Snapshot(),writable:false);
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

        // Each probe starts from the same synthetic reconciled workbook. Check
        // both the typed in-memory cell and its actual serialized XLSX form.
        var baseline=Snapshot();
        void Probe(string name,string sheet,int row,int col,Action<IXLCell> set,Func<Preview,bool> expected)
        {
            using var src=new MemoryStream(baseline,writable:false);
            using var output=new MemoryStream();
            using var changed=new XLWorkbook(src);
            set(changed.Worksheet(sheet).Cell(row,col));
            check(expected(NativeLedger.Read(changed)),"native typed display semantics: "+name);
            changed.SaveAs(output);
            using var snapshot=new MemoryStream(output.ToArray(),writable:false);
            using var reopened=new XLWorkbook(snapshot);
            check(expected(NativeLedger.Read(reopened)),"native XLSX display semantics: "+name);
        }
        Func<Preview,bool> Rejects(string sheet,int row,string tail)=>p=>p.Native==null&&
            p.Issues.Any(x=>x.Contains(sheet+" "+row+"行："+tail,StringComparison.Ordinal));
        bool Complete(Preview p)=>p.Issues.Count==0&&p.Native?.CheckComplete==true;
        var invalidBuy=Rejects(NativeLedger.Integrated,5," 買付数量 の数値が不正です。");
        var invalidAmount=Rejects(NativeLedger.Integrated,5," 外貨約定額 の数値が不正です。");
        var invalidDate=Rejects(NativeLedger.Integrated,5,"日付が不正です。");
        foreach(int id in new[]{9,10,12,13,67,68,69,70})
            Probe("buy / built-in "+id,NativeLedger.Integrated,5,7,c=>{c.Value=2d;c.Style.NumberFormat.NumberFormatId=id;},invalidBuy);
        foreach(string code in new[]{"0.000%","0;[Red]0%","0;0;0%","# ??/8","[Blue]0/16"})
            Probe("buy / custom "+code,NativeLedger.Integrated,5,7,c=>{c.Value=2d;c.Style.NumberFormat.Format=code;},invalidBuy);
        foreach(double tiny in new[]{1e-40d,-1e-40d})
            Probe("nonzero amount / "+tiny,NativeLedger.Integrated,5,10,c=>c.Value=tiny,invalidAmount);
        foreach(string code in new[]{"#,##0.0000","0.00 \\%","0.00 \"USD/JPY\"","0;0;0;@\"%\""})
            Probe("literal/ordinary buy format "+code,NativeLedger.Integrated,5,7,c=>{c.Value=2d;c.Style.NumberFormat.Format=code;},
                p=>Complete(p)&&p.Native!.Rows[0].Buy==2m);
        Probe("raw zero amount",NativeLedger.Integrated,5,10,c=>c.Value=0d,p=>Complete(p)&&p.Native!.Rows[0].ForeignAmount==0m);
        var day=new DateTime(2025,1,6);double serial=day.ToOADate();
        foreach(string code in new[]{"0.0%","# ??/16"})
        {
            Probe("serial date / "+code,NativeLedger.Integrated,5,5,c=>{c.Value=serial;c.Style.NumberFormat.Format=code;},invalidDate);
            Probe("typed date / "+code,NativeLedger.Integrated,5,5,c=>{c.Value=day;c.Style.NumberFormat.Format=code;},invalidDate);
        }
        // Standard DXF and sqref only. Even a currently false expression might turn true:
        // rejecting only the covered numeric/date field is preferable to evaluating workbook formulas.
        foreach(var formula in new[]{"1=1","1=0"})
            Probe("conditional percent / "+formula,NativeLedger.Integrated,5,10,c=>{
                c.Value=.25d;c.AddConditionalFormat().WhenIsTrue(formula).NumberFormat.Format="0%";},invalidAmount);
        Probe("conditional fraction / date",NativeLedger.Integrated,5,5,c=>{
            c.Value=day;c.AddConditionalFormat().WhenIsTrue("1=1").NumberFormat.Format="# ?/?";},invalidDate);
        Probe("conditional fraction second range",NativeLedger.Integrated,5,10,c=>{
            c.Value=1.5d;var rule=c.Worksheet.Range("A1").AddConditionalFormat();
            rule.Ranges.Add(c.AsRange());rule.WhenIsTrue("1=1").NumberFormat.Format="# ?/?";},invalidAmount);
        Probe("neighbor-only conditional percent",NativeLedger.Integrated,5,10,c=>{
            c.Value=2d;c.Worksheet.Cell("A1").AddConditionalFormat().WhenIsTrue("1=1").NumberFormat.Format="0%";},
            p=>Complete(p)&&p.Native!.Rows[0].ForeignAmount==2m);
        Probe("conditional harmless fill",NativeLedger.Integrated,5,10,c=>{
            c.Value=2d;c.AddConditionalFormat().WhenIsTrue("1=1").Fill.BackgroundColor=XLColor.Yellow;},
            p=>Complete(p)&&p.Native!.Rows[0].ForeignAmount==2m);
        Probe("conditional literal percent",NativeLedger.Integrated,5,10,c=>{
            c.Value=2d;c.AddConditionalFormat().WhenIsTrue("1=1").NumberFormat.Format="0.00 \\%";},
            p=>Complete(p)&&p.Native!.Rows[0].ForeignAmount==2m);
        foreach(string code in new[]{"#,","0,","0.0,,\"M\"","#,##0,.00","0;[Red](0,);0","0;0;0,","[>=1000]0,;0"})
        {
            Probe("scaled direct amount / "+code,NativeLedger.Integrated,5,10,c=>{
                c.Value=1234000d;c.Style.NumberFormat.Format=code;},invalidAmount);
            Probe("scaled conditional amount / "+code,NativeLedger.Integrated,5,10,c=>{
                c.Value=1234000d;c.AddConditionalFormat().WhenIsTrue("1=0").NumberFormat.Format=code;},invalidAmount);
        }
        foreach(var (code,value) in new[]{("#,##0.00",1234.56d),("#,##0;[Red](#,##0)",-1234d),
            ("0.00\",\"",1234.56d),("0.00\\,",1234.56d),("0;0;0;@\"0,\"",-1234d),("0.00_,",0d)})
        {
            Probe("ordinary/literal comma direct / "+code,NativeLedger.Integrated,5,10,c=>{
                c.Value=value;c.Style.NumberFormat.Format=code;},
                p=>Complete(p)&&p.Native!.Rows[0].ForeignAmount==(decimal)value);
            Probe("ordinary/literal comma differential / "+code,NativeLedger.Integrated,5,10,c=>{
                c.Value=value;c.AddConditionalFormat().WhenIsTrue("1=1").NumberFormat.Format=code;},
                p=>Complete(p)&&p.Native!.Rows[0].ForeignAmount==(decimal)value);
        }
        Probe("scale on typed date",NativeLedger.Integrated,5,5,c=>{
            c.Value=day;c.Style.NumberFormat.Format="0,";},invalidDate);
        Probe("scale on conditional date",NativeLedger.Integrated,5,5,c=>{
            c.Value=serial;c.AddConditionalFormat().WhenIsTrue("1=1").NumberFormat.Format="0,";},invalidDate);
        Probe("Boolean date",NativeLedger.Integrated,5,5,c=>c.Value=true,invalidDate);
        Probe("time-only date",NativeLedger.Integrated,5,5,c=>c.Value=TimeSpan.FromHours(12),invalidDate);
        foreach(string dateText in new[]{"2025-01-06","2025/01/06","2025/1/6"})
            Probe("exact date text "+dateText,NativeLedger.Integrated,5,5,c=>c.Value=dateText,
                p=>Complete(p)&&p.Native!.Rows[0].TradeDate==DateOnly.FromDateTime(day));
        Probe("plain date serial",NativeLedger.Integrated,5,5,c=>{c.Value=serial;c.Style.NumberFormat.Format="General";},
            p=>Complete(p)&&p.Native!.Rows[0].TradeDate==DateOnly.FromDateTime(day));
        Probe("typed date midnight",NativeLedger.Integrated,5,5,c=>{c.Value=day;c.Style.NumberFormat.Format="yyyy-mm-dd";},
            p=>Complete(p)&&p.Native!.Rows[0].TradeDate==DateOnly.FromDateTime(day));
    }
}
