using ClosedXML.Excel;
using Mmf.Core;

internal static class LegacyLedgerCellFixture
{
    public static void Run(Action<bool,string> check)
    {
        const string name="Synthetic Legacy MMF";
        var folder=Path.Combine(Path.GetTempPath(),"mmf-legacy-cell-"+Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            int id=0;
            Preview Read(Action<XLWorkbook,IXLWorksheet,IXLWorksheet>? mutate=null)
            {
                var path=Path.Combine(folder,$"case-{++id}.xlsx");
                using(var wb=new XLWorkbook())
                {
                    var ws=wb.AddWorksheet(name);ws.Cell("A2").Value="synthetic｜USD｜fixture";
                    string[] heads=["約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日","原本の金額欄","備考","出典PDF","PDF頁"];
                    for(int i=0;i<heads.Length;i++)ws.Cell(5,i+1).Value=heads[i];
                    ws.Cell(6,1).Value=new DateTime(2026,1,6);ws.Cell(6,2).Value="買";
                    ws.Cell(6,3).Value=1000;ws.Cell(6,6).Value=123.45;ws.Cell(6,7).Value=18517.5;
                    ws.Cell(6,8).Value=new DateTime(2026,1,8);ws.Cell(6,10).Value="一般口座";
                    var bal=wb.AddWorksheet("残高照合");string[] bh=["基準日","銘柄","通貨","期末数量（原本）","前期末数量","当期買付数量","当期売付数量"];
                    for(int i=0;i<bh.Length;i++)bal.Cell(5,i+1).Value=bh[i];
                    bal.Cell(6,1).Value=new DateTime(2026,12,31);bal.Cell(6,2).Value=name;bal.Cell(6,3).Value="USD";
                    bal.Cell(6,4).Value=1000;bal.Cell(6,5).Value=0;bal.Cell(6,6).Value=1000;bal.Cell(6,7).Value=0;
                    mutate?.Invoke(wb,ws,bal);
                    wb.SaveAs(path);
                }
                return LedgerReader.Read(path);
            }
            bool Exact(Preview p)=>p.Issues.Count==0&&p.Trades.Count==1&&p.References.Count==1&&
                p.Trades[0].Quantity==1000&&p.Trades[0].ForeignAmount==123.45m&&p.Trades[0].Yen==18517.5m&&
                p.Trades[0].Date==new DateOnly(2026,1,6)&&p.Trades[0].Receipt==new DateOnly(2026,1,8)&&
                p.References[0].BeforeFirstTrade==0;
            bool Held(Preview p)=>p.Issues.Count>0&&p.References.Count==0;
            // The inactive sell leg on a BUY is optional. A style without a value is not a numeric cell.
            Preview StyledNumber(bool balance,int column,Action<IXLCell> style) => Read((_,s,b)=>{
                var cell=(balance?b:s).Cell(6,column);
                if(!balance&&column==5)cell.Value=0d;
                style(cell);
            });
            check(Exact(Read()),"legacy native typed dates and amounts retained");
            check(Exact(Read((_,s,_)=>s.Cell(6,5).Value=0d)),"legacy plain numeric zero sell leg retained");
            check(Exact(Read((_,s,_)=>s.Cell(6,5).Style.NumberFormat.NumberFormatId=9)),"legacy empty sell leg with percent style remains absent");
            check(Exact(Read((_,s,_)=>s.Cell(6,5).Style.NumberFormat.Format="# ?/?")),"legacy empty sell leg with fraction style remains absent");
            check(Exact(Read((_,s,b)=>{
                s.Cell(6,3).Value="1,000";s.Cell(6,6).Value="123.4500";s.Cell(6,7).Value="18,517.500";
                b.Cell(6,4).Value="1,000";b.Cell(6,5).Value="0";b.Cell(6,6).Value="1000.0";b.Cell(6,7).Value="0";
                s.Cell(6,1).Value="2026/1/6";s.Cell(6,8).Value="2026-01-08";b.Cell(6,1).Value="2026/12/31";
            })),"legacy exact text dates and amounts retained");
            check(Exact(Read((_,s,b)=>{
                foreach(var (cell,dt) in new[]{(s.Cell(6,1),new DateTime(2026,1,6)),(s.Cell(6,8),new DateTime(2026,1,8)),(b.Cell(6,1),new DateTime(2026,12,31))})
                {cell.Style.NumberFormat.Format="General";cell.Value=dt.ToOADate();}
            })),"legacy exact numeric date serials retained");
            foreach(var (balance,column) in new[]{(false,3),(false,5),(false,6),(false,7),(true,4),(true,5),(true,6),(true,7)})
            {
                var targets=new (string,Action<IXLCell>)[]{
                    ("bool",c=>c.Value=true),
                    ("date",c=>c.Value=new DateTime(2026,1,6)),
                    ("time",c=>c.Value=TimeSpan.FromHours(12)),
                    ("percent text",c=>c.Value="100%"),
                    ("fraction text",c=>c.Value="1/2"),
                    ("bad grouping",c=>c.Value="1,00"),
                    ("precision loss",c=>c.Value="1.00000000000000000000000000001"),
                    ("formula",c=>c.FormulaA1="=1"),
                    ("tiny nonzero",c=>c.Value=1e-40d),
                    ("tiny negative",c=>c.Value=-1e-40d)
                };
                foreach(var (label,set) in targets)
                    check(Held(Read((_,s,b)=>set((balance?b:s).Cell(6,column)))),"legacy rejects "+label+" at "+(balance?"balance":"trade")+" column "+column);
            }
            foreach(var (balance,column) in new[]{(false,3),(false,5),(false,6),(false,7),(true,4),(true,5),(true,6),(true,7)})
            {
                foreach(var formatId in new[]{9,10,12,13,67,68,69,70})
                    check(Held(StyledNumber(balance,column,c=>c.Style.NumberFormat.NumberFormatId=formatId)),
                        "legacy numeric percentage/fraction style HOLD at "+column+" built-in "+formatId);
                foreach(var code in new[]{"0.000%","[Red]0%;0.0","0;[Red]0.0%","0;0;0%","# ??/??","# ??/8","0/16","[Blue]# ?/?"})
                    check(Held(StyledNumber(balance,column,c=>c.Style.NumberFormat.Format=code)),
                        "legacy numeric custom percentage/fraction style HOLD at "+column+" "+code);
            }
            foreach(var code in new[]{"#,##0.0000","0.00 \"USD/JPY\"","0.00 \\%","0.00 \"%\"","0.0;[Red](0.0);0.0;@\"%\"","0.00E+00"})
                check(Exact(Read((_,s,b)=>{
                    foreach(var (balance,column) in new[]{(false,3),(false,6),(false,7),(true,4),(true,5),(true,6),(true,7)})
                        (balance?b:s).Cell(6,column).Style.NumberFormat.Format=code;
                })),"legacy numeric ordinary/literal format preserved "+code);
            foreach(var (balance,column,day) in new[]{(false,1,new DateTime(2026,1,6)),(false,8,new DateTime(2026,1,8)),(true,1,new DateTime(2026,12,31))})
            {
                foreach(var code in new[]{"0%","# ?/?"})
                    check(Held(Read((_,s,b)=>{
                        var c=(balance?b:s).Cell(6,column);c.Value=day.ToOADate();c.Style.NumberFormat.Format=code;
                    })),"legacy date serial with percentage/fraction style HOLD "+column+" "+code);
            }
            foreach(var (balance,column,day) in new[]{(false,1,new DateTime(2026,1,6)),(false,8,new DateTime(2026,1,8)),(true,1,new DateTime(2026,12,31))})
            {
                check(Held(Read((_,s,b)=>(balance?b:s).Cell(6,column).Value=day.AddHours(12))),"legacy rejects typed date-time at "+column);
                check(Held(Read((_,s,b)=>{
                    var cell=(balance?b:s).Cell(6,column);cell.Style.NumberFormat.Format="General";cell.Value=day.AddHours(12).ToOADate();
                })),"legacy rejects fractional numeric date at "+column);
                check(Held(Read((_,s,b)=>(balance?b:s).Cell(6,column).Value=day.ToString("yyyy-MM-dd")+"T12:00:00")),"legacy rejects date-time text at "+column);
            }
            foreach(var (balance,column) in new[]{(false,1),(false,3),(false,6),(false,8),(true,1),(true,4),(true,5)})
                foreach(var (formula,fmt) in new[]{("1=1","0%"),("1=0","# ?/?")})
                    check(Held(Read((_,s,b)=>{
                        (balance?b:s).Cell(6,column).AddConditionalFormat().WhenIsTrue(formula).NumberFormat.Format=fmt;
                    })),"legacy differential format HOLD "+balance+" "+column+" "+fmt);
            check(Exact(Read((_,s,b)=>{
                s.Cell("G6").AddConditionalFormat().WhenIsTrue("1=1").Fill.BackgroundColor=XLColor.Yellow;
                b.Cell("A2").AddConditionalFormat().WhenIsTrue("1=1").NumberFormat.Format="0%";
            })),"legacy harmless conditional highlight and unrelated percent do not block evidence");
            foreach(var (balance,column) in new[]{(false,1),(false,3),(false,6),(false,8),(true,1),(true,4),(true,5)})
                foreach(var code in new[]{"0,","0.0,,\"M\"","#,##0,.00","0;[Red](0,);0","0;0;0,"})
                {
                    check(Held(Read((_,s,b)=>{
                        (balance?b:s).Cell(6,column).Style.NumberFormat.Format=code;
                    })),"legacy direct scaling HOLD "+balance+" "+column+" "+code);
                    check(Held(Read((_,s,b)=>{
                        (balance?b:s).Cell(6,column).AddConditionalFormat().WhenIsTrue("1=1").NumberFormat.Format=code;
                    })),"legacy conditional scaling HOLD "+balance+" "+column+" "+code);
                }
            foreach(string code in new[]{"#,##0.00","0.00\",\"","0.00\\,","0;0;0;@\"0,\"","0.00_,"})
                check(Exact(Read((_,s,b)=>{
                    s.Cell("F6").Style.NumberFormat.Format=code;
                    b.Cell("D6").AddConditionalFormat().WhenIsTrue("1=1").NumberFormat.Format=code;
                })),"legacy ordinary/literal comma preserved "+code);
            check(Held(Read((w,_,_)=>w.Use1904DateSystem=true)),"legacy 1904 epoch HOLD");
            var blank=Read((_,s,b)=>{s.Cell(6,7).Clear(XLClearOptions.Contents);s.Cell(6,8).Clear(XLClearOptions.Contents);b.Cell(6,5).Clear(XLClearOptions.Contents);});
            check(blank.Issues.Count==0&&blank.Trades.Count==1&&blank.Trades[0].Yen==null&&blank.Trades[0].Receipt==null&&
                blank.References.Count==1&&!blank.References[0].ExplicitOpeningQuantity,"legacy optional blank semantics preserved");
        }
        finally{Directory.Delete(folder,true);}
    }
}
