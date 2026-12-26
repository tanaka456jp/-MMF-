using ClosedXML.Excel;
using Mmf.Core;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;

internal static class InlineAmountRoundTripRegression
{
    // Synthetic amounts only; validate both stored OOXML and the reloaded .NET representation.
    public static void Run()
    {
        var page=new ReportPage("合成確認","合成銘柄","USD","合成",["項目","金額"],[
            ["明細 1","(12.34)\n1,234.5"],
            ["明細 2","(0)\n0"],
            ["明細 3","—"],
            ["明細 4","(7)\n—"],
            ["普通文字列","=literal\n (1) "]
        ]) { Amounts=new Dictionary<(int Row,int Column),InlineReportAmount> {
            [(0,1)]=new(1234.5m,12.34m),[(1,1)]=new(0,0),[(2,1)]=new(null,null),[(3,1)]=new(null,7)
        } };
        var book=new ReportBook("SYNTH","SYNTH","SYNTH",[page]);
        using var file=new MemoryStream();
        ReferenceReports.WriteExcel(book,file);
        file.Position=0;
        static void Require(bool ok,string code) {
            if(!ok) throw new InvalidDataException("inline amount synthetic: "+code);
        }
        using(var zip=new ZipArchive(file,ZipArchiveMode.Read,true))
        {
            XNamespace x="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XDocument Part(string name) {
                using var stream=(zip.GetEntry(name)??throw new InvalidDataException(name)).Open();
                return XDocument.Load(stream,System.Xml.Linq.LoadOptions.PreserveWhitespace);
            }
            var sheet=Part("xl/worksheets/sheet1.xml");
            var sst=Part("xl/sharedStrings.xml").Root!.Elements(x+"si").ToArray();
            XElement Stored(string addr) {
                var cell=sheet.Descendants(x+"c").Single(c=>(string?)c.Attribute("r")==addr);
                Require(cell.Element(x+"f")==null && (string?)cell.Attribute("t")=="s","stored-cell-"+addr);
                return sst[int.Parse((string)cell.Element(x+"v")!,CultureInfo.InvariantCulture)];
            }
            foreach(var (addr,upper,lower) in new[]{("B6","(12.34)","1,234.5"),("B7","(0)","0"),("B9","(7)","—")})
            {
                var runs=Stored(addr).Elements(x+"r").ToArray();
                Require(runs.Length==2 && (string?)runs[0].Element(x+"t")==upper+"\n" &&
                        (string?)runs[1].Element(x+"t")==lower,"physical-lines-"+addr);
            }
        }
        file.Position=0;
        using var wb=new XLWorkbook(file);
        var ws=wb.Worksheet(1);
        foreach(var (addr,upper,lower) in new[]{("B6","(12.34)","1,234.5"),("B7","(0)","0"),("B9","(7)","—")})
        {
            var cell=ws.Cell(addr);
            Require(!cell.HasFormula && cell.HasRichText,"is-rich-"+addr);
            var runs=cell.GetRichText().ToArray();
            Require(cell.GetString()==upper+Environment.NewLine+lower && runs.Length==2 &&
                    runs[0].Text==upper+Environment.NewLine && runs[0].FontSize==8 && !runs[0].Bold &&
                    runs[1].Text==lower && runs[1].FontSize==11 && runs[1].Bold &&
                    cell.Style.Alignment.WrapText && !cell.Style.Alignment.ShrinkToFit &&
                    cell.Style.Alignment.Horizontal==XLAlignmentHorizontalValues.Right,"visual-runs-"+addr);
        }
        Require(ws.Cell("B8").HasRichText && !ws.Cell("B8").HasFormula &&
                ws.Cell("B8").GetString()=="—" && ws.Cell("B8").GetRichText().Count()==1,"no-foreign");
        Require(!ws.Cell("B10").HasFormula && ws.Cell("B10").GetString()=="=literal\n (1) ","ordinary-literal");
    }
}
