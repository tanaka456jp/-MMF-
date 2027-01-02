"""Independent synthetic OOXML model, not ClosedXML or native report printer."""
import io,itertools,json,re,hashlib,zipfile,xml.etree.ElementTree as ET
from pathlib import Path
from collections import Counter
import xlsxwriter

root=Path(__file__).resolve().parent
before=(root/"base/desktop/Mmf.Core/ReferenceReports.cs").read_text()
after=(root/"candidate/desktop/Mmf.Core/ReferenceReports.cs").read_text()
old_amount=(root/"base/desktop/Mmf.Core/InlineReportAmount.cs").read_text()
new_amount=(root/"candidate/desktop/Mmf.Core/InlineReportAmount.cs").read_text()
orig=re.findall(r'new InlineReportAmount\(([^\n;()]+)\)',before)
changed=re.findall(r'=PageAmount\(([^\n;()]+)\)',after)
assert len(orig)==len(changed)==20
for old,new in zip(orig,changed):
    currency,numeric=new.split(",",1)
    assert old==numeric and numeric.split(",",1)[1].startswith(currency+'=="JPY"')
# Static equality of the numeric format and A4 grouping/renderer code.
assert before[before.index('static double TextHeight'):before.index('public static bool NumericColumn')]==after[after.index('static double TextHeight'):after.index('public static bool NumericColumn')]
assert before[before.index('    static void PopulateExcel'):]==after[after.index('    static void PopulateExcel'):]
assert old_amount[old_amount.index('    public string Primary'):]==new_amount[new_amount.index('    public string Primary'):]
assert (root/"base/desktop/Mmf.App/ReportPrint.cs").read_bytes()==(root/"candidate/desktop/Mmf.App/ReportPrint.cs").read_bytes()

def model_old(page,currency,foreign):
    # Isolated amount metadata, correct cell and exact Text; previous shared
    # preflight checked rectangle and text only, not denomination.
    return True

def model_new(page,currency,foreign):
    return (not foreign and currency is None) or (
       foreign and isinstance(page,str) and re.fullmatch(r"[A-Z]{3}",page)
       and page!="JPY" and currency==page)

# Independently specify the contract: foreign can be displayed only under its
# original uppercase 3-letter denomination (other than Japanese yen). A
# yen-only cell has no subsidiary denomination. General report text may use
# a mixed-currency banner if the cell is yen-only (binding concerns subsidiaries).
currencies=["USD","AUD","CAD","GBP","NZD","JPY","usd"," USD","USD ","","各銘柄の通貨",None]
counts=Counter()
for page,currency,foreign in itertools.product(currencies,currencies,(False,True)):
    old=model_old(page,currency,foreign)
    actual=bool(model_new(page,currency,foreign))
    want=(currency is None) if not foreign else page in {"USD","AUD","CAD","GBP","NZD"} and currency==page
    assert old and actual==want
    counts["admit" if actual else "reject"]+=1
    counts["old_false_admit"]+=not actual

n={"s":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
values=["0","0.0000000000000000000000000001","-1,234.56789","123,456,789,012,345.0000000000001","—"]
checked=0
for currency in ("USD","AUD","JPY"):
    # Same row-identity, quantities and exact amounts across both render paths.
    rows=[]
    if currency=="JPY":
        rows=[(f"SYN-{i+1}",value,None) for i,value in enumerate(values)]
    else:
        rows=[(f"SYN-{i*len(values)+j+1}",yen,foreign) for i,yen in enumerate(values) for j,foreign in enumerate(values[:-1])]
    dest=io.BytesIO()
    with xlsxwriter.Workbook(dest,{"in_memory":True}) as wb:
        sh=wb.add_worksheet("SYN")
        small=wb.add_format({"font_size":8,"bold":False})
        main=wb.add_format({"font_size":11,"bold":True})
        cell=wb.add_format({"font_size":11,"bold":True,"text_wrap":True,"align":"right","valign":"vcenter"})
        for i,(ident,yen,foreign) in enumerate(rows):
            sh.write_string(i,0,ident)
            if foreign is None:
                sh.write_string(i,1,yen,cell)
            else:
                assert model_new(currency,currency,True)
                sh.write_rich_string(i,1,small,"("+foreign+")\n",main,yen,cell)
    with zipfile.ZipFile(dest) as z:
        sheet=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        shared=ET.fromstring(z.read("xl/sharedStrings.xml"))
        for i,(ident,yen,foreign) in enumerate(rows,1):
            def cell(a):return sheet.find(".//s:c[@r='%s%d']"%(a,i),n)
            def item(a):
                c=cell(a);assert c.find("s:f",n)is None
                return shared[int(c.find("s:v",n).text)]
            assert "".join(x.text or "" for x in item("A").iterfind(".//s:t",n))==ident
            text="".join(x.text or "" for x in item("B").iterfind(".//s:t",n))
            assert text==(yen if foreign is None else f"({foreign})\n{yen}")
            if foreign is not None:
                runs=item("B").findall("s:r",n)
                assert len(runs)==2
                assert runs[0].find("s:rPr/s:sz",n).attrib["val"]=="8"
                assert runs[0].find("s:rPr/s:b",n)is None
                assert runs[1].find("s:rPr/s:sz",n).attrib["val"]=="11"
                assert runs[1].find("s:rPr/s:b",n)is not None
            checked+=1

# Deliberately rebind the same source USD amount text to other pages, present
# in the same stable book. The candidate guard should fail before allocation.
moved=[("AUD","USD",True),("JPY","USD",True),("JPY","JPY",True),("USD",None,True),("JPY","USD",False)]
assert all(model_old(*case) and not model_new(*case) for case in moved)
print(json.dumps({"builders_exact_numeric_argument_pairs":len(orig),"binding_cases":sum(counts.values())-counts["old_false_admit"],**counts,
 "explicit_misbound_page_cases":len(moved),"synthetic_ooxml_rows":checked,
 "native_ClosedXML":False,"native_WPF":False},indent=2))
