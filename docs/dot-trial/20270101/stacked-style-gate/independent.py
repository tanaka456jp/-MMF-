"""Independent physical XLSX matrix; no Excel or ClosedXML execution."""
from itertools import product
from io import BytesIO
from zipfile import ZipFile
import xml.etree.ElementTree as ET
import json
from openpyxl import Workbook,load_workbook
from openpyxl.cell.rich_text import CellRichText,TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment
from review_stacked_amount import inspect_amount

ns={"s":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

def main():
    book=Workbook()
    ws=book.active
    settings=[]
    # Factorial style matrix; foreign absence ignores foreign typography.
    for foreign,primary_size,primary_bold,secondary_size,secondary_bold,horiz,vert,wrap,shrink in product(
        (None,"-123.45"),(10,11,12),(None,False,True),(7,8,9),(None,False,True),
        (None,"left","right"),(None,"center","top"),(None,False,True),(None,False,True)):
        if foreign is None and (secondary_size!=8 or secondary_bold is not None):
            continue
        runs=[] if foreign is None else [TextBlock(InlineFont(sz=secondary_size,b=secondary_bold),"("+foreign+")\r\n")]
        runs.append(TextBlock(InlineFont(sz=primary_size,b=primary_bold),"-12,345"))
        c=ws.cell(len(settings)+1,1)
        c.value=CellRichText(*runs)
        c.alignment=Alignment(horizontal=horiz,vertical=vert,wrap_text=wrap,shrink_to_fit=shrink)
        valid=(primary_size==11 and primary_bold is True and horiz=="right" and vert=="center"
               and wrap is True and shrink is not True and (foreign is None or
                   (secondary_size==8 and secondary_bold is not True)))
        settings.append((foreign,valid))
    with BytesIO() as f:
        book.save(f);book.close();f.seek(0)
        with ZipFile(f) as z:
            root=ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
            styles=ET.fromstring(z.read("xl/styles.xml"))
            physical=root.findall(".//s:c",ns)
            assert len(physical)==len(settings)
            assert all(len(c.findall("./s:is/s:r",ns))==(1 if settings[i][0] is None else 2)
                for i,c in enumerate(physical))
            assert styles.findall("./s:cellXfs/s:xf",ns)
        f.seek(0)
        opened=load_workbook(f,rich_text=True)
        correct=wrong=0
        for i,(foreign,valid) in enumerate(settings,1):
            errors=inspect_amount(opened.active.cell(i,1),"-12,345",foreign)
            if bool(errors)==valid: raise AssertionError((i,foreign,valid,errors))
            correct+=valid;wrong+=not valid
        opened.close()
    print(json.dumps({"matrix":len(settings),"known_valid":correct,"known_invalid_rejected":wrong,
        "physical_run_counts_verified":len(settings),"font_inheritance_and_visual_rendering":"NOT_RUN",
        "old_or_wrong_font_name_color_indentation_outside_emitted_contract":"NOT_CERTIFIED"}))

if __name__=="__main__":main()
