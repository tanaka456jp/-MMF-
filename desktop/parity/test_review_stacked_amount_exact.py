"""Actual openpyxl XLSX synthetic roundtrip; not output from ClosedXML/WPF."""
import unittest
from io import BytesIO
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment
from review_stacked_amount import inspect_amount

class ExactStyles(unittest.TestCase):
    def test_exact_style_controls(self):
        cases=[
            ("normal",8,False,11,True,True,True),
            ("yen_only",None,False,11,True,True,True),
            ("zero",8,False,11,True,True,True),
            ("foreign_wrong_point",9,False,11,True,True,False),
            ("yen_wrong_point",8,False,12,True,True,False),
            ("foreign_bold",8,True,11,True,True,False),
            ("yen_not_bold",8,False,11,False,True,False),
            ("yen_only_wrong_point",None,False,9,True,True,False),
            ("yen_only_not_bold",None,False,11,False,True,False),
            ("all_negative",8,False,11,True,True,True),
        ]
        for name,fsize,fbold,ysize,ybold,wrap,expected in cases:
            with self.subTest(name=name):
                yen="0" if name=="zero" else "-0.0000000000000000000000000001" if name=="all_negative" else "45,123"
                foreign=None if fsize is None else "0" if name=="zero" else "-300.25" if name=="all_negative" else "300.25"
                book=Workbook();cell=book.active["A1"]
                runs=[] if foreign is None else [TextBlock(InlineFont(sz=fsize,b=fbold),"("+foreign+")\n")]
                runs.append(TextBlock(InlineFont(sz=ysize,b=ybold),yen))
                cell.value=CellRichText(*runs)
                cell.alignment=Alignment(horizontal="right",wrap_text=wrap,shrink_to_fit=False)
                with BytesIO() as stream:
                    book.save(stream);book.close();stream.seek(0)
                    reopened=load_workbook(stream,rich_text=True)
                    try:
                        errors=inspect_amount(reopened.active["A1"],yen,foreign)
                    finally:
                        reopened.close()
                self.assertEqual(not errors,expected,errors)
if __name__=="__main__": unittest.main(verbosity=2)
