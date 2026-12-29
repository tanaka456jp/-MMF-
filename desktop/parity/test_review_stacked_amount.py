import unittest
from io import BytesIO
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment
from review_stacked_amount import inspect_amount

class StackedTests(unittest.TestCase):
    def test_roundtrip(self):
        for case in ("normal","yen_only","reverse","equal","missing_parentheses","wrong","extra_line","shrink","left","nowrap","plain"):
            with self.subTest(case=case):
                book=Workbook()
                cell=book.active["A1"]
                a=TextBlock(InlineFont(sz=11 if case=="equal" else 8),{"missing_parentheses":"300.00\n","wrong":"(301.00)\n","extra_line":"(300.00)\n\n"}.get(case,"(300.00)\n"))
                b=TextBlock(InlineFont(sz=11,b=True),"45,123")
                cell.value=CellRichText(*([b] if case=="yen_only" else [b,a] if case=="reverse" else [a,b]))
                if case=="plain": cell.value="(300.00)\n45,123"
                cell.alignment=Alignment(horizontal="left" if case=="left" else "right",wrap_text=case!="nowrap",shrink_to_fit=case=="shrink")
                with BytesIO() as stream:
                    book.save(stream)
                    book.close()
                    stream.seek(0)
                    reopened=load_workbook(stream,rich_text=True)
                    try:
                        errors=inspect_amount(reopened.active["A1"],"45,123",None if case=="yen_only" else "300.00")
                    finally:
                        reopened.close()
                self.assertEqual(bool(errors),case not in ("normal","yen_only"),errors)

if __name__=="__main__": unittest.main()
