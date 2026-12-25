import unittest
from io import BytesIO
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment
from review_inline_amount import inspect_amount

class InlineAmountTests(unittest.TestCase):
    def test_roundtrip(self):
        for case in ("normal","equal","larger_foreign","no_parentheses","wrong_amount","newline","wrap","shrink","plain"):
            with self.subTest(case=case):
                with BytesIO() as stream:
                    book=Workbook()
                    cell=book.active["A1"]
                    suffix={"no_parentheses":" 300.00","wrong_amount":" (301.00)","newline":"\n(300.00)"}.get(case," (300.00)")
                    cell.value=CellRichText(TextBlock(InlineFont(sz=11),"45,123"),TextBlock(InlineFont(sz=11 if case=="equal" else 12 if case=="larger_foreign" else 8),suffix))
                    if case=="plain": cell.value="45,123 (300.00)"
                    cell.alignment=Alignment(wrap_text=case=="wrap",shrink_to_fit=case=="shrink")
                    book.save(stream)
                    book.close()
                    stream.seek(0)
                    reopened=load_workbook(stream,rich_text=True)
                    try:
                        errors=inspect_amount(reopened.active["A1"],"45,123","300.00")
                    finally:
                        reopened.close()
                    self.assertEqual(bool(errors),case!="normal",errors)

if __name__=="__main__": unittest.main()
