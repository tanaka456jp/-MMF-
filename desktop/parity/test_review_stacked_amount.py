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


    def test_exact_separator_and_run_boundaries(self):
        cases = (
            ("LF", "(300.00)\n", "45,123", "300.00", "45,123", True),
            ("CRLF", "(300.00)\r\n", "45,123", "300.00", "45,123", True),
            ("bare CR", "(300.00)\r", "45,123", "300.00", "45,123", False),
            ("double LF", "(300.00)\n\n", "45,123", "300.00", "45,123", False),
            ("double CRLF", "(300.00)\r\n\r\n", "45,123", "300.00", "45,123", False),
            ("CRLF plus LF", "(300.00)\r\n\n", "45,123", "300.00", "45,123", False),
            ("CRLF split", "(300.00)\r", "\n45,123", "300.00", "45,123", False),
            ("LF at next run", "(300.00)", "\n45,123", "300.00", "45,123", False),
            ("CRLF at next run", "(300.00)", "\r\n45,123", "300.00", "45,123", False),
            ("extra foreign space", "(300.00) \r\n", "45,123", "300.00", "45,123", False),
            ("extra yen space", "(300.00)\r\n", "45,123 ", "300.00", "45,123", False),
            ("tab", "(300.00)\r\n", "\t45,123", "300.00", "45,123", False),
            ("different digits", "(３00.00)\r\n", "45,123", "300.00", "45,123", False),
            ("wrong sign", "(300.00)\r\n", "-45,123", "300.00", "45,123", False),
            ("expected CRLF in foreign", "(300\r\n.00)\r\n", "45,123", "300\r\n.00", "45,123", False),
            ("expected CRLF in yen", "(300.00)\r\n", "45,\r\n123", "300.00", "45,\r\n123", False),
            ("yen only", None, "45,123", None, "45,123", True),
            ("yen only leading CRLF", None, "\r\n45,123", None, "45,123", False),
            ("yen only trailing CRLF", None, "45,123\r\n", None, "45,123", False),
        )
        for name, foreign_text, yen_text, foreign, yen, valid in cases:
            with self.subTest(case=name):
                book = Workbook()
                cell = book.active["A1"]
                runs = [] if foreign_text is None else [TextBlock(InlineFont(sz=8), foreign_text)]
                cell.value = CellRichText(*runs, TextBlock(InlineFont(sz=11, b=True), yen_text))
                cell.alignment = Alignment(horizontal="right", wrap_text=True, shrink_to_fit=False)
                with BytesIO() as stream:
                    book.save(stream)
                    book.close()
                    stream.seek(0)
                    reopened = load_workbook(stream, rich_text=True)
                    try:
                        loaded = reopened.active["A1"]
                        # Verify physical XLSX roundtrip kept the attack/control text
                        # and did not normalize away the boundary we are testing.
                        self.assertEqual([r.text for r in loaded.value],
                            ([foreign_text] if foreign_text is not None else []) + [yen_text])
                        errors = inspect_amount(loaded, yen, foreign)
                    finally:
                        reopened.close()
                self.assertEqual(not bool(errors), valid, errors)

if __name__=="__main__": unittest.main()
