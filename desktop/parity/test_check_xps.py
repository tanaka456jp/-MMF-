"""Synthetic XPS packages exercising checks only, not WPF rendering."""
import io
from contextlib import redirect_stdout
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZipFile

from check_xps import EXPECTED, verify


def fixture(path, alter=lambda i, ts: ts):
    with ZipFile(path, "w") as z:
        z.writestr("FixedDocSeq.fdseq",
                   '<FixedDocumentSequence><DocumentReference Source="Doc.fdoc"/></FixedDocumentSequence>')
        doc = ET.Element("FixedDocument")
        for i, tokens in enumerate(EXPECTED, 1):
            name = f"{i}.fpage"
            ET.SubElement(doc, "PageContent", Source=name)
            page = ET.Element("FixedPage", Width="793.7008", Height="1122.5197")
            for token in ("SYNPRINT", "検証用・申告不可", *alter(i, tokens)):
                ET.SubElement(page, "Glyphs", UnicodeString=token)
            z.writestr(name, ET.tostring(page, encoding="utf-8"))
        z.writestr("Doc.fdoc", ET.tostring(doc, encoding="utf-8"))


class XpsParityTests(unittest.TestCase):
    def invoke(self, alter, expected):
        with TemporaryDirectory() as temp:
            package = Path(temp)/"synthetic.xps"
            fixture(package, alter)
            output = io.StringIO()
            with redirect_stdout(output):
                if expected:
                    verify(package)
                else:
                    with self.assertRaisesRegex(AssertionError, "page 6"):
                        verify(package)
        return output.getvalue()

    def test_good_package_reports_all_pages(self):
        result = self.invoke(lambda _, ts: tuple("30,082" if t=="30082" else t for t in ts), True)
        self.assertEqual(result.count("WPF_XPS_PAGE_"), 6)
        self.assertIn("MMF_WPF_XPS_STRUCTURE=PASS", result)

    def test_partial_amount_cannot_report_pass(self):
        actual = self.invoke(lambda i, ts: tuple("300820" if i==6 and t=="30082" else t for t in ts), False)
        self.assertEqual(actual, "")

    def test_signed_and_exponent_displays_never_match_a_positive_literal(self):
        for wrong in ("(30,082)", "△30,082", "▲30,082", "- 30,082", "1e30082", "1E+30082", "30082E−1", "30,082-", "30,082−"):
            with self.subTest(display=wrong):
                actual = self.invoke(lambda i, ts: tuple(
                    wrong if i==6 and t=="30082" else t for t in ts), False)
                self.assertEqual(actual, "")

    def test_separate_glyph_numbers_do_not_make_expected_amount(self):
        actual = self.invoke(lambda i, ts: (("300", "82", *ts[1:]) if i==6 else ts), False)
        self.assertEqual(actual, "")

    def test_split_numeric_decorations_hold_without_emitting_partial_pass(self):
        for fragments in (
            ("-", "30,082"), ("−", "30,082"), ("△", "30,082"),
            ("(", "  ", "30,082", ")"), ("1E+", "30,082"),
            ("30,082", "E−1"), ("30,082", "-"),
            ("30,082", "－"), ("30,082", "-", "30,082"),
            ("1E", "+", "30,082"), ("30,082", "e", "−", "1"),
            ("30,082", "E−", "1"), ("1", "E+", "30,082"),
        ):
            with self.subTest(fragments=fragments):
                output = self.invoke(lambda i, ts: (*fragments,*ts[1:]) if i==6 else ts, False)
                self.assertEqual(output, "")

    def test_separate_cells_and_standalone_positive_runs_still_pass(self):
        def alter(i, tokens):
            return ("-", "合計 30,082", "(", "次の欄", *tokens[1:]) if i == 6 else tokens
        output = self.invoke(alter, True)
        self.assertIn("MMF_WPF_XPS_STRUCTURE=PASS", output)

    def test_fixture_identifier_requires_complete_separate_token(self):
        for wrong in (("SYNBUYER",), ("OLD-SYNBUY",), ("SYN", "BUY"), ("SYNBUY_OLD",)):
            with self.subTest(wrong=wrong), TemporaryDirectory() as temp:
                package = Path(temp)/"synthetic.xps"
                fixture(package, lambda i, ts: (*wrong, *ts[1:]) if i == 2 else ts)
                out = io.StringIO()
                with redirect_stdout(out), self.assertRaisesRegex(AssertionError, "page 2: SYNBUY"):
                    verify(package)
                self.assertEqual(out.getvalue(), "")

    def test_another_clear_occurrence_can_support_structure_not_row_binding(self):
        def alter(i, tokens):
            return ("-", "30,082", "合計 30,082", *tokens[1:]) if i == 6 else tokens
        output = self.invoke(alter, True)
        self.assertIn("MMF_WPF_XPS_STRUCTURE=PASS", output)


if __name__ == "__main__":
    unittest.main()
