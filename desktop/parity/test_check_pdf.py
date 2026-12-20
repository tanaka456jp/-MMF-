"""Synthetic PDF only. Does not call Excel, WPF, or any printer."""
import io
import os
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import pymupdf
from check_pdf import EXPECTED, required_token_present, verify


class PdfParityTests(unittest.TestCase):
    def make_pdf(self, path, transform):
        with pymupdf.open() as doc:
            for num, tokens in enumerate(EXPECTED, 1):
                page = doc.new_page(width=595.276, height=841.89)
                lines = ["SYNPRINT", *transform(num, tokens)]
                for row, value in enumerate(lines):
                    page.insert_text((40, 60 + row * 24), value)
            doc.save(path)

    def test_numeric_window_rejects_partial_sign_and_decimal(self):
        for text in ("130082", "300820", "30,082.99", "-30082", "30082e2", "(30,082)", "△30,082", "▲30,082", "- 30,082", "1e30082", "1E+30082", "30082E−1", "30,082-", "30,082−", "300\\n82"):
            with self.subTest(text=text):
                self.assertFalse(required_token_present(text.replace("\\n", "\n"), "30082"))
        self.assertFalse(required_token_present("150.419", "150.41"))

    def test_numeric_window_allows_grouping_or_zero_fraction(self):
        for text in ("30,082", "+30082.00", "30,082.0", "30082"):
            with self.subTest(text=text):
                self.assertTrue(required_token_present(text, "30082"))

    def test_fixture_identifier_requires_complete_separate_token(self):
        for text in ("NOTSYNPRINT", "SYNPRINT_OLD", "OLD-SYNPRINT", "SYN PRINT", "SYN\nPRINT"):
            with self.subTest(text=text):
                self.assertFalse(required_token_present(text, "SYNPRINT"))
        self.assertTrue(required_token_present("Customer: (SYNPRINT)", "SYNPRINT"))
        self.assertTrue(required_token_present("照合先：ＳＹＮＰＲＩＮＴ", "SYNPRINT"))

    def test_wrong_fixture_id_in_pdf_does_not_publish_rendered_evidence(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            self.make_pdf(root/"in.pdf", lambda i, ts: ("SYNBUYER", *ts[1:]) if i == 2 else ts)
            log = io.StringIO()
            with redirect_stdout(log), self.assertRaises(AssertionError):
                verify(root/"in.pdf", root/"out")
            self.assertFalse((root/"out").exists())
            self.assertNotIn("PASS", log.getvalue())

    def test_real_pdf_with_six_synthetic_pages_passes(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            self.make_pdf(root/"in.pdf", lambda _, ts: tuple("30,082" if t=="30082" else t for t in ts))
            log = io.StringIO()
            with redirect_stdout(log):
                verify(root/"in.pdf", root/"out")
            self.assertEqual(len(list((root/"out").glob("page-*.png"))), 6)
            self.assertIn("MMF_EXCEL_PDF_STRUCTURE=PASS", log.getvalue())

    def test_wrong_amount_on_last_page_leaves_no_partial_pass(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            self.make_pdf(root/"in.pdf", lambda i, ts: tuple("300820" if i==6 and t=="30082" else t for t in ts))
            log = io.StringIO()
            with redirect_stdout(log), self.assertRaisesRegex(AssertionError, "page 6"):
                verify(root/"in.pdf", root/"out")
            self.assertFalse((root/"out").exists())
            self.assertNotIn("PASS", log.getvalue())

    def test_final_render_failure_leaves_no_published_files_or_pass(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            self.make_pdf(root/"in.pdf", lambda _, tokens: tokens)
            log = io.StringIO()
            save = pymupdf.Pixmap.save
            def fail_last(pixmap, path, *args, **kwargs):
                if Path(path).name == "page-06.png":
                    raise OSError("synthetic renderer write failure")
                return save(pixmap, path, *args, **kwargs)
            with patch.object(pymupdf.Pixmap, "save", fail_last), redirect_stdout(log):
                with self.assertRaisesRegex(OSError, "synthetic renderer write failure"):
                    verify(root/"in.pdf", root/"out")
            self.assertFalse((root/"out").exists())
            self.assertNotIn("PASS", log.getvalue())

    def test_output_collision_does_not_replace_existing_evidence(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            self.make_pdf(root/"in.pdf", lambda _, tokens: tokens)
            (root/"out").mkdir()
            old = root/"out/page-01.png"
            old.write_bytes(b"existing evidence")
            log = io.StringIO()
            with redirect_stdout(log), self.assertRaises(FileExistsError):
                verify(root/"in.pdf", root/"out")
            self.assertEqual(old.read_bytes(), b"existing evidence")
            self.assertNotIn("PASS", log.getvalue())

    def test_final_link_error_does_not_report_success(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            self.make_pdf(root/"in.pdf", lambda _, tokens: tokens)
            log = io.StringIO()
            link = os.link
            def fail_last(src, target, *args, **kwargs):
                if Path(target).name == "page-06.png":
                    raise OSError("synthetic read-only evidence target")
                return link(src, target, *args, **kwargs)
            with patch("check_pdf.os.link", side_effect=fail_last), redirect_stdout(log):
                with self.assertRaisesRegex(OSError, "synthetic read-only evidence target"):
                    verify(root/"in.pdf", root/"out")
            self.assertEqual(list((root/"out").iterdir()), [])
            self.assertNotIn("PASS", log.getvalue())


if __name__ == "__main__":
    unittest.main()
