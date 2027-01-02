"""Actual synthetic XLSX validation CLI tests, no customer source data."""
import copy
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
EXCHANGE = Path(os.environ.get("MMF_TEST_EXCHANGE", ROOT / "Mmf.Core/Exchange"))
VALIDATOR = Path(os.environ.get("MMF_TEST_VALIDATOR", EXCHANGE / "LedgerValidator.py"))
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
SHEET = "xl/worksheets/sheet2.xml"
ID = "01234567-89ab-4cde-8fab-0123456789ab"


class LedgerPhysicalCoordinates(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        schema = json.loads((EXCHANGE / "LedgerSchema_v1.json").read_text())
        shutil.copyfile(EXCHANGE / "LedgerSchema_v1.json", self.root / "LedgerSchema_v1.json")
        shutil.copyfile(EXCHANGE / "LedgerGenerator.py", self.root / "LedgerGenerator.py")
        shutil.copyfile(VALIDATOR, self.root / "LedgerValidator.py")
        sources = self.root / "sources"
        sources.mkdir()
        source = b"synthetic source record\n"
        (sources / "0001.csv").write_bytes(source)
        manifest = {
            "schema_id": schema["schema_id"],
            "schema_version": schema["version"],
            "request_id": ID,
            "sources": [{"archive_path": "sources/0001.csv", "sha256":
                         hashlib.sha256(source).hexdigest().upper(), "bytes": len(source)}],
        }
        (self.root / "request.json").write_text(json.dumps(manifest))
        book = Workbook()
        book.remove(book.active)
        for name, headers in schema["sheets"].items():
            book.create_sheet(name).append(headers)
        for key, value in [("schema_id", schema["schema_id"]),
                           ("schema_version", schema["version"]), ("request_id", ID)]:
            book["_MMF_SCHEMA"].append([key, value])
        book.save(self.root / "LedgerTemplate_v1.xlsx")
        rows = []
        for ordinal in (1, 2):
            row = dict.fromkeys(schema["sheets"]["_MMF_TRANSACTIONS"], "")
            row.update(trade_id="t" + str(ordinal), security_id="SYN", security_name="Synthetic",
                       security_type="MMF", account_type="GENERAL", trade_date="2026-12-01",
                       settlement_date="2026-12-02", transaction_type="BUY", currency="USD",
                       quantity="1", foreign_amount="2", yen_amount="300", fee_foreign="0",
                       fee_yen="0", source_file="sources/0001.csv", source_page="synthetic",
                       source_row=str(ordinal), note="original")
            rows.append(row)
        (self.root / "extracted.json").write_text(json.dumps({"request_id": ID,
            "transactions": rows, "balances": [], "issues": []}))
        self.original = self.root / "normal.xlsx"
        result = self.run_cli("LedgerGenerator.py", self.root / "extracted.json", self.original)
        self.assertEqual(result.returncode, 0, result.stderr)

    def run_cli(self, script, *args):
        return subprocess.run([sys.executable, str(self.root / script), *map(str,args)],
                              cwd=self.root, text=True, capture_output=True, timeout=30)

    def validate(self, path, expected):
        sha = hashlib.sha256(path.read_bytes()).hexdigest()
        result = self.run_cli("LedgerValidator.py", path, "--explain-preview")
        self.assertEqual(result.returncode == 0, expected, result.stdout + result.stderr)
        if expected:
            self.assertEqual(json.loads(result.stdout)["eligible_trade_rows"], 2)
        self.assertEqual(hashlib.sha256(path.read_bytes()).hexdigest(), sha)

    def variant(self, name, edit):
        out = self.root / (name + ".xlsx")
        with ZipFile(self.original) as source, ZipFile(out, "w") as target:
            for item in source.infolist():
                payload = source.read(item.filename)
                if item.filename == SHEET:
                    element = ET.fromstring(payload)
                    edit(element, element.find(NS+"sheetData"))
                    payload = ET.tostring(element, encoding="utf-8")
                target.writestr(item, payload)
        return out

    def test_normal(self):
        self.validate(self.original, True)

    def test_implicit_coordinates(self):
        def edit(_, data):
            for row in data:
                row.attrib.pop("r", None)
                for cell in row:
                    cell.attrib.pop("r", None)
        self.validate(self.variant("implicit", edit), True)

    def test_duplicate_cell_coordinate(self):
        def edit(_, data):
            row = data[1]
            cell = copy.deepcopy(row[-1])
            row.append(cell)
            cell.find(".//"+NS+"t").text = "different fact"
        self.validate(self.variant("duplicate-cell", edit), False)

    def test_duplicate_row_coordinate(self):
        def edit(_, data):
            data.insert(2, copy.deepcopy(data[1]))
        self.validate(self.variant("duplicate-row", edit), False)

    def test_backwards_row_coordinate(self):
        def edit(_, data):
            middle = data[1]
            data.remove(middle)
            data.append(middle)
        self.validate(self.variant("backwards-row", edit), False)

    def test_cell_ref_in_wrong_physical_row(self):
        def edit(_, data):
            cell = data[1][-1]
            cell.set("r", cell.get("r")[:-1]+"3")
        self.validate(self.variant("wrong-row", edit), False)

    def test_descending_unique_coordinate(self):
        def edit(_, data):
            row = data[1]
            last = row[-1]
            row.remove(last)
            row.insert(len(row)-1, last)
        self.validate(self.variant("descending", edit), False)

    def test_sparse_optional_cell(self):
        def edit(_, data):
            for row in list(data)[1:]:
                # Every explicit nonempty field stays bound to its coordinate.
                row.remove(row[-1])
        self.validate(self.variant("sparse", edit), True)

    def test_duplicate_implicit_cell_coordinate(self):
        def edit(_, data):
            row = data[1]
            clone = copy.deepcopy(row[1])
            clone.attrib.pop("r", None)
            row.insert(1, clone)
        self.validate(self.variant("implicit-duplicate", edit), False)


if __name__ == "__main__":
    unittest.main()
