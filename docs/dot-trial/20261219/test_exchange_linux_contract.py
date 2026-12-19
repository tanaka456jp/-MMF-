"""Linux synthetic contract tests for the MMF exchange Python tools, not the C# application."""
import copy
import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook, load_workbook

SOURCE = Path(__file__).resolve().parents[3] / "desktop/Mmf.Core/Exchange"
TOOLS = ("LedgerGenerator.py", "LedgerValidator.py", "LedgerSchema_v1.json")

class ExchangeContract(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.addClassCleanup(cls.tmp.cleanup)
        cls.root = Path(cls.tmp.name)
        for name in TOOLS:
            shutil.copyfile(SOURCE / name, cls.root / name)
        cls.schema = json.loads((cls.root / TOOLS[2]).read_text())
        src = b"synthetic-only\n"
        (cls.root / "sources").mkdir()
        (cls.root / "sources/0001.csv").write_bytes(src)
        (cls.root / "request.json").write_text(json.dumps({"schema_id":cls.schema["schema_id"],"schema_version":cls.schema["version"],
            "request_id":"12345678-1234-4abc-8123-123456789abc","sources":[
            {"archive_path":"sources/0001.csv","bytes":len(src),"sha256":hashlib.sha256(src).hexdigest().upper()}
        ]}))
        w = Workbook()
        w.remove(w.active)
        for name, heads in cls.schema["sheets"].items():
            w.create_sheet(name).append(heads)
        for key, value in (("schema_id",cls.schema["schema_id"]),("schema_version",cls.schema["version"]),("request_id","12345678-1234-4abc-8123-123456789abc")):
            w["_MMF_SCHEMA"].append([key,value])
        w.save(cls.root / "LedgerTemplate_v1.xlsx")
        w.close()

    def setUp(self):
        self.data = {"request_id":"12345678-1234-4abc-8123-123456789abc","transactions":[dict(zip(self.schema["sheets"]["_MMF_TRANSACTIONS"],[
            "t1","s1","Synthetic","MMF","GENERAL","2025-01-06","","BUY","USD","100","100","","0","0","sources/0001.csv","1","1",""
        ],strict=True))],"balances":[],"issues":[]}

    def invoke(self, name, raw=None):
        p = self.root / (name + ".json")
        output = self.root / (name + ".xlsx")
        p.write_text(json.dumps(self.data) if raw is None else raw, encoding="utf-8")
        res = subprocess.run([sys.executable,str(self.root / TOOLS[0]),str(p),str(output)],capture_output=True,text=True)
        return res, output

    def reject(self, name, message):
        result, output = self.invoke(name)
        self.assertNotEqual(result.returncode,0)
        self.assertIn(message,result.stderr)
        self.assertFalse(output.exists())

    def test_synthetic_format_roundtrip_is_not_tax_acceptance(self):
        result, output = self.invoke("valid")
        self.assertEqual(result.returncode,0,result.stderr)
        self.assertTrue(output.exists())
        self.assertIn("NOT_TAX_VERIFIED",result.stdout)
        verify = subprocess.run([sys.executable,str(self.root / TOOLS[1]),str(output)],capture_output=True,text=True)
        self.assertEqual(verify.returncode,0,verify.stderr)
        self.assertIn("NOT_TAX_VERIFIED",verify.stdout)


    def write_dimensionless_workbook(self, filename, *, add_column=False, trade_count=1):
        path = self.root / filename
        book = Workbook(write_only=True)
        for sheet, heads in self.schema["sheets"].items():
            ws = book.create_sheet(sheet)
            ws.append(heads)
            if sheet == "_MMF_SCHEMA":
                for key, value in (("schema_id",self.schema["schema_id"]),
                                   ("schema_version",self.schema["version"]),
                                   ("request_id",self.data["request_id"])):
                    ws.append([key,value])
            if sheet == "_MMF_TRANSACTIONS":
                for i in range(trade_count):
                    trade = self.data["transactions"][0] | {"trade_id": "synthetic-" + str(i+1), "source_row": str(i+1)}
                    ws.append([trade[head] for head in heads] + (["extra field"] if add_column else []))
        book.save(path)
        book.close()
        return path

    def test_dimensionless_stream_ledger_can_be_verified_without_imputing_data(self):
        path = self.write_dimensionless_workbook("external_stream.xlsx")
        stream = load_workbook(path,read_only=True)
        try:
            self.assertIsNone(stream["_MMF_TRANSACTIONS"].max_row)
            self.assertIsNone(stream["_MMF_TRANSACTIONS"].max_column)
        finally:
            stream.close()
        result = subprocess.run([sys.executable,str(self.root / TOOLS[1]),str(path)],capture_output=True,text=True)
        self.assertEqual(result.returncode,0,result.stderr)
        self.assertIn("transactions= 1",result.stdout)
        self.assertIn("NOT_TAX_VERIFIED",result.stdout)

    def test_dimensionless_stream_still_rejects_extra_fields(self):
        path = self.write_dimensionless_workbook("external_stream_wide.xlsx",add_column=True)
        result = subprocess.run([sys.executable,str(self.root / TOOLS[1]),str(path)],capture_output=True,text=True)
        self.assertNotEqual(result.returncode,0)
        self.assertIn("rows outside ledger bounds _MMF_TRANSACTIONS",result.stderr)
        self.assertNotIn("FORMAT_PASS",result.stdout)

    def test_dimensionless_stream_honors_row_cap(self):
        path = self.write_dimensionless_workbook("external_stream_bounded.xlsx",trade_count=4)
        command = ("import sys; from pathlib import Path; import LedgerValidator as validator; "
                   "validator.MAX_LEDGER_ROWS_WITH_HEADER=4; validator.read_workbook(Path(sys.argv[1]))")
        result = subprocess.run([sys.executable,"-c",command,str(path)],cwd=self.root,capture_output=True,text=True)
        self.assertNotEqual(result.returncode,0)
        self.assertIn("rows outside ledger bounds _MMF_TRANSACTIONS",result.stderr)

    def test_readback_retains_all_visible_rows_and_pads_optional_fields(self):
        trade = {**self.data["transactions"][0], "trade_id":"synthetic-second", "source_row":"2"}
        output = self.root / "ordinary_sparse_delivery.xlsx"
        w = load_workbook(self.root / "LedgerTemplate_v1.xlsx")
        ws = w["_MMF_TRANSACTIONS"]
        heads = self.schema["sheets"]["_MMF_TRANSACTIONS"]
        for row_index, values in ((4, self.data["transactions"][0]), (8, trade)):
            for i, head in enumerate(heads, 1):
                if values[head]:
                    ws.cell(row_index, i, values[head])
        w.save(output)
        w.close()
        verify = subprocess.run(
            [sys.executable, str(self.root / TOOLS[1]), str(output), "--explain-preview"],
            capture_output=True, text=True,
        )
        self.assertEqual(verify.returncode, 0, verify.stderr)
        result = json.loads(verify.stdout)
        self.assertEqual(result["eligible_trade_rows"], 2)
        self.assertEqual(result["tax"], "NOT_VERIFIED")

    def test_sheet_reader_requires_consistent_stream_dimensions(self):
        # Use a mock reader interface, not a modified XLSX document.
        probe = """
from types import SimpleNamespace
from LedgerValidator import _read_ledger_sheet
from unittest.mock import Mock
def cell(value):
    return SimpleNamespace(value=value, data_type="s")
header = [cell("field")]
for label, records in (
    ("row count", [header, [cell("first")], [cell("second")]]),
    ("column count", [header, [cell("first"), cell("second")]]),
):
    sheet = Mock(max_row=2, max_column=1)
    sheet.iter_rows.return_value = (row for row in records)
    try:
        _read_ledger_sheet(sheet, "_MMF_TEST", ["field"])
    except ValueError as error:
        assert str(error) == "rows outside declared dimensions _MMF_TEST", label
    else:
        raise AssertionError(label + " not rejected")
    sheet.reset_dimensions.assert_called_once_with()
"""
        result = subprocess.run([sys.executable, "-c", probe], cwd=self.root,
                                capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)

    def test_non_xml_literal_is_rejected_during_data_validation(self):
        for c in ("\x00", "\x0b", "\ufffe", "\uffff"):
            with self.subTest(character=repr(c)):
                self.data["transactions"][0]["note"] = "synthetic" + c + "marker"
                result, output = self.invoke("non_xml_literal")
                self.assertNotEqual(result.returncode, 0)
                self.assertIn("literal trimmed text required", result.stderr)
                self.assertNotIn("synthetic", result.stderr)
                self.assertFalse(output.exists())

    def test_multiline_literal_and_internal_tab_roundtrip(self):
        self.data["transactions"][0]["note"] = "synthetic\nline\tmarker"
        result, output = self.invoke("allowed_xml_whitespace")
        self.assertEqual(result.returncode, 0, result.stderr)
        workbook = load_workbook(output)
        try:
            self.assertEqual(workbook["_MMF_TRANSACTIONS"].cell(
                                 2, self.schema["sheets"]["_MMF_TRANSACTIONS"].index("note") + 1
                             ).value,
                             self.data["transactions"][0]["note"])
        finally:
            workbook.close()

    def test_format_only_template_row_is_not_used_as_append_cursor(self):
        def style_late_row(workbook):
            from openpyxl.styles import Font
            workbook["_MMF_TRANSACTIONS"]["A25"].font = Font(bold=True)
        self.change_template(style_late_row)
        result, output = self.invoke("format_only_template_tail")
        self.assertEqual(result.returncode, 0, result.stderr)
        workbook = load_workbook(output)
        try:
            self.assertEqual(workbook["_MMF_TRANSACTIONS"]["A2"].value, "t1")
            self.assertIsNone(workbook["_MMF_TRANSACTIONS"]["A26"].value)
        finally:
            workbook.close()

    def change_template(self, change):
        template = self.root / "LedgerTemplate_v1.xlsx"
        self.addCleanup(template.write_bytes, template.read_bytes())
        with_template = load_workbook(template)
        try:
            change(with_template)
            with_template.save(template)
        finally:
            with_template.close()

    def test_missing_template_sheet_gets_explicit_diagnostic(self):
        self.change_template(lambda w: w.remove(w["_MMF_BALANCES"]))
        self.reject("template_missing_balance", "template: reserved sheet mismatch")

    def test_swapped_template_columns_fail_before_serializing(self):
        def swap(w):
            ws = w["_MMF_TRANSACTIONS"]
            ws["A1"], ws["B1"] = ws["B1"].value, ws["A1"].value
        self.change_template(swap)
        self.reject("template_swapped_columns", "template: header mismatch _MMF_TRANSACTIONS")

    def test_prefilled_template_rejected_at_input_boundary(self):
        def populate(w):
            w["_MMF_TRANSACTIONS"]["A3"] = "stale fixture marker"
        self.change_template(populate)
        self.reject("template_prefilled_trade", "template: nonempty _MMF_TRANSACTIONS")

    def test_ordinary_sheet_and_reserved_tabs_can_be_reordered(self):
        def reorder(w):
            ordinary = w.create_sheet("Review", 0)
            ordinary["A1"] = "synthetic review only"
            w.move_sheet("_MMF_ISSUES", -2)
        self.change_template(reorder)
        result, output = self.invoke("template_reordered")
        self.assertEqual(result.returncode, 0, result.stderr)
        w = load_workbook(output, read_only=True)
        try:
            self.assertEqual(w.sheetnames[0], "Review")
            self.assertEqual(w["Review"]["A1"].value, "synthetic review only")
        finally:
            w.close()

    def test_generator_rejects_non_standard_json_before_shape_check(self):
        raw = json.dumps(self.data).replace('"quantity": "100"', '"quantity": NaN')
        self.assertNotEqual(raw, json.dumps(self.data))
        result, output = self.invoke("extracted_nan", raw)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("invalid extracted JSON number", result.stderr)
        self.assertFalse(output.exists())

    def test_invalid_template_does_not_leave_named_delivery(self):
        template = self.root / "LedgerTemplate_v1.xlsx"
        self.addCleanup(template.write_bytes, template.read_bytes())
        workbook = load_workbook(template)
        try:
            workbook["_MMF_SCHEMA"]["B4"] = "unexpected-template-request"
            workbook.save(template)
        finally:
            workbook.close()
        self.reject("invalid_template","metadata mismatch")

    def test_valid_stale_template_issue_is_not_published(self):
        template = self.root / "LedgerTemplate_v1.xlsx"
        self.addCleanup(template.write_bytes, template.read_bytes())
        workbook = load_workbook(template)
        try:
            issue = {
                "source_file": "sources/0001.csv", "source_page": "1",
                "source_row": "2", "description": "issue from an earlier draft",
            }
            workbook["_MMF_ISSUES"].append([
                issue[key] for key in self.schema["sheets"]["_MMF_ISSUES"]
            ])
            workbook.save(template)
        finally:
            workbook.close()
        self.reject("stale_template_issue", "template: nonempty _MMF_ISSUES")

    def test_formula_shaped_note_roundtrips_as_literal_text(self):
        note = "=1+1"
        self.data["transactions"][0]["note"] = note
        result, output = self.invoke("literal_note")
        self.assertEqual(result.returncode, 0, result.stderr)
        workbook = load_workbook(output, read_only=True, data_only=False)
        try:
            ws = workbook["_MMF_TRANSACTIONS"]
            cell = ws.cell(2, self.schema["sheets"]["_MMF_TRANSACTIONS"].index("note") + 1)
            self.assertEqual((cell.value, cell.data_type), (note, "s"))
        finally:
            workbook.close()


    def check_external_delivery(self, name, edit):
        result, output = self.invoke(name)
        self.assertEqual(result.returncode, 0, result.stderr)
        book = load_workbook(output)
        try:
            edit(book)
            book.save(output)
        finally:
            book.close()
        return subprocess.run([sys.executable, str(self.root / TOOLS[1]), str(output)],
                              capture_output=True, text=True)

    def test_external_excel_error_not_accepted_as_literal_text(self):
        def change(book):
            sheet = book["_MMF_TRANSACTIONS"]
            col = self.schema["sheets"]["_MMF_TRANSACTIONS"].index("note") + 1
            cell = sheet.cell(2, col)
            cell.value = "#N/A"
            self.assertEqual(cell.data_type, "e")
        result = self.check_external_delivery("excel_error_cell", change)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("literal text required", result.stderr)
        self.assertNotIn("FORMAT_PASS", result.stdout)

    def test_error_looking_string_is_not_an_excel_error(self):
        self.data["transactions"][0]["note"] = "#N/A"
        result, output = self.invoke("excel_error_text")
        self.assertEqual(result.returncode, 0, result.stderr)
        book = load_workbook(output, read_only=True)
        try:
            col = self.schema["sheets"]["_MMF_TRANSACTIONS"].index("note") + 1
            cell = book["_MMF_TRANSACTIONS"].cell(2, col)
            self.assertEqual((cell.value, cell.data_type), ("#N/A", "s"))
        finally:
            book.close()

    def test_empty_reserved_sheet_gets_explicit_dimension_diagnostic(self):
        def change(book):
            sheet = book["_MMF_BALANCES"]
            sheet.delete_rows(1)
        result = self.check_external_delivery("empty_reserved_delivery", change)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("invalid dimensions _MMF_BALANCES", result.stderr)
        self.assertNotIn("FORMAT_PASS", result.stdout)

    def test_failed_write_does_not_leave_partial_named_delivery(self):
        path = self.root / "write_fault_input.json"
        output = self.root / "write_fault_final.xlsx"
        path.write_text(json.dumps(self.data))
        script = """
from pathlib import Path
from unittest.mock import patch
import runpy
import sys

generator, payload, target = sys.argv[1:]
sys.argv = [generator, payload, target]
original = Path.open

class BrokenOutput:
    def __init__(self, file):
        self.file = file
    def __enter__(self):
        self.file.__enter__()
        return self
    def __exit__(self, *args):
        return self.file.__exit__(*args)
    def __getattr__(self, name):
        return getattr(self.file, name)
    def write(self, data):
        self.file.write(data[:8])
        raise OSError("synthetic output write fault")

def fault(path, *args, **kwargs):
    result = original(path, *args, **kwargs)
    if args and args[0] == "xb" and path.suffix == ".xlsx":
        return BrokenOutput(result)
    return result

try:
    with patch.object(Path, "open", fault):
        runpy.run_path(generator, run_name="__main__")
except OSError as error:
    if "synthetic output write fault" not in str(error):
        raise
    print("WRITE_FAULT")
"""
        run = subprocess.run([sys.executable, "-c", script, str(self.root / TOOLS[0]),
                              str(path), str(output)], cwd=self.root, capture_output=True, text=True)
        self.assertEqual(run.returncode, 0, run.stderr)
        self.assertIn("WRITE_FAULT", run.stdout)
        self.assertNotIn("FORMAT_PASS", run.stdout)
        self.assertFalse(output.exists())
        self.assertFalse(list(self.root.glob(".mmf-ledger-*")))

    def test_destination_created_during_validation_is_preserved(self):
        path = self.root / "publish_race_input.json"
        output = self.root / "publish_race_final.xlsx"
        path.write_text(json.dumps(self.data))
        script = """
from pathlib import Path
from unittest.mock import patch
import runpy
import sys
import LedgerValidator

generator, payload, target = sys.argv[1:]
sys.argv = [generator, payload, target]
original = LedgerValidator.read_workbook
def race(path):
    valid = original(path)
    Path(target).write_bytes(b"synthetic competing result")
    return valid

try:
    with patch.object(LedgerValidator, "read_workbook", race):
        runpy.run_path(generator, run_name="__main__")
except FileExistsError:
    print("COLLISION_HELD")
"""
        run = subprocess.run([sys.executable, "-c", script, str(self.root / TOOLS[0]),
                              str(path), str(output)], cwd=self.root, capture_output=True, text=True)
        self.assertEqual(run.returncode, 0, run.stderr)
        self.assertIn("COLLISION_HELD", run.stdout)
        self.assertNotIn("FORMAT_PASS", run.stdout)
        self.assertEqual(output.read_bytes(), b"synthetic competing result")
        self.assertFalse(list(self.root.glob(".mmf-ledger-*")))

    def test_two_processes_reach_publication_and_only_one_can_create_delivery(self):
        output = self.root / "competing_final.xlsx"
        script = """
from pathlib import Path
from unittest.mock import patch
import os
import runpy
import sys
orig = os.link
generator, payload, target = sys.argv[1:]
sys.argv = [generator, payload, target]
def at_publication(src, dst):
    print("LINK_READY", flush=True)
    if input() != "continue":
        raise RuntimeError("test controller did not authorize the two synthetic writes")
    return orig(src, dst)
try:
    with patch.object(os, "link", at_publication):
        runpy.run_path(generator, run_name="__main__")
except FileExistsError:
    print("COLLISION_HELD")
"""
        control = """
import subprocess
import sys
_, script, root, generator, target, input1, input2 = sys.argv
jobs=[subprocess.Popen([sys.executable,"-c",script,generator,p,target],
         cwd=root, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
         text=True) for p in (input1, input2)]
try:
    for j in jobs:
        assert j.stdout.readline().strip() == "LINK_READY"
    for j in jobs:
        j.stdin.write("continue\\n")
        j.stdin.flush()
    observed=[]
    for j in jobs:
        out, err=j.communicate(timeout=5)
        assert j.returncode == 0, err
        observed.append(out.strip())
    assert sorted(observed) == ["COLLISION_HELD", "FORMAT_PASS; NOT_TAX_VERIFIED"], observed
finally:
    for j in jobs:
        if j.poll() is None:
            j.kill()
        j.communicate()
"""
        paths = []
        for index in range(2):
            data = copy.deepcopy(self.data)
            data["transactions"][0]["note"] = f"writer-{index}"
            path = self.root / f"writer-{index}.json"
            path.write_text(json.dumps(data))
            paths.append(path)
        run = subprocess.run([sys.executable, "-c", control, script, str(self.root),
                              str(self.root / TOOLS[0]), str(output), *map(str, paths)],
                             capture_output=True, text=True, timeout=12)
        self.assertEqual(run.returncode, 0, run.stderr)
        checked = subprocess.run([sys.executable, str(self.root / TOOLS[1]), str(output)],
                                 capture_output=True, text=True)
        self.assertEqual(checked.returncode, 0, checked.stderr)
        workbook = load_workbook(output)
        try:
            index = self.schema["sheets"]["_MMF_TRANSACTIONS"].index("note") + 1
            self.assertIn(workbook["_MMF_TRANSACTIONS"].cell(2, index).value, ("writer-0", "writer-1"))
        finally:
            workbook.close()
        self.assertFalse(list(self.root.glob(".mmf-ledger-*")))

    def test_unsupported_atomic_publication_does_not_copy_partial_output(self):
        path = self.root / "no_links_input.json"
        output = self.root / "no_links_final.xlsx"
        path.write_text(json.dumps(self.data))
        script = """
import errno
import runpy
import sys
from unittest.mock import patch

generator, payload, target = sys.argv[1:]
sys.argv = [generator, payload, target]
try:
    with patch("os.link", side_effect=OSError(errno.ENOTSUP, "synthetic unsupported link")):
        runpy.run_path(generator, run_name="__main__")
except OSError as error:
    if error.errno != errno.ENOTSUP:
        raise
    print("PUBLICATION_HELD")
"""
        run = subprocess.run([sys.executable, "-c", script, str(self.root / TOOLS[0]),
                              str(path), str(output)], cwd=self.root, capture_output=True, text=True)
        self.assertEqual(run.returncode, 0, run.stderr)
        self.assertIn("PUBLICATION_HELD", run.stdout)
        self.assertNotIn("FORMAT_PASS", run.stdout)
        self.assertFalse(output.exists())
        self.assertFalse(list(self.root.glob(".mmf-ledger-*")))

    def test_existing_delivery_is_never_overwritten(self):
        output = self.root / "existing.xlsx"
        existing = b"existing draft"
        output.write_bytes(existing)
        result, _ = self.invoke("existing")
        self.assertNotEqual(result.returncode,0)
        self.assertEqual(output.read_bytes(),existing)

    def test_request_id_mismatch(self):
        self.data["request_id"] = "wrong"
        self.reject("wrong_id","request id mismatch")

    def test_duplicate_request_id_rejected_even_when_last_value_matches(self):
        raw = json.dumps(self.data).replace("{", '{"request_id":"different-id",', 1)
        result, output = self.invoke("duplicate_root", raw)
        self.assertNotEqual(result.returncode,0)
        self.assertIn("duplicate extracted JSON key",result.stderr)
        self.assertFalse(output.exists())

    def test_duplicate_amount_rejected_before_delivery(self):
        raw = json.dumps(self.data).replace('"yen_amount": ""', '"yen_amount": "999", "yen_amount": ""', 1)
        self.assertNotEqual(raw,json.dumps(self.data))
        result, output = self.invoke("duplicate_amount", raw)
        self.assertNotEqual(result.returncode,0)
        self.assertIn("duplicate extracted JSON key",result.stderr)
        self.assertFalse(output.exists())

    def test_duplicate_trade(self):
        self.data["transactions"].append(copy.deepcopy(self.data["transactions"][0]))
        self.reject("duplicate","duplicate trade id/source")

    def test_second_trade_invalid_calendar_date_names_row_not_value(self):
        invalid = dict(self.data["transactions"][0], trade_id="t2", source_row="2",
                       settlement_date="2025-02-30")
        self.data["transactions"].append(invalid)
        result, output = self.invoke("second_trade_bad_calendar")
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("invalid ISO date: transactions[2].settlement_date", result.stderr)
        self.assertNotIn("2025-02-30", result.stderr)
        self.assertFalse(output.exists())

    def test_excel_readback_locates_invalid_date_without_printing_cell(self):
        generated, output = self.invoke("readback_bad_date_fixture")
        self.assertEqual(generated.returncode, 0, generated.stderr)
        w = load_workbook(output)
        try:
            column = self.schema["sheets"]["_MMF_TRANSACTIONS"].index("trade_date") + 1
            w["_MMF_TRANSACTIONS"].cell(2, column, value="2025-02-30")
            w.save(output)
        finally:
            w.close()
        result = subprocess.run([sys.executable, str(self.root / TOOLS[1]), str(output)],
                                capture_output=True, text=True)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("invalid ISO date: transactions[1].trade_date", result.stderr)
        self.assertNotIn("2025-02-30", result.stderr)
        self.assertNotIn("PASS", result.stdout)

    def test_invalid_balance_quantity_names_column_not_value(self):
        balance = dict.fromkeys(self.schema["sheets"]["_MMF_BALANCES"], "")
        balance.update(security_id="s1", as_of="2025-02-01", account_type="ALL",
                       closing_quantity="PRIVATE-MARKER", source_file="sources/0001.csv",
                       source_page="A", source_row="9")
        self.data["balances"].append(balance)
        result, output = self.invoke("balance_bad_decimal")
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("invalid decimal: balances[1].closing_quantity", result.stderr)
        self.assertNotIn("PRIVATE-MARKER", result.stderr)
        self.assertFalse(output.exists())

    def test_missing_issue_location_names_field_not_values(self):
        issue = dict.fromkeys(self.schema["sheets"]["_MMF_ISSUES"], "")
        issue.update(description="PRIVATE-MARKER", source_file="sources/0001.csv", source_page="A")
        self.data["issues"].append(issue)
        result, output = self.invoke("issue_bad_location")
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("invalid source location: issues[1].source_row", result.stderr)
        self.assertNotIn("PRIVATE-MARKER", result.stderr)
        self.assertFalse(output.exists())

    def test_wrong_row_shape_does_not_echo_extra_key(self):
        self.data["transactions"][0]["PRIVATE-MARKER"] = "noise"
        result, output = self.invoke("extra_untrusted_key")
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("invalid row keys: transactions[1]", result.stderr)
        self.assertNotIn("PRIVATE-MARKER", result.stderr)
        self.assertFalse(output.exists())

    def test_invalid_literal_names_schema_field_not_value(self):
        self.data["transactions"][0]["note"] = "PRIVATE-MARKER "
        result, output = self.invoke("bad_note_location")
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("literal trimmed text required: transactions[1].note", result.stderr)
        self.assertNotIn("PRIVATE-MARKER", result.stderr)
        self.assertFalse(output.exists())

    def test_incorrect_date_syntax(self):
        self.data["transactions"][0]["trade_date"] = "2025/01/06"
        self.reject("date","invalid ISO date")

    def register_second_synthetic_source(self):
        request_path = self.root / "request.json"
        original = request_path.read_bytes()
        self.addCleanup(request_path.write_bytes, original)
        request = json.loads(original)
        payload = b"second-standalone-synthetic-source\n"
        archive_path = "sources/0002.csv"
        source_path = self.root / archive_path
        self.addCleanup(source_path.unlink, missing_ok=True)
        source_path.write_bytes(payload)
        request["sources"].append({
            "archive_path": archive_path,
            "bytes": len(payload),
            "sha256": hashlib.sha256(payload).hexdigest().upper(),
        })
        request_path.write_text(json.dumps(request), encoding="utf-8")
        return archive_path

    def test_missing_second_source_is_not_silently_omitted(self):
        self.register_second_synthetic_source()
        self.reject("missing_second_source", "missing source coverage")

    def test_second_source_can_be_explicitly_unresolved_without_assuming_amounts(self):
        second = self.register_second_synthetic_source()
        self.data["issues"].append({
            "source_file": second, "source_page": "sheet1",
            "source_row": "3", "description": "synthetic source needs review",
        })
        result, output = self.invoke("unresolved_second_source")
        self.assertEqual(result.returncode, 0, result.stderr)
        w = load_workbook(output, read_only=True)
        try:
            self.assertEqual(w["_MMF_ISSUES"].max_row, 2)
            self.assertEqual(w["_MMF_TRANSACTIONS"].max_row, 2)
            self.assertIn(second, next(w["_MMF_ISSUES"].iter_rows(min_row=2, values_only=True)))
        finally:
            w.close()
        result = subprocess.run(
            [sys.executable, str(self.root / TOOLS[1]), str(output)],
            capture_output=True, text=True, timeout=20,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("unresolved= 1", result.stdout)
        self.assertIn("NOT_TAX_VERIFIED", result.stdout)

    def add_template_sheet(self, name):
        template = self.root / "LedgerTemplate_v1.xlsx"
        self.addCleanup(template.write_bytes, template.read_bytes())
        book = load_workbook(template)
        try:
            book.create_sheet(name)["A1"] = "synthetic note"
            book.save(template)
        finally:
            book.close()

    def test_mixed_case_reserved_sheet_is_rejected_before_delivery(self):
        self.add_template_sheet("_MmF_OTHER")
        self.reject("mixed_reserved", "reserved sheet mismatch")

    def test_ordinary_review_sheet_remains_allowed(self):
        self.add_template_sheet("Notes")
        result, output = self.invoke("notes")
        self.assertEqual(result.returncode, 0, result.stderr)
        book = load_workbook(output, read_only=True)
        try:
            self.assertEqual(book["Notes"]["A1"].value, "synthetic note")
        finally:
            book.close()

    def set_synthetic_source(self, payload):
        source = self.root / "sources/0001.csv"
        manifest = self.root / "request.json"
        for path in (source, manifest):
            self.addCleanup(path.write_bytes, path.read_bytes())
        source.write_bytes(payload)
        data = json.loads(manifest.read_text())
        data["sources"][0].update(bytes=len(payload), sha256=hashlib.sha256(payload).hexdigest().upper())
        manifest.write_text(json.dumps(data))
        return source

    def test_source_digest_spans_chunks_and_catches_same_size_change(self):
        payload = b"x" * (1024 * 1024 + 17)
        source = self.set_synthetic_source(payload)
        result, _ = self.invoke("chunks_valid")
        self.assertEqual(result.returncode, 0, result.stderr)
        source.write_bytes(payload[:-1] + b"y")
        self.reject("chunks_tampered", "source hash mismatch")

    def test_unlisted_source_blocks_delivery_even_when_listed_source_is_correct(self):
        extra = self.root / "sources/0999.csv"
        extra.write_bytes(b"unlisted synthetic source")
        self.addCleanup(extra.unlink)
        self.reject("unlisted_source", "source inventory does not match request manifest")

    def test_unlisted_nested_source_directory_blocks_delivery(self):
        extra = self.root / "sources/external-review"
        extra.mkdir()
        self.addCleanup(extra.rmdir)
        self.reject("unexpected_source_folder", "source inventory does not match request manifest")

    def test_oversized_request_manifest_is_not_loaded(self):
        manifest = self.root / "request.json"
        original = manifest.read_bytes()
        self.addCleanup(manifest.write_bytes, original)
        manifest.write_bytes(original + b" " * (2_000_001 - len(original)))
        self.reject("oversized_manifest", "request manifest size invalid")

    def test_source_size_from_manifest_is_still_checked(self):
        source = self.set_synthetic_source(b"synthetic expected")
        source.write_bytes(b"synthetic expected\n")
        self.reject("chunks_size", "source hash mismatch")

    def add_balance_from_second_source(self):
        name = self.register_second_synthetic_source()
        balance = dict(zip(self.schema["sheets"]["_MMF_BALANCES"], [
            "s1", "2025-12-31", "ALL", "100", "0", "100", "0", name, "1", "1"
        ], strict=True))
        self.data["balances"].append(balance)
        return balance

    def test_balance_counts_as_second_source_without_adding_trade(self):
        self.add_balance_from_second_source()
        result, output = self.invoke("second_source_balance")
        self.assertEqual(result.returncode, 0, result.stderr)
        book = load_workbook(output, read_only=True)
        try:
            self.assertEqual(book["_MMF_BALANCES"].max_row, 2)
            self.assertEqual(book["_MMF_TRANSACTIONS"].max_row, 2)
        finally:
            book.close()

    def test_same_balance_identity_is_rejected_across_sources(self):
        second = self.add_balance_from_second_source()
        self.data["balances"].append(dict(second, source_file="sources/0001.csv", source_row="2"))
        self.reject("duplicate_balance_across_sources", "duplicate balance")

    def edit_request(self, transform):
        path = self.root / "request.json"
        original = path.read_bytes()
        self.addCleanup(path.write_bytes, original)
        manifest = json.loads(original)
        transform(manifest)
        path.write_text(json.dumps(manifest), encoding="utf-8")

    def test_wrong_manifest_schema_cannot_produce_format_pass(self):
        self.edit_request(lambda manifest: manifest.update(schema_version="2.0"))
        self.reject("wrong_manifest_schema", "request manifest does not match ledger format")

    def test_non_guid_manifest_id_does_not_pass_even_if_extraction_matches(self):
        self.edit_request(lambda manifest: manifest.update(request_id="synthetic-invalid-id"))
        self.data["request_id"] = "synthetic-invalid-id"
        template = self.root / "LedgerTemplate_v1.xlsx"
        self.addCleanup(template.write_bytes, template.read_bytes())
        book = load_workbook(template)
        try:
            book["_MMF_SCHEMA"]["B4"] = "synthetic-invalid-id"
            book.save(template)
        finally:
            book.close()
        self.reject("non_guid_manifest_id", "request manifest does not match ledger format")

    def test_duplicate_manifest_entry_is_not_collapsed_to_one_source(self):
        def duplicate(manifest):
            manifest["sources"].append(dict(manifest["sources"][0]))
        self.edit_request(duplicate)
        self.reject("duplicate_manifest_source", "source manifest entry does not match ledger format")

    def test_float_declared_source_size_does_not_count_as_csharp_integer(self):
        self.edit_request(lambda manifest: manifest["sources"][0].update(
            bytes=float(manifest["sources"][0]["bytes"])))
        self.reject("float_manifest_bytes", "source manifest entry does not match ledger format")

    def test_manifest_total_limit_checked_before_opening_any_source(self):
        def oversized(manifest):
            template = manifest["sources"][0]
            manifest["sources"] = [dict(template, archive_path=f"sources/{i:04d}.csv",
                                        bytes=100_000_000) for i in (1, 2, 3)]
        self.edit_request(oversized)
        self.reject("oversized_manifest_total", "source manifest exceeds total size limit")

    def test_manifest_duplicate_provenance_cannot_create_a_delivery(self):
        manifest = self.root / "request.json"
        original = manifest.read_bytes()
        self.addCleanup(manifest.write_bytes, original)
        text = original.decode("utf-8")
        for index, raw in enumerate((
            '{"request_id":"ffffffff-ffff-4fff-8fff-ffffffffffff",' + text[1:],
            text.replace('"archive_path":', '"archive_path":"sources/0002.csv","archive_path":', 1),
            text.replace('"sha256":', '"sha256":"unknown","sha256":', 1),
        )):
            with self.subTest(index=index):
                manifest.write_text(raw, encoding="utf-8")
                self.reject(f"ambiguous_manifest_{index}", "duplicate request manifest key")
                self.assertEqual(manifest.read_text(encoding="utf-8"), raw)

    def test_manifest_non_standard_json_numbers_are_not_accepted(self):
        manifest = self.root / "request.json"
        original = manifest.read_bytes()
        self.addCleanup(manifest.write_bytes, original)
        for index, constant in enumerate(("NaN", "Infinity", "-Infinity")):
            with self.subTest(constant=constant):
                raw = '{"future_field":' + constant + ',' + original.decode("utf-8")[1:]
                manifest.write_text(raw, encoding="utf-8")
                self.reject(f"non_finite_manifest_{index}", "non-finite request manifest number")

    def test_dotnet_utf16_limit_is_checked_before_generation(self):
        self.data["transactions"][0]["note"] = "日本語" + "😀" * 1999
        self.reject("too_long_for_dotnet", "literal trimmed text required")

    def test_dotnet_utf16_exact_limit_roundtrips(self):
        note = "日本" + "😀" * 1999
        self.data["transactions"][0]["note"] = note
        result, output = self.invoke("dotnet_exact_length")
        self.assertEqual(result.returncode, 0, result.stderr)
        with output.open("rb") as f:
            w = load_workbook(f, read_only=True)
            try:
                self.assertEqual(w["_MMF_TRANSACTIONS"]["R2"].value, note)
            finally:
                w.close()

    def test_non_object_extraction_has_a_clear_diagnostic(self):
        for index, raw in enumerate(("null", "[]", "42", '"example"')):
            with self.subTest(raw=raw):
                result, output = self.invoke(f"not_object_{index}", raw)
                self.assertNotEqual(result.returncode, 0)
                self.assertIn("expected extracted JSON object", result.stderr)
                self.assertFalse(output.exists())

    def test_field_level_preview_separates_review_rows_without_running_csharp(self):
        source = self.data["transactions"][0]
        cases = [
            {},
            {"fee_foreign": ""},
            {"account_type": "NISA"},
            {"transaction_type": "TRANSFER_IN"},
            {"yen_amount": "0"},
            {"fee_foreign": "0.00", "fee_yen": "0.000"},
        ]
        self.data["transactions"] = [
            source | changes | {"trade_id": str(i), "source_row": str(i + 1)}
            for i, changes in enumerate(cases)
        ]
        new = {
            "security_id": "s1", "as_of": "2025-03-31", "account_type": "ALL",
            "closing_quantity": "0", "prior_quantity": "", "buy_quantity": "100",
            "sell_quantity": "0", "source_file": source["source_file"],
            "source_page": "sheet1", "source_row": "9",
        }
        self.data["balances"] = [new, new | {"as_of": "2025-04-30", "sell_quantity": ""}]
        self.data["issues"] = [{k: source[k] for k in ("source_file", "source_page", "source_row")}
                              | {"description": "synthetic unresolved row"}]
        generated, output = self.invoke("preview_summary")
        self.assertEqual(generated.returncode, 0, generated.stderr)
        raw = output.read_bytes()
        verify = subprocess.run([sys.executable, str(self.root / TOOLS[1]), str(output),
                                 "--explain-preview"], capture_output=True, text=True, timeout=20)
        self.assertEqual(verify.returncode, 0, verify.stderr)
        self.assertEqual(json.loads(verify.stdout), {
            "format": "PASS", "eligible_trade_rows": 2, "review_trade_rows": 4,
            "candidate_balance_rows": 1, "review_balance_rows": 1, "explicit_issue_rows": 1,
            "balance_reconciliation":"NOT_RUN", "csharp": "NOT_RUN", "tax": "NOT_VERIFIED",
        })
        self.assertEqual(output.read_bytes(), raw)

    def test_ordered_multisource_delivery_preview_is_read_only(self):
        second = self.register_second_synthetic_source()
        first = self.data["transactions"][0]
        self.data["transactions"] = [
            first | {"trade_id": "z_before_a", "currency": "AUD", "note": "単位は原本のまま"},
            first | {"trade_id": "a_after_z", "currency": "AUD", "source_file": second,
                     "quantity": "", "note": "数量は原本で未確認"},
        ]
        self.data["issues"].append({
            "source_file": second, "source_page": "1", "source_row": "1",
            "description": "取引数量の確認が必要な合成ケース",
        })
        generated, output = self.invoke("ordered_preview")
        self.assertEqual(generated.returncode, 0, generated.stderr)
        before = hashlib.sha256(output.read_bytes()).hexdigest()
        with output.open("rb") as file:
            workbook = load_workbook(file, data_only=False, read_only=True)
            try:
                ws = workbook["_MMF_TRANSACTIONS"]
                data_rows = list(ws.iter_rows(min_row=2, values_only=True))
                self.assertEqual([r[0] for r in data_rows], ["z_before_a", "a_after_z"])
                self.assertEqual([r[9] for r in data_rows], ["100", None])
                self.assertEqual([r[14] for r in data_rows], [first["source_file"], second])
            finally:
                workbook.close()
        result = subprocess.run([sys.executable, str(self.root / TOOLS[1]), "--explain-preview",
                                 str(output)], capture_output=True, text=True, timeout=20)
        self.assertEqual(result.returncode, 0, result.stderr)
        report = json.loads(result.stdout)
        self.assertEqual((report["eligible_trade_rows"], report["review_trade_rows"],
                          report["explicit_issue_rows"]), (1, 1, 1))
        self.assertNotIn(second, result.stdout)
        self.assertEqual(hashlib.sha256(output.read_bytes()).hexdigest(), before)

    def test_explicit_issue_only_remains_format_only(self):
        self.data["transactions"] = []
        self.data["issues"] = [{"source_file":"sources/0001.csv","source_page":"1","source_row":"1","description":"review needed"}]
        result, output = self.invoke("issue_only")
        self.assertEqual(result.returncode,0,result.stderr)
        self.assertTrue(output.exists())
        self.assertIn("NOT_TAX_VERIFIED",result.stdout)

if __name__ == "__main__":
    unittest.main(verbosity=2)
