#!/usr/bin/env bash
# Invoke from the repository root on an authorized Linux workspace.
# Python dependencies (openpyxl and PyMuPDF) must already be available.
set -eu
python3 docs/dot-trial/20261219/test_exchange_linux_contract.py
python3 -m unittest discover -s desktop/parity -p 'test_check_*.py' -v
python3 - <<'PY'
import unittest
def flatten(s):
    for item in s:
        if isinstance(item,unittest.TestSuite):
            yield from flatten(item)
        else:
            yield item
tests=list(flatten(unittest.defaultTestLoader.discover("tests", pattern="test_mmf_*.py")))
excluded_names={"test_existing_workbook_has_specific_type_dropdown","test_existing_workbook_schema","test_button_location_does_not_overlap_ledger_labels"}
selected=[t for t in tests if t.id().split(".")[0] not in {"test_mmf_fx_contract","test_mmf_quantity_contract"}
          and t.id().rsplit(".",1)[-1] not in excluded_names]
print("Discovered",len(tests),"selected",len(selected),"versioned-workbook checks explicitly not run",len(tests)-len(selected))
raise SystemExit(0 if unittest.TextTestRunner().run(unittest.TestSuite(selected)).wasSuccessful() else 1)
PY
