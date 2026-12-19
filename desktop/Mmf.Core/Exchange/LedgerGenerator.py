import json, shutil, sys, tempfile
from pathlib import Path
from openpyxl import load_workbook
from LedgerValidator import ROOT, SCHEMA, validate_data, read_workbook
def unique_object(pairs):
    """Require each extracted JSON field to have exactly one value."""
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError("duplicate extracted JSON key")
        result[key] = value
    return result

data=json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"), object_pairs_hook=unique_object)
validate_data(data)
target=Path(sys.argv[2])
if target.exists(): raise FileExistsError(target)
w=load_workbook(ROOT/"LedgerTemplate_v1.xlsx")
try:
    for key,sheet in [("transactions","_MMF_TRANSACTIONS"),("balances","_MMF_BALANCES"),("issues","_MMF_ISSUES")]:
        ws=w[sheet]
        for row in data[key]:
            ws.append([row[h] for h in SCHEMA["sheets"][sheet]])
            for cell in ws[ws.max_row]:
                if cell.value is not None: cell.data_type="s"
    # Validate the serialized candidate before creating the named delivery file.
    # The temporary file avoids retaining a large workbook as a second in-memory copy.
    with tempfile.TemporaryFile() as staged:
        w.save(staged)
        staged.seek(0)
        if read_workbook(staged) != data:
            raise ValueError("serialized workbook differs from extracted data")
        staged.seek(0)
        with target.open("xb") as output:
            shutil.copyfileobj(staged, output)
finally:
    w.close()
print("FORMAT_PASS; NOT_TAX_VERIFIED")
