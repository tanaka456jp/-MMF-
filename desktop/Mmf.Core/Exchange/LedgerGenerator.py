import json, sys
from pathlib import Path
from openpyxl import load_workbook
from LedgerValidator import ROOT, SCHEMA, validate_data, read_workbook
data=json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
validate_data(data)
target=Path(sys.argv[2])
if target.exists(): raise FileExistsError(target)
w=load_workbook(ROOT/"LedgerTemplate_v1.xlsx")
for key,sheet in [("transactions","_MMF_TRANSACTIONS"),("balances","_MMF_BALANCES"),("issues","_MMF_ISSUES")]:
    ws=w[sheet]
    for row in data[key]:
        ws.append([row[h] for h in SCHEMA["sheets"][sheet]])
        for cell in ws[ws.max_row]:
            if cell.value is not None: cell.data_type="s"
w.save(target)
read_workbook(target)
print("FORMAT_PASS; NOT_TAX_VERIFIED")
