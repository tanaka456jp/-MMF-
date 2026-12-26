import json, os, sys, tempfile
from pathlib import Path
from openpyxl import load_workbook
from LedgerValidator import ROOT, SCHEMA, REQUEST, SHEETS, need, validate_data, read_workbook
def unique_object(pairs):
    """Require each extracted JSON field to have exactly one value."""
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError("duplicate extracted JSON key")
        result[key] = value
    return result

def reject_constant(_):
    raise ValueError("invalid extracted JSON number")


def validate_template(workbook):
    """Check the blank request workbook before appending extracted rows."""
    reserved = {n for n in workbook.sheetnames if n.upper().startswith("_MMF_")}
    need(reserved == set(SHEETS), "template: reserved sheet mismatch")
    for name, heads in SHEETS.items():
        sheet = workbook[name]
        need(sheet.max_row <= 100001 and sheet.max_column == len(heads),
             "template: invalid dimensions " + name)
        rows = sheet.iter_rows()
        header = next(rows)
        need([cell.value for cell in header] == heads and
             all(cell.data_type != "f" for cell in header),
             "template: header mismatch " + name)
        values = []
        for row in rows:
            if not any(cell.value is not None for cell in row):
                continue
            need(name == "_MMF_SCHEMA", "template: nonempty " + name)
            need(all(cell.data_type != "f" and isinstance(cell.value, str)
                     for cell in row), "template: metadata mismatch")
            values.append(tuple(cell.value for cell in row))
            need(len(values) <= 3, "template: metadata mismatch")
        if name == "_MMF_SCHEMA":
            required = {"schema_id": SCHEMA["schema_id"],
                        "schema_version": SCHEMA["version"],
                        "request_id": REQUEST["request_id"]}
            need(len(values) == 3 and dict(values) == required,
                 "template: metadata mismatch")


data=json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"),
                object_pairs_hook=unique_object, parse_constant=reject_constant)
validate_data(data)
target=Path(sys.argv[2])
if target.exists(): raise FileExistsError(target)
w=load_workbook(ROOT/"LedgerTemplate_v1.xlsx")
try:
    validate_template(w)
    for key,sheet in [("transactions","_MMF_TRANSACTIONS"),("balances","_MMF_BALANCES"),("issues","_MMF_ISSUES")]:
        ws=w[sheet]
        # Empty template cells may be formatted. They are not delivered rows.
        heads = SCHEMA["sheets"][sheet]
        for row_index, row in enumerate(data[key], start=2):
            for column, head in enumerate(heads, start=1):
                cell = ws.cell(row=row_index, column=column, value=row[head])
                cell.data_type = "s"
    # Stage on the target volume. A validated workbook becomes visible in one
    # no-overwrite operation, not as a partial copy under the delivery name.
    with tempfile.TemporaryDirectory(prefix=".mmf-ledger-", dir=target.parent) as staging:
        staged = Path(staging) / "ledger.xlsx"
        with staged.open("xb") as output:
            w.save(output)
            output.flush()
            os.fsync(output.fileno())
        if read_workbook(staged) != data:
            raise ValueError("serialized workbook differs from extracted data")
        # If the filesystem does not support hard links, fail without publishing.
        os.link(staged, target)
finally:
    w.close()
print("FORMAT_PASS; NOT_TAX_VERIFIED")
