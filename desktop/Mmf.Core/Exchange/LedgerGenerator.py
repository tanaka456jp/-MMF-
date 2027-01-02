import json, os, sys, tempfile, stat
from pathlib import Path
from openpyxl import load_workbook
from LedgerValidator import ROOT, SCHEMA, REQUEST, SHEETS, need, validate_data, read_workbook, _check_physical_coordinates, check_unique_package_members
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


MAX_TEMPLATE_BYTES = 200_000_000


def open_validated_template(path):
    """Use one bounded template snapshot for physical and semantic checks."""
    with tempfile.SpooledTemporaryFile(max_size=8*1024*1024, mode="w+b") as captured:
        flags = os.O_RDONLY | getattr(os, "O_BINARY", 0) | getattr(os, "O_NONBLOCK", 0)
        with os.fdopen(os.open(path, flags), "rb") as source:
            before = os.fstat(source.fileno())
            need(stat.S_ISREG(before.st_mode) and 0 < before.st_size <= MAX_TEMPLATE_BYTES,
                 "template: invalid file size or type")
            remaining = before.st_size
            while remaining:
                chunk = source.read(min(1024*1024, remaining))
                need(bool(chunk), "template: file changed during read")
                captured.write(chunk)
                remaining -= len(chunk)
            need(not source.read(1), "template: file changed during read")
            after = os.fstat(source.fileno())
            need((before.st_size, before.st_mtime_ns, before.st_ctime_ns) ==
                 (after.st_size, after.st_mtime_ns, after.st_ctime_ns),
                 "template: file changed during read")
        check_unique_package_members(captured)
        physical = load_workbook(captured, read_only=True, data_only=False)
        try:
            reserved = {name for name in physical.sheetnames if name.upper().startswith("_MMF_")}
            need(reserved == set(SHEETS), "template: reserved sheet mismatch")
            for name, heads in SHEETS.items():
                _check_physical_coordinates(physical[name], name, len(heads))
        finally:
            physical.close()
        # The materialized editable workbook is read from the same captured
        # bytes, not a second open of the mutable template pathname.
        captured.seek(0)
        return load_workbook(captured)


data=json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"),
                object_pairs_hook=unique_object, parse_constant=reject_constant)
validate_data(data)
target=Path(sys.argv[2])
if target.exists(): raise FileExistsError(target)
w=open_validated_template(ROOT/"LedgerTemplate_v1.xlsx")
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
