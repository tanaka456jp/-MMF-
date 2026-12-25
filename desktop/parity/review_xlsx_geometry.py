"""Synthetic XLSX review probe. Separate cells only; not print acceptance."""
import json
import sys
from openpyxl import load_workbook

def inspect(book, events):
    if not events:
        raise ValueError("Empty manifest")
    errors = []
    seen = set()
    for event in events:
        sheet = book[event["sheet"]]
        cells = [sheet[event[k]] for k in ("marker", "yen", "foreign")]
        key = (sheet.title, cells[0].row)
        if key in seen:
            errors.append(f"{key}: duplicate event row")
        seen.add(key)
        if len({c.coordinate for c in cells}) != 3 or len({c.row for c in cells}) != 1:
            errors.append(f"{key}: not three distinct cells on one row")
        for c, k in zip(cells, ("marker", "yen", "foreign")):
            if str(c.value) != str(event[k+"_value"]) or c.data_type == "f":
                errors.append(f"{key}: incorrect {k} value")
            if c.alignment.wrap_text or any(x in str(c.value) for x in ("\n","\r")):
                errors.append(f"{key}: wrapped {k}")
            if sheet.row_dimensions[c.row].hidden or sheet.column_dimensions[c.column_letter].hidden:
                errors.append(f"{key}: hidden {k}")
            if any(c.coordinate in m for m in sheet.merged_cells.ranges):
                errors.append(f"{key}: merged {k}")
        if not cells[1].font.sz or not cells[2].font.sz or cells[1].font.sz <= cells[2].font.sz:
            errors.append(f"{key}: yen not larger")
    return errors

if __name__ == "__main__":
    with open(sys.argv[2], encoding="utf-8") as stream:
        events = json.load(stream)
    book = load_workbook(sys.argv[1], data_only=False)
    try:
        errors = inspect(book, events)
    finally:
        book.close()
    print(json.dumps({"errors": errors, "probe_only": True}, ensure_ascii=False))
    sys.exit(bool(errors))
