"""Review-only XLSX rich text check. Load workbook with rich_text=True."""
from openpyxl.cell.rich_text import CellRichText, TextBlock

def inspect_amount(cell, yen, foreign):
    expected = yen if foreign is None else "(" + foreign + ")\n" + yen
    if not isinstance(cell.value, CellRichText):
        return ["Expected rich text"]
    errors = []
    if str(cell.value) != expected:
        errors.append("Incorrect amount or line order")
    if any("\n" in v or "\r" in v for v in (yen, foreign or "")):
        errors.append("Invalid expected amount")
    if cell.alignment.shrink_to_fit or cell.alignment.horizontal != "right":
        errors.append("Invalid alignment")
    if foreign is not None and not cell.alignment.wrap_text:
        errors.append("Explicit line break not enabled")
    runs = list(cell.value)
    if len(runs) != (1 if foreign is None else 2) or not all(isinstance(r, TextBlock) for r in runs):
        return errors + ["Unexpected styled runs"]
    if foreign is not None:
        a,b = runs
        if a.text != "(" + foreign + ")\n" or b.text != yen:
            errors.append("Incorrect run boundaries")
        if a.font.sz != 8 or b.font.sz != 11:
            errors.append("Expected 8pt foreign and 11pt yen")
        if bool(a.font.b) or not bool(b.font.b):
            errors.append("Expected normal foreign and bold yen")
    else:
        primary = runs[0]
        if primary.text != yen or primary.font.sz != 11 or not bool(primary.font.b):
            errors.append("Expected exact bold 11pt yen")
    return errors
