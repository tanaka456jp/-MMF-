"""Review-only XLSX rich text check. Load workbook with rich_text=True."""
from openpyxl.cell.rich_text import CellRichText, TextBlock

def inspect_amount(cell, yen, foreign):
    # Match InlineReportAmount.MatchesExcelText: tolerate only the LF/CRLF
    # variant of this one deliberate line break, including in the styled run.
    prefixes = () if foreign is None else ("(" + foreign + ")\n", "(" + foreign + ")\r\n")
    expected = (yen,) if foreign is None else tuple(prefix + yen for prefix in prefixes)
    if not isinstance(cell.value, CellRichText):
        return ["Expected rich text"]
    errors = []
    if str(cell.value) not in expected:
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
        if a.text not in prefixes or b.text != yen:
            errors.append("Incorrect run boundaries")
        if not a.font.sz or not b.font.sz or a.font.sz >= b.font.sz:
            errors.append("Foreign must be smaller")
    return errors
