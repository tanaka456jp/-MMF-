"""Review-only openpyxl rich-text amount check; load with rich_text=True."""
from openpyxl.cell.rich_text import CellRichText, TextBlock

def inspect_amount(cell, yen, foreign):
    errors=[]
    expected=yen+" ("+foreign+")"
    if not isinstance(cell.value, CellRichText):
        return ["Expected rich text"]
    if str(cell.value)!=expected or any(c in expected for c in "\r\n"):
        errors.append("Incorrect inline amount")
    if cell.alignment.wrap_text or cell.alignment.shrink_to_fit:
        errors.append("Wrap or shrink enabled")
    runs=list(cell.value)
    if len(runs)!=2 or not all(isinstance(r,TextBlock) for r in runs):
        return errors+["Expected two explicitly styled runs"]
    a,b=runs
    if a.text!=yen or b.text!=" ("+foreign+")":
        errors.append("Incorrect run boundaries")
    if not a.font.sz or not b.font.sz or a.font.sz<=b.font.sz:
        errors.append("Yen must be larger")
    return errors
