"""Independently replay a local MMF transfer verification workbook at ledger precision."""
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
from pathlib import Path, PurePosixPath
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile


SHEET = "移管統合保存試験"
TITLE = "移管統合保存試験（未反映・申告資料不可）"
HEADERS = (
    "日付", "同日順", "種別", "口座", "特定数量", "特定外貨簿価", "特定円貨簿価",
    "一般数量", "一般外貨簿価", "一般円貨簿価", "一般円単価", "外貨損益",
    "円貨損益", "収録範囲", "取引数量", "取引外貨額", "取引円貨額", "証跡・台帳参照", "約定ID",
)
ROW_LIMIT = 12005
ACCOUNT = {"特定口座": 0, "一般口座": 1}
OPENING, BOUNDARY = "期首残高（初回取引前）", "移管開始残高"
HISTORICAL = {"既存買付": "BUY", "既存売付": "SELL"}
ZERO = Decimal(0)
LEDGER_QUANTITY_PRECISION = Decimal("1e-12")
OPENING_SCOPE = "既存残高投影・損益未収録"
HISTORICAL_SCOPE = "既存台帳計算値・原本未照合"
TRANSFER_SCOPE = "移管後試算・丸め前"


class LedgerMismatch(ValueError):
    """Safe diagnostic. Messages contain a location or category, never cell values."""


def text_at(node):
    direct = [ch.text or "" for ch in node.findall("{*}t")]
    runs = [ch.text or "" for run in node.findall("{*}r") for ch in run.findall("{*}t")]
    return "".join(direct + runs)


def read_ledger(path):
    """Read immutable cell values from the saved journal without starting Excel."""
    with ZipFile(path) as xlsx:
        workbook = ET.fromstring(xlsx.read("xl/workbook.xml"))
        props = workbook.find("{*}workbookPr")
        if props is not None and props.get("date1904") in {"1", "true"}:
            raise LedgerMismatch("date system")
        sheets = [s for s in workbook.findall("{*}sheets/{*}sheet") if s.get("name") == SHEET]
        if len(sheets) != 1:
            raise LedgerMismatch("journal sheet")
        rel_id = next(v for k, v in sheets[0].attrib.items() if k.endswith("}id"))
        rels = ET.fromstring(xlsx.read("xl/_rels/workbook.xml.rels"))
        rel, = (r for r in rels if r.get("Id") == rel_id)
        if rel.get("TargetMode") == "External" or not rel.get("Type", "").endswith("/worksheet"):
            raise LedgerMismatch("journal relation")
        target = rel.get("Target")
        part = PurePosixPath(target.lstrip("/") if target.startswith("/") else f"xl/{target}")
        if not part.is_relative_to("xl/worksheets") or ".." in part.parts:
            raise LedgerMismatch("journal part")
        sheet = ET.fromstring(xlsx.read(str(part)))
        protection = sheet.find("{*}sheetProtection")
        if protection is None or protection.get("sheet") not in {"1", "true"}:
            raise LedgerMismatch("journal protection")
        shared = []
        if "xl/sharedStrings.xml" in xlsx.namelist():
            shared = [text_at(si) for si in ET.fromstring(xlsx.read("xl/sharedStrings.xml"))]
        cells = {}
        for cell in sheet.findall("{*}sheetData/{*}row/{*}c"):
            address = cell.attrib["r"]
            if not re.fullmatch(r"[A-S][1-9][0-9]*", address):
                continue
            if cell.find("{*}f") is not None or address in cells:
                raise LedgerMismatch(f"unexpected formula or duplicate at {address}")
            cell_type = cell.get("t", "n")
            value = cell.findtext("{*}v")
            if cell_type == "inlineStr":
                decoded = text_at(cell.find("{*}is"))
            elif value is None:
                continue
            elif cell_type == "s":
                index = int(value)
                if not 0 <= index < len(shared):
                    raise LedgerMismatch(f"invalid shared string at {address}")
                decoded = shared[index]
            elif cell_type == "n":
                decoded = Decimal(value)
            else:
                raise LedgerMismatch(f"invalid value type at {address}")
            cells[address] = decoded

    if cells.get("A1") != TITLE or tuple(cells.get(c + "5") for c in "ABCDEFGHIJKLMNOPQRS") != HEADERS:
        raise LedgerMismatch("journal header")
    if (cells.get("A2"), cells.get("A3"), cells.get("A4"), cells.get("C4")) != (
        "銘柄コード", "銘柄名", "通貨", "移管基準日"
    ):
        raise LedgerMismatch("journal identity header")
    for address in ("B2", "B3"):
        label = cells.get(address)
        if not isinstance(label, str) or not label.strip():
            raise LedgerMismatch(f"missing journal identity at {address}")
    currency = cells.get("B4")
    if not isinstance(currency, str) or re.fullmatch("[A-Z]{3}", currency) is None:
        raise LedgerMismatch("currency")
    last = max(int(address[1:]) for address in cells)
    if not 6 <= last <= ROW_LIMIT:
        raise LedgerMismatch("journal row count")
    rows = [tuple(cells.get(c + str(r)) for c in "ABCDEFGHIJKLMNOPQRS") for r in range(6, last + 1)]
    return currency, cells.get("D4"), rows


def numeric(value, row, column, *, nonnegative=True):
    if not isinstance(value, Decimal) or not value.is_finite():
        raise LedgerMismatch(f"missing or invalid number at {column}{row}")
    if nonnegative and value < 0:
        raise LedgerMismatch(f"negative number at {column}{row}")
    return value


def balance(values, row, columns, currency):
    qty, foreign, yen = (numeric(v, row, col) for v, col in zip(values, columns))
    if (qty == 0 and (foreign or yen)) or (qty > 0 and (foreign <= 0 or yen <= 0)):
        raise LedgerMismatch(f"invalid balance at {columns[0]}{row}")
    if currency == "JPY" and foreign != yen:
        raise LedgerMismatch(f"JPY amount mismatch at {columns[0]}{row}")
    return qty, foreign, yen


def compare(value, expected, row, column):
    if expected is None:
        if value not in (None, ""):
            raise LedgerMismatch(f"expected blank at {column}{row}")
        return False
    observed = numeric(value, row, column, nonnegative=False)
    difference = abs(observed - expected)
    # Quantities in the legacy sheet are rounded to 12 decimal places. Allow only
    # this storage precision and the 15-significant-digit Excel numeric encoding.
    quantum = min(Decimal("1e-6"), max(Decimal("5e-13"), abs(expected) * Decimal("5e-15")))
    if difference > quantum:
        raise LedgerMismatch(f"amount mismatch at {column}{row}")
    return difference != 0


def verify(currency, boundary_day, rows):
    """Recompute both ledgers. Inputs are the protected journal's amounts and events."""
    if not isinstance(boundary_day, Decimal) or not boundary_day.is_finite():
        raise LedgerMismatch("boundary date")
    book = None
    previous_day = previous_order = ZERO
    boundary = False
    transfers = storage_differences = 0
    with localcontext() as context:
        context.prec = 50
        for row_num, row in enumerate(rows, 6):
            day = numeric(row[0], row_num, "A")
            seq = numeric(row[1], row_num, "B")
            kind, account = row[2:4]
            scope = row[13]
            if kind in (OPENING, BOUNDARY):
                expected_scope = OPENING_SCOPE
            else:
                expected_scope = TRANSFER_SCOPE if boundary else HISTORICAL_SCOPE
            if scope != expected_scope:
                raise LedgerMismatch(f"journal coverage at N{row_num}")
            if not 61 <= day <= 2958465 or day != day.to_integral_value() or day < previous_day:
                raise LedgerMismatch(f"date order at A{row_num}")
            if seq != seq.to_integral_value():
                raise LedgerMismatch(f"order number at B{row_num}")
            shown = (balance(row[4:7], row_num, "EFG", currency), balance(row[7:10], row_num, "HIJ", currency))
            foreign_gain = yen_gain = None
            if kind in (OPENING, BOUNDARY):
                if seq != 0 or any(v not in (None, "") for v in (account, *row[14:19])):
                    raise LedgerMismatch(f"opening record at C{row_num}")
                if boundary or (kind == OPENING and book is not None):
                    raise LedgerMismatch(f"repeated opening at C{row_num}")
                if kind == BOUNDARY:
                    if day != boundary_day:
                        raise LedgerMismatch(f"boundary date at A{row_num}")
                    boundary = True
                if book is None:
                    book = list(shown)
            else:
                if book is None or account not in ACCOUNT or seq <= 0:
                    raise LedgerMismatch(f"transaction identity at C{row_num}")
                if boundary and day == previous_day and (previous_order == 0 or seq <= previous_order):
                    raise LedgerMismatch(f"transaction order at B{row_num}")
                action = kind if boundary else HISTORICAL.get(kind)
                if action not in ("BUY", "SELL", "TRANSFER") or (boundary and day <= boundary_day):
                    raise LedgerMismatch(f"out-of-period transaction at C{row_num}")
                if not isinstance(row[17], str) or not row[17].strip():
                    raise LedgerMismatch(f"missing source evidence at R{row_num}")
                trade = tuple(numeric(v, row_num, col) for v, col in zip(row[14:17], "OPQ"))
                qty, foreign, yen = trade
                if qty <= 0 or (currency == "JPY" and foreign != yen):
                    raise LedgerMismatch(f"invalid trade amounts at O{row_num}")
                index = ACCOUNT[account]
                before = book[index]
                if action == "BUY":
                    if boundary and (foreign <= 0 or yen <= 0):
                        raise LedgerMismatch(f"missing purchase consideration at P{row_num}:Q{row_num}")
                    book[index] = tuple(a + b for a, b in zip(before, trade))
                elif action == "TRANSFER":
                    if index != 0 or foreign <= 0 or yen <= 0:
                        raise LedgerMismatch(f"invalid transfer at D{row_num}")
                    book[0] = tuple(a - b for a, b in zip(before, trade))
                    book[1] = tuple(a + b for a, b in zip(book[1], trade))
                    transfers += 1
                else:
                    if qty > before[0]:
                        raise LedgerMismatch(f"oversale at O{row_num}")
                    foreign_basis = before[1] * qty / before[0]
                    yen_basis = before[2] * qty / before[0]
                    if not boundary and qty != before[0]:
                        yen_basis = yen_basis.quantize(Decimal(1), rounding=ROUND_HALF_UP)
                    book[index] = before[0] - qty, before[1] - foreign_basis, before[2] - yen_basis
                    foreign_gain = foreign - foreign_basis if boundary else None
                    yen_gain = yen - yen_basis
                if not boundary:
                    amount, foreign_cost, yen_cost = book[index]
                    amount = amount.quantize(LEDGER_QUANTITY_PRECISION, rounding=ROUND_HALF_UP)
                    book[index] = amount, foreign_cost, yen_cost
            for values, expected, cols in zip(shown, book, ("EFG", "HIJ")):
                balance(expected, row_num, cols, currency)
                for actual, required, col in zip(values, expected, cols):
                    storage_differences += compare(actual, required, row_num, col)
            general_qty, _, general_yen = book[1]
            unit = general_yen / general_qty if general_qty else None
            storage_differences += compare(row[10], unit, row_num, "K")
            storage_differences += compare(row[11], foreign_gain, row_num, "L")
            storage_differences += compare(row[12], yen_gain, row_num, "M")
            previous_day, previous_order = day, seq
    if not boundary or not transfers:
        raise LedgerMismatch("missing transfer boundary or event")
    return len(rows), transfers, storage_differences


def main():
    args = sys.argv[1:]
    if args == ["--help"]:
        print("Usage: Verify-MmfTransferLedger.py <absolute local workbook path>")
        return 0
    if len(args) != 1:
        print("FAIL: specify one quoted absolute local workbook path", file=sys.stderr)
        return 2
    path = Path(args[0])
    if not path.is_absolute() or str(path).startswith(("\\\\", "//")) or path.suffix.lower() not in (".xlsm", ".xlsx"):
        print("FAIL: specify an absolute local XLSM or XLSX path", file=sys.stderr)
        return 2
    try:
        rows, transfers, storage = verify(*read_ledger(path))
    except LedgerMismatch as error:
        print(f"FAIL: {error}", file=sys.stderr)
        return 1
    except (OSError, BadZipFile, ET.ParseError, InvalidOperation, KeyError, ValueError, IndexError, StopIteration, TypeError, AttributeError):
        print("FAIL: missing or invalid verified workbook", file=sys.stderr)
        return 1
    print(f"PASS: rows={rows}, transfers={transfers}, representational_differences={storage}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
