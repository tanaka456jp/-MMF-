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
APPEND_INPUT = "移管後追加入力"
SOURCE_RECEIPT_HEADER = "原本受渡日（保護）"
SAVED_RECEIPT_HEADER = "追加原本受渡日"
SCOPE_CATALOG = "移管対象管理"
SCOPE_TITLE = "保護済み移管対象 v1"
TRANSFER_JOURNAL = "移管履歴候補"
TRANSFER_SUMMARY = "統合口座別まとめ"
SOURCE_JOURNAL_TITLE = "移管履歴候補 v1（通常台帳未反映・申告不可）"
SAVED_SUMMARY_TITLE = "統合口座別まとめ（未反映・申告資料不可）"


class LedgerMismatch(ValueError):
    """Safe diagnostic. Messages contain a location or category, never cell values."""


def text_at(node):
    direct = [ch.text or "" for ch in node.findall("{*}t")]
    runs = [ch.text or "" for run in node.findall("{*}r") for ch in run.findall("{*}t")]
    return "".join(direct + runs)


def worksheet_cells(xlsx, workbook, relations, shared, name, *, journal=False, receipt_input=False):
    sheets = [node for node in workbook.findall("{*}sheets/{*}sheet") if node.get("name") == name]
    if len(sheets) != 1:
        raise LedgerMismatch("verified sheet")
    rel_id = next(value for key, value in sheets[0].attrib.items() if key.endswith("}id"))
    relation, = (node for node in relations if node.get("Id") == rel_id)
    if relation.get("TargetMode") == "External" or not relation.get("Type", "").endswith("/worksheet"):
        raise LedgerMismatch("verified worksheet relation")
    target = relation.get("Target")
    part = PurePosixPath(target.lstrip("/") if target.startswith("/") else f"xl/{target}")
    if not part.is_relative_to("xl/worksheets") or ".." in part.parts:
        raise LedgerMismatch("verified worksheet part")
    sheet = ET.fromstring(xlsx.read(str(part)))
    protection = sheet.find("{*}sheetProtection")
    if protection is None or protection.get("sheet") not in {"1", "true"}:
        raise LedgerMismatch("verified sheet protection")
    cells = {}
    for cell in sheet.findall("{*}sheetData/{*}row/{*}c"):
        address = cell.attrib["r"]
        if journal and not re.fullmatch(r"[A-T][1-9][0-9]*", address):
            continue
        if receipt_input and not re.fullmatch(r"B[25]|K[1-9][0-9]+", address):
            continue
        if not re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]*", address):
            raise LedgerMismatch("invalid cell address")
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
    return cells


def read_ledger(path, prefix="", expected_code=None):
    """Read and cross-check the protected saved worksheets without starting Excel."""
    with ZipFile(path) as xlsx:
        workbook = ET.fromstring(xlsx.read("xl/workbook.xml"))
        props = workbook.find("{*}workbookPr")
        if props is not None and props.get("date1904") in {"1", "true"}:
            raise LedgerMismatch("date system")
        relations = ET.fromstring(xlsx.read("xl/_rels/workbook.xml.rels"))
        shared = []
        if "xl/sharedStrings.xml" in xlsx.namelist():
            shared = [text_at(si) for si in ET.fromstring(xlsx.read("xl/sharedStrings.xml"))]
        cells = worksheet_cells(xlsx, workbook, relations, shared, prefix + SHEET, journal=True)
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
        if expected_code is not None and cells["B2"] != expected_code:
            raise LedgerMismatch("scope identity")
        currency = cells.get("B4")
        if not isinstance(currency, str) or re.fullmatch("[A-Z]{3}", currency) is None:
            raise LedgerMismatch("currency")
        last = max(int(address[1:]) for address in cells)
        if not 6 <= last <= ROW_LIMIT:
            raise LedgerMismatch("journal row count")
        rows = [tuple(cells.get(c + str(r)) for c in "ABCDEFGHIJKLMNOPQRS") for r in range(6, last + 1)]
        names = {node.get("name") for node in workbook.findall("{*}sheets/{*}sheet")}
        receipt_input = (
            worksheet_cells(xlsx, workbook, relations, shared, prefix + APPEND_INPUT, receipt_input=True)
            if prefix + APPEND_INPUT in names else {}
        )
        verify_saved_receipts(cells, rows, receipt_input)
        projections = {f"{prefix}統合{account}台帳" for account in ACCOUNT}
        schema = cells.get("F2")
        if schema is not None or names & projections:
            if schema != "口座台帳 v1" or not projections <= names:
                raise LedgerMismatch("account projection pair")
            for account in ACCOUNT:
                sheet = worksheet_cells(xlsx, workbook, relations, shared, f"{prefix}統合{account}台帳")
                verify_account_projection(sheet, rows, account, cells["B2"], currency)
    return currency, cells.get("D4"), rows


def workbook_scopes(path):
    with ZipFile(path) as package:
        workbook = ET.fromstring(package.read("xl/workbook.xml"))
        sheets = {node.get("name"): node.get("state", "visible") for node in workbook.findall("{*}sheets/{*}sheet")}
        archives = {name for name in sheets if name and re.match(r"M[0-9]{4}_", name)}
        scopes = {"": None} if SHEET in sheets else {}
        if SCOPE_CATALOG not in sheets:
            if archives:
                raise LedgerMismatch("missing scope catalog")
            return scopes
        if sheets[SCOPE_CATALOG] != "veryHidden":
            raise LedgerMismatch("scope catalog visibility")
        relations = ET.fromstring(package.read("xl/_rels/workbook.xml.rels"))
        shared = []
        if "xl/sharedStrings.xml" in package.namelist():
            shared = [text_at(si) for si in ET.fromstring(package.read("xl/sharedStrings.xml"))]
        catalog = worksheet_cells(package, workbook, relations, shared, SCOPE_CATALOG)
        if catalog.get("A1") != SCOPE_TITLE:
            raise LedgerMismatch("scope catalog title")
        last = max(int(address[1:]) for address in catalog)
        if last > 202:
            raise LedgerMismatch("scope catalog size")
        codes = set()
        if "" in scopes:
            active = worksheet_cells(package, workbook, relations, shared, SHEET, journal=True)
            codes.add(active.get("B2"))
        for row in range(3, last + 1):
            code, prefix, members = (catalog.get(f"{column}{row}") for column in "ABC")
            if not isinstance(code, str) or not code or code in codes:
                raise LedgerMismatch("duplicate or missing scope code")
            if not isinstance(prefix, str) or not re.fullmatch(r"M[0-9]{4}_", prefix) or prefix in scopes:
                raise LedgerMismatch("duplicate or missing scope prefix")
            if not isinstance(members, str):
                raise LedgerMismatch("missing scope membership")
            members = members.splitlines()
            required = {SHEET, TRANSFER_JOURNAL, TRANSFER_SUMMARY}
            actual = {name for name in archives if name.startswith(prefix)}
            expected = {prefix + role for role in members}
            if (len(members) != len(expected) or not required <= set(members) or expected != actual
                    or any(sheets[name] != "veryHidden" for name in expected)):
                raise LedgerMismatch("scope membership or protection")
            saved = worksheet_cells(package, workbook, relations, shared, prefix + SHEET, journal=True)
            journal = worksheet_cells(package, workbook, relations, shared, prefix + TRANSFER_JOURNAL)
            summary = worksheet_cells(package, workbook, relations, shared, prefix + TRANSFER_SUMMARY)
            identity = (code, saved.get("B3"), saved.get("B4"))
            if (saved.get("B2") != code or journal.get("A1") != SOURCE_JOURNAL_TITLE
                    or tuple(journal.get(f"B{i}") for i in (2, 3, 4)) != identity
                    or summary.get("A1") != SAVED_SUMMARY_TITLE
                    or (summary.get("A2"), summary.get("A3")) != identity[1:]):
                raise LedgerMismatch("scope worksheet identity")
            scopes[prefix] = code
            codes.add(code)
            archives.difference_update(actual)
        if archives:
            raise LedgerMismatch("undocumented archive scope")
        return scopes


def verify_workbook(path):
    scopes = workbook_scopes(path)
    if not scopes:
        raise LedgerMismatch("no verified transfer scope")
    totals = [0, 0, 0]
    for prefix, code in scopes.items():
        result = verify(*read_ledger(path, prefix, code))
        for i, count in enumerate(result):
            totals[i] += count
    return (*totals, len(scopes))


def verify_saved_receipts(cells, rows, source):
    header = cells.get("T5")
    if header not in (None, SAVED_RECEIPT_HEADER) or any(f"T{r}" in cells for r in range(1, 5)):
        raise LedgerMismatch("receipt column header")
    start = None
    if source:
        if source.get("B2") != cells["B2"]:
            raise LedgerMismatch("receipt source identity")
        start = numeric(source.get("B5"), 5, "B")
        if not 61 <= start <= 2958465 or start != start.to_integral_value():
            raise LedgerMismatch("receipt source boundary")
    added_row = 10
    has_receipts = False
    for row_num, values in enumerate(rows, 6):
        day, _, kind = values[:3]
        expected = None
        if start is not None and numeric(day, row_num, "A") > start:
            if kind not in ("BUY", "SELL"):
                raise LedgerMismatch(f"receipt source boundary at T{row_num}")
            added_row += 1
            expected = source.get(f"K{added_row}")
        if expected is not None:
            if source.get("K10") != SOURCE_RECEIPT_HEADER:
                raise LedgerMismatch("receipt source header")
            if (not isinstance(expected, Decimal) or not expected.is_finite()
                    or expected != expected.to_integral_value() or not day <= expected <= 2958465):
                raise LedgerMismatch(f"receipt source date at T{row_num}")
            has_receipts = True
        if cells.get(f"T{row_num}") != expected:
            raise LedgerMismatch(f"saved receipt mismatch at T{row_num}")
    if has_receipts != (header is not None):
        raise LedgerMismatch("receipt column coverage")


def verify_account_projection(sheet, rows, account, code, currency):
    headings = (
        "日付", "同日順", "種別", "口座", "数量増減", "残高数量", "外貨取得費残高",
        "円貨取得費残高", "口座内取得単価（円）", "外貨譲渡損益", "円貨譲渡損益",
        "取引外貨額", "取引円貨額", "証跡・台帳参照", "約定ID", "収録範囲",
    )
    columns = "ABCDEFGHIJKLMNOP"
    expected = {
        "A1": "統合口座台帳（申告資料不可）", "A2": account, "B2": code, "C2": currency,
        "A3": "統合済み履歴を表示。移管・追加は銘柄一覧から実行してください。",
    }
    expected.update({f"{column}5": label for column, label in zip(columns, headings)})
    index = ACCOUNT[account]
    row_index = 6
    with localcontext() as context:
        context.prec = 50
        for row in rows:
            kind = row[2]
            if kind not in (OPENING, BOUNDARY, "TRANSFER") and row[3] != account:
                continue
            qty, foreign, yen = row[4 + 3 * index:7 + 3 * index]
            unit = yen / qty if qty else None
            move = row[14]
            if kind in ("SELL", "既存売付") or (kind == "TRANSFER" and index == 0):
                move = -move
            record = (row[0], row[1], kind, account, move, qty, foreign, yen, unit,
                      *row[11:13], *row[15:19], row[13])
            expected.update({f"{column}{row_index}": value for column, value in zip(columns, record)
                             if value is not None and value != ""})
            row_index += 1
    if expected.keys() != sheet.keys():
        raise LedgerMismatch("account projection cells")
    for address, required in expected.items():
        actual = sheet[address]
        if isinstance(required, Decimal):
            column, row = re.fullmatch(r"([A-Z]+)([0-9]+)", address).groups()
            compare(actual, required, int(row), column)
        elif actual != required:
            raise LedgerMismatch(f"account projection text at {address}")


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
        rows, transfers, storage, scopes = verify_workbook(path)
    except LedgerMismatch as error:
        print(f"FAIL: {error}", file=sys.stderr)
        return 1
    except (OSError, BadZipFile, ET.ParseError, InvalidOperation, KeyError, ValueError, IndexError, StopIteration, TypeError, AttributeError):
        print("FAIL: missing or invalid verified workbook", file=sys.stderr)
        return 1
    suffix = f", scopes={scopes}" if scopes > 1 else ""
    print(f"PASS: rows={rows}, transfers={transfers}, representational_differences={storage}{suffix}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
