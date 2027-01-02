import argparse, json, re, hashlib, os, stat, posixpath
from pathlib import Path
from datetime import date
from decimal import Decimal
from zipfile import ZipFile
from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple
from openpyxl.xml.functions import iterparse, fromstring
from openpyxl.packaging.manifest import Manifest
from openpyxl.packaging.relationship import get_rels_path, get_dependents
from openpyxl.reader.excel import _find_workbook_part
from openpyxl.xml.constants import ARC_CONTENT_TYPES, ARC_ROOT_RELS, XLTM, XLTX, XLSM, XLSX

ROOT=Path(__file__).resolve().parent
SCHEMA=json.loads((ROOT/"LedgerSchema_v1.json").read_text(encoding="utf-8"))
SHEETS=SCHEMA["sheets"]
REQUEST_ID = re.compile(r"[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}")
SOURCE_NAME = re.compile(r"sources/[0-9]{4}\.(?:pdf|xlsx|xls|csv|png|jpg|jpeg)")
SOURCE_DIGEST = re.compile(r"[0-9A-F]{64}")
MAX_REQUEST_MANIFEST_BYTES = 2_000_000
MAX_LEDGER_ROWS_WITH_HEADER = 100001


def _unique_request_fields(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError("duplicate request manifest key")
        result[key] = value
    return result


def _reject_request_constant(_):
    raise ValueError("non-finite request manifest number")


def load_request(path):
    with path.open("rb") as stream:
        raw = stream.read(MAX_REQUEST_MANIFEST_BYTES + 1)
    if not 0 < len(raw) <= MAX_REQUEST_MANIFEST_BYTES:
        raise ValueError("request manifest size invalid")
    manifest = json.loads(raw.decode("utf-8"),
                          object_pairs_hook=_unique_request_fields,
                          parse_constant=_reject_request_constant)
    if (not isinstance(manifest, dict)
            or manifest.get("schema_id") != SCHEMA["schema_id"]
            or manifest.get("schema_version") != SCHEMA["version"]
            or not isinstance(manifest.get("request_id"), str)
            or not REQUEST_ID.fullmatch(manifest["request_id"])
            or not isinstance(manifest.get("sources"), list)
            or not 1 <= len(manifest["sources"]) <= 100):
        raise ValueError("request manifest does not match ledger format")
    paths = set()
    total = 0
    for source in manifest["sources"]:
        if (not isinstance(source, dict)
                or not isinstance(source.get("archive_path"), str)
                or not SOURCE_NAME.fullmatch(source["archive_path"])
                or source["archive_path"] in paths
                or not isinstance(source.get("sha256"), str)
                or not SOURCE_DIGEST.fullmatch(source["sha256"])
                or type(source.get("bytes")) is not int
                or not 1 <= source["bytes"] <= 100_000_000):
            raise ValueError("source manifest entry does not match ledger format")
        paths.add(source["archive_path"])
        total += source["bytes"]
        if total > 200_000_000:
            raise ValueError("source manifest exceeds total size limit")
    return manifest, paths


REQUEST, SOURCES = load_request(ROOT / "request.json")


def check_source(path, size, expected_digest):
    digest = hashlib.sha256()
    seen = 0
    with path.open("rb") as source_file:
        for chunk in iter(lambda: source_file.read(1024 * 1024), b""):
            seen += len(chunk)
            if seen > size:
                raise ValueError("source hash mismatch")
            digest.update(chunk)
    if seen != size or digest.hexdigest().upper() != expected_digest:
        raise ValueError("source hash mismatch")


def check_source_inventory(root, expected):
    """Check extracted request inventory by name, before opening any source."""
    folder = root / "sources"
    try:
        if folder.is_symlink() or not folder.is_dir():
            raise ValueError("source inventory does not match request manifest")
        actual = set()
        for item in folder.iterdir():
            path = "sources/" + item.name
            if path not in expected or item.is_symlink() or not item.is_file():
                raise ValueError("source inventory does not match request manifest")
            actual.add(path)
    except OSError:
        raise ValueError("source inventory unavailable") from None
    if actual != expected:
        raise ValueError("source inventory does not match request manifest")


check_source_inventory(ROOT, SOURCES)
for source in REQUEST["sources"]:
    check_source(ROOT / source["archive_path"], source["bytes"], source["sha256"])
def need(ok, message):
    if not ok: raise ValueError(message)
def day(s):
    need(bool(re.fullmatch(r"\d{4}-\d{2}-\d{2}",s)), "invalid ISO date")
    date.fromisoformat(s)
def number(s, positive=False):
    if not s: return None
    need(bool(re.fullmatch(r"[0-9]+(?:\.[0-9]+)?",s)) and len(s)<=28,"invalid decimal")
    n=Decimal(s)
    need(not positive or n>0,"nonpositive quantity/amount")
    return n
NON_XML_LITERAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


def valid_literal(value):
    # Reject characters that cannot be written as literal XLSX XML text.
    if (not isinstance(value, str) or value != value.strip()
            or NON_XML_LITERAL.search(value)):
        return False
    # C# String.Length counts UTF-16 code units rather than Python code points.
    try:
        return len(value.encode("utf-16-le")) <= 8000
    except UnicodeEncodeError:
        return False


def field_check(check, value, section, ordinal, field):
    """Locate an invalid input without echoing the value or original location."""
    try:
        return check(value)
    except ValueError as exc:
        # check messages are fixed except date.fromisoformat's exception;
        # never copy its text, which may contain the input.
        label = "invalid ISO date" if check is day else "invalid decimal"
        raise ValueError(f"{label}: {section}[{ordinal}].{field}") from None


def validate_data(data):
    need(isinstance(data, dict), "expected extracted JSON object")
    need(set(data)=={"request_id","transactions","balances","issues"},"unexpected data keys")
    need(data["request_id"]==REQUEST["request_id"],"request id mismatch")
    for key,sheet in [("transactions","_MMF_TRANSACTIONS"),("balances","_MMF_BALANCES"),("issues","_MMF_ISSUES")]:
        need(isinstance(data[key],list) and len(data[key])<=100000,"row limit")
        for ordinal, row in enumerate(data[key], 1):
            label = f"{key}[{ordinal}]"
            need(isinstance(row,dict) and set(row)==set(SHEETS[sheet]),"invalid row keys: "+label)
            for field in SHEETS[sheet]:
                if not valid_literal(row[field]):
                    raise ValueError("literal trimmed text required: "+label+"."+field)
            for field in ("source_file", "source_page", "source_row"):
                need(row[field] in SOURCES if field=="source_file" else bool(row[field]),
                     "invalid source location: "+label+"."+field)
    covered={row["source_file"] for k in ("transactions","balances","issues") for row in data[k]}
    need(covered==SOURCES,"missing source coverage")
    ids=set(); locations=set(); securities={}; reverse={}
    for ordinal, t in enumerate(data["transactions"], 1):
        tid=t["trade_id"]; loc=tuple(t[k] for k in ("source_file","source_page","source_row"))
        need(tid and tid not in ids and loc not in locations,"duplicate trade id/source")
        ids.add(tid); locations.add(loc)
        sid=t["security_id"]; identity=tuple(t[k] for k in ("security_name","currency","security_type"))
        need(sid and identity[0] and re.fullmatch("[A-Z]{3}",identity[1]),"invalid security identity")
        need(securities.setdefault(sid,identity)==identity,"security id conflict")
        need(reverse.setdefault(identity[:2],sid)==sid,"ambiguous security name/currency")
        for k in ("security_type","account_type","transaction_type"):
            need(t[k] in SCHEMA["enums"][k],"invalid "+k)
        field_check(day,t["trade_date"],"transactions",ordinal,"trade_date")
        if t["settlement_date"]:
            field_check(day,t["settlement_date"],"transactions",ordinal,"settlement_date")
        for k in ("quantity","foreign_amount","yen_amount","fee_foreign","fee_yen"):
            field_check(number,t[k],"transactions",ordinal,k)
    seen=set()
    for ordinal, b in enumerate(data["balances"], 1):
        need(b["security_id"] in securities,"unknown balance security")
        field_check(day,b["as_of"],"balances",ordinal,"as_of")
        need(b["account_type"] in SCHEMA["balance_account_type"],"invalid balance account")
        key=(b["security_id"],b["as_of"],b["account_type"])
        need(key not in seen,"duplicate balance"); seen.add(key)
        for k in ("closing_quantity","prior_quantity","buy_quantity","sell_quantity"):
            field_check(number,b[k],"balances",ordinal,k)
    for ordinal, issue in enumerate(data["issues"], 1):
        need(bool(issue["description"]),f"empty issue: issues[{ordinal}].description")
    need(bool(data["transactions"] or data["issues"]),"empty delivery")
def _literal_workbook_cell(cell):
    # openpyxl represents Excel errors as Python strings too. The native
    # reader admits text and genuinely empty cells, not the Excel error type.
    if cell.value is None:
        return cell.data_type in {"n", "s", "inlineStr"}
    return cell.data_type in {"s", "inlineStr"} and isinstance(cell.value, str)


def _check_physical_coordinates(ws, sheet, width):
    """Require unambiguous physical rows/cells before interpreting values.

    A read-only sheet parser can discard backwards rows or replace an earlier
    cell at the same coordinate. Check the same opened archive member, allowing
    absent row/cell references as inferred by the pinned openpyxl reader.
    """
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    data_tag, row_tag, cell_tag = ns + "sheetData", ns + "row", ns + "c"
    prior = 0
    data = None
    seen_data = False
    # Openpyxl 3.1.5 read-only worksheet source, using its already opened
    # package (not a second pathname lookup that could refer to other bytes).
    with ws._get_source() as stream:
        for event, node in iterparse(stream, events=("start", "end")):
            if event == "start" and node.tag == data_tag:
                need(not seen_data, "ambiguous sheet data " + sheet)
                data = node
                seen_data = True
            elif event == "end" and node.tag == row_tag:
                need(data is not None, "row outside sheet data " + sheet)
                raw = node.get("r")
                need(raw is None or bool(re.fullmatch(r"[0-9]{1,7}", raw)),
                     "invalid physical row " + sheet)
                ordinal = prior + 1 if raw is None else int(raw)
                need(prior < ordinal <= MAX_LEDGER_ROWS_WITH_HEADER,
                     "ambiguous physical row " + sheet)
                prior = ordinal
                column = 0
                for cell in node:
                    need(cell.tag == cell_tag, "invalid physical cell " + sheet)
                    # The reader chooses the first <v> or <is> and can
                    # silently discard a competing literal in the same cell.
                    # Preserve normal rich text and explicit empty cells.
                    value_nodes = cell.findall(ns + "v")
                    inline_nodes = cell.findall(ns + "is")
                    need(len(value_nodes) <= 1 and len(inline_nodes) <= 1
                         and not (value_nodes and inline_nodes)
                         and (not value_nodes or cell.get("t") != "inlineStr")
                         and (not inline_nodes or cell.get("t") == "inlineStr"),
                         "ambiguous physical cell payload " + sheet)
                    # A nested competing text value may be discarded by
                    # openpyxl (last <t> wins in a Text/RichText object).
                    # Allow ordinary plain or ordered rich runs, phonetic
                    # metadata, and an explicitly empty inline string.
                    for value in value_nodes:
                        need(len(value) == 0, "nested physical cell value " + sheet)
                    for inline in inline_nodes:
                        plain = inline.findall(ns + "t")
                        runs = inline.findall(ns + "r")
                        # The reader concatenates plain text before runs,
                        # regardless of physical order. Preserve ordered
                        # mixed literals; reject text moved behind a run.
                        need(len(plain) <= 1
                             and (not plain or not runs
                                  or list(inline).index(plain[0]) < list(inline).index(runs[0]))
                             and all(len(t) == 0 for t in plain),
                             "ambiguous inline cell text " + sheet)
                        for run in runs:
                            tokens = run.findall(ns + "t")
                            need(len(tokens) == 1 and len(tokens[0]) == 0
                                 and len(run.findall(ns + "rPr")) <= 1,
                                 "ambiguous rich cell text " + sheet)
                    previous_column = column
                    ref = cell.get("r")
                    if ref is not None:
                        need(bool(re.fullmatch(r"[A-Za-z]{1,3}[0-9]{1,7}", ref)),
                             "invalid physical cell " + sheet)
                        row_number, column = coordinate_to_tuple(ref)
                        need(row_number == ordinal, "cell outside physical row " + sheet)
                    else:
                        column += 1
                    # The read-only parser also uses the last physical cell
                    # as the row width. A backwards coordinate could silently
                    # omit a preceding nonempty optional field.
                    need(previous_column < column <= width,
                         "ambiguous physical cell " + sheet)
                # Clear consumed data rows to keep footprint bounded.
                node.clear()
                data.remove(node)
            elif event == "end" and node.tag == data_tag:
                data = None
    need(seen_data, "missing sheet data " + sheet)


def _read_ledger_sheet(ws, sheet, heads):
    _check_physical_coordinates(ws, sheet, len(heads))
    declared_rows, declared_columns = ws.max_row, ws.max_column
    if declared_rows is None and declared_columns is None:
        # SpreadsheetML sheet dimensions are optional. Streaming writers
        # may omit them. The required header and actual rows remain bounded.
        max_rows = MAX_LEDGER_ROWS_WITH_HEADER
        outside = "rows outside ledger bounds " + sheet
    else:
        need(type(declared_rows) is int and 1 <= declared_rows <= MAX_LEDGER_ROWS_WITH_HEADER
             and declared_columns == len(heads), "invalid dimensions " + sheet)
        max_rows = declared_rows
        outside = "rows outside declared dimensions " + sheet
    # A saved dimension never determines where parsing stops.
    ws.reset_dimensions()
    rows = ws.iter_rows()
    try:
        header = next(rows, ())
        need([c.value for c in header] == heads
             and all(_literal_workbook_cell(c) for c in header), "header mismatch " + sheet)
        parsed = []
        for ordinal, cells in enumerate(rows, start=2):
            need(ordinal <= max_rows and len(cells) <= len(heads), outside)
            need(all(_literal_workbook_cell(c) for c in cells), "literal text required")
            if any(c.value for c in cells):
                values = [c.value or "" for c in cells]
                values.extend([""] * (len(heads) - len(values)))
                parsed.append(dict(zip(heads, values, strict=True)))
        return parsed
    finally:
        rows.close()


def _check_workbook_registration(archive):
    """Reject physical registrations hidden by reader dict/set projection."""
    # Use the same workbook-part selection and relationship path as pinned
    # openpyxl; do not assume every XLSX uses xl/workbook.xml.
    types = fromstring(archive.read(ARC_CONTENT_TYPES))
    manifest = Manifest.from_tree(types)
    part = _find_workbook_part(manifest).PartName[1:]
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rel_ns = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    relation_id = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    # Excel starts with the package's officeDocument relationship, while
    # openpyxl chooses the workbook via content types. Refuse two different
    # registrations even when the read-only parser can interpret one of them.
    workbook_types = {XLTM, XLTX, XLSM, XLSX}
    ct_ns = "{http://schemas.openxmlformats.org/package/2006/content-types}"
    need(types.tag == ct_ns + "Types", "invalid content type registration")
    overrides = types.findall(ct_ns + "Override")
    defaults = types.findall(ct_ns + "Default")
    workbook_overrides = [x for x in overrides if x.get("ContentType") in workbook_types]
    if workbook_overrides:
        need(len(workbook_overrides) == 1
             and workbook_overrides[0].get("PartName") == "/" + part
             and sum(x.get("PartName") == "/" + part for x in overrides) == 1,
             "ambiguous workbook content type registration")
    else:
        # Preserve the pinned reader's legacy XML default route only when it
        # actually applies to the selected part, without a conflicting default.
        extension = posixpath.splitext(part)[1].lstrip(".").lower()
        part_defaults = [x for x in defaults if x.get("Extension", "").lower() == extension]
        need(len(part_defaults) == 1 and part_defaults[0].get("ContentType") in workbook_types
             and len({x.get("ContentType") for x in defaults} & workbook_types) == 1
             and not any(x.get("PartName") == "/" + part for x in overrides),
             "ambiguous workbook content type registration")
    root = fromstring(archive.read(ARC_ROOT_RELS))
    need(root.tag == rel_ns + "Relationships", "invalid root relationship registration")
    root_rels = root.findall(rel_ns + "Relationship")
    root_ids = [r.get("Id") for r in root_rels]
    need(all(root_ids) and len(root_ids) == len(set(root_ids)),
         "ambiguous root relationship registration")
    office_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
    documents = [r for r in root_rels if r.get("Type") == office_type]
    need(len(documents) == 1 and documents[0].get("TargetMode") in (None, "Internal"),
         "ambiguous root workbook relationship")
    doc = documents[0]
    target = doc.get("Target", "")
    need(bool(target) and not target.startswith("//")
         and not any(c in target for c in "\\?#")
         and posixpath.normpath(target.lstrip("/")) == part,
         "root workbook relationship mismatch")
    workbook = fromstring(archive.read(part))
    need(workbook.tag == ns + "workbook", "invalid workbook registration")
    containers = workbook.findall(ns + "sheets")
    need(len(containers) == 1, "ambiguous workbook sheet registration")
    names, reserved, ids, sheet_rels = set(), set(), set(), set()
    reserved_rels = set()
    for sheet in containers[0].findall(ns + "sheet"):
        name, raw_id, rel = sheet.get("name"), sheet.get("sheetId"), sheet.get(relation_id)
        need(bool(name) and name not in names and raw_id is not None
             and bool(re.fullmatch("[0-9]{1,10}", raw_id))
             and 0 < int(raw_id) <= 4294967295 and int(raw_id) not in ids
             and bool(rel) and rel not in sheet_rels, "ambiguous workbook sheet registration")
        names.add(name); ids.add(int(raw_id)); sheet_rels.add(rel)
        if name.upper().startswith("_MMF_"):
            need(name.upper() not in reserved, "ambiguous workbook sheet registration")
            reserved.add(name.upper())
            reserved_rels.add(rel)
    relationships = fromstring(archive.read(get_rels_path(part)))
    need(relationships.tag == rel_ns + "Relationships", "invalid workbook relationship registration")
    rel_ids = set()
    for relation in relationships.findall(rel_ns + "Relationship"):
        rel = relation.get("Id")
        need(bool(rel) and rel not in rel_ids, "ambiguous workbook relationship registration")
        rel_ids.add(rel)
    need(sheet_rels <= rel_ids, "missing workbook sheet relationship")
    # Resolve via the same pinned reader used to interpret individual sheets.
    # Distinct relationship IDs must not point at the same physical member.
    resolved = {item.Id: item for item in get_dependents(archive, get_rels_path(part))}
    targets = set()
    members = set(archive.namelist())
    for rel in sheet_rels:
        item = resolved[rel]
        need(item.TargetMode in (None, "Internal") and item.target in members
             and item.target not in targets, "ambiguous workbook sheet target")
        targets.add(item.target)
        if rel in reserved_rels:
            # The general reader interprets many non-chartsheet relationships
            # as a worksheet. A ledger must be registered as a real worksheet.
            need(item.Type ==
                 "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                 "invalid ledger worksheet relationship type")
            worksheet_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
            override = [x for x in overrides if x.get("PartName") == "/" + item.target]
            if override:
                valid_type = len(override) == 1 and override[0].get("ContentType") == worksheet_type
            else:
                extension = posixpath.splitext(item.target)[1].lstrip(".").lower()
                fallback = [x for x in defaults if x.get("Extension", "").lower() == extension]
                valid_type = len(fallback) == 1 and fallback[0].get("ContentType") == worksheet_type
            need(valid_type, "invalid ledger worksheet content type")
            # Inspect just the physical root, not an extra full in-memory parse.
            with archive.open(item.target) as stream:
                root_node = next(iterparse(stream, events=("start",)), (None, None))[1]
                need(root_node is not None and root_node.tag == ns + "worksheet",
                     "invalid ledger worksheet root")


def check_unique_package_members(stream):
    """Reject ambiguous exact ZIP and workbook registrations before interpretation."""
    stream.seek(0)
    with ZipFile(stream) as archive:
        names = archive.namelist()
        need(len(names) == len(set(names)), "duplicate workbook package member")
        _check_workbook_registration(archive)
    stream.seek(0)


def read_workbook(path):
    # Package inspection and worksheet parsing share the same opened file.
    # Nonblocking regular-file admission avoids a FIFO/device masquerading
    # as a delivery. A same-inode in-place change is not a stable workbook.
    flags = os.O_RDONLY | getattr(os, "O_BINARY", 0) | getattr(os, "O_NONBLOCK", 0)
    def stamp(value):
        return (value.st_dev, value.st_ino, value.st_mode, value.st_size,
                value.st_mtime_ns, value.st_ctime_ns)
    with os.fdopen(os.open(path, flags), "rb") as stream:
        before = os.fstat(stream.fileno())
        need(stat.S_ISREG(before.st_mode) and before.st_size > 0, "invalid delivery file")
        check_unique_package_members(stream)
        w=load_workbook(stream,data_only=False,read_only=True)
        try:
            need({s for s in w.sheetnames if s.upper().startswith("_MMF_")}==set(SHEETS),"reserved sheet mismatch")
            data={}
            for sheet,heads in SHEETS.items():
                data[sheet] = _read_ledger_sheet(w[sheet], sheet, heads)
            meta=data.pop("_MMF_SCHEMA")
            need(len(meta)==3 and len({r["key"] for r in meta})==3,"metadata mismatch")
            m={r["key"]:r["value"] for r in meta}
            need(m=={"schema_id":SCHEMA["schema_id"],"schema_version":SCHEMA["version"],"request_id":REQUEST["request_id"]},"metadata mismatch")
            result={"request_id":m["request_id"],"transactions":data["_MMF_TRANSACTIONS"],"balances":data["_MMF_BALANCES"],"issues":data["_MMF_ISSUES"]}
            validate_data(result)
        finally: w.close()
        need(stamp(before) == stamp(os.fstat(stream.fileno())), "delivery file changed")
        return result

def preview_shape_report(data):
    """Describe field-level C# preview candidates, not reconciliation or tax acceptance."""
    def positive(value):
        return bool(value) and Decimal(value) > 0

    def explicit_zero(value):
        return bool(value) and Decimal(value) == 0

    eligible = sum(
        row["security_type"] == "MMF"
        and row["currency"] in ("USD", "AUD")
        and row["account_type"] in ("GENERAL", "SPECIFIC")
        and row["transaction_type"] in ("BUY", "SELL", "REINVEST")
        # validate_data already checks exact ISO syntax. A reversed supplied
        # date is retained as source data, but is not a calculation candidate.
        and (not row["settlement_date"] or row["settlement_date"] >= row["trade_date"])
        and positive(row["quantity"])
        and positive(row["foreign_amount"])
        and (not row["yen_amount"] or positive(row["yen_amount"]))
        and explicit_zero(row["fee_foreign"])
        and explicit_zero(row["fee_yen"])
        for row in data["transactions"]
    )
    balances = sum(
        row["account_type"] == "ALL"
        and all(row[key] != "" for key in ("closing_quantity", "buy_quantity", "sell_quantity"))
        for row in data["balances"]
    )
    return {
        "format": "PASS",
        "eligible_trade_rows": eligible,
        "review_trade_rows": len(data["transactions"]) - eligible,
        "candidate_balance_rows": balances,
        "review_balance_rows": len(data["balances"]) - balances,
        "explicit_issue_rows": len(data["issues"]),
        "balance_reconciliation": "NOT_RUN",
        "csharp": "NOT_RUN",
        "tax": "NOT_VERIFIED",
    }


if __name__=="__main__":
    parser = argparse.ArgumentParser(description="Check literal ledger format without tax verification.")
    parser.add_argument("delivery", type=Path)
    parser.add_argument("--explain-preview", action="store_true",
                        help="report field-level candidates without computing balances or tax")
    args = parser.parse_args()
    result = read_workbook(args.delivery)
    if args.explain_preview:
        print(json.dumps(preview_shape_report(result), sort_keys=True))
    else:
        print("FORMAT_PASS; transactions=",len(result["transactions"]),"; unresolved=",len(result["issues"]),"; NOT_TAX_VERIFIED")
