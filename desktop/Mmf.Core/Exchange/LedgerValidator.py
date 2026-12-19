import json, sys, re, hashlib
from pathlib import Path
from datetime import date
from decimal import Decimal
from openpyxl import load_workbook

ROOT=Path(__file__).resolve().parent
SCHEMA=json.loads((ROOT/"LedgerSchema_v1.json").read_text(encoding="utf-8"))
REQUEST=json.loads((ROOT/"request.json").read_text(encoding="utf-8"))
SHEETS=SCHEMA["sheets"]
SOURCES={x["archive_path"] for x in REQUEST["sources"]}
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
def validate_data(data):
    need(set(data)=={"request_id","transactions","balances","issues"},"unexpected data keys")
    need(data["request_id"]==REQUEST["request_id"],"request id mismatch")
    for key,sheet in [("transactions","_MMF_TRANSACTIONS"),("balances","_MMF_BALANCES"),("issues","_MMF_ISSUES")]:
        need(isinstance(data[key],list) and len(data[key])<=100000,"row limit")
        for row in data[key]:
            need(isinstance(row,dict) and set(row)==set(SHEETS[sheet]),"invalid row keys")
            need(all(isinstance(v,str) and len(v)<=4000 and v==v.strip() for v in row.values()),"literal trimmed text required")
            need(row["source_file"] in SOURCES and bool(row["source_page"]) and bool(row["source_row"]),"invalid source location")
    covered={row["source_file"] for k in ("transactions","balances","issues") for row in data[k]}
    need(covered==SOURCES,"missing source coverage")
    ids=set(); locations=set(); securities={}; reverse={}
    for t in data["transactions"]:
        tid=t["trade_id"]; loc=tuple(t[k] for k in ("source_file","source_page","source_row"))
        need(tid and tid not in ids and loc not in locations,"duplicate trade id/source")
        ids.add(tid); locations.add(loc)
        sid=t["security_id"]; identity=tuple(t[k] for k in ("security_name","currency","security_type"))
        need(sid and identity[0] and re.fullmatch("[A-Z]{3}",identity[1]),"invalid security identity")
        need(securities.setdefault(sid,identity)==identity,"security id conflict")
        need(reverse.setdefault(identity[:2],sid)==sid,"ambiguous security name/currency")
        for k in ("security_type","account_type","transaction_type"):
            need(t[k] in SCHEMA["enums"][k],"invalid "+k)
        day(t["trade_date"])
        if t["settlement_date"]: day(t["settlement_date"])
        for k in ("quantity","foreign_amount","yen_amount","fee_foreign","fee_yen"): number(t[k])
    seen=set()
    for b in data["balances"]:
        need(b["security_id"] in securities,"unknown balance security")
        day(b["as_of"]); need(b["account_type"] in SCHEMA["balance_account_type"],"invalid balance account")
        key=(b["security_id"],b["as_of"],b["account_type"])
        need(key not in seen,"duplicate balance"); seen.add(key)
        for k in ("closing_quantity","prior_quantity","buy_quantity","sell_quantity"): number(b[k])
    need(all(i["description"] for i in data["issues"]),"empty issue")
    need(bool(data["transactions"] or data["issues"]),"empty delivery")
def read_workbook(path):
    w=load_workbook(path,data_only=False,read_only=True)
    try:
        need({s for s in w.sheetnames if s.upper().startswith("_MMF_")}==set(SHEETS),"reserved sheet mismatch")
        data={}
        for sheet,heads in SHEETS.items():
            ws=w[sheet]
            need(ws.max_row<=100001 and ws.max_column==len(heads),"invalid dimensions")
            rows=ws.iter_rows()
            need([c.value for c in next(rows)]==heads,"header mismatch "+sheet)
            parsed=[]
            for cells in rows:
                need(all(c.data_type!="f" and (c.value is None or isinstance(c.value,str)) for c in cells),"literal text required")
                vals=[c.value or "" for c in cells]
                if any(vals): parsed.append(dict(zip(heads,vals)))
            data[sheet]=parsed
        meta=data.pop("_MMF_SCHEMA")
        need(len(meta)==3 and len({r["key"] for r in meta})==3,"metadata mismatch")
        m={r["key"]:r["value"] for r in meta}
        need(m=={"schema_id":SCHEMA["schema_id"],"schema_version":SCHEMA["version"],"request_id":REQUEST["request_id"]},"metadata mismatch")
        result={"request_id":m["request_id"],"transactions":data["_MMF_TRANSACTIONS"],"balances":data["_MMF_BALANCES"],"issues":data["_MMF_ISSUES"]}
        validate_data(result)
        return result
    finally: w.close()
if __name__=="__main__":
    result=read_workbook(sys.argv[1])
    print("FORMAT_PASS; transactions=",len(result["transactions"]),"; unresolved=",len(result["issues"]),"; NOT_TAX_VERIFIED")
