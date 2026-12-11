"""Synthetic-only end-to-end test of the exact files emitted by the C# application."""
import json, subprocess, sys, tempfile, zipfile, hashlib
from pathlib import Path

repo=Path(__file__).resolve().parents[2]
project=repo/"desktop/Mmf.Tests"
def dotnet(*args):
    subprocess.run(["dotnet","run","--project",str(project),"-c","Release","--no-build","--",*map(str,args)],check=True)
with tempfile.TemporaryDirectory() as tmp:
    root=Path(tmp)
    source=root/"synthetic.csv"
    pack=root/"request.zip"
    dotnet("--make-exchange-fixture",source,pack)
    unpack=root/"request"
    with zipfile.ZipFile(pack) as z:
        z.extractall(unpack)
    request=json.loads((unpack/"request.json").read_text(encoding="utf-8"))
    entry=request["sources"][0]
    assert hashlib.sha256((unpack/entry["archive_path"]).read_bytes()).hexdigest().upper()==entry["sha256"]
    schema=json.loads((unpack/"LedgerSchema_v1.json").read_text(encoding="utf-8"))
    def row(sheet,values): return dict(zip(schema["sheets"][sheet],values,strict=True))
    tx=row("_MMF_TRANSACTIONS",["t1","s1","Synthetic MMF","MMF","GENERAL","2025-01-06","","BUY","USD","100","100","","0","0",entry["archive_path"],"sheet1","1",""])
    bal=row("_MMF_BALANCES",["s1","2025-03-31","ALL","100","0","100","0",entry["archive_path"],"sheet1","2"])
    extracted=unpack/"extracted.json"
    data={"request_id":request["request_id"],"transactions":[tx],"balances":[bal],"issues":[]}
    extracted.write_text(json.dumps(data),encoding="utf-8")
    result=unpack/"delivery.xlsx"
    subprocess.run([sys.executable,str(unpack/"LedgerGenerator.py"),str(extracted),str(result)],check=True)
    subprocess.run([sys.executable,str(unpack/"LedgerValidator.py"),str(result)],check=True)
    dotnet("--verify-exchange-fixture",result,pack)
    data["request_id"]="wrong-request"
    extracted.write_text(json.dumps(data),encoding="utf-8")
    assert subprocess.run([sys.executable,str(unpack/"LedgerGenerator.py"),str(extracted),str(unpack/"bad.xlsx")]).returncode!=0
    assert not (unpack/"bad.xlsx").exists()
    print("MMF_EXCHANGE_ROUNDTRIP=PASS")
