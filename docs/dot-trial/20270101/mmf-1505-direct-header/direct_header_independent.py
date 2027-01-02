"""Independent local SQLite physical text projection; no .NET provider."""
import sqlite3,tempfile,datetime,uuid,hashlib,re
from pathlib import Path
p=Path(__file__).resolve().parent
valid="2026-01-01T01:02:03.0000000+00:00"
times=[valid,valid.replace("+00:00","+09:00"),"bad",valid+" ",valid.replace("2026","0000"),valid.replace("01:02:03","25:02:03")]
def valid_time(raw,enc):
 try:s=raw.decode(enc)
 except (UnicodeError,AttributeError):return False
 if not re.fullmatch(r'\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{7}\+00:00',s):return False
 try:datetime.datetime.fromisoformat(s);return True
 except ValueError:return False
counters=[0,0]
with tempfile.TemporaryDirectory() as td:
 for enc,codec in [('UTF-8','utf-8'),('UTF-16le','utf-16le'),('UTF-16be','utf-16be')]:
  path=Path(td)/(enc+".db");c=sqlite3.connect(path);c.execute(f"PRAGMA encoding='{enc}'")
  for tab in ('work','internal_work','external_work'):
   c.execute(f"CREATE TABLE {tab}(id TEXT PRIMARY KEY,customer TEXT,saved_at TEXT,start_day TEXT,end_day TEXT,trade_count INT,payload BLOB,digest TEXT)")
   for ts in times:
    ident=str(uuid.uuid4());body=b'synthetic';dg=hashlib.sha256(body).hexdigest().upper()
    c.execute(f"INSERT INTO {tab} VALUES(?,?,?,?,?,?,?,?)",(ident,"架空",ts,"2026-01-01","2026-12-31",1,body,dg))
   c.commit()
   before=tuple(c.iterdump());r=sqlite3.connect(f'file:{path}?mode=ro',uri=True)
   for row in r.execute(f"SELECT CAST(id AS BLOB),CAST(customer AS BLOB),CAST(saved_at AS BLOB),start_day,end_day,trade_count,payload,digest FROM {tab}"):
    assert row[1].decode(codec)=="架空" and hashlib.sha256(row[6]).hexdigest().upper()==row[7]
    if valid_time(row[2],codec):counters[0]+=1
    else:counters[1]+=1
   r.close();assert tuple(c.iterdump())==before
  c.close()
print("physical SQLite new header model canonical retained / malformed HOLD",counters,"(prior header-less body all admitted)")
