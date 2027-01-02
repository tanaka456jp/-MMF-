import re,unicodedata,sqlite3
from itertools import product
D=lambda s:' '.join(unicodedata.normalize('NFKC',s).strip().upper().split())
def old(doc,p):return D(doc),D(p)
def new(doc,p):
 if not all(c in '0123456789０１２３４５６７８９PpＰｐ.． 　' for c in p):return None
 n=D(p)
 if n.startswith('P.'):n=n[2:]
 elif n.startswith('P'):n=n[1:]
 n=n.lstrip(' ')
 if not re.fullmatch('[0-9]{1,32}',n):return None
 n=n.lstrip('0')
 return ('/'.join(x.strip() for x in D(doc).split('/')),n) if n else None
base=[('Fiction / source','P. 006'),('Fiction / source','19'),('Fiction / source','30')]
db=sqlite3.connect(':memory:');db.execute('CREATE TABLE fiction(seq INTEGER PRIMARY KEY,d TEXT,p TEXT)')
counts=[0,0,0,0]
for doc,p in product(['Fiction/source','fiction / source','ＦＩＣＴＩＯＮ／ＳＯＵＲＣＥ','other'], ['06','P.６','p０００６','００１９','P. ３０','p 031','００００３２','P. 000','P.⑲','P.¹⁹','P.\t19','19-20','000000000000000000000000000000001','A19','','31']):
 db.execute('DELETE FROM fiction');db.executemany('INSERT INTO fiction VALUES(?,?,?)',[(n,*v) for n,v in enumerate(base+[(doc,p)])]);rows=db.execute('SELECT d,p FROM fiction ORDER BY seq').fetchall()
 def ok(fn):a=[fn(*x) for x in rows];return None not in a and len(set(a))==len(a)
 before,after=ok(old),ok(new)
 counts[(0 if before and not after else 1 if not before and not after else 2 if before and after else 3)]+=1
 assert after==(new(doc,p) is not None and new(doc,p) not in [new(*x) for x in base])
assert counts[3]==0
print('source-based physical synthetic SQLite locator rows, old wrong admit/new HOLD, already HOLD, unchanged valid, newly admitted',counts)
