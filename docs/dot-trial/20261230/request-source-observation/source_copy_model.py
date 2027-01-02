"""Independent synthetic stream/ZIP binding model; no CLR execution."""
from pathlib import Path
import hashlib,io,json,zipfile,tempfile,itertools
BLOCK=81920
def digest(b):return hashlib.sha256(b).hexdigest().upper()
def bounded(src,dst,expected,remaining):
    if not 0<expected<=100_000_000 or expected>remaining: raise ValueError('bound')
    count=0;h=hashlib.sha256()
    while (b:=src.read(BLOCK)):
        if len(b)>expected-count: raise ValueError('growth')
        dst.write(b);h.update(b);count+=len(b)
    if count!=expected: raise ValueError('shrink')
    return h.hexdigest().upper(),count
class Sequential:
    def __init__(self,value,chunk):self.s=io.BytesIO(value);self.chunk=chunk;self.calls=0
    def read(self,n):self.calls+=1;return self.s.read(min(n,self.chunk))
def normal_package(path,body,chunk):
    with zipfile.ZipFile(path,'w') as z:
        with z.open('sources/0001.csv','w') as out:
            observed=bounded(Sequential(body,chunk),out,len(body),len(body))
        z.writestr('request.json',json.dumps({'sha256':observed[0],'bytes':observed[1]}))
    with zipfile.ZipFile(path) as z:
        b=z.read('sources/0001.csv');m=json.loads(z.read('request.json'))
        assert len(b)==m['bytes'] and digest(b)==m['sha256'] and b==body
with tempfile.TemporaryDirectory() as tmp:
    p=Path(tmp)/'source.csv'; old_false=0;new_valid=0;new_bound=0
    for size,chunk,delta in itertools.product((1,7,8191,81920,81921,200000),(1,97,4093,81920),(-1,0,1,31)):
        a=bytes((i%251 for i in range(size)));b=bytes(((i+1)%251 for i in range(max(0,size+delta))))
        p.write_bytes(a)
        # Deterministic model of a source mutation after first digest pass.
        h=digest(p.read_bytes());expected=p.stat().st_size;p.write_bytes(b)
        with zipfile.ZipFile(Path(tmp)/'old.zip','w') as z:
            z.write(p,'sources/0001.csv');z.writestr('request.json',json.dumps({'sha256':h,'bytes':p.stat().st_size}))
        with zipfile.ZipFile(Path(tmp)/'old.zip') as z:
            actual=z.read('sources/0001.csv');m=json.loads(z.read('request.json'))
            old_false+=digest(actual)!=m['sha256'] or len(actual)!=m['bytes']
        stage=io.BytesIO()
        try:
            h2,n=bounded(Sequential(b,chunk),stage,expected,expected)
            assert delta==0 and h2==digest(stage.getvalue()) and n==len(b)
            new_valid+=1
        except ValueError:
            assert delta!=0 and len(stage.getvalue())<=expected
            new_bound+=1
        if delta==0:normal_package(Path(tmp)/'new.zip',a,chunk)
    assert (old_false,new_valid,new_bound)==(96,24,72)
    print('old inconsistent archives',old_false,'same-length byte-consistent',new_valid,'changed length rejected',new_bound,'normal actual ZIP 24')
    for expected,remaining in [(0,5),(-1,5),(100000001,200000000),(2,1),(1,0)]:
        out=io.BytesIO()
        try:bounded(Sequential(b'x',1),out,expected,remaining)
        except ValueError:assert not out.getvalue()
        else:raise AssertionError('bound')
    print('invalid limit controls 5/5')
