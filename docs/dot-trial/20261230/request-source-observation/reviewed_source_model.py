"""Synthetic two-observation evidence publication model, no CLR claim."""
import io,hashlib,zipfile,tempfile,json,itertools,os
from pathlib import Path
BLOCK=81920
def digest(b):return hashlib.sha256(b).hexdigest().upper()
def bounded(src,dst,expected,remaining):
    if not 0<expected<=100_000_000 or expected>remaining:raise ValueError('bound')
    h=hashlib.sha256();count=0
    while (b:=src.read(BLOCK)):
        if len(b)>expected-count:raise ValueError('growth')
        if dst is not None:dst.write(b)
        h.update(b);count+=len(b)
    if count!=expected:raise ValueError('shrink')
    return h.hexdigest().upper(),count
def review_copy(src,out,expected,remaining,before_copy=lambda:None):
    seen=bounded(src,None,expected,remaining)
    before_copy();src.seek(0)
    got=bounded(src,out,expected,remaining)
    if got!=seen:raise ValueError('changed')
    return got
with tempfile.TemporaryDirectory() as tmp:
    root=Path(tmp);source=root/'source.csv';stage=root/'stage.zip';dest=root/'final.zip'
    accepted=held=old_wrong=0
    for n,variant in itertools.product((1,7,8191,81920,81921,200000),('stable','full','torn','grow','shrink')):
        old=bytes(i%251 for i in range(n))
        altered=bytes((i+1)%251 for i in range(n))
        new={'stable':old,'full':altered,'torn':old[:n//2]+altered[n//2:],'grow':old+b'x','shrink':old[:-1]}[variant]
        source.write_bytes(old)
        try:
            with source.open('rb',buffering=0) as f, zipfile.ZipFile(stage,'w') as z:
                with z.open('sources/0001.csv','w') as o:
                    h,c=review_copy(f,o,n,n,before_copy=lambda:source.write_bytes(new))
                z.writestr('request.json',json.dumps({'sha256':h,'bytes':c}))
            os.link(stage,dest)
            assert variant=='stable'
            with zipfile.ZipFile(dest) as z:
                data=z.read('sources/0001.csv');meta=json.loads(z.read('request.json'))
                assert data==old and meta=={'sha256':digest(data),'bytes':len(data)}
            accepted+=1;dest.unlink()
        except ValueError:
            assert variant!='stable' and not dest.exists()
            held+=1
        finally:
            stage.unlink(missing_ok=True)
    assert (accepted,held)==(6,24)
    print('actual staged ZIP stable accepted 6, changed full/torn/size rejected before publication 24')
    # Same-length verified two observations can still be a repeated torn byte stream.
    composite=b'AAABBB';src=io.BytesIO(composite);out=io.BytesIO()
    assert review_copy(src,out,6,6)==(digest(composite),6)
    print('identical two observations cannot authenticate provenance, explicit limitation')
