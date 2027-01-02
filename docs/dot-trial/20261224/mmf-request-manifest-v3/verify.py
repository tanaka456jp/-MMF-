"""Real in-memory ZIP/JSON inputs; C# acceptance is modeled, not executed."""
from io import BytesIO
from zipfile import ZipFile, ZIP_DEFLATED
from hashlib import sha256
import json,uuid,re,itertools,sys
from pathlib import Path
root=Path(__file__).resolve().parent
old=(root/'base/desktop/Mmf.Core/RequestReference.cs').read_text()
new=(root/'candidate/desktop/Mmf.Core/RequestReference.cs').read_text()
for needle in ('JsonDocument.Parse(stream)','Distinct(StringComparer.Ordinal)','SourcePaths=paths;'):
    assert needle in old
for needle in ('ToFrozenSet(StringComparer.Ordinal)','UniqueObject(root)','UniqueObject(row)','stream.ReadByte()==-1','Distinct(StringComparer.OrdinalIgnoreCase)','id!=Guid.Empty','StartsWith("sources/",StringComparison.OrdinalIgnoreCase)'):
    assert needle in new
body=b'synthetic source only'
hash=sha256(body).hexdigest().upper()
good_id=str(uuid.UUID(int=2))
def encode(pairs):
    return '{'+','.join(json.dumps(k)+':'+v for k,v in pairs)+'}'
def row(name,extras=()):
    return encode(list(extras)+[('archive_path',json.dumps(name)),('original_name','"Synthetic"'),('sha256',json.dumps(hash)),('bytes',str(len(body)))])
def manifest(rows,extras=(),ident=good_id):
    return encode(list(extras)+[('schema_id','"spec"'),('schema_version','"v1"'),('request_id',json.dumps(ident)),('sources','['+','.join(rows)+']')])
def zip_bytes(text,items):
    b=BytesIO()
    with ZipFile(b,'w',ZIP_DEFLATED) as z:
        z.writestr('request.json',text)
        for name in items:z.writestr(name,body)
    return b.getvalue()
def load(b,new):
    def obj(pairs):
        if new and len({k.casefold() for k,v in pairs})!=len(pairs):raise ValueError()
        return dict(pairs)
    try:
        with ZipFile(BytesIO(b)) as z:
            names=z.namelist()
            if len(set(x.casefold() if new else x for x in names))!=len(names):return False
            info=z.getinfo('request.json'); data=z.read(info)
            if not 0<len(data)<=2_000_000 or (new and len(data)!=info.file_size):return False
            d=json.loads(data,object_pairs_hook=obj)
            if d['schema_id']!='spec' or d['schema_version']!='v1' or (new and not (len(d['request_id'])==36 and uuid.UUID(d['request_id'].strip()).int)):return False
            paths=set()
            for r in d['sources']:
                p=r['archive_path']
                if not (re.fullmatch(r'sources/[0-9]{4}\.(pdf|xlsx|xls|csv|png|jpg|jpeg)',p) if new else re.match(r'^sources/[0-9]{4}\.(pdf|xlsx|xls|csv|png|jpg|jpeg)$',p)):return False
                if p in paths:return False
                paths.add(p);raw=z.read(p)
                if len(raw)!=r['bytes'] or sha256(raw).hexdigest().upper()!=r['sha256']:return False
            return paths=={x for x in names if (x.lower() if new else x).startswith('sources/')}
    except (ValueError,KeyError,TypeError):return False
counts=dict(valid=0,wrong_old=0,wrong_new=0)
for extension,n in itertools.product(('pdf','xlsx','xls','csv','png','jpg','jpeg'),(1,2,12,100)):
    paths=[f'sources/{i+1:04d}.{extension}' for i in range(n)]
    for bom in ('','\ufeff'):
        b=zip_bytes(bom+manifest([row(p) for p in paths]),paths)
        assert load(b,False) and load(b,True); counts['valid']+=1
for extension,index in itertools.product(('pdf','xlsx','xls','csv','png','jpg','jpeg'),(1,3,9999)):
    p=f'sources/{index:04d}.{extension}'; normal=row(p)
    cases=[
        (manifest([normal],[('request_id',json.dumps(str(uuid.UUID(int=3))))]),[p]),
        (manifest([normal],[('REQUEST_ID',json.dumps(str(uuid.UUID(int=3))))]),[p]),
        (manifest([row(p,[('archive_path','"sources/8888.csv"')])]),[p]),
        (manifest([row(p,[('sha256',json.dumps('A'*64))])]),[p]),
        (manifest([row(p,[('bytes','100')])]),[p]),
        (manifest([normal]),[p,p.upper()]),
        (manifest([normal]),[p,'SOURCES/8888.csv']),
        (manifest([normal],ident=str(uuid.UUID(int=0))),[p]),
        (manifest([normal],ident=good_id+'\n'),[p]),
        (manifest([normal],ident=' '+good_id),[p]),
        (manifest([row(p+'\n')]),[p+'\n'])]
    for text,paths in cases:
        b=zip_bytes(text,paths)
        assert load(b,False)
        assert not load(b,True)
        counts['wrong_old']+=1
print(json.dumps(counts))
