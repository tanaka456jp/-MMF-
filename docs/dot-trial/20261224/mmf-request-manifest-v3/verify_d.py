"""Independent contract model uses actual synthetic ZIP bytes, not .NET ZIP runtime."""
from pathlib import Path
import io,json,hashlib,re,uuid,zipfile,itertools,warnings,tempfile,shutil,subprocess
from collections import Counter
warnings.filterwarnings('ignore', category=UserWarning, module='zipfile')
root=Path(__file__).resolve().parent
src=root.parent/'mmf-request-manifest-20261224'
patch=src/'CANDIDATE.patch'
assert hashlib.sha256(patch.read_bytes()).hexdigest()=='ba14843f526baa381beda92a3c319abf84400b7f57efdf4de01491bcb7ad4d41'
def blob(p):
 b=p.read_bytes();return hashlib.sha1(f'blob {len(b)}\0'.encode()+b).hexdigest()
expect={'Mmf.Core/RequestReference.cs':'4220eef92313b481f1a68ca8bb7e2310f8124167','Mmf.Tests/Program.cs':'a127225f1715e5ceaf8c6fe21a62b73283edc174','Mmf.Tests/RequestReferenceChecks.cs':'bb082ae09a39ed5f2de801cafd3b6c9e856f5a79'}
assert blob(src/'base/desktop/Mmf.Core/RequestReference.cs')=='a24b18fb36049b147b209dcefe97335345f96ab0'
assert blob(src/'base/desktop/Mmf.Tests/Program.cs')=='e2ad9e5d5b0dc3f00e569bb72cdc4859651e15f7'
with tempfile.TemporaryDirectory(dir=root) as d:
 r=Path(d)/'clean';shutil.copytree(src/'base',r)
 subprocess.run(['git','apply','--check',patch],cwd=r,check=True)
 subprocess.run(['git','apply',patch],cwd=r,check=True)
 for file,expected in expect.items():assert blob(r/'desktop'/file)==blob(src/'candidate/desktop'/file)==expected
c=(src/'candidate/desktop/Mmf.Core/RequestReference.cs').read_text()
t=(src/'candidate/desktop/Mmf.Tests/RequestReferenceChecks.cs').read_text()
p=(src/'candidate/desktop/Mmf.Tests/Program.cs').read_text()
markers=['paths.ToFrozenSet(StringComparer.Ordinal)','Distinct(StringComparer.OrdinalIgnoreCase)','manifest.Length>0 && manifest.Length<=2_000_000','var json=new byte[(int)manifest.Length]','Need(got>0','Need(stream.ReadByte()==-1','new MemoryStream(json,writable:false)','JsonDocument.Parse(bounded)','UniqueObject(root)','UniqueObject(row)','Need(requestId?.Length==36','Guid.TryParseExact(requestId,"D",out var id) && id!=Guid.Empty','\\Asources/[0-9]{4}\\.(pdf|xlsx|xls|csv|png|jpg|jpeg)\\z','\\A[A-F0-9]{64}\\z','StartsWith("sources/",StringComparison.OrdinalIgnoreCase)','SetEquals(paths)']
assert all(m in c for m in markers)
assert 'RequestReferenceChecks.Run(Check);' in p and 'static void Check(bool value,string name)' in p
assert 'FileMode.CreateNew' in t and 'if(owned)File.Delete(p)' in t
assert all(x in t for x in ('duplicate request id','case alias request id','duplicate archive path','duplicate source hash','unlisted case alias source','request id trailing newline','request id leading space','empty request identity','noncanonical source name','request manifest UTF-8 BOM compatibility'))
def jd(x):return json.dumps(x,ensure_ascii=True,separators=(',',':'))
class Obj(list):pass
def mk_manifest(id,rows,**extras):return jd(dict(schema_id='securities-ledger',schema_version='1.0',request_id=id,sources=rows,**extras))
def row(name,data):return dict(archive_path=name,original_name='合成・資料'+name[-4:],sha256=hashlib.sha256(data).hexdigest().upper(),bytes=len(data))
id='1c18bd58-9b13-4577-a199-cc9276d7af2b';empty='0'*8+'-'+('0'*4+'-')*3+'0'*12
extras=[(n,b'not real') for n in ['LedgerSchema_v1.json','LedgerGenerationRules.md','LedgerGenerator.py','LedgerValidator.py','LedgerTemplate_v1.xlsx','prompt.txt']]
def create(m, entries, compress):
 b=io.BytesIO()
 with zipfile.ZipFile(b,'w',compression=compress) as z:
  for n,v in [('request.json',m.encode()),*entries]:z.writestr(n,v)
 return b.getvalue()
def to_obj(o,v2):
 assert isinstance(o,Obj)
 if v2:assert len(set(n.upper() for n,v in o))==len(o)
 return dict(o)
def read(raw,v2):
 try:
  assert 0<len(raw)<=220000000
  with zipfile.ZipFile(io.BytesIO(raw)) as z:
   names=z.namelist()
   assert len(names)<=110 and len(names)==len(set(n.upper() if v2 else n for n in names))
   entry=z.getinfo('request.json');assert 0<entry.file_size<=2000000
   with z.open(entry) as f:
    data=f.read(entry.file_size);assert len(data)==entry.file_size and f.read(1)==b''
   q=to_obj(json.loads(data,object_pairs_hook=Obj),v2)
   assert q['schema_id']=='securities-ledger' and q['schema_version']=='1.0'
   s=q['request_id']; assert isinstance(s,str)
   if v2:assert len(s)==36
   assert re.fullmatch(r'[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}',s.strip())
   got=uuid.UUID(s.strip())
   if v2:assert got.int
   rows=q['sources'];assert type(rows)==list and 1<=len(rows)<=100
   paths=set();total=0
   for r in rows:
    r=to_obj(r,v2);name=r['archive_path'];hash=r['sha256'];size=r['bytes']
    def strict(pattern,s):return re.fullmatch(pattern,s) if v2 else re.match(pattern+r'$',s)
    assert strict(r'sources/[0-9]{4}\.(pdf|xlsx|xls|csv|png|jpg|jpeg)',name) and name not in paths
    assert type(size)==int and 0<size<=100000000 and total+size<=200000000 and strict(r'[A-F0-9]{64}',hash)
    paths.add(name);total+=size
    inf=z.getinfo(name);assert inf.file_size==size
    data=z.read(inf);assert len(data)==size and hashlib.sha256(data).hexdigest().upper()==hash
   assert {x for x in names if (x.lower() if v2 else x).startswith('sources/')}==paths
   return (got,frozenset(paths) if v2 else paths)
 except (AssertionError,KeyError,TypeError,ValueError,AttributeError,IndexError,zipfile.BadZipFile,RuntimeError):return None
data=b'only synthetic!'
stats=Counter();kinds=Counter()
def exercise(tag,m,entries,want,old=None):
 for compress in [zipfile.ZIP_STORED,zipfile.ZIP_DEFLATED]:
  raw=create(m,entries,compress)
  result=read(raw,True);prior=read(raw,False)
  assert bool(result)==want,(tag,result,want)
  if old is not None:assert bool(prior)==old,(tag,prior,old)
  if result:
   paths=result[1];original=frozenset(paths)
   try:paths.add('sources/9901.pdf');raise AssertionError('mutability')
   except AttributeError:pass
   assert paths==original
  stats['total']+=1;stats['new_accept' if result else 'new_reject']+=1
  if prior and not result:stats['old_wrong_accept']+=1
  kinds[tag]+=1
extensions=['pdf','xlsx','xls','csv','png','jpg','jpeg']
for ext,num in itertools.product(extensions,[1,2,9,100]):
 es=[(f'sources/{j+1:04}.{ext}',data+str(j).encode()) for j in range(num)]
 rows=[row(n,b) for n,b in es]
 exercise('normal-generated',mk_manifest(id,rows),extras+es,True,True)
 exercise('normal-bom',chr(0xFEFF)+mk_manifest(id,rows),extras+es,True,True)
 exercise('normal-uppercase-id',mk_manifest(id.upper(),rows),extras+es,True,True)
 # duplicate key on consumed root; escaped spelling unescapes identically
 for alias in ['request_id','REQUEST_ID','request_\\u0069d']:
  m=mk_manifest(id,rows)
  m=m[:1]+'"' + alias + '":'+jd('00000000-0000-0000-0000-000000000002')+','+m[1:]
  exercise('duplicate-root',m,es,False,True)
 for field in ['archive_path','sha256','bytes','original_name']:
  m=mk_manifest(id,rows)
  obj=rows[0]
  for field_alias in [field,field.upper()]:
   text='"'+field_alias+'":'+jd(obj[field])+','
   m2=m.replace(jd(obj),'{'+text+jd(obj)[1:],1)
   exercise('duplicate-row',m2,es,False,True)
 exercise('source-member-case-duplicate',mk_manifest(id,rows),es+[(es[0][0].upper(),es[0][1])],False,True)
 exercise('unlisted-case-source',mk_manifest(id,rows),es+[('SOURCES/9999.'+ext,b'fake')],False,True)
 exercise('manifest-case-duplicate',mk_manifest(id,rows),es+[('REQUEST.JSON',b'other')],False,True)
 for value in [id+'\n',' '+id,id+'\t',id+'\r\n',id+'\u00a0',empty]:
  exercise('noncanonical-id',mk_manifest(value,rows),es,False,True)
 badname=es[0][0]+'\n';badrow=[row(badname,es[0][1]),*rows[1:]]
 exercise('source-newline',mk_manifest(id,badrow),[(badname,es[0][1]),*es[1:]],False,True)
 for alt in [rows[0]['sha256']+'\n', rows[0]['sha256'].lower(), 'F'*64]:
  br=[dict(rows[0],sha256=alt),*rows[1:]]
  exercise('bad-hash',mk_manifest(id,br),es,False)
 exercise('content-mismatch',mk_manifest(id,rows),[(es[0][0],b'Z'*len(es[0][1])),*es[1:]],False,False)
 if num==1:
  m=mk_manifest(id,rows)
  exercise('manifest-limit-exact',m+' '*(2000000-len(m)),es,True,True)
  exercise('manifest-limit-plus-one',m+' '*(2000001-len(m)),es,False,False)
  exercise('entry-count-limit-plus-one',m,es+[(f'Other{j}',b'X') for j in range(109)],False,False)
  exercise('empty-manifest','',es,False,False)
evidence=dict(review='REVIEWED_LIMITED_REQUEST_REFERENCE_SCOPE',parent='2c099a90',patch=hashlib.sha256(patch.read_bytes()).hexdigest(),pins=expect,tests=dict(stats),categories=dict(kinds),limitations=['Python ZIP contract model with genuine generated synthetic ZIP byte streams; not .NET ZipArchive','No complete ZIP parser / CRC / archive signing / original authenticity claims','Malformed compressed declared length check source-reviewed, native ZIP runtime NOT_RUN','C# build/test NOT_RUN','FrozenSet .NET API semantics source-reviewed, execution NOT_RUN'],no_external_writes=True)
(root/'D_V3.json').write_text(json.dumps(evidence,indent=2)+'\n'); print(json.dumps(evidence))
