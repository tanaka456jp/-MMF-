"""Actual synthetic template swap between physical/read-only check and normal
materialization. Only tests snapshot contract; no claims of current path custody.
"""
import pathlib,tempfile,shutil,json,hashlib,subprocess,sys
from openpyxl import Workbook,load_workbook
ROOT=pathlib.Path(__file__).resolve().parents[1];tools=ROOT/'mmf-jan2-root';schema=json.loads((tools/'LedgerSchema_v1.json').read_text())
generator=pathlib.Path(sys.argv[1]).resolve();validator=tools/'LedgerValidator-new.py'
ID='11111111-2222-4333-8444-555555555555'
records=[]
for mode in ('stable','replace_after_physical_open'):
 with tempfile.TemporaryDirectory(prefix='mmf-d-capture-') as tmp:
  d=pathlib.Path(tmp);(d/'sources').mkdir();raw=b'synthetic only'
  (d/'sources/0001.csv').write_bytes(raw)
  for n,p in [('LedgerSchema_v1.json',tools/'LedgerSchema_v1.json'),('LedgerGenerator.py',generator),('LedgerValidator.py',validator)]:shutil.copyfile(p,d/n)
  (d/'request.json').write_text(json.dumps(dict(schema_id=schema['schema_id'],schema_version=schema['version'],request_id=ID,sources=[dict(archive_path='sources/0001.csv',sha256=hashlib.sha256(raw).hexdigest().upper(),bytes=len(raw))])))
  for n,marker in [('LedgerTemplate_v1.xlsx','selected A'),('replacement.xlsx','peer B')]:
   wb=Workbook();wb.remove(wb.active)
   for name,heads in schema['sheets'].items():wb.create_sheet(name).append(heads)
   for k,v in [('schema_id',schema['schema_id']),('schema_version',schema['version']),('request_id',ID)]:wb['_MMF_SCHEMA'].append([k,v])
   h=wb.create_sheet('Manual');h['A1']=marker;h['B1']='=1+1';wb.save(d/n);wb.close()
  row=dict.fromkeys(schema['sheets']['_MMF_TRANSACTIONS'],'')
  row.update(trade_id='fixture',security_id='SYN',security_name='Synthetic',security_type='MMF',account_type='GENERAL',trade_date='2026-12-01',settlement_date='2026-12-02',transaction_type='BUY',currency='USD',quantity='1',foreign_amount='2',yen_amount='300',fee_foreign='0',fee_yen='0',source_file='sources/0001.csv',source_page='synthetic',source_row='1',note='original')
  (d/'extracted.json').write_text(json.dumps(dict(request_id=ID,transactions=[row],balances=[],issues=[])))
  before=hashlib.sha256((d/'LedgerTemplate_v1.xlsx').read_bytes()).hexdigest();peer=hashlib.sha256((d/'replacement.xlsx').read_bytes()).hexdigest()
  harness=d/'harness.py'
  harness.write_text("""import openpyxl,sys,runpy,pathlib,os
root=pathlib.Path.cwd(); real=openpyxl.load_workbook; mutated=False
def hooked(source,*args,**kwargs):
 global mutated
 result=real(source,*args,**kwargs)
 if not mutated and kwargs.get('read_only') is True:
  mutated=True
  if MODE=='replace_after_physical_open':os.replace(root/'replacement.xlsx',root/'LedgerTemplate_v1.xlsx')
 return result
openpyxl.load_workbook=hooked
sys.argv=[str(root/'LedgerGenerator.py'),str(root/'extracted.json'),str(root/'out.xlsx')]
runpy.run_path(str(root/'LedgerGenerator.py'),run_name='__main__')
""".replace("MODE",repr(mode)))
  proc=subprocess.run([sys.executable,str(harness)],cwd=d,text=True,capture_output=True,timeout=30)
  res=dict(mode=mode,rc=proc.returncode,diagnostic=proc.stderr[-300:],original_before=before,peer_before=peer,current_sha=hashlib.sha256((d/'LedgerTemplate_v1.xlsx').read_bytes()).hexdigest())
  if (d/'out.xlsx').exists():
   wb=load_workbook(d/'out.xlsx');res.update(manual=wb['Manual']['A1'].value,formula=wb['Manual']['B1'].value);wb.close()
  records.append(res)
print(json.dumps(records,ensure_ascii=False,indent=2))
