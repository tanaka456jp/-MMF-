"""Independent actual generator→mutated real XML→validator CLI tests."""
import sys,pathlib,os,json,copy,hashlib,subprocess
ROOT=pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'mmf-jan2-root'))
os.environ['MMF_TEST_EXCHANGE']=str(ROOT/'mmf-jan2-root')
CAPTURE=ROOT/'mmf-jan2-d/LedgerValidator-V2.py'
os.environ['MMF_TEST_VALIDATOR']=str(CAPTURE)
import test_ledger_physical_coordinates as fx
from xml.etree import ElementTree as ET
f=fx.LedgerPhysicalCoordinates();f.setUp()
try:
  cases={}
  def reorder(_,data):
    row=data[1];last=row[-1];row.remove(last);row.insert(len(row)-1,last)
  cases['descending_unique_optional_note']=reorder
  def swap_mid(_,data):
    row=data[1]; old=row[2];row.remove(old);row.insert(1,old)
  cases['descending_unique_middle']=swap_mid
  def gap(_,data): # omit optional final note cell entirely, valid row
    row=data[1];row.remove(row[-1])
  cases['normal_optional_absence']=gap
  def mixed(_,data): # omit some physical refs, deterministic inferred position
    data[1].attrib.pop('r')
    data[1][1].attrib.pop('r')
  cases['normal_mixed_explicit_implicit']=mixed
  def wrong_implicit(_,data):
    row=data[1];row[2].attrib.pop('r'); row.insert(1,copy.deepcopy(row[2]))
  cases['ambiguous_inferred_collision']=wrong_implicit
  def too_far(_,data):
    row=data[1]; row[-1].set('r','XFD2')
  cases['physical_beyond_schema']=too_far
  def bad_zero(_,data):data[1][-1].set('r','A0')
  cases['physical_invalid_row_zero']=bad_zero
  results=[]
  for case,mutate in cases.items():
    p=f.variant(case,mutate)
    sha=hashlib.sha256(p.read_bytes()).hexdigest()
    for src in (ROOT/'mmf-jan2-root/LedgerValidator.py',CAPTURE):
      version=src.name
      import shutil
      shutil.copyfile(src,f.root/'LedgerValidator.py')
      result=f.run_cli('LedgerValidator.py',p,'--explain-preview')
      assert sha==hashlib.sha256(p.read_bytes()).hexdigest()
      # Compare actual parsed values by direct import subprocess, only synthetic.
      inspect_result=subprocess.run([sys.executable,'-c','from pathlib import Path;import sys;import LedgerValidator as v;print(v.read_workbook(Path(sys.argv[1]))["transactions"][0]["note"])',str(p)],cwd=f.root,text=True,capture_output=True,timeout=30)
      results.append(dict(case=case,version=version,rc=result.returncode,stdout=result.stdout.strip(),stderr=result.stderr.strip().splitlines()[-1:],parsed_note=inspect_result.stdout.strip() if inspect_result.returncode==0 else None))
  print(json.dumps(results,indent=2))
finally:f.doCleanups()
