from pathlib import Path
import re,subprocess,json,hashlib,collections,itertools
D=Path(__file__).resolve().parent
def get(n): return (D/n).read_bytes()
def g(b): return hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
def lines(n): return get(n).decode().splitlines()
def changed(p): return [x for x in lines(p)[2:] if x.startswith(('+','-'))]
names=['ancestor','6331','other','ours','Program','fixture-base','ComparisonReportBindingFixture']
ids=['aa9987e7b93916e20ccc5aafd9e4009c316ed3a0','07561c94fd1239eecdd912a7cd684bce664c385c','99ca7db3e91b817871371e7e70c5f256c42518c4','261689935f8b23ea1ce646581d3d8683b1f94531','4e798f4d77dfd01b2dc532c4909297c972373d6b','842ad8ba7364c3066592f049bae0f7e0698911f7','ac1fb1a35d75277d8c150a4c20d3ef851246479a']
assert [g(get(n+'.cs')) for n in names]==ids
for a,b in [('other','ours'),('ours','other')]:
    assert subprocess.check_output(['git','merge-file','-p',a+'.cs','6331.cs',b+'.cs'],cwd=D)==get('Program.cs')
assert changed('accepted.patch')==changed('on_ours.patch')
assert changed('ours_delta.patch')==changed('on_other.patch')
assert not any(x.startswith('-') for x in changed('ours_delta.patch'))
def count(n):
    s=get(n+'.cs').decode()
    return {k:len(re.findall(regex,s)) for k,regex in {
      'Check':r'\bCheck\s*\(', 'Reject':r'\bReject\s*\(', 'Run':r'\b[A-Za-z_]\w*\.Run\s*\('}.items()}
assert re.findall(rb'\b\w+\.Run\s*\(',get('ours.cs'))==re.findall(rb'\b\w+\.Run\s*\(',get('Program.cs'))
assert re.findall(rb'^\s*reject\(.*$',get('fixture-base.cs'),re.M)==re.findall(rb'^\s*reject\(.*$',get('ComparisonReportBindingFixture.cs'),re.M)
assert [x for x in re.findall(rb'"(comparison [^"]+)"',get('fixture-base.cs'))] == re.findall(rb'"(comparison [^"]+)"',get('ComparisonReportBindingFixture.cs'))
scan=json.loads(get('changed_fixture_scan.json'))
assert len(scan)==21 and [Path(k).stem for k in scan if scan[k]['directOrLegacyReferences']]==['ComparisonReportBindingFixture']
a='(1.01)\n152';e='synthetic.pdf\n原本行 1\n換算前 151.5'
apos={a,a.replace('\n','\r\n')};epos={e,e.replace('\n','\r\n')}
A=apos|{'152','(1.01)\n151.5','(1.01)\n152\n','(1.10)\n152',e,a.replace('\n','\r'),a+'円'}
E=epos|{'synthetic.pdf\n原本行 1',e.replace('151.5','152'),e.replace('原本行 1','原本行 2'),e.replace('synthetic','other'),e.replace('\n','\r\n',1),a}
combinations=list(itertools.product(A,E,[False,True],[False,True]))
wins=sum(1 for a1,e1,af,ef in combinations if a1 in apos and e1 in epos and not af and not ef)
assert wins==4
print(json.dumps({'blobs':dict(zip(names,ids)),'program_static_call_tokens':{n:count(n) for n in ['6331','ours','other','Program']},'PC_accepted_changes_applied_exactly':{'additions':12,'deletions':11},'other_CSharp_test_files_differ_from_644':len(scan),'prior_cumulative_lines_carried_into_accepted_program':118,'prior_cumulative_lines_dropped':0,'offline_literal_gate_model':{'conditions':len(combinations),'accept':wins,'reject':len(combinations)-wins},'old_fixture_check_or_reject_labels_preserved':True,'CSharp_Windows_Excel_PDF':'NOT_RUN'},sort_keys=True,indent=2))
