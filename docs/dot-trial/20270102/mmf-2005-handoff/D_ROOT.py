from package_fixture import *
def mutate(source,out,coord,kind):
 with ZipFile(source) as z,ZipFile(out,'w') as target:
  for info in z.infolist():
   data=z.read(info)
   if info.filename=='xl/worksheets/sheet2.xml':
    tree=ET.fromstring(data);sheet=tree.find(ns+'sheetData');cell=next(c for row in sheet for c in row if c.get('r')==coord)
    inline=cell.find(ns+'is');t=inline.find(ns+'t');original=t.text
    if kind=='duplicate-t':
     t.text='alternate hidden';ET.SubElement(inline,ns+'t').text=original
    elif kind=='nested-t':ET.SubElement(t,ns+'t').text='fiction alternate'
    elif kind in ('rich-duplicate','rich-nested','normal-rich','mixed-ordered','mixed-reversed','rich-two-properties'):
     inline.remove(t)
     if kind=='mixed-ordered':ET.SubElement(inline,ns+'t').text=original[:2]
     if kind=='mixed-reversed':
      ET.SubElement(ET.SubElement(inline,ns+'r'),ns+'t').text=original[2:]
      ET.SubElement(inline,ns+'t').text=original[:2]
     else:
      if kind in ('normal-rich','mixed-ordered'):
       if kind=='normal-rich':ET.SubElement(ET.SubElement(inline,ns+'r'),ns+'t').text=original[:2]
       ET.SubElement(ET.SubElement(inline,ns+'r'),ns+'t').text=original[2:]
      else:
       rr=ET.SubElement(inline,ns+'r')
       if kind=='rich-two-properties':ET.SubElement(rr,ns+'rPr');ET.SubElement(rr,ns+'rPr')
       if kind=='rich-duplicate':ET.SubElement(rr,ns+'t').text='fiction alternate'
       tt=ET.SubElement(rr,ns+'t');tt.text=original
       if kind=='rich-nested':ET.SubElement(tt,ns+'t').text='fiction nested'
    elif kind=='nested-v':
     cell.remove(inline);cell.set('t','str');v=ET.SubElement(cell,ns+'v');v.text=original;ET.SubElement(v,ns+'t').text='fiction alternate'
    elif kind=='phonetic':ET.SubElement(ET.SubElement(inline,ns+'rPh',sb='0',eb='1'),ns+'t').text='phonetic'
    elif kind=='nested-extension':ET.SubElement(ET.SubElement(inline,ns+'extLst'),ns+'t').text='outside scope'
    else:assert kind=='normal-plain'
    data=ET.tostring(tree)
   target.writestr(copy.copy(info),data)
results=[]
with tempfile.TemporaryDirectory(dir=ROOT) as tmp:
 r=Path(tmp);template,delivery=setup(r)
 for mode,data,coord in [('template',template,'C1'),('delivery',delivery,'C2')]:
  source=r/'physical.xlsx';source.write_bytes(data)
  for kind in ['duplicate-t','nested-t','rich-duplicate','rich-nested','rich-two-properties','nested-v','normal-rich','mixed-ordered','mixed-reversed','phonetic','nested-extension','normal-plain']:
   mod=r/'modified.xlsx';mutate(source,mod,coord,kind);sha=hashlib.sha256(mod.read_bytes()).hexdigest()
   result=dict(mode=mode,kind=kind)
   for lane,src in [('old',base),('new',new)]:
    shutil.copyfile(src/'LedgerValidator.py',r/'LedgerValidator.py')
    if mode=='delivery':p=run(r,'LedgerValidator.py',mod,'--explain-preview')
    else:
     (r/'LedgerTemplate_v1.xlsx').write_bytes(mod.read_bytes());output=r/'output.xlsx';output.unlink(missing_ok=True);p=run(r,'LedgerGenerator.py',r/'extracted.json',output)
     assert output.exists()==(p.returncode==0)
    assert sha==hashlib.sha256(mod.read_bytes()).hexdigest()
    result[lane]=dict(pass_=p.returncode==0,reason=p.stderr.splitlines()[-1] if p.stderr else '')
   results.append(result);print(result,flush=True)
(ROOT/'root_inner_independent.json').write_text(json.dumps(results,indent=2))
