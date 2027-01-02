from root_literal_independent import *
def mutate(source,out,kind,mode):
 with ZipFile(source) as zin,ZipFile(out,'w') as zout:
  for info in zin.infolist():
   data=zin.read(info)
   if info.filename=='xl/worksheets/sheet2.xml':
    tree=ET.fromstring(data);sd=tree.find(ns+'sheetData')
    if mode=='delivery':
     coord=next(c for c in sd[0] if c.find('.//'+ns+'t').text=='note').get('r')
     col=coord[:-1]
     row=sd[1];cell=next(c for c in row if c.get('r')==col+'2')
    else:
     tree.find(ns+'dimension').set('ref','A1:R2')
     row=ET.SubElement(sd,ns+'row',r='2')
     cell=ET.SubElement(row,ns+'c',r='R2',t='n')
    for x in list(cell):cell.remove(x)
    if kind=='sparse':row.remove(cell)
    elif kind=='bare-inline':cell.set('t','inlineStr')
    elif kind=='empty-is':cell.set('t','inlineStr');ET.SubElement(cell,ns+'is')
    elif kind=='empty-t':cell.set('t','inlineStr');ET.SubElement(ET.SubElement(cell,ns+'is'),ns+'t')
    elif kind=='explicit-n-empty':cell.set('t','n')
    elif kind=='n-empty-v':cell.set('t','n');ET.SubElement(cell,ns+'v')
    elif kind=='empty-normal':cell.attrib.pop('t',None)
    else:raise AssertionError(kind)
    data=ET.tostring(tree)
   zout.writestr(copy.copy(info),data)
results=[]
with tempfile.TemporaryDirectory(dir=ROOT) as td:
 root=Path(td);template,delivery=setup(root)
 for mode,body in [('template',template),('delivery',delivery)]:
  inp=root/'original.xlsx';inp.write_bytes(body)
  for kind in ['sparse','bare-inline','empty-is','empty-t','explicit-n-empty','n-empty-v','empty-normal']:
   dest=root/'modified.xlsx';mutate(inp,dest,kind,mode);r=dict(mode=mode,kind=kind)
   for lane,src in [('old',base),('new',new)]:
    shutil.copyfile(src/'LedgerValidator.py',root/'LedgerValidator.py')
    if mode=='template':
     (root/'LedgerTemplate_v1.xlsx').write_bytes(dest.read_bytes());output=root/'output.xlsx';output.unlink(missing_ok=True)
     p=run(root,'LedgerGenerator.py',root/'extracted.json',output);assert output.exists()==(p.returncode==0)
    else:p=run(root,'LedgerValidator.py',dest,'--explain-preview')
    r[lane]=p.returncode==0
   assert r['old']==r['new'],r
   results.append(r);print(r,flush=True)
(ROOT/'root_empty_controls.json').write_text(json.dumps(results))
