"""Source-bound independent approximation of pinned C# ZIP/XML preflight.
Small real generated XLSX and mutated packages in memory; no ClosedXML/product runtime.
"""
import runpy,sys,io,hashlib,json,re,zipfile,xml.etree.ElementTree as ET,collections
from pathlib import Path
p=Path(sys.argv[1]);result=Path(sys.argv[2])
src=p.read_text();b=p.read_bytes();product=hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
expected='f0fbe3df5b1400360aa53c9d96b46562897d9350'
assert product==expected
fixture_path=p.parent.parent/'Mmf.Tests/FxWorkbookByteBindingFixture.cs'
fixture_bytes=fixture_path.read_bytes()
fixture_blob=hashlib.sha1(b'blob '+str(len(fixture_bytes)).encode()+b'\0'+fixture_bytes).hexdigest()
assert fixture_blob=='1c3ba537860688f1cff32aaff9c5245fb9a21ccf'
assert all('GetType()==typeof('+n+')' in src for n in ['NativePreview','NativeSecurity','NativeTrade','NativeHolding','NativeCheck'])
assert all(t in src for t in ['n.ToString(CultureInfo.InvariantCulture)==s','relationIds.Add(id)','rowIds.Add(row)','cellIds.Add(cell)','files.Contains(part[1..])&&typeParts.Add(part)','PathPart(ext)&&typeExtensions.Add(ext)','int.Parse(min!,CultureInfo.InvariantCulture)<=int.Parse(max!,CultureInfo.InvariantCulture)','!string.IsNullOrWhiteSpace(ranges)','endRow>=row&&endCol>=col','currentRow==row&&cellIds.Add(cell)','currentRow=xml.IsEmptyElement?null:int.Parse(row,CultureInfo.InvariantCulture)'])
for t in ('var bytes=workbookBytes!.ToArray();','SHA256.HashData(bytes)','Preflight(bytes)','new MemoryStream(bytes,writable:false)','new XLWorkbook(stream)','NativeLedger.Read(book)','expected.Securities.SequenceEqual(observed.Securities)','expected.Rows.SequenceEqual(observed.Rows)','expected.Holdings.SequenceEqual(observed.Holdings)','expected.Checks.SequenceEqual(observed.Checks)','HOLD_EXTERNAL_AUTHENTICITY','ExecutionAuthority=>"NONE"'):
 assert t in src,t
assert src.index('SHA256.HashData(bytes)')<src.index('Preflight(bytes)')<src.index('new XLWorkbook(stream)')<src.index('NativeLedger.Read(book)')<src.index('Match(declared,observed)')
# Import just helper definitions, avoiding re-running the prior matrix.
helper=Path(__file__).with_name('d_workbook.py').read_text().split("base=fixture();")[0]
a={};exec(compile(helper,'d_workbook-definitions','exec'),a)
fixture=a['fixture'];mutate=a['mutate_zip']
ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
rels='http://schemas.openxmlformats.org/package/2006/relationships'
office='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
ct='http://schemas.openxmlformats.org/package/2006/content-types'
mainType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
def require(ok,label):
 if not ok:raise ValueError(label)
def pathpart(x):return bool(re.fullmatch(r'[A-Za-z0-9_.\[\]-]{1,120}',x)) and x not in ['.','..']
def cellpos(x):
 m=re.fullmatch('([A-Z]{1,2})([1-9][0-9]{0,4})',x or '')
 if not m:return None
 col=0
 for c in m[1]:col=col*26+ord(c)-64
 row=int(m[2]);return (row,col) if col<=80 and row<=4108 else None
def cell(x):return cellpos(x) is not None
def area(x):
 parts=(x or '').split(':')
 if len(parts) not in (1,2):return False
 coords=[cellpos(v) for v in parts]
 if not all(coords):return False
 return len(coords)==1 or (coords[1][0]>=coords[0][0] and coords[1][1]>=coords[0][1])
def num(x,m):return bool(x and re.fullmatch('[0-9]+',x) and 0<int(x)<=m and str(int(x))==x)
def target(relpath,target):
 require(target and len(target)<=500 and not any(c in target for c in (':','%','\\','?','#','//')),'bad-target')
 mark=relpath.rfind('_rels/');require(mark>=0 and (mark==0 or relpath[mark-1]=='/'),'rel-location')
 stack=[] if target.startswith('/') else list(filter(None,relpath[:mark].split('/')))
 for part in target.lstrip('/').split('/'):
  if part=='..':require(stack,'target-escape');stack.pop()
  else:require(pathpart(part),'part');stack.append(part)
 require(stack,'empty-target');return '/'.join(stack)
def preflight(raw):
 try:
  with zipfile.ZipFile(io.BytesIO(raw)) as z:
   seen=set();files=set();declared=expanded=nodes=0
   sheets=[];sheet_ids=set();sheet_rels=[];wb_rels={};main=False;wbroot=0;type_parts=set();type_extensions=set()
   require(0<len(z.infolist())<=256,'entry-count')
   for e in z.infolist():
    name=e.filename;trimmed=name.rstrip('/');isdir=name.endswith('/')
    require(0<len(name)<=500 and '//' not in name and all(pathpart(x) for x in trimmed.split('/')) and trimmed.lower() not in seen and not (e.external_attr>>16&0xf000)==0xa000,'path')
    seen.add(trimmed.lower());declared+=e.file_size
    require(0<=e.file_size<=64*1024*1024 and declared<=64*1024*1024,'expanded')
    if isdir:require(e.file_size==0,'dir');continue
    require(name.endswith(('.xml','.rels')) and not any(x in name.lower() for x in ('externallink','vba','activex','embedding')),'part-type')
    files.add(name)
   require({'[Content_Types].xml','_rels/.rels','xl/workbook.xml','xl/_rels/workbook.xml.rels'}<=files,'required-parts')
   for e in z.infolist():
    if e.filename.endswith('/'):continue
    b=z.read(e);expanded+=len(b)
    require(len(b)==e.file_size and expanded<=64*1024*1024,'actual-expansion')
    text=b.decode('utf-16' if b.startswith((b'\xfe\xff',b'\xff\xfe')) else 'utf-8-sig')
    require(not re.search('<!DOCTYPE',text,re.I),'doctype')
    doc=ET.fromstring(b);relation_ids=set();row_ids=set();cell_ids=set();current_row=None
    for event,el in ET.iterparse(io.BytesIO(b),events=('start','end')):
      nodes+=1;require(nodes<=300000,'nodes')
      n,_,local=el.tag.lstrip('{').partition('}')
      if not local:local=n;n=''
      if event=='end':
       if n==ns and local=='row':current_row=None
       continue
      if e.filename.endswith('.rels') and local=='Relationship':
        mode=el.get('TargetMode');t=target(e.filename,el.get('Target',''));i=el.get('Id','');kind=el.get('Type','')
        require(n==rels and mode in (None,'Internal') and t in files and i and i not in relation_ids,'relation');relation_ids.add(i)
        if e.filename=='_rels/.rels' and kind==office+'/officeDocument':
         wbroot+=1;require(t=='xl/workbook.xml' and wbroot==1,'workbook-root')
        if e.filename=='xl/_rels/workbook.xml.rels':
         require(i not in wb_rels,'dupe-relation');wb_rels[i]=(kind,t)
      if e.filename=='[Content_Types].xml' and local in ('Override','Default'):
        kind=el.get('ContentType','');require(n==ct and not any(x in kind.lower() for x in ('macro','vba','externallink','activex')),'content-type')
        require(kind,'empty-content-type')
        if local=='Override':
         part=el.get('PartName','');require(part.startswith('/') and not part.startswith('//') and part[1:] in files and part.lower() not in type_parts,'duplicate-or-missing-part');type_parts.add(part.lower())
        else:
         ext=el.get('Extension','');require(pathpart(ext) and ext.lower() not in type_extensions,'duplicate-or-missing-default');type_extensions.add(ext.lower())
        if el.get('PartName')=='/xl/workbook.xml':
         require(not main and kind==mainType,'main-type');main=True
      if n==ns:
        if e.filename=='xl/workbook.xml' and local=='sheet':
         name=el.get('name','');sid=el.get('sheetId','');rid=el.get('{'+office+'}id','')
         require(0<len(name)<=31 and sid not in sheet_ids and num(sid,2147483647) and rid and rid not in sheet_rels and name.lower() not in [s.lower() for s in sheets] and len(sheets)<64,'sheet-id')
         sheets.append(name);sheet_ids.add(sid);sheet_rels.append(rid)
        require(local not in ('mergeCell','conditionalFormatting','dataValidation','tablePart','drawing','legacyDrawing','pivotTable','extLst','hyperlink','oleObject','control','definedName'),'complex')
        if local=='row':
         row=el.get('r');require(current_row is None and num(row,4108) and row not in row_ids,'row');row_ids.add(row);current_row=int(row)
        if local=='c':
         ref=el.get('r');position=cellpos(ref);require(position is not None and current_row==position[0] and ref not in cell_ids,'cell');cell_ids.add(ref)
        if local=='col':require(num(el.get('min'),80) and num(el.get('max'),80) and int(el.get('min'))<=int(el.get('max')),'col')
        if local in ('dimension','autoFilter'):require(area(el.get('ref')),'dimension')
        if el.get('sqref') is not None:
         require(el.get('sqref').strip() and len(el.get('sqref'))<=1000 and all(area(v) for v in filter(None,el.get('sqref').split(' '))),'sqref')
   require(main and wbroot==1 and len(sheets)>=4 and all(i in wb_rels and wb_rels[i][0]==office+'/worksheet' for i in sheet_rels),'workbook-final')
   require(len({wb_rels[i][1] for i in sheet_rels})==len(sheets),'duplicate-sheet-part')
   return True,'checked',sheets
 except (ValueError,ET.ParseError,zipfile.BadZipFile,UnicodeError,AttributeError) as e:return False,str(e),[]
def edit(raw,name,f):
 return mutate(raw,lambda n,b:(n,f(b) if n==name else b))
def xml_edit(b,f):
 root=ET.fromstring(b);f(root);return ET.tostring(root,encoding='utf-8',xml_declaration=True)
base=fixture(); cases=[]
def add(name,raw,expected,scope='normal-or-definite-boundary'):
 got,reason,sheets=preflight(raw);cases.append(dict(name=name,expected=expected,actual_model=got,reason=reason,sheets=sheets,scope=scope))
 if expected is not None:assert expected==got,(name,reason)
for kind,raw in [('normal',base),('nonselected-code',fixture(delta=9)),('worksheet-order',fixture(swap_sheet=True)),('extra-sheet',fixture(extra=True))]:add(kind,raw,True)
tiny=b'<root/>'
for n in ['../x.xml','xl/../../x.xml','/file.xml','xl//x.xml','xl/./x.xml','xl/%2e%2e.xml','XL/WORKBOOK.XML','xl/vbaProject.bin','xl/activeX/a.xml','xl/externalLinks/a.xml','xl/embeddings/a.xml']:
 add('invalid-part '+n,mutate(base,extra=[(n,tiny)]),False)
for n in ['DOCTYPE','malformed']:
 d=b'<!DOCTYPE root [<!ENTITY e "x">]><root>&e;</root>' if n=='DOCTYPE' else b'<root>'
 add(n,mutate(base,extra=[('xl/other.xml',d)]),False)
def relmods(root,target=None,mode=None,duplicate=False):
 e=list(root)[0]
 if target is not None:e.set('Target',target)
 if mode is not None:e.set('TargetMode',mode)
 if duplicate:ET.SubElement(root,'{'+rels+'}Relationship',e.attrib)
for targetval,mode in [('https://example.invalid/a','External'),('//server/path',''),('../../outside.xml',''),('sheet.xml','external'),('/xl/worksheets/sheet1.xml','Sideways'),('worksheets/sheet1.xml%2fmore','')]:
 add('invalid-rel '+targetval,edit(base,'xl/_rels/workbook.xml.rels',lambda b:xml_edit(b,lambda r:relmods(r,targetval,mode or None))),False)
add('duplicate workbook rel id',edit(base,'xl/_rels/workbook.xml.rels',lambda b:xml_edit(b,lambda r:relmods(r,duplicate=True))),False)
for case,mut in [
 ('huge-dimension',lambda root:root.find('{'+ns+'}dimension').set('ref','A1:XFD1048576')),
 ('huge-cell',lambda root:root.find('.//{'+ns+'}c').set('r','XFD1048576')),
 ('huge-row',lambda root:root.find('.//{'+ns+'}row').set('r','1048576')),
 ('huge-column',lambda root:ET.SubElement(root,'{'+ns+'}col',dict(min='1',max='16384'))),
 ('merge',lambda root:ET.SubElement(root,'{'+ns+'}mergeCell',dict(ref='A1:B2')))]:
 add(case,edit(base,'xl/worksheets/sheet1.xml',lambda b:xml_edit(b,mut)),False)
# Concrete structural weaknesses in preflight: compare only for narrow scope and preserve HOLD.
add('duplicate XML worksheet declaration at unrelated hierarchy',edit(base,'xl/workbook.xml',lambda b:xml_edit(b,lambda r:ET.SubElement(r,'{'+ns+'}sheet',dict(name='Fiction extra',sheetId='99',**{'{'+office+'}id':'rId99'})))),False)
def duplicate_numeric_sheet_id(root):
 a,b=list(root.find('{'+ns+'}sheets'))[:2];a.set('sheetId','01');b.set('sheetId','1')
add('numeric sheetId aliases 01/1',edit(base,'xl/workbook.xml',lambda b:xml_edit(b,duplicate_numeric_sheet_id)),False,'V2-gap-fixed')
def sheet_empty_squares(root):ET.SubElement(root,'{'+ns+'}selection',{'sqref':'   '})
add('all-blank sqref passes All(empty)',edit(base,'xl/worksheets/sheet1.xml',lambda b:xml_edit(b,sheet_empty_squares)),False,'V2-gap-fixed')
def content_duplicate(root):
 e=ET.SubElement(root,'{'+ct+'}Override',{'PartName':'/xl/worksheets/sheet1.xml','ContentType':'application/xml'})
add('duplicate content-type override',edit(base,'[Content_Types].xml',lambda b:xml_edit(b,content_duplicate)),False,'V2-gap-fixed')
def odd_ct(root):
 for e in root:
  if e.get('PartName')=='/xl/workbook.xml':e.set('ContentType','application/vnd.ms-excel.sheet.macroEnabled.main+xml')
add('macro content type',edit(base,'[Content_Types].xml',lambda b:xml_edit(b,odd_ct)),False)
# duplicate arbitrary rel root ids: only workbook relationships guarded.
def duplicate_root_rel(root):
 e=next(x for x in root if x.get('Type')!=office+'/officeDocument');ET.SubElement(root,'{'+rels+'}Relationship',e.attrib)
add('duplicate root ordinary metadata relation',edit(base,'_rels/.rels',lambda b:xml_edit(b,duplicate_root_rel)),False,'V2-gap-fixed')
# Additional new guards from V3, preserving valid standard workbook controls.
def duplicate_row(root):
 import copy
 sd=root.find('{'+ns+'}sheetData');sd.append(copy.deepcopy(sd[0]))
def duplicate_cell(root):
 import copy
 row=root.find('.//{'+ns+'}row');row.append(copy.deepcopy(row[0]))
def reversed_cols(root):ET.SubElement(root,'{'+ns+'}col',dict(min='7',max='1'))
def noncanonical_row(root):root.find('.//{'+ns+'}row').set('r','01')
def noncanonical_col(root):ET.SubElement(root,'{'+ns+'}col',dict(min='01',max='2'))
for label,change in [('duplicate-row',duplicate_row),('duplicate-cell',duplicate_cell),('reversed-column-range',reversed_cols),('noncanonical-row',noncanonical_row),('noncanonical-column',noncanonical_col)]:
 add(label,edit(base,'xl/worksheets/sheet1.xml',lambda b:xml_edit(b,change)),False,'V3-extra-boundary')
def duplicate_default(root):
 original=next(e for e in root if e.tag=='{'+ct+'}Default')
 attrs=dict(original.attrib);attrs['Extension']=attrs['Extension'].upper();ET.SubElement(root,'{'+ct+'}Default',attrs)
def missing_type_part(root):ET.SubElement(root,'{'+ct+'}Override',{'PartName':'/xl/missing.xml','ContentType':'application/xml'})
def empty_type(root):ET.SubElement(root,'{'+ct+'}Default',{'Extension':'other','ContentType':''})
for label,change in [('case-aliased-content-default',duplicate_default),('missing-content-part',missing_type_part),('empty-content-type',empty_type)]:
 add(label,edit(base,'[Content_Types].xml',lambda b:xml_edit(b,change)),False,'V3-extra-boundary')
# Bounded but malformed constructs not claimed as externally authenticated/parser-safe by this gate.
def reverse_range(root):root.find('{'+ns+'}dimension').set('ref','B2:A1')
def wrong_row_parent(root):root.find('.//{'+ns+'}c').set('r','A100')
add('in-range reverse endpoints preflight',edit(base,'xl/worksheets/sheet1.xml',lambda b:xml_edit(b,reverse_range)),False,'V3-gap-fixed')
add('in-range cell/parent-row mismatch preflight',edit(base,'xl/worksheets/sheet1.xml',lambda b:xml_edit(b,wrong_row_parent)),False,'V3-gap-fixed')
# formula outside required cells and formula in required cells not banned at preflight;
# NativeLedger.Read refuses latter, and package parser semantics still require native test.
add('required-cell formula preflight (native parser must HOLD)',fixture(formula=True),True,'parser-boundary')
groups=collections.Counter(x['scope'] for x in cases)
out={'product_blob':product,'fixture_blob':fixture_blob,'cases':cases,'group_counts':groups,'exact_preflight_model_only':True,'CSharp':'NOT_RUN','Windows':'NOT_RUN','authority':'NONE','authenticity':'HOLD'}
result.write_text(json.dumps(out,ensure_ascii=False,indent=2)+'\n')
print(json.dumps({'groups':groups,'gaps':[x for x in cases if x['scope']=='V3-gap-fixed']},ensure_ascii=False))
