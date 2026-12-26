"""Independent synthetic XLSX byte/parse relationship and archive-preflight probes.
Uses installed openpyxl for an actual Linux workbook parse. Not the ClosedXML/C# product.
All files are generated in memory with fictional data. No external access.
"""
import io,zipfile,hashlib,collections,json,posixpath,re,sys,unicodedata,warnings
from xml.etree import ElementTree as ET
from pathlib import Path
from openpyxl import Workbook,load_workbook
from decimal import Decimal
from urllib.parse import unquote,urlsplit
INDEX='銘柄一覧';INTEGRATED='取引一覧（統合）';HOLDINGS='残高明細';CHECK='残高照合'
HEADS={
INDEX:['銘柄コード','銘柄名（最終確認名）','台帳シート名','取引件数','期首数量（2019/6/28）','期末数量（2026/9/30）'],
INTEGRATED:['約定日','取引区分','買付数量','買付単価','売付数量','外貨約定額','円貨約定額','受渡日','原本の金額欄','備考','出典PDF','PDF頁','銘柄コード','銘柄名','口座区分','通貨'],
HOLDINGS:['基準日','銘柄コード','銘柄名','保有数量','原本数量','原本銘柄名','原本記載（参考）','出典PDF','PDF頁'],
CHECK:['基準日','銘柄コード','前期残高','増減数量','原本期末残高']}
def fixture(delta=0,reverse=False,swap_sheet=False,extra=False,formula=False):
    w=Workbook();w.remove(w.active)
    data={INDEX:[],INTEGRATED:[],HOLDINGS:[],CHECK:[]}
    for code,num,page in [('SYN-A',10,1),('SYN-B',20+delta,7)]:
        name='Fiction '+code;data[INDEX].append([code,name,code,1,num,num+2])
        data[INTEGRATED].append(['2025-01-02','買付',2,1,None,2,300,'2025-01-03','','','Synthetic trade','1',code,name,'一般口座','USD'])
        for d,n,p in [('2025-01-01',num,page),('2025-01-04',num+2,page+1)]:
            data[HOLDINGS].append([d,code,name,n,f'{n} 株',name,'','Synthetic holdings',str(p)])
        data[CHECK].append(['2025-01-04',code,num,2,num+2])
    order=[INDEX,INTEGRATED,HOLDINGS,CHECK]
    if swap_sheet:order=[INDEX,HOLDINGS,INTEGRATED,CHECK]
    for name in order:
        t=w.create_sheet(name);t.append(HEADS[name])
        for row in reversed(data[name]) if reverse else data[name]:t.append(row)
    if extra:w.create_sheet('Supplement').append(['not native ledger','x'])
    if formula:w[INTEGRATED].cell(2,7,'=100+200')
    b=io.BytesIO();w.save(b);return b.getvalue()
def sha(x):return hashlib.sha256(x).hexdigest().upper()
def parse_synthetic_exact(data):
    # actual openpyxl read, independent simplified parser for this synthetic subset.
    # No use of C# implementation or assumptions about financial interpretation.
    book=load_workbook(io.BytesIO(data),read_only=True,data_only=False)
    try:
        parts=[]
        for name,head in HEADS.items():
            table=list(book[name].iter_rows(values_only=False));hdr=[c.value for c in table[0]]
            assert hdr==head
            vals=[]
            for rowno,row in enumerate(table[1:],2):
                if any(c.data_type=='f' for c in row):raise ValueError('formula')
                vals.append([rowno]+[c.value if c.value is not None else '' for c in row])
            parts.append([name,vals])
        # count/order are compared as independent claims; projection pins every ordered native-like row.
        return (sha(json.dumps(parts,ensure_ascii=False,separators=(',',':')).encode()),len(book.sheetnames),book.sheetnames.index(INTEGRATED)+1)
    finally:book.close()
def mutate_zip(raw,modify=lambda n,b:(n,b),extra=()):
    out=io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw)) as z,zipfile.ZipFile(out,'w',compression=zipfile.ZIP_DEFLATED) as target:
        with warnings.catch_warnings():
            warnings.simplefilter('ignore',UserWarning)
            for info in z.infolist():
                n,b=modify(info.filename,z.read(info))
                target.writestr(n,b)
            for name,contents in extra:target.writestr(name,contents)
    return out.getvalue()
base=fixture();other=fixture(delta=1);reverse=fixture(reverse=True);sheet_swap=fixture(swap_sheet=True);extra=fixture(extra=True);formula=fixture(formula=True)
bases={'normal':base,'other-code':other,'row-order':reverse,'sheet-order':sheet_swap,'sheet-count':extra}
observed={k:parse_synthetic_exact(v) for k,v in bases.items()}
groups=collections.defaultdict(collections.Counter)
def count(group,got,expected):
    c=groups[group];c['cases']+=1;c['matches']+=int(got==expected);c['allow']+=int(got);assert got==expected,group
# independent pin pairing: explicitly separate raw bytes, projection, sheet count, ordinal.
for raw_name,raw in bases.items():
    snap=bytes(bytearray(raw));p,n,o=observed[raw_name]
    for expected_raw in bases:
        for expected_projection in bases:
            for expected_count in [4,5,3,256]:
                for expected_ordinal in [1,2,3,4,257]:
                    raw_ok=sha(snap)==sha(bases[expected_raw])
                    expected_p=observed[expected_projection][0]
                    got=raw_ok and p==expected_p and n==expected_count and o==expected_ordinal
                    oracle=(sha(raw)==sha(bases[expected_raw]) and parse_synthetic_exact(raw)==(expected_p,expected_count,expected_ordinal))
                    count('actual_xlsx_parse_and_pin_matrix',got,oracle)
# Same captured data pin/parse vs caller-owned replaced byte array.
for original in (base,other,reverse,sheet_swap,extra):
    for replacement in (base,other,reverse,sheet_swap,extra):
        caller=bytearray(original);saved=bytes(caller);pin=sha(saved);caller[:]=replacement
        count('detached_mutation',sha(saved)==pin and parse_synthetic_exact(saved)==parse_synthetic_exact(original),True)
# Actual double check hidden/nonselected code changes are not mistaken for matched projection.
count('nonselected_code_change',observed['normal'][0]==observed['other-code'][0],False)
count('ordered_rows',observed['normal'][0]==observed['row-order'][0],False)
count('sheet_order_projection_unchanged',observed['normal'][0]==observed['sheet-order'][0],True)
count('sheet_order_ordinal_different',observed['normal'][2]==observed['sheet-order'][2],False)
count('sheet_count_metadata_changed',observed['normal'][1]==observed['sheet-count'][1],False)
try:parse_synthetic_exact(formula);ok=False
except ValueError:ok=True
count('formula_required_cell',ok,True)
# ZIP/relationships probes. Policy intentionally conservative; exact acceptance by product is source audit, not claimed here.
ns='http://schemas.openxmlformats.org/package/2006/relationships'
def relxml(target,mode='',kind='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'):
    root=ET.Element('Relationships',xmlns=ns);a=dict(Id='rId999',Type=kind,Target=target)
    if mode:a['TargetMode']=mode
    ET.SubElement(root,'Relationship',a)
    return ET.tostring(root,encoding='utf-8',xml_declaration=True)
def add_rel(target,mode='',kind='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'):
    return mutate_zip(base,extra=[('xl/_rels/synthetic.xml.rels',relxml(target,mode,kind))])
def inject_content_type(raw,ctype):
    def m(n,b):
        return n,b.replace(b'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',ctype.encode()) if n=='[Content_Types].xml' else b
    return mutate_zip(raw,m)
def strict_archive_model(raw):
    if len(raw)>32*1024*1024:return False
    try:
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            seen=set();total=0
            for i in z.infolist():
                n=i.filename
                if n.endswith('/'):return False
                if n!=unicodedata.normalize('NFKC',n) or len(n)>256 or not n or n.startswith('/') or any(ord(c)<32 for c in n) or any(c in n for c in ('\\','%','?',':','#')) or any(p in ('','..','.') for p in n.split('/')) or n.casefold() in seen:return False
                seen.add(n.casefold());total+=i.file_size
                if len(seen)>2048 or i.file_size>32*1024*1024 or total>128*1024*1024:return False
                if not n.lower().endswith(('.xml','.rels')):return False
                if any(x in n.lower() for x in ('vbaproject','macro','activex','oleobject','externalLink'.lower(),'customui','embeddings')):return False
                b=z.read(i)
                # XML: scan declarations decoded by BOM-aware strict text check; parser also validates structure.
                if b.startswith((b'\xff\xfe',b'\xfe\xff')):text=b.decode('utf-16')
                elif b.startswith(b'\xef\xbb\xbf'):text=b.decode('utf-8-sig')
                else:text=b.decode('utf-8')
                if re.search(r'<!\s*(?:DOCTYPE|ENTITY)\b',text,re.I):return False
                doc=ET.fromstring(b)
                if n.casefold().endswith('.rels'):
                    if doc.tag!='{'+ns+'}Relationships':return False
                    for e in doc:
                        if e.tag!='{'+ns+'}Relationship':return False
                        target=e.attrib.get('Target','')
                        if e.attrib.get('TargetMode','Internal')!='Internal' or not target or any(c in target for c in ('\\','%','?',':','#')) or target.startswith('//') or any(x in ('.','..') for x in target.split('/')):return False
                        kind=e.attrib.get('Type','').rsplit('/',1)[-1].lower()
                        if any(x in kind for x in ('external','macro','vba','activex','oleobject','package','attachedtemplate')):return False
                elif n=='[Content_Types].xml':
                    if any(any(x in e.attrib.get('ContentType','').lower() for x in ('macro','vba','activex','oleobject','external')) for e in doc):return False
            return '[content_types].xml' in seen and '_rels/.rels' in seen and 'xl/workbook.xml' in seen
    except (OSError,ValueError,UnicodeError,zipfile.BadZipFile,ET.ParseError):return False
archive_cases={'normal':(base,True),'other-code-normal':(other,True),'sheet-normal':(sheet_swap,True)}
tiny=b'<root/>'
for i,name in enumerate(['../escape.xml','xl/../escape.xml','/escape.xml','xl\\escape.xml','xl//escape.xml','xl/./escape.xml','xl/%2e%2e/evil.xml','xl/A%2fb.xml','xl/workbook.xml','XL/WORKBOOK.XML','xl/vbaProject.bin','xl/macro.xml','xl/activeX/a.xml','xl/embeddings/object.xml','xl/externalLinks/link.xml','customUI/customUI.xml','xl/part.xml?x=1','xl/part.xml#x','xl/new:part.xml']):
    archive_cases[f'bad-path-{i}-{name}']=(mutate_zip(base,extra=[(name,tiny)]),False)
for i,(target,mode) in enumerate([('https://example.invalid/a','External'),('file:///C:/f','External'),('https://example.invalid/a',''),('//server/file',''),('sheet.xml','external'),('sheet.xml','EXTERNAL'),('sheet.xml','Sideways'),('../sheet.xml',''),('..%2fsheet.xml',''),('sheet.xml#frag',''),('sheet.xml?query','')]):
    archive_cases[f'bad-relation-{i}']=(add_rel(target,mode),False)
archive_cases['bad-macro-ctype']=(inject_content_type(base,'application/vnd.ms-excel.sheet.macroEnabled.main+xml'),False)
doctype='<!DOCTYPE root [<!ENTITY e "x">]><root>&e;</root>'
archive_cases['bad-dtd-utf8']=(mutate_zip(base,extra=[('xl/no.xml',doctype.encode())]),False)
archive_cases['bad-dtd-utf16']=(mutate_zip(base,extra=[('xl/no.xml',doctype.encode('utf-16'))]),False)
archive_cases['bad-defective-xml']=(mutate_zip(base,extra=[('xl/no.xml',b'<root>')]),False)
archive_cases['bad-truncated-zip']=(base[:-30],False)
tests=[]
for k,(raw,want) in archive_cases.items():
    got=strict_archive_model(raw);assert got==want,(k,got,want);count('independent_archive_policy',got,want)
    tests.append({'case':k,'expected':want,'actual_model':got,'length':len(raw)})
output={'groups':groups,'real_xlsx_parser':'openpyxl, synthetic only; ClosedXML/C# NOT_RUN','archive':'independent Python policy model, not product implementation','tests':tests,'fixture_observations':observed,'authority':'NONE','external_authenticity':'HOLD'}
Path(sys.argv[1]).write_text(json.dumps(output,ensure_ascii=False,indent=2)+'\n')
print(json.dumps({'groups':groups,'fixture_observations':observed},ensure_ascii=False))
