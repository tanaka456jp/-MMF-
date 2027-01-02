from pathlib import Path
from itertools import product
from collections import Counter
import json,re,hashlib,datetime,io,zipfile,xml.etree.ElementTree as ET
import xlsxwriter
ROOT=Path('../mmf-01-1205-report-b')
BASE=ROOT/'base/desktop';CAND=ROOT/'candidate/desktop';INV=ROOT/'inventory'
def blob(p):
    data=p.read_bytes(); return hashlib.sha1(b'blob '+str(len(data)).encode()+b'\0'+data).hexdigest()
manifest=json.loads((ROOT/'inventory_verified.json').read_text())['blobs']
assert len(manifest)==108 and all(blob(INV/p)==v for p,v in manifest.items())
assert all(p.suffix=='.cs' and 'desktop' in p.parts for p in INV.rglob('*.cs'))
assert set(str(p.relative_to(INV)) for p in INV.rglob('*.cs'))==set(manifest)
# Static changed scope: reverse 20 callsite lines and remove only new helper and
# preflight block. Remaining full source must be byte-identical (not just
# extracted arithmetic).
old=(BASE/'Mmf.Core/ReferenceReports.cs').read_bytes()
new=(CAND/'Mmf.Core/ReferenceReports.cs').read_bytes()
assert blob(CAND/'Mmf.Core/ReferenceReports.cs')=='dd59eb03fe598ac03547df55473eec69548dab50'
helper_start=new.index(b'    // Keep the caller')
helper_end=new.index(b'    static string Day',helper_start)
stripped=new[:helper_start]+new[helper_end:]
s=stripped.index(b'                var amount=entry.Value;')
e=stripped.index(b'            }\n        }\n    }\n    static void PopulateExcel',s)
stripped=stripped[:s]+stripped[e:]
# Preserve all numeric arguments and branch guards.
stripped,n=re.subn(rb'PageAmount\((?:key|result\.Key)\.Currency,',b'new InlineReportAmount(',stripped)
assert n==20 and stripped==old
oldfmt=(BASE/'Mmf.Core/InlineReportAmount.cs').read_bytes()
newfmt=(CAND/'Mmf.Core/InlineReportAmount.cs').read_bytes()
a=newfmt.index(b'    // Required for secondary')
b=newfmt.index(b'    public string Primary',a)
assert newfmt[:a]+newfmt[b:]==oldfmt
assert blob(CAND/'Mmf.Core/InlineReportAmount.cs')=='559306eb5983963c8caf89aa6d347cb13958d61c'
assert blob(CAND/'Mmf.Tests/ReportRenderLayoutChecks.cs')=='437831852d7cef4ff551b02db97dd406c73ac843'
assert blob(CAND/'Mmf.App/ReportPrintLayoutSmoke.cs')=='5a9ea9dc9e8c6a4ddb289d5adefdfca86f948d95'
assert (BASE/'Mmf.App/ReportPrint.cs').read_bytes()==(CAND/'Mmf.App/ReportPrint.cs').read_bytes()
# Identify every declaration/usage and distinguish read-only renderer types
# or standalone fixture constructors from actual page metadata.
consumers={}
for p in INV.rglob('*.cs'):
    text=p.read_text(encoding='utf-8-sig')
    if re.search(r'\bInlineReportAmount\b',text):
        consumers[str(p.relative_to(INV))]=len(re.findall(r'\bInlineReportAmount\b',text))
assert set(p.split('/')[-1] for p in consumers)=={'ReferenceReports.cs','InlineReportAmount.cs','ReportPrint.cs','ReportPrintLayoutSmoke.cs','Program.cs','ReportRenderLayoutChecks.cs','ReportBalanceCell.cs','ReportBalanceRichChecks.cs'}
# Scoped contract with syntactically valid code, not a currency whitelist.
def rule(page,meta,fx):
    if fx is not None:
        return page is not None and len(page)==3 and all('A'<=c<='Z' for c in page) and page!='JPY' and meta==page
    return meta is None
def oracle(page,meta,fx):
    if fx is None:return meta is None
    allowed=page is not None and re.fullmatch(r'[A-Z][A-Z][A-Z]',page) is not None and page!='JPY'
    return allowed and page==meta
curr=[None,'','USD','AUD','CAD','GBP','NZD','EUR','JPY','ZZZ','usd','jpy','US','USDA','UЅD','ＵＳＤ','US🪙','USD ',' USD','US\x00','USD\r\n','各銘柄の通貨']
values=[None,'0','-0.01','0.0000000000000000000000000001','79,228,162,514,264,337,593,543,950,335']
counts=Counter()
for p,m,v in product(curr,curr,values):
    pred=rule(p,m,v)
    assert pred==oracle(p,m,v)
    counts['accepted' if pred else 'rejected']+=1
    if pred and v is not None and p not in {'USD','AUD','CAD','GBP','NZD'}:counts['syntactic_other_codes']+=1
# Distinct model preflight: entire Book layout rejects before rendering if one
# cell stale, inconsistent or unsupplied. Valid numeric strings identical.
def txt(y,fx):return y if fx is None else '('+fx+')\n'+y
def layout(pages,new_rule):
    if not 1<=len(pages)<=500:return False
    for currency,grid,amounts in pages:
        if any(len(row)!=4 for row in grid):return False
        if amounts is None:continue
        for (r,c),a in amounts.items():
            if a is None or not(0<=r<len(grid) and 0<=c<4):return False
            y,fx,meta=a
            if grid[r][c]!=txt(y,fx):return False
            if new_rule and not rule(currency,meta,fx):return False
    return True
book=[]
for currency in ['USD','AUD','CAD','GBP','NZD','JPY']:
    grid=[];meta={}
    for j,(y,f) in enumerate(product(['—','0','-123.4','123,456,789,012,345.0000000000001'],values)):
        if currency=='JPY' and f is not None:continue
        if currency!='JPY' and f is None:
            # Missing FX allowed for older source format; yen-only no metadata.
            pass
        grid.append([f'SYN-{currency}-{len(grid)+1}',txt(y,f),'Q1','SYN evidence'])
        meta[(len(grid)-1,1)]=(y,f,currency if f is not None else None)
    book.append((currency,grid,meta))
assert layout(book,False) and layout(book,True)
relabel=0;deletion=0;coherent=0
for currency,grid,attrs in book:
  for key,record in attrs.items():
    y,fx,meta=record
    if fx is None:continue
    for target in curr:
        mutated=[*book,(target,grid,attrs)]
        assert layout(mutated,False)
        assert layout(mutated,True)==(target==currency)
        if target!=currency:relabel+=1
    # Single amount loses tag, then all metadata removed: known separate limit
    changed=dict(attrs);changed[key]=(y,fx,None)
    assert layout([*book,(currency,grid,changed)],False) and not layout([*book,(currency,grid,changed)],True)
    # Optional metadata as a whole can still be removed; we do not claim a full
    # security binding or completeness guarantee.
    assert layout([*book,(currency,grid,None)],True)
    deletion+=1
# Coherent substitution of entire label + all tags preserves syntactic agreement.
currency,grid,attrs=book[0]
both={k:(a,b,'AUD' if b is not None else None) for k,(a,b,_) in attrs.items()}
assert layout([*book,('AUD',grid,both)],True)
coherent+=1
# Actual synthetic writer model; same old and new admitted input, exact byte
# equality, XML checks. Actual product ClosedXML/Windows NOT_RUN.
def write(pages,new_rule):
    if not layout(pages,new_rule):return b''
    buf=io.BytesIO()
    with xlsxwriter.Workbook(buf,{'in_memory':True}) as wb:
        wb.set_properties({'created':datetime.datetime(2027,1,1)})
        small=wb.add_format({'font_size':8,'bold':False})
        large=wb.add_format({'font_size':11,'bold':True})
        cell=wb.add_format({'font_size':11,'bold':True,'text_wrap':True,'align':'right'})
        for i,(currency,grid,attrs) in enumerate(pages,1):
            ws=wb.add_worksheet(f'P{i:03}')
            ws.write_string(0,0,currency)
            for r,row in enumerate(grid,1):
                for c,value in enumerate(row):
                    a=attrs.get((r-1,c)) if attrs else None
                    if a is not None and a[1] is not None:
                        y,fx,_=a;ws.write_rich_string(r,c,small,'('+fx+')\n',large,y,cell)
                    else:ws.write_string(r,c,value,cell if a else None)
    return buf.getvalue()
oldbytes=write(book,False);newbytes=write(book,True)
assert oldbytes==newbytes and len(newbytes)>0
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
count_rows=0;rich=0
with zipfile.ZipFile(io.BytesIO(newbytes)) as z:
    sst=ET.fromstring(z.read('xl/sharedStrings.xml'))
    for i,(currency,grid,attrs) in enumerate(book,1):
        xml=ET.fromstring(z.read(f'xl/worksheets/sheet{i}.xml'))
        cells={c.attrib.get('r'):c for c in xml.findall('.//m:c',ns)}
        for j,row in enumerate(grid,2):
            for k,col in enumerate('ABCD'):
                c=cells[col+str(j)];assert c.find('m:f',ns) is None
                si=sst[int(c.findtext('m:v',namespaces=ns))]
                text=''.join(e.text or '' for e in si.findall('.//m:t',ns))
                assert text==row[k]
                check=attrs.get((j-2,k))
                if check and check[1] is not None:
                    runs=si.findall('m:r',ns)
                    assert len(runs)==2 and runs[0].find('m:rPr/m:sz',ns).get('val')=='8'
                    assert runs[1].find('m:rPr/m:sz',ns).get('val')=='11'
                    assert runs[0].find('m:rPr/m:b',ns) is None and runs[1].find('m:rPr/m:b',ns) is not None
                    rich+=1
            count_rows+=1
bad=[*book,('JPY',book[0][1],book[0][2])]
assert not write(bad,True) # grid currently USD from explicit rebinding above
result={'manifest_blob_count':len(manifest),'all_production_amount_builders':n,'consumer_files':consumers,
        'binding_conditions':len(curr)**2*len(values),'binding_counts':counts,
        'foreign_page_relabels_rejected':relabel,'individual_currency_tag_removals_rejected':deletion,
        'whole_optional_collection_removal_not_detected':deletion,'coherent_rebinding_not_detected':coherent,
        'actual_surrogate_xlsx_exact_byte_match':True,'model_xlsx_size':len(newbytes),'model_xlsx_sha256':hashlib.sha256(newbytes).hexdigest(),'serialized_rows':count_rows,'rich_amount_cells':rich}
Path('result.json').write_text(json.dumps(result,ensure_ascii=False,indent=2));print(result)
