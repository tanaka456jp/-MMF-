"""Independent Linux input/publication model, no CLR/WPF/ClosedXML execution.
Synthetic only. Non-release check, never accepts malformed entries by dropping them.
"""
import io,itertools,json,re,sys,zipfile,hashlib,pathlib
from xml.etree import ElementTree as X
import xlsxwriter

def money(y,f):
    return ('('+f+')\n' if f is not None else '')+(y if y is not None else '—')

def shape_from_rows(header, rows, meta):
    # Generate the allowed coordinates from row enumeration (independent oracle).
    if header not in (2,3,4) or not all(len(vals)==header for vals in rows): return False
    coordinates={(r,c):v for r,row in enumerate(rows) for c,v in enumerate(row)}
    return all(k in coordinates and a is not None and coordinates[k]==money(*a) for k,a in meta.items())

def legacy_print(header, rows, meta):
    # Width switch rejects rows outside 2..4 but not different supported width.
    if header not in (2,3,4): return False
    for r,row in enumerate(rows):
        if len(row) not in (2,3,4): return False
        for c,actual in enumerate(row):
            if (r,c) in meta:
                a=meta[r,c]
                if a is None or actual!=money(*a):return False
    return True

def legacy_excel(header,rows,meta):
    if header not in (2,3,4) or any(len(row)!=header for row in rows):return False
    return all(0<=r<len(rows) and 0<=c<header and a is not None and rows[r][c]==money(*a) for (r,c),a in meta.items())

def proposed_predicate(header,rows,meta):
    if header not in (2,3,4):return False
    for row in rows:
        if len(row)!=header:return False
    for (r,c),a in meta.items():
        if r<0 or r>=len(rows) or c<0 or c>=header or a is None or rows[r][c]!=money(*a):return False
    return True

validvals=[(None,None),('0','0'),('1,000',None),(None,'1'),('-0.0000000000000000000000000001','79,228,162,514,264,337,593,543,950,335'),('12,310.001','-1,230.4056')]
results={}
def bump(k):results[k]=results.get(k,0)+1
for h,n,w,a in itertools.product(range(2,5),range(1,4),range(2,5),validvals):
 rows=[[money(*a)]*w for _ in range(n)]
 for r,c in itertools.product(range(-1,n+1),range(-1,max(h,w)+1)):
  for entry in (a, ('123','4'),None):
   m={(r,c):entry}
   truth=shape_from_rows(h,rows,m); xp=legacy_print(h,rows,m); ex=legacy_excel(h,rows,m); new=proposed_predicate(h,rows,m)
   assert ex==truth and truth==new
   bump('cases');bump('valid' if truth else 'reject');bump('old_print_false_admissions' if xp and not truth else 'others')
   if xp and not truth:
    bump('old_print_false_admissions_wrong_width' if w!=h else 'old_print_false_admissions_outside_map')
# Multi-entry with one valid item, one bad second entry, 2nd page only.
for h,n in itertools.product(range(2,5),range(1,5)):
 a=validvals[-1]; rr=[[money(*a)]*h for _ in range(n)]
 for invalid in [(-1,0),(n,1),(0,-1),(0,h)]:
  first={(0,0):a}
  pairs=[(h,rr,first),(h,rr,dict(first, **{}))];pairs[1][2][invalid]=a
  assert all(legacy_print(*p) for p in pairs) and not all(proposed_predicate(*p) for p in pairs)
  bump('two_page_mixed')
# Genuine OOXML generated and re-read on Linux with independent library; NOT product output.
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
stream=io.BytesIO()
with xlsxwriter.Workbook(stream,{'in_memory':True}) as w:
 s=w.add_worksheet('synthetic')
 main=w.add_format({'font_size':11,'bold':True});sub=w.add_format({'font_size':8})
 align=w.add_format({'align':'right','text_wrap':True})
 singles=w.add_format({'align':'right','text_wrap':True,'font_size':11,'bold':True})
 seq=[(y,f) for y in ('0','1,234.5001','-0.0000000000000000000000000001',None) for f in ('0','0.0000000000000000000000000001','-79,228,162,514,264,337,593,543,950,335',None)]
 for i,(y,f) in enumerate(seq):
  s.write_string(i,0,'SYN'+str(i))
  if f is None:s.write_string(i,1,y or '—',singles)
  else: assert s.write_rich_string(i,1,sub,'('+f+')\n',main,y or '—',align)==0
with zipfile.ZipFile(stream) as z:
 sr=X.fromstring(z.read('xl/sharedStrings.xml'));sheet=X.fromstring(z.read('xl/worksheets/sheet1.xml'))
 rows=sheet.findall('.//m:row',ns);assert len(rows)==len(seq)
 for t,((y,f),line) in enumerate(zip(seq,rows),1):
  cells=line.findall('m:c',ns); assert len(cells)==2 and cells[1].get('r')=='B'+str(t)
  si=sr[int(cells[1].findtext('m:v',namespaces=ns))]
  assert ''.join(z.text or '' for z in si.findall('.//m:t',ns))==money(y,f)
  if f is not None:
   runs=si.findall('m:r',ns); assert len(runs)==2
   assert [q.find('m:rPr/m:sz',ns).get('val') for q in runs]==['8','11'] and runs[1].find('m:rPr/m:b',ns) is not None
   bump('ooxml_two_size_one_row')
  else:bump('ooxml_yen_only_one_row')
 print(json.dumps(results,sort_keys=True,indent=2))
