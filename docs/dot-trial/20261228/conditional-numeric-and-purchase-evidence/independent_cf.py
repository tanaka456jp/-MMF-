"""Independent actual synthetic ZIP producer/wire reader and interval-vs-cell oracle. Not ClosedXML."""
import io,zipfile,xml.etree.ElementTree as E,collections,json
from openpyxl import Workbook,load_workbook
from openpyxl.formatting.rule import Rule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
from openpyxl.styles import PatternFill
from openpyxl.utils.cell import range_boundaries
from bisect import bisect_right
S='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
def T(n):return S+n
data=[('B2:D4 G6:H8',9,'0%','FALSE',False),('C3:E5',167,'# ?/?','1=1',False),('B1:C2',168,'0.00 "units"','TRUE',True),('E4:G7',None,None,'TRUE',True),('A10:A10 C10:D10',10,'0.00%','1=2',False),('B5:B6',164,'0.00 \\%','TRUE',True),('G2:G2',12,'# ?/?','1=1',True),('D4:D5',169,'0.000','FALSE',False)]
w=Workbook();w.active.title='input';peer=w.create_sheet('other')
for sh in w:
 for row in sh.iter_rows(min_row=1,max_row=11,min_col=1,max_col=9):
  for c in row:c.value=0.5
for rng,i,fmt,f,stop in data:
 dxf=DifferentialStyle(numFmt=NumberFormat(numFmtId=i,formatCode=fmt)) if i else DifferentialStyle(fill=PatternFill(fill_type='solid',fgColor='FFEEEEEF'))
 w.active.conditional_formatting.add(rng,Rule(type='expression',formula=[f],stopIfTrue=stop,dxf=dxf))
buf=io.BytesIO();w.save(buf); raw=buf.getvalue();again=load_workbook(io.BytesIO(raw))
oracle={(r,c) for rng,i,*rest in data if i in (9,10,12,167) for rg in rng.split() for c1,r1,c2,r2 in [range_boundaries(rg)] for r in range(r1,r2+1) for c in range(c1,c2+1)}
assert len(again.active.conditional_formatting)==8
with zipfile.ZipFile(io.BytesIO(raw)) as z:
 dxs=E.fromstring(z.read('xl/styles.xml')).find(T('dxfs')); out={}
 for n in [1,2]:
  col_ranges=collections.defaultdict(list);sh=E.fromstring(z.read(f'xl/worksheets/sheet{n}.xml'))
  for group in sh.findall(T('conditionalFormatting')):
   for rule in group.findall(T('cfRule')):
    fmt=dxs[int(rule.get('dxfId'))].find(T('numFmt'))
    if fmt is None:continue
    # Based on exact ClosedXML 0.105.1 loader: explicit built-in ID wins.
    i=int(fmt.attrib['numFmtId']); activated=i in (9,10,12,13) if i<164 else fmt.get('formatCode')=='# ?/?'
    if not activated:continue
    for rg in group.attrib['sqref'].split():
     lo,top,hi,bottom=range_boundaries(rg)
     for c in range(lo,hi+1):col_ranges[c].append((top,bottom))
  merged={}
  for c,ivs in col_ranges.items():
   rr=[]
   for a,b in sorted(ivs):
    if not rr or rr[-1][1]+1<a:rr.append([a,b])
    else:rr[-1][1]=max(rr[-1][1],b)
   merged[c]=rr
  covered=set()
  for r in range(1,12):
   for c in range(1,10):
    v=merged.get(c,[]);i=bisect_right([x[0] for x in v],r)-1
    if i>=0 and r<=v[i][1]:covered.add((r,c))
  assert covered==(oracle if n==1 else set());out[n]={'covered':len(covered),'unaffected':99-len(covered)}
 print(json.dumps({'realSyntheticOOXML':True,'rectangles':sum(len(d[0].split()) for d in data),'rules':len(data),'matrix':out,'scopedCoordinates':198,'actualFormulaEvaluation':False,'actualClosedXML':False}))
