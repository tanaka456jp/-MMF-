from io import BytesIO
import xlsxwriter, itertools, json, sys
from zipfile import ZipFile
import xml.etree.ElementTree as X
from openpyxl.utils.cell import range_boundaries,get_column_letter
N='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
mem=BytesIO(); w=xlsxwriter.Workbook(mem,{'in_memory':True}); sh=w.add_worksheet('Source'); other=w.add_worksheet('Other')
vals=[-.125,0,.25,1.5,2,-1.5]
for s in (sh,other):
 for row in range(1,14):
  for col in range(1,10):
   s.write_number(row-1,col-1,vals[(row+col)%6])
def rule(s,ref,num,formula,extra=None):
 f=w.add_format(num)
 d={'type':'formula','criteria':formula,'format':f}
 if extra:d['multi_range']=extra
 s.conditional_format(ref,d)
rule(sh,'A1:B3',{'num_format':'0%'},'=1=1')
rule(sh,'B2:C2',{'num_format':'# ?/?'},'=1=0','B2:C2 G4:G7')
rule(sh,'A1:A13',{'bold':True},'=1=1')
rule(sh,'F2:G9',{'num_format':'#,##0.00'},'=1=1')
rule(sh,'D2:D8',{'num_format':'0.00 \\%'},'=1=1')
rule(sh,'I13',{'num_format':9},'=1=0')
rule(sh,'H3:H5',{'num_format':12},'=1=1')
rule(other,'B1:B13',{'num_format':'0.00%'},'=1=1')
w.close(); ze=ZipFile(BytesIO(mem.getvalue())); styles=X.fromstring(ze.read('xl/styles.xml')); dxfs=list(styles.find(N+'dxfs')); result={}
for name,ix in [('Source',1),('Other',2)]:
 root=X.fromstring(ze.read(f'xl/worksheets/sheet{ix}.xml'))
 ranges=[]
 for block in root.findall(N+'conditionalFormatting'):
  for rule in block.findall(N+'cfRule'):
   fmt=dxfs[int(rule.attrib['dxfId'])].find(N+'numFmt')
   if fmt is None:continue
   # Source-only reference for the finite generated number format dictionary, not a general parser.
   c=fmt.get('formatCode');i=int(fmt.attrib['numFmtId'])
   if i in (9,10,12,13,67,68,69,70) or c in ('0%','# ?/?','0.00%'):
    ranges.extend(range_boundaries(a) for a in block.attrib['sqref'].split())
 implicit=0;hold=0;preserved=0
 for row in range(1,14):
  for col in range(1,10):
   ref=f'{get_column_letter(col)}{row}'
   cell=root.find('.//'+N+'c[@r="'+ref+'"]')
   assert cell is not None and cell.get('s') in (None,'0')
   assert float(cell.findtext(N+'v'))==vals[(row+col)%6]
   raw_any=any(a<=col<=c and b<=row<=d for a,b,c,d in ranges)
   intervals=[]
   for a,b,c,d in sorted(ranges,key=lambda it:it[1]):
    if not a<=col<=c:continue
    if not intervals or intervals[-1][1]+1<b:intervals.append([b,d])
    elif d>intervals[-1][1]:intervals[-1][1]=d
   indexed=any(b<=row<=d for b,d in intervals)
   expected=(col<=2 and row<=3 or col in (2,3) and row==2 or col==7 and 4<=row<=7 or col==9 and row==13 or col==8 and 3<=row<=5) if name=='Source' else col==2
   assert indexed==raw_any==expected,(name,ref,indexed,raw_any,expected)
   hold+=bool(expected);preserved+=not expected
 result[name]={'HOLD':hold,'unchanged':preserved}
print('serialized in-memory XLSX:',len(mem.getvalue()),'bytes;',len(dxfs),'differential styles;',json.dumps(result))
