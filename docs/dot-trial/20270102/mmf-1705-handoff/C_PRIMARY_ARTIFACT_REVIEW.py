"""Approved existing synthetic artefact review + conservative layout-only model.
Never starts Excel, WPF, C#, an action or a runner; no customer input.
"""
from pathlib import Path
from hashlib import sha256
from io import BytesIO
from collections import defaultdict
from copy import deepcopy
from zipfile import ZipFile
from datetime import date,timedelta
from fractions import Fraction
import re,json
import fitz
import openpyxl
from fontTools.ttLib import TTFont
from xml.etree import ElementTree as ET

root=Path(__file__).parent
artefacts=root/'artifacts'
expected={
 '18453388174':'5d219db3a7c9523619695b1e3096aca36d7a20b81bb2513301203a9c1a864d4b',
 '18452064622':'2c4e9d6b5975fde2040a0cf37da206da985494b610ff50038d0301b84de2b0b0',
 '18453492508':'92f4de4722fba4ee5cf25cc3c520b4905049fe10c6d2cb9c62ec83c202d2945f'}
for id,digest in expected.items():assert sha256((artefacts/(id+'.zip')).read_bytes()).hexdigest()==digest

def normal(text):return ''.join(str(text or '').split())
def grid(page,ncols,nrows):
 xs=set();ys=set()
 for dr in page.get_drawings():
  if dr.get('fill')!=(0.,0.,0.):continue
  r=dr['rect']
  if r.width<1.2 and r.height>10:xs.add(round((r.x0+r.x1)/2,3))
  if r.height<1.2 and r.width>100:ys.add(round((r.y0+r.y1)/2,3))
 xs=sorted(xs);ys=sorted(ys)
 assert len(xs)==ncols+1,len(xs)
 assert len(ys)==nrows+1,len(ys)
 return xs,ys

def cell_chars(page,xs,ys):
 cells=defaultdict(list)
 for b in page.get_text('rawdict')['blocks']:
  for l in b.get('lines',[]):
   for s in l.get('spans',[]):
    for c in s['chars']:
     rect=c['bbox'];x=(rect[0]+rect[2])/2;y=(rect[1]+rect[3])/2
     for r in range(len(ys)-1):
      if not ys[r]<y<ys[r+1]:continue
      for col in range(len(xs)-1):
       if xs[col]<x<xs[col+1]:
        cells[r,col].append((round(c['origin'][1],1),c['origin'][0],c['c'],s['font'],s['size'],rect))
        break
 return cells

def load_pair(name):
 w=artefacts/'18452064622'/(name+'.xlsx')
 p=artefacts/'18453388174'/(name+'.pdf')
 return openpyxl.load_workbook(w,rich_text=True),fitz.open(p)

orig_core=(root/'actual/desktop/Mmf.Core/PrimaryReportLayout.cs').read_text()
new_core=(root/'candidate/desktop/Mmf.Core/PrimaryReportLayout.cs').read_text()
def weights(src,name):return [int(x) for x in re.search(name+r'Weights\(\)=>\[([^]]+)\]',src)[1].split(',')]
old=weights(orig_core,'Detail');new=weights(new_core,'Detail')
assert old==[10,6,10,13,10,10,10,14,8,9] and new==[12,*old[1:]]
assert weights(orig_core,'Summary')==weights(new_core,'Summary')
assert 'DetailLandscape=false' in orig_core and 'DetailLandscape=false' in new_core
assert 'ForeignFontPoints=8' in orig_core and 'ForeignFontPoints=8' in new_core
assert 'YenFontPoints=11' in orig_core and 'YenFontPoints=11' in new_core

def text_height(value,width,font,minimum):
 cap=max(4,int(width*0.72*10/font))
 lines=sum(max(1,(sum(1 if ord(ch)<=127 else 2 for ch in line)+cap-1)//cap)
           for line in str(value or '').replace('\r\n','\n').replace('\r','\n').split('\n'))
 return max(minimum,lines*(font+5)+10)
def heights(sheet,weights):
 widths=[w/sum(weights)*96 for w in weights]
 old_heights={}
 for row,minheight,font in [(1,30,15),(2,34,11),(3,40,11),(4,40,11),(sheet.max_row,28,11)]:
  old_heights[row]=text_height(sheet.cell(row,1).value,sum(widths),font,minheight)
 old_heights[5]=max(text_height(sheet.cell(5,i+1).value,w,11,25) for i,w in enumerate(widths))
 for row in range(6,sheet.max_row):
  old_heights[row]=max(text_height(sheet.cell(row,i+1).value,w,11,30) for i,w in enumerate(widths))
 return old_heights
# Actual same-run legacy synthetic PDF embeds all regular Yu Gothic UI digit
# glyphs, whereas the primary subset omits some unused digit glyphs.
font_advance={}
with fitz.open(artefacts/'18453492508/synthetic-print.pdf') as legacy:
 for p in legacy:
  for f in p.get_fonts(full=True):
   if 'YuGothicUI-Regular' not in f[3]:continue
   t=TTFont(BytesIO(legacy.extract_font(f[0])[3]));cmap=t.getBestCmap()
   if not all(ord(ch) in cmap for ch in '0123456789/'):continue
   font_advance={ch:Fraction(t['hmtx'].metrics[cmap[ord(ch)]][0],t['head'].unitsPerEm) for ch in '0123456789/'}
   break
  if font_advance:break
assert len(font_advance)==11 and len({font_advance[c] for c in '0123456789'})==1
date_em=8*font_advance['0']+2*font_advance['/']
actual=[]
data_matches=0
amount_pairs=0
detail_wraps=0
summary_dates=0
max_other_line_risk=[]
old_heights_list=[];new_heights_list=[]
for name in ('primary-detail','primary-summary'):
 wb,pdf=load_pair(name)
 assert len(wb.worksheets)==len(pdf)==(2 if name=='primary-detail' else 1)
 for p,sheet in zip(pdf,wb.worksheets):
  assert str(sheet['A2'].value).startswith('顧客：SYNPRIMARY / 2024-01-01')
  portrait=name=='primary-detail'
  assert sheet.page_setup.orientation==('portrait' if portrait else 'landscape')
  assert abs(p.rect.width-(595.2 if portrait else 841.68))<1 and abs(p.rect.height-(841.68 if portrait else 595.2))<1
  nrow=sheet.max_row-6;ncol=sheet.max_column
  xs,ys=grid(p,ncol,nrow);chars=cell_chars(p,xs,ys)
  date_cols=(0,) if portrait else (0,1)
  for r in range(nrow):
   for col in range(ncol):
    v=sheet.cell(r+6,col+1).value
    data=sorted(chars[r,col])
    text=''.join(c[2] for c in data)
    assert normal(text)==normal(v),(name,sheet.title,r,col,text,v)
    data_matches+=1
    if portrait and col in (3,7):
     baselines=sorted({c[0] for c in data})
     assert len(baselines)==2,(name,r,col,baselines)
     top=[c for c in data if c[0]==baselines[0]]
     bottom=[c for c in data if c[0]==baselines[1]]
     assert normal(''.join(c[2] for c in top)).startswith('(')
     assert max(c[4] for c in top)<min(c[4] for c in bottom)
     assert all('Bold' in c[3] for c in bottom if c[2].strip())
     amount_pairs+=1
    if col in date_cols and normal(v):
     assert re.fullmatch(r'[0-9]{4}/[0-9]{2}/[0-9]{2}',str(v))
     baselines={c[0] for c in data if c[2].strip()}
     if portrait:
      assert len(baselines)==2  # actual current fixed PDF counterexample
      detail_wraps+=1
      assert all('YuGothicUI-Regular' in c[3] for c in data)
      size=max(c[4] for c in data)
      for c in data:
       if c[2] in font_advance:
        observed=(c[5][2]-c[5][0])/c[4]
        assert abs(observed-float(font_advance[c[2]]))<0.002
      datewidth=(xs[1]-xs[0]);inset=min(c[5][0] for c in data)-xs[0]
      old_available=datewidth-2*inset
      model_ratio=(new[0]/sum(new))/(old[0]/sum(old))
      new_width=datewidth*model_ratio
      # Six points of combined insets/rounding allowance; deliberately
      # more conservative than the actual observed symmetric inset.
      new_available=new_width-6
      demand=float(date_em)*size
      assert old_available<demand<new_available
      actual.append({'page':sheet.title,'date':str(v),'actual_lines':len(baselines),'actual_font_pt':round(size,4),
                     'actual_cell_pt':round(datewidth,4),'actual_model_available_pt':round(old_available,4),
                     'font_advance_demand_pt':round(demand,4),'candidate_model_cell_pt':round(new_width,4),
                     'candidate_model_min_available_pt':round(new_available,4)})
     else:
      assert len(baselines)==1;summary_dates+=1
    if portrait and col>0 and normal(v):
     cell_width=xs[col+1]-xs[col]
     new_width=cell_width*(new[col]/sum(new))/(old[col]/sum(old))
     max_span_width=max(max(c[5][2] for c in data if c[0]==y)-min(c[5][0] for c in data if c[0]==y) for y in {c[0] for c in data})
     # Source note can wrap more; numeric/detail text in existing fixture
     # should still fit every observed line conservatively.
     if max_span_width>new_width-3:
      max_other_line_risk.append((sheet.title,r,col,round(max_span_width,3),round(new_width-3,3)))
  if portrait:
   old_height=heights(sheet,old);new_height=heights(sheet,new)
   for r,h in old_height.items():assert abs(sheet.row_dimensions[r].height-h)<.01,(sheet.title,r,h,sheet.row_dimensions[r].height)
   assert sum(new_height.values())<=740
   old_heights_list.append(old_height);new_heights_list.append(new_height)
  else:
   assert tuple(sheet.cell(8,col).value for col in range(4,9))==('50','300','150','350','350')
   assert tuple(sheet.cell(10,col).value for col in range(4,9))==('50','200','150','250','250')
 wb.close();pdf.close()
assert data_matches==70 and amount_pairs==6 and detail_wraps==3 and summary_dates==7
# All calendar dates in a broad practical range have the same total glyph advance
# in the actual same-run font; date extremes are explicitly included.
d=date(1900,1,1);count=0
while d<=date(2100,12,31):
 s=f'{d.year:04}/{d.month:02}/{d.day:02}'
 assert sum(font_advance[c] for c in s)==date_em
 d+=timedelta(days=1);count+=1
for d in (date.min,date.max):
 s=f'{d.year:04}/{d.month:02}/{d.day:02}'
 assert sum(font_advance[c] for c in s)==date_em
count+=2

# Model physical workbook copy only: change column width attributes and row
# heights according to exact product layout formula; preserve values/rich texts.
NS='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
source=artefacts/'18452064622/primary-detail.xlsx'
source_digest=sha256(source.read_bytes()).hexdigest()
model=root/'model-primary-detail.xlsx'
with ZipFile(source) as zin,ZipFile(model,'w') as zout:
 for entry in zin.infolist():
  raw=zin.read(entry)
  m=re.fullmatch(r'xl/worksheets/sheet([12])\.xml',entry.filename)
  if m:
   idx=int(m[1])-1;xml=ET.fromstring(raw)
   cols=xml.find(NS+'cols');old_cols=[]
   for col in cols:
    for i in range(int(col.attrib['min']),int(col.attrib['max'])+1):
     old_cols.append((i,deepcopy(col)))
   assert len(old_cols)==10
   for c in list(cols):cols.remove(c)
   for i,col in old_cols:
    before=old[i-1]/sum(old)*96;after=new[i-1]/sum(new)*96
    col.attrib.update(min=str(i),max=str(i),width=str(float(col.attrib['width'])+after-before))
    cols.append(col)
   for row in xml.iter(NS+'row'):
    r=int(row.attrib['r'])
    if r in new_heights_list[idx]:row.attrib['ht']=str(new_heights_list[idx][r])
   raw=ET.tostring(xml,encoding='utf-8',xml_declaration=True)
  zout.writestr(entry,raw)
assert sha256(source.read_bytes()).hexdigest()==source_digest
wb_old=openpyxl.load_workbook(source,rich_text=True);wb_new=openpyxl.load_workbook(model,rich_text=True)
for a,b in zip(wb_old,wb_new):
 assert a.max_row==b.max_row and a.max_column==b.max_column and a.print_area==b.print_area
 assert a.page_setup.orientation==b.page_setup.orientation=='portrait'
 for i in range(1,a.max_row+1):
  for j in range(1,a.max_column+1):
   x,y=a.cell(i,j),b.cell(i,j)
   assert x.value==y.value and x.style_id==y.style_id,(i,j,x.value,y.value)
 assert b.column_dimensions['A'].width>11.2
wb_old.close();wb_new.close()
result={
 'source_run':53267535796,'product_sha':'afa08ffbfcd4f5a78b8dcd2c2dd75f8f2530d97d',
 'test_sha':'9ffdf6eddc56e21de8def9d5b3b841ff5fc239e5','artifact_zip_sha256':expected,
 'actual_pdf_pages':{'detail_portrait':2,'summary_landscape':1},
 'data_cells_exact_after_whitespace_normalization':data_matches,'actual_foreign_above_yen_smaller_and_yen_bold':amount_pairs,
 'actual_detail_dates_wrapped':detail_wraps,'actual_summary_dates_unwrapped':summary_dates,
 'actual_detail_date_splits_and_model':actual,
 'font_advance_em':{k:str(v) for k,v in font_advance.items()},'uniform_date_glyph_width_em':str(date_em),
 'model_calendar_dates':count,'model_old_weights':old,'model_new_weights':new,'old_model_heights':old_heights_list,
 'new_model_heights':new_heights_list,'model_other_line_risks':max_other_line_risk,
 'model_xlsx_sha256':sha256(model.read_bytes()).hexdigest(),'artifact_input_preserved':True,
 'candidate_real_excel_pdf':'NOT_RUN','candidate_native_clr_wpf':'NOT_RUN'}
(root/'PRIMARY_ARTIFACT_RESULT.json').write_text(json.dumps(result,ensure_ascii=False,indent=2))
print(json.dumps({k:v for k,v in result.items() if k not in ('artifact_zip_sha256','font_advance_em')},ensure_ascii=False,indent=2))
