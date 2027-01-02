from pathlib import Path
import re,json,hashlib,fitz
from openpyxl import load_workbook
ROOT=Path(__file__).parent
C=ROOT.parent/'mmf-jan2-1705-c'
old=(C/'actual/desktop/Mmf.Core/PrimaryReportLayout.cs').read_text()
new=(C/'candidate/desktop/Mmf.Core/PrimaryReportLayout.cs').read_text()
weights=lambda t,name:[int(x) for x in re.search(name+r'\(\)=>\[([^\]]+)\]',t).group(1).split(',')]
d0,d1=weights(old,'DetailWeights'),weights(new,'DetailWeights')
assert d0==[10,6,10,13,10,10,10,14,8,9] and d1==[12]+d0[1:]
assert weights(old,'SummaryWeights')==weights(new,'SummaryWeights')
p=C/'artifacts/18453388174/primary-detail.pdf';x=C/'artifacts/18452064622/primary-detail.xlsx'
w=load_workbook(x,data_only=True)
rows=[[s.cell(r,1).value for r in range(6,s.max_row)] for s in w];assert rows==[['2024/01/01','2025/09/30'],['2024/01/01']]
for s in w:assert s['D6'].value.endswith(('45,000','8,000')) and '\n' in s['D6'].value
measures=[];tight=[]
for pgid,page in enumerate(fitz.open(p)):
 assert abs(page.rect.width-595.2)<.1 and abs(page.rect.height-841.68)<.1
 vertical=[d['rect'] for d in page.get_drawings() if .5<d['rect'].width<1.2 and d['rect'].height>100]
 centers=sorted({round((r.x0+r.x1)/2,2) for r in vertical})
 assert len(centers)==11,centers
 total=centers[-1]-centers[0];oldwidths=[b-a for a,b in zip(centers,centers[1:])]
 newwidths=[total*z/sum(d1) for z in d1]
 spans=[s for b in page.get_text('dict')['blocks'] for l in b.get('lines',[]) for s in l['spans'] if s['bbox'][1]>170 and s['bbox'][3]<vertical[0].y1+1]
 date_spans=[s for s in spans if s['text'].startswith(('2024/','2025/')) or s['text'] in ['0','1'] and s['origin'][0]<centers[1]]
 # All exact visible trade dates were wrapped to nine glyphs + tail.
 assert len(date_spans)==len(rows[pgid])*2
 for i in range(0,len(date_spans),2):
  a,b=date_spans[i:i+2]
  assert a['text']+b['text']==rows[pgid][i//2]
  actual=(a['bbox'][2]-a['bbox'][0])+(b['bbox'][2]-b['bbox'][0])
  inset=a['bbox'][0]-centers[0]
  assert actual>oldwidths[0]-2*inset
  assert actual<newwidths[0]-2*inset-2 # extra two-point conservative allowance
  measures.append(dict(page=pgid+1,date=rows[pgid][i//2],text_width=actual,old_cell=oldwidths[0],new_model_cell=newwidths[0],old_inset=inset,
      new_modeled_margin=newwidths[0]-2*inset-2-actual))
 for s in spans:
  xx,yy,xx1,yy1=s['bbox']
  col=next((i for i in range(10) if centers[i]<=xx<centers[i+1]),None)
  if col in (None,0):continue
  # Existing text line geometry only; actual cell content can combine spans
  # and Excel line-breaks may shift with new widths, not a redesign guarantee.
  if xx1>centers[col+1]+.5:continue
  width=xx1-xx
  if width>newwidths[col]-4:
   tight.append(dict(page=pgid+1,col=col,text=s['text'],width=width,new_cell=newwidths[col]))
print('actual artifact SHA256',hashlib.sha256(p.read_bytes()).hexdigest())
print('date evidence',measures)
print('other tight spans',tight)
(ROOT/'PRIMARY_ARTIFACT_LAYOUT.json').write_text(json.dumps(dict(pdf_sha=hashlib.sha256(p.read_bytes()).hexdigest(),dates=measures,other_tight=tight),ensure_ascii=False,indent=2))
