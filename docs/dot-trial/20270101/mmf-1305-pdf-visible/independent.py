import io,sys
from pathlib import Path
from tempfile import TemporaryDirectory
from contextlib import redirect_stdout
import pymupdf as fitz
from check_pdf import EXPECTED,verify
modes=('normal','split','hidden','transparent','white','overpaint')
with TemporaryDirectory() as d:
 p=Path(d)
 for mode in modes:
  path=p/(mode+'.pdf')
  with fitz.open() as doc:
   for num,tokens in enumerate(EXPECTED):
    page=doc.new_page(width=595.276,height=841.89)
    for j,t in enumerate(('SYNPRINT',*tokens)):
     pos=(70,80+j*45)
     if num==5 and j==1:
      if mode=='split':
       lead=t[:2];rest=t[2:]
       page.insert_text(pos,lead,fontsize=18)
       page.insert_text((pos[0]+fitz.get_text_length(lead,fontsize=18),pos[1]),rest,fontsize=18)
      elif mode=='hidden':page.insert_text(pos,t,fontsize=18,render_mode=3)
      elif mode=='transparent':page.insert_text(pos,t,fontsize=18,fill_opacity=0)
      elif mode=='white':page.insert_text(pos,t,fontsize=18,color=(1,1,1))
      else:
       page.insert_text(pos,t,fontsize=18)
       if mode=='overpaint':
        page.draw_rect(fitz.Rect(68,pos[1]-30,200,pos[1]+8),color=None,fill=(1,1,1),overlay=True)
     else:page.insert_text(pos,t,fontsize=18)
   doc.save(path)
  out=p/(mode+'_out'); log=io.StringIO()
  try:
   with redirect_stdout(log):verify(path,out)
   result='PASS'
  except AssertionError:result='HOLD'
  assert (out.exists() and 'MMF_EXCEL_PDF_STRUCTURE=PASS' in log.getvalue())==(result=='PASS')
  print(mode,result)
