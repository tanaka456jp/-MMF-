"""Product-shaped state model: GUI options reachable with one synthetic USD/Specific buy.
Actual WPF/CLR is not executed. No disk save, no DB, no real input.
"""
import contextlib,io,json,runpy
from collections import Counter
from pathlib import Path
w=Path(__file__).resolve().parent
with contextlib.redirect_stdout(io.StringIO()):
 traced=runpy.run_path(str(w/'check_model.py'))
before,after=traced['before'],traced['after']
# p=0 Nomura MMF, p=1 SBI MMF. Toggling from SBI to Nomura leaves quote/digits unset.
# Explicit original yen amount accepts all 4 conversion rounding choices with or without VBA evidence.
def options(cond):
 p,q,d,r,v=cond
 yield 'profile',0,(1,1,4,r,v) if not p else (0,None,None,r,v)
 if not p:
  for x in (1,100,10000):
   if q!=x:yield f'quote:{x}',1,(p,x,d,r,v)
  for x in range(5):
   if d!=x:yield f'decimals:{x}',2,(p,q,x,r,v)
 for x in range(4):
  if r!=x:yield f'round:{x}',3,(p,q,d,x,v)
 yield 'evidence',5 if v else 4,(p,q,d,r,not v)
 # Clicks reflect an explicit operation; model explicit affirm/revoke rather
 # than HTML/WPF directly toggling an unknowable starting checkbox value.
 yield 'affirm',6,cond
 yield 'revoke',7,cond
 yield 'calculate',8,cond
def drive(eng,flags,idx,cond):
 ch,out=eng
 if idx<6:return (False if flags[idx] else ch,False)
 if idx==6:return (True,False if not ch else out)
 if idx==7:return (False,False)
 if idx==8:return (ch,ch and None not in cond)
 raise Exception()
stats=Counter()
def walk(cond,old,new,last,rev,depth,oldStale=False,newStale=False):
 if depth==0:
  stats['paths']+=1;stats['old_recalculated_without_current_confirmation']+=oldStale;stats['new_recalculated_without_current_confirmation']+=newStale
  return
 for name,idx,c in options(cond):
  oo=drive(old,before,idx,c);nn=drive(new,after,idx,c)
  rr=rev+(idx<6)
  ll=rr if idx==6 else None if idx==7 else last
  assert nn[0]==(ll==rr)
  walk(c,oo,nn,ll,rr,depth-1,oldStale or (idx==8 and oo[1] and ll!=rr),newStale or (idx==8 and nn[1] and ll!=rr))
walk((0,1,0,0,False),(True,True),(True,True),0,0,4)
assert stats['old_recalculated_without_current_confirmation']>0 and not stats['new_recalculated_without_current_confirmation']
out={'scope':'4 explicit selector/affirm/revoke/calculate operations, Nomura/SBI USD specific with known original yen amount, model only','result':dict(stats),'C#/WPF':'NOT_RUN'}
print(json.dumps(out,indent=2))
