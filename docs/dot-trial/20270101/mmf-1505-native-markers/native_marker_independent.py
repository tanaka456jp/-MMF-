from openpyxl import Workbook,load_workbook
from pathlib import Path
import re,json
root=Path(__file__).resolve().parent
src=Path("mmf-01-1505-calc-a/candidate/formal/desktop/Mmf.Core/TransferBalanceEvidence.cs").read_text()
oldsrc=Path("mmf-01-1505-calc-a/base/formal/desktop/Mmf.Core/NativeCalculation.cs").read_text()
words=re.findall(r'"([^"]+)"',re.search(r'new\[\]\{([^}]+)\}\s*\.Any\(w=>value.Contains',src,re.S).group(1))
oldwords=re.findall(r'"([^"]+)"',re.search(r'new\[\]\{([^}]+)\}\.Any\(note.Contains\)',oldsrc,re.S).group(1))
corr=["取消","取り消","訂正","キャンセル"];phrase="利金・分配金等からの振替"
rows=[]
for kind in ["買付","売付","再投資"]:
 for n,a in [("",""),("合成原本","3,500"),(phrase,""),("",phrase),("取消",""),("","訂正"),("原本出庫",""),("","お預り"),(phrase,"分割"),("払戻",""),("","原本資本払戻")]:
  rows.append((kind,n,a))
w=Workbook();s=w.active;s.append(["kind","note","amount marker"])
for row in rows:s.append(row)
p=root/"marker-independent.xlsx";w.save(p);w.close()
w=load_workbook(p,read_only=True);out=list(w.active.values)[1:];w.close()
counts=dict(old_false=0,old_hold=0,normal=0)
for (k,n,a),(ok,on,oa) in zip(rows,out):
 n=n or "";a=a or "";assert (ok,on or "",oa or "")==(k,n,a)
 old=not any(x in n.replace(phrase,"") for x in oldwords) and not any(x in n+a for x in corr)
 n_new=n.replace(phrase,"") if k=="再投資" else n
 a_new=a.replace(phrase,"") if k=="再投資" else a
 new=not any(x in n_new or x in a_new for x in words+corr)
 assert not (not old and new)
 if old and not new:counts["old_false"]+=1
 elif not old:counts["old_hold"]+=1
 else:counts["normal"]+=1
print(json.dumps(counts),len(rows),"physical synthetic rows; no CLR")
