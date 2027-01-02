"""Synthetic two-period stock/bond evidence only. No CLR, Excel, tax, private files or market calls."""
from io import BytesIO
from collections import Counter,defaultdict
from decimal import Decimal as D
from datetime import date,timedelta
import hashlib,json,re,unicodedata
from openpyxl import Workbook,load_workbook

def identity(s):
    return ' '.join(unicodedata.normalize('NFKC',s).upper().split())
def parse_page(raw):
    if any(c not in '0123456789０１２３４５６７８９PpＰｐ.． 　' for c in raw):
        return None
    m=re.fullmatch(r'(?:P\.? *)?([0-9]{1,32})',identity(raw),re.ASCII)
    if not m:return None
    return m[1].lstrip('0') or None
def doc_key(s):
    return '/'.join(part.strip() for part in identity(s).split('/'))
def tofull(s):
    return ''.join(chr(ord(c)+0xfee0) if 33<=ord(c)<=126 else c for c in s)
def aliases(n):
    return [str(n),str(n).zfill(4),'p'+str(n),'P.'+str(n),'P.0'+str(n),'p. 0'+str(n),
            'Ｐ．'+tofull(str(n)),tofull(str(n).zfill(5)),'ｐ　'+tofull(str(n))]
def evaluate_selected(obs, candidate):
    # Simulate the exact shared-opening handoff (all observation fields equal);
    # within each candidate preview the old CheckOriginalCutoffs remains active.
    raw=lambda r:(identity(r[2]),identity(r[3]))
    if len(set(map(raw,obs[:3])))!=3 or len(set(map(raw,obs[2:])))!=2:return False
    if not candidate:return len(set(map(raw,obs)))==len(obs)
    keys=[(doc_key(r[2]),parse_page(r[3])) for r in obs]
    return all(k[1] for k in keys) and len(set(keys))==len(keys)
def get_states(bond):
    q=D(100 if bond else 1)
    # Explicit historical basis, not FX at transfer. 20 units (+historical FX200/JPY24000)
    # move between accounts twice. The next period includes specific buy and partial general sale.
    g=[D(0)]*3;s=[100*q,D(1000),D(120000)];states=[(g[:],s[:])]
    for x in range(2):
        t=[20*q,D(200),D(24000)];g=[a+b for a,b in zip(g,t)];s=[a-b for a,b in zip(s,t)]
        states.append((g[:],s[:]))
    t=[10*q,D(200),D(30000)];s=[a+b for a,b in zip(s,t)]
    qty=10*q; ratio=qty/g[0];g=[g[0]-qty,g[1]*(1-ratio),g[2]*(1-ratio)]
    if not bond:g=[g[0]+10*q,g[1]+120,g[2]+18000]
    states.append((g,s))
    assert g==([30*q,D(300),D(36000)] if bond else [40*q,D(420),D(54000)])
    assert s==[70*q,D(800),D(102000)]
    return states

def run():
    counts=defaultdict(Counter);books=[];sz=0;sc=0;rows_read=0
    for bond in [False,True]:
        wb=Workbook();ws=wb.active;ws.title='Synthetic holdings'
        ws.append(['case','code','date','source','rawPage','generalQty','generalFX','generalJPY','specificQty','specificFX','specificJPY'])
        sets=[];states=get_states(bond)
        for n in (1,7,9,10,24,95):
            doc='Synthetic / ledger';listed=[n,n+1,n+2]
            cases=[]
            for prev in listed:
                for raw in aliases(prev):
                    for src in (doc,'SYNTHETIC / ledger','synthetic/LEDGER','Ｓｙｎｔｈｅｔｉｃ／ｌｅｄｇｅｒ'):
                        cases.append(('reuse',False,src,raw))
                for raw in aliases(prev):
                    cases.append(('distinct-doc',True,'Distinct / ledger',raw))
            for raw in aliases(n+3):cases.append(('distinct-folio',True,doc,raw))
            for raw in ('0','P.000','表紙','10/20','1a','P.⓪⑨','⑫','¹²','P١','0'*32+'1'):
                cases.append(('unreadable',False,'Distinct',raw))
            for reason,expected,src,raw in cases:
                cid=len(sets)+1
                sets.append((reason,expected))
                for i,(ds,pg) in enumerate([(doc,str(p)) for p in listed]+[(src,raw)]):
                    g,s=states[i]
                    ws.append([cid,'SEL',(date(2025,12,21)+timedelta(days=[0,4,8,20][i])).isoformat(),ds,pg,*g,*s])
                # Unrelated security must not be scanned by the candidate; duplicate
                # raw folio is intentional and would otherwise falsely block a valid case.
                ws.append([cid,'OTHER','2025-12-24',doc,str(n),0,0,0,9,7,900])
        b=BytesIO();wb.save(b);sz+=len(b.getvalue());b.seek(0)
        x=load_workbook(b,read_only=True,data_only=True); ws=x.active
        observations=defaultdict(list)
        for row in list(ws.values)[1:]:
            rows_read+=1
            cid,code,dt,src,pg,*nums=row
            if code=='SEL':
                i=len(observations[cid]);assert list(map(D,nums))==states[i][0]+states[i][1]
                assert isinstance(pg,str)
                observations[cid].append((cid,dt,src,pg))
        x.close()
        for cid,(reason,expected) in enumerate(sets,1):
            obs=observations[cid];assert len(obs)==4 and obs==sorted(obs,key=lambda r:r[1])
            old=evaluate_selected(obs,False);new=evaluate_selected(obs,True)
            counts[reason]['cases']+=1;counts[reason]['old_accept']+=old;counts[reason]['new_accept']+=new
            assert new==expected,(cid,reason,obs)
        books.append({'product':'bond-face100' if bond else 'stock-share','cases':len(sets),'closing_general':list(map(str,states[-1][0])),'closing_specific':list(map(str,states[-1][1]))})
        sc+=len(sets)
    result={'boundary':'Linux openpyxl-written-and-reloaded workbooks; original C# source guards model; no CLR/Windows/SQLite or source authenticity test','workbooks':books,'rows_read':rows_read,'cases':sc,'groups':counts}
    print(json.dumps(result,indent=2,ensure_ascii=False))
if __name__=='__main__':run()
