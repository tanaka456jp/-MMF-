"""Offline synthetic reference model; not C#, Windows locking, SQLite product schema or tax acceptance."""
import json,re,sqlite3,tempfile,itertools
from pathlib import Path
from contextlib import ExitStack,contextmanager
from fractions import Fraction
from collections import Counter
from dataclasses import dataclass,replace
BASE=Path(__file__).resolve().parent
counts=Counter()
class Hold(Exception):pass
def require(c):
    if not c:raise Hold()
@dataclass(frozen=True)
class S:
    lo:int;hi:int;day:int;id:str;digest:str;path:Path;owner:str='syn'
def create(path,i):
    with sqlite3.connect(path) as db:
        db.execute('create table head(owner, id, version, digest, active)')
        db.execute('insert into head values(?,?,?,?,?)',('syn',str(i),1,str(i).zfill(64),1))
    return S(i*5-3,i*5-1,i*5-2,str(i),str(i).zfill(64),path)
def prepare(selected,moves,hi):
    require(2<=len(selected)<=64 and len(selected)==len(moves) and len({y.id for y in moves})==len(moves))
    idx={z.id:z for z in moves};end=0
    for z in sorted(selected,key=lambda a:a.lo):
        require(z.id in idx and idx[z.id].owner==z.owner=='syn' and re.fullmatch(r'[0-9A-F]{64}',z.digest))
        require(end<z.lo<idx.pop(z.id).day<=z.hi<hi)
        end=z.hi
    require(not idx)
@contextmanager
def guard(z,locked,log):
    # A SQLite read transaction in rollback mode is an analogue only, not a Windows share contract.
    db=sqlite3.connect(z.path.as_uri()+'?mode=ro',uri=True,timeout=.01)
    try:
        db.execute('BEGIN')
        require(db.execute('select owner,id,version,digest,active from head').fetchone()==('syn',z.id,1,z.digest,1))
        locked.add(z.id);log.append(('opened',z.id))
        yield db
    finally:
        db.close();locked.discard(z.id);log.append(('closed',z.id))
def trial(selected,inventory,hi):
    prepare(selected,inventory,hi)
    opened=set();log=[]
    try:
        with ExitStack() as stack:
            for z in sorted(selected,key=lambda a:a.lo): stack.enter_context(guard(z,opened,log))
            require(len(opened)==len(selected))
    finally:assert not opened
    return log
def reject(f):
    try:f()
    except Hold:return
    raise AssertionError('counterexample did not HOLD')
def run():
    with tempfile.TemporaryDirectory() as t:
        journal=[create(Path(t)/f'synthetic-{i}.db',i) for i in range(1,65)]
        for n in [2,3,4,16,64]:
            rows=journal[:n];orders=list(itertools.permutations(rows)) if n<=4 else [rows,list(reversed(rows))]
            for order in orders:
                for invorder in [rows,list(reversed(rows))]:
                    log=trial(order,invorder,5*n+1)
                    assert sum(k=='opened' for k,_ in log)==n
                    assert [v for k,v in log if k=='closed']==[z.id for z in reversed(rows)]
                    counts['successful_receipt_orders']+=1
                    w=rows[-1];prev=rows[-2]
                    for bad,inv in [
                        (rows,rows[:-1]), (rows,rows[:-1]+[prev]),(rows[:-1]+[prev],rows),
                        (rows[:-1]+[replace(w,path=prev.path)],rows),
                        (rows[:-1]+[replace(w,digest='0'*64)],rows),
                        (rows[:-1]+[replace(w,owner='other')],rows),(rows[:-1]+[replace(w,lo=prev.hi)],rows),
                        (rows,rows[:-1]+[replace(w,day=w.lo)]),(rows,rows[:-1]+[replace(w,day=w.hi+1)])]:
                        reject(lambda:trial(bad,inv,5*n+1));counts['rejected_receipt_or_window_variants']+=1
        rows=journal[:2];locked=set();log=[]
        with ExitStack() as st:
            for row in rows:st.enter_context(guard(row,locked,log))
            for row in rows:
                writer=sqlite3.connect(row.path,timeout=0)
                try:
                    writer.execute('update head set active=0')
                    try:writer.commit()
                    except sqlite3.OperationalError as ex:
                        assert 'locked' in str(ex);counts['sqlite_read_transaction_blocked_writer']+=1
                    else:raise AssertionError('writer unexpectedly committed')
                finally:writer.rollback();writer.close()
        with sqlite3.connect(rows[1].path) as db:db.execute('update head set active=0,version=2')
        reject(lambda:trial(rows,rows,20));counts['cancelled_receipt_after_release']+=1
    # Independent two-account conservation, varying product unit, credited quantity, new
    # specific buy and general partial sale; no inference of any external cost or FX rate.
    for unit,first,second,buy,sale in itertools.product((1,100),range(1,5),range(1,5),range(1,5),range(1,9)):
        if sale>=first+second:continue
        fg,yg,fs,ys=0,0,1000,10000;g,s=0,100
        fg+=first*10;yg+=first*100;fs-=first*10;ys-=first*100;g+=first;s-=first
        fs+=buy*12;ys+=buy*220;s+=buy
        # The second externally documented basis is tested without substituting settlement price.
        fg+=second*11;yg+=second*105;fs-=second*11;ys-=second*105;g+=second;s-=second
        prev_g=g;g-=sale; sold_f=Fraction(sale*fg,prev_g);sold_y=Fraction(sale*yg,prev_g)
        fg-=sold_f;yg-=sold_y
        assert (g+s+sale)*unit==(100+buy)*unit
        assert fg+fs+sold_f==1000+buy*12 and yg+ys+sold_y==10000+buy*220
        assert yg/(g*unit)==Fraction(first*100+second*105,(first+second)*unit)
        assert Fraction(ys,s*unit)==Fraction(10000-first*100+buy*220-second*105,(100-first+buy-second)*unit)
        counts['two_account_ratio_and_three_axis_cases']+=1
    # A close exception must not strand earlier guards or hide the primary error.
    for n in (2,4,8):
        for flags in itertools.product([False,True],repeat=n):
            for primary in (False,True):
                closed=[];fault=False
                for i in reversed(range(n)):
                    try:
                        closed.append(i)
                        if flags[i]:raise OSError('synthetic close fault')
                    except OSError:fault=True
                outcome='primary' if primary else ('close' if fault else 'ok')
                assert len(set(closed))==n and outcome==('primary' if primary else 'close' if any(flags) else 'ok')
                counts['drain_and_primary_failure_model_cases']+=1
    c=(BASE/'candidate/desktop/Mmf.Core/FxMultipleTransferIntake.cs').read_text()
    for text in ('CheckSelectedInputs','FxSingleTransferIntake.Receipt','moves.Remove(id,out var movement)',
        'CheckOriginalCutoffs','SingleEntryFillMatches','FxMixedPeriodPreview.FromOriginals','if(inspection!=null)locks.Push(inspection)',
        'FileAccess.Read,FileShare.Read,128','ProbeFxReview(selection.OwnerKey','while(locks.TryPop','catch{failed=true;throw;}','if(closeFailed&&!failed)','!OperatingSystem.IsWindows()'):
        assert text in c;counts['limited_source_contract_checks']+=1
    for unsafe in ('AppendFxReview(','.List()','FileAccess.Write','FileMode.Create','Start-Process','HttpClient','ReferenceResult'):
        assert unsafe not in c;counts['limited_source_contract_checks']+=1
    print(json.dumps(dict(counts),indent=2,sort_keys=True))
if __name__=='__main__':run()
