"""Linux synthetic filesystem observations; link Models File.Move(overwrite:false), not CLR."""
from pathlib import Path
from tempfile import TemporaryDirectory
from uuid import uuid4
import os
import json
import io
from openpyxl import Workbook, load_workbook

def book(kind, value):
    w=Workbook(); s=w.active;s.title=kind;s['A1']=value;s['B1']='架空資料のみ'
    b=io.BytesIO();w.save(b);return b.getvalue()
def new_publish(target, data, event):
    stage=target.parent/('.mmf-readiness-'+uuid4().hex+'.tmp')
    created=False
    try:
        with stage.open('xb') as f:
            created=True; f.write(data[:10])
            event(target)
            f.write(data[10:])
        os.link(stage,target) # same-directory no-clobber publication model
        stage.unlink();created=False
    finally:
        if created: stage.unlink()
def old_publish(target, data, event):
    created=False
    try:
        with target.open('xb') as f:
            created=True; f.write(data[:10]);event(target);f.write(data[10:])
    except OSError:
        if created: target.unlink(missing_ok=True)
        raise
counts={'normal':0,'prior_collision':0,'late_collision':0,'write_fault':0,'fault_with_peer':0,'old_peer_loss':0}
with TemporaryDirectory() as d:
    p=Path(d)
    for kind in ('opening','transfer'):
        for value in (0,1,1234.5,'確認済み'):
            data,peer=book(kind,value),book('peer',value)
            def no_event(t): pass
            def late(t): t.write_bytes(peer)
            def fault(t): raise OSError('synthetic fault')
            def fault_peer(t): t.write_bytes(peer);raise OSError('synthetic fault')
            for mode,event,expected in [('normal',no_event,data),('late_collision',late,peer),('write_fault',fault,None),('fault_with_peer',fault_peer,peer)]:
                t=p/'target.xlsx';t.unlink(missing_ok=True)
                try: new_publish(t,data,event)
                except OSError: assert mode!='normal'
                else: assert mode=='normal'
                assert (t.read_bytes() if t.exists() else None)==expected
                if expected: assert load_workbook(t).active.title==(kind if mode=='normal' else 'peer')
                assert not list(p.glob('.mmf-readiness-*.tmp'));counts[mode]+=1
            t.unlink(missing_ok=True);t.write_bytes(peer)
            try:new_publish(t,data,no_event)
            except FileExistsError:pass
            else:raise AssertionError
            assert t.read_bytes()==peer;counts['prior_collision']+=1
            t.unlink()
            try:old_publish(t,data,fault_peer)
            except OSError:pass
            else:raise AssertionError
            assert not t.exists();counts['old_peer_loss']+=1
print(json.dumps(counts))
