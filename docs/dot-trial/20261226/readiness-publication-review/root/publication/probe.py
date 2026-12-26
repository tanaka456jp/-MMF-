"""Actual Linux synthetic files, model of namespace after close; not CLR/SMB."""
from pathlib import Path
from tempfile import TemporaryDirectory
import os,json
out=[]
with TemporaryDirectory() as d:
 p=Path(d)/"synthetic.xlsx"; stage=Path(d)/".stage.partial"
 # A successful create followed by detected write failure, stream already closed.
 with p.open("xb") as f:f.write(b"partial")
 # Cooperative synthetic peer renamed the incomplete file and created an unrelated successor.
 p.rename(Path(d)/"first.partial");p.write_bytes(b"successor")
 # Current catch checks a stale variable, not ownership; reproduces ordinary path deletion.
 p.unlink();out.append({"old_catch_deleted_successor":not p.exists(),"first_retained":(Path(d)/"first.partial").read_bytes()==b"partial"})
 with stage.open("xb") as f:f.write(b"complete");f.flush();os.fsync(f.fileno())
 p.write_bytes(b"peer")
 # Linux hardlink no-replace primitive used for model; not a substitute for .NET File.Move.
 try:os.link(stage,p)
 except FileExistsError:pass
 else:raise AssertionError("overwrote existing")
 out.append({"model_destination_untouched":p.read_bytes()==b"peer","model_stage_retained":stage.read_bytes()==b"complete"})
 p.unlink();os.link(stage,p);stage.unlink()
 out.append({"model_complete_publication":p.read_bytes()==b"complete","stage_moved":not stage.exists()})
 print(json.dumps({"scope":"Linux path race demonstration and no-replace publication model only; C#/File.Move/Windows/SMB not executed", "results":out},indent=2))
