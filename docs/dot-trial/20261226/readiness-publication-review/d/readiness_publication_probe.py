"""Synthetic POSIX ordering demonstration, not .NET / NTFS behavior."""
from pathlib import Path
from tempfile import TemporaryDirectory
from subprocess import run
import sys, os, json
SYN=b'complete synthetic xlsx bytes'; PEER=b'peer file'; PART=b'partial'
def peer_replace(p):
    run([sys.executable,'-c','import os,sys;os.unlink(sys.argv[1]);open(sys.argv[1],"xb").write(b"peer file")',str(p)],check=True)
rows={}
with TemporaryDirectory() as td:
    root=Path(td); out=root/'final.xlsx'
    # .NET using closes stream before outer catch. Demonstrate the subsequent path-only deletion.
    try:
        with out.open('xb') as f:
            f.write(PART)
            raise OSError('synthetic write failure')
    except OSError:
        peer_replace(out)
        assert out.read_bytes()==PEER
        out.unlink()
    assert not out.exists()
    rows['old_after_close_peer_deleted']=True
    # Existing target remains untouched; no cleanup after a failed CreateNew.
    out.write_bytes(PEER)
    try:
        out.open('xb')
        raise AssertionError()
    except FileExistsError:
        assert out.read_bytes()==PEER
    rows['old_initial_collision_preserves_peer']=True
    out.unlink()
    # Linux direct public path is immediately visible; Windows sharing differs.
    with out.open('xb') as f:
        f.write(PART);f.flush();assert out.read_bytes()==PART
    rows['old_incomplete_posix_bytes_visible']=True
    out.unlink()
    # Concept only: private sibling staging and a POSIX atomic non-replacing link.
    # This is not proposed as a .NET Windows implementation.
    with TemporaryDirectory(dir=root) as sd:
        stage=Path(sd)/'complete.tmp'
        try:
            with stage.open('xb') as f:
                f.write(PART)
                raise OSError('synthetic write failure')
        except OSError:
            assert not out.exists()
        rows['private_stage_failure_leaves_public_path_absent']=True
        stage.unlink()
        stage.write_bytes(SYN)
        out.write_bytes(PEER)
        try:
            os.link(stage,out);raise AssertionError()
        except FileExistsError:
            assert out.read_bytes()==PEER
        rows['private_stage_publish_collision_preserves_peer']=True
        out.unlink()
        os.link(stage,out);assert out.read_bytes()==SYN
        stage.unlink();assert out.read_bytes()==SYN
        rows['private_stage_success_is_complete_and_create_only']=True
        peer_replace(out)
        # Publisher has finished; never delete final path in catch/cleanup.
        assert out.read_bytes()==PEER
        rows['no_final_path_cleanup_preserves_postpublish_peer']=True
print(json.dumps({'result':rows,'scope':'synthetic POSIX directory only; not C#/NTFS/SMB/WPF; no real workbook/customer or production access'},indent=2))
