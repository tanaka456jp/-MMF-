import hashlib,json,pathlib,subprocess,tempfile
root=pathlib.Path(__file__).resolve().parent
prior=root.parent.parent/'mmf-20261226-1205/root'
def blob(b):return hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
def find(path,pin,dirs):
    for base in dirs:
        p=base/path
        if p.exists() and blob(p.read_bytes())==pin:return p.read_bytes()
    raise ValueError((path,pin))
def run(d,*args):return subprocess.run(['git',*args],cwd=d,check=True,capture_output=True).stdout
def check(rows,old_dirs,new_dirs,name):
    with tempfile.TemporaryDirectory() as t:
        d=pathlib.Path(t);run(d,'init','-q');run(d,'config','core.autocrlf','false')
        for row in rows:
            if row['old']:
                p=d/row['path'];p.parent.mkdir(parents=True,exist_ok=True);p.write_bytes(find(row['path'],row['old'],old_dirs))
        run(d,'add','.')
        for row in rows:
            p=d/row['path'];p.parent.mkdir(parents=True,exist_ok=True);p.write_bytes(find(row['path'],row['sha'],new_dirs))
        run(d,'add','-N','.')
        diff=run(d,'diff','--binary','--no-ext-diff','--no-color');patch=root/name;patch.write_bytes(diff)
        with tempfile.TemporaryDirectory() as t2:
            cold=pathlib.Path(t2);run(cold,'init','-q');run(cold,'config','core.autocrlf','false')
            for row in rows:
                if row['old']:
                    p=cold/row['path'];p.parent.mkdir(parents=True,exist_ok=True);p.write_bytes(find(row['path'],row['old'],old_dirs))
            run(cold,'apply','--check',str(patch));run(cold,'apply',str(patch))
            for row in rows:assert blob((cold/row['path']).read_bytes())==row['sha'],row['path']
        return {'paths':len(rows),'exact':len(rows),'patch_blob':blob(diff)}
orig=[root/'base',root.parent/'a/base',root.parent/'b/base',root.parent/'c/base',prior/'official-base']
ps=json.loads((root/'FINAL_PINS.json').read_text())['paths']
a=check([{'path':p['path'],'old':p['dedicatedOld'],'sha':p['dedicated']} for p in ps],orig,[root/'combined'],'DEDICATED_11.patch')
ps=json.loads((root/'OFFICIAL_OPTIONAL_PINS.json').read_text())['paths']
b=check(ps,orig,[root/'optional-official'],'OPTIONAL_OFFICIAL_17.patch')
print(json.dumps({'dedicated':a,'optional_official':b,'native':'NOT_RUN'},indent=2))
