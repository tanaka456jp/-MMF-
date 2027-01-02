from pathlib import Path as P
from hashlib import sha1
from decimal import Decimal as D, ROUND_HALF_UP
from fractions import Fraction
from difflib import diff_bytes, unified_diff
from itertools import product
from datetime import date,timedelta
import json,re
R=P('mmf-31-1105-report-a')
B=P('mmf-31-1105-program-b')
def blob(data):return sha1(b'blob '+str(len(data)).encode()+b'\x00'+data).hexdigest()
def read(path,h):
    s=path.read_bytes()
    assert blob(s)==h
    return s
def deltas(a,b):
    return [l for l in diff_bytes(unified_diff,a.splitlines(True),b.splitlines(True),n=0)
            if l[:1] in (b'+',b'-') and l[:3] not in (b'+++',b'---')]
out={}
for key,fold,files,hashes in (
  ('report',R,['base.cs','ours.cs','latest.cs','ReferenceReports.cs'],['23da3b8d00869ad302459d8ddb2c286ef63e7c5c','55a8305766d1cbd441a2775664244f753bea4600','25ab8618fb10bae3a52ba5482c827b60b34e7a75','e7295b891e84ca8a603f6f609ca9a8c7d7929a14']),
  ('program',B,['6331.cs','ours.cs','other.cs','Program.cs'],['07561c94fd1239eecdd912a7cd684bce664c385c','261689935f8b23ea1ce646581d3d8683b1f94531','99ca7db3e91b817871371e7e70c5f256c42518c4','4e798f4d77dfd01b2dc532c4909297c972373d6b'])):
    base,ours,theirs,final=[read(fold/f,h) for f,h in zip(files,hashes)]
    ours_diff= deltas(base,ours)
    theirs_diff= deltas(base,theirs)
    assert ours_diff==deltas(theirs,final) and theirs_diff==deltas(ours,final)
    out[key]={'sha':hashes[-1], 'ours_edit_lines':len(ours_diff),'theirs_edit_lines':len(theirs_diff)}
F=(B/'ComparisonReportBindingFixture.cs').read_bytes()
assert blob(F)=='ac1fb1a35d75277d8c150a4c20d3ef851246479a'
F0=(B/'fixture-base.cs').read_bytes()
assert bytes(F.split(b'        foreach(var other in ',1)[1])==bytes(F0.split(b'        foreach(var other in ',1)[1])
assert len(re.findall(b'\\breject\\(',F))==len(re.findall(b'\\breject\\(',F0))
# Independent arithmetic and exact witness: integer ratios, no call to production formatter.
def oracle(foreign,rate):
    exact=Fraction(foreign)*Fraction(rate)
    yen=(2*exact.numerator+exact.denominator)//(2*exact.denominator)
    return exact,yen
exact,yen=oracle('1.01','150')
assert exact==Fraction(303,2) and yen==152
foreign=D('1.01')
evidence='synthetic.pdf\n原本行 1\n換算前 '+format(D(exact.numerator)/D(exact.denominator),'f')
amount=f'({foreign})\n{yen:,}'
assert (date(2026,1,7)+timedelta(2)).isoformat()=='2026-01-09'
expected=lambda key:re.search('const string '+key+'="([^"]+)";',F.decode()).group(1).replace('\\n','\n')
assert (amount,evidence)==(expected('expectedAmount'),expected('expectedEvidence'))
assert 'bool Literal(string actual,string expected)=>actual==expected||actual==expected.Replace("\\n","\\r\\n")' in F.decode()
def literal(actual,expected):return actual in [expected,expected.replace('\n','\r\n')]
ls={}
for val in (amount,evidence):
    pieces=val.split('\n')
    a=h=0
    for sep in product(['\n','\r\n','\r','', '\n\n','\t',' '],repeat=len(pieces)-1):
        actual=''.join(p+s for p,s in zip(pieces,sep))+pieces[-1]
        ok=literal(actual,val)
        assert ok== (all(x=='\n' for x in sep) or all(x=='\r\n' for x in sep))
        if ok:a+=1
        else:h+=1
    ls[str(len(pieces))]=(a,h)
out['fixture']={'sha':blob(F),'reject_sites':len(re.findall(b'\\breject\\(',F)), 'literal_separators':ls, 'rate':150, 'foreign':'1.01', 'exact':'151.5', 'rounded':152}
# Independently model page strategy: compare two formulations on varied synthetic amounts/split-only rows.
src=(R/'ReferenceReports.cs').read_text()
paths={'Comparison':(5,850),'External':(1,700),'ExternalJPY':(4,700),'Internal':(3,700)}
for ver in ['Comparison','External','Internal']:
    section=src.split('public static ReportBook Build'+ver+'(',1)[1].split('public static ReportBook',1)[0]
    assert 'new Dictionary<(int Row,int Column),InlineReportAmount>(amounts)' in section
    assert 'pending.Clear();amounts.Clear();used=0;' in section and 'amounts.Add((pending.Count,1),display);pending.Add(row);used+=height;' in section
    assert ('if(display!=null)' in section)==(ver=='Internal')
    assert 'if(height>budget)throw' in section and '||used+height>budget)Flush()' in section
def stream(rows,cap,budget):
    p=[];used=0;part=[];meta={}
    for h,num,amount in rows:
        if h>budget:return None
        if len(part)>=cap or used+h>budget:
            if part:p.append((part.copy(),meta.copy()))
            part.clear();meta.clear();used=0
        if amount is not None:meta[len(part)]=amount
        part.append(num);used+=h
    if part:p.append((part.copy(),meta.copy()))
    return p if len(p)+1<=500 else None
def oracle_group(rows,cap,budget):
    i=0;res=[]
    while i<len(rows):
        selected=next((n for n in range(min(cap,len(rows)-i),0,-1) if sum(x[0] for x in rows[i:i+n])<=budget),0)
        if not selected:return None
        block=rows[i:i+selected]; res.append(([x[1] for x in block],{j:x[2] for j,x in enumerate(block) if x[2] is not None}))
        i+=selected
        if len(res)>499:return None
    return res
checks=passed=held=0
for path,(cap,hard) in paths.items():
    for n,chrome,edge,m in product((0,1,2,3,4,5,6,499,500,501,998,1497,1996,2495,2496),(200,247),(0,1,2,3),(0,1,2)):
        budget=hard-chrome
        rows=[(([76]*4,[130,70,90,110],[budget//2,budget//2+1,budget,76],[budget+1,76,76,76])[edge][i%4],i,
           None if path=='Internal' and (i+m)%3==0 else f'(F{i})\nY{i}') for i in range(n)]
        a=stream(rows,cap,budget);assert a==oracle_group(rows,cap,budget)
        checks+=1
        if a is None:held+=1
        else:passed+=1
out['page_and_ordinal_model']={'cases':checks,'allowed':passed,'held':held}
out['scope']='exact source delta + offline synthetic model only; C#/Windows/Excel/visual NOT_RUN'
print(json.dumps(out,indent=2))
