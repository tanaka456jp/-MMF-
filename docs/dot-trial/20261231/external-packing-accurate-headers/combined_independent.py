import re, hashlib, json
from pathlib import Path
from itertools import product
p=Path('mmf-31-1105-header-b')
def blob(b):return hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
base=(p/'base.cs').read_bytes();candidate=(p/'ReferenceReports.cs').read_bytes()
assert blob(base)=='e7295b891e84ca8a603f6f609ca9a8c7d7929a14'
expected = [
('ext', 'string[] headers=["取引日・口座","取引数量・金額","残高・参考損益","原本・確認根拠"];',
'string[] headers=["日付/口座/数量","金額(円・外貨)","残高・参考損益","為替・確認根拠"];'),
('int','var headers=new[]{"取引日・円単価","取引・為替","残高・参考損益","原本・確認根拠"};',
'var headers=new[]{"取引/数量/単価",corporate?"金額・数量比率":"金額(円・外貨)","残高・参考損益","根拠・為替出典"};')]
patched=base.decode()
for _,a,b in expected:
    assert patched.count(a)==1
    patched=patched.replace(a,b)
assert patched.encode()==candidate
def height(s,w):
    capacity=max(4,int(w*0.72*10/11))
    lines=sum(max(1,(sum(1 if ord(c)<=127 else 2 for c in l)+capacity-1)//capacity) for l in s.splitlines())
    return max(25,lines*16+10)
result={}
for table,a,b in expected:
    old=re.findall('"([^"]*)"',a)
    new=re.findall('"([^"]*)"',b)
    variants=[new] if table=='ext' else [[new[0],new[1],*new[3:]],[new[0],new[2],*new[3:]]]
    widths=[22,23,27,24]
    old_size=[height(s,w) for s,w in zip(old,widths)]
    nhs=[[height(s,w) for s,w in zip(v,widths)] for v in variants]
    assert old_size==[26]*4 and all(nh==old_size for nh in nhs)
    result[table]={'old_labels':old,'new_labels':variants,'old_height':old_size,'new_height':nhs}
assert 'label+="\\n数量 "+N(o.Trade.Quantity)' in patched
assert 'label+="\\n"+fx.Type+" "+N(fx.Rate)' in patched
assert 'evidence=o.Evidence+"\\n"+fx.Source' in patched
assert 'amount="比率 "+N(split.Numerator)+" : "+N(split.Denominator)+"\\n取得費総額維持・譲渡損益なし";' in patched
assert 'var budget=700-chrome' in patched
assert 'if(pages.Count is <1 or >500)' in patched
assert blob((p/'Program.base.cs').read_bytes())=='4e798f4d77dfd01b2dc532c4909297c972373d6b'
from difflib import SequenceMatcher
old=(p/'Program.base.cs').read_text().splitlines()
new=(p/'Program.cs').read_text().splitlines()
ops=SequenceMatcher(None,old,new,autojunk=False).get_opcodes()
assert all(op[0] in ('equal','insert') for op in ops)
clauses=sum(op[3]!=op[4] and op[0]=='insert' for op in ops)
result['candidate']={'product_blob':blob(candidate),'program_blob':blob((p/'Program.cs').read_bytes()),'new_assertion_blocks':clauses, 'product_other_lines_byte_identical':True,'tests_only_added':True}
print(json.dumps(result,ensure_ascii=False,indent=2))
C=Path('mmf-31-1105-page-header-combined')
A=Path('mmf-31-1105-page-a')
page=(A/'ReferenceReports.cs').read_bytes()
combo=(C/'ReferenceReports.cs').read_bytes()
assert blob(page)=='98e363da22baf9fec1a7cad4c6ee45ddebc2314e'
exp=page.decode()
for _,o,n in expected: 
    assert exp.count(o)==1
    exp=exp.replace(o,n)
assert exp.encode()==combo
ops=SequenceMatcher(None,base.splitlines(True),page.splitlines(True),autojunk=False).get_opcodes()
edit=[(i,j,b''.join(page.splitlines(True)[k:l])) for tag,i,j,k,l in ops if tag!='equal']
assert len(edit)==2
target=candidate.splitlines(True)
for i,j,repl in reversed(edit):
    target[i:j]=repl.splitlines(True)
assert b''.join(target)==combo
for k in ['Program.cs','ExternalUnitReportChecks.cs']:
    origin=(p if k=='Program.cs' else A)/k
    assert origin.read_bytes()==(C/k).read_bytes()
f=(A/'ExternalReportPackingChecks.cs').read_text();g=(C/'ExternalReportPackingChecks.cs').read_text()
f=f.replace('new[]{"取引日・口座","取引数量・金額","残高・参考損益","原本・確認根拠"}', 'new[]{"日付/口座/数量","金額(円・外貨)","残高・参考損益","為替・確認根拠"}')
assert f==g
print(json.dumps({'combo': {k:blob((C/k).read_bytes()) for k in ['ReferenceReports.cs','Program.cs','ExternalReportPackingChecks.cs','ExternalUnitReportChecks.cs']},'both_order_exact':True,'fixture_only_header_replaced':True},indent=2))
