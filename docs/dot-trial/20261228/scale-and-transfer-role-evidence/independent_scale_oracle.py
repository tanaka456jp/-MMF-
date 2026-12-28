"""Text-model of candidate regex and independent one-time Calc PDF fixture observations.
This does not execute C# or Excel. The observed file came from the completed synthetic run."""
import ast,re,json,hashlib
from pathlib import Path
p=Path('L2.txt');b=p.read_bytes()[:-1];assert hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()=='f0e6065685561fbda70215658bd90e6a368ce017'
rx=re.search(r'@"(\[0#\?\] \*/[^"]+)"\);',b.decode()).group(1)
assert rx==r'[0#?] */ *[0-9#?]|[0#?],(?![0#?])'
def classify(code):
 tokens=[];section=0;i=0
 while i<len(code):
  ch=code[i];i+=1
  if ch in '"[':
   n=code.find('"' if ch=='"' else ']',i)
   if n==-1:return True
   i=n+1;tokens.append('|');continue
  if ch in '\\_*':
   if i==len(code):return True
   i+=1;tokens.append('|');continue
  if ch==';':
   section+=1
   if section>=4:return True
   tokens.append('|');continue
  if section==3:continue
  if ch=='%':return True
  tokens.append(ch)
 return bool(re.search(rx,''.join(tokens)))
tree=ast.parse(Path('scale_d.py').read_text());cases=next(ast.literal_eval(n.value) for n in tree.body if isinstance(n,ast.Assign) and any(isinstance(t,ast.Name) and t.id=='fmtcases' for t in n.targets))
observed={}
for l in Path('scale_d_observed.txt').read_text().splitlines():
 if not l.strip():continue
 name=l.split()[0]
 if name not in dict(cases):raise ValueError(name)
 observed[name]=l[len(name):].rsplit(dict(cases)[name],1)[0].strip()
scaled={'ScaleK','ScaleM','ScaleFormatted','ConditionScaled','TrailingGroupAfterDecimal','QuotedThenMore','Unknown','ScaleWithSpace'}
normal={'Grouped','GroupedDec','QuotedComma','EscapedComma','Fill','SpaceComma','CurrencyGroup','BracketLiteral','TextFourth','GroupedDate','PunctGrouping','CommaBeforeDigit','Scientific','QuotedGap','SpacedGap','TrailingTextComma'}
exploratory=set(dict(cases))-scaled-normal
assert len(observed)==29
for name,code in cases:
 if name in scaled:assert classify(code),(name,observed[name])
 if name in normal:assert not classify(code),(name,observed[name])
print(json.dumps({'observed29':len(observed),'known_scaled8_hold':len(scaled),'known_controls16_preserved':len(normal),'exploratory':{name:{'observed':observed[name],'guard':classify(dict(cases)[name])} for name in sorted(exploratory)},'actual_closedxml':False},ensure_ascii=False))
