import sqlite3, re, json, io, zipfile, pathlib, hashlib, itertools, unicodedata, collections, datetime, decimal
from xml.etree import ElementTree as E
import openpyxl
P=pathlib.Path(__file__).resolve().parents[1]
T=P/'root/combined/desktop'
def S(f):return (T/f).read_text()
def sh(f):
 x=(T/f).read_bytes();return hashlib.sha1(b'blob '+str(len(x)).encode()+b'\0'+x).hexdigest()
result={}; pins={str(p.relative_to(T)):sh(p.relative_to(T)) for p in T.rglob('*.cs')}
# Independently generate real SpreadsheetML using openpyxl. Check the number storage
# versus displayed cell type and the admissible decimal value using exact rational/integers.
from fractions import Fraction
n=S('Mmf.Core/NativeLedger.cs'); sec=n[n.index('public decimal? Num'):n.index('public DateOnly? Day')]
assert sec.index('IsEmpty()') < sec.index('XLDataType.Text') < sec.index('AcceptancePresentation.ParseExact(text)') < sec.index('XLDataType.Number') < sec.index('TryGetValue<decimal>')
assert 'Need(!head.Map.Values.Any(c=>ws.Cell(r,c).HasFormula)' in n
D=decimal.Decimal; maxDec=2**96-1
def admit(v):
 t=v.strip()
 if ',' in t:
  if not re.fullmatch(r'[+-]?[0-9]{1,3}(,[0-9]{3})+(\.[0-9]+)?',t): return False
  t=t.replace(',','')
 if len(t)>50 or not re.fullmatch(r'[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)',t):return False
 f=Fraction(t)
 return any((f*10**k).denominator==1 and abs((f*10**k).numerator)<=maxDec for k in range(29))
cases=[]
for L in [14,15,16,25,27,28,29,30,31]:
 for s in ['','+','-']:
  for val,ok in [('1'+'0'*(L-1),L<=29),('0.'+'0'*(L-1)+'1',L<=28),('0.'+'0'*(L-1)+'10',L<=28),('9'*L,L<29)]:
   cases.append((s+val, 'inlineStr',ok))
for val,ok in [('1,234,567.8900',True),('-1,234',True),('1,23',False),('-.5',True),('10%',False),('3/4',False),(' 1,234.0 ',True),('1,000.',False),('1.12345678901234567890123456781',False),(str(maxDec),True),(str(maxDec+1),False),('12:00',False),('1E-2',False),('１２３',False),('−12',False),('=1+1',False),('#VALUE!',False)]:
 cases.append((val, ('n' if val.startswith('=') else 'e' if val=='#VALUE!' else 'inlineStr'),ok))
for val,kind,ok in [(True,'b',False),(False,'b',False),(datetime.datetime(2020,1,1),'n',False),(datetime.timedelta(hours=17),'n',False),(123.125,'n',True),(0,'n',True)]: cases.append((val,kind,ok))
w=openpyxl.Workbook(); sheet=w.active
for i,(v,_,_) in enumerate(cases,1):sheet.cell(i,1,v)
buf=io.BytesIO();w.save(buf);buf.seek(0);z=zipfile.ZipFile(buf)
cells=E.fromstring(z.read('xl/worksheets/sheet1.xml')).findall('.//{*}c'); assert len(cells)==len(cases)
counts=collections.Counter()
for (v,t,expect),c in zip(cases,cells):
 assert c.get('t','n')==t,(v,c.attrib,t)
 if t=='inlineStr': actual=admit(''.join(q.text or '' for q in c.findall('.//{*}t')))
 elif t=='n': actual=c.get('s') is None and c.find('{*}f') is None
 else: actual=False
 assert actual==expect,(v,t,expect,actual)
 counts['admit' if actual else 'reject']+=1
result['synth_xlsx_xml_and_gate_model']=dict(counts,n=len(cases))
# Read actual candidate SELECTs; don't replace provider GetInt32 with Python int.
allq=[]; cc=collections.Counter(); sqlfrag=re.search(r'StoredTradeCountSql="([^"]+)"',S('Mmf.Core/WorkStore.cs')).group(1)
for table,file,ordinal in [('work','WorkStore',5),('external_work','ExternalStore',6),('internal_work','InternalStore',5)]:
 src=S('Mmf.Core/'+file+'.cs')
 cmds=re.findall(r'cmd.CommandText=(.*?StoredTradeCountSql.*?);',src)
 assert len(cmds)==2
 db=sqlite3.connect(':memory:')
 db.execute('create table '+table+' (id text,customer text,saved_at text,security text,start_day text,end_day text,trade_count INTEGER,payload blob,digest text)')
 before=None
 for i,v in enumerate([None,-1,-2147483649,2147483648,9223372036854775807,0,1,2147483647,1.75,-.5,'3 entries','9e999','00','+17','-.5',b'0',b'12',b'abc','',str(2**63),2.0,0.0,0.00000001]):
  db.execute('insert into '+table+' values(?,?,?,?,?,?,?,?,?)',(str(i),'owner','S','Q','a','b',v,b'synth','H'))
 image=db.serialize()
 for cmd in cmds:
  sql=cmd.strip('"').replace('"+StoredTradeCountSql+"',sqlfrag)
  allq.append(sql); isload=' WHERE ' in sql
  for i,storage,stored in db.execute('select id,typeof(trade_count),trade_count from '+table):
   rows=db.execute(sql,{'id':i,'customer':'owner','max':40000000}).fetchall() if isload else db.execute(sql).fetchall()
   assert len(rows)==(1 if isload else 23)
   row=rows[0] if isload else next(r for r in rows if r[0]==i)
   target=row[3 if isload else ordinal]
   expected=stored if storage=='integer' and 0<=stored<2**31 else None
   assert target==expected
   cc['admit' if target is not None else 'hold']+=1
 assert db.serialize()==image
 assert src.count('ReadStoredTradeCount(reader,')==2;db.close()
assert len(set(allq))==6
result['actual_sqlite_six_source_queries']=dict(cc,total=sum(cc.values()),unchanged_db_images=3)
# Selected-evidence page checks: independent comparison oracle models accepted literal document identity
# only, not access to actual PDFs. Probe an explicit Windows same-file lexical variant as limitation.
a=S('Mmf.Core/FxProductPeriodReplay.cs')
assert 'CheckSequentialConfirmationPages(prior.Holdings.Where(x=>x.Code==scope.Code).Concat(h),fills);' in a
def norm(v):return '/'.join(' '.join(unicodedata.normalize('NFKC',v).upper().split()).split('/')).replace(' /','/').replace('/ ','/')
def classify(s,docs):
 s=norm(s)
 for d,pages in docs:
  for k in [norm(d),norm('残高明細/'+d)]:
   if s==k or s.startswith(k+'/'):
    token=s[len(k)+1:]
    if token.startswith('P.'):token=token[2:]
    elif token.startswith('P'):token=token[1:]
    tok=token.lstrip(' ')
    if not(re.fullmatch(r'[0-9]{1,32}',tok) and int(tok)>0):return False
    if int(tok) in pages:return False
 return True
cls=collections.Counter();docs=[('statement.pdf',{1,7,20}),('another.pdf',{6})]
for k in ['statement.pdf','残高明細/statement.pdf','ＳＴＡＴＥＭＥＮＴ．ｐｄｆ','another.pdf','separate.pdf']:
 for p in [1,6,7,8,20,21]:
  for spec in [str(p),'p.'+str(p),'Ｐ．００'+str(p)]:
   for sep in ['/',' / ','／']:
    actual=classify(k+sep+spec,docs)
    expect=not((k in ('statement.pdf','残高明細/statement.pdf','ＳＴＡＴＥＭＥＮＴ．ｐｄｆ') and p in (1,7,20)) or (k=='another.pdf' and p==6))
    assert actual==expect
    cls['allow' if actual else 'reject']+=1
assert classify(r'.\statement.pdf / p.7',docs) # not a general file-identity guarantee
result['sourcebound_sequential_canonical_page_model']=dict(cls,total=sum(cls.values()),arbitrary_aliases_not_certified=True)
# WPF actual handler and order + independent breadth-first state graph of event streams.
c=S('Mmf.App/Program.cs')
s=c[c.index('void BasisComparison('):c.index('void GeneralUnitsScreen(')]
changes=['profile.SelectionChanged','quote.SelectionChanged','digits.SelectionChanged','yenMode.SelectionChanged','vbaEvidence.Checked','vbaEvidence.Unchecked']
assert all(x+'+=(_,_)=>ComparisonConditionsChanged();' in s for x in changes)
gate=s.split('void ComparisonConditionsChanged()')[1].split('profile.SelectionChanged')[0]
assert gate.index('confirm.IsChecked=false')<gate.index('InvalidateComparison()')
assert s.index('vbaEvidence.IsChecked=stored.Rule.RequireVbaEvidence')<s.index('confirm.IsChecked=true;DisplayBasis(stored.Result())')
assert 'if(carried!=null)' in s and 'confirm.IsEnabled=false;saveBasis.IsEnabled=false;' in s
res=collections.Counter()
for seq in itertools.product(['check','uncheck','calc','edit','restore'],repeat=5):
 ok=False;display=False
 for ch in seq:
  if ch=='restore':ok,display=True,True
  if ch in ['check','uncheck'] and ok!=(ch=='check'):ok,display=ch=='check',False
  if ch=='calc':display=ok
  if ch=='edit':ok,display=False,False
  assert not(display and not ok)
 res['shown' if display else 'blocked']+=1
result['wpf_source_event_model']=dict(res,n=sum(res.values()),actual_WPF=False)
if 'StoredTradeCountFixture.Ordinary(snapshot);' in S('Mmf.Tests/Program.cs'):
 assert all('StoredTradeCountFixture.'+k+'('+v+');' in S('Mmf.Tests/Program.cs') for k,v in [('Ordinary','snapshot'),('Internal','moveSnapshot'),('External','extSnapshot')])
 result['combined_hooks']='all three B hooks present'
result['pins']=pins
print(json.dumps(result,ensure_ascii=False,indent=2))
