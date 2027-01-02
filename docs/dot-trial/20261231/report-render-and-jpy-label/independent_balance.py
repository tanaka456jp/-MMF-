"""Evaluate the restricted C# concatenation actually present in the two reviewed files.
Give an error for unfamiliar token or syntax, and check *independent array-line oracle*.
No product execution, never substitutes for .NET/Excel/PDF/printing on Windows."""
import pathlib, json, re, hashlib, itertools
from ast import literal_eval
D=pathlib.Path(__file__).parent
B=D.parent/'mmf-31-1405-report-b'
def git_id(b):return hashlib.sha1(b'blob '+str(len(b)).encode()+b'\0'+b).hexdigest()
hashes={'ReferenceReports.cs':'70fd1d20cb9f4d3390ebfcf87db80d5a3a71430b',
'ReportPrint.cs':'00010ce4c8ade05883ffa8a56df2eb7fd4637bcf','ReportPrintLayoutSmoke.cs':'8f675b2e48e5ba3702687f8f22ba38a7564fbb9e','ReportRenderLayoutChecks.cs':'17e3cdd4a6d7df9edde73b19caa53af1a29ce4d3','InternalJpyBalanceReportChecks.cs':'e515c031b3c26d2669d2c736c398ef6fcb00c393'}
for p,h in hashes.items():assert git_id((B/p).read_bytes())==h
rr=(B/'ReferenceReports.cs').read_text();pp=(B/'ReportPrint.cs').read_text();a=(D/'InlineReportAmount.cs').read_text()
assert rr.index('ValidateRenderLayout(book);',rr.index('static void PopulateExcel'))<rr.index('wb.AddWorksheet')
assert pp.index('ReferenceReports.ValidateRenderLayout(book);')<pp.index('new FixedDocument()')
assert pp.index('ReportPrintLayoutSmoke.Verify();')>pp.index('internal static void WriteSyntheticXps')
assert pp.index('ReportPrintLayoutSmoke.Verify();')<pp.index('var temp=')
assert 'if(Secondary.Length!=0)' in ''.join(a.split())
assert 'rich.AddText(Secondary + "\\n").SetFontSize(SecondaryPoints)' in a
assert pp.index('new Run(amount.Secondary)')<pp.index('new LineBreak()')<pp.index('new Run(amount.Primary)')
assert pp.count('ReportPrintLayoutSmoke.Verify();')==1
def compile_fields(src):
 expr=src.split('"一般数量 "+N(x.General.Quantity)',1)[1].split(',evidence];',1)[0]
 expr='"一般数量 "+N(x.General.Quantity)'+expr.strip()
 # Normalize whitelisted expression to Python source: Ternary body must exactly identify currency
 cond=lambda m:'("" if jpy else ("\\n外貨簿価 "+v["'+m[1]+'"]))'
 expr=re.sub(r'\(result\.Key\.Currency=="JPY"\?"":"\\n外貨簿価 "\+N\(x\.(General\.ForeignCost|Specific\.ForeignCost)\)\)',cond,expr)
 expr=re.sub(r'N\(x\.((?:General|Specific)\.(?:Quantity|ForeignCost|YenCost)|SaleCost|Gain)\)',r'v["\1"]',expr)
 expr='('+expr+')';c=compile(expr,'<restricted-report-expression>','eval')
 assert c.co_names in (('v',),('v','jpy'))
 return lambda jpy,v:eval(c,{'__builtins__':{}},{'jpy':jpy,'v':v})
orig=compile_fields((D/'ReferenceReports.cs').read_text());new=compile_fields(rr)
counters={}
def count(n):counters[n]=counters.get(n,0)+1
keys=['General.Quantity','General.ForeignCost','General.YenCost','Specific.Quantity','Specific.ForeignCost','Specific.YenCost','SaleCost','Gain']
# Valid JPY inputs reflect SpecialCalculation's invariant. For foreign, different bases disambiguate currency.
for cc in ['JPY','USD','EUR','AUD']:
 for a1,b1,y1,y2,gain in itertools.product([0,1,100],[0,25],['0','1,230.4501','79,228,162,514,264,337,593,543,950,335'],['0','7,000.000000000000000000001'],['—','-150','90']):
  v=dict(zip(keys,[str(a1),y1 if cc=='JPY' else '23.0001',y1,str(b1),y2 if cc=='JPY' else '410.0002',y2,'—',gain]))
  desired=[]
  for k,ja in [('General','一般'),('Specific','特定')]:
   desired.append(ja+'数量 '+v[k+'.Quantity'])
   if cc!='JPY':desired.append('外貨簿価 '+v[k+'.ForeignCost'])
   desired.append('円簿価 '+v[k+'.YenCost'])
  desired+=['売却取得費 '+v['SaleCost'],'損益 '+v['Gain']]
  old=orig(cc=='JPY',v); fresh=new(cc=='JPY',v);assert fresh.split('\n')==desired
  if cc=='JPY':
   assert old.count('外貨簿価')==2 and fresh.count('外貨簿価')==0
   assert [z for z in old.split('\n') if not z.startswith('外貨簿価 ')]==desired;count('JPY_duplicate_labels_removed_rows')
  else:assert old==fresh;count('foreign_unchanged_rows')
print(json.dumps({'source_hashes':hashes,**counters},indent=2))
