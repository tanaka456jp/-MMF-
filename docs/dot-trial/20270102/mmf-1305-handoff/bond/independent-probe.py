"""Independent actual XLSX source sheets + explicit C# source-contract model.
No CLR or tax verification. Synthetic names/transactions only.
"""
import pathlib,tempfile,re,json,hashlib,itertools
from openpyxl import Workbook,load_workbook
source=(pathlib.Path(__file__).resolve().parents[1]/'mmf-jan2-1305-a/formal/desktop/Mmf.Core/NativeLedger.cs').read_text()
def headers(name):
 return re.findall(r'"([^"]+)"',re.search(r'static readonly string\[\] '+name+r'Columns=\[([^\]]+)\]',source)[1])
cols={'銘柄一覧':headers('Index'),'取引一覧（統合）':headers('Trade'),'残高明細':headers('Holding'),'残高照合':headers('Check')}
record=[]
cases=['normal','first_trade_other','second_trade_other','first_holding_other','last_holding_other','all_selected_renamed','raw_original_name_other','unrelated_mismatch',
       'no_selected_zero_holdings','one_selected_zero_holding_absent','trimmed_names','ordinal_case','nfc_nfd','mmf_index','mmf_trade','blank_index','blank_selected_holding']
for case in cases:
 with tempfile.TemporaryDirectory(prefix='mmf-bond-id-') as d:
  p=pathlib.Path(d)/'synthetic.xlsx';wb=Workbook();wb.remove(wb.active)
  for sheet,hs in cols.items():wb.create_sheet(sheet).append(hs)
  index='Synthetic Bond'
  names=[index,index];holdnames=[index,index];rawnames=['source spelling','source spelling']
  if case=='first_trade_other':names[0]='Other Bond'
  if case=='second_trade_other':names[1]='Other Bond'
  if case=='first_holding_other':holdnames[0]='Other Bond'
  if case=='last_holding_other':holdnames[1]='Other Bond'
  if case=='all_selected_renamed':index='Other Bond';names=[index,index];holdnames=[index,index]
  if case=='raw_original_name_other':rawnames=['Verbatim different historical A','Verbatim different historical Z']
  if case=='trimmed_names':names=['  Synthetic Bond ','Synthetic Bond'];holdnames=['Synthetic Bond ',' Synthetic Bond']
  if case=='ordinal_case':names[1]='synthetic bond'
  if case=='nfc_nfd':index='Café Bond';names=['Cafe\u0301 Bond','Café Bond'];holdnames=[index,index]
  if case=='mmf_index':index='Synthetic MMF';names=[index,index];holdnames=[index,index]
  if case=='mmf_trade':names[1]='Other MMF'
  if case=='blank_index':index='  '
  if case=='blank_selected_holding':holdnames[0]='  '
  wb['銘柄一覧'].append(['B',index,'B-sheet',2,0,0]);wb['銘柄一覧'].append(['U','Unrelated Bond','U-sheet',0,10,10])
  for i,(day,kind,buy,sell) in enumerate((('2025-01-06','買',1000,None),('2025-12-15','償還',None,1000))):
   wb['取引一覧（統合）'].append([day,kind,buy,98 if i==0 else 100,sell,985 if i==0 else 1000,None,day,'','', 'synthetic.pdf',str(i+1),'B',names[i],'一般口座','USD'])
  dates=['2019-06-28','2026-09-30']
  for i,day in enumerate(dates):
   if case!='no_selected_zero_holdings' and not(case=='one_selected_zero_holding_absent' and i==0):
    wb['残高明細'].append([day,'B',holdnames[i],0,'0',rawnames[i],'','synthetic.pdf',str(i+3)])
   wb['残高明細'].append([day,'U','Different Unrelated Bond' if case=='unrelated_mismatch' else 'Unrelated Bond',10,'10','raw unrelated','','synthetic.pdf',str(i+5)])
  wb['残高照合'].append([dates[1],'B',0,0,0]);wb['残高照合'].append([dates[1],'U',10,0,10])
  wb.save(p);wb.close();sha=hashlib.sha256(p.read_bytes()).hexdigest()
  rd=load_workbook(p,read_only=True,data_only=False)
  rows={s:[dict(zip(cols[s],r)) for r in list(rd[s].values)[1:]] for s in cols}
  rd.close()
  sec=next(r for r in rows['銘柄一覧'] if r['銘柄コード']=='B')
  norm=str(sec['銘柄名（最終確認名）']).strip()
  trades=[r for r in rows['取引一覧（統合）'] if r['銘柄コード']=='B']
  holdings=[r for r in rows['残高明細'] if r['銘柄コード']=='B']
  tn=[r['銘柄名'].strip() for r in trades];hn=[r['銘柄名'].strip() for r in holdings]
  # Source-bound scalar predicates (actual native reader Required rejects blanks).
  native_name_complete=bool(norm) and all(tn) and all(hn)
  assert sum((t['買付数量'] or 0)-(t['売付数量'] or 0) for t in trades)==0
  assert all(r['保有数量']==0 for r in holdings)
  old=bool(native_name_complete and 'mmf' not in norm.casefold() and all('mmf' not in n.casefold() for n in tn))
  new=old and all(n==norm for n in tn+hn)
  record.append(dict(case=case,native_name_complete=native_name_complete,old=old,new=new,index=norm,trade_names=tn,holding_names=hn,present=len(holdings)))
  assert hashlib.sha256(p.read_bytes()).hexdigest()==sha
print(json.dumps(record,ensure_ascii=False,indent=2))
