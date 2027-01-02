"""Independent synthetic correction/transfer scope exercise. Python/SQLite + OOXML; does not call .NET or certify a filing output."""
import itertools,sqlite3,io,collections,json
from openpyxl import Workbook,load_workbook
from pathlib import Path
def ledger(spec):
    w=Workbook();s=w.active;s.title='取引一覧（統合）'
    s.append(['銘柄コード','通貨','受渡日','取引区分','口座区分','買付数量','売付数量','出典PDF','PDF頁','備考','原本の金額欄'])
    for code,cc,day,k,ac,q,note,orig in spec:
        s.append([code,cc,day,k,ac,q if k=='お預り' else None,q if k=='お引出し' else None,'SYN stem','1',note,orig])
    z=io.BytesIO();w.save(z);z.seek(0);r=load_workbook(z,read_only=True)
    out=[(i,*x) for i,x in enumerate(list(r.active.values)[1:],2)]
    r.close();return out
db=sqlite3.connect(':memory:');db.executescript("""
create table legs(rownum integer primary key,code text,cc text,day integer,kind text,ac text,buy int,sell int,doc text,page text,note text,orig text);
create table ambiguous(rownum integer primary key,code text,cc text,day integer);
""")
def oracle(events,amended_ids):
    db.execute('delete from legs');db.execute('delete from ambiguous')
    db.executemany('insert into legs values (?,?,?,?,?,?,?,?,?,?,?,?)',events)
    db.executemany('insert into ambiguous select rownum,code,cc,day from legs where rownum=?',[(i,) for i in amended_ids])
    return {r[0] for r in db.execute('''select l.rownum from legs l where l.day is not null and not exists
        (select 1 from ambiguous m where m.cc=l.cc and m.code=l.code and (m.day is null or m.day=l.day))''')}
def new_from_code(events):
    hit=set();unknown=set()
    for rowno,code,cc,day,k,ac,b,s,doc,page,note,orig in events:
        if k not in ('お預り','お引出し'):continue
        if any(x in ((note or '')+'\0'+(orig or '')) for x in ('取消','取り消','訂正','キャンセル')):
            if day is None:unknown.add((code,cc))
            else:hit.add((code,cc,day))
    return {e[0] for e in events if e[3] is not None and (e[1],e[2],e[3]) not in hit and (e[1],e[2]) not in unknown}
mark=['当日取引取消','取り消し済','訂正前明細','申込キャンセル','訂正後明細','取消料なし']
clean=['','口座移管','合成 受渡済','入庫','明細確認','移管手数料なし']
def qualify(ds,dt,oth):
    if ds=='same':return 'S','USD'
    if ds=='code':return 'T','USD'
    if ds=='cc':return 'S','CAD'
    return 'T','CAD'
stat=collections.Counter()
for marker,field,sc,day,kind in itertools.product(mark,['備考','原本の金額欄'],['same','code','cc','both'],[8,9,None],['お預り','お引出し']):
    # A clean 5 -> 5 pair and 2 unpaired rows on other scope have independent statements.
    cleanrows=[('S','USD',8,'お預り','一般口座',5,'',''),('S','USD',8,'お引出し','特定口座',5,'',''),('T','CAD',8,'お預り','一般口座',3,'',''),('T','USD',9,'お引出し','特定口座',3,'','')]
    code,cc=qualify(sc,None,None)
    amended=(code,cc,day,kind,'一般口座' if kind=='お預り' else '特定口座',5,marker if field=='備考' else '',marker if field!='備考' else '')
    out=ledger([*cleanrows,amended]); truth=oracle(out,{6}); act=new_from_code(out); assert truth==act
    for route,ids in [('pair',{2,3}),('group',{2,3}),('external',{4}),('external-foreign',{5})]:
        expected=ids<=truth
        # Per-row admissibility, not exact match: an old matching opposite with the same qty can alter Assess.
        stat[route+('_ready' if expected else '_hold')]+=1
    stat['rows_old_marker_admitted']+=out[-1][3] is not None # single-leg projection otherwise independently eligible
    stat['unknown_date_buckets']+=day is None
    stat['books']+=1
for (txt,position,route) in itertools.product(clean,['備考','原本の金額欄'],['external','pair','group']):
    spec=[('S','USD',8,'お預り','一般口座',5,txt if position=='備考' else '',txt if position!='備考' else '')]
    if route!='external':spec.append(('S','USD',8,'お引出し','特定口座',5,'',''))
    rows=ledger(spec)
    assert new_from_code(rows)==oracle(rows,set())=={x[0] for x in rows}
    stat['clean_controls']+=1
print(json.dumps(stat,sort_keys=True))
print('Scope: classified custody-leg metadata; model only; no real originals, tax calculation, C#/CLR or PC.')

def product_binding(path):
    source=Path(path).read_text()
    for text in ['new[]{"取消","取り消","訂正","キャンセル"}','!CorrectionMarker(t)','undated.Contains((t.Code,t.Currency))','dated.Contains((t.Code,t.Currency,t.SettlementDate))','!correctionBlocked.Contains(t.Row)','correctionBlocked.Contains(id)','if(!ExternalEligible(reviewed))','var pair=Assess(p).Pairs.SingleOrDefault']:
        assert text in source,(path,text)
product_binding('mmf-31-1305-root/TransferReview.cs')
# All documentary/numerical facts/positive confirmations on the three individual projections.
# Intentionally limit counts of "old return" to fixtures where each gate is determined.
direct=collections.Counter()
for kind,field,marker,route in itertools.product(['お預り','お引出し'],['note','original'],mark,['external','pair','group']):
    note=marker if field=='note' else '';orig=marker if field=='original' else ''
    k1=kind;k2='お引出し' if k1=='お預り' else 'お預り'
    ac1='一般口座' if k1=='お預り' else '特定口座';ac2='一般口座' if k2=='お預り' else '特定口座'
    spec=[('S','USD',8,k1,ac1,5,note,orig)]
    if route!='external':spec+=[('S','USD',8,k2,ac2,5,'','')]
    rows=ledger(spec);events=rows
    # Each former result requires valid field, known account/day/quantity, unique IDs,
    # no competing candidates on the isolated pair, corroborated historical costs/evidence.
    assert len({e[0] for e in rows})==len(rows) and all((e[6] or e[7])==5 and e[8]=='SYN stem' and e[9]=='1' and e[3]==8 for e in rows)
    assert not any('分割' in str(v) or '併合' in str(v) for row in rows for v in row[10:12])
    assert route=='external' or len(rows)==2 and rows[0][4]!=rows[1][4] and rows[0][5]!=rows[1][5]
    assert not new_from_code(rows) and not oracle(rows,{2})
    direct[route]+=1
print('old_would_return_and_new_blocks_model',dict(direct))

code=Path('mmf-31-1305-root/TransferReview.cs').read_text()
assert 'var rows=p.Rows.ToArray();' in code and 'var correctionBlocked=CorrectionBlocked(rows);' in code
assess=code.split('public static TransferReview Assess(')[1].split('public static bool ExternalEligible')[0]
assert assess.count('p.Rows')==1 and 'var legs=rows.Where(IsLeg)' in assess and 'var duplicateRows=rows.GroupBy' in assess
ext=code.split('public static ExternalTransferEvent ConfirmExternal(')[1].split('public static TransferEvent ConfirmGroup(')[0]
assert ext.index('p=p with {Rows=p.Rows.ToArray()};') < ext.index('var all=p.Rows') < ext.index('var reviewed=Assess(p)')
group=code.split('public static TransferEvent ConfirmGroup(')[1].split('public static TransferEvent Confirm(')[0]
assert group.count('p.Rows')==1 and 'var byRow=sourceRows.Where' in group and 'var correctionBlocked=CorrectionBlocked(sourceRows)' in group
assert 'var pair=Assess(p).Pairs.SingleOrDefault' in code.split('public static TransferEvent Confirm(')[1]
class Readback:
    def __init__(self,a,b):self.a=a;self.b=b;self.n=0
    def __iter__(self):
        self.n+=1
        return iter(self.a if self.n==1 else self.b)
ticks=collections.Counter()
for route,marker,day,sc,swap,field in itertools.product(['review','confirm','group','external'],mark,[8,9,None],['same','cc','code'],[0,1],[0,1]):
    lin=[(2,'S','USD',8,'お預り','一般口座',5,None,'synthetic','1','','')]
    if route!='external':lin.append((3,'S','USD',8,'お引出し','特定口座',None,5,'synthetic','2','',''))
    clear={x[0] for x in lin}
    code,cc=qualify(sc,None,None)
    bad=(*lin, (6,code,cc,day,'お預り','一般口座',5,None,'synthetic','3',marker if field else '',marker if not field else ''))
    a,b= (lin,bad) if swap else (bad,lin)
    expected=clear<=oracle(a,{6} if not swap else set())
    source=Readback(a,b);initial=list(source); late=list(source)
    previous=(clear<=new_from_code(late)) # all fixture selections are intrinsically unmarked; peer detection differs only in snapshot
    stable=Readback(a,b);snap=list(stable); admitted=clear<=new_from_code(snap)
    assert admitted==expected and stable.n==1
    ticks['eligible_initial']+=expected;ticks['held_initial']+=not expected
    ticks['old_missed_hold']+=previous and not expected
    ticks['old_spurious_hold']+=not previous and expected
    ticks['cases']+=1
print('alternating_row_collection_readback_model',dict(ticks))

