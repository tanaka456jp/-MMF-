"""Invoke C’s candidate checker on independently formed synthetic OOXML; not native rendering."""
from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import Workbook
import sys,json
p=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(p/'c/candidate/desktop/parity'))
from check_fixture_row_bindings import check_file
records=[('01-06','01-08','買付',300,'45,123','SYNBUY',12),('01-09','01-11','売付',100,'16,789','SYNSELL',14),('01-06','01-08','買付',50,'7,891','SYNSPEC',13)]
def build():
    wb=Workbook();wb.remove(wb.active)
    for no in range(1,7):
        s=wb.create_sheet('P%03d'%no);s.cell(2,1,'顧客：SYNPRINT / 2025-01-06 ～ 2025-01-09')
        if no not in (2,3,5):continue
        s.cell(1,1,'検証用・申告不可 | '+('取引明細' if no!=5 else '商品別取得費・比較明細')); rr=[2] if no==3 else [0,1]
        for n,k in enumerate(rr,6):
            dt,st,verb,q,y,token,idx=records[k];s.cell(n,1,('2025-'+dt+'\n'+('' if no==5 else verb+'\n数量 '+str(q)+'\n')+'受渡 2025-'+st));s.cell(n,2,verb+'\n数量 '+str(q)+'\n円貨 '+y if no==5 else '('+str(q)+')\n'+y);s.cell(n,3,'explicitly out of scope');s.cell(n,4,token+'\n原本行 '+str(idx))
        s.cell(6+len(rr),1,'検証用・申告不可 / 数値は精度保持の文字列 / '+str(no)+' / 6')
    return wb
def check(w):
    with TemporaryDirectory() as tmp:
        f=Path(tmp)/'SYNPRINT.xlsx';w.save(f)
        try:check_file(f);return True
        except Exception:return False
assert check(build());reject=0;allow=0
for no,rows in [(2,2),(3,1),(5,2)]:
    for r in range(6,6+rows):
        for col in (1,2,4):
            wb=build();s=wb['P%03d'%no];v=s.cell(r,col).value
            target=(7 if r==6 else 6) if rows==2 else None
            s.cell(r,col).value=s.cell(target,col).value if target else 'mismatch'
            assert not check(wb);reject+=1
for no in (2,3,5):
    for coord in ('A4','C6'):
        w=build();w['P%03d'%no][coord]='unrelated changed value';assert check(w);allow+=1
print(json.dumps({'xlsx_controls_passed':1,'moved_fields_rejected':reject,'known_non_targets_still_accepted':allow}))
