from pathlib import Path
from tempfile import TemporaryDirectory
import sys,itertools,copy,json,io,contextlib
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText,TextBlock
from openpyxl.cell.text import InlineFont
sys.path[:0]=[str(Path('candidate/desktop/parity').resolve()),str(Path('baseline/desktop/parity').resolve())]
from check_fixture_row_bindings import check_file
from check_xps import verify
from test_check_xps import fixture
def base(rich):
    w=Workbook();w.remove(w.active)
    for i in range(1,7):
        s=w.create_sheet(f'P{i:03}')
        s['A2']='顧客：SYNPRINT / 2025-01-06 ～ 2025-01-09'
    for page,events,heading in [(2,[(6,8,'買付',300,'45,123','SYNBUY',12),(9,11,'売付',100,'16,789','SYNSELL',14)],'取引明細'),(3,[(6,8,'買付',50,'7,891','SYNSPEC',13)],'取引明細'),(5,[(6,8,'買付',300,'45,123','SYNBUY',12),(9,11,'売付',100,'16,789','SYNSELL',14)],'商品別取得費・比較明細')]:
        s=w[f'P{page:03}'];s['A1']='検証用・申告不可 | '+heading
        for n,(d,r,k,q,y,src,row) in enumerate(events,6):
            if page==5:
                s.cell(n,1,f'2025-01-{d:02}\n受渡 2025-01-{r:02}');s.cell(n,2,f'{k}\n数量 {q}\n円貨 {y}')
            else:
                s.cell(n,1,f'2025-01-{d:02}\n{k}\n数量 {q}\n受渡 2025-01-{r:02}')
                cash=CellRichText(TextBlock(InlineFont(sz=8),f'({q})\n'),TextBlock(InlineFont(sz=11),y)) if rich else f'({q})\n'+y
                s.cell(n,2,cash)
            s.cell(n,3,'untested balance');s.cell(n,4,src+'\n原本行 '+str(row))
        s.cell(6+len(events),1,f'検証用・申告不可 / 数値は精度保持の文字列 / {page} / 6')
    return w
controls=holds=kind_holds=0
with TemporaryDirectory() as t:
    p=Path(t)/'fixture.xlsx'
    for rich in (False,True):
        w=base(rich);w.save(p);check_file(p);controls+=1
        for page in (2,5):
            for size in range(1,4):
                for cols in itertools.combinations([1,2,4],size):
                    w=base(rich);s=w[f'P{page:03}']
                    for c in cols:s.cell(6,c).value,s.cell(7,c).value=s.cell(7,c).value,s.cell(6,c).value
                    w.save(p)
                    try:check_file(p)
                    except ValueError:holds+=1
                    else:raise AssertionError([rich,page,cols])
        for page,refs in [(2,['A6','A7']),(3,['A6']),(5,['B6','B7'])]:
            for ref in refs:
                w=base(rich);c=w[f'P{page:03}'][ref];c.value=c.value.replace('買付','再投資').replace('売付','再投資');w.save(p)
                try:check_file(p)
                except ValueError:kind_holds+=1
                else:raise AssertionError([page,ref])
    xp=Path(t)/'fixture.xps'
    for swap in (False,True):
        def alter(i,ts):
            if i not in (2,5):return ts
            # Counterfactual page-level XML: the two source groups exchange cash amounts.
            keep=tuple(t for t in ts if t not in {'SYNBUY','SYNSELL','45123','16789'})
            return ('SYNBUY','16789' if swap else '45123','SYNSELL','45123' if swap else '16789',*keep)
        fixture(xp,alter)
        with contextlib.redirect_stdout(io.StringIO()) as out:verify(xp)
        assert 'MMF_WPF_XPS_STRUCTURE=PASS' in out.getvalue()
print(json.dumps({'synthetic_xlsx_valid_controls':controls,'synthetic_xlsx_crossrow_swaps_rejected':holds,'baseline_xps_synthetic_good_and_swapped_accepted':2,'wrong_transaction_kind_rejected':kind_holds,'native_CSharp':'NOT_RUN','real_xps_pdf':'NOT_RUN'}))
