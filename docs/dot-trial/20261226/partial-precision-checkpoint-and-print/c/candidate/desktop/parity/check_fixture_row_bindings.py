"""Opt-in: check ONLY the synthetic 6-sheet test XLSX; not PDF/WPF/visual acceptance."""
from openpyxl import load_workbook
def check_file(path):
    w=load_workbook(path,read_only=True,data_only=False)
    try:
        if w.sheetnames!=[f'P{i:03}' for i in range(1,7)]: raise ValueError("unexpected synthetic shape")
        for s in w:
            if s['A2'].value!='顧客：SYNPRINT / 2025-01-06 ～ 2025-01-09': raise ValueError("synthetic fixture only")
        for sheet,head,records,basis in [
            ('P002','取引明細',[(6,8,300,'45,123','SYNBUY',12),(9,11,100,'16,789','SYNSELL',14)],False),
            ('P003','取引明細',[(6,8,50,'7,891','SYNSPEC',13)],False),
            ('P005','商品別取得費・比較明細',[(6,8,300,'45,123','SYNBUY',12),(9,11,100,'16,789','SYNSELL',14)],True)]:
            s=w[sheet]
            if s['A1'].value!='検証用・申告不可 | '+head: raise ValueError("wrong page")
            if s.cell(6+len(records),1).value!=f'検証用・申告不可 / 数値は精度保持の文字列 / {int(sheet[1:])} / 6': raise ValueError("wrong row count/footer")
            for i,(day,settled,q,paid,source,row) in enumerate(records,6):
                when,cash,_,proof=[c.value for c in s[i][:4]]
                lines=when.split('\n'); money=cash.split('\n'); date=f'2025-01-{day:02}'; receipt=f'受渡 2025-01-{settled:02}'
                if lines[0]!=date or lines[-1]!=receipt or proof.split('\n')[-2:]!=[source,f'原本行 {row}']: raise ValueError("wrong date/source binding")
                kind="売付" if source=="SYNSELL" else "買付"
                if basis:
                    if len(lines)!=2 or money[0]!=kind or money[1:3]!=[f'数量 {q}',f'円貨 {paid}']: raise ValueError("wrong comparison quantity/amount binding")
                elif len(lines)!=4 or lines[1]!=kind or lines[2]!=f'数量 {q}' or money!=[f'({q})',paid]: raise ValueError("wrong ordinary quantity/amount binding")
    finally:w.close()
