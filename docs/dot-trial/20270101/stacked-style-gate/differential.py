"""Actual synthetic XLSX physical style differential; no CLR/Excel rendering."""
import itertools, importlib.util, json, sys
from io import BytesIO
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText,TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Alignment
from review_stacked_amount import inspect_amount as revised
s=importlib.util.spec_from_file_location("old",sys.argv[1]); old=importlib.util.module_from_spec(s);s.loader.exec_module(old)
counts={}; cases=[]
# Foreign/yen runs kept exact; change emitted style only.
for foreign in (None,"300.00"):
    for ps,pb,ss,sb,v,w in itertools.product(
        (10,11,12),(False,True),(7,8,9),(False,True),("top","center","bottom"),(False,True)
    ):
        if foreign is None and (ss,sb)!=(8,False): continue
        book=Workbook();c=book.active["A1"]
        runs=[] if foreign is None else [TextBlock(InlineFont(sz=ss,b=sb),"("+foreign+")\n")]
        c.value=CellRichText(*runs,TextBlock(InlineFont(sz=ps,b=pb),"45,123"))
        c.alignment=Alignment(horizontal="right",vertical=v,wrap_text=w,shrink_to_fit=False)
        with BytesIO() as f:
            book.save(f);book.close();f.seek(0);out=load_workbook(f,rich_text=True)
            try:
                actual=out.active["A1"];a=not bool(old.inspect_amount(actual,"45,123",foreign));b=not bool(revised(actual,"45,123",foreign))
            finally:out.close()
        expect=ps==11 and pb and v=="center" and w and (foreign is None or (ss==8 and not sb))
        assert b==expect
        assert not (expect and not a)
        counts[(foreign is not None,a,b)]=counts.get((foreign is not None,a,b),0)+1
        cases.append([foreign is not None,ps,pb,ss,sb,v,w,a,b])
print(json.dumps({"total":len(cases),"counts":[[*k,v] for k,v in counts.items()],"cases":cases},indent=2))
