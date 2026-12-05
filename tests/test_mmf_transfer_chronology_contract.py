"""Chronological transfer preview: independent Decimal reference; not an Excel run."""
from decimal import Decimal as D
from pathlib import Path
import unittest

MOD = (Path(__file__).resolve().parents[1] / "source/standard/ModuleMMFTransfer.bas").read_text(encoding="utf-8")

def replay(events, s=(0,0,0), g=(0,0,0), currency="USD"):
    states = {"S": tuple(map(D,s)), "G": tuple(map(D,g))}
    def validate(b):
        if min(b)<0 or (b[0]==0 and (b[1] or b[2])) or (b[0]>0 and min(b[1:])<=0):
            raise ValueError
        if currency=="JPY" and b[1]!=b[2]:
            raise ValueError
    for b in states.values():
        validate(b)
    prev=(60,0)
    results=[]
    for date, order, kind, acct, q, fx, yen, evidence in events:
        if (date, order)<=prev or date<61 or date>2958465 or date!=int(date) or order<=0 or order!=int(order) or not evidence.strip():
            raise ValueError
        prev=(date,order)
        q,fx,yen=map(D,(q,fx,yen))
        if q<=0 or min(fx,yen)<0 or (currency=="JPY" and fx!=yen):
            raise ValueError
        p=None
        if kind=="TRANSFER":
            if acct!="S" or min(fx,yen)<=0:
                raise ValueError
            m=(q,fx,yen)
            states["S"]=tuple(a-b for a,b in zip(states["S"],m))
            states["G"]=tuple(a+b for a,b in zip(states["G"],m))
        elif kind=="BUY":
            if min(fx,yen)<=0: raise ValueError
            states[acct]=tuple(a+b for a,b in zip(states[acct],(q,fx,yen)))
        elif kind=="SELL":
            a,b,c=states[acct]
            if q>a: raise ValueError
            costfx,costyen=(b,c) if q==a else (b*q/a,c*q/a)
            states[acct]=(a-q,b-costfx,c-costyen)
            p=(fx-costfx,yen-costyen)
        else:
            raise ValueError
        for b in states.values(): validate(b)
        g=states["G"]
        results.append((states["S"],g,p,g[2]/g[0] if g[0] else None))
    return results

def event(d,o,k,a,q,f,y,e="synthetic"):
    return (d,o,k,a,q,f,y,e)

class ChronologyContract(unittest.TestCase):
    def test_historical_move_and_later_sale_and_buy(self):
        r=replay([event(45000,1,"BUY","S",100,100,10000),
                  event(45001,1,"TRANSFER","S",40,40,4000),
                  event(45001,2,"SELL","G",10,12,1500),
                  event(45002,1,"BUY","G",10,12,1800)])
        self.assertEqual(r[1],((60,60,6000),(40,40,4000),None,100))
        self.assertEqual(r[2][2],(2,500))
        self.assertEqual(r[-1],((60,60,6000),(40,42,4800),None,120))
    def test_full_transfer_and_full_sale(self):
        r=replay([event(45000,1,"TRANSFER","S",100,100,10000),
                  event(45000,2,"SELL","G",100,120,15000)],s=(100,100,10000))
        self.assertEqual(r[0][0],(0,0,0))
        self.assertEqual(r[-1],((0,0,0),(0,0,0),(20,5000),None))
    def test_specific_trade_does_not_change_general_unit(self):
        r=replay([event(45000,1,"BUY","S",100,100,10000)],g=(10,20,3000))
        self.assertEqual(r[0][-1],300)
    def test_reject_unknown_same_day_order_and_overdraw(self):
        move=event(45000,1,"TRANSFER","S",40,40,4000)
        for events in ([move,move],[move,event(44999,1,"SELL","G",1,1,1)],
                       [event(45000,1,"SELL","G",1,1,1)],
                       [event(45000,1,"TRANSFER","G",40,40,4000)],
                       [event(45000,1,"TRANSFER","S",40,100,4000)],
                       [event(45000,1,"TRANSFER","S",40,40,4000,"")],
                       [event(45000,1,"SPLIT","S",1,1,1)]):
            with self.subTest(events=events),self.assertRaises(ValueError):
                replay(events,s=(100,100,10000))
    def test_multiple_years_and_multiple_moves(self):
        r=replay([event(44500,1,"TRANSFER","S",20,20,2000),
                  event(45000,1,"TRANSFER","S",30,30,3000),
                  event(45500,1,"SELL","G",25,30,4000)],s=(100,100,10000))
        self.assertEqual(r[-1],((50,50,5000),(25,25,2500),(5,1500),100))
    def test_jpy_inconsistent_is_rejected(self):
        with self.assertRaises(ValueError):
            replay([event(45000,1,"BUY","S",1,100,101)],currency="JPY")
    def test_vba_runtime_self_test_covers_full_disposal_and_rejections(self):
        seg=MOD.split("Public Function MMF移管_時系列自己試験()",1)[1]
        for marker in ('If Not IsEmpty(rec(8)) Or rec(7) <> 5000#',
                       'If rec(8) <> 300#',
                       'MMF移管_試験拒否(ev, "USD", 982)',
                       'MMF移管_試験拒否(ev, "123", 985)',
                       'Err.Number = vbObjectError + expectedError'):
            self.assertIn(marker,seg)
        self.assertEqual(4,seg.count('If Not MMF移管_試験拒否(ev, "USD",'))
        self.assertIn('currencyCode Like "[A-Z][A-Z][A-Z]"',MOD)

    def test_vba_is_preview_only_and_self_test_available(self):
        seg=MOD.split("Public Function MMF移管_時系列試算(",1)[1]
        for fragment in ("seq <= prevSeq","moved = MMF移管_試算本体(s, g, q, fx, yen)",
                         "profitFX = Empty: profitJPY = Empty","generalUnit = Empty",
                         "CDbl(g(2)) / CDbl(g(0))","Public Function MMF移管_時系列自己試験()"):
            self.assertIn(fragment,seg)
        # Only the isolated synthetic workbook helper may access worksheet cells.
        production, helper = seg.split("Private Sub MMF移管_まとめ出力自己試験(", 1)
        for fragment in (".Cells(", ".Range(", "Worksheets.Add", "ThisWorkbook.Save"):
            self.assertNotIn(fragment,production)
        helper, join_test = helper.split("Private Sub MMF移管_履歴連結自己試験(", 1)
        # Keep all calculation-only helpers under the original read-only contract.
        # The new cell adapter test is isolated and receives the temporary worksheet.
        join_test, id_cell_test = join_test.split("Private Sub MMF移管_追加ID入力自己試験(", 1)
        for fragment in (".Cells(", ".Range(", "Workbooks.Add", "ThisWorkbook", "ActiveWorkbook", ".Save"):
            self.assertNotIn(fragment, join_test)
        self.assertTrue(id_cell_test.strip().endswith("End Sub"))
        self.assertEqual(1, id_cell_test.count("End Sub"))
        for fragment in ("ThisWorkbook", "ActiveWorkbook", "ActiveSheet", "Workbooks.Add", ".Save", ".Delete"):
            self.assertNotIn(fragment, id_cell_test)
        for line in id_cell_test.splitlines():
            if ".Range(" in line or ".Cells" in line:
                self.assertTrue(line.strip().startswith("ws."), line)
        self.assertIn("Call MMF移管_追加ID入力自己試験(ws)", helper)
        self.assertIn("errNo <> vbObjectError + 995", join_test)
        self.assertIn("rec(8) <> 120#", join_test)
        self.assertTrue(helper.strip().endswith("End Sub"))
        self.assertEqual(1, helper.count("End Sub"))
        self.assertIn("Set tmp = Application.Workbooks.Add(xlWBATWorksheet)", helper)
        self.assertIn("Set ws = tmp.Worksheets(1)", helper)
        self.assertIn("tmp.Close SaveChanges:=False", helper)
        self.assertNotIn("ThisWorkbook", helper)
        self.assertNotIn("ActiveWorkbook", helper)
        self.assertNotIn("ActiveSheet", helper)
        self.assertNotIn(".SaveAs", helper)
        self.assertNotIn(".Save ", helper)
        for line in helper.splitlines():
            if ".Range(" in line or ".Cells(" in line:
                self.assertTrue(line.strip().startswith("If "))
                self.assertTrue(line.strip().endswith("Then GoTo Finish"))
                self.assertNotIn(":", line)

if __name__=="__main__":
    unittest.main()
