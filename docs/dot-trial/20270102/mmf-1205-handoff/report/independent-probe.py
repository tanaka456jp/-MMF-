"""Independent actual SQLite data capture + structural equality model of
reviewed report DTOs. Not WorkStore/CLR execution. No output authority.
"""
import sqlite3,json,tempfile,itertools,pathlib,dataclasses
@dataclasses.dataclass(frozen=True)
class Choice: reference:str; key:tuple; code:str; label:str; asof:str; ready:bool
@dataclasses.dataclass(frozen=True)
class UnitRow: choice:Choice; quantity:int; yen_cost:int; quote:int; decimals:int; unit:int; status:str
@dataclasses.dataclass(frozen=True)
class Inventory: code:str; security:str; total:int; status:str
record=[]
for scenario,position in itertools.product(
 ['unchanged','qty','yen','quote','decimals','unit','status','append_new_holding','inventory_qty','inventory_status','label_reset','irrelevant_customer','duplicate_exact_observation','drop_selected'],
 ['before_rows','after_rows']):
 with tempfile.TemporaryDirectory() as d:
   p=pathlib.Path(d)/'synthetic.sqlite'
   w=sqlite3.connect(p)
   w.executescript("CREATE TABLE units(owner TEXT, ref TEXT, security TEXT, currency TEXT, code TEXT, label TEXT, day TEXT, ready INT, qty INT, yen INT, quote INT, decimals INT, unit INT, status TEXT);CREATE TABLE inventory(owner TEXT, code TEXT, security TEXT, qty INT, status TEXT)")
   w.execute("INSERT INTO units VALUES('synthetic','id-1','Synthetic Security','USD','X','history-1','2026-12-31',1,40,8000,1,0,200,'reference')")
   w.execute("INSERT INTO inventory VALUES('synthetic','X','Synthetic Security',100,'in-range')")
   w.commit()
   stored_q=Choice('id-1',('Synthetic Security','USD'),'X','history-1','2026-12-31',True)
   def rows():
    # Model actual helper passing reviewed group label, not independently
    # re-reading stored display label. Other values returned from current row.
    return [UnitRow(Choice(ref,(sec,curr),code,stored_q.label,day,bool(ready)),qty,yen,quote,decimals,unit,status)
      for ref,sec,curr,code,label,day,ready,qty,yen,quote,decimals,unit,status in w.execute(
      "SELECT ref,security,currency,code,label,day,ready,qty,yen,quote,decimals,unit,status FROM units WHERE owner='synthetic' AND ref='id-1' ORDER BY security,currency")]
   def inventory():
    # Equivalent observations collapse; selected code's visible summary.
    return [Inventory(*r) for r in w.execute("SELECT DISTINCT code,security,qty,status FROM inventory WHERE owner='synthetic' ORDER BY code")]
   expected=(rows(),inventory()); peer=sqlite3.connect(p)
   def mutate():
    with peer:
     column={'qty':'qty=41','yen':'yen=8001','quote':'quote=100','decimals':'decimals=1','unit':'unit=201','status':"status='changed'",'label_reset':"label='changed'"}.get(scenario)
     if column: peer.execute('UPDATE units SET '+column+" WHERE owner='synthetic'")
     elif scenario=='append_new_holding':peer.execute("INSERT INTO inventory VALUES('synthetic','Y','Unselected',5,'unreviewed')")
     elif scenario=='inventory_qty':peer.execute("UPDATE inventory SET qty=101 WHERE owner='synthetic'")
     elif scenario=='inventory_status':peer.execute("UPDATE inventory SET status='hold' WHERE owner='synthetic'")
     elif scenario=='irrelevant_customer':peer.execute("INSERT INTO inventory VALUES('different','X','Different',1,'hold')")
     elif scenario=='duplicate_exact_observation':peer.execute("INSERT INTO inventory SELECT * FROM inventory WHERE owner='synthetic'")
     elif scenario=='drop_selected':peer.execute("DELETE FROM units WHERE owner='synthetic'")
   if position=='before_rows':mutate()
   new_rows=rows()
   if position=='after_rows':mutate()
   new_inventory=inventory()
   # Both APIs can only emit rows captured at their review/build stage;
   # new guard compares the exact value tuple that would be emitted.
   old_can_emit=bool(new_rows)
   new_can_emit=old_can_emit and (new_rows,new_inventory)==expected
   record.append(dict(scenario=scenario,position=position,old_can_emit=old_can_emit,new_can_emit=new_can_emit,changed_report_values=(new_rows,new_inventory)!=expected))
   peer.close();w.close()
print(json.dumps(record,indent=2))
