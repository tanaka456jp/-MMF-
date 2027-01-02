"""Legacy model's mislabelled-page witness in actual synthetic OOXML."""
import io,zipfile,xml.etree.ElementTree as ET,json
import xlsxwriter
from openpyxl import load_workbook
# A single fixed source record carries USD; moving its formatted cell to
# another currency page cannot change either decimal or formatting.
results=[]
primary="123,456,789,012,345.0000000000001";secondary="0.0000000000000000000000000001"
for declared in ("USD","AUD","JPY"):
 old=io.BytesIO()
 with xlsxwriter.Workbook(old,{"in_memory":True}) as wb:
    ws=wb.add_worksheet("SYN")
    ws.write_string(0,0,"SYNUSD-12");ws.write_string(0,1,declared)
    ws.write_rich_string(1,1,wb.add_format({"font_size":8,"bold":False}),"("+secondary+")\n",
                         wb.add_format({"font_size":11,"bold":True}),primary)
 old.seek(0); read=load_workbook(old,rich_text=True)
 try:
    sheet=read["SYN"]
    assert sheet["A1"].value=="SYNUSD-12" and sheet["B1"].value==declared
    runs=sheet["B2"].value
    assert str(runs)=="("+secondary+")\n"+primary and len(runs)==2
    assert runs[0].font.sz==8 and runs[0].font.b is not True and runs[1].font.sz==11 and runs[1].font.b is True
    # Model only: existing page check sees exact cell; new binding checks original
    # source currency as well. Reject before writer gets a stream.
    admitted_new=declared=="USD"
    new_bytes=old.getbuffer().nbytes if admitted_new else 0
    results.append({"same_source":"SYNUSD-12","bound":"USD","declared":declared,
                    "legacy_model_admits":True,"candidate_model_admits":admitted_new,
                    "synthetic_legacy_bytes":old.getbuffer().nbytes,"candidate_model_bytes":new_bytes})
 finally:read.close()
print(json.dumps(results,indent=2))
