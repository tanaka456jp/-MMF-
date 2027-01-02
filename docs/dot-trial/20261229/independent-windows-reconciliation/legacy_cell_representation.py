from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.styles.numbers import BUILTIN_FORMATS
from openpyxl.utils import get_column_letter
from itertools import product

# Only OOXML cell representation/roundtrip; no ClosedXML or MMF runtime.
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
builtins=(9,10,12,13,67,68,69,70)
# Locale-specific built-ins 67..70 aren't defined in openpyxl. Patch exact numFmtIds below.
custom=('0.000%','[Red]0%;0.0','0;[Red]0.0%','0;0;0%','# ??/??','# ??/8','0/16','[Blue]# ?/?')
formats=[('builtin',i) for i in builtins]+[('custom',s) for s in custom]+[('ordinary','General')]
counts={'zero':0,'blank':0,'positive':0}
with TemporaryDirectory() as td:
  for index, ((typ,fmt),value) in enumerate(product(formats,[0,None,1000])):
    p=Path(td)/f'{index}.xlsx'; wb=Workbook(); ws=wb.active
    ws['C6']=1000; ws['E6']=value; ws['F6']=123.45; ws['E6'].number_format=BUILTIN_FORMATS.get(fmt,'0.0%') if typ=='builtin' else fmt
    wb.save(p)
    with ZipFile(p) as z:
      sheet=ET.fromstring(z.read('xl/worksheets/sheet1.xml')); style=ET.fromstring(z.read('xl/styles.xml'))
      el=sheet.find('.//m:c[@r="E6"]',ns)
      if value is None: assert el is None or el.find('m:v',ns) is None or el.find('m:v',ns).text is None
      else: assert el is not None and el.find('m:v',ns).text==str(value)
      if typ=='builtin' and fmt in BUILTIN_FORMATS: assert int(style.find('m:cellXfs',ns)[int(el.get('s','0'))].get('numFmtId'))==fmt
    rd=load_workbook(p); assert rd.active['E6'].value==value; assert rd.active['C6'].value==1000 and rd.active['F6'].value==123.45; rd.close()
    counts['blank' if value is None else 'zero' if value==0 else 'positive']+=1
print(f'OOXML representation scenarios {sum(counts.values())}: {counts}; built-ins 67–70 represented using generic percent format (not native ID tests); ClosedXML/MMF NOT_RUN')
