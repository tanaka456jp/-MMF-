from tempfile import TemporaryDirectory
from zipfile import ZipFile
from pathlib import Path
from subprocess import run
from xml.etree import ElementTree as E
import xlsxwriter
ns={'x':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
cases=[('THOUSAND_COMMA',12000,'#,',True),('THOUSAND_0',12000,'0,',True),('MILLION_SUFFIX',12200000,'0.0,,"M"',True),('GROUP',12000,'#,##0',False),('GROUP_DECIMAL',12000,'#,##0.00',False),('QUOTED_COMMA',12000,'0","',False),('ESCAPED_COMMA',12000,r'0\,',False),('NEG_GROUP',-12000,'#,##0;[Red](#,##0)',False),('NEG_SCALE',-12000,'0;[Red](0,)',True),('ZERO_FORMAT',0,'0,',True)]
with TemporaryDirectory() as t:
 t=Path(t);p=t/'scaling.xlsx';wb=xlsxwriter.Workbook(p);ws=wb.add_worksheet("Synthetic")
 ws.set_column('A:A',28);ws.set_column('B:C',22);ws.write(0,0,'CASE');ws.write(0,1,'Direct');ws.write(0,2,'Conditional')
 for r,(label,value,code,ambiguous) in enumerate(cases,1):
  ws.write(r,0,label);fmt=wb.add_format({'num_format':code});ws.write_number(r,1,value,fmt);ws.write_number(r,2,value)
  ws.conditional_format(r,2,r,2,dict(type='formula',criteria='=TRUE',format=fmt))
 wb.close()
 with ZipFile(p) as z:
  sh=E.fromstring(z.read('xl/worksheets/sheet1.xml'));styles=E.fromstring(z.read('xl/styles.xml'));xfs=styles.find('x:cellXfs',ns);dxfs=styles.find('x:dxfs',ns)
  custom={int(x.get('numFmtId')):x.get('formatCode') for x in styles.find('x:numFmts',ns)}
  for r,(label,v,code,amb) in enumerate(cases,2):
   b=sh.find(f'.//x:c[@r="B{r}"]',ns);c=sh.find(f'.//x:c[@r="C{r}"]',ns);rule=sh.find(f'x:conditionalFormatting[@sqref="C{r}"]/x:cfRule',ns)
   direct=custom[int(xfs[int(b.get('s'))].get('numFmtId'))]
   dxf=dxfs[int(rule.get('dxfId'))].find('x:numFmt',ns).get('formatCode')
   assert direct==dxf==code and c.get('s') is None and float(b.findtext('x:v',namespaces=ns))==float(c.findtext('x:v',namespaces=ns))==v
   print(label,repr(code),v,amb)
 proc=run(['soffice','-env:UserInstallation='+ (t/'profile').as_uri(),'--headless','--convert-to','pdf','--outdir',str(t),str(p)],capture_output=True,text=True,timeout=40)
 print('Calc PDF conversion',proc.returncode,(t/'scaling.pdf').exists())
 if (t/'scaling.pdf').exists():print(run(['pdftotext','-layout',str(t/'scaling.pdf'),'-'],capture_output=True,text=True,check=True).stdout)
