from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from io import BytesIO
from subprocess import run
from xml.etree import ElementTree as X
import xlsxwriter,re,json
specs=[
 ("scale1000",1234000,"0,",True),
 ("scale_millions",1234000,'0.000,,"M"',True),
 ("scale_after_group",-1234000,"#,##0,",True),
 ("scale_before_decimal",1234000,"#,##0,.00",True),
 ("negative_section",-1234000,"#,##0;[Red](#,##0,)",True),
 ("zero_section",0,"#,##0;[Red](#,##0);0,",True),
 ("base_group",1234000,"#,##0.00",False),
 ("signed_group",-1234000,"#,##0;[Red](#,##0)",False),
 ("group_multi",1234000,"#,##,##0",False),
 ("literal_quote",1234000,'0","',False),
 ("literal_escape",1234000,r'0\,',False),
 ("text_fourth",1234000,'0;0;0;@","',False),
 ("decimal_and_group",1234000,"#,##0.00E+00",False),
 ("underscore",1234000,"0_,",False),
 ("left_literal",1234000,'","0',False),
 ("space_after",1234000,'#,##0, ',True),
 # Exploratory: punctuation adjacent to non-placeholders; not silently asserted.
 ("quoted_then_comma",1234000,'0"X",',None),
 ("literal_then_comma",1234000,'0\\x,',None),
 ("space_then_comma",1234000,'0 ,',None),
 ("decimal_then_comma",1234000,'0.,',None),
 ("commas_middle",1234000,'0,,0',None),
 ("comma_digit",1234000,'0,1',None),
 ("unknown_leadcomma",1234000,',0',None),
 ("scale_fraction",1234000,'0.0,0',None),
]
N='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
mem=BytesIO();book=xlsxwriter.Workbook(mem,{'in_memory':True})
sh=book.add_worksheet('Direct');cf=book.add_worksheet('Conditional')
for i,(name,value,code,ambiguous) in enumerate(specs):
 fmt=book.add_format({'num_format':code})
 sh.write(i,0,name);sh.write_number(i,1,value,fmt)
 cf.write(i,0,name);cf.write_number(i,1,value)
 cf.conditional_format(i,1,i,1,{'type':'formula','criteria':'=1=1','format':fmt})
book.close()
def tokenize(code):
 sections=[[]];i=0
 while i<len(code):
  ch=code[i];i+=1
  if ch in ('"',"["):
   end='"' if ch=='"' else ']'
   i=code.index(end,i)+1;sections[-1].append(None)
  elif ch in ('\\','_','*'):
   i+=1;sections[-1].append(None)
  elif ch==';': sections.append([])
  else: sections[-1].append(ch)
 return sections[:3]
def reference(code):
 # independent scanner of the documented placeholder/comma rule (not CLR):
 digit={'0','#','?'}
 for tokens in tokenize(code):
  for i,ch in enumerate(tokens):
   if ch==',' and i>0 and tokens[i-1] in digit and (i+1==len(tokens) or tokens[i+1] not in digit):return True
 return False
with ZipFile(BytesIO(mem.getvalue())) as z:
 styles=X.fromstring(z.read('xl/styles.xml'))
 numfmts={int(x.attrib['numFmtId']):x.attrib['formatCode'] for x in styles.find(N+'numFmts')}
 xfs=styles.find(N+'cellXfs');dxfs=styles.find(N+'dxfs');direct=X.fromstring(z.read('xl/worksheets/sheet1.xml'));cond=X.fromstring(z.read('xl/worksheets/sheet2.xml'))
 hold=safe=unknown=0
 for i,(name,value,code,ambiguity) in enumerate(specs,1):
  ref='B'+str(i)
  dc=direct.find('.//'+N+'c[@r="'+ref+'"]');cc=cond.find('.//'+N+'c[@r="'+ref+'"]')
  assert dc is not None and cc is not None and (cc.get('s') in ('0',None)) and float(dc.findtext(N+'v'))==float(cc.findtext(N+'v'))==value
  dc_code=numfmts[int(xfs[int(dc.attrib['s'])].attrib['numFmtId'])]
  fr=cond.find(N+'conditionalFormatting[@sqref="'+ref+'"]/'+N+'cfRule')
  cf_code=dxfs[int(fr.attrib['dxfId'])].find(N+'numFmt').attrib['formatCode']
  assert dc_code==cf_code==code
  if ambiguity is None:
   unknown+=2
   print('exploratory not certified',name,code,reference(dc_code))
   continue
  assert reference(dc_code)==reference(cf_code)==ambiguity,(name,code)
  hold+=2*ambiguity;safe+=2*(not ambiguity)
 print(json.dumps({'serialized_xlsx_bytes':len(mem.getvalue()),'raw_format_pairs':2*len(specs),'documented_scope_HOLD':hold,'documented_scope_unchanged':safe,'exploratory_unclassified':unknown,'native_dotnet':'NOT_RUN','windows_excel':'NOT_RUN'}))
