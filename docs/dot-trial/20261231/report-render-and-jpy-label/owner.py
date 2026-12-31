"""Synthetic reference for the user-visible JPY change and exact serialised text.
Not a C#, WPF, ClosedXML, actual Excel, PDF or printer runtime test.
Run here next to the candidate files with Python + xlsxwriter."""
from decimal import Decimal as D
from io import BytesIO
from itertools import product
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import hashlib, json, xlsxwriter
root=Path(__file__).resolve().parent

def ghblob(p):
    s=p.read_bytes()
    return hashlib.sha1(b'blob '+str(len(s)).encode()+b'\0'+s).hexdigest()

def fmt(n):
    if n is None: return '—'
    s=format(n,',f')
    return s.rstrip('0').rstrip('.') if '.' in s else s

def account(label,q,foreign,yen,show):
    return [label+'数量 '+fmt(q)] + (['外貨簿価 '+fmt(foreign)] if show else []) + ['円簿価 '+fmt(yen)]

def balance(currency,old,g,s,sold,gain):
    include=old or currency!='JPY'
    return '\n'.join(account('一般',*g,include)+account('特定',*s,include)+['売却取得費 '+fmt(sold),'損益 '+fmt(gain)])

def expected_balance(currency,g,s,sold,gain):
    res=[]
    for name,(q,f,y) in zip(('一般','特定'),(g,s)):
        res.append(name+'数量 '+fmt(q))
        if currency!='JPY': res.append('外貨簿価 '+fmt(f))
        res.append('円簿価 '+fmt(y))
    return '\n'.join(res+['売却取得費 '+fmt(sold),'損益 '+fmt(gain)])

def run():
    src=(root/'ReferenceReports.cs').read_text()
    ps=(root/'ReportPrint.cs').read_text()
    assert src.index('ValidateRenderLayout(book);')<src.index('var ws=wb.AddWorksheet')
    assert ps.index('ReferenceReports.ValidateRenderLayout(book);')<ps.index('new FixedDocument()')
    assert ps.index('ReportPrintLayoutSmoke.Verify()')<ps.index('new System.Windows.Xps.Packaging.XpsDocument(temp')
    for acc in ['General','Specific']:
        assert ('(result.Key.Currency=="JPY"?"":"\\n外貨簿価 "+N(x.'+acc+'.ForeignCost))+"\\n円簿価 "+N(x.'+acc+'.YenCost)') in src
    # Include the ledger fixtures used by the C# test, zero holdings, tiny
    # signed gain and a yen amount with 28 significant digits.
    portfolio=[(D(0),D(0),D(0)),(D(60),D(3000),D(3000)),(D(200),D(12000),D(12000)),
               (D(60),D(60),D(7200)),(D(1),D('1E-28'),D('123456789012345.0000000000001'))]
    amount_inputs=[(None,None),(D(500),D(200)),(D('12.55'),D('-1E-28'))]
    cs=['JPY','USD','AUD','EUR']; totals={'JPY':0,'nonJPY':0,'oldFalseLabels':0,'newFalseLabels':0}
    buf=BytesIO(); wb=xlsxwriter.Workbook(buf,{'in_memory':True});ws=wb.add_worksheet('synthetic')
    fonts=[wb.add_format({'font_size':8}),wb.add_format({'font_size':11,'bold':True})]; texts=[];foreign_count=0
    for curr,g,s,(sold,gain) in product(cs,portfolio,portfolio,amount_inputs):
        if curr=='JPY' and (g[1]!=g[2] or s[1]!=s[2]):continue
        row=len(texts)
        old=balance(curr,True,g,s,sold,gain);new=balance(curr,False,g,s,sold,gain)
        assert new==expected_balance(curr,g,s,sold,gain)
        if curr=='JPY':
            totals['JPY']+=1;totals['oldFalseLabels']+=old.count('外貨簿価');totals['newFalseLabels']+=new.count('外貨簿価')
            assert len(new.splitlines())==6 and old.replace('\n外貨簿価 '+fmt(g[1]),'',1).replace('\n外貨簿価 '+fmt(s[1]),'',1)==new
        else:
            totals['nonJPY']+=1;assert new==old and new.count('外貨簿価')==2
        texts.append(new)
        ws.write_string(row,0,curr)
        if curr!='JPY':
            foreign_count+=1
            ws.write_rich_string(row,1,fonts[0],'('+fmt(g[1])+')\n',fonts[1],fmt(g[2]))
        else: ws.write_string(row,1,fmt(g[2]))
        ws.write_string(row,2,new)
    wb.close()
    ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    with ZipFile(BytesIO(buf.getvalue())) as z:
        wsx=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        ss=ET.fromstring(z.read('xl/sharedStrings.xml')).findall('m:si',ns)
        rows=wsx.findall('.//m:sheetData/m:row',ns);assert len(rows)==len(texts)
        rich=0
        for i,row in enumerate(rows):
            cells=row.findall('m:c',ns)
            assert len(cells)==3 and all(c.get('t')=='s' and c.find('m:f',ns) is None for c in cells)
            c=ss[int(cells[2].find('m:v',ns).text)]
            assert ''.join(t.text or '' for t in c.findall('.//m:t',ns))==texts[i]
            cell=ss[int(cells[1].find('m:v',ns).text)]
            runs=cell.findall('m:r',ns)
            if runs:
                rich+=1
                assert [x.find('m:rPr/m:sz',ns).get('val') for x in runs]==['8','11']
                assert runs[0].find('m:t',ns).text.endswith(')\n') and runs[0].find('m:t',ns).text.startswith('(')
                assert runs[1].find('m:rPr/m:b',ns) is not None and runs[0].find('m:rPr/m:b',ns) is None
        assert rich==foreign_count
    return {**totals,'xlsxwriterXmlRoundtripRows':len(texts),'richTransactionControls':foreign_count,
      'candidateBlobs':{f:ghblob(root/f) for f in ['ReferenceReports.cs','ReportPrint.cs','ReportPrintLayoutSmoke.cs','ReportRenderLayoutChecks.cs','InternalJpyBalanceReportChecks.cs']},
      'limits':'Synthetic XML/reference only. No .NET, Windows, WPF, Excel, PDF, actual printer, real data or rerun of previous accepted build.'}

if __name__=='__main__': print(json.dumps(run(),ensure_ascii=False,indent=2))
