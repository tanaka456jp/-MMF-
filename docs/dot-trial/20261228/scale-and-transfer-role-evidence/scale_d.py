"""Generate independent synthetic Excel-format fixture; not a product or Excel runtime test.
Execution used once:
  python scale_d.py
  soffice -env:UserInstallation=file://$PWD/office-profile --headless --convert-to pdf --outdir . scale-d.xlsx
  pdftotext -layout scale-d.pdf -
Use isolated scratch directory; no private data or input files.
"""
from xlsxwriter import Workbook
w=Workbook('scale-d.xlsx')
s=w.add_worksheet('data')
s.set_column(0,0,50);s.set_column(1,1,32);s.set_column(2,2,32)
fmtcases=[('ScaleK','0,'),('ScaleM','0.0,,"M"'),('Grouped','#,##0'),('GroupedDec','#,##0.00'),('ScaleBeforeDecimal','#,##0,.0'),('ScaleFormatted','#,##0.0,'),('QuotedComma','0","'),('EscapedComma','0\\,'),('Fill','0*,'),('SpaceComma','0_,'),('CurrencyGroup','[$$-409]#,##0.00'),('ConditionScaled','[>=1000000]0.0,,"M";#,##0'),('DateStyle','yyyy,mm,dd'),('ConsecutiveMiddle','#,##0,,.00'),('QuotedGap','0"x",'),('SpacedGap','0 ,'),('GroupedDate','0000,00,00'),('PunctGrouping','0,00'),('CommaBeforeDigit','0,0'),('TrailingGroupAfterDecimal','#,##0.00,'),('BracketLiteral','[Red]#,##0'),('TextFourth','0;0;0;@","'),('QuotedThenMore','0,"K,"'),('Unknown','0,\\x'),('Scientific','0.0E+00'),('ExponentialComma','0.0E+00,'),('ScaleWithSpace','0, "k"'),('DigitsSeparatedSpace','0, 0'),('TrailingTextComma','0 "usd",')]
for r,(name,style) in enumerate(fmtcases):
 s.write(r,0,name);s.write_number(r,1,12200000,w.add_format({'num_format':style}));s.write_string(r,2,style)
s.set_landscape();s.fit_to_pages(1,1)
w.close()
