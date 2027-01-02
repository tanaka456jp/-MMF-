"""Independent selected Unicode-locator identity subset; not a .NET runtime."""
import unicodedata as ud
from itertools import product
from pathlib import Path
from collections import Counter
import json
def raw_clean(s):
    return bool(s and s.strip()==s and not s.isspace())
def clean(s):
    return raw_clean(s) and len(s.encode('utf-16-le','surrogatepass'))//2<=500 and not any(ud.category(c)=='Cc' for c in s) and not any(0xD800<=ord(c)<=0xDFFF for c in s)
def visible(s):
    return any(ud.category(c)[0] in 'LN' for c in s) and all(ud.category(c) not in ('Cf','Zl','Zp') and ord(c) not in (0x034f,0x115f,0x1160,0x17b4,0x17b5,0x180f,0x2800,0x3164,0xffa0) and not (0x180b<=ord(c)<=0x180d or 0xfe00<=ord(c)<=0xfe0f or 0xe0100<=ord(c)<=0xe01ef) for c in s)
def key(s):
    if not clean(s):return None
    v=ud.normalize('NFKC',s).strip().upper()
    if not visible(s) or not visible(v):return None
    return ' '.join(v.split())
def old(leg,b,c):
    return raw_clean(b) and raw_clean(c) and len(set((leg,b,c)))==3
def new(leg,b,c):
    a=tuple(key(x) for x in (leg,b,c))
    return all(x is not None for x in a) and len(set(a))==3
pairs=[
 ('Document A.pdf / p.1 / Field A','document a.pdf / P.1 / field a'),
 ('資料Ａ / p.１ / 欄１','資料A / p.1 / 欄1'),
 ('資料 A / p.1 / 欄１','資料\u3000A / p.1 / 欄1'),
 ('証拠 A.pdf / p.1','証拠\u00a0A.pdf / p.1'),
 ('証拠 A.pdf / p.1','証拠  A.pdf   / p.1'),
 ('取引ｶﾅ / 資料Ａ','取引カナ / 資料A'),
 ('資料Ⅰ / 欄一','資料I / 欄一'),
 ('証拠 Cafe\u0301 / 頁二','証拠 Café / 頁二'),
 ('資料（A） / 頁一','資料(A) / 頁一'),
 ('ＡＢＣ／ｐ．１','ABC/p.1'),
 ('資料⑪ / Page 2','資料11 / page 2'),
 ('資料Ａ：頁１','資料A:頁1'),
]
out=[]
for idx,(x,y) in enumerate(pairs):
 for role in (0,1,2):
  s=['独立 leg / row 103','独立 basis / page 4','独立 counterparty / page 8']
  i,j=((0,1),(0,2),(1,2))[role]
  if i==0:
   s[i]='全銘柄統合表 / '+x+' / p.1 / row 10'
   s[j]='全銘柄統合表 / '+y+' / p.1 / ROW 10'
  else:s[i]=x;s[j]=y
  assert old(*s) and not new(*s)
  out.append(dict(family='alias',idx=idx,role=role,old=old(*s),new=new(*s)))
for idx,bad in enumerate(['資料\u200bA','資料\u2060A','資料\u200cA','資料\ufeffA','資料\u034fA','資料\u2800A','資料\ufe0fA','資料\u115fA','資料\u2028A','資料\u2029A','資料\tA','資料\nA','資料\x01A','---/..','A'*501,'資料\ud800A']):
 for role in (0,1,2):
  s=['独立 leg / row 103','独立 basis / page 4','独立 counterparty / page 8'];s[role]=('全銘柄統合表 / '+bad+' / p.1 / row 10') if role==0 else bad
  # The generated leg includes a nonempty row locator, so a punctuation-only
  # source filename does not imply a punctuation-only complete locator.
  family='invalid'
  if role==0 and bad=='---/..':
   assert old(*s) and new(*s);family='source subfield punctuation: noncertified'
  else:assert old(*s) and not new(*s)
  out.append(dict(family=family,idx=idx,role=role,old=old(*s),new=new(*s)))
for cur,ordered in product(('JPY','USD','AUD'),(False,True)):
 s=['全銘柄統合表 / 原本.pdf / p.1 / row 10','原本.pdf / p.2 / 資料欄','原本.pdf / p.2 / 相手資料欄']
 if ordered:s[1],s[2]=s[2],s[1]
 assert old(*s) and new(*s)
 out.append(dict(family='valid same-doc distinct positions',cur=cur,old=True,new=True))
for case in [('doc.pdf/p.1','doc.pdf / p.1'),('doc.pdf / p.01','doc.pdf / p.1'),('dir/a.pdf','../dir/a.pdf')]:
 s=['独立 source / row 1',*case]
 assert old(*s) and new(*s)
 out.append(dict(family='outside canonical identity: not authenticity',old=True,new=True))
print(Counter((x['family'],x['old'],x['new']) for x in out))
Path(__file__).with_suffix('.json').write_text(json.dumps(out,indent=2,ensure_ascii=True)+'\n')
