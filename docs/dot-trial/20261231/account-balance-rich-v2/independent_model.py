"""Independent synthetic height model of existing production guard (not a runtime measure).
The FX pair's row evidence and ordering are part of the comparison, not discarded.
"""
import math,itertools
from collections import Counter
WIDTHS=[22,23,27,24]
WARNING='検証用・申告不可'
HEADING='外部入出庫・取引明細'
MODE='外部入出庫を含む丸め前参考計算 / 円単価は表示精度内の近似を含む'
SCOPE='取引後の口座別参考単価：1数量単位あたりの円額（商品別丸め前・申告不可）'
HEADERS=['日付/口座/数量','金額(円・外貨)','残高・参考損益','為替・確認根拠']
def h(text,width,font=11,minh=76):
 cap=max(4,int(width*.72*10/font)); lines=0
 for line in text.replace('\r\n','\n').replace('\r','\n').split('\n'):
  size=sum(1 if ord(ch)<=127 else 2 for ch in line)
  lines+=max(1,math.ceil(size/cap))
 return max(minh,lines*(font+5)+10)
def budget(customer='SYN-EXT-PAGES',security='Synthetic fund [X]',currency='USD'):
 return 700-(h(WARNING+' | '+HEADING,sum(WIDTHS),15,30)+h('顧客：'+customer+' / 2025-01-01 ～ 2025-12-31',sum(WIDTHS),11,34)+h(security+' / '+currency,sum(WIDTHS),11,40)+h(MODE+' / '+SCOPE,sum(WIDTHS),11,40)+max(h(x,w,11,25) for x,w in zip(HEADERS,WIDTHS))+28)
def fmt(q):return f'{q:,}'
def original_balance(b):
 return '一般 '+fmt(b)+' / '+fmt(b*100)+'\n外貨簿価 '+fmt(b)+'\n一般円単価 100\n特定 0 / 0\n外貨簿価 0\n特定円単価 —\n売却取得費 —\n損益 —'
def rows(count,balance_formula=original_balance,source_fn=lambda i:'S'):
 balance=20
 for i in range(count):
  q=40 if i==0 else 1+i%3
  balance+=q
  line='取引一覧（統合） / '+source_fn(i)+' / p.1 / row '+str(100+i)
  evidence='引継簿価・為替再換算なし\n'+line+'\n取得費：B\n相手側：C' if i==0 else line+'\nTTS —\n原本円貨額'
  v=['2025-07-01\n'+('外部入庫' if i==0 else '買付')+' / 一般口座\n数量 '+fmt(q)+'\n行 '+str(100+i),'('+fmt(q)+')\n'+fmt(q*100),balance_formula(balance),evidence]
  yield v
def pack(rs,count,*,currency='USD',maxpages=500):
 # Group identities, not just final page count.
 used=0; page=[]; groups=[]; b=budget(currency=currency); maxrow=0
 short_rescue=(currency!='JPY' and 500<=count<=998)
 for i,v in enumerate(rs):
  height=max(h(s,w) for s,w in zip(v,WIDTHS))
  cap=4 if currency=='JPY' else 2 if short_rescue and height<=170 and used<=170 else 1
  if height>b:return 'ROW_HOLD', None
  if len(page)>=cap or used+height>b:
   groups.append(page);page=[];used=0
  page.append(i);used+=height;maxrow=max(height,maxrow)
 if page:groups.append(page)
 assert list(itertools.chain.from_iterable(groups))==list(range(count))
 if 1+len(groups)>maxpages:return 'BOOK_HOLD',groups
 return 1+len(groups),groups
if __name__=='__main__':
 for c in (499,500,501,998,999):
  print(c,pack(rows(c),c)[0])
 for c in (500,998):print(c,'lng',pack(rows(c,source_fn=lambda i:'根'*96 if i==1 else 'S'),c)[0])
 print('all long',pack(rows(500,source_fn=lambda i:'根'*96),500)[0])
 print('budget',budget())
