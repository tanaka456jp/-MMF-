"""Synthetic metamorphic check of new selected-row admission, not a C# execution."""
from itertools import product
from collections import Counter
stats=Counter()
for ra,rb,rc,src,page in product((-1,0,1,5,19),(-1,0,1,5,19),(-1,0,1,5,19),('','  ','s1','s2'),('',' \t','1','9')):
 rows=[('A',ra,src,page),('A',rb,'other','1'),('B',rc,'s3','1')]
 a=[x for x in rows if x[0]=='A']; nums={x[1] for x in a}
 candidate=not(any(t[1]<=0 or not t[2].strip() or not t[3].strip() for t in a) or len(nums)!=len(a) or any(t[0]!='A' and t[1] in nums for t in rows))
 oracle=ra>0 and rb>0 and ra!=rb and rc not in (ra,rb) and bool(src.strip()) and bool(page.strip())
 assert candidate==oracle
 stats['accept' if candidate else 'hold']+=1
 stats['unrelated_nonpositive_row_retained']+=int(candidate and rc<=0)
print(dict(stats))
