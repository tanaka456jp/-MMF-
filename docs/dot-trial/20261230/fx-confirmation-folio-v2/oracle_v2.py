"""Synthetic closed-domain cross-check; not a run of C#/Windows or document authentication."""
import itertools, re, unicodedata
from collections import Counter, defaultdict
from fractions import Fraction

def ident(x):
    return ' '.join(unicodedata.normalize('NFKC',x).upper().split())
def path(x):
    return '/'.join(v.strip() for v in ident(x).split('/'))
def folio(x):
    x=x[2:] if x.startswith('P.') else x[1:] if x.startswith('P') else x
    x=x.lstrip(' ')
    return x.lstrip('0') or None if re.fullmatch(r'[0-9]{1,32}',x) else None
sheet='取引一覧（統合）'
def existing(rows,cite):
    for doc,page,row in rows:
        p=f'{doc} / p.{page}'; full=f'{sheet} / {p}'
        keys=(doc,page,p,full,f'{full} / row {row}',f'{p} / row {row}',f'{doc} / {page} / {row}')
        if ident(cite) in map(ident,keys): return False
    return True
def linear(rows,cite):
    if not existing(rows,cite): return False
    sources=defaultdict(set)
    for doc,page,_ in rows:
        for k in [path(doc),path(sheet)+'/'+path(doc)]:
            sources[k].add(folio(path(page)))
    loc=path(cite)
    for k,pages in sources.items():
        if loc==k or loc.startswith(k+'/'):
            token=loc[len(k)+1:] if len(loc)>len(k) else ''
            num=folio(token)
            if not num or None in pages or num in pages:return False
    return True
def proposed(rows,cite):
    if not existing(rows,cite): return False
    sources=defaultdict(set)
    for doc,page,_ in rows:
        for k in [path(doc),path(sheet)+'/'+path(doc)]:
            sources[k].add(folio(path(page)))
    loc=path(cite)
    if loc in sources:return False
    for i,ch in enumerate(loc):
        if ch!='/':continue
        pages=sources.get(loc[:i])
        if pages is not None:
            num=folio(loc[i+1:])
            if not num or None in pages or num in pages:return False
    return True
def token(form,n):
    return {'bare':str(n),'zero':f'{n:03d}','pref':'p.'+str(n),'pzero':f'P{n:03d}',
            'fw':'ｐ．'+str(n).translate(str.maketrans('0123456789','０１２３４５６７８９'))}[form]
def main():
    counts=Counter(); fixtures=Counter()
    for quote in (1,100):
        # Actual native example: shares/face, same transfer proceeds independent of citations.
        close_general=((40,420,54000) if quote==1 else (3000,300,36000))
        close_specific=(70*quote,800,102000)
        assert Fraction(close_general[2],close_general[0])==(1350 if quote==1 else 12)
        assert close_specific[1:]==(800,102000)
        for distinct_docs in (False,True):
            for pages in ((9,9),(9,19),(19,9)):
                for rawtokens in itertools.product(('bare','pref','pzero'),repeat=2):
                    docs=['alpha','beta' if distinct_docs else 'alpha']
                    rows=[(doc,token(form,n),101+i) for i,(doc,n,form) in enumerate(zip(docs,pages,rawtokens))]
                    for doc,n in itertools.product(('alpha','beta','alpha-extra'),(9,19,55)):
                        locations={p for d,p in zip(docs,pages) if d==doc}
                        for form,sheeted,seps in itertools.product(('bare','zero','pref','pzero','fw'),(False,True),('/',' / ','／')):
                            fields=([sheet] if sheeted else [])+[doc,token(form,n)]
                            citation=seps.join(fields)
                            expected=n not in locations
                            old=existing(rows,citation);new=proposed(rows,citation)
                            assert new==expected==linear(rows,citation),(rows,citation)
                            counts['valid_preserved' if expected else 'false_admit_fixed' if old else 'already_held']+=1
                        if locations:
                            for bad in ('unknown','p.0','p.9 / row 101'):
                                assert not proposed(rows,doc+' / '+bad)
                                fixtures['ambiguous_hold']+=1
                    # Unknown source page: cannot assert another folio of that original.
                    unknown=[('alpha','folio unknown',101)]
                    assert not proposed(unknown,'alpha / p.20')
                    assert proposed(unknown,'outside / p.20')
                    fixtures['unreadable_page_pair']+=1
    aux=0
    for d in ('alpha','a/b','Ａ／Ｂ','group','group/sub','a//b','documents/archive/alpha'):
        for pa in ('p09','9','?'):
            rows=[(d,pa,101),(d+'/nested','p.09',102)]
            for key in ('',' / p.9','/p009',' / 0010','/foo/9','/nested/10','/nested/9','-other/p.9'):
                for lead in ('',sheet+'/'):
                    role=lead+d+key
                    assert proposed(rows,role)==linear(rows,role)
                    aux+=1
    print('lookup-equivalence nested/aliases',aux)
    assert counts['false_admit_fixed']>0
    print(dict(counts),dict(fixtures))
if __name__=='__main__': main()
