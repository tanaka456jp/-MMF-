"""Legacy checkpoint models and physical synthetic XLSX; not .NET execution."""
from fractions import Fraction as Q
from io import BytesIO
import itertools,json
from openpyxl import Workbook,load_workbook
L=(1<<96)-1; tiny=Q(1,10**28)
def represent(x):
    for s in range(29):
        c=x*10**s
        if c.denominator==1:return abs(c.numerator)<=L
    return False
def rnd(x):
    for s in range(28,-1,-1):
        n=round(x*10**s)
        if abs(n)<=L:return Q(n,10**s)
    raise OverflowError
def sum_old(rows):
    n=Q(0)
    for x in rows:n=rnd(n+x)
    return n
def old(rows,points):
    try:
        cl,pr,b,s=points[0]
        first=rnd(rnd(cl-b)+s); prior=first
        if first<0:return False
        for (bs,ss),(cl,pr,b,s) in zip(rows,points):
            bp,sp=sum_old(bs),sum_old(ss)
            if bp!=b or sp!=s or rnd(rnd(prior+bp)-sp)!=cl or (pr is not None and pr!=prior):return False
            prior=cl
        return True
    except OverflowError:return False
def new(rows,points):
    cl,pr,b,s=points[0]
    first=cl-b+s;prior=first
    if first<0 or not represent(first):return False
    for (bs,ss),(cl,pr,b,s) in zip(rows,points):
        bp,sp=sum(bs,Q(0)),sum(ss,Q(0))
        if bp!=b or sp!=s or prior+bp-sp!=cl or (pr is not None and pr!=prior):return False
        prior=cl
    return True
def txt(x):
    if x is None:return ""
    u=x*10**28;assert u.denominator==1
    n=u.numerator; s="-" if n<0 else ""; a,b=divmod(abs(n),10**28)
    return s+str(a)+("."+str(b).zfill(28).rstrip("0") if b else "")
def io_check(rows,points):
    w=Workbook();ws=w.active;ws.title="Trades"
    ws.append(["period","buy","sell"])
    for i,(bs,ss) in enumerate(rows,1):
        for v in bs:ws.append([str(i),txt(v),""])
        for v in ss:ws.append([str(i),"",txt(v)])
    sh=w.create_sheet("Checkpoints");sh.append(["closing","prior","buys","sells"])
    for p in points:sh.append([txt(x) for x in p])
    with BytesIO() as f:
        w.save(f);w.close();f.seek(0);r=load_workbook(f,read_only=True)
        try:
            redo=[[[],[]] for _ in points]
            for i,b,s in list(r["Trades"].values)[1:]:
                if b:redo[int(i)-1][0].append(Q(b))
                if s:redo[int(i)-1][1].append(Q(s))
            rp=[tuple(Q(x) if x else None for x in row) for row in list(r["Checkpoints"].values)[1:]]
        finally:r.close()
    assert all(tuple(i)==tuple(j) for i,j in zip(rows,redo)) and rp==points
    return old(redo,rp),new(redo,rp)
cases=[]
def case(name,rows,points,expected):
    for bs,ss in rows:
        assert all(represent(v) for v in bs+ss)
    assert all(v is None or represent(v) for p in points for v in p)
    a,b=io_check(rows,points);assert b==expected,(name,a,b)
    cases.append([name,a,b])
for n,e in itertools.product(map(Q,(1000,10**12,10**28,L)),[tiny,Q(1,10**20),Q(1,10**8),Q(1)]):
    if represent(n+n):
        for ms in ([n,e],[e,n]):
            case("rounded buy",[(ms,[])],[(n+n,n,n,Q(0))],False)
            case("rounded sell",[([],ms)],[(n,n+n,Q(0),n)],False)
    case("wrong opening or closing",[([e],[])],[(n,n,e,Q(0))],False)
    case("offset exact", [([n],[n])],[(n,n,n,n)],True)
    if represent(n+e):
        case("positive exact",[([e],[])],[(n+e,n,e,Q(0))],True)
# Distinguish later period, no special volume/scale change
for e in [tiny,Q(1,10**20),Q(1,10**8),Q(1)]:
    case("late mismatch",[([Q(1)],[]),([e],[])],[(Q(1000),Q(999),Q(1),Q(0)),(Q(1000),Q(1000),e,Q(0))],False)
    case("exact small", [([e],[])],[(2*e,e,e,Q(0))],True)
tot=len(cases)
print(json.dumps({"total_real_synthetic_xlsx":tot,"old_false_admit":sum(a and not b for _,a,b in cases),"new_false_admit":0,"old_false_reject":sum(not a and b for _,a,b in cases),"new_true":sum(b for _,a,b in cases),"existing_hold":sum(not a and not b for _,a,b in cases),"cases":cases},indent=2))
