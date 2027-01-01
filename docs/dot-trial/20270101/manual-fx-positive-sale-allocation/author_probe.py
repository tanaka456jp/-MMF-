"""Independent value-level 96-bit decimal/Fraction model; not a CLR run."""
from fractions import Fraction as F
from itertools import product
import json

MAX_COEFF = 2**96 - 1
LIMIT = F(10**12)
QUANTUM = F(1, 10**12)


def dec(value):
    """Nearest representable scale <=28, ties-to-even; model finite decimal value."""
    value = F(value)
    sign = -1 if value < 0 else 1
    value = abs(value)
    for scale in range(28, -1, -1):
        numerator = value.numerator * (10**scale)
        n, r = divmod(numerator, value.denominator)
        if 2*r > value.denominator or (2*r == value.denominator and n % 2):
            n += 1
        if n <= MAX_COEFF:
            return F(sign*n, 10**scale)
    raise OverflowError()


def sale_qty_cost(quantity, cost, sale):
    if sale == quantity:
        return cost
    return dec(dec(cost*sale)/quantity)


def old_sale(q, f, y, sale):
    fc, yc = sale_qty_cost(q, f, sale), sale_qty_cost(q, y, sale)
    return (dec(q-sale), dec(f-fc), dec(y-yc)), (fc, yc)


def guarded(q, f, y, sale, fc, yc):
    # Guard concerns only mathematical positive allocation lost to zero.
    return not ((q > 0 and sale > 0) and
                ((f > 0 and fc == 0) or (y > 0 and yc == 0)))


def source_amount(n):
    return 0 <= n <= LIMIT and (n/QUANTUM).denominator == 1


def holding(h):
    return all(source_amount(n) for n in h) and (
        (h[0] == 0 and h[1] == 0 and h[2] == 0) or
        (h[0] > 0 and h[1] > 0 and h[2] > 0))


def old_endpoint_eligible(q, f, y, sale, mid):
    # Model two periods: sale against general account then a documented
    # transfer of one unit/one basis each from independently recorded specific 2.
    start = (q, f, y)
    closing = tuple(dec(x+1) for x in mid)
    total0, total1, total2 = dec(q+2), dec(mid[0]+2), dec(closing[0]+1)
    return (all(holding(h) for h in (start, mid, closing, (F(2),)*3, (F(1),)*3))
            and total1-total0 == -sale and total1 == total2
            and all(a+1 == b for a, b in zip(mid, closing)))


def main():
    quantities = [F(x) for x in ("1", "3", "1000000", "1000000000",
                                "10000000000", "100000000000", "999999999999")]
    sales = [F(x) for x in ("0.000000000001", "0.000000000002", "0.000000000005",
                          "0.00000000001", "0.000000001", "0.000001", "1", "2")]
    costs = [F(x) for x in ("0.000000000001", "0.000000000002", "0.000000000005",
                          "0.00000000001", "0.000000001", "0.000001", "0.01",
                          "1", "3", "1000000", "100000000000")]
    all_cases = old_admitted = old_false = new_false = positives = other_hold = 0
    repeating = 0
    for q, f, y, sold in product(quantities,costs,costs,sales):
        if sold > q:
            continue
        all_cases += 1
        mid,(fc,yc) = old_sale(q,f,y,sold)
        math_f, math_y = f*sold/q, y*sold/q
        lost = (math_f>0 and fc==0) or (math_y>0 and yc==0)
        new = guarded(q,f,y,sold,fc,yc)
        assert new != lost
        if old_endpoint_eligible(q,f,y,sold,mid):
            old_admitted += 1
            if lost:
                old_false += 1
                new_false += new
            else:
                assert new
                positives += 1
                repeating += int(fc!=math_f or yc!=math_y)
        else:
            other_hold += 1
    tiny,large = F("0.000000000001"), F("100000000000")
    fixed=[]
    for q,f,y,sold in [(large,tiny,large,tiny),(large,large,tiny,tiny),
                       (large,tiny,tiny,tiny),(large,large,large,tiny),
                       (F(3),F(300),F(3000),F(1)),(F(2),F(3),F(4),F(2))]:
        mid,(fc,yc)=old_sale(q,f,y,sold)
        assert old_endpoint_eligible(q,f,y,sold,mid)
        fixed.append({"quantity":str(q),"sale":str(sold),"before":[str(f),str(y)],
                      "true":[str(f*sold/q),str(y*sold/q)],
                      "represented":[str(fc),str(yc)],"old_endpoint":True,
                      "new_eligible":guarded(q,f,y,sold,fc,yc)})
    first,(fc,yc)=old_sale(F(3),F(1),F(10),F(1))
    assert guarded(F(3),F(1),F(10),F(1),fc,yc)
    final,(fc2,yc2)=old_sale(*first,F(2))
    assert guarded(*first,F(2),fc2,yc2) and final==(0,0,0)
    assert fc!=F(1,3)
    assert old_false>0 and new_false==0 and positives>0
    print(json.dumps({"model_cases":all_cases,"old_endpoint_eligible":old_admitted,
        "old_false_zero_allocation":old_false,"new_false_zero_allocation":new_false,
        "normal_endpoint_retained":positives,"positive_rounded_ratio_retained":repeating,
        "other_existing_endpoint_holds":other_hold,"fixture_controls":fixed,
        "repeating_partial_then_full_closure":"PASS","CLR":"NOT_RUN"},indent=2))


if __name__=="__main__":
    main()
