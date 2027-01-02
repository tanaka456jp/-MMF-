"""Independent rational/96-bit envelope model; not executed .NET decimal or CLR."""
from fractions import Fraction as F
from itertools import product
from pathlib import Path
from pygments import lex
from pygments.lexers.dotnet import CSharpLexer
from pygments.token import Punctuation
import json

MAX = 2**96-1
TINY = F(1,10**28)


def representable(x):
    return any((v := abs(x)*10**scale).denominator==1 and v.numerator<=MAX
               for scale in range(29))


def approximate_decimal(x):
    """A mathematical nearest representable model, not a claim of CLR tie semantics."""
    neg = x<0
    x=abs(x)
    for scale in range(28,-1,-1):
        scaled=x*10**scale
        a,b=divmod(scaled.numerator,scaled.denominator)
        if b*2>scaled.denominator or (b*2==scaled.denominator and a%2):
            a+=1
        if a<=MAX:
            return F(-a if neg else a,10**scale)
    raise OverflowError


def units(x):
    value=x*10**28
    assert value.denominator==1
    return value.numerator


def retained_add(before,movement,after):
    if after<=before:return False
    total=units(before)+units(movement)
    coeff=total
    for _ in range(29):
        if coeff<=MAX:return units(after)==total
        if coeff%10:return True
        coeff//=10
    return True


def purchase_guard(before,movement,after,proportional=False):
    if proportional:return retained_add(before,movement,after)
    return before+movement==after


counts={
    "explicit_exact":0,"explicit_unrepresentable_held":0,"positive_completely_lost":0,
    "range_overflow":0,"derived_addition_retained":0,"derived_addition_lost_held":0,
    "normal_partial_sales_maintained":0,"tiny_partial_basis_held":0,
    "quantity_aggregation_false_match_held":0,"quantity_aggregation_exact":0,
}
base_values=[F(x) for x in (0,1,10,1000,10**12,10**20,10**27,MAX-1,MAX)]
base_values += [TINY,2*TINY,F(10001,100),F(7,100000)]
movements=[TINY,2*TINY,TINY*10,TINY*1000,F(1,10**14), F(1,100),F(1),F(1000),F(10**12)]
for old,move in product(base_values,movements):
    assert representable(old) and representable(move)
    exact=old+move
    try: new=approximate_decimal(exact)
    except OverflowError:
        counts["range_overflow"]+=1;continue
    assert purchase_guard(old,move,new)==representable(exact)
    if representable(exact):counts["explicit_exact"]+=1
    else:counts["explicit_unrepresentable_held"]+=1
    if new==old:
        counts["positive_completely_lost"]+=1
        assert not purchase_guard(old,move,new,True)
    else:
        assert purchase_guard(old,move,new,True)
        counts["derived_addition_retained"]+=1

# Independent exact sum comparison catches physically distinct accounts and
# prior trade projection that match under a rounded Decimal aggregation.
for large,small in product((F(10),F(1000),F(10**12),F(10**27)),movements):
    total=approximate_decimal(large+small)
    if total==large and small:
        assert units(total)!=units(large)+units(small)
        counts["quantity_aggregation_false_match_held"]+=1
    elif total==large+small:
        counts["quantity_aggregation_exact"]+=1

# Normal recurring fractional allocation and re-purchase. Preserve the
# established fractional arithmetic; do not impose a rederived rational tax rule.
for qty,cost in product(range(2,32),(F(1),F(10),F(1000),F(100000),F(103,25))):
    for sold in range(1,qty):
        allocation=approximate_decimal(approximate_decimal(cost*sold)/qty)
        remaining=approximate_decimal(cost-allocation)
        assert allocation>0 and remaining>0 and remaining<cost
        counts["normal_partial_sales_maintained"]+=1
        for move in (F(1,100),F(1),F(1000),TINY):
            new=approximate_decimal(remaining+move)
            independently_safe=(new>remaining and
                (not representable(remaining+move) or new==remaining+move))
            assert retained_add(remaining,move,new)==independently_safe
            if independently_safe:counts["derived_addition_retained"]+=1
            else:counts["derived_addition_lost_held"]+=1

# Tiny original costs are real positive input. Do not approve a partial sale
# whose moving allocation rounds to zero or consumes the entire remaining basis.
for qty,cost in product(range(2,33),(TINY,2*TINY,3*TINY,10*TINY)):
    for sold in range(1,qty):
        allocation=approximate_decimal(approximate_decimal(cost*sold)/qty)
        retained=approximate_decimal(cost-allocation)
        if allocation<=0 or retained<=0 or retained>=cost:
            counts["tiny_partial_basis_held"]+=1

src=Path("desktop/Mmf.Core/ReferenceCalculation.cs").read_text()
fixture=Path("desktop/Mmf.Tests/ExactOrdinaryReferenceFixture.cs").read_text()
for code in (src,fixture):
    stack=[]
    for token,chunk in lex(code,CSharpLexer()):
        if token in Punctuation:
            for c in chunk:
                if c in "([{":stack.append(c)
                elif c in ")]}":assert stack and stack.pop()=="([{"[")]}".index(c)]
    assert not stack
for required in (
    "SpecialCalculation.ExactMovement(before.Quantity,t.Quantity,row.Quantity,incoming)",
    "Units(total)==SumUnits(group.Select(req=>openings[req.Key].Quantity))",
    "Units(reference.BeforeFirstTrade)+SumUnits(prior)",
    "SumUnits(group.Select(a=>a.Quantity))!=Units(reference)+SumUnits(movements)",
    "calculated.Sum(b=>b.SaleCost??0),calculated.Sum(b=>b.Gain??0)",
    "before.ForeignCost*t.Quantity/before.Quantity",
    "row.ForeignCost<before.ForeignCost&&row.YenCost<before.YenCost",
    "proportional?RetainedAddition(old,movement,after)",
):
    assert required in src,required
assert all(v>0 for v in counts.values())
print(json.dumps({"counts":counts,"total_counted_assertion_cases":sum(counts.values()),
                  "lexical_and_source_bindings":"PASS","CLR":"NOT_RUN","Windows":"NOT_RUN"},indent=2))
