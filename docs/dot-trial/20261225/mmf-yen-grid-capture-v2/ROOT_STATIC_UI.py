"""Exact source boundary checks, not C#/WPF execution."""
from pathlib import Path
import re,json
base=Path(__file__).parent
def get(kind,f):return (base/kind/"desktop/Mmf.App"/f).read_text()
old,new=(get(k,"Program.cs") for k in ("old","new"))
# Only four production calls opt into yen style. Match by full existing field sets.
pat=r'\("([^"]+)","([^"]+)"\)'
sections=("InternalResults","ExternalResults","CarryConfirmation","ReferenceResults")
bounds={"InternalResults":"SpecialBasisScreen","ExternalResults":"NativeOrdinary",
        "CarryConfirmation":"", "ReferenceResults":"Results"}
count=0
for name in sections:
    start=f"    void {name}("
    def pick(s):
        a=s.index(start)
        a=s.index("YenPriorityGrid(" if s is new else "Grid(",a)
        # existing first grid call extends to the terminating semicolon
        z=s.index(";",a)
        return re.findall(pat,s[a:z])
    x,y=pick(old),pick(new)
    assert sorted(x)==sorted(y),(name,x,y)
    props=[p for _,p in y]
    assert props.index("Currency")<=2
    assert props.index("YenCost")<props.index("ForeignCost")
    if name!="CarryConfirmation":
        unit="UnitCost" if name=="ReferenceResults" else "PerQuantityUnitText"
        assert props.index("YenCost")<props.index(unit)<props.index("ForeignCost")
    count+=len(props)
assert new.count("YenPriorityGrid(")==5 # 4 production call sites + factory; smoke method group is not invocation
old_l,new_l=(get(k,"DetailGridLayout.cs") for k in ("old","new"))
assert old_l[:old_l.index("    internal static void Configure(")]==new_l[:new_l.index("    internal static void Configure(")]
assert 'ConverterParameter=spec.GroupValue' in new_l
assert 'MinWidth=minimum,Width=new DataGridLength(Math.Max(spec.Preferred,minimum))' in new_l
assert 'Math.Min(size,Math.Max(12d,size-2d))' in new_l
assert 'CanUserSort=path is not ("PerQuantityUnitText" or "GeneralUnitText" or "SpecificUnitText")' in new_l
print(json.dumps({"actualSourceGrids":len(sections),"preservedColumnBindings":count,"formatPolicyAndWidthsUnchanged":True,
                  "CSharp":"NOT_RUN","Windows":"NOT_RUN","WPF":"NOT_RUN","physical150pct":"NOT_RUN"}))
