"""Review-only probe for untransformed synthetic FixedPage glyphs.
Run existing package verification separately. Transforms/clips require HOLD.
"""
import math
import xml.etree.ElementTree as ET

def inspect(pages, events):
    if not events:
        raise ValueError("Empty manifest")
    runs=[]
    def walk(el, page, unsupported=False):
        unsupported = unsupported or any(
            k.rsplit("}",1)[-1] in ("RenderTransform","Clip","OpacityMask","Opacity")
            for k in el.attrib) or any(
            c.tag.rsplit("}",1)[-1].endswith((".RenderTransform",".Clip",".OpacityMask"))
            for c in el)
        if el.tag.rsplit("}",1)[-1]=="Glyphs":
            runs.append((page,el.attrib,unsupported))
        for c in el:
            walk(c,page,unsupported)
    for i, root in enumerate(pages):
        walk(root,i)
    errors=[]
    seen=set()
    def locate(token):
        hits=[(i,a,u) for i,a,u in runs if a.get("UnicodeString","").strip()==token]
        if len(hits)!=1:
            raise ValueError("Missing or ambiguous glyph: "+token)
        i,a,u=hits[0]
        if u or a.get("IsSideways","false").lower()!="false" or a.get("BidiLevel","0")!="0":
            raise ValueError("Unsupported glyph geometry: "+token)
        x,y,size=(float(a[k]) for k in ("OriginX","OriginY","FontRenderingEmSize"))
        if not all(math.isfinite(v) for v in (x,y,size)) or size<=0:
            raise ValueError("Invalid glyph geometry")
        return i,x,y,size
    for e in events:
        marker=e["marker"]
        if marker in seen:
            raise ValueError("Duplicate marker")
        seen.add(marker)
        try:
            a,y,f=(locate(e[k]) for k in ("marker","yen","foreign"))
            if len({a[0],y[0],f[0]})!=1:
                errors.append(marker+": different pages")
                continue
            if max(v[2] for v in (a,y,f))-min(v[2] for v in (a,y,f))>2.67:
                errors.append(marker+": different baselines")
            if y[3]<=f[3]:
                errors.append(marker+": yen not larger")
            if len({v[1] for v in (a,y,f)})!=3:
                errors.append(marker+": identical horizontal origins")
        except (ValueError,KeyError) as exc:
            errors.append(marker+": "+str(exc))
    return errors
