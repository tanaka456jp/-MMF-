"""Review-only geometry probe; not a full report acceptance gate.
Manifest: list of {marker, yen, foreign} exact single-span strings.
Use unique synthetic values; ambiguous matches fail closed.
"""
import json
import sys
import pymupdf

def inspect(doc, events):
    if not events:
        raise ValueError("Empty event manifest")
    spans = [(i, s) for i, p in enumerate(doc)
             for b in p.get_text("dict")["blocks"] if b["type"] == 0
             for line in b["lines"] for s in line["spans"]]
    def locate(token):
        hits = [(i, s) for i, s in spans if s["text"].strip() == token]
        if len(hits) != 1:
            raise ValueError("Missing or ambiguous exact span: " + token)
        return hits[0]
    errors = []
    seen = set()
    for event in events:
        marker = event["marker"]
        if marker in seen:
            raise ValueError("Duplicate event marker")
        seen.add(marker)
        try:
            a, y, f = (locate(event[k]) for k in ("marker", "yen", "foreign"))
            if len({a[0], y[0], f[0]}) != 1:
                errors.append(marker + ": different pages")
                continue
            if max(s[1]["origin"][1] for s in (a,y,f)) - min(s[1]["origin"][1] for s in (a,y,f)) > 2:
                errors.append(marker + ": different baselines")
            if y[1]["size"] <= f[1]["size"]:
                errors.append(marker + ": yen not larger")
            rects = [pymupdf.Rect(s[1]["bbox"]) for s in (a,y,f)]
            if any(not doc[a[0]].rect.contains(rect) for rect in rects):
                errors.append(marker + ": outside page")
            if any((rects[i] & rects[j]).get_area() > 0 for i in range(3) for j in range(i)):
                errors.append(marker + ": overlapping spans")
        except ValueError as exc:
            errors.append(marker + ": " + str(exc))
    return errors

if __name__ == "__main__":
    with open(sys.argv[2], encoding="utf-8") as stream:
        events = json.load(stream)
    with pymupdf.open(sys.argv[1]) as doc:
        errors = inspect(doc, events)
    print(json.dumps({"errors": errors, "probe_only": True}, ensure_ascii=False))
    sys.exit(bool(errors))
