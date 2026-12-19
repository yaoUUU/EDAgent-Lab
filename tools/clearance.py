"""Locate simulated text in Excel PDF frames. A warning is not a business verdict."""
import argparse
import json
import sys
from collections import Counter
from pathlib import Path
import pdfplumber
if __package__:
    from . import space
else:
    import space


def measure(workbook, pdf, plan, grids, margin):
    space.number(margin)
    sheets = space.forms.inspect_book(workbook)["sheets"]
    if [s["name"] for s in sheets] != [s["name"] for s in plan["sheets"]]:
        raise ValueError("Unexpected sheet sequence")
    findings = []
    index = 0
    with pdfplumber.open(pdf) as doc:
        for s, p in zip(sheets, plan["sheets"]):
            grid = grids[s["name"]]
            xs = grid["X"]
            first, last = grid["frame"]
            if (len(xs) != s["cols"] + 1 or not 0 <= first < last <= s["rows"]
                    or any(a >= b for a, b in zip(xs, xs[1:]))):
                raise ValueError("Invalid grid")
            cuts = [0, *s["breaks"], s["rows"]]
            remaining = set(p["samples"])
            for start, end in zip(cuts, cuts[1:]):
                page = doc.pages[index]
                index += 1
                rects = page.rects
                if not rects:
                    raise ValueError("No Excel frame strokes")
                left = min(r["x0"] for r in rects) + .9
                right = max(r["x1"] for r in rects) - .9
                top = min(r["top"] for r in rects) + .9
                bottom = max(r["bottom"] for r in rects) - .9
                low, high = max(first, start), min(last, end)
                ys = {low: 0}
                for j in range(low + 1, high + 1):
                    ys[j] = ys[j - 1] + s["heights"][str(j)]
                chars = [a for a in page.chars if a["text"].strip()]
                for ref, value in p["samples"].items():
                    i, j, r, q = space.region(s, ref)
                    if not start < j <= end:
                        continue
                    if j <= low or q > high or s["values"].get(ref) != value:
                        raise ValueError(f"Sample outside frame, split or missing: {ref}")
                    remaining.remove(ref)
                    l, x = [left + (xs[col] - xs[0]) * (right - left) / (xs[-1] - xs[0]) for col in (i - 1, r)]
                    strokes = [(a["top"] + a["bottom"]) / 2 for a in rects
                               if a["height"] < 3 and a["x0"] < (l + x) / 2 < a["x1"]]

                    def edge(row):
                        y = top + ys[row] * (bottom - top) / ys[high]
                        return min((v for v in strokes if abs(v - y) < 2.5),
                                   key=lambda v: abs(v - y), default=y)

                    u, v = edge(j - 1), edge(q)
                    inside = [a for a in chars if l <= (a["x0"] + a["x1"]) / 2 < x
                              and u <= (a["top"] + a["bottom"]) / 2 < v]
                    match = Counter("".join(a["text"] for a in inside)) == Counter(space.forms.norm(value))
                    gap = min((min(a["top"] - u, v - a["bottom"], a["x0"] - l, x - a["x1"])
                               for a in inside), default=None)
                    overlap = any(min(a["bottom"], b["bottom"]) - max(a["top"], b["top"]) > 2
                                  and min(a["x1"], b["x1"]) - max(a["x0"], b["x0"]) > 1.5
                                  for n, a in enumerate(inside) for b in inside[n+1:])
                    findings.append(dict(sheet=s["name"], page=index, ref=ref, text_match=match,
                                         gap=round(gap, 1) if gap is not None else None, overlap=overlap,
                                         review=not match or overlap or gap is None or gap < margin))
            if remaining:
                raise ValueError("Unmeasured samples")
        if index != len(doc.pages) or not findings:
            raise ValueError("Unexpected page count or no samples")
    return findings


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    for name in ("workbook", "pdf", "plan", "grids"):
        parser.add_argument(name, type=Path)
    parser.add_argument("--margin", type=float, required=True)
    args = parser.parse_args()
    try:
        plan, grids = [json.loads(p.read_text(encoding="utf-8-sig")) for p in (args.plan, args.grids)]
        rows = measure(args.workbook, args.pdf, plan, grids, args.margin)
        print(json.dumps(rows, ensure_ascii=False))
        sys.exit(int(any(row["review"] for row in rows)))
    except Exception as exc:
        print(json.dumps({"error": str(exc)}, ensure_ascii=False), file=sys.stderr)
        sys.exit(2)

