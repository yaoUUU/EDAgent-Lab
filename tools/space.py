"""Static XLSX usability stage. Policy and samples belong to the caller."""
import argparse
import copy
import json
import math
import re
import sys
from pathlib import Path
from xml.sax.saxutils import escape
from zipfile import ZipFile
from openpyxl.utils import get_column_letter, range_boundaries
if __package__:
    from . import forms
else:
    import forms


def number(v):
    if type(v) not in (float, int) or not math.isfinite(v) or v < 0:
        raise ValueError(f"Invalid non-negative number: {v}")
    return v


def region(sheet, ref):
    i, j, x, y = range_boundaries(ref)
    if not i or not j or i > sheet["cols"] or j > sheet["rows"] or ref != f"{get_column_letter(i)}{j}":
        raise ValueError(f"Expected in-sheet coordinate: {ref}")
    for merge in sheet["merges"]:
        a, b, r, t = range_boundaries(merge)
        if a <= i <= r and b <= j <= t:
            if (a, b) != (i, j):
                raise ValueError(f"Not a merge anchor: {ref}")
            return a, b, r, t
    return i, j, x, y


def locate(sheet, field):
    if "ref" in field and "right_of" not in field:
        return field["ref"]
    if "ref" in field or not field.get("right_of"):
        raise ValueError("Use ref or right_of")
    hits = [r for r, v in sheet["values"].items() if forms.norm(v) == forms.norm(field["right_of"])]
    if len(hits) != 1:
        raise ValueError(f"Label missing or ambiguous: {field['right_of']}")
    _, row, end, _ = region(sheet, hits[0])
    return f"{get_column_letter(end + 1)}{row}"


def plan_sheet(sheet, policy):
    """Allocate incremental height by priority within explicit page budgets."""
    step = number(policy["step"])
    tol = number(policy["tolerance"])
    if not .05 <= step <= 409 or round(step, 2) != step or not policy["fields"]:
        raise ValueError("Invalid step or empty fields")
    h = {i: number(sheet["heights"].get(str(i))) for i in range(1, sheet["rows"] + 1)}
    heights = h.copy()
    samples, fields, wishes = {}, [], {}
    for f in policy["fields"]:
        ref = locate(sheet, f)
        _, start, _, end = region(sheet, ref)
        if ref in samples or not f.get("role") or f.get("existing", "") != sheet["values"].get(ref, ""):
            raise ValueError(f"Duplicate, missing role or unexpected content at {ref}")
        v = f["sample"]
        if not isinstance(v, str) or not v.strip() or len(v) > 32767 or re.search(r"[\x00-\x08\x0b-\x1f\r-\x1f]", v):
            raise ValueError(f"Invalid sample at {ref}")
        samples[ref] = v
        goal = number(f["target"])
        priority = number(f["priority"])
        old = sum(h[r] for r in range(start, end + 1))
        fields.append(dict(ref=ref, role=f["role"], start=start, end=end, old=old, target=goal))
        if start == end and goal > old + tol:
            wishes.setdefault(start, []).append((priority, goal))
    cuts = [0, *sheet["breaks"], sheet["rows"]]
    if sorted(set(cuts)) != cuts or len(policy["budgets"]) != len(cuts) - 1:
        raise ValueError("Supply one growth budget per manual print segment")
    for lo, hi, budget in zip(cuts, cuts[1:], policy["budgets"]):
        room = number(budget)
        rows = [r for r in wishes if lo < r <= hi]
        for level in sorted({p for r in rows for p, _ in wishes[r]}):
            while room >= step:
                eligible = [r for r in rows if heights[r] + step <= 409 and any(
                    p <= level and heights[r] + tol / 2 < goal for p, goal in wishes[r])]
                if not eligible:
                    break
                r = min(eligible, key=heights.get)
                heights[r] = round(heights[r] + step, 2)
                room -= step
    for f in fields:
        f["new"] = round(sum(heights[r] for r in range(f["start"], f["end"] + 1)), 2)
        f["review"] = f["new"] + tol < f["target"]
    return dict(name=sheet["name"], samples=samples, fields=fields,
                changes={str(i): v for i, v in heights.items() if v != h[i]})


def patch(xml, plan, apply, trial):
    """Change only row heights or explicit sample values in supported worksheet XML."""
    text = xml.decode("utf8")
    if apply:
        for row, height in plan["changes"].items():
            text, count = re.subn(fr'(<row r="{row}" [^>]*?ht=")[^"]+', lambda m: m[1] + str(height), text)
            if count != 1:
                raise ValueError(f"Unsupported row encoding at {row}")
    if trial:
        for ref, value in plan["samples"].items():
            pat = (fr'<c r="{ref}" s="(\d+)"(?: t="(?:s|n|inlineStr)")?'
                   r'(?:\s*/>|></c>|><v>\d+</v></c>|><is>(?:(?!</is>).)*</is></c>)')
            text, count = re.subn(pat, lambda m: f'<c r="{ref}" s="{m[1]}" t="inlineStr"><is><t xml:space="preserve">{escape(value)}</t></is></c>', text, flags=re.DOTALL)
            if count != 1:
                raise ValueError(f"Unsupported cell encoding at {ref}")
    return text.encode("utf8")


def run(source, config, out=None):
    book = forms.inspect_book(source)
    sheets = book["sheets"]
    if book["sha256"] != config["sha256"] or [s["name"] for s in sheets] != list(config["sheets"]):
        raise ValueError("Workbook fingerprint or sheet order changed")
    plans = [plan_sheet(s, config["sheets"][s["name"]]) for s in sheets]
    result = dict(sha256=book["sha256"], sheets=plans)
    if out is None:
        return result
    out.mkdir(parents=True, exist_ok=False)
    with ZipFile(source) as src:
        if any(f.endswith("vbaProject.bin") or f.startswith("_xmlsignatures/") for f in src.namelist()):
            raise ValueError("Static unsigned XLSX only")
        for name, apply, trial in [("optimized", True, False), ("before", False, True), ("filled", True, True)]:
            dest = out / (name + ".xlsx")
            expected = copy.deepcopy(sheets)
            parts = {}
            for i, (s, p) in enumerate(zip(expected, plans), 1):
                path = f"xl/worksheets/sheet{i}.xml"
                parts[path] = patch(src.read(path), p, apply, trial)
                if apply:
                    s["heights"].update(p["changes"])
                if trial:
                    s["values"].update(p["samples"])
                    s["blank_rows"] = [r for r in s["blank_rows"] if not any(f["start"] == r for f in p["fields"])]
            with ZipFile(dest, "x") as dst:
                for info in src.infolist():
                    part = info.filename
                    dst.writestr(copy.copy(info), parts[part] if part in parts else src.read(part))
            if forms.inspect_book(dest)["sheets"] != expected:
                raise ValueError(f"Readback mismatch in {dest}")
    (out / "plan.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf8")
    return result


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("source", type=Path)
    cli.add_argument("policy", type=Path)
    cli.add_argument("--out", type=Path)
    args = cli.parse_args()
    try:
        print(json.dumps(run(args.source, json.loads(args.policy.read_text(encoding="utf-8-sig")), args.out), ensure_ascii=False))
    except Exception as exc:
        print(json.dumps({"error": str(exc)}, ensure_ascii=False), file=sys.stderr)
        sys.exit(2)



