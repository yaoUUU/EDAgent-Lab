"""Read-only CLI for text-layer engineering PDFs and static XLSX forms."""
import argparse
import hashlib
import json
import sys
from collections import Counter
from pathlib import Path


def digest(path):
    with Path(path).open("rb") as f:
        return hashlib.file_digest(f, "sha256").hexdigest()


def pdf_info(path, page=None, sha256=None, details=False):
    import pdfplumber
    fingerprint = digest(path)
    if sha256 and sha256.lower() != fingerprint:
        raise ValueError("SHA-256 mismatch")
    if details and page is None:
        raise ValueError("Details require a single physical page")
    pages = []
    with pdfplumber.open(path) as pdf:
        total = len(pdf.pages)
        if not total or (page is not None and not 1 <= page <= total):
            raise ValueError(f"Invalid page for {total}-page PDF")
        for i in (range(1, total+1) if page is None else [page]):
            p = pdf.pages[i-1]
            text = p.extract_text() or ""
            tables = []
            for table in p.find_tables():
                item = dict(box=table.bbox, count=len(table.cells))
                if page is not None:
                    cells = []
                    for row, values in zip(table.rows, table.extract(), strict=True):
                        for box, value in zip(row.cells, values, strict=True):
                            if box is not None:
                                cells.append(dict(box=box, text=value or ""))
                    item["cells"] = cells
                tables.append(item)
            record = dict(page=i, size=[p.width, p.height], text=text,
                          has_text=bool(text.strip()), edges=len(p.edges), tables=tables)
            if details:
                def box(item):
                    return [item[key] for key in ("x0", "top", "x1", "bottom")]
                record["glyphs"] = [
                    dict(box=box(c), text=c["text"], size=c["size"], font=c["fontname"],
                         color=c.get("non_stroking_color"), color_space=c.get("ncs"))
                    for c in p.chars]
                record["edge_boxes"] = [dict(box=box(e), orientation=e["orientation"]) for e in p.edges]
                record["image_boxes"] = [box(img) for img in p.images]
            pages.append(record)
            p.close()
    return dict(sha256=fingerprint, total=total, pages=pages)


def inspect_book(path):
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
    wb = load_workbook(path, data_only=False)
    try:
        if wb.chartsheets or not wb.worksheets:
            raise ValueError("Expected worksheets only")
        sheets = []
        for ws in wb.worksheets:
            if ws.max_row * ws.max_column > 1_000_000:
                raise ValueError("Worksheet exceeds static form limit")
            values, blank, lines = {}, [], {}
            for row in ws.iter_rows():
                if not any(c.value is not None for c in row):
                    blank.append(row[0].row)
                for c in row:
                    if c.data_type in ("f", "e"):
                        raise ValueError(f"Formula/error outside static scope: {ws.title}!{c.coordinate}")
                    if c.value is not None:
                        values[c.coordinate] = str(c.value)
                    if c.has_style and c.border:
                        for side in ("left", "right", "top", "bottom"):
                            style = getattr(getattr(c.border, side), "style", None)
                            if style:
                                lines[c.coordinate + "." + side] = style
            sheets.append(dict(name=ws.title, state=ws.sheet_state,
                               rows=ws.max_row, cols=ws.max_column,
                               values=values, blank_rows=blank, borders=lines,
                               merges=sorted(str(m) for m in ws.merged_cells.ranges),
                               heights={str(i): d.height for i,d in ws.row_dimensions.items()},
                               widths={get_column_letter(d.min or 1):d.width for d in ws.column_dimensions.values()},
                               breaks=[b.id for b in ws.row_breaks.brk],
                               area=str(ws.print_area or ""), paper=ws.page_setup.paperSize,
                               orientation=ws.page_setup.orientation))
        return dict(sha256=digest(path), sheets=sheets)
    finally:
        wb.close()


def frame_errors(sheet, frame):
    # Check unit segments on the final visible grid, ignoring merged anchor projections.
    from openpyxl.utils import range_boundaries, get_column_letter
    x,y,r,b = range_boundaries(frame)
    if not (1 <= x <= r and 1 <= y <= b):
        raise ValueError("Invalid frame")
    if r>sheet["cols"] or b>sheet["rows"]:
        return ["Frame outside worksheet"]
    merged = {s.split(":")[0]:range_boundaries(s) for s in sheet["merges"]}
    bad = []
    for row in range(y,b+1):
        for col in range(x,r+1):
            ref = get_column_letter(col)+str(row)
            _,_,end,bottom = merged.get(ref,(col,row,col,row))
            for side, outer in (("top",row==y),("bottom",bottom==b),
                                ("left",col==x),("right",end==r)):
                key = ref+"."+side
                style = sheet["borders"].get(key)
                if (outer and style!="medium") or (not outer and style not in (None,"thin")):
                    bad.append(key)
    return bad


def norm(s):
    return "".join(s.split())


def check(book, rules):
    if set(rules)!={"sheets"} or not isinstance(rules["sheets"],list) or not rules["sheets"]:
        raise ValueError("Expected non-empty sheets array")
    errors = []
    if len(book["sheets"]) != len(rules["sheets"]):
        errors.append("sheet count")
    for i,rule in enumerate(rules["sheets"]):
        allowed = {"name","rows","cols","breaks","cells","merges","frame","blank_rows","headers","min_height"}
        if not isinstance(rule,dict) or not rule.get("name") or rule.keys()-allowed:
            raise ValueError(f"Invalid rule at index {i}")
        for key in ("breaks","blank_rows","headers","merges"):
            if key in rule and not isinstance(rule[key],list):
                raise ValueError(f"{key} must be an array")
        if i>=len(book["sheets"]):
            continue
        sheet = book["sheets"][i]
        issues = []
        for key in ("name","rows","cols","breaks","blank_rows"):
            if key in rule and sheet[key]!=rule[key]:
                issues.append(f"{key}: {sheet[key]} != {rule[key]}")
        for ref,value in rule.get("cells",{}).items():
            if sheet["values"].get(ref)!=value:
                issues.append(f"{ref} value mismatch")
        for ref in rule.get("merges",[]):
            if ref not in sheet["merges"]:
                issues.append(f"missing merge {ref}")
        for s in rule.get("headers",[]):
            if norm(s) not in {norm(v) for v in sheet["values"].values()}:
                issues.append(f"missing label {s}")
        if "min_height" in rule:
            for row, h in sheet["heights"].items():
                if h is not None and h < rule["min_height"]:
                    issues.append(f"short row {row}")
        if "frame" in rule:
            issues.extend(frame_errors(sheet,rule["frame"]))
        errors.extend(f"{i+1}/{sheet['name']} {e}" for e in issues)
    return dict(ok=not errors, errors=errors, sha256=book["sha256"])


def print_check(book, path, expected_pages=None, reference=None, strict_breaks=False):
    import pdfplumber
    source = Counter(norm("".join(v for s in book["sheets"] for v in s["values"].values())))
    with pdfplumber.open(path) as f:
        pages = [norm(p.extract_text() or "") for p in f.pages]
    actual = Counter("".join(pages))
    result = dict(ok=bool(source) and all(pages) and source==actual and
                (expected_pages is None or len(pages)==expected_pages),
                pages=len(pages), missing=dict(source-actual), extra=dict(actual-source),
                xlsx_sha256=book["sha256"], pdf_sha256=digest(path))
    if strict_breaks:
        from openpyxl.utils.cell import coordinate_from_string
        expected = []
        for sheet in book["sheets"]:
            cuts = [0, *sheet["breaks"], sheet["rows"]]
            for lo, hi in zip(cuts, cuts[1:]):
                expected.append(Counter(norm("".join(v for cell, v in sheet["values"].items()
                    if lo < coordinate_from_string(cell)[1] <= hi))))
        result["page_text"] = expected == list(map(Counter, pages))
        result["ok"] &= result["page_text"]
    if reference is not None:
        import pypdfium2 as pdf
        with pdf.PdfDocument(reference) as baseline, pdf.PdfDocument(path) as current:
            different = []
            for i in range(max(len(baseline), len(current))):
                if i >= min(len(baseline), len(current)):
                    different.append(i + 1)
                    continue
                a, b = baseline[i], current[i]
                if (a.get_size() != b.get_size() or
                        a.render(scale=2).to_pil().tobytes() != b.render(scale=2).to_pil().tobytes()):
                    different.append(i + 1)
        result["different_pages"] = different
        result["ok"] &= not different
    return result


def compare(files, dest):
    import pypdfium2 as pdf
    from PIL import Image
    images = []
    for f, page in files:
        with pdf.PdfDocument(f) as doc:
            if not 1 <= page <= len(doc):
                raise ValueError("Page out of bounds")
            pg = doc[page-1]
            w,h = pg.get_size()
            if w*h*4 > 25_000_000:
                raise ValueError("Image too large")
            images.append(pg.render(scale=2).to_pil().convert("RGB"))
    a,b=images
    board=Image.new("RGB",(a.width+12+b.width,max(a.height,b.height)),"#cccccc")
    board.paste(a,(0,0))
    board.paste(b,(a.width+12,0))
    with dest.open("xb") as f:
        board.save(f,format="PNG")
    return dict(image=str(dest),pages=[i for _,i in files],scale=2)


def render_page(path, page, dest, box=None, scale=2):
    from math import isfinite
    import pypdfium2 as pdf
    if type(page) is not int or not isfinite(scale) or not 0 < scale <= 8:
        raise ValueError("Expected a physical page and scale in (0, 8]")
    with pdf.PdfDocument(path) as doc:
        if not 1 <= page <= len(doc):
            raise ValueError("Page out of bounds")
        pg = doc[page-1]
        try:
            w, h = pg.get_size()
            l, t, r, b = box if box is not None else (0, 0, w, h)
            if not (0 <= l < r <= w and 0 <= t < b <= h):
                raise ValueError("Crop outside page")
            if (r-l)*(b-t)*scale**2 > 25_000_000:
                raise ValueError("Image too large")
            png = pg.render(scale=scale, crop=(l, h-b, w-r, t)).to_pil()
            with Path(dest).open("xb") as stream:
                png.save(stream, format="PNG")
            return dict(image=str(dest), page=page, box=[l, t, r, b], scale=scale, pixels=list(png.size))
        finally:
            pg.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="cmd",required=True)
    for name in ("scan","grid","fragment","render","inspect","check","print-check","join","compare"):
        p = sub.add_parser(name)
        p.add_argument("input",type=Path)
        p.add_argument("-o","--output",type=Path,help="new UTF-8 JSON file")
        if name in ("scan","grid"):
            p.add_argument("--sha256")
        if name in ("join","fragment"):
            p.add_argument("--tolerance",type=float,default=0)
        if name=="join":
            p.add_argument("--breaks",action="store_true")
            p.add_argument("--outline",action="store_true")
        if name=="fragment":
            p.add_argument("--table",type=int,required=True)
        if name=="render":
            p.add_argument("--page",type=int,required=True)
            p.add_argument("--box",type=float,nargs=4)
            p.add_argument("--scale",type=float,default=2)
            p.add_argument("--png",type=Path,required=True)
        if name=="compare":
            p.add_argument("right",type=Path)
            p.add_argument("--pages",nargs=2,type=int,required=True)
            p.add_argument("--png",type=Path,required=True)
        if name=="grid":
            p.add_argument("--page",type=int,required=True)
            p.add_argument("--details",action="store_true")
        if name=="check":
            p.add_argument("rules",type=Path)
        if name=="print-check":
            p.add_argument("pdf",type=Path)
            p.add_argument("--pages",type=int)
            p.add_argument("--reference",type=Path)
            p.add_argument("--strict-breaks",action="store_true")
    a = parser.parse_args()
    try:
        if a.cmd in ("join","fragment"):
            if __package__:
                from . import layout
            else:
                import layout
            source=json.loads(a.input.read_text(encoding="utf-8-sig"))
            if a.cmd=="join":
                result=layout.join(source,a.tolerance,a.breaks,a.outline)
            else:
                pages=source["pages"]
                if len(pages)!=1:
                    raise ValueError("Fragment requires a single-page grid document")
                result=layout.fragment(pages[0],a.table,a.tolerance)
        elif a.cmd=="render":
            result=render_page(a.input,a.page,a.png,a.box,a.scale)
        elif a.cmd=="compare":
            result=compare(list(zip([a.input,a.right],a.pages)),a.png)
        elif a.cmd in ("scan","grid"):
            result = pdf_info(a.input,getattr(a,"page",None),a.sha256,getattr(a,"details",False))
        else:
            result = inspect_book(a.input)
            if a.cmd=="check":
                result = check(result,json.loads(a.rules.read_text(encoding="utf-8-sig")))
            elif a.cmd=="print-check":
                result = print_check(result,a.pdf,a.pages,a.reference,a.strict_breaks)
        data = json.dumps(result,ensure_ascii=False,indent=2)
        if a.output:
            with a.output.open("x",encoding="utf8") as out:
                out.write(data+"\n")
        else:
            print(data)
        return 0 if result.get("ok",True) else 1
    except Exception as exc:
        print(json.dumps({"error":type(exc).__name__,"message":str(exc)}),file=sys.stderr)
        return 2


if __name__=="__main__":
    sys.stdout.reconfigure(encoding="utf8")
    sys.exit(main())
