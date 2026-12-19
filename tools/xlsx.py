"""Write a caller-approved static template model to a new XLSX using openpyxl."""
import argparse
from io import BytesIO
import json
from math import isfinite
from pathlib import Path
import re
import sys

from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.drawing.image import Image
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.page import PageMargins

if __package__:
    from .forms import digest
    from .layout import join
else:
    from forms import digest
    from layout import join


SIDE = dict(L="left", T="top", R="right", B="bottom")
PAPER = {"A4": 9, "Letter": 1, "Legal": 5, "A3": 8}


def number(value, low, high, name):
    if type(value) not in (int, float) or not isfinite(value) or not low <= value <= high:
        raise ValueError(f"{name} must be between {low} and {high}")
    return value


def color(value):
    if not isinstance(value, str) or not re.fullmatch(r"#?[0-9a-fA-F]{6}", value):
        raise ValueError("Expected an RGB hex color")
    return "FF" + value.removeprefix("#").upper()


def styled_value(text, runs):
    if not runs:
        return text
    parts, end = [], 0
    for run in runs:
        start, stop = run["start"], run["end"]
        if (type(start) is not int or type(stop) is not int
                or not end <= start < stop <= len(text) or set(run) - {"start", "end", "color", "script"}):
            raise ValueError("Invalid or overlapping rich-text range")
        options = {}
        if "color" in run:
            options["color"] = color(run["color"])
        if "script" in run:
            if run["script"] not in ("subscript", "superscript"):
                raise ValueError("Unsupported script")
            options["vertAlign"] = run["script"]
        if not options:
            raise ValueError("Rich-text run has no style")
        if end < start:
            parts.append(text[end:start])
        parts.append(TextBlock(InlineFont(**options), text[start:stop]))
        end = stop
    if end < len(text):
        parts.append(text[end:])
    return CellRichText(*parts)


def write_cell(ws, c, defaults):
    i, j, p, q = (c[k] for k in "ijpq")
    if not all(type(n) is int for n in (i, j, p, q)):
        raise ValueError("Cell indices must be integers")
    text = c.get("s", "")
    if not isinstance(text, str) or len(text) > 32767 or re.search(r"[\x00-\x08\x0b-\x1f]", text):
        raise ValueError("Cell text is not a valid Excel string")
    cell = ws.cell(j + 1, i + 1)
    if text or c.get("runs"):
        cell.value = styled_value(text, c.get("runs", []))
        cell.data_type = "s"
    font_name = c.get("font", defaults.get("font", "Calibri"))
    if not isinstance(font_name, str) or not font_name.strip():
        raise ValueError("Missing font name")
    cell.font = Font(name=font_name, sz=number(c.get("size", defaults.get("size", 10)), 1, 409, "font size"),
                     bold=c.get("bold", False), color=color(c.get("color", "#000000")))
    cell.alignment = Alignment(horizontal=c.get("align", "center"),
                               vertical=c.get("vertical", "center"), wrap_text=c.get("wrap", True))
    cell.border = Border(**{SIDE[k]: Side(style=v, color="FF000000") for k, v in c.get("edges", {}).items()})
    if p-i+q-j > 2:
        ws.merge_cells(start_row=j+1, start_column=i+1, end_row=q, end_column=p)


def place_objects(ws, sheet, assets, col_points):
    x, y = sheet["X"], sheet["Y"]
    anchors = {(c["i"], c["j"]): c for c in sheet["layout"]}
    used = set()
    for spec in sheet.get("images", []):
        i, j = spec["i"], spec["j"]
        cell = anchors.get((i, j))
        if not cell or cell.get("s") or (i, j) in used:
            raise ValueError("Image requires a unique blank-cell anchor")
        used.add((i, j))
        w = number(spec["width"], .01, 4000, "image width")
        h = number(spec["height"], .01, 4000, "image height")
        room_w, room_h = sum(col_points[i:cell["p"]]), y[cell["q"]] - y[j]
        if w > room_w or h > room_h:
            raise ValueError("Image exceeds its declared range")
        path = (assets / spec["file"]).resolve()
        if assets not in path.parents or path.suffix.lower() != ".png":
            raise ValueError("Expected a local PNG within the model asset directory")
        image = Image(path)
        pt_to_emu = lambda pt: pixels_to_EMU(pt * 4/3)
        image.anchor = OneCellAnchor(
            _from=AnchorMarker(col=i, row=j, colOff=pt_to_emu((room_w-w)/2), rowOff=pt_to_emu((room_h-h)/2)),
            ext=XDRPositiveSize2D(cx=pt_to_emu(w), cy=pt_to_emu(h)))
        ws.add_image(image)


def page_setup(ws, sheet, rows, cols):
    config = sheet["print"]
    ws.page_setup.paperSize = PAPER[config["paper"]]
    ws.page_setup.orientation = config["orientation"]
    scale = config["scale"]
    if type(scale) is not int:
        raise ValueError("Print scale must be an integer percentage")
    ws.page_setup.scale = number(scale, 10, 400, "print scale")
    ws.sheet_properties.pageSetUpPr.fitToPage = False
    margins = config["margins_pt"]
    if set(margins) != {"left", "right", "top", "bottom"}:
        raise ValueError("Specify all four margins in points")
    ws.page_margins = PageMargins(**{k: number(v, 0, 720, "page margin")/72 for k, v in margins.items()},
                                  header=0, footer=0)
    ws.print_options.horizontalCentered = config.get("center_horizontal", False)
    ws.print_area = f"A1:{get_column_letter(cols)}{rows}"
    breaks = sheet.get("breaks", [])
    if any(type(n) is not int or not 0 < n < rows for n in breaks) or breaks != sorted(set(breaks)):
        raise ValueError("Invalid row breaks")
    for row in breaks:
        ws.row_breaks.append(Break(id=row))
    return sum(c["j"] < n < c["q"] for c in sheet["layout"] for n in breaks)


def build(spec, output, asset_root=None):
    """Validate and write a static workbook. Relative PNG assets use asset_root."""
    output = Path(output)
    if output.suffix.lower() != ".xlsx" or output.exists():
        raise ValueError("Output must be a new .xlsx path")
    if type(spec.get("version")) is not int or spec["version"] != 1 or not spec.get("sheets"):
        raise ValueError("Expected version 1 and a non-empty sheets array")
    assets = Path(asset_root or ".").resolve()
    wb = Workbook()
    wb.remove(wb.active)
    normal = spec.get("normal")
    if normal is not None:
        if not isinstance(normal.get("font"), str) or not normal["font"].strip():
            raise ValueError("Specify the Normal style font name")
        if any("column_widths" not in s for s in spec["sheets"]):
            raise ValueError("A custom Normal style requires calibrated column widths")
        base_font = Font(name=normal["font"], sz=number(normal["size"], 1, 409, "Normal font size"))
        # On a new workbook no cell uses the font table yet. Keep the base-font index
        # and the named style aligned for consumers calculating Excel column units.
        wb._fonts = IndexedList([base_font])
        wb._named_styles["Normal"].font = base_font
    summaries, titles = [], set()
    for sheet in spec["sheets"]:
        x, y = sheet["X"], sheet["Y"]
        cols, rows = len(x)-1, len(y)-1
        if cols > 16384 or rows > 1048576:
            raise ValueError("Grid exceeds Excel limits")
        join([sheet])  # Reuse the coverage/overlap check without modifying the supplied layout.
        name = sheet["name"]
        if (not isinstance(name, str) or not name.strip() or len(name) > 31 or name.casefold() in titles
                or name.startswith("'") or name.endswith("'")):
            raise ValueError(f"Invalid or duplicate worksheet name: {name}")
        titles.add(name.casefold())
        ws = wb.create_sheet(name)
        ws.sheet_view.showGridLines = False
        widths = sheet.get("column_widths", [(b-a)*4/21 for a,b in zip(x,x[1:])])
        if len(widths) != cols:
            raise ValueError("Expected one Excel width for each column")
        for i, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = number(width, .01, 255, "column width")
        for j, (a, b) in enumerate(zip(y, y[1:]), 1):
            ws.row_dimensions[j].height = number(b-a, .01, 409, "row height")
        for c in sheet["layout"]:
            write_cell(ws, c, spec.get("defaults", {}))
        place_objects(ws, sheet, assets, [width*21/4 for width in widths])
        crossing = page_setup(ws, sheet, rows, cols)
        summaries.append(dict(name=name, rows=rows, columns=cols, objects=len(sheet.get("images", [])),
                              merges_crossing_breaks=crossing))
    # Serialize before reserving the destination so invalid models never leave partial workbooks.
    with BytesIO() as data:
        wb.save(data)
        with output.open("xb") as stream:
            stream.write(data.getbuffer())
    wb.close()
    return dict(path=str(output), sha256=digest(output), sheets=summaries)


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("model", type=Path)
    cli.add_argument("output", type=Path)
    args = cli.parse_args()
    try:
        spec = json.loads(args.model.read_text(encoding="utf-8-sig"))
        print(json.dumps(build(spec, args.output, args.model.parent), ensure_ascii=False))
        return 0
    except Exception as exc:
        print(json.dumps({"error": type(exc).__name__, "message": str(exc)}, ensure_ascii=False), file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf8")
    sys.exit(main())
