"""Geometry-only transformation of reviewed form fragments. No inferred deletions."""
from copy import deepcopy
from math import isfinite
from statistics import mean


def cluster_edges(values, tolerance):
    groups = []
    for value in sorted(set(values)):
        if not groups or value - groups[-1][0] > tolerance:
            groups.append([])
        groups[-1].append(value)
    return list(map(mean, groups)), {x: i for i, group in enumerate(groups) for x in group}


def fragment(page, index, tolerance=0.0):
    """Convert one caller-selected grid candidate without interpreting its content."""
    if type(index) is not int or not 0 <= index < len(page["tables"]):
        raise ValueError("Grid table index is out of range")
    if not isfinite(tolerance) or tolerance < 0:
        raise ValueError("Expected a finite non-negative tolerance")
    candidate = page["tables"][index]
    cells = candidate["cells"]
    if not cells:
        raise ValueError("Selected candidate has no cells")
    boxes = [cell["box"] for cell in cells]
    if any(len(b) != 4 or not all(map(isfinite, b)) or b[0] >= b[2] or b[1] >= b[3] for b in boxes):
        raise ValueError("Invalid source cell box")
    x, xi = cluster_edges((b[k] for b in boxes for k in (0, 2)), tolerance)
    y, yi = cluster_edges((b[k] for b in boxes for k in (1, 3)), tolerance)
    rows = [dict(i=xi[l], j=yi[t], p=xi[r], q=yi[b], s=cell["text"],
                 edges=dict.fromkeys("LTRB", "thin"),
                 source={"page": page["page"], "table": index, "box": list(cell["box"])})
            for cell, (l, t, r, b) in zip(cells, boxes, strict=True)]
    if any(not isinstance(cell["s"], str) for cell in rows):
        raise ValueError("Grid cell text must be a string")
    result = dict(X=x, Y=y, layout=rows)
    join([result])  # One existing implementation checks coverage, bounds and overlap.
    return result


def join(parts, tolerance=0.0, breaks=False, outline=False):
    if not parts or not isfinite(tolerance) or tolerance < 0:
        raise ValueError("Expected fragments and a non-negative finite tolerance")
    for t in parts:
        for key in ("X","Y"):
            axis=t[key]
            if len(axis)<2 or not all(map(isfinite,axis)) or any(a>=b for a,b in zip(axis,axis[1:])):
                raise ValueError(f"Invalid {key} axis")
    axis,lookup=cluster_edges((x for t in parts for x in t["X"]),tolerance)
    out=dict(X=axis,Y=[0],layout=[],breaks=[],offsets=[])
    for t in parts:
        xs=[lookup[x] for x in t["X"]]
        if len(set(xs))!=len(xs):
            raise ValueError("Tolerance would collapse a source column")
        offset=len(out["Y"])-1
        out["offsets"].append(offset)
        if offset and breaks:
            out["breaks"].append(offset)
        offset_y=out["Y"][-1]
        out["Y"].extend(offset_y+v-t["Y"][0] for v in t["Y"][1:])
        width,height=len(xs)-1,len(t["Y"])-1
        if width*height>1_000_000:
            raise ValueError("Grid too large")
        seen=set()
        for cell in t["layout"]:
            c=deepcopy(cell)
            i,j,p,q=[c[k] for k in "ijpq"]
            if not (0<=i<p<=width and 0<=j<q<=height):
                raise ValueError("Cell outside axes")
            for x in range(i,p):
                for y in range(j,q):
                    if (x,y) in seen:
                        raise ValueError("Overlapping cells")
                    seen.add((x,y))
            c.update(i=xs[i],p=xs[p],j=j+offset,q=q+offset)
            out["layout"].append(c)
        if len(seen)!=width*height:
            raise ValueError("Missing cells: keep blank regions explicit")
    if outline:
        framed=[c for c in out["layout"] if c.get("edges")]
        if not framed:
            raise ValueError("No frame")
        top=min(c["j"] for c in framed)
        bottom=max(c["q"] for c in framed)
        if any(row[0]!=0 or row[-1]!=len(axis)-1 for row in
               ([lookup[x] for x in p["X"]] for p in parts)):
            raise ValueError("Different outer widths require review")
        for c in framed:
            outer=dict(L=c["i"]==0,R=c["p"]==len(axis)-1,T=c["j"]==top,B=c["q"]==bottom)
            c["edges"]={k:"medium" if outer[k] else "thin" for k in c["edges"]}
        out["frame"]=[top,bottom]
    return out
