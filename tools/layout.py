"""Geometry-only transformation of reviewed form fragments. No inferred deletions."""
from copy import deepcopy
from math import isfinite
from statistics import mean


def join(parts, tolerance=0.0, breaks=False, outline=False):
    if not parts or not isfinite(tolerance) or tolerance < 0:
        raise ValueError("Expected fragments and a non-negative finite tolerance")
    for t in parts:
        for key in ("X","Y"):
            axis=t[key]
            if len(axis)<2 or not all(map(isfinite,axis)) or any(a>=b for a,b in zip(axis,axis[1:])):
                raise ValueError(f"Invalid {key} axis")
    groups=[]
    for x in sorted({x for t in parts for x in t["X"]}):
        if not groups or x-groups[-1][0]>tolerance:
            groups.append([])
        groups[-1].append(x)
    lookup={x:i for i,group in enumerate(groups) for x in group}
    out=dict(X=list(map(mean,groups)),Y=[0],layout=[],breaks=[],offsets=[])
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
        if any(row[0]!=0 or row[-1]!=len(groups)-1 for row in
               ([lookup[x] for x in p["X"]] for p in parts)):
            raise ValueError("Different outer widths require review")
        for c in framed:
            outer=dict(L=c["i"]==0,R=c["p"]==len(groups)-1,T=c["j"]==top,B=c["q"]==bottom)
            c["edges"]={k:"medium" if outer[k] else "thin" for k in c["edges"]}
        out["frame"]=[top,bottom]
    return out
