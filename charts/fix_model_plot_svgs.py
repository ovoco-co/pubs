"""NWIRP 2-3 Chapter 4 model-result plots (GFX 1253-1258): the authors' svglite SVGs, edited in place to the
action items of December 28, 2026, so no plotted value is redrawn.

Usage:  python fix_model_plot_svgs.py <in_dir> <out_dir>      (every *_all_log.svg in in_dir)

1. "Auxiliary services" becomes "Support services" (its forced textLength is recomputed).
2. Legend spacing: the authors' legend sets each label about 10 pt from its own marker and the next marker
   about 10 pt after the label, so a marker reads as belonging to either neighbour. Each marker now sits
   3.5 pt before its label and the columns are 16 pt apart; the columns stay aligned, and the legend is
   centred on the figure. Markers move by a translate; nothing else in the plot changes.
The panel letters ((A), (B), (C)) are already in every SVG. The tick labels below 0 read "2" rather than "-2"
in the authors' own images as well; house_model_plots.negative_ticks signs them (Dec 29, 2026).
"""
import re
import sys
from pathlib import Path

from lxml import etree
from PIL import ImageFont

SVG = "{http://www.w3.org/2000/svg}"
FONT = ImageFont.truetype("C:/Windows/Fonts/arial.ttf", 800)
MARK_GAP, COL_GAP = 3.5, 16.0
SHAPES = {SVG + t for t in ("polygon", "circle", "line", "polyline", "rect", "path")}


def width(s, size):
    return FONT.getlength(s) * size / 800


def size_of(el):
    return float(re.search(r"font-size:\s*([\d.]+)px", el.get("style", "")).group(1))


def bbox(el):
    if el.tag == SVG + "circle":
        cx, cy, r = (float(el.get(a)) for a in ("cx", "cy", "r"))
        return cx - r, cx + r, cy - r, cy + r
    if el.tag == SVG + "line":
        xs = [float(el.get("x1")), float(el.get("x2"))]; ys = [float(el.get("y1")), float(el.get("y2"))]
        return min(xs), max(xs), min(ys), max(ys)
    pts = [tuple(map(float, p.split(","))) for p in el.get("points").split()]
    return min(p[0] for p in pts), max(p[0] for p in pts), min(p[1] for p in pts), max(p[1] for p in pts)


def fix(src, dst):
    tree = etree.parse(str(src))
    root = tree.getroot()
    W = float(root.get("viewBox").split()[2])
    renamed = 0
    for t in root.iter(SVG + "text"):
        if t.text and "Auxiliary services" in t.text:
            t.text = t.text.replace("Auxiliary services", "Support services")
            if t.get("textLength"):
                t.set("textLength", f"{width(t.text, size_of(t)):.2f}px")
            renamed += 1
    # the legend: the last group holding 8 pt texts below the panels, with its visible markers
    groups = [g for g in root.iter(SVG + "g")
              if any(t.tag == SVG + "text" and float(t.get("y", 0)) > 175 and size_of(t) == 8.0 for t in g)]
    g = groups[-1]
    texts = [t for t in g if t.tag == SVG + "text"]
    marks = [m for m in g if m.tag in SHAPES]
    items = []                                   # (text, [marker elements])
    for t in texts:
        tx, ty = float(t.get("x")), float(t.get("y"))
        own = []
        for m in marks:
            x0, x1, y0, y1 = bbox(m)
            if abs((y0 + y1) / 2 - (ty - 2.9)) < 4 and 0 < tx - x1 < 14:
                own.append(m)
        items.append((t, own))
    cols = sorted({round(float(t.get("x")), 1) for t, _ in items})
    colw = []
    for cx in cols:
        w_ = 0
        for t, own in items:
            if round(float(t.get("x")), 1) == cx:
                mw = max(bbox(m)[1] for m in own) - min(bbox(m)[0] for m in own)
                w_ = max(w_, mw + MARK_GAP + width(t.text, 8.0))
        colw.append(w_)
    total = sum(colw) + COL_GAP * (len(cols) - 1)
    x = (W - total) / 2
    starts = {}
    for cx, w_ in zip(cols, colw):
        starts[cx] = x
        x += w_ + COL_GAP
    for t, own in items:
        cx = round(float(t.get("x")), 1)
        left = min(bbox(m)[0] for m in own)
        right = max(bbox(m)[1] for m in own)
        dx = starts[cx] - left
        for m in own:
            m.set("transform", f"translate({dx:.2f},0)")
        t.set("x", f"{starts[cx] + (right - left) + MARK_GAP:.2f}")
    tree.write(str(dst), xml_declaration=True, encoding="UTF-8")
    return renamed, len(items), len(cols)


if __name__ == "__main__":
    src, out = Path(sys.argv[1]), Path(sys.argv[2])
    out.mkdir(parents=True, exist_ok=True)
    for f in sorted(src.glob("*_all_log.svg")):
        r, n, c = fix(f, out / f.name)
        print(f"{f.name}: {r} renamed, {n} legend items in {c} columns")
