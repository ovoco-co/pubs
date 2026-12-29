"""NWIRP 2-3 Chapter 4 model-result plots (GFX 1253-1258, 1274-1280): the house panel letters and the house
legend, as the next version of each deck.

Usage:  python house_model_plots.py <gfx_dir> [--from b] [--to c] [--only 1253,1254]

<gfx_dir>/svg holds the SVGs from fix_model_plot_svgs.py; <gfx_dir>/ppt/<gfx><from>-NWIRP.pptx is copied to
<gfx><to>-NWIRP.pptx with its SVG replaced. In the SVG:
  - the authors' legend is taken out and the canvas cropped to the panels;
  - "(A)", "(B)", "(C)" are taken out and each panel title moves left to where the letter was.
On the slide:
  - each panel gets the house panel letter (GFX 1302a): a 14.4 pt D9D9D9 square, no outline, at the panel's
    left edge and centered on the title line, holding the lowercase letter in Arial Bold 9 pt, black;
  - under the art goes the house legend (GFX 1297b, house_legend.py): 0.25 pt rules, "LEGEND" in Source Sans Pro
    Bold 7.25 pt, labels in Source Sans Pro Light 7.25 pt, items in as many columns as fit. The markers keep the
    plot's shapes and colors: each is redrawn natively from the SVG's own points, all at one scale, so the
    square is the house swatch size (7.9 pt); labels start 4.5 pt after the widest marker;
  - the source number goes under the bottom rule at the right, advanced to the new letter.
Render the PNG from PowerPoint at 300 dpi afterwards.
"""
import argparse
import re
import shutil
import sys
from pathlib import Path

from lxml import etree
from PIL import ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt, Emu

sys.path.insert(0, str(Path(__file__).parent))
from house_legend import (W, SIZE, SPACING, SWATCH, COL_GAP, HEAD_DY, ROW1_DY, PITCH, BOTTOM_DY, LEFT,  # noqa: E402
                          text_width, no_style, text, rule)
sys.path.insert(0, str(Path(__file__).parent.parent / "word"))
from title_case_headings import target  # noqa: E402  (the house title-case rule)


def title_case(s):
    """The house rule (title_case_headings.target), with two changes asked for on these plots (Dec 28, 2026):
    a preposition of four or more letters is capitalized, as APA does ("Repair Below Median"), and a
    value label such as "1-3/month" is left alone."""
    if "/" in s:
        return s
    for i, old, new in sorted(target(s), reverse=True):
        s = s[:i] + new + s[i + len(old):]
    return re.sub(r"\b[a-z]{4,}\b", lambda m: m.group(0).capitalize(), s)

SVG = "{http://www.w3.org/2000/svg}"
VARS = {"1253": "repair", "1254": "assist18", "1255": "riskcult", "1256": "pbkcup", "1257": "meetres",
        "1258": "attendres", "1274": "pwrdays", "1275": "public", "1276": "rural", "1277": "soccap",
        "1278": "stafftrans", "1279": "staffhome", "1280": "staffcare"}
MARKS = {SVG + t for t in ("polygon", "circle", "line")}
LETTER_BOX, LETTER_PT, LETTER_FILL = 14.4, 9, "D9D9D9"
# panel titles as on the house charts in GFX-OUT (1193a-1211a, 1329a-1336a, 1359a, 1372a, 1380a, 1386a, 1387a):
# Arial Bold 8 pt, black, whatever the plot's scale on the slide (standardized Dec 28, 2026)
TITLE_PT = 8.0
LETTER_GAP = 4.0                # pt from the letter box to its panel title
MARK_LABEL_GAP = 4.5
# a group label an error bar runs through, moved beside the bar: {plot: {(label x, label y): (new x, lines)}}
# 1253 panel a: the bar's top end (26.38) is inside the label's second line, so the label goes to its right
# (centered in the space between the bar, 111.79 + half its 1.07 stroke, and the plot box's right edge, 146.02)
MOVE_LABELS = {"repair": {(111.79, 27.66): (129.18, ["No Damage", "or Needed", "Repairs"])}}
ARIAL = ImageFont.truetype("C:/Windows/Fonts/arial.ttf", 800)
ARIAL_BOLD = ImageFont.truetype("C:/Windows/Fonts/arialbd.ttf", 800)


def text_px(s, size):
    return ARIAL.getlength(s) * size / 800


def size_of(el):
    return float(re.search(r"font-size:\s*([\d.]+)px", el.get("style", "")).group(1))


def style(el, key):
    m = re.search(rf"{key}:\s*([^;]+)", el.get("style", ""))
    return m.group(1).strip() if m else None


def dx_of(el):
    m = re.search(r"translate\(([-\d.]+)", el.get("transform", ""))
    return float(m.group(1)) if m else 0.0


def geometry(el):
    """The marker's points (polygon or line, in SVG units, translate applied) or its circle (cx, cy, r)."""
    dx = dx_of(el)
    if el.tag == SVG + "circle":
        return "circle", (float(el.get("cx")) + dx, float(el.get("cy")), float(el.get("r")))
    if el.tag == SVG + "line":
        return "line", [(float(el.get("x1")) + dx, float(el.get("y1"))), (float(el.get("x2")) + dx, float(el.get("y2")))]
    return "polygon", [(float(x) + dx, float(y)) for x, y in (p.split(",") for p in el.get("points").split())]


def extent(kind, g):
    if kind == "circle":
        cx, cy, r = g
        return cx - r, cx + r, cy - r, cy + r
    xs, ys = [p[0] for p in g], [p[1] for p in g]
    return min(xs), max(xs), min(ys), max(ys)


def negative_ticks(root):
    """Sign the tick labels below 0. The authors' log-scale axes are labeled "2, 0, 2" with 0 at the dashed
    no-effect line and the ticks evenly spaced, so the lower "2" is -2 (asked for Dec 29, 2026). Every negative
    label, these and the authors' own "-0.02", gets the house en dash (style guide: Negative numbers)."""
    by_axis = {}
    for t in root.iter(SVG + "text"):
        if t.get("text-anchor") == "end" and t.text and re.fullmatch(r"[-\u2013]?[\d.]+", t.text.strip()):
            by_axis.setdefault(round(float(t.get("x")), 1), []).append(t)
    for ticks in by_axis.values():
        zero = [float(t.get("y")) for t in ticks if float(t.text.strip().lstrip("-\u2013") or 1) == 0]
        for t in ticks:
            v = t.text.strip().lstrip("-\u2013")
            below = zero and float(t.get("y")) > zero[0] + 0.1 and float(v) != 0
            if below or t.text.strip().startswith("-"):
                t.text = "\u2013" + v
                if t.get("textLength"):
                    t.set("textLength", f"{text_px(t.text, size_of(t)):.2f}px")


def edit_svg(path, width_pt=None):
    """Take out the legend and the bracketed letters; crop; return (svg bytes, W, H, panels, items).
    With width_pt (the art's width on the slide), the panel titles are set in Arial Bold TITLE_PT at that
    width, and each panel's type size in the result is the new one."""
    tree = etree.parse(str(path))
    root = tree.getroot()
    vw = float(root.get("viewBox").split()[2])
    texts = [t for t in root.iter(SVG + "text") if t.get("y") is not None and t.get("x") is not None]
    # the legend group: the last one holding texts below the panels
    g = [g for g in root.iter(SVG + "g") if any(t.tag == SVG + "text" and float(t.get("y") or 0) > 175 for t in g)][-1]
    labels = [t for t in g if t.tag == SVG + "text"]
    marks = [m for m in g if m.tag in MARKS]
    items = []
    for t in labels:
        tx, ty = float(t.get("x")), float(t.get("y"))
        own = []
        for m in marks:
            k, geo = geometry(m)
            x0, x1, y0, y1 = extent(k, geo)
            if abs((y0 + y1) / 2 - (ty - 2.9)) < 4 and 0 < tx - x1 < 14:
                own.append((k, geo, m))
        assert own, f"{path.name}: no marker for {t.text}"
        items.append((title_case(t.text.strip()), own))
    g.getparent().remove(g)
    # panel letters
    panels, titles = [], []
    for t in texts:
        s = (t.text or "").strip()
        if re.fullmatch(r"\([A-Z]\)", s):
            x, y = float(t.get("x")), float(t.get("y"))
            nxt = [u for u in texts if abs(float(u.get("y")) - y) < 0.1 and float(u.get("x")) > x]
            nxt.sort(key=lambda u: float(u.get("x")))
            space, title = nxt[0], nxt[1]
            assert style(space, "font-family").strip('"') == "Symbol" and not space.text.strip(), path.name
            title.set("x", f"{x:.2f}")
            titles.append(title)
            for u in (t, space):
                u.getparent().remove(u)
            panels.append((s[1].lower(), x, y, float(t.get("style").split("font-size:")[1].split("px")[0])))
    # title case for every word label in the plot (titles, group labels, axis titles); a label set on two
    # lines is cased as one phrase, its lines closed up to 1.15 x the type size around the same middle
    words = [t for t in root.iter(SVG + "text") if t.text and re.search(r"[A-Za-z]{2}", t.text)]
    done = set()
    for t in words:
        if t in done:
            continue
        fs = size_of(t)
        placed = lambda u: u.get("x") is not None and u.get("y") is not None
        nxt = []
        if placed(t):                    # a rotated axis title has no x/y of its own and stands alone
            x, y = float(t.get("x")), float(t.get("y"))
            nxt = [u for u in words if u is not t and placed(u) and abs(float(u.get("x")) - x) < 0.05
                   and size_of(u) == fs and 0 < float(u.get("y")) - y < 2 * fs]
        group = [t] + nxt[:1]
        done.update(group)
        lines = [u.text.strip() for u in group]
        cased = title_case(" ".join(lines)).split(" ")
        k = 0
        for u, line in zip(group, lines):
            n = len(line.split(" "))
            u.text = " ".join(cased[k:k + n]); k += n
            if u.get("textLength"):
                u.set("textLength", f"{text_px(u.text, fs):.2f}px")
        if len(group) == 2:
            mid = (float(group[0].get("y")) + float(group[1].get("y"))) / 2
            group[0].set("y", f"{mid - 0.575 * fs:.2f}"); group[1].set("y", f"{mid + 0.575 * fs:.2f}")
    negative_ticks(root)
    for (lx, ly), (ax, lines) in MOVE_LABELS.get(path.stem.replace("_all_log", ""), {}).items():
        group = [t for t in root.iter(SVG + "text") if t.get("x") and abs(float(t.get("x")) - lx) < 0.05
                 and ly - 8 < float(t.get("y")) < ly + 8]
        assert len(group) == 2, (path.name, [t.text for t in group])
        fs = size_of(group[0]); y0 = min(float(t.get("y")) for t in group)
        for k, line in enumerate(lines):
            u = group[k] if k < len(group) else etree.SubElement(group[0].getparent(), SVG + "text", dict(group[0].attrib))
            u.text = line; u.set("x", f"{ax:.2f}"); u.set("y", f"{y0 + k * 1.15 * fs:.2f}"); u.set("text-anchor", "middle")
            u.set("textLength", f"{text_px(line, fs):.2f}px")
    # the panel columns: full-height clip rects starting at y = 0, one per panel
    cols, bottom = [], 0.0
    for cp in root.iter(SVG + "clipPath"):
        r = cp[0]
        x, y, w, h = (float(r.get(a)) for a in ("x", "y", "width", "height"))
        if y == 0 and w < vw - 1:
            cols.append(x)
        if y > 0 and h < 170 and y + h < 175:          # a panel's plot box
            bottom = max(bottom, y + h)
    cols = sorted(cols)
    assert len(cols) == len(panels), (path.name, cols, panels)
    vh = bottom + 1.5
    root.set("viewBox", f"0 0 {vw:.2f} {vh:.2f}")
    root.set("height", f"{vh:.2f}pt")
    if width_pt:
        fs = TITLE_PT * vw / width_pt
        for t in titles:
            st = re.sub(r"font-size:\s*[\d.]+px", f"font-size: {fs:.2f}px", t.get("style"))
            t.set("style", "font-weight: bold; " + st)
            if t.get("textLength"):
                t.set("textLength", f"{ARIAL_BOLD.getlength(t.text) * fs / 800:.2f}px")
        panels = [(l, x, y, fs) for l, x, y, _ in panels]
    data = etree.tostring(tree, xml_declaration=True, encoding="UTF-8")
    return data, vw, vh, [(c, p) for c, p in zip(cols, sorted(panels, key=lambda p: p[1]))], items


def rgb(v):
    return RGBColor.from_string(v.lstrip("#").upper())


def draw_marker(sl, own, cx, cy, ocx, ocy, f):
    """Redraw one legend marker natively, centered on (cx, cy) pt; (ocx, ocy) is its center in SVG units."""
    to = lambda x, y: (cx + (x - ocx) * f, cy + (y - ocy) * f)
    shapes = []
    for kind, geo, el in own:
        stroke, fill = style(el, "stroke"), style(el, "fill")
        sw = float(style(el, "stroke-width") or 0.71) * f
        if kind == "line":
            (x1, y1), (x2, y2) = (to(*p) for p in geo)
            c = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(x1), Pt(y1), Pt(x2), Pt(y2))
            no_style(c)
            c.line.color.rgb = rgb(stroke); c.line.width = Pt(sw)
            shapes.append(c)
            continue
        if kind == "circle":
            x, y = to(geo[0], geo[1]); r = geo[2] * f
            sp = sl.shapes.add_shape(MSO_SHAPE.OVAL, Pt(x - r), Pt(y - r), Pt(2 * r), Pt(2 * r))
        else:
            pts = [to(*p) for p in geo]
            fb = sl.shapes.build_freeform(Pt(pts[0][0]), Pt(pts[0][1]), scale=1.0)
            fb.add_line_segments([(Pt(x), Pt(y)) for x, y in pts[1:]], close=True)
            sp = fb.convert_to_shape()
        no_style(sp)
        sp.fill.solid(); sp.fill.fore_color.rgb = rgb(fill)
        if stroke and stroke != "none":
            sp.line.color.rgb = rgb(stroke); sp.line.width = Pt(sw)
        else:
            sp.line.fill.background()
        shapes.append(sp)
    return shapes


def panel_letter(sl, letter, col_left, title_left, title_mid, title_pt):
    """The house panel letter (1302a) just ahead of its title (all in pt): Arial Bold 9 pt in a 14.4 pt box,
    centered on the title's line. The titles are all TITLE_PT now, so the letter no longer scales with them."""
    letter_pt, box = LETTER_PT, LETTER_BOX
    top = max(0.0, title_mid - box / 2)
    left = max(col_left, title_left - LETTER_GAP - box)
    b = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(left), Pt(top), Pt(box), Pt(box))
    no_style(b)
    b.name = f"Panel {letter}"
    b.fill.solid(); b.fill.fore_color.rgb = RGBColor.from_string(LETTER_FILL); b.line.fill.background()
    tf = b.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = letter
    r.font.name = "Arial"; r.font.size = Pt(letter_pt); r.font.bold = True; r.font.color.rgb = RGBColor(0, 0, 0)


def legend(sl, items, y0):
    """The house legend from y0 (pt) down, with the plot's own markers; returns (bottom rule y, columns)."""
    f = SWATCH / max(extent(k, g_)[1] - extent(k, g_)[0] for _, own in items for k, g_, _e in own
                     if k == "polygon" and len(g_) == 4 and len({round(p[0], 1) for p in g_}) == 2)
    ext = []
    for _, own in items:
        es = [extent(k, g_) for k, g_, _e in own]
        ext.append((min(e[0] for e in es), max(e[1] for e in es), min(e[2] for e in es), max(e[3] for e in es)))
    slot = max(e[1] - e[0] for e in ext) * f
    label_dx = slot + MARK_LABEL_GAP
    widths = [label_dx + text_width(t, "Light") for t, _ in items]
    for cols in range(len(items), 0, -1):
        colw = [max(widths[k] for k in range(c, len(items), cols)) for c in range(cols)]
        if sum(colw) + COL_GAP * (cols - 1) <= W - LEFT:
            break
    xs = [LEFT]
    for c in range(1, cols):
        xs.append(xs[-1] + colw[c - 1] + COL_GAP)
    rows = -(-len(items) // cols)
    rule(sl, y0)
    tb, _ = text(sl, LEFT, y0 + HEAD_DY, "LEGEND", "Source Sans Pro", bold=True, spacing=SPACING, w=300)
    tb.name = "LEGEND"
    for k, ((label, own), e) in enumerate(zip(items, ext)):
        x, y = xs[k % cols], y0 + ROW1_DY + (k // cols) * PITCH
        parts = draw_marker(sl, own, x + slot / 2, y, (e[0] + e[1]) / 2, (e[2] + e[3]) / 2, f)
        if len(parts) > 1:
            sl.shapes.add_group_shape(parts).name = f"Marker {label}"
        else:
            parts[0].name = f"Marker {label}"
        text(sl, x + label_dx, y, label, "Source Sans Pro Light")
    y1 = y0 + ROW1_DY + (rows - 1) * PITCH + BOTTOM_DY
    rule(sl, y1)
    return y1, cols


def build(gdir, gfx, frm, to, src_dir=None):
    var = VARS[gfx]
    data, vw, vh, panels, items = edit_svg(gdir / "svg" / f"{var}_all_log.svg", width_pt=W)
    src = Path(src_dir or gdir / "ppt") / f"{gfx}{frm}-NWIRP.pptx"
    dst = gdir / "ppt" / f"{gfx}{to}-NWIRP.pptx"
    shutil.copyfile(src, dst)
    prs = Presentation(dst)
    sl = prs.slides[0]
    pic = next(sh for sh in sl.shapes if sh.shape_type == 13)
    rid = pic._element.xpath(".//*[local-name()='svgBlip']/@r:embed")[0]
    sl.part.related_part(rid)._blob = data
    s = W / vw                                            # pt per SVG unit
    pic.left, pic.top, pic.width, pic.height = 0, 0, Pt(W), Emu(int(Pt(W) * vh / vw))
    art_h = vh * s

    for col, (letter, tx, ty, fs) in panels:             # house panel letters, just ahead of the title
        panel_letter(sl, letter, col * s, tx * s, (ty - 0.358 * fs) * s, fs * s)
    y1, cols = legend(sl, items, art_h + 3)
    for sh in list(sl.shapes):
        if sh.has_text_frame and sh.text_frame.text.strip().endswith("-NWIRP"):
            sh.text_frame.paragraphs[0].runs[0].text = f"{gfx}{to}-NWIRP"
            sh.top = Pt(y1 + 2.2)
            sh.left = Pt(W) - sh.width
    prs.slide_height = Pt(y1 + 10.2)
    prs.save(dst)
    print(f"{dst.name}: art {art_h:.0f} pt, {len(panels)} panel letters, legend {len(items)} items in {cols} "
          f"column(s)")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("gfx_dir")
    ap.add_argument("--from", dest="frm", default="b")
    ap.add_argument("--to", default="c")
    ap.add_argument("--only", default="")
    ap.add_argument("--src-dir", default=None, help="where the --from decks are, if not <gfx_dir>/ppt")
    a = ap.parse_args()
    only = set(filter(None, a.only.split(",")))
    for gfx in VARS:
        if not only or gfx in only:
            build(Path(a.gfx_dir), gfx, a.frm, a.to, a.src_dir)
