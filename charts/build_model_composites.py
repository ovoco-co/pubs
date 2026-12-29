"""NWIRP 2-3 Chapter 4 model-plot composites: several variables' plots as one grid.

Usage:  python build_model_composites.py <gfx_dir> [--only 1281,1388]

Each composite groups variables the chapter treats one after another under "Multivariate Model Results for
Recovery", in the chapter's order, each named by its section heading:
  1281  Employee Problems: Childcare and School Closures, Housing, Transportation (Figs 4-20 to 4-22)
  1388  Power: Days Without Electrical Power Service, Electrical Power Backup (Figs 4-17, 4-19)
  1389  Public Ownership Status, Rural Location (Figs 4-12, 4-13)
  1390  Staff Meeting Frequency, Organizational Risk Culture, Social Capital (Figs 4-14 to 4-16)

Layout (Dec 28, 2026): a grid of variables by outcomes (Overall Recovery, Service Recovery, Repair), whichever
has fewer items down the side so the figure is two rows at most: columns named once across the top, each row
named once in a bold heading just above it, left-aligned (a strip at the right went unread). No composite is taller than 6 in (MAX_H); one that would be is skipped, which is
why 1390 (three variables by three outcomes) stays three single figures. One "Odds Ratio (Log
Scale)" axis title runs down the left of the whole grid. No panel letters and no per-panel titles or axis titles:
each panel keeps only its plot box, its group labels and its own tick labels (the scales differ by variable).
A variable with no Repair model leaves that cell empty. One house legend sits under the grid, holding every
marker any panel uses.

Every panel is the authors' own SVG (<gfx_dir>/svg), edited as for the single plots by house_model_plots.edit_svg
(legend out, bracketed letters out, title case, two-line labels closed up), with its panel titles and axis titles
then taken out and the canvas cropped to one panel: from the widest tick label in the figure to just past the plot
box, so the plot boxes' right edges line up down every column. No plotted value is redrawn. The scale is the one
that fits three columns across 6.5 in, at most 1.1 pt per SVG unit, so the type is one size in every composite; a
two-column grid is centered. The deck starts from 1278b's (picture element and source number); see TEMPLATE.
"""
import argparse
import copy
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
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.util import Pt, Emu

sys.path.insert(0, str(Path(__file__).parent))
from house_model_plots import edit_svg, legend, text_px, size_of, W, LETTER_FILL  # noqa: E402
from house_legend import no_style  # noqa: E402

COMPOSITES = {
    "1281": [("staffcare", "Childcare and School Closures"), ("staffhome", "Housing"), ("stafftrans", "Transportation")],
    "1388": [("pwrdays", "Days Without Electrical Power Service"), ("pbkcup", "Electrical Power Backup")],
    "1389": [("public", "Public Ownership Status"), ("rural", "Rural Location")],
    "1390": [("meetres", "Staff Meeting Frequency"), ("riskcult", "Organizational Risk Culture"),
             ("soccap", "Social Capital")],
}
OUTCOMES = ["Overall Recovery", "Service Recovery", "Repair"]     # the panels' order in every authors' SVG
SVG = "{http://www.w3.org/2000/svg}"
MAX_S = 1.1             # pt per SVG unit, at most
AX_W = 14.0             # pt for the shared axis title, left of the grid
STRIP_W = 0.0           # nothing right of the grid (the row names are headings above the rows)
ROW_H = 12.0            # pt for each row's heading, above it
HEAD_PT, STRIP_PT = 8, 8        # column heads and row headings: Arial Bold 8 pt, the house panel title (TITLE_PT)
LINE = 10.0             # pt per column-head line
GAP = 6.0               # pt between rows
MAX_H = 6 * 72          # pt: no composite taller than 6 in (Dec 28, 2026)
LEGEND_H = 46.0         # pt: a one-row house legend, its rules and the source number
MIN_S = 0.9             # below this the group labels inside the plots fall under about 5 pt
TEMPLATE = Path("C:/Users/Artist/backups-for-D/HM-261228-model-plots-b/1278b-NWIRP.pptx")
ARIAL_B = ImageFont.truetype("C:/Windows/Fonts/arialbd.ttf", 1000)


def head_lines(text, room):
    """The label on one line, or broken at the space nearest its middle when it is wider than room (pt)."""
    width = lambda t: ARIAL_B.getlength(t) * HEAD_PT / 1000
    if width(text) <= room:
        return [text]
    words = text.split(" ")
    k = min(range(1, len(words)), key=lambda i: max(width(" ".join(words[:i])), width(" ".join(words[i:]))))
    return [" ".join(words[:k]), " ".join(words[k:])]


def textbox(sl, lines, left, top, width, height, bold, size, rotation=0, name=""):
    tb = sl.shapes.add_textbox(Pt(left), Pt(top), Pt(width), Pt(height))
    tf = tb.text_frame; tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for k, line in enumerate(lines):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = line
        r.font.name = "Arial"; r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = RGBColor(0, 0, 0)
    tb.rotation = rotation
    tb.name = name
    return tb


def panel_geometry(svg_bytes):
    """Per panel: (column x, plot box (x0, y0, x1, y1), leftmost tick-label x), all in SVG units."""
    root = etree.fromstring(svg_bytes)
    vw = float(root.get("viewBox").split()[2])
    cols = sorted(float(c[0].get("x")) for c in root.iter(SVG + "clipPath")
                  if float(c[0].get("y")) == 0 and float(c[0].get("width")) < vw - 1)
    boxes = sorted((float(c[0].get("x")), float(c[0].get("y")), float(c[0].get("x")) + float(c[0].get("width")),
                    float(c[0].get("y")) + float(c[0].get("height")))
                   for c in root.iter(SVG + "clipPath") if 15 < float(c[0].get("y")) < 25)
    out = []
    for k, cx in enumerate(cols):
        box = boxes[k]
        ticks = [float(t.get("x")) - text_px(t.text.strip(), size_of(t)) for t in root.iter(SVG + "text")
                 if t.get("x") and t.get("text-anchor") == "end" and t.text and re.match(r"^[-\u2013]?[\d.]+$", t.text.strip())
                 and cx <= float(t.get("x")) <= box[0]]
        out.append((cx, box, min(ticks) if ticks else box[0] - 4))
    return out


def strip_titles(svg_bytes):
    """Take out the panel titles (above the plot boxes) and the rotated axis titles."""
    root = etree.fromstring(svg_bytes)
    for t in list(root.iter(SVG + "text")):
        if "rotate" in (t.get("transform") or "") or (t.get("y") and float(t.get("y")) < 17):
            t.getparent().remove(t)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8")


def crop(svg_bytes, x0, y0, width, height):
    root = etree.fromstring(svg_bytes)
    root.set("viewBox", f"{x0:.2f} {y0:.2f} {width:.2f} {height:.2f}")
    root.set("width", f"{width:.2f}pt"); root.set("height", f"{height:.2f}pt")
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8")


def build(gdir, gfx, variables, vers="a", rows_mark="none"):
    """rows_mark (Dec 29, 2026) sets each row apart: "rule", a 0.25 pt black rule (the house legend rule) across
    the grid above each row heading; "shade", each row heading in a bar of the house panel-letter gray
    (LETTER_FILL, as on 1302a) across the grid; "none", the heading alone."""
    row_h = ROW_H + (3 if rows_mark == "shade" else 0)
    plots = [edit_svg(gdir / "svg" / f"{v}_all_log.svg") for v, _ in variables]
    geo = [panel_geometry(p[0]) for p in plots]
    bodies = [strip_titles(p[0]) for p in plots]
    nvar, nout = len(variables), max(len(g) for g in geo)
    # the smaller dimension runs down the side, so a figure is two rows at most
    var_cols = nvar >= nout
    cols = [t for _, t in variables] if var_cols else OUTCOMES[:nout]
    rows = OUTCOMES[:nout] if var_cols else [t for _, t in variables]
    cell = lambda v, k: (v, k) if var_cols else (k, v)                 # (column, row) of variable v, outcome k
    # one crop window for the whole figure, measured back from each plot box's right edge
    reach = max(box[2] - tick for g in geo for _cx, box, tick in g) + 1.5       # widest tick label to box right
    top_u, bot_u = 17.5, max(box[3] for g in geo for _cx, box, _t in g) + 1.5
    pw_u, ph_u = reach + 1.5, bot_u - top_u
    nr = len(rows)
    head_h = max(len(head_lines(t, (W - AX_W) / 3 - 6)) for t in cols) * LINE + 4
    # the largest scale that fits three columns across the page and the whole figure inside MAX_H
    fit_h = (MAX_H - LEGEND_H - head_h - nr * row_h - (nr - 1) * GAP) / (nr * ph_u)
    s = min(MAX_S, (W - AX_W - STRIP_W) / (3 * pw_u), fit_h)
    pw, ph = pw_u * s, ph_u * s
    grid_w = len(cols) * pw
    x_grid = (W - (AX_W + grid_w + STRIP_W)) / 2 + AX_W
    items = max((p[4] for p in plots), key=len)
    for p in plots:
        assert [t for t, _ in p[4]] == [t for t, _ in items][:len(p[4])], (gfx, [t for t, _ in p[4]])
    row_top = lambda r: head_h + r * (row_h + ph + GAP) + row_h         # top of row r's panels
    bottom = row_top(len(rows) - 1) + ph
    if s < MIN_S:
        print(f"{gfx}: SKIPPED, {len(cols)} x {len(rows)} fits {MAX_H / 72:.0f} in only at scale {s:.2f} "
              f"(type under {5.69 * s:.1f} pt)")
        return

    dst = gdir / "ppt" / f"{gfx}{vers}-NWIRP.pptx"
    shutil.copyfile(TEMPLATE, dst)
    prs = Presentation(dst); sl = prs.slides[0]
    pic0 = next(sh for sh in sl.shapes if sh.shape_type == 13)
    box_mid = {}
    for v, (var, name) in enumerate(variables):
        for k, (cx, box, _tick) in enumerate(geo[v]):
            c, r = cell(v, k)
            left, top = x_grid + c * pw, row_top(r)
            box_mid.setdefault(c, left + pw - 1.5 * s - (box[2] - box[0]) / 2 * s)
            el = copy.deepcopy(pic0._element)
            sl.shapes._spTree.append(el)
            part = Part(prs.part.package.next_partname("/ppt/media/image%d.svg"), "image/svg+xml",
                        prs.part.package, crop(bodies[v], box[2] + 1.5 - pw_u, top_u, pw_u, ph_u))
            rid = sl.part.relate_to(part, RT.IMAGE)
            el.xpath(".//*[local-name()='svgBlip']")[0].set(
                "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed", rid)
            pic = sl.shapes[-1]
            pic.name = f"{name}, {OUTCOMES[k]} (authors' SVG, edited)"
            pic.left, pic.top, pic.width, pic.height = Pt(left), Pt(top), Pt(pw), Emu(int(Pt(ph)))
    for c, name in enumerate(cols):                              # column heads, over the plot boxes
        textbox(sl, head_lines(name, pw - 6), box_mid[c] - pw / 2, 0, pw, head_h, True, HEAD_PT, name=f"Column: {name}")
    for r, name in enumerate(rows):                              # row headings, above each row, left-aligned
        y = row_top(r) - row_h
        if rows_mark == "rule":
            c = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(x_grid), Pt(y), Pt(x_grid + grid_w), Pt(y))
            no_style(c); c.line.color.rgb = RGBColor(0, 0, 0); c.line.width = Pt(0.25); c.name = f"Row rule: {name}"
        if rows_mark == "shade":
            bar = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(x_grid), Pt(y), Pt(grid_w), Pt(row_h - 3))
            no_style(bar); bar.fill.solid(); bar.fill.fore_color.rgb = RGBColor.from_string(LETTER_FILL)
            bar.line.fill.background(); bar.name = f"Row shade: {name}"
            tb = textbox(sl, [name], x_grid + 4, y, grid_w - 4, row_h - 3, True, HEAD_PT, name=f"Row: {name}")
            tb.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
            continue
        tb = textbox(sl, [name], x_grid, y, grid_w, row_h, True, HEAD_PT, name=f"Row: {name}")
        tb.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
        tb.text_frame.vertical_anchor = MSO_ANCHOR.BOTTOM
    textbox(sl, ["Odds Ratio (Log Scale)"], x_grid - AX_W / 2 - (bottom - head_h) / 2, (head_h + bottom) / 2 - AX_W / 2,
            bottom - head_h, AX_W, False, round(8 * s * 2) / 2, rotation=270, name="Axis title")
    sl.shapes._spTree.remove(pic0._element)
    y1, _ = legend(sl, items, bottom + 4)
    for sh in list(sl.shapes):
        if sh.has_text_frame and sh.text_frame.text.strip().endswith("-NWIRP"):
            sh.text_frame.paragraphs[0].runs[0].text = f"{gfx}{vers}-NWIRP"
            sh.top = Pt(y1 + 2.2); sh.left = Pt(W) - sh.width
    prs.slide_height = Pt(y1 + 10.2)
    prs.save(dst)
    print(f"{dst.name}: {len(cols)} columns ({'variables' if var_cols else 'outcomes'}) x {len(rows)} rows, "
          f"scale {s:.2f}, {(y1 + 10.2) / 72:.2f} in tall")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("gfx_dir")
    ap.add_argument("--only", default="")
    ap.add_argument("--vers", default="a")
    ap.add_argument("--rows", default="none", choices=["none", "rule", "shade"], help="how each row is set apart")
    a = ap.parse_args()
    only = set(filter(None, a.only.split(",")))
    for gfx, variables in COMPOSITES.items():
        if not only or gfx in only:
            build(Path(a.gfx_dir), gfx, variables, a.vers, a.rows)
