"""NWIRP 2-2 figures that are boxes rather than charts, rebuilt as native PowerPoint shapes from the authors'
images (December 22, 2026): GFX 1195 and 1197 (heatmaps), 1209 (mosaic), 1229 (Sankey).

Usage:  python build_box_figures.py [--gfx C:/Users/Artist/Documents/HM-261214/NWIRP_2-02_Graphics] [--only 1209]

No data came with the images, so every value here was read from the image itself:
  - heatmaps: each cell's grey matched to the image's own color bar (ticks at 20, 30, 40). Check: column k
    counts every business that chose k actions k times, so each column total must divide by k; all do but
    one per figure (1195 column 5 reads 136, 1197 column 8 reads 196), each within a count or two.
  - mosaic: each rectangle's area within its cell; the authors' printed percentages are kept, and the
    rectangles they left unlabeled are computed from area.
  - Sankey: ribbon widths at both ends agree and come out as whole counts at 8.55 pixels per response.
Each figure's values also go to a workbook in charts-xlsx, with a Source sheet saying so.

Every word is native text (Arial 8 pt in the art); the legend is the house legend of GFX 1297b (rules,
LEGEND in Source Sans Pro Bold, entries in Source Sans Pro Light, 7.25 pt); colors are the guide palette.
The PNG is rendered from PowerPoint at 300 dpi.
"""
import argparse
import os
from pathlib import Path

from openpyxl import Workbook
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

from house_legend import BOTTOM_DY, COL_GAP, HEAD_DY, LABEL_DX, LEFT, PITCH, ROW1_DY, SIZE, SPACING, SWATCH, \
    text_width

ap = argparse.ArgumentParser()
ap.add_argument("--gfx", default="C:/Users/Artist/Documents/HM-261214/NWIRP_2-02_Graphics")
ap.add_argument("--only", default="")
args = ap.parse_args()
GFX = Path(args.gfx)
ONLY = set(filter(None, args.only.split(",")))

W = 468.0
FONT, PT = "Arial", 8
NAVY, TAWNY, SHAM, PICTON, CLARET, HARVEST = "1A3C8F", "E87A30", "2AB58E", "7CC5EE", "B8335A", "F0B840"
LOW, HIGH = (0xB8, 0x33, 0x5A), (0xF8, 0xEB, 0xEF)      # Claret Soft -> 90 % tint, as GFX 1371


def ramp(t):
    """t = 0 lightest, 1 darkest."""
    t = max(0.0, min(1.0, t))
    return "".join(f"{round(b + (a - b) * t):02X}" for a, b in zip(LOW, HIGH))


def lum(h):
    c = [int(h[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    c = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in c]
    return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2]


def ink_for(fill):
    """White or black, whichever contrasts more (always at least 4.5:1 on these fills)."""
    return "FFFFFF" if (1.05 / (lum(fill) + 0.05)) >= ((lum(fill) + 0.05) / 0.05) else "000000"


def no_style(shape):
    st = shape._element.find(qn("p:style"))
    if st is not None:
        shape._element.remove(st)


class Fig:
    def __init__(self, name):
        self.name = name
        self.prs = Presentation()
        self.prs.slide_width = Pt(W)
        self.s = self.prs.slides.add_slide(self.prs.slide_layouts[6])

    def rect(self, x, y, w, h, fill, line=None, alpha=None, name=None):
        r = self.s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
        no_style(r)
        r.fill.solid(); r.fill.fore_color.rgb = RGBColor.from_string(fill)
        if alpha is not None:
            set_alpha(r, alpha)
        if line:
            r.line.color.rgb = RGBColor.from_string(line); r.line.width = Pt(0.75)
        else:
            r.line.fill.background()
        if name:
            r.name = name
        return r

    def text(self, x, y, w, h, s, align="c", color="000000", size=PT, font=FONT, bold=False, spacing=0,
             anchor=MSO_ANCHOR.MIDDLE, wrap=False):
        tb = self.s.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
        tf = tb.text_frame
        tf.word_wrap = wrap
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = anchor
        for k, line in enumerate(s.split("\n")):
            p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
            p.alignment = {"c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT, "l": PP_ALIGN.LEFT}[align]
            r = p.add_run(); r.text = line
            f = r.font; f.name = font; f.size = Pt(size); f.bold = bold; f.color.rgb = RGBColor.from_string(color)
            if spacing:
                r._r.get_or_add_rPr().set("spc", str(int(spacing * 100)))
        return tb

    def rule(self, y):
        c = self.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(0), Pt(y), Pt(W), Pt(y))
        no_style(c)
        c.line.color.rgb = RGBColor(0, 0, 0); c.line.width = Pt(0.25)
        c.name = "Legend rule"

    def legend(self, y0, items, subhead=None):
        """The 1297b house legend under the art; returns the y of its bottom rule."""
        self.rule(y0)
        h = SIZE * 1.3
        tb = self.text(LEFT, y0 + HEAD_DY - h / 2, 300, h, "LEGEND", "l", size=SIZE, font="Source Sans Pro",
                       bold=True, spacing=SPACING)
        tb.name = "LEGEND"
        if subhead:
            r = tb.text_frame.paragraphs[0].add_run(); r.text = "  |  " + subhead
            r.font.name = "Source Sans Pro Semibold"; r.font.size = Pt(SIZE); r.font.color.rgb = RGBColor(0, 0, 0)
        widths = [LABEL_DX + text_width(t, "Light") for t, _ in items]
        for cols in range(len(items), 0, -1):
            colw = [max(widths[k] for k in range(c, len(items), cols)) for c in range(cols)]
            if sum(colw) + COL_GAP * (cols - 1) <= W - LEFT:
                break
        xs = [LEFT]
        for c in range(1, cols):
            xs.append(xs[-1] + colw[c - 1] + COL_GAP)
        rows = -(-len(items) // cols)
        for k, (label, color) in enumerate(items):
            x, y = xs[k % cols], y0 + ROW1_DY + (k // cols) * PITCH
            sw = self.s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(x), Pt(y - SWATCH / 2), Pt(SWATCH),
                                         Pt(SWATCH))
            no_style(sw)
            sw.adjustments[0] = 0.32383
            sw.fill.solid(); sw.fill.fore_color.rgb = RGBColor.from_string(color); sw.line.fill.background()
            self.text(x + LABEL_DX, y - h / 2, text_width(label, "Light") + 6, h, label, "l", size=SIZE,
                      font="Source Sans Pro Light")
        y1 = y0 + ROW1_DY + (rows - 1) * PITCH + BOTTOM_DY
        self.rule(y1)
        return y1

    def note(self, y, s):
        """A note under the legend, in the legend's type; returns the new bottom."""
        h = SIZE * 1.3
        self.text(LEFT, y + 2, W - LEFT - 4, h, s, "l", size=SIZE, font="Source Sans Pro Light")
        return y + 2 + h

    def save(self, bottom):
        tb = self.text(W - 60, bottom + 2.2, 60, 8, self.name, "r", size=6)
        tb.name = "Source number"
        self.prs.slide_height = Pt(bottom + 10.2)
        out = GFX / "ppt" / f"{self.name}.pptx"
        self.prs.save(out)
        render(out, GFX / "png" / f"{self.name}.png")
        print(f"{self.name}: {W:.0f} x {bottom + 10.2:.0f} pt")


def set_alpha(shape, alpha):
    """Fill opacity, 0-1 (python-pptx has no API for it)."""
    clr = shape.fill._xPr.find(qn("a:solidFill"))[0]
    a = clr.makeelement(qn("a:alpha"), {"val": str(int(alpha * 100000))})
    clr.append(a)


def render(pptx, png):
    import win32com.client as win32
    app = win32.Dispatch("PowerPoint.Application")
    pres = app.Presentations.Open(str(pptx), True, False, False)
    try:
        w, h = pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight
        pres.Slides(1).Export(str(png), "PNG", int(w / 72 * 300), int(h / 72 * 300))
    finally:
        pres.Close()


def workbook(name, header, rows, source):
    wb = Workbook()
    ws = wb.active; ws.title = "Data"
    ws.append(header)
    for r in rows:
        ws.append(r)
    wb.create_sheet("Source")["A1"] = source
    wb.save(GFX / "charts-xlsx" / name)


SRC = ("Source: values read from the authors' image of {} (NWIRP_2-02_Chapter-0{}, HM-261214); {}. Replace with "
       "the authors' data when it arrives.")


# ---- Heatmaps -------------------------------------------------------------------------------------------
def heatmap(name, fig, chapter, rows, grid, blank_cols, note):
    ncol = len(grid[0])
    workbook(f"fig{fig}_joint-distribution.xlsx", ["Action"] + [str(k) for k in range(1, ncol + 1)],
             [[r] + g for r, g in zip(rows, grid)], SRC.format("Figure " + fig, chapter, note))
    f = Fig(name)
    lab_w, gap, rh = 118.0, 1.5, 13.0
    cw = (W - lab_w - 2) / ncol
    vmax = 40.0
    for i, (label, vals) in enumerate(zip(rows, grid)):
        y = i * rh
        f.text(0, y, lab_w - 5, rh, label, "r")
        for j, v in enumerate(vals):
            if j + 1 in blank_cols:
                continue
            fill = ramp(v / vmax)
            x = lab_w + j * cw
            f.rect(x + gap / 2, y + gap / 2, cw - gap, rh - gap, fill)
            if v:
                f.text(x, y, cw, rh, str(v), color=ink_for(fill), size=7)
    yb = len(rows) * rh
    for j in range(ncol):
        f.text(lab_w + j * cw, yb + 1, cw, 10, str(j + 1))
    f.text(lab_w, yb + 12, ncol * cw, 10, "Total Number of Actions Selected")
    items = [(str(v), ramp(v / vmax)) for v in (0, 10, 20, 30, 40)]
    f.save(f.legend(yb + 26, items, "Number of Businesses"))


# Figure 6-1 (GFX 1195): preparedness actions x total number selected (1-17); nobody chose 16
PREP = ["Weather watches and warnings", "Board up windows", "Back up documents", "Communicate plans",
        "Disaster information", "Elevate inventory", "Risk assessment", "Disaster recovery plan",
        "Emergency action plan", "Disaster responsibilities", "Cash reserves", "Meetings and trainings",
        "Emergency management drills", "Telework readiness", "Increase inventory", "Structural assessment",
        "Temporary location"]
G1195 = [
    [3, 10, 25, 22, 23, 41, 27, 34, 30, 24, 28, 14, 22, 11, 10, 0, 2],
    [7, 10, 22, 26, 14, 27, 26, 31, 24, 18, 26, 11, 18, 9, 9, 0, 2],
    [1, 3, 14, 15, 11, 29, 21, 28, 26, 25, 23, 15, 21, 11, 9, 0, 2],
    [0, 1, 12, 4, 13, 27, 21, 28, 28, 28, 26, 15, 22, 11, 9, 0, 2],
    [0, 5, 6, 13, 9, 24, 24, 34, 20, 27, 27, 14, 21, 10, 10, 0, 2],
    [0, 2, 22, 15, 19, 29, 14, 27, 18, 17, 18, 10, 22, 10, 9, 0, 2],
    [1, 1, 6, 7, 8, 25, 19, 25, 19, 21, 20, 13, 21, 10, 9, 0, 2],
    [1, 1, 3, 3, 4, 14, 15, 22, 20, 22, 24, 14, 22, 10, 10, 0, 2],
    [0, 1, 3, 2, 7, 7, 13, 21, 16, 22, 24, 15, 20, 11, 10, 0, 2],
    [0, 1, 2, 4, 3, 12, 6, 19, 12, 18, 16, 13, 21, 10, 9, 0, 2],
    [0, 1, 8, 5, 5, 13, 10, 16, 19, 12, 15, 7, 13, 7, 10, 0, 2],
    [0, 0, 0, 3, 4, 6, 4, 8, 8, 20, 17, 11, 18, 10, 6, 0, 2],
    [0, 0, 0, 0, 1, 3, 7, 7, 13, 10, 13, 9, 15, 9, 10, 0, 2],
    [0, 1, 1, 2, 6, 4, 6, 7, 12, 12, 10, 5, 14, 7, 8, 0, 2],
    [1, 2, 1, 3, 3, 7, 10, 6, 7, 11, 11, 6, 14, 6, 7, 0, 2],
    [0, 0, 1, 2, 2, 4, 5, 11, 3, 7, 7, 8, 7, 5, 10, 0, 2],
    [0, 1, 3, 2, 3, 4, 3, 4, 4, 6, 14, 0, 8, 7, 5, 0, 2]]
# Figure 6-3 (GFX 1197): response strategies x total number selected (1-13)
RESP = ["Managed employee well-being", "Employed inventories", "Improvised", "Reduced goods and services",
        "New supplier", "Replaced resources", "Brought on-line", "Exchanged or shared", "Renegotiated", "Teleworked",
        "Reduced salaries", "Pooled resources", "Laid off workforce", "Temporary location", "Sold assets"]
G1197 = [
    [12, 24, 29, 42, 42, 39, 33, 18, 13, 9, 5, 4, 1],
    [15, 20, 32, 37, 39, 34, 34, 19, 13, 8, 5, 4, 1],
    [4, 8, 22, 23, 34, 40, 33, 19, 13, 9, 5, 4, 1],
    [2, 12, 24, 18, 27, 24, 20, 14, 8, 8, 5, 4, 1],
    [1, 1, 9, 20, 32, 28, 23, 14, 10, 8, 4, 4, 1],
    [0, 1, 5, 11, 16, 21, 17, 17, 9, 7, 5, 4, 1],
    [1, 5, 4, 11, 15, 19, 19, 11, 11, 7, 5, 4, 1],
    [0, 2, 7, 8, 21, 18, 20, 9, 8, 7, 5, 4, 1],
    [3, 2, 9, 7, 12, 15, 21, 12, 10, 7, 4, 4, 1],
    [3, 2, 9, 11, 7, 11, 9, 10, 5, 3, 2, 2, 1],
    [3, 2, 10, 7, 9, 8, 12, 6, 4, 4, 1, 2, 1],
    [0, 2, 2, 2, 10, 11, 13, 7, 8, 7, 3, 3, 0],
    [2, 1, 7, 9, 6, 8, 10, 10, 1, 0, 1, 2, 1],
    [2, 4, 5, 6, 9, 3, 9, 7, 3, 4, 3, 2, 0],
    [0, 2, 0, 0, 1, 3, 7, 3, 1, 2, 2, 1, 1]]

# ---- Mosaic (GFX 1209): No / Yes / N/A per action and sector, rectangles laid out as in the original ----
SECT = ["Services", "Retail", "Construction and\nmanufacturing", "Other"]
ACTS = ["Brought on-line", "Improvised", "Replaced resources", "Teleworked", "Temporary location"]
# [No, Yes, N/A] percent; authors' printed values, the unlabeled ones (marked in comments) from area
MOS = [
    [[62, 26, 12], [75, 17, 8], [56, 39, 5], [54, 33, 13]],            # C&M N/A from area
    [[39, 47, 13], [45, 48, 7], [33, 59, 7], [46, 51, 2]],             # Services, Retail, Other N/A from area
    [[62, 27, 10], [62, 23, 16], [65, 26, 9], [56, 28, 15]],
    [[70, 22, 8], [79, 14, 7], [83, 7, 9], [74, 15, 10]],
    [[79, 16, 4], [93, 4, 2], [87, 9, 3], [85, 12, 2]]]                # Retail, C&M, Other Yes and N/A from area
# each cell and its rectangles in the image's pixels (left, top, right, bottom), measured from the image
MOS_PX = {
    (0, 0): ([159, 67, 299, 147], {"No": [159, 67, 245, 147], "Yes": [248, 94, 299, 147], "N/A": [248, 67, 299, 91]}),
    (0, 1): ([311, 67, 451, 147], {"No": [311, 67, 416, 147], "Yes": [418, 94, 451, 147], "N/A": [418, 67, 451, 91]}),
    (0, 2): ([463, 67, 603, 147], {"No": [463, 67, 539, 147], "Yes": [542, 78, 603, 147], "N/A": [542, 67, 603, 75]}),
    (0, 3): ([615, 67, 755, 147], {"No": [615, 67, 689, 147], "Yes": [692, 90, 755, 147], "N/A": [692, 67, 755, 88]}),
    (1, 0): ([159, 159, 299, 239], {"No": [159, 159, 279, 194], "Yes": [159, 197, 279, 239], "N/A": [282, 159, 299, 239]}),
    (1, 1): ([311, 159, 451, 239], {"No": [311, 159, 440, 196], "Yes": [311, 199, 440, 239], "N/A": [442, 159, 451, 239]}),
    (1, 2): ([463, 159, 603, 239], {"No": [547, 174, 603, 239], "Yes": [463, 159, 545, 239], "N/A": [547, 159, 603, 171]}),
    (1, 3): ([615, 159, 755, 239], {"No": [688, 164, 755, 239], "Yes": [615, 159, 685, 239], "N/A": [688, 159, 755, 161]}),
    (2, 0): ([159, 251, 299, 331], {"No": [159, 251, 245, 331], "Yes": [248, 274, 299, 331], "N/A": [247, 251, 299, 271]}),
    (2, 1): ([311, 251, 451, 331], {"No": [311, 251, 396, 331], "Yes": [399, 285, 451, 331], "N/A": [399, 251, 451, 282]}),
    (2, 2): ([463, 251, 603, 331], {"No": [463, 251, 553, 331], "Yes": [555, 273, 603, 331], "N/A": [555, 251, 603, 270]}),
    (2, 3): ([615, 251, 755, 331], {"No": [615, 251, 693, 331], "Yes": [695, 280, 755, 331], "N/A": [695, 251, 755, 277]}),
    (3, 0): ([159, 343, 299, 423], {"No": [159, 343, 256, 423], "Yes": [258, 365, 299, 423], "N/A": [258, 343, 299, 362]}),
    (3, 1): ([311, 343, 451, 423], {"No": [311, 343, 422, 423], "Yes": [424, 370, 451, 423], "N/A": [424, 343, 451, 368]}),
    (3, 2): ([463, 343, 603, 423], {"No": [463, 343, 579, 423], "Yes": [582, 343, 603, 377], "N/A": [582, 380, 603, 423]}),
    (3, 3): ([615, 343, 755, 423], {"No": [615, 343, 718, 423], "Yes": [721, 376, 755, 423], "N/A": [721, 343, 755, 373]}),
    (4, 0): ([159, 435, 299, 515], {"No": [159, 435, 270, 515], "Yes": [272, 453, 299, 515], "N/A": [272, 435, 299, 450]}),
    (4, 1): ([311, 435, 451, 515], {"No": [311, 435, 441, 515], "Yes": [444, 458, 451, 515], "N/A": [444, 435, 451, 456]}),
    (4, 2): ([463, 435, 603, 515], {"No": [463, 435, 584, 515], "Yes": [587, 458, 603, 515], "N/A": [587, 435, 603, 456]}),
    (4, 3): ([615, 435, 755, 515], {"No": [615, 435, 733, 515], "Yes": [736, 449, 755, 515], "N/A": [736, 435, 755, 446]}),
}


def mosaic(name):
    workbook("fig6-15_actions-by-sector.xlsx", ["Action", "Sector", "No (%)", "Yes (%)", "N/A (%)"],
             [[a, s.replace("\n", " ")] + MOS[i][j] for i, a in enumerate(ACTS) for j, s in enumerate(SECT)],
             SRC.format("Figure 6-15", "6_Empirical-Model.docx", "the authors' printed percentages; the rectangles "
                        "they left unlabeled computed from each rectangle's share of its cell"))
    f = Fig(name)
    lab_w, head_h, gap, rh = 92.0, 26.0, 6.0, 44.0
    cw = (W - lab_w - 3 * gap - 2) / 4
    colors = {"No": CLARET, "Yes": NAVY, "N/A": SHAM}
    for j, s in enumerate(SECT):
        f.text(lab_w + j * (cw + gap), 0, cw, head_h - 4, s, anchor=MSO_ANCHOR.BOTTOM)
    for i, a in enumerate(ACTS):
        y = head_h + i * (rh + gap)
        f.text(0, y, lab_w - 6, rh, a, "r")
        for j in range(4):
            (x0, y0, x1, y1), parts = MOS_PX[(i, j)]
            sx, sy = cw / (x1 - x0 + 1), rh / (y1 - y0 + 1)
            cx = lab_w + j * (cw + gap)
            for k, key in enumerate(["No", "Yes", "N/A"]):
                if key not in parts:
                    continue
                l, t, r, b = parts[key]
                # snap edges within 3 px of the cell edge to it, so the white seams are the only gaps
                l = x0 if l - x0 <= 3 else l
                t = y0 if t - y0 <= 3 else t
                r = x1 if x1 - r <= 3 else r
                b = y1 if y1 - b <= 3 else b
                rx, ry = cx + (l - x0) * sx, y + (t - y0) * sy
                rw, rhh = (r - l + 1) * sx, (b - t + 1) * sy
                f.rect(rx, ry, rw, rhh, colors[key], line="FFFFFF", name=f"{a} / {SECT[j]} / {key}")
                label = f"{MOS[i][j][k]} %"
                size = PT if rw >= 24 else 7                      # the authors set narrow ones smaller too
                if rw >= len(label) * size * 0.5 + 2 and rhh >= size + 1.5:
                    f.text(rx, ry, rw, rhh, label, color=ink_for(colors[key]), size=size)
    bottom = head_h + 5 * rh + 4 * gap
    y1 = f.legend(bottom + 4, [("No", CLARET), ("Yes", NAVY), ("N/A", SHAM)], "Action Taken")
    f.save(f.note(y1, "Percentages may not sum to 100 because of rounding."))


# ---- Sankey (GFX 1229): coded responses from each theme to each preparedness outcome -------------------
SOURCES = ["Disruption planning", "Preparedness limitations", "Recovery learning", "Reconfiguring resources",
           "Emergency readiness"]
TARGETS = [("Not prepared", CLARET), ("Prepared", HARVEST), ("Better prepared", SHAM)]
FLOWS = [[2, 6, 8], [3, 5, 3], [0, 4, 9], [0, 0, 4], [0, 0, 6]]     # rows: sources; columns: targets


def ribbon(f, xa, ya0, ya1, xb, yb0, yb1, color, steps=24):
    """A band from (xa, ya0..ya1) to (xb, yb0..yb1), edges as smooth S-curves."""
    def curve(y0, y1):
        pts = []
        for k in range(steps + 1):
            t = k / steps
            s = t * t * (3 - 2 * t)                    # smoothstep
            pts.append((xa + (xb - xa) * t, y0 + (y1 - y0) * s))
        return pts
    top, bot = curve(ya0, yb0), curve(ya1, yb1)
    pts = top + bot[::-1]
    fb = f.s.shapes.build_freeform(Pt(pts[0][0]), Pt(pts[0][1]), scale=1.0)
    fb.add_line_segments([(Pt(x), Pt(y)) for x, y in pts[1:]], close=True)
    shp = fb.convert_to_shape()
    no_style(shp)
    shp.fill.solid(); shp.fill.fore_color.rgb = RGBColor.from_string(color); set_alpha(shp, 0.45)
    shp.line.fill.background()
    return shp


def sankey(name):
    workbook("fig8-10_resilience-themes.xlsx", ["Theme"] + [t for t, _ in TARGETS],
             [[s] + r for s, r in zip(SOURCES, FLOWS)],
             SRC.format("Figure 8-10", "8_Transportation-Results.docx", "ribbon widths, equal at both ends, come out "
                        "as whole counts at 8.55 pixels per coded response (50 in all)"))
    f = Fig(name)
    unit, gap, top = 4.4, 7.0, 4.0
    xl, xr, bw = 124.0, 352.0, 5.0
    # left nodes
    ly, y = [], top
    for s, row in zip(SOURCES, FLOWS):
        hgt = sum(row) * unit
        ly.append(y)
        f.rect(xl, y, bw, hgt, NAVY, name=s)
        f.text(0, y, xl - 5, hgt, s, "r")
        y += hgt + gap
    left_h = y - gap - top
    # right nodes, centered on the left column's height
    tot = [sum(r[t] for r in FLOWS) for t in range(3)]
    right_h = sum(tot) * unit + 2 * gap * 2.2
    ry, y = [], top + (left_h - right_h) / 2
    for (t, col), n in zip(TARGETS, tot):
        ry.append(y)
        f.rect(xr, y, bw, n * unit, col, name=t)
        f.text(xr + bw + 5, y, 110, n * unit, t, "l")
        y += n * unit + gap * 2.2
    # ribbons: leave each source in target order, arrive at each target in source order
    lcur, rcur = list(ly), list(ry)
    starts = {}
    for i, row in enumerate(FLOWS):
        for t, n in enumerate(row):
            if n:
                starts[(i, t)] = lcur[i]; lcur[i] += n * unit
    for t in range(3):
        for i, row in enumerate(FLOWS):
            n = row[t]
            if not n:
                continue
            b0 = rcur[t]; rcur[t] += n * unit
            a0 = starts[(i, t)]
            ribbon(f, xl + bw, a0, a0 + n * unit, xr, b0, b0 + n * unit, TARGETS[t][1])
    bottom = top + max(left_h, right_h)
    f.save(f.legend(bottom + 6, [(t, c) for t, c in TARGETS], "Preparedness after Hurricane Maria"))


# ---- Data structure diagram (GFX 1212, Figure 7-1): interview excerpts -> first- and second-order constructs ---
# In the house diagram style of GFX 1223-1228 (build_diagram_figures.py): Source Sans Pro, title bars
# Resolution Blue, construct boxes its tint with white bold text, excerpt boxes on the 80 % tint, connectors
# #9D9D9D. The excerpts are verbatim from the image, interview codes and all (quotes are never edited); they
# are set 7 pt italic, as the authors set them small, so the figure stays under a page.
BLUE, TINT, LIGHT, CONNECT, DINK = "00257A", "335195", "D6DCEA", "9D9D9D", "333333"
SSP_DIR = Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts"
QUOTES = [
    ["… the office we used…was damaged heavily…where we do the mechanical work, car parking… it lost the roof, "
     "part of the roof…the street was flooded, and so water got inside the offices… (125-_ 0:03:40)",
     "…we are neighbors with a dealership…and the roof of the dealership blew, and it broke our glass windows… The "
     "entire roofing of our office came down. When I came into the office the day after Maria, it was in shambles. "
     "Thank God it was just the roofing. Very minimal damage, waterwise, to our desks and equipment, so it was just "
     "a matter of picking up the debris to allow our employees to come in and safely work. (156_0:01:35)"],
    ["…one of the structures that was holding the cars was hit so hard by the wind that the structure went up and "
     "down and fell on top of the cars, destroying all the glass windows and those parts. (124_ 0:01:14)",
     "…the entire roof was damaged, but we carried on working, because we had to start cleaning, gathering things, "
     "accounting for the products that had been damaged…. the cost for the repair of all the offices and warehouses "
     "was high… also, a lot of damaged merchandise…But we never stopped working after the hurricane. We never "
     "stopped working. (126_ 0:03:41-0:06:32)"],
    ["employees who could not return to their jobs because they were dealing with personal situations caused by the "
     "effect of the hurricane on their homes or on their immediate families. (161_0:07:27)",
     "… since gas stations in general had run out of fuel, then people could not arrive at work. They had to go and "
     "make lines in gas stations to get fuel for their vehicles and therefore be able to go to work. (165_0:04:35)",
     "We have employees who went almost a year without electricity in their homes. The average was three to six "
     "months without power to their homes…. So yes, it was very challenging to still be able to go to work every day "
     "in the same frame of mind when you are dealing with so many situations when you get home. (161_0:20:40-0:20:50)"],
    ["… There weren't enough truckers in Puerto Rico to get all the freight out of the port to deliver to the "
     "customers…. obviously, there's enough truckers to deliver the cargo that comes in on a weekly basis plus maybe "
     "ten or 15%, but not 40% or 35%. So, when that happens, they can do it for a period of, you know, a week, two "
     "weeks, three weeks, but after that, you know, you've got truckers that were working 7 days a week, 12-hour "
     "days, so, very tough (142_0:20:35)",
     "…we lost five employees because many people could not bear the situation emotionally or at home and there "
     "were people who had needs and limitations much greater than those of the company as such. (124_0:10:59)"],
    ["The second most complicated point was lack of access on the roads to the areas where we were going to deliver "
     "the merchandise or to provide services to our clients, because on many of them, the accesses to reach our "
     "clients were affected. The roads were blocked, the bridges… Bridges had disappeared…124_ 0:02:44",
     "…the roads were obviously trashed; there were sticks in the middle, many poles fell down… (134_ 0:00:45)",
     "Many truckers couldn't get to the dock to pick up containers because they couldn't leave their houses since "
     "the road was blocked with debris or flooded (157_0:01:22)"],
    ["… what affected the company the most was, obviously, the lack of electricity…the entire island didn’t have "
     "internet, electricity, or drinking water, which limited the ability to work in the offices, and so on…We did "
     "not have any kind of communication; neither phone nor internet, we couldn't see anything, everything had to be "
     "done manually to communicate… we didn’t have running water, so the offices could not be open for employees and "
     "others, because there were no restrooms. (134_ 0:00:45 - 0:02:14)",
     "The problem, obviously, was with the energy because the fuel was not accessible all the time. It was a "
     "challenge for us, finding fuel with different suppliers, obviously to supply our employees, but also to supply "
     "our generator, which uses diesel. That was the challenge. That was practically a daily issue. (126_0:17:12)",
     "Communications. Yes, because a lot of phone lines and antennas were down, and communication was difficult. "
     "(127_0:01:18)"],
]
# first-order constructs fed by each excerpt box (the last box feeds two, from its upper and lower parts)
FIRST = [["Building Damage"], ["Damage to Contents and Merchandise"], ["Employee Basic Needs"],
         ["Employee Well-Being"], ["Transportation Systems"], ["Power Systems", "Communications"]]
SECOND = [("Physical Damages", [0, 1]), ("Non-Physical Damages", [2, 3]),
          ("Disruptions in Critical Infrastructure", [4, 5])]


def wrap(s, width, face, size):
    from PIL import ImageFont
    font = ImageFont.truetype(str(SSP_DIR / f"SourceSansPro-{face}.otf"), int(size * 100))
    lines, cur = [], ""
    for word in s.split(" "):
        trial = (cur + " " + word).strip()
        if font.getlength(trial) / 100 <= width or not cur:
            cur = trial
        else:
            lines.append(cur); cur = word
    lines.append(cur)
    return lines


def dbox(f, x, y, w, h, fill, paras, color, size=8, bold=False, italic=False, align=PP_ALIGN.CENTER, after=0):
    r = f.s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    no_style(r)
    r.adjustments[0] = 2.0 / min(w, h)
    r.fill.solid(); r.fill.fore_color.rgb = RGBColor.from_string(fill); r.line.fill.background()
    tf = r.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Pt(5); tf.margin_top = tf.margin_bottom = Pt(3)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for k, s in enumerate(paras):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = align
        if after and k < len(paras) - 1:
            p.space_after = Pt(after)
        run = p.add_run(); run.text = s
        fo = run.font; fo.name = "Source Sans Pro"; fo.size = Pt(size); fo.bold = bold; fo.italic = italic
        fo.color.rgb = RGBColor.from_string(color)
    return r


def connector(f, x1, y1, x2, y2, arrow=True, dash=False):
    c = f.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(x1), Pt(y1), Pt(x2), Pt(y2))
    no_style(c)
    c.line.color.rgb = RGBColor.from_string(CONNECT); c.line.width = Pt(1 if arrow else 0.75)
    ln = c.line._get_or_add_ln()
    if dash:
        ln.append(ln.makeelement(qn("a:prstDash"), {"val": "dash"}))
    if arrow:
        ln.append(ln.makeelement(qn("a:tailEnd"), {"type": "triangle", "w": "med", "len": "med"}))
    return c


def structure(name):
    f = Fig(name)
    qw, gap, fw = 274.0, 16.0, 92.0
    sw = W - qw - fw - 2 * gap
    fx, sx = qw + gap, qw + fw + 2 * gap
    bar = 18.0
    for x, w, t in [(0, qw, "Raw Data"), (fx, fw, "First-Order Constructs"), (sx, sw, "Second-Order Constructs")]:
        dbox(f, x, 0, w, bar, BLUE, [t], "FFFFFF", bold=True)
    size, lead, after, vgap = 7.0, 8.4, 3.0, 5.0
    y = bar + 6
    qbox, firsts = [], []
    for quotes in QUOTES:
        n = sum(len(wrap(q, qw - 10, "It", size)) for q in quotes)
        h = n * lead + after * (len(quotes) - 1) + 8
        dbox(f, 0, y, qw, h, LIGHT, quotes, DINK, size=size, italic=True, align=PP_ALIGN.LEFT, after=after)
        qbox.append((y, h))
        y += h + vgap
    bottom = y - vgap
    for (qy, qh), names in zip(qbox, FIRST):
        ys = []
        for k, nm in enumerate(names):
            lines = len(wrap(nm, fw - 10, "Bold", 8))
            bh = lines * 10 + 8
            cy = qy + qh * (k + 1) / (len(names) + 1)
            dbox(f, fx, cy - bh / 2, fw, bh, TINT, [nm], "FFFFFF", bold=True)
            connector(f, qw, cy, fx, cy)
            ys.append((cy, bh))
        firsts.append(ys)
    for title, idx in SECOND:
        pts = [c for i in idx for c in firsts[i]]
        cy = (pts[0][0] + pts[-1][0]) / 2
        lines = len(wrap(title, sw - 10, "Bold", 8))
        bh = lines * 10 + 10
        dbox(f, sx, cy - bh / 2, sw, bh, BLUE, [title], "FFFFFF", bold=True)
        for py, _ in pts:
            connector(f, fx + fw, py, sx, cy + (py - cy) * 0.35)
    for x in (qw + gap / 2, fx + fw + gap / 2):                    # the authors' dashed column rules
        connector(f, x, bar + 2, x, bottom, arrow=False, dash=True)
    f.save(bottom + 2)


if __name__ == "__main__":
    os.makedirs(GFX / "charts-xlsx", exist_ok=True)
    jobs = {
        "1195": lambda: heatmap("1195a-NWIRP", "6-1", "6_Empirical-Model.docx", PREP, G1195, {16},
                                "each cell's grey matched to the image's color bar; nobody chose 16 actions. Column "
                                "totals divide by their column number except column 5 (136), so one cell there is "
                                "off by about 1"),
        "1197": lambda: heatmap("1197a-NWIRP", "6-3", "6_Empirical-Model.docx", RESP, G1197, set(),
                                "each cell's grey matched to the image's color bar. Column totals divide by their "
                                "column number except column 8 (196), so a cell there is off by a few"),
        "1209": lambda: mosaic("1209a-NWIRP"),
        "1229": lambda: sankey("1229a-NWIRP"),
        "1212": lambda: structure("1212a-NWIRP"),
    }
    for g, job in jobs.items():
        if not ONLY or g in ONLY:
            job()
