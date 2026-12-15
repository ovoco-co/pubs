"""NWIRP 2-2 Chapter 8 concept diagrams (GFX 1223-1228) as native PowerPoint shapes in the house diagram style.

Usage:  python build_diagram_figures.py [--gfx C:/Users/Artist/Documents/HM-261214/NWIRP_2-02_Graphics]
Writes ppt/<gfx>a-NWIRP.pptx (render the PNG from PowerPoint at 300 dpi, as Build-GfxChartDecks.ps1 does).

The authors drew these as Word text boxes, whose labels overflow their boxes. The text is theirs, read
from the text boxes of the chapter as delivered on December 14, 2026, with only these changes: acronyms
spelled out (HM, EM, HRM - the chapter's own "Human Resources"), "Wellbeing" as "Well-Being",
"Cross-Trained", "and" for "&", and "for" restored in "Increased demand for ...".

Style follows GFX 1230c (NWIRP 2-1): Source Sans Pro 8 pt; title bars Resolution Blue #00257A and category
boxes its tint #335195, both with white bold text; item boxes on the 80 % tint of #335195 with #333333
text; small rounded corners; connectors #9D9D9D, 1 pt; source number Source Sans Pro 6 pt #4A4A4A.
"""
import argparse
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt
from lxml import etree

ap = argparse.ArgumentParser()
ap.add_argument("--gfx", default="C:/Users/Artist/Documents/HM-261214/NWIRP_2-02_Graphics")
args = ap.parse_args()
OUT = args.gfx.rstrip("/\\") + "/ppt/"

W = 468.0
FONT, PT = "Source Sans Pro", 8
BLUE, TINT, LIGHT = "00257A", "335195", "D6DCEA"      # LIGHT = #335195 at 80 % tint
WHITE, INK, GRAY, CONNECT = "FFFFFF", "333333", "4A4A4A", "9D9D9D"
LINE_H = 10.0          # one 8 pt line
PAD = 5.0              # text inset in a box
GAP = 4.0              # between boxes
BAR_H = 20.0           # title bar
RADIUS = 2.0           # corner radius, pt
STRIP = 10.0           # room under the art for the source number


class Slide:
    def __init__(self):
        self.prs = Presentation()
        self.prs.slide_width = Pt(W)
        self.s = self.prs.slides.add_slide(self.prs.slide_layouts[6])

    def box(self, x, y, w, h, fill, lines, color, bold_first=True, bold_all=False, align=PP_ALIGN.LEFT):
        r = self.s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
        st = r._element.find(qn("p:style"))
        if st is not None:
            r._element.remove(st)
        r.adjustments[0] = RADIUS / min(w, h)
        r.fill.solid(); r.fill.fore_color.rgb = RGBColor.from_string(fill)
        r.line.fill.background()
        tf = r.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = Pt(PAD); tf.margin_top = tf.margin_bottom = Pt(PAD - 2)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        for i, s in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            run = p.add_run(); run.text = s
            f = run.font; f.name = FONT; f.size = Pt(PT); f.color.rgb = RGBColor.from_string(color)
            f.bold = bold_all or (bold_first and i == 0)
        return r

    def arrow(self, x1, y, x2):
        c = self.s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(x1), Pt(y), Pt(x2), Pt(y))
        st = c._element.find(qn("p:style"))
        if st is not None:
            c._element.remove(st)
        c.line.color.rgb = RGBColor.from_string(CONNECT); c.line.width = Pt(1)
        ln = c.line._get_or_add_ln()
        ln.append(etree.SubElement(ln, qn("a:tailEnd"), type="triangle", w="med", len="med"))

    def save(self, name, h):
        self.prs.slide_height = Pt(h + STRIP)
        tb = self.s.shapes.add_textbox(Pt(W - 60), Pt(h + 2), Pt(60), Pt(7.2))
        tf = tb.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.RIGHT
        r = p.add_run(); r.text = name
        r.font.name = FONT; r.font.size = Pt(6); r.font.color.rgb = RGBColor.from_string(GRAY)
        tb.name = "Source number"
        self.prs.save(OUT + f"{name}.pptx")
        print(f"{name}  {W:.0f} x {h + STRIP:.0f} pt")


def lines_h(n):
    return n * LINE_H + 2 * (PAD - 2)


CHAR_W = 4.1           # average Source Sans Pro character at 8 pt (bold runs a little wider), for wrapping


def wrapped(texts, width):
    """Lines the texts take in a box this wide, each wrapping on its own."""
    per = (width - 2 * PAD) / CHAR_W
    return sum(max(1, -(-len(t) // int(per))) for t in texts)


def table(gfx, title, rows, cat_w=160.0):
    """Title bar over rows of [category box | items box]."""
    sl = Slide()
    sl.box(0, 0, W, BAR_H, BLUE, [title], WHITE, bold_all=True, align=PP_ALIGN.CENTER)
    y = BAR_H + GAP
    for cat, items in rows:
        h = max(lines_h(wrapped(items, W - cat_w - GAP)), lines_h(wrapped([cat], cat_w)), lines_h(1) + 6)
        sl.box(0, y, cat_w, h, TINT, [cat], WHITE, bold_all=True)
        sl.box(cat_w + GAP, y, W - cat_w - GAP, h, LIGHT, items, INK, bold_first=False)
        y += h + GAP
    sl.save(f"{gfx}a-NWIRP", y - GAP)


def panel(sl, x, w, title, boxes, y0=0.0):
    """A title bar over stacked boxes, each a bold heading and its items. Returns the bottom edge."""
    sl.box(x, y0, w, BAR_H, BLUE, [title], WHITE, bold_all=True, align=PP_ALIGN.CENTER)
    y = y0 + BAR_H + GAP
    for head, items in boxes:
        h = lines_h(wrapped([head] + items, w))
        sl.box(x, y, w, h, LIGHT, [head] + items, INK)
        y += h + GAP
    return y - GAP


# GFX 1223, Figure 8-4: two panels joined by an arrow
sl = Slide()
pw = (W - 36) / 2
b1 = panel(sl, 0, pw, "Hurricane Maria Damages, Disruptions and Other", [
    ("Physical Damages", ["Roof Damages, Damages to Contents and Merchandise"]),
    ("Non-Physical Damages", ["Employee Basic Needs, Employee Well-Being"]),
    ("Disruptions in Critical Infrastructure", ["Transportation Systems, Power Systems, Communications and Water"])])
b2 = panel(sl, W - pw, pw, "Effect on Business Operations and Recovery", [
    ("Internal Processes and Operations", ["Internal Communications to Execute Plans",
                                          "Inefficiencies (Manual Work/Rework)", "Employee Productivity",
                                          "Employee Shortages", "Increased Costs"]),
    ("External/Supply Chain Processes", ["Movement of Goods/Supply Chain Flows", "Demand and Supply Issues"])])
sl.arrow(pw + 6, max(b1, b2) / 2 + BAR_H / 2, W - pw - 6)
sl.save("1223a-NWIRP", max(b1, b2))

# GFX 1224, Figure 8-5: one title over two side-by-side boxes
sl = Slide()
sl.box(0, 0, W, BAR_H, BLUE, ["Exacerbating Conditions: Moderating Factors"], WHITE, bold_all=True,
       align=PP_ALIGN.CENTER)
cols = [("Characteristics of Post-Disaster Environments",
         ["Increased Demand for Emergency Management Supplies and Reconstruction Materials",
          "Limited Storing Capacity"]),
        ("Vulnerabilities of Island Economies", ["Limited Entry Points", "Port Dependencies"])]
cw = (W - GAP) / 2
h = max(lines_h(wrapped([hd] + it, cw)) for hd, it in cols)
for i, (head, items) in enumerate(cols):
    sl.box(i * (cw + GAP), BAR_H + GAP, cw, h, LIGHT, [head] + items, INK)
sl.save("1224a-NWIRP", BAR_H + GAP + h)

table("1225", "Response Strategies", [
    ("Human Resources Emergency Responses", ["Managing Employee Well-Being", "Adjusting Working Arrangements"]),
    ("Resource Reconfiguration Strategies", ["Resourceful Strategies", "Resource Acquisition Strategies"]),
    ("Reactive Strategies", ["Improvisation"])])
table("1226", "Preparedness Strategies", [
    ("Limitations of Preparedness", ["Unpredictability of Event", "Dependencies"]),
    ("Planning Strategies", ["Redundancies", "Protection of Assets", "Formalization",
                             "Human Resources Emergency Preparedness"])])
table("1227", "Facilitators and Inhibitors of Recovery", [
    ("Institutional Responses", ["Inter-sectoral Collaborations", "Government Speed and Flexibility"]),
    ("Institutional Preparedness", ["Emergency Management Resources in Place", "Specialized Capabilities",
                                    "Regulations"]),
    ("Insurance", ["Availability of Staff", "Inspections and Claim Processes", "Loss Calculation"]),
    ("Social Capital", ["Supply Chain Relations", "Employee Commitment", "Reliance on Out-of-Region Stakeholders"])])
table("1228", "Learning and Resilience", [
    ("Alternate Systems", ["Redundant Systems", "Alternate Routes and Locations"]),
    ("Investments in Critical Business Assets", ["Protecting and Securing Physical Assets",
                                                 "Reducing System Dependencies"]),
    ("Emergency Management Planning and Business Continuity", ["Cross-Trained Personnel",
                                                              "Emergency Management Employee Preparedness"])])
