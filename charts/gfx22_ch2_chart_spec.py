"""Write the spec and workbooks for NWIRP 2-2 Figures 2-1 to 2-4 (GFX 1393-1396), read by Build-GfxChartDecks.ps1.

Usage:  python gfx22_ch2_chart_spec.py <chapter-02.docx> [--gfx C:/Users/Artist/Documents/HM-261228/NWIRP_2-2_Graphics]
                                       [--out chart_spec_2-2_ch2.json]

The four are Word charts in NWIRP_2-02_Chapter-02_Literature-Review.docx (SharePoint In-Progress folder,
Dec 29, 2026). The values are read here straight from its chart parts (chart1-4.xml), never retyped. Asked for by the
editor on Dec 29, 2026.

Changes from the authors' charts, all to charts/chart-styling-guide.md: 2-1 is one line per fiscal year (a
quantity over time is a line, not 48 bars), and its empty 2019-20 series (all zeros) is left out; the four
event points are markers on the line, named in the legend; the typo "Afer" is fixed and legend names are in
sentence case; the chart titles go to the caption. Colors: Claret for Hurricane Maria (the guide's
assignment), Navy for the main series.
"""
import argparse, datetime, json, os, zipfile
from lxml import etree
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference

ap = argparse.ArgumentParser()
ap.add_argument("docx")
ap.add_argument("--gfx", default="C:/Users/Artist/Documents/HM-261228/NWIRP_2-2_Graphics")
ap.add_argument("--out", default="chart_spec_2-2_ch2.json")
args = ap.parse_args()
D = args.gfx.rstrip("/\\") + "/"
os.makedirs(D + "charts-xlsx", exist_ok=True)

NAVY, TAWNY, SHAM, PICTON, CLARET, HARVEST, MULB = "1A3C8F", "E87A30", "2AB58E", "7CC5EE", "B8335A", "F0B840", "D07EAC"
N = {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}
Z = zipfile.ZipFile(args.docx)
SRC = ("Source: Word chart for Figure {} in " + os.path.basename(args.docx) +
       " (SharePoint In-Progress, Dec 29, 2026), {}. Values read from the chart part, unchanged.")


def series(part):
    """[(name, {idx: x}, {idx: y})] for every series in a chart part, in drawing order."""
    x = etree.fromstring(Z.read(part))
    out = []
    for s in x.iterfind(".//c:ser", N):
        name = "".join(s.xpath("./c:tx//c:v/text()", namespaces=N))
        xe = s.find("c:xVal", N) if s.find("c:xVal", N) is not None else s.find("c:cat", N)
        ye = s.find("c:yVal", N) if s.find("c:yVal", N) is not None else s.find("c:val", N)
        pts = lambda el: {int(p.get("idx")): p.findtext("c:v", namespaces=N) for p in el.iterfind(".//c:pt", N)}
        out.append((name, pts(xe), pts(ye)))
    return out


def save(wb, ws, name, fig, part, y_title):
    ws2 = wb.create_sheet("Source")
    ws2["A1"] = SRC.format(fig, part.split("/")[-1])
    wb.save(D + "charts-xlsx/" + name)


spec = []
FIX = {"First Year Afer Maria": "First year after Maria", "Second Year After Maria": "Second year after Maria",
       "Hurricane Maria": "Hurricane Maria", "Earthquakes": "Earthquakes"}
EVENT_COLORS = {"Hurricane Maria": CLARET, "First year after Maria": TAWNY, "Second year after Maria": HARVEST,
                "Earthquakes": MULB}
EVENT_SHAPES = {"Hurricane Maria": 3, "First year after Maria": 1, "Second year after Maria": 2, "Earthquakes": 8}

# ---- Figure 2-1 (GFX 1393): TEUs through the Port of San Juan by month of the fiscal year
part = "word/charts/chart1.xml"
sers = [s for s in series(part) if any(float(v) for v in s[2].values())]      # drops the empty 2019-20
sers = sorted(sers, key=lambda s: s[0])                                       # oldest year first
months = [sers[0][1][i].title()[:3] for i in sorted(sers[0][1])]                    # JULY -> Jul
wb = Workbook(); ws = wb.active; ws.title = "Data"
names = [s[0].replace("-", "–") for s in sers]
ws.append(["Month"] + names)
for i, m in enumerate(months):
    ws.append([m] + [float(s[2][i]) for s in sers])
ch = LineChart(); ch.add_data(Reference(ws, min_col=2, max_col=1 + len(sers), min_row=1, max_row=13), titles_from_data=True)
ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=13)); ch.legend = None
ch.y_axis.title = "TEUs"; ch.x_axis.delete = ch.y_axis.delete = False
for s_ in ch.series: s_.smooth = False                # the guide: a smoothed line invents values
ws.add_chart(ch, "H2")
save(wb, ws, "fig2-1_teu-san-juan.xlsx", "2-1", part, "TEUs")
spec.append(dict(gfx="1393", fig="2-1", dir=D, wb="charts-xlsx/fig2-1_teu-san-juan.xlsx", kind="line", layout="single",
                 width_in=6.5, height_in=2.9, value_format="#,##0", legend_title="Fiscal Year",
                 colors=dict(zip(names, [PICTON, SHAM, CLARET, NAVY])),
                 # shapes as well as colors (editor, Dec 31, 2026, for 508): circle, square, triangle, diamond
                 marker_styles=dict(zip(names, [8, 1, 3, 2]))))

# ---- Figures 2-2 to 2-4 (GFX 1394-1396): monthly series, Jan 2017 to Feb 2020, with four event markers
MAIN = {"Eligible": PICTON, "Employed": NAVY, "Unemployment Rate": NAVY, "All Groups": NAVY}
RENAME = {"Unemployment Rate": "Unemployment rate", "All Groups": "All groups"}
for gfx, fig, k, fname, y_title, fmt, vmin, vmax in [
        ("1394", "2-2", 2, "fig2-2_employment.xlsx", "Persons (Thousands)", "#,##0", 900, None),
        ("1395", "2-3", 3, "fig2-3_unemployment.xlsx", "Unemployment Rate", '0" %"', 0, 14),
        ("1396", "2-4", 4, "fig2-4_cpi.xlsx", "Consumer Price Index", "0", 115, 122)]:
    part = f"word/charts/chart{k}.xml"
    sers = series(part)
    xs = sers[0][1]
    dates = [datetime.date(1899, 12, 30) + datetime.timedelta(days=int(float(xs[i]))) for i in sorted(xs)]
    wb = Workbook(); ws = wb.active; ws.title = "Data"
    names = [RENAME.get(s[0], FIX.get(s[0], s[0])) for s in sers]
    ws.append(["Month"] + names)
    for i, d in enumerate(dates):
        ws.append([d.strftime("%b %Y")] + [float(s[2][i]) if i in s[2] else None for s in sers])
    ch = LineChart(); ch.add_data(Reference(ws, min_col=2, max_col=1 + len(sers), min_row=1, max_row=len(dates) + 1), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=len(dates) + 1)); ch.legend = None
    ch.y_axis.title = y_title; ch.x_axis.delete = ch.y_axis.delete = False
    for s_ in ch.series: s_.smooth = False
    ch.x_axis.tickLblSkip = 6; ch.x_axis.tickMarkSkip = 6          # Jan and Jul, flat, not rotated
    ws.add_chart(ch, "H2")
    save(wb, ws, fname, fig, part, y_title)
    colors = {RENAME.get(s, s): c for s, c in MAIN.items()}
    colors.update(EVENT_COLORS)
    e = dict(gfx=gfx, fig=fig, dir=D, wb="charts-xlsx/" + fname, kind="line", layout="single", width_in=6.5,
             height_in=2.9, value_format=fmt, colors=colors,
             marker_only=[n for n in names if n in EVENT_COLORS], value_min=vmin,
             # shapes as well as colors (editor, Dec 31, 2026, for 508): each event its own marker shape, and
             # the second of two lines dashed
             marker_styles=EVENT_SHAPES, dashes={"Eligible": 4})
    if vmax is not None:
        e["value_max"] = vmax
    spec.append(e)
    print(fig, names, dates[0], dates[-1], len(dates))

json.dump(spec, open(args.out, "w", encoding="utf-8"), indent=1, ensure_ascii=False)
print(len(spec), "entries ->", args.out)
