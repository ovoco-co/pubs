"""Write the NWIRP 2-2 GFX chart spec read by Build-GfxChartDecks.ps1, and one workbook per chart.

Usage:  python gfx22_chart_spec.py [--gfx C:/Users/Artist/Documents/HM-261214/NWIRP_2-02_Graphics] [--out chart_spec_2-2.json]

Chapter 8's three charts (GFX 1220-1222) are native Word charts; their data is copied here exactly from
the chart parts of the chapter as delivered on December 14, 2026 (chart1-3.xml). Labels follow the
style guide: sentence case for art text, an en dash in a range. Colours follow
charts/chart-styling-guide.md: Navy for a single series, palette order for the pie's slices (Claret is
kept for Hurricane Maria, so it is skipped).
"""
import argparse
import json
from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference

ap = argparse.ArgumentParser()
ap.add_argument("--gfx", default="C:/Users/Artist/Documents/HM-261214/NWIRP_2-02_Graphics",
                help="graphics folder; workbooks go to its charts-xlsx, decks and PNGs to ppt and png")
ap.add_argument("--out", default="chart_spec_2-2.json")
args = ap.parse_args()
D = args.gfx.rstrip("/\\") + "/"

NAVY, TAWNY, SHAM, PICTON = "1A3C8F", "E87A30", "2AB58E", "7CC5EE"
SOURCE = "Source: native chart in NWIRP_2-02_Chapter-08_Transportation-Results.docx (HM-261214), {}. Exact counts."


def workbook(name, fig, cats, series, values, kind, x_title=None, y_title=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Category", series])
    for c, v in zip(cats, values):
        ws.append([c, v])
    ref = Reference(ws, min_col=2, min_row=1, max_row=len(cats) + 1)
    labels = Reference(ws, min_col=1, min_row=2, max_row=len(cats) + 1)
    ch = PieChart() if kind == "pie" else BarChart()
    ch.add_data(ref, titles_from_data=True)
    ch.set_categories(labels)
    ch.legend = None
    if kind != "pie":
        ch.type = "col"
        ch.x_axis.title, ch.y_axis.title = x_title, y_title
        ch.x_axis.delete = ch.y_axis.delete = False
    ws.add_chart(ch, "D2")
    ws2 = wb.create_sheet("Source")
    ws2["A1"] = SOURCE.format(fig)
    wb.save(D + "charts-xlsx/" + name)


import os
os.makedirs(D + "charts-xlsx", exist_ok=True)
workbook("fig8-1_participant-role.xlsx", "Figure 8-1",
         ["Owner/partner", "Vice president", "Senior management", "Manager/director"],
         "Participants", [8, 4, 2, 16], "pie")
workbook("fig8-2_company-experience.xlsx", "Figure 8-2",
         ["0–10 years", "11–20 years", "21–30 years", "31–40 years", "41+ years"],
         "Number of interviewees", [5, 6, 9, 5, 5], "bar", "Years of experience", "Number of interviewees")
workbook("fig8-3_founding-date.xlsx", "Figure 8-3",
         ["Pre-1950", "1951–1970", "1971–1990", "1991–2010", "2010–2017"],
         "Number of companies", [3, 6, 9, 9, 3], "bar", "Year of company founding", "Number of companies")

spec = [
    dict(gfx="1220", fig="8-1", dir=D, wb="charts-xlsx/fig8-1_participant-role.xlsx", kind="pie", layout="single",
         width_in=6.5, height_in=2.6, point_colors=[NAVY, TAWNY, SHAM, PICTON]),
    dict(gfx="1221", fig="8-2", dir=D, wb="charts-xlsx/fig8-2_company-experience.xlsx", kind="bar", layout="single",
         width_in=6.5, height_in=2.6, colors={"Number of interviewees": NAVY}),
    dict(gfx="1222", fig="8-3", dir=D, wb="charts-xlsx/fig8-3_founding-date.xlsx", kind="bar", layout="single",
         width_in=6.5, height_in=2.6, colors={"Number of companies": NAVY}, labels=True),
]
json.dump(spec, open(args.out, "w", encoding="utf-8"), indent=1, ensure_ascii=False)
print(f"{len(spec)} entries -> {args.out}")
