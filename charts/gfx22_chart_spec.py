"""Write the NWIRP 2-2 GFX chart spec read by Build-GfxChartDecks.ps1, and one workbook per chart.

Usage:  python gfx22_chart_spec.py [--gfx C:/Users/Artist/Documents/HM-261214/NWIRP_2-02_Graphics] [--out chart_spec_2-2.json]

Chapter 8's three charts (GFX 1220-1222) are native Word charts; their data is copied here exactly from
the chart parts of the chapter as delivered on December 14, 2026 (chart1-3.xml). Labels follow the
style guide: sentence case for art text, an en dash in a range. Colors follow
charts/chart-styling-guide.md: Navy for a single series, palette order for the pie's slices (Claret is
kept for Hurricane Maria, so it is skipped).
"""
import argparse
import json
from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils import get_column_letter

ap = argparse.ArgumentParser()
ap.add_argument("--gfx", default="C:/Users/Artist/Documents/HM-261214/NWIRP_2-02_Graphics",
                help="graphics folder; workbooks go to its charts-xlsx, decks and PNGs to ppt and png")
ap.add_argument("--out", default="chart_spec_2-2.json")
args = ap.parse_args()
D = args.gfx.rstrip("/\\") + "/"

NAVY, TAWNY, SHAM, PICTON = "1A3C8F", "E87A30", "2AB58E", "7CC5EE"
SOURCE = "Source: native chart in NWIRP_2-02_Chapter-08_Transportation-Results.docx (HM-261214), {}. Exact counts."


def workbook(name, fig, cats, series, values, kind, x_title=None, y_title=None, horizontal=False, grouping=None,
             source=None):
    """One chart on a Data sheet. series is one name with values a list, or several names with values a list
    of lists (one per series). Horizontal bars list their categories bottom to top, as Excel draws them."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    names = [series] if isinstance(series, str) else list(series)
    cols = [values] if isinstance(series, str) else list(values)
    ws.append(["Category"] + names)
    for k, c in enumerate(cats):
        ws.append([c] + [col[k] for col in cols])
    ref = Reference(ws, min_col=2, max_col=1 + len(names), min_row=1, max_row=len(cats) + 1)
    labels = Reference(ws, min_col=1, min_row=2, max_row=len(cats) + 1)
    ch = PieChart() if kind == "pie" else BarChart()
    ch.add_data(ref, titles_from_data=True)
    ch.set_categories(labels)
    ch.legend = None
    if kind != "pie":
        ch.type = "bar" if horizontal else "col"
        if grouping:
            ch.grouping = grouping
            ch.overlap = 100
        ch.x_axis.title, ch.y_axis.title = x_title, y_title
        ch.x_axis.delete = ch.y_axis.delete = False
    ws.add_chart(ch, "F2")
    ws2 = wb.create_sheet("Source")
    ws2["A1"] = source or SOURCE.format(fig)
    wb.save(D + "charts-xlsx/" + name)


def panels(name, plist, kind, source, grid_cols=None, grouping=None, x_title=None, y_title=None, x_title_panel=0,
           counts=None):
    """Several charts on one Data sheet, one per panel, anchored left to right in rows of grid_cols so the
    deck builder (which orders charts by top, then left) lays them out in reading order. plist entries are
    (categories, series names, columns of values). The y title goes on the first panel of each row, the x
    title on panel x_title_panel only. counts, when given, is (header, rows) written to a Counts sheet."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    grid_cols = grid_cols or len(plist)
    col0 = 1
    for p, (cats, names, cols) in enumerate(plist):
        ws.cell(1, col0, "Category")
        for j, nm in enumerate(names):
            ws.cell(1, col0 + 1 + j, nm)
        for k, c in enumerate(cats):
            ws.cell(2 + k, col0, c)
            for j, col in enumerate(cols):
                ws.cell(2 + k, col0 + 1 + j, col[k])
        ref = Reference(ws, min_col=col0 + 1, max_col=col0 + len(names), min_row=1, max_row=len(cats) + 1)
        labels = Reference(ws, min_col=col0, min_row=2, max_row=len(cats) + 1)
        ch = BarChart()
        ch.add_data(ref, titles_from_data=True)
        ch.set_categories(labels)
        ch.legend = None
        ch.type = "col"
        if grouping:
            ch.grouping = grouping
            ch.overlap = 100
        if p % grid_cols == 0:
            ch.y_axis.title = y_title
        if p == x_title_panel:
            ch.x_axis.title = x_title
        ch.x_axis.delete = ch.y_axis.delete = False
        r, q = divmod(p, grid_cols)
        ws.add_chart(ch, f"{get_column_letter(3 + q * 9)}{40 + r * 20}")
        col0 += len(names) + 2
    if counts:
        wc = wb.create_sheet("Counts")
        wc.append(counts[0])
        for row in counts[1]:
            wc.append(row)
    ws2 = wb.create_sheet("Source")
    ws2["A1"] = source
    wb.save(D + "charts-xlsx/" + name)


READ = ("Source: values read from the authors' image of {} (NWIRP_2-02_Chapter-0{}, HM-261214), measured in the "
        "image's pixels against its own axis; {}. Replace with the authors' data when it arrives.")


def pct(counts, n):
    return [round(100 * c / n, 2) for c in counts]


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

# ---- Figure 6-16 (GFX 1210): every value is printed on the authors' chart; read from it, in percent of the
# businesses that took each action. Size groups in size order. Bottom row first (Excel draws bars bottom up).
ACTIONS_1210 = ["Brought on-line", "Employed inventories", "Exchanged or shared", "Improvised", "Laid off workforce",
                "Managed employee well-being", "New supplier", "Pooled resources", "Reduced goods and services",
                "Reduced salaries", "Renegotiated", "Replaced resources", "Sold assets", "Teleworked",
                "Temporary location"]
V_0_4 = [32, 32, 31, 32, 45, 29, 29, 27, 41, 56, 35, 32, 33, 38, 43]
V_5_9 = [33, 32, 32, 32, 33, 32, 33, 24, 31, 31, 35, 29, 29, 29, 24]
V_10 = [35, 36, 37, 36, 22, 38, 38, 48, 28, 13, 30, 39, 38, 33, 33]
workbook("fig6-16_strategies-by-size.xlsx", "Figure 6-16", ACTIONS_1210, ["0–4", "5–9", "≥ 10"],
         [V_0_4, V_5_9, V_10], "bar", horizontal=True, grouping="percentStacked",
         source="Source: the percentages printed on the authors' Figure 6-16 (NWIRP_2-02_Chapter-06_Empirical-Model.docx, "
                "HM-261214), read exactly. Rows of 99 come from the authors' rounding.")

# ---- Charts rebuilt from the authors' images (December 22, 2026). No data came with them, so each value is
# read from the image: bar heights integrated over the bar's pixels against the image's own gridlines. Where
# the figure states n, the readings are converted to whole counts that sum to n (they all did), and the
# percentages are computed from those counts.
CLARET, HARVEST = "B8335A", "F0B840"

# Figure 5-3 (GFX 1193): damage levels, percent of businesses, stacked bottom (worst) to top (None)
ENV = ["Roof\nn = 403", "Windows and doors\nn = 418", "Exterior walls\nn = 409", "Rooftop equipment\nn ≈ 359"]
INT = ["Finishes\nn = 267", "Contents and inventory\nn = 267", "Machinery and equipment\nn = 266"]
panels("fig5-3_building-damage.xlsx", [
    (ENV, ["Severe", "Moderate", "Minor", "Damaged (rooftop equipment)", "None"],
     [[8, 3, 6, 0], [12, 12, 2, 0], [21, 17, 15, 0], [0, 0, 0, 35], [59, 68, 77, 65]]),
    (INT, ["Complete", "Severe", "Moderate", "Minor", "None"],
     [[2, 9, 3], [16, 21, 14], [38, 37, 29], [25, 17, 22], [19, 16, 32]])],
    "bar", READ.format("Figure 5-3", "5_Survey-Descriptive-Statistics.docx",
                       "boundaries read to about 1 percentage point, each bar rounded to sum to 100. Rooftop "
                       "equipment is reported only as damaged or not (n approximate in the original)"),
    grouping="percentStacked", y_title="Businesses")

# Figure 5-4 (GFX 1194): recovery time, 2-month bins; censored = not recovered by 30 months
BINS = [f"{a}–{a + 2}" for a in range(0, 30, 2)] + ["30+"]
OBS = [39, 42, 55, 12, 12, 25, 16, 4, 12, 1, 0, 10, 0, 0, 0, None]
panels("fig5-4_recovery-time.xlsx", [(BINS, ["Observed", "Censored (30+)"], [OBS, [None] * 15 + [155]])], "hist",
       READ.format("Figure 5-4", "5_Survey-Descriptive-Statistics.docx",
                   "1 business = 3.6 pixels. The original also shows hairline bars (under 1) at 20–22 and 28–30 "
                   "months, read here as 0"),
       grouping="stacked", x_title="Recovery time (months)", y_title="Number of businesses")

# Figure 6-2 (GFX 1196) and 6-4 (GFX 1198): number of items selected, 0 up
ITEMS17 = [str(k) for k in range(18)]
panels("fig6-2_preparedness-groupings.xlsx", [
    (ITEMS17, ["Short term"], [[27, 24, 45, 91, 96, 94, 68] + [0] * 11]),
    (ITEMS17, ["Long term"], [[76, 70, 55, 50, 48, 46, 28, 28, 20, 11, 3, 3] + [0] * 6]),
    (ITEMS17, ["Non applicable responses (#)"], [[267, 56, 48, 23, 15, 6, 5, 3, 1, 2, 2, 0, 1, 0, 0, 0, 1, 2]])],
    "hist", READ.format("Figure 6-2", "6_Empirical-Model.docx", "1 business = 2 pixels"),
    x_title="Number of items selected", y_title="Number of businesses", x_title_panel=1)
ITEMS15 = [str(k) for k in range(16)]
panels("fig6-4_response-groupings.xlsx", [
    (ITEMS15, ["Reductions"], [[104, 176, 109, 49, 6, 6] + [0] * 10]),
    (ITEMS15, ["Innovations"], [[139, 137, 85, 62, 18, 4] + [0] * 10]),
    (ITEMS15, ["Resource management"], [[109, 119, 105, 66, 29, 15] + [0] * 10]),
    (ITEMS15, ["Non applicable responses (#)"], [[283, 55, 25, 21, 10, 11, 6, 6, 1, 1, 0, 2, 6, 1, 0, 3]])],
    "hist", READ.format("Figure 6-4", "6_Empirical-Model.docx", "1 business = 2.7 pixels"),
    grid_cols=2, x_title="Number of items selected", y_title="Number of businesses", x_title_panel=2)

# Figures 6-9 to 6-13 (GFX 1203-1207): odds of faster recovery (log scale) by group, per pair of recovery paces.
# The bars are read from the image; the p-values are the authors' printed text.
PAIRS = ["Short over medium", "Short over long", "Medium over long"]
ODDS = {
    "1203": ("fig6-9_odds-government.xlsx", "Figure 6-9", ["Did not ask", "Asked, not received", "Asked, received"],
             [[2.77, 1.64, 2.76], [2.14, 0.51, 2.07], [-0.63, -1.38, -0.68]]),
    "1204": ("fig6-10_odds-location.xlsx", "Figure 6-10", ["San Juan", "Urban (excluding San Juan)", "Rural"],
             [[2.77, 2.47, 1.66], [2.13, 1.31, 0.48], [-0.63, -1.16, -1.19]]),
    "1205": ("fig6-11_odds-demand.xlsx", "Figure 6-11", ["Stayed the same", "Decreased", "Increased"],
             [[2.77, 2.20, 2.47], [2.14, 0.69, 1.69], [-0.63, -1.51, -0.77]]),
    "1206": ("fig6-12_odds-sector.xlsx", "Figure 6-12", ["Services", "Retail", "Construction/ manufacturing", "Other"],
             [[2.77, 2.54, 3.13, 2.91], [2.13, 2.29, 2.16, 3.37], [-0.63, -0.25, -0.97, 0.47]]),
    "1207": ("fig6-13_odds-size.xlsx", "Figure 6-13", ["1–4", "≥ 10", "5–9"],
             [[2.77, 2.14, 3.04], [2.13, 2.64, 2.71], [-0.62, 0.50, -0.33]]),
}
for g, (wbname, fig, cats, vals) in ODDS.items():
    panels(wbname, [(cats, ["Odds"], [v]) for v in vals], "bar",
           READ.format(fig, "6_Empirical-Model.docx", "bar ends read to about 0.01 on the log scale; the p-values "
                       "over the bars are the authors' own text"),
           y_title="Odds of faster recovery (log scale)")


def brackets3(p12, p13, p23):
    return [[1, 2, 3.25, p12], [1, 3, 3.85, p13], [2, 3, 4.45, p23]]


BRACKETS = {
    "1203": [brackets3("0.155", "0.950", "0.184"), brackets3("0.006***", "0.802", "0.016**"),
             brackets3("0.420", "0.802", "0.574")],
    "1204": [brackets3("0.473", "0.049**", "0.141"), brackets3("0.082*", "0.001***", "0.062*"),
             brackets3("0.404", "0.412", "0.902")],
    "1205": [brackets3("0.259", "0.542", "0.494"), brackets3("0.006***", "0.443", "0.004***"),
             brackets3("0.196", "0.850", "0.087*")],
    "1207": [brackets3("0.169", "0.523", "0.020**"), brackets3("0.183", "0.118", "0.924"),
             brackets3("0.026**", "0.558", "0.058*")],
    "1206": [[[1, 2, a, p[0]], [1, 3, a + 0.55, p[1]], [1, 4, a + 1.1, p[2]], [2, 3, a + 1.65, p[3]],
              [2, 4, a + 2.2, p[4]], [3, 4, a + 2.75, p[5]]] for a, p in
             [(3.6, ["0.597", "0.539", "0.795", "0.363", "0.524", "0.754"]),
              (3.6, ["0.739", "0.968", "0.008***", "0.862", "0.036**", "0.045**"]),
              (3.6, ["0.479", "0.551", "0.082*", "0.291", "0.227", "0.057*"])]],
}
LEGEND_ODDS = {"1203": "Government assistance", "1204": "Business location", "1205": "Change in customer demand",
               "1206": "Business sector", "1207": "Number of employees"}

# Figures 6-14 and 6-17 (GFX 1208, 1211): recovery pace by group, percent of each group's n; every group's
# readings came out as whole counts summing to its n
PACE = ["Missing", "Short term", "Medium term", "Long term/never"]
SECTORS = [("Missing", 4, [0, 1, 1, 2]), ("Construction", 25, [1, 14, 7, 3]), ("Manufacturing", 29, [1, 14, 1, 13]),
           ("Other", 15, [1, 7, 4, 3]), ("Retail", 104, [3, 57, 17, 27]), ("Services", 250, [4, 131, 45, 70]),
           ("Transportation\nand warehousing", 8, [0, 6, 2, 0]), ("Wholesale", 16, [0, 12, 2, 2])]
LOCATIONS = [("Missing", 8, [0, 3, 3, 2]), ("San Juan", 207, [1, 125, 33, 48]), ("Other urban", 161, [6, 84, 26, 45]),
             ("Rural", 75, [3, 30, 17, 25])]
for wbname, fig, groups, xt in [("fig6-14_pace-by-sector.xlsx", "Figure 6-14", SECTORS, "Business sector"),
                                ("fig6-17_pace-by-location.xlsx", "Figure 6-17", LOCATIONS, "Business location")]:
    cats = [f"{g}\nn = {n}" for g, n, _ in groups]
    cols = [[round(100 * c[k] / n, 2) for _, n, c in groups] for k in range(4)]
    panels(wbname, [(cats, PACE, cols)], "bar",
           READ.format(fig, "6_Empirical-Model.docx", "each bar converted to a whole count of its group's n; "
                       "percentages computed from the counts on the Counts sheet"),
           x_title=xt, y_title="Businesses",
           counts=(["Group", "n"] + PACE, [[g, n] + c for g, n, c in groups]))

spec = [
    dict(gfx="1220", fig="8-1", dir=D, wb="charts-xlsx/fig8-1_participant-role.xlsx", kind="pie", layout="single",
         width_in=6.5, height_in=2.6, point_colors=[NAVY, TAWNY, SHAM, PICTON]),
    dict(gfx="1221", fig="8-2", dir=D, wb="charts-xlsx/fig8-2_company-experience.xlsx", kind="bar", layout="single",
         width_in=6.5, height_in=2.6, colors={"Number of interviewees": NAVY}),
    dict(gfx="1222", fig="8-3", dir=D, wb="charts-xlsx/fig8-3_founding-date.xlsx", kind="bar", layout="single",
         width_in=6.5, height_in=2.6, colors={"Number of companies": NAVY}, labels=True),
    dict(gfx="1210", vers="c", fig="6-16", dir=D, wb="charts-xlsx/fig6-16_strategies-by-size.xlsx", kind="bar", layout="single",
         width_in=6.5, height_in=3.6, colors={"0–4": NAVY, "5–9": SHAM, "≥ 10": TAWNY}, labels=True,
         label_pos="center", label_format='0" %"', value_format="0 %",
         legend_title="Number of employees"),
    dict(gfx="1193", vers="b", fig="5-3", dir=D, wb="charts-xlsx/fig5-3_building-damage.xlsx", kind="bar",
         layout="grid", grid=[2, 1], width_in=6.5, height_in=2.4,
         panel_titles=["Damage to building envelope", "Damage to building interior"], value_format="0 %",
         colors={"None": SHAM, "Minor": PICTON, "Moderate": HARVEST, "Severe": TAWNY, "Complete": CLARET,
                 "Damaged (rooftop equipment)": NAVY},
         legend_order=["None", "Minor", "Moderate", "Severe", "Complete", "Damaged (rooftop equipment)"], legend_title="Damage level"),
    dict(gfx="1194", vers="b", fig="5-4", dir=D, wb="charts-xlsx/fig5-4_recovery-time.xlsx", kind="hist",
         layout="single", width_in=6.5, height_in=2.8, colors={"Observed": NAVY, "Censored (30+)": CLARET}),
    dict(gfx="1196", vers="b", fig="6-2", dir=D, wb="charts-xlsx/fig6-2_preparedness-groupings.xlsx", kind="hist",
         layout="grid", grid=[3, 1], width_in=6.5, height_in=2.2, chart_colors=[NAVY, NAVY, NAVY],
         panel_titles=["Short term", "Long term", "Non applicable responses (#)"]),
    dict(gfx="1198", vers="b", fig="6-4", dir=D, wb="charts-xlsx/fig6-4_response-groupings.xlsx", kind="hist",
         layout="grid", grid=[2, 2], width_in=6.5, height_in=3.4, chart_colors=[NAVY] * 4,
         panel_titles=["Reductions", "Innovations", "Resource management", "Non applicable responses (#)"]),
    dict(gfx="1208", vers="b", fig="6-14", dir=D, wb="charts-xlsx/fig6-14_pace-by-sector.xlsx", kind="bar",
         layout="single", width_in=6.5, height_in=2.9, value_format='0" %"', legend_title="Recovery pace", wrap_categories=True,
         colors={"Missing": PICTON, "Short term": NAVY, "Medium term": TAWNY, "Long term/never": CLARET}),
    dict(gfx="1211", vers="b", fig="6-17", dir=D, wb="charts-xlsx/fig6-17_pace-by-location.xlsx", kind="bar",
         layout="single", width_in=6.5, height_in=2.6, value_format='0" %"', legend_title="Recovery pace",
         colors={"Missing": PICTON, "Short term": NAVY, "Medium term": TAWNY, "Long term/never": CLARET}),
]
for g, (wbname, fig, cats, vals) in ODDS.items():
    spec.append(dict(gfx=g, vers="c" if g == "1207" else "b", fig=fig.split()[1], dir=D, wb="charts-xlsx/" + wbname,
                     kind="bar", layout="grid", grid=[3, 1], width_in=6.5, height_in=3.6 if g == "1206" else 3.3,
                     panel_titles=PAIRS, chart_colors=[NAVY] * 3,
                     point_colors=[NAVY, TAWNY, SHAM, CLARET][:len(cats)],
                     legend_items=[[c.replace("/ ", "/"), h] for c, h in zip(cats, [NAVY, TAWNY, SHAM, CLARET])],
                     legend_title=LEGEND_ODDS[g], value_min=-1 if g in ("1206", "1207") else -2, value_max=7 if g == "1206" else 5, hide_categories=True,
                     value_unit=1, brackets=BRACKETS[g]))
json.dump(spec, open(args.out, "w", encoding="utf-8"), indent=1, ensure_ascii=False)
print(f"{len(spec)} entries -> {args.out}")
