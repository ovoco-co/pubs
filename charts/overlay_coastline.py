"""Draw a dark vector coastline over low-contrast map panels, where reviewers asked for a clearer
shoreline (editor's request, Dec 29, 2026: use the vector map to darken edges and outlines).

The outlines come from Puerto-Rico-Vector-Map.pptx (the PR-Map.ai paths as PowerPoint freeforms): one open
path for the main island's coast, closed paths for the smaller islands, open paths for municipio borders.
Only the coast and islands are drawn. Each map panel is fitted on its own: the deck is rendered at 300 dpi,
the land in the panel is found by color (the Blues ramp: blue at least 5 above red, so white sea, gray text
and black frames drop out), and the outline is stretched and shifted (x and y scale, x and y offset) to sit
on the land's edge, by minimising the two-way distance between outline points and land-edge pixels.

usage: overlay_coastline.py <src.pptx> <rendered-300dpi.png> <out.pptx> <new-name> [--min-h 50] [--preview p.png]
"""
import argparse, math, re, sys, zipfile
import numpy as np
from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from scipy import ndimage, optimize
from scipy.spatial import cKDTree

VECTOR = "C:/Users/Artist/Documents/HM-260828/Puerto-Rico-Vector-Map.pptx"
INK = "33333B"          # chart guide ink
LINE_PT = 0.75
DPI = 300


def vector_paths():
    """[(points as Nx2 array in the vector deck's EMU, closed)] for the coast and the islands, Mona and
    Desecheo left out (no panel shows them)."""
    z = zipfile.ZipFile(VECTOR)
    x = etree.fromstring(z.read("ppt/slides/slide1.xml"))
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
    out = []
    for sp in x.iter(P + "sp"):
        off = sp.find(f".//{A}xfrm/{A}off"); ext = sp.find(f".//{A}xfrm/{A}ext")
        path = sp.find(f".//{A}path")
        if off is None or path is None:
            continue
        ox, oy = int(off.get("x")), int(off.get("y"))
        sx = int(ext.get("cx")) / max(int(path.get("w") or 1), 1)
        sy = int(ext.get("cy")) / max(int(path.get("h") or 1), 1)
        pts = []
        for el in path:
            tag = el.tag.replace(A, "")
            for p in el.iter(A + "pt"):
                pts.append((ox + int(p.get("x")) * sx, oy + int(p.get("y")) * sy))
        closed = path.find(A + "close") is not None
        if len(pts) > 1:
            out.append((np.array(pts, float), closed))
    return out


def coast_and_islands(paths):
    big = max(paths, key=lambda p: len(p[0]))                  # the main island's coast
    xmin = big[0][:, 0].min()
    keep = [big] + [p for p in paths if p[1] and p[0][:, 0].min() > xmin - 1]   # closed, not west of the coast
    return keep, big


def densify(pts, step):
    out = [pts[0]]
    for a, b in zip(pts, pts[1:]):
        n = max(1, int(math.dist(a, b) / step))
        for k in range(1, n + 1):
            out.append(a + (b - a) * k / n)
    return np.array(out)


def land_mask(rgb):
    r, g, b = rgb[..., 0].astype(int), rgb[..., 1].astype(int), rgb[..., 2].astype(int)
    return (b - r >= 5) & ~((r > 250) & (g > 250) & (b > 250))


def fit_panel(rgb, box, paths, big):
    x0, y0, x1, y1 = box
    sub = rgb[y0:y1, x0:x1]
    land = land_mask(sub)
    land = ndimage.binary_opening(land, iterations=1)
    lab, n = ndimage.label(land)
    if n == 0:
        return None
    sizes = ndimage.sum(land, lab, range(1, n + 1))
    main = lab == (1 + int(np.argmax(sizes)))
    edge = land & ~ndimage.binary_erosion(land)
    ey, ex = np.nonzero(edge)
    E = np.c_[ex, ey].astype(float)
    tree_e = cKDTree(E)
    my, mx = np.nonzero(main)
    vb = big[0]
    vx0, vx1, vy0, vy1 = vb[:, 0].min(), vb[:, 0].max(), vb[:, 1].min(), vb[:, 1].max()
    s0x = (mx.max() - mx.min()) / (vx1 - vx0); s0y = (my.max() - my.min()) / (vy1 - vy0)
    t0x = mx.min() - vx0 * s0x; t0y = my.min() - vy0 * s0y
    step = (vx1 - vx0) / 1500
    V = np.vstack([densify(p, step) for p, _ in paths])
    W, H = x1 - x0, y1 - y0

    def cost(q):
        sx, sy, tx, ty = q
        T = np.c_[V[:, 0] * sx + tx, V[:, 1] * sy + ty]
        inside = (T[:, 0] >= 0) & (T[:, 0] < W) & (T[:, 1] >= 0) & (T[:, 1] < H)
        if inside.sum() < 50:
            return 1e6
        d1, _ = tree_e.query(T[inside]); d1 = np.minimum(d1, 20).mean()
        d2, _ = cKDTree(T).query(E); d2 = np.minimum(d2, 20).mean()
        return d1 + d2

    q0 = np.array([s0x, s0y, t0x, t0y])
    res = optimize.minimize(cost, q0, method="Nelder-Mead",
                            options=dict(xatol=1e-4, fatol=1e-3, maxiter=4000, initial_simplex=np.array(
                                [q0, q0 * [1.02, 1, 1, 1], q0 * [1, 1.02, 1, 1], q0 + [0, 0, 8, 0], q0 + [0, 0, 0, 8]])))
    sx, sy, tx, ty = res.x
    # Vieques, and Culebra with its cays, drift a few pixels from the main fit (the maps use other
    # projections): shift each group as one, up to 20 px, onto the land edge near it. Other cays stay put.
    closed_i = [i for i, (p, c) in enumerate(paths) if c and p is not big[0]]
    by_len = sorted(closed_i, key=lambda i: -np.ptp(paths[i][0][:, 0]))
    groups = {}
    if by_len:
        v = by_len[0]                                   # Vieques: the widest island
        vc = paths[v][0].mean(0)
        north = [i for i in by_len[1:] if paths[i][0].mean(0)[1] < vc[1] and paths[i][0].mean(0)[0] > vc[0]]
        groups["Vieques"] = [v]
        if north:
            c = north[0]; cp = paths[c][0]
            pad = np.ptp(cp, 0)
            lo, hi = cp.min(0) - pad, cp.max(0) + pad
            groups["Culebra"] = [i for i in closed_i if i != v and np.all((paths[i][0].mean(0) > lo) & (paths[i][0].mean(0) < hi))]
    nudge = {}
    for name, members in groups.items():
        T = np.vstack([densify(paths[i][0], step) for i in members])
        T = np.c_[T[:, 0] * sx + tx, T[:, 1] * sy + ty]
        d0, _ = tree_e.query(T)
        if np.median(d0) > 30:
            continue                                   # not drawn in this panel
        best = (np.minimum(d0, 20).mean(), 0, 0)
        for dx in range(-20, 21):
            for dy in range(-20, 21):
                d, _ = tree_e.query(T + [dx, dy]); c = np.minimum(d, 20).mean()
                if c < best[0]:
                    best = (c, dx, dy)
        for i in members:
            nudge[i] = (best[1], best[2])
        nudge[name] = (best[1], best[2])
    return dict(sx=sx, sy=sy, tx=tx + x0, ty=ty + y0, cost=res.fun, cost0=cost(q0), box=box, nudge=nudge)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src"); ap.add_argument("render"); ap.add_argument("out"); ap.add_argument("name")
    ap.add_argument("--min-h", type=float, default=50, help="pictures shorter than this (pt) are color bars")
    ap.add_argument("--preview")
    a = ap.parse_args()
    prs = Presentation(a.src)
    sl = prs.slides[0]
    rgb = np.array(Image.open(a.render).convert("RGB"))
    k = rgb.shape[1] / (prs.slide_width / 914400 * DPI)          # rendered px per 300-dpi px (1 when exact)
    paths, big = coast_and_islands(vector_paths())
    px = lambda emu: emu / 914400 * DPI * k
    fits = []
    for sh in sl.shapes:
        if sh.shape_type != 13 or sh.height / 12700 < a.min_h:
            continue
        box = (int(px(sh.left)) + 2, int(px(sh.top)) + 2, int(px(sh.left + sh.width)) - 2, int(px(sh.top + sh.height)) - 2)
        f = fit_panel(rgb, box, paths, big)
        if f:
            fits.append(f)
            print(f"{sh.name}: cost {f['cost0']:.2f} -> {f['cost']:.2f} px; islands shifted {dict((k, v) for k, v in f['nudge'].items() if isinstance(k, str))}")
    prev = Image.fromarray(rgb.copy()) if a.preview else None
    dr = ImageDraw.Draw(prev) if prev else None
    for f in fits:
        x0, y0, x1, y1 = f["box"]
        grp = sl.shapes.add_group_shape()
        grp.name = "Coastline (PR-Map.ai)"
        for i, (pts, closed) in enumerate(paths):
            dx, dy = f["nudge"].get(i, (0, 0))
            T = np.c_[pts[:, 0] * f["sx"] + f["tx"] + dx, pts[:, 1] * f["sy"] + f["ty"] + dy]
            inside = (T[:, 0] >= x0) & (T[:, 0] <= x1) & (T[:, 1] >= y0) & (T[:, 1] <= y1)
            if closed and inside.mean() < 0.5:
                continue                               # an islet mostly outside the panel (Caja de Muertos)
            # split where the outline leaves the panel, so nothing is drawn past its frame
            runs, cur = [], []
            for p in T:
                if x0 <= p[0] <= x1 and y0 <= p[1] <= y1:
                    cur.append(p)
                elif cur:
                    runs.append(cur); cur = []
            if cur:
                runs.append(cur)
            if closed and len(runs) == 1 and len(runs[0]) == len(T):
                runs[0] = list(runs[0]) + [runs[0][0]]
            for run in runs:
                if len(run) < 2:
                    continue
                emu = [(int(p[0] / (DPI * k) * 914400), int(p[1] / (DPI * k) * 914400)) for p in run]
                ff = grp.shapes.build_freeform(emu[0][0], emu[0][1], scale=1.0)
                ff.add_line_segments(emu[1:], close=False)
                shp = ff.convert_to_shape()
                shp.fill.background()
                shp.line.color.rgb = RGBColor.from_string(INK); shp.line.width = Pt(LINE_PT)
                if dr:
                    dr.line([tuple(p) for p in run], fill=(255, 0, 0), width=2)
    # the source number moves to the new name
    for sh in sl.shapes:
        if sh.has_text_frame and re.fullmatch(r"\d{4}[A-Za-z][-_ ]?NCSTAR", sh.text_frame.text.strip(), re.I):
            r = sh.text_frame.paragraphs[0].runs
            r[0].text = a.name
            for extra in r[1:]:
                extra.text = ""
    prs.save(a.out)
    if prev:
        prev.save(a.preview)
    print("saved", a.out, len(fits), "panel(s)")


if __name__ == "__main__":
    main()
