"""Make house decks for graphics whose only copy is the picture in a chapter
document (editor's request, Dec 29, 2026). Each deck holds the document's picture
at its size on the page, with Word's crop carried over, and the source number
under it at the right in Arial 6 pt, as on the other house decks. The picture
keeps the authors' own legend and type; restyling is a later step.

usage: build_doc_figures.py jobs.json
jobs.json: [{"gfx": "1288", "series": "NCSTAR", "doc": "...docx", "fig": "2-7", "out": "<dir>", "vers": "a"}, ...]
"""
import io, json, sys, zipfile
from pathlib import Path
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.enum.text import PP_ALIGN
from build_wind_speed_1385 import label
from doc_figures import figures

W = 468.0           # 6.5 in, the house art width
GAP = 4.0           # between stacked pictures


def build(job, figs, z):
    f = figs.get(job['fig'])
    if not f or not f['pics']:
        return f"{job['gfx']}: Figure {job['fig']} not found in {Path(job['doc']).name}"
    pics = [p for p in f['pics'] if p['kind'] != 'chart']
    if not pics:
        return f"{job['gfx']}: Figure {job['fig']} is a Word chart; not extracted"
    prs = Presentation(); prs.slide_width = Pt(W)
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    y = 0.0
    for p in pics:
        w = p['cx'] / 12700 if p['cx'] else W
        h = p['cy'] / 12700 if p['cy'] else W * 0.6
        if w > W:
            h *= W / w; w = W
        blob = z.read(p.get('raster') or p['part']) if p['kind'] == 'svg' else z.read(p['part'])
        pic = sl.shapes.add_picture(io.BytesIO(blob), Pt((W - w) / 2), Pt(y), Pt(w), Pt(h))
        c = p.get('crop') or {}
        if c:
            pic.crop_left, pic.crop_top, pic.crop_right, pic.crop_bottom = c.get('l', 0), c.get('t', 0), c.get('r', 0), c.get('b', 0)
        pic.name = f"Figure {job['fig']} from {Path(job['doc']).name}"
        y += h + GAP
    y -= GAP
    name = f"{job['gfx']}{job.get('vers', 'a')}-{job['series']}"
    label(sl, W, y + 5.2, name, align=PP_ALIGN.RIGHT, size=6, name="Source number")
    prs.slide_height = Pt(y + 10.2)
    out = Path(job['out']) / 'ppt'; out.mkdir(parents=True, exist_ok=True)
    (Path(job['out']) / 'png').mkdir(exist_ok=True)
    prs.save(out / f"{name}.pptx")
    kinds = ','.join(p['kind'] for p in pics)
    return f"{name}: Figure {job['fig']}, {len(pics)} picture(s) [{kinds}], {(y + 10.2) / 72:.2f} in tall"


def main(jobs_path):
    jobs = json.load(open(jobs_path, encoding='utf-8'))
    cache = {}
    for job in jobs:
        if job['doc'] not in cache:
            cache[job['doc']] = (figures(job['doc']), zipfile.ZipFile(job['doc']))
        figs, z = cache[job['doc']]
        print(build(job, figs, z))


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    main(sys.argv[1])
