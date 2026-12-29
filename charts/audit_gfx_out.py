"""Audit a GFX-OUT folder (read only) for three house rules, Dec 29, 2026:

1. Native bar series carry a white 0.75 pt border and the outer drop shadow.
2. PNGs have an opaque white background, not a transparent one.
3. PNGs are 300 dpi at the slide's size (width px / slide width in).

Writes a CSV report; never writes into the audited folder.
usage: audit_gfx_out.py <gfx_out_dir> <report.csv>
"""
import csv, glob, os, re, sys, zipfile
from PIL import Image

EMU = 914400


def bar_state(z):
    out = []
    for c in sorted(n for n in z.namelist() if re.match(r'ppt/charts/chart\d+\.xml$', n)):
        x = z.read(c).decode('utf8', 'ignore')
        if '<c:barChart>' not in x:
            continue
        for s in re.findall(r'<c:ser>.*?</c:ser>', x, re.S):
            head = re.split(r'<c:cat>|<c:val>', s, maxsplit=1)[0]
            sp = re.search(r'<c:spPr>(.*?)</c:spPr>', head, re.S)
            sp = sp.group(1) if sp else ''
            ln = re.search(r'<a:ln\b[^>]*?(?:/>|>.*?</a:ln>)', sp, re.S)
            white = bool(ln and re.search(r'srgbClr val="FFFFFF"|schemeClr val="bg1"', ln.group(0), re.I))
            out.append((white, 'outerShdw' in sp))
    return out


def slide_width_in(z):
    p = z.read('ppt/presentation.xml').decode('utf8', 'ignore')
    m = re.search(r'<p:sldSz cx="(\d+)"', p)
    return int(m.group(1)) / EMU if m else None


def main(root, report):
    rows = []
    decks = {}
    for f in sorted(glob.glob(os.path.join(root, '*.pptx'))):
        name = os.path.splitext(os.path.basename(f))[0]
        try:
            z = zipfile.ZipFile(f)
        except zipfile.BadZipFile:
            rows.append([name, 'pptx', 'unreadable', '', '']); continue
        w = slide_width_in(z); decks[name] = w
        bs = bar_state(z)
        if bs:
            nw = sum(1 for b, _ in bs if not b); ns = sum(1 for _, s in bs if not s)
            if nw or ns:
                rows.append([name, 'pptx', 'bar border/shadow',
                             f'{len(bs)} series: {nw} without white border, {ns} without shadow', ''])
    for f in sorted(glob.glob(os.path.join(root, '*.png'))):
        name = os.path.splitext(os.path.basename(f))[0]
        try:
            im = Image.open(f)
        except Exception:
            rows.append([name, 'png', 'unreadable', '', '']); continue
        if (im.mode in ('RGBA', 'LA') or 'transparency' in im.info) and \
                im.convert('RGBA').getchannel('A').getextrema()[0] < 255:
            rows.append([name, 'png', 'transparent', '', ''])
        w = decks.get(name)
        if w:
            dpi = im.width / w
            if dpi < 290:
                rows.append([name, 'png', 'low dpi', f'{im.width}x{im.height} px on a {w:.2f} in slide', f'{dpi:.0f}'])
        else:
            rows.append([name, 'png', 'no matching deck', f'{im.width}x{im.height} px', ''])
    with open(report, 'w', newline='', encoding='utf-8-sig') as fh:
        cw = csv.writer(fh); cw.writerow(['File', 'Type', 'Problem', 'Detail', 'DPI']); cw.writerows(rows)
    from collections import Counter
    print(Counter(r[2] for r in rows))


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
