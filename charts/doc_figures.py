"""Find each captioned figure in a Word document and the picture it captions.

The house logs list graphics by figure number; when the art file is missing,
the picture inside the chapter document is the only copy (editor's request,
Dec 29, 2026: "for missing graphics if you find them in the word document you
can create them"). This module maps "Figure 2-7" to the drawing(s) above it
(or, failing that, below it) and pulls out the best image part: the SVG when
the drawing has one, else the raster.

    python doc_figures.py <docx>            # list captions and what they caption
"""
import re, sys, zipfile, posixpath
from lxml import etree

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    'asvg': 'http://schemas.microsoft.com/office/drawing/2016/SVG/main',
    'v': 'urn:schemas-microsoft-com:vml',
    'pr': 'http://schemas.openxmlformats.org/package/2006/relationships',
}
W = '{%s}' % NS['w']
CAP = re.compile(r'^\s*Figure\s+([0-9]+(?:\s*[-\u2013\u2011.]\s*[0-9]+)?)\s*[.:\u2013\u2014-]?\s*(.*)', re.I)


def _own(p, el):
    """True when el belongs to paragraph p, not to a paragraph nested in it."""
    q = el.getparent()
    while q is not None and q.tag != W + 'p':
        q = q.getparent()
    return q is p


def _text(p):
    return ''.join(t.text or '' for t in p.iter(W + 't') if _own(p, t))


def figures(docx):
    z = zipfile.ZipFile(docx)
    doc = etree.fromstring(z.read('word/document.xml'))
    rels = {r.get('Id'): r for r in etree.fromstring(z.read('word/_rels/document.xml.rels'))}
    paras = list(doc.iter(W + 'p'))
    items = []   # ('cap', num, title) or ('pic', info)
    for p in paras:
        pics = []
        for d in p.iter('{%s}drawing' % NS['w'], '{%s}pict' % NS['w']):
            if not _own(p, d):
                continue
            ext = d.find('.//wp:extent', NS)
            cx, cy = (int(ext.get('cx')), int(ext.get('cy'))) if ext is not None else (None, None)
            chart = d.find('.//c:chart', NS)
            if chart is not None:
                t = rels[chart.get('{%s}id' % NS['r'])].get('Target')
                pics.append({'kind': 'chart', 'part': posixpath.normpath('word/' + t), 'cx': cx, 'cy': cy})
                continue
            for blip in d.iter('{%s}blip' % NS['a']):
                src = blip.getparent().find('a:srcRect', NS)
                crop = {k: int(src.get(k, 0)) / 100000 for k in ('l', 't', 'r', 'b')} if src is not None else {}
                svg = blip.find('.//asvg:svgBlip', NS)
                rid = (svg if svg is not None else blip).get('{%s}embed' % NS['r'])
                ras = blip.get('{%s}embed' % NS['r'])
                if rid and rid in rels:
                    pics.append({'kind': 'svg' if svg is not None else 'raster',
                                 'part': posixpath.normpath('word/' + rels[rid].get('Target')),
                                 'raster': posixpath.normpath('word/' + rels[ras].get('Target')) if ras in rels else None,
                                 'cx': cx, 'cy': cy, 'crop': crop})
            for im in d.iter('{%s}imagedata' % NS['v']):
                rid = im.get('{%s}id' % NS['r'])
                if rid in rels:
                    pics.append({'kind': 'raster', 'part': posixpath.normpath('word/' + rels[rid].get('Target')),
                                 'raster': None, 'cx': cx, 'cy': cy})
        for pic in pics:
            items.append(('pic', pic))
        m = CAP.match(_text(p))
        if m:
            num = re.sub(r'\s*[\u2013\u2011.]\s*|\s*-\s*', '-', m.group(1))
            st = p.find('w:pPr/w:pStyle', NS)
            st = st.get(W + 'val') if st is not None else ''
            seq = any('SEQ' in (x.text or '') for x in p.iter(W + 'instrText')) or \
                any('SEQ' in (x.get(W + 'instr') or '') for x in p.iter(W + 'fldSimple'))
            items.append(('cap', num, m.group(2).strip(), 'caption' in st.lower() or seq))
    out = {}
    for i, it in enumerate(items):
        if it[0] != 'cap':
            continue
        before = []
        j = i - 1
        while j >= 0 and items[j][0] == 'pic':
            before.insert(0, items[j][1]); j -= 1
        after = []
        j = i + 1
        while j < len(items) and items[j][0] == 'pic':
            after.append(items[j][1]); j += 1
        pics = before or after
        rec = {'title': it[2], 'pics': pics, 'where': 'above' if before else 'below' if after else 'none',
               'caption': it[3]}
        cur = out.get(it[1])
        # a true caption (Caption style or SEQ field) beats a sentence that opens with "Figure n"
        if cur is None or (rec['caption'] and not cur['caption']) or (not cur['pics'] and rec['pics'] and rec['caption'] == cur['caption']):
            out[it[1]] = rec
    return out


def dpi(z, pic):
    """Effective dpi of the raster at its size on the page."""
    from PIL import Image
    import io
    part = pic.get('raster') or pic['part']
    try:
        im = Image.open(io.BytesIO(z.read(part)))
    except Exception:
        return None, None
    return (im.width / (pic['cx'] / 914400) if pic['cx'] else None), im.size


if __name__ == '__main__':
    sys.stdout.reconfigure(encoding='utf-8')
    z = zipfile.ZipFile(sys.argv[1])
    for num, f in figures(sys.argv[1]).items():
        info = []
        for p in f['pics']:
            d, sz = dpi(z, p) if p['kind'] != 'chart' else (None, None)
            info.append((p['kind'], p['part'].split('/')[-1], f'{d:.0f}dpi' if d else '', f"{p['cx']/914400:.2f}in" if p['cx'] else ''))
        print(num, f['where'], 'CAP' if f['caption'] else 'txt', info, '|', f['title'][:50])
