"""Replace drawn figures (Word text-box groups) with rebuilt PNGs, located by caption.

Usage:
    python place_diagram_pngs.py DOCX PNG_DIR FIG=GFX [FIG=GFX ...]
    e.g. python place_diagram_pngs.py Chapter-08.docx ...\\png 8-4=1223 8-5=1224

place_figure_pngs.py swaps pictures and native charts. A figure an author drew as grouped text boxes
holds paragraphs inside paragraphs, which its text matching cannot read, so this works on the parsed
document instead. For each FIG it finds the body-level CaptionFigure paragraph "Figure 8-4." and the
nearest body-level paragraph above it (never past the previous figure caption) that holds a drawing
group or text box; the run carrying that drawing (with its compatibility fallback) is replaced by an
inline picture of PNG_DIR\\<GFX>a-NWIRP.png at its natural size (pixels / 300 dpi, capped at the text
column). The alt text is the rebuilt deck's words (ppt\\<GFX>a-NWIRP.pptx beside the png folder), so
the figure stays readable to a screen reader.
Comments anchored inside the old text boxes would be lost, so the figure is refused if it holds any.
Writes the document in place.
"""
import re
import sys
import zipfile
from pathlib import Path

from lxml import etree
from PIL import Image

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
w = lambda t: '{%s}%s' % (W, t)
REL_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'


def style(p):
    s = p.find(f'{w("pPr")}/{w("pStyle")}')
    return s.get(w('val')) if s is not None else ''


def text(el):
    return ''.join(t.text or '' for t in el.iter(w('t'))
                   if not any(a.tag == w('del') for a in t.iterancestors())).replace(' ', ' ')


def is_drawn(el):
    return el.find('.//{http://schemas.microsoft.com/office/word/2010/wordprocessingGroup}wgp') is not None \
        or el.find(f'.//{w("txbxContent")}') is not None


def deck_text(pptx):
    """The rebuilt figure's own words, top to bottom and left to right, for its alt text: what the PNG
    shows, not the old text boxes. The source number is left out."""
    from pptx import Presentation
    prs = Presentation(pptx)
    shapes = [sh for sh in prs.slides[0].shapes if sh.has_text_frame and sh.name != 'Source number']
    if any(sh.width > 0.9 * prs.slide_width for sh in shapes):     # a title bar over rows: read row by row
        shapes.sort(key=lambda sh: (round(sh.top / 12700), sh.left))
    else:                                                           # side-by-side panels: one column at a time
        shapes.sort(key=lambda sh: (sh.left >= prs.slide_width / 2, sh.top))
    return ' / '.join(t for t in (sh.text_frame.text.replace('\n', ', ').strip() for sh in shapes) if t)


def inline_run(rid, cx, cy, docpr_id, name, descr):
    xml = (f'<w:r xmlns:w="{W}" xmlns:wp="{WP}" xmlns:a="{A}" xmlns:pic="{PIC}" xmlns:r="{R}"><w:drawing>'
           f'<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
           f'<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="{docpr_id}" name="{name}" descr=""/>'
           '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
           f'<a:graphic><a:graphicData uri="{PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="{name}"/>'
           f'<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch>'
           f'</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
           '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
           '</wp:inline></w:drawing></w:r>')
    r = etree.fromstring(xml)
    r.find(f'.//{{{WP}}}docPr').set('descr', descr)
    return r


def main(docx, png_dir, pairs):
    docx = Path(docx)
    z = zipfile.ZipFile(docx)
    parts = {n: z.read(n) for n in z.namelist()}
    z.close()
    root = etree.fromstring(parts['word/document.xml'])
    body = root.find(w('body'))
    rels = parts['word/_rels/document.xml.rels'].decode('utf-8')
    ct = parts['[Content_Types].xml'].decode('utf-8')
    sect = body.find(f'.//{w("pgSz")}')
    mar = body.find(f'.//{w("pgMar")}')
    text_w = (int(sect.get(w('w'))) - int(mar.get(w('left'))) - int(mar.get(w('right')))) * 635
    docpr = max([int(x) for x in root.xpath('//wp:docPr/@id', namespaces={'wp': WP})] + [0])
    kids = list(body)
    for fig, gfx in pairs:
        png = Path(png_dir) / f'{gfx}a-NWIRP.png'
        num = fig.replace('-', r'\D?')
        cap = next((k for k, p in enumerate(kids) if p.tag == w('p') and style(p) == 'CaptionFigure'
                    and re.match(rf'\s*Figure\s*{num}\.', text(p))), None)
        if cap is None:
            raise SystemExit(f'caption for Figure {fig} not found')
        host = None
        for k in range(cap - 1, -1, -1):
            p = kids[k]
            if p.tag == w('p') and style(p) == 'CaptionFigure':
                break
            if is_drawn(p):
                host = p
                break
        if host is None:
            raise SystemExit(f'Figure {fig}: no drawn figure between its caption and the previous one')
        # the run holding the drawing: a direct child run, or the run wrapping an mc:AlternateContent
        run = next(r for r in host.iter(w('r')) if is_drawn(r) and r.getparent() is host
                   or (is_drawn(r) and r.getparent().tag in (w('ins'), w('hyperlink'))))
        if run.find(f'.//{w("commentRangeStart")}') is not None or run.find(f'.//{w("commentReference")}') is not None:
            raise SystemExit(f'Figure {fig}: comments sit inside the drawn figure; move them first')
        descr = f'Figure {fig}. ' + deck_text(Path(png_dir).parent / 'ppt' / f'{gfx}a-NWIRP.pptx')
        name = f'media/gfx_{gfx}a-NWIRP.png'
        parts['word/' + name] = png.read_bytes()
        n = 1
        while f'Id="rIdGfx{n}"' in rels:
            n += 1
        rid = f'rIdGfx{n}'
        rels = rels.replace('</Relationships>', f'<Relationship Id="{rid}" Type="{REL_IMAGE}" Target="{name}"/></Relationships>')
        pw, ph = Image.open(png).size
        cx = min(round(pw / 300 * 914400), text_w)
        cy = round(cx * ph / pw)
        docpr += 1
        new = inline_run(rid, cx, cy, docpr, f'{gfx}a-NWIRP.png', descr[:1500])
        rpr = run.find(w('rPr'))
        if rpr is not None:
            new.insert(0, rpr)
        run.addprevious(new)
        run.getparent().remove(run)
        print(f'Figure {fig}: drawn figure -> {name}  ({cx / 914400:.2f} x {cy / 914400:.2f} in)')
    if 'Extension="png"' not in ct:
        ct = ct.replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default ', 1)
    parts['word/document.xml'] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    parts['word/_rels/document.xml.rels'] = rels.encode('utf-8')
    parts['[Content_Types].xml'] = ct.encode('utf-8')
    with zipfile.ZipFile(docx, 'w', zipfile.ZIP_DEFLATED) as out:
        for n_, data in parts.items():
            out.writestr(n_, data)


if __name__ == '__main__':
    if len(sys.argv) < 4:
        sys.exit(__doc__)
    sys.stdout.reconfigure(encoding='utf-8')
    main(sys.argv[1], sys.argv[2], [tuple(x.split('=')) for x in sys.argv[3:]])
