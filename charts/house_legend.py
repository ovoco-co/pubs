"""Replace the legend of an author's image with the house legend (as on GFX 1297b, NWIRP 2-1), and
correct labels in the art, as the figure's next version.

Usage:  python house_legend.py SPEC.json --gfx C:/.../NWIRP_2-02_Graphics [--only 1207,1210]

SPEC.json: {"1210": {"from": "a", "to": "b", "image_px": [962, 540], "keep_rows": [0, 466],
                     "cover_px": [[1560, 535, 1910, 722]],
                     "subhead": "Number of employees",
                     "items": [{"text": "5–9", "color": "009E73"},
                               {"text": "1–4", "swatch_px": [936, 1430, 1028, 1489]}],
                     "labels": [{"box": [482, 9, 584, 59], "text": "Construction/\\nManufacturing", "cap_px": 9.5}]}}

The deck ppt/<gfx><from>-NWIRP.pptx is copied to <gfx><to>-NWIRP.pptx. Its picture is cropped to
keep_rows (the author's legend sits below the art, so cropping takes it off cleanly; the image file is
not changed) and kept at the full 6.5 in width. Where the legend sits beside the art (the maps 1400-1405,
Dec 31, 2026), each "cover_px" box [l, t, r, b] is covered with a white rectangle instead. "from" and "to"
may be the same letter, to keep the version (the deck is then edited in place). Each "labels" entry covers old text in the art and sets
the new text over it (Arial, sized from the old cap height), as overlay_labels.py does.

Under the art goes the 1297b legend: a 0.25 pt black rule across the figure, "LEGEND" in Source Sans
Pro Bold 7.25 pt with 0.91 pt letter spacing (and "  |  subhead" in Semibold when given), the items in
as many columns as fit, each a 7.9 pt rounded swatch with no outline (the image's own color, or the
swatch cut from the image where it is hatched) and its label in Source Sans Pro Light 7.25 pt, black,
then a second rule, and the source number under it at the right, advanced to the new letter. Render
the PNG from PowerPoint at 300 dpi afterwards.
"""
import argparse, io, json, os, shutil
from pathlib import Path
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt, Emu

W = 468.0
FONT_DIR = Path(os.environ.get('LOCALAPPDATA', '')) / 'Microsoft' / 'Windows' / 'Fonts'
SIZE = 7.25                     # legend type, pt (1297b)
SPACING = 0.91                  # LEGEND letter spacing, pt
SWATCH, LABEL_DX, COL_GAP = 7.9, 12.4, 13.0
HEAD_DY, ROW1_DY, PITCH, BOTTOM_DY = 10.5, 22.5, 12.2, 8.5    # from the top rule, as on 1297b
LEFT = 3.6
CAP = 0.716                     # Arial cap height / em


def text_width(s, face):
    for d in (FONT_DIR, Path('C:/Windows/Fonts')):
        p = d / f'SourceSansPro-{face}.otf'
        if p.exists():
            return ImageFont.truetype(str(p), 725).getlength(s) / 100
    return len(s) * SIZE * 0.5


def no_style(shape):
    st = shape._element.find(qn('p:style'))
    if st is not None:
        shape._element.remove(st)


def text(slide, x, y, s, font, size=SIZE, bold=False, spacing=0, align=PP_ALIGN.LEFT, w=None):
    """A text box whose line is vertically centered on y."""
    h = size * 1.3
    tb = slide.shapes.add_textbox(Pt(x), Pt(y - h / 2), Pt(w or text_width(s, 'Light') + 6), Pt(h))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = align
    r = p.add_run(); r.text = s
    r.font.name = font; r.font.size = Pt(size); r.font.bold = bold; r.font.color.rgb = RGBColor(0, 0, 0)
    if spacing:
        r._r.get_or_add_rPr().set('spc', str(int(spacing * 100)))
    return tb, p


def rule(slide, y):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(0), Pt(y), Pt(W), Pt(y))
    no_style(c)
    c.line.color.rgb = RGBColor(0, 0, 0); c.line.width = Pt(0.25)
    c.name = 'Legend rule'


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('spec')
    ap.add_argument('--gfx', required=True)
    ap.add_argument('--only', default='')
    a = ap.parse_args()
    spec = json.load(open(a.spec, encoding='utf-8'))
    only = set(filter(None, a.only.split(',')))
    gdir = Path(a.gfx)
    for gfx, s in spec.items():
        if only and gfx not in only:
            continue
        src, dst = gdir / 'ppt' / f'{gfx}{s["from"]}-NWIRP.pptx', gdir / 'ppt' / f'{gfx}{s["to"]}-NWIRP.pptx'
        if src != dst:
            shutil.copyfile(src, dst)
        prs = Presentation(dst)
        sl = prs.slides[0]
        pic = next(sh for sh in sl.shapes if sh.shape_type == 13)
        iw, ih = s['image_px']
        top, bottom = s.get('keep_rows', [0, ih])
        image = Image.open(io.BytesIO(pic.image.blob)).convert('RGB')
        pic.crop_top, pic.crop_bottom = top / ih, (ih - bottom) / ih
        pic.left, pic.top, pic.width = 0, 0, Pt(W)
        pic.height = Emu(int(Pt(W) * (bottom - top) / iw))
        sx = pic.width / iw                                  # EMU per image pixel, both ways

        for l, t, r, b in s.get('cover_px', []):            # the author's legend, beside the art
            rect = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(int(l * sx)), Emu(int((t - top) * sx)),
                                       Emu(int((r - l) * sx)), Emu(int((b - t) * sx)))
            no_style(rect)
            rect.fill.solid(); rect.fill.fore_color.rgb = RGBColor(255, 255, 255); rect.line.fill.background()
            rect.name = 'Cover'

        for lab in s.get('labels', []):                      # corrections inside the art
            l, t, r, b = lab['box']
            pad = 2
            rect = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(int((l - pad) * sx)), Emu(int((t - top - pad) * sx)),
                                       Emu(int((r - l + 2 * pad) * sx)), Emu(int((b - t + 2 * pad) * sx)))
            no_style(rect)
            rect.fill.solid(); rect.fill.fore_color.rgb = RGBColor(255, 255, 255); rect.line.fill.background()
            size = lab['cap_px'] / CAP * sx / 12700
            lines = lab['text'].split('\n')
            cx, cy = (l + r) / 2 * sx / 12700, ((t + b) / 2 - top) * sx / 12700
            for k, line in enumerate(lines):
                y = cy + (k - (len(lines) - 1) / 2) * size * 1.15
                text(sl, cx - 60, y, line, 'Arial', size=round(size, 1), align=PP_ALIGN.CENTER, w=120)

        # the legend
        art_h = pic.height / 12700
        y0 = art_h + 3
        rule(sl, y0)
        tb, p = text(sl, LEFT, y0 + HEAD_DY, 'LEGEND', 'Source Sans Pro', bold=True, spacing=SPACING, w=300)
        tb.name = 'LEGEND'
        if s.get('subhead'):
            r = p.add_run(); r.text = '  |  ' + s['subhead']
            r.font.name = 'Source Sans Pro Semibold'; r.font.size = Pt(SIZE); r.font.color.rgb = RGBColor(0, 0, 0)
        items = s['items']
        widths = [LABEL_DX + text_width(it['text'], 'Light') for it in items]
        for cols in range(len(items), 0, -1):
            colw = [max(widths[k] for k in range(c, len(items), cols)) for c in range(cols)]
            if sum(colw) + COL_GAP * (cols - 1) <= W - LEFT:
                break
        xs = [LEFT]
        for c in range(1, cols):
            xs.append(xs[-1] + colw[c - 1] + COL_GAP)
        rows = -(-len(items) // cols)
        for k, it in enumerate(items):
            x, y = xs[k % cols], y0 + ROW1_DY + (k // cols) * PITCH
            if 'swatch_px' in it:                           # a hatched swatch: the author's own, cut out
                l, t, r, b = it['swatch_px']
                buf = io.BytesIO(); image.crop((l, t, r + 1, b + 1)).save(buf, 'PNG'); buf.seek(0)
                sl.shapes.add_picture(buf, Pt(x), Pt(y - SWATCH / 2), Pt(SWATCH), Pt(SWATCH))
            else:
                sw = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(x), Pt(y - SWATCH / 2), Pt(SWATCH), Pt(SWATCH))
                no_style(sw)
                sw.adjustments[0] = 0.32383
                sw.fill.solid(); sw.fill.fore_color.rgb = RGBColor.from_string(it['color']); sw.line.fill.background()
            lt, _ = text(sl, x + LABEL_DX, y, it['text'], 'Source Sans Pro Light')
        y1 = y0 + ROW1_DY + (rows - 1) * PITCH + BOTTOM_DY
        rule(sl, y1)

        for sh in list(sl.shapes):                          # the source number, under the bottom rule
            if sh.has_text_frame and sh.text_frame.text.strip().endswith('-NWIRP') and sh.name != 'LEGEND':
                sh.text_frame.paragraphs[0].runs[0].text = f'{gfx}{s["to"]}-NWIRP'
                sh.top = Pt(y1 + 2.2)
                sh.left = Pt(W) - sh.width
        prs.slide_height = Pt(y1 + 10.2)
        prs.save(dst)
        print(f'{dst.name}: art {art_h:.0f} pt, legend {len(items)} items in {cols} column(s), {len(s.get("labels", []))} label fixes')


if __name__ == '__main__':
    main()
