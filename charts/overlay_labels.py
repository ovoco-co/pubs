"""Correct the text in an author's image without redrawing it: cover each old label and set the new one
on top, in the figure deck, as the next version.

Usage:  python overlay_labels.py SPEC.json --gfx C:/.../NWIRP_2-02_Graphics

SPEC.json: {"1207": {"from": "a", "to": "b", "image_px": [2400, 1536],
                     "labels": [{"box": [1063, 1442, 1124, 1476], "text": "1–4", "cap_px": 34}]}}

"box" is the old label's ink in the image's own pixels (left, top, right, bottom); "cap_px" the height
of its capital letters or digits, from which the new type is sized to match (Arial cap height is 0.716
of the em). Each label gets a white rectangle over the old ink (2 px of margin) and a text box centered
on it, Arial, black, no wrap; "\n" in the text gives a centered second line. The deck
ppt/<gfx><from>-NWIRP.pptx is copied to <gfx><to>-NWIRP.pptx with the source number advanced to the new
letter; render its PNG from PowerPoint at 300 dpi afterwards. The image itself is not touched.
"""
import argparse, json, shutil
from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt, Emu

CAP = 0.716        # Arial cap height / em


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('spec')
    ap.add_argument('--gfx', required=True, help='graphics folder holding ppt/ and png/')
    a = ap.parse_args()
    spec = json.load(open(a.spec, encoding='utf-8'))
    ppt = Path(a.gfx) / 'ppt'
    for gfx, s in spec.items():
        src, dst = ppt / f'{gfx}{s["from"]}-NWIRP.pptx', ppt / f'{gfx}{s["to"]}-NWIRP.pptx'
        shutil.copyfile(src, dst)
        prs = Presentation(dst)
        sl = prs.slides[0]
        pic = next(sh for sh in sl.shapes if sh.shape_type == 13)
        sx = pic.width / s['image_px'][0]          # EMU per image pixel
        sy = pic.height / s['image_px'][1]
        for lab in s['labels']:
            l, t, r, b = lab['box']
            pad = 2
            rect = sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(int(pic.left + (l - pad) * sx)),
                                       Emu(int(pic.top + (t - pad) * sy)), Emu(int((r - l + 2 * pad) * sx)),
                                       Emu(int((b - t + 2 * pad) * sy)))
            st = rect._element.find(qn('p:style'))
            if st is not None:
                rect._element.remove(st)
            rect.fill.solid(); rect.fill.fore_color.rgb = RGBColor(255, 255, 255); rect.line.fill.background()
            rect.name = f'Cover {lab["text"]}'
            size_pt = lab['cap_px'] / CAP * sy / 12700
            lines = lab['text'].split('\n')
            cx, cy = pic.left + (l + r) / 2 * sx, pic.top + (t + b) / 2 * sy
            h = Pt(size_pt * 1.2 * len(lines)); w = Emu(int((r - l) * sx * 1.6 + Pt(20)))
            tb = sl.shapes.add_textbox(Emu(int(cx - w / 2)), Emu(int(cy - h / 2)), w, h)
            tf = tb.text_frame
            tf.word_wrap = False
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            for i, line in enumerate(lines):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.alignment = PP_ALIGN.CENTER
                p.line_spacing = 1.0
                run = p.add_run(); run.text = line
                run.font.name = 'Arial'; run.font.size = Pt(round(size_pt, 1)); run.font.color.rgb = RGBColor(0, 0, 0)
            tb.name = f'Label {lab["text"]}'
        for sh in sl.shapes:                       # advance the source number
            if sh.has_text_frame and sh.text_frame.text.strip() == f'{gfx}{s["from"]}-NWIRP':
                sh.text_frame.paragraphs[0].runs[0].text = f'{gfx}{s["to"]}-NWIRP'
        prs.save(dst)
        print(f'{dst.name}: {len(s["labels"])} labels overlaid')


if __name__ == '__main__':
    main()
