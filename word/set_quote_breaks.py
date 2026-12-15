"""Put one QuoteBreak paragraph between consecutive interview quotes.

Usage: python set_quote_breaks.py DOCX [DOCX ...] [--write]

An empty Body Text paragraph between two Quote paragraphs leaves a gap of a full line plus its spacing.
QuoteBreak is an empty spacer: 0 pt before and after, a 2 pt exact line, no shading, so each quote
keeps its own box with a narrow white gap between boxes. This
  - adds the QuoteBreak style to styles.xml if the file lacks it;
  - restyles each empty paragraph that sits between two Quote paragraphs as QuoteBreak (several empty
    ones in a row become one);
  - inserts a QuoteBreak between two Quote paragraphs that touch, when the first ends with its interview
    code ("(126_0:02:32)"); a quote without a code runs on into the next paragraph and is left joined.
Spacing only: no text changes, and nothing is tracked. Dry run unless --write.
"""
import argparse, re, sys, zipfile
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
w = lambda t: '{%s}%s' % (W, t)
STYLE = ('<w:style w:type="paragraph" w:customStyle="1" w:styleId="QuoteBreak"><w:name w:val="Quote Break"/>'
         '<w:basedOn w:val="Normal"/><w:next w:val="Quote"/><w:uiPriority w:val="75"/><w:qFormat/>'
         '<w:pPr><w:keepNext/><w:spacing w:before="0" w:after="0" w:line="40" w:lineRule="exact"/></w:pPr>'
         '<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:style>')
CODE = re.compile(r'(\(\s*\d{2,4}[^()]*\d\s*\)|\d{2,4}_\s*\d[\d:.]*\)?)[\s\u00a0\u200b.]*$')   # (126_0:02:32), (127 in 0:05:31 – 0:07:28), 134_0:00:45


def style(p):
    s = p.find(f'{w("pPr")}/{w("pStyle")}')
    return s.get(w('val')) if s is not None else ''


def visible(p):
    return ''.join(t.text or '' for t in p.iter(w('t'))
                   if not any(a.tag == w('del') for a in t.iterancestors()))


def empty(p):
    return not visible(p).strip() and p.find(f'.//{w("drawing")}') is None and p.find(f'.//{w("pict")}') is None \
        and p.find(f'.//{w("commentRangeStart")}') is None and p.find(f'{w("pPr")}/{w("sectPr")}') is None


def make_break(p):
    """Restyle p as QuoteBreak, dropping direct paragraph formatting that would override the style."""
    ppr = p.find(w('pPr'))
    if ppr is None:
        ppr = etree.Element(w('pPr')); p.insert(0, ppr)
    for x in list(ppr):
        if x.tag in (w('spacing'), w('ind'), w('jc'), w('shd'), w('pBdr')):
            ppr.remove(x)
    ps = ppr.find(w('pStyle'))
    if ps is None:
        ps = etree.Element(w('pStyle')); ppr.insert(0, ps)
    ps.set(w('val'), 'QuoteBreak')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx', nargs='+')
    ap.add_argument('--write', action='store_true')
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    for path in a.docx:
        z = zipfile.ZipFile(path)
        parts = {n: z.read(n) for n in z.namelist()}
        z.close()
        root = etree.fromstring(parts['word/document.xml'])
        body = root.find(w('body'))
        restyled = removed = inserted = 0
        kids = list(body)
        i = 0
        while i < len(kids):
            p = kids[i]
            if p.tag == w('p') and style(p) == 'Quote':
                j = i + 1
                while j < len(kids) and kids[j].tag == w('p') and empty(kids[j]):
                    j += 1
                if j < len(kids) and kids[j].tag == w('p') and style(kids[j]) == 'Quote':
                    gap = kids[i + 1:j]
                    if gap:
                        make_break(gap[0]); restyled += 1
                        for extra in gap[1:]:
                            body.remove(extra); removed += 1
                    elif CODE.search(visible(p)):
                        br = etree.Element(w('p'))
                        p.addnext(br); make_break(br); inserted += 1
                i = j
            else:
                i += 1
        st = parts['word/styles.xml'].decode('utf-8')
        add_style = 'w:styleId="QuoteBreak"' not in st and (restyled or inserted)
        print(f'{path}: {restyled} empty paragraphs made QuoteBreak, {removed} extra empty ones removed, '
              f'{inserted} QuoteBreaks inserted' + (', style added' if add_style else '')
              + ('' if a.write else ' (dry run)'))
        if a.write and (restyled or inserted or removed):
            if add_style:
                parts['word/styles.xml'] = st.replace('</w:styles>', STYLE + '</w:styles>').encode('utf-8')
            parts['word/document.xml'] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
            with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as out:
                for name, data in parts.items():
                    out.writestr(name, data)


if __name__ == '__main__':
    main()
