"""Take interview quotes out of one-cell tables and set them as Quote paragraphs.

Usage: python unwrap_quote_tables.py DOCX [DOCX ...] [--editor "Name"] [--write]

Some authors box their quotes in a one-row, one-cell table. NWIRP sets a quote as a Quote paragraph
in the text, so each such table is replaced by its own paragraphs, in order, each on the Quote style;
empty paragraphs inside the cell are dropped. The words, runs, comments, bookmarks and tracked changes
inside the paragraphs are kept as they are, and the structural change is not tracked (as with other
table and image swaps). A one-cell table holding a figure or a data table is left alone.
Dry run unless --write.
"""
import argparse, re, sys, zipfile
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
w = lambda t: '{%s}%s' % (W, t)


def visible(el):
    return ''.join(t.text or '' for t in el.iter(w('t'))
                   if not any(a.tag == w('del') for a in t.iterancestors()))


def settle_revisions(p, editor):
    """Make the quote plain text: accept every other author's tracked change in it (the author who boxed
    the quotes inserted them as tracked text), reject the editor's (quotes are never edited), and drop
    formatting-change records. A paragraph-mark revision is cleared, keeping the paragraph."""
    n = 0
    for el in list(p.iter(w('ins'), w('del'), w('moveFrom'), w('moveTo'))):
        if el.getparent() is None:
            continue
        parent = el.getparent()
        if parent.tag == w('rPr'):                 # paragraph mark
            parent.remove(el); n += 1
            continue
        mine = el.get(w('author')) == editor
        removed = el.tag in (w('del'), w('moveFrom'))
        if removed != mine:                        # others' deletion accepted, editor's insertion rejected
            parent.remove(el)
        else:                                      # others' insertion accepted, editor's deletion rejected
            for t in el.iter(w('delText')):
                t.tag = w('t')
            for t in el.iter(w('delInstrText')):
                t.tag = w('instrText')
            i = list(parent).index(el)
            for k, child in enumerate(list(el)):
                parent.insert(i + k, child)
            parent.remove(el)
        n += 1
    for ch in list(p.iter(w('rPrChange'), w('pPrChange'))):
        ch.getparent().remove(ch); n += 1
    return n


def set_quote(p):
    ppr = p.find(w('pPr'))
    if ppr is None:
        ppr = etree.Element(w('pPr'))
        p.insert(0, ppr)
    ps = ppr.find(w('pStyle'))
    if ps is None:
        ps = etree.Element(w('pStyle'))
        ppr.insert(0, ps)
    ps.set(w('val'), 'Quote')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx', nargs='+')
    ap.add_argument('--editor', help="the editor's name: with it, the quotes' tracked changes are settled "
                                     "(others' accepted, the editor's rejected), so each quote is plain text")
    ap.add_argument('--write', action='store_true')
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    for path in a.docx:
        z = zipfile.ZipFile(path)
        parts = {n: z.read(n) for n in z.namelist()}
        z.close()
        root = etree.fromstring(parts['word/document.xml'])
        n = 0
        for tbl in list(root.iter(w('tbl'))):
            cells = tbl.findall(f'{w("tr")}/{w("tc")}')
            if len(cells) != 1 or tbl.find(f'.//{w("tbl")}') is not None:
                continue
            paras = cells[0].findall(w('p'))
            if any(p.find(f'.//{w("drawing")}') is not None for p in paras) or len(visible(cells[0])) < 40:
                continue          # a figure or a label, not a quote
            keep = [p for p in paras if visible(p).strip()]
            # comment and bookmark marks sitting directly in the cell travel with the paragraphs
            settled = 0
            for p in keep:
                if a.editor:
                    settled += settle_revisions(p, a.editor)
                set_quote(p)
                tbl.addprevious(p)
            tbl.getparent().remove(tbl)
            n += 1
            print(f'  table {n}: {len(keep)} quote paragraph(s), {settled} revisions settled, '
                  f'from "{visible(keep[0])[:60]}"')
        print(f'{path}: {n} quote tables' + ('' if a.write else ' (dry run)'))
        if a.write and n:
            parts['word/document.xml'] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
            with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as out:
                for name, data in parts.items():
                    out.writestr(name, data)


if __name__ == '__main__':
    main()
