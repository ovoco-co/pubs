"""Accept one author's tracked changes that fall inside a typed figure or table mention, so
Set-TableCrossReferences.ps1 can link it.

Usage: python accept_mention_revisions.py DOCX [DOCX ...] --author "Name" [--write]

Set-TableCrossReferences leaves a mention as text when it sits inside a tracked change. A Vale pass that
fixed "Table 6-1" to "Table 6–1" as a tracked change leaves every such mention split across a deletion and
an insertion, so none gets linked. The link replaces the mention with a field showing the caption's own
number, which makes that dash fix moot; accepting it first loses nothing. Only the named author's
revisions are accepted, and only those wholly inside a mention ("Table 6–1", "Figure 5–2"): an insertion
is unwrapped, a deletion removed. Anything else in the paragraph stays tracked. Dry run unless --write.
"""
import argparse, re, sys, zipfile
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
w = lambda t: '{%s}%s' % (W, t)
MENTION = re.compile(r'\b(?:Table|Figure)s?[  ]\d+[‐‑–—-]\d+')


def visible(el):
    return ''.join(t.text or '' for t in el.iter(w('t'))
                   if not any(a.tag == w('del') for a in t.iterancestors()))


def accept(p, author):
    """Accept author's revisions inside mentions in paragraph p; return the mentions touched."""
    # walk the paragraph's direct children, noting where each revision sits in the visible text
    pos, revs = 0, []
    for el in p:
        n = len(visible(el))
        # a field inside an insertion is a cross-reference already made: leave it tracked
        if el.tag in (w('ins'), w('del')) and el.get(w('author')) == author \
                and el.find(f'.//{w("fldChar")}') is None and el.find(f'.//{w("fldSimple")}') is None:
            revs.append((el, pos, pos + n))
        pos += n
    text = visible(p)
    spans = [m.span() for m in MENTION.finditer(text)]
    touched = set()
    for el, a, b in revs:
        for s, e in spans:
            # an insertion inside the mention, or a deletion at a point inside it
            if (el.tag == w('ins') and s <= a and b <= e and b > a) or (el.tag == w('del') and s < a < e):
                touched.add(text[s:e])
                if el.tag == w('ins'):
                    i = list(p).index(el)
                    for k, child in enumerate(list(el)):
                        p.insert(i + k, child)
                p.remove(el)
                break
    return touched


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx', nargs='+')
    ap.add_argument('--author', required=True)
    ap.add_argument('--write', action='store_true')
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    for path in a.docx:
        z = zipfile.ZipFile(path)
        parts = {n: z.read(n) for n in z.namelist()}
        z.close()
        root = etree.fromstring(parts['word/document.xml'])
        found = []
        for p in root.iter(w('p')):
            found += sorted(accept(p, a.author))
        print(f'{path}: {len(found)} mentions cleared of {a.author}\'s revisions'
              + ('' if a.write else ' (dry run)') + (': ' + ', '.join(found[:12]) if found else ''))
        if a.write and found:
            parts['word/document.xml'] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
            with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as out:
                for name, data in parts.items():
                    out.writestr(name, data)


if __name__ == '__main__':
    main()
