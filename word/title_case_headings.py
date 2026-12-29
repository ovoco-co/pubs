"""Put section headings, figure and table captions, and table header rows in title case, as tracked changes.

Usage: python title_case_headings.py <file.docx> [...] --author "Name" [--write]

Title case by grammar (Chicago): every word capitalized except articles, coordinating conjunctions and
prepositions ("a", "and", "the", "of", "over", "per", ...), which are lowercased unless they are the first or
last word or follow a colon. Each part of a hyphenated compound is treated as a word ("Short-Term").
Words already holding a capital after the first letter, or a digit, are left alone (acronyms such as SME,
CI, FEMA; "n = 403"), and so are single letters and units ("n", "p", "x", "mm", "mph").

What counts as a title:
  - paragraphs on the heading styles (Heading 1-4, the unnumbered and appendix heads);
  - the caption title, after "Figure 6-1." / "Table 5-3.": only the first sentence, so an explanatory
    sentence after it stays in sentence case;
  - each cell of a content table's header rows (the rows that repeat), one title per cell.
Field results (caption numbers, cross-references) are never touched; text inside another author's
pending insertion is changed inside it, and deleted text is skipped. Only the letters that change are
tracked (one w:del and one w:ins per word). Dry run unless --write, listing every change.
"""
import argparse, re, sys, zipfile
from pathlib import Path

from link_placeholder_refs import Doc, deleted, style, text, w

HEADINGS = {'Heading1', 'Heading2', 'Heading3', 'Heading4', 'Heading1NoNumber', 'Heading2NoNumber',
            'Heading3NoNumber', 'Heading4Sub-Head', 'AppendixHead', 'AppendixHead2', 'AppendixHead3'}
CAPTIONS = {'CaptionFigure', 'CaptionTable'}
MINOR = set('''a an the and but or nor for so yet as at by in of off on per to up via vs vs. with from into onto
over than upon after before during between among without within through under about across against along
around behind below beneath beside beyond down inside near outside past since toward towards until amid
versus x'''.split())
KEEP = {'n', 'p', 'x', 'mm', 'mph', 'km', 'ft', 'm', 'kg', 'pct', 'e.g.', 'i.e.', 'etc.'}
WORD = re.compile(r"[A-Za-z][A-Za-z'’.]*")


def target(title):
    """The title-cased form of a string, word by word; returns list of (start, old, new)."""
    words = [(m.start(), m.group().rstrip('.') if not m.group().lower() in KEEP else m.group())
             for m in WORD.finditer(title)]
    out = []
    for k, (i, wd) in enumerate(words):
        low = wd.lower()
        tok = re.search(r'\S*$', title[:i]).group() + re.match(r'\S*', title[i:]).group()   # whole token
        if '_' in tok or any(ch.isdigit() for ch in tok) and '–' not in tok and '-' not in tok:
            continue                                     # a variable code such as f8_short_term_rec
        if low in KEEP or any(ch.isdigit() for ch in wd) or any(ch.isupper() for ch in wd[1:]) or len(wd) == 1 and low not in ('a', 'i'):
            continue
        first = k == 0 or title[:i].rstrip().endswith((':', '—'))
        last = not re.search(r'[A-Za-z0-9]', title[i + len(wd):])      # nothing after it, not even a year
        new = low if low in MINOR and not first and not last else wd[0].upper() + wd[1:]
        if new != wd:
            out.append((i, wd, new))
    return out


def caption_title(s):
    """(start, end) of a caption's title: after the label and number, up to the end of its first sentence."""
    m = re.match(r'\s*(Figure|Table)[^.]*\.\s*', s)
    if not m:
        return None
    a = m.end()
    end = re.search(r'\.(\s|$)', s[a:])
    return a, a + end.start() if end else len(s)


def cells_of_header_rows(doc):
    for tbl in doc.body.iter(w('tbl')):
        st = tbl.find(f'{w("tblPr")}/{w("tblStyle")}')
        if st is not None and st.get(w('val')) == 'TableGrid':      # the page-anchored chapter banner
            continue
        for tr in tbl.findall(w('tr')):
            if tr.find(f'{w("trPr")}/{w("tblHeader")}') is None:
                break
            for tc in tr.findall(w('tc')):
                yield from tc.findall(w('p'))


def titles(doc):
    for p in doc.paras():
        if style(p) in HEADINGS:
            yield p, (0, len(text(p)))
        elif style(p) in CAPTIONS:
            span = caption_title(text(p))
            if span:
                yield p, span
    for p in cells_of_header_rows(doc):
        yield p, (0, len(text(p)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('files', nargs='+')
    ap.add_argument('--author', required=True)
    ap.add_argument('--write', action='store_true')
    a = ap.parse_args()
    for f in a.files:
        z = zipfile.ZipFile(f)
        from lxml import etree
        root = etree.fromstring(z.read('word/document.xml'))
        doc = Doc(root, a.author)
        changed = 0
        for p, (s0, s1) in list(titles(doc)):
            s = text(p)
            infield = doc.field_text(p)
            owner = []
            for t in [t for t in p.iter(w('t')) if not deleted(t)]:
                owner += [t in infield] * len(t.text or '')
            edits = [(s0 + i, old, new) for i, old, new in target(s[s0:s1])
                     if not any(owner[s0 + i:s0 + i + len(old)])]
            if not edits:
                continue
            print(f'  {s[:90]!r}')
            for i, old, new in reversed(edits):                  # right to left keeps earlier offsets valid
                k = next(j for j in range(len(old)) if old[j] != new[j])
                try:
                    doc.replace(p, old[k], [{'text': new[k]}], at=i + k)
                    changed += 1
                except SystemExit as e:
                    print(f'      SKIP {old!r}: {e}')
            print(f'    -> {text(p)[:90]!r}')
        print(f'{Path(f).name}: {changed} word(s) recased')
        if a.write and changed:
            tmp = Path(f).with_suffix('.tmp.docx')
            with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as out:
                for it in z.infolist():
                    out.writestr(it, etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
                                 if it.filename == 'word/document.xml' else z.read(it.filename))
            z.close()
            tmp.replace(f)


if __name__ == '__main__':
    sys.exit(main())
