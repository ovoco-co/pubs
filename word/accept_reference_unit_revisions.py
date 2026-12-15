"""Accept one author's reference and unit changes, reject that author's changes inside quotes, and leave
the rest tracked.

Usage: python accept_reference_unit_revisions.py DOCX [DOCX ...] --author "Name" [--write]

The editor's pass leaves several kinds of tracked change in one name. The ones a reviewer has no reason
to read one by one are accepted:
  - reference: a change that inserts a field (a Zotero citation or bibliography, a cross-reference),
    one that replaces a typed citation ("(Barney, 1991)") or an "XX" placeholder, and anything in the
    References section (the typed list the Zotero bibliography replaced);
  - unit: a change to spacing, a percent sign or a dash next to a number ("27%" -> "27 %", a nonbreaking
    space joining value and unit, "5-2" -> "5–2").
A change of the author's inside a Quote paragraph is rejected: interview quotes stay as spoken.
Everything else (wording, typos, terms) stays tracked for review.

Works on the XML (Word took over an hour a chapter through COM). Revisions that sit next to each other
in a paragraph, with only bookmarks, comment marks or proofing marks between, are judged as one change,
so a deletion and the field that replaces it go together. A paragraph wholly deleted by the author in
the References section is removed with its mark; other paragraph-mark revisions are left as they are.
Body, footnotes and endnotes are covered. Dry run unless --write.
"""
import argparse, re, sys, zipfile
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
w = lambda t: '{%s}%s' % (W, t)
REV = (w('ins'), w('del'))
INERT = (w('bookmarkStart'), w('bookmarkEnd'), w('commentRangeStart'), w('commentRangeEnd'), w('proofErr'),
         w('permStart'), w('permEnd'))
YEAR = re.compile(r'\b(1[89]|20)\d\d[a-z]?\b')
PLACEHOLDER = re.compile(r'\b(XX+|xx+)\b')
DASHES = '‐‑–—-'


def norm(s):
    s = re.sub(r'[\s ()%]', '', s)    # spacing, parentheses and the percent sign around a value
    return re.sub(f'[{DASHES}]', '-', s)


def style(p):
    s = p.find(f'{w("pPr")}/{w("pStyle")}')
    return s.get(w('val')) if s is not None else ''


def rev_text(el):
    return ''.join(t.text or '' for t in el.iter(w('t'), w('delText')))


def has_field(el):
    return any(True for _ in el.iter(w('fldChar'), w('instrText'), w('delInstrText'), w('fldSimple')))


def live_text(p):
    return ''.join(t.text or '' for t in p.iter(w('t')) if not any(a.tag == w('del') for a in t.iterancestors()))


def classify(group, quote, in_refs):
    dels = ''.join(rev_text(e) for e in group if e.tag == w('del'))
    ins = ''.join(rev_text(e) for e in group if e.tag == w('ins'))
    if quote:
        return 'quote'
    if any(has_field(e) for e in group) or in_refs:
        return 'reference'
    if PLACEHOLDER.search(dels) or (YEAR.search(dels) and ('(' in dels or 'et al' in dels) and len(dels) < 300):
        return 'reference'
    if norm(dels) == norm(ins) and (re.search(r'\d|%', dels + ins) or (not dels and ins == ' ')):
        return 'unit'          # a lone nonbreaking space is join_number_units joining a value to its unit
    return 'keep'


def accept(el):
    parent = el.getparent()
    if el.tag == w('del'):
        parent.remove(el)
    else:
        unwrap(el)


def reject(el):
    parent = el.getparent()
    if el.tag == w('ins'):
        parent.remove(el)
    else:
        for t in el.iter(w('delText')):
            t.tag = w('t')
        for t in el.iter(w('delInstrText')):
            t.tag = w('instrText')
        unwrap(el)


def unwrap(el):
    parent = el.getparent()
    i = list(parent).index(el)
    for k, child in enumerate(list(el)):
        parent.insert(i + k, child)
    parent.remove(el)


def groups_in(container, author):
    """Runs of the author's ins/del among the container's children, inert marks allowed between."""
    out, cur = [], []
    for ch in container:
        if ch.tag in REV and ch.get(w('author')) == author:
            cur.append(ch)
        elif ch.tag in INERT and cur:
            continue
        else:
            if cur:
                out.append(cur); cur = []
            if ch.tag in (w('hyperlink'), w('smartTag'), w('sdt'), w('sdtContent'), w('fldSimple')):
                out += groups_in(ch, author)
    if cur:
        out.append(cur)
    return out


def process(root, author, counts, samples, refs_heading=True):
    paras = list(root.iter(w('p')))
    ref_start = None
    if refs_heading:
        for k, p in enumerate(paras):
            if live_text(p).strip() in ('References', 'Reference', 'Bibliography') and \
                    ('Heading' in style(p) or 'NoNumber' in style(p)):
                ref_start = k
                break
    for k, p in enumerate(paras):
        if p.getparent() is None:
            continue
        in_refs = ref_start is not None and k > ref_start
        quote = style(p) == 'Quote'
        # a reference entry the author deleted whole, mark included: accept by removing the paragraph
        mark = p.find(f'{w("pPr")}/{w("rPr")}/{w("del")}')
        if in_refs and mark is not None and mark.get(w('author')) == author and not live_text(p).strip() \
                and p.find(f'.//{w("ins")}') is None:
            # a comment on the old entry moves to the References heading rather than vanishing
            head = paras[ref_start]
            for m in list(p.iter(w('commentRangeStart'))):
                ppr = head.find(w('pPr'))
                head.insert(list(head).index(ppr) + 1 if ppr is not None else 0, m)
            for m in list(p.iter(w('commentRangeEnd'))):
                head.append(m)
            for ref in list(p.iter(w('commentReference'))):
                r = ref.getparent()
                if r.getparent().tag == w('del'):      # keep the reference mark live, outside the deletion
                    r.getparent().remove(r)
                else:
                    r.getparent().remove(r)
                head.append(r)
            p.getparent().remove(p)
            counts['reference'] += 1
            continue
        for g in groups_in(p, author):
            kind = classify(g, quote, in_refs)
            counts[kind] += 1
            if len(samples[kind]) < 6:
                d = ''.join(rev_text(e) for e in g if e.tag == w('del'))[:40]
                i = ''.join(rev_text(e) for e in g if e.tag == w('ins'))[:40]
                samples[kind].append(f'{d!r} -> {i!r}')
            if kind == 'keep':
                continue
            for e in g:
                (reject if kind == 'quote' else accept)(e)
        # the author's inserted paragraph marks in References are part of the new bibliography
        if in_refs and mark is None:
            m = p.find(f'{w("pPr")}/{w("rPr")}/{w("ins")}')
            if m is not None and m.get(w('author')) == author:
                m.getparent().remove(m)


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
        counts = {'reference': 0, 'unit': 0, 'quote': 0, 'keep': 0}
        samples = {k: [] for k in counts}
        for name in ('word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml'):
            if name not in parts:
                continue
            root = etree.fromstring(parts[name])
            process(root, a.author, counts, samples, refs_heading=(name == 'word/document.xml'))
            parts[name] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
        print(f'{path.split("/")[-1].split(chr(92))[-1]}: accepted {counts["reference"]} reference and '
              f'{counts["unit"]} unit changes, rejected {counts["quote"]} inside quotes, left {counts["keep"]} '
              f'tracked' + ('' if a.write else ' (dry run)'))
        for k in ('quote', 'keep'):
            for s in samples[k]:
                print(f'    {k:<5} {s}')
        if a.write:
            with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as out:
                for name, data in parts.items():
                    out.writestr(name, data)


if __name__ == '__main__':
    main()
