"""Carry one reviewer's tracked changes from their copy of a chapter into our edited version, as that
reviewer's tracked changes.

Usage: python merge_reviewer_revisions.py <theirs.docx> <ours.docx> --author "Reviewer Name" [--write]

For each paragraph of theirs holding the author's insertions or deletions, the paragraph's text before
those changes is matched to the most similar paragraph of ours (visible text: every pending deletion
hidden, every pending insertion shown). Each change is placed through a character alignment of the two
texts, and only where the text it touches, and one character either side, reads the same in ours. A
change ours already carries (the text after it is already there) is reported as present; one whose text
ours has rewritten is reported as SKIP for a reader. Insertions and deletions keep the author's name and
date. Formatting changes (w:rPrChange, w:pPrChange) are counted, not carried. --skip holds back a change
to be made another way (a typed table number that should be a cross-reference). Dry run unless --write.
"""
import argparse, difflib, sys, zipfile
from lxml import etree

sys.path.insert(0, __file__.rsplit('\\', 1)[0].rsplit('/', 1)[0])
from link_placeholder_refs import Doc, W, w, text, deleted  # noqa: E402

CTX = 1      # characters either side of a change that must match


def rev(el):
    for a in el.iterancestors():
        if a.tag in (w('ins'), w('del'), w('moveFrom'), w('moveTo')):
            return a
    return None


def their_changes(root, author):
    """[(base text, [(kind, pos, text, date)], formatting count)] per paragraph with the author's changes.
    base is the paragraph without the author's changes; pos is an offset into base."""
    out = []
    for p in root.iter(w('p')):
        base, ops, mine = [], [], False
        for el in p.iter(w('t'), w('delText')):
            r = rev(el)
            s = el.text or ''
            if r is not None and r.get(w('author')) == author:
                mine = True
                kind = 'ins' if r.tag in (w('ins'), w('moveTo')) else 'del'
                pos = len(''.join(base))
                if ops and ops[-1][0] == kind and ops[-1][4] is r.getparent() and \
                        ops[-1][1] + (len(ops[-1][2]) if kind == 'del' else 0) == pos:
                    ops[-1][2] += s
                else:
                    ops.append([kind, pos, s, r.get(w('date')), r.getparent()])
                if kind == 'del':
                    base.append(s)
            elif r is not None and r.tag in (w('del'), w('moveFrom')):
                continue
            elif el.tag == w('t'):
                base.append(s)
        fmt = sum(1 for e in p.iter(w('rPrChange'), w('pPrChange')) if e.get(w('author')) == author)
        if mine:
            out.append((''.join(base), [o[:4] for o in ops], fmt))
    return out


def mapper(a, b):
    """Map each offset of a to b where the character sits in an equal block, else None."""
    m = [None] * (len(a) + 1)
    for i, j, n in difflib.SequenceMatcher(None, a, b, autojunk=False).get_matching_blocks():
        for k in range(n + 1):
            m[i + k] = j + k
    return m


def insert_at(d, p, i, s):
    """A tracked insertion of s before visible character i of p."""
    ts = [t for t in p.iter(w('t')) if not deleted(t)]
    pos, anchor, before = 0, None, False
    for t in ts:
        n = len(t.text or '')
        if pos < i <= pos + n:                   # i falls inside or at the end of t: split there
            run = d.split(p, pos, i)[-1] if i - pos < n else t.getparent()
            if i - pos < n:
                d.split(p, i, pos + n)
            anchor = run
            break
        pos += n
    if anchor is None:                           # i == 0: before the first visible run
        anchor, before = ts[0].getparent(), True
    rpr = anchor.find(w('rPr'))
    ins = d.rev('ins')
    ins.append(d.run(rpr, d.t(s)))
    outer = anchor.getparent()
    if outer.tag == w('ins'):                    # inside another author's insertion: split it at the anchor
        rest = list(anchor.itersiblings()) if not before else [anchor] + list(anchor.itersiblings())
        tail = etree.Element(w('ins'), dict(outer.attrib))
        tail.set(w('id'), d.nid())
        for el in rest:
            tail.append(el)
        outer.addnext(tail)
        if len(outer) == 0 or all(c.tag == w('rPr') for c in outer):
            outer.getparent().remove(outer)
            tail.addprevious(ins)
        else:
            outer.addnext(ins)
        if len(tail) == 0:
            tail.getparent().remove(tail)
    elif before:
        anchor.addprevious(ins)
    else:
        anchor.addnext(ins)


def delete_span(d, p, i, j):
    runs = d.split(p, i, j)
    groups = []
    for r in runs:                               # one deletion per revision container the span crosses
        if groups and groups[-1][0].getparent() is r.getparent():
            groups[-1].append(r)
        else:
            groups.append([r])
    for g in groups:
        d.delete_runs(g)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('theirs'); ap.add_argument('ours')
    ap.add_argument('--author', required=True)
    ap.add_argument('--skip', action='append', default=[],
                    help='leave out changes whose context shows this text (e.g. one placed as a field instead)')
    ap.add_argument('--write', action='store_true')
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    theirs = etree.fromstring(zipfile.ZipFile(a.theirs).read('word/document.xml'))
    z = zipfile.ZipFile(a.ours)
    parts = {n: z.read(n) for n in z.namelist()}
    infos = {i.filename: i for i in z.infolist()}
    z.close()
    root = etree.fromstring(parts['word/document.xml'])
    d = Doc(root, a.author)
    paras = [p for p in d.paras()]
    placed = present = skipped = fmt_total = 0
    for base, ops, fmt in their_changes(theirs, a.author):
        fmt_total += fmt
        texts = [text(p) for p in paras]
        best = max(range(len(paras)), key=lambda k: difflib.SequenceMatcher(None, base, texts[k], autojunk=False).quick_ratio()
                   if abs(len(texts[k]) - len(base)) < max(40, len(base)) else 0)
        ratio = difflib.SequenceMatcher(None, base, texts[best], autojunk=False).ratio()
        if ratio < 0.6:
            for kind, pos, s, _ in ops:
                print(f'  SKIP    no matching paragraph ({ratio:.2f}): {kind} {s!r} in "{base[max(0, pos - 30):pos + 30]}"')
                skipped += 1
            continue
        p, ours = paras[best], texts[best]
        m = mapper(base, ours)
        todo = []
        for kind, pos, s, date in ops:
            end = pos + (len(s) if kind == 'del' else 0)
            lo, hi = max(0, pos - CTX), min(len(base), end + CTX)
            ctx = f'"{base[max(0, pos - 30):pos]}[{"-" if kind == "del" else "+"}{s}]{base[end:end + 30]}"'
            ok = all(m[k] is not None for k in range(lo, hi + 1)) and m[hi] - m[lo] == hi - lo
            if ok:
                todo.append((m[pos], m[end], kind, s, date, ctx))
                continue
            # already there? the text after the change, around it, reads so in ours
            after = base[max(0, pos - 15):pos] + (s if kind == 'ins' else '') + base[end:end + 15]
            if after in ours:
                print(f'  present {ctx}')
                present += 1
            else:
                print(f'  SKIP    text differs in ours: {ctx}')
                skipped += 1
        held = [t for t in todo if any(k in t[5] for k in a.skip)]
        for t in held:
            print(f'  held    {t[5]}')
        todo = [t for t in todo if t not in held]
        # right to left; at one offset the deletion first, so the insertion lands just before it
        for i, j, kind, s, date, ctx in sorted(todo, key=lambda t: (-t[0], t[2] == 'ins')):
            d.date = date or d.date
            if kind == 'del':
                delete_span(d, p, i, j)
            else:
                insert_at(d, p, i, s)
            print(f'  {kind:7} {ctx}')
            placed += 1
    print(f'{a.ours}: {placed} placed, {present} already present, {skipped} skipped, '
          f'{fmt_total} formatting changes not carried' + ('' if a.write else ' (dry run)'))
    if a.write:
        parts['word/document.xml'] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
        tmp = a.ours + '.tmp'
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as out:
            for name, data in parts.items():
                out.writestr(infos.get(name) or name, data)
        import os
        os.replace(tmp, a.ours)


if __name__ == '__main__':
    main()
