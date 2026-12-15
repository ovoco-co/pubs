"""Apply the mechanical HM Vale fixes in Word documents as tracked changes, working on the
document XML instead of through Word (word_vale_fix.py does the same through Word automation,
which takes hours on long chapters full of tables).

Usage:
    python xml_vale_fix.py <file.docx | folder> [...] --log <log.md|folder> --author "Name" [--write]

Same scope and rules as word_vale_fix.py: the text is read as it reads with every tracked change
accepted; tables, indented quotes, captions, the table of contents and reference entries are
skipped; Vale runs on that text with the HM config, and vale_fix.fix() plus the percentage
parentheses fixes decide the edits. Each edit is written the way Word records one: the old
characters as a w:del (w:delText) and the new ones as a w:ins, both by --author, with the run's own
formatting. An edit is skipped and logged when its text spans more than one run, or lies inside
another tracked change, a field code or a hyperlink to a bookmark. Dry run unless --write.
"""
import argparse
import copy
import json
import re
import subprocess
import sys
import tempfile
import zipfile
from collections import defaultdict
from datetime import datetime, timezone
from pathlib import Path

from lxml import etree

from output_paths import resolve_output_file
from vale_fix import DEFAULT_CONFIG, find_vale
from word_vale_fix import LINE_BREAKS, SKIP_STYLE, plan_edits

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
q = lambda t: '{%s}%s' % (W, t)
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'


class Para:
    """A paragraph's final text, with each character traced to the w:t element it came from."""

    def __init__(self, p):
        self.p = p
        self.chars = []  # (element or None, index in element text)
        for el in p.iter(q('t'), q('tab'), q('br'), q('noBreakHyphen'), q('delText'), q('instrText')):
            if el.tag in (q('delText'), q('instrText')):
                continue
            if any(a.tag == q('del') for a in el.iterancestors()):
                continue
            if el.tag == q('t'):
                self.chars += [(el, i) for i in range(len(el.text or ''))]
            else:
                self.chars.append((None, {'tab': '\t', 'br': '\x0b', 'noBreakHyphen': '\x1e'}[etree.QName(el).localname]))
        self.final = ''.join(e.text[i] if e is not None else i for e, i in self.chars)


def style_names(z):
    s = etree.fromstring(z.read('word/styles.xml'))
    return {st.get(q('styleId')): (st.find(q('name')).get(q('val')) if st.find(q('name')) is not None else '')
            for st in s.iter(q('style'))}


def collect(root, names):
    out = []
    for p in root.iter(q('p')):
        if any(a.tag == q('tbl') for a in p.iterancestors()):
            continue
        ppr = p.find(q('pPr'))
        sid = ppr.find(q('pStyle')).get(q('val')) if ppr is not None and ppr.find(q('pStyle')) is not None else 'Normal'
        if SKIP_STYLE.search(names.get(sid, sid)) or SKIP_STYLE.search(sid):
            continue
        ind = ppr.find(q('ind')) if ppr is not None else None
        if ind is not None and int(ind.get(q('left')) or ind.get(q('start')) or 0) > 0 and ppr.find(q('numPr')) is None:
            continue  # indented block: interview quote
        item = Para(p)
        if item.final.strip():
            out.append(item)
    return out


def vale(paras, config):
    with tempfile.TemporaryDirectory() as tmp:
        md = Path(tmp) / 'doc.md'
        md.write_text('\n\n'.join(LINE_BREAKS.sub(' ', p.final) for p in paras) + '\n', encoding='utf-8')
        r = subprocess.run([find_vale(), '--config', config, '--output', 'JSON', str(md)],
                           capture_output=True, text=True, encoding='utf-8')
        try:
            data = json.loads(r.stdout or '{}')
        except json.JSONDecodeError:
            sys.exit('Vale failed:\n' + (r.stderr.strip() or r.stdout.strip()))
    by = defaultdict(list)
    for alerts in data.values():
        for a in alerts:
            by[(a['Line'] - 1) // 2].append(a)
    return by


class Ids:
    def __init__(self, roots):
        self.n = max([int(e.get(q('id'))) for r in roots for e in r.iter() if (e.get(q('id')) or '').isdigit()] + [0]) + 5000
    def __call__(self):
        self.n += 1
        return str(self.n)


def apply(item, edit, author, date, ids):
    s, e, old, new, _ = edit
    # narrow the edit to the characters that change ("s.  T" -> "s. T" deletes one space), so an
    # edit whose flagged phrase crosses a run boundary can still land inside one run
    while old and new and old[0] == new[0]:
        old, new, s = old[1:], new[1:], s + 1
    while old and new and old[-1] == new[-1]:
        old, new, e = old[:-1], new[:-1], e - 1
    if not old and not new:
        return None
    if not old:   # pure insertion: anchor it to the character before
        if s == 0:
            return 'insertion at paragraph start'
        el, i = item.chars[s - 1]
        if el is None:
            return 'touches a tab, break or hyphen'
        return _insert_after(item, el, i, new, author, date, ids)
    span = item.chars[s:e]
    if not span or any(el is None for el, _ in span):
        return 'touches a tab, break or hyphen'
    el = span[0][0]
    if any(x is not el for x, _ in span) or [i for _, i in span] != list(range(span[0][1], span[0][1] + len(span))):
        return 'spans more than one run'
    run = el.getparent()
    if run.tag != q('r') or len(run.findall(q('t'))) != 1:
        return 'unusual run'
    for a in run.iterancestors():
        if a.tag in (q('ins'), q('del'), q('moveTo'), q('moveFrom')):
            return 'inside another tracked change'
        if a.tag == q('hyperlink') or a.tag == q('fldSimple'):
            return 'inside a link or field'
        if a.tag == q('p'):
            break
    # inside a complex field result? (a run between begin and end at the paragraph level)
    depth = 0
    for x in item.p.iter(q('fldChar'), q('r')):
        if x.tag == q('fldChar'):
            depth += {'begin': 1, 'end': -1}.get(x.get(q('fldCharType')), 0)
        elif x is run and depth > 0:
            return 'inside a field result'
    text = el.text
    a, b = span[0][1], span[-1][1] + 1
    assert text[a:b] == old, (text[a:b], old)
    rpr = run.find(q('rPr'))

    def mk_run(t, tag='t'):
        r = etree.Element(q('r'))
        if rpr is not None: r.append(copy.deepcopy(rpr))
        te = etree.SubElement(r, q(tag)); te.text = t
        if t != t.strip(): te.set(XML_SPACE, 'preserve')
        return r

    parent, idx = run.getparent(), run.getparent().index(run)
    pieces = []
    if a: pieces.append(mk_run(text[:a]))
    if old:
        d = etree.Element(q('del'), {q('id'): ids(), q('author'): author, q('date'): date}); d.append(mk_run(old, 'delText')); pieces.append(d)
    if new:
        i = etree.Element(q('ins'), {q('id'): ids(), q('author'): author, q('date'): date}); i.append(mk_run(new)); pieces.append(i)
    if b < len(text): pieces.append(mk_run(text[b:]))
    parent.remove(run)
    for k, pc in enumerate(pieces):
        parent.insert(idx + k, pc)
    return None


def _insert_after(item, el, i, new, author, date, ids):
    """Tracked insertion of `new` right after character i of w:t element el."""
    run = el.getparent()
    if run.tag != q('r') or len(run.findall(q('t'))) != 1:
        return 'unusual run'
    for a in run.iterancestors():
        if a.tag in (q('ins'), q('del'), q('moveTo'), q('moveFrom'), q('hyperlink'), q('fldSimple')):
            return 'inside another tracked change, a link or a field'
        if a.tag == q('p'):
            break
    rpr = run.find(q('rPr'))
    text = el.text

    def mk_run(t):
        r = etree.Element(q('r'))
        if rpr is not None: r.append(copy.deepcopy(rpr))
        te = etree.SubElement(r, q('t')); te.text = t
        if t != t.strip(): te.set(XML_SPACE, 'preserve')
        return r

    parent, idx = run.getparent(), run.getparent().index(run)
    ins = etree.Element(q('ins'), {q('id'): ids(), q('author'): author, q('date'): date}); ins.append(mk_run(new))
    pieces = [mk_run(text[:i + 1]), ins] + ([mk_run(text[i + 1:])] if text[i + 1:] else [])
    parent.remove(run)
    for k, pc in enumerate(pieces):
        parent.insert(idx + k, pc)
    return None


def process(path, author, config, write, log):
    z = zipfile.ZipFile(path)
    names = style_names(z)
    parts = [n for n in ('word/document.xml', 'word/footnotes.xml', 'word/endnotes.xml') if n in z.namelist()]
    roots = {n: etree.fromstring(z.read(n)) for n in parts}
    ids = Ids(roots.values())
    date = datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
    made = skipped = 0
    paras = [(n, p) for n in parts for p in collect(roots[n], names)]
    alerts = vale([p for _, p in paras], config)
    for idx in range(len(paras) - 1, -1, -1):
        part, item = paras[idx]
        for edit in reversed(plan_edits(item, alerts.get(idx, []))):
            reason = apply(item, edit, author, date, ids) if write else 'dry run'
            if write and reason is None:
                item = Para(item.p)  # positions to the left are unchanged, but rebuild to stay exact
            ok = reason in (None, 'dry run')
            made += ok; skipped += not ok
            log.append((path.name, idx + 1, edit[4], edit[2], edit[3], '' if reason in (None, 'dry run') else reason, item.final))
    if write and made:
        data = {i.filename: z.read(i.filename) for i in z.infolist()}
        for n, r in roots.items():
            data[n] = etree.tostring(r, xml_declaration=True, encoding='UTF-8', standalone=True)
        tmp = path.with_suffix('.tmp')
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
            for i in z.infolist(): o.writestr(i, data[i.filename])
        z.close(); tmp.replace(path)
    print(f'{path.name}: {made} edits{"" if write else " planned"}, {skipped} skipped')


def write_log(log_path, log, write):
    esc = lambda t: t.replace('|', '\\|').replace('\n', ' ')
    counts = defaultdict(int)
    for row in log:
        if not row[5]: counts[row[2]] += 1
    with log_path.open('w', encoding='utf-8') as out:
        out.write('# Vale tracked-change fixes ' + ('applied' if write else '(dry run)') + '\n\n| Rule | Edits |\n|---|---|\n')
        for rule, n in sorted(counts.items(), key=lambda x: -x[1]):
            out.write(f'| {rule} | {n} |\n')
        skipped = [r for r in log if r[5]]
        if skipped:
            out.write('\n## Skipped (make these by hand)\n\n| File | Paragraph | Rule | Was | Now | Why |\n|---|---|---|---|---|---|\n')
            for f, p, rule, old, new, why, _ in skipped:
                out.write(f'| {f} | {p} | {rule} | `{esc(old)}` | `{esc(new)}` | {why} |\n')
        cur = None
        for f, p, rule, old, new, why, text in sorted(log, key=lambda r: (r[0], r[1])):
            if f != cur:
                out.write(f'\n## {f}\n\n| Paragraph | Rule | Was | Now | In |\n|---|---|---|---|---|\n'); cur = f
            s = text.find(old)
            ctx = text[max(0, s - 40):s + len(old) + 40] if s >= 0 else text[:80]
            out.write(f'| {p} | {rule} | `{esc(old)}` | `{esc(new)}` | {esc(ctx)} |\n')


def main():
    ap = argparse.ArgumentParser(description=__doc__.split('\n')[0])
    ap.add_argument('inputs', type=Path, nargs='+')
    ap.add_argument('--log', required=True)
    ap.add_argument('--author', required=True)
    ap.add_argument('--config', default=DEFAULT_CONFIG)
    ap.add_argument('--write', action='store_true')
    a = ap.parse_args()
    docs = []
    for src in (p.resolve() for p in a.inputs):
        docs += [src] if src.is_file() else sorted(p for p in src.glob('*.docx') if not p.name.startswith('~$'))
    for d in docs:
        if (d.parent / ('~$' + d.name[2:])).exists():
            sys.exit(f'{d.name} is open in Word; nothing written.')
    log_path = resolve_output_file(a.log, 'xml-vale-fix-log.md', ('.md',))
    log = []
    for d in docs:
        process(d, a.author, a.config, a.write, log)
    write_log(log_path, log, a.write)
    print('Log:', log_path)


if __name__ == '__main__':
    main()
