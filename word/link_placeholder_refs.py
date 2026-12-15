"""Replace placeholder figure and table mentions ("Figure XX", "Table (XX)") with live cross-references, add
captions a figure is missing, and turn a typed table title into a numbered caption: all as tracked changes.

Usage: python link_placeholder_refs.py <file.docx> <plan.json> --author "Name" [--write]

Set-TableCrossReferences.ps1 links a mention that already carries a number; a placeholder names none, so
which caption it means is a reader's judgement, written down in plan.json:

  {"chapter": 5,
   "captions": [{"after": text, "title": "Days without Electricity", "model": "Figure 5-1"}],
   "typed_captions": [{"match": text, "prefix": "Table XX –", "model": "Table 7-1"}],
   "refs": [{"match": text, "find": "Figures XX and XX",
             "insert": [{"ref": "Figure 8-1"}, {"text": " and "}, {"ref": "Figure 8-2"}]}],
   "styles": [{"match": text, "nth": 1, "style": "BodyText"}],
   "link_typed": true}

A "refs" entry also corrects plain text: {"text": ...} items, or none for a deletion. "after" places
"find" right after that text, for a fix that has to stay inside one revision (another author's pending
insertion can hold half of a word).

"link_typed" then turns every typed mention of a caption in this chapter ("Table 6–1") that is not yet a
field into a tracked REF; Set-TableCrossReferences does the untracked ones but skips a mention inside a
tracked change. Run accept_mention_revisions.py first if a Vale pass split the mentions' dashes.

A caption goes after the paragraph "after" names, or after the one holding comment "after_comment" (an
image paragraph has no text to match). "match"/"after" pick the first paragraph whose visible text contains that text ("" with "style" plus
"empty_caption": true picks every empty caption paragraph). Steps run in the order captions,
typed_captions, refs, styles; a ref names the caption by the number it shows AFTER the captions are
added ("Figure 8-4" is the fourth live Figure caption). A caption is copied from "model" (its label and
STYLEREF/SEQ fields), so a new one matches its neighbours.

Each reference is { REF _Ref… \\h }, what Word's "Insert cross-reference, only label and number" writes,
pointing at the caption's _Ref bookmark (added the way Set-TableCrossReferences adds it when a caption has
none). Afterwards every SEQ result and every REF result showing a caption number is rewritten to the
numbering as it now stands, so the file reads right before Word updates its fields. Style changes are
not tracked (formatting); everything else is. Dry run unless --write.
"""
import argparse, copy, json, random, re, sys, zipfile
from datetime import datetime, timezone
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
w = lambda t: '{%s}%s' % (W, t)
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'
LABEL = {'CaptionFigure': 'Figure', 'CaptionTable': 'Table'}
DASHES = '‐‑–—-'


def deleted(el):
    return any(a.tag in (w('del'), w('moveFrom')) for a in el.iterancestors())


def style(p):
    s = p.find(f'{w("pPr")}/{w("pStyle")}')
    return s.get(w('val')) if s is not None else ''


def text(p):
    return ''.join(t.text or '' for t in p.iter(w('t')) if not deleted(t))


def number(ref):
    """'Figure 8-4' -> ('Figure', 4)."""
    m = re.fullmatch(rf'(Figure|Table) \d+[{DASHES}](\d+)', ref)
    if not m:
        raise SystemExit(f'not a caption number: {ref}')
    return m.group(1), int(m.group(2))


class Doc:
    def __init__(self, root, author):
        self.root, self.body = root, root.find(w('body'))
        self.author, self.date = author, datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
        ids = [int(x) for x in root.xpath('//@w:id', namespaces={'w': W}) if x.lstrip('-').isdigit()]
        self.next_id = max(ids + [0]) + 1
        self.log = []

    def nid(self):
        self.next_id += 1
        return str(self.next_id)

    def rev(self, kind):
        return etree.Element(w(kind), {w('id'): self.nid(), w('author'): self.author, w('date'): self.date})

    def paras(self):
        return list(self.body.iter(w('p')))

    def find(self, match, nth=1):
        hits = [p for p in self.paras() if match in text(p)]
        if len(hits) < nth:
            raise SystemExit(f'no paragraph contains: {match!r}')
        return hits[nth - 1]

    def captions(self, label):
        return [p for p in self.paras() if LABEL.get(style(p)) == label and self.seq_instr(p) is not None]

    def caption(self, ref):
        label, n = number(ref)
        caps = self.captions(label)
        if n > len(caps):
            raise SystemExit(f'{ref}: the chapter has {len(caps)} {label} captions')
        return caps[n - 1]

    @staticmethod
    def seq_instr(p):
        """The caption's live SEQ field: its instrText, or the w:fldSimple that holds it."""
        for it in p.iter(w('instrText'), w('fldSimple')):
            code = it.get(w('instr')) if it.tag == w('fldSimple') else it.text
            if re.match(r'\s*SEQ ', code or '') and not deleted(it):
                return it
        return None

    def bookmark(self, cap):
        """The caption's _Ref bookmark name, adding one round label and number if it has none."""
        for b in cap.iter(w('bookmarkStart')):
            if b.get(w('name'), '').startswith('_Ref'):
                return b.get(w('name'))
        name = '_Ref' + str(random.randint(100000000, 999999999))
        bid = self.nid()
        ppr = cap.find(w('pPr'))
        cap.insert(list(cap).index(ppr) + 1 if ppr is not None else 0,
                   etree.Element(w('bookmarkStart'), {w('id'): bid, w('name'): name}))
        # end after the SEQ field's end mark (or after the fldSimple)
        seq = self.seq_instr(cap)
        seen, end = False, None
        for el in cap.iter(w('instrText'), w('fldChar')):
            if el.tag == w('instrText') and el is seq:
                seen = True
            elif seen and el.get(w('fldCharType')) == 'end' and not deleted(el):
                end = el
                break
        run = seq if seq.tag == w('fldSimple') else end.getparent()
        holder = run.getparent()
        while holder is not cap:      # the run may sit inside a w:ins
            run, holder = holder, holder.getparent()
        cap.insert(list(cap).index(run) + 1, etree.Element(w('bookmarkEnd'), {w('id'): bid}))
        return name

    # -- runs ------------------------------------------------------------------------------------------
    def split(self, p, start, end):
        """The runs holding visible characters start..end of p, split so they hold exactly those."""
        pos, out = 0, []
        for t in [t for t in p.iter(w('t')) if not deleted(t)]:
            s = t.text or ''
            a, b = pos, pos + len(s)
            pos = b
            if b <= start or a >= end:
                continue
            r = t.getparent()
            if len(r.findall(w('t'))) != 1 or r.getparent().tag not in (w('p'), w('hyperlink'), w('ins')):
                raise SystemExit(f'cannot split run in: {text(p)[:60]!r}')
            lo, hi = max(start, a) - a, min(end, b) - a
            if hi < len(s):
                tail = copy.deepcopy(r)
                tail.find(w('t')).text = s[hi:]
                tail.find(w('t')).set(XML_SPACE, 'preserve')
                r.addnext(tail)
            if lo > 0:
                head = copy.deepcopy(r)
                head.find(w('t')).text = s[:lo]
                head.find(w('t')).set(XML_SPACE, 'preserve')
                r.addprevious(head)
            t.text = s[lo:hi]
            t.set(XML_SPACE, 'preserve')
            out.append(r)
        return out

    def delete_runs(self, runs):
        """Mark runs deleted. Runs inside another author's pending insertion are deleted inside it (as Word
        does), and that insertion is split after them, so what is returned can take a sibling w:ins."""
        if len({r.getparent() for r in runs}) != 1:
            raise SystemExit('the text to replace spans revisions')
        # each run is wrapped where it stands: other revisions between the runs keep their place
        for r in runs:
            d = self.rev('del')
            r.addprevious(d)
            for t in r.findall(w('t')):
                t.tag = w('delText')
            d.append(r)
        outer = d.getparent()
        if outer.tag != w('ins'):
            return d
        rest = list(d.itersiblings())
        if rest:
            tail = etree.Element(w('ins'), dict(outer.attrib))
            tail.set(w('id'), self.nid())
            for el in rest:
                tail.append(el)
            outer.addnext(tail)
        return outer

    def run(self, rpr, child):
        r = etree.Element(w('r'))
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        r.append(child)
        return r

    def t(self, s):
        t = etree.Element(w('t'))
        t.text = s
        t.set(XML_SPACE, 'preserve')
        return t

    def field(self, rpr, instr, result):
        def fc(kind):
            return etree.Element(w('fldChar'), {w('fldCharType'): kind})
        it = etree.Element(w('instrText'))
        it.text, _ = instr, it.set(XML_SPACE, 'preserve')
        return [self.run(rpr, fc('begin')), self.run(rpr, it), self.run(rpr, fc('separate')),
                self.run(rpr, self.t(result)), self.run(rpr, fc('end'))]

    # -- steps -----------------------------------------------------------------------------------------
    @staticmethod
    def field_text(p):
        """The w:t elements of p that belong to a field (its result, or a w:fldSimple)."""
        inside, stack = set(), []
        for el in p.iter(w('fldChar'), w('t')):
            if el.tag == w('fldChar'):
                if deleted(el):
                    continue
                k = el.get(w('fldCharType'))
                if k == 'begin':
                    stack.append(False)
                elif k == 'separate' and stack:
                    stack[-1] = True
                elif k == 'end' and stack:
                    stack.pop()
            elif stack or any(a.tag == w('fldSimple') for a in el.iterancestors()):
                inside.add(el)
        return inside

    def link_typed(self):
        """Every typed "Table 6–1" / "Figure 5–2" in body text that names a caption of this chapter becomes a
        tracked REF to it. Set-TableCrossReferences does this untracked but leaves a mention inside a
        tracked change; this does exactly those, as a tracked change of its own."""
        rx = re.compile(rf'\b(Table|Figure)[  ]({self.chapter})[{DASHES}](\d+)\b')
        for p in self.paras():
            if style(p) in LABEL or style(p).startswith('TOC'):
                continue
            tried = set()
            while True:
                infield = self.field_text(p)
                owner = []
                for t in [t for t in p.iter(w('t')) if not deleted(t)]:
                    owner += [t in infield] * len(t.text or '')
                s = text(p)
                todo = [m for m in rx.finditer(s) if not any(owner[m.start():m.end()]) and m.start() not in tried]
                if not todo:
                    break
                m = todo[0]
                tried.add(m.start())
                ref = f'{m.group(1)} {m.group(2)}-{m.group(3)}'
                if int(m.group(3)) > len(self.captions(m.group(1))):
                    self.log.append(f'skip    {m.group(0)!r}: no such caption')
                    continue
                try:
                    self.replace(p, m.group(0), [{'ref': ref}], at=m.start())
                except SystemExit as e:
                    self.log.append(f'skip    {m.group(0)!r}: {e}')

    def replace(self, p, find, items, at=None):
        s = text(p)
        i = s.find(find) if at is None else at
        if i < 0:
            raise SystemExit(f'{find!r} not in paragraph {s[:60]!r}')
        runs = self.split(p, i, i + len(find))
        rpr = runs[0].find(w('rPr'))
        d = self.delete_runs(runs)
        ins = self.rev('ins')
        if items:                 # no items: a plain deletion
            d.addnext(ins)
        shown = []
        for item in items:
            if 'text' in item:
                ins.append(self.run(rpr, self.t(item['text'])))
                shown.append(item['text'])
            else:
                label, n = number(item['ref'])
                cap = self.caption(item['ref'])
                result = f'{label} {self.chapter}–{n}'
                for r in self.field(rpr, f' REF {self.bookmark(cap)} \\h ', result):
                    ins.append(r)
                shown.append(result)
        self.log.append(f'ref     {find!r} -> {"".join(shown)!r}   in "{s[max(0, i - 40):i + len(find) + 20]}"')

    def number_runs(self, model):
        """Copies of the model caption's runs up to and including its SEQ field's end mark."""
        out, seen = [], False
        seq = self.seq_instr(model)
        for el in model:
            if el.tag == w('fldSimple'):
                c = copy.deepcopy(el)
                for b in c.findall(w('bookmarkStart')) + c.findall(w('bookmarkEnd')):
                    c.remove(b)
                out.append(c)
                if el is seq:
                    return out
                continue
            if el.tag not in (w('r'), w('ins'), w('hyperlink')):
                continue          # pPr, bookmarks, comment marks, deleted text
            for r in ([el] if el.tag == w('r') else list(el.iter(w('r')))):
                out.append(copy.deepcopy(r))
                fc = r.find(w('fldChar'))
                if seen and fc is not None and fc.get(w('fldCharType')) == 'end':
                    return out
                if r.find(w('instrText')) is seq:
                    seen = True
        raise SystemExit('model caption has no SEQ field')

    def add_caption(self, after, title, model_ref):
        model = self.caption(model_ref)
        g = self.find(after) if isinstance(after, str) else after
        p = etree.Element(w('p'))
        ppr = copy.deepcopy(model.find(w('pPr')))
        for x in ppr.findall(w('rPr')) + ppr.findall(w('pPrChange')):
            ppr.remove(x)
        rpr = etree.SubElement(ppr, w('rPr'))
        rpr.append(self.rev('ins'))
        p.append(ppr)
        ins = self.rev('ins')
        p.append(ins)
        runs = self.number_runs(model)
        for r in runs:
            ins.append(r)
        tail_rpr = runs[0].find(w('rPr'))
        ins.append(self.run(tail_rpr, self.t('.  ' + title)))
        g.addnext(p)
        self.log.append(f'caption new {LABEL[style(model)]} caption after "{text(g)[:40]}": {title!r}')

    def typed_caption(self, match, prefix, model_ref):
        model = self.caption(model_ref)
        p = self.find(match)
        s = text(p)
        if not s.startswith(prefix):
            raise SystemExit(f'{prefix!r} does not open {s[:60]!r}')
        runs = self.split(p, 0, len(prefix))
        d = self.delete_runs(runs)
        ins = self.rev('ins')
        d.addnext(ins)
        num = self.number_runs(model)
        for r in num:
            ins.append(r)
        ins.append(self.run(num[0].find(w('rPr')), self.t('.  ')))
        self.set_style(p, style(model))
        self.log.append(f'caption typed title -> {LABEL[style(model)]} caption: "{s[len(prefix):][:50]}"')

    def set_style(self, p, val):
        ppr = p.find(w('pPr'))
        if ppr is None:
            ppr = etree.Element(w('pPr'))
            p.insert(0, ppr)
        ps = ppr.find(w('pStyle'))
        if ps is None:
            ps = etree.Element(w('pStyle'))
            ppr.insert(0, ps)
        ps.set(w('val'), val)

    def renumber(self):
        """Rewrite each live SEQ result to its ordinal, and each REF result that shows a caption number to
        the number its caption now has."""
        changed = 0
        names = {}
        for label in ('Figure', 'Table'):
            for n, cap in enumerate(self.captions(label), 1):
                res = self.result_t(self.seq_instr(cap))
                if res is not None and res.text != str(n):
                    res.text, changed = str(n), changed + 1
                for b in cap.iter(w('bookmarkStart')):
                    names[b.get(w('name'))] = n
        for it in self.root.iter(w('instrText'), w('fldSimple')):
            code = it.get(w('instr')) if it.tag == w('fldSimple') else it.text
            m = re.match(r'\s*REF (\S+)', code or '')
            if not m or m.group(1) not in names or deleted(it):
                continue
            res = self.result_t(it)
            if res is None or not re.fullmatch(rf'(Figure|Table)\s*\d+[{DASHES}]?\d+', res.text or ''):
                continue
            new = re.sub(r'\d+$', str(names[m.group(1)]), res.text)   # keep the label's own spacing and dash
            if new != res.text:
                self.log.append(f'update  REF result {res.text!r} -> {new!r}')
                res.text, changed = new, changed + 1
        return changed

    def result_t(self, instr):
        """The single w:t of a field's result (None if the result is empty or spread over several)."""
        if instr.tag == w('fldSimple'):
            ts = [t for t in instr.iter(w('t')) if not deleted(t)]
            return ts[0] if len(ts) == 1 else None
        after, ts, depth = False, [], 0
        seq =list(self.root.iter(w('fldChar'), w('t'), w('instrText')))
        i = seq.index(instr)
        for el in seq[i + 1:]:
            if el.tag == w('fldChar'):
                k = el.get(w('fldCharType'))
                if deleted(el):
                    continue
                if k == 'begin':
                    depth += 1
                elif k == 'separate' and depth == 0:
                    after = True
                elif k == 'end':
                    if depth == 0:
                        break
                    depth -= 1
            elif el.tag == w('t') and after and depth == 0 and not deleted(el):
                ts.append(el)
        return ts[0] if len(ts) == 1 else None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx'); ap.add_argument('plan')
    ap.add_argument('--author', required=True)
    ap.add_argument('--write', action='store_true')
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding='utf-8')
    plan = json.load(open(a.plan, encoding='utf-8'))
    z = zipfile.ZipFile(a.docx)
    parts = {n: z.read(n) for n in z.namelist()}
    z.close()
    root = etree.fromstring(parts['word/document.xml'])
    d = Doc(root, a.author)
    d.chapter = str(plan['chapter'])
    for c in plan.get('captions', []):
        after = c.get('after')
        if 'after_comment' in c:   # a graphic has no text: find it by the comment anchored on it
            after = next(p for p in d.paras() for s in p.iter(w('commentRangeStart'))
                         if s.get(w('id')) == str(c['after_comment']))
        d.add_caption(after, c['title'], c['model'])
    for c in plan.get('typed_captions', []):
        d.typed_caption(c['match'], c['prefix'], c['model'])
    for r in plan.get('refs', []):
        try:                      # one entry that cannot be placed is reported; the others still go in
            p = d.find(r['match'])
            at = None
            if 'after' in r:      # the text to replace starts right after this, e.g. one letter of a word
                at = text(p).find(r['after']) + len(r['after'])
                if not text(p).startswith(r['find'], at):
                    raise SystemExit(f'{r["find"]!r} does not follow {r["after"]!r}: '
                                     f'{text(p)[at - 5:at + 10]!r}')
            d.replace(p, r['find'], r['insert'], at=at)
        except SystemExit as e:
            d.log.append(f'SKIP    {r["match"]!r}: {e}')
    if plan.get('link_typed'):
        d.link_typed()
    for s in plan.get('styles', []):
        targets = [p for p in d.paras() if style(p) in LABEL and not text(p).strip()] if s.get('empty_caption') \
            else [d.find(s['match'], s.get('nth', 1))]
        for p in targets:
            d.log.append(f'style   {style(p) or "-"} -> {s["style"]}: "{text(p)[:50]}"')
            d.set_style(p, s['style'])
    n = d.renumber()
    for line in d.log:
        print('  ' + line)
    print(f'{a.docx}: {len(d.log)} changes, {n} field results renumbered' + ('' if a.write else ' (dry run)'))
    if a.write:
        parts['word/document.xml'] = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
        with zipfile.ZipFile(a.docx, 'w', zipfile.ZIP_DEFLATED) as out:
            for name, data in parts.items():
                out.writestr(name, data)


if __name__ == '__main__':
    main()
