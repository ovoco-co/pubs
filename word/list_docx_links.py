"""Second, independent link sweep of a docx: XML-parsed, every part.
Prints one line per link-like thing found, and writes the unique external URLs to urls.txt."""
import zipfile, re, sys, os, posixpath, html
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
URL = re.compile(r'(?:https?://|ftp://|www\.|mailto:)[^\s<>"\]\)]+', re.I)
q = lambda ns, t: '{%s}%s' % (ns, t)
urls = set()

def run_text(el):
    return ''.join(t.text or '' for t in el.iter(q(W, 't'), q(W, 'delText')))

for f in sys.argv[2:]:
    z = zipfile.ZipFile(f); names = z.namelist(); base = os.path.basename(f)
    rows = []
    def p(*a): rows.append('  ' + ' | '.join(str(x) for x in a))
    rels_of = {}
    for n in names:
        if n.endswith('.rels'):
            src = posixpath.join(posixpath.dirname(posixpath.dirname(n)), posixpath.basename(n)[:-5])
            rx = etree.fromstring(z.read(n))
            rels_of[src] = {r.get('Id'): (r.get('Type').rsplit('/', 1)[-1], r.get('Target'), r.get('TargetMode')) for r in rx}
            for rid, (typ, tgt, mode) in rels_of[src].items():
                if mode == 'External':
                    urls.add(tgt)
                    if typ != 'hyperlink': p('EXTERNAL RELATIONSHIP', n, typ, tgt[:120])
                    if re.search(r'google\.', tgt or '', re.I): p('GOOGLE TARGET', n, rid, tgt[:120])
    docxml = etree.fromstring(z.read('word/document.xml'))
    bms = {b.get(q(W, 'name')) for b in docxml.iter(q(W, 'bookmarkStart'))}
    for n in names:
        if not n.endswith('.xml') or n.startswith('customXml'): continue
        try: root = etree.fromstring(z.read(n))
        except Exception: continue
        rels = rels_of.get(n, {})
        used = set()
        # w:hyperlink
        for h in root.iter(q(W, 'hyperlink')):
            rid = h.get(q(R, 'id')); anc = h.get(q(W, 'anchor')); t = run_text(h)
            if rid:
                used.add(rid)
                typ, tgt, mode = rels.get(rid, (None, None, None))
                if tgt is None: p('LINK TO MISSING RELATIONSHIP', n, rid, repr(t[:60]))
                elif not t.strip(): p('LINK ON WHITESPACE', n, tgt[:100])
                elif tgt.lower().startswith(('about:', 'file:', 'javascript:')) or re.match(r'[a-z]:\\', tgt, re.I): p('BAD TARGET', n, tgt[:100], repr(t[:60]))
                elif re.search(r'google\.', tgt, re.I): p('GOOGLE LINK', n, tgt[:100])
                else: p('link', n, repr(t[:70]), tgt[:110])
            elif anc:
                if anc not in bms: p('INTERNAL LINK TO MISSING BOOKMARK', n, anc, repr(t[:60]))
                else: p('internal', n, anc, repr(t[:50]))
            else: p('LINK WITH NO TARGET', n, repr(t[:60]))
        # complex fields: instruction may span several runs
        instr, depth, stack = '', 0, []
        for el in root.iter(q(W, 'fldChar'), q(W, 'instrText'), q(W, 'delInstrText')):
            if el.tag == q(W, 'fldChar'):
                k = el.get(q(W, 'fldCharType'))
                if k == 'begin': stack.append('')
                elif k in ('separate', 'end') and stack:
                    s = stack.pop() if k == 'end' else stack[-1]
                    if k == 'separate': stack[-1] = s + '\x00'
                    s = s.replace('\x00', '')
                    if k == 'end' or True:
                        if re.match(r'\s*HYPERLINK\b', s) and k == 'end':
                            m = re.search(r'"([^"]+)"', s); tgt = m.group(1) if m else ''
                            if '\\l' in s:
                                if tgt not in bms: p('FIELD LINK TO MISSING BOOKMARK', n, tgt)
                                else: p('field internal', n, tgt)
                            else:
                                urls.add(tgt)
                                p('GOOGLE FIELD LINK' if 'google.' in tgt.lower() else 'field link', n, tgt[:110])
                        elif re.match(r'\s*INCLUDE(PICTURE|TEXT)\b', s) and k == 'end': p('INCLUDE FIELD', n, s.strip()[:120])
            elif stack and not stack[-1].endswith('\x00'):
                stack[-1] += el.text or ''
        for fs in root.iter(q(W, 'fldSimple')):
            ins = fs.get(q(W, 'instr')) or ''
            if 'HYPERLINK' in ins or 'INCLUDE' in ins: p('fldSimple', n, ins[:120])
        # drawing and picture links, alt text
        for h in root.iter(q(A, 'hlinkClick'), q(A, 'hlinkHover')):
            rid = h.get(q(R, 'id'))
            if rid:
                used.add(rid); p('DRAWING LINK', n, rels.get(rid, ('?', '?MISSING'))[1])
        for el in root.iter():
            for k, v in el.attrib.items():
                if k.endswith('}descr') or k.endswith('}title') or k == 'descr' or k == 'title':
                    if URL.search(v or ''): p('URL IN ALT TEXT', n, v[:120])
                if k in ('href',) or k.endswith('}href'):
                    p('HREF ATTRIBUTE', n, el.tag.split('}')[-1], v[:120])
        # bare URLs in text, outside hyperlinks and fields
        if n.startswith('word/'):
            for para in root.iter(q(W, 'p')):
                txt = ''
                for t in para.iter(q(W, 't'), q(W, 'delText')):
                    anc = t.getparent()
                    inlink = any(a.tag == q(W, 'hyperlink') for a in anc.iterancestors())
                    txt += ' ' if inlink else (t.text or '')
                for u in URL.findall(txt): p('URL AS TEXT', n, u[:120])
        # anything mentioning google
        raw = z.read(n).decode('utf8', 'replace')
        for m in re.finditer(r'.{0,40}(google|goog_|kix\.|docs-internal)[^"<]{0,60}', raw, re.I):
            p('GOOGLE STRING', n, m.group(0)[:120])
        # docProps hyperlink list
        if n == 'docProps/app.xml' and 'HLinks' in raw: p('HLINKS LIST IN app.xml', re.findall(r'<vt:lpwstr>([^<]*)</vt:lpwstr>', raw.split('HLinks')[1])[:10])
    print('==', base)
    for r in rows: print(r)

open(sys.argv[1], 'w', encoding='utf-8').write('\n'.join(sorted(u for u in urls if u)))
