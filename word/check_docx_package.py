"""Package and markup integrity for a docx: the faults found in earlier NWIRP and NCSTAR chapters."""
import zipfile, re, sys, posixpath
from collections import Counter
from lxml import etree

STORY = re.compile(r'word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$')

for f in sys.argv[1:]:
    z = zipfile.ZipFile(f); names = set(z.namelist()); out = []
    def p(*a): out.append(' '.join(str(x) for x in a))
    xml = {n: z.read(n).decode('utf8', 'replace') for n in names if n.endswith(('.xml', '.rels'))}
    for n, x in xml.items():
        try: etree.fromstring(x.encode())
        except Exception as e: p('NOT WELL-FORMED', n, e)

    # content types and relationships
    ct = xml['[Content_Types].xml']
    defaults = {d.lower() for d in re.findall(r'Extension="([^"]+)"', ct)}
    over = set(re.findall(r'PartName="/([^"]+)"', ct))
    for n in names:
        if n.endswith('/') or n == '[Content_Types].xml': continue
        if n not in over and n.rsplit('.', 1)[-1].lower() not in defaults: p('no content type:', n)
    for o in over - names: p('content type for a missing part:', o)
    for rn, rx in xml.items():
        if not rn.endswith('.rels'): continue
        base = posixpath.dirname(posixpath.dirname(rn))
        for m in re.finditer(r'<Relationship [^>]*>', rx):
            r = m.group(0)
            if 'TargetMode="External"' in r: continue
            t = re.search(r'Target="([^"]+)"', r).group(1)
            tp = t[1:] if t.startswith('/') else posixpath.normpath(posixpath.join(base, t))
            if tp not in names: p('relationship to a missing part:', rn, t)
        src = rn.replace('_rels/', '').replace('.rels', '')
        if src in xml:
            ids = set(re.findall(r'Id="([^"]+)"', rx))
            for u in set(re.findall(r'r:(?:id|embed|link|pict)="([^"]*)"', xml[src])) - ids:
                p('r:id not in the rels:', src, u)

    parts = [n for n in xml if n.startswith('word/') and n.endswith('.xml') and '_rels' not in n]
    story = [n for n in parts if STORY.match(n)]
    doc = xml['word/document.xml']
    docbm = set(re.findall(r'<w:bookmarkStart\b[^>]*w:name="([^"]+)"', doc))

    for n in story:
        x = xml[n]
        s = re.findall(r'<w:bookmarkStart\b[^>]*?w:id="(\d+)"', x)
        e = re.findall(r'<w:bookmarkEnd\b[^>]*?w:id="(\d+)"', x)
        for k, v in Counter(s).items():
            if v > 1: p('duplicate bookmarkStart id', n, k)
        if set(s) ^ set(e): p('unpaired bookmarks', n, sorted(set(s) ^ set(e))[:8])
        for k, v in Counter(re.findall(r'<w:bookmarkStart\b[^>]*w:name="([^"]+)"', x)).items():
            if v > 1: p('duplicate bookmark name', n, k)
        for m in re.finditer(r'<w:bookmarkStart\b[^>]*>', x):
            i = re.search(r'w:id="(\d+)"', m.group(0)).group(1)
            end = re.compile(r'<w:bookmarkEnd\b[^>]*w:id="%s"' % i).search(x, m.end())
            if end and end.start() - m.end() > 20000:
                nm = re.search(r'w:name="([^"]+)"', m.group(0)).group(1)
                if not nm.startswith('_Hlk'): p('long bookmark span', n, nm, end.start() - m.end(), 'chars')
        depth = 0; neg = False
        for m in re.finditer(r'fldCharType="(begin|separate|end)"', x):
            depth += {'begin': 1, 'end': -1}.get(m.group(1), 0); neg |= depth < 0
        if depth or neg: p('field characters unbalanced', n, depth)
        lost = len(re.findall(r'<w:t>(?: [^<]*|[^<]* )</w:t>', x))
        if lost: p('w:t with an edge space and no xml:space="preserve" (the space drops):', n, lost)
        eh = len(re.findall(r'<w:hyperlink\b[^>]*/>|<w:hyperlink\b[^>]*>\s*</w:hyperlink>', x))
        if eh: p('empty hyperlinks', n, eh)
        if re.search(r'<w:hyperlink\b(?:(?!</w:hyperlink>).)*?<w:hyperlink\b', x, re.S): p('nested hyperlink', n)
        dead = set(re.findall(r'w:anchor="([^"]+)"', x)) - docbm
        if dead: p('hyperlink to a missing bookmark', n, len(dead), sorted(dead)[:4])
        hi = [v for v in re.findall(r'w14:paraId="([0-9A-Fa-f]+)"', x) if int(v, 16) >= 0x80000000]
        if hi: p('paraId out of range', n, len(hi))
        bare = re.sub(r'<w:(t|instrText|delText|delInstrText)\b[^>]*>.*?</w:\1>', '', x, flags=re.S)
        st = len(re.findall(r'/>\s*/>', bare))
        if st: p('stray "/>"', n, st)
        if 'Source Sans Pro SemiBold' in x: p('font "Source Sans Pro SemiBold" (should be Semibold)', n, x.count('Source Sans Pro SemiBold'))
        ed = len(re.findall(r'<w:ins\b[^>]*>\s*</w:ins>|<w:del\b[^>]*>\s*</w:del>', x))
        if ed: p('empty ins/del', n, ed)
        if re.search(r'<w:del\b[^>/]*>(?:(?!</w:del>).)*?<w:t[ >]', x, re.S): p('w:t inside w:del (should be w:delText)', n)
        dl = len(re.findall(r'<w:delText', re.sub(r'<w:del\b[^>/]*>.*?</w:del>', '', x, flags=re.S)))
        if dl: p('w:delText outside a w:del', n, dl)
        sdt = re.findall(r'<w:tag w:val="([^"]+)"', x)
        if sdt: p('content-control tags', n, Counter(t.split('_')[0] for t in sdt).most_common(4))

    if 'Source Sans Pro SemiBold' in xml['word/styles.xml']: p('font "Source Sans Pro SemiBold" in styles.xml')
    allp = Counter(re.findall(r'w14:paraId="([^"]+)"', ''.join(xml[n] for n in parts)))
    if any(v > 1 for v in allp.values()): p('duplicate paraIds across parts', sum(1 for v in allp.values() if v > 1))
    rid = Counter(re.findall(r'<w:(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|trPrChange|tcPrChange)\b[^>]*?w:id="(\d+)"', ''.join(xml[n] for n in story)))
    if any(v > 1 for v in rid.values()): p('duplicate revision ids', sum(1 for v in rid.values() if v > 1))

    if 'word/comments.xml' in xml:
        c = xml['word/comments.xml']
        cid = set(re.findall(r'<w:comment\b[^>]*w:id="(\d+)"', c))
        text = ''.join(xml[n] for n in story if n != 'word/comments.xml')
        ref = set(re.findall(r'<w:commentReference w:id="(\d+)"', text))
        rs = set(re.findall(r'<w:commentRangeStart w:id="(\d+)"', text))
        rend = set(re.findall(r'<w:commentRangeEnd w:id="(\d+)"', text))
        if cid - ref: p('comments with no reference in the text', sorted(cid - ref, key=int))
        if ref - cid: p('comment references with no comment', sorted(ref - cid, key=int))
        if rs ^ rend: p('comment ranges unpaired', sorted(rs ^ rend, key=int))
        for i in cid:
            a = doc.find('<w:commentRangeStart w:id="%s"' % i); b = doc.find('<w:commentRangeEnd w:id="%s"' % i)
            if a >= 0 and b >= 0 and b < a: p('comment range ends before it starts', i)
        last = [(re.findall(r'w14:paraId="([^"]+)"', b) or [None])[-1] for b in re.findall(r'<w:comment\b[^>]*>(.*?)</w:comment>', c, re.S)]
        if None in last: p('comments with no paraId', last.count(None))
        if 'word/commentsExtended.xml' in xml:
            cx = xml['word/commentsExtended.xml']
            ex = set(re.findall(r'w15:paraId="([^"]+)"', cx))
            if set(last) - ex - {None}: p('comments missing from commentsExtended', len(set(last) - ex - {None}))
            if ex - set(last): p('commentsExtended entries with no comment', len(ex - set(last)))
            if set(re.findall(r'w15:paraIdParent="([^"]+)"', cx)) - ex: p('reply points at a missing parent')
        if 'word/commentsIds.xml' in xml:
            ci = dict(re.findall(r'w16cid:paraId="([^"]+)" w16cid:durableId="([^"]+)"', xml['word/commentsIds.xml']))
            if set(last) - set(ci) - {None}: p('comments missing from commentsIds', len(set(last) - set(ci) - {None}))
            if set(ci) - set(last): p('commentsIds entries with no comment', len(set(ci) - set(last)))
            if any(v > 1 for v in Counter(ci.values()).values()): p('duplicate durableIds')
            if 'word/commentsExtensible.xml' in xml:
                cxx = set(re.findall(r'w16cex:durableId="([^"]+)"', xml['word/commentsExtensible.xml']))
                if set(ci.values()) - cxx: p('durableIds missing from commentsExtensible', len(set(ci.values()) - cxx))
                if cxx - set(ci.values()): p('commentsExtensible entries with no comment', len(cxx - set(ci.values())))
        people = set(re.findall(r'w15:author="([^"]+)"', xml.get('word/people.xml', '')))
        au = set(re.findall(r'<w:comment\b[^>]*w:author="([^"]+)"', c))
        if people and au - people: p('comment authors not in people.xml', sorted(au - people))

    for kind in ('footnote', 'endnote'):
        part = 'word/%ss.xml' % kind
        if part in xml:
            have = set(re.findall(r'<w:%s\b[^>]*w:id="(-?\d+)"' % kind, xml[part]))
            refs = set(re.findall(r'<w:%sReference w:id="(-?\d+)"' % kind, doc))
            if refs - have: p(kind, 'references with no note', sorted(refs - have))
            orphan = {i for i in have - refs if int(i) > 0}
            if orphan: p(kind + 's never referenced', len(orphan))

    num = xml.get('word/numbering.xml', '')
    nids = set(re.findall(r'<w:num w:numId="(\d+)"', num))
    used = set(re.findall(r'<w:numId w:val="(\d+)"', ''.join(xml[n] for n in story) + xml['word/styles.xml'])) - {'0'}
    if used - nids: p('numIds with no definition', sorted(used - nids))
    absd = set(re.findall(r'<w:abstractNum\b[^>]*w:abstractNumId="(\d+)"', num))
    absu = set(re.findall(r'<w:abstractNumId w:val="(\d+)"', num))
    if absu - absd: p('num points at a missing abstractNum', sorted(absu - absd))
    sids = set(re.findall(r'w:styleId="([^"]+)"', xml['word/styles.xml']))
    us = set(re.findall(r'<w:(?:pStyle|rStyle|tblStyle) w:val="([^"]+)"', ''.join(xml[n] for n in story)))
    if us - sids: p('styles used but not defined', sorted(us - sids))
    dp = Counter(re.findall(r'<wp:docPr\b[^>]*\bid="(\d+)"', ''.join(xml[n] for n in story)))
    if any(v > 1 for v in dp.values()): p('duplicate drawing ids (wp:docPr)', sum(1 for v in dp.values() if v > 1))
    if not re.search(r'</w:sectPr>\s*</w:body>', doc): p('body does not end with a sectPr')

    print('==', f.replace('\\', '/').split('/')[-1])
    print('   ' + ('\n   '.join(out) if out else 'clean'))
