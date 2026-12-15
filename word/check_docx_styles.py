"""Style-definition integrity for a docx: broken chains, duplicates, junk and Google styles, fonts that
won't resolve, frames, and numbering that points nowhere. Read-only."""
import zipfile, re, sys, os, winreg
from collections import Counter, defaultdict
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
q = lambda t: '{%s}%s' % (W, t)
HOUSE = {'xxbase', 'xxheader', 'xxtable', 'graphic', 'AppendixHead2', 'AppendixHead3', 'AppendixHead4', 'CaptionFigure2',
         'Frontmatterhead1', 'Frontmatterhead2', 'Frontmatterhead3', 'Frontmatterhead4'}
NIST_FONTS = {'Source Serif Pro', 'Source Sans Pro', 'Source Sans Pro Light', 'Source Sans Pro Semibold',
              'Symbol', 'Wingdings', 'Courier New', 'Cambria Math', 'Times New Roman'}

def installed():
    names = set()
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            k = winreg.OpenKey(hive, r'SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts')
            for i in range(winreg.QueryInfoKey(k)[1]):
                n = winreg.EnumValue(k, i)[0]
                n = re.sub(r'\s*\((TrueType|OpenType|All res)\)$', '', n)
                for part in n.split(' & '):
                    names.add(part.strip())
                    names.add(re.sub(r'\s+(Bold|Italic|Bold Italic|Regular)$', '', part.strip()))
        except OSError: pass
    return names
INSTALLED = installed()

for f in sys.argv[1:]:
    z = zipfile.ZipFile(f); out = []
    def p(*a): out.append(' '.join(str(x) for x in a))
    st = etree.fromstring(z.read('word/styles.xml'))
    num = z.read('word/numbering.xml').decode() if 'word/numbering.xml' in z.namelist() else ''
    nids = set(re.findall(r'<w:num w:numId="(\d+)"', num))
    styles = {}
    for s in st.iter(q('style')):
        sid = s.get(q('styleId')); nm = s.find(q('name')); nm = nm.get(q('val')) if nm is not None else None
        g = lambda t: (s.find(q(t)).get(q('val')) if s.find(q(t)) is not None else None)
        styles.setdefault(sid, []).append(dict(el=s, id=sid, name=nm, type=s.get(q('type')), based=g('basedOn'),
                                               link=g('link'), next=g('next'), custom=s.get(q('customStyle'))))
    used = Counter()
    stories = [n for n in z.namelist() if re.match(r'word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$', n)]
    for n in stories:
        for m in re.findall(r'<w:(?:pStyle|rStyle|tblStyle) w:val="([^"]+)"', z.read(n).decode()): used[m] += 1
    # duplicates
    for sid, lst in styles.items():
        if len(lst) > 1: p('DUPLICATE styleId', sid, len(lst))
    names = Counter(s[0]['name'] for s in styles.values())
    for n, c in names.items():
        if c > 1: p('DUPLICATE style name', repr(n), c)
    S = {k: v[0] for k, v in styles.items()}
    for sid, s in S.items():
        for rel in ('based', 'link', 'next'):
            v = s[rel]
            if v and v not in S: p('DANGLING', rel, sid, '->', v)
        if s['based'] == sid: p('basedOn ITSELF', sid)
        if s['based'] and s['based'] in S and S[s['based']]['type'] != s['type']: p('basedOn a different TYPE', sid, '->', s['based'])
        if s['link'] and s['link'] in S and S[s['link']]['link'] != sid: p('ONE-WAY link', sid, '->', s['link'], '(which links to', S[s['link']]['link'], ')')
        # cycles
        seen, cur = [], sid
        while cur and cur in S and cur not in seen: seen.append(cur); cur = S[cur]['based']
        if cur in seen: p('basedOn CYCLE', ' -> '.join(seen + [cur]))
        el = s['el']
        if el.find('.//' + q('framePr')) is not None: p('TEXT FRAME in style', sid, '(used %d)' % used[sid])
        for npr in el.iter(q('numId')):
            v = npr.get(q('val'))
            if v != '0' and v not in nids: p('style numbering points at missing numId', sid, v)
        for rf in el.iter(q('rFonts')):
            for k, v in rf.attrib.items():
                if 'heme' in k: continue
                if v and v not in NIST_FONTS:
                    tag = 'NOT INSTALLED' if v not in INSTALLED else 'non-NIST'
                    p('font', tag, repr(v), 'in style', sid, '(used %d)' % used[sid]) if used[sid] or tag == 'NOT INSTALLED' else None
                    break
        sp = el.find('.//' + q('spacing'))
        if sp is not None and sp.get(q('line')) in ('276', '257', '259') and sp.get(q('lineRule')) in (None, 'auto'):
            p('Google/Word line spacing', sp.get(q('line')), 'in style', sid, '(used %d)' % used[sid])
        nmv = s['name'] or ''
        if sid not in HOUSE and re.search(r'Char\d+$|\d+$', sid) and re.sub(r'\d+$', '', sid) in S and not re.match(r'(Heading|TOC|List\w*|Index|Bibliography)\d$', sid):
            p('NUMBERED COPY of', re.sub(r'\d+$', '', sid), ':', sid, '(used %d)' % used[sid])
        if sid not in HOUSE and (not re.search(r'[aeiou]', sid.lower()) or re.fullmatch(r'[a-z]{5,8}', sid)):
            p('JUNK-LOOKING id', sid, repr(nmv), '(used %d)' % used[sid])
        if re.search(r'_x00|_x0020_', nmv + sid): p('escaped name', sid, repr(nmv))
        if re.search(r'(?i)google|docs-|kix|normal \(web\)|^title$|^subtitle$', nmv) and used[sid]:
            p('Google/web style in use', sid, repr(nmv), used[sid])
    for u in used:
        if u not in S: p('USED but NOT DEFINED', u, used[u])
    dd = st.find(q('docDefaults'))
    rf = dd.find('.//' + q('rFonts')) if dd is not None else None
    if rf is not None:
        fonts = {v for k, v in rf.attrib.items() if not k.endswith('Theme')}
        if fonts - NIST_FONTS: p('docDefaults font', fonts)
    print('==', os.path.basename(f), '|', len(S), 'styles,', sum(1 for s in S if used[s]), 'used')
    for r in sorted(set(out)): print('  ', r)
