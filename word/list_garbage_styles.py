"""Styles in each file that are in neither the NIST template nor the certified NWIRP 2-1 chapters.
Usage: garbage.py <reference docx ...> -- <files ...>. Read-only."""
import zipfile, re, sys, os
from collections import Counter

args = sys.argv[1:]; cut = args.index('--'); refs, files = args[:cut], args[cut + 1:]

def styles(f):
    s = zipfile.ZipFile(f).read('word/styles.xml').decode('utf8')
    out = {}
    for m in re.finditer(r'<w:style\b([^>]*)>(.*?)</w:style>', s, re.S):
        a, b = m.group(1), m.group(2)
        sid = re.search(r'w:styleId="([^"]+)"', a).group(1)
        g = lambda t: (re.search(r'<w:%s w:val="([^"]*)"' % t, b) or [None, None])[1]
        out[sid] = dict(type=re.search(r'w:type="(\w+)"', a).group(1), name=g('name'), based=g('basedOn'), link=g('link'),
                        next=g('next'), custom='w:customStyle="1"' in a, hidden='<w:semiHidden' in b or '<w:hidden' in b)
    return out

known = set(); known_names = set()
for r in refs:
    st = styles(r); known |= set(st); known_names |= {v['name'] for v in st.values()}

for f in files:
    z = zipfile.ZipFile(f); st = styles(f)
    body = ''.join(z.read(n).decode('utf8', 'replace') for n in z.namelist()
                   if re.match(r'word/(document|header\d*|footer\d*|footnotes|endnotes|comments|numbering)\.xml$', n))
    used = Counter(re.findall(r'<w:(?:pStyle|rStyle|tblStyle|numStyleLink|styleLink) w:val="([^"]+)"', body))
    byothers = Counter()
    for sid, v in st.items():
        for k in ('based', 'link', 'next'):
            if v[k] and v[k] != sid: byothers[v[k]] += 1
    rows = []
    for sid, v in sorted(st.items()):
        if sid in known or v['name'] in known_names: continue
        rows.append((used[sid], sid, v))
    print('==', os.path.basename(f), '|', len(st), 'styles,', len(rows), 'not in the template or the certified chapters')
    for u, sid, v in sorted(rows, key=lambda r: (-r[0], r[1])):
        print('   used %-4d %-10s %-34s %-36s based=%s link=%s %s' % (u, v['type'], sid, repr(v['name'])[:36], v['based'], v['link'],
              'referenced by %d style(s)' % byothers[sid] if byothers[sid] else ''))
