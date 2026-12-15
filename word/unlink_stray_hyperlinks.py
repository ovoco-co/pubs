"""Unwrap stray, broken and Google hyperlinks in the docx files of a folder, in place, keeping their text:
- a link whose visible text is only whitespace (Google's doubled link in each reference entry);
- a link to about:blank, or a target that is missing from the rels;
- a link to a google.* address;
- a doi.org link on words that are not a DOI, in a paragraph that never shows that DOI (a runaway link
  carried into the next reference entry).
Hyperlink relationships nothing uses any more are dropped from the rels."""
import zipfile, re, sys, html
from pathlib import Path
from collections import Counter

STORY = re.compile(r'word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$')

def text(x): return html.unescape(''.join(re.findall(r'<w:(?:t|delText)\b[^>]*>([^<]*)</w:(?:t|delText)>', x)))

for f in sorted(Path(sys.argv[1]).glob('*.docx')):
    z = zipfile.ZipFile(f); infos = z.infolist(); data = {i.filename: z.read(i.filename) for i in infos}; z.close()
    tally = Counter()
    for n in [n for n in data if STORY.match(n)]:
        x = data[n].decode('utf8')
        rp = 'word/_rels/' + n.split('/')[-1] + '.rels'
        rels = {}
        if rp in data:
            for r in re.findall(r'<Relationship\b[^>]*/>', data[rp].decode('utf8')):
                rels[re.search(r'Id="([^"]+)"', r).group(1)] = html.unescape(re.search(r'Target="([^"]*)"', r).group(1))
        def para(i):
            a = x.rfind('<w:p ', 0, i); a2 = x.rfind('<w:p>', 0, i)
            return x[max(a, a2):x.find('</w:p>', i)]
        def fix(m):
            attrs, body = m.group(1), m.group(2)
            rid = re.search(r'r:id="([^"]+)"', attrs)
            tgt = rels.get(rid.group(1), None) if rid else None
            t = text(body)
            why = None
            if rid and not t.strip(): why = 'space-only link'
            elif rid and tgt is None: why = 'link to a missing relationship'
            elif tgt and tgt.strip().lower().startswith('about:'): why = 'about:blank link'
            elif tgt and re.search(r'//([a-z0-9-]+\.)*google\.', tgt, re.I): why = 'Google link'
            elif tgt and 'doi.org/' in tgt and '10.' not in t:
                doi = tgt.split('doi.org/')[-1]
                if doi not in html.unescape(text(para(m.start()))): why = 'runaway DOI link'
            if not why: return m.group(0)
            tally[why] += 1
            return body
        x = re.sub(r'<w:hyperlink\b([^>]*)>((?:(?!<w:hyperlink\b).)*?)</w:hyperlink>', fix, x, flags=re.S)
        data[n] = x.encode('utf8')
        if rp in data:
            used = set(re.findall(r'r:(?:id|embed|link|pict)="([^"]+)"', x))
            rx = data[rp].decode('utf8')
            def keep(r):
                r0 = r.group(0)
                if r0.find('/relationships/hyperlink"') < 0: return r0
                if re.search(r'Id="([^"]+)"', r0).group(1) in used: return r0
                tally['unused hyperlink relationships dropped'] += 1
                return ''
            data[rp] = re.sub(r'<Relationship\b[^>]*/>', keep, rx).encode('utf8')
    if not tally:
        print(f.name, 'nothing to unlink'); continue
    tmp = f.with_suffix('.tmp')
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
        for i in infos: o.writestr(i, data[i.filename])
    tmp.replace(f)
    print(f.name, dict(tally))
