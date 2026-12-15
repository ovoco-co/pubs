"""Delete garbage styles: styles in neither the NIST template nor the certified chapters, that no part
uses, and that no kept style refers to. Keeps Word's Emphasis. In place on the docx files of a folder.
Usage: garbagefix.py <folder> <reference docx ...>"""
import zipfile, re, sys
from pathlib import Path

KEEP = {'Emphasis'}
folder, refs = Path(sys.argv[1]), sys.argv[2:]

def blocks(s):
    return {re.search(r'w:styleId="([^"]+)"', m.group(1)).group(1): m for m in re.finditer(r'<w:style\b([^>]*)>(.*?)</w:style>', s, re.S)}

known, known_names = set(), set()
for r in refs:
    s = zipfile.ZipFile(r).read('word/styles.xml').decode('utf8')
    known |= set(blocks(s)); known_names |= set(re.findall(r'<w:name w:val="([^"]+)"', s))

for f in sorted(folder.glob('*.docx')):
    z = zipfile.ZipFile(f); infos = z.infolist(); data = {i.filename: z.read(i.filename) for i in infos}; z.close()
    s = data['word/styles.xml'].decode('utf8')
    parts = ''.join(v.decode('utf8', 'replace') for n, v in data.items() if n.endswith('.xml') and n != 'word/styles.xml')
    used = set(re.findall(r'w:val="([^"]+)"', ''.join(re.findall(r'<w:(?:pStyle|rStyle|tblStyle|numStyleLink|styleLink) w:val="[^"]+"', parts))))
    b = blocks(s)
    cand = {sid for sid, m in b.items()
            if sid not in known and (re.search(r'<w:name w:val="([^"]+)"', m.group(2)) or [None, ''])[1] not in known_names
            and sid not in used and sid not in KEEP}
    # drop any candidate that a style we keep still points at, until stable
    while True:
        refd = set()
        for sid, m in b.items():
            if sid in cand: continue
            refd |= set(re.findall(r'<w:(?:basedOn|link|next) w:val="([^"]+)"', m.group(2)))
        keep_now = cand & refd
        if not keep_now: break
        cand -= keep_now
    if not cand: print(f.name, 'nothing'); continue
    for sid in sorted(cand, key=lambda k: -b[k].start()):
        pass
    for m in sorted((b[k] for k in cand), key=lambda m: -m.start()):
        s = s[:m.start()] + s[m.end():]
    data['word/styles.xml'] = s.encode('utf8')
    tmp = f.with_suffix('.tmp')
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
        for i in infos: o.writestr(i, data[i.filename])
    tmp.replace(f)
    print(f.name, '| deleted %d:' % len(cand), ', '.join(sorted(cand)))
