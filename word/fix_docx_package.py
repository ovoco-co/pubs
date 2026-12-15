"""Two package faults, in place on the docx files in a folder:
- [trash]/*.dat parts: Word's discarded binary scraps, with no content type and nothing pointing at them;
- "Source Sans Pro SemiBold", which does not resolve (the font is "Source Sans Pro Semibold") and falls
  back silently. A duplicate fontTable entry left by the rename is dropped, keeping one with embeds."""
import zipfile, re, sys
from pathlib import Path

BAD, GOOD = 'Source Sans Pro SemiBold', 'Source Sans Pro Semibold'
for f in sorted(Path(sys.argv[1]).glob('*.docx')):
    z = zipfile.ZipFile(f); infos = [i for i in z.infolist()]; data = {i.filename: z.read(i.filename) for i in infos}; z.close()
    trash = [n for n in data if n.startswith('[trash]/')]
    refs = b''.join(v for n, v in data.items() if n.endswith('.rels') or n == '[Content_Types].xml')
    trash = [n for n in trash if n.encode() not in refs and n.split('/')[-1].encode() not in refs]
    renamed = 0
    for n in list(data):
        if n.endswith('.xml') and BAD.encode() in data[n]:
            renamed += data[n].count(BAD.encode())
            data[n] = data[n].replace(BAD.encode(), GOOD.encode())
    ft = data['word/fontTable.xml'].decode('utf8')
    fonts = list(re.finditer(r'<w:font w:name="%s">.*?</w:font>' % re.escape(GOOD), ft, re.S))
    if len(fonts) > 1:
        keep = max(fonts, key=lambda m: m.group(0).count('<w:embed'))
        for m in sorted(fonts, key=lambda m: -m.start()):
            if m is not keep: ft = ft[:m.start()] + ft[m.end():]
        data['word/fontTable.xml'] = ft.encode('utf8')
    if not trash and not renamed:
        print(f.name, 'nothing to fix'); continue
    tmp = f.with_suffix('.tmp')
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
        for i in infos:
            if i.filename not in trash: o.writestr(i, data[i.filename])
    tmp.replace(f)
    print(f.name, '| trash parts removed:', len(trash), '| SemiBold renamed:', renamed, '| font entries merged:', max(len(fonts) - 1, 0))
