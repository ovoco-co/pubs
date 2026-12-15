"""Before the style import, in place on the docx files of a folder: delete junk styles that nothing
references (numbered copies, paste artifacts), and take the text frame out of TableBullet."""
import zipfile, re, sys
from pathlib import Path

JUNK = ['vkekvd', 'SubtitleChar1', 'xmsolistparagraph', 'BlockText1', 'FollowedHyperlink1', 'NoList1', 'NormalWeb1']

for f in sorted(Path(sys.argv[1]).glob('*.docx')):
    z = zipfile.ZipFile(f); infos = z.infolist(); data = {i.filename: z.read(i.filename) for i in infos}; z.close()
    s = data['word/styles.xml'].decode('utf8')
    others = ''.join(v.decode('utf8', 'replace') for n, v in data.items() if n.endswith('.xml') and n != 'word/styles.xml')
    gone = []
    for sid in JUNK:
        m = re.search(r'<w:style\b[^>]*w:styleId="%s"[^>]*>.*?</w:style>' % re.escape(sid), s, re.S)
        if not m: continue
        rest = s[:m.start()] + s[m.end():]
        if re.search(r'w:val="%s"' % re.escape(sid), rest + others): print('  kept, still referenced:', sid); continue
        s = rest; gone.append(sid)
    frames = 0
    def unframe(m):
        global frames
        b, k = re.subn(r'<w:framePr\b[^>]*/>', '', m.group(0)); frames += k
        return b
    frames = 0
    s = re.sub(r'<w:style\b[^>]*w:styleId="TableBullet"[^>]*>.*?</w:style>', unframe, s, flags=re.S)
    if not gone and not frames: print(f.name, 'nothing'); continue
    data['word/styles.xml'] = s.encode('utf8')
    tmp = f.with_suffix('.tmp')
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
        for i in infos: o.writestr(i, data[i.filename])
    tmp.replace(f)
    print(f.name, '| deleted:', ', '.join(gone), '| TableBullet frame removed:', frames)
