"""Accept tracked FORMATTING revisions only (rPrChange, pPrChange, table/row/cell/grid/section property
changes): each *Change element holds the old properties, so removing it keeps the current formatting.
Tracked insertions and deletions of text are not touched. In place on the docx files of a folder."""
import zipfile, re, sys
from pathlib import Path

KINDS = 'rPrChange|pPrChange|tblPrChange|tblPrExChange|tblGridChange|trPrChange|tcPrChange|sectPrChange|numberingChange'
PAT = re.compile(r'<w:(%s)\b[^>]*?(?:/>|>.*?</w:\1>)' % KINDS, re.S)

for f in sorted(Path(sys.argv[1]).glob('*.docx')):
    z = zipfile.ZipFile(f); infos = z.infolist(); data = {i.filename: z.read(i.filename) for i in infos}; z.close()
    n = 0
    for name in [k for k in data if re.match(r'word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$', k)]:
        x = data[name].decode('utf8')
        # text revisions outside the *Change elements must survive untouched (an old rPr inside an
        # rPrChange can itself carry an ins/del mark, and that goes with it)
        outside = lambda s: len(re.findall(r'<w:(?:ins|del) ', PAT.sub('', s)))
        before = outside(x)
        x, k = PAT.subn('', x)
        assert len(re.findall(r'<w:(?:ins|del) ', x)) == before, 'text revisions changed in ' + name
        x = re.sub(r'<w:rPr></w:rPr>|<w:rPr/>', '', x)
        if k: data[name] = x.encode('utf8'); n += k
    if not n: print(f.name, 'no formatting revisions'); continue
    tmp = f.with_suffix('.tmp')
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
        for i in infos: o.writestr(i, data[i.filename])
    tmp.replace(f)
    print(f.name, 'formatting revisions accepted:', n)
