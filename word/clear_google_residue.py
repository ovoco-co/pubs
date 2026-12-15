"""Finish removing Google Docs residue from the docx files in a folder, in place:
Google bookmarks nothing references (either attribute order), Google's link blue (1155CC) and the
underline it comes with (links inside w:hyperlink go onto the Hyperlink style), then unique w14:paraIds."""
import zipfile, re, sys, random
from pathlib import Path
GBM = re.compile(r'^(?:_heading=h\.|h\.[0-9a-z]+$|bookmark=id\.|gjdgxs$)')
for f in sorted(Path(sys.argv[1]).glob('*.docx')):
    z = zipfile.ZipFile(f); data = {i.filename: z.read(i.filename) for i in z.infolist()}; infos = z.infolist(); z.close()
    styles = data['word/styles.xml'].decode('utf8')
    has_link = 'w:styleId="Hyperlink"' in styles
    tally = {'bookmarks': 0, 'blue runs': 0, 'paraIds': 0}
    parts = [n for n in data if n.startswith('word/') and n.endswith('.xml')]
    alltext = ''.join(data[n].decode('utf8') for n in parts)
    refd = set(re.findall(r'(?:REF|PAGEREF|NOTEREF)\s+([^\s"\<]+)', alltext)) | set(re.findall(r'w:anchor="([^"]+)"', alltext))
    for n in parts:
        x = data[n].decode('utf8')
        ids = set()
        for m in re.finditer(r'<w:bookmarkStart\b[^>]*>', x):
            nm = re.search(r'w:name="([^"]*)"', m.group(0)).group(1)
            if GBM.match(nm) and nm not in refd: ids.add(re.search(r'w:id="(\d+)"', m.group(0)).group(1))
        if ids:
            x = re.sub(r'<w:bookmark(?:Start|End)\b[^>]*?w:id="(\d+)"[^>]*/>', lambda m: '' if m.group(1) in ids else m.group(0), x)
            tally['bookmarks'] += len(ids)
        # link blue: drop the color and its single underline; inside a hyperlink use the Hyperlink style
        out, pos = [], 0
        for m in re.finditer(r'<w:rPr>((?:(?!</w:rPr>).)*?)</w:rPr>', x, re.S):
            body = m.group(1)
            if 'w:val="1155CC"' not in body or '<w:rPrChange' in body: continue
            nb = re.sub(r'<w:color w:val="1155CC"\s*/>', '', body)
            nb = re.sub(r'<w:u w:val="single"\s*/>', '', nb)
            pre = x[:m.start()]
            in_link = pre.rfind('<w:hyperlink') > pre.rfind('</w:hyperlink>')
            in_run = pre.rfind('<w:r>') > pre.rfind('<w:pPr>') or pre.rfind('<w:r ') > pre.rfind('<w:pPr>')
            if in_link and has_link and in_run and '<w:rStyle' not in nb: nb = '<w:rStyle w:val="Hyperlink"/>' + nb
            out.append(x[pos:m.start()]); out.append('<w:rPr>' + nb + '</w:rPr>' if nb.strip() else ''); pos = m.end()
            tally['blue runs'] += 1
        out.append(x[pos:]); x = ''.join(out)
        data[n] = x.encode('utf8')
    # unique paraIds, comment parts first so they keep theirs
    order = sorted(parts, key=lambda n: 0 if 'comments' in n else 1)
    seen = set(re.findall(rb'w14:paraId="([0-9A-F]{8})"', b''.join(data[n] for n in parts))); used = set()
    for n in order:
        def sub(m):
            v = m.group(1)
            if v in used:
                while True:
                    v = b'%08X' % random.randint(1, 0x7FFFFFFF)
                    if v not in seen: break
                seen.add(v); tally['paraIds'] += 1
            used.add(v); return b'w14:paraId="' + v + b'"'
        data[n] = re.sub(rb'w14:paraId="([0-9A-F]{8})"', sub, data[n])
    tmp = f.with_suffix('.tmp')
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
        for i in infos: o.writestr(i, data[i.filename])
    tmp.replace(f)
    print(f.name, tally, 'Hyperlink style' if has_link else 'NO Hyperlink style')
