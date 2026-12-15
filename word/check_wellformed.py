"""Exit 1 and name the part if any XML part of any docx in a folder is not well-formed."""
import zipfile, sys, os
from pathlib import Path
from lxml import etree
bad = []
for f in sorted(Path(sys.argv[1]).glob('*.docx')):
    z = zipfile.ZipFile(f)
    for n in z.namelist():
        if n.endswith(('.xml', '.rels')):
            try: etree.fromstring(z.read(n))
            except Exception as e: bad.append('%s %s: %s' % (f.name[:40], n, str(e)[:120]))
print('\n'.join(bad) if bad else 'well-formed')
sys.exit(1 if bad else 0)
