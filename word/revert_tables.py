"""Put every content table back exactly as it was before formatting: each body-level w:tbl in the
formatted file is replaced by the original's, in document order. Page-anchored banner tables (the
chapter-opening banner) are left as they are and are not counted. Styles the original tables use that the
formatted file no longer defines are copied back from the original styles.xml.
Usage: revert_tables.py <original.docx> <formatted.docx> <out.docx>"""
import zipfile, re, sys, copy
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
q = lambda t: '{%s}%s' % (W, t)
orig, fmt, out = sys.argv[1:4]

def is_banner(t):
    pp = t.find(q('tblPr') + '/' + q('tblpPr'))
    return pp is not None and pp.get(q('vertAnchor')) == 'page'

def body_tables(root):
    return [t for t in root.find(q('body')) if t.tag == q('tbl') and not is_banner(t)]

zo, zf = zipfile.ZipFile(orig), zipfile.ZipFile(fmt)
ro, rf = etree.fromstring(zo.read('word/document.xml')), etree.fromstring(zf.read('word/document.xml'))
to, tf = body_tables(ro), body_tables(rf)
assert len(to) == len(tf), 'table counts differ: %d original, %d formatted' % (len(to), len(tf))
# --- id translation: the formatting pipeline renumbered comment, bookmark and revision ids ---------
def comment_order(root):
    seen, out = set(), []
    for el in root.iter(q('commentRangeStart'), q('commentReference')):
        i = el.get(q('id'))
        if i not in seen: seen.add(i); out.append(i)
    return out
def comment_text(z):
    if 'word/comments.xml' not in z.namelist(): return {}
    c = etree.fromstring(z.read('word/comments.xml'))
    return {e.get(q('id')): ''.join(x.text or '' for x in e.iter(q('t'))) for e in c.iter(q('comment'))}
co, cf = comment_order(ro), comment_order(rf)
cto, ctf = comment_text(zo), comment_text(zf)
assert len(co) == len(cf), 'comment counts differ'
cmap = {}
for a, b in zip(co, cf):
    assert cto.get(a) == ctf.get(b), 'comment %s/%s text differs' % (a, b)
    cmap[a] = b
bm_name_o = {b.get(q('id')): b.get(q('name')) for b in ro.iter(q('bookmarkStart'))}
bm_id_f = {b.get(q('name')): b.get(q('id')) for b in rf.iter(q('bookmarkStart'))}
ids_f = [int(e.get(q('id'))) for e in rf.iter() if e.get(q('id')) and e.get(q('id')).lstrip('-').isdigit()]
fresh = iter(range(max(ids_f + [0]) + 1000, 10**9))
REV = {q(t) for t in ('ins', 'del', 'moveFrom', 'moveTo', 'rPrChange', 'pPrChange', 'tblPrChange', 'tblPrExChange',
                      'tblGridChange', 'trPrChange', 'tcPrChange', 'sectPrChange', 'numberingChange',
                      'customXmlInsRangeStart', 'customXmlInsRangeEnd', 'customXmlDelRangeStart', 'customXmlDelRangeEnd')}

def translate(tbl):
    # bookmarks: same name -> the formatted file's id; a name the formatted file dropped keeps its
    # pairing only if both ends are in this table, otherwise the stray end goes
    local = {}
    starts = {b.get(q('id')) for b in tbl.iter(q('bookmarkStart'))}
    ends = {b.get(q('id')) for b in tbl.iter(q('bookmarkEnd'))}
    for b in list(tbl.iter(q('bookmarkStart'), q('bookmarkEnd'))):
        i = b.get(q('id')); name = bm_name_o.get(i)
        if name in bm_id_f: b.set(q('id'), bm_id_f[name]); continue
        if i in starts and i in ends:
            local.setdefault(i, str(next(fresh))); b.set(q('id'), local[i])
        else:
            b.getparent().remove(b)
    for el in tbl.iter(q('commentRangeStart'), q('commentRangeEnd'), q('commentReference')):
        el.set(q('id'), cmap[el.get(q('id'))])
    for el in tbl.iter():
        if el.tag in REV and el.get(q('id')) is not None: el.set(q('id'), str(next(fresh)))

for a, b in zip(to, tf):
    ta = ''.join(x.text or '' for x in a.iter(q('t'), q('delText')))
    tb = ''.join(x.text or '' for x in b.iter(q('t'), q('delText')))
    norm = lambda s: re.sub(r'[‘’“”\'"\s]', '', s)
    if norm(ta) != norm(tb):
        print('  note: table text differs beyond quotes/spacing:', repr(ta[:50]), '|', repr(tb[:50]))
    new = copy.deepcopy(a); translate(new)
    b.getparent().replace(b, new)

# bookmarks the formatted file had inside a replaced table but that pointed out of it lose an end:
# drop whichever end is now alone
s_ids = {b.get(q('id')) for b in rf.iter(q('bookmarkStart'))}; e_ids = {b.get(q('id')) for b in rf.iter(q('bookmarkEnd'))}
for b in list(rf.iter(q('bookmarkStart'), q('bookmarkEnd'))):
    i = b.get(q('id'))
    if (b.tag == q('bookmarkStart') and i not in e_ids) or (b.tag == q('bookmarkEnd') and i not in s_ids):
        print('  dropped a lone bookmark end:', bm_name_o.get(i) or i)
        b.getparent().remove(b)

# styles the restored tables use that are no longer defined
so = etree.fromstring(zo.read('word/styles.xml')); sf = etree.fromstring(zf.read('word/styles.xml'))
have = {s.get(q('styleId')) for s in sf.iter(q('style'))}
orig_styles = {s.get(q('styleId')): s for s in so.iter(q('style'))}
need = set()
for t in to:
    for el in t.iter(q('pStyle'), q('rStyle'), q('tblStyle')): need.add(el.get(q('val')))
added = []
todo = [n for n in need if n not in have]
while todo:
    n = todo.pop()
    if n in have or n not in orig_styles: continue
    s = copy.deepcopy(orig_styles[n]); sf.append(s); have.add(n); added.append(n)
    for rel in ('basedOn', 'link', 'next'):
        r = s.find(q(rel))
        if r is not None and r.get(q('val')) not in have: todo.append(r.get(q('val')))
missing = sorted(n for n in need if n not in have)

# numbering the restored cells use must still exist
nums = set()
if 'word/numbering.xml' in zf.namelist():
    nums = {n.get(q('numId')) for n in etree.fromstring(zf.read('word/numbering.xml')).iter(q('num'))}
used_nums = {e.get(q('val')) for t in to for e in t.iter(q('numId'))} - {'0'}

data = {i.filename: zf.read(i.filename) for i in zf.infolist()}
data['word/document.xml'] = etree.tostring(rf, xml_declaration=True, encoding='UTF-8', standalone=True)
data['word/styles.xml'] = etree.tostring(sf, xml_declaration=True, encoding='UTF-8', standalone=True)
with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as o:
    for i in zf.infolist(): o.writestr(i, data[i.filename])
print('  tables restored: %d | styles copied back: %s | styles still missing: %s | numIds not defined: %s'
      % (len(to), added or 'none', missing or 'none', sorted(used_nums - nums) or 'none'))
