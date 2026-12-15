"""Add Word comments to a .docx from a JSON list, and optionally delete paragraphs as tracked changes.

Usage: python add_comments.py <file.docx> <jobs.json> --author "Name" [--initials JW] [--write]

jobs.json: {"comments": [{"match": text, "nth": 1, "comment": text}],
            "delete": {"from": text, "to": text}}
A comment is anchored on the whole paragraph whose visible text contains "match" (the nth such
paragraph; it must exist). "delete" marks every run from the paragraph containing "from" through the
paragraph containing "to" as a tracked deletion; their paragraph marks are deleted too, except one that
carries a section break. Comments go into comments.xml and, when the file has them, commentsExtended,
commentsIds and commentsExtensible, so modern Word threads them. Dry run unless --write.
"""
import argparse, copy, random, re, sys, zipfile, os
from datetime import datetime, timezone
from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
W15 = 'http://schemas.microsoft.com/office/word/2012/wordml'
W16CID = 'http://schemas.microsoft.com/office/word/2016/wordml/cid'
W16CEX = 'http://schemas.microsoft.com/office/word/2018/wordml/cex'
q = lambda ns, t: '{%s}%s' % (ns, t)
w = lambda t: q(W, t)


def text(p):
    return ''.join(t.text or '' for t in p.iter(w('t')) if not any(a.tag == w('del') for a in t.iterancestors()))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('docx'); ap.add_argument('jobs')
    ap.add_argument('--author', required=True); ap.add_argument('--initials', default='')
    ap.add_argument('--write', action='store_true')
    a = ap.parse_args()
    import json
    jobs = json.load(open(a.jobs, encoding='utf-8'))
    z = zipfile.ZipFile(a.docx); names = z.namelist(); data = {i.filename: z.read(i.filename) for i in z.infolist()}; infos = z.infolist(); z.close()
    doc = etree.fromstring(data['word/document.xml'])
    body = doc.find(w('body'))
    paras = [p for p in body.iter(w('p'))]
    used_ids = [int(e.get(w('id'))) for part in ('word/document.xml', 'word/comments.xml') if part in data
                for e in etree.fromstring(data[part]).iter() if (e.get(w('id')) or '').isdigit()]
    nid = max(used_ids + [0]) + 7000
    now = datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
    allpara = set(re.findall(rb'w14:paraId="([0-9A-F]{8})"', b''.join(v for k, v in data.items() if k.endswith('.xml'))))
    def para_id():
        while True:
            v = '%08X' % random.randint(1, 0x7FFFFFFF)
            if v.encode() not in allpara: allpara.add(v.encode()); return v
    report = []

    # tracked deletion of a block
    blk = jobs.get('delete')
    if blk:
        i0 = next(i for i, p in enumerate(paras) if blk['from'] in text(p))
        i1 = next(i for i, p in enumerate(paras) if i >= i0 and blk['to'] in text(p))
        for p in paras[i0:i1 + 1]:
            for r in list(p.findall(w('r'))):
                if r.find(w('t')) is None and r.find(w('tab')) is None: continue
                for t in r.findall(w('t')): t.tag = w('delText')
                d = etree.Element(w('del'), {w('id'): str(nid), w('author'): a.author, w('date'): now}); nid += 1
                r.addprevious(d); d.append(r)
            ppr = p.find(w('pPr'))
            if ppr is None: ppr = etree.SubElement(p, w('pPr')); p.insert(0, ppr)
            if ppr.find(w('sectPr')) is not None: continue
            rpr = ppr.find(w('rPr'))
            if rpr is None:
                rpr = etree.Element(w('rPr'))
                # rPr goes after the other pPr children except sectPr/pPrChange
                ppr.append(rpr)
            if rpr.find(w('del')) is None and rpr.find(w('ins')) is None:
                rpr.insert(0, etree.Element(w('del'), {w('id'): str(nid), w('author'): a.author, w('date'): now})); nid += 1
        report.append('deleted %d paragraphs as tracked changes: %r .. %r' % (i1 - i0 + 1, text(paras[i0])[:40], text(paras[i1])[:40]))

    # comments
    cpart = 'word/comments.xml'
    croot = etree.fromstring(data[cpart]) if cpart in data else etree.Element(w('comments'), nsmap={'w': W, 'w14': W14})
    ext = etree.fromstring(data['word/commentsExtended.xml']) if 'word/commentsExtended.xml' in data else None
    cids = etree.fromstring(data['word/commentsIds.xml']) if 'word/commentsIds.xml' in data else None
    cex = etree.fromstring(data['word/commentsExtensible.xml']) if 'word/commentsExtensible.xml' in data else None
    for job in jobs.get('comments', []):
        hits = [p for p in paras if job['match'] in text(p)]
        n = job.get('nth', 1)
        if len(hits) < n:
            report.append('NOT FOUND: %r' % job['match']); continue
        p = hits[n - 1]
        cid = str(nid); nid += 1
        first = next((c for c in p if c.tag != w('pPr')), None)
        start = etree.Element(w('commentRangeStart'), {w('id'): cid})
        if first is not None: first.addprevious(start)
        else: p.append(start)
        p.append(etree.Element(w('commentRangeEnd'), {w('id'): cid}))
        ref = etree.SubElement(p, w('r'))
        rpr = etree.SubElement(ref, w('rPr')); etree.SubElement(rpr, w('rStyle'), {w('val'): 'CommentReference'})
        etree.SubElement(ref, w('commentReference'), {w('id'): cid})
        c = etree.SubElement(croot, w('comment'), {w('id'): cid, w('author'): a.author, w('date'): now, w('initials'): a.initials})
        pid = para_id()
        cp = etree.SubElement(c, w('p'), {q(W14, 'paraId'): pid, q(W14, 'textId'): '77777777'})
        ppr = etree.SubElement(cp, w('pPr')); etree.SubElement(ppr, w('pStyle'), {w('val'): 'CommentText'})
        r0 = etree.SubElement(cp, w('r')); r0p = etree.SubElement(r0, w('rPr')); etree.SubElement(r0p, w('rStyle'), {w('val'): 'CommentReference'})
        etree.SubElement(r0, w('annotationRef'))
        r1 = etree.SubElement(cp, w('r')); t = etree.SubElement(r1, w('t')); t.text = job['comment']
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        if ext is not None: etree.SubElement(ext, q(W15, 'commentEx'), {q(W15, 'paraId'): pid, q(W15, 'done'): '0'})
        if cids is not None:
            durable = '%08X' % random.randint(1, 0x7FFFFFFF)
            etree.SubElement(cids, q(W16CID, 'commentId'), {q(W16CID, 'paraId'): pid, q(W16CID, 'durableId'): durable})
            if cex is not None:
                etree.SubElement(cex, q(W16CEX, 'commentExtensible'), {q(W16CEX, 'durableId'): durable, q(W16CEX, 'dateUtc'): now})
        report.append('comment on %r: %s' % (text(p)[:50], job['comment'][:70]))

    for line in report: print(' ', line)
    if not a.write: print('  (dry run)'); return
    ser = lambda r: etree.tostring(r, xml_declaration=True, encoding='UTF-8', standalone=True)
    data['word/document.xml'] = ser(doc); data[cpart] = ser(croot)
    if ext is not None: data['word/commentsExtended.xml'] = ser(ext)
    if cids is not None: data['word/commentsIds.xml'] = ser(cids)
    if cex is not None: data['word/commentsExtensible.xml'] = ser(cex)
    if cpart not in names: sys.exit('this file has no comments part; not supported')
    tmp = a.docx + '.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as o:
        for i in infos: o.writestr(i, data[i.filename])
    os.replace(tmp, a.docx)
    print('  saved')


if __name__ == '__main__':
    main()
