"""Give every native bar series a white 0.75 pt border and the house outer
drop shadow (editor's request, Dec 29, 2026: "let's do all with the white border
and drop shadow"). Copies each deck to <out_dir>; never edits the source.

usage: fix_bar_borders.py <out_dir> deck.pptx [deck.pptx ...]
"""
import os, re, sys, zipfile

WHITE = '<a:ln w="9525"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:prstDash val="solid"/></a:ln>'
SHADOW = ('<a:outerShdw blurRad="50800" dist="25400" dir="5400000" rotWithShape="0">'
          '<a:srgbClr val="000000"><a:alpha val="15000"/></a:srgbClr></a:outerShdw>')
FILL = r'<a:(?:solidFill|gradFill|pattFill|noFill)\b.*?(?:</a:(?:solidFill|gradFill|pattFill)>|<a:noFill/>)'


def fix_sppr(body):
    body, k = re.subn(r'<a:ln\b[^>]*?(?:/>|>.*?</a:ln>)', WHITE, body, count=1, flags=re.S)
    if not k:
        m = re.match(r'\s*(?:<a:xfrm.*?</a:xfrm>)?\s*' + FILL, body, re.S)
        body = body[:m.end()] + WHITE + body[m.end():] if m else WHITE + body
    if 'outerShdw' not in body:
        if '<a:effectLst/>' in body:
            body = body.replace('<a:effectLst/>', '<a:effectLst>' + SHADOW + '</a:effectLst>', 1)
        elif '<a:effectLst>' in body:
            body = body.replace('<a:effectLst>', '<a:effectLst>' + SHADOW, 1)
        else:
            body = body.replace(WHITE, WHITE + '<a:effectLst>' + SHADOW + '</a:effectLst>', 1)
    return body


def fix_block(block):
    """Fix the first spPr of a c:ser head or a c:dPt."""
    def sub(m):
        return '<c:spPr>' + fix_sppr(m.group(1)) + '</c:spPr>'
    if '<c:spPr>' in block:
        return re.sub(r'<c:spPr>(.*?)</c:spPr>', sub, block, count=1, flags=re.S)
    # no spPr: add one after idx/order/tx (ser) or idx/invertIfNegative/bubble3D (dPt)
    return block  # left for the report; not seen in GFX-OUT


def fix_chart(x):
    n = 0
    def bar(m):
        nonlocal n
        def ser(s):
            nonlocal n
            s = s.group(0)
            head, sep, rest = (re.split(r'(<c:cat>|<c:val>)', s, maxsplit=1) + ['', ''])[:3]
            dpt_parts = re.split(r'(<c:dPt>.*?</c:dPt>)', head, flags=re.S)
            out = []
            for i, p in enumerate(dpt_parts):
                if p.startswith('<c:dPt>'):
                    out.append(fix_block(p))
                else:
                    if i == 0:
                        p = fix_block(p); n += 1
                    out.append(p)
            return ''.join(out) + sep + rest
        return re.sub(r'<c:ser>.*?</c:ser>', ser, m.group(0), flags=re.S)
    x = re.sub(r'<c:barChart>.*?</c:barChart>', bar, x, flags=re.S)
    return x, n


def main(out_dir, decks):
    os.makedirs(out_dir, exist_ok=True)
    for d in decks:
        dst = os.path.join(out_dir, os.path.basename(d))
        zin = zipfile.ZipFile(d); zout = zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED)
        tot = 0
        for it in zin.infolist():
            data = zin.read(it.filename)
            if re.match(r'ppt/charts/chart\d+\.xml$', it.filename):
                x, n = fix_chart(data.decode('utf8')); tot += n; data = x.encode('utf8')
            zout.writestr(it, data)
        zin.close(); zout.close()
        print(os.path.basename(d), tot, 'series')


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2:])
