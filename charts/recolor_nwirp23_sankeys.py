"""Sankey recolor for NWIRP 2-3 GFX 1264, 1266-1270 (Maria's action items, Dec 28, 2026).
i: "Still in Survival / Crisis Mode" Claret Soft B8335A -> darkest Claret tint (base Claret) 990B38
j: same box -> Fire Engine Red CE2029 (outside the palette, the authors' option 2)
both: "Partially Recovered" Golden F0B840 -> Maize F0E442 (palette). Nothing else changes."""
import zipfile, re, sys
SRC = 'C:/Users/Artist/NIST/NIST HM Fedwriters - GFX-OUT/'
OUT = 'C:/Users/Artist/Documents/HM-261228/NWIRP_2-3_Graphics/ppt/'
VERS = {'i': '990B38', 'j': 'CE2029'}
for g in ['1264', '1266', '1267', '1268', '1269', '1270']:
    src = f'{SRC}{g}h-NWIRP.pptx'
    for v, red in VERS.items():
        zin = zipfile.ZipFile(src)
        dst = f'{OUT}{g}{v}-NWIRP.pptx'
        counts = {'red': 0, 'maize': 0, 'stamp': 0}
        with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
            for it in zin.infolist():
                data = zin.read(it.filename)
                if it.filename.startswith('ppt/media/') and it.filename.endswith('.svg'):
                    s = data.decode('utf-8')
                    counts['red'] += len(re.findall('#B8335A', s, re.I)); counts['maize'] += len(re.findall('#F0B840', s, re.I))
                    s = re.sub('#B8335A', '#' + red, s, flags=re.I); s = re.sub('#F0B840', '#F0E442', s, flags=re.I)
                    data = s.encode('utf-8')
                elif it.filename.startswith('ppt/slides/slide') and it.filename.endswith('.xml'):
                    s = data.decode('utf-8')
                    assert not re.search('B8335A|F0B840', s, re.I), f'{g}: native shape uses a target color'
                    counts['stamp'] += s.count(f'{g}h-NWIRP')
                    s = s.replace(f'{g}h-NWIRP', f'{g}{v}-NWIRP'); data = s.encode('utf-8')
                zout.writestr(it, data)
        print(f'{g}{v}: red {counts["red"]}, maize {counts["maize"]}, stamp {counts["stamp"]}')
