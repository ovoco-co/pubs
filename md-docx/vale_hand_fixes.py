"""Second Vale pass: the unambiguous fixes vale_fix.fix() leaves for a person, applied by xml_vale_fix as
tracked changes. Reference-list paragraphs stay skipped (plan_edits ignores REF_LINE paragraphs).
Usage: vale_hand_fixes.py <folder> --log <log.md> --author "Name" [--write]"""
import re, sys
sys.path.insert(0, r'C:\Users\artist\projects\pubs\md-docx')
import word_vale_fix, xml_vale_fix

_orig = word_vale_fix.fix

def hand(rule, m, before, after):
    if rule == 'Microsoft.Spacing' and re.fullmatch(r'[a-z0-9)\]”]\.  +[A-Z]', m):
        return re.sub(r' {2,}', ' ', m)
    # HM.EtAl is left: the citations it flags become Zotero fields, which write "et al." themselves,
    # and a tracked change inside a citation would stop it being linked.
    if rule == 'HM.AcronymDefinitionPlural' and re.fullmatch(r'\([A-Z]{2,}s\)', m):
        return m[:-2] + ')'
    if rule == 'HM.UnitRanges':
        mm = re.fullmatch(r'([\d.]+) (and|to) ([\d.]+) %', m)
        return f'{mm.group(1)} % {mm.group(2)} {mm.group(3)} %' if mm else None
    if rule == 'Microsoft.Quotes':
        mm = re.fullmatch(r'(“[^”]+)”([.,])', m)
        return f'{mm.group(1)}{mm.group(2)}”' if mm else None
    if rule == 'HM.HurricaneMaria' and m == 'Hurricane María':
        return 'Hurricane Maria'
    if rule == 'Microsoft.Hyphens':
        mm = re.fullmatch(r'(\w+ly)-(\w+)', m, re.I)
        if mm and mm.group(1).lower() not in {'family', 'early', 'daily', 'only', 'friendly', 'elderly', 'likely', 'weekly', 'monthly', 'yearly'}:
            return m.replace('-', ' ')
        return None
    if rule == 'HM.CaptionNumbers':
        mm = re.fullmatch(r'(Figure|Table) (\d+)-(\d+)', m)
        if m == 'Table 5-60': return None   # Ch06: stale number from before the split; for the authors
        return f'{mm.group(1)} {mm.group(2)}–{mm.group(3)}' if mm else None
    return None

def fix(rule, m, before, after):
    r = hand(rule, m, before, after)
    return r if r is not None else _orig(rule, m, before, after)

word_vale_fix.fix = fix
xml_vale_fix.plan_edits.__globals__['fix'] = fix

if __name__ == '__main__':
    xml_vale_fix.main()
