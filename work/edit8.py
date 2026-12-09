# -*- coding: utf-8 -*-
"""Pass 8: split Latin words out of B-Nazanin runs into Times New Roman 11pt runs
(university spec: English words & Latin references in TNR 11), keeping pink shading.
Only applies to body paragraphs (before the reference list)."""
import re, io

DOC = '/tmp/v40x/word/document.xml'
xml = io.open(DOC, encoding='utf-8').read()
PR = re.compile(r'<w:p\b[^>]*?/>|<w:p\b.*?</w:p>', re.S)

LATIN = re.compile(r'([A-Za-z][A-Za-z0-9&\'\.\-]*(?:[ ][A-Za-z][A-Za-z0-9&\'\.\-]*)*)')

def ptext(p):
    return ''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', p, re.S))

sp = [(m.start(), m.end()) for m in PR.finditer(xml)]
ref_start = next(i for i, (s, e) in enumerate(sp) if ptext(xml[s:e]).strip() == 'منابع و مآخذ')

converted = 0
for idx in range(0, ref_start):
    s, e = sp[idx]
    p = xml[s:e]
    if 'B Nazanin' not in p:
        continue
    new_runs = []
    changed = False
    for rm in re.finditer(r'<w:r\b[^>]*>.*?</w:r>', p, re.S):
        run = rm.group(0)
        if 'B Nazanin' not in run or '<w:t' not in run:
            new_runs.append((rm.start(), rm.end(), run))
            continue
        tm = re.search(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', run, re.S)
        if not tm:
            new_runs.append((rm.start(), rm.end(), run))
            continue
        text = tm.group(1)
        if not re.search(r'[A-Za-z]', text):
            new_runs.append((rm.start(), rm.end(), run))
            continue
        rpr = re.search(r'<w:rPr>.*?</w:rPr>', run, re.S).group(0)
        latin_rpr = re.sub(r'<w:rFonts[^/]*/>',
                           '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" '
                           'w:eastAsia="Times New Roman" w:cs="Times New Roman" />', rpr)
        latin_rpr = re.sub(r'<w:sz w:val="\d+" />', '<w:sz w:val="22" />', latin_rpr)
        latin_rpr = re.sub(r'<w:szCs w:val="\d+" />', '<w:szCs w:val="22" />', latin_rpr)
        latin_rpr = latin_rpr.replace('<w:rtl />', '')
        pieces = []
        pos = 0
        for lm in LATIN.finditer(text):
            if lm.start() > pos:
                pieces.append(('fa', text[pos:lm.start()]))
            pieces.append(('la', lm.group(1)))
            pos = lm.end()
        if pos < len(text):
            pieces.append(('fa', text[pos:]))
        if len(pieces) < 2:
            new_runs.append((rm.start(), rm.end(), run))
            continue
        out = ''
        for kind, seg in pieces:
            if not seg:
                continue
            if kind == 'la':
                out += ('<w:r>' + latin_rpr + '<w:t xml:space="preserve">' + seg + '</w:t></w:r>')
            else:
                out += ('<w:r>' + rpr + '<w:t xml:space="preserve">' + seg + '</w:t></w:r>')
        new_runs.append((rm.start(), rm.end(), out))
        changed = True
    if changed:
        rebuilt = p
        # rebuild from the end to keep offsets valid
        for a, b, repl in sorted(new_runs, key=lambda t: -t[0]):
            rebuilt = rebuilt[:a] + repl + rebuilt[b:]
        xml = xml[:s] + rebuilt + xml[e:]
        converted += 1

io.open(DOC, 'w', encoding='utf-8').write(xml)
print('paragraphs with Latin segments separated:', converted)
