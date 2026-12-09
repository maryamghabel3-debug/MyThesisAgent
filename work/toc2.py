# -*- coding: utf-8 -*-
"""Recompute TOC page numbers honouring lastRenderedPageBreak, explicit page breaks
and pageBreakBefore, then normalise so the first body page (فصل اول) equals 1."""
import re, io

DOC = '/tmp/v40x/word/document.xml'
xml = io.open(DOC, encoding='utf-8').read()
PR = re.compile(r'<w:p\b[^>]*?/>|<w:p\b.*?</w:p>', re.S)

def sp():
    return [(m.start(), m.end()) for m in PR.finditer(xml)]

def txt(p):
    return ''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', p, re.S))

pages = {}
page = 1
for i, (s, e) in enumerate(sp()):
    p = xml[s:e]
    if '<w:pageBreakBefore w:val="1" />' in p:
        page += 1
    pages[i] = page
    page += p.count('<w:lastRenderedPageBreak />')
    page += p.count('<w:br w:type="page" />')

# anchor: chapter 1 label paragraph carries a pageBreakBefore; body numbering starts there
ch1 = next(i for i, (s, e) in enumerate(sp()) if txt(xml[s:e]).strip() == 'فصل اول')
offset = pages[ch1] - 1
print('chapter1 at', ch1, 'raw page', pages[ch1], 'offset', offset)

def body(i):
    return max(1, pages[i] - offset)

bmarks = {}
for i, (s, e) in enumerate(sp()):
    for m in re.finditer(r'<w:bookmarkStart w:id="\d+" w:name="(_Toc\d+)"', xml[s:e]):
        bmarks[m.group(1)] = i

upd = 0
for i in range(40, 120):
    s = sp()
    a, b = s[i]
    p = xml[a:b]
    m = re.search(r'PAGEREF (_Toc\d+)', p)
    if not m or m.group(1) not in bmarks:
        continue
    newpage = str(body(bmarks[m.group(1)]))
    res = re.findall(r'(<w:r>(?:(?!</w:r>).)*?<w:t>(\d+)</w:t></w:r>)', p, re.S)
    if not res:
        continue
    old_run, old_num = res[-1]
    if old_num == newpage:
        continue
    xml = xml[:a] + p.replace(old_run, old_run.replace(
        '<w:t>%s</w:t>' % old_num, '<w:t>%s</w:t>' % newpage)) + xml[b:]
    upd += 1

print('updated TOC entries:', upd)

# also refresh table/figure list entries (TableofFigures) if they carry PAGEREF
for i in range(118, 160):
    s = sp()
    a, b = s[i]
    p = xml[a:b]
    m = re.search(r'PAGEREF (_Toc\d+)', p)
    if not m or m.group(1) not in bmarks:
        continue
    newpage = str(body(bmarks[m.group(1)]))
    res = re.findall(r'(<w:r>(?:(?!</w:r>).)*?<w:t>(\d+)</w:t></w:r>)', p, re.S)
    if not res:
        continue
    old_run, old_num = res[-1]
    if old_num != newpage:
        xml = xml[:a] + p.replace(old_run, old_run.replace(
            '<w:t>%s</w:t>' % old_num, '<w:t>%s</w:t>' % newpage)) + xml[b:]

io.open(DOC, 'w', encoding='utf-8').write(xml)
print('done')
