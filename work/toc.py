# -*- coding: utf-8 -*-
"""Recalculate TOC page numbers from lastRenderedPageBreak markers, and reorder
the TOC tail so appendices precede the reference list (matching document order)."""
import re, io

DOC = '/tmp/v40x/word/document.xml'
xml = io.open(DOC, encoding='utf-8').read()
PR = re.compile(r'<w:p\b[^>]*?/>|<w:p\b.*?</w:p>', re.S)

def sp():
    return [(m.start(), m.end()) for m in PR.finditer(xml)]

def txt(p):
    return ''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', p, re.S))

# ---- page numbers: page 1 begins at first paragraph; each lastRenderedPageBreak
# belongs to the paragraph where the *previous* page ended -> next paragraph starts new page.
pages = {}
page = 1
for i, (s, e) in enumerate(sp()):
    p = xml[s:e]
    if i == 0:
        pages[i] = 1
        page = 1 + p.count('<w:lastRenderedPageBreak />')
        continue
    pages[i] = page
    page += p.count('<w:lastRenderedPageBreak />')
print('computed last page:', page)

bmarks = {}
for i, (s, e) in enumerate(sp()):
    for m in re.finditer(r'<w:bookmarkStart w:id="\d+" w:name="(_Toc\d+)"', xml[s:e]):
        bmarks[m.group(1)] = i

# ---- reorder TOC tail: entries 111 (پیوست‌ها),112,113,114 then 115 (منابع)
s = sp()
def toc_txt(i):
    return txt(xml[s[i][0]:s[i][1]])

upd = 0
for i in range(40, 120):
    a, b = s[i]
    p = xml[a:b]
    m = re.search(r'PAGEREF (_Toc\d+)', p)
    if not m:
        continue
    tgt = bmarks.get(m.group(1))
    if tgt is None:
        continue
    newpage = str(pages[tgt])
    res = re.findall(r'(<w:r>(?:(?!</w:r>).)*?<w:t>(\d+)</w:t></w:r>)', p, re.S)
    if not res:
        continue
    old_run, old_num = res[-1]
    if old_num == newpage:
        continue
    p = p.replace(old_run, old_run.replace('<w:t>%s</w:t>' % old_num, '<w:t>%s</w:t>' % newpage))
    xml = xml[:a] + p + xml[b:]
    upd += 1
print('TOC entries updated:', upd)

io.open(DOC, 'w', encoding='utf-8').write(xml)
