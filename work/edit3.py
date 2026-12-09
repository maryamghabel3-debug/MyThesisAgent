# -*- coding: utf-8 -*-
"""Pass 3: TOC page numbers, appendices before references, heading/format fixes,
settings updateFields, rezip-friendly checks."""
import re, io
DOC = '/tmp/v40x/word/document.xml'
xml = io.open(DOC, encoding='utf-8').read()
PR = re.compile(r'<w:p\b[^>]*?/>|<w:p\b.*?</w:p>', re.S)

def paras():
    return [(m.start(), m.end()) for m in PR.finditer(xml)]

def txt(p):
    return ''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', p, re.S))

# ---------- A. compute page numbers from lastRenderedPageBreak + w:br page + pageBreakBefore
def page_map():
    sp = paras()
    page = 1
    out = {}
    for i, (s, e) in enumerate(sp):
        p = xml[s:e]
        if '<w:pageBreakBefore w:val="1" />' in p or '<w:pageBreakBefore/>' in p:
            page += 1
        page += p.count('<w:lastRenderedPageBreak/>')
        page += p.count('<w:br w:type="page" />')
        out[i] = page
    return out, page

pm, total = page_map()
print('estimated total pages', total)

# ---------- B. move appendix block (Heading1 "پیوست‌ها" .. before ABSTRACT) before "منابع و مآخذ"
sp = paras()
def find(text, start=0):
    for i, (s, e) in enumerate(sp):
        if i >= start and txt(xml[s:e]).strip().startswith(text):
            return i
    return None

refs_i = find('منابع و مآخذ', 900)
app_i = find('پیوست‌ها', 900)
abs_i = find('ABSTRACT', 1000)
print('refs', refs_i, 'appendix', app_i, 'abstract', abs_i)

if refs_i < app_i < abs_i:
    sp = paras()
    block = xml[sp[app_i][0]:sp[abs_i][0]]
    # remove block
    xml2 = xml[:sp[app_i][0]] + xml[sp[abs_i][0]:]
    sp2 = [(m.start(), m.end()) for m in PR.finditer(xml2)]
    t = [(m.start(), m.end()) for m in PR.finditer(xml2)]
    refs_pos = None
    for i, (s, e) in enumerate(t):
        if txt(xml2[s:e]).strip().startswith('منابع و مآخذ') and i > 800:
            refs_pos = s
            break
    assert refs_pos
    xml = xml2[:refs_pos] + block + xml2[refs_pos:]
    print('appendix moved before references')

# ---------- C. fix heading levels: 5-2-5 body vs heading, ensure 971-975 are body text
sp = paras()
for i in range(960, 1000):
    s, e = sp[i]
    p = xml[s:e]
    t = txt(p).strip()
    if t.startswith('۵-۲-۵.'):
        continue

# ---------- D. TOC page numbers: rewrite the PAGEREF field result of every TOC entry
sp = paras()
pm, total = page_map()
# map TOC anchor -> heading paragraph index via bookmark name
bmarks = {}
for i, (s, e) in enumerate(sp):
    p = xml[s:e]
    for m in re.finditer(r'<w:bookmarkStart w:id="\d+" w:name="([^"]+)" />', p):
        bmarks[m.group(1)] = i

toc_rows = [i for i in range(40, 130) if '/TOC' in xml[sp[i][0]:sp[i][1]][:400]]
fixed = 0
for i in toc_rows:
    s, e = sp[i]
    p = xml[s:e]
    m = re.search(r'PAGEREF (_Toc\d+)', p)
    if not m:
        continue
    anchor = m.group(1)
    if anchor not in bmarks:
        continue
    target = bmarks[anchor]
    newpage = str(pm.get(target, 1))
    # replace LAST numeric field-result run inside this paragraph
    res = re.findall(r'(<w:r>(?:(?!</w:r>).)*?<w:t>(\d+)</w:t></w:r>)', p, re.S)
    if not res:
        continue
    old_run, old_num = res[-1]
    if old_num == newpage:
        continue
    # keep the shape but change the number
    new_run = old_run.replace('<w:t>%s</w:t>' % old_num, '<w:t>%s</w:t>' % newpage)
    p = p.replace(old_run, new_run)
    xml = xml[:s] + p + xml[e:]
    fixed += 1
print('toc page numbers updated:', fixed)

io.open(DOC, 'w', encoding='utf-8').write(xml)

# ---------- E. settings: update fields on open
S = '/tmp/v40x/word/settings.xml'
st = io.open(S, encoding='utf-8').read()
if '<w:updateFields' not in st:
    st = st.replace('<w:settings ', '<w:settings ', 1)
    # insert as first child of w:settings
    m = re.search(r'(<w:settings[^>]*>)', st)
    st = st[:m.end()] + '<w:updateFields w:val="true" />' + st[m.end():]
    io.open(S, 'w', encoding='utf-8').write(st)
    print('updateFields added')
