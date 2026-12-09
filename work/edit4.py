# -*- coding: utf-8 -*-
"""Pass 4: final structural fixes -- TOC reorder, heading style of 5-2-5 block,
removal of leftover 'مدیرعامل' style phrasing, spelling consistency."""
import re, io
DOC = '/tmp/v40x/word/document.xml'
xml = io.open(DOC, encoding='utf-8').read()
PR = re.compile(r'<w:p\b[^>]*?/>|<w:p\b.*?</w:p>', re.S)

def sp():
    return [(m.start(), m.end()) for m in PR.finditer(xml)]

def txt(p):
    return ''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', p, re.S))

def move_para(src, dst_before):
    """move paragraph index src to sit immediately before paragraph index dst_before"""
    global xml
    s = sp()
    a, b = s[src]
    blk = xml[a:b]
    rest = xml[:a] + xml[b:]
    t = [(m.start(), m.end()) for m in PR.finditer(rest)]
    pos = t[dst_before][0] if dst_before < src else t[dst_before][0]
    xml = rest[:pos] + blk + rest[pos:]

# --- TOC tail: order باید پیوست‌ها، الف، ب، پ، منابع
s = sp()
names = {}
for i in range(105, 120):
    a, b = s[i]
    names[i] = txt(xml[a:b])
print({k: v[:30] for k, v in names.items() if v})

# current order 111 منابع, 112 الف, 113 ب, 114 پ, 115 پیوست‌ها
# desired: 115 (پیوست‌ها) first, then 112,113,114, then 111 (منابع)
# do it by extracting the 5 paragraph blocks and re-inserting in order
s = sp()
blocks = {i: xml[s[i][0]:s[i][1]] for i in (111, 112, 113, 114, 115)}
start = s[111][0]
end = s[115][1]
xml = xml[:start] + blocks[115] + blocks[112] + blocks[113] + blocks[114] + blocks[111] + xml[end:]

# --- heading style: 5-2-5 should be a heading (it currently is), body paragraphs after it
s = sp()
for i in range(960, 1000):
    a, b = s[i]
    p = xml[a:b]
    t = txt(p).strip()
    if t.startswith('در مجموع، نتایج پژوهش') or t.startswith('یافته میانجی‌گری نیز') or t.startswith('از منظر نظری، این الگو') or t.startswith('در نهایت، اندازه اثرها'):
        if '<w:pStyle w:val="Heading1"' in p or '<w:pStyle w:val="Heading2"' in p:
            p2 = re.sub(r'<w:pStyle w:val="Heading[12]" />', '', p)
            if '<w:pStyle' not in p2:
                p2 = p2.replace('<w:pPr>', '<w:pPr>', 1)
            xml = xml[:a] + p2 + xml[b:]
            print('unstyled body para at', i)

io.open(DOC, 'w', encoding='utf-8').write(xml)
print('pass4 done')
