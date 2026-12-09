# -*- coding: utf-8 -*-
"""Rewrite cached TOC page numbers with chained estimates (v40-calibrated)."""
import re, io, zipfile

V40 = '/home/user/MyThesisAgent/data/thesis_maryam_reviewed_v40_chapter_opener_and_title_only.docx'
V41 = '/tmp/v40x/word/document.xml'
PR = re.compile(r'<w:p\b[^>]*?/>|<w:p\b.*?</w:p>', re.S)


def load(xml):
    sp = [(m.start(), m.end()) for m in PR.finditer(xml)]
    texts = [''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', xml[s:e], re.S)) for s, e in sp]
    marks = {}
    for i, (s, e) in enumerate(sp):
        for m in re.finditer(r'<w:bookmarkStart w:id="\d+" w:name="(_Toc\d+)"', xml[s:e]):
            marks[m.group(1)] = i
    return sp, texts, marks


xml40 = zipfile.ZipFile(V40).read('word/document.xml').decode()
sp40, t40, bm40 = load(xml40)

toc40 = []
for i in range(40, 130):
    p = xml40[sp40[i][0]:sp40[i][1]]
    m = re.search(r'PAGEREF (_Toc\d+)', p)
    if m:
        nums = re.findall(r'<w:t(?:\s[^>]*)?>(\d+)</w:t>', p)
        if nums:
            toc40.append((m.group(1), int(nums[-1])))

ch40 = [i for i, t in enumerate(t40) if re.fullmatch(r'فصل (اول|دوم|سوم|چهارم|پنجم)', t.strip())]
size40 = {}
start40 = {}
for k, i in enumerate(ch40):
    nxt = ch40[k + 1] if k + 1 < len(ch40) else len(t40)
    size40[k] = sum(len(t) for t in t40[i:nxt])
    for a, num in toc40:
        if bm40.get(a) == i:
            start40[k] = num
            break
# chars-per-page per chapter from v40's own render
cpp = {}
for k in range(len(ch40) - 1):
    pages = start40[k + 1] - start40[k]
    if pages > 0:
        cpp[k] = size40[k] / pages
cpp[len(ch40) - 1] = (sum(len(t) for t in t40[ch40[-1]:ch40[-1] + 900]) /
                      max(1, 80 - start40[len(ch40) - 1]))
print('cpp', {k: round(v) for k, v in cpp.items()})

xml41 = io.open(V41, encoding='utf-8').read()
sp41, t41, bm41 = load(xml41)
ch41 = [i for i, t in enumerate(t41) if re.fullmatch(r'فصل (اول|دوم|سوم|چهارم|پنجم)', t.strip())]

est = {}
page = 1
for k, i in enumerate(ch41):
    nxt = ch41[k + 1] if k + 1 < len(ch41) else len(t41)
    start = page
    for a in list(bm41):
        j = bm41[a]
        if i <= j < nxt:
            est[a] = start + int(sum(len(t) for t in t41[i:j]) / cpp.get(k, 1800))
    page = start + max(1, round(sum(len(t) for t in t41[i:nxt]) / cpp.get(k, 1800)))

# appendix / reference pages after chapter 5
for a in list(bm41):
    j = bm41[a]
    if j >= ch41[-1] and a not in est:
        est[a] = page + int(sum(len(t) for t in t41[ch41[-1]:j]) / 3600)

xml41 = io.open(V41, encoding='utf-8').read()
sp41 = [(m.start(), m.end()) for m in PR.finditer(xml41)]
changes = 0
for i in range(40, 130):
    a, b = sp41[i]
    p = xml41[a:b]
    m = re.search(r'PAGEREF (_Toc\d+)', p)
    if not m or m.group(1) not in est:
        continue
    newpage = str(est[m.group(1)])
    nums = list(re.finditer(r'<w:r\b[^>]*>(?:(?!</w:r>).)*?<w:t(?:\s[^>]*)?>(\d+)</w:t></w:r>', p, re.S))
    if not nums:
        continue
    last = nums[-1]
    run = last.group(0)
    if last.group(1) == newpage:
        continue
    newrun = run[:last.start(1) - last.start()] + newpage + run[last.end(1) - last.start():]
    xml41 = xml41[:a] + p[:last.start()] + newrun + p[last.end():] + xml41[b:]
    changes += 1

io.open(V41, 'w', encoding='utf-8').write(xml41)
print('entries changed:', changes)
