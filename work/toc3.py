# -*- coding: utf-8 -*-
"""Estimate v41 TOC page numbers from a text-volume model calibrated on v40.

v40's cached TOC numbers came from a real Word render, so they give ground truth
for characters-per-page inside each chapter. We calibrate on v40, then apply the
same model to v41 (where text volume changed in ch.2, ch.5 §5-4 and the
reference list), and finally rewrite the cached PAGEREF results.
Chapters always start on a new page, so accumulation restarts per chapter.
"""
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


def toc_numbers(xml):
    """map anchor -> cached page number from TOC field results"""
    sp, texts, _ = load(xml)
    out = []
    for i in range(40, 130):
        p = xml[sp[i][0]:sp[i][1]]
        m = re.search(r'PAGEREF (_Toc\d+)', p)
        if not m:
            continue
        nums = re.findall(r'<w:t(?:\s[^>]*)?>(\d+)</w:t>', p)
        if nums:
            out.append((m.group(1), int(nums[-1]), texts[i]))
    return out


xml40 = zipfile.ZipFile(V40).read('word/document.xml').decode()
xml41 = io.open(V41, encoding='utf-8').read()

sp40, t40, bm40 = load(xml40)
toc40 = toc_numbers(xml40)

# document-order list of TOC targets in v41
sp41, t41, bm41 = load(xml41)
order = [a for a, _, _ in toc40 if a in bm41]

# ---- calibrate chars-per-page on v40, chapter by chapter
ch_starts = []
for i, t in enumerate(t40):
    if re.fullmatch(r'فصل (اول|دوم|سوم|چهارم|پنجم)', t.strip()):
        ch_starts.append(i)

def chars_between(texts, a, b):
    return sum(len(t) for t in texts[a:b])

calib = []
for a_anchor, num, _ in toc40:
    pass

# per-chapter chars-per-page from v40
cpp = {}
bounds = ch_starts + [len(t40)]
names = ['۱', '۲', '۳', '۴', '۵']
for k in range(len(ch_starts)):
    i0, i1 = bounds[k], bounds[k + 1]
    # find TOC entries whose target lies inside this chapter range in v40
    inside = [(a, num) for a, num, _ in toc40 if i0 <= bm40.get(a, -1) < i1]
    if len(inside) < 2:
        continue
    last_a, last_num = inside[-1]
    first_a, first_num = inside[0]
    chars = chars_between(t40, bm40[first_a], bm40[last_a])
    pages = last_num - first_num
    if pages > 0:
        cpp[k] = chars / pages
print('chars per page per chapter:', {names[k]: round(v) for k, v in cpp.items()})

# ---- estimate v41 pages, per chapter, anchored at chapter start page from v40
ch41 = [i for i, t in enumerate(t41) if re.fullmatch(r'فصل (اول|دوم|سوم|چهارم|پنجم)', t.strip())]
ch40 = [i for i, t in enumerate(t40) if re.fullmatch(r'فصل (اول|دوم|سوم|چهارم|پنجم)', t.strip())]
start_page = {}
for k, i in enumerate(ch40):
    # cached TOC number for that chapter anchor
    for a, num, _ in toc40:
        if bm40.get(a) == i:
            start_page[k] = num
            break
print('chapter start pages (v40):', start_page)

est = {}
bounds41 = ch41 + [len(t41)]
for k in range(len(ch41)):
    i0, i1 = bounds41[k], bounds41[k + 1]
    base = start_page.get(k, 1)
    rate = cpp.get(k, max(cpp.values()))
    inside = [a for a in order if i0 <= bm41.get(a, -1) < i1]
    inside.sort(key=lambda a: bm41[a])
    if not inside:
        continue
    first = bm41[inside[0]]
    for a in inside:
        chars = chars_between(t41, first, bm41[a])
        est[a] = base + int(chars / rate + 0.5)

# appendix + reference list pages: continue from chapter 5 estimate
last_ch_end = bounds41[-2]
rest = [a for a in order if bm41.get(a, -1) >= bounds41[-1]]
rest.sort(key=lambda a: bm41[a])
if rest:
    base = start_page.get(4, 1) + int(chars_between(t41, bounds41[-2], bounds41[-1]) / cpp.get(4, 2500) + 0.5)
    ref_rate = sum(cpp.values()) / len(cpp)
    first = bm41[rest[0]]
    for a in rest:
        chars = chars_between(t41, first, bm41[a])
        est[a] = base + int(chars / (ref_rate * 1.35) + 0.5)

print('estimated:', [(a, est[a]) for a in order if a in est][:8], '...')

# ---- write the estimates into the cached PAGEREF results
sp41 = [(m.start(), m.end()) for m in PR.finditer(xml41)]
for i in range(40, 130):
    a, b = sp41[i]
    p = xml41[a:b]
    m = re.search(r'PAGEREF (_Toc\d+)', p)
    if not m or m.group(1) not in est:
        continue
    newpage = str(est[m.group(1)])
    nums = re.findall(r'(<w:r>(?:(?!</w:r>).)*?<w:t>(\d+)</w:t></w:r>)', p, re.S)
    if not nums:
        continue
    old_run, old_num = nums[-1]
    if old_num == newpage:
        continue
    xml41 = xml41[:a] + p.replace(old_run, old_run.replace(
        '<w:t>%s</w:t>' % old_num, '<w:t>%s</w:t>' % newpage)) + xml41[b:]

io.open(V41, 'w', encoding='utf-8').write(xml41)
print('TOC updated with estimates')
