import re, json, zipfile, os
SRC = '/home/user/MyThesisAgent/data/thesis_maryam_reviewed_v40_chapter_opener_and_title_only.docx'
z = zipfile.ZipFile(SRC)
d = z.read('word/document.xml').decode('utf-8')
PARA = re.compile(r'<w:p\b[^>]*?/>|<w:p\b.*?</w:p>', re.S)
paras = [m for m in PARA.finditer(d)]
print("paras:", len(paras))


def runs(p):
    return re.findall(r'<w:r\b.*?</w:r>', p, flags=re.S)


def txt(x):
    return ''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', x, flags=re.S))


PINK = re.compile(r'w:fill="(?:F4B6C2|FFC0CB)"')
info = []
for i, m in enumerate(paras):
    p = m.group(0)
    if not PINK.search(p):
        continue
    spec = []
    for r in runs(p):
        has_pink = bool(PINK.search(r))
        t = txt(r)
        fn = re.findall(r'footnoteReference w:id="(\d+)"', r)
        cr = re.findall(r'commentReference w:id="(\d+)"', r)
        spec.append({'pink': has_pink, 'text': t, 'fn': fn, 'cm': cr})
    marks = re.findall(
        r'<w:commentRangeStart w:id="(\d+)"/>|<w:commentRangeEnd w:id="(\d+)"/>'
        r'|<w:bookmarkStart w:id="(\d+)" w:name="([^"]*)"/>|<w:bookmarkEnd w:id="(\d+)"/>', p)
    info.append({'idx': i, 'spec': spec, 'marks': marks, 'len': len(p)})
os.makedirs('/home/user/MyThesisAgent/work', exist_ok=True)
json.dump(info, open('/home/user/MyThesisAgent/work/pink_inspect.json', 'w'), ensure_ascii=False, indent=1)
print("pink paras:", len(info))
for it in info:
    pinks = [s for s in it['spec'] if s['pink']]
    print(it['idx'], 'runs=%d' % len(it['spec']), 'pinkruns=%d' % len(pinks),
          'fn=%s' % [s['fn'] for s in it['spec'] if s['fn']],
          'cm=%s' % [s['cm'] for s in it['spec'] if s['cm']],
          'marks=%s' % (it['marks'][:4],),
          repr(''.join(s['text'] for s in it['spec']))[:70])
