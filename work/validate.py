# -*- coding: utf-8 -*-
"""Validation: counts, pink preservation, citation<->reference reconciliation."""
import re, io, json, collections

DOC = '/tmp/v40x/word/document.xml'
FN = '/tmp/v40x/word/footnotes.xml'
CM = '/tmp/v40x/word/comments.xml'
xml = io.open(DOC, encoding='utf-8').read()

PR = re.compile(r'<w:p\b[^>]*?/>|<w:p\b.*?</w:p>', re.S)
sp = [(m.start(), m.end()) for m in PR.finditer(xml)]

def txt(p):
    return ''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', p, re.S))

paras = [txt(xml[s:e]) for s, e in sp]
full = '\n'.join(paras)

print('paragraphs:', len(sp))
print('footnote refs:', len(re.findall(r'<w:footnoteReference w:id="\d+"', xml)))
print('comment refs:', len(re.findall(r'<w:commentReference w:id="\d+"', xml)))
print('comment starts:', len(re.findall(r'<w:commentRangeStart w:id="\d+"', xml)))

fn = io.open(FN, encoding='utf-8').read()
print('footnote defs:', len(re.findall(r'<ns0:footnote ns0:id="\d+"', fn)))
cm = io.open(CM, encoding='utf-8').read()
print('comment defs:', len(re.findall(r'<w:comment w:id="\d+"', cm)))

# pink counts
print('pink paras (any pink run):', sum(1 for s, e in sp
      if re.search(r'w:fill="(?:F4B6C2|FFC0CB)"', xml[s:e])))
print('F4B6C2 runs:', xml.count('w:fill="F4B6C2"'), 'FFC0CB runs:', xml.count('w:fill="FFC0CB"'))
print('blue D9EAF7 runs:', xml.count('w:fill="D9EAF7"'))

# removed citations must be gone from body text
for bad in ['آن و همکاران', 'چارلز', 'اور و شوماخر', 'کاسیلینگام', 'An, H.', 'Auer', 'Charles']:
    print('residual', bad, full.count(bad))

# citation <-> reference check for the new sources
for cite, ref in [('کولوما-کارمونا', 'Coloma-Carmona'),
                  ('سافیتری', 'Safitri'), ('ویت‌ری', 'Witry'),
                  ('زوگمن', 'Zugman'), ('میلر و مک‌گوایر', 'Miller'),
                  ('اکبری', 'Akbari'), ('برنائولا', 'Bernaola'),
                  ('ایتوانچف', 'Ivantchev'), ('کدوحه', 'Kaddouhah'),
                  ('ویرا', 'Vieira'), ('تاریخ'.replace('تاریخ', 'طارق'), 'Tariq'),
                  ('تِیم', 'Thimm'), ('گرابل و لایتون', 'Grable, J. E., &amp; Lytton'),
                  ('اسپیلبرگر', 'Spielberger, C. D. \u202a(1983)')]:
    print('cite', cite, full.count(cite), '| ref', ref, full.count(ref))

# leftover placeholder / double punctuation
for bad in ['..', '،،', '  ', 'None', 'nan']:
    n = full.count(bad)
    if n:
        print('check pattern', repr(bad), n)
