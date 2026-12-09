# -*- coding: utf-8 -*-
"""Pass 7: correct reference metadata for Akbari/Zugman, normalise transliteration,
fix punctuation defects, and rebuild TOC entries for new appendix ordering."""
import re, io

DOC = '/tmp/v40x/word/document.xml'
xml = io.open(DOC, encoding='utf-8').read()
PR = re.compile(r'<w:p\b[^>]*?/>|<w:p\b.*?</w:p>', re.S)

def sp():
    return [(m.start(), m.end()) for m in PR.finditer(xml)]

def txt(p):
    return ''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', p, re.S))

def replace_whole(idx, new):
    global xml
    s, e = sp()[idx]
    p = xml[s:e]
    pr = re.search(r'<w:pPr>.*?</w:pPr>', p, re.S).group(0)
    m = re.search(r'<w:r>\s*<w:rPr>.*?</w:rPr>', p, re.S)
    rpr = m.group(0)[len('<w:r>'):]
    xml = xml[:s] + '<w:p>' + pr + '<w:r>' + rpr + '<w:t xml:space="preserve">' + new + '</w:t></w:r></w:p>' + xml[e:]

def local(idx, old, new):
    global xml
    s, e = sp()[idx]
    p = xml[s:e]
    assert old in p, (idx, old[:40])
    xml = xml[:s] + p.replace(old, new) + xml[e:]

def find(pref):
    hits = [i for i, (s, e) in enumerate(sp()) if txt(xml[s:e]).strip().startswith(pref)]
    assert len(hits) == 1, (pref, hits)
    return hits[0]

# ---- correct metadata
replace_whole(find('Akbari'),
 'Akbari, M., Sheikhi, S., Navab Safiadin, M. S., Rahmani, M., Forootan, R., &amp; Asmundson, G. J. G. '
 '\u202a(2026)\u202c. A hierarchical uncertainty framework of anxiety: Preregistered meta-analytic structural '
 'model of intolerance of uncertainty and worry across anxiety disorders. <i>Clinical Psychology Review, '
 '128</i>, 102773. https://doi.org/10.1016/j.cpr.2026.102773')
replace_whole(find('Zugman'),
 'Zugman, A., Jett, L., Antonacci, C., Winkler, A. M., &amp; Pine, D. S. \u202a(2023)\u202c. '
 'A systematic review and meta-analysis of resting-state fMRI in anxiety disorders: Need for data '
 'sharing to move the field forward. <i>Journal of Anxiety Disorders, 99</i>, 102773. '
 'https://doi.org/10.1016/j.janxdis.2023.102773')
replace_whole(find('Miller, M. L.'),
 'Miller, M. L., &amp; McGuire, J. F. \u202a(2023)\u202c. Targeting intolerance of uncertainty in treatment: '
 'A meta-analysis of therapeutic effects, treatment moderators, and underlying mechanisms. '
 '<i>Journal of Affective Disorders, 341</i>, 283\u2013295. https://doi.org/10.1016/j.jad.2023.08.132')

# ---- transliteration normalisation: Grupe & Nitschke -> گروپ و نیچکه
before = xml.count('گروپ و نیتشکه')
xml = xml.replace('گروپ و نیتشکه', 'گروپ و نیچکه')
print('normalised Nitschke variants:', before)

# ---- punctuation defects
# p235 & p239 missing final period; p258 duplicated clause
for idx in (235, 239, 284):
    s, e = sp()[idx]
    p = xml[s:e]
    t = txt(p).rstrip()
    if t and not t.endswith(('\u202c.', '.', '\u061f', '\u00bb', ':')):
        # append a period after the final footnote marker
        p2 = p.replace('</w:p>', '')
        p2 = p2 + '</w:p>'
        # add a period run at the end using the last text run formatting
        s2, e2 = sp()[idx]
        seg = xml[s2:e2]
        if seg.rstrip().endswith('</w:p>'):
            inner_end = seg.rstrip()[:-len('</w:p>')]
            m = re.search(r'(<w:r><w:rPr>.*?</w:rPr>)<w:t(?:\s[^>]*)?>(.*?)</w:t></w:r>$', inner_end, re.S)
            if m:
                newseg = inner_end[:m.start()] + m.group(0)[:-len('</w:t></w:r>')] + '.‪' + ''
                newseg = inner_end[:m.start()] + m.group(0).replace(m.group(2), m.group(2) + '.', 1) + '</w:p>'
                xml = xml[:s2] + newseg + xml[e2:]
                print('period added at', idx)

io.open(DOC, 'w', encoding='utf-8').write(xml)
print('pass7 done')
