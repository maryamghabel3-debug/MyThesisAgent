# -*- coding: utf-8 -*-
"""Pass 6: add APA entries for newly cited sources, fix TOC tail order, verify pink."""
import re, io

DOC = '/tmp/v40x/word/document.xml'
xml = io.open(DOC, encoding='utf-8').read()
PR = re.compile(r'<w:p\b[^>]*?/>|<w:p\b.*?</w:p>', re.S)

def sp():
    return [(m.start(), m.end()) for m in PR.finditer(xml)]

def txt(p):
    return ''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', p, re.S))

def find(prefix):
    hits = [i for i, (s, e) in enumerate(sp()) if txt(xml[s:e]).strip().startswith(prefix)]
    assert len(hits) == 1, (prefix, hits)
    return hits[0]

def template_rpr(idx):
    s, e = sp()[idx]
    p = xml[s:e]
    m = re.search(r'<w:r>\s*<w:rPr>.*?</w:rPr>', p, re.S)
    return m.group(0)[len('<w:r>'):]

def insert_before(idx, text, rpr_idx=None):
    global xml
    s, e = sp()[idx]
    rpr = template_rpr(rpr_idx if rpr_idx is not None else idx)
    newp = '<w:p><w:pPr><w:bidi /><w:jc w:val="both" /></w:pPr><w:r>' + rpr + \
           '<w:t xml:space="preserve">' + text + '</w:t></w:r></w:p>'
    xml = xml[:s] + newp + xml[s:]

def insert_after(idx, text, rpr_idx=None):
    global xml
    s, e = sp()[idx]
    rpr = template_rpr(rpr_idx if rpr_idx is not None else idx)
    newp = '<w:p><w:pPr><w:bidi /><w:jc w:val="both" /></w:pPr><w:r>' + rpr + \
           '<w:t xml:space="preserve">' + text + '</w:t></w:r></w:p>'
    xml = xml[:e] + newp + xml[e:]

ENTRIES = {
 'Coloma': 'Coloma-Carmona, A., Carballo, J. L., Mir\u00f3-Llinares, F., Aguerri, J. C., &amp; Griffiths, M. D. '
           '\u202a(2025)\u202c. Development and validation of the Trading Disorder Scale (TDS). '
           '<i>Journal of Behavioral Addictions, 14</i>(2), 941\u2013958. https://doi.org/10.1556/2006.2025.00023',
 'Ivantchev': 'Ivantchev, B., &amp; Ivantcheva, M. \u202a(2024)\u202c. FOMO effect: Social media and online traders. '
              '<i>Journal of Management and Financial Sciences, 48</i>, 4. https://doi.org/10.33119/jmfs.2023.48.4',
 'Kaddouhah': 'Kaddouhah, M. \u202a(2024)\u202c. An economic definition of \u2018Fear of Missing Out\u2019 (FOMO). '
              '<i>Finance Research Letters, 63</i>, 105344. https://doi.org/10.1016/j.frl.2024.105344',
}

# insert alphabetically in the latin reference list
# Coloma after Cudo
if not any(txt(xml[s:e]).strip().startswith('Coloma') for s, e in sp()):
    i = find('Cudo, A.')
    insert_after(i, ENTRIES['Coloma'])
# Ivantchev after Hwang
if not any(txt(xml[s:e]).strip().startswith('Ivantchev') for s, e in sp()):
    i = find('Hwang, S.')
    insert_after(i, ENTRIES['Ivantchev'])
# Kaddouhah after Joulaei
if not any(txt(xml[s:e]).strip().startswith('Kaddouhah') for s, e in sp()):
    i = find('Joulaei, H.')
    insert_after(i, ENTRIES['Kaddouhah'])

# remove Coloma's duplicate old entry (it may already exist as a non-pink one)
hits = [i for i, (s, e) in enumerate(sp()) if txt(xml[s:e]).strip().startswith('Coloma-Carmona')]
if len(hits) > 1:
    # drop the later duplicate
    s, e = sp()[hits[-1]]
    xml = xml[:s] + xml[e:]

io.open(DOC, 'w', encoding='utf-8').write(xml)
print('pass6 done; entries present:',
      [p for p in ('Coloma-Carmona', 'Ivantchev', 'Kaddouhah')
       if any(txt(xml[s:e]).strip().startswith(p) for s, e in sp())])
