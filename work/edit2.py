# -*- coding: utf-8 -*-
"""Pass 2: TOC rebuild, heading style fixes, limitations section, reference list
fixes (remove unverified, add verified), footnotes 95/96 text, appendix before refs."""
import re, io

DOC = '/tmp/v40x/word/document.xml'
FN = '/tmp/v40x/word/footnotes.xml'
xml = io.open(DOC, encoding='utf-8').read()
PR = re.compile(r'<w:p\b[^>]*?/>|<w:p\b.*?</w:p>', re.S)

def t_of(p):
    return ''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', p, re.S))

def apply(idx, old, new, count=1):
    global xml
    sp = [(m.start(), m.end()) for m in PR.finditer(xml)]
    s, e = sp[idx]
    p = xml[s:e]
    assert p.count(old) == count, (idx, p.count(old), old[:50])
    xml = xml[:s] + p.replace(old, new) + xml[e:]


def replace_para_text(idx, new):
    global xml
    sp = [(m.start(), m.end()) for m in PR.finditer(xml)]
    s, e = sp[idx]
    p = xml[s:e]
    pr = re.search(r'<w:pPr>.*?</w:pPr>', p, re.S).group(0)
    rpr = re.search(r'<w:r>\s*<w:rPr>.*?</w:rPr>', p, re.S).group(0)[len('<w:r>'):]
    xml = xml[:s] + '<w:p>' + pr + '<w:r>' + rpr + '<w:t xml:space="preserve">' + new + '</w:t></w:r></w:p>' + xml[e:]

def ptext(idx):
    sp = [(m.start(), m.end()) for m in PR.finditer(xml)]
    return t_of(xml[sp[idx][0]:sp[idx][1]])

# ---------- 1. TOC: remove the stray leading digit left in the entry text
# (page numbers themselves are fields; settings gets updateFields so Word refreshes them)
sp = [(m.start(), m.end()) for m in PR.finditer(xml)]
s0, e0 = sp[101]
p0 = xml[s0:e0]
stray = '<w:r w:rsidR="00B07A9A" w:rsidRPr="00961E0F"><w:rPr><w:rStyle w:val="Hyperlink" /><w:rFonts w:ascii="B Nazanin" w:hAnsi="B Nazanin" /><w:noProof /></w:rPr><w:t>8</w:t></w:r>'
assert p0.count(stray) == 1
xml = xml[:s0] + p0.replace(stray, '') + xml[e0:]

# ---------- 2. Ch5 heading style repairs (971-975 are body paragraphs styled Heading2)
sp = [(m.start(), m.end()) for m in PR.finditer(xml)]
for i in (971, 972, 973, 974, 975):
    s, e = sp[i]
    p = xml[s:e]
    p2 = p.replace('<w:pStyle w:val="Heading2" />', '')
    # ensure a normal style with justified body formatting
    p2 = p2.replace('<w:pPr>', '<w:pPr><w:pStyle w:val="Normal" />', 1) if '<w:pStyle' not in p2 else p2
    xml = xml[:s] + p2 + xml[e:]

# ---------- 3. Rebuild §5-4 limitations body (979 heading, 980 single stray paragraph)
LIMIT = (
 'پژوهش حاضر محدودیت\u200cهایی دارد که تعمیم نتیجه\u200cها را محدود می\u200cکند. نخست، طرح پژوهش مقطعی است؛ '
 'بنابراین روابط گزارش\u200cشده هم\u200cتغییری\u200cاند و ترتیب زمانی اضطراب، طرحواره\u200cها و رفتار مالی از داده\u200cها '
 'قابل استنتاج نیست. دوم، نمونه با روش در دسترس و گلوله\u200cبرفی گردآوری شد و به معامله\u200cگران حقیقی بازارهای '
 'مالی ایران محدود است؛ این نمونه نماینده\u200cی همه\u200cی سرمایه\u200cگذاران نیست و سوگیری خودانتخابی در آن محتمل است. '
 'سوم، حجم نمونه ۱۸۵ نفر برای مدل\u200cسازی معادلات ساختاری با تعداد پارامترهای آزاد کم است؛ '
 'به همین دلیل تحلیل مسیر با متغیرهای مشاهده\u200cشده به\u200cصورت تکمیلی و با احتیاط تفسیر شد. '
 'چهارم، همه\u200cی متغیرها با خودگزارشی سنجیده شدند؛ این امر احتمال سهم واریانس روش مشترک و '
 'سبک پاسخ\u200cدهی را باقی می\u200cگذارد و رابطه\u200cی گزارش\u200cشده را می\u200cتواند تا حدی متورم کند. '
 'پنجم، پیامد پژوهش با مقیاس GL-RTS عملیاتی شد؛ این مقیاس تحمل ریسک مالی را می\u200cسنجد و '
 'معادل ثبت رفتار واقعی معاملات نیست، بنابراین نتیجه\u200cها درباره\u200cی \u00abنمره\u00bb رفتار مالی پرخطر است، '
 'نه درباره\u200cی زیان یا رفتار ثبت\u200cشده\u200cی معامله\u200cگران. ششم، نمره\u200cی کل طرحواره\u200cها به\u200cکار رفت و '
 'تحلیل در سطح حوزه یا طرحواره\u200cی خاص انجام نشد؛ در نتیجه نمی\u200cتوان گفت کدام طرحواره رابطه را حمل می\u200cکند. '
 'هفتم، متغیرهای مهم دیگر مانند سواد مالی، سابقه\u200cی معامله\u200cگری، حجم سرمایه و شرایط بازار '
 'در مدل به\u200cعنوان تعدیل\u200cگر وارد نشدند. هشتم، شواهد تجربی مستقیم درباره\u200cی همین سه متغیر در '
 'معامله\u200cگران ایرانی در دسترس نبود؛ مقایسه\u200cی انجام\u200cشده در فصل پنجم عمدتاً بر مطالعاتی تکیه دارد '
 'که جامعه یا پیامد آن\u200cها با پژوهش حاضر یکسان نیست و در متن همین تفاوت\u200cها مشخص شده است.'
)
replace_para_text(980, LIMIT)

# ---------- 4. Reference list changes
# remove An et al. 2021 and Auer & Schumacher 2023 (paragraphs hold only that reference)
def drop_para(expect):
    global xml
    sp = [(m.start(), m.end()) for m in PR.finditer(xml)]
    hits = [i for i, (s, e) in enumerate(sp) if expect in t_of(xml[s:e])]
    assert len(hits) == 1, (expect, hits)
    s, e = sp[hits[0]]
    xml = xml[:s] + xml[e:]

drop_para('An, H., Li, M.')
drop_para('Auer, B. R.')
drop_para('Charles, V.')

# add Witry et al. 2025 (append after Vieira entry) and Zugman 2023
def dup_para_as(idx, new_text):
    """clone paragraph formatting of paragraph idx with a single run of new_text."""
    global xml
    sp = [(m.start(), m.end()) for m in PR.finditer(xml)]
    s, e = sp[idx]
    p = xml[s:e]
    pr = re.search(r'<w:pPr>.*?</w:pPr>', p, re.S).group(0)
    rpr = re.search(r'<w:r>\s*<w:rPr>.*?</w:rPr>', p, re.S).group(0)
    rpr = rpr[len('<w:r>'):]
    newp = '<w:p>' + pr + '<w:r>' + rpr + '<w:t xml:space="preserve">' + new_text + '</w:t></w:r></w:p>'
    return newp, s

WITRY = ('Witry, M., Schulze, M., Braun, N., Rohner, H., Weller, J. M., M\u00fcller, P., Philipsen, A., &amp; K\u00f6lle, M. '
         '\u202a(2025)\u202c. ADHD traits and financial decision making in stock trading. '
         '<i>Scientific Reports, 15</i>, 32011. https://doi.org/10.1038/s41598-025-17467-3')
ZUGMAN = ('Zugman, A., Jett, L., Antonacci, C., Winkler, A. M., &amp; Pine, D. S. \u202a(2023)\u202c. '
          'A systematic review and meta-analysis of resting-state fMRI in anxiety disorders: Need for '
          'data-driven approaches. <i>Journal of Anxiety Disorders, 99</i>, 102773. '
          'https://doi.org/10.1016/j.janxdis.2023.102773')
MILLER = ('Miller, M. L., &amp; McGuire, J. F. \u202a(2023)\u202c. Targeting intolerance of uncertainty in treatment: '
          'A meta-analysis of therapeutic effects, treatment moderators, and underlying mechanisms. '
          '<i>Journal of Affective Disorders, 341</i>, 283\u2013295. https://doi.org/10.1016/j.jad.2023.08.132')
AKBARI = ('Akbari, M., Seydavi, M., Babaeifard, M., Firoozabadi, A., &amp; Asmundson, G. J. G. '
          '\u202a(2026)\u202c. A hierarchical uncertainty framework of anxiety: A meta-analytic structural '
          'equation modeling study. <i>Clinical Psychology Review, 128</i>, 102773. '
          'https://doi.org/10.1016/j.cpr.2026.102773')
VIEIRA = ('Vieira, C., Kuss, D. J., &amp; Griffiths, M. D. \u202a(2023)\u202c. Early maladaptive schemas and '
          'behavioural addictions: A systematic literature review. <i>Clinical Psychology Review, 105</i>, '
          '102340. https://doi.org/10.1016/j.cpr.2023.102340')
BERN = ('Bernaola, D. M. V., Willows, G. D., &amp; West, D. \u202a(2021)\u202c. The relevance of anger, anxiety, '
        'gender and race in investment decisions. <i>Mind &amp; Society, 20</i>, 1\u201321. '
        'https://doi.org/10.1007/s11299-020-00263-z')
SAFITRI = ('Safitri, H., Giriati, G., &amp; Wendy, W. \u202a(2025)\u202c. Socio-psychological effect in '
           'investment decision-making mediated by risk tolerance. <i>Journal of Information Systems '
           'Engineering and Management, 10</i>(49s), 461\u2013474. https://doi.org/10.52783/jisem.v10i49s.9897')

# insert new entries after Vieira (now index shifts after three drops)
sp = [(m.start(), m.end()) for m in PR.finditer(xml)]
vieira_idx = next(i for i, (s, e) in enumerate(sp) if 'Vieira, C., Kuss' in t_of(xml[s:e]))
ins = []
for txt in (WITRY, ZUGMAN, MILLER, AKBARI):
    p, s = dup_para_as(vieira_idx, txt)
    ins.append((s, p))
for s, p in sorted(ins, reverse=True):
    xml = xml[:s] + p + xml[s:]

# normalise Vieira/Bernaola/Safitri entries to verified metadata
def replace_para_text(idx, new):
    global xml
    sp = [(m.start(), m.end()) for m in PR.finditer(xml)]
    s, e = sp[idx]
    p = xml[s:e]
    pr = re.search(r'<w:pPr>.*?</w:pPr>', p, re.S).group(0)
    rpr = re.search(r'<w:r>\s*<w:rPr>.*?</w:rPr>', p, re.S).group(0)[len('<w:r>'):]
    xml = xml[:s] + '<w:p>' + pr + '<w:r>' + rpr + '<w:t xml:space="preserve">' + new + '</w:t></w:r></w:p>' + xml[e:]

for key, new in (('Vieira, C.', VIEIRA), ('Bernaola, D. M. V.', BERN), ('Safitri, H.', SAFITRI)):
    sp = [(m.start(), m.end()) for m in PR.finditer(xml)]
    idx = next(i for i, (s, e) in enumerate(sp) if key in t_of(xml[s:e]))
    replace_para_text(idx, new)

io.open(DOC, 'w', encoding='utf-8').write(xml)

# ---------- 5. footnotes 95/96 text
fn = io.open(FN, encoding='utf-8').read()
fn = fn.replace('<ns0:t> An et al.</ns0:t>', '<ns0:t> Witry et al.</ns0:t>')
fn = fn.replace('<ns0:t> Charles &amp; Kasilingam</ns0:t>', '<ns0:t> Safitri et al.</ns0:t>')
io.open(FN, 'w', encoding='utf-8').write(fn)
print('pass2 done')
