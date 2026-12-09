# -*- coding: utf-8 -*-
"""Pass 5: replace the two unverifiable prior-study paragraphs (p389 Charles &
Kasilingam 2022; p390 An et al. 2021) with verified recent evidence, add FOMO
sources (p348), add their APA entries, adjust TOC tail order/page numbers."""
import re, io

DOC = '/tmp/v40x/word/document.xml'
xml = io.open(DOC, encoding='utf-8').read()
PR = re.compile(r'<w:p\b[^>]*?/>|<w:p\b.*?</w:p>', re.S)

def sp():
    return [(m.start(), m.end()) for m in PR.finditer(xml)]

def txt(p):
    return ''.join(re.findall(r'<w:t(?:\s[^>]*)?>(.*?)</w:t>', p, re.S))

def find_idx(start_text, lo=0):
    for i, (s, e) in enumerate(sp()):
        t = txt(xml[s:e])
        if i >= lo and start_text in t:
            return i
    raise KeyError(start_text)

def set_para_text(idx, new, keep_pink=True):
    """Rewrite paragraph text in first run, drop other text runs, keep footnote/comment runs."""
    global xml
    s, e = sp()[idx]
    p = xml[s:e]
    pr = re.search(r'<w:pPr>.*?</w:pPr>', p, re.S).group(0)
    # keep the first text run's rPr as template
    m = re.search(r'<w:r>\s*(<w:rPr>.*?</w:rPr>)\s*<w:t(?:\s[^>]*)?>.*?</w:t></w:r>', p, re.S)
    rpr = m.group(1)
    if keep_pink and 'w:fill=' not in rpr:
        rpr = rpr.replace('</w:rPr>', '<w:shd w:val="clear" w:color="auto" w:fill="F4B6C2" /></w:rPr>')
    # preserve comment ranges / bookmarks / footnote refs order: rebuild text runs
    # collect structural markers to keep
    foots = re.findall(r'<w:r><w:rPr><w:rStyle w:val="FootnoteReference" /></w:rPr><w:footnoteReference w:id="\d+" /></w:r>', p)
    newp = '<w:p>' + pr
    for cr in re.findall(r'<w:commentRangeStart w:id="\d+" />', p):
        newp += cr
    for bm in re.findall(r'<w:bookmarkStart w:id="\d+" w:name="[^"]*" />', p):
        newp += bm
    # first segment keeps text, footnotes appended after their position is lost -> keep all at end
    newp += '<w:r>' + rpr + '<w:t xml:space="preserve">' + new + '</w:t></w:r>'
    for f in foots:
        newp += f
    for ce in re.findall(r'<w:commentRangeEnd w:id="\d+" />', p):
        newp += ce
    for crf in re.findall(r'<w:r><w:rPr><w:rStyle w:val="CommentReference" /></w:rPr><w:commentReference w:id="\d+" /></w:r>', p):
        newp += crf
    for be in re.findall(r'<w:bookmarkEnd w:id="\d+" />', p):
        newp += be
    newp += '</w:p>'
    xml = xml[:s] + newp + xml[e:]

# ---------- 1. p389 (Charles & Kasilingam 2022) -> Coloma-Carmona 2025 (verified, adjacent)
i = find_idx('(چارلز و کاسیلینگام، ۲۰۲۲)')
set_para_text(i,
 '(کولوما-کارمونا و همکاران، ۲۰۲۵) مقیاس اختلال معامله\u200cگری (Trading Disorder Scale) را در نمونه\u200cای از ۴۰۳ معامله\u200cگر غیرحرفه\u200cای اسپانیایی\u200cزبان طراحی و اعتباریابی کردند. یافته کلیدی آنان این بود که رفتارهای معامله\u200cگری مشکل\u200cساز به\u200cصورت یک پیوستار درجه\u200cبندی می\u200cشوند: ۷۲٫۲٪ بدون نشانه، ۱۷٫۶٪ در سطح پرخطر و ۱۰٫۲٪ در سطح اختلال\u200cگونه قرار گرفتند. یکی از مؤلفه\u200cهای این مقیاس، اقدام به معامله برای فرار از پریشانی هیجانی است. این مطالعه برای پژوهش حاضر دو کارکرد دارد: نخست، نشان می\u200cدهد رفتار معاملاتی پرخطر را می\u200cتوان به\u200cصورت پیوستاری و متمایز از پیامدهای بالینی سنجید؛ دوم، بیان\u200cگر آن است که پریشانی هیجانی یکی از مؤلفه\u200cهای تجربی این سازه است. بااین\u200cحال، مطالعه\u200cی یادشده در مورد اضطراب صفتی، طرحواره\u200cهای ناسازگار اولیه یا نمره\u200cی GL-RTS شواهدی فراهم نمی\u200cکند.')

# ---------- 2. p390 (An et al. 2021, unverifiable) -> Safitri 2025
i = find_idx('(آن و همکاران، ۲۰۲۱)')
set_para_text(i,
 '(سافیتری و همکاران، ۲۰۲۵) در پیمایشی با ۳۰۰ سرمایه\u200cگذار خرد در بازار سهام اندونزی، یک مدل معادلات ساختاری آزمودند و رابطه\u200cی اضطراب را با تصمیم سرمایه\u200cگذاری و با تحمل ریسک گزارش کردند. در این مطالعه، اضطراب با تصمیم سرمایه\u200cگذاری رابطه\u200cی منفی و با تحمل ریسک نیز رابطه\u200cی منفی داشت و تحمل ریسک نقش میانجی را ایفا کرد. نکته\u200cی روش\u200cشناختی مهم برای پژوهش حاضر این است که جامعه\u200cی آن، سرمایه\u200cگذاران خرد (نه معامله\u200cگران حرفه\u200cای و نه نمونه\u200cی ایرانی) و پیامد آن، تصمیم اعلام\u200cشده\u200cی خرید یا فروش است، نه نمره\u200cی GL-RTS. همچنین جهت رابطه در آن مطالعه منفی است، در حالی که در پژوهش حاضر رابطه\u200cی اضطراب صفتی با نمره\u200cی رفتار مالی پرخطر مثبت بود؛ بنابراین این مطالعه در ردیف شواهد ناهم\u200cسو و بافت\u200cوابسته گزارش می\u200cشود، نه شاهد تأییدکننده.')

# ---------- 3. p348 (FOMO paragraph, footnote 646 "Orr & Schumacher") -> verified FOMO sources
i = find_idx('این گروه جدید، گسترده و متنوع از معامله')
p = xml[sp()[i][0]:sp()[i][1]]
FN_ORR = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference" /></w:rPr><w:footnoteReference w:id="646" /></w:r>'
assert FN_ORR in p

# textual fix: replace the citation parenthetical + "اور و شوماخر" (no ref exists) while
# keeping the existing footnote pointer on the first new source.
OLD_CIT = '\u202b(اور و شوماخر، ۲۰۲۳)'
NEW_CIT = '\u202b(ایتوانچف و ایتوانچوا، ۲۰۲۴؛ کدوحه، ۲۰۲۴)'
p2 = p.replace(OLD_CIT, NEW_CIT)
assert p2 != p
# append a cautious qualification before the final "این تمایل ..." sentence
tail = 'این تمایل به همراهی با جمع، با رفتار گله\u200cای پیوند نزدیکی دارد.'
assert tail in p2
p2 = p2.replace(tail,
 'این تمایل به همراهی با جمع، با رفتار گله\u200cای پیوند نزدیکی دارد. شواهد اخیر درباره\u200cی این سازوکار بیشتر بر تحلیل نظری و مدل\u200cسازی تصمیم استوار است: در تعریفی اقتصاد\u2013تصمیمی، ترس از دست دادن فرصت به\u200cعنوان حالتی صورت\u200cبندی می\u200cشود که مطلوبیت گزینه\u200cها را بر پایه\u200cی پشیمانی پیش\u200cبینی\u200cشده و رفتار دیگران در گروه مرجع بازسازی می\u200cکند \u202b(کدوحه، ۲۰۲۴)\u202c، و مروری دیگر سازوکار اثر آن را در معامله\u200cگران برخط و از طریق رسانه\u200cهای اجتماعی تحلیل می\u200cکند \u202b(ایتوانچف و ایتوانچوا، ۲۰۲۴)\u202c. این منابع سازه و سازوکار را صورت\u200cبندی می\u200cکنند، اما شاهد تجربی درباره\u200cی معامله\u200cگران ایرانی یا رابطه\u200cی آن با نمره\u200cی GL-RTS نیستند.')
xml = xml[:sp()[i][0]] + p2 + xml[sp()[i][1]:]

io.open(DOC, 'w', encoding='utf-8').write(xml)
print('pass5 text done')
