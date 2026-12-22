from __future__ import annotations
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from copy import deepcopy
import re, shutil, tempfile
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from lxml import etree

ROOT = Path('/home/user/work/github-latest')
SRC = ROOT / 'raw (source text)/261222-2丨“粤韵潮声 广货传艺”广东民间艺术团交流展演活动（印尼专场）落幕.docx'
OUT = ROOT / 'raw-v2/20261113-羊城晚报-“粤韵潮声 广货传艺”广东民间艺术团交流展演活动（印尼专场）落幕-陈冠臻译.docx'
SOURCE_URL = 'https://github.com/CodingGeoff/ycwb-word-formatter/blob/0458d3f6ec1ca2b34618851a52a9ec3171af02fd/raw%20%28source%20text%29/261222-2%E4%B8%A8%E2%80%9C%E7%B2%A4%E9%9F%B5%E6%BD%AE%E5%A3%B0%20%E5%B9%BF%E8%B4%A7%E4%BC%A0%E8%89%BA%E2%80%9D%E5%B9%BF%E4%B8%9C%E6%B0%91%E9%97%B4%E8%89%BA%E6%9C%AF%E5%9B%A2%E4%BA%A4%E6%B5%81%E5%B1%95%E6%BC%94%E6%B4%BB%E5%8A%A8%EF%BC%88%E5%8D%B0%E5%B0%BC%E4%B8%93%E5%9C%BA%EF%BC%89%E8%90%BD%E5%B9%95.docx'

# Each source title below is copied from the fetched English page title.
SOURCES = {
 'festival': ('Martial Arts, Chinese Opera, Magic: A Chinese Performance at Festival Melawai Ceria 2026 in Jakarta - PR Newswire APAC', 'https://en.prnasia.com/releases/apac/martial-arts-chinese-opera-magic-a-chinese-performance-at-festival-melawai-ceria-2026-in-jakarta-561378.shtml'),
 'jakarta': ('Jakarta Welcomes the New Governor and Vice Governor || Jakarta Smart City', 'https://smartcity.jakarta.go.id/en/blog/jakarta-sambut-gubernur-dan-wakil-gubernur-baru-dki-jakarta/'),
 'hanju': ('Guangdong Hanju Opera Theater | www.chinaservicesinfo.com', 'https://www.chinaservicesinfo.com/s/201708/21/WS5d677a72498ebcb190578f37/guangdong-hanju-opera-theater.html'),
 'hanfu': ('MUSEUM OF ASIAN ART', 'https://museum.um.edu.my/timeless-patterns-exploring-traditional-chinese-hanfu-amp-art-in-the-modern-era'),
 'wushu': ('Wushu museum packs a punch -- china.org.cn', 'http://www.china.org.cn/travel/events_festivals/2009-07/28/content_18220748.htm'),
 'tea': ('Traditional tea processing techniques and associated social practices in China - UNESCO Intangible Cultural Heritage', 'https://ich.unesco.org/en/RL/traditional-tea-processing-techniques-and-associated-social-practices-in-china-01884'),
 'foshan': ('Lingnan intangible cultural heritage at China\'s 15th National Games: Foshan Woodblock New Year Prints | South', 'https://www.newsgd.com/node_d36b0ef83f/599109d0ff.shtml'),
 'foshan2': ('Foshan New Year woodblock paintings on display| Until Nov. 20_EYESHENZHEN', 'https://www.eyeshenzhen.com/content/2018-10/30/content_21180351.htm'),
 'chaozhou': ('Guangdong paper cutting | Cultural Heritage in Focus (4) | GDToday', 'https://www.newsgd.com/node_3c3902cb95/57290c66e2.shtml'),
 'unesco_cut': ('Chinese paper-cut - UNESCO Intangible Cultural Heritage', 'https://ich.unesco.org/en/RL/chinese-paper-cut-00219'),
 'gov_newyear': ('New Year pictures to celebrate Spring Festival', 'https://english.www.gov.cn/news/photos/202301/18/content_WS63c76848c6d0a757729e5c88.html'),
 'beijing_review': ('How Olympic mascot Bing Dwen Dwen came into being—and went viral-- Beijing Review', 'https://www.bjreview.com/Special_Reports/2021/Beijing_2022_Winter_Games/Latest_News/202202/t20220223_800276742.html'),
 'georgia_papercut': ('Chinese Paper Cutting | Robert C. Williams Museum of Papermaking', 'https://paper.gatech.edu/artifact/chinese-paper-cutting'),
 'mrg_chinese': ('Chinese in Indonesia - Minority Rights Group', 'https://minorityrights.org/communities/chinese-3/'),
 'jakpost_guiqiao': ('For RI-born Chinese in Beijing, Independence Day feels like a homecoming - Thu, August 24, 2023 - The Jakarta Post', 'https://www.thejakartapost.com/paper/2023/08/24/for-ri-born-chinese-in-beijing-independence-day-feels-like-a-homecoming.html'),
 'gd_music_contests': ('Win big for competing in Cantonese music creation and performance contests | GDToday', 'https://www.newsgd.com/node_5c070fdd03/3cad85dec7.shtml'),
 'gd_foshan_prints': ('APEC CP | Before newspapers, there were Foshan woodblock prints and Russian lubok | South', 'https://www.newsgd.com/node_d36b0ef83f/87ed72a096.shtml'),
 'gd_heritage': ("Step into Guangdong's timeless cultural heritage | GDToday", 'https://www.newsgd.com/node_1509dfce78/f3c0f17073.shtml'),
 'gd_tour': ('2024 Charming China (Guangdong) Asia Culture Tour to showcase in Jakarta | GDToday', 'https://www.newsgd.com/node_5c070fdd03/7603ce8dfc.shtml'),
 'gd_tea': ('Guangdong tea culture shines in Singapore | GDToday', 'https://www.newsgd.com/node_3c3902cb95/36b7d32be4.shtml'),
 'gd_award': ('Outstanding literature and artworks honored in Guangdong | GDToday', 'https://www.newsgd.com/node_3c3902cb95/89d1b15a33.shtml'),
 'xinhua_exchange': ('London event promotes China-Britain cultural, people-to-people exchanges', 'https://english.news.cn/europe/20260918/c94fc37790b24e5e8f16f78163e649c7/c.html'),
 'xinhua_wushu': ('IOC to evaluate Wushu as Olympic sport after Dakar 2026', 'https://english.news.cn/20240129/fbe5b2c88e9f4e92a47c049a734f8d61/c.html'),
 'sage_wushu': ('Promoting the Chinese martial arts internationally: Is it ‘Kung Fu’ or ‘Wushu’? - Qing-song Han, Marc Theeboom, Dong Zhu, Inge Derom, 2023', 'https://journals.sagepub.com/doi/abs/10.1177/10126902221117973'),
 'scio_peking': ('Peking Opera | english.scio.gov.cn', 'http://english.scio.gov.cn/chinafacts/2017-04/13/content_40612142.htm'),
 'unram_trilingual': ('Academic Discussion on the Implementation of Content and Language Integrated Learning (CLIL) at Budi Luhur Mataram National Trilingual School - Pendidikan Bahasa Inggris', 'https://fkip.unram.ac.id/englishedu/en/2026/02/02/academic-discussion-on-the-implementation-of-content-and-language-integrated-learning-clil-at-budi-luhur-mataram-national-trilingual-school/'),
 'eudl_trilingual': ('The Role of Indonesian Trilingual Schools In Social Integration And Cultural Inheritanic (Based On A Survey Of Chinese Descent Students In The Trilinguan Schools)', 'https://eudl.eu/pdf/10.4108/eai.5-8-2019.2291036'),
 'self_cantonese': ('Win big for competing in Cantonese music creation and performance contests | GDToday', 'https://www.newsgd.com/node_5c070fdd03/3cad85dec7.shtml', '自译'),
 'self_ming_title': ('MUSEUM OF ASIAN ART', 'https://museum.um.edu.my/timeless-patterns-exploring-traditional-chinese-hanfu-amp-art-in-the-modern-era', '自译'),
 'self_hanju_title': ('Guangdong Hanju Opera Theater | www.chinaservicesinfo.com', 'https://www.chinaservicesinfo.com/s/201708/21/WS5d677a72498ebcb190578f37/guangdong-hanju-opera-theater.html', '自译'),
 'olympics_mascot': ('Beijing 2022 Olympic Mascot - Photos and History', 'https://www.olympics.com/en/olympic-games/beijing-2022/mascot'),
 'guangzhou_official': ('Art as a universal language: Guangdong hosts global youth art competition', 'http://www.eguangzhou.gov.cn/gzlatest/content/post_39530.html'),
 'eyeshenzhen_foshan': ('Foshan New Year woodblock paintings on display| Until Nov. 20_EYESHENZHEN', 'https://www.amazingshenzhen.com.cn/content/2018-10/30/content_21180351.htm'),
 'chinaculture_troupe': ('Troupes - Chinaculture.org', 'https://en.chinaculture.org/troupes_8.html'),
}

# Paragraphs are paired source/translation. Comments are anchored only to the exact English term.
PAIRS = [
('12月17日至20日，由广东省文联、羊城晚报报业集团主办的“粤韵潮声 广货传艺”广东民间艺术团交流展演活动（印尼专场）走进雅加达，先后在必利达国民三语学校、2026梅拉瓦伊欢乐节展演，为当地华侨、雅加达市民奉上中国文化大餐。',
 'From December 17th to 20th, the Guangdong Folk Arts Troupe\'s exchange performances in Indonesia, themed "Cantonese Melodies, Guangdong Arts," were held in Jakarta. Organised by the Guangdong Federation of Literary and Art Circles and Yangcheng Evening News Group, the event staged performances at Budi Luhur National Three-Language School and the 2026 Festival Melawai Ceria, offering local Chinese expatriates and Jakarta residents a rich program of Chinese culture.',
 [('Cantonese Melodies, Guangdong Arts','self_cantonese'), ('exchange performances','xinhua_exchange'), ('Jakarta','jakarta'), ('Indonesia','mrg_chinese'), ('Guangdong Federation of Literary and Art Circles','guangzhou_official'), ('local Chinese expatriates','mrg_chinese')]),
('其中，艺术团在梅拉瓦伊欢乐节的展演由印度尼西亚雅加达首都专区副省长拉诺・卡尔诺（Rano Karno）邀约登场。来自广东的十多位艺术家登台献艺，带来汉剧、魔术、武术、传统民乐等特色节目，将鲜活的岭南文化呈现给印尼观众。演出结束后，拉诺・卡尔诺登台与广东艺术家合影留念，并致谢：“感谢你们为雅加达市民带来了精彩演出！”',
 'The troupe was invited to perform at the festival by Rano Karno, Deputy Governor of Jakarta. More than 10 artists from Guangdong took the stage with distinctive acts including Hanju opera, magic, wushu and traditional Chinese music, bringing the vibrant culture of Lingnan to Indonesian audiences. After the performance, Karno joined the Guangdong artists onstage for a group photo and thanked them, saying, "Thank you for bringing Jakarta residents such a wonderful performance!"',
 [('Deputy Governor of Jakarta','jakarta'), ('Hanju opera','hanju'), ('wushu','xinhua_wushu'), ('traditional Chinese music','gd_tour'), ('Lingnan','gd_tour')]),
('在梅拉瓦伊欢乐节展演现场，舞台上好戏接连不断。明制汉服武秀《古今明韵》率先亮相，演员招式利落，一出场就抓住全场目光。紧随其后的是广东汉剧选段《樊梨花》，戏曲唱腔韵味十足，武打场面干脆利落，尽显传统戏曲的张力。广东音乐、魔术、功夫、茶艺、香道、佛山木版年画、潮州剪纸等演出和非遗技艺展示精彩纷呈，台下喝彩声几乎没有停下。',
 'One captivating act followed another at the festival. A martial arts showcase in Ming-style Hanfu, "Ming Elegance Through the Ages," opened the program, with the performers\' crisp movements immediately drawing the audience\'s attention. It was followed by "Fan Lihua," an excerpt from Guangdong Hanju opera, whose rich vocal style and sharp, vigorous fight scenes showcased the dramatic power of traditional Chinese opera. Performances and demonstrations of intangible cultural heritage skills—including Guangdong music, magic, kung fu, tea art, incense appreciation, Foshan New Year woodblock prints and Chaozhou paper-cutting—kept the audience applauding.',
 [('Ming-style Hanfu','hanfu'), ('Ming Elegance Through the Ages','self_ming_title'), ('martial arts showcase','xinhua_wushu'), ('Guangdong Hanju opera','hanju'), ('traditional Chinese opera','scio_peking'), ('Guangdong music','chinaculture_troupe'), ('kung fu','sage_wushu'), ('tea art','gd_tea'), ('incense appreciation','gd_tea'), ('Foshan New Year woodblock prints','eyeshenzhen_foshan'), ('Chaozhou paper-cutting','chaozhou'), ('intangible cultural heritage','unesco_cut')]),
('《雅加达邮报》记者泰迪（Teddy Trilaksono）看完演出后表示，这场表演十分精彩，让雅加达市民有机会感受中国文化的独特魅力，也增进了两国民众之间的理解，有助于两国交往。',
 'After watching the show, Teddy Trilaksono, a reporter for The Jakarta Post, said it was impressive and gave Jakarta residents a chance to experience the distinctive appeal of Chinese culture. He added that it had helped people in the two countries better understand one another and strengthened ties between them.', []),
('此前，广东民间艺术团走进必利达国民三语学校举行展演并开展非遗课堂进校园活动。必利达国民三语学校是雅加达当地颇具影响力的三语学校，长期深耕华文教育，重视中华传统文化传播推广，校内设有广东汉剧海外（印尼）传承推广中心。',
 'Earlier, the Guangdong Folk Arts Troupe visited Budi Luhur National Three-Language School for a performance and classroom activities introducing intangible cultural heritage. The school is a well-regarded trilingual school in Jakarta with a long-standing commitment to Chinese-language education and the promotion of traditional Chinese culture. It also hosts a center dedicated to the transmission and promotion of Guangdong Hanju opera in Indonesia.',
 [('trilingual school','unram_trilingual'), ('Chinese-language education','eudl_trilingual'), ('Guangdong Hanju opera','hanju')]),
('在展演中，该校学生与广东艺术家合唱两国传统歌曲，并登台表演广东汉剧经典选段《卖水》《海舟过关》。参与表演的学生梅尔西（Mersye）对记者说：“中国歌曲旋律优美，能和中国的艺术家合作很荣幸。”',
 'During the event, students from the school sang traditional songs from China and Indonesia with the Guangdong artists and performed two classic excerpts from Guangdong Hanju opera, "Selling Water" and "Crossing the Pass by Sea." Mersye, one of the student performers, told reporters, "Chinese songs have beautiful melodies. It is an honor to perform with the Chinese artists."',
 [('Guangdong Hanju opera','hanju'), ('Selling Water','self_hanju_title'), ('Crossing the Pass by Sea','self_hanju_title')]),
('广东民间艺术团还把潮州剪纸、佛山木版年画等非遗技艺带进课堂，让当地青少年亲自动手体验中国非遗，感受中华优秀传统文化魅力。',
 'The troupe also brought intangible cultural heritage practices such as Chaozhou paper-cutting and Foshan New Year woodblock printing into the classroom, giving local young people the chance to try these traditional Chinese arts themselves and experience the appeal of China\'s outstanding traditional culture.',
 [('Chaozhou paper-cutting','chaozhou'), ('woodblock printing','gd_foshan_prints'), ('Chinese paper-cutting','georgia_papercut'), ('intangible cultural heritage','unesco_cut')]),
('艺术团成员、广州美术学院视觉艺术设计学院院长刘平云告诉记者：“此次来到雅加达，我最大的感受是：对外文化传播，第一要能跨越语言，让对方迅速读懂；第二，文化走出去的关键在双向互动。像我们的剪纸、版画，包括现场画冰墩墩，大家参与性极高，动手就能理解，这比单向讲解有效得多。”',
 'Liu Pingyun, a troupe member and dean of the School of Visual Arts and Design at Guangzhou Academy of Fine Arts, told reporters: "My biggest takeaway from this visit to Jakarta is that cultural outreach must first transcend language barriers so people can quickly understand it. Second, two-way engagement is key to sharing culture with the world. Activities such as paper-cutting, printmaking and drawing Bing Dwen Dwen on the spot drew enthusiastic participation. People understood the art by trying it themselves, which was far more effective than a one-way explanation."',
 [('paper-cutting','georgia_papercut'), ('printmaking','gd_foshan_prints'), ('Bing Dwen Dwen','olympics_mascot'), ('School of Visual Arts and Design','gd_award'), ('Guangzhou Academy of Fine Arts','beijing_review'), ('two-way engagement','xinhua_exchange')]),
]
CREDITS = ['统筹丨蒋铮','文丨记者 曾潇 赵鹏','图丨记者 陈景辉','翻译丨','审校丨']

WNS='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKGREL='http://schemas.openxmlformats.org/package/2006/relationships'
CTNS='http://schemas.openxmlformats.org/package/2006/content-types'

def set_run_font(run, font='Times New Roman', size=12, bold=None):
    run.font.name = font
    run.font.size = Pt(size)
    if bold is not None: run.bold = bold
    rpr=run._element.get_or_add_rPr()
    rf=rpr.rFonts
    if rf is None:
        rf=OxmlElement('w:rFonts'); rpr.insert(0,rf)
    rf.set(qn('w:ascii'), font); rf.set(qn('w:hAnsi'), font); rf.set(qn('w:eastAsia'), '宋体')

def is_cjk_or_ch_punct(ch):
    o=ord(ch)
    return (0x2E80<=o<=0x9FFF or 0xF900<=o<=0xFAFF or 0x3000<=o<=0x303F or 0xFF00<=o<=0xFFEF)

def add_mixed_text(p, text, title=False):
    # Chinese quotation marks are isolated into their own runs with all three font slots set to SimSun.
    quote_chars='“”‘’「」『』'
    i=0
    while i<len(text):
        if text[i] in quote_chars:
            r=p.add_run(text[i]); set_run_font(r,'宋体',12,True if title else None); i+=1; continue
        cjk=is_cjk_or_ch_punct(text[i]); j=i+1
        while j<len(text) and text[j] not in quote_chars and is_cjk_or_ch_punct(text[j])==cjk: j+=1
        r=p.add_run(text[i:j]); set_run_font(r,'宋体' if cjk else 'Times New Roman',12,True if title else None); i=j

ANNOTATED_TERMS=set()
def add_text_with_comments(p, text, anchors, comment_records):
    matches=[]
    for term,key in anchors:
        # Annotate the first occurrence of a terminology item in the article, avoiding repeated boilerplate notes.
        if term in ANNOTATED_TERMS: continue
        pos=text.find(term)
        if pos>=0:
            matches.append((pos,pos+len(term),term,key))
            ANNOTATED_TERMS.add(term)
    matches.sort(key=lambda x:(x[0],x[1]))
    # eliminate accidental overlaps (there should be none)
    last=0
    for start,end,term,key in matches:
        if start<last: continue
        if start>last: add_mixed_text(p,text[last:start])
        cid=len(comment_records)
        marker=OxmlElement('w:commentRangeStart'); marker.set(qn('w:id'),str(cid)); p._p.append(marker)
        r=p.add_run(term); set_run_font(r,'Times New Roman',12)
        marker=OxmlElement('w:commentRangeEnd'); marker.set(qn('w:id'),str(cid)); p._p.append(marker)
        refrun=OxmlElement('w:r'); rpr=OxmlElement('w:rPr'); rstyle=OxmlElement('w:rStyle'); rstyle.set(qn('w:val'),'CommentReference'); rpr.append(rstyle); refrun.append(rpr)
        ref=OxmlElement('w:commentReference'); ref.set(qn('w:id'),str(cid)); refrun.append(ref); p._p.append(refrun)
        comment_records.append((cid,SOURCES.get(key)))
        last=end
    if last<len(text): add_mixed_text(p,text[last:])

def set_para(p, align, indent=False, line=1.5):
    p.alignment=align
    fmt=p.paragraph_format
    fmt.first_line_indent=Pt(24) if indent else Pt(0)
    fmt.space_before=Pt(0); fmt.space_after=Pt(0); fmt.line_spacing=line

def add_hyperlink(paragraph, text, url):
    rid=paragraph.part.relate_to(url,RT.HYPERLINK,is_external=True)
    h=OxmlElement('w:hyperlink'); h.set(qn('r:id'),rid)
    r=OxmlElement('w:r'); rpr=OxmlElement('w:rPr')
    fonts=OxmlElement('w:rFonts'); fonts.set(qn('w:ascii'),'Times New Roman'); fonts.set(qn('w:hAnsi'),'Times New Roman'); fonts.set(qn('w:eastAsia'),'宋体'); rpr.append(fonts)
    sz=OxmlElement('w:sz'); sz.set(qn('w:val'),'24'); rpr.append(sz)
    color=OxmlElement('w:color'); color.set(qn('w:val'),'0563C1'); rpr.append(color)
    underline=OxmlElement('w:u'); underline.set(qn('w:val'),'single'); rpr.append(underline)
    r.append(rpr); t=OxmlElement('w:t'); t.text=text; r.append(t); h.append(r); paragraph._p.append(h)

def build():
    assert SRC.exists(), SRC
    # Read the repository source again so its contents remain the sole basis of translation.
    source_doc=Document(SRC)
    source_paras=[p.text for p in source_doc.paragraphs if p.text.strip()]
    assert len(source_paras)>=12
    OUT.parent.mkdir(parents=True,exist_ok=True)
    doc=Document()
    sec=doc.sections[0]
    sec.top_margin=Pt(72); sec.bottom_margin=Pt(72); sec.left_margin=Pt(72); sec.right_margin=Pt(72)
    style=doc.styles['Normal']; style.font.name='Times New Roman'; style.font.size=Pt(12)
    style._element.rPr.rFonts.set(qn('w:eastAsia'),'宋体')
    comments=[]
    p=doc.add_paragraph(); set_para(p,WD_ALIGN_PARAGRAPH.CENTER)
    add_mixed_text(p,'“粤韵潮声 广货传艺”广东民间艺术团交流展演活动（印尼专场）落幕',True)
    p=doc.add_paragraph(); set_para(p,WD_ALIGN_PARAGRAPH.CENTER)
    r=p.add_run('Guangdong folk arts troupe wraps up Indonesia exchange performances'); set_run_font(r,'Times New Roman',12,True)
    for cn,en,anchors in PAIRS:
        p=doc.add_paragraph(); set_para(p,WD_ALIGN_PARAGRAPH.JUSTIFY,True)
        add_mixed_text(p,cn)
        p=doc.add_paragraph(); set_para(p,WD_ALIGN_PARAGRAPH.JUSTIFY,True)
        add_text_with_comments(p,en,anchors,comments)
    # One blank line before the source's original, untranslated credits, as required by the guide.
    p=doc.add_paragraph(); set_para(p,WD_ALIGN_PARAGRAPH.LEFT)
    for credit in CREDITS:
        p=doc.add_paragraph(); set_para(p,WD_ALIGN_PARAGRAPH.LEFT)
        add_mixed_text(p,credit)
    p=doc.add_paragraph(); set_para(p,WD_ALIGN_PARAGRAPH.LEFT)
    add_hyperlink(p,SOURCE_URL,SOURCE_URL)
    doc.save(OUT)
    patch_comments(OUT,comments)
    print(f'created {OUT}; comments={len(comments)}')

def patch_comments(path, records):
    # Add Word comments and their per-comment clickable title links into the OOXML package.
    with tempfile.TemporaryDirectory() as td:
        td=Path(td); ztmp=td/'patched.docx'
        with ZipFile(path) as zin:
            files={n:zin.read(n) for n in zin.namelist()}
        ns={'w':WNS,'r':RNS,'rel':PKGREL,'ct':CTNS}
        root=etree.Element('{%s}comments'%WNS,nsmap={'w':WNS,'r':RNS})
        relroot=etree.Element('{%s}Relationships'%PKGREL,nsmap={None:PKGREL})
        next_rel=1
        for cid,source in records:
            c=etree.SubElement(root,'{%s}comment'%WNS)
            c.set('{%s}id'%WNS,str(cid)); c.set('{%s}author'%WNS,'臻'); c.set('{%s}initials'%WNS,'臻')
            p=etree.SubElement(c,'{%s}p'%WNS)
            ppr=etree.SubElement(p,'{%s}pPr'%WNS)
            pstyle=etree.SubElement(ppr,'{%s}pStyle'%WNS); pstyle.set('{%s}val'%WNS,'CommentText')
            if source is None:
                run=etree.SubElement(p,'{%s}r'%WNS); rpr=etree.SubElement(run,'{%s}rPr'%WNS)
                sz=etree.SubElement(rpr,'{%s}sz'%WNS); sz.set('{%s}val'%WNS,'21')
                t=etree.SubElement(run,'{%s}t'%WNS); t.text='自译'
            else:
                title,url,*suffix=source
                rid=f'rId{next_rel}'; next_rel+=1
                rel=etree.SubElement(relroot,'{%s}Relationship'%PKGREL)
                rel.set('Id',rid); rel.set('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'); rel.set('Target',url); rel.set('TargetMode','External')
                h=etree.SubElement(p,'{%s}hyperlink'%WNS); h.set('{%s}id'%RNS,rid); h.set('{%s}history'%WNS,'1')
                run=etree.SubElement(h,'{%s}r'%WNS); rpr=etree.SubElement(run,'{%s}rPr'%WNS)
                rstyle=etree.SubElement(rpr,'{%s}rStyle'%WNS); rstyle.set('{%s}val'%WNS,'Hyperlink')
                color=etree.SubElement(rpr,'{%s}color'%WNS); color.set('{%s}val'%WNS,'0563C1')
                underline=etree.SubElement(rpr,'{%s}u'%WNS); underline.set('{%s}val'%WNS,'single')
                sz=etree.SubElement(rpr,'{%s}sz'%WNS); sz.set('{%s}val'%WNS,'21')
                fonts=etree.SubElement(rpr,'{%s}rFonts'%WNS)
                for key in ('ascii','hAnsi','eastAsia'): fonts.set('{%s}%s'%(WNS,key),'Times New Roman')
                t=etree.SubElement(run,'{%s}t'%WNS); t.text=title
                if suffix and suffix[0]:
                    note=etree.SubElement(p,'{%s}r'%WNS); notepr=etree.SubElement(note,'{%s}rPr'%WNS)
                    notesz=etree.SubElement(notepr,'{%s}sz'%WNS); notesz.set('{%s}val'%WNS,'21')
                    notet=etree.SubElement(note,'{%s}t'%WNS); notet.text=suffix[0]
        files['word/comments.xml']=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
        files['word/_rels/comments.xml.rels']=etree.tostring(relroot,xml_declaration=True,encoding='UTF-8',standalone=True)
        # Relationship from main document to comments part.
        rpath='word/_rels/document.xml.rels'
        rr=etree.fromstring(files[rpath])
        ids=[int(x.get('Id','rId0')[3:]) for x in rr if x.get('Id','').startswith('rId') and x.get('Id','')[3:].isdigit()]
        rid=f'rId{max(ids+[0])+1}'
        rel=etree.SubElement(rr,'{%s}Relationship'%PKGREL)
        rel.set('Id',rid); rel.set('Type','http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'); rel.set('Target','comments.xml')
        files[rpath]=etree.tostring(rr,xml_declaration=True,encoding='UTF-8',standalone=True)
        # Content type override.
        cp=etree.fromstring(files['[Content_Types].xml'])
        override=etree.SubElement(cp,'{%s}Override'%CTNS)
        override.set('PartName','/word/comments.xml'); override.set('ContentType','application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml')
        files['[Content_Types].xml']=etree.tostring(cp,xml_declaration=True,encoding='UTF-8',standalone=True)
        with ZipFile(ztmp,'w',ZIP_DEFLATED) as zout:
            for name,data in files.items(): zout.writestr(name,data)
        shutil.copy2(ztmp,path)

if __name__=='__main__': build()
