from pathlib import Path
from zipfile import ZipFile
from lxml import etree
from docx import Document
from urllib.parse import urlparse
import re, sys

ROOT=Path(__file__).resolve().parent.parent
SRC=ROOT/'raw (source text)/261222-2丨“粤韵潮声 广货传艺”广东民间艺术团交流展演活动（印尼专场）落幕.docx'
OUT=ROOT/'raw-v2/20261113-羊城晚报-“粤韵潮声 广货传艺”广东民间艺术团交流展演活动（印尼专场）落幕-陈冠臻译.docx'
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'; R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; PKG='http://schemas.openxmlformats.org/package/2006/relationships'

def fail(msg): raise AssertionError(msg)

def registered_domain(host):
    host=(host or '').lower().removeprefix('www.')
    labels=host.split('.')
    common_two_part_suffixes={'com.cn','gov.cn','org.cn','net.cn','edu.cn','co.uk','org.uk','gov.uk','com.au','net.au','org.au','co.jp','com.sg','com.hk','com.tw','com.my','co.id','com.id'}
    if len(labels)>=3 and '.'.join(labels[-2:]) in common_two_part_suffixes:
        return '.'.join(labels[-3:])
    return '.'.join(labels[-2:]) if len(labels)>=2 else host

def main():
    src=Document(SRC); doc=Document(OUT)
    src_nonempty=[p.text for p in src.paragraphs if p.text.strip()]
    ps=doc.paragraphs
    assert len(src_nonempty)==14, f'Unexpected source nonempty paragraph count: {len(src_nonempty)}'
    assert len(ps)==25, f'Unexpected output paragraph count {len(ps)}'
    assert ps[0].text=='“粤韵潮声 广货传艺”广东民间艺术团交流展演活动（印尼专场）落幕'
    assert ps[1].text=='Guangdong folk arts troupe wraps up Indonesia exchange performances'
    # Every original body paragraph appears in order, alternating with an English translation.
    cn_source=src_nonempty[1:9]
    cn_output=[ps[i].text for i in range(2,18,2)]
    assert cn_source==cn_output, 'Source body paragraphs are not reproduced exactly/in order'
    en_output=[ps[i].text for i in range(3,18,2)]
    assert len(en_output)==8 and all(x.strip() for x in en_output)
    assert ps[18].text==''
    assert [p.text for p in ps[19:24]]==['统筹丨蒋铮','文丨记者 曾潇 赵鹏','图丨记者 陈景辉','翻译丨','审校丨']
    assert ps[24].text.startswith('https://github.com/CodingGeoff/ycwb-word-formatter/blob/0458d3f6')
    # Formatting: title centered and bold; body justified, 24 pt first-line indent, 1.5 spacing; all 12 pt.
    for i in (0,1):
        p=ps[i]
        assert p.alignment==1, f'title {i} not centered'
        assert all(r.bold for r in p.runs if r.text.strip()), f'title {i} has non-bold text'
        assert all(r.font.size and r.font.size.pt==12 for r in p.runs if r.text.strip()), f'title {i} size mismatch'
    for i in range(2,18):
        p=ps[i]
        assert p.alignment==3, f'body paragraph {i} not justified'
        assert p.paragraph_format.first_line_indent and round(p.paragraph_format.first_line_indent.pt)==24, f'paragraph {i} indent mismatch'
        assert abs(p.paragraph_format.line_spacing-1.5)<0.001, f'paragraph {i} line spacing mismatch'
        assert all(r.font.size and r.font.size.pt==12 for r in p.runs if r.text.strip()), f'paragraph {i} size mismatch'
    # ASCII straight quotes/apostrophes only in the English title and body.
    english='\n'.join([ps[1].text]+en_output)
    assert not any(c in english for c in '“”‘’'), 'Curly quotation/apostrophe detected in English'
    # Chinese quote marks in Chinese body must each be isolated in a run with SimSun in all font slots.
    quote_chars='“”‘’'
    for i in [0,*range(2,18,2)]:
        for run in ps[i].runs:
            if run.text in quote_chars:
                rf=run._element.rPr.rFonts
                assert rf is not None
                assert all(rf.get('{%s}%s'%(W,k))=='宋体' for k in ('ascii','hAnsi','eastAsia')), f'Chinese quote font mismatch in paragraph {i}'
    with ZipFile(OUT) as z:
        names=set(z.namelist()); assert 'word/comments.xml' in names
        docxml=etree.fromstring(z.read('word/document.xml'))
        cxml=etree.fromstring(z.read('word/comments.xml'))
        relxml=etree.fromstring(z.read('word/_rels/document.xml.rels'))
        crelxml=etree.fromstring(z.read('word/_rels/comments.xml.rels'))
        ct=etree.fromstring(z.read('[Content_Types].xml'))
        comments=cxml.findall('{%s}comment'%W)
        assert len(comments)>=30, f'Expected 30+ terminology comments, got {len(comments)}'
        assert all(c.get('{%s}author'%W)=='臻' for c in comments), 'Comment author mismatch'
        doc_rel={r.get('Id'):r.get('Target') for r in relxml}
        c_rel={r.get('Id'):r.get('Target') for r in crelxml}
        c_rel_mode={r.get('Id'):r.get('TargetMode') for r in crelxml}
        doc_comments_rel=[r for r in relxml if r.get('Type','').endswith('/comments')]
        assert len(doc_comments_rel)==1
        links=[]; anchors=[]
        for c in comments:
            cid=c.get('{%s}id'%W)
            # recover precise text enclosed by comment range markers
            for p in docxml.findall('.//{%s}p'%W):
                active=False; buf=''
                for child in p:
                    if child.tag=='{%s}commentRangeStart'%W and child.get('{%s}id'%W)==cid:
                        active=True; continue
                    if child.tag=='{%s}commentRangeEnd'%W and child.get('{%s}id'%W)==cid:
                        active=False; anchors.append(buf); break
                    if active:
                        buf+=''.join(child.itertext())
            assert anchors, f'No anchored range for comment {cid}'
            for h in c.findall('.//{%s}hyperlink'%W):
                relid=h.get('{%s}id'%R); assert relid in c_rel
                assert c_rel_mode.get(relid)=='External', f'Comment link {relid} is not an external clickable hyperlink'
                title=''.join(h.itertext()); assert title.strip(), f'Comment link {relid} has no visible title'
                assert h.find('.//{%s}color'%W) is not None and h.find('.//{%s}u'%W) is not None, f'Comment link {relid} is not visibly styled as a hyperlink'
                links.append((title,c_rel[relid]))
        assert len(anchors)==len(comments), 'Comment ranges and comments do not match'
        # Every comment, including the four self-translation notes, must contain a clickable source-title link.
        assert all(c.find('.//{%s}hyperlink'%W) is not None for c in comments), 'Every terminology comment must have a clickable source link'
        assert all(a and a[0].isalnum() and a[-1].isalnum() for a in anchors), f'Anchor includes punctuation: {anchors}'
        assert len(links)>=25, f'Expected 25+ linked source pages, got {len(links)}'
        unique_urls={url for _,url in links}
        domains={registered_domain(urlparse(url).hostname) for _,url in links}
        assert len(unique_urls)>=23, f'Expected 23+ distinct source pages, got {len(unique_urls)}'
        assert len(domains)>=29, f'Expected at least 29 distinct registered English websites for 34 comments, got {len(domains)}: {domains}'
        assert any('UNESCO' in title for title,_ in links)
        assert any('Guangdong Paper Cutting' in title for title,_ in links)
        # Main source URL must be a real external hyperlink in the document part.
        ext=[r.get('Target') for r in relxml if r.get('Type','').endswith('/hyperlink')]
        assert any(x==ps[24].text for x in ext), 'Original-source link not clickable'
        # Correct comments content-type override and all comments preserve 10.5pt.
        assert any(x.get('PartName')=='/word/comments.xml' for x in ct)
        for c in comments:
            sizes=c.findall('.//{%s}sz'%W)
            assert sizes and all(s.get('{%s}val'%W)=='21' for s in sizes), 'Comment font size is not 10.5pt'
    # Confirm relevant file remains a valid readable OOXML Word file.
    assert OUT.stat().st_size>9000
    print('QA PASS')
    print(f'- Source body paragraphs matched exactly: {len(cn_source)}')
    print(f'- English body paragraphs present: {len(en_output)}')
    print(f'- Terminology comments: {len(comments)} (authors 臻; 10.5 pt)')
    print(f'- Linked English source pages: {len(links)} across {len(domains)} distinct registered domains')
    print(f'- Comment anchors checked: {len(anchors)}; Chinese quote runs checked')
    print(f'- Typography, paragraph layout, credits and clickable repository source link checked')

if __name__=='__main__': main()
