# -*- coding: utf-8 -*-
"""在 ABSTRACT 节与正文节之间插入目录节：目 录标题 + TOC 域 + 独立分节（无页眉页码）。"""
import copy
import re
import sys
from pathlib import Path

from oxml_io import make, parse_docx_xml, qn, serialize_xml, update_docx_xmls

TARGET = Path(sys.argv[1])
doc_root, doc_ns = parse_docx_xml(TARGET, 'word/document.xml')
body = doc_root.find(qn('w:body'))


def para_text(p):
    return ''.join(t.text or '' for t in p.iter(qn('w:t')))


def insert_before(parent, target_el, new_el):
    idx = list(parent).index(target_el)
    parent.insert(idx, new_el)


paras = list(body.findall(qn('w:p')))
ch1 = [p for p in paras if re.match(r'^第1章\s', para_text(p))]
assert len(ch1) == 1, '未找到第1章标题'
p_ch1 = ch1[0]
assert not any('TOC \\o' in (t.text or '') for t in body.iter(qn('w:instrText'))), 'TOC already exists'

# ---- 1. 目录标题段（黑体 16pt 加粗居中，段前后 1 行 326 twip，不进目录） ----
p_title = make('w:p')
pPr = make('w:pPr')
pPr.append(make('w:spacing', {'w:before': '326', 'w:after': '326'}))
pPr.append(make('w:ind', {'w:firstLine': '0', 'w:firstLineChars': '0'}))
pPr.append(make('w:jc', {'w:val': 'center'}))
p_title.append(pPr)
r = make('w:r')
rPr = make('w:rPr')
rPr.append(make('w:rFonts', {'w:ascii': 'Times New Roman', 'w:hAnsi': 'Times New Roman', 'w:eastAsia': '黑体'}))
rPr.append(make('w:b'))
rPr.append(make('w:bCs'))
rPr.append(make('w:sz', {'w:val': '32'}))
rPr.append(make('w:szCs', {'w:val': '32'}))
r.append(rPr)
t = make('w:t')
t.text = '目  录'
r.append(t)
p_title.append(r)

# ---- 2. TOC 域段（dirty=true，打开时自动更新） ----
p_toc = make('w:p')
pPr2 = make('w:pPr')
pPr2.append(make('w:ind', {'w:firstLine': '0', 'w:firstLineChars': '0'}))
p_toc.append(pPr2)
r1 = make('w:r')
r1.append(make('w:fldChar', {'w:fldCharType': 'begin', 'w:dirty': 'true'}))
r2 = make('w:r')
it = make('w:instrText', {'xml:space': 'preserve'})
it.text = ' TOC \\o "1-3" \\h \\z \\u '
r2.append(it)
r3 = make('w:r')
r3.append(make('w:fldChar', {'w:fldCharType': 'separate'}))
r4 = make('w:r')
t4 = make('w:t')
t4.text = '（目录内容将在打开时自动更新）'
r4.append(t4)
r5 = make('w:r')
r5.append(make('w:fldChar', {'w:fldCharType': 'end'}))
for rr in (r1, r2, r3, r4, r5):
    p_toc.append(rr)

# ---- 3. 目录节分节符（空页眉 rId15，空页脚 rId17，不显示页码） ----
final_sect = body.find(qn('w:sectPr'))
toc_sect = copy.deepcopy(final_sect)
for tag in ('w:headerReference', 'w:footerReference', 'w:pgNumType'):
    for e in toc_sect.findall(qn(tag)):
        toc_sect.remove(e)
pgMar = toc_sect.find(qn('w:pgMar'))
pgMar.set(qn('w:header'), '1021')
pgMar.set(qn('w:footer'), '794')
for e in reversed([
    make('w:headerReference', {'w:type': 'default', 'r:id': 'rId15'}),
    make('w:footerReference', {'w:type': 'default', 'r:id': 'rId17'}),
]):
    toc_sect.insert(0, e)
p_break = make('w:p')
pPr3 = make('w:pPr')
rPr3 = make('w:rPr')
rPr3.append(make('w:sz', {'w:val': '2'}))
pPr3.append(toc_sect)
pPr3.append(rPr3)
p_break.append(pPr3)

insert_before(body, p_ch1, p_title)
insert_before(body, p_ch1, p_toc)
insert_before(body, p_ch1, p_break)

update_docx_xmls(TARGET, {'word/document.xml': serialize_xml(doc_root, doc_ns)})
print('OK: TOC section inserted')
