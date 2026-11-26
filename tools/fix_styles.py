# -*- coding: utf-8 -*-
"""修正标题/目录样式定义：去除主题字体引用，落实样例实际格式（一级16pt、二级15pt、三级14pt、目录五号10.5pt）。"""
import sys
from pathlib import Path

from oxml_io import make, parse_docx_xml, qn, serialize_xml, update_docx_xmls

TARGET = Path(sys.argv[1])
styles_el, styles_ns = parse_docx_xml(TARGET, 'word/styles.xml')


def get_style(sid):
    for s in styles_el.findall(qn('w:style')):
        if s.get(qn('w:styleId')) == sid:
            return s
    raise KeyError(sid)


def fix_fonts(rPr, east, sz):
    rf = rPr.find(qn('w:rFonts'))
    if rf is None:
        rf = make('w:rFonts')
        rPr.insert(0, rf)
    for a in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme'):
        if rf.get(qn('w:' + a)) is not None:
            del rf.attrib[qn('w:' + a)]
    rf.set(qn('w:ascii'), 'Times New Roman')
    rf.set(qn('w:hAnsi'), 'Times New Roman')
    rf.set(qn('w:cs'), 'Times New Roman')
    if east:
        rf.set(qn('w:eastAsia'), east)
    for tag in ('w:sz', 'w:szCs'):
        e = rPr.find(qn(tag))
        if e is None:
            e = make(tag)
            rPr.append(e)
        e.set(qn('w:val'), str(sz))


def fix_spacing(pPr, before, after, line='360'):
    sp = pPr.find(qn('w:spacing'))
    if sp is None:
        sp = make('w:spacing')
        pPr.append(sp)
    sp.set(qn('w:before'), str(before))
    sp.set(qn('w:after'), str(after))
    if sp.get(qn('w:beforeLines')) is not None:
        del sp.attrib[qn('w:beforeLines')]
    if sp.get(qn('w:afterLines')) is not None:
        del sp.attrib[qn('w:afterLines')]
    if line:
        sp.set(qn('w:line'), line)
        sp.set(qn('w:lineRule'), 'auto')


# 一级标题：黑体 16pt（sz=32），段前后 1 行（326 twip）
s1 = get_style('1')
fix_fonts(s1.find(qn('w:rPr')), '黑体', 32)
fix_spacing(s1.find(qn('w:pPr')), 326, 326)

# 二级标题：黑体 15pt（sz=30）；三级标题：黑体 14pt（sz=28）；段前后 0.5 行（163 twip）、1.5 倍行距
for sid, sz in (('2', 30), ('3', 28)):
    s = get_style(sid)
    fix_fonts(s.find(qn('w:rPr')), '黑体', sz)
    fix_spacing(s.find(qn('w:pPr')), 163, 163)

for sid, sz in (('1Char', 32), ('2Char', 30), ('3Char', 28)):
    try:
        s = get_style(sid)
    except KeyError:
        continue
    rPr = s.find(qn('w:rPr'))
    if rPr is not None:
        fix_fonts(rPr, '黑体', sz)

# 目录样式：五号 10.5pt（sz=21），一级黑体、二三级宋体，点线前导符
for sid, east in (('11', '黑体'), ('20', '宋体'), ('30', '宋体')):
    try:
        s = get_style(sid)
    except KeyError:
        continue
    rPr = s.find(qn('w:rPr'))
    if rPr is None:
        rPr = make('w:rPr')
        s.append(rPr)
    fix_fonts(rPr, east, 21)
    pPr = s.find(qn('w:pPr'))
    if pPr is None:
        pPr = make('w:pPr')
        s.append(pPr)
    tabs = pPr.find(qn('w:tabs'))
    if tabs is None:
        tabs = make('w:tabs')
        pPr.append(tabs)
    for t in list(tabs):
        tabs.remove(t)
    tabs.append(make('w:tab', {'w:val': 'right', 'w:pos': '9061', 'w:leader': 'dot'}))
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        ind = make('w:ind')
        pPr.append(ind)
    ind.set(qn('w:left'), {'11': '0', '20': '480', '30': '960'}[sid])
    ind.set(qn('w:firstLine'), '0')
    ind.set(qn('w:firstLineChars'), '0')

update_docx_xmls(TARGET, {'word/styles.xml': serialize_xml(styles_el, styles_ns)})
print('OK: heading/toc styles fixed')
