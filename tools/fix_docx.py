# -*- coding: utf-8 -*-
"""按《河南大学软件学院毕业论文排版格式（27届）》与优秀论文样例对 pandoc 产出的 docx 进行全要素规范化：
- 封面中英文题目（22pt 黑体/Times 加粗居中）
- 一级标题（摘  要、ABSTRACT 22pt、第X章、结  论、参考文献、致  谢）及段前后 1 行间距
- 二/三级节标题按章自动编号（1.1 / 1.1.1）
- 中英文关键词标签（黑体/Times 四号加粗 + 小四词条）
- 分节与页码（封面无、摘要大写罗马 I 起、正文各章独立分节且阿拉伯页码从 1 连续编排）
- 正文页眉（“河南大学本科毕业论文（设计）”12pt 居中 + 0.75pt 横线）
- 插图居中无缩进、并排子图无边框表格（9pt 小五居中子图注）、图题五号宋体居中
- 学术三线表（顶底线 1.5pt、表头下线 0.5pt、无竖线、单元格五号字居中）、表题五号黑体加粗居中
- 原生公式居中 + 按章右对齐编号 (章.序) 及交叉引用替换
- 代码块（SourceCode 拆分为五号 10.5pt、单倍行距、左对齐无缩进纯文本段落）
- 分点列表（小四、1.5 倍行距、悬挂缩进对齐）与参考文献顺序编码 [n]
"""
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


def get_pPr(p):
    pPr = p.find(qn('w:pPr'))
    if pPr is None:
        pPr = make('w:pPr')
        p.insert(0, pPr)
    return pPr


def set_style(p, style_id):
    pPr = get_pPr(p)
    ps = pPr.find(qn('w:pStyle'))
    if ps is None:
        ps = make('w:pStyle')
        pPr.insert(0, ps)
    ps.set(qn('w:val'), style_id)


def remove_style(p):
    pPr = p.find(qn('w:pPr'))
    if pPr is not None:
        ps = pPr.find(qn('w:pStyle'))
        if ps is not None:
            pPr.remove(ps)


def get_style(p):
    ps = p.find(qn('w:pPr') + '/' + qn('w:pStyle'))
    return ps.get(qn('w:val')) if ps is not None else None


def clear_runs(p):
    for child in list(p):
        if child.tag in (qn('w:r'), qn('w:hyperlink')):
            p.remove(child)


def add_run(p, text, east=None, ascii_=None, sz=None, bold=False, before_tab=False):
    r = make('w:r')
    rPr = make('w:rPr')
    if east or ascii_:
        rf = make('w:rFonts')
        if ascii_:
            rf.set(qn('w:ascii'), ascii_)
            rf.set(qn('w:hAnsi'), ascii_)
            rf.set(qn('w:cs'), ascii_)
        if east:
            rf.set(qn('w:eastAsia'), east)
        rPr.append(rf)
    if bold:
        rPr.append(make('w:b'))
        rPr.append(make('w:bCs'))
    if sz:
        rPr.append(make('w:sz', {'w:val': str(sz)}))
        rPr.append(make('w:szCs', {'w:val': str(sz)}))
    if len(rPr) > 0:
        r.append(rPr)
    if before_tab:
        r.append(make('w:tab'))
    t = make('w:t')
    t.set(qn('xml:space'), 'preserve')
    t.text = text
    r.append(t)
    p.append(r)
    return r


def set_spacing(p, before=None, after=None, line=None, line_rule=None):
    pPr = get_pPr(p)
    sp = pPr.find(qn('w:spacing'))
    if sp is None:
        sp = make('w:spacing')
        pPr.append(sp)
    if before is not None:
        sp.set(qn('w:before'), str(before))
        sp.set(qn('w:beforeLines'), '0')
    if after is not None:
        sp.set(qn('w:after'), str(after))
        sp.set(qn('w:afterLines'), '0')
    if line is not None:
        sp.set(qn('w:line'), str(line))
    if line_rule is not None:
        sp.set(qn('w:lineRule'), line_rule)


def set_jc(p, val):
    pPr = get_pPr(p)
    jc = pPr.find(qn('w:jc'))
    if jc is None:
        jc = make('w:jc')
        pPr.append(jc)
    jc.set(qn('w:val'), val)


def set_indent(p, first_line=None, first_line_chars=None, left=None, hanging=None):
    pPr = get_pPr(p)
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        ind = make('w:ind')
        pPr.append(ind)
    for attr in ('w:left', 'w:leftChars', 'w:hanging', 'w:hangingChars', 'w:firstLine', 'w:firstLineChars'):
        if attr in ('w:firstLine', 'w:firstLineChars') and (first_line is not None or first_line_chars is not None):
            continue
        if ind.get(qn(attr)) is not None and (left is not None or hanging is not None or first_line == 0):
            del ind.attrib[qn(attr)]
    if left is not None:
        ind.set(qn('w:left'), str(left))
    if hanging is not None:
        ind.set(qn('w:hanging'), str(hanging))
    if first_line is not None:
        ind.set(qn('w:firstLine'), str(first_line))
    if first_line_chars is not None:
        ind.set(qn('w:firstLineChars'), str(first_line_chars))


def page_break_before(p):
    pPr = get_pPr(p)
    if pPr.find(qn('w:pageBreakBefore')) is None:
        pPr.append(make('w:pageBreakBefore'))


def insert_before(parent, target_el, new_el):
    idx = list(parent).index(target_el)
    parent.insert(idx, new_el)


# ---------- 0. 先拆分代码块段落中的软回车 <w:br/>，规范为五号单倍行距纯文本 ----------
for p in list(body.findall(qn('w:p'))):
    if get_style(p) != 'SourceCode':
        continue
    lines = [[]]
    for r in list(p.findall(qn('w:r'))):
        brs = r.findall(qn('w:br'))
        if not brs:
            txt = ''.join(x.text or '' for x in r.findall(qn('w:t')))
            if txt:
                lines[-1].append(txt)
        else:
            for sub in r:
                if sub.tag == qn('w:t') and sub.text:
                    lines[-1].append(sub.text)
                elif sub.tag == qn('w:br'):
                    lines.append([])
    for line_parts in lines:
        code_line = ''.join(line_parts)
        np_el = make('w:p')
        set_style(np_el, 'a5')
        set_jc(np_el, 'left')
        set_indent(np_el, first_line=0, first_line_chars=0, left=0)
        set_spacing(np_el, before=0, after=0, line=240, line_rule='auto')
        add_run(np_el, code_line, east='宋体', ascii_='Times New Roman', sz=21)
        insert_before(body, p, np_el)
    body.remove(p)

paras = list(body.findall(qn('w:p')))


def find_para(pred):
    hits = [p for p in paras if pred(p)]
    assert len(hits) == 1, f'locate failed: {len(hits)} hits'
    return hits[0]


def _norm(s):
    return re.sub(r'\s+', '', s)


# ---------- 定位文档骨架 ----------
_nonempty = [p for p in paras if para_text(p).strip()]
assert len(_nonempty) >= 2, '封面中英文题目缺失'
p_title_cn = _nonempty[0]
p_title_en = _nonempty[1]
_heads = [p for p in paras if get_style(p) == '1']
p_abstract = next(p for p in _heads if _norm(para_text(p)) == '摘要')
p_abs_en = next(p for p in _heads if _norm(para_text(p)) == 'ABSTRACT')
p_thanks = next((p for p in _heads if _norm(para_text(p)) == '致谢'), None)

_root0 = Path(__file__).resolve().parent.parent
_unnumbered_norms = set()
for _f in (_root0 / 'build_tex').rglob('*.tex'):
    for _m in re.finditer(r'\\(?:chapter\*|unnumberedchapter)\{([^}]*)\}', _f.read_text(encoding='utf-8')):
        _unnumbered_norms.add(_norm(re.sub(r'\\[a-zA-Z]+', '', _m.group(1))))

_unnumbered_heads = [p for p in _heads if _norm(para_text(p)) in _unnumbered_norms]
_chapters = [
    p for p in _heads
    if p not in (p_abstract, p_abs_en, p_thanks) and p not in _unnumbered_heads
]
assert _chapters, '未找到任何正文章标题'
p_ch1 = _chapters[0]


def _last_nonempty_before(target):
    prev = None
    for p in paras:
        if p is target:
            return prev
        if para_text(p).strip():
            prev = p
    return prev


p_kw_cn = _last_nonempty_before(p_abs_en)
p_kw_en = _last_nonempty_before(p_ch1)
p_99 = find_para(lambda p: para_text(p).strip() == '99')
_eq_paras = [p for p in paras if p.find('.//' + qn('m:oMathPara')) is not None]

# ---------- 1. 封面标题（与优秀样例第一页一致：仅中英文题目，22pt 加粗居中） ----------
for p, east, before, after in ((p_title_cn, '黑体', 652, 326), (p_title_en, None, 326, 326)):
    txt = para_text(p).strip()
    clear_runs(p)
    set_jc(p, 'center')
    set_spacing(p, before=before, after=after)
    set_indent(p, first_line=0, first_line_chars=0)
    add_run(p, txt, east=east, ascii_='Times New Roman', sz=44, bold=True)

# 清理 pandoc 遗留的 0 行空表，并拆包 FigureTable 外壳使内部 2×N 并排子图表格直接位于正文流
for _t in list(body.findall(qn('w:tbl'))):
    if len(_t.findall(qn('w:tr'))) == 0:
        body.remove(_t)
        continue
    _ts = _t.find(qn('w:tblPr') + '/' + qn('w:tblStyle'))
    if _ts is not None and _ts.get(qn('w:val')) == 'FigureTable':
        _inner = _t.find('.//' + qn('w:tbl'))
        if _inner is not None:
            insert_before(body, _t, _inner)
            body.remove(_t)

# ---------- 2. 关键词标签 ----------
def prepend_label(p, text, east):
    r = make('w:r')
    rPr = make('w:rPr')
    rf = make('w:rFonts', {'w:ascii': 'Times New Roman', 'w:hAnsi': 'Times New Roman', 'w:cs': 'Times New Roman'})
    if east:
        rf.set(qn('w:eastAsia'), east)
    rPr.append(rf)
    rPr.append(make('w:b'))
    rPr.append(make('w:bCs'))
    rPr.append(make('w:sz', {'w:val': '28'}))
    rPr.append(make('w:szCs', {'w:val': '28'}))
    r.append(rPr)
    t = make('w:t', {'xml:space': 'preserve'})
    t.text = text
    r.append(t)
    pPr = get_pPr(p)
    idx = list(p).index(pPr) + 1
    p.insert(idx, r)
    set_style(p, 'a5')
    set_indent(p, first_line=480)


prepend_label(p_kw_cn, '关键词：', '黑体')
prepend_label(p_kw_en, 'Keywords: ', None)

# ---------- 3. 一级标题规范化（含摘  要、ABSTRACT 22pt、第X章、结  论、参考文献、致  谢） ----------
for p in _unnumbered_heads:
    if p is p_abs_en:
        clear_runs(p)
        set_spacing(p, before=326, after=326)
        add_run(p, 'ABSTRACT', ascii_='Times New Roman', sz=44, bold=True)
    else:
        raw_t = _norm(para_text(p))
        if len(raw_t) == 2:
            raw_t = raw_t[0] + '  ' + raw_t[1]
        clear_runs(p)
        set_spacing(p, before=326, after=326)
        add_run(p, raw_t, east='黑体', ascii_='Times New Roman', sz=32, bold=True)

for _i, p in enumerate(_chapters, 1):
    title = _norm(para_text(p))
    if len(title) == 2:
        title = title[0] + ' ' + title[1]
    clear_runs(p)
    set_spacing(p, before=326, after=326)
    add_run(p, f'第{_i}章  {title}', east='黑体', ascii_='Times New Roman', sz=32, bold=True)

# 参考文献标题
set_style(p_99, '1')
clear_runs(p_99)
set_spacing(p_99, before=326, after=326)
add_run(p_99, '参考文献', east='黑体', ascii_='Times New Roman', sz=32, bold=True)

# ---------- 4. 二/三级标题按章自动编号 ----------
_cur = _sec = _sub = 0
for p in paras:
    sid = get_style(p)
    t = para_text(p).strip()
    m = re.match(r'^第(\d+)章', t)
    if sid == '1' and m:
        _cur = int(m.group(1))
        _sec = 0
        _sub = 0
    elif sid == '2' and t:
        _sec += 1
        _sub = 0
        clear_runs(p)
        add_run(p, f'{_cur}.{_sec} {t}')
    elif sid == '3' and t:
        _sub += 1
        clear_runs(p)
        add_run(p, f'{_cur}.{_sec}.{_sub} {t}')

# ---------- 5. 插图段落、分点列表段落、正文与参考文献样式映射 ----------
exclude = {id(p_title_cn), id(p_title_en)} | {id(p) for p in _eq_paras}
ref_entries = []
seen_ref = False
for p in paras:
    if p is p_99:
        seen_ref = True
        continue
    if seen_ref and get_style(p) == '1':
        seen_ref = False

    # 含嵌入图片的段落：居中、无首行缩进、单倍行距
    if p.find('.//' + qn('w:drawing')) is not None:
        set_style(p, 'a5')
        set_jc(p, 'center')
        set_indent(p, first_line=0, first_line_chars=0, left=0)
        set_spacing(p, before=60, after=60, line=240, line_rule='auto')
        continue

    # 自动编号/项目符号列表段落（\begin{enumerate} / \begin{itemize}）
    if p.find(qn('w:pPr') + '/' + qn('w:numPr')) is not None:
        remove_style(p)
        set_jc(p, 'both')
        set_indent(p, left=840, hanging=360)
        set_spacing(p, before=0, after=0, line=360, line_rule='auto')
        continue

    sid = get_style(p)
    if sid in ('FirstParagraph', 'BodyText', 'Compact', 'ae') and id(p) not in exclude:
        set_style(p, 'a5')
        if seen_ref and para_text(p).strip():
            set_indent(p, first_line=0, first_line_chars=0, left=0)
            ref_entries.append(p)

# ---------- 6. 表格规范化（区分“并排子图无边框布局表”与“学术三线表”） ----------
for tbl in body.findall(qn('w:tbl')):
    rows = tbl.findall(qn('w:tr'))
    if not rows:
        continue
    tblPr = tbl.find(qn('w:tblPr'))
    if tblPr is None:
        tblPr = make('w:tblPr')
        tbl.insert(0, tblPr)

    # 统一设置基础表格样式 ac (Table Grid) 并整体居中
    ts = tblPr.find(qn('w:tblStyle'))
    if ts is None:
        ts = make('w:tblStyle')
        tblPr.insert(0, ts)
    ts.set(qn('w:val'), 'ac')

    tjc = tblPr.find(qn('w:jc'))
    if tjc is None:
        tjc = make('w:jc')
        tblPr.append(tjc)
    tjc.set(qn('w:val'), 'center')

    old_bdr = tblPr.find(qn('w:tblBorders'))
    if old_bdr is not None:
        tblPr.remove(old_bdr)

    is_subfig_table = rows[0].find('.//' + qn('w:drawing')) is not None
    bdrs = make('w:tblBorders')

    if is_subfig_table:
        # 并排子图：全无边框表格，第 1 行图片居中，第 2 行子图注小五(9pt)居中
        for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            bdrs.append(make(f'w:{side}', {'w:val': 'none', 'w:sz': '0', 'w:space': '0', 'w:color': 'auto'}))
        tblPr.append(bdrs)
        for ri, row in enumerate(rows):
            for cell in row.findall(qn('w:tc')):
                tcPr = cell.find(qn('w:tcPr'))
                if tcPr is None:
                    tcPr = make('w:tcPr')
                    cell.insert(0, tcPr)
                if tcPr.find(qn('w:vAlign')) is None:
                    tcPr.append(make('w:vAlign', {'w:val': 'center'}))
                for cp in cell.findall(qn('w:p')):
                    remove_style(cp)
                    set_jc(cp, 'center')
                    set_indent(cp, first_line=0, first_line_chars=0, left=0)
                    set_spacing(cp, before=40, after=40, line=240, line_rule='auto')
                    if ri >= 1:
                        txt = para_text(cp).strip()
                        clear_runs(cp)
                        add_run(cp, txt, east='宋体', ascii_='Times New Roman', sz=18)
    else:
        # 数据表格：标准学术三线表（顶底线 1.5pt sz=12，表头栏目线 0.5pt sz=4，无竖线，表内五号 10.5pt）
        bdrs.append(make('w:top', {'w:val': 'single', 'w:sz': '12', 'w:space': '0', 'w:color': 'auto'}))
        bdrs.append(make('w:left', {'w:val': 'none', 'w:sz': '0', 'w:space': '0', 'w:color': 'auto'}))
        bdrs.append(make('w:bottom', {'w:val': 'single', 'w:sz': '12', 'w:space': '0', 'w:color': 'auto'}))
        bdrs.append(make('w:right', {'w:val': 'none', 'w:sz': '0', 'w:space': '0', 'w:color': 'auto'}))
        bdrs.append(make('w:insideH', {'w:val': 'none', 'w:sz': '0', 'w:space': '0', 'w:color': 'auto'}))
        bdrs.append(make('w:insideV', {'w:val': 'none', 'w:sz': '0', 'w:space': '0', 'w:color': 'auto'}))
        tblPr.append(bdrs)

        for ri, row in enumerate(rows):
            trPr = row.find(qn('w:trPr'))
            if trPr is None:
                trPr = make('w:trPr')
                row.insert(0, trPr)
            if ri == 0 and trPr.find(qn('w:tblHeader')) is None:
                trPr.append(make('w:tblHeader'))

            for ci, cell in enumerate(row.findall(qn('w:tc'))):
                tcPr = cell.find(qn('w:tcPr'))
                if tcPr is None:
                    tcPr = make('w:tcPr')
                    cell.insert(0, tcPr)
                old_cb = tcPr.find(qn('w:tcBorders'))
                if old_cb is not None:
                    tcPr.remove(old_cb)
                cb = make('w:tcBorders')
                if ri == 0:
                    cb.append(make('w:top', {'w:val': 'single', 'w:sz': '12', 'w:space': '0', 'w:color': 'auto'}))
                    cb.append(make('w:bottom', {'w:val': 'single', 'w:sz': '4', 'w:space': '0', 'w:color': 'auto'}))
                elif ri == len(rows) - 1:
                    cb.append(make('w:bottom', {'w:val': 'single', 'w:sz': '12', 'w:space': '0', 'w:color': 'auto'}))
                if len(cb) > 0:
                    tcPr.append(cb)
                if tcPr.find(qn('w:vAlign')) is None:
                    tcPr.append(make('w:vAlign', {'w:val': 'center'}))

                for cp in cell.findall(qn('w:p')):
                    orig_jc = cp.find(qn('w:pPr') + '/' + qn('w:jc'))
                    jc_val = orig_jc.get(qn('w:val')) if orig_jc is not None else ('left' if ci == 0 else 'center')
                    remove_style(cp)
                    set_jc(cp, jc_val)
                    set_indent(cp, first_line=0, first_line_chars=0, left=0)
                    set_spacing(cp, before=40, after=40, line=280, line_rule='auto')
                    for r in cp.findall(qn('w:r')):
                        rPr = r.find(qn('w:rPr'))
                        if rPr is None:
                            rPr = make('w:rPr')
                            r.insert(0, rPr)
                        rf = rPr.find(qn('w:rFonts'))
                        if rf is None:
                            rf = make('w:rFonts')
                            rPr.insert(0, rf)
                        rf.set(qn('w:ascii'), 'Times New Roman')
                        rf.set(qn('w:hAnsi'), 'Times New Roman')
                        rf.set(qn('w:cs'), 'Times New Roman')
                        rf.set(qn('w:eastAsia'), '宋体')
                        for sz_tag in ('w:sz', 'w:szCs'):
                            se = rPr.find(qn(sz_tag))
                            if se is None:
                                se = make(sz_tag)
                                rPr.append(se)
                            se.set(qn('w:val'), '21')

# ---------- 7. 分节与页码 ----------
final_sect = body.find(qn('w:sectPr'))
assert final_sect is not None


def build_sect(header_rid, footer_rid, header_dist, footer_dist, num_fmt, num_start):
    s = copy.deepcopy(final_sect)
    for tag in ('w:headerReference', 'w:footerReference', 'w:pgNumType', 'w:titlePg'):
        for e in s.findall(qn(tag)):
            s.remove(e)
    pgMar = s.find(qn('w:pgMar'))
    pgMar.set(qn('w:header'), str(header_dist))
    pgMar.set(qn('w:footer'), str(footer_dist))
    refs = [
        make('w:headerReference', {'w:type': 'default', 'r:id': header_rid}),
        make('w:footerReference', {'w:type': 'default', 'r:id': footer_rid}),
    ]
    if num_fmt:
        _attrs = {'w:fmt': num_fmt}
        if num_start is not None:
            _attrs['w:start'] = str(num_start)
        refs.append(make('w:pgNumType', _attrs))
    for e in reversed(refs):
        s.insert(0, e)
    return s


def insert_sect_break(before_p, sect):
    p = make('w:p')
    pPr = make('w:pPr')
    rPr = make('w:rPr')
    rPr.append(make('w:sz', {'w:val': '2'}))
    pPr.append(sect)
    pPr.append(rPr)
    p.append(pPr)
    insert_before(body, before_p, p)


cover_sect = build_sect('rId10', 'rId12', 851, 992, None, None)
front_sect = build_sect('rId15', 'rId16', 1020, 794, 'upperRoman', 1)
insert_sect_break(p_abstract, cover_sect)
insert_sect_break(p_ch1, front_sect)

for tag in ('w:headerReference', 'w:footerReference', 'w:pgNumType'):
    for e in final_sect.findall(qn(tag)):
        final_sect.remove(e)
pgMar = final_sect.find(qn('w:pgMar'))
pgMar.set(qn('w:header'), '1021')
pgMar.set(qn('w:footer'), '794')
for e in reversed([
    make('w:headerReference', {'w:type': 'default', 'r:id': 'rId18'}),
    make('w:footerReference', {'w:type': 'default', 'r:id': 'rId22'}),
    make('w:pgNumType', {'w:fmt': 'decimal', 'w:start': '1'}),
]):
    final_sect.insert(0, e)

# 章级分节：各章、结  论、参考文献、致  谢各占一节，页码从第 1 章起连续
page_break_before(p_abs_en)
_body_order = [p for p in paras if p in _heads or p is p_99]
_body_order = [p for p in _body_order if p not in (p_abstract, p_abs_en)]
for _i, p in enumerate(_body_order):
    if p is p_ch1:
        continue
    _sect = build_sect('rId18', 'rId22', 1021, 794, 'decimal', 1 if _i == 1 else None)
    insert_sect_break(p, _sect)
if len(_body_order) > 1:
    _pg = final_sect.find(qn('w:pgNumType'))
    if _pg is not None and _pg.get(qn('w:start')) is not None:
        del _pg.attrib[qn('w:start')]

# ---------- 8. 公式按章自动编号与交叉引用 ----------
_main_src = (_root0 / 'build_tex' / 'main.tex').read_text(encoding='utf-8')
_main_src = '\n'.join(l for l in _main_src.splitlines() if not l.lstrip().startswith('%'))
_inputs = list(dict.fromkeys(re.findall(r'\\input\{([^}]*)\}', _main_src)))
label_num = {}
_chap = 0
for _rel in _inputs:
    _f = _root0 / 'build_tex' / (_rel + '.tex')
    if not _f.exists():
        continue
    _src = _f.read_text(encoding='utf-8')
    if re.search(r'^\s*\\chapter\{', _src, re.M):
        _chap += 1
    _seq = 0
    for _m in re.finditer(r'\\begin\{(equation|align|gather|multline)\}(.*?)\\end\{\1\}', _src, re.S):
        _seq += 1
        for _lm in re.finditer(r'\\label\{([^}]*)\}', _m.group(2)):
            label_num[_lm.group(1)] = (_chap, _seq)

_cur_chap = 0
_eq_seq = {}
for p in paras:
    m = re.match(r'^第(\d+)章', para_text(p).strip())
    if m and get_style(p) == '1':
        _cur_chap = int(m.group(1))
    omp = p.find(qn('m:oMathPara'))
    if omp is None:
        continue
    _eq_seq[_cur_chap] = _eq_seq.get(_cur_chap, 0) + 1
    num = f'({_cur_chap}.{_eq_seq[_cur_chap]})'
    oMath = omp.find(qn('m:oMath'))
    idx = list(p).index(omp)
    p.remove(omp)
    p.insert(idx, oMath)
    set_style(p, 'a5')
    set_indent(p, first_line=0, first_line_chars=0, left=0)
    set_jc(p, 'left')
    pPr = get_pPr(p)
    tabs = make('w:tabs')
    tabs.append(make('w:tab', {'w:val': 'center', 'w:pos': '4535'}))
    tabs.append(make('w:tab', {'w:val': 'right', 'w:pos': '9061'}))
    pPr.append(tabs)
    r_tab = make('w:r')
    r_tab.append(make('w:tab'))
    p.insert(list(p).index(oMath), r_tab)
    add_run(p, num, ascii_='Times New Roman', sz=24, before_tab=True)

for p in paras:
    for h in p.findall(qn('w:hyperlink')):
        anchor = h.get(qn('w:anchor')) or ''
        if anchor in label_num:
            num = '(%d.%d)' % label_num[anchor]
            for t in h.iter(qn('w:t')):
                if t.text and (anchor in t.text or 'eq:' in t.text):
                    t.text = num

# ---------- 9. 图题/表题编号与格式 ----------
def _cap_norm(s):
    s = re.sub(r'\\[a-zA-Z]+\s*', '', s)
    s = s.replace('{', '').replace('}', '').replace('~', ' ')
    return re.sub(r'\s+', '', s)


caps = {}
_c = 0
for _rel in _inputs:
    _f = _root0 / 'build_tex' / (_rel + '.tex')
    if not _f.exists():
        continue
    _src = _f.read_text(encoding='utf-8')
    if not re.search(r'^\s*\\chapter\{', _src, re.M):
        continue
    _c += 1
    _seq = {'figure': 0, 'table': 0}
    for _m in re.finditer(r'\\begin\{(figure|table)\}(.*?)\\end\{\1\}', _src, re.S):
        _kind = _m.group(1)
        _body_txt = re.sub(r'\\begin\{subfigure\}.*?\\end\{subfigure\}', '', _m.group(2), flags=re.S)
        _cm = re.search(r'\\caption\{((?:[^{}]|\{[^{}]*\})*)\}', _body_txt)
        if not _cm:
            continue
        _seq[_kind] += 1
        caps[_cap_norm(_cm.group(1))] = (_kind, _c, _seq[_kind])

for p in paras:
    key = _cap_norm(para_text(p))
    if key in caps and get_style(p) not in ('1', '2', '3'):
        kind, c, s = caps[key]
        content = para_text(p).strip()
        clear_runs(p)
        if kind == 'figure':
            add_run(p, f'图{c}.{s} {content}', east='宋体', ascii_='Times New Roman', sz=21)
            set_spacing(p, before=60, after=120)
        else:
            add_run(p, f'表{c}.{s} {content}', east='黑体', ascii_='Times New Roman', sz=21, bold=True)
            set_spacing(p, before=326, after=60)
        set_style(p, 'a5')
        set_jc(p, 'center')
        set_indent(p, first_line=0, first_line_chars=0, left=0)

# ---------- 10. 参考文献条目补 [n] 顺序编码 ----------
for _k, p in enumerate(ref_entries, 1):
    r = make('w:r')
    rPr = make('w:rPr')
    rPr.append(make('w:rFonts', {'w:ascii': 'Times New Roman', 'w:hAnsi': 'Times New Roman', 'w:eastAsia': '宋体'}))
    rPr.append(make('w:sz', {'w:val': '24'}))
    rPr.append(make('w:szCs', {'w:val': '24'}))
    r.append(rPr)
    t = make('w:t')
    t.text = f'[{_k}]'
    r.append(t)
    pPr = get_pPr(p)
    idx = list(p).index(pPr) + 1
    p.insert(idx, r)
    set_jc(p, 'left')

update_docx_xmls(TARGET, {'word/document.xml': serialize_xml(doc_root, doc_ns)})
print('OK: all document elements normalized')
