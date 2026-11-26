# -*- coding: utf-8 -*-
"""pandoc 预处理脚本：
1. 把 \\upcite{键名} 展开为上标 \\textsuperscript{[n]}，\\cite{键名} 展开为 [n]（跳过注释与 \\verb）；
2. 将含 \\begin{subfigure} 的并排子图环境转为 2行×N列 tabular 布局（供 fix_docx.py 渲染为无边框子图表格）；
3. 解析全书图、子图、表、公式的 \\label 并展开 \\ref / \\subref / \\eqref 为准确的按章编号（如 2.1、2.2(a)、(2.1)）；
4. 移除 build_tex/main.tex 中的底层 \\makeatletter...\\makeatother 重定义块，防止干扰 pandoc 解析。
用法: python tools/prep_cites.py
"""
import re
import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BUILD = ROOT / 'build_tex'


def strip_tex_comments(text: str) -> str:
    out = []
    for line in text.splitlines():
        m = re.search(r'(?<!\\)%', line)
        out.append(line[:m.start()] if m else line)
    return '\n'.join(out)


def bib_order():
    tex = strip_tex_comments((ROOT / 'contents' / 'references.tex').read_text(encoding='utf-8'))
    keys = re.findall(r'\\bibitem\s*(?:\[[^\]]*\])?\s*\{([^}]*)\}', tex)
    return {k.strip(): i + 1 for i, k in enumerate(keys)}


def fmt_cites(nums):
    nums = sorted(set(nums))
    out, start, prev = [], None, None
    for n in nums + [None]:
        if prev is not None and n == prev + 1:
            prev = n
            continue
        if start is not None:
            out.append(str(start) if prev == start else f'{start}-{prev}')
        start = prev = n
    return '[' + ','.join(out) + ']'


def protect_verbs(text: str):
    saved = []

    def _save(m):
        saved.append(m.group(0))
        return f'@@VERB_{len(saved) - 1}@@'

    protected = re.sub(r'\\verb\*?(.)(.*?)\1', _save, text)
    return protected, saved


def restore_verbs(text: str, saved: list[str]) -> str:
    for idx, val in enumerate(saved):
        text = text.replace(f'@@VERB_{idx}@@', val)
    return text


def sub_cites(text, order):
    def _resolve(raw):
        keys = [k.strip() for k in raw.split(',') if k.strip()]
        nums = [order[k] for k in keys if k in order]
        for k in keys:
            if k not in order:
                print('WARN: 未知引用键', k)
        return fmt_cites(nums) if nums else '[?]'

    text = re.sub(
        r'\\upcite\s*(?:\[[^\]]*\])?\s*\{([^}]*)\}',
        lambda m: r'\textsuperscript{' + _resolve(m.group(1)) + '}',
        text,
    )
    text = re.sub(
        r'\\cite\s*(?:\[[^\]]*\])?\s*\{([^}]*)\}',
        lambda m: _resolve(m.group(1)),
        text,
    )
    return text


def collect_and_transform(files_in_order):
    """按 main.tex 的 \\input 顺序统计章内图、子图、表、公式编号，并将 subfigure 转为两行表格。"""
    ref_map = {}
    eq_map = {}
    transformed = {}
    chap = 0

    for rel in files_in_order:
        f = ROOT / (rel + '.tex')
        if not f.exists():
            continue
        src = f.read_text(encoding='utf-8')
        if re.search(r'^\s*\\chapter\{', src, re.M):
            chap += 1
        fig_seq = 0
        tab_seq = 0
        eq_seq = 0

        # 扫描公式标签
        for em in re.finditer(r'\\begin\{(equation|align|gather|multline)\}(.*?)\\end\{\1\}', src, re.S):
            eq_seq += 1
            for lm in re.finditer(r'\\label\{([^}]*)\}', em.group(2)):
                eq_map[lm.group(1).strip()] = f'({chap}.{eq_seq})'
                ref_map[lm.group(1).strip()] = f'{chap}.{eq_seq}'

        # 扫描 table 标签
        for tm in re.finditer(r'\\begin\{table\}(?:\[[^\]]*\])?(.*?)\\end\{table\}', src, re.S):
            body = tm.group(1)
            if r'\caption' in body:
                tab_seq += 1
                for lm in re.finditer(r'\\label\{([^}]*)\}', body):
                    ref_map[lm.group(1).strip()] = f'{chap}.{tab_seq}'

        # 处理 figure（含 subfigure 转换）
        def _proc_fig(fm):
            nonlocal fig_seq
            opts = fm.group(1) or ''
            body = fm.group(2)
            sub_pat = re.compile(r'\\begin\{subfigure\}(?:\[[^\]]*\])?\{[^}]*\}(.*?)\\end\{subfigure\}', re.S)
            subs = list(sub_pat.finditer(body))
            body_no_sub = sub_pat.sub('', body)
            if r'\caption' in body_no_sub:
                fig_seq += 1
            for lm in re.finditer(r'\\label\{([^}]*)\}', body_no_sub):
                ref_map[lm.group(1).strip()] = f'{chap}.{fig_seq}'

            if not subs:
                return fm.group(0)

            imgs = []
            subcaps = []
            for idx, sm in enumerate(subs):
                sbody = sm.group(1)
                letter = chr(ord('a') + idx)
                for slm in re.finditer(r'\\label\{([^}]*)\}', sbody):
                    ref_map[slm.group(1).strip()] = f'{chap}.{fig_seq}({letter})'
                im = re.search(r'\\includegraphics(?:\[[^\]]*\])?\{([^}]*)\}', sbody)
                img_tex = f'\\includegraphics[width=0.45\\textwidth]{{{im.group(1)}}}' if im else ''
                cm = re.search(r'\\caption\{((?:[^{}]|\{[^{}]*\})*)\}', sbody)
                cap_txt = cm.group(1).strip() if cm else ''
                sub_label = f'({letter}) {cap_txt}'.strip() if cap_txt else f'({letter})'
                imgs.append(img_tex)
                subcaps.append(sub_label)

            cols = 'c' * len(subs)
            row1 = ' & '.join(imgs) + r' \\'
            row2 = ' & '.join(subcaps) + r' \\'
            cap_m = re.search(r'\\caption\{((?:[^{}]|\{[^{}]*\})*)\}', body_no_sub)
            lbl_m = re.search(r'\\label\{([^}]*)\}', body_no_sub)
            cap_line = f'\\caption{{{cap_m.group(1)}}}' if cap_m else ''
            lbl_line = f'\\label{{{lbl_m.group(1)}}}' if lbl_m else ''
            return (
                f'\\begin{{figure}}{opts}\n'
                f'\\centering\n'
                f'\\begin{{tabular}}{{{cols}}}\n'
                f'{row1}\n'
                f'{row2}\n'
                f'\\end{{tabular}}\n\n'
                f'{cap_line}\n'
                f'{lbl_line}\n'
                f'\\end{{figure}}'
            )

        new_src = re.sub(
            r'\\begin\{figure\}(\[[^\]]*\])?(.*?)\\end\{figure\}',
            _proc_fig,
            src,
            flags=re.S,
        )
        transformed[f] = new_src

    return ref_map, eq_map, transformed


def sub_cross_refs(text, ref_map, eq_map):
    text = re.sub(
        r'\\eqref\{([^}]*)\}',
        lambda m: eq_map.get(m.group(1).strip(), m.group(0)),
        text,
    )
    text = re.sub(
        r'\\(?:sub)?ref\{([^}]*)\}',
        lambda m: ref_map.get(m.group(1).strip(), m.group(0)),
        text,
    )
    return text


def main():
    order = bib_order()
    if BUILD.exists():
        shutil.rmtree(BUILD)
    (BUILD / 'contents').mkdir(parents=True)

    main_src = (ROOT / 'main.tex').read_text(encoding='utf-8')
    active_lines = '\n'.join(l for l in main_src.splitlines() if not l.lstrip().startswith('%'))
    inputs = list(dict.fromkeys(re.findall(r'\\input\{([^}]*)\}', active_lines)))
    ref_map, eq_map, transformed = collect_and_transform(inputs)

    # main.tex：移除 \makeatletter...\makeatother 底层宏，供 pandoc 干净解析
    main_for_pandoc = re.sub(r'\\makeatletter.*?\\makeatother', '', main_src, flags=re.S)
    (BUILD / 'main.tex').write_text(main_for_pandoc, encoding='utf-8')

    for f in sorted((ROOT / 'contents').glob('*.tex')):
        src = transformed.get(f, f.read_text(encoding='utf-8'))
        if f.name != 'references.tex':
            src = strip_tex_comments(src)
            src, verbs = protect_verbs(src)
            src = sub_cites(src, order)
            src = sub_cross_refs(src, ref_map, eq_map)
            src = restore_verbs(src, verbs)
        dst = BUILD / f.relative_to(ROOT)
        dst.parent.mkdir(parents=True, exist_ok=True)
        dst.write_text(src, encoding='utf-8')
    print(f'OK: build_tex 已生成（参考文献 {len(order)} 条，图表引用 {len(ref_map)} 处，公式引用 {len(eq_map)} 处）')


if __name__ == '__main__':
    main()
