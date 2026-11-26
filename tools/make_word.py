# -*- coding: utf-8 -*-
"""LaTeX -> Word 固定流水线（跨平台：Windows / macOS / Linux）。
用法: python tools/make_word.py   （在模板根目录或任意位置均可）
依赖: pandoc + Python 3 标准库（无需 pip 安装第三方库）
"""
import os
import shutil
import subprocess
import sys
from pathlib import Path

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(errors='replace')

ROOT = Path(__file__).resolve().parent.parent


def find_pandoc() -> str | None:
    p = shutil.which('pandoc')
    if p:
        return p
    candidates = [
        Path.home() / '.local' / 'bin' / ('pandoc.exe' if os.name == 'nt' else 'pandoc'),
        Path(os.environ.get('LOCALAPPDATA', '')) / 'Pandoc' / 'pandoc.exe',
        Path('C:/Program Files/Pandoc/pandoc.exe'),
    ]
    for c in candidates:
        if c.is_file():
            return str(c)
    return None


def run(cmd, cwd=ROOT):
    print('>', ' '.join(str(c) for c in cmd), flush=True)
    subprocess.run([str(c) for c in cmd], check=True, cwd=cwd)


def main():
    pandoc = find_pandoc()
    if not pandoc:
        sys.exit('未找到 pandoc，请先安装: https://pandoc.org/installing.html')

    out = ROOT / 'build_fix.docx'
    print('[1/6] 预处理：引用展开、子图排版与交叉引用解析...')
    run([sys.executable, ROOT / 'tools' / 'prep_cites.py'])
    print('[2/6] pandoc 转换（套用样例样式）...')
    run(
        [
            pandoc,
            'main.tex',
            '-o',
            out,
            '--reference-doc=' + str(ROOT / 'tools' / '样式参考.docx'),
            '--resource-path=' + os.pathsep.join([str(ROOT), str(ROOT / 'figures')]),
        ],
        cwd=ROOT / 'build_tex',
    )
    steps = [
        ('[3/6] 规范封面/标题/分节/页码/三线表/子图/公式/代码块...', 'fix_docx.py'),
        ('[4/6] 插入目录节...', 'add_toc.py'),
        ('[5/6] 锁定标题与目录样式...', 'fix_styles.py'),
        ('[6/6] 标记打开时更新域...', 'mark_update.py'),
    ]
    for msg, script in steps:
        print(msg)
        run([sys.executable, ROOT / 'tools' / script, out])

    final = ROOT / '论文Word版.docx'
    shutil.move(str(out), str(final))
    print('\n完成:', final)
    print('用 WPS/Word 打开时弹出“是否更新域”请点“是”，目录页码即自动刷新。')


if __name__ == '__main__':
    main()
