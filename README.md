# 河南大学本科毕业论文 LaTeX 模板

版式按《河南大学软件学院毕业论文排版格式（27届）》与《论文样例1(优秀).docx》逐项复刻：
- A4 纵向，页边距上 2.8 / 下 2.2 / 左 3.0 / 右 2.0 cm；
- 正文宋体 / Times New Roman 小四（12pt）、1.5 倍行距、首行缩进 2 字符；
- 章标题黑体三号（16pt）加粗居中，节小三（15pt）、小节四号（14pt）加粗；
- 正文页眉“河南大学本科毕业论文（设计）”小四（12pt）居中带 0.75pt 横线；
- 摘要/ABSTRACT 大写罗马页码（I、II…），正文阿拉伯页码从 1 起连续编排；封面与目录无页眉页码；
- 内置支持**单张插图、并排对比子图 `(a)(b)`、学术三线表（五号字）、按章编号公式、代码块（五号单倍行距）、分点列表、结论、参考文献与致谢**全套论文要素。

## 文件结构

```
main.tex                      主文件（格式设置都在这里，一般不用动）
contents/cover.tex            封面（中英文题目）
contents/abstract.tex         中文摘要 + ABSTRACT + 中英文关键词
contents/chapter1.tex         第1章 绪论（含上标引用、分点研究内容示例）
contents/chapter2.tex         第2章（含单图、并排子图、三线表、公式、代码块、本章小结示例）
contents/conclusion.tex       结  论（无编号一级标题，自动进目录）
contents/references.tex       参考文献（GB/T 7714 顺序编码）
contents/acknowledgement.tex  致  谢（无编号一级标题，自动进目录）
figures/                      插图目录（请使用 PNG/JPG，勿用 PDF 图）
build_pdf.bat / build.sh      一键编译 PDF（Windows / macOS+Linux）
make_word.bat / make_word.sh  一键导出 Word（pandoc + Python 标准库固定流水线）
make_all.bat / make_all.sh    一键同时生成 PDF 与 Word
河南大学软件学院毕业论文排版格式（27届）.md  排版规范逐项核验文档
tools/                        Word 流水线脚本 + 样式参考.docx（纯标准库，零第三方依赖）
```

新增章节：复制一份 `chapter2.tex` 改名（如 `chapter3.tex`），在 `main.tex` 正文区的 `\input{contents/conclusion}` 之前加一行 `\input{contents/chapter3}`。

## 一键生成 PDF / Word（跨平台）

依赖：
- 出 PDF：TeX 发行版（MiKTeX 或 TeX Live，含 `xelatex`），或在 Overleaf 在线编译。
- 出 Word：`pandoc` + `Python 3`（纯标准库实现，**无需 `pip install` 任何第三方包**）。

| 系统 | 出 PDF | 出 Word | 同时出 PDF + Word |
|---|---|---|---|
| Windows | 双击 `build_pdf.bat` | 双击 `make_word.bat` | 双击 `make_all.bat` |
| macOS / Linux | `bash build.sh` | `bash make_word.sh` | `bash make_all.sh` |
| 命令行通用 | `xelatex main.tex`（跑两遍） | `python tools/make_word.py` | — |

Word 流水线自动执行固定六步：
1. `prep_cites.py`：展开 `\upcite` / `\cite` 文献序号，转换 `subfigure` 并排子图为双行表格，解析图表交叉引用；
2. `pandoc`：套用 `tools/样式参考.docx` 转换为 docx；
3. `fix_docx.py`：规范封面、一级/二三级标题、章级分节、罗马/阿拉伯页码、页眉横线、三线表、无边框并排子图、原生公式编号 `(章.序)`、五号单倍行距代码块与列表；
4. `add_toc.py`：插入独立无页码目录节；
5. `fix_styles.py`：锁定标题与目录五号样式；
6. `mark_update.py`：标记打开文档时自动提示更新域。

产出 `论文Word版.docx`。**用 WPS/Word 打开时弹出“是否更新域”请点“是”**，目录和页码即自动刷新。

## 常用写法速查

| 要素 | 写法（详见 `contents/chapter1.tex` 与 `chapter2.tex`） |
|---|---|
| 章 / 节 / 小节 | `\chapter{}` / `\section{}` / `\subsection{}` |
| 本章小结 | 每章末尾（第 1 章除外）加 `\section{本章小结}` |
| 单张插图 | `figure` + `\includegraphics{xxx.png}` + `\caption{}` |
| 并排对比子图 | `figure` 内嵌多个 `\begin{subfigure}[b]{0.46\textwidth}...\end{subfigure}` |
| 学术三线表 | `table` + `tabular` + `\toprule` / `\midrule` / `\bottomrule`（自动五号字） |
| 编号公式 | `\begin{equation} ... \label{eq:xx} \end{equation}`，正文用 `式~\eqref{eq:xx}` |
| 核心代码块 | `\begin{lstlisting}[language=Python] ... \end{lstlisting}`（自动五号字单倍行距） |
| 分点列表 | `\begin{enumerate} \item ... \end{enumerate}` |
| 文献引用 | 上标 `\upcite{键名}` 或平排 `\cite{键名}`，条目维护在 `contents/references.tex` |
