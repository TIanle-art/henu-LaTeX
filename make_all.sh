#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"
if command -v xelatex >/dev/null 2>&1; then
    echo "=== [1/2] Building main.pdf ==="
    xelatex -interaction=nonstopmode main.tex
    xelatex -interaction=nonstopmode main.tex
else
    echo "[WARN] xelatex not found, skipping PDF build."
fi
echo "=== [2/2] Building 论文Word版.docx ==="
python3 tools/make_word.py
