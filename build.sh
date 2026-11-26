#!/usr/bin/env bash
# Build PDF: xelatex twice (TOC and refs need two passes)
cd "$(dirname "$0")"
xelatex -interaction=nonstopmode main.tex
xelatex -interaction=nonstopmode main.tex
echo "Done: main.pdf"