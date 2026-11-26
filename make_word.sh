#!/usr/bin/env bash
# Build Word via the fixed pipeline (pandoc + python scripts)
cd "$(dirname "$0")"
python3 tools/make_word.py