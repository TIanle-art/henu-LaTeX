@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ==================== [Part 1/2] 生成 PDF ====================
set "XELATEX="
where xelatex >nul 2>nul && set "XELATEX=xelatex"
if not defined XELATEX if exist "%LOCALAPPDATA%\Programs\MiKTeX\miktex\bin\x64\xelatex.exe" set "XELATEX=%LOCALAPPDATA%\Programs\MiKTeX\miktex\bin\x64\xelatex.exe"
if defined XELATEX (
    "%XELATEX%" -interaction=nonstopmode main.tex
    "%XELATEX%" -interaction=nonstopmode main.tex
    echo 完成 PDF: main.pdf
) else (
    echo [WARN] 未检测到 xelatex，跳过本地 PDF 编译。
)

echo.
echo ==================== [Part 2/2] 生成 Word ====================
call "%~dp0make_word.bat"
