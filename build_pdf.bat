@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "XELATEX="
where xelatex >nul 2>nul && set "XELATEX=xelatex"
if not defined XELATEX if exist "%LOCALAPPDATA%\Programs\MiKTeX\miktex\bin\x64\xelatex.exe" set "XELATEX=%LOCALAPPDATA%\Programs\MiKTeX\miktex\bin\x64\xelatex.exe"
if not defined XELATEX (
    echo [ERROR] 未找到 xelatex，请先安装 MiKTeX 或 TeX Live。
    pause
    exit /b 1
)

echo [1/2] 第一次编译 XeLaTeX...
"%XELATEX%" -interaction=nonstopmode main.tex
if errorlevel 1 (
    echo [ERROR] XeLaTeX 编译失败，请查看 main.log。
    pause
    exit /b 1
)
echo [2/2] 第二次编译 XeLaTeX（刷新目录与交叉引用）...
"%XELATEX%" -interaction=nonstopmode main.tex
echo.
echo 完成: main.pdf
pause
