@echo off
setlocal
cd /d "%~dp0"

set "XELATEX="
for /f "delims=" %%I in ('where xelatex 2^>nul') do (
    if not defined XELATEX set "XELATEX=%%I"
)
if not defined XELATEX if exist "%LOCALAPPDATA%\Programs\MiKTeX\miktex\bin\x64\xelatex.exe" (
    set "XELATEX=%LOCALAPPDATA%\Programs\MiKTeX\miktex\bin\x64\xelatex.exe"
)
if not defined XELATEX (
    echo [ERROR] xelatex not found. Please install MiKTeX or TeX Live.
    if /i not "%~1"=="--nopause" pause
    exit /b 1
)

if exist "main.pdf" del /f /q "main.pdf"

echo [1/2] Running XeLaTeX pass 1...
"%XELATEX%" -interaction=nonstopmode main.tex >nul
if not exist "main.pdf" (
    echo [ERROR] XeLaTeX pass 1 failed. Check main.log for details:
    powershell -NoProfile -Command "if (Test-Path main.log) { Get-Content main.log -Tail 25 }"
    if /i not "%~1"=="--nopause" pause
    exit /b 1
)

echo [2/2] Running XeLaTeX pass 2 (updating TOC and cross-references)...
"%XELATEX%" -interaction=nonstopmode main.tex >nul
if not exist "main.pdf" (
    echo [ERROR] XeLaTeX pass 2 failed. Please check main.log.
    if /i not "%~1"=="--nopause" pause
    exit /b 1
)

echo [OK] PDF built successfully: %CD%\main.pdf
if /i not "%~1"=="--nopause" pause
exit /b 0
