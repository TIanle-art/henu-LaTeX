@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PYEXE="
python -c "import sys" >nul 2>nul && set "PYEXE=python"
if not defined PYEXE py -3 -c "import sys" >nul 2>nul && set "PYEXE=py -3"
if not defined PYEXE if exist "%USERPROFILE%\.local\bin\python3.12.exe" set "PYEXE=%USERPROFILE%\.local\bin\python3.12.exe"
if not defined PYEXE if exist "%USERPROFILE%\.local\bin\python3.exe" set "PYEXE=%USERPROFILE%\.local\bin\python3.exe"
if not defined PYEXE if exist "C:\msys64\mingw64\bin\python.exe" set "PYEXE=C:\msys64\mingw64\bin\python.exe"

if not defined PYEXE (
    echo [ERROR] 未找到可用的 Python 3 环境，请先安装 Python 3。
    pause
    exit /b 1
)

"%PYEXE%" tools\make_word.py
if errorlevel 1 (
    echo [ERROR] Word 导出失败，请检查是否已安装 pandoc。
    pause
    exit /b 1
)
pause
