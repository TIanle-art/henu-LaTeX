@echo off
setlocal
cd /d "%~dp0"

set "PYEXE="
for /f "delims=" %%P in ('where python python3 python3.13 python3.12 python3.11 2^>nul') do (
    call :check_py "%%P"
)
if not defined PYEXE call :check_py "%USERPROFILE%\.local\bin\python3.13.exe"
if not defined PYEXE call :check_py "%USERPROFILE%\.local\bin\python3.12.exe"
if not defined PYEXE call :check_py "%USERPROFILE%\.local\bin\python3.11.exe"
if not defined PYEXE call :check_py "%USERPROFILE%\.local\bin\python3.exe"
if not defined PYEXE call :check_py "%USERPROFILE%\.local\bin\python.exe"
if not defined PYEXE call :check_py "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
if not defined PYEXE call :check_py "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if not defined PYEXE call :check_py "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
if not defined PYEXE call :check_py "C:\msys64\mingw64\bin\python.exe"

if not defined PYEXE (
    where py >nul 2>nul
    if not errorlevel 1 (
        py -3 -c "import zipfile, xml.etree.ElementTree" >nul 2>nul
        if not errorlevel 1 set "PYEXE=py_launcher"
    )
)

if not defined PYEXE (
    echo [ERROR] Python 3 not found. Please install Python 3 first.
    if /i not "%~1"=="--nopause" pause
    exit /b 1
)

if "%PYEXE%"=="py_launcher" (
    py -3 tools\make_word.py
) else (
    "%PYEXE%" tools\make_word.py
)
if errorlevel 1 (
    echo [ERROR] Word export failed. Please ensure pandoc is installed.
    if /i not "%~1"=="--nopause" pause
    exit /b 1
)

if /i not "%~1"=="--nopause" pause
exit /b 0

:check_py
if defined PYEXE goto :eof
echo "%~1" | findstr /i "WindowsApps" >nul
if not errorlevel 1 goto :eof
if not exist "%~1" goto :eof
"%~1" -c "import zipfile, xml.etree.ElementTree" >nul 2>nul
if not errorlevel 1 set "PYEXE=%~1"
goto :eof
