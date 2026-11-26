@echo off
setlocal
cd /d "%~dp0"

echo ==================== [1/2] Building PDF ====================
call "%~dp0build_pdf.bat" --nopause
if errorlevel 1 (
    echo [ERROR] PDF build failed.
    if /i not "%~1"=="--nopause" pause
    exit /b 1
)

echo.
echo ==================== [2/2] Building Word ===================
call "%~dp0make_word.bat" --nopause
if errorlevel 1 (
    echo [ERROR] Word build failed.
    if /i not "%~1"=="--nopause" pause
    exit /b 1
)

echo.
echo [OK] All builds finished: main.pdf and Word docx are ready.
if /i not "%~1"=="--nopause" pause
exit /b 0
