@echo off
setlocal
cd /d "%~dp0"

echo ============================================
echo   scrapping_mapping - Sync (Pull)
echo ============================================
echo.

echo [Local changes before pull]
git status --short
echo.

git diff --quiet
set DIFF1=%errorlevel%
git diff --cached --quiet
set DIFF2=%errorlevel%
if not %DIFF1%==0 goto HASLOCAL
if not %DIFF2%==0 goto HASLOCAL
goto DOPULL

:HASLOCAL
echo WARNING: You have uncommitted local changes.
echo Run push.bat first to commit/push them, then pull again.
echo.
set "ANS="
set /p "ANS=Continue pulling anyway? (y/N): "
if /i not "%ANS%"=="y" (
    echo Aborted.
    pause
    exit /b 1
)

:DOPULL
echo [Pull] origin main
git pull origin main

echo.
echo ============================================
echo   Done. You are up to date.
echo   NOTE: excel-results/ is NOT synced by git
echo         (managed in Google Drive).
echo ============================================
pause
