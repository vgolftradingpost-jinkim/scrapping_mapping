@echo off
setlocal
cd /d "%~dp0"

echo ============================================
echo   scrapping_mapping - GitHub Push
echo ============================================
echo.
echo [Changes]
git status --short
echo.

git diff --quiet
set DIFF1=%errorlevel%
git diff --cached --quiet
set DIFF2=%errorlevel%
if %DIFF1%==0 if %DIFF2%==0 (
    echo No staged/unstaged changes. Pushing pending commits...
    git push origin main
    echo.
    pause
    exit /b 0
)

set "MSG="
set /p "MSG=Commit message (blank = auto date/time): "
if not defined MSG set "MSG=update %date% %time%"

echo.
echo [Stage] gitignored paths (excel-results etc.) auto-excluded
git add -A

echo [Commit]
git commit -m "%MSG%"

echo.
echo [Push] origin main
git push origin main

echo.
echo ============================================
echo   Done. Check result above.
echo   (Auth error - sign in to GitHub Desktop)
echo ============================================
pause
