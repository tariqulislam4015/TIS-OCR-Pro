@echo off
setlocal
title TIS OCR Pro - push to GitHub
cd /d "%~dp0"
echo ============================================================
echo   Uploading TIS OCR Pro to github.com/tariqulislam4015/TIS-OCR-Pro
echo ============================================================
where git >nul 2>nul || (echo [X] Git is not installed. Install it from https://git-scm.com and run again. & pause & exit /b 1)
if not exist .git git init -q -b main
git config user.name >nul 2>nul || git config user.name "Tariqul Islam"
git config user.email >nul 2>nul || git config user.email "116960382+tariqulislam4015@users.noreply.github.com"
if exist _github_setup (
  xcopy /E /I /Y /Q _github_setup .github >nul
  rmdir /S /Q _github_setup
)
git add -A
git commit -q -m "Add automatic Windows build and release (Installer + Portable)" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>" -m "Claude-Session: https://claude.ai/code/session_01LDaCg83jxPv5nFQ14RrWgh"
git remote remove origin >nul 2>nul
git remote add origin https://github.com/tariqulislam4015/TIS-OCR-Pro.git
echo.
echo Pushing code (a GitHub sign-in window may open the first time - sign in and allow)...
git push -u origin main || (echo [X] Push failed. & pause & exit /b 1)
echo.
echo ============================================================
echo   DONE!  Repo: https://github.com/tariqulislam4015/TIS-OCR-Pro
echo   GitHub is now building the Installer + Portable (Actions tab).
echo ============================================================
start "" https://github.com/tariqulislam4015/TIS-OCR-Pro
pause
