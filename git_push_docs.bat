@echo off
chcp 65001 >nul 2>&1
setlocal

:: ============================================================
::  GitHub Documentation Helper
::  - Quickly commit and push README/docs updates
::  - No EXE build (faster than build_deploy.bat)
:: ============================================================

echo.
echo ============================================================
echo   GitHub Docs Update Helper
echo ============================================================
echo.

:: Check Git
where git >nul 2>&1
if errorlevel 1 (
    echo [ERROR] git is not installed.
    pause
    exit /b 1
)

:: Check Repo
if not exist ".git" (
    echo [INFO] Initializing new git repository...
    git init
    git branch -M main
    echo.
)

:: Add Files
echo [STEP 1] Staging files...
git add README.md
git add REPO_INFO.txt
git add *.py
git add *.bat

:: Commit
echo [STEP 2] Committing...
set /p "COMMIT_MSG=Enter commit message (default: Update docs): "
if "%COMMIT_MSG%"=="" set "COMMIT_MSG=Update docs"
git commit -m "%COMMIT_MSG%"

:: Push
echo [STEP 3] Pushing to GitHub...
git push origin main

if errorlevel 1 (
    echo.
    echo [WARN] Push failed. Check your remote origin URL.
    echo        Example: git remote add origin https://github.com/Start-to/cool_macro.git
    echo.
) else (
    echo.
    echo [SUCCESS] Pushed to GitHub successfully!
    echo.
)

pause
