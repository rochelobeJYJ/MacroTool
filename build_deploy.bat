@echo off
setlocal enabledelayedexpansion

:: ============================================================
::  MacroTool Build and Deploy Script
:: ============================================================

set "APP_NAME=MacroTool"
set "VERSION=v1.0"
set "ZIP_NAME=%APP_NAME%_%VERSION%.zip"
set "MAIN_SCRIPT=macro_tool.py"
set "ANACONDA=C:\Users\user\anaconda3"

echo.
echo ============================================================
echo   %APP_NAME% Build and Deploy (%VERSION%)
echo ============================================================
echo.

:: --- STEP 0: Check ---
echo [STEP 0] Checking Anaconda...
if not exist "%ANACONDA%\python.exe" (
    echo [ERROR] Anaconda not found at %ANACONDA%
    pause & exit /b 1
)
"%ANACONDA%\python.exe" --version
echo   OK
echo.

:: --- STEP 1: PyInstaller ---
echo [STEP 1] Checking PyInstaller...
"%ANACONDA%\python.exe" -c "import PyInstaller; print('  v' + PyInstaller.__version__)" 2>nul
if errorlevel 1 (
    echo   Installing PyInstaller...
    "%ANACONDA%\python.exe" -m pip install pyinstaller
)
echo   OK
echo.

:: --- STEP 2: Clean ---
echo [STEP 2] Cleaning...
if exist "dist\%APP_NAME%" rmdir /s /q "dist\%APP_NAME%"
if exist "build" rmdir /s /q "build"
if exist "%APP_NAME%.spec" del /f /q "%APP_NAME%.spec"
if exist "%ZIP_NAME%" del /f /q "%ZIP_NAME%"
echo   OK
echo.

:: --- STEP 3: Build ---
echo [STEP 3] Building with PyInstaller...
echo   (this may take a few minutes)
echo.

"%ANACONDA%\Scripts\pyinstaller.exe" --noconfirm --clean --onedir --noconsole --name "%APP_NAME%" --add-binary "%ANACONDA%\Library\bin\tcl86t.dll;." --add-binary "%ANACONDA%\Library\bin\tk86t.dll;." --add-data "%ANACONDA%\Library\lib\tcl8.6;tcl\tcl8.6" --add-data "%ANACONDA%\Library\lib\tk8.6;tcl\tk8.6" --exclude-module matplotlib --exclude-module scipy --exclude-module PIL --exclude-module cv2 --exclude-module IPython --exclude-module jupyter --exclude-module notebook --exclude-module nbformat --exclude-module pytest --exclude-module sphinx --exclude-module setuptools --exclude-module wheel --exclude-module pip --exclude-module tkinter.test --exclude-module unittest --exclude-module xmlrpc --exclude-module curses --exclude-module lib2to3 --exclude-module PyQt5 --exclude-module PyQt6 --exclude-module PySide2 --exclude-module PySide6 --exclude-module zmq --exclude-module black --exclude-module babel --exclude-module jinja2 --exclude-module cryptography --exclude-module bcrypt --exclude-module certifi --exclude-module yapf_third_party --exclude-module blib2to3 --exclude-module sqlite3 --exclude-module jsonschema "%MAIN_SCRIPT%"

if not exist "dist\%APP_NAME%\%APP_NAME%.exe" (
    echo.
    echo [ERROR] Build FAILED - exe not found
    echo   Try manually in Anaconda Prompt. See BUILD_GUIDE.md
    pause & exit /b 1
)

echo.
echo   [OK] Build successful!
echo.

:: --- STEP 4: Clean temp ---
echo [STEP 4] Cleaning temp files...
if exist "build" rmdir /s /q "build"
if exist "%APP_NAME%.spec" del /f /q "%APP_NAME%.spec"
echo   OK
echo.

:: --- STEP 5: ZIP ---
echo [STEP 5] Creating %ZIP_NAME%...

powershell -NoProfile -ExecutionPolicy Bypass -Command "Compress-Archive -Path 'dist\%APP_NAME%' -DestinationPath '%ZIP_NAME%' -Force"

if not exist "%ZIP_NAME%" (
    echo [ERROR] ZIP failed
    pause & exit /b 1
)

for %%F in (%ZIP_NAME%) do set "ZIP_SIZE=%%~zF"
set /a "ZIP_MB=%ZIP_SIZE% / 1048576"
echo   [OK] %ZIP_NAME% (%ZIP_MB% MB)
echo.

:: --- STEP 6: GitHub (optional) ---
echo ============================================================
echo   Build complete!
echo ============================================================
echo.
set /p "GIT_PUSH=Push to GitHub? (Y/N): "

if /i "%GIT_PUSH%"=="Y" (
    where git >nul 2>&1
    if errorlevel 1 ( echo [ERROR] git not found & pause & exit /b 1 )
    if not exist ".git" ( git init & git branch -M main )
    (echo dist/& echo build/& echo __pycache__/& echo *.spec& echo *.zip& echo *.pyc& echo macro_memo.txt) > .gitignore
    git add .
    git commit -m "Release %VERSION%"
    
    :: 리모트 설정
    git remote get-url origin >nul 2>&1
    if errorlevel 1 (
        git remote add origin https://github.com/rochelobeJYJ/MacroTool.git
    ) else (
        git remote set-url origin https://github.com/rochelobeJYJ/MacroTool.git
    )
    
    git push origin main
    echo.
    echo   Upload %ZIP_NAME% to GitHub Releases manually.
) else (
    echo   Skipped.
)

echo.
echo ============================================================
echo   All done!
echo   EXE: dist\%APP_NAME%\%APP_NAME%.exe
echo   ZIP: %ZIP_NAME%
echo ============================================================
pause
