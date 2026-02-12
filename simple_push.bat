@echo off
chcp 65001 >nul 2>&1
setlocal

:: ============================================================
::  GitHub 단순 업로드 스크립트
::  - 빌드 없이 소스 코드와 문서만 빠르게 업로드
:: ============================================================

echo.
echo ============================================================
echo   GitHub 업로드 (소스코드 + 문서)
echo ============================================================
echo.

:: Git 설치 확인
where git >nul 2>&1
if errorlevel 1 (
    echo [ERROR] git이 설치되어 있지 않습니다.
    pause
    exit /b 1
)

:: 저장소 확인
if not exist ".git" (
    echo [INFO] git 저장소 초기화 중...
    git init
    git branch -M main
    echo.
)

:: 파일 추가
echo [STEP 1] 변경 사항 추가 중...
git add README.md
git add REPO_INFO.txt
git add *.py
git add *.bat
git add *.md

:: 커밋
echo [STEP 2] 커밋 중...
set /p "COMMIT_MSG=커밋 메시지를 입력하세요 (엔터 시 기본값): "
if "%COMMIT_MSG%"=="" set "COMMIT_MSG=구현 완료 및 문서 업데이트"
git commit -m "%COMMIT_MSG%"

:: 리모트 확인 및 설정
git remote get-url origin >nul 2>&1
if errorlevel 1 (
    echo [INFO] 원격 저장소 연결 중...
    git remote add origin https://github.com/rochelobeJYJ/MacroTool.git
) else (
    echo [INFO] 원격 저장소 주소 업데이트 중...
    git remote set-url origin https://github.com/rochelobeJYJ/MacroTool.git
)

:: 푸시
echo [STEP 3] GitHub에 푸시 중...
git push origin main

if errorlevel 1 (
    echo.
    echo [WARN] 푸시 실패! 원격 저장소 주소를 확인하세요.
    echo        예: git remote add origin https://github.com/rochelobeJYJ/MacroTool.git
    echo.
) else (
    echo.
    echo [SUCCESS] 성공적으로 업로드되었습니다!
    echo.
)

pause
