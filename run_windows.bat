@echo off
chcp 65001 > nul
title SAP Financial Data Extractor

echo.
echo =================================================
echo   SAP Financial Data Extractor -- 시작 중...
echo =================================================
echo.

REM ── 스크립트 위치로 이동 ──
cd /d "%~dp0"

REM ── Python 찾기 ──
set PYTHON=
where python >nul 2>&1 && set PYTHON=python
if not defined PYTHON where py >nul 2>&1 && set PYTHON=py
if not defined PYTHON where python3 >nul 2>&1 && set PYTHON=python3

if not defined PYTHON (
    echo [오류] Python 3.8 이상이 설치되어 있지 않습니다.
    echo.
    echo 설치 방법:
    echo   1. https://www.python.org/downloads/ 방문
    echo   2. "Download Python 3.x" 클릭 후 설치
    echo   3. 설치 시 "Add Python to PATH" 체크 필수
    echo.
    pause
    exit /b 1
)

REM ── 버전 검증 (3.8+) ──
%PYTHON% -c "import sys; sys.exit(0 if sys.version_info >= (3,8) else 1)" >nul 2>&1
if errorlevel 1 (
    echo [오류] Python 3.8 이상이 필요합니다. 현재 버전:
    %PYTHON% --version
    pause
    exit /b 1
)

for /f "delims=" %%V in ('%PYTHON% --version') do echo [확인] %%V 발견

REM ── 가상환경 설정 ──
set VENV=%~dp0.venv

REM 가상환경이 있어도 Python이 실행 안 되면 (경로 변경 등) 재생성
if exist "%VENV%\Scripts\python.exe" (
    "%VENV%\Scripts\python.exe" --version >nul 2>&1
    if errorlevel 1 (
        echo [경고] 가상환경 손상 감지 - 재생성 중...
        rmdir /s /q "%VENV%"
    )
)

if not exist "%VENV%\Scripts\python.exe" (
    echo.
    echo 가상환경 생성 중 ^(최초 1회, 잠시 기다려 주세요^)...
    %PYTHON% -m venv "%VENV%"
    if errorlevel 1 (
        echo [오류] 가상환경 생성 실패
        pause
        exit /b 1
    )
    echo [완료] 가상환경 생성 완료
)

set PYTHON_VENV=%VENV%\Scripts\python.exe
set PIP_VENV=%VENV%\Scripts\pip.exe

REM ── 패키지 설치 ──
echo.
echo 패키지 확인 및 설치 중...
"%PIP_VENV%" install --quiet --no-cache-dir --upgrade pip 2>nul
"%PIP_VENV%" install --quiet --no-cache-dir -r "%~dp0requirements.txt"

if errorlevel 1 (
    echo.
    echo [오류] 패키지 설치 실패. 인터넷 연결을 확인하세요.
    echo requirements.txt 경로: %~dp0requirements.txt
    pause
    exit /b 1
)

echo [완료] 패키지 준비 완료
echo.
echo 앱 실행 중...
echo =================================================

REM ── 앱 실행 ──
"%PYTHON_VENV%" "%~dp0main.py"

if errorlevel 1 (
    echo.
    echo [경고] 앱이 오류로 종료되었습니다.
    echo 위 오류 내용을 캡처하여 지원팀에 문의하세요.
    pause
)
