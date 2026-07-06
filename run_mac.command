#!/bin/bash
# ─────────────────────────────────────────────────────────────
#  SAP Financial Data Extractor — Mac Launcher
#  이 파일을 더블클릭하면 앱이 실행됩니다.
# ─────────────────────────────────────────────────────────────

DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$DIR"

echo -e "\033]0;SAP Financial Data Extractor\007"
echo ""
echo "================================================="
echo "  SAP Financial Data Extractor — 시작 중..."
echo "================================================="
echo ""

# ── Python 3 확인 ──
PYTHON=""
for cmd in python3 python; do
    if command -v "$cmd" &>/dev/null; then
        VER=$("$cmd" --version 2>&1 | grep -oE '[0-9]+\.[0-9]+' | head -1)
        MAJOR=$(echo "$VER" | cut -d. -f1)
        MINOR=$(echo "$VER" | cut -d. -f2)
        if [ "$MAJOR" -ge 3 ] && [ "$MINOR" -ge 8 ]; then
            PYTHON="$cmd"
            break
        fi
    fi
done

if [ -z "$PYTHON" ]; then
    echo "❌ Python 3.8 이상이 필요합니다."
    echo ""
    echo "설치 방법:"
    echo "  1. https://www.python.org/downloads/ 에서 다운로드"
    echo "  2. 또는 터미널에서: brew install python3"
    echo ""
    read -rp "Enter 키를 눌러 종료..."
    exit 1
fi

echo "✅ Python 확인: $($PYTHON --version 2>&1)"

# ── 가상환경 설정 ──
VENV="$DIR/.venv"

# 가상환경이 있어도 Python 인터프리터가 깨진 경우(경로 변경 등) 재생성
VENV_PYTHON="$VENV/bin/python"
if [ -d "$VENV" ] && ! "$VENV_PYTHON" --version &>/dev/null 2>&1; then
    echo "⚠ 가상환경 손상 감지 — 재생성 중..."
    rm -rf "$VENV"
fi

if [ ! -d "$VENV" ]; then
    echo "가상환경 생성 중 (최초 1회)..."
    "$PYTHON" -m venv "$VENV"
    if [ $? -ne 0 ]; then
        echo "❌ 가상환경 생성 실패"
        read -rp "Enter 키를 눌러 종료..."
        exit 1
    fi
    # pip가 없는 Python 배포판 대응 (python.org 3.12+ 등)
    "$VENV/bin/python" -m ensurepip --upgrade 2>/dev/null || true
    echo "✅ 가상환경 생성 완료"
fi

PYTHON_VENV="$VENV/bin/python"

# ── pip 업그레이드 — pip 스크립트 대신 python -m pip 사용 (항상 동작) ──
echo "패키지 확인 중..."
"$PYTHON_VENV" -m pip install --quiet --no-cache-dir --upgrade pip 2>/dev/null

# ── 패키지 설치 ──
INSTALL_LOG=$("$PYTHON_VENV" -m pip install --no-cache-dir -r "$DIR/requirements.txt" 2>&1)
INSTALL_EXIT=$?

# 실제 오류(ERROR:)만 필터링해서 표시
ERRORS=$(echo "$INSTALL_LOG" | grep -i "^ERROR\|could not\|No matching\|failed to\|error:" | grep -v "WARNING")
if [ $INSTALL_EXIT -ne 0 ] || [ -n "$ERRORS" ]; then
    echo ""
    echo "❌ 패키지 설치 중 오류 발생:"
    echo "$ERRORS"
    echo ""
    echo "전체 로그:"
    echo "$INSTALL_LOG"
    echo ""
    read -rp "Enter 키를 눌러 종료..."
    exit 1
fi

echo "✅ 패키지 준비 완료"
echo ""
echo "앱 실행 중..."
echo "================================================="
echo ""

# ── 앱 실행 ──
"$PYTHON_VENV" "$DIR/main.py"

EXIT_CODE=$?
if [ $EXIT_CODE -ne 0 ]; then
    echo ""
    echo "⚠ 앱이 오류로 종료되었습니다 (코드: $EXIT_CODE)"
    echo "아래 내용을 캡처하여 지원팀에 문의하세요."
    read -rp "Enter 키를 눌러 닫기..."
fi
