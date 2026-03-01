#!/bin/bash
# 행정검수기 실행 스크립트
# Finder에서 더블클릭하면 바로 실행됩니다.

# ── 이 파일 위치로 이동 ─────────────────────
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

# ── 화면 정리 ──────────────────────────────
clear
echo "================================================"
echo "  🎬  행정검수기  v1.0"
echo "  영화·드라마 캐스팅 배우 출연 검수 도구"
echo "================================================"
echo ""

# ── Python 탐색 (tkinter + Tk9 호환 버전 우선) ──
find_python() {
    # Homebrew Python (최신 Tk 포함, 가장 우선)
    for py in \
        "/opt/homebrew/bin/python3.14" \
        "/opt/homebrew/bin/python3.13" \
        "/opt/homebrew/bin/python3.12" \
        "/opt/homebrew/bin/python3.11" \
        "/opt/homebrew/bin/python3" \
        "/usr/local/bin/python3" \
        "/usr/bin/python3" \
        "$(which python3 2>/dev/null)"; do
        if [ -x "$py" ]; then
            # tkinter 실제 동작 테스트 (창 생성까지)
            if "$py" -c "
import tkinter as tk
root = tk.Tk()
root.withdraw()
root.destroy()
" 2>/dev/null; then
                echo "$py"
                return 0
            fi
        fi
    done
    return 1
}

echo "⏳  Python 환경을 확인하는 중..."
PYTHON=$(find_python)
if [ -z "$PYTHON" ]; then
    echo "❌  오류: 사용 가능한 Python 3를 찾을 수 없습니다."
    echo ""
    echo "해결 방법:"
    echo "  1. https://brew.sh 에서 Homebrew 설치"
    echo "  2. 터미널에서 실행: brew install python-tk"
    echo ""
    read -p "확인 후 엔터를 누르세요..."
    exit 1
fi
echo "✅  Python: $PYTHON ($("$PYTHON" --version 2>&1))"
echo ""

# ── 필수 패키지 확인 및 자동 설치 ───────────
install_if_missing() {
    local pkg="$1"
    local import_name="$2"
    if ! "$PYTHON" -c "import $import_name" 2>/dev/null; then
        echo "📦  $pkg 설치 중... (최초 1회만)"
        "$PYTHON" -m pip install "$pkg" --quiet --break-system-packages 2>/dev/null || \
        "$PYTHON" -m pip install "$pkg" --user --quiet 2>/dev/null || \
        "$PYTHON" -m pip install "$pkg" --quiet 2>/dev/null || true
        if "$PYTHON" -c "import $import_name" 2>/dev/null; then
            echo "   → 설치 완료 ✅"
        else
            echo "   → 설치 실패 (수동 설치 필요: pip install $pkg)"
        fi
    else
        echo "✅  $pkg"
    fi
}

echo "── 패키지 확인 중 ──────────────────────────"
install_if_missing "customtkinter" "customtkinter"
install_if_missing "pandas" "pandas"
install_if_missing "openpyxl" "openpyxl"
install_if_missing "pillow" "PIL"
echo ""

# ── 앱 실행 ────────────────────────────────
echo "🚀  행정검수기를 시작합니다..."
echo "   (앱이 열리면 이 창을 닫아도 됩니다)"
echo ""

"$PYTHON" "$SCRIPT_DIR/main.py"

echo ""
echo "행정검수기가 종료되었습니다."
sleep 1
