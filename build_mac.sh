#!/bin/bash
# 행정검수기 - macOS 배포용 빌드 스크립트

set -e

echo "================================================"
echo "  행정검수기 - macOS 빌드"
echo "================================================"
echo ""

# ── Python 탐색 (tkinter 실제 동작 기준) ──
find_python() {
    for py in \
        "/opt/homebrew/bin/python3.14" \
        "/opt/homebrew/bin/python3.13" \
        "/opt/homebrew/bin/python3.12" \
        "/opt/homebrew/bin/python3.11" \
        "/opt/homebrew/bin/python3" \
        "/usr/local/bin/python3" \
        "$(which python3 2>/dev/null)"; do
        if [ -x "$py" ]; then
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

echo "[1/4] Python 환경 확인 중..."
PYTHON=$(find_python || true)
if [ -z "$PYTHON" ]; then
    echo ""
    echo "[오류] tkinter 지원 Python을 찾을 수 없습니다."
    echo ""
    echo "다음 명령어로 설치해주세요:"
    echo "  brew install python-tk"
    echo ""
    echo "Homebrew가 없다면 먼저 설치:"
    echo "  /bin/bash -c \"\$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)\""
    exit 1
fi
echo "  Python: $PYTHON ($($PYTHON --version 2>&1))"

# ── 의존성 설치 ──
echo ""
echo "[2/4] 패키지 설치 중..."
$PYTHON -m pip install customtkinter pandas openpyxl pillow pyinstaller \
    --quiet --break-system-packages 2>/dev/null || \
$PYTHON -m pip install customtkinter pandas openpyxl pillow pyinstaller \
    --quiet 2>/dev/null || true

# ── .command 파일 실행 권한 ──
echo ""
echo "[3/4] 실행 파일 설정 중..."
chmod +x 행정검수기.command 2>/dev/null || true
xattr -d com.apple.quarantine 행정검수기.command 2>/dev/null || true
echo "  행정검수기.command 준비 완료"

# ── 아이콘 생성 ──
echo ""
echo "[4/4] 아이콘 생성 중..."
$PYTHON -c "from main import ensure_icon; ensure_icon()" 2>/dev/null || true

echo ""
echo "================================================"
echo "  ✅  빌드 완료!"
echo ""
echo "  실행 방법:"
echo "  → Finder에서 '행정검수기.command' 더블클릭"
echo "  → Terminal이 잠깐 열리고 앱이 실행됩니다"
echo ""
echo "  배포 시: 행정검수기.command + main.py 를 함께 전달"
echo "  (받는 분도 Python + 패키지 설치 필요)"
echo "================================================"
