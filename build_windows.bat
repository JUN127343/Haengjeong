@echo off
chcp 65001 > nul
echo ================================================
echo  행정검수기 - Windows EXE 빌드
echo ================================================
echo.

:: Python 확인
python --version > nul 2>&1
if errorlevel 1 (
    echo [오류] Python이 설치되지 않았습니다.
    echo Python 3.10 이상을 설치하고 PATH에 추가해주세요.
    echo https://www.python.org/downloads/
    pause
    exit /b 1
)
python --version

:: pip 확인
pip --version > nul 2>&1
if errorlevel 1 (
    echo [오류] pip를 찾을 수 없습니다.
    echo python -m ensurepip --upgrade 를 실행해주세요.
    pause
    exit /b 1
)

:: ── 의존성 설치 ──────────────────────────────────
echo.
echo [1/3] 의존성 패키지 설치 중...
pip install -r requirements.txt
if errorlevel 1 (
    echo [오류] 패키지 설치 실패. 위 오류 메시지를 확인해주세요.
    pause
    exit /b 1
)
echo  완료

:: ── 아이콘 생성 ──────────────────────────────────
echo.
echo [2/3] 아이콘 생성 중...
python -c "from main import ensure_icon; ensure_icon()"
if exist icon.ico (
    echo  icon.ico 생성 완료
) else (
    echo  icon.ico 생성 실패 (아이콘 없이 빌드됩니다)
)

:: ── 아이콘·데이터 옵션 조합 ──────────────────────
set ICON_OPT=
if exist icon.ico (
    set ICON_OPT=--icon="icon.ico"
)

set DATA_OPT=
if exist icon.png (
    set DATA_OPT=--add-data icon.png;.
)

:: ── PyInstaller 빌드 ──────────────────────────────
echo.
echo [3/3] EXE 빌드 중... (수 분 소요될 수 있습니다)
echo.

pyinstaller ^
    --onefile ^
    --windowed ^
    --name "행정검수기" ^
    %ICON_OPT% ^
    %DATA_OPT% ^
    --hidden-import customtkinter ^
    --hidden-import openpyxl ^
    --hidden-import openpyxl.styles ^
    --hidden-import openpyxl.utils ^
    --hidden-import pandas ^
    --hidden-import pandas.io.formats.excel ^
    --hidden-import PIL ^
    --hidden-import PIL.Image ^
    --hidden-import PIL.ImageDraw ^
    --hidden-import PIL.ImageFont ^
    --hidden-import PIL.ImageTk ^
    --hidden-import PIL._tkinter_finder ^
    --collect-all customtkinter ^
    --collect-all PIL ^
    --collect-all openpyxl ^
    main.py

if errorlevel 1 (
    echo.
    echo [오류] 빌드 실패. 위 오류 메시지를 확인해주세요.
    pause
    exit /b 1
)

echo.
echo ================================================
echo  ✅ 빌드 완료!
echo.
echo  빌드된 파일: dist\행정검수기.exe
echo  배포 시 dist\행정검수기.exe 파일 하나만 전달하면 됩니다.
echo ================================================
pause
