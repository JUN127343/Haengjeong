"""
행정검수기 - 영화/드라마 캐스팅 디렉터용 배우 출연 검수 도구
"""
from __future__ import annotations
import sys
import os
import platform
import subprocess
import tkinter as tk
from tkinter import filedialog, messagebox
import threading
from typing import Optional

# customtkinter import
try:
    import customtkinter as ctk
except ImportError:
    print("customtkinter가 설치되지 않았습니다.")
    print("pip install customtkinter 를 실행해주세요.")
    sys.exit(1)

try:
    import pandas as pd
except ImportError:
    print("pandas가 설치되지 않았습니다.")
    print("pip install pandas 를 실행해주세요.")
    sys.exit(1)

try:
    import openpyxl
except ImportError:
    print("openpyxl이 설치되지 않았습니다.")
    print("pip install openpyxl 를 실행해주세요.")
    sys.exit(1)


# ─────────────────────────────────────────────
# 아이콘 자동 생성
# ─────────────────────────────────────────────
def ensure_icon():
    """실행 파일과 같은 디렉터리에 아이콘을 자동 생성한다.

    PyInstaller frozen 빌드 대응:
      - 번들 데이터는 sys._MEIPASS 에 전개된다 → icon.png 탐색 우선
      - 쓰기 대상(ico/icns)은 EXE 배치 폴더(sys.executable 위치)에 저장
    """
    try:
        from PIL import Image, ImageDraw
    except ImportError:
        return None, None

    # ── 경로 결정 ──────────────────────────────────────────
    if getattr(sys, 'frozen', False):
        # PyInstaller: 번들 리소스는 _MEIPASS 에 전개됨
        meipass   = getattr(sys, '_MEIPASS', '')
        exe_dir   = os.path.dirname(sys.executable)
        bundled   = os.path.join(meipass, "icon.png")
        # 번들에 icon.png 가 있으면 그걸 읽기용으로 사용
        base_dir  = meipass if (meipass and os.path.exists(bundled)) else exe_dir
        write_dir = exe_dir   # ico / icns 생성은 EXE 옆에
    else:
        base_dir  = os.path.dirname(os.path.abspath(__file__))
        write_dir = base_dir

    png_path = os.path.join(base_dir, "icon.png")

    # icon.png 가 없으면 write_dir 에 생성
    if not os.path.exists(png_path):
        png_path = os.path.join(write_dir, "icon.png")
        if not os.path.exists(png_path):
            try:
                img = Image.new("RGBA", (256, 256), (30, 80, 170, 255))
                draw = ImageDraw.Draw(img)
                draw.ellipse([20, 20, 236, 236], fill=(50, 120, 220, 255))
                draw.ellipse([60, 60, 196, 196], fill=(255, 255, 255, 255))
                draw.polygon([(95, 80), (95, 176), (180, 128)], fill=(30, 80, 170, 255))
                img.save(png_path)
            except Exception:
                pass

    # Windows: .ico 생성
    ico_path = os.path.join(write_dir, "icon.ico")
    if not os.path.exists(ico_path) and os.path.exists(png_path):
        try:
            img = Image.open(png_path)
            img.save(ico_path, format="ICO",
                     sizes=[(256, 256), (64, 64), (32, 32), (16, 16)])
        except Exception:
            pass

    # macOS: .icns 생성 (iconutil 사용)
    icns_path = os.path.join(write_dir, "icon.icns")
    if not os.path.exists(icns_path) and os.path.exists(png_path) \
            and platform.system() == "Darwin":
        try:
            iconset_dir = os.path.join(write_dir, "icon.iconset")
            os.makedirs(iconset_dir, exist_ok=True)
            img = Image.open(png_path)
            for s in [16, 32, 64, 128, 256, 512]:
                img.resize((s, s),     Image.LANCZOS).save(
                    os.path.join(iconset_dir, f"icon_{s}x{s}.png"))
                img.resize((s * 2, s * 2), Image.LANCZOS).save(
                    os.path.join(iconset_dir, f"icon_{s}x{s}@2x.png"))
            subprocess.run(
                ["/usr/bin/iconutil", "-c", "icns", iconset_dir, "-o", icns_path],
                check=False, capture_output=True
            )
        except Exception:
            pass

    return png_path, ico_path if platform.system() == "Windows" else icns_path


# ─────────────────────────────────────────────
# 한글 폰트 감지
# ─────────────────────────────────────────────
def get_korean_font(size=14):
    system = platform.system()
    if system == "Darwin":
        return ("Apple SD Gothic Neo", size)
    elif system == "Windows":
        # "Malgun Gothic" 은 "맑은 고딕" 의 영문명 (Vista+).
        # PyInstaller frozen 환경에서 유니코드 폰트명보다 ASCII 명이 안정적.
        return ("Malgun Gothic", size)
    else:
        return ("DejaVu Sans", size)


# ─────────────────────────────────────────────
# 데이터 로더
# ─────────────────────────────────────────────
WATERMARK_KEYWORDS = ["페이지", "page", "PAGE"]


def is_watermark_row(row_series):
    """병합셀 워터마크 텍스트 행 여부 판단"""
    vals = [str(v).strip() for v in row_series if pd.notna(v)]
    if not vals:
        return False
    combined = " ".join(vals)
    for kw in WATERMARK_KEYWORDS:
        if kw in combined and len(vals) <= 3:
            return True
    return False


def load_excel(filepath):
    """
    엑셀 파일을 로드하고 정제된 DataFrame 반환.
    헤더 행 자동 탐색 + 워터마크 행 제거 + 병합셀 처리.
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active

    # 병합 셀 값 캐싱
    merge_values = {}
    for mc in ws.merged_cells.ranges:
        top_left = ws.cell(mc.min_row, mc.min_col).value
        for row in range(mc.min_row, mc.max_row + 1):
            for col in range(mc.min_col, mc.max_col + 1):
                merge_values[(row, col)] = top_left

    rows = []
    for r_idx, row in enumerate(ws.iter_rows(values_only=False), 1):
        row_data = []
        for c_idx, cell in enumerate(row, 1):
            if (r_idx, c_idx) in merge_values:
                row_data.append(merge_values[(r_idx, c_idx)])
            else:
                row_data.append(cell.value)
        rows.append(row_data)

    # 헤더 행 탐지: 필수 열이 모두 있는 첫 번째 행
    header_idx = None
    required_cols = {"이름", "배역명", "회"}
    for i, row in enumerate(rows):
        row_str = {str(v).strip() for v in row if v is not None}
        if required_cols.issubset(row_str):
            header_idx = i
            break

    if header_idx is None:
        raise ValueError(
            "헤더 행(이름, 배역명, 회)을 찾을 수 없습니다.\n"
            "파일 형식을 확인해주세요.\n\n"
            "1행에 '회', '배역명', '이름' 등의 헤더가 있어야 합니다."
        )

    headers = []
    for i, v in enumerate(rows[header_idx]):
        if v is not None:
            headers.append(str(v).strip())
        else:
            headers.append(f"_col_{i}")

    data_rows = rows[header_idx + 1:]
    df = pd.DataFrame(data_rows, columns=headers)

    # 워터마크 행 제거
    df = df[~df.apply(is_watermark_row, axis=1)]

    # 완전히 빈 행 제거
    df = df.dropna(how="all")

    df = df.reset_index(drop=True)
    # 원본 엑셀 행 번호 (1-based, 헤더 이후)
    df["_row_num"] = [header_idx + 2 + i for i in range(len(df))]

    return df


# ─────────────────────────────────────────────
# 결과 테이블 위젯
# ─────────────────────────────────────────────
class ResultTable(ctk.CTkScrollableFrame):
    """스크롤 가능한 표 형태 결과 위젯"""

    HEADER_COLOR = "#1a4fa0"
    ROW_COLOR_ODD = "#f0f4fb"
    ROW_COLOR_EVEN = "#dce6f7"
    TEXT_COLOR = "#1a1a1a"
    HEADER_TEXT_COLOR = "#ffffff"

    def __init__(self, master, **kwargs):
        super().__init__(master, **kwargs)
        self._columns = []
        self._col_weights = []
        self._font_family = get_korean_font()[0]

    def clear(self):
        for widget in self.winfo_children():
            widget.destroy()
        self._columns = []

    def show_message(self, msg, color="#1a4fa0"):
        self.clear()
        lbl = ctk.CTkLabel(
            self, text=msg,
            font=ctk.CTkFont(family=self._font_family, size=16),
            text_color=color, wraplength=600, justify="center"
        )
        lbl.grid(row=0, column=0, padx=20, pady=40)

    def set_columns(self, columns, col_weights=None):
        self.clear()
        self._columns = columns
        self._col_weights = col_weights or [1] * len(columns)
        for c, (col, w) in enumerate(zip(columns, self._col_weights)):
            self.grid_columnconfigure(c, weight=w, minsize=60)
            lbl = ctk.CTkLabel(
                self, text=col,
                font=ctk.CTkFont(family=self._font_family, size=15, weight="bold"),
                text_color=self.HEADER_TEXT_COLOR,
                fg_color=self.HEADER_COLOR,
                corner_radius=0, anchor="center", height=40
            )
            lbl.grid(row=0, column=c, padx=1, pady=(0, 1), sticky="nsew")

    def add_row(self, values, row_idx):
        bg = self.ROW_COLOR_ODD if row_idx % 2 == 1 else self.ROW_COLOR_EVEN
        for c, val in enumerate(values):
            txt = "" if val is None else str(val)
            lbl = ctk.CTkLabel(
                self, text=txt,
                font=ctk.CTkFont(family=self._font_family, size=14),
                text_color=self.TEXT_COLOR,
                fg_color=bg,
                corner_radius=0, anchor="center", height=36,
                wraplength=280
            )
            lbl.grid(row=row_idx, column=c, padx=1, pady=1, sticky="nsew")


# ─────────────────────────────────────────────
# 메인 앱
# ─────────────────────────────────────────────
class AdminInspectorApp(ctk.CTk):
    APP_NAME = "행정검수기"
    VERSION = "1.0"

    def __init__(self):
        super().__init__()

        ctk.set_appearance_mode("Light")
        ctk.set_default_color_theme("blue")

        self.title(f"🎬 {self.APP_NAME}")
        self.geometry("1020x800")
        self.minsize(800, 600)

        self._df: Optional[pd.DataFrame] = None
        self._filepath: str = ""
        self.FONT_FAMILY = get_korean_font()[0]

        self._setup_icon()
        self._build_ui()

    def _setup_icon(self):
        png_path, _ = ensure_icon()
        if png_path and os.path.exists(png_path):
            try:
                from PIL import Image, ImageTk
                img = Image.open(png_path).resize((64, 64), Image.LANCZOS)
                self._icon_img = ImageTk.PhotoImage(img)
                self.iconphoto(True, self._icon_img)
            except Exception:
                pass

    # ── UI 구축 ──────────────────────────────
    def _build_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(4, weight=1)

        # ── 타이틀 바
        title_frame = ctk.CTkFrame(self, fg_color="#1a4fa0", corner_radius=0)
        title_frame.grid(row=0, column=0, sticky="ew")
        ctk.CTkLabel(
            title_frame,
            text=f"🎬  {self.APP_NAME}",
            font=ctk.CTkFont(family=self.FONT_FAMILY, size=26, weight="bold"),
            text_color="white"
        ).pack(side="left", pady=14, padx=24)
        ctk.CTkLabel(
            title_frame,
            text=f"v{self.VERSION}  |  영화·드라마 캐스팅 배우 출연 검수 도구",
            font=ctk.CTkFont(family=self.FONT_FAMILY, size=13),
            text_color="#b0c8f0"
        ).pack(side="left", pady=14)

        # ── 파일 열기 영역
        file_frame = ctk.CTkFrame(self, corner_radius=10)
        file_frame.grid(row=1, column=0, sticky="ew", padx=18, pady=(14, 6))
        file_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkButton(
            file_frame,
            text="📂  엑셀 파일 열기",
            command=self._open_file,
            font=ctk.CTkFont(family=self.FONT_FAMILY, size=16, weight="bold"),
            height=50, width=210, corner_radius=8
        ).grid(row=0, column=0, padx=14, pady=12)

        self._file_label = ctk.CTkLabel(
            file_frame,
            text="파일을 선택해주세요.  (.xlsx, .xls 지원)",
            font=ctk.CTkFont(family=self.FONT_FAMILY, size=14),
            text_color="#666666", anchor="w"
        )
        self._file_label.grid(row=0, column=1, padx=8, pady=12, sticky="ew")

        # ── 검색 영역
        search_frame = ctk.CTkFrame(self, corner_radius=10)
        search_frame.grid(row=2, column=0, sticky="ew", padx=18, pady=6)
        search_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            search_frame,
            text="배우 이름 검색 :",
            font=ctk.CTkFont(family=self.FONT_FAMILY, size=16, weight="bold"),
        ).grid(row=0, column=0, padx=14, pady=14)

        self._search_var = ctk.StringVar()
        self._search_entry = ctk.CTkEntry(
            search_frame,
            textvariable=self._search_var,
            placeholder_text="이름 입력 (부분 검색 가능, Enter 키로 검색)",
            font=ctk.CTkFont(family=self.FONT_FAMILY, size=15),
            height=48, corner_radius=8
        )
        self._search_entry.grid(row=0, column=1, padx=8, pady=14, sticky="ew")
        self._search_entry.bind("<Return>", lambda e: self._search_actor())

        ctk.CTkButton(
            search_frame,
            text="🔍  검색",
            command=self._search_actor,
            font=ctk.CTkFont(family=self.FONT_FAMILY, size=16, weight="bold"),
            height=48, width=120, corner_radius=8
        ).grid(row=0, column=2, padx=14, pady=14)

        # ── 기능 버튼
        btn_frame = ctk.CTkFrame(self, fg_color="transparent")
        btn_frame.grid(row=3, column=0, sticky="ew", padx=18, pady=4)
        btn_frame.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkButton(
            btn_frame,
            text="📋  전체 배우 목록",
            command=self._show_all_actors,
            font=ctk.CTkFont(family=self.FONT_FAMILY, size=16, weight="bold"),
            height=52, corner_radius=8,
            fg_color="#2d6a4f", hover_color="#1b4332"
        ).grid(row=0, column=0, padx=(0, 6), pady=4, sticky="ew")

        ctk.CTkButton(
            btn_frame,
            text="⚠️  이름 누락 검사",
            command=self._check_missing,
            font=ctk.CTkFont(family=self.FONT_FAMILY, size=16, weight="bold"),
            height=52, corner_radius=8,
            fg_color="#c0392b", hover_color="#922b21"
        ).grid(row=0, column=1, padx=(6, 0), pady=4, sticky="ew")

        # ── 결과 영역
        result_outer = ctk.CTkFrame(self, corner_radius=10)
        result_outer.grid(row=4, column=0, sticky="nsew", padx=18, pady=(6, 14))
        result_outer.grid_rowconfigure(1, weight=1)
        result_outer.grid_columnconfigure(0, weight=1)

        self._result_title = ctk.CTkLabel(
            result_outer,
            text="결과가 여기에 표시됩니다.",
            font=ctk.CTkFont(family=self.FONT_FAMILY, size=15, weight="bold"),
            anchor="w", text_color="#1a4fa0"
        )
        self._result_title.grid(row=0, column=0, padx=14, pady=(10, 4), sticky="ew")

        self._table = ResultTable(
            result_outer,
            corner_radius=8,
            fg_color="#ffffff",
            scrollbar_button_color="#1a4fa0"
        )
        self._table.grid(row=1, column=0, padx=8, pady=(0, 8), sticky="nsew")
        self._table.show_message("📂  엑셀 파일을 먼저 열어주세요.")

        # ── 상태바
        self._status_label = ctk.CTkLabel(
            self, text="",
            font=ctk.CTkFont(family=self.FONT_FAMILY, size=12),
            text_color="#999999", anchor="e"
        )
        self._status_label.grid(row=5, column=0, padx=18, pady=(0, 6), sticky="ew")

    # ── 파일 열기 ─────────────────────────────
    def _open_file(self):
        path = filedialog.askopenfilename(
            title="엑셀 파일 선택",
            filetypes=[("엑셀 파일", "*.xlsx *.xls"), ("모든 파일", "*.*")]
        )
        if not path:
            return
        self._load_file_async(path)

    def _load_file_async(self, path):
        self._file_label.configure(text="⏳  로딩 중...", text_color="#e67e22")
        self._set_status("파일을 읽는 중입니다...")
        self._table.show_message("⏳  파일을 불러오는 중입니다...")

        def worker():
            try:
                df = load_excel(path)
                self.after(0, lambda: self._on_load_success(path, df))
            except Exception as e:
                self.after(0, lambda err=e: self._on_load_error(str(err)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_load_success(self, path, df):
        self._df = df
        self._filepath = path
        fname = os.path.basename(path)
        self._file_label.configure(
            text=f"✅  {fname}  (데이터 {len(df)}행 로드됨)",
            text_color="#2d6a4f"
        )
        self._table.show_message(
            f"✅  파일 로드 완료!\n\n"
            f"총 {len(df)}개 행이 있습니다.\n\n"
            f"이름 검색 또는 아래 버튼을 눌러주세요."
        )
        self._result_title.configure(text="결과 영역")
        self._set_status(f"로드 완료: {fname}  |  {len(df)}행")
        self._show_toast(f"✅  파일 로드 완료! ({len(df)}행)")

    def _on_load_error(self, msg):
        self._file_label.configure(text="❌  파일 로드 실패", text_color="#c0392b")
        self._table.show_message("❌  파일 로드에 실패했습니다.", color="#c0392b")
        self._set_status("")
        messagebox.showerror("파일 열기 오류", f"파일을 읽는 중 오류가 발생했습니다:\n\n{msg}")

    # ── 배우 검색 ─────────────────────────────
    def _search_actor(self):
        if not self._check_data():
            return
        keyword = self._search_var.get().strip()
        if not keyword:
            self._show_toast("검색어를 입력해주세요.", color="#e67e22")
            self._search_entry.focus()
            return

        df = self._df
        name_col = self._get_col("이름")
        if name_col is None:
            messagebox.showerror("오류", "'이름' 열을 찾을 수 없습니다.")
            return

        mask = df[name_col].astype(str).str.contains(keyword, na=False, case=False)
        result = df[mask].copy()

        title_base = f"🔍  \"{keyword}\" 검색 결과"

        if result.empty:
            self._result_title.configure(text=title_base)
            self._table.show_message(
                f"⚠️  \"{keyword}\"에 해당하는 배우를 찾을 수 없습니다.\n\n"
                f"이름이 정확한지 확인해주세요.",
                color="#c0392b"
            )
            self._set_status(f"검색 결과 없음: {keyword}")
            return

        # 이름별 촬영회차(등장 횟수) 요약
        unique_names = result[name_col].dropna().astype(str).str.strip()
        unique_names = [n for n in unique_names.unique() if n]
        count_parts = [
            f"{n}  총 {(result[name_col].astype(str).str.strip() == n).sum()}회차"
            for n in unique_names
        ]
        count_summary = "  /  ".join(count_parts)

        self._result_title.configure(
            text=f"{title_base}  |  {count_summary}"
        )

        # 컬럼 구성: 행번호 | 회 | 배역명 | 이름 | 출연씬 | 촬영일 | 출연료
        col_labels  = ["행번호", "회",               "배역명",              "이름",    "출연씬",              "촬영일",              "출연료"]
        col_keys    = ["_row_num",
                       self._get_col("회"),
                       self._get_col("배역명"),
                       name_col,
                       self._get_col("출연씬"),
                       self._get_col("촬영일"),
                       self._get_col("출연료")]
        col_weights = [1, 1, 2, 2, 2, 2, 2]

        valid = [
            (lbl, key, w)
            for lbl, key, w in zip(col_labels, col_keys, col_weights)
            if key is not None
        ]
        labels  = [v[0] for v in valid]
        keys    = [v[1] for v in valid]
        weights = [v[2] for v in valid]

        self._table.set_columns(labels, weights)
        for i, (_, row) in enumerate(result.iterrows(), 1):
            vals = [self._fmt(row.get(k, "")) for k in keys]
            self._table.add_row(vals, i)

        self._set_status(
            f"검색 완료: \"{keyword}\"  |  {count_summary}"
        )

    # ── 전체 배우 목록 ────────────────────────
    def _show_all_actors(self):
        if not self._check_data():
            return
        df = self._df
        name_col = self._get_col("이름")
        role_col  = self._get_col("배역명")
        if name_col is None:
            messagebox.showerror("오류", "'이름' 열을 찾을 수 없습니다.")
            return

        # 이름이 있는 행만 추출
        valid = df[
            df[name_col].notna() &
            (df[name_col].astype(str).str.strip() != "")
        ].copy()
        valid["_name_str"] = valid[name_col].astype(str).str.strip()

        if valid.empty:
            self._result_title.configure(text="📋  전체 배우 목록")
            self._table.show_message("등록된 배우가 없습니다.")
            return

        # 이름별 그룹: 촬영회차(등장 수) + 배역명(중복 제거 후 쉼표 연결)
        rows_out = []
        for name, group in valid.groupby("_name_str", sort=False):
            count = len(group)
            if role_col is not None:
                roles_raw = group[role_col].dropna().astype(str).str.strip()
                roles_raw = roles_raw[roles_raw != ""]
                # 순서 유지하며 중복 제거
                seen = []
                for r in roles_raw:
                    if r not in seen:
                        seen.append(r)
                roles_str = ", ".join(seen) if seen else "-"
            else:
                roles_str = "-"
            rows_out.append((name, roles_str, count))

        # 촬영회차 많은 순 정렬
        rows_out.sort(key=lambda x: x[2], reverse=True)
        total_actors = len(rows_out)

        self._result_title.configure(
            text=f"📋  전체 배우 목록  |  총 {total_actors}명  (촬영회차 많은 순)"
        )

        self._table.set_columns(["순위", "이름", "배역명", "촬영회차"], [1, 3, 4, 2])
        for i, (name, roles, count) in enumerate(rows_out, 1):
            self._table.add_row([i, name, roles, f"{count}회"], i)

        self._set_status(f"전체 배우 {total_actors}명 표시")

    # ── 누락 검사 ─────────────────────────────
    def _check_missing(self):
        """
        D열(이름)이 비어 있는데 다른 핵심 열(회·배역명·출연씬·촬영일)에
        데이터가 있는 행 = 이름 누락 행으로 판정.
        """
        if not self._check_data():
            return
        df = self._df
        name_col = self._get_col("이름")
        if name_col is None:
            messagebox.showerror("오류", "'이름' 열을 찾을 수 없습니다.")
            return

        # 핵심 열 목록 (이름 제외)
        key_col_names = ["회", "배역명", "출연씬", "촬영일"]
        key_cols = [self._get_col(c) for c in key_col_names if self._get_col(c) is not None]

        # D열 이름이 비어 있는 행
        name_empty = (
            df[name_col].isna() |
            (df[name_col].astype(str).str.strip() == "") |
            (df[name_col].astype(str).str.strip().str.lower() == "none")
        )

        # 핵심 열 중 하나라도 데이터가 있는 행 → 실제 데이터 행
        if key_cols:
            has_data = df[key_cols].apply(
                lambda col: col.notna() & (col.astype(str).str.strip() != "")
            ).any(axis=1)
        else:
            has_data = pd.Series([False] * len(df), index=df.index)

        # 이름 누락 = 이름 비어있음 AND 다른 데이터 존재
        missing = df[name_empty & has_data].copy()

        # 이름 있는 전체 데이터 행 수
        total_data_rows = int((~name_empty & has_data).sum() + len(missing))
        ok_rows = total_data_rows - len(missing)

        self._result_title.configure(text="⚠️  이름 누락 검사 결과")

        if missing.empty:
            self._table.show_message(
                f"✅  이름 누락 없음!\n\n"
                f"전체 {total_data_rows}개 행 모두 이름이 입력되어 있습니다.",
                color="#2d6a4f"
            )
            self._set_status(f"누락 검사 완료 — 전체 {total_data_rows}행 이상 없음 ✅")
            return

        self._result_title.configure(
            text=(
                f"⚠️  이름 누락 검사 결과  |  "
                f"전체 {total_data_rows}행 중  ✅ 정상 {ok_rows}행  /  ❌ 누락 {len(missing)}행"
            )
        )

        # 표 컬럼: 행번호 | 회 | 배역명 | 출연씬 | 촬영일 | 상태
        col_labels  = ["행번호", "회",            "배역명",             "출연씬",             "촬영일",             "상태"]
        col_keys    = ["_row_num",
                       self._get_col("회"),
                       self._get_col("배역명"),
                       self._get_col("출연씬"),
                       self._get_col("촬영일"),
                       "__problem__"]
        col_weights = [1, 1, 2, 2, 2, 2]

        v_labels, v_keys, v_weights = [], [], []
        for lbl, key, w in zip(col_labels, col_keys, col_weights):
            if key == "__problem__" or key is not None:
                v_labels.append(lbl)
                v_keys.append(key)
                v_weights.append(w)

        self._table.set_columns(v_labels, v_weights)
        for i, (_, row) in enumerate(missing.iterrows(), 1):
            vals = []
            for key in v_keys:
                if key == "__problem__":
                    vals.append("❌ 이름 없음")
                else:
                    vals.append(self._fmt(row.get(key, "")))
            self._table.add_row(vals, i)

        self._set_status(
            f"누락 검사 완료  |  전체 {total_data_rows}행 중 {len(missing)}건 누락 ⚠️"
        )

    # ── 유틸리티 ──────────────────────────────
    def _check_data(self):
        if self._df is None:
            self._show_toast("먼저 엑셀 파일을 열어주세요.", color="#e67e22")
            return False
        return True

    def _get_col(self, name):
        """DataFrame 컬럼명 탐색 (공백 무시)"""
        if self._df is None:
            return None
        for col in self._df.columns:
            if str(col).strip() == name:
                return col
        return None

    def _fmt(self, val):
        """값을 표시용 문자열로 변환"""
        if val is None:
            return ""
        if isinstance(val, float):
            if pd.isna(val):
                return ""
            if val == int(val):
                return str(int(val))
        return str(val).strip()

    def _set_status(self, msg):
        self._status_label.configure(text=msg)

    def _show_toast(self, msg, color="#2d6a4f", duration=2500):
        """화면 하단 중앙에 잠깐 표시되는 토스트 메시지"""
        toast = ctk.CTkToplevel(self)
        toast.overrideredirect(True)
        toast.attributes("-topmost", True)

        lbl = ctk.CTkLabel(
            toast, text=f"  {msg}  ",
            font=ctk.CTkFont(family=self.FONT_FAMILY, size=15, weight="bold"),
            fg_color=color, text_color="white",
            corner_radius=14, padx=18, pady=12
        )
        lbl.pack(padx=6, pady=6)

        self.update_idletasks()
        wx = self.winfo_x() + self.winfo_width() // 2
        wy = self.winfo_y() + self.winfo_height() - 90
        toast.update_idletasks()
        tw = toast.winfo_reqwidth()
        toast.geometry(f"+{wx - tw // 2}+{wy}")

        toast.after(duration, toast.destroy)


# ─────────────────────────────────────────────
# 엔트리포인트
# ─────────────────────────────────────────────
if __name__ == "__main__":
    app = AdminInspectorApp()
    app.mainloop()
