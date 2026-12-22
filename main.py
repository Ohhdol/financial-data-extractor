"""
Financial Data Extractor
DART · SEC EDGAR
"""
from __future__ import annotations

import json
import os
import queue
import sys
import threading
import traceback
from datetime import datetime
from typing import Optional

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

_BASE = os.path.dirname(os.path.abspath(__file__))
if _BASE not in sys.path:
    sys.path.insert(0, _BASE)

_CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".financial_extractor.json")


def _load_config() -> dict:
    try:
        with open(_CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _save_config(data: dict):
    try:
        existing = _load_config()
        existing.update(data)
        with open(_CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(existing, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ── 패키지 자동 설치 ────────────────────────────────────────────
def _ensure_packages():
    import importlib.util, subprocess
    needed = {"pandas": "pandas", "openpyxl": "openpyxl",
               "requests": "requests", "yfinance": "yfinance",
               "yaml": "pyyaml"}
    missing = [pip for mod, pip in needed.items()
               if not importlib.util.find_spec(mod)]
    if missing:
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "--quiet",
             "--no-cache-dir"] + missing
        )

if not getattr(sys, 'frozen', False):
    _ensure_packages()

import pandas as pd
from modules.dart_client   import fetch_corp_list, search_company, extract_dart, extract_dart_quarterly, format_quarter_label, fetch_stock_codes, fetch_industry_code, DartAuthError
from modules.sector import classify_sector
from modules.edgar_client  import extract_edgar
from modules.excel_builder import build_excel


# ── 다크 모드 팔레트 ────────────────────────────────────────────
BG         = "#0F172A"   # 메인 배경
CARD       = "#1E293B"   # 카드/패널
TEXT       = "#E2E8F0"   # 기본 텍스트
TEXT_MUTED = "#94A3B8"   # 보조 텍스트
BORDER     = "#475569"   # 테두리
INPUT_BG   = "#0F172A"   # 입력창 배경
ACCENT     = "#3B82F6"   # 강조색 (버튼)
BTN_STOP   = "#991B1B"   # 중지 버튼
HEADER_BG  = "#020617"   # 헤더 배경

LOG_BG   = "#020617"
LOG_OK   = "#86EFAC"
LOG_WARN = "#FCD34D"
LOG_ERR  = "#FCA5A5"
LOG_HEAD = "#7DD3FC"
LOG_DONE = "#34D399"

# 플랫폼별 UI 폰트: Helvetica Neue(Mac) / Segoe UI(Windows) / DejaVu Sans(Linux)
_UI_FONT = (
    "Helvetica Neue" if sys.platform == "darwin" else
    "Segoe UI"       if sys.platform == "win32"  else
    "DejaVu Sans"
)
FONT       = (_UI_FONT, 12)
FONT_SM    = (_UI_FONT, 11)
FONT_LOG   = ("Courier New", 10)
FONT_BTN   = (_UI_FONT, 13, "bold")
FONT_TITLE = (_UI_FONT, 15, "bold")

NON_MONETARY = {"eps_basic", "eps_diluted", "shares_basic", "shares_diluted"}


# ── KRW 환율 조회 ───────────────────────────────────────────────
def _get_krw_rate(currency: str, log) -> float:
    if currency == "KRW":
        return 1.0
    log(f"  KRW 환율 조회 중 ({currency}/KRW)...")
    try:
        import yfinance as yf
        ticker = f"{currency}KRW=X"
        hist = yf.Ticker(ticker).history(period="5d")
        if not hist.empty:
            rate = float(hist["Close"].dropna().iloc[-1])
            log(f"    → 1 {currency} = ₩{rate:,.1f}")
            return rate
    except Exception:
        pass
    RATES = {"USD": 1380, "EUR": 1500, "JPY": 9.2, "GBP": 1740,
             "CNY": 190, "HKD": 178, "SGD": 1020, "TWD": 43}
    rate = RATES.get(currency, 1300)
    log(f"    → 환율 조회 실패, fallback 사용: 1 {currency} = ₩{rate:,}")
    return rate


# ── KRW 변환 ────────────────────────────────────────────────────
def _to_krw(year_data: dict, rate: float) -> dict:
    if rate == 1.0:
        return year_data
    out = {}
    for yr, d in year_data.items():
        out[yr] = {
            k: (v * rate if (v is not None and k not in NON_MONETARY) else v)
            for k, v in d.items()
        }
    return out


# ── 시스템 클립보드 접근 (macOS: pbpaste/pbcopy, 기타: tk clipboard) ──
import subprocess as _sp

def _sys_paste() -> str:
    """macOS NSPasteboard에서 직접 읽기 (다른 앱 복사 내용 포함)"""
    if sys.platform == "darwin":
        try:
            return _sp.run(["pbpaste"], capture_output=True, text=True, timeout=2).stdout
        except Exception:
            pass
    return ""

def _sys_copy(text: str):
    """macOS NSPasteboard에 직접 쓰기"""
    if sys.platform == "darwin":
        try:
            proc = _sp.Popen(["pbcopy"], stdin=_sp.PIPE)
            proc.communicate(text.encode("utf-8"))
            return
        except Exception:
            pass


# ── Entry 단축키 ────────────────────────────────────────────────
def _bind_entry_shortcuts(entry: tk.Entry):

    def _select_all(e):
        e.widget.select_range(0, "end")
        return "break"

    def _copy(e):
        w = e.widget
        try:
            text = w.selection_get() if w.selection_present() else w.get()
            if sys.platform == "darwin":
                _sys_copy(text)
            else:
                w.clipboard_clear(); w.clipboard_append(text)
        except Exception:
            pass
        return "break"

    def _cut(e):
        w = e.widget
        try:
            if w.selection_present():
                text = w.selection_get()
                if sys.platform == "darwin":
                    _sys_copy(text)
                else:
                    w.clipboard_clear(); w.clipboard_append(text)
                w.delete("sel.first", "sel.last")
        except Exception:
            pass
        return "break"

    def _paste(e):
        w = e.widget
        try:
            text = _sys_paste() if sys.platform == "darwin" else w.clipboard_get()
            if text:
                if w.selection_present():
                    w.delete("sel.first", "sel.last")
                w.insert("insert", text)
        except Exception:
            pass
        return "break"

    # 우클릭 컨텍스트 메뉴
    menu = tk.Menu(entry, tearoff=0)
    menu.add_command(label="붙여넣기", command=lambda: _paste(type("E", (), {"widget": entry})()))
    menu.add_command(label="복사",     command=lambda: _copy(type("E", (), {"widget": entry})()))
    menu.add_command(label="잘라내기", command=lambda: _cut(type("E", (), {"widget": entry})()))
    menu.add_separator()
    menu.add_command(label="전체 선택", command=lambda: entry.select_range(0, "end"))

    def _show_menu(e):
        entry.focus_set()
        menu.post(e.x_root, e.y_root)

    entry.bind("<Button-2>", _show_menu)
    entry.bind("<Button-3>", _show_menu)
    if sys.platform == "darwin":
        entry.bind("<Control-Button-1>", _show_menu)

    mod = "Command" if sys.platform == "darwin" else "Control"

    for key in (f"<{mod}-a>", f"<{mod}-A>", "<Control-a>", "<Control-A>"):
        entry.bind(key, _select_all)
    for key in (f"<{mod}-c>", f"<{mod}-C>"):
        entry.bind(key, _copy)
    for key in (f"<{mod}-v>", f"<{mod}-V>"):
        entry.bind(key, _paste)
    for key in (f"<{mod}-x>", f"<{mod}-X>"):
        entry.bind(key, _cut)


# ── Company Selector Dialog ──────────────────────────────────────
class _CompanySelector(tk.Toplevel):
    def __init__(self, parent, candidates: list[tuple[str, str]]):
        super().__init__(parent)
        self.title("기업 선택")
        self.resizable(False, False)
        self.result: Optional[tuple[str, str]] = None
        self.configure(bg=CARD)

        tk.Label(self, text="검색 결과 — 기업을 선택하세요",
                 bg=CARD, font=FONT_SM, fg=TEXT).pack(padx=20, pady=(14, 6))

        box_frame = tk.Frame(self, bg=CARD)
        box_frame.pack(padx=20, pady=4)
        sb = tk.Scrollbar(box_frame)
        sb.pack(side="right", fill="y")
        self._lb = tk.Listbox(
            box_frame, width=48, height=min(len(candidates), 12),
            font=FONT_SM, yscrollcommand=sb.set,
            selectmode="single", activestyle="none",
            bg=INPUT_BG, fg=TEXT, selectbackground=ACCENT,
            selectforeground=TEXT, relief="flat", bd=0,
        )
        self._lb.pack(side="left")
        sb.config(command=self._lb.yview)

        for name, _ in candidates:
            self._lb.insert("end", name)
        self._lb.selection_set(0)

        btn_f = tk.Frame(self, bg=CARD)
        btn_f.pack(pady=12)
        tk.Button(btn_f, text="선택", bg=ACCENT, fg=TEXT, font=FONT_SM,
                  relief="flat", padx=16, pady=6, bd=0,
                  command=lambda: self._pick(candidates)).pack(side="left", padx=4)
        tk.Button(btn_f, text="취소", bg=BORDER, fg=TEXT, font=FONT_SM,
                  relief="flat", padx=16, pady=6, bd=0,
                  command=self.destroy).pack(side="left", padx=4)

        self.transient(parent)
        self.grab_set()
        self.update_idletasks()
        pw, ph = parent.winfo_x(), parent.winfo_y()
        self.geometry(f"+{pw+80}+{ph+100}")

    def _pick(self, candidates):
        sel = self._lb.curselection()
        if sel:
            self.result = candidates[sel[0]]
        self.destroy()


# ────────────────────────────────────────────────────────────────
# Main App
# ────────────────────────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Financial Data Extractor")
        self.configure(bg=BG)
        self.resizable(True, True)
        self.minsize(680, 620)

        self._log_q: queue.Queue = queue.Queue()
        self._running = False
        self._dart_corp_map: Optional[dict] = None
        self._cfg = _load_config()

        self._build_ui()
        self._poll_log()

        self.update_idletasks()
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        w = min(720, int(screen_w * 0.95))
        h = min(700, int(screen_h * 0.90))
        x = (screen_w - w) // 2
        y = (screen_h - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    # ── UI ──────────────────────────────────────────────────────

    def _build_ui(self):
        # Header
        hdr = tk.Frame(self, bg=HEADER_BG, pady=14)
        hdr.pack(fill="x")
        tk.Label(hdr, text="Financial Data Extractor",
                 bg=HEADER_BG, fg=TEXT, font=FONT_TITLE).pack(side="left", padx=20)
        tk.Label(hdr, text="DART · EDGAR",
                 bg=HEADER_BG, fg=TEXT_MUTED, font=FONT_SM).pack(side="right", padx=20)

        # TTK progress bar dark style
        style = ttk.Style(self)
        style.theme_use("default")
        style.configure("Dark.Horizontal.TProgressbar",
                         troughcolor=CARD, background=ACCENT,
                         bordercolor=CARD, lightcolor=ACCENT, darkcolor=ACCENT)

        body = tk.Frame(self, bg=BG)
        body.pack(fill="both", expand=True, padx=28, pady=18)

        # ─ 회사명 / 티커 ─
        self._label(body, "회사명 / 티커")
        self.name_var = tk.StringVar()
        name_f = tk.Frame(body, bg=BG)
        name_f.pack(fill="x")
        name_entry = tk.Entry(
            name_f, textvariable=self.name_var,
            font=FONT, bg=INPUT_BG, fg=TEXT, insertbackground=TEXT,
            relief="solid", bd=1, highlightthickness=0,
        )
        name_entry.pack(side="left", fill="x", expand=True, ipady=5)
        _bind_entry_shortcuts(name_entry)
        tk.Button(name_f, text="붙여넣기", bg=ACCENT, fg="#1F2937",
                  font=FONT_SM, relief="flat", padx=10, bd=0,
                  activebackground="#2563EB", activeforeground="#111827",
                  command=lambda: self._paste_to(self.name_var)).pack(side="left", padx=(4, 0), ipady=5)

        # ─ 지역 ─
        self._label(body, "지역")
        self._region_frame = tk.Frame(body, bg=BG)
        self._region_frame.pack(fill="x")
        self.region_var = tk.StringVar(value="U")
        for val, txt in [("K", "국내  (DART)"),
                          ("U", "미국  (SEC EDGAR)")]:
            tk.Radiobutton(
                self._region_frame, text=txt, variable=self.region_var,
                value=val, bg=BG, font=FONT_SM, fg=TEXT,
                selectcolor=BG, activebackground=BG, activeforeground=TEXT,
                command=self._on_region_change,
            ).pack(side="left", padx=(0, 18))

        # ─ DART API 키 — 국내 선택 시에만 표시 ─
        # 이 프레임은 처음엔 pack하지 않음;
        # _on_region_change에서 pack(after=_region_frame)으로 삽입
        self._dart_frame = tk.Frame(body, bg=BG)
        tk.Label(self._dart_frame, text="DART API 키",
                 bg=BG, font=FONT_SM, fg=TEXT_MUTED).pack(anchor="w", pady=(10, 2))
        dart_input_f = tk.Frame(self._dart_frame, bg=BG)
        dart_input_f.pack(fill="x")
        self.dart_key_var = tk.StringVar(value=self._cfg.get("dart_api_key", ""))
        self._dart_entry = tk.Entry(
            dart_input_f, textvariable=self.dart_key_var,
            font=FONT, bg=INPUT_BG, fg=TEXT, insertbackground=TEXT,
            relief="solid", bd=1, highlightthickness=0,
        )
        self._dart_entry.pack(side="left", fill="x", expand=True, ipady=5)
        _bind_entry_shortcuts(self._dart_entry)
        tk.Button(dart_input_f, text="붙여넣기", bg=ACCENT, fg="#1F2937",
                  font=FONT_SM, relief="flat", padx=10, bd=0,
                  activebackground="#2563EB", activeforeground="#111827",
                  command=self._paste_dart_key).pack(side="left", padx=(4, 0), ipady=5)
        tk.Label(self._dart_frame,
                 text="opendart.fss.or.kr → 인증키 신청 (무료)",
                 bg=BG, font=(_UI_FONT, 10), fg=TEXT_MUTED).pack(anchor="w")

        # ─ 분석 기간 ─
        self._label(body, "분석 기간")
        yr_f = tk.Frame(body, bg=BG)
        yr_f.pack(fill="x")
        self.start_year_var = tk.StringVar(value="2020")
        self.end_year_var   = tk.StringVar(value=str(datetime.now().year - 1))
        sy_e = self._entry_inline(yr_f, self.start_year_var, width=7)
        tk.Label(yr_f, text=" – ", bg=BG, fg=TEXT, font=FONT).pack(side="left")
        ey_e = self._entry_inline(yr_f, self.end_year_var, width=7)
        _bind_entry_shortcuts(sy_e)
        _bind_entry_shortcuts(ey_e)

        # ─ 조회 방식 (연간/분기) ─ DART(K)에서만 분기 옵션 활성화
        self._label(body, "조회 방식")
        period_type_f = tk.Frame(body, bg=BG)
        period_type_f.pack(fill="x")
        self.period_type_var = tk.StringVar(value="annual")
        self._period_type_menu = ttk.Combobox(
            period_type_f, textvariable=self.period_type_var,
            values=["annual", "quarterly"], state="readonly", width=12,
        )
        self._period_type_menu.pack(side="left")
        self._period_type_menu.bind("<<ComboboxSelected>>", lambda e: self._on_period_type_change())

        # 분기 입력 (분기 선택 시에만 표시)
        self._quarter_frame = tk.Frame(body, bg=BG)
        self.start_q_var = tk.StringVar(value="1")
        self.end_q_var = tk.StringVar(value="4")
        tk.Label(self._quarter_frame, text="시작 분기", bg=BG, fg=TEXT_MUTED, font=FONT_SM).pack(side="left")
        ttk.Combobox(self._quarter_frame, textvariable=self.start_q_var,
                     values=["1", "2", "3", "4"], state="readonly", width=3).pack(side="left", padx=(4, 12))
        tk.Label(self._quarter_frame, text="종료 분기", bg=BG, fg=TEXT_MUTED, font=FONT_SM).pack(side="left")
        ttk.Combobox(self._quarter_frame, textvariable=self.end_q_var,
                     values=["1", "2", "3", "4"], state="readonly", width=3).pack(side="left", padx=(4, 0))

        # ─ 저장 경로 ─
        self._label(body, "저장 경로")
        out_f = tk.Frame(body, bg=BG)
        out_f.pack(fill="x")
        _default_path = os.path.join(os.path.expanduser("~"), "Desktop", "Financial_Output")
        self.out_var = tk.StringVar(
            value=self._cfg.get("save_path", _default_path)
        )
        out_e = tk.Entry(
            out_f, textvariable=self.out_var, font=FONT_SM,
            bg=INPUT_BG, fg=TEXT, insertbackground=TEXT,
            relief="solid", bd=1, highlightthickness=0,
        )
        out_e.pack(side="left", fill="x", expand=True, ipady=5)
        _bind_entry_shortcuts(out_e)
        tk.Button(out_f, text="찾아보기", bg=ACCENT, fg="#1F2937",
                  font=FONT_SM, relief="flat", padx=10, bd=0,
                  activebackground="#2563EB", activeforeground="#111827",
                  command=self._browse).pack(side="left", padx=(6, 0), ipady=5)

        # ─ SAP Value Proposition ─
        sep2 = tk.Frame(body, bg=BORDER, height=1)
        sep2.pack(fill="x", pady=(14, 0))
        sap_f = tk.Frame(body, bg=BG)
        sap_f.pack(fill="x", pady=(10, 0))
        self.sap_var = tk.BooleanVar(value=False)
        self._sap_check = tk.Checkbutton(
            sap_f, text="SAP Value Proposition 시트 생성",
            variable=self.sap_var,
            bg=BG, fg=TEXT, font=FONT_SM,
            selectcolor=BG, activebackground=BG, activeforeground=TEXT,
            disabledforeground=TEXT_MUTED,
        )
        self._sap_check.pack(side="left")
        tk.Label(sap_f, text="(Governing Message · 시사점 · 솔루션 아키텍처 · 로드맵)",
                 bg=BG, fg=TEXT_MUTED, font=(_UI_FONT, 10)).pack(side="left", padx=(6, 0))

        # ─ 실행 / 중지 버튼 ─
        btn_f = tk.Frame(body, bg=BG)
        btn_f.pack(fill="x", pady=(20, 0))
        self.run_btn = tk.Button(
            btn_f, text="▶  데이터 추출 시작",
            bg=ACCENT, fg="#1F2937", font=FONT_BTN,
            relief="flat", pady=11, bd=0,
            activebackground="#2563EB", activeforeground="#111827",
            disabledforeground="#6B7280",
            command=self._start,
        )
        self.run_btn.pack(side="left", fill="x", expand=True)
        self.stop_btn = tk.Button(
            btn_f, text="■  중지",
            bg=BTN_STOP, fg="#FFFFFF", font=FONT_BTN,
            relief="flat", pady=11, state="disabled", bd=0,
            activebackground="#7F1D1D", activeforeground="#FFFFFF",
            disabledforeground="#6B7280",
            command=self._stop,
        )
        self.stop_btn.pack(side="left", padx=(8, 0), ipadx=18)

        # ─ 진행 바 ─
        prog_f = tk.Frame(body, bg=BG)
        prog_f.pack(fill="x", pady=(12, 0))
        self.prog_var   = tk.DoubleVar()
        self.prog_label = tk.Label(prog_f, text="대기 중", bg=BG,
                                   font=FONT_SM, fg=TEXT_MUTED, anchor="w")
        self.prog_label.pack(fill="x", pady=(0, 4))
        self.prog_bar = ttk.Progressbar(
            prog_f, variable=self.prog_var,
            maximum=100, mode="determinate",
            style="Dark.Horizontal.TProgressbar",
        )
        self.prog_bar.pack(fill="x")

        # ─ 로그 ─
        sep = tk.Frame(body, bg=BORDER, height=1)
        sep.pack(fill="x", pady=(14, 0))

        log_outer = tk.Frame(body, bg=BG)
        log_outer.pack(fill="both", expand=True, pady=(8, 0))
        self.log_text = tk.Text(
            log_outer, font=FONT_LOG, bg=LOG_BG, fg=LOG_OK,
            relief="flat", wrap="word", state="disabled", height=14,
            insertbackground=LOG_OK,
        )
        log_sb = ttk.Scrollbar(log_outer, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_sb.set)
        log_sb.pack(side="right", fill="y")
        self.log_text.pack(fill="both", expand=True)

        self.log_text.tag_configure("ok",   foreground=LOG_OK)
        self.log_text.tag_configure("warn", foreground=LOG_WARN)
        self.log_text.tag_configure("err",  foreground=LOG_ERR)
        self.log_text.tag_configure("head", foreground=LOG_HEAD,
                                    font=("Courier New", 10, "bold"))
        self.log_text.tag_configure("done", foreground=LOG_DONE,
                                    font=("Courier New", 10, "bold"))

    # ── 공통 위젯 헬퍼 ────────────────────────────────────────────

    def _label(self, parent, text: str):
        tk.Label(parent, text=text, bg=BG, font=FONT_SM,
                 fg=TEXT_MUTED).pack(anchor="w", pady=(12, 2))

    def _entry(self, parent, var: tk.StringVar) -> tk.Entry:
        e = tk.Entry(
            parent, textvariable=var, font=FONT,
            bg=INPUT_BG, fg=TEXT, insertbackground=TEXT,
            relief="solid", bd=1, highlightthickness=0,
        )
        e.pack(fill="x", ipady=5)
        return e

    def _entry_inline(self, parent, var: tk.StringVar, width: int) -> tk.Entry:
        e = tk.Entry(
            parent, textvariable=var, width=width, font=FONT,
            bg=INPUT_BG, fg=TEXT, insertbackground=TEXT,
            relief="solid", bd=1, highlightthickness=0,
        )
        e.pack(side="left", ipady=5)
        return e

    # ── 이벤트 ────────────────────────────────────────────────────

    def _on_region_change(self):
        if self.region_var.get() == "K":
            # pack after region frame to always appear in the correct position
            self._dart_frame.pack(after=self._region_frame, fill="x")
            self._period_type_menu.configure(state="readonly")
        else:
            self._dart_frame.pack_forget()
            self._period_type_menu.configure(state="disabled")
            self.period_type_var.set("annual")
            # route through _on_period_type_change so the quarterly-only gating
            # (quarter frame + SAP checkbox) is undone in exactly one place
            self._on_period_type_change()

    def _on_period_type_change(self):
        if self.period_type_var.get() == "quarterly":
            self._quarter_frame.pack(after=self._period_type_menu.master, fill="x", pady=(6, 0))
            # SAP Value Proposition analysis is annual-only (it needs
            # year_data/valid_years, which quarterly mode does not produce).
            # Uncheck + disable rather than letting build_excel be asked for a
            # sheet it cannot build.
            self.sap_var.set(False)
            self._sap_check.configure(state="disabled")
        else:
            self._quarter_frame.pack_forget()
            self._sap_check.configure(state="normal")

    def _paste_to(self, var: tk.StringVar):
        """클립보드에서 읽어 StringVar에 붙여넣기 (macOS: pbpaste, 기타: tk clipboard)"""
        text = _sys_paste()
        if not text:
            try:
                text = self.clipboard_get()
            except Exception:
                text = ""
        if text:
            var.set(text.strip())

    def _paste_dart_key(self):
        self._paste_to(self.dart_key_var)

    def _browse(self):
        d = filedialog.askdirectory(initialdir=self.out_var.get())
        if d:
            self.out_var.set(d)
            _save_config({"save_path": d})

    # ── 로그 ──────────────────────────────────────────────────────

    def _log(self, msg: str, tag: str = "ok"):
        self._log_q.put((msg, tag))

    def _poll_log(self):
        while not self._log_q.empty():
            msg, tag = self._log_q.get_nowait()
            ts = datetime.now().strftime("%H:%M:%S")
            self.log_text.configure(state="normal")
            self.log_text.insert("end", f"[{ts}] {msg}\n", tag)
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        self.after(80, self._poll_log)

    def _prog(self, pct: float, label: str = ""):
        self.prog_var.set(pct)
        if label:
            self.prog_label.configure(text=label)

    # ── 입력 검증 ─────────────────────────────────────────────────

    def _validate(self) -> Optional[tuple]:
        name = self.name_var.get().strip()
        if not name:
            messagebox.showerror("입력 오류", "회사명 또는 티커를 입력하세요.")
            return None
        region   = self.region_var.get()
        dart_key = self.dart_key_var.get().strip()
        if region == "K" and not dart_key:
            messagebox.showerror("API 키 필요",
                                 "DART API 키를 입력하세요.\n"
                                 "opendart.fss.or.kr 에서 무료 발급.")
            return None
        try:
            sy = int(self.start_year_var.get())
            ey = int(self.end_year_var.get())
            assert 2000 <= sy <= ey <= datetime.now().year
        except Exception:
            messagebox.showerror("입력 오류", "연도를 올바르게 입력하세요.")
            return None

        if self.period_type_var.get() == "quarterly":
            try:
                sq = int(self.start_q_var.get())
                eq = int(self.end_q_var.get())
                assert 1 <= sq <= 4 and 1 <= eq <= 4
                assert (sy, sq) <= (ey, eq)
            except Exception:
                messagebox.showerror("입력 오류", "분기를 올바르게 입력하세요 (1-4).")
                return None

        out = self.out_var.get().strip()
        if not out:
            messagebox.showerror("입력 오류", "저장 경로를 입력하세요.")
            return None

        if self.period_type_var.get() == "quarterly" and region == "K":
            return name, dart_key, sy, sq, ey, eq, out
        return name, region, dart_key, sy, ey, out

    # ── 추출 흐름 ─────────────────────────────────────────────────

    def _start(self):
        args = self._validate()
        if args is None:
            return
        self._running = True
        self.run_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")
        self._prog(0, "시작 중...")
        run_fn = (self._run_quarterly
                  if self.period_type_var.get() == "quarterly" and self.region_var.get() == "K"
                  else self._run)
        threading.Thread(target=self._thread, args=(run_fn, *args), daemon=True).start()

    def _stop(self):
        self._running = False
        self._log("⚠ 중지 요청됨", "warn")

    def _thread(self, run_fn, *args):
        try:
            run_fn(*args)
        except Exception as e:
            self._log(f"❌ 오류: {e}", "err")
            self._log(traceback.format_exc(), "err")
        finally:
            self._running = False
            self.after(0, lambda: (
                self.run_btn.configure(state="normal"),
                self.stop_btn.configure(state="disabled"),
            ))

    def _select_company(self, candidates: list[tuple[str, str]]) -> Optional[tuple[str, str]]:
        """Resolve a company search down to a single (name, corp_code).

        Shows the _CompanySelector disambiguation dialog when the search
        matched more than one company; returns None if the user cancelled or
        never answered. Called from the worker thread, so the dialog is
        marshalled onto the Tk main thread via self.after and awaited on an
        Event. Shared by _run and _run_quarterly — quarterly mode used to
        silently pick candidates[0], which is often the wrong company.

        Callers must have already rejected an empty candidate list.
        """
        if len(candidates) == 1:
            return candidates[0]

        self._log(f"  유사 기업 {len(candidates)}개 발견 — 선택 창 표시 중...", "warn")
        sel_result: list = [None]
        sel_event  = threading.Event()

        def _show_selector():
            dlg = _CompanySelector(self, candidates)
            self.wait_window(dlg)
            sel_result[0] = dlg.result
            sel_event.set()

        self.after(0, _show_selector)
        sel_event.wait(timeout=120)

        if not sel_result[0]:
            self._log("  → 선택 취소됨", "warn")
            return None
        return sel_result[0]

    def _open_output_folder(self, out_dir: str):
        try:
            if sys.platform == "darwin":
                _sp.run(["open", out_dir], check=False)
            elif sys.platform == "win32":
                if os.path.exists(out_dir):
                    os.startfile(out_dir)
        except Exception:
            pass

    # ── 핵심 추출 로직 ────────────────────────────────────────────

    def _run(self, name: str, region: str, dart_key: str,
             start_year: int, end_year: int, out_dir: str):

        self._log("─" * 52, "head")
        self._log(f"  기업: {name}  |  기간: {start_year}~{end_year}", "head")
        self._log("─" * 52, "head")

        year_data:    dict = {}
        valid_years:  list = []
        raw_by_year:  Optional[dict] = None
        company_name: str  = name
        currency:     str  = "USD"
        price_lookup_identifier: Optional[str] = None
        sector: Optional[str] = None  # ADR 0029; DART only, None = unclassified
        failed_years: list = []                 # DART lookups that errored (ADR 0029 §7)
        fs_basis_by_year: Optional[dict] = None  # {year: "CFS"|"OFS"}, DART only

        # ── 데이터 수집 ─────────────────────────────────────────
        if region == "K":
            self._log("DART 기업 코드 목록 로드 중...", "ok")
            _save_config({"dart_api_key": dart_key})
            self.after(0, lambda: self._prog(5, "DART 기업 목록 로드 중..."))

            if self._dart_corp_map is None:
                try:
                    self._dart_corp_map = fetch_corp_list(dart_key, self._log)
                except Exception as e:
                    self._log(f"❌ DART 목록 로드 실패: {type(e).__name__}", "err")
                    return

            self.after(0, lambda: self._prog(12, "기업 검색 중..."))
            candidates = search_company(self._dart_corp_map, name)

            if not candidates:
                self._log(f"❌ '{name}' 기업을 찾을 수 없습니다.", "err")
                self._log("   기업명을 더 정확히 입력하세요 (예: 삼성전자, SK하이닉스)", "warn")
                return

            selected = self._select_company(candidates)
            if selected is None:
                return
            company_name, corp_code = selected
            self._log(f"  → {company_name} (corp_code: {corp_code})")

            # Never raises (returns None on any failure) — a lookup problem
            # leaves the filer unclassified rather than blocking the run.
            sector = classify_sector(fetch_industry_code(dart_key, corp_code))
            if sector:
                self._log("  → 업종: 금융업 filer — 제조업 기준 지표는 N/A 처리됩니다 (ADR 0029)")

            try:
                stock_codes = fetch_stock_codes(dart_key, {corp_code}, self._log)
                price_lookup_identifier = stock_codes.get(corp_code)
            except Exception as e:
                # Report the exception type only, never str(e): DART calls go
                # through requests + raise_for_status(), and an HTTPError's
                # message embeds the full request URL — including the
                # ?crtfc_key=<API key> query parameter — which would then be
                # written into the GUI log pane verbatim.
                self._log(f"⚠ 종목코드 조회 실패 (EV/EBITDA 생략): {type(e).__name__}", "warn")
                price_lookup_identifier = None

            self.after(0, lambda: self._prog(20, f"[{company_name}] 재무제표 추출 중..."))
            try:
                dart_data = extract_dart(dart_key, corp_code, company_name,
                                         start_year, end_year, self._log)
            except DartAuthError as e:
                # e carries only DART's own status/message (never the request
                # URL), so unlike a requests error it is safe to show.
                self._log(f"❌ DART 인증 오류 (status {e.status}): {e.message}", "err")
                self._log("   API 키를 확인하세요.", "warn")
                return
            except Exception as e:
                self._log(f"❌ DART 추출 실패: {type(e).__name__}", "err")
                return

            year_data   = dart_data.get("year_data", {})
            valid_years = dart_data.get("valid_years", [])
            raw_by_year = dart_data.get("raw_by_year")
            failed_years = sorted(dart_data.get("failed_years", {}))
            fs_basis_by_year = dart_data.get("fs_used_by_year") or None
            currency    = "KRW"

        elif region == "U":
            self.after(0, lambda: self._prog(10, f"[{name}] EDGAR 조회 중..."))
            try:
                edgar_data = extract_edgar(name, start_year, end_year, self._log)
            except Exception as e:
                self._log(f"❌ EDGAR 추출 실패: {e}", "err")
                return

            company_name = edgar_data.get("_company_name", name)
            currency     = edgar_data.get("_currency", "USD")
            year_data    = edgar_data.get("year_data", {})
            valid_years  = edgar_data.get("valid_years", [])
            price_lookup_identifier = name.strip().upper()  # EDGAR ticker, already yfinance-compatible

        if not valid_years or not year_data:
            if failed_years:
                self._log("❌ DART 조회 실패 — 공시가 없는 것이 아니라 일시 오류일 수 있습니다. "
                          "잠시 후 다시 실행하세요.", "err")
            else:
                self._log("❌ 유효한 데이터가 없습니다. 기업명/티커와 연도를 확인하세요.", "err")
            return

        if not self._running:
            return

        # ── KRW 환율 변환 ────────────────────────────────────────
        self.after(0, lambda: self._prog(55, "KRW 환율 변환 중..."))
        krw_rate = _get_krw_rate(currency, self._log)
        year_data_krw = _to_krw(year_data, krw_rate)

        if not self._running:
            return

        # ── Excel 생성 ───────────────────────────────────────────
        self.after(0, lambda: self._prog(65, "Excel 파일 생성 중..."))
        self._log("", "ok")
        self._log("─" * 52, "head")
        self._log("  Excel 출력 중...", "head")
        self._log("─" * 52, "head")

        ts    = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe  = company_name[:20].replace("/", "-").replace("\\", "-")
        fname = f"{safe}_{start_year}_{end_year}_{ts}.xlsx"
        out_path = os.path.join(out_dir, fname)

        try:
            build_excel(
                output_path          = out_path,
                company              = company_name,
                region               = region,
                currency_original    = currency,
                year_data            = year_data_krw,
                valid_years          = valid_years,
                raw_by_year_dart     = raw_by_year,
                krw_rate             = krw_rate,
                log                  = self._log,
                include_sap_analysis = self.sap_var.get(),
                price_lookup_identifier = price_lookup_identifier,
                requested_years      = list(range(start_year, end_year + 1)),
                sector               = sector,
                failed_years         = failed_years or None,
                fs_basis_by_year     = fs_basis_by_year,
            )
        except Exception as e:
            self._log(f"❌ Excel 생성 실패: {e}", "err")
            self._log(traceback.format_exc(), "err")
            return

        self.after(0, lambda: self._prog(100, "✅ 완료!"))
        self._log("", "ok")
        self._log("─" * 52, "done")
        self._log(f"  ✅ 완료: {out_path}", "done")
        self._log("─" * 52, "done")

        self.after(200, lambda: messagebox.showinfo(
            "완료",
            f"추출이 완료되었습니다.\n\n"
            f"기업: {company_name}\n"
            f"기간: FY{start_year} – FY{end_year}\n\n"
            f"저장 위치:\n{out_path}"
        ))

        self._open_output_folder(out_dir)

    def _run_quarterly(self, name: str, dart_key: str,
                        start_year: int, start_q: int, end_year: int, end_q: int,
                        out_dir: str):
        self._log("─" * 52, "head")
        self._log(f"  기업: {name}  |  기간: FY{start_year}Q{start_q}~FY{end_year}Q{end_q}", "head")
        self._log("─" * 52, "head")

        self._log("DART 기업 코드 목록 로드 중...", "ok")
        _save_config({"dart_api_key": dart_key})
        self.after(0, lambda: self._prog(5, "DART 기업 목록 로드 중..."))

        if self._dart_corp_map is None:
            try:
                self._dart_corp_map = fetch_corp_list(dart_key, self._log)
            except Exception as e:
                self._log(f"❌ DART 목록 로드 실패: {type(e).__name__}", "err")
                return

        self.after(0, lambda: self._prog(12, "기업 검색 중..."))
        candidates = search_company(self._dart_corp_map, name)
        if not candidates:
            self._log(f"❌ '{name}' 기업을 찾을 수 없습니다.", "err")
            self._log("   기업명을 더 정확히 입력하세요 (예: 삼성전자, SK하이닉스)", "warn")
            return

        selected = self._select_company(candidates)
        if selected is None:
            return
        company_name, corp_code = selected
        self._log(f"  → {company_name} (corp_code: {corp_code})")

        sector = classify_sector(fetch_industry_code(dart_key, corp_code))
        if sector:
            self._log("  → 업종: 금융업 filer — 제조업 기준 지표는 N/A 처리됩니다 (ADR 0029)")

        if not self._running:
            return

        self.after(0, lambda: self._prog(20, f"[{company_name}] 분기 재무제표 추출 중..."))
        try:
            q_data = extract_dart_quarterly(
                dart_key, corp_code, company_name,
                start_year, start_q, end_year, end_q, self._log)
        except Exception as e:
            self._log(f"❌ DART 분기 추출 실패: {type(e).__name__}", "err")
            return

        quarterly_data = q_data.get("quarterly_data", {})
        valid_periods = q_data.get("valid_periods", [])

        if not valid_periods:
            self._log("❌ 유효한 분기 데이터가 없습니다.", "err")
            return

        if not self._running:
            return

        self.after(0, lambda: self._prog(65, "Excel 파일 생성 중..."))
        self._log("", "ok")
        self._log("─" * 52, "head")
        self._log("  Excel 출력 중...", "head")
        self._log("─" * 52, "head")

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe = company_name[:20].replace("/", "-").replace("\\", "-")
        start_label = format_quarter_label(start_year, start_q)
        end_label = format_quarter_label(end_year, end_q)
        fname = f"{safe}_{start_label}_{end_label}_{ts}.xlsx"
        out_path = os.path.join(out_dir, fname)

        try:
            build_excel(
                output_path=out_path, company=company_name, region="K",
                currency_original="KRW", year_data={}, valid_years=[],
                raw_by_year_dart=None, krw_rate=1.0, log=self._log,
                include_sap_analysis=self.sap_var.get(),
                quarterly_data=quarterly_data, quarterly_periods=valid_periods,
                sector=sector,
            )
        except Exception as e:
            self._log(f"❌ Excel 생성 실패: {e}", "err")
            self._log(traceback.format_exc(), "err")
            return

        self.after(0, lambda: self._prog(100, "✅ 완료!"))
        self._log("", "ok")
        self._log("─" * 52, "done")
        self._log(f"  ✅ 완료: {out_path}", "done")
        self._log("─" * 52, "done")

        self.after(200, lambda: messagebox.showinfo(
            "완료",
            f"추출이 완료되었습니다.\n\n"
            f"기업: {company_name}\n"
            f"기간: {start_label} – {end_label}\n\n"
            f"저장 위치:\n{out_path}"
        ))

        self._open_output_folder(out_dir)


# ────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()
