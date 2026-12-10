# -*- coding: utf-8 -*-
"""
Threads APIAI 専用アプリ (超軽量・ブラウザ不要・Windows独立版)
================================================================================
- Muse・Chrome・Playwright・PySide6 一切不要
- 標準ライブラリ(Tkinter + urllib) + openpyxl のみで動作
- 複数アカウントの Threads 公式API 自動投稿・自動削除・トークン60日更新を1画面で管理
- 再起動時もポスト待機時間・削除待機時間・削除対象ポスト・次回テーマを自動引き継ぎ
- 待機時間リセット機能（リセットで即時投稿・即時削除）搭載
"""
import json
import os
import subprocess
import sys
import threading
import tkinter as tk
import webbrowser
from datetime import datetime
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Dict, List, Optional, Tuple

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from apiai_core.excel_store import (
    HAS_OPENPYXL,
    ApiAiAccountConfig,
    AutoDeleteConfig,
    create_standalone_account_excel,
    format_auto_delete_badge,
    load_apiai_config,
    load_auto_delete_config,
    mark_apiai_history_deleted,
    migrate_standalone_excel_if_needed,
    normalize_apiai_excel_styles,
    parse_non_negative_int,
    save_apiai_fields,
    scan_account_excels,
)
from apiai_core.ai_window_bridge import cleanup_all_web_ai_processes
from apiai_core.scheduler_engine import ApiAiSchedulerEngine
from apiai_core.threads_api import DEFAULT_OAUTH_REDIRECT_URI, ThreadsApiClient

SETTINGS_FILE = os.path.join(BASE_DIR, "apiai_app_settings.json")
DEFAULT_ACCOUNTS_DIR = os.path.join(BASE_DIR, "accounts")


class ThreadsApiAiApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Threads APIAI 専用マネージャー（超軽量・ブラウザ不要版）")
        self.root.geometry("1200x770")
        self.root.minsize(980, 660)

        self.accounts_dir = self._load_saved_dir()
        os.makedirs(self.accounts_dir, exist_ok=True)

        self.account_items: List[Tuple[str, str]] = []
        self.account_configs: Dict[str, ApiAiAccountConfig] = {}
        self.account_del_configs: Dict[str, AutoDeleteConfig] = {}
        self.selected_account_id: Optional[str] = None
        self._startup_logged_accounts: set = set()
        self._attempted_oauth_codes: set = set()
        self._oauth_exchange_inflight: set = set()
        self._ui_tick_after_id: Optional[str] = None

        self.scheduler = ApiAiSchedulerEngine(
            log_dir=os.path.join(BASE_DIR, "logs"),
            on_account_log=self._enqueue_account_log,
            on_state_change=self._enqueue_refresh_table,
        )

        self._setup_style()
        self._build_ui()
        self.reload_accounts(log_inherited=True)
        self._schedule_ui_tick()

        if not HAS_OPENPYXL:
            messagebox.showwarning(
                "初期セットアップが必要です",
                "openpyxl が見つかりません。\n先にフォルダ内の「0_セットアップ.bat」を実行してください。",
            )

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.report_callback_exception = self._on_tk_exception

    def _on_tk_exception(self, exc_type, exc_value, exc_tb) -> None:
        import traceback

        err_text = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        err_log = os.path.join(BASE_DIR, "launch_error.log")
        try:
            with open(err_log, "a", encoding="utf-8") as f:
                f.write(f"\n[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] UI callback error:\n{err_text}\n")
        except Exception:
            pass
        self.scheduler.log(f"エラー: {exc_value}")
        try:
            messagebox.showerror("操作エラー", f"処理中にエラーが発生しました:\n\n{exc_value}")
        except Exception:
            pass

    def _load_app_settings_dict(self) -> Dict[str, str]:
        try:
            if os.path.isfile(SETTINGS_FILE):
                with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict):
                    return {str(k): str(v) for k, v in data.items() if v is not None}
        except Exception:
            pass
        return {}

    def _save_app_settings_updates(self, updates: Dict[str, str]) -> None:
        try:
            data = self._load_app_settings_dict()
            for k, v in updates.items():
                data[str(k)] = str(v)
            with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _load_saved_dir(self) -> str:
        saved = str(self._load_app_settings_dict().get("accounts_dir") or "").strip()
        if saved and os.path.isdir(saved):
            return saved
        return DEFAULT_ACCOUNTS_DIR

    def _save_dir(self, folder: str) -> None:
        self._save_app_settings_updates({"accounts_dir": folder})

    def _setup_style(self) -> None:
        self.root.configure(bg="#0f172a")
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(".", font=("Meiryo UI", 9))
        style.configure("TFrame", background="#0f172a")
        style.configure("Card.TFrame", background="#1e293b")
        style.configure("ResetBar.TFrame", background="#172554")
        style.configure("TLabel", background="#0f172a", foreground="#e2e8f0")
        style.configure("Card.TLabel", background="#1e293b", foreground="#e2e8f0")
        style.configure("ResetBar.TLabel", background="#172554", foreground="#bfdbfe", font=("Meiryo UI", 8, "bold"))
        style.configure("ResetHint.TLabel", background="#172554", foreground="#93c5fd", font=("Meiryo UI", 8))
        style.configure("Muted.TLabel", background="#1e293b", foreground="#94a3b8", font=("Meiryo UI", 8))
        style.configure("Header.TLabel", background="#0f172a", foreground="#f8fafc", font=("Meiryo UI", 12, "bold"))
        style.configure("TButton", padding=(10, 5), background="#334155", foreground="#f8fafc", borderwidth=0)
        style.map("TButton", background=[("active", "#475569"), ("disabled", "#1e293b")], foreground=[("disabled", "#64748b")])
        style.configure("Primary.TButton", padding=(12, 6), background="#0d9488", foreground="#ffffff", font=("Meiryo UI", 9, "bold"))
        style.map("Primary.TButton", background=[("active", "#14b8a6")])
        style.configure("Danger.TButton", padding=(12, 6), background="#dc2626", foreground="#ffffff", font=("Meiryo UI", 9, "bold"))
        style.map("Danger.TButton", background=[("active", "#ef4444")])
        style.configure("Accent.TButton", padding=(10, 5), background="#4f46e5", foreground="#ffffff", font=("Meiryo UI", 9, "bold"))
        style.map("Accent.TButton", background=[("active", "#6366f1")])
        style.configure("Warn.TButton", padding=(9, 4), background="#b45309", foreground="#ffffff", font=("Meiryo UI", 8, "bold"))
        style.map("Warn.TButton", background=[("active", "#d97706")])
        style.configure("ResetSub.TButton", padding=(9, 4), background="#1d4ed8", foreground="#ffffff", font=("Meiryo UI", 8, "bold"))
        style.map("ResetSub.TButton", background=[("active", "#2563eb")])

        style.configure(
            "Treeview",
            background="#1e293b",
            foreground="#f1f5f9",
            fieldbackground="#1e293b",
            rowheight=26,
            borderwidth=0,
        )
        style.configure("Treeview.Heading", background="#334155", foreground="#f8fafc", font=("Meiryo UI", 9, "bold"))
        style.map("Treeview", background=[("selected", "#0f766e")], foreground=[("selected", "#ffffff")])

        style.configure("TNotebook", background="#0f172a", borderwidth=0)
        style.configure("TNotebook.Tab", background="#1e293b", foreground="#cbd5e1", padding=(14, 6), font=("Meiryo UI", 9, "bold"))
        style.map("TNotebook.Tab", background=[("selected", "#0f766e")], foreground=[("selected", "#ffffff")])

    def _build_ui(self) -> None:
        # Top Header Bar
        top = ttk.Frame(self.root, padding=(12, 10, 12, 6))
        top.pack(fill=tk.X)

        left_hdr = ttk.Frame(top)
        left_hdr.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(left_hdr, text="Threads APIAI 専用マネージャー", style="Header.TLabel").pack(anchor=tk.W)
        self.folder_var = tk.StringVar(value=f"Excelフォルダ: {self.accounts_dir}")
        ttk.Label(left_hdr, textvariable=self.folder_var, foreground="#94a3b8", font=("Meiryo UI", 8)).pack(anchor=tk.W, pady=(2, 0))

        right_hdr = ttk.Frame(top)
        right_hdr.pack(side=tk.RIGHT)
        self.status_badge = tk.Label(
            right_hdr,
            text=" 停止中 ",
            bg="#334155",
            fg="#e2e8f0",
            font=("Meiryo UI", 9, "bold"),
            padx=10,
            pady=4,
        )
        self.status_badge.pack(side=tk.RIGHT, padx=(8, 0))

        # Action Toolbar (Row 1)
        bar = ttk.Frame(self.root, padding=(12, 4, 12, 6))
        bar.pack(fill=tk.X)

        self.btn_start = ttk.Button(bar, text="▶ すべて自動監視開始", style="Primary.TButton", command=self._on_start)
        self.btn_start.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_stop = ttk.Button(bar, text="⏹ 停止", style="Danger.TButton", command=self._on_stop, state=tk.DISABLED)
        self.btn_stop.pack(side=tk.LEFT, padx=(0, 12))

        ttk.Button(bar, text="⚡ 今すぐ1件テスト投稿", style="Accent.TButton", command=self._on_test_post).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bar, text="🔍 トークン接続確認", command=self._on_check_token).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bar, text="+ 新規アカウント作成", command=self._on_new_account).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bar, text="📂 Excelフォルダ変更", command=self._on_change_folder).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bar, text="📄 選択Excelを開く", command=self._on_open_excel).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bar, text="🔄 再読み込み", command=self.reload_accounts).pack(side=tk.RIGHT)

        # Wait-Time Reset Bar (Row 2)
        rbar = ttk.Frame(self.root, style="ResetBar.TFrame", padding=(12, 5, 12, 5))
        rbar.pack(fill=tk.X, padx=12, pady=(0, 8))

        ttk.Label(rbar, text="⏱ 待機時間リセット（即時実行）:", style="ResetBar.TLabel").pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(rbar, text="⚡ ポスト待機リセット → 即時投稿", style="Warn.TButton", command=self._on_reset_post_wait).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(rbar, text="🗑 削除待機リセット → 即時削除", style="Warn.TButton", command=self._on_reset_delete_wait).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(rbar, text="🔁 選択アカウント両方リセット (削除&投稿)", style="ResetSub.TButton", command=self._on_reset_both_waits).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(rbar, text="🌐 全有効アカウント待機リセット", command=self._on_reset_all_accounts_waits).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(rbar, text="🛡 安全停止解除", command=self._on_clear_safety_pause).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Label(rbar, text="※制限/ブロック検知時は自動安全停止・クールダウン（API再試行は最大1回）", style="ResetHint.TLabel").pack(side=tk.RIGHT)

        # PanedWindow: Top Account Table + Bottom Detail Notebook
        paned = ttk.PanedWindow(self.root, orient=tk.VERTICAL)
        paned.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 12))

        # Upper: Account List Table
        tbl_frame = ttk.Frame(paned)
        cols = ("account", "enabled", "status", "daily", "token", "engine", "next_run", "next_del", "next_theme", "autodel", "result")
        self.tree = ttk.Treeview(tbl_frame, columns=cols, show="headings", selectmode="browse", height=9)
        headers = [
            ("account", "アカウントID", 118),
            ("enabled", "有効/無効", 64),
            ("status", "動作状態", 92),
            ("daily", "本日投稿", 66),
            ("token", "トークン", 66),
            ("engine", "AIエンジン", 104),
            ("next_run", "次回投稿 / 待機", 122),
            ("next_del", "次回削除 / 待機", 126),
            ("next_theme", "次回テーマ", 136),
            ("autodel", "自動削除設定", 96),
            ("result", "最終結果", 170),
        ]
        for cid, title, width in headers:
            self.tree.heading(cid, text=title)
            self.tree.column(cid, width=width, anchor=tk.CENTER if cid in ("enabled", "status", "daily", "token", "next_run", "next_del", "autodel") else tk.W)

        yscroll = ttk.Scrollbar(tbl_frame, orient=tk.VERTICAL, command=self.tree.yview)
        xscroll = ttk.Scrollbar(tbl_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.tree.grid(row=0, column=0, sticky=tk.NSEW)
        yscroll.grid(row=0, column=1, sticky=tk.NS)
        xscroll.grid(row=1, column=0, sticky=tk.EW)
        tbl_frame.rowconfigure(0, weight=1)
        tbl_frame.columnconfigure(0, weight=1)
        self.tree.bind("<<TreeviewSelect>>", self._on_select_account)
        paned.add(tbl_frame, weight=2)

        # Lower: Notebook Tabs
        nb = ttk.Notebook(paned)
        paned.add(nb, weight=3)

        # --- Tab 1: Quick Settings Editor ---
        tab_cfg = ttk.Frame(nb, style="Card.TFrame", padding=12)
        nb.add(tab_cfg, text="  API・設定クイック編集  ")
        self._build_settings_tab(tab_cfg)

        # --- Tab 2: History & Official API Delete ---
        tab_hist = ttk.Frame(nb, style="Card.TFrame", padding=10)
        nb.add(tab_hist, text="  投稿履歴 & 公式API削除  ")
        self._build_history_tab(tab_hist)

        # --- Tab 3: Live Logs ---
        tab_log = ttk.Frame(nb, style="Card.TFrame", padding=10)
        nb.add(tab_log, text="  実行ログ  ")
        self._build_log_tab(tab_log)

    def _build_settings_tab(self, parent: ttk.Frame) -> None:
        self.vars: Dict[str, tk.Variable] = {
            "enabled": tk.BooleanVar(value=False),
            "access_token": tk.StringVar(),
            "user_id": tk.StringVar(),
            "app_secret": tk.StringVar(),
            "threads_app_id": tk.StringVar(),
            "oauth_redirect_uri": tk.StringVar(value=DEFAULT_OAUTH_REDIRECT_URI),
            "reply_control": tk.StringVar(value="everyone"),
            "ai_engine": tk.StringVar(value="duckai, gemini, pollinations"),
            "ai_model": tk.StringVar(),
            "ai_fallback": tk.StringVar(),
            "use_ai_window": tk.BooleanVar(value=False),
            "ai_api_key_or_url": tk.StringVar(),
            "ai_retry_count": tk.StringVar(value="2"),
            "schedule_time": tk.StringVar(value="0:00-0:00"),
            "weekdays": tk.StringVar(value="毎日"),
            "interval_text": tk.StringVar(value="120〜360分"),
            "topic": tk.StringVar(),
            "daily_post_limit": tk.StringVar(value="0"),
            "token_refresh_days": tk.StringVar(value="30"),
        }
        self.detail_status_var = tk.StringVar(value="")

        grid = ttk.Frame(parent, style="Card.TFrame")
        grid.pack(fill=tk.BOTH, expand=True)
        grid.columnconfigure(1, weight=2)
        grid.columnconfigure(3, weight=2)

        def add_row(r: int, l1: str, k1: str, l2: str = "", k2: str = "", show1: str = "", show2: str = ""):
            ttk.Label(grid, text=l1, style="Card.TLabel").grid(row=r, column=0, sticky=tk.W, padx=(0, 6), pady=2)
            e1 = tk.Entry(grid, textvariable=self.vars[k1], bg="#0f172a", fg="#f8fafc", insertbackground="#ffffff", relief=tk.FLAT, show=show1)
            e1.grid(row=r, column=1, sticky=tk.EW, padx=(0, 16), pady=2, ipady=2)
            if l2 and k2:
                ttk.Label(grid, text=l2, style="Card.TLabel").grid(row=r, column=2, sticky=tk.W, padx=(0, 6), pady=2)
                e2 = tk.Entry(grid, textvariable=self.vars[k2], bg="#0f172a", fg="#f8fafc", insertbackground="#ffffff", relief=tk.FLAT, show=show2)
                e2.grid(row=r, column=3, sticky=tk.EW, pady=2, ipady=2)

        add_row(0, "Threadsアクセストークン (A8 / 認可URL可)", "access_token", "ThreadsユーザーID (B8 / 空欄=自動)", "user_id")
        add_row(1, "Threads App Secret (C8)", "app_secret", "ThreadsアプリID (F8 / 削除権限取得用)", "threads_app_id", show1="*")
        add_row(2, "リダイレクトURL (G8 / 空欄=自動)", "oauth_redirect_uri", "返信制御 (D8 / everyone等)", "reply_control")
        add_row(3, "AIエンジン (duckai, gemini等)", "ai_engine", "AI APIキー / URL (E4)", "ai_api_key_or_url")
        add_row(4, "AIモデル名 (カンマ複数指定可)", "ai_model", "フォールバック候補 (空欄=自動)", "ai_fallback")
        add_row(5, "実行時間帯 (例: 0:00-0:00)", "schedule_time", "ポスト間隔 (例: 120〜360分)", "interval_text")
        add_row(6, "曜日 (例: 毎日 / 月,水,金)", "weekdays", "トピックタグ (任意)", "topic")
        add_row(7, "1日の最大投稿数 (0=無制限)", "daily_post_limit", "長期トークン自動延長(日 / 0=OFF)", "token_refresh_days")

        # Row 8: AI失敗時リトライ回数 (F4) & AI専用ウィンドウ起動 ON/OFF (D4)
        ttk.Label(grid, text="AI失敗時リトライ回数 (F4 / 超過で次モデルへ)", style="Card.TLabel").grid(row=8, column=0, sticky=tk.W, padx=(0, 6), pady=2)
        e_retry = tk.Entry(grid, textvariable=self.vars["ai_retry_count"], bg="#0f172a", fg="#f8fafc", insertbackground="#ffffff", relief=tk.FLAT)
        e_retry.grid(row=8, column=1, sticky=tk.EW, padx=(0, 16), pady=2, ipady=2)

        chk_win = tk.Checkbutton(
            grid,
            text="AI専用ウィンドウを表示する (D4: ON=画面表示 / OFF=ウィンドウ非表示・裏側実行)",
            variable=self.vars["use_ai_window"],
            bg="#1e293b",
            fg="#fbbf24",
            selectcolor="#0f172a",
            activebackground="#1e293b",
            activeforeground="#fbbf24",
            font=("Meiryo UI", 9, "bold"),
        )
        chk_win.grid(row=8, column=2, columnspan=2, sticky=tk.W, pady=2)

        bottom_row = ttk.Frame(parent, style="Card.TFrame")
        bottom_row.pack(fill=tk.X, pady=(6, 0))

        chk = tk.Checkbutton(
            bottom_row,
            text="このアカウントの APIAI 自動投稿を有効にする",
            variable=self.vars["enabled"],
            bg="#1e293b",
            fg="#34d399",
            selectcolor="#0f172a",
            activebackground="#1e293b",
            activeforeground="#34d399",
            font=("Meiryo UI", 9, "bold"),
        )
        chk.pack(side=tk.LEFT)

        ttk.Button(bottom_row, text="💾 この設定をExcelへ保存", style="Primary.TButton", command=self._on_save_settings).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(bottom_row, text="♻ 長期トークン期限延長 (60日更新)", command=self._on_refresh_token).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(bottom_row, text="🔄 短期→長期トークン変換", command=self._on_exchange_token).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(bottom_row, text="🌐 削除権限URLを開く", style="Accent.TButton", command=self._on_open_oauth_url).pack(side=tk.RIGHT, padx=(6, 0))

        ttk.Label(
            parent,
            textvariable=self.detail_status_var,
            foreground="#38bdf8",
            background="#1e293b",
            font=("Meiryo UI", 8, "bold"),
            wraplength=1120,
        ).pack(anchor=tk.W, pady=(5, 0))

        ttk.Label(
            parent,
            text="※削除権限付き60日トークン取得: Excelの F8(ThreadsアプリID) と C8(App Secret) を入力し、「🌐 削除権限URLを開く」で許可後のURL全体を A8 に貼って再読み込み/保存するだけで自動変換されます（curl不要）。",
            style="Muted.TLabel",
        ).pack(anchor=tk.W, pady=(2, 0))

    def _build_history_tab(self, parent: ttk.Frame) -> None:
        h_bar = ttk.Frame(parent, style="Card.TFrame")
        h_bar.pack(fill=tk.X, pady=(0, 8))
        ttk.Button(h_bar, text="🗑 選択投稿を公式APIで削除", style="Danger.TButton", command=self._on_delete_selected_post).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(h_bar, text="🔁 削除不可・失敗を再チェックして再削除", style="Accent.TButton", command=self._on_recheck_failed_deletes).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(h_bar, text="🧹 自動削除条件をチェックして今すぐ削除", command=self._on_run_autodelete_now).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(h_bar, text="⏱ 削除待機リセット → 即時削除", style="Warn.TButton", command=self._on_reset_delete_wait).pack(side=tk.LEFT)

        cols = ("theme", "text", "media_id", "status", "posted_at", "sched_del", "done_del")
        self.hist_tree = ttk.Treeview(parent, columns=cols, show="headings", selectmode="browse", height=8)
        for cid, title, w in [
            ("theme", "選択テーマ", 145),
            ("text", "生成されたポスト文章", 250),
            ("media_id", "Threads投稿ID", 130),
            ("status", "状態", 112),
            ("posted_at", "投稿完了日時", 130),
            ("sched_del", "削除予定時刻", 130),
            ("done_del", "削除完了時刻", 130),
        ]:
            self.hist_tree.heading(cid, text=title)
            self.hist_tree.column(cid, width=w, anchor=tk.CENTER if cid in ("status", "posted_at", "sched_del", "done_del") else tk.W)

        hs = ttk.Scrollbar(parent, orient=tk.VERTICAL, command=self.hist_tree.yview)
        self.hist_tree.configure(yscrollcommand=hs.set)
        self.hist_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        hs.pack(side=tk.RIGHT, fill=tk.Y)

    def _build_log_tab(self, parent: ttk.Frame) -> None:
        l_bar = ttk.Frame(parent, style="Card.TFrame")
        l_bar.pack(fill=tk.X, pady=(0, 6))

        ttk.Label(l_bar, text="表示ログ:", style="Card.TLabel").pack(side=tk.LEFT, padx=(0, 6))
        self.log_filter_var = tk.StringVar(value="選択アカウント連動")
        self.log_filter_combo = ttk.Combobox(
            l_bar,
            textvariable=self.log_filter_var,
            state="readonly",
            width=24,
            values=["選択アカウント連動", "すべて（全アカウント）"],
        )
        self.log_filter_combo.pack(side=tk.LEFT, padx=(0, 10))
        self.log_filter_combo.bind("<<ComboboxSelected>>", lambda _e: self._render_log_view())

        self.log_target_info_var = tk.StringVar(value="logs/ にアカウント別保存")
        ttk.Label(l_bar, textvariable=self.log_target_info_var, style="Muted.TLabel").pack(side=tk.LEFT)

        ttk.Button(l_bar, text="ログクリア", command=self._clear_logs).pack(side=tk.RIGHT)
        ttk.Button(l_bar, text="📂 ログフォルダを開く", command=self._on_open_log_folder).pack(side=tk.RIGHT, padx=(0, 6))

        self.log_text = tk.Text(
            parent,
            bg="#020617",
            fg="#cbd5e1",
            font=("Consolas", 9),
            relief=tk.FLAT,
            state=tk.DISABLED,
            wrap=tk.WORD,
        )
        ls = ttk.Scrollbar(parent, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=ls.set)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ls.pack(side=tk.RIGHT, fill=tk.Y)

    def _get_active_log_target(self) -> Optional[str]:
        mode = str(self.log_filter_var.get() or "選択アカウント連動")
        if mode == "すべて（全アカウント）":
            return None
        if mode == "選択アカウント連動":
            return self.selected_account_id
        return mode

    def _refresh_log_filter_options(self) -> None:
        acc_ids = [acc_id for acc_id, _ in self.account_items]
        vals = ["選択アカウント連動", "すべて（全アカウント）"] + acc_ids
        self.log_filter_combo.configure(values=vals)
        cur = str(self.log_filter_var.get() or "")
        if cur not in vals:
            self.log_filter_var.set("選択アカウント連動")

    def _render_log_view(self) -> None:
        target = self._get_active_log_target()
        lines = self.scheduler.get_logs(account_id=target)
        if target:
            log_file = self.scheduler.get_account_log_file(target)
            rel_disp = os.path.relpath(log_file, BASE_DIR)
            self.log_target_info_var.set(f"アカウント別ログ: {target}  ({rel_disp})")
        else:
            log_file = self.scheduler.get_account_log_file(None)
            rel_disp = os.path.relpath(log_file, BASE_DIR)
            self.log_target_info_var.set(f"全アカウント統合ログ  ({rel_disp})")

        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        if lines:
            self.log_text.insert(tk.END, "\n".join(lines) + "\n")
            self.log_text.see(tk.END)
        else:
            empty_msg = f"（{target} のログはまだありません）\n" if target else "（実行ログはまだありません）\n"
            self.log_text.insert(tk.END, empty_msg)
        self.log_text.configure(state=tk.DISABLED)

    def _enqueue_account_log(self, acc_id: Optional[str], line: str) -> None:
        try:
            self.root.after(0, lambda: self._append_log_ui(acc_id, line))
        except Exception:
            pass

    def _append_log_ui(self, acc_id: Optional[str], line: str) -> None:
        target = self._get_active_log_target()
        if target is not None and acc_id != target:
            return
        self.log_text.configure(state=tk.NORMAL)
        # 初期の空プレースホルダー表示があれば消してから追記
        cur_txt = self.log_text.get("1.0", "end-1c")
        if cur_txt.startswith("（") and cur_txt.endswith("まだありません）"):
            self.log_text.delete("1.0", tk.END)
        self.log_text.insert(tk.END, line + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _clear_logs(self) -> None:
        target = self._get_active_log_target()
        self.scheduler.clear_logs(account_id=target)
        self._render_log_view()

    def _on_open_log_folder(self) -> None:
        target = self._get_active_log_target()
        folder = self.scheduler.get_account_log_dir(target)
        os.makedirs(folder, exist_ok=True)
        try:
            if sys.platform.startswith("win"):
                os.startfile(folder)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", folder])
            else:
                subprocess.Popen(["xdg-open", folder])
        except Exception as e:
            messagebox.showerror("開けません", f"ログフォルダを開けませんでした: {e}")

    def _enqueue_refresh_table(self) -> None:
        try:
            self.root.after(0, self._refresh_table_rows)
        except Exception:
            pass

    def _schedule_ui_tick(self) -> None:
        try:
            self._ui_tick_after_id = self.root.after(15000, self._on_ui_tick)
        except Exception:
            pass

    def _on_ui_tick(self) -> None:
        try:
            self._refresh_table_rows()
        except Exception:
            pass
        self._schedule_ui_tick()

    def reload_accounts(self, log_inherited: bool = False) -> None:
        self.folder_var.set(f"Excelフォルダ: {self.accounts_dir}")
        self.account_items = scan_account_excels(self.accounts_dir)
        self.account_configs.clear()
        self.account_del_configs.clear()

        for acc_id, path in self.account_items:
            try:
                migrated, mig_msg = migrate_standalone_excel_if_needed(path)
                if migrated and mig_msg:
                    self.scheduler.log(f"[{acc_id}] {mig_msg}")
                normalize_apiai_excel_styles(path)
                cfg = load_apiai_config(path, acc_id)
                del_cfg = load_auto_delete_config(path)
                self.account_configs[acc_id] = cfg
                self.account_del_configs[acc_id] = del_cfg
            except Exception as e:
                self.scheduler.log(f"[{acc_id}] Excel読込エラー: {e}")

        self.scheduler.set_accounts(self.account_items)

        for acc_id, path in self.account_items:
            cfg = self.account_configs.get(acc_id)
            del_cfg = self.account_del_configs.get(acc_id)
            if cfg is None:
                continue
            try:
                inherited_summary = self.scheduler.sync_account_from_excel(acc_id, path, cfg=cfg, del_cfg=del_cfg)
                if log_inherited and inherited_summary and acc_id not in self._startup_logged_accounts:
                    self._startup_logged_accounts.add(acc_id)
                    self.scheduler.log(f"[{acc_id}] 前回状態を引き継ぎました（{inherited_summary}）")
            except Exception as e:
                self.scheduler.log(f"[{acc_id}] 状態同期エラー: {e}")

        self._refresh_table_rows()
        self._refresh_log_filter_options()

        if self.selected_account_id and self.selected_account_id in self.account_configs:
            self._populate_detail_for(self.selected_account_id)
        elif self.account_items:
            first_id = self.account_items[0][0]
            self.selected_account_id = first_id
            if self.tree.exists(first_id):
                self.tree.selection_set(first_id)
            self._populate_detail_for(first_id)
        else:
            self._render_log_view()

        # Excelの A8 に OAuth認可URL/コード が貼られていれば自動で60日トークンへ変換する
        for acc_id, path in self.account_items:
            cfg = self.account_configs.get(acc_id)
            if cfg is None:
                continue
            raw_tok = str(cfg.access_token or "").strip()
            if not ThreadsApiClient.is_oauth_code_or_url(raw_tok):
                continue
            app_id = str(cfg.threads_app_id or "").strip()
            secret = str(cfg.app_secret or "").strip()
            redir = str(cfg.oauth_redirect_uri or DEFAULT_OAUTH_REDIRECT_URI).strip() or DEFAULT_OAUTH_REDIRECT_URI
            attempt_key = (acc_id, raw_tok, app_id, secret, redir)
            if acc_id in self._oauth_exchange_inflight or attempt_key in self._attempted_oauth_codes:
                continue
            self._attempted_oauth_codes.add(attempt_key)
            if app_id and secret:
                self.scheduler.log(f"[{acc_id}] Excel(A8)のOAuth認可URL/コードを検知 → 削除権限付き60日トークンへ自動変換します...")
                self._exchange_oauth_url_in_background(
                    acc_id=acc_id,
                    path=path,
                    raw_code_or_url=raw_tok,
                    app_id=app_id,
                    secret=secret,
                    redirect_uri=redir,
                    interactive=False,
                )
            else:
                missing = []
                if not app_id:
                    missing.append("F8(ThreadsアプリID)")
                if not secret:
                    missing.append("C8(Threads App Secret)")
                self.scheduler.log(
                    f"[{acc_id}] Excel(A8)にOAuth認可URLを検知しましたが、{' と '.join(missing)} が未入力のため変換待機中です。入力して「🔄 再読み込み」を押してください。"
                )

    def _refresh_table_rows(self) -> None:
        prev_sel = self.selected_account_id
        current_ids = [acc_id for acc_id, _ in self.account_items if acc_id in self.account_configs]
        existing_ids = list(self.tree.get_children())

        # アカウント構成が変わった場合のみ再構築、同じならインプレース更新（チラつき・選択解除を防止）
        if existing_ids != current_ids:
            for item in existing_ids:
                self.tree.delete(item)

        now = datetime.now()
        for acc_id, path in self.account_items:
            cfg = self.account_configs.get(acc_id)
            if cfg is None:
                continue
            st = self.scheduler.get_state(acc_id)
            del_cfg = self.account_del_configs.get(acc_id) or load_auto_delete_config(path)
            today_cnt = self.scheduler.get_today_post_count(acc_id, cfg)
            daily_str = f"{today_cnt}/{cfg.daily_post_limit}件" if cfg.daily_post_limit > 0 else f"{today_cnt}件"
            next_post_str = self.scheduler.get_next_post_summary(acc_id, now=now)
            next_del_str, _ = self.scheduler.get_next_delete_summary(acc_id, del_cfg=del_cfg, now=now)
            next_theme_str = self.scheduler.get_next_theme_summary(acc_id, cfg)
            if len(next_theme_str) > 22:
                next_theme_str = next_theme_str[:21] + "…"

            status_disp = self.scheduler.get_safety_pause_summary(acc_id, now=now) or st.status
            tok_disp = "未設定"
            if cfg.access_token:
                tok_disp = "認可URL変換待" if ThreadsApiClient.is_oauth_code_or_url(cfg.access_token) else "設定済"
            vals = (
                acc_id,
                "有効" if cfg.enabled else "無効",
                status_disp,
                daily_str,
                tok_disp,
                cfg.ai_engine[:20],
                next_post_str,
                next_del_str,
                next_theme_str,
                format_auto_delete_badge(del_cfg),
                st.last_result,
            )
            if self.tree.exists(acc_id):
                self.tree.item(acc_id, values=vals)
            else:
                self.tree.insert("", tk.END, iid=acc_id, values=vals)

        if prev_sel and self.tree.exists(prev_sel):
            if self.tree.selection() != (prev_sel,):
                self.tree.selection_set(prev_sel)
            self._update_detail_status_line(prev_sel)

        if self.scheduler.is_running:
            self.status_badge.configure(text=" 自動監視中 ", bg="#0d9488", fg="#ffffff")
            self.btn_start.configure(state=tk.DISABLED)
            self.btn_stop.configure(state=tk.NORMAL)
        else:
            self.status_badge.configure(text=" 停止中 ", bg="#334155", fg="#e2e8f0")
            self.btn_start.configure(state=tk.NORMAL)
            self.btn_stop.configure(state=tk.DISABLED)

    def _update_detail_status_line(self, acc_id: str) -> None:
        cfg = self.account_configs.get(acc_id)
        if not cfg:
            self.detail_status_var.set("")
            return
        del_cfg = self.account_del_configs.get(acc_id)
        today_cnt = self.scheduler.get_today_post_count(acc_id, cfg)
        cap_s = f"{today_cnt}/{cfg.daily_post_limit}件" if cfg.daily_post_limit > 0 else f"{today_cnt}件(上限なし)"
        next_post_s = self.scheduler.get_next_post_summary(acc_id)
        next_del_s, del_cnt = self.scheduler.get_next_delete_summary(acc_id, del_cfg=del_cfg)
        next_theme_s = self.scheduler.get_next_theme_summary(acc_id, cfg)
        if len(next_theme_s) > 36:
            next_theme_s = next_theme_s[:35] + "…"
        tok_s = self.scheduler.get_token_refresh_summary(acc_id, cfg)
        win_s = "ON" if cfg.use_ai_window else "OFF"
        failed_list = self.scheduler.get_failed_deletes_for_account(acc_id, cfg=cfg)
        failed_s = f"  ｜  削除不可/失敗: {len(failed_list)}件" if failed_list else ""
        safety_line = ""
        if self.scheduler.is_safety_paused(acc_id):
            st = self.scheduler.get_state(acc_id)
            until_s = st.safety_paused_until.strftime("%m/%d %H:%M") if st.safety_paused_until else "-"
            safety_line = f"\n🛡 安全停止クールダウン中（解除予定: {until_s} / 理由: {st.safety_pause_reason[:70]}）"
        self.detail_status_var.set(
            f"本日: {cap_s}  ｜  次回投稿: {next_post_s}  ｜  削除待機({del_cnt}件): {next_del_s}{failed_s}  ｜  次回テーマ: {next_theme_s}\n"
            f"AIウィンドウ: {win_s}  ｜  失敗時リトライ: {cfg.ai_retry_count}回  ｜  {tok_s}{safety_line}"
        )

    def _on_select_account(self, _event=None) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        acc_id = sel[0]
        self.selected_account_id = acc_id
        self._populate_detail_for(acc_id)

    def _populate_detail_for(self, acc_id: str) -> None:
        cfg = self.account_configs.get(acc_id)
        if not cfg:
            return
        self.vars["enabled"].set(cfg.enabled)
        self.vars["access_token"].set(cfg.access_token)
        self.vars["user_id"].set(cfg.user_id)
        self.vars["app_secret"].set(cfg.app_secret)
        self.vars["threads_app_id"].set(cfg.threads_app_id)
        self.vars["oauth_redirect_uri"].set(cfg.oauth_redirect_uri or DEFAULT_OAUTH_REDIRECT_URI)
        self.vars["reply_control"].set(cfg.reply_control or "everyone")
        self.vars["ai_engine"].set(cfg.ai_engine)
        self.vars["ai_model"].set(cfg.ai_model)
        self.vars["ai_fallback"].set(cfg.ai_fallback)
        self.vars["use_ai_window"].set(cfg.use_ai_window)
        self.vars["ai_api_key_or_url"].set(cfg.ai_api_key_or_url)
        self.vars["ai_retry_count"].set(str(cfg.ai_retry_count))
        self.vars["schedule_time"].set(cfg.schedule_time)
        self.vars["weekdays"].set(cfg.weekdays)
        self.vars["interval_text"].set(cfg.interval_text)
        self.vars["topic"].set(cfg.topic)
        self.vars["daily_post_limit"].set(str(cfg.daily_post_limit))
        self.vars["token_refresh_days"].set(str(cfg.token_refresh_days))
        self._update_detail_status_line(acc_id)
        if str(self.log_filter_var.get() or "") == "選択アカウント連動":
            self._render_log_view()

        merged_rows = self.scheduler.get_merged_history_rows(acc_id, cfg)
        for item in self.hist_tree.get_children():
            self.hist_tree.delete(item)
        for idx, h in enumerate(reversed(merged_rows)):
            self.hist_tree.insert(
                "",
                tk.END,
                iid=f"h_{idx}_{h.get('media_id', '')}",
                values=(
                    h.get("selected_theme", ""),
                    h.get("text", "").replace("\n", " "),
                    h.get("media_id", ""),
                    h.get("status", ""),
                    h.get("posted_at", ""),
                    h.get("scheduled_delete_at", ""),
                    h.get("deleted_at", ""),
                ),
            )

    def _get_selected_pair(self) -> Optional[Tuple[str, str]]:
        if not self.selected_account_id:
            messagebox.showinfo("未選択", "一覧からアカウントを選択してください。")
            return None
        for acc_id, path in self.account_items:
            if acc_id == self.selected_account_id:
                return acc_id, path
        return None

    def _on_start(self) -> None:
        self.reload_accounts()
        self.scheduler.start()

    def _on_stop(self) -> None:
        self.scheduler.stop()

    def _on_change_folder(self) -> None:
        folder = filedialog.askdirectory(title="アカウントExcelが入ったフォルダを選択", initialdir=self.accounts_dir)
        if folder:
            self.accounts_dir = folder
            self._save_dir(folder)
            self._startup_logged_accounts.clear()
            self.reload_accounts(log_inherited=True)
            self.scheduler.log(f"参照フォルダを変更しました: {folder}")

    def _on_new_account(self) -> None:
        name = simpledialog.askstring(
            "新規アカウント作成",
            "作成するアカウントID（Excelファイル名）を入力してください:\n例: my_threads_acc1",
            parent=self.root,
        )
        if not name:
            return
        raw_name = name.strip()
        if raw_name.lower().endswith(".xlsx"):
            raw_name = raw_name[:-5].strip()
        safe_name = "".join(ch for ch in raw_name if ch not in r'\/:*?"<>|').strip()
        if not safe_name:
            messagebox.showwarning("入力エラー", "有効なアカウント名を入力してください。")
            return
        os.makedirs(self.accounts_dir, exist_ok=True)
        path = os.path.join(self.accounts_dir, f"{safe_name}.xlsx")
        ok, msg = create_standalone_account_excel(path)
        if ok:
            self.selected_account_id = safe_name
            self.reload_accounts()
            self.scheduler.log(f"[{safe_name}] 新規アカウントExcelを作成しました: {path}", account_id=safe_name)
            messagebox.showinfo("作成完了", f"{msg}\n\n「API・設定クイック編集」タブにトークンとAIキーを入れて保存してください。")
        else:
            self.scheduler.log(f"[{safe_name}] 新規アカウント作成失敗: {msg}", account_id=safe_name)
            messagebox.showerror("作成失敗", msg)

    def _on_open_excel(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        _, path = pair
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except Exception as e:
            messagebox.showerror("開けません", f"Excelを開けませんでした: {e}")

    def _on_open_oauth_url(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, path = pair
        app_id = str(self.vars["threads_app_id"].get()).strip()
        redir = str(self.vars["oauth_redirect_uri"].get()).strip() or DEFAULT_OAUTH_REDIRECT_URI
        if not app_id:
            messagebox.showwarning(
                "ThreadsアプリIDが未入力です",
                "先に「ThreadsアプリID (F8)」を入力してください（Excelの F8 セルでも設定できます）。\n\n"
                "※Meta開発者画面 ＞ ユースケース『Threads APIにアクセス』＞『設定』にある数字の『ThreadsアプリID』です。",
            )
            return
        # 入力された F8 / G8 をExcelにも保存しておく
        save_apiai_fields(path, {"threads_app_id": app_id, "oauth_redirect_uri": redir})
        url = ThreadsApiClient.build_oauth_authorize_url(app_id, redir)
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(url)
        except Exception:
            pass
        try:
            webbrowser.open(url)
        except Exception as e:
            self.scheduler.log(f"[{acc_id}] ブラウザ起動エラー: {e}")
        self.scheduler.log(f"[{acc_id}] 削除権限付きOAuth認可URLをブラウザで開きました (AppID={app_id})")
        messagebox.showinfo(
            "ブラウザでThreads許可画面を開きました",
            "ブラウザでThreadsの許可画面を開きました（URLはクリップボードにもコピー済みです）。\n\n"
            "【次の手順（curl不要）】\n"
            "1. ブラウザで『続行 / 許可』を押す\n"
            "2. 画面が切り替わったら、ブラウザのアドレスバーのURL全体\n"
            "   （https://oauth.pstmn.io/v1/callback?code=...#_）をコピー\n"
            "3. Excelの A8（または画面のトークン欄）にそのまま貼り付けて\n"
            "   『🔄 再読み込み』または『💾 この設定をExcelへ保存』を押す\n\n"
            "→ 自動で削除権限付き60日トークンへ変換してExcelに保存します！",
        )

    def _exchange_oauth_url_in_background(
        self,
        acc_id: str,
        path: str,
        raw_code_or_url: str,
        app_id: str,
        secret: str,
        redirect_uri: str,
        interactive: bool = False,
    ) -> None:
        if acc_id in self._oauth_exchange_inflight:
            return
        self._oauth_exchange_inflight.add(acc_id)
        redir = str(redirect_uri or DEFAULT_OAUTH_REDIRECT_URI).strip() or DEFAULT_OAUTH_REDIRECT_URI

        def worker():
            try:
                ok, data, err = ThreadsApiClient.issue_long_lived_token_from_code(
                    app_id=app_id,
                    app_secret=secret,
                    redirect_uri=redir,
                    pasted_url_or_code=raw_code_or_url,
                )
            finally:
                self._oauth_exchange_inflight.discard(acc_id)

            if ok and data.get("access_token"):
                new_tok = str(data["access_token"]).strip()
                uid = str(data.get("user_id") or "").strip()
                uname = str(data.get("username") or "").strip()
                is_long = bool(data.get("is_long_lived"))
                days = round(int(data.get("expires_in", 5184000)) / 86400, 1)
                warning = str(data.get("warning") or "").strip()
                stamp = (
                    f"{datetime.now().strftime('%Y-%m-%d %H:%M')} OAuth削除権限付(約{days}日)"
                    if is_long
                    else f"{datetime.now().strftime('%Y-%m-%d %H:%M')} OAuth短期(削除権限付)"
                )
                save_payload = {
                    "access_token": new_tok,
                    "app_secret": secret,
                    "threads_app_id": app_id,
                    "oauth_redirect_uri": redir,
                    "token_updated_at": stamp,
                }
                if uid:
                    save_payload["user_id"] = uid
                save_ok, save_err = save_apiai_fields(path, save_payload)
                self.scheduler.record_token_refreshed(acc_id, new_tok)
                st = self.scheduler.get_state(acc_id)
                if st.safety_pause_category in ("auth", "permission", "retry_limit"):
                    self.scheduler.clear_safety_pause(acc_id, manual=False, note="削除権限付きOAuthトークン自動取得")
                user_disp = f"@{uname} (ID: {uid})" if uname else (f"ID: {uid}" if uid else "")
                self.scheduler.log(
                    f"[{acc_id}] 削除権限付き60日トークンを自動取得しExcel(A8)へ保存しました {user_disp} / 有効約{days}日"
                )
                if not save_ok:
                    self.scheduler.log(f"[{acc_id}] ※Excel保存警告: {save_err}")

                def on_done_ui():
                    self.reload_accounts()
                    cfg_after = self.account_configs.get(acc_id)
                    failed_after = self.scheduler.get_failed_deletes_for_account(acc_id, path, cfg=cfg_after)
                    warn_note = f"\n\n※注意: {warning}" if warning else ""
                    save_note = f"\n\n※Excel保存エラー: {save_err}（Excelが開いている場合は閉じてから再保存してください）" if not save_ok else ""
                    base_msg = (
                        f"アカウント「{acc_id}」の削除権限（threads_delete）付き60日トークンを自動取得し、"
                        f"Excelの A8 へ保存しました！\n\n"
                        f"・アカウント: {user_disp or acc_id}\n"
                        f"・有効期間: 約{days}日{warn_note}{save_note}"
                    )
                    if failed_after:
                        if messagebox.askyesno(
                            "削除権限付きトークン自動取得完了",
                            f"{base_msg}\n\n"
                            f"過去に『削除不可(権限) / 削除失敗』となった投稿が {len(failed_after)} 件あります。\n"
                            f"今すぐこれらを再チェックして削除しますか？",
                        ):
                            self._run_recheck_failed_deletes_worker(acc_id, path)
                    else:
                        messagebox.showinfo("削除権限付きトークン自動取得完了", base_msg)

                self.root.after(0, on_done_ui)
            else:
                self.scheduler.log(f"[{acc_id}] OAuth認可URL/コードからのトークン自動変換失敗: {err}")
                self.root.after(
                    0,
                    lambda: (
                        self.reload_accounts(),
                        messagebox.showerror(
                            "OAuthトークン自動変換失敗",
                            f"[{acc_id}] 認可URL/コードから削除権限付きトークンへの変換に失敗しました。\n\n"
                            f"{err}\n\n"
                            f"※認可コードは1回限り・短時間で失効するため、「🌐 削除権限URLを開く」から新しく取得したURLを貼り直してお試しください。",
                        ),
                    ),
                )

        threading.Thread(target=worker, daemon=True).start()

    def _on_save_settings(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, path = pair
        prev_cfg = self.account_configs.get(acc_id)
        new_tok = str(self.vars["access_token"].get()).strip()
        new_uid = str(self.vars["user_id"].get()).strip()
        app_secret = str(self.vars["app_secret"].get()).strip()
        threads_app_id = str(self.vars["threads_app_id"].get()).strip()
        oauth_redirect_uri = str(self.vars["oauth_redirect_uri"].get()).strip() or DEFAULT_OAUTH_REDIRECT_URI
        is_oauth_input = ThreadsApiClient.is_oauth_code_or_url(new_tok)

        # アクセストークンを別アカウントへ差し替えた際、古いユーザーIDが残っていたら自動クリア（次回自動取得）
        if prev_cfg and new_tok and prev_cfg.access_token and new_tok != prev_cfg.access_token and new_uid and new_uid == prev_cfg.user_id:
            new_uid = ""
            self.vars["user_id"].set("")

        updates = {
            "enabled": bool(self.vars["enabled"].get()),
            "access_token": new_tok,
            "user_id": new_uid,
            "app_secret": app_secret,
            "threads_app_id": threads_app_id,
            "oauth_redirect_uri": oauth_redirect_uri,
            "reply_control": str(self.vars["reply_control"].get()).strip() or "everyone",
            "ai_engine": str(self.vars["ai_engine"].get()).strip() or "duckai, gemini, pollinations",
            "ai_model": str(self.vars["ai_model"].get()).strip(),
            "ai_fallback": str(self.vars["ai_fallback"].get()).strip(),
            "use_ai_window": bool(self.vars["use_ai_window"].get()),
            "ai_api_key_or_url": str(self.vars["ai_api_key_or_url"].get()).strip(),
            "ai_retry_count": parse_non_negative_int(self.vars["ai_retry_count"].get(), default=2),
            "schedule_time": str(self.vars["schedule_time"].get()).strip() or "0:00-0:00",
            "weekdays": str(self.vars["weekdays"].get()).strip() or "毎日",
            "interval_text": str(self.vars["interval_text"].get()).strip() or "120〜360分",
            "topic": str(self.vars["topic"].get()).strip(),
            "daily_post_limit": parse_non_negative_int(self.vars["daily_post_limit"].get(), default=0),
            "token_refresh_days": parse_non_negative_int(self.vars["token_refresh_days"].get(), default=30),
        }
        ok, msg = save_apiai_fields(path, updates)
        if ok:
            if is_oauth_input:
                attempt_key = (acc_id, new_tok, threads_app_id, app_secret, oauth_redirect_uri)
                self._attempted_oauth_codes.add(attempt_key)
                self.reload_accounts()
                self.scheduler.log(f"[{acc_id}] 設定をExcelへ保存しました（OAuth認可URLを検知）")
                if threads_app_id and app_secret:
                    self._exchange_oauth_url_in_background(
                        acc_id=acc_id,
                        path=path,
                        raw_code_or_url=new_tok,
                        app_id=threads_app_id,
                        secret=app_secret,
                        redirect_uri=oauth_redirect_uri,
                        interactive=True,
                    )
                else:
                    messagebox.showwarning(
                        "自動変換に必要な項目が不足しています",
                        f"{acc_id} の設定を保存しました。\n\n"
                        "トークン欄 (A8) にOAuth認可URLが入っていますが、60日トークンへ自動変換するには\n"
                        "・ThreadsアプリID (F8)\n"
                        "・Threads App Secret (C8)\n"
                        "の両方の入力が必要です。入力後に再度保存してください。",
                    )
                return

            token_changed = bool(prev_cfg and new_tok and prev_cfg.access_token and new_tok != prev_cfg.access_token)
            if token_changed:
                st = self.scheduler.get_state(acc_id)
                if st.safety_pause_category in ("auth", "permission", "retry_limit"):
                    self.scheduler.clear_safety_pause(acc_id, manual=False, note="新しいアクセストークン保存")
            self.reload_accounts()
            self.scheduler.log(f"[{acc_id}] 設定をExcelへ保存しました")
            extra_hint = ""
            if token_changed:
                new_cfg = self.account_configs.get(acc_id)
                failed_after = self.scheduler.get_failed_deletes_for_account(acc_id, path, cfg=new_cfg)
                if failed_after:
                    extra_hint = (
                        f"\n\n※過去に削除不可・失敗となった投稿が {len(failed_after)} 件あります。"
                        "\n「投稿履歴 & 公式API削除」タブの『🔁 削除不可・失敗を再チェックして再削除』から再実行できます。"
                    )
                    self.scheduler.log(f"[{acc_id}] トークン更新を検知: 過去の削除不可・失敗 {len(failed_after)}件 は履歴タブから再削除できます")
            messagebox.showinfo("保存完了", f"{acc_id} の設定をExcelへ保存しました。{extra_hint}")
        else:
            messagebox.showerror("保存失敗", msg)

    def _on_check_token(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, path = pair
        tok = str(self.vars["access_token"].get()).strip()
        if not tok:
            messagebox.showwarning("未入力", "Threadsアクセストークンを入力してください。")
            return
        if ThreadsApiClient.is_oauth_code_or_url(tok):
            app_id = str(self.vars["threads_app_id"].get()).strip()
            sec = str(self.vars["app_secret"].get()).strip()
            redir = str(self.vars["oauth_redirect_uri"].get()).strip() or DEFAULT_OAUTH_REDIRECT_URI
            if app_id and sec:
                self._attempted_oauth_codes.add((acc_id, tok, app_id, sec, redir))
                self._exchange_oauth_url_in_background(acc_id, path, tok, app_id, sec, redir, interactive=True)
            else:
                messagebox.showwarning(
                    "OAuth認可URLを検知しました",
                    "A8（トークン欄）に認可URLが入っています。\n"
                    "「ThreadsアプリID (F8)」と「Threads App Secret (C8)」を入力してからもう一度押すと、自動で60日トークンへ変換します。",
                )
            return

        def worker():
            ok, data, err = ThreadsApiClient.get_me(tok)
            if ok:
                uid = str(data.get("id") or "")
                uname = str(data.get("username") or "")
                if uid:
                    save_apiai_fields(path, {"access_token": tok, "user_id": uid})
                st = self.scheduler.get_state(acc_id)
                if st.safety_pause_category == "auth":
                    self.scheduler.clear_safety_pause(acc_id, manual=False, note="トークン接続確認OK")
                self.scheduler.log(f"[{acc_id}] トークン接続OK! @{uname} (ID: {uid})")
                self.root.after(0, lambda: (self.reload_accounts(), messagebox.showinfo("接続OK", f"接続成功！\n\nユーザー名: @{uname}\nユーザーID: {uid}\n\nユーザーIDをExcelへ自動保存しました。")))
            else:
                self.scheduler.log(f"[{acc_id}] トークン確認エラー: {err}")
                self.scheduler.handle_api_error_for_account(acc_id, err, context="manual")
                self.root.after(0, lambda: (self.reload_accounts(), messagebox.showerror("接続失敗", err)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_exchange_token(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, path = pair
        tok = str(self.vars["access_token"].get()).strip()
        sec = str(self.vars["app_secret"].get()).strip()
        app_id = str(self.vars["threads_app_id"].get()).strip()
        redir = str(self.vars["oauth_redirect_uri"].get()).strip() or DEFAULT_OAUTH_REDIRECT_URI

        if ThreadsApiClient.is_oauth_code_or_url(tok):
            if not app_id or not sec:
                messagebox.showwarning(
                    "入力不足",
                    "OAuth認可URL/コードから60日トークンへ変換するには、\n"
                    "・ThreadsアプリID (F8)\n"
                    "・Threads App Secret (C8)\n"
                    "の両方を入力してください。",
                )
                return
            self._attempted_oauth_codes.add((acc_id, tok, app_id, sec, redir))
            self._exchange_oauth_url_in_background(acc_id, path, tok, app_id, sec, redir, interactive=True)
            return

        if not tok or not sec:
            messagebox.showwarning("入力不足", "短期トークン（または認可URL）と Threads App Secret の両方を入力してください。")
            return

        def worker():
            ok, data, err = ThreadsApiClient.exchange_short_to_long_token(tok, sec)
            if ok and data.get("access_token"):
                new_tok = str(data["access_token"]).strip()
                days = round(int(data.get("expires_in", 5184000)) / 86400, 1)
                stamp = f"{datetime.now().strftime('%Y-%m-%d %H:%M')} 長期変換済(約{days}日)"
                save_apiai_fields(path, {"access_token": new_tok, "app_secret": sec, "token_updated_at": stamp})
                self.scheduler.record_token_refreshed(acc_id, new_tok)
                self.scheduler.log(f"[{acc_id}] 長期トークンへ変換完了（有効期間 約{days}日）")
                self.root.after(0, lambda: (self.reload_accounts(), messagebox.showinfo("変換成功", f"長期トークン(約{days}日)へ変換し、Excelへ自動保存しました！")))
            else:
                self.scheduler.log(f"[{acc_id}] 長期トークン変換失敗: {err}")
                self.scheduler.handle_api_error_for_account(acc_id, err, context="manual")
                self.root.after(0, lambda: (self.reload_accounts(), messagebox.showerror("変換失敗", err)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_refresh_token(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, path = pair
        tok = str(self.vars["access_token"].get()).strip()
        if not tok:
            messagebox.showwarning("未入力", "長期アクセストークンを入力してください。")
            return

        def worker():
            ok, data, err = ThreadsApiClient.refresh_long_lived_token(tok)
            if ok and data.get("access_token"):
                new_tok = str(data["access_token"]).strip()
                days = round(int(data.get("expires_in", 5184000)) / 86400, 1)
                stamp = f"{datetime.now().strftime('%Y-%m-%d %H:%M')} 更新済(約{days}日)"
                save_apiai_fields(path, {"access_token": new_tok, "token_updated_at": stamp})
                self.scheduler.record_token_refreshed(acc_id, new_tok)
                self.scheduler.log(f"[{acc_id}] 長期トークン期限を約{days}日に延長しました")
                self.root.after(0, lambda: (self.reload_accounts(), messagebox.showinfo("更新成功", f"トークン有効期限を約{days}日に延長し、Excelへ保存しました！")))
            else:
                self.scheduler.log(f"[{acc_id}] トークン更新失敗: {err}")
                self.scheduler.handle_api_error_for_account(acc_id, err, context="manual")
                self.root.after(0, lambda: (self.reload_accounts(), messagebox.showerror("更新失敗", err)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_test_post(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, path = pair
        cfg = self.account_configs.get(acc_id)
        if cfg and cfg.daily_post_limit > 0:
            today_cnt = self.scheduler.get_today_post_count(acc_id, cfg)
            if today_cnt >= cfg.daily_post_limit:
                if not messagebox.askyesno(
                    "本日上限に達しています",
                    f"アカウント「{acc_id}」は本日の最大投稿数上限（{today_cnt}/{cfg.daily_post_limit}件）に達しています。\n\n手動テスト投稿をこのまま実行しますか？",
                ):
                    return
        if not messagebox.askyesno("テスト投稿の確認", f"アカウント「{acc_id}」でAI文章を生成し、今すぐThreads公式APIへ1件投稿しますか？"):
            return

        def worker():
            ok, msg = self.scheduler.execute_post_once(acc_id, path, from_scheduler=False)
            self.root.after(0, lambda: (self.reload_accounts(), messagebox.showinfo("投稿成功", msg) if ok else messagebox.showerror("投稿失敗", msg)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_reset_post_wait(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, path = pair
        cfg = self.account_configs.get(acc_id)
        theme_s = self.scheduler.get_next_theme_summary(acc_id, cfg) if cfg else "-"
        if not messagebox.askyesno(
            "ポスト待機リセット（即時投稿）",
            f"アカウント「{acc_id}」のポスト待機時間をリセットし、今すぐ1件投稿を実行しますか？\n\n次回テーマ: {theme_s}\n※完了後、新しいポスト間隔で次回予定が再計算されます。",
        ):
            return

        def worker():
            ok, msg = self.scheduler.reset_post_wait_and_execute(acc_id, path, bypass_daily_limit=True)
            self.root.after(0, lambda: (self.reload_accounts(), messagebox.showinfo("即時投稿完了", msg) if ok else messagebox.showerror("即時投稿失敗", msg)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_reset_delete_wait(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, path = pair
        cfg = self.account_configs.get(acc_id)
        del_cfg = self.account_del_configs.get(acc_id)
        _, pending_cnt = self.scheduler.get_next_delete_summary(acc_id, del_cfg=del_cfg)
        failed_items = self.scheduler.get_failed_deletes_for_account(acc_id, path, cfg=cfg)
        perm_failed_cnt = sum(1 for x in failed_items if "権限" in str(x.get("status") or ""))
        if pending_cnt == 0 and not failed_items:
            messagebox.showinfo("削除対象なし", f"アカウント「{acc_id}」に削除待機中の投稿はありません。")
            return
        if pending_cnt == 0 and failed_items:
            if messagebox.askyesno(
                "削除不可・失敗の再チェック確認",
                f"アカウント「{acc_id}」に通常の削除待機はありませんが、\n"
                f"過去に『削除不可・削除失敗』となった投稿が {len(failed_items)} 件あります。\n\n"
                f"これらを再チェックしてThreads公式APIで再削除しますか？",
            ):
                self._run_recheck_failed_deletes_worker(acc_id, path)
            return
        note = ""
        if perm_failed_cnt > 0:
            note += f"\n（※過去の『削除不可(権限)』{perm_failed_cnt} 件もあわせて再削除チェックします）"
        if del_cfg and not del_cfg.enabled:
            note += "\n（※Excelの自動削除設定はOFFですが、リセット操作により即時削除します）"
        if not messagebox.askyesno(
            "削除待機リセット（即時削除）",
            f"アカウント「{acc_id}」の削除待機時間をリセットし、削除対象の投稿を今すぐThreads公式APIから削除しますか？{note}",
        ):
            return

        def worker():
            cnt, msg = self.scheduler.reset_delete_wait_and_execute(
                acc_id,
                path,
                ignore_disabled=True,
                include_permission_skipped=True,
            )
            self.root.after(0, lambda: (self.reload_accounts(), messagebox.showinfo("即時削除完了", msg)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_reset_both_waits(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, path = pair
        cfg = self.account_configs.get(acc_id)
        del_cfg = self.account_del_configs.get(acc_id)
        _, pending_cnt = self.scheduler.get_next_delete_summary(acc_id, del_cfg=del_cfg)
        theme_s = self.scheduler.get_next_theme_summary(acc_id, cfg) if cfg else "-"
        if not messagebox.askyesno(
            "待機時間すべてリセット（即時削除 & 即時投稿）",
            f"アカウント「{acc_id}」の削除待機・ポスト待機を両方リセットして即時実行しますか？\n\n"
            f"1. 既存の削除待機ポスト ({pending_cnt}件) を即時削除\n"
            f"2. 次回テーマ（{theme_s}）で即時投稿を実行\n"
            f"※先に既存ポストを削除してから新規投稿するため、新しい投稿は消えません。",
        ):
            return

        def worker():
            ok, msg = self.scheduler.reset_all_waits_and_execute(acc_id, path, ignore_disabled_delete=True, bypass_daily_limit=True)
            self.root.after(0, lambda: (self.reload_accounts(), messagebox.showinfo("待機リセット即時実行完了", msg) if ok else messagebox.showwarning("待機リセット実行結果", msg)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_clear_safety_pause(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, _ = pair
        if not self.scheduler.is_safety_paused(acc_id):
            messagebox.showinfo("安全停止なし", f"{acc_id} は現在安全停止クールダウン中ではありません。")
            return
        st = self.scheduler.get_state(acc_id)
        until_s = st.safety_paused_until.strftime("%m/%d %H:%M") if st.safety_paused_until else "-"
        if not messagebox.askyesno(
            "安全停止クールダウン解除",
            f"アカウント「{acc_id}」は安全停止中です。\n\n"
            f"解除予定: {until_s}\n"
            f"理由: {st.safety_pause_reason[:140]}\n\n"
            f"制限やトークンの原因を確認済みですか？\n手動で安全停止を解除して再開可能にしますか？",
        ):
            return
        self.scheduler.clear_safety_pause(acc_id, manual=True)
        self.reload_accounts()
        messagebox.showinfo("解除完了", f"{acc_id} の安全停止クールダウンを解除しました。")

    def _on_reset_all_accounts_waits(self) -> None:
        targets = [
            (acc_id, path)
            for acc_id, path in self.account_items
            if (acc_id in self.account_configs)
            and self.account_configs[acc_id].enabled
            and bool(self.account_configs[acc_id].access_token)
            and not self.scheduler.is_safety_paused(acc_id)
        ]
        if not targets:
            messagebox.showinfo("対象アカウントなし", "実行可能なアカウントがありません（無効・未設定、または安全停止クールダウン中です）。")
            return
        names = ", ".join(acc_id for acc_id, _ in targets)
        if not messagebox.askyesno(
            "全有効アカウント待機リセット",
            f"有効な全 {len(targets)} アカウント（{names}）の削除待機・ポスト待機をリセットし、\n"
            f"順番に「即時削除 → 即時投稿」を実行しますか？\n※安全停止クールダウン中のアカウントは自動除外されます。",
        ):
            return

        def worker():
            lines: List[str] = []
            for acc_id, path in targets:
                ok, summary = self.scheduler.reset_all_waits_and_execute(
                    acc_id,
                    path,
                    ignore_disabled_delete=True,
                    bypass_daily_limit=True,
                )
                first_line = summary.replace("\n", " / ")[:120]
                lines.append(f"[{acc_id}] {'OK' if ok else '要確認'}: {first_line}")
            result_text = "\n".join(lines)
            self.root.after(0, lambda: (self.reload_accounts(), messagebox.showinfo("全アカウント待機リセット完了", result_text)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_delete_selected_post(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, path = pair
        sel = self.hist_tree.selection()
        if not sel:
            messagebox.showinfo("未選択", "履歴一覧から削除したい投稿を選択してください。")
            return
        vals = self.hist_tree.item(sel[0], "values")
        media_id = str(vals[2]).strip() if len(vals) > 2 else ""
        if not media_id:
            return
        if not messagebox.askyesno("削除確認", f"投稿ID: {media_id}\nをThreads公式APIから完全に削除しますか？"):
            return

        cfg = self.account_configs.get(acc_id)
        tok = str(self.vars["access_token"].get()).strip() or (cfg.access_token if cfg else "")

        def worker():
            ok, err = ThreadsApiClient.delete_post(tok, media_id)
            if ok:
                done_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                self.scheduler.mark_post_deleted_state(acc_id, media_id)
                mark_apiai_history_deleted(path, media_id, deleted_at=done_at)
                self.scheduler.log(f"[{acc_id}] 公式APIで削除完了: ID={media_id} ({done_at})")
                self.root.after(0, lambda: (self.reload_accounts(), messagebox.showinfo("削除完了", f"投稿 (ID: {media_id}) を削除しました。")))
            else:
                self.scheduler.log(f"[{acc_id}] 削除失敗: {err}")
                self.scheduler.handle_api_error_for_account(acc_id, err, context="manual")
                self.root.after(0, lambda: (self.reload_accounts(), messagebox.showerror("削除失敗", err)))

        threading.Thread(target=worker, daemon=True).start()

    def _run_recheck_failed_deletes_worker(self, acc_id: str, path: str) -> None:
        def worker():
            cnt, msg = self.scheduler.recheck_skipped_deletes_for_account(acc_id, path, include_not_found=True)
            self.root.after(0, lambda: (self.reload_accounts(), messagebox.showinfo("再チェック・再削除完了", msg)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_recheck_failed_deletes(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, path = pair
        cfg = self.account_configs.get(acc_id)
        failed_items = self.scheduler.get_failed_deletes_for_account(acc_id, path, cfg=cfg)
        if not failed_items:
            messagebox.showinfo(
                "再チェック対象なし",
                f"アカウント「{acc_id}」に『削除不可(権限)』『削除失敗』などの投稿はありません。",
            )
            return

        counts: Dict[str, int] = {}
        for item in failed_items:
            st_lbl = str(item.get("status") or "削除不可")
            counts[st_lbl] = counts.get(st_lbl, 0) + 1
        breakdown = "\n".join(f"・{k}: {v}件" for k, v in counts.items())

        if not messagebox.askyesno(
            "削除不可・失敗の再チェック＆再削除",
            f"アカウント「{acc_id}」の削除不可・失敗投稿（計 {len(failed_items)} 件）を再チェックして再削除しますか？\n\n"
            f"{breakdown}\n\n"
            f"※権限エラー(code=10)が解消していない場合は、最初の1件で自動中断し無駄なAPI呼び出しを防ぎます。",
        ):
            return

        self._run_recheck_failed_deletes_worker(acc_id, path)

    def _on_run_autodelete_now(self) -> None:
        pair = self._get_selected_pair()
        if not pair:
            return
        acc_id, path = pair

        def worker():
            cnt, msg = self.scheduler.run_auto_delete_for_account(
                acc_id,
                path,
                silent=False,
                include_permission_skipped=True,
            )
            self.root.after(0, lambda: (self.reload_accounts(), messagebox.showinfo("自動削除チェック完了", msg)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_close(self) -> None:
        if self.scheduler.is_running:
            if not messagebox.askyesno("終了確認", "自動監視が実行中です。現在の待機時間・削除対象・テーマを保存してアプリを終了しますか？"):
                return
            self.scheduler.stop()
        else:
            self.scheduler._save_rotation_file()
        if self._ui_tick_after_id:
            try:
                self.root.after_cancel(self._ui_tick_after_id)
            except Exception:
                pass
        try:
            cleanup_all_web_ai_processes(os.path.join(BASE_DIR, "ai_window_profile"))
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass
        # バックグラウンドスレッドやファイルハンドルがフォルダを掴み続けないよう確実に終了
        os._exit(0)


def main() -> None:
    try:
        root = tk.Tk()
        ThreadsApiAiApp(root)
        root.mainloop()
    except Exception:
        import traceback
        err_text = traceback.format_exc()
        err_log = os.path.join(BASE_DIR, "launch_error.log")
        try:
            with open(err_log, "a", encoding="utf-8") as f:
                f.write(f"\n[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] Unhandled exception:\n{err_text}\n")
        except Exception:
            pass
        try:
            r = tk.Tk()
            r.withdraw()
            messagebox.showerror("起動エラー", f"エラーが発生しました（launch_error.log に記録しました）:\n\n{err_text[:600]}")
            r.destroy()
        except Exception:
            pass
        raise
    finally:
        try:
            cleanup_all_web_ai_processes(os.path.join(BASE_DIR, "ai_window_profile"))
        except Exception:
            pass


if __name__ == "__main__":
    main()
