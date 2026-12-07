# -*- coding: utf-8 -*-
"""
完全分離ペイン・ワーカープロセス (isolated_pane_worker.py)
========================================================================
アカウントごとに独立した OS プロセスとして起動され、以下を 100% 独立保持します:
  1. プロキシ: --proxy-server=http://127.0.0.1:<アカウント専用リレーポート>
  2. セッション: QWebEngineProfile (qt_profiles/<account_id>/storage & cache)
  3. 端末指紋: User-Agent / Accept-Language / ステルス JS
  4. 画面構成: 左ペイン(Threads直操作) + 右ペイン(Muse自動承認監視) を
     同一プロファイル・同一プロキシ内で表示切替 (split / muse / threads)
  5. 親プロセス連携:
     - 起動完了時に {"event": "ready", "win_id": <HWND>} を stdout へ通知
     - 親プロセスからの stdin JSON Lines コマンド (toggle / navigate / reload_config / view_mode / shutdown) をリアルタイム処理
"""
import argparse
import json
import os
import random
import re
import sys
import threading
import time
import traceback
import unicodedata
from datetime import datetime
from typing import Any, Dict, List, Optional

os.environ.setdefault("QTWEBENGINE_DISABLE_SANDBOX", "1")

# 親ディレクトリを import パスに追加
_THIS_DIR = os.path.dirname(os.path.abspath(__file__))
_ROOT_DIR = os.path.dirname(_THIS_DIR)
if _ROOT_DIR not in sys.path:
    sys.path.insert(0, _ROOT_DIR)

from muse_core.account_bridge import MuseAccountProfile
from muse_core.ai_post_generator import (
    build_compact_muse_ai_prompt,
    generate_post_locally_from_ai_config,
    is_refusal_or_invalid_post,
)
from muse_core.auto_approve_js import (
    build_checkpoint_watch_js,
    build_muse_auto_approve_js,
    build_muse_dispatch_js,
    build_muse_new_chat_click_js,
    build_stealth_js,
    build_threads_auto_delete_js,
)
from muse_core.config_loader import load_muse_config, resolve_account_config
from muse_core.excel_post_bridge import (
    AiPostConfig,
    QueuedPost,
    _is_matching_weekday,
    _is_within_time_slot,
    append_ai_post_history_row,
    append_apiai_history_row,
    commit_ai_theme_step,
    count_account_posts,
    inspect_account_posts_summary,
    load_ai_ng_rows_from_excel,
    load_ai_post_config,
    load_apiai_ng_rows_from_excel,
    load_apiai_sheet_settings,
    load_auto_delete_rules_from_excel,
    load_muse_sheet_settings,
    mark_apiai_history_deleted,
    mark_post_status,
    parse_delete_delay_to_sec,
    pick_next_unposted_post,
    pick_unposted_ai_stock_post,
    save_apiai_settings_to_excel,
)
from muse_core.threads_official_api import ThreadsOfficialApiClient


if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
if hasattr(sys.stderr, "reconfigure"):
    try:
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def emit_ipc(payload: Dict[str, Any]) -> None:
    try:
        sys.stdout.write(json.dumps(payload, ensure_ascii=False) + "\n")
        sys.stdout.flush()
    except Exception:
        pass


def _terminate_own_child_processes_win32() -> None:
    """このワーカーが起動した残存子プロセス(QtWebEngineProcess.exe等)を確実に終了する"""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        from ctypes import wintypes

        my_pid = os.getpid()
        kernel32 = ctypes.windll.kernel32

        class PROCESSENTRY32W(ctypes.Structure):
            _fields_ = [
                ("dwSize", wintypes.DWORD),
                ("cntUsage", wintypes.DWORD),
                ("th32ProcessID", wintypes.DWORD),
                ("th32DefaultHeapID", ctypes.c_size_t),
                ("th32ModuleID", wintypes.DWORD),
                ("cntThreads", wintypes.DWORD),
                ("th32ParentProcessID", wintypes.DWORD),
                ("pcPriClassBase", wintypes.LONG),
                ("dwFlags", wintypes.DWORD),
                ("szExeFile", wintypes.WCHAR * 260),
            ]

        kernel32.CreateToolhelp32Snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
        kernel32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
        kernel32.Process32FirstW.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
        kernel32.Process32FirstW.restype = wintypes.BOOL
        kernel32.Process32NextW.argtypes = [wintypes.HANDLE, ctypes.POINTER(PROCESSENTRY32W)]
        kernel32.Process32NextW.restype = wintypes.BOOL
        kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        kernel32.OpenProcess.restype = wintypes.HANDLE
        kernel32.TerminateProcess.argtypes = [wintypes.HANDLE, wintypes.UINT]
        kernel32.TerminateProcess.restype = wintypes.BOOL
        kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
        kernel32.CloseHandle.restype = wintypes.BOOL

        snap = kernel32.CreateToolhelp32Snapshot(0x00000002, 0)
        invalid_handle = ctypes.c_void_p(-1).value
        if not snap or snap == invalid_handle:
            return

        child_pids: List[int] = []
        try:
            entry = PROCESSENTRY32W()
            entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
            if kernel32.Process32FirstW(snap, ctypes.byref(entry)):
                while True:
                    if int(entry.th32ParentProcessID) == my_pid and int(entry.th32ProcessID) != my_pid:
                        child_pids.append(int(entry.th32ProcessID))
                    if not kernel32.Process32NextW(snap, ctypes.byref(entry)):
                        break
        finally:
            kernel32.CloseHandle(snap)

        for cpid in child_pids:
            h_proc = kernel32.OpenProcess(0x0001, False, cpid)
            if h_proc:
                try:
                    kernel32.TerminateProcess(h_proc, 0)
                finally:
                    kernel32.CloseHandle(h_proc)
    except Exception:
        pass


def _force_exit_worker(code: int = 0) -> None:
    _terminate_own_child_processes_win32()
    os._exit(code)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Isolated QWebEngine Pane Worker")
    parser.add_argument("--base-dir", required=True)
    parser.add_argument("--account-json", required=True)
    parser.add_argument("--proxy-port", type=int, default=0)
    parser.add_argument("--embed-mode", default="container", choices=["container", "standalone"])
    parser.add_argument("--pane-index", type=int, default=0)
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    account_data = json.loads(args.account_json)
    account = MuseAccountProfile.from_dict(account_data)
    global_cfg = load_muse_config(args.base_dir)
    acc_cfg = resolve_account_config(global_cfg, account.account_id)

    # 1. PySide6 / QtWebEngine インポート前にプロセス専用の Chromium フラグ＆プロキシを環境変数とargvの両方へ注入
    #    (Qt 6 / PySide6 の QtWebEngine は QTWEBENGINE_CHROMIUM_FLAGS と QNetworkProxy.setApplicationProxy の両方が確実)
    chromium_flags = ["--disable-gpu-sandbox"]
    stealth_cfg = acc_cfg.get("stealth") or {}
    for flag in stealth_cfg.get("extra_chromium_flags") or []:
        if flag and str(flag) not in chromium_flags:
            chromium_flags.append(str(flag))

    if args.proxy_port > 0:
        chromium_flags.append(f"--proxy-server=http://127.0.0.1:{args.proxy_port}")
        chromium_flags.append("--proxy-bypass-list=<-loopback>")
        chromium_flags.append("--force-webrtc-ip-handling-policy=disable_non_proxied_udp")

    existing_ce_flags = os.environ.get("QTWEBENGINE_CHROMIUM_FLAGS", "").strip()
    os.environ["QTWEBENGINE_CHROMIUM_FLAGS"] = (
        f"{existing_ce_flags} " if existing_ce_flags else ""
    ) + " ".join(chromium_flags)
    qt_argv = [sys.argv[0]] + chromium_flags

    # 遅延 import: フラグ整形後に PySide6 を読み込む
    from PySide6.QtCore import QDateTime, QEvent, QObject, Qt, QTimer, QUrl, Signal
    from PySide6.QtWidgets import QApplication
    QApplication.setAttribute(Qt.AA_ShareOpenGLContexts, True)
    from PySide6.QtNetwork import QNetworkCookie, QNetworkProxy
    from PySide6.QtWebEngineCore import (
        QWebEnginePage,
        QWebEngineProfile,
        QWebEngineScript,
        QWebEngineSettings,
    )
    from PySide6.QtWebEngineWidgets import QWebEngineView
    from PySide6.QtWidgets import (
        QFrame,
        QHBoxLayout,
        QLabel,
        QLineEdit,
        QPushButton,
        QSplitter,
        QVBoxLayout,
        QWidget,
    )

    class StdinCommandBridge(QObject):
        command_received = Signal(dict)

        def start(self) -> None:
            t = threading.Thread(target=self._loop, daemon=True)
            t.start()

        def _loop(self) -> None:
            try:
                for line in sys.stdin:
                    line = line.strip()
                    if not line:
                        continue
                    try:
                        cmd = json.loads(line)
                        if isinstance(cmd, dict):
                            self.command_received.emit(cmd)
                    except Exception:
                        continue
            except Exception:
                pass
            # 親プロセス終了(stdin EOF)時はゾンビ化・フォルダロック防止のため自動終了する
            watchdog = threading.Timer(3.5, lambda: _force_exit_worker(0))
            watchdog.daemon = True
            watchdog.start()
            try:
                self.command_received.emit({"cmd": "shutdown"})
            except Exception:
                _force_exit_worker(0)

    class MuseWebPage(QWebEnginePage):
        muse_event_received = Signal(str, str, str)

        def __init__(self, profile: QWebEngineProfile, account_id: str, parent=None, acc_cfg: Optional[Dict[str, Any]] = None):
            super().__init__(profile, parent)
            self.account_id = account_id
            self._acc_cfg = acc_cfg or {}
            self._popups = []

        def createWindow(self, _window_type):
            popup_view = QWebEngineView()
            popup_page = MuseWebPage(self.profile(), self.account_id, popup_view, self._acc_cfg)
            popup_page.muse_event_received.connect(self.muse_event_received)
            try:
                sc_st = QWebEngineScript()
                sc_st.setName("muse_popup_stealth")
                sc_st.setInjectionPoint(QWebEngineScript.DocumentCreation)
                sc_st.setWorldId(QWebEngineScript.MainWorld)
                sc_st.setRunsOnSubFrames(True)
                sc_st.setSourceCode(build_stealth_js(self._acc_cfg.get("stealth") or {}))
                popup_page.scripts().insert(sc_st)

                sc_cp = QWebEngineScript()
                sc_cp.setName("muse_popup_checkpoint")
                sc_cp.setInjectionPoint(QWebEngineScript.DocumentReady)
                sc_cp.setWorldId(QWebEngineScript.MainWorld)
                sc_cp.setRunsOnSubFrames(True)
                sc_cp.setSourceCode(build_checkpoint_watch_js(self.account_id, self._acc_cfg.get("safety") or {}))
                popup_page.scripts().insert(sc_cp)
            except Exception:
                pass
            popup_view.setPage(popup_page)
            popup_view.setWindowTitle(f"@{self.account_id} - ログイン/認証ポップアップ")
            popup_view.resize(560, 720)
            popup_view.setAttribute(Qt.WA_DeleteOnClose, True)

            def _on_destroyed(*_a):
                try:
                    self._popups.remove(popup_view)
                except ValueError:
                    pass

            popup_view.destroyed.connect(_on_destroyed)
            popup_page.windowCloseRequested.connect(popup_view.close)
            self._popups.append(popup_view)
            popup_view.show()
            return popup_page

        def close_popups(self) -> None:
            for pv in list(self._popups):
                try:
                    pv.close()
                except Exception:
                    pass
            self._popups.clear()

        def javaScriptConsoleMessage(self, level, message, lineNumber, sourceID):
            if isinstance(message, str) and message.startswith("[MUSE_EVENT]"):
                try:
                    data = json.loads(message[len("[MUSE_EVENT]"):])
                    self.muse_event_received.emit(
                        self.account_id,
                        str(data.get("type", "info")),
                        str(data.get("detail", "")),
                    )
                    return
                except Exception:
                    pass
            super().javaScriptConsoleMessage(level, message, lineNumber, sourceID)

    class IsolatedAccountWindow(QWidget):
        ai_post_ready = Signal(object, str, str, bool)
        ai_window_request_needed = Signal(object, str)
        official_api_post_done = Signal(bool, dict, str, object)
        official_api_delete_done = Signal(str, bool, str)
        official_api_test_done = Signal(str, bool, str)

        def __init__(self):
            super().__init__()
            self.account = account
            self.base_dir = args.base_dir
            self.acc_cfg = acc_cfg
            self.approved_count = 0
            ui_cfg = acc_cfg.get("ui") or {}
            dispatch_cfg = acc_cfg.get("dispatch") or {}
            self.auto_approve_enabled = bool(ui_cfg.get("auto_approve_on_start", True))
            self.view_mode = str(ui_cfg.get("default_pane_view_mode") or "muse")
            self._threads_loaded = False
            self._muse_loaded = False
            self._shutting_down = False

            # 方法B: Excel (固定ポスト + AIポスト) -> Muse / APIAI 自動送信ステート
            self.muse_sheet_cfg: Dict[str, Any] = load_muse_sheet_settings(self.base_dir, self.account.account_id)
            self.apiai_cfg: Dict[str, Any] = load_apiai_sheet_settings(self.base_dir, self.account.account_id)
            self.excel_auto_delete_cfg: Dict[str, Any] = load_auto_delete_rules_from_excel(self.base_dir, self.account.account_id)
            self.excel_ai_ng_cfg: Dict[str, Any] = load_ai_ng_rows_from_excel(self.base_dir, self.account.account_id)
            self.excel_apiai_ng_cfg: Dict[str, Any] = load_apiai_ng_rows_from_excel(self.base_dir, self.account.account_id)

            self._force_show_browser: bool = False
            self.api_publishing: bool = False
            self._apiai_post_count: int = 0
            self._apiai_last_summary: str = "待機中（『APIAI』シートの設定とトークンを参照してThreads公式APIへ直接投稿します）"

            init_dispatch = bool(dispatch_cfg.get("enabled_on_start", False))
            if self.account.muse_dispatch_enabled is False or self.muse_sheet_cfg.get("muse_dispatch_enabled") is False:
                init_dispatch = False
            self.dispatch_enabled = init_dispatch
            self.active_post: Optional[QueuedPost] = None
            self.active_ai_record: Optional[Dict[str, Any]] = None
            self.ai_post_cfg: Optional[AiPostConfig] = None
            self.generating_ai: bool = False
            self._pending_ai_req_id: Optional[str] = None
            self._pending_ai_cfg: Optional[AiPostConfig] = None
            self.waiting_approval: bool = False
            self.dispatched_since_new_chat: int = 0
            self.next_dispatch_remaining_sec: int = 0
            self.queue_unposted: int = 0
            self.queue_total: int = 0
            self.queue_xlsx_path: Optional[str] = None
            self._pending_dispatch_token: int = 0

            # NG語句再生成 / スキップ・再試行 / 左ペインThreads自動削除 (すべてMuse追加トークン0設計)
            self.consecutive_errors: int = 0
            self._ai_regen_attempts: int = 0
            self._post_retry_counts: Dict[str, int] = {}
            self._retry_pending_payload: Optional[Dict[str, Any]] = None
            safe_acc_file = re.sub(r"[^a-zA-Z0-9_.-]+", "_", self.account.account_id) or "default"
            log_dir = os.path.join(self.base_dir, "log")
            os.makedirs(log_dir, exist_ok=True)
            self._delete_queue_path: str = os.path.join(log_dir, f"{safe_acc_file}_muse_delete_queue.json")
            self._apiai_token_state_path: str = os.path.join(log_dir, f"{safe_acc_file}_apiai_token_state.json")
            self._delete_queue: List[Dict[str, Any]] = self._load_delete_queue()
            self._active_delete_job: Optional[Dict[str, Any]] = None
            self._active_delete_token: int = 0

            # 待機中スリープ（省メモリ・省CPU） & 人間確認/アカウント停止セーフガード
            self.is_sleeping: bool = False
            self._last_activity_ts: float = time.time()
            self._sleep_suppress_until: float = 0.0
            self.checkpoint_halted: bool = False
            self.checkpoint_kind: str = ""
            self.checkpoint_reason: str = ""

            self.ai_post_ready.connect(self._on_ai_post_ready)
            self.ai_window_request_needed.connect(self._dispatch_to_ai_window)
            self.official_api_post_done.connect(self._on_official_api_post_done)
            self.official_api_delete_done.connect(self._on_official_api_delete_done)
            self.official_api_test_done.connect(self._on_official_api_test_done)

            if args.embed_mode == "container":
                self.setWindowFlags(Qt.FramelessWindowHint)
            else:
                self.setWindowTitle(
                    f"@{account.account_id} - Threads/Muse 分離ペイン"
                    + (f" [{account.proxy.display_label}]" if account.proxy else " [Direct]")
                )
                self.resize(1100, 720)

            self.setStyleSheet(
                "QWidget { background: #121216; color: #f4f4f5; font-family: 'Segoe UI', 'Meiryo', sans-serif; }"
            )

            # 独立 QWebEngineProfile (Chromiumネイティブの Cookie / LocalStorage / IndexedDB / Cache / UA を完全永続分離)
            storage_dir = os.path.abspath(os.path.join(account.qt_profile_dir, "storage"))
            cache_dir = os.path.abspath(os.path.join(account.qt_profile_dir, "cache"))

            # 旧 cookies_backup.json は host-only/__Host- Cookie を破損・重複させてログアウトや
            # 「ウォーミングアップ中」フリーズの原因になるため、存在時は Profile 初期化前に1回だけ完全修復して廃止する
            self._legacy_cookie_backup_migrated = False
            legacy_backup = os.path.abspath(os.path.join(account.qt_profile_dir, "cookies_backup.json"))
            if os.path.exists(legacy_backup):
                import shutil
                for p_del in (
                    legacy_backup,
                    legacy_backup + ".tmp",
                    os.path.join(storage_dir, "Cookies"),
                    os.path.join(storage_dir, "Cookies-journal"),
                ):
                    if os.path.exists(p_del):
                        try:
                            os.remove(p_del)
                        except Exception:
                            pass
                for d_del in (
                    os.path.join(storage_dir, "Service Worker"),
                    cache_dir,
                ):
                    if os.path.isdir(d_del):
                        try:
                            shutil.rmtree(d_del, ignore_errors=True)
                        except Exception:
                            pass
                self._legacy_cookie_backup_migrated = True

            os.makedirs(storage_dir, exist_ok=True)
            os.makedirs(cache_dir, exist_ok=True)
            safe_storage_name = f"muse_{re.sub(r'[^a-zA-Z0-9_-]', '_', account.account_id)}"

            self.profile = QWebEngineProfile(safe_storage_name, self)
            self.profile.setPersistentStoragePath(storage_dir)
            self.profile.setCachePath(cache_dir)
            self.profile.setPersistentCookiesPolicy(QWebEngineProfile.ForcePersistentCookies)
            self.profile.setHttpCacheType(QWebEngineProfile.DiskHttpCache)
            self.profile.setHttpUserAgent(account.user_agent)
            self.profile.setHttpAcceptLanguage(account.accept_language)

            if account.session_id:
                self._inject_session_cookies(account.session_id)

            # 左ページ: Threads 直操作 & ゼロトークン自動削除用 (同一プロファイル・同一プロキシで偽装一致)
            self.threads_page = MuseWebPage(self.profile, account.account_id, self, self.acc_cfg)
            self.threads_page.muse_event_received.connect(self._on_threads_event)
            self._configure_page_settings(self.threads_page)
            self._install_stealth_only(self.threads_page)
            self.threads_view = QWebEngineView(self)
            self.threads_view.setPage(self.threads_page)

            # 右ページ: Muse 自動承認監視用 (ステルス + 自動承認JS注入)
            self.muse_page = MuseWebPage(self.profile, account.account_id, self, self.acc_cfg)
            self.muse_page.muse_event_received.connect(self._on_muse_event)
            self._configure_page_settings(self.muse_page)
            self._install_muse_scripts(self.muse_page)
            self.muse_view = QWebEngineView(self)
            self.muse_view.setPage(self.muse_page)

            # 方法B タイマー
            self.dispatch_tick_timer = QTimer(self)
            self.dispatch_tick_timer.setInterval(1000)
            self.dispatch_tick_timer.timeout.connect(self._on_dispatch_tick)

            self.approval_timeout_timer = QTimer(self)
            self.approval_timeout_timer.setSingleShot(True)
            self.approval_timeout_timer.timeout.connect(self._on_approval_timeout)

            # 左ペイン Threads 直接自動削除タイマー (Museトークン消費 0)
            del_cfg = self.acc_cfg.get("auto_delete") or {}
            del_interval_ms = max(10, int(del_cfg.get("check_interval_sec") or 25)) * 1000
            self.auto_delete_timer = QTimer(self)
            self.auto_delete_timer.setInterval(del_interval_ms)
            self.auto_delete_timer.timeout.connect(self._on_auto_delete_tick)
            self.auto_delete_timer.start()

            self.auto_delete_timeout_timer = QTimer(self)
            self.auto_delete_timeout_timer.setSingleShot(True)
            self.auto_delete_timeout_timer.timeout.connect(self._on_auto_delete_timeout)

            self._build_ui()
            self._apply_view_mode(self.view_mode)
            self._refresh_queue_counts()
            self._update_dispatch_label()

            if self.dispatch_enabled:
                self.set_dispatch_enabled(True, silent=True)

            if self._legacy_cookie_backup_migrated:
                self._write_log(
                    "SESSION",
                    "旧Cookieバックアップ由来の重複セッションを自動修復しました（初回のみMuseへ再ログインしてください。以降はChromiumネイティブ保存でログインが維持されます）",
                )
            elif self.profile.isOffTheRecord():
                self._write_log("WARN", "プロファイルが一時モード(OffTheRecord)になっています。qt_profiles フォルダ権限を確認してください。")

            if self._is_apiai_mode():
                # APIAIモード起動時は Muse / Threads ブラウザを読み込まない超省メモリ設計
                self._apply_apiai_ui_state()
                self._write_log(
                    "APIAI",
                    "⚡ APIAI（Threads公式API × AI生成）モードで起動しました（承認不要・Museトークン0・ブラウザ未読込の省メモリ構成）",
                )
            else:
                if self.view_mode in {"split", "threads"}:
                    self._threads_loaded = True
                    self.threads_view.load(QUrl(account.threads_url))
                self._muse_loaded = True
                self.muse_view.load(QUrl(account.muse_url))
                self._apply_apiai_ui_state()

        def reset_muse_session(self) -> None:
            """Museが「ウォーミングアップ中」のまま止まった時用のワンクリック修復（Cookie/キャッシュ/SW削除→再読込）"""
            self._write_log("SESSION", "🧹 セッション修復を実行中（Cookie・キャッシュ・ServiceWorkerを初期化してMuseを再読込します）...")
            try:
                cleanup_js = """
                (() => {
                  try { localStorage.clear(); } catch (e) {}
                  try { sessionStorage.clear(); } catch (e) {}
                  try {
                    if (navigator.serviceWorker && navigator.serviceWorker.getRegistrations) {
                      navigator.serviceWorker.getRegistrations().then(regs => regs.forEach(r => r.unregister()));
                    }
                  } catch (e) {}
                  try {
                    if (window.caches && caches.keys) {
                      caches.keys().then(ks => ks.forEach(k => caches.delete(k)));
                    }
                  } catch (e) {}
                })();
                """
                self.muse_page.runJavaScript(cleanup_js)
            except Exception:
                pass
            try:
                self.profile.cookieStore().deleteAllCookies()
                self.profile.clearHttpCache()
            except Exception:
                pass
            if self.account.session_id:
                try:
                    self._inject_session_cookies(self.account.session_id)
                except Exception:
                    pass
            QTimer.singleShot(500, lambda: self.muse_view.load(QUrl(self.account.muse_url)))

        def _graceful_shutdown(self) -> None:
            """ChromiumのCookie/LocalStorageを確実にディスクへ書き出してから終了する"""
            if self._shutting_down:
                return
            self._shutting_down = True
            watchdog = threading.Timer(2.8, lambda: _force_exit_worker(0))
            watchdog.daemon = True
            watchdog.start()
            try:
                self.dispatch_tick_timer.stop()
                self.approval_timeout_timer.stop()
                self.auto_delete_timer.stop()
                self.auto_delete_timeout_timer.stop()
            except Exception:
                pass
            try:
                self.muse_page.close_popups()
                self.threads_page.close_popups()
                for ip_pop in list(getattr(self, "_ip_popups", [])):
                    try:
                        ip_pop.close()
                    except Exception:
                        pass
            except Exception:
                pass
            try:
                self.threads_view.close()
                self.muse_view.close()
                self.threads_view.deleteLater()
                self.muse_view.deleteLater()
                self.threads_page.deleteLater()
                self.muse_page.deleteLater()
            except Exception:
                pass

            def _destroy_profile():
                try:
                    self.profile.deleteLater()
                except Exception:
                    pass
                QTimer.singleShot(550, QApplication.quit)
                QTimer.singleShot(2000, lambda: _force_exit_worker(0))

            QTimer.singleShot(200, _destroy_profile)

        def closeEvent(self, event) -> None:
            if not self._shutting_down:
                self._graceful_shutdown()
            event.accept()
            super().closeEvent(event)

        def _configure_page_settings(self, page: QWebEnginePage) -> None:
            st = page.settings()
            st.setAttribute(QWebEngineSettings.LocalStorageEnabled, True)
            st.setAttribute(QWebEngineSettings.JavascriptEnabled, True)
            st.setAttribute(QWebEngineSettings.AutoLoadImages, True)
            if hasattr(QWebEngineSettings, "JavascriptCanOpenWindows"):
                st.setAttribute(QWebEngineSettings.JavascriptCanOpenWindows, True)
            if hasattr(QWebEngineSettings, "WebGLEnabled"):
                st.setAttribute(QWebEngineSettings.WebGLEnabled, True)
            if hasattr(QWebEngineSettings, "AllowWindowActivationFromJavaScript"):
                st.setAttribute(QWebEngineSettings.AllowWindowActivationFromJavaScript, True)

        def _inject_session_cookies(self, session_id: str) -> None:
            store = self.profile.cookieStore()
            domains = (self.acc_cfg.get("urls") or {}).get("cookie_domains") or [
                ".threads.net",
                ".threads.com",
                ".instagram.com",
            ]
            for domain in domains:
                clean_d = str(domain).strip()
                if not clean_d:
                    continue
                cookie = QNetworkCookie(b"sessionid", session_id.encode("utf-8"))
                cookie.setDomain(clean_d)
                cookie.setPath("/")
                cookie.setSecure(True)
                cookie.setHttpOnly(True)
                cookie.setExpirationDate(QDateTime.currentDateTime().addDays(90))
                host_for_url = clean_d.lstrip(".")
                store.setCookie(cookie, QUrl(f"https://www.{host_for_url}/"))

        def _install_stealth_only(self, page: QWebEnginePage) -> None:
            page.scripts().clear()
            sc = QWebEngineScript()
            sc.setName("muse_stealth")
            sc.setInjectionPoint(QWebEngineScript.DocumentCreation)
            sc.setWorldId(QWebEngineScript.MainWorld)
            sc.setRunsOnSubFrames(True)
            sc.setSourceCode(build_stealth_js(self.acc_cfg.get("stealth") or {}))
            page.scripts().insert(sc)

            sc_cp = QWebEngineScript()
            sc_cp.setName("muse_checkpoint_watch")
            sc_cp.setInjectionPoint(QWebEngineScript.DocumentReady)
            sc_cp.setWorldId(QWebEngineScript.MainWorld)
            sc_cp.setRunsOnSubFrames(True)
            sc_cp.setSourceCode(build_checkpoint_watch_js(self.account.account_id, self.acc_cfg.get("safety") or {}))
            page.scripts().insert(sc_cp)

        def _install_muse_scripts(self, page: QWebEnginePage) -> None:
            self._install_stealth_only(page)
            approve_cfg = dict(self.acc_cfg.get("auto_approve") or {})
            approve_cfg["enabled"] = self.auto_approve_enabled

            sc = QWebEngineScript()
            sc.setName("muse_auto_approve")
            sc.setInjectionPoint(QWebEngineScript.DocumentReady)
            sc.setWorldId(QWebEngineScript.MainWorld)
            sc.setRunsOnSubFrames(True)
            sc.setSourceCode(build_muse_auto_approve_js(self.account.account_id, approve_cfg))
            page.scripts().insert(sc)

        def _build_ui(self) -> None:
            root_layout = QVBoxLayout(self)
            root_layout.setContentsMargins(4, 4, 4, 4)
            root_layout.setSpacing(4)

            # ペイン上部コントロールバー 1段目: アカウント / プロキシ / 表示切替 / 自動承認
            header_frame = QFrame()
            header_frame.setStyleSheet(
                "QFrame { background: #18181b; border: 1px solid #27272a; border-radius: 6px; }"
            )
            header = QHBoxLayout(header_frame)
            header.setContentsMargins(8, 4, 8, 4)
            header.setSpacing(6)

            proxy_badge = (
                f"🔒 {self.account.proxy.display_label} (Local:{args.proxy_port})"
                if self.account.proxy
                else "🌐 Direct (プロキシなし)"
            )
            self.lbl_acc = QLabel(f"@{self.account.account_id}")
            self.lbl_acc.setStyleSheet("font-weight: bold; color: #ffffff; font-size: 12px;")

            self.lbl_proxy = QLabel(proxy_badge)
            self.lbl_proxy.setStyleSheet(
                "color: #38bdf8; background: #0c4a6e; padding: 2px 6px; border-radius: 4px; font-size: 10px;"
                if self.account.proxy
                else "color: #a1a1aa; background: #27272a; padding: 2px 6px; border-radius: 4px; font-size: 10px;"
            )

            self.lbl_status = QLabel("監視中 (承認: 0)")
            self.lbl_status.setStyleSheet("color: #34d399; font-size: 11px; font-weight: bold;")

            self.btn_mode_split = self._mk_btn("2分割", "#3f3f46", lambda: self._apply_view_mode("split"))
            self.btn_mode_threads = self._mk_btn("左:Threads", "#3f3f46", lambda: self._apply_view_mode("threads"))
            self.btn_mode_muse = self._mk_btn("右:Muse", "#3f3f46", lambda: self._apply_view_mode("muse"))

            self.btn_toggle = QPushButton("自動承認: ON" if self.auto_approve_enabled else "自動承認: OFF")
            self.btn_toggle.setCheckable(True)
            self.btn_toggle.setChecked(self.auto_approve_enabled)
            self.btn_toggle.clicked.connect(lambda: self.set_auto_approve(self.btn_toggle.isChecked()))
            self.btn_toggle.setStyleSheet(
                "QPushButton { background: #059669; color: #fff; border-radius: 4px; padding: 3px 8px; font-size: 11px; font-weight: bold; }"
                "QPushButton:!checked { background: #52525b; }"
            )

            btn_check_ip = self._mk_btn("🌐 IP確認", "#0369a1", self.open_ip_check_popup)
            self.btn_back_apiai = self._mk_btn("⚡ APIAI画面", "#0f766e", self._show_apiai_panel)
            self.btn_back_apiai.setVisible(False)
            btn_reset_session = self._mk_btn("🧹 セッション修復", "#b45309", self.reset_muse_session)
            btn_reload = self._mk_btn("↻", "#27272a", self.reload_views)

            header.addWidget(self.lbl_acc)
            header.addWidget(self.lbl_proxy)
            header.addStretch(1)
            header.addWidget(self.lbl_status)
            header.addWidget(self.btn_mode_split)
            header.addWidget(self.btn_mode_threads)
            header.addWidget(self.btn_mode_muse)
            header.addWidget(self.btn_toggle)
            header.addWidget(self.btn_back_apiai)
            header.addWidget(btn_check_ip)
            header.addWidget(btn_reset_session)
            header.addWidget(btn_reload)
            root_layout.addWidget(header_frame)

            # ペイン上部コントロールバー 2段目: 方法B (Excel -> Muse 省トークン自動送信)
            dispatch_frame = QFrame()
            dispatch_frame.setStyleSheet(
                "QFrame { background: #14141c; border: 1px solid #312e81; border-radius: 6px; }"
            )
            d_bar = QHBoxLayout(dispatch_frame)
            d_bar.setContentsMargins(8, 3, 8, 3)
            d_bar.setSpacing(6)

            self.lbl_queue = QLabel("📄 Excel確認中...")
            self.lbl_queue.setStyleSheet("color: #c4b5fd; font-size: 10px; font-weight: bold; border: none;")

            self.btn_dispatch = QPushButton(
                "▶ Excel自動送信: ON" if self.dispatch_enabled else "▶ Excel自動送信: OFF"
            )
            self.btn_dispatch.setCheckable(True)
            self.btn_dispatch.setChecked(self.dispatch_enabled)
            self.btn_dispatch.clicked.connect(lambda: self.set_dispatch_enabled(self.btn_dispatch.isChecked()))
            self.btn_dispatch.setStyleSheet(
                "QPushButton { background: #7c3aed; color: #fff; border-radius: 4px; padding: 3px 8px; font-size: 10px; font-weight: bold; }"
                "QPushButton:!checked { background: #3f3f46; color: #e4e4e7; }"
            )

            self.btn_dispatch_once = self._mk_btn(
                "⚡ 1件テスト送信",
                "#0284c7",
                lambda: self.trigger_dispatch_cycle(manual=True),
            )

            d_bar.addWidget(self.lbl_queue, stretch=1)
            d_bar.addWidget(self.btn_dispatch)
            d_bar.addWidget(self.btn_dispatch_once)
            root_layout.addWidget(dispatch_frame)

            # 人間確認・電話番号認証・アカウント停止アラートバナー（検知時のみ表示）
            self.alert_banner = QFrame()
            self.alert_banner.setVisible(False)
            self.alert_banner.setStyleSheet(
                "QFrame { background: #450a0a; border: 1px solid #ef4444; border-radius: 6px; }"
            )
            a_bar = QHBoxLayout(self.alert_banner)
            a_bar.setContentsMargins(8, 5, 8, 5)
            a_bar.setSpacing(6)
            self.lbl_alert = QLabel("")
            self.lbl_alert.setWordWrap(True)
            self.lbl_alert.setStyleSheet("color: #fecaca; font-size: 11px; font-weight: bold; border: none;")
            btn_clear_alert = self._mk_btn("✅ 認証完了・停止解除", "#15803d", self._clear_checkpoint_halt)
            a_bar.addWidget(self.lbl_alert, stretch=1)
            a_bar.addWidget(btn_clear_alert)
            root_layout.addWidget(self.alert_banner)

            # 待機中スリープモード（省メモリ・省CPU）オーバーレイ
            self.sleep_overlay = QFrame()
            self.sleep_overlay.setVisible(False)
            self.sleep_overlay.setStyleSheet(
                "QFrame { background: #0f172a; border: 1px solid #334155; border-radius: 8px; }"
            )
            sl_ly = QVBoxLayout(self.sleep_overlay)
            sl_ly.setAlignment(Qt.AlignCenter)
            sl_ly.setSpacing(10)
            lbl_sl_title = QLabel(f"💤 @{self.account.account_id} は待機スリープ中（省メモリ・省CPUモード）")
            lbl_sl_title.setAlignment(Qt.AlignCenter)
            lbl_sl_title.setStyleSheet("color: #38bdf8; font-size: 14px; font-weight: bold; border: none;")
            self.lbl_sleep_info = QLabel("次回送信の少し前に自動でMuseを再読込して復帰します（Cookie・ログインは保持されます）")
            self.lbl_sleep_info.setAlignment(Qt.AlignCenter)
            self.lbl_sleep_info.setWordWrap(True)
            self.lbl_sleep_info.setStyleSheet("color: #cbd5e1; font-size: 11px; border: none;")
            btn_wake_now = self._mk_btn(
                "⚡ 今すぐ起こしてMuseを表示",
                "#0284c7",
                lambda: self._wake_from_idle_sleep("手動復帰", reload_muse=True, suppress_sleep_sec=120),
            )
            btn_wake_now.setMinimumHeight(32)
            sl_ly.addWidget(lbl_sl_title)
            sl_ly.addWidget(self.lbl_sleep_info)
            sl_ly.addWidget(btn_wake_now, alignment=Qt.AlignCenter)
            root_layout.addWidget(self.sleep_overlay, stretch=1)

            # APIAI（Threads公式API × AI生成）専用軽量パネル（ブラウザ未読込・省メモリ・承認不要）
            self.apiai_panel = QFrame()
            self.apiai_panel.setVisible(False)
            self.apiai_panel.setStyleSheet(
                "QFrame { background: #042f2e; border: 1px solid #0d9488; border-radius: 8px; }"
            )
            ap_ly = QVBoxLayout(self.apiai_panel)
            ap_ly.setAlignment(Qt.AlignCenter)
            ap_ly.setContentsMargins(16, 16, 16, 16)
            ap_ly.setSpacing(10)

            lbl_ap_title = QLabel(f"⚡ @{self.account.account_id} - APIAI モード（Threads公式API × AI自動投稿）")
            lbl_ap_title.setAlignment(Qt.AlignCenter)
            lbl_ap_title.setStyleSheet("color: #5eead4; font-size: 14px; font-weight: bold; border: none;")

            lbl_ap_sub = QLabel(
                "毎投稿の承認クリック不要 ・ Museトークン消費 0 ・ VPSでも電話番号認証なし ・ ブラウザ未読込で超省メモリ"
            )
            lbl_ap_sub.setAlignment(Qt.AlignCenter)
            lbl_ap_sub.setWordWrap(True)
            lbl_ap_sub.setStyleSheet("color: #99f6e4; font-size: 11px; border: none;")

            self.lbl_apiai_info = QLabel("")
            self.lbl_apiai_info.setAlignment(Qt.AlignCenter)
            self.lbl_apiai_info.setWordWrap(True)
            self.lbl_apiai_info.setStyleSheet(
                "color: #f0fdfa; background: #0f172a; border: 1px solid #115e59; "
                "border-radius: 6px; padding: 10px 14px; font-size: 11px;"
            )

            ap_btn_row = QHBoxLayout()
            ap_btn_row.setSpacing(8)
            btn_api_test = self._mk_btn("🔌 API接続テスト (/me)", "#0f766e", self._run_apiai_connection_test)
            btn_api_refresh = self._mk_btn("🔄 60日トークン更新", "#0369a1", self._run_apiai_manual_refresh)
            btn_api_browser = self._mk_btn("🌐 Museブラウザ表示へ切替", "#4f46e5", self._switch_to_browser_from_apiai)
            for b in (btn_api_test, btn_api_refresh, btn_api_browser):
                b.setMinimumHeight(30)
                ap_btn_row.addWidget(b)

            ap_ly.addWidget(lbl_ap_title)
            ap_ly.addWidget(lbl_ap_sub)
            ap_ly.addWidget(self.lbl_apiai_info)
            ap_ly.addLayout(ap_btn_row)
            root_layout.addWidget(self.apiai_panel, stretch=1)

            # 左右2分割エリア (左: Threads直操作 / 右: Muse自動承認)
            self.splitter = QSplitter(Qt.Horizontal)
            self.splitter.setChildrenCollapsible(False)
            self.splitter.setHandleWidth(5)

            self.left_box = self._wrap_browser_box(
                "左: Threads",
                self.account.threads_url,
                self.threads_view,
                "#0284c7",
            )
            self.right_box = self._wrap_browser_box(
                "右: Muse",
                self.account.muse_url,
                self.muse_view,
                "#7c3aed",
            )

            self.splitter.addWidget(self.left_box)
            self.splitter.addWidget(self.right_box)
            self.splitter.setStretchFactor(0, 1)
            self.splitter.setStretchFactor(1, 1)
            self.splitter.setSizes([1000, 1000])
            root_layout.addWidget(self.splitter, stretch=1)

        def _wrap_browser_box(self, title: str, init_url: str, view: QWebEngineView, accent: str) -> QWidget:
            box = QFrame()
            box.setMinimumWidth(140)
            box.setStyleSheet(f"QFrame {{ border: 1px solid {accent}; border-radius: 6px; background: #09090b; }}")
            ly = QVBoxLayout(box)
            ly.setContentsMargins(3, 3, 3, 3)
            ly.setSpacing(3)

            sub_bar = QHBoxLayout()
            sub_bar.setSpacing(4)
            lbl = QLabel(title)
            lbl.setStyleSheet("color: #e4e4e7; font-size: 10px; font-weight: bold; border: none;")
            url_edit = QLineEdit(init_url)
            url_edit.setMinimumWidth(60)
            url_edit.setStyleSheet(
                "background: #18181b; color: #d4d4d8; border: 1px solid #3f3f46; border-radius: 3px; padding: 1px 5px; font-size: 10px;"
            )
            url_edit.returnPressed.connect(lambda: view.load(QUrl(url_edit.text().strip())))
            view.urlChanged.connect(lambda qurl: url_edit.setText(qurl.toString()))

            btn_go = self._mk_btn("移動", "#27272a", lambda: view.load(QUrl(url_edit.text().strip())))
            sub_bar.addWidget(lbl)
            sub_bar.addWidget(url_edit, stretch=1)
            sub_bar.addWidget(btn_go)

            ly.addLayout(sub_bar)
            ly.addWidget(view, stretch=1)
            return box

        @staticmethod
        def _mk_btn(label: str, bg: str, slot) -> QPushButton:
            b = QPushButton(label)
            b.clicked.connect(slot)
            b.setStyleSheet(
                f"QPushButton {{ background: {bg}; color: #f4f4f5; border-radius: 4px; padding: 3px 7px; font-size: 10px; }}"
                "QPushButton:hover { background: #52525b; }"
            )
            return b

        def _apply_view_mode(self, mode: str) -> None:
            if self.is_sleeping:
                self._wake_from_idle_sleep("表示モード切替のため復帰", reload_muse=True, suppress_sleep_sec=120)
            self.view_mode = mode
            self.left_box.setVisible(mode in {"split", "threads"})
            self.right_box.setVisible(mode in {"split", "muse"})
            if mode in {"split", "threads"} and not self._threads_loaded:
                self._threads_loaded = True
                self.threads_view.load(QUrl(self.account.threads_url))
            if mode == "split":
                self.splitter.setSizes([1000, 1000])
            active_css = "QPushButton { background: #4f46e5; color: #ffffff; border-radius: 4px; padding: 3px 7px; font-size: 10px; font-weight: bold; }"
            idle_css = "QPushButton { background: #3f3f46; color: #f4f4f5; border-radius: 4px; padding: 3px 7px; font-size: 10px; } QPushButton:hover { background: #52525b; }"
            self.btn_mode_split.setStyleSheet(active_css if mode == "split" else idle_css)
            self.btn_mode_threads.setStyleSheet(active_css if mode == "threads" else idle_css)
            self.btn_mode_muse.setStyleSheet(active_css if mode == "muse" else idle_css)

        def open_ip_check_popup(self) -> None:
            """このペインのQtWebEngineが実際に使用している出口IP/国を別小窓で確認する"""
            try:
                pop = QWebEngineView()
                pop_page = QWebEnginePage(self.profile, pop)
                pop.setPage(pop_page)
                px_txt = self.account.proxy.display_label if self.account.proxy else "Direct (プロキシなし)"
                pop.setWindowTitle(f"@{self.account.account_id} 出口IP確認 [{px_txt}]")
                pop.resize(500, 320)
                pop.setAttribute(Qt.WA_DeleteOnClose, True)
                self._ip_popups = getattr(self, "_ip_popups", [])
                self._ip_popups.append(pop)
                pop.destroyed.connect(lambda *_a, p=pop: self._ip_popups.remove(p) if p in self._ip_popups else None)
                pop.load(QUrl("https://ipinfo.io/json"))
                pop.show()
                pop.raise_()
                self._write_log("PROXY", f"🌐 出口IP確認ウィンドウを開きました ({px_txt})")
            except Exception as exc:
                self._write_log("WARN", f"出口IP確認ウィンドウの起動に失敗しました: {exc}")

        def reload_views(self) -> None:
            if self.is_sleeping:
                self._wake_from_idle_sleep("手動更新のため復帰", reload_muse=True, suppress_sleep_sec=120)
                return
            if self.left_box.isVisible():
                self.threads_view.reload()
            if self.right_box.isVisible():
                self.muse_view.reload()
            self._refresh_queue_counts()
            self._update_dispatch_label()

        # ---- 待機中スリープモード（省メモリ・省CPU） & 人間確認/停止セーフガード ----
        def _is_idle_sleep_enabled(self) -> bool:
            return bool((self.acc_cfg.get("resource") or {}).get("idle_sleep_enabled", True))

        def _is_apiai_mode(self) -> bool:
            return bool((self.apiai_cfg or {}).get("enabled", False))

        def _show_apiai_panel(self) -> None:
            self._force_show_browser = False
            self._apply_apiai_ui_state()

        def _switch_to_browser_from_apiai(self) -> None:
            self._force_show_browser = True
            if not self._muse_loaded:
                self._muse_loaded = True
                self.muse_view.load(QUrl(self.account.muse_url))
            if self.view_mode in {"split", "threads"} and not self._threads_loaded:
                self._threads_loaded = True
                self.threads_view.load(QUrl(self.account.threads_url))
            self._apply_apiai_ui_state()

        def _update_apiai_panel_text(self) -> None:
            if not hasattr(self, "lbl_apiai_info"):
                return
            cfg = self.apiai_cfg or {}
            tok = str(cfg.get("access_token") or "").strip()
            tok_st = f"設定済 ({tok[:8]}...{tok[-4:]})" if len(tok) > 14 else ("設定済" if tok else "⚠️ 未設定（APIAIシートへ入力してください）")
            uid = str(cfg.get("user_id") or "").strip() or "自動取得(/me)"
            src_map = {"ai_first": "AI優先", "fixed_first": "固定優先", "ai_only": "AIのみ"}
            src_lbl = src_map.get(str(cfg.get("post_source") or "ai_first"), "AI優先")
            eng = str(cfg.get("ai_engine") or "duckai,gemini")
            iv = str(cfg.get("interval_text") or "60〜180分")
            del_st = "ON (公式API削除)" if cfg.get("auto_delete_enabled") else "OFF"
            slot = str(cfg.get("time_slot") or "終日")
            rem = self._format_remaining(self.next_dispatch_remaining_sec) if self.dispatch_enabled and self.next_dispatch_remaining_sec > 0 else "停止中"
            self.lbl_apiai_info.setText(
                f"トークン: {tok_st} ｜ ユーザーID: {uid}\n"
                f"ソース: {src_lbl} ｜ AIエンジン: {eng} ｜ 間隔: {iv} ｜ 時間帯: {slot}\n"
                f"API自動削除: {del_st} ｜ API投稿数: {self._apiai_post_count}件 ｜ 次回: {rem}\n"
                f"最新状況: {self._apiai_last_summary}"
            )

        def _apply_apiai_ui_state(self) -> None:
            apiai_on = self._is_apiai_mode()
            show_panel = apiai_on and not self._force_show_browser and not self.is_sleeping
            if hasattr(self, "apiai_panel"):
                self.apiai_panel.setVisible(show_panel)
            if hasattr(self, "splitter"):
                self.splitter.setVisible((not show_panel) and (not self.is_sleeping))
            if hasattr(self, "btn_back_apiai"):
                self.btn_back_apiai.setVisible(apiai_on and self._force_show_browser)
            if apiai_on:
                self.lbl_status.setText(f"⚡ APIAI稼働 (投稿: {self._apiai_post_count})")
                self.lbl_status.setStyleSheet("color: #2dd4bf; font-size: 11px; font-weight: bold;")
                self._update_apiai_panel_text()
            else:
                if not self._muse_loaded and not self.is_sleeping:
                    self._muse_loaded = True
                    self.muse_view.load(QUrl(self.account.muse_url))
                if not self.checkpoint_halted:
                    self.lbl_status.setText(
                        f"{'監視中' if self.auto_approve_enabled else '一時停止'} (承認: {self.approved_count})"
                    )
                    self.lbl_status.setStyleSheet(
                        "color: #34d399; font-size: 11px; font-weight: bold;"
                        if self.auto_approve_enabled
                        else "color: #a1a1aa; font-size: 11px;"
                    )

        def _run_apiai_connection_test(self) -> None:
            self._refresh_queue_counts()
            tok = str((self.apiai_cfg or {}).get("access_token") or "").strip()
            if not tok:
                self._apiai_last_summary = "⚠️ アクセストークンが未設定です。Excel『APIAI』シートまたは運用設定タブから入力してください。"
                self._update_apiai_panel_text()
                self._write_log("WARN", self._apiai_last_summary)
                return
            self._apiai_last_summary = "🔌 Threads公式API (/me) へ接続テスト中..."
            self._update_apiai_panel_text()

            def _bg():
                ok, data, err = ThreadsOfficialApiClient.get_me(tok)
                if ok and data.get("id"):
                    uid = str(data.get("id") or "")
                    uname = str(data.get("username") or "")
                    if not (self.apiai_cfg or {}).get("user_id"):
                        try:
                            save_apiai_settings_to_excel(self.base_dir, self.account.account_id, {"user_id": uid})
                        except Exception:
                            pass
                    self.official_api_test_done.emit("test", True, f"接続OK: @{uname} (ID: {uid})")
                else:
                    self.official_api_test_done.emit("test", False, err or "接続に失敗しました")

            threading.Thread(target=_bg, daemon=True).start()

        def _run_apiai_manual_refresh(self) -> None:
            self._refresh_queue_counts()
            tok = str((self.apiai_cfg or {}).get("access_token") or "").strip()
            if not tok:
                self._apiai_last_summary = "⚠️ アクセストークンが未設定です。"
                self._update_apiai_panel_text()
                return
            self._apiai_last_summary = "🔄 60日長期トークンの延長リフレッシュを実行中..."
            self._update_apiai_panel_text()

            def _bg():
                ok, data, err = ThreadsOfficialApiClient.refresh_long_lived_token(tok)
                if ok and data.get("access_token"):
                    new_tok = str(data["access_token"]).strip()
                    exp_days = int(int(data.get("expires_in") or 5184000) // 86400)
                    saved = False
                    try:
                        saved = save_apiai_settings_to_excel(self.base_dir, self.account.account_id, {"access_token": new_tok})
                    except Exception:
                        saved = False
                    self._record_apiai_token_refresh_ts()
                    note = "Excel『APIAI』シートへ自動保存済" if saved else "Excel保存スキップ(ファイルが開かれています)"
                    self.official_api_test_done.emit("refresh", True, f"60日トークン更新成功（残り約{exp_days}日 / {note}）")
                else:
                    self.official_api_test_done.emit("refresh", False, err or "トークン更新に失敗しました")

            threading.Thread(target=_bg, daemon=True).start()

        def _on_official_api_test_done(self, _action: str, ok: bool, msg: str) -> None:
            self._refresh_queue_counts()
            self._apiai_last_summary = ("✅ " if ok else "❌ ") + msg
            self._update_apiai_panel_text()
            self._write_log("APIAI" if ok else "WARN", self._apiai_last_summary)

        def _record_apiai_token_refresh_ts(self) -> None:
            try:
                with open(self._apiai_token_state_path, "w", encoding="utf-8") as f:
                    json.dump({"last_refresh_ts": time.time()}, f)
            except Exception:
                pass

        def _maybe_auto_refresh_apiai_token_bg(self, tok: str) -> str:
            """60日長期トークンの期限切れを防ぐため、指定日数(既定30日)経過時に自動リフレッシュしてExcelへ書き戻す"""
            cfg = self.apiai_cfg or {}
            if not cfg.get("auto_refresh_token", True) or not tok:
                return tok
            interval_days = max(7, min(55, int(cfg.get("refresh_interval_days") or 30)))
            last_ts = 0.0
            try:
                if os.path.exists(self._apiai_token_state_path):
                    with open(self._apiai_token_state_path, "r", encoding="utf-8") as f:
                        last_ts = float((json.load(f) or {}).get("last_refresh_ts") or 0.0)
            except Exception:
                last_ts = 0.0
            if last_ts <= 0.0:
                self._record_apiai_token_refresh_ts()
                return tok
            if (time.time() - last_ts) < interval_days * 86400:
                return tok
            ok, data, _err = ThreadsOfficialApiClient.refresh_long_lived_token(tok)
            if ok and data.get("access_token"):
                new_tok = str(data["access_token"]).strip()
                try:
                    save_apiai_settings_to_excel(self.base_dir, self.account.account_id, {"access_token": new_tok})
                except Exception:
                    pass
                self._record_apiai_token_refresh_ts()
                self._write_log("APIAI", "🔄 Threads長期アクセストークン(60日)を自動リフレッシュし、APIAIシートを更新しました")
                return new_tok
            return tok

        def _can_enter_idle_sleep(self) -> bool:
            if self._is_apiai_mode() and not self._force_show_browser:
                return False
            if self._shutting_down or self.is_sleeping or self.checkpoint_halted:
                return False
            if not self._is_idle_sleep_enabled() or not self.dispatch_enabled:
                return False
            if self.waiting_approval or self.generating_ai or self.api_publishing or self._active_delete_job is not None:
                return False
            now_ts = time.time()
            if now_ts < self._sleep_suppress_until:
                return False
            res_cfg = self.acc_cfg.get("resource") or {}
            grace = max(5, int(res_cfg.get("post_approval_grace_sec", 18) or 18))
            if now_ts - self._last_activity_ts < grace:
                return False
            min_wait = max(45, int(res_cfg.get("idle_sleep_min_wait_sec", 90) or 90))
            wake_before = max(15, int(res_cfg.get("idle_wake_before_sec", 30) or 30))
            if self.next_dispatch_remaining_sec <= max(min_wait, wake_before + 15):
                return False
            if self._is_auto_delete_enabled() and self._delete_queue:
                soonest_del = min(float(j.get("due_ts") or 0) for j in self._delete_queue)
                if soonest_del - now_ts <= wake_before + 20:
                    return False
            return True

        def _enter_idle_sleep(self, manual: bool = False) -> None:
            if self.is_sleeping or self._shutting_down:
                return
            self.is_sleeping = True
            self.splitter.setVisible(False)
            self.sleep_overlay.setVisible(True)
            try:
                self.muse_view.setUrl(QUrl("about:blank"))
                if self._threads_loaded:
                    self.threads_view.setUrl(QUrl("about:blank"))
                    self._threads_loaded = False
            except Exception:
                pass
            wake_before = max(15, int((self.acc_cfg.get("resource") or {}).get("idle_wake_before_sec", 30) or 30))
            self._update_sleep_overlay_text()
            self._update_dispatch_label()
            tag_note = "（手動）" if manual else ""
            self._write_log(
                "SLEEP",
                f"💤 待機スリープへ移行しました{tag_note}（ページ解放で省メモリ化・Cookie保持 / 次回送信の{wake_before}秒前に自動復帰）",
            )

        def _wake_from_idle_sleep(
            self,
            reason: str = "",
            reload_muse: bool = True,
            suppress_sleep_sec: int = 0,
        ) -> None:
            if suppress_sleep_sec > 0:
                self._sleep_suppress_until = max(self._sleep_suppress_until, time.time() + suppress_sleep_sec)
            if not self.is_sleeping:
                return
            self.is_sleeping = False
            self.sleep_overlay.setVisible(False)
            self.splitter.setVisible(True)
            if reload_muse:
                self.muse_view.load(QUrl(self.account.muse_url))
            if self.view_mode in {"split", "threads"} and not self._threads_loaded:
                self._threads_loaded = True
                self.threads_view.load(QUrl(self.account.threads_url))
            self._update_dispatch_label()
            note = f" ({reason})" if reason else ""
            self._write_log("SLEEP", f"⚡ 待機スリープから復帰しました{note}")

        def _update_sleep_overlay_text(self) -> None:
            if not self.is_sleeping:
                return
            wake_before = max(15, int((self.acc_cfg.get("resource") or {}).get("idle_wake_before_sec", 30) or 30))
            if self.dispatch_enabled and self.next_dispatch_remaining_sec > 0:
                rem_str = self._format_remaining(self.next_dispatch_remaining_sec)
                self.lbl_sleep_info.setText(
                    f"次回送信まで {rem_str} ｜ 送信 {wake_before}秒前に自動でMuseを再読込して復帰します\n"
                    "（ブラウザページを解放してRAM/CPUを削減中・ログインCookieはディスクに保持されています）"
                )
            else:
                self.lbl_sleep_info.setText(
                    "手動スリープ中（ブラウザページを解放してRAM/CPUを削減中・ログインCookieは保持されています）"
                )

        def _handle_checkpoint_or_suspension(self, kind: str, detail: str) -> None:
            safety_cfg = self.acc_cfg.get("safety") or {}
            is_suspended = kind == "account_suspended"
            should_pause = (
                bool(safety_cfg.get("pause_on_suspended", True))
                if is_suspended
                else bool(safety_cfg.get("pause_on_checkpoint", True))
            )
            if self.is_sleeping:
                self._wake_from_idle_sleep("認証/停止画面を検出したため表示", reload_muse=False, suppress_sleep_sec=3600)

            if not should_pause:
                self._write_log("WARN", f"⚠️ [{kind}] {detail}（自動停止設定がOFFのため継続）")
                return

            if self.checkpoint_halted and self.checkpoint_kind == kind and self.checkpoint_reason == detail:
                return

            self.checkpoint_halted = True
            self.checkpoint_kind = kind
            self.checkpoint_reason = detail

            # 進行中ジョブ・タイマーをすべて安全にキャンセル（他アカウント・AIウィンドウには影響させない）
            self.approval_timeout_timer.stop()
            self.auto_delete_timeout_timer.stop()
            self.waiting_approval = False
            self.active_post = None
            self.active_ai_record = None
            self.generating_ai = False
            self._pending_ai_req_id = None
            self._pending_ai_cfg = None
            self._active_delete_job = None
            self._pending_dispatch_token += 1

            self.set_dispatch_enabled(False, silent=True)
            self.set_auto_approve(False)

            if is_suspended:
                banner_txt = f"⛔ [自動停止] アカウント停止を検出しました: {detail}（他アカウントは継続稼働中）"
                st_txt = "⛔ アカウント停止"
            else:
                banner_txt = (
                    f"🚨 [自動停止] 人間確認/電話番号認証を検出しました: {detail}\n"
                    "連続リトライによる凍結悪化を防ぐためこのアカウントのみ停止しました。手動で認証完了後に右のボタンで解除してください。"
                )
                st_txt = "🚨 人間確認/認証停止"

            self.lbl_alert.setText(banner_txt)
            self.alert_banner.setVisible(True)
            self.lbl_status.setText(st_txt)
            self.lbl_status.setStyleSheet("color: #f87171; font-size: 11px; font-weight: bold;")
            self._update_dispatch_label()
            self._write_log("ALERT", banner_txt.replace("\n", " / "))

        def _clear_checkpoint_halt(self) -> None:
            self.checkpoint_halted = False
            self.checkpoint_kind = ""
            self.checkpoint_reason = ""
            self.consecutive_errors = 0
            self.alert_banner.setVisible(False)
            self.set_auto_approve(True)
            self._update_dispatch_label()
            self._write_log("INFO", "✅ 認証/停止アラートを解除し、自動承認をONに戻しました（自動送信は必要に応じてONにしてください）")

        def set_auto_approve(self, enabled: bool) -> None:
            self.auto_approve_enabled = bool(enabled)
            self.btn_toggle.setChecked(self.auto_approve_enabled)
            self.btn_toggle.setText("自動承認: ON" if self.auto_approve_enabled else "自動承認: OFF")
            self.lbl_status.setText(
                f"{'監視中' if self.auto_approve_enabled else '一時停止'} (承認: {self.approved_count})"
            )
            self.lbl_status.setStyleSheet(
                "color: #34d399; font-size: 11px; font-weight: bold;"
                if self.auto_approve_enabled
                else "color: #a1a1aa; font-size: 11px;"
            )
            js_bool = "true" if self.auto_approve_enabled else "false"
            self.muse_page.runJavaScript(
                f"if (window.__MUSE_SET_ENABLED__) window.__MUSE_SET_ENABLED__({js_bool});"
            )

        # ---- 方法B: Excel -> Muse 省トークン自動送信 ----
        @staticmethod
        def _format_remaining(sec: int) -> str:
            sec = max(0, int(sec))
            if sec < 60:
                return f"{sec}秒後"
            if sec < 3600:
                return f"{sec // 60}分{sec % 60:02d}秒後"
            return f"{sec // 3600}時間{(sec % 3600) // 60}分後"

        def _refresh_queue_counts(self) -> None:
            try:
                unposted, total, path = count_account_posts(self.base_dir, self.account.account_id)
                self.queue_unposted = unposted
                self.queue_total = total
                self.queue_xlsx_path = path
            except Exception:
                self.queue_unposted = 0
                self.queue_total = 0
                self.queue_xlsx_path = None
            try:
                self.ai_post_cfg = load_ai_post_config(self.base_dir, self.account.account_id)
                if self.ai_post_cfg and not self.queue_xlsx_path:
                    self.queue_xlsx_path = self.ai_post_cfg.xlsx_path
            except Exception:
                self.ai_post_cfg = None
            try:
                self.muse_sheet_cfg = load_muse_sheet_settings(self.base_dir, self.account.account_id)
                self.apiai_cfg = load_apiai_sheet_settings(self.base_dir, self.account.account_id)
                if self.apiai_cfg.get("xlsx_path") and not self.queue_xlsx_path:
                    self.queue_xlsx_path = str(self.apiai_cfg["xlsx_path"])
                self.excel_auto_delete_cfg = load_auto_delete_rules_from_excel(self.base_dir, self.account.account_id)
                self.excel_ai_ng_cfg = load_ai_ng_rows_from_excel(self.base_dir, self.account.account_id)
                self.excel_apiai_ng_cfg = load_apiai_ng_rows_from_excel(self.base_dir, self.account.account_id)
            except Exception:
                pass

        def _get_effective_dispatch_cfg(self) -> Dict[str, Any]:
            """muse_config.json の dispatch 設定に <アカウント>.xlsx の『Muse設定』シート上書きを反映"""
            cfg = dict(self.acc_cfg.get("dispatch") or {})
            ms = self.muse_sheet_cfg or {}
            if "auto_loop" in ms:
                cfg["auto_loop"] = bool(ms["auto_loop"])
            if "new_chat_enabled" in ms:
                if not ms["new_chat_enabled"]:
                    cfg["new_chat_every_n_posts"] = 0
                    cfg["new_chat_mode"] = "none"
                elif "new_chat_every_n" in ms:
                    cfg["new_chat_every_n_posts"] = max(1, int(ms["new_chat_every_n"]))
            elif "new_chat_every_n" in ms:
                cfg["new_chat_every_n_posts"] = max(0, int(ms["new_chat_every_n"]))
            if "use_ai_window" in ms:
                cfg["use_ai_window"] = bool(ms["use_ai_window"])
            if ms.get("prompt_template"):
                cfg["prompt_template"] = str(ms["prompt_template"])
            return cfg

        def _is_ai_ng_filter_enabled(self) -> bool:
            if self._is_apiai_mode():
                if (self.apiai_cfg or {}).get("ai_ng_filter_enabled") is False:
                    return False
                return True
            global_on = bool((self.acc_cfg.get("ai_ng_filter") or {}).get("enabled", True))
            if not global_on:
                return False
            ms_flag = (self.muse_sheet_cfg or {}).get("ai_ng_filter_enabled")
            if ms_flag is False:
                return False
            return True

        def _is_skip_retry_enabled(self) -> bool:
            global_on = bool((self.acc_cfg.get("skip_retry") or {}).get("enabled", True))
            if not global_on:
                return False
            ms_flag = (self.muse_sheet_cfg or {}).get("skip_retry_enabled")
            if ms_flag is False:
                return False
            return True

        def _is_auto_delete_enabled(self) -> bool:
            if self._is_apiai_mode():
                return bool((self.apiai_cfg or {}).get("auto_delete_enabled", False))
            global_on = bool((self.acc_cfg.get("auto_delete") or {}).get("enabled", False))
            if not global_on:
                return False
            if self.account.auto_delete_enabled is False:
                return False
            ms_flag = (self.muse_sheet_cfg or {}).get("auto_delete_enabled")
            if ms_flag is False:
                return False
            return True

        def _check_ai_ng_filter(self, text: str) -> Optional[str]:
            """
            Muse送信前にPC側でAI出力NG語句・文字数チェックを実行（Museトークン消費 0）。
            問題なければ None、NG一致時は理由文字列を返す。
            """
            if not self._is_ai_ng_filter_enabled():
                return None
            ng_cfg = self.acc_cfg.get("ai_ng_filter") or {}
            clean = str(text or "").strip()
            min_len = max(0, int(ng_cfg.get("min_length", 10) or 0))
            max_len = max(0, int(ng_cfg.get("max_length", 500) or 0))
            if min_len > 0 and len(clean) < min_len:
                return f"文字数不足 ({len(clean)}文字 < 最小{min_len}文字)"
            if max_len > 0 and len(clean) > max_len:
                return f"文字数超過 ({len(clean)}文字 > 最大{max_len}文字)"

            norm_txt = unicodedata.normalize("NFKC", clean).lower()
            use_excel_ng = bool(ng_cfg.get("use_excel_sheet_rules", True))
            phrases: List[str] = []
            active_ng_source = (
                self.excel_apiai_ng_cfg
                if (self._is_apiai_mode() and (self.excel_apiai_ng_cfg or {}).get("found_sheet"))
                else self.excel_ai_ng_cfg
            )
            if use_excel_ng and (active_ng_source or {}).get("found_sheet"):
                phrases = list((active_ng_source or {}).get("active_phrases") or [])
            else:
                entries = ng_cfg.get("ng_entries")
                if isinstance(entries, list) and entries:
                    for ent in entries:
                        if isinstance(ent, dict) and ent.get("enabled", True):
                            ph_txt = str(ent.get("phrase") or "").strip()
                            if ph_txt and ph_txt not in phrases:
                                phrases.append(ph_txt)
                else:
                    phrases = [str(p).strip() for p in (ng_cfg.get("ng_phrases") or []) if str(p).strip()]

            extra = (self.muse_sheet_cfg or {}).get("extra_ng_phrases") or []
            for p in extra:
                ps_raw = str(p or "").strip()
                if ps_raw and ps_raw not in phrases:
                    phrases.append(ps_raw)
            for ph in phrases:
                ps = unicodedata.normalize("NFKC", str(ph or "")).strip().lower()
                if ps and ps in norm_txt:
                    return f"NG語句一致: 「{ph}」"
            return None

        # ---- 左ペイン(Threads) ゼロトークン自動削除キュー管理 ----
        def _load_delete_queue(self) -> List[Dict[str, Any]]:
            if not os.path.exists(self._delete_queue_path):
                return []
            try:
                with open(self._delete_queue_path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, list):
                    return [x for x in data if isinstance(x, dict)]
            except Exception:
                pass
            return []

        def _save_delete_queue(self) -> None:
            try:
                tmp = self._delete_queue_path + ".tmp"
                with open(tmp, "w", encoding="utf-8") as f:
                    json.dump(self._delete_queue, f, ensure_ascii=False, indent=2)
                os.replace(tmp, self._delete_queue_path)
            except Exception:
                pass

        @staticmethod
        def _build_delete_snippets(post_text: str) -> List[str]:
            lines = [ln.strip() for ln in str(post_text or "").splitlines() if ln.strip()]
            snips: List[str] = []
            for ln in lines[:3]:
                s = re.sub(r"\s+", "", ln)
                if len(s) >= 6:
                    snips.append(s[:28])
            flat = re.sub(r"\s+", "", str(post_text or ""))
            if len(flat) >= 6:
                snips.append(flat[:28])
                if len(flat) > 36:
                    snips.append(flat[10:38])
            # 重複除外
            out: List[str] = []
            for s in snips:
                if s not in out:
                    out.append(s)
            return out[:4]

        def _maybe_enqueue_auto_delete(
            self,
            kind: str,
            post_text: str,
            xlsx_path: str = "",
            sheet_name: str = "",
            row_index: int = 0,
            row_delete_after: str = "",
            media_id: str = "",
            via_official_api: bool = False,
        ) -> None:
            if not self._is_auto_delete_enabled():
                return
            del_cfg = self.acc_cfg.get("auto_delete") or {}
            use_excel = bool(del_cfg.get("use_excel_sheet_rules", True))
            if use_excel and (self.excel_auto_delete_cfg or {}).get("found_sheet"):
                rule = dict((self.excel_auto_delete_cfg or {}).get(kind) or {})
            else:
                if kind == "ai":
                    rule = {
                        "enabled": bool(del_cfg.get("ai_enabled", False)),
                        "min_time": del_cfg.get("ai_min_minutes", 30),
                        "max_time": del_cfg.get("ai_max_minutes", 60),
                        "max_count_per_run": del_cfg.get("ai_max_count_per_run", 0),
                        "unit": "分",
                    }
                else:
                    rule = {
                        "enabled": bool(del_cfg.get("fixed_enabled", False)),
                        "min_time": del_cfg.get("fixed_min_minutes", 30),
                        "max_time": del_cfg.get("fixed_max_minutes", 60),
                        "max_count_per_run": del_cfg.get("fixed_max_count_per_run", 0),
                        "unit": "分",
                    }
            # APIAIシートでAPI自動削除がONの場合は、自動削除設定シートがOFFでも既定時間(min/max)を使って削除予約する
            if via_official_api and not rule.get("enabled"):
                rule["enabled"] = True
            should_del, delay_sec, max_cnt = parse_delete_delay_to_sec(row_delete_after, rule)
            if not should_del or delay_sec <= 0:
                return
            snips = self._build_delete_snippets(post_text)
            if not via_official_api and not snips:
                return
            job = {
                "id": f"del_{int(time.time() * 1000)}_{random.randint(100, 999)}",
                "kind": kind,
                "snippets": snips,
                "preview": str(post_text or "").replace("\n", " ")[:40],
                "xlsx_path": xlsx_path,
                "sheet_name": sheet_name,
                "row_index": int(row_index or 0),
                "due_ts": time.time() + delay_sec,
                "max_count_per_run": int(max_cnt or 0),
                "attempts": 0,
                "via_official_api": bool(via_official_api and media_id),
                "media_id": str(media_id or ""),
            }
            self._delete_queue.append(job)
            self._save_delete_queue()
            mode_txt = "Threads公式API直接削除・ブラウザ不要" if job["via_official_api"] else "左ペインThreads直削除・Museトークン消費0"
            self._write_log(
                "DELETE",
                f"🗑️ 自動削除を予約しました ({mode_txt}): {self._format_remaining(delay_sec)}に削除予定 「{job['preview']}...」",
            )

        def _on_auto_delete_tick(self) -> None:
            if self._shutting_down or self._active_delete_job is not None:
                return
            if not self._delete_queue:
                return
            now_ts = time.time()
            due_job = next((j for j in self._delete_queue if float(j.get("due_ts") or 0) <= now_ts), None)
            if not due_job:
                return
            if due_job.get("via_official_api") and due_job.get("media_id"):
                if not bool((self.apiai_cfg or {}).get("auto_delete_enabled", False)):
                    return
                self._start_official_api_delete(due_job)
                return
            if not self._is_auto_delete_enabled():
                return
            self._start_left_pane_delete(due_job)

        def _start_official_api_delete(self, job: Dict[str, Any]) -> None:
            tok = str((self.apiai_cfg or {}).get("access_token") or "").strip()
            mid = str(job.get("media_id") or "").strip()
            if not tok or not mid:
                self._delete_queue = [j for j in self._delete_queue if j.get("id") != job.get("id")]
                self._save_delete_queue()
                return
            self._active_delete_job = job
            job["attempts"] = int(job.get("attempts") or 0) + 1
            self._save_delete_queue()
            self._write_log(
                "DELETE",
                f"🗑️ Threads公式APIで投稿を直接削除します (ID:{mid} / {job['attempts']}回目): 「{job.get('preview', '')}...」",
            )
            jid = str(job.get("id") or "")

            def _bg_del() -> None:
                ok, err = ThreadsOfficialApiClient.delete_post(tok, mid)
                self.official_api_delete_done.emit(jid, ok, err)

            threading.Thread(target=_bg_del, daemon=True).start()

        def _on_official_api_delete_done(self, job_id: str, ok: bool, err_msg: str) -> None:
            job = self._active_delete_job
            if job is None or (job_id and str(job.get("id") or "") != job_id):
                return
            self._active_delete_job = None
            mid = str(job.get("media_id") or "")
            if ok:
                self._delete_queue = [j for j in self._delete_queue if j.get("id") != job.get("id")]
                self._save_delete_queue()
                self._write_log("DELETE", f"✅ Threads公式APIで削除完了 (ID:{mid}): 「{job.get('preview', '')}...」")
                if job.get("xlsx_path") and mid:
                    try:
                        mark_apiai_history_deleted(str(job["xlsx_path"]), mid)
                    except Exception:
                        pass
                if job.get("xlsx_path") and job.get("sheet_name") and int(job.get("row_index") or 0) > 0:
                    try:
                        mark_post_status(
                            str(job["xlsx_path"]),
                            str(job["sheet_name"]),
                            int(job["row_index"]),
                            status="投稿済(削除済)",
                        )
                    except Exception:
                        pass
            else:
                if int(job.get("attempts") or 0) >= 3:
                    self._delete_queue = [j for j in self._delete_queue if j.get("id") != job.get("id")]
                    self._write_log("WARN", f"🗑️ 公式API削除が3回失敗したため除外しました (ID:{mid}): {err_msg}")
                else:
                    job["due_ts"] = time.time() + 180
                    self._write_log("WARN", f"🗑️ 公式API削除に失敗（3分後に再試行 / ID:{mid}）: {err_msg}")
                self._save_delete_queue()
            self._update_dispatch_label()

        def _start_left_pane_delete(self, job: Dict[str, Any]) -> None:
            if self.checkpoint_halted:
                return
            if self.is_sleeping:
                self._wake_from_idle_sleep("左ペイン自動削除を実行するため一時復帰", reload_muse=False, suppress_sleep_sec=50)
            self._active_delete_job = job
            self._active_delete_token += 1
            my_token = self._active_delete_token
            job["attempts"] = int(job.get("attempts") or 0) + 1
            self._save_delete_queue()

            profile_url = f"https://www.threads.net/@{self.account.account_id}"
            self._threads_loaded = True
            self._write_log(
                "DELETE",
                f"🗑️ 左ペイン(Threads)で自動削除を実行します (トークン消費0 / {job['attempts']}回目): 「{job.get('preview', '')}...」",
            )
            self.auto_delete_timeout_timer.start(35000)
            self.threads_view.load(QUrl(profile_url))

            def _run_del_js() -> None:
                if self._shutting_down or self._active_delete_job is None or my_token != self._active_delete_token:
                    return
                js = build_threads_auto_delete_js(
                    self.account.account_id,
                    str(job.get("id") or ""),
                    list(job.get("snippets") or []),
                )
                self.threads_page.runJavaScript(js)

            QTimer.singleShot(5200, _run_del_js)

        def _on_auto_delete_timeout(self) -> None:
            job = self._active_delete_job
            if not job:
                return
            self._active_delete_job = None
            if int(job.get("attempts") or 0) >= 3:
                self._delete_queue = [j for j in self._delete_queue if j.get("id") != job.get("id")]
                self._write_log("WARN", f"🗑️ 自動削除が3回タイムアウトしたためキューから除外しました: 「{job.get('preview', '')}...」")
            else:
                job["due_ts"] = time.time() + 180
                self._write_log("WARN", f"🗑️ 自動削除がタイムアウトしました。3分後に再試行します: 「{job.get('preview', '')}...」")
            self._save_delete_queue()
            self._update_dispatch_label()

        def _on_threads_event(self, _aid: str, event_type: str, detail: str) -> None:
            if event_type in ("checkpoint_detected", "account_suspended"):
                self._handle_checkpoint_or_suspension(event_type, detail)
                return
            if not event_type.startswith("auto_delete_"):
                return
            payload: Dict[str, Any] = {}
            try:
                payload = json.loads(detail)
            except Exception:
                payload = {"message": detail}
            job_id = str(payload.get("job_id") or "")
            msg = str(payload.get("message") or detail)

            job = self._active_delete_job
            if job is None or (job_id and str(job.get("id") or "") != job_id):
                return

            self.auto_delete_timeout_timer.stop()
            self._active_delete_job = None

            if event_type == "auto_delete_done":
                self._delete_queue = [j for j in self._delete_queue if j.get("id") != job.get("id")]
                self._save_delete_queue()
                self._write_log("DELETE", f"✅ {msg} 「{job.get('preview', '')}...」")
                if job.get("xlsx_path") and job.get("sheet_name") and int(job.get("row_index") or 0) > 0:
                    try:
                        mark_post_status(
                            str(job["xlsx_path"]),
                            str(job["sheet_name"]),
                            int(job["row_index"]),
                            status="投稿済(削除済)",
                        )
                    except Exception:
                        pass
            elif event_type == "auto_delete_login_required":
                job["due_ts"] = time.time() + 300
                self._save_delete_queue()
                self._write_log("WARN", f"🗑️ {msg}（5分後に再確認します）")
            elif event_type == "auto_delete_not_found":
                if int(job.get("attempts") or 0) >= 2:
                    self._delete_queue = [j for j in self._delete_queue if j.get("id") != job.get("id")]
                    self._write_log("DELETE", f"ℹ️ {msg}（キューから完了扱いとして除外しました）")
                else:
                    job["due_ts"] = time.time() + 120
                    self._write_log("DELETE", f"ℹ️ {msg}（2分後に再確認します）")
                self._save_delete_queue()
            else:
                if int(job.get("attempts") or 0) >= 3:
                    self._delete_queue = [j for j in self._delete_queue if j.get("id") != job.get("id")]
                    self._write_log("WARN", f"🗑️ 自動削除に失敗しました（上限到達のため除外）: {msg}")
                else:
                    job["due_ts"] = time.time() + 240
                    self._write_log("WARN", f"🗑️ 自動削除失敗（4分後に再試行）: {msg}")
                self._save_delete_queue()
            self._update_dispatch_label()

        def _update_dispatch_label(self) -> None:
            ai_on = bool(self.ai_post_cfg and self.ai_post_cfg.enabled)
            if self._is_apiai_mode():
                tok_ok = bool((self.apiai_cfg or {}).get("access_token"))
                base = f"⚡ APIAI公式API ({'トークンOK' if tok_ok else '⚠️トークン未設定'} / 投稿:{self._apiai_post_count})"
            elif not self.queue_xlsx_path:
                base = f"📄 {self.account.account_id}.xlsx なし"
            elif ai_on and self.queue_total > 0:
                base = f"📄 固定残:{self.queue_unposted}/{self.queue_total} + 🤖AI有効({self.ai_post_cfg.engine})"
            elif ai_on:
                stock_tag = f"/ストック{self.ai_post_cfg.unposted_stock_count}件" if self.ai_post_cfg.unposted_stock_count > 0 else ""
                base = f"🤖 AIポスト有効 ({self.ai_post_cfg.engine}{stock_tag})"
            else:
                base = f"📄 Excel残: {self.queue_unposted}/{self.queue_total}件"

            del_badge = f" | 🗑️削除待ち:{len(self._delete_queue)}件" if self._delete_queue else ""

            if self.checkpoint_halted:
                state = "⛔ アカウント停止により停止中" if self.checkpoint_kind == "account_suspended" else "🚨 人間確認/電話番号認証のため停止中"
                color = "#f87171"
            elif self.api_publishing:
                state = "⚡ Threads公式APIへ直接投稿中..."
                color = "#2dd4bf"
            elif self.generating_ai:
                state = "🤖 AI専用ウィンドウで生成中..." if self._pending_ai_req_id else "🤖 AIポスト生成中..."
                color = "#38bdf8"
            elif self.waiting_approval and self.active_post is not None:
                state = f"⏳ 承認待ち ({self.active_post.sheet_name} 行{self.active_post.row_index})"
                color = "#fbbf24"
            elif self.waiting_approval and self.active_ai_record is not None:
                state = f"⏳ 承認待ち (AIポスト:{self.active_ai_record.get('engine_name', 'ai')})"
                color = "#fbbf24"
            elif self.is_sleeping and self.dispatch_enabled:
                state = f"💤 スリープ中 (次回: {self._format_remaining(self.next_dispatch_remaining_sec)})"
                color = "#38bdf8"
            elif self.is_sleeping:
                state = "💤 手動スリープ中"
                color = "#38bdf8"
            elif self.dispatch_enabled:
                state = f"次回: {self._format_remaining(self.next_dispatch_remaining_sec)}"
                color = "#a7f3d0"
            else:
                state = "自動送信停止中"
                color = "#c4b5fd"

            self.lbl_queue.setText(f"{base}{del_badge} | {state}")
            self.lbl_queue.setStyleSheet(f"color: {color}; font-size: 10px; font-weight: bold; border: none;")
            if self._is_apiai_mode():
                self._update_apiai_panel_text()

        def _compute_next_interval_sec(
            self,
            interval_min_sec: Optional[int],
            interval_max_sec: Optional[int],
        ) -> int:
            dispatch_cfg = self._get_effective_dispatch_cfg()
            use_excel = bool(dispatch_cfg.get("use_excel_interval", True))
            if use_excel and interval_min_sec and interval_max_sec:
                lo = max(10, int(interval_min_sec))
                hi = max(lo, int(interval_max_sec))
                return random.randint(lo, hi)
            ms = self.muse_sheet_cfg or {}
            if use_excel and ms.get("interval_min_sec") and ms.get("interval_max_sec"):
                lo = max(10, int(ms["interval_min_sec"]))
                hi = max(lo, int(ms["interval_max_sec"]))
                return random.randint(lo, hi)
            lo_min = max(1, int(dispatch_cfg.get("interval_min_minutes") or 60))
            hi_min = max(lo_min, int(dispatch_cfg.get("interval_max_minutes") or 180))
            return random.randint(lo_min * 60, hi_min * 60)

        def set_dispatch_enabled(self, enabled: bool, silent: bool = False) -> None:
            if enabled and self.checkpoint_halted:
                self.btn_dispatch.setChecked(False)
                self._write_log("WARN", "🚨 認証/停止アラートが出ているため自動送信をONにできません。先に『✅ 認証完了・停止解除』を押してください。")
                return
            self.dispatch_enabled = bool(enabled)
            self.btn_dispatch.setChecked(self.dispatch_enabled)
            self.btn_dispatch.setText(
                "▶ Excel自動送信: ON" if self.dispatch_enabled else "▶ Excel自動送信: OFF"
            )
            self._refresh_queue_counts()

            if self.dispatch_enabled:
                self._last_activity_ts = time.time()
                dispatch_cfg = self.acc_cfg.get("dispatch") or {}
                if not self.waiting_approval and not self.generating_ai and self.next_dispatch_remaining_sec <= 0:
                    init_lo = max(3, int(dispatch_cfg.get("initial_delay_min_sec") or 8))
                    init_hi = max(init_lo, int(dispatch_cfg.get("initial_delay_max_sec") or 30))
                    self.next_dispatch_remaining_sec = random.randint(init_lo, init_hi)
                if not self.dispatch_tick_timer.isActive():
                    self.dispatch_tick_timer.start()
                if not silent:
                    ai_note = f" / AIポスト有効({self.ai_post_cfg.engine})" if (self.ai_post_cfg and self.ai_post_cfg.enabled) else ""
                    self._write_log(
                        "DISPATCH",
                        f"Excel自動送信を ON にしました（固定残 {self.queue_unposted}/{self.queue_total}件{ai_note} / 初回送信まで {self._format_remaining(self.next_dispatch_remaining_sec)}）",
                    )
            else:
                self.dispatch_tick_timer.stop()
                self.next_dispatch_remaining_sec = 0
                self._pending_dispatch_token += 1
                if self.is_sleeping:
                    self._wake_from_idle_sleep("自動送信OFFのため復帰", reload_muse=True)
                if not silent:
                    self._write_log("DISPATCH", "Excel自動送信を OFF にしました")

            self._update_dispatch_label()

        def _on_dispatch_tick(self) -> None:
            if not self.dispatch_enabled or self.checkpoint_halted:
                self.dispatch_tick_timer.stop()
                return
            if self.waiting_approval or self.generating_ai or self.api_publishing:
                self._update_dispatch_label()
                return
            if self.next_dispatch_remaining_sec > 0:
                self.next_dispatch_remaining_sec -= 1
                if self.is_sleeping:
                    wake_before = max(
                        15,
                        int((self.acc_cfg.get("resource") or {}).get("idle_wake_before_sec", 30) or 30),
                    )
                    if self.next_dispatch_remaining_sec <= wake_before:
                        self._wake_from_idle_sleep(
                            f"次回送信の{self.next_dispatch_remaining_sec}秒前のため自動復帰",
                            reload_muse=True,
                        )
                    else:
                        self._update_sleep_overlay_text()
                elif self._can_enter_idle_sleep():
                    self._enter_idle_sleep()
                self._update_dispatch_label()
            if self.next_dispatch_remaining_sec <= 0:
                if self.is_sleeping:
                    self._wake_from_idle_sleep("送信時刻到達のため復帰", reload_muse=True, suppress_sleep_sec=60)
                    self.next_dispatch_remaining_sec = 6
                    self._update_dispatch_label()
                    return
                self.trigger_dispatch_cycle(manual=False)

        def _should_open_new_chat(self, dispatch_cfg: Dict[str, Any]) -> bool:
            n = int(dispatch_cfg.get("new_chat_every_n_posts", 1) or 0)
            mode = str(dispatch_cfg.get("new_chat_mode") or "url_reload").strip().lower()
            if n <= 0 or mode in {"none", "off", "false"}:
                return False
            if self.dispatched_since_new_chat >= n:
                return True
            if n == 1:
                cur_url = self.muse_view.url().toString().strip()
                base_url = str(dispatch_cfg.get("new_chat_url") or self.account.muse_url or "").strip().rstrip("/")
                if cur_url and base_url and cur_url.rstrip("/") != base_url and cur_url.startswith(base_url):
                    return True
            return False

        def _send_prompt_to_muse(
            self,
            prompt_text: str,
            meta_label: str,
            preview_text: str,
            dispatch_cfg: Dict[str, Any],
        ) -> None:
            self.waiting_approval = True
            self._pending_dispatch_token += 1
            my_token = self._pending_dispatch_token

            timeout_sec = max(20, int(dispatch_cfg.get("approval_timeout_sec") or 90))
            need_new_chat = self._should_open_new_chat(dispatch_cfg)
            wait_ms = max(800, int(dispatch_cfg.get("new_chat_wait_ms") or 3500)) if need_new_chat else 0

            self.approval_timeout_timer.start(timeout_sec * 1000 + wait_ms)
            self._update_dispatch_label()

            def _inject_now() -> None:
                if my_token != self._pending_dispatch_token or not self.waiting_approval:
                    return
                if self.active_post is None and self.active_ai_record is None:
                    return
                js_code = build_muse_dispatch_js(
                    self.account.account_id,
                    prompt_text,
                    dispatch_cfg,
                    post_meta_label=meta_label,
                )
                self.muse_page.runJavaScript(js_code)

            preview = preview_text.replace("\n", " ")[:36]
            self._write_log("DISPATCH", f"送信開始 ({meta_label}): 「{preview}...」")

            if need_new_chat:
                self.dispatched_since_new_chat = 0
                mode = str(dispatch_cfg.get("new_chat_mode") or "url_reload").strip().lower()
                if mode == "click_button":
                    self._write_log("DISPATCH", f"省トークン: 新規チャットボタンをクリック → {wait_ms}ms後に送信")
                    self.muse_page.runJavaScript(
                        build_muse_new_chat_click_js(self.account.account_id, dispatch_cfg)
                    )
                else:
                    target_url = str(
                        dispatch_cfg.get("new_chat_url")
                        or (self.acc_cfg.get("urls") or {}).get("muse_url")
                        or self.account.muse_url
                    )
                    self._write_log("DISPATCH", f"省トークン: 新規チャットへリロード ({target_url}) → {wait_ms}ms後に送信")
                    self.muse_view.load(QUrl(target_url))
                QTimer.singleShot(wait_ms, _inject_now)
            else:
                _inject_now()

        def _dispatch_to_ai_window(self, ai_cfg: Any, reason_note: str = "") -> None:
            if self._shutting_down or ai_cfg is None:
                self.generating_ai = False
                self._update_dispatch_label()
                return
            req_id = f"{self.account.account_id}_{int(datetime.now().timestamp() * 1000)}"
            self._pending_ai_req_id = req_id
            self._pending_ai_cfg = ai_cfg
            self.generating_ai = True
            self._update_dispatch_label()
            extra = f"（{reason_note}）" if reason_note else ""
            ts = getattr(ai_cfg, "theme_step", None)
            theme_note = ""
            if isinstance(ts, dict):
                t_pos = f"{int(ts.get('theme_idx', 0)) + 1}/{int(ts.get('total_themes', 1))}"
                s_tot = int(ts.get("total_items", 0))
                s_pos = f" 項目{int(ts.get('sub_idx', 0)) + 1}/{s_tot}" if s_tot > 0 else ""
                theme_note = f" [順番ループ {t_pos}{s_pos}: {ts.get('step_label', '')}]"
            self._write_log(
                "AI",
                f"🤖 AI専用ウィンドウ（別ウィンドウ）へ投稿文の生成を依頼しました{extra}{theme_note} (エンジン設定: {ai_cfg.engine})",
            )
            emit_ipc({
                "event": "ai_generate_request",
                "account_id": self.account.account_id,
                "request_id": req_id,
                "engine": ai_cfg.engine,
                "fallback_engines": getattr(ai_cfg, "fallback_engines", ""),
                "prompt": ai_cfg.full_prompt,
                "new_chat": True,
            })

        def _handle_dispatch_error(
            self,
            reason: str,
            failed_post: Optional[QueuedPost] = None,
            is_muse_sent: bool = False,
        ) -> None:
            """スキップ・再試行設定に従ってエラー処理を実行（再試行0回ならMuse追加トークン消費0）"""
            if not self._is_skip_retry_enabled():
                if self.dispatch_enabled:
                    self.next_dispatch_remaining_sec = random.randint(240, 360)
                    if not self.dispatch_tick_timer.isActive():
                        self.dispatch_tick_timer.start()
                self._update_dispatch_label()
                return

            sr_cfg = self.acc_cfg.get("skip_retry") or {}
            max_retries = max(0, int(sr_cfg.get("max_retries_per_post", 0) or 0))
            retry_wait = max(10, int(sr_cfg.get("retry_wait_sec", 45) or 45))
            skip_on_err = bool(sr_cfg.get("skip_on_error", True))
            mark_skip = bool(sr_cfg.get("mark_excel_skipped_on_fail", False))
            max_consec = max(1, int(sr_cfg.get("max_consecutive_errors", 3) or 3))
            cool_min = max(1, int(sr_cfg.get("cooldown_on_consecutive_errors_min", 30) or 30))
            pause_on_consec = bool(sr_cfg.get("pause_dispatch_on_consecutive_errors", False))

            self.consecutive_errors += 1

            # 1. 同一投稿の再試行判定（max_retries == 0 なら再送せずMuse追加トークン0）
            if is_muse_sent and failed_post is not None and max_retries > 0:
                p_key = f"{failed_post.sheet_name}:{failed_post.row_index}"
                cnt = int(self._post_retry_counts.get(p_key, 0))
                if cnt < max_retries:
                    self._post_retry_counts[p_key] = cnt + 1
                    self._write_log(
                        "RETRY",
                        f"🔁 スキップ・再試行: {retry_wait}秒後に同一投稿を再試行します ({cnt + 1}/{max_retries}回目 / {p_key})",
                    )
                    if self.dispatch_enabled:
                        self.next_dispatch_remaining_sec = retry_wait
                        if not self.dispatch_tick_timer.isActive():
                            self.dispatch_tick_timer.start()
                    self._update_dispatch_label()
                    return
                self._post_retry_counts.pop(p_key, None)

            # 2. スキップ処理（固定ポストでExcelマーキングON時）
            if failed_post is not None and skip_on_err and mark_skip:
                try:
                    mark_post_status(
                        failed_post.xlsx_path,
                        failed_post.sheet_name,
                        failed_post.row_index,
                        status="スキップ",
                        error_msg=reason[:120],
                    )
                    self._write_log(
                        "SKIP",
                        f"⏭️ エラー投稿をスキップしました: {failed_post.sheet_name} 行{failed_post.row_index} ({reason[:80]})",
                    )
                except Exception:
                    pass

            # 3. 連続エラー保護判定
            if self.consecutive_errors >= max_consec:
                if pause_on_consec:
                    self._write_log(
                        "WARN",
                        f"🛑 連続エラーが上限({self.consecutive_errors}/{max_consec}回)に達したため、このアカウントの自動送信を一時停止しました ({reason[:80]})",
                    )
                    self.set_dispatch_enabled(False, silent=True)
                    self._update_dispatch_label()
                    return
                cool_sec = cool_min * 60
                self._write_log(
                    "WARN",
                    f"⏸️ 連続エラーが上限({self.consecutive_errors}/{max_consec}回)に達したため、{cool_min}分間クールダウン待機します",
                )
                self.consecutive_errors = 0
                if self.dispatch_enabled:
                    self.next_dispatch_remaining_sec = cool_sec
                    if not self.dispatch_tick_timer.isActive():
                        self.dispatch_tick_timer.start()
                self._update_dispatch_label()
                return

            if self.dispatch_enabled:
                self.next_dispatch_remaining_sec = max(retry_wait, random.randint(120, 240))
                if not self.dispatch_tick_timer.isActive():
                    self.dispatch_tick_timer.start()
            self._update_dispatch_label()

        def _on_ai_post_ready(
            self,
            ai_cfg: Any,
            text_or_prompt: str,
            engine_used: str,
            is_direct_muse_prompt: bool,
        ) -> None:
            self.generating_ai = False
            self._pending_ai_req_id = None
            self._pending_ai_cfg = None
            if self._shutting_down:
                return
            if not text_or_prompt:
                self._ai_regen_attempts = 0
                self._write_log("WARN", "AIポストの生成に失敗したためMuse送信をスキップしました（Museトークン消費0）。")
                self._handle_dispatch_error("AIポスト生成失敗", is_muse_sent=False)
                return

            if not is_direct_muse_prompt:
                block_reason = None
                if is_refusal_or_invalid_post(text_or_prompt):
                    block_reason = "AIの拒否文または不適切な定型応答を検出"
                else:
                    block_reason = self._check_ai_ng_filter(text_or_prompt)

                if block_reason:
                    preview = text_or_prompt.replace("\n", " ")[:60]
                    ng_cfg = self.acc_cfg.get("ai_ng_filter") or {}
                    action_hit = str(ng_cfg.get("action_on_hit") or "retry_ai_then_skip").strip().lower()
                    max_regen = max(0, int(ng_cfg.get("max_ai_regenerate_retries", 2) or 0))
                    if action_hit == "retry_ai_then_skip" and self._ai_regen_attempts < max_regen and ai_cfg is not None:
                        self._ai_regen_attempts += 1
                        self._write_log(
                            "NG_BLOCK",
                            f"🚫 {block_reason} → Museへ送信せず外部AIで再生成します (トークン消費0 / {self._ai_regen_attempts}/{max_regen}回目): 「{preview}」",
                        )
                        QTimer.singleShot(
                            2000,
                            lambda c=ai_cfg, n=self._ai_regen_attempts: self._dispatch_to_ai_window(
                                c, f"NG語句ブロック再生成 {n}/{max_regen}"
                            ),
                        )
                        self._update_dispatch_label()
                        return

                    self._ai_regen_attempts = 0
                    self._write_log(
                        "NG_BLOCK",
                        f"🚫 {block_reason} のためMuse送信をブロックしました (Museトークン消費0): 「{preview}」",
                    )
                    self._handle_dispatch_error(block_reason, is_muse_sent=False)
                    return

            self._ai_regen_attempts = 0
            dispatch_cfg = self._get_effective_dispatch_cfg()
            self.active_post = None

            # APIAIモード時は Muse 画面を経由せず、Threads公式APIへそのまま直接投稿する（承認不要・トークン0）
            if self._is_apiai_mode():
                ai_rec = {
                    "xlsx_path": ai_cfg.xlsx_path if ai_cfg else (self.apiai_cfg.get("xlsx_path") or self.queue_xlsx_path or ""),
                    "sheet_name": ai_cfg.sheet_name if ai_cfg else "APIAI",
                    "post_text": text_or_prompt,
                    "engine_name": engine_used,
                    "interval_min_sec": (self.apiai_cfg or {}).get("interval_min_sec") or (ai_cfg.interval_min_sec if ai_cfg else 3600),
                    "interval_max_sec": (self.apiai_cfg or {}).get("interval_max_sec") or (ai_cfg.interval_max_sec if ai_cfg else 10800),
                    "theme_step": getattr(ai_cfg, "theme_step", None) if ai_cfg else None,
                }
                self._write_log("APIAI", f"✅ AI生成完了 ({engine_used}) → NG語句チェックOK、Threads公式APIへ直接投稿します")
                self._publish_via_official_api(
                    post_text=text_or_prompt,
                    kind="ai",
                    ai_rec=ai_rec,
                    engine_name=engine_used,
                )
                return

            if is_direct_muse_prompt:
                prompt_text = text_or_prompt
                record_text = f"[Muse生成依頼] {ai_cfg.sheet_name}"
                meta_label = "AIポスト(Muse直接生成)"
                self._write_log("AI", "AIポスト設定を省トークン要約してMuseへ直接依頼します")
            else:
                tmpl = str(dispatch_cfg.get("prompt_template") or "")
                if not tmpl:
                    tmpl = "以下の文章を一切改変せず、そのままThreadsに投稿してください。\n\n{text}"
                prompt_text = tmpl.replace("{text}", text_or_prompt)
                record_text = text_or_prompt
                meta_label = f"AIポスト({engine_used})"
                self._write_log("AI", f"✅ AI生成完了 ({engine_used}) → NG語句・本文検証OK、Museへ極短送信します")

            self.active_ai_record = {
                "xlsx_path": ai_cfg.xlsx_path,
                "sheet_name": ai_cfg.sheet_name,
                "post_text": record_text,
                "engine_name": engine_used,
                "interval_min_sec": ai_cfg.interval_min_sec,
                "interval_max_sec": ai_cfg.interval_max_sec,
                "theme_step": getattr(ai_cfg, "theme_step", None),
            }
            self._send_prompt_to_muse(prompt_text, meta_label, record_text, dispatch_cfg)

        # ---- APIAI: Threads 公式 API 直接投稿フロー ----
        def _build_apiai_effective_ai_cfg(self) -> Optional[AiPostConfig]:
            """APIAIシートの14項目プロンプト（または専用上書き / Muse設定AIポスト）からAI生成設定を組み立てる"""
            ap = self.apiai_cfg or {}
            custom_prompt = str(ap.get("custom_prompt") or "").strip()
            base_ai = self.ai_post_cfg
            xlsx_p = str(ap.get("xlsx_path") or (base_ai.xlsx_path if base_ai else "") or self.queue_xlsx_path or "")
            eng = str(ap.get("ai_engine") or (base_ai.engine if base_ai else "") or "duckai,gemini,venice,pollinations").strip()
            use_win = bool(ap.get("use_ai_window", True))
            retry_cnt = max(0, int(ap.get("ai_retry_count", 2) or 0))
            iv_min = int(ap.get("interval_min_sec") or (base_ai.interval_min_sec if base_ai and base_ai.interval_min_sec else 3600))
            iv_max = int(ap.get("interval_max_sec") or (base_ai.interval_max_sec if base_ai and base_ai.interval_max_sec else 10800))

            if custom_prompt:
                return AiPostConfig(
                    xlsx_path=xlsx_p,
                    sheet_name="APIAI",
                    enabled=True,
                    time_slot=str(ap.get("time_slot") or ""),
                    weekdays=str(ap.get("weekdays") or ""),
                    interval_min_sec=iv_min,
                    interval_max_sec=iv_max,
                    engine=eng,
                    model=base_ai.model if base_ai else "",
                    fallback_engines=base_ai.fallback_engines if base_ai else "",
                    api_key_or_url=base_ai.api_key_or_url if base_ai else "",
                    chosen_topic="APIAI自由プロンプト上書き",
                    full_prompt=custom_prompt,
                    compact_prompt=custom_prompt[:500],
                    use_ai_window=use_win,
                    ai_retry_count=retry_cnt,
                    unposted_stock_count=0,
                    theme_step=None,
                )

            ap_full_prompt = str(ap.get("full_prompt") or "").strip()
            if ap_full_prompt:
                return AiPostConfig(
                    xlsx_path=xlsx_p,
                    sheet_name="APIAI",
                    enabled=True,
                    time_slot=str(ap.get("time_slot") or ""),
                    weekdays=str(ap.get("weekdays") or ""),
                    interval_min_sec=iv_min,
                    interval_max_sec=iv_max,
                    engine=eng,
                    model=str(ap.get("ai_model") or (base_ai.model if base_ai else "")),
                    fallback_engines=str(ap.get("ai_fallback") or (base_ai.fallback_engines if base_ai else "")),
                    api_key_or_url=str(ap.get("ai_api_key_or_url") or (base_ai.api_key_or_url if base_ai else "")),
                    chosen_topic=str(ap.get("chosen_topic") or "APIAI 14項目プロンプト"),
                    full_prompt=ap_full_prompt,
                    compact_prompt=str(ap.get("compact_prompt") or ap_full_prompt[:500]),
                    use_ai_window=use_win,
                    ai_retry_count=retry_cnt,
                    unposted_stock_count=0,
                    theme_step=ap.get("theme_step"),
                )

            if base_ai is not None and str(base_ai.full_prompt or "").strip():
                return AiPostConfig(
                    xlsx_path=base_ai.xlsx_path,
                    sheet_name=base_ai.sheet_name,
                    enabled=True,
                    time_slot=str(ap.get("time_slot") or base_ai.time_slot or ""),
                    weekdays=str(ap.get("weekdays") or base_ai.weekdays or ""),
                    interval_min_sec=iv_min,
                    interval_max_sec=iv_max,
                    engine=eng or base_ai.engine,
                    model=base_ai.model,
                    fallback_engines=base_ai.fallback_engines,
                    api_key_or_url=base_ai.api_key_or_url,
                    chosen_topic=base_ai.chosen_topic,
                    full_prompt=base_ai.full_prompt,
                    compact_prompt=base_ai.compact_prompt,
                    use_ai_window=use_win,
                    ai_retry_count=retry_cnt,
                    unposted_stock_count=base_ai.unposted_stock_count,
                    theme_step=base_ai.theme_step,
                )
            return None

        def _start_apiai_ai_generation(self, eff_ai_cfg: AiPostConfig) -> None:
            dispatch_cfg = self._get_effective_dispatch_cfg()
            use_ai_win = bool(eff_ai_cfg.use_ai_window)
            allow_keyless = bool(dispatch_cfg.get("allow_keyless_ai_fallback", False))
            engine_tokens = [x.strip().lower() for x in re.split(r"[,、\s]+", eff_ai_cfg.engine or "") if x.strip()]
            has_explicit_api = bool(eff_ai_cfg.api_key_or_url) or any(e in {"ollama", "lmstudio"} for e in engine_tokens)

            if use_ai_win and not has_explicit_api:
                self._dispatch_to_ai_window(eff_ai_cfg, "APIAI公式API投稿用")
                return

            self.generating_ai = True
            self._update_dispatch_label()
            self._write_log(
                "APIAI",
                f"🤖 APIAI用テキストをAIで自動生成します (エンジン: {eff_ai_cfg.engine})",
            )

            def _bg_gen() -> None:
                text, used_eng, err_msg = generate_post_locally_from_ai_config(
                    eff_ai_cfg,
                    allow_keyless_pollinations=allow_keyless,
                )
                if text:
                    self.ai_post_ready.emit(eff_ai_cfg, text, used_eng, False)
                elif use_ai_win:
                    self.ai_window_request_needed.emit(eff_ai_cfg, f"APIAI API生成不可のため切替: {err_msg}")
                else:
                    self.ai_post_ready.emit(eff_ai_cfg, "", used_eng, False)

            threading.Thread(target=_bg_gen, daemon=True).start()

        def _publish_via_official_api(
            self,
            post_text: str,
            kind: str,
            post_obj: Optional[QueuedPost] = None,
            ai_rec: Optional[Dict[str, Any]] = None,
            engine_name: str = "api",
        ) -> None:
            tok = str((self.apiai_cfg or {}).get("access_token") or "").strip()
            uid = str((self.apiai_cfg or {}).get("user_id") or "").strip()
            if not tok:
                self._write_log("WARN", "⚠️ APIAIのThreadsアクセストークンが未設定のため投稿を中止しました。")
                self._handle_dispatch_error("Threadsアクセストークン未設定", failed_post=post_obj, is_muse_sent=False)
                return

            self.api_publishing = True
            self._last_activity_ts = time.time()
            preview = str(post_text or "").replace("\n", " ")[:40]
            self._apiai_last_summary = f"⚡ Threads公式APIへ投稿中... 「{preview}」"
            self._update_dispatch_label()
            self._write_log("APIAI", f"⚡ Threads公式APIへ直接投稿を実行中 ({engine_name}): 「{preview}...」")

            meta = {
                "kind": kind,
                "post_text": str(post_text or ""),
                "post_obj": post_obj,
                "ai_rec": ai_rec,
                "engine_name": engine_name,
            }

            def _bg_pub() -> None:
                eff_tok = self._maybe_auto_refresh_apiai_token_bg(tok)
                chosen_topic = str((self.apiai_cfg or {}).get("chosen_topic") or "").strip()
                ok, res, err = ThreadsOfficialApiClient.publish_text_post(
                    eff_tok,
                    post_text,
                    user_id=uid,
                    topic_tag=chosen_topic,
                )
                self.official_api_post_done.emit(ok, res, err, meta)

            threading.Thread(target=_bg_pub, daemon=True).start()

        def _on_official_api_post_done(
            self,
            ok: bool,
            res: Dict[str, Any],
            err_msg: str,
            meta: Any,
        ) -> None:
            self.api_publishing = False
            self._last_activity_ts = time.time()
            meta_d = meta if isinstance(meta, dict) else {}
            kind = str(meta_d.get("kind") or "ai")
            post_text = str(meta_d.get("post_text") or "")
            post_obj: Optional[QueuedPost] = meta_d.get("post_obj")
            ai_rec: Optional[Dict[str, Any]] = meta_d.get("ai_rec")
            engine_name = str(meta_d.get("engine_name") or "api")

            if not ok:
                self._apiai_last_summary = f"❌ 公式API投稿失敗: {err_msg[:120]}"
                self._write_log("ERROR", f"❌ Threads公式API投稿エラー: {err_msg}")
                self._handle_dispatch_error(err_msg or "公式API投稿失敗", failed_post=post_obj, is_muse_sent=False)
                self._update_apiai_panel_text()
                return

            media_id = str(res.get("media_id") or "")
            resolved_uid = str(res.get("user_id") or "")
            permalink = str(res.get("permalink") or "")
            self._apiai_post_count += 1
            self.approved_count += 1
            self.consecutive_errors = 0
            self._ai_regen_attempts = 0
            self._record_apiai_token_refresh_ts()

            if resolved_uid and not str((self.apiai_cfg or {}).get("user_id") or "").strip():
                try:
                    save_apiai_settings_to_excel(self.base_dir, self.account.account_id, {"user_id": resolved_uid})
                except Exception:
                    pass

            xlsx_path = (
                (post_obj.xlsx_path if post_obj else "")
                or (str(ai_rec.get("xlsx_path") or "") if ai_rec else "")
                or str((self.apiai_cfg or {}).get("xlsx_path") or self.queue_xlsx_path or "")
            )

            # 1. APIAIシート履歴へ記録（選択テーマ・削除予定時刻も併記）
            try:
                if xlsx_path:
                    chosen_theme_lbl = ""
                    tstep = (self.apiai_cfg or {}).get("theme_step") or (ai_rec.get("theme_step") if isinstance(ai_rec, dict) else None)
                    if isinstance(tstep, dict):
                        chosen_theme_lbl = str(tstep.get("chosen_text") or tstep.get("label") or tstep.get("item") or "").strip()
                    sched_del_str = ""
                    try:
                        rules = self.excel_delete_rules or {}
                        if rules.get("enabled"):
                            hrs = float(rules.get("hours") or 0)
                            if hrs > 0:
                                from datetime import datetime as _dt, timedelta as _td
                                sched_del_str = (_dt.now() + _td(hours=hrs)).strftime("%Y-%m-%d %H:%M")
                    except Exception:
                        pass
                    append_apiai_history_row(
                        xlsx_path,
                        post_text=post_text,
                        media_id=media_id,
                        engine_name=engine_name,
                        status="投稿済",
                        permalink_or_note=permalink,
                        selected_theme=chosen_theme_lbl,
                        scheduled_delete_at=sched_del_str,
                    )
            except Exception as exc:
                self._write_log("WARN", f"APIAI履歴書き込みスキップ: {exc}")

            # 2. 固定ポストまたはAIポストシート側のステータス更新
            wrote_row = 0
            del_sheet = "APIAI"
            del_after = ""
            if kind == "fixed" and post_obj is not None:
                del_sheet = post_obj.sheet_name
                wrote_row = post_obj.row_index
                del_after = getattr(post_obj, "delete_after", "")
                try:
                    mark_post_status(post_obj.xlsx_path, post_obj.sheet_name, post_obj.row_index, status="投稿済")
                except Exception as exc:
                    self._write_log("WARN", f"固定ポスト更新エラー: {exc}")
            elif kind == "ai" and isinstance(ai_rec, dict):
                if ai_rec.get("sheet_name") and ai_rec.get("sheet_name") != "APIAI" and ai_rec.get("xlsx_path"):
                    del_sheet = str(ai_rec["sheet_name"])
                    try:
                        wrote_row = int(
                            append_ai_post_history_row(
                                str(ai_rec["xlsx_path"]),
                                str(ai_rec["sheet_name"]),
                                post_text,
                                engine_name,
                                status="投稿済",
                            )
                            or 0
                        )
                    except Exception:
                        pass
                t_step = ai_rec.get("theme_step")
                if isinstance(t_step, dict) and commit_ai_theme_step(t_step):
                    n_idx = int(t_step.get("next_theme_idx", 0)) + 1
                    n_tot = int(t_step.get("total_themes", 1))
                    n_lbl = str(t_step.get("next_item_text") or t_step.get("next_theme_title") or "")[:40]
                    self._write_log("AI", f"🔄 AIテーマ順番ループを更新しました → 次回: {n_idx}/{n_tot} ({n_lbl})")

            link_note = f" | {permalink}" if permalink else ""
            self._apiai_last_summary = f"✅ 投稿完了 (ID:{media_id}{link_note})"
            self._write_log("APIAI", f"✅ Threads公式API投稿成功 (ID:{media_id}{link_note}) 「{post_text.replace(chr(10), ' ')[:40]}...」")

            self._refresh_queue_counts()
            self._maybe_enqueue_auto_delete(
                kind=kind,
                post_text=post_text,
                xlsx_path=xlsx_path,
                sheet_name=del_sheet,
                row_index=wrote_row,
                row_delete_after=del_after,
                media_id=media_id,
                via_official_api=True,
            )

            if self.dispatch_enabled:
                lo = (self.apiai_cfg or {}).get("interval_min_sec")
                hi = (self.apiai_cfg or {}).get("interval_max_sec")
                self.next_dispatch_remaining_sec = self._compute_next_interval_sec(lo, hi)
                if not self.dispatch_tick_timer.isActive():
                    self.dispatch_tick_timer.start()
                self._write_log(
                    "APIAI",
                    f"次回 APIAI 公式API投稿まで {self._format_remaining(self.next_dispatch_remaining_sec)}",
                )
            self._apply_apiai_ui_state()
            self._update_dispatch_label()

        def trigger_dispatch_cycle(self, manual: bool = False) -> None:
            if self.checkpoint_halted:
                self._write_log("WARN", "🚨 認証/アカウント停止アラート中のため送信をスキップしました。解決後に解除してください。")
                return
            if self.is_sleeping:
                self._wake_from_idle_sleep("送信実行のため復帰", reload_muse=not self._is_apiai_mode(), suppress_sleep_sec=90)
                if manual and not self._is_apiai_mode():
                    self._write_log("SLEEP", "⚡ スリープ復帰後に4秒待ってからテスト送信を実行します...")
                    QTimer.singleShot(4000, lambda: self.trigger_dispatch_cycle(manual=True))
                    return
            if self.waiting_approval or self.generating_ai or self.api_publishing:
                self._write_log(
                    "WARN",
                    "前回送信した投稿の処理・生成待ち中です。完了後に次を実行します。",
                )
                return

            self._refresh_queue_counts()
            dispatch_cfg = self._get_effective_dispatch_cfg()
            respect_sched = not manual and bool(dispatch_cfg.get("respect_excel_schedule", True))

            # ---- APIAI（Threads公式API × AI生成）モード分岐 ----
            if self._is_apiai_mode():
                ap = self.apiai_cfg or {}
                if not str(ap.get("access_token") or "").strip():
                    self._write_log(
                        "WARN",
                        "⚠️ APIAIモードがONですが『Threadsアクセストークン』が空です。Excelの『APIAI』シートまたは運用設定から設定してください。",
                    )
                    if self.dispatch_enabled and not manual:
                        self.next_dispatch_remaining_sec = 300
                    self._update_dispatch_label()
                    return

                now = datetime.now()
                if respect_sched:
                    if not (_is_within_time_slot(str(ap.get("time_slot") or ""), now) and _is_matching_weekday(str(ap.get("weekdays") or ""), now)):
                        self._write_log("APIAI", f"実行時間帯/曜日外のため待機します ({ap.get('time_slot') or '終日'} / {ap.get('weekdays') or '毎日'})")
                        if self.dispatch_enabled:
                            self.next_dispatch_remaining_sec = 300
                        self._update_dispatch_label()
                        return

                src = str(ap.get("post_source") or "ai_first")
                auto_loop_ap = bool(ap.get("auto_loop", True))

                def _try_pick_fixed() -> Optional[QueuedPost]:
                    p = None
                    try:
                        p = pick_next_unposted_post(
                            self.base_dir,
                            self.account.account_id,
                            auto_loop=auto_loop_ap,
                            respect_schedule=respect_sched,
                        )
                    except Exception:
                        p = None
                    if p is None:
                        try:
                            p = pick_unposted_ai_stock_post(
                                self.base_dir,
                                self.account.account_id,
                                respect_schedule=respect_sched,
                            )
                        except Exception:
                            p = None
                    return p

                if src == "fixed_first":
                    post = _try_pick_fixed()
                    if post is not None:
                        self._publish_via_official_api(
                            post_text=post.expanded_text,
                            kind="fixed",
                            post_obj=post,
                            engine_name=f"fixed:{post.sheet_name}",
                        )
                        return
                    eff_ai = self._build_apiai_effective_ai_cfg()
                    if eff_ai is not None:
                        self._start_apiai_ai_generation(eff_ai)
                        return
                elif src == "ai_only":
                    eff_ai = self._build_apiai_effective_ai_cfg()
                    if eff_ai is not None:
                        self._start_apiai_ai_generation(eff_ai)
                        return
                else:
                    # ai_first (既定): AI生成を優先、未設定なら固定ポストを投稿
                    eff_ai = self._build_apiai_effective_ai_cfg()
                    if eff_ai is not None:
                        self._start_apiai_ai_generation(eff_ai)
                        return
                    post = _try_pick_fixed()
                    if post is not None:
                        self._publish_via_official_api(
                            post_text=post.expanded_text,
                            kind="fixed",
                            post_obj=post,
                            engine_name=f"fixed:{post.sheet_name}",
                        )
                        return

                self._write_log(
                    "WARN",
                    "⚠️ APIAI投稿対象がありません（『APIAI』シートの専用プロンプト指示、または『Muse設定AIポスト』/『Muse設定基本』を設定してください）。5分後に再確認します。",
                )
                if self.dispatch_enabled and not manual:
                    self.next_dispatch_remaining_sec = 300
                self._update_dispatch_label()
                return

            if not self.auto_approve_enabled:
                self._write_log(
                    "WARN",
                    "自動承認が OFF になっています。送信後の承認ボタンを自動クリックする場合は「自動承認: ON」にしてください。",
                )

            # 1. まず固定ポストシート（基本・各テーマ）から未投稿を取得
            try:
                post = pick_next_unposted_post(
                    self.base_dir,
                    self.account.account_id,
                    auto_loop=bool(dispatch_cfg.get("auto_loop", True)),
                    respect_schedule=respect_sched,
                )
            except Exception as exc:
                self._write_log("ERROR", f"Excel読み込み失敗: {exc}")
                self._handle_dispatch_error(f"Excel読み込み失敗: {exc}", is_muse_sent=False)
                return

            # 2. 固定ポストがなければ「AIポスト」シートの未投稿ストック行を確認
            if post is None:
                try:
                    post = pick_unposted_ai_stock_post(
                        self.base_dir,
                        self.account.account_id,
                        respect_schedule=respect_sched,
                    )
                except Exception:
                    post = None

            self._refresh_queue_counts()

            if post is not None:
                tmpl = str(dispatch_cfg.get("prompt_template") or "")
                if not tmpl:
                    tmpl = "以下の文章を一切改変せず、そのままThreadsに投稿してください。\n\n{text}"
                prompt_text = tmpl.replace("{text}", post.expanded_text)

                self.active_post = post
                self.active_ai_record = None
                self.queue_unposted = post.unposted_count
                self.queue_total = post.total_count
                meta_label = f"{post.sheet_name} 行{post.row_index} / ID:{post.post_id}"
                self._send_prompt_to_muse(prompt_text, meta_label, post.expanded_text, dispatch_cfg)
                return

            # 3. 「AIポスト」シートが有効なら、設定を読み込んでリアルタイム自動生成→Muse送信
            ai_cfg = self.ai_post_cfg
            if ai_cfg and ai_cfg.enabled:
                now = datetime.now()
                sched_ok = (not respect_sched) or (
                    _is_within_time_slot(ai_cfg.time_slot, now) and _is_matching_weekday(ai_cfg.weekdays, now)
                )
                if sched_ok:
                    ai_mode = str(dispatch_cfg.get("ai_post_mode") or "ai_window_first").strip().lower()
                    use_ai_win = bool(dispatch_cfg.get("use_ai_window", True)) and bool(getattr(ai_cfg, "use_ai_window", True))
                    allow_keyless = bool(dispatch_cfg.get("allow_keyless_ai_fallback", False))
                    engine_tokens = [x.strip().lower() for x in re.split(r"[,、\s]+", ai_cfg.engine or "") if x.strip()]
                    has_explicit_api = bool(ai_cfg.api_key_or_url) or any(e in {"ollama", "lmstudio"} for e in engine_tokens)

                    if ai_mode == "muse_direct":
                        self.generating_ai = True
                        self._update_dispatch_label()
                        prompt = build_compact_muse_ai_prompt(ai_cfg)
                        self._on_ai_post_ready(ai_cfg, prompt, "muse_direct", True)
                        return

                    if use_ai_win and (ai_mode == "ai_window_first" or not has_explicit_api):
                        self._dispatch_to_ai_window(ai_cfg)
                        return

                    self.generating_ai = True
                    self._update_dispatch_label()
                    self._write_log(
                        "AI",
                        f"「{ai_cfg.sheet_name}」シートが有効のためAPI/ローカルAIで投稿文を自動生成します (エンジン設定: {ai_cfg.engine})",
                    )

                    def _bg_generate() -> None:
                        text, used_eng, err_msg = generate_post_locally_from_ai_config(
                            ai_cfg,
                            allow_keyless_pollinations=allow_keyless,
                        )
                        if text:
                            self.ai_post_ready.emit(ai_cfg, text, used_eng, False)
                        elif use_ai_win:
                            self.ai_window_request_needed.emit(ai_cfg, f"API生成不可のため切替: {err_msg}")
                        else:
                            self.ai_post_ready.emit(ai_cfg, "", used_eng, False)

                    threading.Thread(target=_bg_generate, daemon=True).start()
                    return

            # 4. どのシートも対象なし
            try:
                diag = inspect_account_posts_summary(self.base_dir, self.account.account_id)
            except Exception as diag_exc:
                diag = f"診断エラー: {diag_exc}"
            if not self.queue_xlsx_path:
                self._write_log(
                    "WARN",
                    f"{self.account.account_id}.xlsx が見つかりません（同じフォルダに配置してください）。",
                )
            else:
                self._write_log(
                    "INFO",
                    f"送信対象の未投稿ポストがありません（全件投稿済・シート空・または実行時間/曜日外）。[{diag}] 5分後に再確認します。",
                )
            if self.dispatch_enabled and not manual:
                self.next_dispatch_remaining_sec = 300
            self._update_dispatch_label()

        def _on_approval_timeout(self) -> None:
            if not self.waiting_approval:
                return
            post = self.active_post
            ai_rec = self.active_ai_record
            self.waiting_approval = False
            self.active_post = None
            self.active_ai_record = None
            if post:
                label = f"{post.sheet_name} 行{post.row_index}"
            elif ai_rec:
                label = f"{ai_rec.get('sheet_name', 'AIポスト')} ({ai_rec.get('engine_name', 'ai')})"
            else:
                label = "-"
            self._write_log(
                "WARN",
                f"承認待機タイムアウト（{label}）。Muse画面でエラーやログイン切れがないか確認してください。",
            )
            self._handle_dispatch_error(f"承認待機タイムアウト ({label})", failed_post=post, is_muse_sent=True)

        def reload_external_config(self) -> None:
            new_global = load_muse_config(self.base_dir)
            self.acc_cfg = resolve_account_config(new_global, self.account.account_id)
            approve_cfg = dict(self.acc_cfg.get("auto_approve") or {})
            approve_cfg["enabled"] = self.auto_approve_enabled
            self._install_stealth_only(self.threads_page)
            self._install_muse_scripts(self.muse_page)
            cfg_json = json.dumps(approve_cfg, ensure_ascii=False)
            if not self.is_sleeping:
                self.muse_page.runJavaScript(
                    f"if (window.__MUSE_UPDATE_CONFIG__) window.__MUSE_UPDATE_CONFIG__({cfg_json});"
                )
            if self.is_sleeping and not self._is_idle_sleep_enabled():
                self._wake_from_idle_sleep("待機スリープ設定がOFFになったため復帰", reload_muse=True)
            del_cfg = self.acc_cfg.get("auto_delete") or {}
            self.auto_delete_timer.setInterval(max(10, int(del_cfg.get("check_interval_sec") or 25)) * 1000)
            self._refresh_queue_counts()
            self._apply_apiai_ui_state()
            self._update_dispatch_label()
            ng_st = "ON" if self._is_ai_ng_filter_enabled() else "OFF"
            sr_st = "ON" if self._is_skip_retry_enabled() else "OFF"
            ad_st = "ON" if self._is_auto_delete_enabled() else "OFF"
            sl_st = "ON" if self._is_idle_sleep_enabled() else "OFF"
            ap_st = "ON (Threads公式API)" if self._is_apiai_mode() else "OFF (Muse)"
            self._write_log(
                "CONFIG",
                f"設定を再読込しました (APIAI:{ap_st} / 自動削除:{ad_st} / NG語句:{ng_st} / スキップ再試行:{sr_st} / 待機スリープ:{sl_st})",
            )

        def handle_parent_command(self, cmd: Dict[str, Any]) -> None:
            action = str(cmd.get("cmd") or "")
            if action == "set_auto_approve":
                self.set_auto_approve(bool(cmd.get("enabled", True)))
            elif action == "set_dispatch":
                self.set_dispatch_enabled(bool(cmd.get("enabled", False)))
            elif action == "dispatch_once":
                self.trigger_dispatch_cycle(manual=True)
            elif action == "set_view_mode":
                self._apply_view_mode(str(cmd.get("mode") or "muse"))
            elif action == "navigate_muse":
                if self.is_sleeping:
                    self._wake_from_idle_sleep("URL移動のため復帰", reload_muse=False, suppress_sleep_sec=120)
                url = str(cmd.get("url") or "").strip()
                if url:
                    self.muse_view.load(QUrl(url))
            elif action == "navigate_threads":
                if self.is_sleeping:
                    self._wake_from_idle_sleep("URL移動のため復帰", reload_muse=False, suppress_sleep_sec=120)
                url = str(cmd.get("url") or "").strip()
                if url:
                    self.threads_view.load(QUrl(url))
            elif action == "reload":
                self.reload_views()
            elif action == "wake_all":
                self._wake_from_idle_sleep("一括復帰指示", reload_muse=True, suppress_sleep_sec=120)
            elif action == "sleep_now":
                if not self.waiting_approval and not self.generating_ai and not self.checkpoint_halted:
                    self._enter_idle_sleep(manual=True)
            elif action == "ai_generate_result":
                req_id = str(cmd.get("request_id") or "")
                if not self._pending_ai_req_id or req_id != self._pending_ai_req_id:
                    return
                ai_cfg = self._pending_ai_cfg
                self._pending_ai_req_id = None
                self._pending_ai_cfg = None
                self.generating_ai = False
                ok = bool(cmd.get("ok", False))
                text_or_err = str(cmd.get("text") or "").strip()
                eng_used = str(cmd.get("engine") or "ai_window")
                if ok and text_or_err and ai_cfg is not None:
                    self._on_ai_post_ready(ai_cfg, text_or_err, eng_used, False)
                else:
                    self._ai_regen_attempts = 0
                    self._write_log(
                        "WARN",
                        f"AI専用ウィンドウ生成をスキップしました（Museへは送信しません・トークン消費0）: {text_or_err or '本文取得失敗'}",
                    )
                    self._handle_dispatch_error(text_or_err or "AI生成失敗", is_muse_sent=False)
            elif action == "reload_config":
                self.reload_external_config()
            elif action == "shutdown":
                self._graceful_shutdown()

        def _write_log(self, tag: str, detail: str) -> None:
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            line = f"[{now_str}] [MUSE:{tag}] [@{self.account.account_id}] {detail}"
            try:
                with open(self.account.log_path, "a", encoding="utf-8") as f:
                    f.write(line + "\n")
            except Exception:
                pass
            emit_ipc({
                "event": "log",
                "account_id": self.account.account_id,
                "tag": tag,
                "line": line,
                "approved_count": self.approved_count,
            })

        def _on_muse_event(self, _aid: str, event_type: str, detail: str) -> None:
            if event_type in ("checkpoint_detected", "account_suspended"):
                self._handle_checkpoint_or_suspension(event_type, detail)
                return

            if event_type == "dispatch_sent":
                self._last_activity_ts = time.time()
                self.dispatched_since_new_chat += 1
                self._write_log("DISPATCH_SENT", detail)
                self._update_dispatch_label()
                return

            if event_type == "dispatch_failed":
                self._last_activity_ts = time.time()
                post = self.active_post
                self.approval_timeout_timer.stop()
                self.waiting_approval = False
                self.active_post = None
                self.active_ai_record = None
                self._write_log("DISPATCH_FAILED", detail)
                self._handle_dispatch_error(detail, failed_post=post, is_muse_sent=False)
                return

            if event_type == "approved":
                self._last_activity_ts = time.time()
                self.approved_count += 1
                self.consecutive_errors = 0
                self._ai_regen_attempts = 0
                self.lbl_status.setText(f"監視中 (承認: {self.approved_count})")
                self._write_log("APPROVED", detail)

                if self.active_post is not None:
                    post = self.active_post
                    self.approval_timeout_timer.stop()
                    self.waiting_approval = False
                    self.active_post = None
                    self._post_retry_counts.pop(f"{post.sheet_name}:{post.row_index}", None)
                    try:
                        ok = mark_post_status(
                            post.xlsx_path,
                            post.sheet_name,
                            post.row_index,
                            status="投稿済",
                        )
                        if ok:
                            self._write_log(
                                "EXCEL",
                                f"✅ 投稿済へ更新完了: {os.path.basename(post.xlsx_path)} [{post.sheet_name} 行{post.row_index} / ID:{post.post_id}]",
                            )
                        else:
                            self._write_log(
                                "WARN",
                                f"Excelステータス更新をスキップ: {post.sheet_name} 行{post.row_index}",
                            )
                    except Exception as exc:
                        self._write_log("ERROR", f"Excelステータス更新エラー: {exc}")

                    self._refresh_queue_counts()
                    self._maybe_enqueue_auto_delete(
                        kind="fixed",
                        post_text=post.expanded_text,
                        xlsx_path=post.xlsx_path,
                        sheet_name=post.sheet_name,
                        row_index=post.row_index,
                        row_delete_after=getattr(post, "delete_after", ""),
                    )
                    if self.dispatch_enabled:
                        self.next_dispatch_remaining_sec = self._compute_next_interval_sec(
                            post.interval_min_sec,
                            post.interval_max_sec,
                        )
                        if not self.dispatch_tick_timer.isActive():
                            self.dispatch_tick_timer.start()
                        self._write_log(
                            "DISPATCH",
                            f"次回自動送信まで {self._format_remaining(self.next_dispatch_remaining_sec)}",
                        )
                    self._update_dispatch_label()
                elif self.active_ai_record is not None:
                    rec = self.active_ai_record
                    self.approval_timeout_timer.stop()
                    self.waiting_approval = False
                    self.active_ai_record = None
                    wrote_row = None
                    try:
                        wrote_row = append_ai_post_history_row(
                            rec["xlsx_path"],
                            rec["sheet_name"],
                            rec["post_text"],
                            rec["engine_name"],
                            status="投稿済",
                        )
                        if wrote_row:
                            self._write_log(
                                "EXCEL",
                                f"✅ AIポスト履歴へ記録完了: {os.path.basename(rec['xlsx_path'])} [{rec['sheet_name']} 行{wrote_row}]",
                            )
                    except Exception as exc:
                        self._write_log("ERROR", f"AIポスト履歴書き込みエラー: {exc}")

                    t_step = rec.get("theme_step")
                    if isinstance(t_step, dict) and commit_ai_theme_step(t_step):
                        n_idx = int(t_step.get("next_theme_idx", 0)) + 1
                        n_tot = int(t_step.get("total_themes", 1))
                        n_lbl = str(t_step.get("next_item_text") or t_step.get("next_theme_title") or "")[:40]
                        self._write_log("AI", f"🔄 AIテーマ順番ループを更新しました → 次回: {n_idx}/{n_tot} ({n_lbl})")

                    self._refresh_queue_counts()
                    self._maybe_enqueue_auto_delete(
                        kind="ai",
                        post_text=str(rec.get("post_text") or ""),
                        xlsx_path=str(rec.get("xlsx_path") or ""),
                        sheet_name=str(rec.get("sheet_name") or ""),
                        row_index=int(wrote_row or 0),
                    )
                    if self.dispatch_enabled:
                        self.next_dispatch_remaining_sec = self._compute_next_interval_sec(
                            rec.get("interval_min_sec"),
                            rec.get("interval_max_sec"),
                        )
                        if not self.dispatch_tick_timer.isActive():
                            self.dispatch_tick_timer.start()
                        self._write_log(
                            "DISPATCH",
                            f"次回AIポスト自動送信まで {self._format_remaining(self.next_dispatch_remaining_sec)}",
                        )
                    self._update_dispatch_label()
                return

            self._write_log(event_type.upper(), detail)

    class _EmbeddedClickFocusFilter(QObject):
        """Windows別プロセス埋込(QWindow.fromWinId)時にクリックで確実にキーボード・日本語IMEフォーカスを渡す"""

        def __init__(self, target_win: QWidget):
            super().__init__()
            self._win = target_win

        def eventFilter(self, obj, event):
            try:
                if event.type() == QEvent.MouseButtonPress:
                    if isinstance(obj, QWidget):
                        try:
                            self._win.activateWindow()
                        except Exception:
                            pass
                        try:
                            obj.setFocus(Qt.MouseFocusReason)
                        except Exception:
                            pass
                    if sys.platform == "win32":
                        try:
                            import ctypes
                            from ctypes import wintypes

                            user32 = ctypes.windll.user32
                            user32.GetCursorPos.argtypes = [ctypes.POINTER(wintypes.POINT)]
                            user32.GetCursorPos.restype = wintypes.BOOL
                            user32.WindowFromPoint.argtypes = [wintypes.POINT]
                            user32.WindowFromPoint.restype = wintypes.HWND
                            user32.SetFocus.argtypes = [wintypes.HWND]
                            user32.SetFocus.restype = wintypes.HWND

                            pt = wintypes.POINT()
                            if user32.GetCursorPos(ctypes.byref(pt)):
                                hwnd_hit = user32.WindowFromPoint(pt)
                                if hwnd_hit:
                                    user32.SetFocus(hwnd_hit)
                        except Exception:
                            pass
            except Exception:
                pass
            return False

    app = QApplication(qt_argv)
    if args.proxy_port > 0:
        # Qt 6 / PySide6 QtWebEngine では QNetworkProxy.setApplicationProxy() を設定しないと
        # Windows環境で --proxy-server フラグが無視され直結(VPS IP)になることがあるため必須適用する
        http_proxy_type = (
            QNetworkProxy.ProxyType.HttpProxy
            if hasattr(QNetworkProxy, "ProxyType")
            else QNetworkProxy.HttpProxy
        )
        QNetworkProxy.setApplicationProxy(
            QNetworkProxy(http_proxy_type, "127.0.0.1", int(args.proxy_port))
        )
    win = IsolatedAccountWindow()
    focus_filter = _EmbeddedClickFocusFilter(win)
    app.installEventFilter(focus_filter)
    win.show()

    cmd_bridge = StdinCommandBridge()
    cmd_bridge.command_received.connect(win.handle_parent_command)
    cmd_bridge.start()

    # ネイティブウィンドウハンドル (WinId) を親プロセスへ返却してグリッド埋込を実行
    emit_ipc({
        "event": "ready",
        "account_id": account.account_id,
        "pid": os.getpid(),
        "win_id": int(win.winId()),
        "proxy_port": args.proxy_port,
    })

    rc = int(app.exec())
    time.sleep(0.15)
    try:
        sys.stdout.flush()
        sys.stderr.flush()
    except Exception:
        pass
    _force_exit_worker(rc)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception:
        tb = traceback.format_exc()
        emit_ipc({
            "event": "log",
            "account_id": "worker",
            "tag": "CRASH",
            "line": f"[CRASH] isolated_pane_worker error:\n{tb}",
            "approved_count": -1,
        })
        try:
            with open(os.path.join(_ROOT_DIR, "muse_crash_log.txt"), "a", encoding="utf-8") as f:
                f.write(f"\n[{datetime.now():%Y-%m-%d %H:%M:%S}] WORKER CRASH\n{tb}\n")
        except Exception:
            pass
        sys.exit(1)
