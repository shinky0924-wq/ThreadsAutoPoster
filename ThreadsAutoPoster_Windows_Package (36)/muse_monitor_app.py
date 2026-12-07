# -*- coding: utf-8 -*-
"""
ThreadsAutoPoster - Muse マルチアカウント完全分離・自動承認モニター (PySide6)
================================================================================
- フォルダ内の <アカウント名>.xlsx（または画面の「➕ アカウント名からMuse作成」）からアカウントを自動読み込み
- アカウント情報.xlsx は不要（各アカウントの <アカウント名>.xlsx『Muse設定』シートでON/OFF・プロキシ・Muse URLを管理）
- アカウントごとに専用の LocalAuthProxyRelay (127.0.0.1:<port>) を起動
- アカウントごとに独立子プロセス isolated_pane_worker.py を起動し、
  プロキシ / Cookie / LocalStorage / Cache / UA を 100% 分離
- 子プロセスの WinId を親ウィンドウのグリッドへ QWindow.fromWinId で埋め込み表示
- muse_config.json の変更を「🔄 設定再読込」で全ペインへリアルタイム反映
"""
import json
import os
import subprocess
import sys
import threading
import time
import traceback
from datetime import datetime
from typing import Any, Dict, List, Optional

os.environ.setdefault("QTWEBENGINE_DISABLE_SANDBOX", "1")

# pythonw.exe (ウィンドウレス起動) 時、sys.stdout / sys.stderr が None になるため安全にリダイレクト
if sys.stdout is None:
    try:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    except Exception:
        pass
if sys.stderr is None:
    try:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")
    except Exception:
        pass

BASE_DIR = (
    os.path.dirname(sys.executable)
    if getattr(sys, "frozen", False)
    else os.path.dirname(os.path.abspath(__file__))
)
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)


def _report_fatal_error(title: str, detail: str) -> None:
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    log_path = os.path.join(BASE_DIR, "muse_crash_log.txt")
    try:
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(f"\n{'=' * 60}\n[{now_str}] {title}\n{detail}\n")
    except Exception:
        pass
    try:
        sys.stderr.write(f"\n[FATAL] {title}\n{detail}\n")
        sys.stderr.flush()
    except Exception:
        pass
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(
                0,
                f"{title}\n\n{detail[:1500]}\n\n詳細ログ: {log_path}",
                "Muse Monitor 起動エラー",
                0x10,
            )
        except Exception:
            pass


if not os.path.isdir(os.path.join(BASE_DIR, "muse_core")):
    _report_fatal_error(
        "muse_core フォルダが見つかりません",
        "同じフォルダに muse_core フォルダ（isolated_pane_worker.py 等）を配置してください。\n"
        "Webダッシュボードの「📦 Museモニター一式 ZIP」または「🔄 更新用ファイルのみ ZIP」を"
        "フォルダごと解凍して上書きしてください。",
    )
    sys.exit(1)

try:
    from PySide6.QtCore import QObject, Qt, Signal
    from PySide6.QtGui import QColor, QFont, QWindow
    from PySide6.QtWidgets import (
        QAbstractItemView,
        QApplication,
        QCheckBox,
        QComboBox,
        QDialog,
        QFormLayout,
        QFrame,
        QGridLayout,
        QGroupBox,
        QHBoxLayout,
        QHeaderView,
        QLabel,
        QLineEdit,
        QMainWindow,
        QMessageBox,
        QPlainTextEdit,
        QPushButton,
        QScrollArea,
        QSpinBox,
        QSplitter,
        QTableWidget,
        QTableWidgetItem,
        QTabWidget,
        QVBoxLayout,
        QWidget,
    )
    from muse_core.account_bridge import (
        MuseAccountProfile,
        build_account_profile_from_name,
        discover_account_excels,
        load_accounts_from_excel,
        sanitize_account_name,
    )
    from muse_core.ai_window import DedicatedAiWindow
    from muse_core.config_loader import (
        DEFAULT_MUSE_CONFIG,
        get_config_path,
        load_muse_config,
        save_muse_config,
    )
    from muse_core.excel_post_bridge import (
        DEFAULT_AI_NG_ROWS,
        create_muse_account_excel,
        ensure_muse_sheet_in_excel,
        load_ai_ng_rows_from_excel,
        load_apiai_sheet_settings,
        load_auto_delete_rules_from_excel,
        save_ai_ng_rows_to_excel,
        save_apiai_settings_to_excel,
        save_auto_delete_rules_to_excel,
    )
    from muse_core.proxy_relay import LocalAuthProxyRelay
    from muse_core.threads_official_api import ThreadsOfficialApiClient
except Exception:
    _report_fatal_error(
        "必要なライブラリの読み込みに失敗しました (PySide6 / openpyxl / muse_core)",
        traceback.format_exc(),
    )
    sys.exit(1)


_WIN_JOB_HANDLE: Optional[int] = None


def _ensure_windows_kill_job() -> Optional[int]:
    """親プロセス終了時(CMDの×含む)に全子プロセス(QtWebEngineProcess.exe含む)をOSレベルで自動終了させるJobObject"""
    global _WIN_JOB_HANDLE
    if sys.platform != "win32":
        return None
    if _WIN_JOB_HANDLE:
        return _WIN_JOB_HANDLE
    try:
        import ctypes
        from ctypes import wintypes

        kernel32 = ctypes.windll.kernel32
        kernel32.CreateJobObjectW.argtypes = [wintypes.LPVOID, wintypes.LPCWSTR]
        kernel32.CreateJobObjectW.restype = wintypes.HANDLE
        kernel32.SetInformationJobObject.argtypes = [wintypes.HANDLE, ctypes.c_int, wintypes.LPVOID, wintypes.DWORD]
        kernel32.SetInformationJobObject.restype = wintypes.BOOL
        kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
        kernel32.CloseHandle.restype = wintypes.BOOL

        job = kernel32.CreateJobObjectW(None, None)
        if not job:
            return None

        class JOBOBJECT_BASIC_LIMIT_INFORMATION(ctypes.Structure):
            _fields_ = [
                ("PerProcessUserTimeLimit", ctypes.c_int64),
                ("PerJobUserTimeLimit", ctypes.c_int64),
                ("LimitFlags", wintypes.DWORD),
                ("MinimumWorkingSetSize", ctypes.c_size_t),
                ("MaximumWorkingSetSize", ctypes.c_size_t),
                ("ActiveProcessLimit", wintypes.DWORD),
                ("Affinity", ctypes.c_size_t),
                ("PriorityClass", wintypes.DWORD),
                ("SchedulingClass", wintypes.DWORD),
            ]

        class IO_COUNTERS(ctypes.Structure):
            _fields_ = [
                ("ReadOperationCount", ctypes.c_uint64),
                ("WriteOperationCount", ctypes.c_uint64),
                ("OtherOperationCount", ctypes.c_uint64),
                ("ReadTransferCount", ctypes.c_uint64),
                ("WriteTransferCount", ctypes.c_uint64),
                ("OtherTransferCount", ctypes.c_uint64),
            ]

        class JOBOBJECT_EXTENDED_LIMIT_INFORMATION(ctypes.Structure):
            _fields_ = [
                ("BasicLimitInformation", JOBOBJECT_BASIC_LIMIT_INFORMATION),
                ("IoInfo", IO_COUNTERS),
                ("ProcessMemoryLimit", ctypes.c_size_t),
                ("JobMemoryLimit", ctypes.c_size_t),
                ("PeakProcessMemoryUsed", ctypes.c_size_t),
                ("PeakJobMemoryUsed", ctypes.c_size_t),
            ]

        info = JOBOBJECT_EXTENDED_LIMIT_INFORMATION()
        # JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x2000
        info.BasicLimitInformation.LimitFlags = 0x2000
        # JobObjectExtendedLimitInformation = 9
        ok = kernel32.SetInformationJobObject(
            job, 9, ctypes.byref(info), ctypes.sizeof(info)
        )
        if ok:
            _WIN_JOB_HANDLE = int(job)
            return _WIN_JOB_HANDLE
        kernel32.CloseHandle(job)
    except Exception:
        pass
    return None


def _assign_proc_to_windows_job(proc: subprocess.Popen) -> None:
    if sys.platform != "win32" or not proc:
        return
    job = _ensure_windows_kill_job()
    if not job:
        return
    try:
        import ctypes
        from ctypes import wintypes

        kernel32 = ctypes.windll.kernel32
        kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        kernel32.OpenProcess.restype = wintypes.HANDLE
        kernel32.AssignProcessToJobObject.argtypes = [wintypes.HANDLE, wintypes.HANDLE]
        kernel32.AssignProcessToJobObject.restype = wintypes.BOOL
        kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
        kernel32.CloseHandle.restype = wintypes.BOOL

        # PROCESS_SET_QUOTA (0x0100) | PROCESS_TERMINATE (0x0001)
        h_proc = kernel32.OpenProcess(0x0101, False, int(proc.pid))
        if h_proc:
            try:
                kernel32.AssignProcessToJobObject(wintypes.HANDLE(job), h_proc)
            finally:
                kernel32.CloseHandle(h_proc)
    except Exception:
        pass


def _attach_window_thread_input_win32(parent_hwnd: int, child_hwnd: int, attach: bool = True) -> Optional[tuple]:
    """Windowsで別プロセス埋め込みウィンドウ(QWindow.fromWinId)へキーボード・日本語IMEフォーカスを正しく渡す"""
    if sys.platform != "win32" or not parent_hwnd or not child_hwnd:
        return None
    try:
        import ctypes
        from ctypes import wintypes

        user32 = ctypes.windll.user32
        user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
        user32.GetWindowThreadProcessId.restype = wintypes.DWORD
        user32.AttachThreadInput.argtypes = [wintypes.DWORD, wintypes.DWORD, wintypes.BOOL]
        user32.AttachThreadInput.restype = wintypes.BOOL

        parent_tid = int(user32.GetWindowThreadProcessId(wintypes.HWND(int(parent_hwnd)), None))
        child_tid = int(user32.GetWindowThreadProcessId(wintypes.HWND(int(child_hwnd)), None))
        if parent_tid and child_tid and parent_tid != child_tid:
            user32.AttachThreadInput(parent_tid, child_tid, bool(attach))
            return (parent_tid, child_tid)
    except Exception:
        pass
    return None


def _detach_thread_input_pair_win32(pair: Optional[tuple]) -> None:
    if sys.platform != "win32" or not pair or len(pair) != 2:
        return
    try:
        import ctypes
        from ctypes import wintypes

        user32 = ctypes.windll.user32
        user32.AttachThreadInput.argtypes = [wintypes.DWORD, wintypes.DWORD, wintypes.BOOL]
        user32.AttachThreadInput.restype = wintypes.BOOL
        user32.AttachThreadInput(int(pair[0]), int(pair[1]), False)
    except Exception:
        pass


def _close_windows_job() -> None:
    """JobObjectを終了・解放し、配下の全子プロセス(QtWebEngineProcess.exe含む)をOSレベルで確実に終了する"""
    global _WIN_JOB_HANDLE
    if sys.platform != "win32" or not _WIN_JOB_HANDLE:
        return
    job = _WIN_JOB_HANDLE
    _WIN_JOB_HANDLE = None
    try:
        import ctypes
        from ctypes import wintypes

        kernel32 = ctypes.windll.kernel32
        kernel32.TerminateJobObject.argtypes = [wintypes.HANDLE, wintypes.UINT]
        kernel32.TerminateJobObject.restype = wintypes.BOOL
        kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
        kernel32.CloseHandle.restype = wintypes.BOOL
        h_job = wintypes.HANDLE(job)
        try:
            kernel32.TerminateJobObject(h_job, 0)
        except Exception:
            pass
        try:
            kernel32.CloseHandle(h_job)
        except Exception:
            pass
    except Exception:
        pass


def _terminate_own_child_processes_win32() -> None:
    """親プロセス自身が起動した残存子プロセス(AI専用ウィンドウのQtWebEngineProcess.exe等)を確実に終了する"""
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

        # TH32CS_SNAPPROCESS = 0x00000002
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

        # PROCESS_TERMINATE = 0x0001
        for cpid in child_pids:
            h_proc = kernel32.OpenProcess(0x0001, False, cpid)
            if h_proc:
                try:
                    kernel32.TerminateProcess(h_proc, 0)
                finally:
                    kernel32.CloseHandle(h_proc)
    except Exception:
        pass


def _kill_process_tree(proc: subprocess.Popen) -> None:
    if not proc or proc.poll() is not None:
        return
    if sys.platform == "win32":
        try:
            subprocess.run(
                ["taskkill", "/F", "/T", "/PID", str(proc.pid)],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                timeout=4,
            )
            return
        except Exception:
            pass
    try:
        proc.terminate()
        proc.wait(timeout=2.0)
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass


_CONSOLE_CTRL_HANDLER_REF = None


def _install_windows_console_close_handler(on_close_cb) -> None:
    """黒いCMDウィンドウの×やCtrl+Cでも確実に全プロセス終了させるハンドラ"""
    global _CONSOLE_CTRL_HANDLER_REF
    if sys.platform != "win32":
        return
    try:
        import ctypes
        from ctypes import wintypes

        handler_type = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.DWORD)

        def _handler(_ctrl_type: int) -> bool:
            try:
                on_close_cb()
            except Exception:
                pass
            _close_windows_job()
            _terminate_own_child_processes_win32()
            os._exit(0)
            return True

        _CONSOLE_CTRL_HANDLER_REF = handler_type(_handler)
        kernel32 = ctypes.windll.kernel32
        kernel32.SetConsoleCtrlHandler.argtypes = [handler_type, wintypes.BOOL]
        kernel32.SetConsoleCtrlHandler.restype = wintypes.BOOL
        kernel32.SetConsoleCtrlHandler(_CONSOLE_CTRL_HANDLER_REF, True)
    except Exception:
        pass


def _hide_console_window_win32() -> None:
    """python.exe 等から起動された場合でも黒いCMDコンソールを隠してアプリ画面のみ表示する"""
    if sys.platform != "win32":
        return
    if os.environ.get("MUSE_KEEP_CONSOLE", "").strip() == "1":
        return
    try:
        import ctypes
        from ctypes import wintypes

        kernel32 = ctypes.windll.kernel32
        user32 = ctypes.windll.user32
        kernel32.GetConsoleWindow.restype = wintypes.HWND
        hwnd = kernel32.GetConsoleWindow()
        if hwnd:
            user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
            user32.ShowWindow.restype = wintypes.BOOL
            # SW_HIDE = 0
            user32.ShowWindow(hwnd, 0)
    except Exception:
        pass


def _resolve_worker_python_exe() -> str:
    """pythonw.exe で親が起動された場合でも子ワーカーの標準入出力パイプIPCが安定するよう python.exe (+CREATE_NO_WINDOW) を優先する"""
    exe = sys.executable
    if sys.platform == "win32" and not getattr(sys, "frozen", False):
        if os.path.basename(exe).lower() == "pythonw.exe":
            cand = os.path.join(os.path.dirname(exe), "python.exe")
            if os.path.isfile(cand):
                return cand
    return exe


class WorkerProcessHandle(QObject):
    """1アカウント分のローカルプロキシリレー＋分離子プロセス＋IPC管理"""

    ready_received = Signal(str, int, int)  # account_id, win_id, pid
    log_received = Signal(str, str, int)    # account_id, line, approved_count
    ai_request_received = Signal(dict)      # ai_generate_request payload
    exited = Signal(str, int)               # account_id, returncode

    def __init__(self, account: MuseAccountProfile, base_dir: str, embed_mode: str, pane_index: int):
        super().__init__()
        self.account = account
        self.base_dir = base_dir
        self.embed_mode = embed_mode
        self.pane_index = pane_index
        self.relay: Optional[LocalAuthProxyRelay] = None
        self.proxy_port: int = 0
        self.proc: Optional[subprocess.Popen] = None
        self._reader_thread: Optional[threading.Thread] = None
        self.container_widget: Optional[QWidget] = None
        self.attached_tid_pair: Optional[tuple] = None

    def start(self) -> None:
        if self.account.proxy is not None:
            self.relay = LocalAuthProxyRelay(self.account.proxy)
            self.proxy_port = self.relay.start()

        worker_script = os.path.join(self.base_dir, "muse_core", "isolated_pane_worker.py")
        cmd = [
            _resolve_worker_python_exe(),
            worker_script,
            "--base-dir",
            self.base_dir,
            "--account-json",
            json.dumps(self.account.to_dict(), ensure_ascii=False),
            "--proxy-port",
            str(self.proxy_port),
            "--embed-mode",
            self.embed_mode,
            "--pane-index",
            str(self.pane_index),
        ]

        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if sys.platform == "win32" else 0
        child_env = os.environ.copy()
        child_env["PYTHONIOENCODING"] = "utf-8"
        child_env["PYTHONUTF8"] = "1"
        child_env.setdefault("QTWEBENGINE_DISABLE_SANDBOX", "1")
        self.proc = subprocess.Popen(
            cmd,
            cwd=self.base_dir,
            env=child_env,
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            bufsize=1,
            creationflags=creation_flags,
        )
        _assign_proc_to_windows_job(self.proc)

        self._reader_thread = threading.Thread(
            target=self._read_stdout_loop,
            name=f"IPC-{self.account.account_id}",
            daemon=True,
        )
        self._reader_thread.start()

    def _read_stdout_loop(self) -> None:
        if not self.proc or not self.proc.stdout:
            return
        for raw_line in self.proc.stdout:
            line = raw_line.strip()
            if not line:
                continue
            if line.startswith("{"):
                try:
                    msg = json.loads(line)
                    ev = msg.get("event")
                    if ev == "ready":
                        self.ready_received.emit(
                            self.account.account_id,
                            int(msg.get("win_id") or 0),
                            int(msg.get("pid") or 0),
                        )
                        continue
                    if ev == "log":
                        self.log_received.emit(
                            self.account.account_id,
                            str(msg.get("line") or ""),
                            int(msg.get("approved_count") or 0),
                        )
                        continue
                    if ev == "ai_generate_request":
                        self.ai_request_received.emit(msg)
                        continue
                except Exception:
                    pass
            # Chromium内部ログなどのうちエラー系のみ表示
            if "ERROR" in line or "Traceback" in line or "Exception" in line:
                ts = datetime.now().strftime("%H:%M:%S")
                self.log_received.emit(
                    self.account.account_id,
                    f"[{ts}] [WORKER:@{self.account.account_id}] {line}",
                    -1,
                )

        rc = self.proc.wait()
        self.exited.emit(self.account.account_id, rc)

    def send_command(self, payload: Dict[str, Any]) -> None:
        if not self.proc or self.proc.poll() is not None or not self.proc.stdin:
            return
        try:
            self.proc.stdin.write(json.dumps(payload, ensure_ascii=False) + "\n")
            self.proc.stdin.flush()
        except Exception:
            pass

    def request_shutdown(self) -> None:
        try:
            self.send_command({"cmd": "shutdown"})
        except Exception:
            pass
        try:
            if self.proc and self.proc.stdin:
                self.proc.stdin.close()
        except Exception:
            pass

    def wait_and_cleanup(self, timeout_sec: float = 5.0) -> None:
        if self.proc and self.proc.poll() is None:
            try:
                self.proc.wait(timeout=timeout_sec)
            except Exception:
                _kill_process_tree(self.proc)
                try:
                    self.proc.wait(timeout=2.0)
                except Exception:
                    pass
        if self.relay:
            self.relay.stop()
            self.relay = None

    def stop(self) -> None:
        self.request_shutdown()
        self.wait_and_cleanup(timeout_sec=5.0)


class MuseConfigEditorDialog(QDialog):
    """muse_config.json をGUI上から直接編集・保存できるダイアログ"""

    def __init__(self, base_dir: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.base_dir = base_dir
        self.setWindowTitle("muse_config.json 設定エディタ (URL / 承認DOM / Excel自動送信)")
        self.resize(760, 620)
        self.setStyleSheet("QDialog { background: #09090b; color: #f4f4f5; }")

        ly = QVBoxLayout(self)
        hint = QLabel(
            "Meta側のUI変更や省トークン送信調整時は urls.muse_url / auto_approve.* / "
            "dispatch.* (プロンプト文面・送信間隔・新規チャット切替・入力欄/送信ボタンセレクタ) "
            "を編集して保存すると、起動中の全ペインへ即時反映されます。"
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #a1a1aa; font-size: 11px;")
        ly.addWidget(hint)

        self.editor = QPlainTextEdit()
        self.editor.setStyleSheet(
            "background: #18181b; color: #e4e4e7; border: 1px solid #3f3f46; "
            "font-family: Consolas, monospace; font-size: 12px;"
        )
        cfg = load_muse_config(base_dir)
        self.editor.setPlainText(json.dumps(cfg, ensure_ascii=False, indent=2))
        ly.addWidget(self.editor, stretch=1)

        btns = QHBoxLayout()
        btn_save = QPushButton("💾 保存して全ペインへ即時反映")
        btn_save.setStyleSheet(
            "background: #059669; color: #fff; padding: 6px 14px; border-radius: 5px; font-weight: bold;"
        )
        btn_save.clicked.connect(self._save)

        btn_cancel = QPushButton("キャンセル")
        btn_cancel.setStyleSheet(
            "background: #27272a; color: #f4f4f5; padding: 6px 14px; border-radius: 5px;"
        )
        btn_cancel.clicked.connect(self.reject)

        btns.addStretch(1)
        btns.addWidget(btn_cancel)
        btns.addWidget(btn_save)
        ly.addLayout(btns)

    def _save(self) -> None:
        try:
            parsed = json.loads(self.editor.toPlainText())
            if not isinstance(parsed, dict):
                raise ValueError("ルートはJSONオブジェクトである必要があります。")
            save_muse_config(self.base_dir, parsed)
            self.accept()
        except Exception as exc:
            QMessageBox.critical(self, "JSON構文エラー", f"保存に失敗しました:\n{exc}")


class MuseSafetySettingsDialog(QDialog):
    """
    Museモニター専用の運用設定ダイアログ（ゼロ追加トークン設計）
    - タブ1: 自動削除設定（左ペインThreads直接削除・Excel『自動削除設定』シート連携）
    - タブ2: AI出力NG語句（Muse送信前にPC側で検証・再生成/スキップ）
    - タブ3: スキップ・再試行設定（再試行0回既定で追加トークン0・連続エラー保護）
    - タブ4: 詳細JSON (muse_config.json)
    """

    def __init__(
        self,
        base_dir: str,
        accounts: List[MuseAccountProfile],
        parent: Optional[QWidget] = None,
        initial_tab: int = 0,
    ):
        super().__init__(parent)
        self.base_dir = base_dir
        self.accounts = list(accounts or [])
        self.cfg = load_muse_config(base_dir)
        self.setWindowTitle("Muse 運用設定（自動削除 / AI出力NG語句 / スキップ・再試行）")
        self.resize(840, 660)
        self.setStyleSheet(
            "QDialog { background: #09090b; color: #f4f4f5; font-family: 'Segoe UI', 'Meiryo', sans-serif; }"
            "QTabWidget::pane { border: 1px solid #3f3f46; background: #18181b; border-radius: 6px; }"
            "QTabBar::tab { background: #27272a; color: #d4d4d8; padding: 8px 14px; margin-right: 2px; border-top-left-radius: 5px; border-top-right-radius: 5px; font-weight: bold; }"
            "QTabBar::tab:selected { background: #4f46e5; color: #ffffff; }"
            "QGroupBox { border: 1px solid #3f3f46; border-radius: 6px; margin-top: 10px; padding: 10px; font-weight: bold; color: #c4b5fd; }"
            "QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 6px; }"
            "QLabel { color: #e4e4e7; }"
            "QCheckBox { color: #f4f4f5; spacing: 6px; font-weight: bold; }"
            "QSpinBox, QComboBox, QLineEdit { background: #09090b; color: #f4f4f5; border: 1px solid #3f3f46; border-radius: 4px; padding: 4px 8px; }"
            "QPlainTextEdit { background: #09090b; color: #e4e4e7; border: 1px solid #3f3f46; font-family: Consolas, monospace; font-size: 12px; }"
        )

        root_ly = QVBoxLayout(self)
        root_ly.setSpacing(8)

        banner = QLabel(
            "💡 トークン消費0設計: 「自動削除」は左ペインThreads直接操作、「AI出力NG語句」はMuse送信前のPC側チェック、"
            "「スキップ・再試行」は既定0回再試行のため、すべてMuse追加トークン消費0で安全に動作します。"
        )
        banner.setWordWrap(True)
        banner.setStyleSheet(
            "background: #1e1b4b; color: #c7d2fe; border: 1px solid #4338ca; "
            "border-radius: 6px; padding: 8px 10px; font-size: 11px;"
        )
        root_ly.addWidget(banner)

        self.tabs = QTabWidget()
        root_ly.addWidget(self.tabs, stretch=1)

        self._build_auto_delete_tab()
        self._build_ng_filter_tab()
        self._build_skip_retry_tab()
        self._build_resource_safety_tab()
        self._build_apiai_tab()
        self._build_raw_json_tab()
        self.tabs.setCurrentIndex(max(0, min(5, int(initial_tab))))

        btns = QHBoxLayout()
        btn_cancel = QPushButton("キャンセル")
        btn_cancel.setStyleSheet(
            "background: #27272a; color: #f4f4f5; padding: 7px 16px; border-radius: 5px; font-weight: bold;"
        )
        btn_cancel.clicked.connect(self.reject)

        btn_save = QPushButton("💾 運用設定を保存して全ペインへ即時反映")
        btn_save.setStyleSheet(
            "background: #059669; color: #ffffff; padding: 7px 18px; border-radius: 5px; font-weight: bold;"
        )
        btn_save.clicked.connect(self._save_all)

        btns.addStretch(1)
        btns.addWidget(btn_cancel)
        btns.addWidget(btn_save)
        root_ly.addLayout(btns)

    # ---- タブ1: 自動削除設定 ----
    def _build_auto_delete_tab(self) -> None:
        tab = QWidget()
        ly = QVBoxLayout(tab)
        ly.setSpacing(10)
        ad_cfg = self.cfg.get("auto_delete") or {}

        g_master = QGroupBox("全体マスター設定 (muse_config.json)")
        gm_ly = QVBoxLayout(g_master)
        self.chk_ad_master = QCheckBox("左ペイン自動削除を有効にする（マスター ON/OFF）")
        self.chk_ad_master.setChecked(bool(ad_cfg.get("enabled", False)))
        gm_ly.addWidget(self.chk_ad_master)

        row_m = QHBoxLayout()
        self.chk_ad_use_excel = QCheckBox("各アカウントExcelの『自動削除設定』シート・各行『削除時間』を優先参照する")
        self.chk_ad_use_excel.setChecked(bool(ad_cfg.get("use_excel_sheet_rules", True)))
        row_m.addWidget(self.chk_ad_use_excel)
        row_m.addStretch(1)
        row_m.addWidget(QLabel("削除監視間隔(秒):"))
        self.spn_ad_interval = QSpinBox()
        self.spn_ad_interval.setRange(10, 300)
        self.spn_ad_interval.setValue(int(ad_cfg.get("check_interval_sec") or 25))
        row_m.addWidget(self.spn_ad_interval)
        gm_ly.addLayout(row_m)
        ly.addWidget(g_master)

        # アカウント別Excel『自動削除設定』シートの直接編集
        g_excel = QGroupBox("アカウント別 Excel『自動削除設定』シート編集（固定ポスト / AIポスト）")
        ge_ly = QVBoxLayout(g_excel)

        sel_row = QHBoxLayout()
        sel_row.addWidget(QLabel("対象アカウント:"))
        self.cmb_ad_account = QComboBox()
        for acc in self.accounts:
            self.cmb_ad_account.addItem(f"@{acc.account_id}", acc.account_id)
        self.cmb_ad_account.currentIndexChanged.connect(self._load_selected_account_delete_rules)
        sel_row.addWidget(self.cmb_ad_account, stretch=1)

        btn_reload_acc = QPushButton("Excelから再読込")
        btn_reload_acc.setStyleSheet("background: #3f3f46; color: #fff; padding: 5px 10px; border-radius: 4px; font-weight: bold;")
        btn_reload_acc.clicked.connect(self._load_selected_account_delete_rules)
        sel_row.addWidget(btn_reload_acc)
        ge_ly.addLayout(sel_row)

        self.lbl_ad_excel_status = QLabel("")
        self.lbl_ad_excel_status.setStyleSheet("color: #93c5fd; font-size: 11px;")
        ge_ly.addWidget(self.lbl_ad_excel_status)

        grid = QGridLayout()
        grid.setSpacing(6)
        for ci, txt in enumerate(["対象", "ON/OFF", "最小時間", "最大時間", "1回最大件数(0=全件)", "単位"]):
            hl = QLabel(txt)
            hl.setStyleSheet("color: #a1a1aa; font-weight: bold; font-size: 11px;")
            grid.addWidget(hl, 0, ci)

        # 固定ポスト行
        grid.addWidget(QLabel("固定ポスト自動削除"), 1, 0)
        self.chk_ad_fixed_en = QCheckBox("ON")
        self.spn_ad_fixed_min = QSpinBox()
        self.spn_ad_fixed_min.setRange(1, 9999)
        self.spn_ad_fixed_min.setValue(int(ad_cfg.get("fixed_min_minutes") or 30))
        self.spn_ad_fixed_max = QSpinBox()
        self.spn_ad_fixed_max.setRange(1, 9999)
        self.spn_ad_fixed_max.setValue(int(ad_cfg.get("fixed_max_minutes") or 60))
        self.spn_ad_fixed_cnt = QSpinBox()
        self.spn_ad_fixed_cnt.setRange(0, 100)
        self.spn_ad_fixed_cnt.setValue(int(ad_cfg.get("fixed_max_count_per_run") or 0))
        self.cmb_ad_fixed_unit = QComboBox()
        self.cmb_ad_fixed_unit.addItems(["分", "秒", "時間"])
        grid.addWidget(self.chk_ad_fixed_en, 1, 1)
        grid.addWidget(self.spn_ad_fixed_min, 1, 2)
        grid.addWidget(self.spn_ad_fixed_max, 1, 3)
        grid.addWidget(self.spn_ad_fixed_cnt, 1, 4)
        grid.addWidget(self.cmb_ad_fixed_unit, 1, 5)

        # AIポスト行
        grid.addWidget(QLabel("AIポスト自動削除"), 2, 0)
        self.chk_ad_ai_en = QCheckBox("ON")
        self.spn_ad_ai_min = QSpinBox()
        self.spn_ad_ai_min.setRange(1, 9999)
        self.spn_ad_ai_min.setValue(int(ad_cfg.get("ai_min_minutes") or 30))
        self.spn_ad_ai_max = QSpinBox()
        self.spn_ad_ai_max.setRange(1, 9999)
        self.spn_ad_ai_max.setValue(int(ad_cfg.get("ai_max_minutes") or 60))
        self.spn_ad_ai_cnt = QSpinBox()
        self.spn_ad_ai_cnt.setRange(0, 100)
        self.spn_ad_ai_cnt.setValue(int(ad_cfg.get("ai_max_count_per_run") or 0))
        self.cmb_ad_ai_unit = QComboBox()
        self.cmb_ad_ai_unit.addItems(["分", "秒", "時間"])
        grid.addWidget(self.chk_ad_ai_en, 2, 1)
        grid.addWidget(self.spn_ad_ai_min, 2, 2)
        grid.addWidget(self.spn_ad_ai_max, 2, 3)
        grid.addWidget(self.spn_ad_ai_cnt, 2, 4)
        grid.addWidget(self.cmb_ad_ai_unit, 2, 5)
        ge_ly.addLayout(grid)

        excel_btn_row = QHBoxLayout()
        btn_save_one = QPushButton("💾 このアカウントのExcelへ保存")
        btn_save_one.setStyleSheet("background: #0284c7; color: #fff; padding: 6px 12px; border-radius: 4px; font-weight: bold;")
        btn_save_one.clicked.connect(self._save_selected_account_delete_rules)
        btn_save_all_acc = QPushButton("📚 全アカウントのExcelへ一括保存")
        btn_save_all_acc.setStyleSheet("background: #7c3aed; color: #fff; padding: 6px 12px; border-radius: 4px; font-weight: bold;")
        btn_save_all_acc.clicked.connect(self._save_all_accounts_delete_rules)
        excel_btn_row.addWidget(btn_save_one)
        excel_btn_row.addWidget(btn_save_all_acc)
        excel_btn_row.addStretch(1)
        ge_ly.addLayout(excel_btn_row)

        note_ad = QLabel(
            "※ 実行時に『左ペイン自動削除』がONのアカウントは、投稿完了後に指定時間が経過すると自動で左ペインThreads(@アカウント)を開いて対象ポストを削除します。\n"
            "※ 各アカウントExcel (<アカウント名>.xlsx) の『Muse設定』シートの『左ペイン自動削除』をOFFにすると、そのアカウントだけ自動削除を止められます。"
        )
        note_ad.setWordWrap(True)
        note_ad.setStyleSheet("color: #a1a1aa; font-size: 11px;")
        ge_ly.addWidget(note_ad)
        ly.addWidget(g_excel)
        ly.addStretch(1)

        self._load_selected_account_delete_rules()
        self.tabs.addTab(tab, "🗑️ 自動削除設定")

    def _collect_excel_delete_rules_ui(self) -> tuple[Dict[str, Any], Dict[str, Any]]:
        f_min = self.spn_ad_fixed_min.value()
        f_max = max(f_min, self.spn_ad_fixed_max.value())
        a_min = self.spn_ad_ai_min.value()
        a_max = max(a_min, self.spn_ad_ai_max.value())
        fixed_rule = {
            "enabled": self.chk_ad_fixed_en.isChecked(),
            "min_time": f_min,
            "max_time": f_max,
            "max_count_per_run": self.spn_ad_fixed_cnt.value(),
            "unit": self.cmb_ad_fixed_unit.currentText(),
        }
        ai_rule = {
            "enabled": self.chk_ad_ai_en.isChecked(),
            "min_time": a_min,
            "max_time": a_max,
            "max_count_per_run": self.spn_ad_ai_cnt.value(),
            "unit": self.cmb_ad_ai_unit.currentText(),
        }
        return fixed_rule, ai_rule

    def _load_selected_account_delete_rules(self) -> None:
        acc_id = self.cmb_ad_account.currentData()
        ad_cfg = self.cfg.get("auto_delete") or {}
        if not acc_id:
            self.lbl_ad_excel_status.setText("アカウント未登録のため既定設定(muse_config.json)を表示中")
            self.chk_ad_fixed_en.setChecked(bool(ad_cfg.get("fixed_enabled", False)))
            self.chk_ad_ai_en.setChecked(bool(ad_cfg.get("ai_enabled", False)))
            return
        try:
            rules = load_auto_delete_rules_from_excel(self.base_dir, str(acc_id))
            fx = rules["fixed"]
            ai = rules["ai"]
            self.chk_ad_fixed_en.setChecked(bool(fx.get("enabled", False)))
            self.spn_ad_fixed_min.setValue(max(1, int(float(fx.get("min_time") or 30))))
            self.spn_ad_fixed_max.setValue(max(1, int(float(fx.get("max_time") or 60))))
            self.spn_ad_fixed_cnt.setValue(max(0, int(fx.get("max_count_per_run") or 0)))
            self.cmb_ad_fixed_unit.setCurrentText(str(fx.get("unit") or "分"))

            self.chk_ad_ai_en.setChecked(bool(ai.get("enabled", False)))
            self.spn_ad_ai_min.setValue(max(1, int(float(ai.get("min_time") or 30))))
            self.spn_ad_ai_max.setValue(max(1, int(float(ai.get("max_time") or 60))))
            self.spn_ad_ai_cnt.setValue(max(0, int(ai.get("max_count_per_run") or 0)))
            self.cmb_ad_ai_unit.setCurrentText(str(ai.get("unit") or "分"))

            if rules.get("xlsx_path"):
                st = "『自動削除設定』シート読込済" if rules.get("found_sheet") else "シート未作成（保存時に自動追加されます）"
                self.lbl_ad_excel_status.setText(f"ファイル: {os.path.basename(str(rules['xlsx_path']))} ({st})")
            else:
                self.lbl_ad_excel_status.setText(f"⚠️ {acc_id}.xlsx が見つかりません")
        except Exception as exc:
            self.lbl_ad_excel_status.setText(f"読込エラー: {exc}")

    def _save_selected_account_delete_rules(self) -> None:
        acc_id = self.cmb_ad_account.currentData()
        if not acc_id:
            return
        fx, ai = self._collect_excel_delete_rules_ui()
        try:
            ok = save_auto_delete_rules_to_excel(self.base_dir, str(acc_id), fx, ai)
            if ok:
                QMessageBox.information(self, "Excel保存完了", f"@{acc_id} の『自動削除設定』シートへ保存しました。")
                self._load_selected_account_delete_rules()
            else:
                QMessageBox.warning(self, "保存スキップ", f"{acc_id}.xlsx が見つかりません。")
        except Exception as exc:
            QMessageBox.critical(self, "保存エラー", f"Excelへの保存に失敗しました:\n{exc}\n(Excelで開いている場合は閉じてください)")

    def _save_all_accounts_delete_rules(self) -> None:
        if not self.accounts:
            return
        fx, ai = self._collect_excel_delete_rules_ui()
        ok_cnt = 0
        errs: List[str] = []
        for acc in self.accounts:
            try:
                if save_auto_delete_rules_to_excel(self.base_dir, acc.account_id, fx, ai):
                    ok_cnt += 1
            except Exception as exc:
                errs.append(f"@{acc.account_id}: {exc}")
        msg = f"全{len(self.accounts)}件中 {ok_cnt}件のExcel『自動削除設定』シートへ一括保存しました。"
        if errs:
            msg += "\n\n一部エラー:\n" + "\n".join(errs[:5])
        QMessageBox.information(self, "一括保存完了", msg)
        self._load_selected_account_delete_rules()

    # ---- タブ2: AI出力NG語句 ----
    def _build_ng_filter_tab(self) -> None:
        tab = QWidget()
        ly = QVBoxLayout(tab)
        ly.setSpacing(8)
        ng_cfg = self.cfg.get("ai_ng_filter") or {}

        top_chk_row = QHBoxLayout()
        self.chk_ng_enabled = QCheckBox("AI出力NG語句フィルタを有効にする（Muse送信前にPC側で検証・トークン消費0）")
        self.chk_ng_enabled.setChecked(bool(ng_cfg.get("enabled", True)))
        top_chk_row.addWidget(self.chk_ng_enabled)
        top_chk_row.addStretch(1)
        ly.addLayout(top_chk_row)

        self.chk_ng_use_excel = QCheckBox("各アカウントExcelの『Muse設定AI出力NG語句』シートを優先参照する（1=ONの語句のみ判定）")
        self.chk_ng_use_excel.setChecked(bool(ng_cfg.get("use_excel_sheet_rules", True)))
        ly.addWidget(self.chk_ng_use_excel)

        form = QFormLayout()
        self.cmb_ng_action = QComboBox()
        self.cmb_ng_action.addItem("別AIで自動再生成 → ダメならスキップ (推奨)", "retry_ai_then_skip")
        self.cmb_ng_action.addItem("即スキップ（再生成しない）", "skip")
        cur_act = str(ng_cfg.get("action_on_hit") or "retry_ai_then_skip")
        idx_act = self.cmb_ng_action.findData(cur_act)
        if idx_act >= 0:
            self.cmb_ng_action.setCurrentIndex(idx_act)
        form.addRow("NG検知時の動作:", self.cmb_ng_action)

        row_nums = QHBoxLayout()
        self.spn_ng_retries = QSpinBox()
        self.spn_ng_retries.setRange(0, 5)
        self.spn_ng_retries.setValue(int(ng_cfg.get("max_ai_regenerate_retries", 2)))
        self.spn_ng_min_len = QSpinBox()
        self.spn_ng_min_len.setRange(0, 500)
        self.spn_ng_min_len.setValue(int(ng_cfg.get("min_length", 10)))
        self.spn_ng_max_len = QSpinBox()
        self.spn_ng_max_len.setRange(0, 2000)
        self.spn_ng_max_len.setValue(int(ng_cfg.get("max_length", 500)))
        row_nums.addWidget(QLabel("外部AI再生成の上限回数:"))
        row_nums.addWidget(self.spn_ng_retries)
        row_nums.addSpacing(14)
        row_nums.addWidget(QLabel("最小文字数:"))
        row_nums.addWidget(self.spn_ng_min_len)
        row_nums.addSpacing(14)
        row_nums.addWidget(QLabel("最大文字数(0=無制限):"))
        row_nums.addWidget(self.spn_ng_max_len)
        row_nums.addStretch(1)
        form.addRow("検証条件:", row_nums)
        ly.addLayout(form)

        # アカウントExcel『Muse設定AI出力NG語句』シート切替バー
        acc_row = QHBoxLayout()
        acc_row.addWidget(QLabel("Excel対象アカウント:"))
        self.cmb_ng_account = QComboBox()
        for acc in self.accounts:
            self.cmb_ng_account.addItem(f"@{acc.account_id}", acc.account_id)
        self.cmb_ng_account.currentIndexChanged.connect(self._load_selected_account_ng_rows)
        acc_row.addWidget(self.cmb_ng_account, stretch=1)

        btn_reload_ng = QPushButton("Excelから再読込")
        btn_reload_ng.setStyleSheet("background: #3f3f46; color: #fff; padding: 4px 10px; border-radius: 4px; font-weight: bold; font-size: 11px;")
        btn_reload_ng.clicked.connect(self._load_selected_account_ng_rows)
        acc_row.addWidget(btn_reload_ng)

        btn_add_ng = QPushButton("➕ 行追加")
        btn_add_ng.setStyleSheet("background: #0f766e; color: #fff; padding: 4px 10px; border-radius: 4px; font-weight: bold; font-size: 11px;")
        btn_add_ng.clicked.connect(self._add_ng_table_row)
        acc_row.addWidget(btn_add_ng)

        btn_del_ng = QPushButton("🗑️ 選択行削除")
        btn_del_ng.setStyleSheet("background: #991b1b; color: #fff; padding: 4px 10px; border-radius: 4px; font-weight: bold; font-size: 11px;")
        btn_del_ng.clicked.connect(self._delete_selected_ng_rows)
        acc_row.addWidget(btn_del_ng)

        btn_reset_ng = QPushButton("既定11件に戻す")
        btn_reset_ng.setStyleSheet("background: #3f3f46; color: #fff; padding: 4px 10px; border-radius: 4px; font-size: 11px;")
        btn_reset_ng.clicked.connect(self._reset_default_ng_phrases)
        acc_row.addWidget(btn_reset_ng)
        ly.addLayout(acc_row)

        self.lbl_ng_excel_status = QLabel("")
        self.lbl_ng_excel_status.setStyleSheet("color: #fca5a5; font-size: 11px;")
        ly.addWidget(self.lbl_ng_excel_status)

        # 画像準拠3列テーブル (暗赤ヘッダー #8B1A1A / A・B列薄ピンク #FFF5F5 / C列白 #FFFFFF)
        self.tbl_ng_phrases = QTableWidget(0, 3)
        self.tbl_ng_phrases.setHorizontalHeaderLabels([
            "NG語句 (AI出力に含まれたらスキップ)",
            "有効(1=ON/0=OFF)",
            "メモ・備考",
        ])
        self.tbl_ng_phrases.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tbl_ng_phrases.verticalHeader().setVisible(False)
        self.tbl_ng_phrases.setAlternatingRowColors(False)
        self.tbl_ng_phrases.setStyleSheet(
            "QTableWidget { background: #ffffff; color: #0f172a; gridline-color: #cbd5e1; border: 1px solid #475569; font-size: 12px; }"
            "QTableWidget::item { padding: 4px 6px; }"
            "QTableWidget::item:selected { background: #fee2e2; color: #0f172a; }"
            "QHeaderView::section { background: #8B1A1A; color: #ffffff; font-weight: bold; padding: 7px 8px; border: 1px solid #6b1111; font-size: 12px; }"
        )
        hdr = self.tbl_ng_phrases.horizontalHeader()
        hdr.setSectionResizeMode(0, QHeaderView.Stretch)
        hdr.setSectionResizeMode(1, QHeaderView.Fixed)
        hdr.setSectionResizeMode(2, QHeaderView.Stretch)
        self.tbl_ng_phrases.setColumnWidth(1, 145)
        ly.addWidget(self.tbl_ng_phrases, stretch=1)

        excel_ng_btns = QHBoxLayout()
        btn_save_ng_one = QPushButton("💾 このアカウントのExcel『Muse設定AI出力NG語句』へ保存")
        btn_save_ng_one.setStyleSheet("background: #8B1A1A; color: #fff; padding: 6px 12px; border-radius: 5px; font-weight: bold;")
        btn_save_ng_one.clicked.connect(self._save_selected_account_ng_rows)

        btn_save_ng_all = QPushButton("📚 全アカウントのExcel『Muse設定AI出力NG語句』へ一括保存")
        btn_save_ng_all.setStyleSheet("background: #4f46e5; color: #fff; padding: 6px 12px; border-radius: 5px; font-weight: bold;")
        btn_save_ng_all.clicked.connect(self._save_all_accounts_ng_rows)

        excel_ng_btns.addWidget(btn_save_ng_one)
        excel_ng_btns.addWidget(btn_save_ng_all)
        excel_ng_btns.addStretch(1)
        ly.addLayout(excel_ng_btns)

        note_ng = QLabel(
            "※ 各行で『1=ON / 0=OFF』を個別に切り替えられます。既存ツール用の『AI出力NG語句』とは分離され、Museモニター専用の『Muse設定AI出力NG語句』シートへ保存・反映されます。"
        )
        note_ng.setWordWrap(True)
        note_ng.setStyleSheet("color: #a1a1aa; font-size: 11px;")
        ly.addWidget(note_ng)

        self.tabs.addTab(tab, "🚫 AI出力NG語句")
        self._load_selected_account_ng_rows()

    def _make_ng_toggle_combo(self, enabled: bool) -> QComboBox:
        cmb = QComboBox()
        cmb.addItem("1=ON", True)
        cmb.addItem("0=OFF", False)
        cmb.setCurrentIndex(0 if enabled else 1)

        def _apply_style() -> None:
            is_on = bool(cmb.currentData())
            if is_on:
                cmb.setStyleSheet(
                    "QComboBox { background: #FFF5F5; color: #111827; font-weight: bold; border: none; padding: 2px 8px; }"
                    "QComboBox QAbstractItemView { background: #ffffff; color: #111827; selection-background-color: #fee2e2; }"
                )
            else:
                cmb.setStyleSheet(
                    "QComboBox { background: #F1F5F9; color: #64748B; font-weight: bold; border: none; padding: 2px 8px; }"
                    "QComboBox QAbstractItemView { background: #ffffff; color: #111827; selection-background-color: #e2e8f0; }"
                )

        cmb.currentIndexChanged.connect(lambda _idx: _apply_style())
        _apply_style()
        return cmb

    def _append_ng_row_to_table(self, phrase: str = "", enabled: bool = True, memo: str = "") -> None:
        r = self.tbl_ng_phrases.rowCount()
        self.tbl_ng_phrases.insertRow(r)
        self.tbl_ng_phrases.setRowHeight(r, 30)

        bold_font = QFont()
        bold_font.setBold(True)

        item_phrase = QTableWidgetItem(str(phrase or ""))
        item_phrase.setBackground(QColor("#FFF5F5"))
        item_phrase.setForeground(QColor("#111827"))
        item_phrase.setFont(bold_font)
        self.tbl_ng_phrases.setItem(r, 0, item_phrase)

        cmb = self._make_ng_toggle_combo(bool(enabled))
        self.tbl_ng_phrases.setCellWidget(r, 1, cmb)

        item_memo = QTableWidgetItem(str(memo or ""))
        item_memo.setBackground(QColor("#FFFFFF"))
        item_memo.setForeground(QColor("#1F2937"))
        self.tbl_ng_phrases.setItem(r, 2, item_memo)

    def _populate_ng_table(self, entries: List[Dict[str, Any]]) -> None:
        self.tbl_ng_phrases.setRowCount(0)
        for ent in entries:
            if not isinstance(ent, dict):
                continue
            self._append_ng_row_to_table(
                phrase=str(ent.get("phrase") or ""),
                enabled=bool(ent.get("enabled", True)),
                memo=str(ent.get("memo") or ""),
            )

    def _collect_ng_table_entries(self) -> List[Dict[str, Any]]:
        out: List[Dict[str, Any]] = []
        for r in range(self.tbl_ng_phrases.rowCount()):
            it_p = self.tbl_ng_phrases.item(r, 0)
            it_m = self.tbl_ng_phrases.item(r, 2)
            w_t = self.tbl_ng_phrases.cellWidget(r, 1)
            phrase = it_p.text().strip() if it_p is not None else ""
            if not phrase:
                continue
            enabled = bool(w_t.currentData()) if isinstance(w_t, QComboBox) else True
            memo = it_m.text().strip() if it_m is not None else ""
            out.append({"phrase": phrase, "enabled": enabled, "memo": memo})
        return out

    def _get_config_default_ng_entries(self) -> List[Dict[str, Any]]:
        ng_cfg = self.cfg.get("ai_ng_filter") or {}
        if isinstance(ng_cfg.get("ng_entries"), list) and ng_cfg.get("ng_entries"):
            return [dict(x) for x in ng_cfg["ng_entries"] if isinstance(x, dict)]
        if isinstance(ng_cfg.get("ng_phrases"), list) and ng_cfg.get("ng_phrases"):
            return [{"phrase": str(p), "enabled": True, "memo": ""} for p in ng_cfg["ng_phrases"] if str(p).strip()]
        return [
            {
                "phrase": str(row.get("phrase") or ""),
                "enabled": bool(row.get("enabled", True)),
                "memo": str(row.get("memo") or ""),
            }
            for row in DEFAULT_AI_NG_ROWS
            if isinstance(row, dict)
        ]

    def _load_selected_account_ng_rows(self) -> None:
        acc_id = self.cmb_ng_account.currentData() if hasattr(self, "cmb_ng_account") else None
        if not acc_id:
            entries = self._get_config_default_ng_entries()
            self._populate_ng_table(entries)
            self.lbl_ng_excel_status.setText("アカウント未登録のため muse_config.json の共通リストを表示しています。")
            return
        data = load_ai_ng_rows_from_excel(self.base_dir, str(acc_id))
        if data.get("found_sheet") and isinstance(data.get("entries"), list) and data["entries"]:
            self._populate_ng_table(data["entries"])
            on_cnt = len(data.get("active_phrases") or [])
            total_cnt = len(data["entries"])
            sh_label = str(data.get("sheet_name") or "Muse設定AI出力NG語句")
            self.lbl_ng_excel_status.setText(
                f"読込元: {os.path.basename(data['xlsx_path'])}『{sh_label}』シート（有効 {on_cnt}/{total_cnt}件）"
            )
        else:
            entries = self._get_config_default_ng_entries()
            self._populate_ng_table(entries)
            if data.get("xlsx_path"):
                self.lbl_ng_excel_status.setText(
                    f"{os.path.basename(data['xlsx_path'])} に『Muse設定AI出力NG語句』シートが無いため既定リストを表示中（保存で自動作成されます）"
                )
            else:
                self.lbl_ng_excel_status.setText(
                    f"@{acc_id}.xlsx が未検出のため共通リストを表示中"
                )

    def _add_ng_table_row(self) -> None:
        self._append_ng_row_to_table(phrase="", enabled=True, memo="")
        last_r = self.tbl_ng_phrases.rowCount() - 1
        if last_r >= 0:
            self.tbl_ng_phrases.setCurrentCell(last_r, 0)
            self.tbl_ng_phrases.editItem(self.tbl_ng_phrases.item(last_r, 0))

    def _delete_selected_ng_rows(self) -> None:
        rows = sorted({idx.row() for idx in self.tbl_ng_phrases.selectedIndexes()}, reverse=True)
        for r in rows:
            self.tbl_ng_phrases.removeRow(r)

    def _reset_default_ng_phrases(self) -> None:
        entries = [
            {
                "phrase": str(row.get("phrase") or ""),
                "enabled": bool(row.get("enabled", True)),
                "memo": str(row.get("memo") or ""),
            }
            for row in DEFAULT_AI_NG_ROWS
            if isinstance(row, dict)
        ]
        self._populate_ng_table(entries)

    def _save_selected_account_ng_rows(self) -> None:
        acc_id = self.cmb_ng_account.currentData()
        if not acc_id:
            QMessageBox.warning(self, "対象なし", "保存対象のアカウントがありません。")
            return
        entries = self._collect_ng_table_entries()
        try:
            ok = save_ai_ng_rows_to_excel(self.base_dir, str(acc_id), entries)
            if ok:
                QMessageBox.information(
                    self,
                    "Excel保存完了",
                    f"@{acc_id}.xlsx の『Muse設定AI出力NG語句』シートへ {len(entries)}件を保存しました。",
                )
                self._load_selected_account_ng_rows()
            else:
                QMessageBox.warning(self, "保存失敗", f"@{acc_id}.xlsx が見つかりませんでした。")
        except Exception as exc:
            QMessageBox.critical(self, "保存エラー", f"Excelへの保存に失敗しました:\n{exc}\n(Excelで開いている場合は閉じてください)")

    def _save_all_accounts_ng_rows(self) -> None:
        if not self.accounts:
            return
        entries = self._collect_ng_table_entries()
        ok_cnt = 0
        errs: List[str] = []
        for acc in self.accounts:
            try:
                if save_ai_ng_rows_to_excel(self.base_dir, acc.account_id, entries):
                    ok_cnt += 1
            except Exception as exc:
                errs.append(f"@{acc.account_id}: {exc}")
        msg = f"全{len(self.accounts)}件中 {ok_cnt}件のExcel『Muse設定AI出力NG語句』シートへ一括保存しました（{len(entries)}件）。"
        if errs:
            msg += "\n\n一部エラー:\n" + "\n".join(errs[:5])
        QMessageBox.information(self, "一括保存完了", msg)
        self._load_selected_account_ng_rows()

    # ---- タブ3: スキップ・再試行設定 ----
    def _build_skip_retry_tab(self) -> None:
        tab = QWidget()
        ly = QVBoxLayout(tab)
        ly.setSpacing(10)
        sr_cfg = self.cfg.get("skip_retry") or {}

        self.chk_sr_enabled = QCheckBox("スキップ・再試行制御を有効にする（ON/OFF）")
        self.chk_sr_enabled.setChecked(bool(sr_cfg.get("enabled", True)))
        ly.addWidget(self.chk_sr_enabled)

        g_retry = QGroupBox("失敗時の再試行・スキップ動作")
        gr_form = QFormLayout(g_retry)

        self.spn_sr_max_retries = QSpinBox()
        self.spn_sr_max_retries.setRange(0, 3)
        self.spn_sr_max_retries.setValue(int(sr_cfg.get("max_retries_per_post", 0)))
        gr_form.addRow("1ポストあたりの最大再試行回数 (0=追加Museトークン消費0):", self.spn_sr_max_retries)

        self.spn_sr_wait_sec = QSpinBox()
        self.spn_sr_wait_sec.setRange(5, 600)
        self.spn_sr_wait_sec.setValue(int(sr_cfg.get("retry_wait_sec", 45)))
        gr_form.addRow("再試行までの待機秒数:", self.spn_sr_wait_sec)

        self.chk_sr_skip_on_err = QCheckBox("再試行上限を超えたら該当ポストをスキップして次の待機サイクルへ進む")
        self.chk_sr_skip_on_err.setChecked(bool(sr_cfg.get("skip_on_error", True)))
        gr_form.addRow("", self.chk_sr_skip_on_err)

        self.chk_sr_mark_excel = QCheckBox("スキップした固定ポストのExcelステータスに『スキップ』を書き込む（OFFなら未投稿のまま維持）")
        self.chk_sr_mark_excel.setChecked(bool(sr_cfg.get("mark_excel_skipped_on_fail", False)))
        gr_form.addRow("", self.chk_sr_mark_excel)
        ly.addWidget(g_retry)

        g_guard = QGroupBox("連続エラー保護（アカウント安全ガード）")
        gg_form = QFormLayout(g_guard)

        self.spn_sr_max_consec = QSpinBox()
        self.spn_sr_max_consec.setRange(1, 20)
        self.spn_sr_max_consec.setValue(int(sr_cfg.get("max_consecutive_errors", 3)))
        gg_form.addRow("連続エラー保護を発動する回数:", self.spn_sr_max_consec)

        self.spn_sr_cool_min = QSpinBox()
        self.spn_sr_cool_min.setRange(1, 240)
        self.spn_sr_cool_min.setValue(int(sr_cfg.get("cooldown_on_consecutive_errors_min", 30)))
        gg_form.addRow("連続エラー時の自動クールダウン休止時間 (分):", self.spn_sr_cool_min)

        self.chk_sr_pause = QCheckBox("連続エラー上限に達したら、そのペインの自動送信を完全停止(OFF)する")
        self.chk_sr_pause.setChecked(bool(sr_cfg.get("pause_dispatch_on_consecutive_errors", False)))
        gg_form.addRow("", self.chk_sr_pause)
        ly.addWidget(g_guard)
        ly.addStretch(1)

        self.tabs.addTab(tab, "⏭️ スキップ・再試行設定")

    # ---- タブ4: 省メモリ・検知保護・省トークン ----
    def _build_resource_safety_tab(self) -> None:
        tab = QWidget()
        ly = QVBoxLayout(tab)
        ly.setSpacing(10)
        aiw_cfg = self.cfg.get("ai_window") or {}
        res_cfg = self.cfg.get("resource") or {}
        safe_cfg = self.cfg.get("safety") or {}
        disp_cfg = self.cfg.get("dispatch") or {}

        g_aiw = QGroupBox("🤖 AI専用ウィンドウ 自動終了・自動再起動")
        ga_form = QFormLayout(g_aiw)
        self.chk_aiw_auto_close = QCheckBox("AI生成完了後にAI専用ウィンドウを自動で閉じる（次回実行時に自動再起動・Cookie維持）")
        self.chk_aiw_auto_close.setChecked(bool(aiw_cfg.get("auto_close_after_finish", True)))
        ga_form.addRow("", self.chk_aiw_auto_close)

        self.spn_aiw_delay = QSpinBox()
        self.spn_aiw_delay.setRange(1, 60)
        self.spn_aiw_delay.setValue(int(aiw_cfg.get("auto_close_delay_sec", 3) or 3))
        ga_form.addRow("完了後に自動で閉じるまでの待機秒数:", self.spn_aiw_delay)
        ly.addWidget(g_aiw)

        g_res = QGroupBox("💤 Museモニター待機中スリープ（省メモリ・省CPU軽量化）")
        gr_form = QFormLayout(g_res)
        self.chk_res_idle_sleep = QCheckBox(
            "長い待機時間中にMuseページを解放してスリープする（Cookie維持・送信前に自動復帰）"
        )
        self.chk_res_idle_sleep.setChecked(bool(res_cfg.get("idle_sleep_enabled", True)))
        gr_form.addRow("", self.chk_res_idle_sleep)

        self.spn_res_min_wait = QSpinBox()
        self.spn_res_min_wait.setRange(45, 3600)
        self.spn_res_min_wait.setValue(int(res_cfg.get("idle_sleep_min_wait_sec", 90) or 90))
        gr_form.addRow("スリープへ移行する最小残り待機秒数:", self.spn_res_min_wait)

        self.spn_res_wake_before = QSpinBox()
        self.spn_res_wake_before.setRange(15, 180)
        self.spn_res_wake_before.setValue(int(res_cfg.get("idle_wake_before_sec", 30) or 30))
        gr_form.addRow("次回送信の何秒前に自動復帰(再読込)するか:", self.spn_res_wake_before)
        ly.addWidget(g_res)

        g_safe = QGroupBox("🚨 人間確認・電話番号認証・アカウント停止 セーフガード")
        gs_form = QFormLayout(g_safe)
        self.chk_safe_watch = QCheckBox("Muse / Threads / 認証ポップアップ画面で人間確認・電話番号認証・停止画面を自動監視する")
        self.chk_safe_watch.setChecked(bool(safe_cfg.get("checkpoint_watch_enabled", True)))
        gs_form.addRow("", self.chk_safe_watch)

        self.chk_safe_pause_cp = QCheckBox("人間確認/電話番号認証を検出したら、そのアカウントのみ自動停止する（連続リトライによる凍結悪化防止）")
        self.chk_safe_pause_cp.setChecked(bool(safe_cfg.get("pause_on_checkpoint", True)))
        gs_form.addRow("", self.chk_safe_pause_cp)

        self.chk_safe_pause_sus = QCheckBox("アカウント停止画面を検出したら、そのアカウントのみ自動停止する")
        self.chk_safe_pause_sus.setChecked(bool(safe_cfg.get("pause_on_suspended", True)))
        gs_form.addRow("", self.chk_safe_pause_sus)
        ly.addWidget(g_safe)

        g_tok = QGroupBox("🪙 Muse送信プロンプト（さらなる省トークン化）")
        gt_ly = QVBoxLayout(g_tok)
        self.txt_prompt_tmpl = QPlainTextEdit()
        self.txt_prompt_tmpl.setFixedHeight(68)
        self.txt_prompt_tmpl.setPlainText(
            str(disp_cfg.get("prompt_template") or "以下の文章を一切改変せず、そのままThreadsに投稿してください。\n\n{text}")
        )
        gt_ly.addWidget(self.txt_prompt_tmpl)

        preset_row = QHBoxLayout()
        btn_ultra_short = QPushButton("🪙 極短・返信「OK」のみテンプレをセット（入力＋出力トークン削減）")
        btn_ultra_short.setStyleSheet(
            "background: #0f766e; color: #fff; padding: 5px 10px; border-radius: 4px; font-weight: bold;"
        )
        btn_ultra_short.clicked.connect(
            lambda: self.txt_prompt_tmpl.setPlainText("そのままThreads投稿。返信は「OK」のみ:\n\n{text}")
        )
        btn_std_tmpl = QPushButton("標準テンプレに戻す")
        btn_std_tmpl.setStyleSheet(
            "background: #3f3f46; color: #fff; padding: 5px 10px; border-radius: 4px; font-weight: bold;"
        )
        btn_std_tmpl.clicked.connect(
            lambda: self.txt_prompt_tmpl.setPlainText("以下の文章を一切改変せず、そのままThreadsに投稿してください。\n\n{text}")
        )
        preset_row.addWidget(btn_ultra_short)
        preset_row.addWidget(btn_std_tmpl)
        preset_row.addStretch(1)
        gt_ly.addLayout(preset_row)
        ly.addWidget(g_tok)

        ly.addStretch(1)
        self.tabs.addTab(tab, "⚡ 省メモリ・検知保護・省トークン")

    # ---- タブ5: APIAI (Threads公式API × AI生成) ----
    def _build_apiai_tab(self) -> None:
        tab = QWidget()
        ly = QVBoxLayout(tab)
        ly.setSpacing(8)

        info_lbl = QLabel(
            "💡 各アカウントの <アカウント名>.xlsx『APIAI』シートを編集します。"
            "API投稿モードを ON にすると、AI生成した本文を Meta Threads 公式API へ直接投稿します（毎投稿の承認不要・Museトークン0・VPSでも電話番号確認なし）。"
        )
        info_lbl.setWordWrap(True)
        info_lbl.setStyleSheet(
            "background: #042f2e; color: #99f6e4; border: 1px solid #0d9488; "
            "border-radius: 5px; padding: 6px 10px; font-size: 11px;"
        )
        ly.addWidget(info_lbl)

        acc_row = QHBoxLayout()
        acc_row.addWidget(QLabel("対象アカウント:"))
        self.cmb_apiai_account = QComboBox()
        for acc in self.accounts:
            self.cmb_apiai_account.addItem(f"@{acc.account_id}", acc.account_id)
        self.cmb_apiai_account.currentIndexChanged.connect(self._load_selected_account_apiai)
        acc_row.addWidget(self.cmb_apiai_account, stretch=1)

        btn_reload_ap = QPushButton("Excelから再読込")
        btn_reload_ap.setStyleSheet("background: #3f3f46; color: #fff; padding: 4px 10px; border-radius: 4px; font-weight: bold;")
        btn_reload_ap.clicked.connect(self._load_selected_account_apiai)
        acc_row.addWidget(btn_reload_ap)
        ly.addLayout(acc_row)

        self.lbl_apiai_status = QLabel("")
        self.lbl_apiai_status.setStyleSheet("color: #5eead4; font-size: 11px;")
        ly.addWidget(self.lbl_apiai_status)

        self.chk_apiai_enabled = QCheckBox("⚡ API投稿モードを ON にする（Threads公式APIで自動投稿 / OFFなら従来Muse）")
        ly.addWidget(self.chk_apiai_enabled)

        g_cred = QGroupBox("🔑 Meta Threads 公式API 認証情報（APIAIシートへ保存）")
        cf = QFormLayout(g_cred)
        cf.setSpacing(6)
        self.inp_apiai_token = QLineEdit()
        self.inp_apiai_token.setPlaceholderText("THAA... または Graph API Explorer / OAuth で取得したアクセストークン")
        cf.addRow("Threadsアクセストークン:", self.inp_apiai_token)

        row_ids = QHBoxLayout()
        self.inp_apiai_uid = QLineEdit()
        self.inp_apiai_uid.setPlaceholderText("空欄OK（接続テスト/初回投稿時に /me から自動取得）")
        self.inp_apiai_appid = QLineEdit()
        self.inp_apiai_appid.setPlaceholderText("任意: Meta ThreadsアプリID")
        row_ids.addWidget(QLabel("ユーザーID:"))
        row_ids.addWidget(self.inp_apiai_uid, stretch=1)
        row_ids.addWidget(QLabel("アプリID:"))
        row_ids.addWidget(self.inp_apiai_appid, stretch=1)
        cf.addRow("ID設定:", row_ids)

        self.inp_apiai_secret = QLineEdit()
        self.inp_apiai_secret.setEchoMode(QLineEdit.PasswordEchoOnEdit)
        self.inp_apiai_secret.setPlaceholderText("任意: 短期トークン(1時間)を60日長期トークンへ変換する時のみ必要")
        cf.addRow("Threads App Secret:", self.inp_apiai_secret)

        tok_btns = QHBoxLayout()
        btn_exch = QPushButton("🔑 短期→60日長期トークン変換")
        btn_exch.setStyleSheet("background: #b45309; color: #fff; padding: 5px 10px; border-radius: 4px; font-weight: bold;")
        btn_exch.clicked.connect(self._exchange_apiai_token)

        btn_ref = QPushButton("🔄 60日トークン延長リフレッシュ")
        btn_ref.setStyleSheet("background: #0369a1; color: #fff; padding: 5px 10px; border-radius: 4px; font-weight: bold;")
        btn_ref.clicked.connect(self._refresh_apiai_token)

        btn_test = QPushButton("🔌 接続テスト (/me確認)")
        btn_test.setStyleSheet("background: #0f766e; color: #fff; padding: 5px 10px; border-radius: 4px; font-weight: bold;")
        btn_test.clicked.connect(self._test_apiai_connection)

        tok_btns.addWidget(btn_exch)
        tok_btns.addWidget(btn_ref)
        tok_btns.addWidget(btn_test)
        tok_btns.addStretch(1)
        cf.addRow("トークン操作:", tok_btns)
        ly.addWidget(g_cred)

        g_opt = QGroupBox("🤖 AI生成・自動投稿・公式API削除設定")
        of = QFormLayout(g_opt)
        of.setSpacing(6)

        row_src = QHBoxLayout()
        self.cmb_apiai_source = QComboBox()
        self.cmb_apiai_source.addItem("AI優先（推奨: AI生成→未設定なら固定）", "ai_first")
        self.cmb_apiai_source.addItem("固定優先（Muse設定基本→空ならAI）", "fixed_first")
        self.cmb_apiai_source.addItem("AIのみ", "ai_only")
        self.inp_apiai_interval = QLineEdit("60〜180分")
        self.inp_apiai_interval.setFixedWidth(130)
        row_src.addWidget(self.cmb_apiai_source, stretch=1)
        row_src.addWidget(QLabel("待機間隔:"))
        row_src.addWidget(self.inp_apiai_interval)
        of.addRow("投稿ソース / 間隔:", row_src)

        self.inp_apiai_engine = QLineEdit("duckai,gemini,venice,plai,deepai,copilot,pollinations")
        of.addRow("AI生成エンジン:", self.inp_apiai_engine)

        chk_row = QHBoxLayout()
        self.chk_apiai_ai_win = QCheckBox("AI専用ウィンドウ使用")
        self.chk_apiai_ai_win.setChecked(True)
        self.chk_apiai_auto_del = QCheckBox("API自動削除 ON (threads_delete権限)")
        self.chk_apiai_auto_ref = QCheckBox("60日トークン自動更新")
        self.chk_apiai_auto_ref.setChecked(True)
        chk_row.addWidget(self.chk_apiai_ai_win)
        chk_row.addWidget(self.chk_apiai_auto_del)
        chk_row.addWidget(self.chk_apiai_auto_ref)
        chk_row.addStretch(1)
        of.addRow("オプション:", chk_row)

        self.txt_apiai_prompt = QPlainTextEdit()
        self.txt_apiai_prompt.setFixedHeight(62)
        self.txt_apiai_prompt.setPlaceholderText("空欄時は『APIAI』シート内の14項目プロンプト設定（00 導入文〜13 出力ルール / 06順番ループ）を使用します。1枠で自由プロンプトを上書きしたい時のみ記入してください。")
        of.addRow("自由プロンプト上書き:", self.txt_apiai_prompt)
        ly.addWidget(g_opt)

        save_row = QHBoxLayout()
        btn_save_apiai = QPushButton("💾 このアカウントのExcel『APIAI』シートへ保存して反映")
        btn_save_apiai.setStyleSheet("background: #0d9488; color: #fff; padding: 7px 14px; border-radius: 5px; font-weight: bold;")
        btn_save_apiai.clicked.connect(self._save_selected_account_apiai)
        save_row.addWidget(btn_save_apiai)
        save_row.addStretch(1)
        ly.addLayout(save_row)

        self._load_selected_account_apiai()
        self.tabs.addTab(tab, "⚡ APIAI (公式API)")

    def _load_selected_account_apiai(self) -> None:
        acc_id = self.cmb_apiai_account.currentData() if hasattr(self, "cmb_apiai_account") else None
        if not acc_id:
            self.lbl_apiai_status.setText("アカウント未登録です。先にアカウントExcelを作成してください。")
            return
        try:
            d = load_apiai_sheet_settings(self.base_dir, str(acc_id))
            self.chk_apiai_enabled.setChecked(bool(d.get("enabled", False)))
            self.inp_apiai_token.setText(str(d.get("access_token") or ""))
            self.inp_apiai_uid.setText(str(d.get("user_id") or ""))
            self.inp_apiai_appid.setText(str(d.get("app_id") or ""))
            self.inp_apiai_secret.setText(str(d.get("app_secret") or ""))
            idx_s = self.cmb_apiai_source.findData(str(d.get("post_source") or "ai_first"))
            if idx_s >= 0:
                self.cmb_apiai_source.setCurrentIndex(idx_s)
            self.inp_apiai_engine.setText(str(d.get("ai_engine") or "duckai,gemini,venice,plai,deepai,copilot,pollinations"))
            self.inp_apiai_interval.setText(str(d.get("interval_text") or "60〜180分"))
            self.chk_apiai_ai_win.setChecked(bool(d.get("use_ai_window", True)))
            self.chk_apiai_auto_del.setChecked(bool(d.get("auto_delete_enabled", False)))
            self.chk_apiai_auto_ref.setChecked(bool(d.get("auto_refresh_token", True)))
            self.txt_apiai_prompt.setPlainText(str(d.get("custom_prompt") or ""))
            if d.get("xlsx_path"):
                st = "『APIAI』シート読込済" if d.get("found_sheet") else "『APIAI』シート未作成（保存で自動追加されます）"
                self.lbl_apiai_status.setText(f"ファイル: {os.path.basename(str(d['xlsx_path']))} ({st})")
            else:
                self.lbl_apiai_status.setText(f"⚠️ {acc_id}.xlsx が見つかりません")
        except Exception as exc:
            self.lbl_apiai_status.setText(f"読込エラー: {exc}")

    def _test_apiai_connection(self) -> None:
        tok = self.inp_apiai_token.text().strip()
        if not tok:
            QMessageBox.warning(self, "トークン未入力", "先に Threadsアクセストークン を入力してください。")
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            ok, data, err = ThreadsOfficialApiClient.get_me(tok)
        finally:
            QApplication.restoreOverrideCursor()
        if ok and data.get("id"):
            uid = str(data.get("id") or "")
            uname = str(data.get("username") or "")
            if not self.inp_apiai_uid.text().strip():
                self.inp_apiai_uid.setText(uid)
            QMessageBox.information(
                self,
                "接続テスト成功",
                f"✅ Threads公式APIへの接続に成功しました！\n\nユーザー名: @{uname}\nThreadsユーザーID: {uid}\n\n「保存して反映」を押すとExcel『APIAI』シートへ記録されます。",
            )
        else:
            QMessageBox.critical(self, "接続テスト失敗", f"接続に失敗しました:\n{err}")

    def _exchange_apiai_token(self) -> None:
        tok = self.inp_apiai_token.text().strip()
        sec = self.inp_apiai_secret.text().strip()
        if not tok or not sec:
            QMessageBox.warning(
                self,
                "入力不足",
                "短期トークン（1時間）と Threads App Secret の両方を入力してから実行してください。",
            )
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            ok, data, err = ThreadsOfficialApiClient.exchange_short_to_long_token(tok, sec)
        finally:
            QApplication.restoreOverrideCursor()
        if ok and data.get("access_token"):
            new_tok = str(data["access_token"]).strip()
            exp_days = int(int(data.get("expires_in") or 5184000) // 86400)
            self.inp_apiai_token.setText(new_tok)
            QMessageBox.information(
                self,
                "長期トークン変換成功",
                f"✅ 60日長期トークン（残り約{exp_days}日）へ変換し、入力欄へセットしました！\n下の「保存して反映」を押してExcelへ保存してください。",
            )
        else:
            QMessageBox.critical(self, "変換エラー", f"長期トークン変換に失敗しました:\n{err}")

    def _refresh_apiai_token(self) -> None:
        tok = self.inp_apiai_token.text().strip()
        if not tok:
            QMessageBox.warning(self, "トークン未入力", "更新対象の長期アクセストークンを入力してください。")
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            ok, data, err = ThreadsOfficialApiClient.refresh_long_lived_token(tok)
        finally:
            QApplication.restoreOverrideCursor()
        if ok and data.get("access_token"):
            new_tok = str(data["access_token"]).strip()
            exp_days = int(int(data.get("expires_in") or 5184000) // 86400)
            self.inp_apiai_token.setText(new_tok)
            QMessageBox.information(
                self,
                "トークン延長成功",
                f"✅ 60日トークンの有効期限を延長（残り約{exp_days}日）しました！\n下の「保存して反映」を押してExcelへ保存してください。",
            )
        else:
            QMessageBox.critical(self, "更新エラー", f"トークン更新に失敗しました:\n{err}")

    def _save_selected_account_apiai(self) -> None:
        acc_id = self.cmb_apiai_account.currentData()
        if not acc_id:
            return
        updates = {
            "enabled": self.chk_apiai_enabled.isChecked(),
            "access_token": self.inp_apiai_token.text().strip(),
            "user_id": self.inp_apiai_uid.text().strip(),
            "app_id": self.inp_apiai_appid.text().strip(),
            "app_secret": self.inp_apiai_secret.text().strip(),
            "auto_refresh_token": self.chk_apiai_auto_ref.isChecked(),
            "post_source": str(self.cmb_apiai_source.currentData() or "ai_first"),
            "ai_engine": self.inp_apiai_engine.text().strip(),
            "use_ai_window": self.chk_apiai_ai_win.isChecked(),
            "interval_text": self.inp_apiai_interval.text().strip() or "60〜180分",
            "auto_delete_enabled": self.chk_apiai_auto_del.isChecked(),
            "custom_prompt": self.txt_apiai_prompt.toPlainText().strip(),
        }
        try:
            ok = save_apiai_settings_to_excel(self.base_dir, str(acc_id), updates)
            if ok:
                QMessageBox.information(
                    self,
                    "Excel『APIAI』保存完了",
                    f"@{acc_id}.xlsx の『APIAI』シートへ保存しました。\n"
                    "メイン画面の「🔄 設定再読込」（または下部の保存ボタン）で即座にペインへ反映されます。",
                )
                self._load_selected_account_apiai()
            else:
                QMessageBox.warning(self, "保存スキップ", f"{acc_id}.xlsx が見つかりません。")
        except Exception as exc:
            QMessageBox.critical(
                self,
                "保存エラー",
                f"Excel『APIAI』シートへの保存に失敗しました:\n{exc}\n(Excelで開いている場合は閉じてください)",
            )

    # ---- タブ6: 詳細JSON ----
    def _build_raw_json_tab(self) -> None:
        tab = QWidget()
        ly = QVBoxLayout(tab)
        hint = QLabel(
            "muse_config.json の全設定を直接編集したい場合のみ、下の「JSONを直接保存」を使用してください。"
            "（下部の緑ボタンはタブ1〜4の内容を muse_config.json へ保存します）"
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #a1a1aa; font-size: 11px;")
        ly.addWidget(hint)

        self.json_editor = QPlainTextEdit()
        self.json_editor.setPlainText(json.dumps(self.cfg, ensure_ascii=False, indent=2))
        ly.addWidget(self.json_editor, stretch=1)

        row = QHBoxLayout()
        btn_save_json = QPushButton("💾 このJSONを直接保存して反映")
        btn_save_json.setStyleSheet("background: #4f46e5; color: #fff; padding: 6px 14px; border-radius: 5px; font-weight: bold;")
        btn_save_json.clicked.connect(self._save_raw_json)
        row.addStretch(1)
        row.addWidget(btn_save_json)
        ly.addLayout(row)

        self.tabs.addTab(tab, "⚙️ 詳細JSON")

    def _save_raw_json(self) -> None:
        try:
            parsed = json.loads(self.json_editor.toPlainText())
            if not isinstance(parsed, dict):
                raise ValueError("ルートはJSONオブジェクトである必要があります。")
            save_muse_config(self.base_dir, parsed)
            self.accept()
        except Exception as exc:
            QMessageBox.critical(self, "JSON構文エラー", f"保存に失敗しました:\n{exc}")

    def _save_all(self) -> None:
        try:
            cfg = load_muse_config(self.base_dir)
            fx, ai = self._collect_excel_delete_rules_ui()

            ad = cfg.setdefault("auto_delete", {})
            ad["enabled"] = self.chk_ad_master.isChecked()
            ad["use_excel_sheet_rules"] = self.chk_ad_use_excel.isChecked()
            ad["check_interval_sec"] = int(self.spn_ad_interval.value())
            ad["fixed_enabled"] = bool(fx["enabled"])
            ad["fixed_min_minutes"] = int(fx["min_time"])
            ad["fixed_max_minutes"] = int(fx["max_time"])
            ad["fixed_max_count_per_run"] = int(fx["max_count_per_run"])
            ad["ai_enabled"] = bool(ai["enabled"])
            ad["ai_min_minutes"] = int(ai["min_time"])
            ad["ai_max_minutes"] = int(ai["max_time"])
            ad["ai_max_count_per_run"] = int(ai["max_count_per_run"])

            ng_entries = self._collect_ng_table_entries()
            ng = cfg.setdefault("ai_ng_filter", {})
            ng["enabled"] = self.chk_ng_enabled.isChecked()
            ng["use_excel_sheet_rules"] = self.chk_ng_use_excel.isChecked()
            ng["action_on_hit"] = str(self.cmb_ng_action.currentData() or "retry_ai_then_skip")
            ng["max_ai_regenerate_retries"] = int(self.spn_ng_retries.value())
            ng["min_length"] = int(self.spn_ng_min_len.value())
            ng["max_length"] = int(self.spn_ng_max_len.value())
            ng["ng_entries"] = ng_entries
            ng["ng_phrases"] = [e["phrase"] for e in ng_entries if e.get("enabled", True)]

            sr = cfg.setdefault("skip_retry", {})
            sr["enabled"] = self.chk_sr_enabled.isChecked()
            sr["max_retries_per_post"] = int(self.spn_sr_max_retries.value())
            sr["retry_wait_sec"] = int(self.spn_sr_wait_sec.value())
            sr["skip_on_error"] = self.chk_sr_skip_on_err.isChecked()
            sr["mark_excel_skipped_on_fail"] = self.chk_sr_mark_excel.isChecked()
            sr["max_consecutive_errors"] = int(self.spn_sr_max_consec.value())
            sr["cooldown_on_consecutive_errors_min"] = int(self.spn_sr_cool_min.value())
            sr["pause_dispatch_on_consecutive_errors"] = self.chk_sr_pause.isChecked()

            aiw = cfg.setdefault("ai_window", {})
            aiw["auto_close_after_finish"] = self.chk_aiw_auto_close.isChecked()
            aiw["auto_close_delay_sec"] = int(self.spn_aiw_delay.value())

            res = cfg.setdefault("resource", {})
            res["idle_sleep_enabled"] = self.chk_res_idle_sleep.isChecked()
            res["idle_sleep_min_wait_sec"] = int(self.spn_res_min_wait.value())
            res["idle_wake_before_sec"] = int(self.spn_res_wake_before.value())

            sf = cfg.setdefault("safety", {})
            sf["checkpoint_watch_enabled"] = self.chk_safe_watch.isChecked()
            sf["pause_on_checkpoint"] = self.chk_safe_pause_cp.isChecked()
            sf["pause_on_suspended"] = self.chk_safe_pause_sus.isChecked()

            tmpl_txt = self.txt_prompt_tmpl.toPlainText().strip()
            if tmpl_txt and "{text}" in tmpl_txt:
                cfg.setdefault("dispatch", {})["prompt_template"] = tmpl_txt

            save_muse_config(self.base_dir, cfg)
            self.accept()
        except Exception as exc:
            QMessageBox.critical(self, "保存エラー", f"設定の保存に失敗しました:\n{exc}")


class CreateMuseAccountDialog(QDialog):
    """アカウント名から直接 <アカウント名>.xlsx と専用Museペインを作成するダイアログ"""

    def __init__(self, base_dir: str, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.base_dir = base_dir
        self.created_account_id: str = ""
        self.created_proxy: str = ""
        self.created_muse_url: str = ""
        self.created_message: str = ""

        self.setWindowTitle("➕ アカウント名からMuseを作成")
        self.resize(520, 290)
        self.setStyleSheet(
            "QDialog { background: #09090b; color: #f4f4f5; font-family: 'Segoe UI', 'Meiryo', sans-serif; }"
            "QLabel { color: #e4e4e7; }"
            "QLineEdit { background: #18181b; color: #f4f4f5; border: 1px solid #3f3f46; border-radius: 5px; padding: 7px 10px; font-size: 12px; }"
        )

        ly = QVBoxLayout(self)
        ly.setSpacing(10)

        hint = QLabel(
            "アカウント名を入力すると、同じフォルダへ <アカウント名>.xlsx（自動削除設定 / Muse設定基本 / Muse設定AIポスト / Muse設定AI出力NG語句 / Muse設定 / APIAI / APIAI出力NG語句）を"
            "自動作成し、その場で専用ペインを起動します。（既存ツール用シートとは完全分離・アカウント情報.xlsx は不要です）"
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #c4b5fd; font-size: 11px;")
        ly.addWidget(hint)

        form = QFormLayout()
        form.setSpacing(8)
        self.inp_account = QLineEdit()
        self.inp_account.setPlaceholderText("例: tobitaj.yoshi （@なしでも可）")
        form.addRow("アカウント名 (必須):", self.inp_account)

        self.inp_proxy = QLineEdit()
        self.inp_proxy.setPlaceholderText("任意 例: http://user:pass@ip:port または ip:port:user:pass")
        form.addRow("プロキシ (任意):", self.inp_proxy)

        self.inp_muse_url = QLineEdit()
        self.inp_muse_url.setPlaceholderText("任意 空欄時は muse_config.json の既定URL (https://muse.ai/)")
        form.addRow("Muse URL (任意):", self.inp_muse_url)
        ly.addLayout(form)

        ly.addStretch(1)

        btns = QHBoxLayout()
        btn_cancel = QPushButton("キャンセル")
        btn_cancel.setStyleSheet(
            "background: #27272a; color: #f4f4f5; padding: 7px 16px; border-radius: 5px; font-weight: bold;"
        )
        btn_cancel.clicked.connect(self.reject)

        btn_create = QPushButton("✨ Museペイン＆Excelを作成して起動")
        btn_create.setStyleSheet(
            "background: #7c3aed; color: #ffffff; padding: 7px 18px; border-radius: 5px; font-weight: bold;"
        )
        btn_create.clicked.connect(self._create)

        btns.addStretch(1)
        btns.addWidget(btn_cancel)
        btns.addWidget(btn_create)
        ly.addLayout(btns)

    def _create(self) -> None:
        raw_name = self.inp_account.text().strip()
        clean_id = sanitize_account_name(raw_name)
        if not clean_id:
            QMessageBox.warning(self, "入力エラー", "アカウント名を入力してください。")
            self.inp_account.setFocus()
            return
        proxy_val = self.inp_proxy.text().strip()
        muse_url_val = self.inp_muse_url.text().strip()
        if muse_url_val and not muse_url_val.startswith(("http://", "https://")):
            QMessageBox.warning(self, "URLエラー", "Muse URL は http:// または https:// で始めてください。")
            self.inp_muse_url.setFocus()
            return
        try:
            _, _path, msg = create_muse_account_excel(
                self.base_dir,
                clean_id,
                proxy=proxy_val,
                muse_url=muse_url_val,
            )
            self.created_account_id = clean_id
            self.created_proxy = proxy_val
            self.created_muse_url = muse_url_val
            self.created_message = msg
            self.accept()
        except Exception as exc:
            QMessageBox.critical(self, "作成エラー", f"<アカウント名>.xlsx の作成に失敗しました:\n{exc}")


class MuseMonitorMainWindow(QMainWindow):
    def __init__(self, base_dir: str):
        super().__init__()
        self.base_dir = base_dir
        self.cfg = load_muse_config(base_dir)
        self.accounts: List[MuseAccountProfile] = load_accounts_from_excel(base_dir, self.cfg, only_enabled=True)
        self.workers: Dict[str, WorkerProcessHandle] = {}
        self.pane_slots: Dict[str, QFrame] = {}
        self.approved_totals: Dict[str, int] = {}
        self.ai_window: Optional[DedicatedAiWindow] = None
        self._empty_placeholder: Optional[QWidget] = None
        self._shutdown_started: bool = False
        self._shutdown_lock = threading.Lock()

        ui_cfg = self.cfg.get("ui") or {}
        self.embed_mode = str(ui_cfg.get("embed_mode") or "container")
        self.min_pane_w = int(ui_cfg.get("min_pane_width") or 520)
        self.min_pane_h = int(ui_cfg.get("min_pane_height") or 380)

        self.setWindowTitle("ThreadsAutoPoster - Muse マルチプロセス完全分離・自動承認モニター")
        self.resize(int(ui_cfg.get("window_width") or 1600), int(ui_cfg.get("window_height") or 960))
        self.setStyleSheet(
            "QMainWindow { background: #09090b; color: #f4f4f5; font-family: 'Segoe UI', 'Meiryo', sans-serif; }"
            "QLabel { color: #e4e4e7; }"
            "QComboBox { background: #18181b; color: #f4f4f5; border: 1px solid #3f3f46; border-radius: 4px; padding: 4px 8px; }"
            "QComboBox QAbstractItemView { background: #18181b; color: #f4f4f5; selection-background-color: #4f46e5; }"
        )

        self._build_ui()
        self._launch_all_workers()

    def _build_ui(self) -> None:
        root = QWidget()
        root_ly = QVBoxLayout(root)
        root_ly.setContentsMargins(8, 8, 8, 8)
        root_ly.setSpacing(6)

        # 上部ツールバー 1段目: URL・列数・表示モード
        bar1 = QHBoxLayout()
        urls_cfg = self.cfg.get("urls") or {}

        self.muse_url_input = QLineEdit(str(urls_cfg.get("muse_url") or "https://muse.ai/"))
        self.muse_url_input.setPlaceholderText("右ペイン(Muse) 一括遷移URL...")
        self.muse_url_input.setStyleSheet(
            "background: #18181b; color: #f4f4f5; border: 1px solid #3f3f46; padding: 5px 8px; border-radius: 4px;"
        )

        btn_go_muse = self._mk_btn("全Muse移動", "#7c3aed", self._navigate_all_muse)

        self.threads_url_input = QLineEdit(str(urls_cfg.get("threads_url") or "https://www.threads.net/"))
        self.threads_url_input.setPlaceholderText("左ペイン(Threads) 一括遷移URL...")
        self.threads_url_input.setStyleSheet(
            "background: #18181b; color: #f4f4f5; border: 1px solid #3f3f46; padding: 5px 8px; border-radius: 4px;"
        )
        btn_go_threads = self._mk_btn("全Threads移動", "#0284c7", self._navigate_all_threads)

        self.cols_combo = QComboBox()
        self.cols_combo.addItems(["1列表示", "2列表示", "3列表示", "4列表示"])
        default_cols = max(1, min(4, int((self.cfg.get("ui") or {}).get("default_columns") or 2)))
        self.cols_combo.setCurrentIndex(default_cols - 1)
        self.cols_combo.currentIndexChanged.connect(self._relayout_grid)

        bar1.addWidget(QLabel("左(Threads):"))
        bar1.addWidget(self.threads_url_input, stretch=1)
        bar1.addWidget(btn_go_threads)
        bar1.addWidget(QLabel("右(Muse):"))
        bar1.addWidget(self.muse_url_input, stretch=1)
        bar1.addWidget(btn_go_muse)
        bar1.addWidget(self.cols_combo)
        root_ly.addLayout(bar1)

        # 上部ツールバー 2段目: 自動承認・表示モード・設定編集・リロード
        bar2 = QHBoxLayout()
        self.summary_label = QLabel(f"起動アカウント: {len(self.accounts)}件 | 総自動承認: 0件 | 完全マルチプロセス分離")
        self.summary_label.setStyleSheet("color: #34d399; font-weight: bold; font-size: 12px;")

        btn_all_split = self._mk_btn("全ペイン 2分割", "#3f3f46", lambda: self._broadcast({"cmd": "set_view_mode", "mode": "split"}))
        btn_all_muse = self._mk_btn("全ペイン Museのみ", "#3f3f46", lambda: self._broadcast({"cmd": "set_view_mode", "mode": "muse"}))
        btn_all_threads = self._mk_btn("全ペイン Threadsのみ", "#3f3f46", lambda: self._broadcast({"cmd": "set_view_mode", "mode": "threads"}))

        btn_all_on = self._mk_btn("✅ 全自動承認 ON", "#059669", lambda: self._broadcast({"cmd": "set_auto_approve", "enabled": True}))
        btn_all_off = self._mk_btn("⏸ 全自動承認 OFF", "#52525b", lambda: self._broadcast({"cmd": "set_auto_approve", "enabled": False}))
        btn_edit_cfg = self._mk_btn("⚙️ muse_config.json編集", "#4f46e5", self._open_config_editor)
        btn_reload_cfg = self._mk_btn("🔄 設定再読込", "#0f766e", self._reload_config_all)
        btn_reload_pages = self._mk_btn("↻ 全ペイン更新", "#27272a", lambda: self._broadcast({"cmd": "reload"}))

        bar2.addWidget(self.summary_label)
        bar2.addStretch(1)
        bar2.addWidget(btn_all_split)
        bar2.addWidget(btn_all_muse)
        bar2.addWidget(btn_all_threads)
        bar2.addWidget(btn_all_on)
        bar2.addWidget(btn_all_off)
        bar2.addWidget(btn_edit_cfg)
        bar2.addWidget(btn_reload_cfg)
        bar2.addWidget(btn_reload_pages)
        root_ly.addLayout(bar2)

        # 上部ツールバー 3段目: 方法B (既存Excel + AI専用別ウィンドウ -> Muse 省トークン自動送信)
        bar3 = QHBoxLayout()
        dispatch_hint = QLabel("方法B（省トークン）: 固定ポスト or AI専用別ウィンドウで本文生成 → 新規チャットでMuseへ極短送信 → 自動承認")
        dispatch_hint.setStyleSheet("color: #c4b5fd; font-size: 11px;")

        btn_ai_window = self._mk_btn(
            "🤖 AI専用ウィンドウを開く",
            "#0f766e",
            self._open_ai_window,
        )
        btn_dispatch_start = self._mk_btn(
            "▶ 全Excel自動送信 開始",
            "#7c3aed",
            lambda: self._broadcast({"cmd": "set_dispatch", "enabled": True}),
        )
        btn_dispatch_stop = self._mk_btn(
            "⏹ 全自動送信 停止",
            "#52525b",
            lambda: self._broadcast({"cmd": "set_dispatch", "enabled": False}),
        )
        btn_dispatch_once = self._mk_btn(
            "⚡ 全ペイン1件テスト送信",
            "#0284c7",
            lambda: self._broadcast({"cmd": "dispatch_once"}),
        )

        bar3.addWidget(dispatch_hint)
        bar3.addStretch(1)
        bar3.addWidget(btn_ai_window)
        bar3.addWidget(btn_dispatch_once)
        bar3.addWidget(btn_dispatch_start)
        bar3.addWidget(btn_dispatch_stop)
        root_ly.addLayout(bar3)

        # 上部ツールバー 4段目: ゼロトークン運用ガード (自動削除 / AI出力NG語句 / スキップ再試行 のON/OFF即時切替 + Muse用Excel一括対応)
        bar4 = QHBoxLayout()
        guard_lbl = QLabel("🛡️ ゼロトークン運用ガード (ON/OFF切替・Muse追加トークン0):")
        guard_lbl.setStyleSheet("color: #93c5fd; font-size: 11px; font-weight: bold;")

        self.btn_toggle_auto_delete = QPushButton()
        self.btn_toggle_auto_delete.clicked.connect(lambda: self._toggle_safety_feature("auto_delete"))

        self.btn_toggle_ng_filter = QPushButton()
        self.btn_toggle_ng_filter.clicked.connect(lambda: self._toggle_safety_feature("ai_ng_filter"))

        self.btn_toggle_skip_retry = QPushButton()
        self.btn_toggle_skip_retry.clicked.connect(lambda: self._toggle_safety_feature("skip_retry"))

        self.btn_toggle_ai_autoclose = QPushButton()
        self.btn_toggle_ai_autoclose.clicked.connect(lambda: self._toggle_safety_feature("ai_window"))

        self.btn_toggle_idle_sleep = QPushButton()
        self.btn_toggle_idle_sleep.clicked.connect(lambda: self._toggle_safety_feature("resource"))

        btn_create_muse = self._mk_btn(
            "➕ アカウント名からMuse作成",
            "#7c3aed",
            self._open_create_muse_account_dialog,
        )
        btn_apiai_settings = self._mk_btn(
            "⚡ APIAI設定 (公式API)",
            "#0d9488",
            lambda: self._open_safety_settings(initial_tab=4),
        )
        btn_safety_settings = self._mk_btn(
            "🛡️ 運用設定 (省メモリ/保護/NG)",
            "#4338ca",
            lambda: self._open_safety_settings(initial_tab=0),
        )
        btn_upgrade_excel = self._mk_btn(
            "📊 全ExcelへMuse/APIAI追加",
            "#0f766e",
            self._upgrade_excels_for_muse,
        )

        bar4.addWidget(guard_lbl)
        bar4.addWidget(self.btn_toggle_auto_delete)
        bar4.addWidget(self.btn_toggle_ng_filter)
        bar4.addWidget(self.btn_toggle_skip_retry)
        bar4.addWidget(self.btn_toggle_ai_autoclose)
        bar4.addWidget(self.btn_toggle_idle_sleep)
        bar4.addStretch(1)
        bar4.addWidget(btn_create_muse)
        bar4.addWidget(btn_apiai_settings)
        bar4.addWidget(btn_safety_settings)
        bar4.addWidget(btn_upgrade_excel)
        root_ly.addLayout(bar4)
        self._refresh_safety_toggle_buttons()

        # メイングリッド + 下部統合ログ
        splitter = QSplitter(Qt.Vertical)

        self.grid_container = QWidget()
        self.grid_layout = QGridLayout(self.grid_container)
        self.grid_layout.setSpacing(8)
        self.grid_layout.setContentsMargins(2, 2, 2, 2)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setWidget(self.grid_container)
        scroll.setStyleSheet("QScrollArea { border: 1px solid #27272a; background: #09090b; }")

        self.log_box = QPlainTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setMaximumBlockCount(800)
        self.log_box.setStyleSheet(
            "background: #09090b; color: #d4d4d8; border: 1px solid #27272a; "
            "font-family: Consolas, monospace; font-size: 11px;"
        )

        splitter.addWidget(scroll)
        splitter.addWidget(self.log_box)
        splitter.setSizes([720, 180])
        root_ly.addWidget(splitter, stretch=1)

        self.setCentralWidget(root)

    @staticmethod
    def _mk_btn(text: str, bg: str, slot) -> QPushButton:
        b = QPushButton(text)
        b.clicked.connect(slot)
        b.setStyleSheet(
            f"QPushButton {{ background: {bg}; color: #ffffff; border-radius: 5px; "
            "padding: 5px 10px; font-size: 11px; font-weight: bold; }"
            "QPushButton:hover { opacity: 0.9; }"
        )
        return b

    def _append_log(self, text: str) -> None:
        self.log_box.appendPlainText(text)

    def _update_summary_label(self) -> None:
        total = sum(self.approved_totals.values())
        self.summary_label.setText(
            f"起動アカウント: {len(self.accounts)}件 | 総自動承認: {total}件 | 完全マルチプロセス分離"
        )

    def _clear_empty_placeholder(self) -> None:
        if self._empty_placeholder is not None:
            try:
                self.grid_layout.removeWidget(self._empty_placeholder)
                self._empty_placeholder.deleteLater()
            except Exception:
                pass
            self._empty_placeholder = None

    def _launch_single_worker(self, acc: MuseAccountProfile, idx: int) -> None:
        self._clear_empty_placeholder()
        slot = QFrame(self.grid_container)
        slot.setMinimumSize(self.min_pane_w, self.min_pane_h)
        slot.setStyleSheet(
            "QFrame { background: #18181b; border: 1px solid #3f3f46; border-radius: 8px; }"
        )
        slot_ly = QVBoxLayout(slot)
        slot_ly.setContentsMargins(2, 2, 2, 2)

        loading = QLabel(
            f"@{acc.account_id} の分離プロセスを起動中...\n"
            + (f"Proxy: {acc.proxy.display_label}" if acc.proxy else "Direct (プロキシなし)")
        )
        loading.setAlignment(Qt.AlignCenter)
        loading.setStyleSheet("color: #a1a1aa; font-size: 12px; border: none;")
        slot_ly.addWidget(loading)

        self.pane_slots[acc.account_id] = slot
        self.approved_totals[acc.account_id] = 0

        handle = WorkerProcessHandle(acc, self.base_dir, self.embed_mode, idx)
        handle.ready_received.connect(self._on_worker_ready)
        handle.log_received.connect(self._on_worker_log)
        handle.ai_request_received.connect(self._on_worker_ai_request)
        handle.exited.connect(self._on_worker_exited)
        self.workers[acc.account_id] = handle
        handle.start()

        px_info = f"LocalRelay 127.0.0.1:{handle.proxy_port} -> {acc.proxy.display_label}" if acc.proxy else "Direct"
        self._append_log(f"[INFO] 🚀 [@{acc.account_id}] 分離プロセス起動 ({px_info})")

    def _launch_all_workers(self) -> None:
        if not self.accounts:
            self._append_log("[INFO] フォルダ内に <アカウント名>.xlsx が見つかりません。「➕ アカウント名からMuse作成」から追加できます。")
            box = QWidget(self.grid_container)
            bly = QVBoxLayout(box)
            bly.setAlignment(Qt.AlignCenter)
            bly.setSpacing(14)

            empty_lbl = QLabel(
                "まだアカウントExcel (<アカウント名>.xlsx) がありません。\n"
                "下のボタンからアカウント名を入力して Muse を作成・起動してください。\n"
                "（既存の <アカウント名>.xlsx がある場合は同じフォルダへ置いて再起動すると自動読み込みされます）"
            )
            empty_lbl.setAlignment(Qt.AlignCenter)
            empty_lbl.setStyleSheet("color: #f59e0b; font-size: 13px; padding: 12px;")

            btn_add_now = self._mk_btn(
                "➕ アカウント名からMuseを作成して起動",
                "#7c3aed",
                self._open_create_muse_account_dialog,
            )
            btn_add_now.setMinimumHeight(38)

            bly.addWidget(empty_lbl)
            bly.addWidget(btn_add_now, alignment=Qt.AlignCenter)
            self._empty_placeholder = box
            self.grid_layout.addWidget(box, 0, 0)
            self._update_summary_label()
            return

        self._append_log(
            f"[INFO] 読み込み完了: {len(self.accounts)}アカウント (<アカウント名>.xlsx ベース) | 設定: {get_config_path(self.base_dir)}"
        )

        for idx, acc in enumerate(self.accounts):
            self._launch_single_worker(acc, idx)

        self._update_summary_label()
        self._relayout_grid()

    def _relayout_grid(self) -> None:
        cols = self.cols_combo.currentIndex() + 1
        while self.grid_layout.count():
            self.grid_layout.takeAt(0)
        if not self.accounts and self._empty_placeholder is not None:
            self.grid_layout.addWidget(self._empty_placeholder, 0, 0)
            return
        for idx, acc in enumerate(self.accounts):
            slot = self.pane_slots.get(acc.account_id)
            if slot is None:
                continue
            r, c = divmod(idx, cols)
            self.grid_layout.addWidget(slot, r, c)

    def _on_worker_ready(self, account_id: str, win_id: int, pid: int) -> None:
        slot = self.pane_slots.get(account_id)
        handle = self.workers.get(account_id)
        if not slot or not handle:
            return

        self._append_log(f"[SUCCESS] ✅ [@{account_id}] 分離ブラウザ起動完了 (PID={pid}, WinId={win_id})")
        if self.embed_mode != "container" or win_id <= 0:
            return

        try:
            foreign_win = QWindow.fromWinId(win_id)
            container = QWidget.createWindowContainer(foreign_win, slot)
            container.setFocusPolicy(Qt.StrongFocus)
            handle.container_widget = container
            handle.attached_tid_pair = _attach_window_thread_input_win32(int(self.winId()), int(win_id), attach=True)

            ly = slot.layout()
            if ly is not None:
                while ly.count():
                    item = ly.takeAt(0)
                    w = item.widget()
                    if w:
                        w.deleteLater()
                ly.addWidget(container)
        except Exception as exc:
            self._append_log(
                f"[WARN] [@{account_id}] WinId埋込に失敗したため独立ウィンドウで表示します: {exc}"
            )

    def _on_worker_log(self, account_id: str, line: str, approved_count: int) -> None:
        if line:
            self._append_log(line)
        if approved_count >= 0:
            self.approved_totals[account_id] = approved_count
            total = sum(self.approved_totals.values())
            self.summary_label.setText(
                f"起動アカウント: {len(self.accounts)}件 | 総自動承認: {total}件 | 完全マルチプロセス分離"
            )

    def _on_worker_exited(self, account_id: str, returncode: int) -> None:
        self._append_log(f"[WARN] [@{account_id}] 分離プロセスが終了しました (code={returncode})")

    def _broadcast(self, payload: Dict[str, Any]) -> None:
        for h in self.workers.values():
            h.send_command(payload)

    def _navigate_all_muse(self) -> None:
        url = self.muse_url_input.text().strip()
        if url:
            self._broadcast({"cmd": "navigate_muse", "url": url})

    def _navigate_all_threads(self) -> None:
        url = self.threads_url_input.text().strip()
        if url:
            self._broadcast({"cmd": "navigate_threads", "url": url})

    def _reload_config_all(self) -> None:
        self.cfg = load_muse_config(self.base_dir)
        urls_cfg = self.cfg.get("urls") or {}
        if urls_cfg.get("muse_url"):
            self.muse_url_input.setText(str(urls_cfg["muse_url"]))
        if urls_cfg.get("threads_url"):
            self.threads_url_input.setText(str(urls_cfg["threads_url"]))
        if self.ai_window is not None:
            aiw_cfg = self.cfg.get("ai_window") or {}
            self.ai_window.set_auto_close_options(
                bool(aiw_cfg.get("auto_close_after_finish", True)),
                int(aiw_cfg.get("auto_close_delay_sec", 3) or 3),
            )
        self._refresh_safety_toggle_buttons()
        self._broadcast({"cmd": "reload_config"})
        self._append_log("[INFO] 🔄 muse_config.json を再読込し、全ペインへ配信しました。")

    def _style_toggle_btn(self, btn: QPushButton, label: str, enabled: bool) -> None:
        bg = "#059669" if enabled else "#3f3f46"
        border = "#34d399" if enabled else "#52525b"
        state_txt = "ON" if enabled else "OFF"
        btn.setText(f"{label}: {state_txt}")
        btn.setStyleSheet(
            f"QPushButton {{ background: {bg}; color: #ffffff; border: 1px solid {border}; "
            "border-radius: 5px; padding: 4px 10px; font-size: 11px; font-weight: bold; }"
            "QPushButton:hover { opacity: 0.9; }"
        )

    def _refresh_safety_toggle_buttons(self) -> None:
        ad_on = bool((self.cfg.get("auto_delete") or {}).get("enabled", False))
        ng_on = bool((self.cfg.get("ai_ng_filter") or {}).get("enabled", True))
        sr_on = bool((self.cfg.get("skip_retry") or {}).get("enabled", True))
        aiw_on = bool((self.cfg.get("ai_window") or {}).get("auto_close_after_finish", True))
        sl_on = bool((self.cfg.get("resource") or {}).get("idle_sleep_enabled", True))
        self._style_toggle_btn(self.btn_toggle_auto_delete, "🗑️ 自動削除", ad_on)
        self._style_toggle_btn(self.btn_toggle_ng_filter, "🚫 AI NG語句", ng_on)
        self._style_toggle_btn(self.btn_toggle_skip_retry, "⏭️ スキップ再試行", sr_on)
        self._style_toggle_btn(self.btn_toggle_ai_autoclose, "🤖 AI自動終了", aiw_on)
        self._style_toggle_btn(self.btn_toggle_idle_sleep, "💤 待機スリープ", sl_on)

    def _toggle_safety_feature(self, section_key: str) -> None:
        meta = {
            "auto_delete": ("左ペイン自動削除", "enabled", False),
            "ai_ng_filter": ("AI出力NG語句フィルタ", "enabled", True),
            "skip_retry": ("スキップ・再試行制御", "enabled", True),
            "ai_window": ("AI専用ウィンドウ完了後自動終了", "auto_close_after_finish", True),
            "resource": ("Muse待機中スリープ軽量化", "idle_sleep_enabled", True),
        }
        label, field_key, default_val = meta.get(section_key, (section_key, "enabled", False))
        try:
            cfg = load_muse_config(self.base_dir)
            sec = cfg.setdefault(section_key, {})
            new_state = not bool(sec.get(field_key, default_val))
            sec[field_key] = new_state
            save_muse_config(self.base_dir, cfg)
            self._append_log(
                f"[INFO] 🛡️ {label} を {'ON' if new_state else 'OFF'} に切り替えました。"
            )
            self._reload_config_all()
        except Exception as exc:
            self._append_log(f"[ERROR] ON/OFF切替の保存に失敗しました: {exc}")

    def _open_create_muse_account_dialog(self) -> None:
        dlg = CreateMuseAccountDialog(self.base_dir, self)
        if dlg.exec() != QDialog.Accepted:
            return
        acc_id = dlg.created_account_id
        if not acc_id:
            return
        self._append_log(f"[INFO] ✨ [@{acc_id}] {dlg.created_message}")
        if any(a.account_id.lower() == acc_id.lower() for a in self.accounts):
            QMessageBox.information(
                self,
                "既に起動中",
                f"@{acc_id} のMuseペインは既に起動中です。\n({dlg.created_message})",
            )
            self._reload_config_all()
            return
        try:
            prof = build_account_profile_from_name(
                base_dir=self.base_dir,
                account_id=acc_id,
                muse_config=self.cfg,
                proxy_override=dlg.created_proxy,
                muse_url_override=dlg.created_muse_url,
            )
            idx = len(self.accounts)
            self.accounts.append(prof)
            self._launch_single_worker(prof, idx)
            self._update_summary_label()
            self._relayout_grid()
        except Exception as exc:
            QMessageBox.critical(self, "起動エラー", f"@{acc_id} のMuseペイン起動に失敗しました:\n{exc}")

    def _open_safety_settings(self, initial_tab: int = 0) -> None:
        dlg = MuseSafetySettingsDialog(self.base_dir, self.accounts, self, initial_tab=initial_tab)
        if dlg.exec() == QDialog.Accepted:
            self._reload_config_all()

    def _upgrade_excels_for_muse(self) -> None:
        lines: List[str] = []
        discovered = discover_account_excels(self.base_dir)
        target_ids = [cid for cid, _ in discovered]
        for acc in self.accounts:
            if acc.account_id.lower() not in {t.lower() for t in target_ids}:
                target_ids.append(acc.account_id)

        for acc_id in target_ids:
            try:
                ok_sheet, msg_sheet = ensure_muse_sheet_in_excel(self.base_dir, acc_id)
                lines.append(f"{acc_id}.xlsx: {msg_sheet}" + ("" if ok_sheet else " (未検出)"))
            except Exception as exc:
                lines.append(f"{acc_id}.xlsx: エラー ({exc})")

        summary = "\n".join(lines) if lines else "対象の <アカウント名>.xlsx が見つかりませんでした。\n「➕ アカウント名からMuse作成」から新規作成できます。"
        self._append_log("[INFO] 📊 全アカウントExcelへMuse/APIAIシート追加:\n" + summary)
        self._reload_config_all()
        QMessageBox.information(
            self,
            "アカウントExcel Muse / APIAI シート追加 完了",
            "既存の『基本』『AIポスト』等のデータを残したまま、各 <アカウント名>.xlsx へ専用シート\n"
            "『Muse設定』『Muse設定基本』『Muse設定AIポスト』『Muse設定AI出力NG語句』『APIAI』『APIAI出力NG語句』『自動削除設定』を追加しました。\n"
            "（※ 共通・保護設定シートを左端へ整列済み。既存ツールとは完全分離され、アカウント情報.xlsx は変更していません）\n\n"
            + summary,
        )

    def _ensure_ai_window(self) -> DedicatedAiWindow:
        if self.ai_window is None:
            aiw_cfg = self.cfg.get("ai_window") or {}
            # parent=None にすることで完全に独立した別ウィンドウ（タスクバー別表示・別モニター移動可）として起動
            self.ai_window = DedicatedAiWindow(
                self.base_dir,
                parent=None,
                auto_close_after_finish=bool(aiw_cfg.get("auto_close_after_finish", True)),
                auto_close_delay_sec=int(aiw_cfg.get("auto_close_delay_sec", 3) or 3),
            )
            self.ai_window.generation_finished.connect(self._on_ai_window_finished)
            self.ai_window.log_message.connect(self._append_log)
            self.ai_window.idle_ready_to_close.connect(self._on_ai_window_idle_close)
        return self.ai_window

    def _on_ai_window_idle_close(self) -> None:
        win = self.ai_window
        if win is None or self._shutdown_started:
            return
        if win.is_busy():
            return
        self.ai_window = None
        try:
            win.idle_ready_to_close.disconnect(self._on_ai_window_idle_close)
        except Exception:
            pass
        try:
            win.hide()
            win.shutdown_clean()
            win.close()
            win.deleteLater()
        except Exception:
            pass
        self._append_log(
            "[INFO] 💤 [AI専用Window] 生成完了のため自動で閉じてメモリ解放しました（次回AI生成時に自動で再起動します）"
        )

    def _open_ai_window(self) -> None:
        win = self._ensure_ai_window()
        win.show()
        win.raise_()
        win.activateWindow()

    def _on_worker_ai_request(self, req: Dict[str, Any]) -> None:
        restarting = self.ai_window is None
        win = self._ensure_ai_window()
        if restarting:
            self._append_log("[INFO] 🚀 [AI専用Window] AI生成リクエスト受信のため自動起動しました")
        win.enqueue_request(req)

    def _on_ai_window_finished(
        self,
        account_id: str,
        request_id: str,
        ok: bool,
        text_or_err: str,
        engine_used: str,
    ) -> None:
        handle = self.workers.get(account_id)
        if handle is not None:
            handle.send_command({
                "cmd": "ai_generate_result",
                "request_id": request_id,
                "ok": ok,
                "text": text_or_err,
                "engine": engine_used,
            })

    def _open_config_editor(self) -> None:
        dlg = MuseConfigEditorDialog(self.base_dir, self)
        if dlg.exec() == QDialog.Accepted:
            self._reload_config_all()

    def shutdown_all_processes(self, wait_timeout_sec: float = 2.8) -> None:
        """全ワーカー・AI専用ウィンドウ・プロキシリレー・残存子プロセスを漏れなく終了する"""
        with self._shutdown_lock:
            if self._shutdown_started:
                return
            self._shutdown_started = True

        # 画面を即座に隠して「閉じた」フィードバックを即時反映
        try:
            self.hide()
        except Exception:
            pass

        # 0. AI専用別ウィンドウも安全終了
        if self.ai_window is not None:
            try:
                self.ai_window.hide()
                self.ai_window.shutdown_clean()
                self.ai_window.close()
            except Exception:
                pass
            try:
                QApplication.processEvents()
            except Exception:
                pass

        # 1. 全ワーカーへ同時に優雅終了を指示（Chromium Cookie / LocalStorage をディスクへフラッシュ）
        handles = list(self.workers.values())
        for handle in handles:
            try:
                _detach_thread_input_pair_win32(handle.attached_tid_pair)
                handle.attached_tid_pair = None
            except Exception:
                pass
            try:
                handle.request_shutdown()
            except Exception:
                pass

        # 2. 全ワーカーの終了を並列待機（合計最大 wait_timeout_sec 秒）
        deadline = time.monotonic() + max(0.5, float(wait_timeout_sec))
        while time.monotonic() < deadline:
            if all((h.proc is None or h.proc.poll() is not None) for h in handles):
                break
            try:
                QApplication.processEvents()
            except Exception:
                pass
            time.sleep(0.08)

        # 3. まだ残っているワーカーはプロセスツリーごと強制終了し、プロキシリレーも停止
        for handle in handles:
            try:
                if handle.proc and handle.proc.poll() is None:
                    _kill_process_tree(handle.proc)
                if handle.relay:
                    handle.relay.stop()
                    handle.relay = None
            except Exception:
                pass

        # 4. Windows Job Object 終了 + 親自身の残存子プロセス(QtWebEngineProcess.exe等)を確実に終了
        _close_windows_job()
        _terminate_own_child_processes_win32()

    def closeEvent(self, event) -> None:
        # 万一Qt終了処理がフリーズしても最大6秒以内に強制終了するフェイルセーフ
        def _hard_exit_watchdog() -> None:
            _close_windows_job()
            _terminate_own_child_processes_win32()
            os._exit(0)

        watchdog = threading.Timer(6.0, _hard_exit_watchdog)
        watchdog.daemon = True
        watchdog.start()

        self.shutdown_all_processes(wait_timeout_sec=2.8)
        event.accept()
        super().closeEvent(event)
        try:
            QApplication.quit()
        except Exception:
            pass


def main() -> None:
    try:
        QApplication.setAttribute(Qt.AA_ShareOpenGLContexts, True)
        app = QApplication(sys.argv)
        app.setQuitOnLastWindowClosed(True)
        win = MuseMonitorMainWindow(BASE_DIR)

        _install_windows_console_close_handler(
            lambda: win.shutdown_all_processes(wait_timeout_sec=1.5)
        )
        app.aboutToQuit.connect(lambda: win.shutdown_all_processes(wait_timeout_sec=2.0))

        _hide_console_window_win32()
        win.show()
        rc = int(app.exec())
        win.shutdown_all_processes(wait_timeout_sec=2.0)
        try:
            sys.stdout.flush()
            sys.stderr.flush()
        except Exception:
            pass
        # PySide6/QtWebEngine の Windows 終了時ハング・クラッシュ(0xC0000005)を防ぎ確実に完全終了する
        os._exit(rc)
    except SystemExit:
        raise
    except Exception:
        _report_fatal_error("Muse Monitor 実行エラー", traceback.format_exc())
        _close_windows_job()
        _terminate_own_child_processes_win32()
        os._exit(1)


if __name__ == "__main__":
    main()
