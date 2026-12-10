# -*- coding: utf-8 -*-
"""
マルチアカウント APIAI スケジューラエンジン (scheduler_engine.py)
================================================================================
- バックグラウンドスレッドで複数アカウントを軽量同時監視
- 各アカウントごとの実行時間帯・曜日・ランダム間隔・NGフィルタ・自動削除を実行
- アプリ再起動時も「ポスト待機時間(next_run_at)」「削除待機時間・削除対象ポスト(pending_deletes)」
  「次回テーマ(rotation_index / next_theme)」をJSON＋Excelで自動引き継ぎ
- 待機時間リセット機能（ポスト待機リセット→即時投稿 / 削除待機リセット→即時削除 / 両方リセット）を提供
"""
import hashlib
import json
import os
import random
import re
import threading
import time
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from typing import Any, Callable, Dict, List, Optional, Tuple

from .excel_store import (
    ApiAiAccountConfig,
    AutoDeleteConfig,
    append_apiai_history,
    count_today_posts,
    extract_timestamp_from_text,
    load_active_ng_phrases,
    load_apiai_config,
    load_auto_delete_config,
    mark_apiai_history_delete_skipped,
    mark_apiai_history_deleted,
    save_apiai_fields,
    update_apiai_history_scheduled_delete,
)
from .http_ai_generator import (
    _pick_theme_item,
    format_theme_single_line,
    generate_apiai_post_text,
    list_theme_items,
    pick_selected_theme,
)
from .threads_api import ThreadsApiClient, classify_meta_api_error


WEEKDAY_MAP = {"月": 0, "火": 1, "水": 2, "木": 3, "金": 4, "土": 5, "日": 6}
DT_FMT = "%Y-%m-%d %H:%M:%S"


def is_within_schedule(now: datetime, time_range: str, weekdays_str: str) -> bool:
    wd = str(weekdays_str or "毎日").strip()
    if wd and "毎日" not in wd and "all" not in wd.lower():
        allowed = {idx for ch, idx in WEEKDAY_MAP.items() if ch in wd}
        if allowed and now.weekday() not in allowed:
            return False

    tr = str(time_range or "0:00-0:00").strip()
    m = re.match(r"^\s*(\d{1,2}):(\d{2})\s*[-〜~]\s*(\d{1,2}):(\d{2})\s*$", tr)
    if not m:
        return True
    sh, sm, eh, em = int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4))
    start_m = sh * 60 + sm
    end_m = eh * 60 + em
    if start_m == end_m:
        return True  # 0:00-0:00 = 24時間
    cur_m = now.hour * 60 + now.minute
    if start_m < end_m:
        return start_m <= cur_m <= end_m
    # 日跨ぎ (例: 22:00-06:00)
    return cur_m >= start_m or cur_m <= end_m


def _parse_dt(s: str) -> Optional[datetime]:
    raw = str(s or "").strip()
    if not raw:
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M:%S", "%Y/%m/%d %H:%M"):
        try:
            return datetime.strptime(raw, fmt)
        except ValueError:
            continue
    return None


def _fmt_dt(dt: Optional[datetime]) -> str:
    return dt.strftime(DT_FMT) if isinstance(dt, datetime) else ""


def format_remaining_ja(delta_seconds: float) -> str:
    if delta_seconds <= 0:
        return "即時"
    sec = int(delta_seconds)
    if sec < 60:
        return f"残{sec}秒"
    mins = sec // 60
    if mins < 60:
        return f"残{mins}分"
    hrs = mins // 60
    rem_m = mins % 60
    if hrs < 24:
        return f"残{hrs}h{rem_m:02d}m"
    days = hrs // 24
    rem_h = hrs % 24
    return f"残{days}日{rem_h}h"


def format_target_dt_short(target: datetime, now: Optional[datetime] = None) -> str:
    cur = now or datetime.now()
    rem = (target - cur).total_seconds()
    if rem <= 0:
        return "即時待機"
    time_part = target.strftime("%H:%M") if target.date() == cur.date() else target.strftime("%m/%d %H:%M")
    return f"{time_part} ({format_remaining_ja(rem)})"


def _token_fingerprint(access_token: str) -> str:
    tok = str(access_token or "").strip()
    if not tok:
        return ""
    return hashlib.sha256(tok.encode("utf-8")).hexdigest()[:16]


def evaluate_token_refresh_status(
    access_token: str,
    refresh_days: int,
    stored_fingerprint: str = "",
    stored_last_refresh_at: str = "",
    excel_token_updated_at: str = "",
    now: Optional[datetime] = None,
) -> Dict[str, Any]:
    """
    長期トークン自動延長の要否と残り日数を判定する純粋関数。
    - 新規トークン検知時は Excel記載日時 または 現在時刻 を起点に記録する（Meta仕様の24時間未満リフレッシュエラー回避）
    - 同一トークンの場合は JSON記録日時 と Excel記載日時 のうち新しい方を基準にする
    """
    cur = now or datetime.now()
    fp = _token_fingerprint(access_token)
    if not fp:
        return {
            "has_token": False,
            "enabled": False,
            "due": False,
            "fingerprint": "",
            "effective_last_at": None,
            "days_elapsed": 0.0,
            "days_remaining": 0.0,
            "needs_init_record": False,
        }

    excel_dt = extract_timestamp_from_text(excel_token_updated_at)
    stored_dt = _parse_dt(stored_last_refresh_at) if stored_fingerprint == fp else None

    needs_init = False
    if stored_fingerprint != fp:
        effective_last = excel_dt or cur
        needs_init = True
    else:
        candidates = [d for d in (stored_dt, excel_dt) if d is not None]
        if candidates:
            effective_last = max(candidates)
        else:
            effective_last = cur
            needs_init = True

    if refresh_days <= 0:
        return {
            "has_token": True,
            "enabled": False,
            "due": False,
            "fingerprint": fp,
            "effective_last_at": effective_last,
            "days_elapsed": max(0.0, (cur - effective_last).total_seconds() / 86400.0),
            "days_remaining": 0.0,
            "needs_init_record": needs_init,
        }

    days_elapsed = max(0.0, (cur - effective_last).total_seconds() / 86400.0)
    threshold = float(max(1, int(refresh_days)))
    days_remaining = max(0.0, threshold - days_elapsed)
    return {
        "has_token": True,
        "enabled": True,
        "due": days_elapsed >= threshold,
        "fingerprint": fp,
        "effective_last_at": effective_last,
        "days_elapsed": days_elapsed,
        "days_remaining": days_remaining,
        "needs_init_record": needs_init,
    }


def _classify_delete_error(err: str) -> Tuple[bool, str]:
    """
    Threads DELETE API のエラーが永続的（再試行しても解決しない）かどうかを判定する。
    Returns: (is_permanent, status_label)
    """
    low = str(err or "").lower()
    if any(k in low for k in ("[code=10]", "[code=10/", "[code=200]", "[code=200/", "does not have permission", "missing permissions", "permission")):
        return True, "削除不可(権限)"
    if any(k in low for k in ("[code=100/33]", "does not exist", "cannot be loaded", "not found", "already deleted", "unsupported delete")):
        return True, "削除不可(不在/済)"
    return False, ""


def _normalize_pending_delete_entry(raw: Any) -> Optional[Dict[str, str]]:
    if not isinstance(raw, dict):
        return None
    mid = str(raw.get("media_id") or "").strip()
    if not mid:
        return None
    return {
        "media_id": mid,
        "posted_at": str(raw.get("posted_at") or "").strip(),
        "scheduled_delete_at": str(raw.get("scheduled_delete_at") or "").strip(),
        "selected_theme": str(raw.get("selected_theme") or "").strip(),
        "text": str(raw.get("text") or "").strip()[:500],
        "permalink": str(raw.get("permalink") or "").strip(),
        "force_now": "1" if str(raw.get("force_now") or "").strip() == "1" else "",
        "fail_count": str(raw.get("fail_count") or "0").strip(),
        "retry_after": str(raw.get("retry_after") or "").strip(),
        "excel_pending_write": "1" if str(raw.get("excel_pending_write") or "").strip() == "1" else "",
        "engine_name": str(raw.get("engine_name") or "").strip(),
    }


@dataclass
class AccountRuntimeState:
    account_id: str
    status: str = "待機中"
    next_run_at: Optional[datetime] = None
    last_post_at: Optional[datetime] = None
    last_result: str = "-"
    post_count: int = 0
    rotation_index: int = 0
    last_theme: str = ""
    next_theme: str = ""
    pending_deletes: List[Dict[str, str]] = field(default_factory=list)
    deleted_media_ids: List[str] = field(default_factory=list)
    skipped_deletes: Dict[str, str] = field(default_factory=dict)
    state_initialized: bool = False
    today_date: str = ""
    today_post_count: int = 0
    daily_limit_logged_date: str = ""
    last_token_refresh_at: str = ""
    token_fingerprint: str = ""
    last_token_check: Optional[datetime] = None
    last_delete_check: Optional[datetime] = None
    safety_paused_until: Optional[datetime] = None
    safety_pause_reason: str = ""
    safety_pause_category: str = ""
    consecutive_api_failures: int = 0
    last_failed_publish_sig: str = ""
    token_refresh_fail_count: int = 0
    perm_delete_failed_token_fp: str = ""
    is_busy: bool = False


class ApiAiSchedulerEngine:
    def __init__(
        self,
        log_dir: str,
        on_log: Optional[Callable[[str], None]] = None,
        on_state_change: Optional[Callable[[], None]] = None,
        on_account_log: Optional[Callable[[Optional[str], str], None]] = None,
    ):
        self.log_dir = log_dir
        self._on_log = on_log
        self._on_account_log = on_account_log
        self._on_state_change = on_state_change
        self._lock = threading.RLock()
        self._stop_event = threading.Event()
        self._thread: Optional[threading.Thread] = None
        self._running = False
        self._accounts: Dict[str, str] = {}  # account_id -> excel_path
        self._states: Dict[str, AccountRuntimeState] = {}
        self._all_logs: List[str] = []
        self._account_logs: Dict[str, List[str]] = {}
        self._preloaded_log_accounts: set = set()
        self._state_file = os.path.join(os.path.dirname(os.path.abspath(log_dir)), "apiai_rotation_state.json")
        self._persisted_rotations: Dict[str, Dict[str, Any]] = self._load_rotation_file()
        self._preload_combined_log_tail()

    def _load_rotation_file(self) -> Dict[str, Dict[str, Any]]:
        try:
            if os.path.isfile(self._state_file):
                with open(self._state_file, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                if isinstance(raw, dict):
                    out: Dict[str, Dict[str, Any]] = {}
                    for k, v in raw.items():
                        if isinstance(v, dict):
                            raw_pending = v.get("pending_deletes")
                            pending_list: List[Dict[str, str]] = []
                            if isinstance(raw_pending, list):
                                for item in raw_pending:
                                    norm_item = _normalize_pending_delete_entry(item)
                                    if norm_item:
                                        pending_list.append(norm_item)
                            raw_deleted = v.get("deleted_media_ids")
                            deleted_ids: List[str] = []
                            if isinstance(raw_deleted, list):
                                deleted_ids = [str(x).strip() for x in raw_deleted if str(x).strip()][-500:]
                            raw_skipped = v.get("skipped_deletes")
                            skipped_map: Dict[str, str] = {}
                            if isinstance(raw_skipped, dict):
                                for sk, sv in list(raw_skipped.items())[-500:]:
                                    if str(sk).strip():
                                        skipped_map[str(sk).strip()] = str(sv or "削除不可(権限)").strip()
                            out[str(k)] = {
                                "rotation_index": max(0, int(v.get("rotation_index", 0))),
                                "post_count": max(0, int(v.get("post_count", 0))),
                                "today_date": str(v.get("today_date") or ""),
                                "today_post_count": max(0, int(v.get("today_post_count", 0))),
                                "last_token_refresh_at": str(v.get("last_token_refresh_at") or ""),
                                "token_fingerprint": str(v.get("token_fingerprint") or ""),
                                "next_run_at": str(v.get("next_run_at") or ""),
                                "last_post_at": str(v.get("last_post_at") or ""),
                                "last_result": str(v.get("last_result") or "-"),
                                "last_theme": str(v.get("last_theme") or ""),
                                "next_theme": str(v.get("next_theme") or ""),
                                "pending_deletes": pending_list,
                                "deleted_media_ids": deleted_ids,
                                "skipped_deletes": skipped_map,
                                "safety_paused_until": str(v.get("safety_paused_until") or ""),
                                "safety_pause_reason": str(v.get("safety_pause_reason") or ""),
                                "safety_pause_category": str(v.get("safety_pause_category") or ""),
                                "consecutive_api_failures": max(0, int(v.get("consecutive_api_failures", 0))),
                                "last_failed_publish_sig": str(v.get("last_failed_publish_sig") or ""),
                                "token_refresh_fail_count": max(0, int(v.get("token_refresh_fail_count", 0))),
                                "perm_delete_failed_token_fp": str(v.get("perm_delete_failed_token_fp") or ""),
                            }
                        elif isinstance(v, int):
                            out[str(k)] = {
                                "rotation_index": max(0, v),
                                "post_count": 0,
                                "today_date": "",
                                "today_post_count": 0,
                                "last_token_refresh_at": "",
                                "token_fingerprint": "",
                                "next_run_at": "",
                                "last_post_at": "",
                                "last_result": "-",
                                "last_theme": "",
                                "next_theme": "",
                                "pending_deletes": [],
                                "deleted_media_ids": [],
                                "skipped_deletes": {},
                                "safety_paused_until": "",
                                "safety_pause_reason": "",
                                "safety_pause_category": "",
                                "consecutive_api_failures": 0,
                                "last_failed_publish_sig": "",
                                "token_refresh_fail_count": 0,
                                "perm_delete_failed_token_fp": "",
                            }
                    return out
        except Exception:
            pass
        return {}

    def _save_rotation_file(self) -> None:
        try:
            with self._lock:
                data: Dict[str, Dict[str, Any]] = dict(self._persisted_rotations)
                for acc_id, st in self._states.items():
                    skipped_items = list((st.skipped_deletes or {}).items())[-500:]
                    data[acc_id] = {
                        "rotation_index": int(st.rotation_index),
                        "post_count": int(st.post_count),
                        "today_date": str(st.today_date or ""),
                        "today_post_count": int(st.today_post_count),
                        "last_token_refresh_at": str(st.last_token_refresh_at or ""),
                        "token_fingerprint": str(st.token_fingerprint or ""),
                        "next_run_at": _fmt_dt(st.next_run_at),
                        "last_post_at": _fmt_dt(st.last_post_at),
                        "last_result": str(st.last_result or "-"),
                        "last_theme": str(st.last_theme or ""),
                        "next_theme": str(st.next_theme or ""),
                        "pending_deletes": [
                            {
                                "media_id": str(p.get("media_id") or ""),
                                "posted_at": str(p.get("posted_at") or ""),
                                "scheduled_delete_at": str(p.get("scheduled_delete_at") or ""),
                                "selected_theme": str(p.get("selected_theme") or ""),
                                "text": str(p.get("text") or "")[:500],
                                "permalink": str(p.get("permalink") or ""),
                                "force_now": "1" if p.get("force_now") == "1" else "",
                                "fail_count": str(p.get("fail_count") or "0"),
                                "retry_after": str(p.get("retry_after") or ""),
                                "excel_pending_write": "1" if p.get("excel_pending_write") == "1" else "",
                                "engine_name": str(p.get("engine_name") or ""),
                            }
                            for p in (st.pending_deletes or [])
                            if str(p.get("media_id") or "").strip()
                        ],
                        "deleted_media_ids": list(st.deleted_media_ids[-500:]),
                        "skipped_deletes": {str(k): str(v) for k, v in skipped_items},
                        "safety_paused_until": _fmt_dt(st.safety_paused_until),
                        "safety_pause_reason": str(st.safety_pause_reason or ""),
                        "safety_pause_category": str(st.safety_pause_category or ""),
                        "consecutive_api_failures": int(st.consecutive_api_failures),
                        "last_failed_publish_sig": str(st.last_failed_publish_sig or ""),
                        "token_refresh_fail_count": int(st.token_refresh_fail_count),
                        "perm_delete_failed_token_fp": str(st.perm_delete_failed_token_fp or ""),
                    }
                self._persisted_rotations = data
                parent_dir = os.path.dirname(self._state_file)
                if parent_dir:
                    os.makedirs(parent_dir, exist_ok=True)
                tmp_path = self._state_file + ".tmp"
                with open(tmp_path, "w", encoding="utf-8") as f:
                    json.dump(data, f, ensure_ascii=False, indent=2)
                os.replace(tmp_path, self._state_file)
        except Exception:
            pass

    @property
    def is_running(self) -> bool:
        return self._running

    @staticmethod
    def _sanitize_log_folder_name(account_id: str) -> str:
        safe = re.sub(r'[\\/:*?"<>|]+', "_", str(account_id or "").strip()).strip(". ")
        return safe or "unknown_account"

    def get_account_log_dir(self, account_id: Optional[str] = None) -> str:
        if not account_id:
            return self.log_dir
        return os.path.join(self.log_dir, self._sanitize_log_folder_name(account_id))

    def get_account_log_file(self, account_id: Optional[str] = None, dt: Optional[datetime] = None) -> str:
        cur = dt or datetime.now()
        folder = self.get_account_log_dir(account_id)
        return os.path.join(folder, f"apiai_{cur.strftime('%Y%m%d')}.log")

    def _extract_account_id_from_msg(self, msg: str) -> Optional[str]:
        m = re.match(r"^\s*\[([^\]]+)\]\s+", str(msg or ""))
        if not m:
            return None
        cand = m.group(1).strip()
        if not cand:
            return None
        with self._lock:
            if cand in self._accounts or cand in self._states or cand in self._account_logs:
                return cand
        # 既知のアカウント一覧が空または読み込み直後でも、日時形式等でなければアカウント名とみなす
        if not re.match(r"^\d{2}:\d{2}:\d{2}$", cand) and not re.match(r"^\d{4}-\d{2}-\d{2}", cand):
            if cand.upper() not in ("INFO", "WARN", "ERROR", "DEBUG", "AI", "APIAI"):
                return cand
        return None

    @staticmethod
    def _format_loaded_log_line(raw_line: str) -> str:
        s = raw_line.rstrip("\r\n")
        m = re.match(r"^\[(\d{4}-\d{2}-\d{2})\s+(\d{2}:\d{2}:\d{2})\]\s*(.*)$", s)
        if m:
            return f"[{m.group(2)}] {m.group(3)}"
        return s

    def _preload_combined_log_tail(self, max_lines: int = 300) -> None:
        try:
            path = self.get_account_log_file(None)
            if not os.path.isfile(path):
                return
            with open(path, "r", encoding="utf-8", errors="replace") as f:
                lines = f.readlines()[-max_lines:]
            with self._lock:
                self._all_logs = [self._format_loaded_log_line(ln) for ln in lines if ln.strip()]
        except Exception:
            pass

    def _preload_account_log_tail(self, account_id: str, max_lines: int = 200) -> None:
        if not account_id or account_id in self._preloaded_log_accounts:
            return
        self._preloaded_log_accounts.add(account_id)
        try:
            path = self.get_account_log_file(account_id)
            if not os.path.isfile(path):
                return
            with open(path, "r", encoding="utf-8", errors="replace") as f:
                lines = f.readlines()[-max_lines:]
            formatted = [self._format_loaded_log_line(ln) for ln in lines if ln.strip()]
            if formatted:
                with self._lock:
                    existing = self._account_logs.get(account_id, [])
                    self._account_logs[account_id] = (formatted + existing)[-1000:]
        except Exception:
            pass

    def get_logs(self, account_id: Optional[str] = None) -> List[str]:
        with self._lock:
            if account_id:
                return list(self._account_logs.get(account_id, []))
            return list(self._all_logs)

    def clear_logs(self, account_id: Optional[str] = None) -> None:
        with self._lock:
            if account_id:
                self._account_logs[account_id] = []
            else:
                self._all_logs = []

    def log(self, msg: str, account_id: Optional[str] = None) -> None:
        now = datetime.now()
        stamp = now.strftime("%H:%M:%S")
        full_stamp = now.strftime("%Y-%m-%d %H:%M:%S")
        resolved_acc = str(account_id).strip() if account_id else self._extract_account_id_from_msg(msg)
        line = f"[{stamp}] {msg}"
        file_line = f"[{full_stamp}] {msg}\n"

        with self._lock:
            self._all_logs.append(line)
            if len(self._all_logs) > 3000:
                self._all_logs = self._all_logs[-3000:]
            if resolved_acc:
                buf = self._account_logs.setdefault(resolved_acc, [])
                buf.append(line)
                if len(buf) > 1000:
                    self._account_logs[resolved_acc] = buf[-1000:]

        # 全体ログファイルへ追記
        try:
            os.makedirs(self.log_dir, exist_ok=True)
            all_log_file = self.get_account_log_file(None, dt=now)
            with open(all_log_file, "a", encoding="utf-8") as f:
                f.write(file_line)
        except Exception:
            pass

        # アカウント別ログファイルへ追記 (logs/<account_id>/apiai_YYYYMMDD.log)
        if resolved_acc:
            try:
                acc_log_dir = self.get_account_log_dir(resolved_acc)
                os.makedirs(acc_log_dir, exist_ok=True)
                acc_log_file = self.get_account_log_file(resolved_acc, dt=now)
                with open(acc_log_file, "a", encoding="utf-8") as f:
                    f.write(file_line)
            except Exception:
                pass

        if self._on_account_log:
            try:
                self._on_account_log(resolved_acc, line)
            except Exception:
                pass
        if self._on_log:
            try:
                self._on_log(line)
            except Exception:
                pass

    def _notify(self) -> None:
        if self._on_state_change:
            try:
                self._on_state_change()
            except Exception:
                pass

    def _build_state_from_saved(self, account_id: str) -> AccountRuntimeState:
        has_saved = account_id in self._persisted_rotations
        saved = self._persisted_rotations.get(account_id, {})
        pending_copy = [dict(p) for p in saved.get("pending_deletes", []) if isinstance(p, dict) and p.get("media_id")]
        deleted_copy = [str(x) for x in saved.get("deleted_media_ids", []) if str(x).strip()][-500:]
        raw_skipped = saved.get("skipped_deletes")
        skipped_copy = {str(k): str(v) for k, v in raw_skipped.items()} if isinstance(raw_skipped, dict) else {}
        return AccountRuntimeState(
            account_id=account_id,
            next_run_at=_parse_dt(str(saved.get("next_run_at") or "")),
            last_post_at=_parse_dt(str(saved.get("last_post_at") or "")),
            last_result=str(saved.get("last_result") or "-"),
            rotation_index=int(saved.get("rotation_index", 0)),
            post_count=int(saved.get("post_count", 0)),
            last_theme=str(saved.get("last_theme") or ""),
            next_theme=str(saved.get("next_theme") or ""),
            pending_deletes=pending_copy,
            deleted_media_ids=deleted_copy,
            skipped_deletes=skipped_copy,
            state_initialized=has_saved,
            today_date=str(saved.get("today_date") or ""),
            today_post_count=int(saved.get("today_post_count", 0)),
            last_token_refresh_at=str(saved.get("last_token_refresh_at") or ""),
            token_fingerprint=str(saved.get("token_fingerprint") or ""),
            safety_paused_until=_parse_dt(str(saved.get("safety_paused_until") or "")),
            safety_pause_reason=str(saved.get("safety_pause_reason") or ""),
            safety_pause_category=str(saved.get("safety_pause_category") or ""),
            consecutive_api_failures=int(saved.get("consecutive_api_failures", 0)),
            last_failed_publish_sig=str(saved.get("last_failed_publish_sig") or ""),
            token_refresh_fail_count=int(saved.get("token_refresh_fail_count", 0)),
            perm_delete_failed_token_fp=str(saved.get("perm_delete_failed_token_fp") or ""),
        )

    def set_accounts(self, accounts: List[Tuple[str, str]]) -> None:
        with self._lock:
            self._accounts = {acc_id: path for acc_id, path in accounts}
            for acc_id in self._accounts:
                if acc_id not in self._states:
                    self._states[acc_id] = self._build_state_from_saved(acc_id)
                self._preload_account_log_tail(acc_id)
            for old_id in list(self._states.keys()):
                if old_id not in self._accounts:
                    self._states.pop(old_id, None)
        self._notify()

    def get_state(self, account_id: str) -> AccountRuntimeState:
        with self._lock:
            st = self._states.get(account_id)
            if st is None:
                st = self._build_state_from_saved(account_id)
                self._states[account_id] = st
            return st

    def _try_acquire_busy(self, account_id: str) -> bool:
        with self._lock:
            st = self.get_state(account_id)
            if st.is_busy:
                return False
            st.is_busy = True
            return True

    def _release_busy(self, account_id: str) -> None:
        with self._lock:
            st = self._states.get(account_id)
            if st is not None:
                st.is_busy = False

    def _compute_scheduled_delete_str(
        self,
        del_cfg: AutoDeleteConfig,
        base_dt: datetime,
    ) -> str:
        if not del_cfg.found or not del_cfg.enabled:
            return ""
        if "件数" in del_cfg.mode or "上限" in del_cfg.mode:
            return f"上限{del_cfg.max_keep}件超過時"
        if "日時" in del_cfg.mode and del_cfg.cutoff_datetime:
            return del_cfg.cutoff_datetime
        lo_s = max(1.0, float(del_cfg.min_seconds))
        hi_s = max(lo_s, float(del_cfg.max_seconds))
        delay_sec = random.uniform(lo_s, hi_s)
        return (base_dt + timedelta(seconds=delay_sec)).strftime(DT_FMT)

    def sync_account_from_excel(
        self,
        account_id: str,
        excel_path: str,
        cfg: Optional[ApiAiAccountConfig] = None,
        del_cfg: Optional[AutoDeleteConfig] = None,
        include_permission_skipped: bool = False,
    ) -> str:
        """
        最新のExcel『ログ』シートを唯一の正(Single Source of Truth)として状態同期する。
        - Excelのログ行を手動で削除・切り抜き・移動した場合は過去キャッシュを引き継がず、
          常に最新のExcel内容だけを読み込んで反映する
        - ポスト待機タイマー(next_run_at)と次回テーマのみ安全に引き継ぐ
        - 過去に『削除不可(権限)』になった投稿も、新しいトークンへ変更された場合や手動削除実行時は
          自動的に削除対象へ復帰させて再削除できるようにする
        """
        acc_cfg = cfg or load_apiai_config(excel_path, account_id)
        if not acc_cfg.found:
            return ""
        d_cfg = del_cfg or load_auto_delete_config(excel_path)
        st = self.get_state(account_id)
        changed = False
        excel_sched_backfill: Dict[str, str] = {}
        cur_tok_fp = _token_fingerprint(acc_cfg.access_token)
        retry_perm_skipped = bool(
            include_permission_skipped
            or (cur_tok_fp and cur_tok_fp != str(st.perm_delete_failed_token_fp or ""))
        )

        with self._lock:
            # 1. テーマ・最新投稿日時・本日投稿数を最新のExcelログから同期
            theme_items = list_theme_items(acc_cfg.prompts)
            posted_rows = [
                h for h in acc_cfg.history_rows
                if "エラー" not in str(h.get("status", "")) and "失敗" not in str(h.get("status", ""))
            ]
            today_str = datetime.now().strftime("%Y-%m-%d")
            excel_today_cnt = count_today_posts(acc_cfg.history_rows, today_str=today_str)
            if st.today_date != today_str or st.today_post_count != excel_today_cnt:
                st.today_date = today_str
                st.today_post_count = excel_today_cnt
                changed = True

            if posted_rows:
                last_row = posted_rows[-1]
                last_th = str(last_row.get("selected_theme") or "").strip()
                if last_th != st.last_theme:
                    st.last_theme = last_th
                    changed = True
                last_dt = _parse_dt(str(last_row.get("posted_at") or ""))
                if last_dt != st.last_post_at:
                    st.last_post_at = last_dt
                    changed = True
                if not st.state_initialized:
                    if theme_items:
                        if last_th and last_th in theme_items:
                            st.rotation_index = (theme_items.index(last_th) + 1) % len(theme_items)
                        else:
                            st.rotation_index = len(posted_rows)
                    else:
                        st.rotation_index = len(posted_rows)
                    changed = True
            else:
                # Excelのログが全削除/切り抜きされた場合は過去のログ由来状態を引き継がない
                if st.last_theme:
                    st.last_theme = ""
                    changed = True
                if st.last_post_at is not None:
                    st.last_post_at = None
                    changed = True

            if theme_items:
                if st.next_theme and st.next_theme in theme_items:
                    cur_pick = theme_items[st.rotation_index % len(theme_items)]
                    if cur_pick != st.next_theme:
                        st.rotation_index = theme_items.index(st.next_theme)
                        changed = True
                else:
                    computed_theme = theme_items[st.rotation_index % len(theme_items)]
                    if st.next_theme != computed_theme:
                        st.next_theme = computed_theme
                        changed = True
            else:
                if st.next_theme:
                    st.next_theme = ""
                    changed = True

            # 2. 削除済み・削除不可スキップ・削除待機リストを『最新のExcelログ』のみから完全再構築
            #    (手動削除・切り抜き・移動・ステータス書き換え時に旧JSONキャッシュを引き継がない)
            prev_pending_map: Dict[str, Dict[str, str]] = {
                str(item.get("media_id") or "").strip(): dict(item)
                for item in (st.pending_deletes or [])
                if str(item.get("media_id") or "").strip()
            }

            new_deleted_ids: List[str] = []
            seen_deleted: set = set()
            new_skipped: Dict[str, str] = {}
            merged: Dict[str, Dict[str, str]] = {}

            for row in acc_cfg.history_rows:
                mid = str(row.get("media_id") or "").strip()
                if not mid:
                    continue
                row_st = str(row.get("status") or "").strip()
                is_perm_skipped = ("削除不可" in row_st and "権限" in row_st)
                if "削除済" in row_st:
                    if mid not in seen_deleted:
                        seen_deleted.add(mid)
                        new_deleted_ids.append(mid)
                    merged.pop(mid, None)
                    new_skipped.pop(mid, None)
                elif is_perm_skipped and retry_perm_skipped:
                    # 新しいトークンに変わった／手動削除チェック時は『削除不可(権限)』を自動で再削除候補へ復帰
                    prev_entry = prev_pending_map.get(mid) or {}
                    excel_sched = str(row.get("scheduled_delete_at") or "").strip()
                    posted_at = str(row.get("posted_at") or "").strip()
                    prev_sched = str(prev_entry.get("scheduled_delete_at") or "").strip()
                    force_now = str(prev_entry.get("force_now") or "")
                    if force_now == "1" and prev_sched:
                        eff_sched = prev_sched
                    elif excel_sched:
                        eff_sched = excel_sched
                    else:
                        eff_sched = prev_sched
                    merged[mid] = {
                        "media_id": mid,
                        "posted_at": posted_at,
                        "scheduled_delete_at": eff_sched,
                        "selected_theme": str(row.get("selected_theme") or "").strip(),
                        "text": str(row.get("text") or "").strip()[:500],
                        "permalink": str(row.get("permalink") or "").strip(),
                        "force_now": force_now,
                        "fail_count": "0",
                        "retry_after": "",
                        "excel_pending_write": "",
                        "engine_name": str(prev_entry.get("engine_name") or ""),
                        "was_perm_skipped": "1",
                    }
                    new_skipped.pop(mid, None)
                elif "削除不可" in row_st or "削除失敗" in row_st:
                    new_skipped[mid] = row_st
                    merged.pop(mid, None)
                elif row_st == "投稿済":
                    prev_entry = prev_pending_map.get(mid) or {}
                    excel_sched = str(row.get("scheduled_delete_at") or "").strip()
                    posted_at = str(row.get("posted_at") or "").strip()
                    prev_sched = str(prev_entry.get("scheduled_delete_at") or "").strip()
                    force_now = str(prev_entry.get("force_now") or "")

                    # 削除予定時刻はExcel側を最優先。Excelが空欄のときのみ既存予定時刻(同ID)を利用
                    if force_now == "1" and prev_sched:
                        eff_sched = prev_sched
                    elif excel_sched:
                        eff_sched = excel_sched
                    else:
                        eff_sched = prev_sched

                    merged[mid] = {
                        "media_id": mid,
                        "posted_at": posted_at,
                        "scheduled_delete_at": eff_sched,
                        "selected_theme": str(row.get("selected_theme") or "").strip(),
                        "text": str(row.get("text") or "").strip()[:500],
                        "permalink": str(row.get("permalink") or "").strip(),
                        "force_now": force_now,
                        "fail_count": str(prev_entry.get("fail_count") or "0"),
                        "retry_after": str(prev_entry.get("retry_after") or ""),
                        "excel_pending_write": "",
                        "engine_name": str(prev_entry.get("engine_name") or ""),
                    }

            if len(new_deleted_ids) > 500:
                new_deleted_ids = new_deleted_ids[-500:]
            if new_deleted_ids != st.deleted_media_ids:
                st.deleted_media_ids = new_deleted_ids
                changed = True
            if new_skipped != st.skipped_deletes:
                st.skipped_deletes = new_skipped
                changed = True

            # 時間経過モードがONで削除予定時刻が未確定の投稿済ポストがあれば、一度だけ予定時刻を確定してExcelへ反映
            is_elapsed_mode = (
                d_cfg.found
                and d_cfg.enabled
                and ("件数" not in d_cfg.mode)
                and ("上限" not in d_cfg.mode)
                and not ("日時" in d_cfg.mode and d_cfg.cutoff_datetime)
            )
            if is_elapsed_mode:
                now_dt = datetime.now()
                for mid, entry in merged.items():
                    if entry.get("force_now") == "1":
                        continue
                    if _parse_dt(entry.get("scheduled_delete_at", "")) is None:
                        base_dt = _parse_dt(entry.get("posted_at", "")) or now_dt
                        sched_s = self._compute_scheduled_delete_str(d_cfg, base_dt)
                        if sched_s:
                            entry["scheduled_delete_at"] = sched_s
                            excel_sched_backfill[mid] = sched_s
                            changed = True

            # 投稿時刻順に整列
            new_pending = sorted(
                merged.values(),
                key=lambda x: (
                    _parse_dt(x.get("posted_at", "")) or datetime.max,
                    _parse_dt(x.get("scheduled_delete_at", "")) or datetime.max,
                    x.get("media_id", ""),
                ),
            )
            if new_pending != st.pending_deletes:
                st.pending_deletes = new_pending
                changed = True

            if not st.state_initialized:
                st.state_initialized = True
                changed = True

            if changed:
                self._save_rotation_file()

        # 削除予定時刻の新規算出分のみExcelへ反映（ロック中でも安全スキップ）
        if excel_sched_backfill:
            try:
                update_apiai_history_scheduled_delete(excel_path, excel_sched_backfill)
            except Exception:
                pass

        # 引き継ぎ要約を組み立て
        parts: List[str] = []
        if st.next_run_at is not None:
            parts.append(f"次回投稿: {st.next_run_at.strftime('%m/%d %H:%M:%S')}")
        if st.pending_deletes:
            del_summary, _ = self.get_next_delete_summary(account_id, d_cfg)
            parts.append(f"削除待機: {len(st.pending_deletes)}件({del_summary})")
        if st.next_theme:
            parts.append(f"次回テーマ: {self.get_next_theme_summary(account_id, acc_cfg)}")
        return " / ".join(parts)

    def get_merged_history_rows(self, account_id: str, cfg: ApiAiAccountConfig) -> List[Dict[str, str]]:
        """最新のExcel『ログ』シートの内容をそのまま返す（手動削除・切り抜き・移動済みの旧行は引き継がない）"""
        st = self.get_state(account_id)
        with self._lock:
            pending_map = {str(p.get("media_id") or ""): dict(p) for p in st.pending_deletes if p.get("media_id")}

        rows: List[Dict[str, str]] = []
        for h in cfg.history_rows:
            row_copy = dict(h)
            mid = str(row_copy.get("media_id") or "").strip()
            if mid and str(row_copy.get("status") or "").strip() == "投稿済":
                if not str(row_copy.get("scheduled_delete_at") or "").strip() and mid in pending_map:
                    p_sched = str(pending_map[mid].get("scheduled_delete_at") or "").strip()
                    if p_sched:
                        row_copy["scheduled_delete_at"] = p_sched
            rows.append(row_copy)
        return rows

    def is_safety_paused(self, account_id: str, now: Optional[datetime] = None) -> bool:
        st = self.get_state(account_id)
        cur = now or datetime.now()
        return st.safety_paused_until is not None and cur < st.safety_paused_until

    def get_safety_pause_summary(self, account_id: str, now: Optional[datetime] = None) -> str:
        st = self.get_state(account_id)
        cur = now or datetime.now()
        if st.safety_paused_until is None or cur >= st.safety_paused_until:
            return ""
        rem = (st.safety_paused_until - cur).total_seconds()
        return f"安全停止({format_remaining_ja(rem)})"

    def trigger_safety_pause(
        self,
        account_id: str,
        category: str,
        reason: str,
        cooldown_hours: int = 6,
        label: str = "",
    ) -> None:
        st = self.get_state(account_id)
        now = datetime.now()
        hrs = max(1, int(cooldown_hours))
        until_dt = now + timedelta(hours=hrs)
        short_lbl = label or "安全停止(制限検知)"
        with self._lock:
            st.safety_paused_until = until_dt
            st.safety_pause_category = str(category or "block")
            st.safety_pause_reason = str(reason or "").strip()[:300]
            st.status = self.get_safety_pause_summary(account_id, now=now) or short_lbl
            st.last_result = f"🛡 {short_lbl}: {st.safety_pause_reason[:90]}"
            self._save_rotation_file()
        self.log(
            f"[{account_id}] 🛡 {short_lbl} — 自動で安全停止＆クールダウンに入りました"
            f"（{hrs}時間 / 解除予定: {until_dt.strftime('%m/%d %H:%M')}）: {st.safety_pause_reason}"
        )
        self._notify()

    def clear_safety_pause(self, account_id: str, manual: bool = True, note: str = "") -> bool:
        st = self.get_state(account_id)
        was_paused = st.safety_paused_until is not None or bool(st.safety_pause_reason)
        with self._lock:
            st.safety_paused_until = None
            st.safety_pause_reason = ""
            st.safety_pause_category = ""
            st.consecutive_api_failures = 0
            st.last_failed_publish_sig = ""
            st.token_refresh_fail_count = 0
            if st.status.startswith("安全停止"):
                st.status = "監視中" if self._running else "待機中"
            self._save_rotation_file()
        if was_paused:
            suffix = f"（{note}）" if note else ""
            if manual:
                self.log(f"[{account_id}] 🛡 安全停止クールダウンを手動解除しました{suffix}")
            else:
                self.log(f"[{account_id}] 🛡 安全停止クールダウンを解除しました{suffix}")
            self._notify()
        return was_paused

    def handle_api_error_for_account(
        self,
        account_id: str,
        err_msg: str,
        context: str = "publish",
    ) -> Dict[str, Any]:
        """
        Threads API エラーを解析し、制限・ブロック・認証系なら即座に安全停止＆クールダウンを発動する。
        また投稿系で再試行上限(1回やり直し後の計2回連続失敗)に達した場合も自動クールダウンする。
        """
        info = dict(classify_meta_api_error(err_msg))
        info["paused"] = False
        st = self.get_state(account_id)

        if info["trigger_safety_stop"]:
            self.trigger_safety_pause(
                account_id,
                category=info["category"],
                reason=err_msg,
                cooldown_hours=int(info.get("cooldown_hours") or 6),
                label=str(info.get("short_label") or "安全停止"),
            )
            info["paused"] = True
            return info

        if context == "publish" and info["category"] == "permission":
            self.trigger_safety_pause(
                account_id,
                category="permission",
                reason=err_msg,
                cooldown_hours=12,
                label="安全停止(投稿権限)",
            )
            info["paused"] = True
            return info

        if context == "publish":
            with self._lock:
                st.consecutive_api_failures += 1
                fails = st.consecutive_api_failures
                self._save_rotation_file()
            if fails >= 2:
                self.trigger_safety_pause(
                    account_id,
                    category="retry_limit",
                    reason=f"API連続失敗({fails}回・やり直し上限1回到達): {err_msg}",
                    cooldown_hours=6,
                    label="安全停止(再試行上限)",
                )
                info["paused"] = True
                return info

        return info

    def get_next_post_summary(self, account_id: str, now: Optional[datetime] = None) -> str:
        st = self.get_state(account_id)
        cur = now or datetime.now()
        if st.safety_paused_until is not None and cur < st.safety_paused_until:
            return f"🛡 {st.safety_paused_until.strftime('%m/%d %H:%M')}解除"
        if st.next_run_at is None:
            return "-"
        return format_target_dt_short(st.next_run_at, now=cur)

    def get_next_delete_summary(
        self,
        account_id: str,
        del_cfg: Optional[AutoDeleteConfig] = None,
        now: Optional[datetime] = None,
    ) -> Tuple[str, int]:
        st = self.get_state(account_id)
        cur = now or datetime.now()
        with self._lock:
            pending = list(st.pending_deletes)
        cnt = len(pending)
        if cnt == 0:
            if del_cfg and not del_cfg.enabled:
                return "OFF (0件)", 0
            return "待機0件", 0

        if del_cfg and del_cfg.enabled:
            if "件数" in del_cfg.mode or "上限" in del_cfg.mode:
                return f"上限{del_cfg.max_keep}件 ({cnt}件保持)", cnt
            if "日時" in del_cfg.mode and del_cfg.cutoff_datetime:
                return f"日時指定 ({cnt}件)", cnt

        earliest_dt: Optional[datetime] = None
        due_cnt = 0
        for p in pending:
            retry_dt = _parse_dt(p.get("retry_after", ""))
            if retry_dt is not None and retry_dt > cur:
                if earliest_dt is None or retry_dt < earliest_dt:
                    earliest_dt = retry_dt
                continue
            if p.get("force_now") == "1":
                due_cnt += 1
                continue
            dt = _parse_dt(p.get("scheduled_delete_at", ""))
            if dt is not None:
                if dt <= cur:
                    due_cnt += 1
                elif earliest_dt is None or dt < earliest_dt:
                    earliest_dt = dt

        if due_cnt > 0:
            if due_cnt == cnt:
                return f"即時削除待ち ({cnt}件)", cnt
            return f"即時削除待ち {due_cnt}件 / 全{cnt}件", cnt
        if earliest_dt is not None:
            return f"{format_target_dt_short(earliest_dt, cur)} / {cnt}件", cnt
        return f"対象{cnt}件", cnt

    def get_next_theme_summary(self, account_id: str, cfg: ApiAiAccountConfig) -> str:
        st = self.get_state(account_id)
        items = list_theme_items(cfg.prompts)
        if not items:
            return format_theme_single_line(st.next_theme) or "-"
        idx = st.rotation_index % len(items)
        theme_txt = st.next_theme if (st.next_theme and st.next_theme in items) else items[idx]
        if theme_txt in items:
            idx = items.index(theme_txt)
        disp = format_theme_single_line(theme_txt)
        if len(items) > 1:
            return f"[{idx + 1}/{len(items)}] {disp}"
        return disp

    def mark_post_deleted_state(self, account_id: str, media_id: str) -> None:
        mid = str(media_id or "").strip()
        if not mid:
            return
        st = self.get_state(account_id)
        with self._lock:
            st.pending_deletes = [p for p in st.pending_deletes if str(p.get("media_id") or "").strip() != mid]
            st.skipped_deletes.pop(mid, None)
            if mid not in st.deleted_media_ids:
                st.deleted_media_ids.append(mid)
                if len(st.deleted_media_ids) > 500:
                    st.deleted_media_ids = st.deleted_media_ids[-500:]
            self._save_rotation_file()
        self._notify()

    def get_failed_deletes_for_account(
        self,
        account_id: str,
        excel_path: str = "",
        cfg: Optional[ApiAiAccountConfig] = None,
    ) -> List[Dict[str, str]]:
        """最新のExcel『ログ』シートから削除不可・削除失敗の再チェック対象一覧を返す"""
        acc_cfg = cfg
        if acc_cfg is None and excel_path:
            acc_cfg = load_apiai_config(excel_path, account_id)

        items: Dict[str, Dict[str, str]] = {}
        if acc_cfg and acc_cfg.found:
            for row in acc_cfg.history_rows:
                mid = str(row.get("media_id") or "").strip()
                if not mid:
                    continue
                row_st = str(row.get("status") or "").strip()
                if "削除済" in row_st:
                    items.pop(mid, None)
                    continue
                if "削除不可" in row_st or "削除失敗" in row_st:
                    items[mid] = {
                        "media_id": mid,
                        "status": row_st,
                        "posted_at": str(row.get("posted_at") or "").strip(),
                        "scheduled_delete_at": str(row.get("scheduled_delete_at") or "").strip(),
                        "text": str(row.get("text") or "").strip()[:120],
                    }

        return sorted(
            items.values(),
            key=lambda x: (_parse_dt(x.get("posted_at", "")) or datetime.max, x.get("media_id", "")),
        )

    def recheck_skipped_deletes_for_account(
        self,
        account_id: str,
        excel_path: str,
        include_not_found: bool = True,
    ) -> Tuple[int, str]:
        """
        過去に『削除不可(権限)』『削除失敗(再試行済)』等で自動削除から除外された投稿を
        手動操作で再チェックして公式APIで再削除する。
        - トークンの権限不足(code=10/200)が解消していない場合は最初の1件で即中断し、無駄なAPI連打を防止する
        - 制限・ブロック・認証系エラー検知時は即座に安全停止＆クールダウンを発動して中断する
        - 各投稿につきAPI呼び出しは1回のみ（やり直しループなし）
        """
        if self.is_safety_paused(account_id):
            st = self.get_state(account_id)
            until_s = st.safety_paused_until.strftime("%m/%d %H:%M") if st.safety_paused_until else "-"
            msg = f"安全停止クールダウン中（解除予定: {until_s}）のため再削除チェックを見送りました。先に『🛡 安全停止解除』を押してください。"
            self.log(f"[{account_id}] {msg}")
            return 0, msg

        cfg = load_apiai_config(excel_path, account_id)
        if not cfg.found:
            return 0, "アカウント設定シートが見つかりません"
        if not cfg.access_token:
            return 0, "アクセストークンが未設定です"

        del_cfg = load_auto_delete_config(excel_path)
        self.sync_account_from_excel(account_id, excel_path, cfg=cfg, del_cfg=del_cfg)

        failed_items = self.get_failed_deletes_for_account(account_id, excel_path, cfg=cfg)
        if not include_not_found:
            failed_items = [x for x in failed_items if "不在/済" not in str(x.get("status") or "")]
        if not failed_items:
            msg = "再チェック対象の削除不可・削除失敗投稿はありません"
            self.log(f"[{account_id}] {msg}")
            return 0, msg

        st = self.get_state(account_id)
        self.log(f"[{account_id}] 削除不可・失敗の投稿 {len(failed_items)}件 を再チェック＆再削除します...")

        deleted_count = 0
        still_failed_count = 0
        not_found_count = 0
        aborted_reason = ""
        safety_triggered = False

        for idx, item in enumerate(failed_items):
            mid = item["media_id"]
            ok, err = ThreadsApiClient.delete_post(cfg.access_token, mid)
            if ok:
                done_at = datetime.now().strftime(DT_FMT)
                self.mark_post_deleted_state(account_id, mid)
                ok_m, m_err = mark_apiai_history_deleted(excel_path, mid, deleted_at=done_at)
                if not ok_m and m_err and "開かれている" in m_err:
                    self.log(f"[{account_id}] 削除済のExcel反映保留（次回自動同期）: ID={mid}")
                deleted_count += 1
                self.log(f"[{account_id}] 再削除成功: ID={mid} ({done_at})")
            else:
                err_info = classify_meta_api_error(err)
                if err_info["trigger_safety_stop"]:
                    safety_triggered = True
                    still_failed_count += 1
                    aborted_reason = "安全停止発動のため中断"
                    self.trigger_safety_pause(
                        account_id,
                        category=err_info["category"],
                        reason=err,
                        cooldown_hours=int(err_info.get("cooldown_hours") or 6),
                        label=str(err_info.get("short_label") or "安全停止"),
                    )
                    break

                is_perm, status_lbl = _classify_delete_error(err)
                if is_perm and status_lbl == "削除不可(権限)":
                    still_failed_count += 1
                    with self._lock:
                        st.skipped_deletes[mid] = status_lbl
                        st.perm_delete_failed_token_fp = _token_fingerprint(cfg.access_token)
                        self._save_rotation_file()
                    mark_apiai_history_delete_skipped(excel_path, mid, status_label=status_lbl)
                    rem_cnt = len(failed_items) - idx - 1
                    rem_note = f"（残り{rem_cnt}件は無駄なAPI呼び出し防止のため中断）" if rem_cnt > 0 else ""
                    self.log(
                        f"[{account_id}] 再削除不可(権限継続) ID={mid}: {err} {rem_note}"
                    )
                    aborted_reason = "権限エラー継続のため中断（トークンの threads_delete 権限を確認してください）"
                    break
                elif is_perm:
                    not_found_count += 1
                    with self._lock:
                        st.skipped_deletes[mid] = status_lbl
                        self._save_rotation_file()
                    mark_apiai_history_delete_skipped(excel_path, mid, status_label=status_lbl)
                    self.log(f"[{account_id}] 再チェック結果 (ID={mid} / {status_lbl}): {err}")
                else:
                    still_failed_count += 1
                    with self._lock:
                        st.skipped_deletes[mid] = "削除失敗(再試行済)"
                        self._save_rotation_file()
                    mark_apiai_history_delete_skipped(excel_path, mid, status_label="削除失敗(再試行済)")
                    self.log(f"[{account_id}] 再削除失敗 (ID={mid}): {err}")
            if idx + 1 < len(failed_items):
                time.sleep(0.5)

        notes: List[str] = []
        if safety_triggered:
            notes.append("🛡安全停止発動")
        if still_failed_count > 0:
            notes.append(f"失敗/権限不可: {still_failed_count}件")
        if not_found_count > 0:
            notes.append(f"不在/削除済: {not_found_count}件")
        if aborted_reason:
            notes.append(aborted_reason)
        suffix = f"（{' / '.join(notes)}）" if notes else ""
        msg = f"再チェック完了: {deleted_count}件を再削除しました{suffix}"
        self.log(f"[{account_id}] {msg}")
        if deleted_count > 0 and not safety_triggered:
            with self._lock:
                st.perm_delete_failed_token_fp = ""
                st.last_result = f"再削除完了 ({deleted_count}件 / {datetime.now().strftime('%H:%M')})"
                self._save_rotation_file()
        self._notify()
        return deleted_count, msg

    def get_today_post_count(self, account_id: str, cfg: ApiAiAccountConfig, today_str: str = "") -> int:
        day = today_str or datetime.now().strftime("%Y-%m-%d")
        if cfg and cfg.found:
            return count_today_posts(cfg.history_rows, today_str=day)
        st = self.get_state(account_id)
        return st.today_post_count if st.today_date == day else 0

    def record_token_refreshed(self, account_id: str, access_token: str, when: Optional[datetime] = None) -> None:
        now_dt = when or datetime.now()
        st = self.get_state(account_id)
        with self._lock:
            st.token_fingerprint = _token_fingerprint(access_token)
            st.perm_delete_failed_token_fp = ""
            st.last_token_refresh_at = now_dt.strftime(DT_FMT)
            st.last_token_check = now_dt
            self._save_rotation_file()
        self._notify()

    def get_token_refresh_summary(self, account_id: str, cfg: ApiAiAccountConfig) -> str:
        if not cfg.access_token:
            return "自動延長: トークン未設定"
        if cfg.token_refresh_days <= 0:
            return "自動延長: OFF"
        st = self.get_state(account_id)
        info = evaluate_token_refresh_status(
            access_token=cfg.access_token,
            refresh_days=cfg.token_refresh_days,
            stored_fingerprint=st.token_fingerprint,
            stored_last_refresh_at=st.last_token_refresh_at,
            excel_token_updated_at=cfg.token_updated_at,
        )
        if info["due"]:
            return f"自動延長: {cfg.token_refresh_days}日ごと（まもなく実行）"
        rem_days = max(1, int(round(info["days_remaining"])))
        last_dt = info.get("effective_last_at")
        last_s = last_dt.strftime("%Y-%m-%d") if isinstance(last_dt, datetime) else "-"
        return f"自動延長: {cfg.token_refresh_days}日ごと（基準日: {last_s} / 次回まで約{rem_days}日）"

    def check_and_auto_refresh_token(
        self,
        account_id: str,
        excel_path: str,
        cfg: Optional[ApiAiAccountConfig] = None,
        force: bool = False,
    ) -> Tuple[bool, str]:
        acc_cfg = cfg or load_apiai_config(excel_path, account_id)
        if not acc_cfg.found or not acc_cfg.access_token:
            return False, "トークン未設定"
        st = self.get_state(account_id)
        now = datetime.now()
        info = evaluate_token_refresh_status(
            access_token=acc_cfg.access_token,
            refresh_days=acc_cfg.token_refresh_days,
            stored_fingerprint=st.token_fingerprint,
            stored_last_refresh_at=st.last_token_refresh_at,
            excel_token_updated_at=acc_cfg.token_updated_at,
            now=now,
        )
        if info["needs_init_record"] and info["effective_last_at"] is not None:
            with self._lock:
                st.token_fingerprint = info["fingerprint"]
                st.last_token_refresh_at = info["effective_last_at"].strftime(DT_FMT)
                self._save_rotation_file()

        if not force and self.is_safety_paused(account_id, now=now):
            return False, "安全停止クールダウン中のため延長を見送りました"

        if not force and st.token_refresh_fail_count >= 2:
            return False, "トークン延長は再試行上限(1回)に達したため一時停止中"

        if not force and (not info["enabled"] or not info["due"]):
            return False, "延長対象外"

        self.log(f"[{account_id}] 長期トークンの自動延長を実行中...（前回から約{info['days_elapsed']:.1f}日経過）")
        ok, data, err = ThreadsApiClient.refresh_long_lived_token(acc_cfg.access_token)
        if ok and data.get("access_token"):
            new_tok = str(data["access_token"]).strip()
            days = round(int(data.get("expires_in", 5184000)) / 86400, 1)
            stamp = f"{now.strftime('%Y-%m-%d %H:%M')} 自動延長済(約{days}日)"
            ok_s, s_err = save_apiai_fields(excel_path, {"access_token": new_tok, "token_updated_at": stamp})
            if not ok_s:
                self.log(f"[{account_id}] トークン自動延長後のExcel保存警告: {s_err}")
            self.record_token_refreshed(account_id, new_tok, when=now)
            with self._lock:
                st.token_refresh_fail_count = 0
                st.consecutive_api_failures = 0
                st.last_result = f"トークン自動延長済 ({now.strftime('%m/%d %H:%M')})"
                self._save_rotation_file()
            self.log(f"[{account_id}] 長期トークンを自動延長しました（有効期間 約{days}日 / 次回: {acc_cfg.token_refresh_days}日後）")
            self._notify()
            return True, f"延長完了 (約{days}日)"

        with self._lock:
            st.token_refresh_fail_count += 1
            rf_fails = st.token_refresh_fail_count
            self._save_rotation_file()
        err_info = self.handle_api_error_for_account(account_id, err, context="token_refresh")
        if not err_info.get("paused") and rf_fails >= 2:
            self.log(f"[{account_id}] 長期トークン自動延長失敗（やり直し上限1回に到達したため自動再試行を停止）: {err}")
        else:
            self.log(f"[{account_id}] 長期トークン自動延長失敗: {err}")
        return False, err

    def start(self) -> None:
        inherited_logs: List[str] = []
        with self._lock:
            if self._running:
                return
            self._stop_event.clear()
            self._running = True
            now = datetime.now()
            today_str = now.strftime("%Y-%m-%d")
            overdue_idx = 0
            for acc_id, path in self._accounts.items():
                st = self.get_state(acc_id)
                cfg = load_apiai_config(path, acc_id)
                del_cfg = load_auto_delete_config(path)
                if cfg.found:
                    self.sync_account_from_excel(acc_id, path, cfg=cfg, del_cfg=del_cfg)
                if cfg.found and cfg.enabled and cfg.access_token:
                    if self.is_safety_paused(acc_id, now=now):
                        st.status = self.get_safety_pause_summary(acc_id, now=now)
                        until_s = st.safety_paused_until.strftime("%m/%d %H:%M") if st.safety_paused_until else "-"
                        inherited_logs.append(
                            f"[{acc_id}] 🛡 安全停止クールダウンを引き継ぎます（解除予定: {until_s} / 理由: {st.safety_pause_reason[:80]}）"
                        )
                        continue
                    today_cnt = self.get_today_post_count(acc_id, cfg, today_str=today_str)
                    if cfg.daily_post_limit > 0 and today_cnt >= cfg.daily_post_limit:
                        st.status = f"本日上限({today_cnt}/{cfg.daily_post_limit})"
                        st.next_run_at = None
                    else:
                        if st.next_run_at is not None and st.next_run_at > now:
                            # 前回保存されたポスト待機時間をそのまま引き継ぐ
                            theme_s = self.get_next_theme_summary(acc_id, cfg)
                            inherited_logs.append(
                                f"[{acc_id}] 前回のポスト待機時間を引き継ぎました（次回投稿: {st.next_run_at.strftime('%m/%d %H:%M:%S')} / 削除待機: {len(st.pending_deletes)}件 / 次回テーマ: {theme_s}）"
                            )
                        elif st.next_run_at is not None and st.next_run_at <= now:
                            # 再起動中に予定時刻を過ぎていた場合は短い分散待機ですぐ実行
                            old_s = st.next_run_at.strftime("%m/%d %H:%M:%S")
                            st.next_run_at = now + timedelta(seconds=2 + overdue_idx * 4)
                            overdue_idx += 1
                            theme_s = self.get_next_theme_summary(acc_id, cfg)
                            inherited_logs.append(
                                f"[{acc_id}] 前回予定時刻({old_s})を過ぎているためまもなく投稿します（削除待機: {len(st.pending_deletes)}件 / 次回テーマ: {theme_s}）"
                            )
                        else:
                            # 初回は 8〜35秒後に分散起動（同時集中を避ける）
                            st.next_run_at = now + timedelta(seconds=random.randint(8, 35))
                        st.status = "監視中"
                else:
                    st.status = "無効/未設定"
                    st.next_run_at = None
            self._save_rotation_file()
            self._thread = threading.Thread(target=self._loop, name="ApiAiScheduler", daemon=True)
            self._thread.start()
        self.log("自動監視を開始しました（純API・ブラウザ不使用モード）")
        for line in inherited_logs:
            self.log(line)
        self._notify()

    def stop(self) -> None:
        with self._lock:
            if not self._running:
                return
            self._running = False
            self._stop_event.set()
            for st in self._states.values():
                if st.status in ("監視中", "投稿中"):
                    st.status = "停止"
            # 停止時点の待機時間・削除対象・テーマを確実に保存（再起動時も引き継ぎ可能）
            self._save_rotation_file()
        self.log("自動監視を停止しました（現在の待機時間・削除対象・テーマは保存済です）")
        self._notify()

    def _schedule_next(self, st: AccountRuntimeState, cfg: ApiAiAccountConfig) -> None:
        mins = random.randint(max(1, cfg.interval_min), max(cfg.interval_min, cfg.interval_max))
        st.next_run_at = datetime.now() + timedelta(minutes=mins)
        self._save_rotation_file()

    def _has_due_pending_delete(self, account_id: str, now: datetime) -> bool:
        st = self.get_state(account_id)
        with self._lock:
            for p in st.pending_deletes:
                retry_dt = _parse_dt(p.get("retry_after", ""))
                if retry_dt is not None and now < retry_dt:
                    continue
                if p.get("force_now") == "1":
                    return True
                dt = _parse_dt(p.get("scheduled_delete_at", ""))
                if dt is not None and now >= dt:
                    return True
        return False

    def _loop(self) -> None:
        while not self._stop_event.is_set():
            with self._lock:
                items = list(self._accounts.items())
            now = datetime.now()
            for acc_id, path in items:
                if self._stop_event.is_set():
                    break
                st = self.get_state(acc_id)
                if st.is_busy:
                    continue
                try:
                    cfg = load_apiai_config(path, acc_id)
                except Exception as e:
                    st.last_result = f"Excel読込失敗: {e}"
                    continue

                if not cfg.found or not cfg.enabled or not cfg.access_token:
                    st.status = "無効/未設定"
                    continue

                # 0. 安全停止・クールダウンチェック（クールダウン中はThreads APIを一切呼ばない）
                if st.safety_paused_until is not None:
                    if now < st.safety_paused_until:
                        new_st = self.get_safety_pause_summary(acc_id, now=now)
                        if st.status != new_st:
                            st.status = new_st
                            self._notify()
                        continue
                    # クールダウン期間満了 → 安全に監視再開（通常間隔を再設定し、即時連打はしない）
                    self.clear_safety_pause(acc_id, manual=False, note="クールダウン期間満了")
                    self._schedule_next(st, cfg)
                    st.status = "監視中"
                    self._notify()
                    continue

                # 1. 長期トークン自動延長チェック（6時間ごと）
                if st.last_token_check is None or (now - st.last_token_check) >= timedelta(hours=6):
                    st.last_token_check = now
                    try:
                        refreshed, _ = self.check_and_auto_refresh_token(acc_id, path, cfg=cfg)
                        if refreshed:
                            cfg = load_apiai_config(path, acc_id)
                    except Exception as e:
                        self.log(f"[{acc_id}] トークン自動延長チェックエラー: {e}")
                    if self.is_safety_paused(acc_id):
                        continue

                # 2. 自動削除チェック（期限到達済ポストがあれば即実行、それ以外は30秒ごとに確認）
                delete_due_now = self._has_due_pending_delete(acc_id, now)
                if delete_due_now or st.last_delete_check is None or (now - st.last_delete_check) >= timedelta(seconds=30):
                    st.last_delete_check = now
                    try:
                        self.run_auto_delete_for_account(acc_id, path, silent=True)
                    except Exception as e:
                        self.log(f"[{acc_id}] 自動削除チェックエラー: {e}")
                    if self.is_safety_paused(acc_id):
                        continue

                # 3. 1日の最大投稿数上限チェック
                today_str = now.strftime("%Y-%m-%d")
                today_cnt = self.get_today_post_count(acc_id, cfg, today_str=today_str)
                if cfg.daily_post_limit > 0 and today_cnt >= cfg.daily_post_limit:
                    cap_status = f"本日上限({today_cnt}/{cfg.daily_post_limit})"
                    if st.status != cap_status or st.next_run_at is not None:
                        st.status = cap_status
                        st.next_run_at = None
                        self._save_rotation_file()
                        self._notify()
                    if st.daily_limit_logged_date != today_str:
                        st.daily_limit_logged_date = today_str
                        self.log(f"[{acc_id}] 本日の最大投稿数上限({today_cnt}/{cfg.daily_post_limit}件)に達したため、日付が変わるまで自動投稿を待機します")
                    continue
                elif st.status.startswith("本日上限"):
                    st.status = "監視中"
                    self._notify()

                # 4. 次回投稿予定時刻チェック
                if st.next_run_at is None:
                    self._schedule_next(st, cfg)
                    st.status = "監視中"
                    self._notify()
                    continue

                if now >= st.next_run_at:
                    if not is_within_schedule(now, cfg.schedule_time, cfg.weekdays):
                        st.status = "時間外待機"
                        st.next_run_at = now + timedelta(minutes=5)
                        self._save_rotation_file()
                        self._notify()
                        continue
                    self.execute_post_once(acc_id, path, from_scheduler=True)
                    if self.is_safety_paused(acc_id):
                        continue
                    # 投稿直後に本日上限へ達したか確認
                    post_now = datetime.now()
                    post_day = post_now.strftime("%Y-%m-%d")
                    refreshed_cfg = load_apiai_config(path, acc_id)
                    after_cnt = self.get_today_post_count(acc_id, refreshed_cfg, today_str=post_day)
                    if refreshed_cfg.daily_post_limit > 0 and after_cnt >= refreshed_cfg.daily_post_limit:
                        st.status = f"本日上限({after_cnt}/{refreshed_cfg.daily_post_limit})"
                        st.next_run_at = None
                        st.daily_limit_logged_date = post_day
                        self._save_rotation_file()
                        self.log(f"[{acc_id}] 本日の最大投稿数上限({after_cnt}/{refreshed_cfg.daily_post_limit}件)に達しました。明日まで自動投稿を待機します")
                    else:
                        self._schedule_next(st, refreshed_cfg)
                        if self._running:
                            st.status = "監視中"
                    self._notify()

            self._stop_event.wait(3.0)

    def execute_post_once(self, account_id: str, excel_path: str, from_scheduler: bool = False) -> Tuple[bool, str]:
        if self.is_safety_paused(account_id):
            st = self.get_state(account_id)
            until_s = st.safety_paused_until.strftime("%m/%d %H:%M") if st.safety_paused_until else "-"
            msg = f"安全停止クールダウン中のためAPI投稿を見送りました（解除予定: {until_s} / 理由: {st.safety_pause_reason[:80]}）"
            self.log(f"[{account_id}] {msg}")
            return False, msg

        if not self._try_acquire_busy(account_id):
            msg = "このアカウントは現在投稿・処理実行中です"
            self.log(f"[{account_id}] {msg}")
            return False, msg

        st = self.get_state(account_id)
        st.status = "投稿中"
        self._notify()
        try:
            cfg = load_apiai_config(excel_path, account_id)
            if not cfg.found:
                msg = "APIAIシートが見つかりません"
                st.last_result = msg
                self._save_rotation_file()
                self.log(f"[{account_id}] {msg}")
                return False, msg
            if not cfg.access_token:
                msg = "Threadsアクセストークンが未設定です（A8セル）"
                st.last_result = msg
                self._save_rotation_file()
                self.log(f"[{account_id}] {msg}")
                return False, msg

            del_cfg = load_auto_delete_config(excel_path)
            self.sync_account_from_excel(account_id, excel_path, cfg=cfg, del_cfg=del_cfg)

            ng_phrases = load_active_ng_phrases(excel_path)
            recent_texts = [h["text"] for h in reversed(cfg.history_rows[-5:]) if h.get("text")]
            selected_theme = pick_selected_theme(cfg.prompts, st.rotation_index)
            if not selected_theme and st.next_theme:
                selected_theme = st.next_theme

            theme_log = f" / テーマ: {format_theme_single_line(selected_theme)}" if selected_theme else ""
            win_log = "表示(ON)" if cfg.use_ai_window else "非表示・裏側実行(OFF)"
            self.log(
                f"[{account_id}] AI投稿文を生成中... (エンジン: {cfg.ai_engine} / AIウィンドウ: {win_log} / 失敗時リトライ: {cfg.ai_retry_count}回{theme_log})"
            )
            profile_dir = os.path.join(os.path.dirname(os.path.abspath(self.log_dir)), "ai_window_profile")
            ok_ai, post_text, used_engine, ai_err = generate_apiai_post_text(
                engine_spec=cfg.ai_engine,
                model_spec=cfg.ai_model,
                fallback_spec=cfg.ai_fallback,
                api_key_or_url=cfg.ai_api_key_or_url,
                prompts=cfg.prompts,
                active_ng_phrases=ng_phrases,
                rotation_index=st.rotation_index,
                previous_posts=recent_texts,
                use_ai_window=cfg.use_ai_window,
                ai_retry_count=cfg.ai_retry_count,
                on_log=lambda m: self.log(f"[{account_id}] {m}"),
                profile_dir=profile_dir,
            )
            if not ok_ai:
                msg = f"AI生成失敗: {ai_err}"
                st.last_result = msg
                self._save_rotation_file()
                self.log(f"[{account_id}] {msg}")
                return False, msg

            # 同一本文での連続失敗呼び出しを防止
            publish_sig = hashlib.sha256(post_text.strip().encode("utf-8")).hexdigest()[:16]
            if publish_sig and publish_sig == st.last_failed_publish_sig:
                msg = "前回API失敗した投稿文と同一内容のため、同じAPI呼び出しの繰り返しをスキップしました"
                st.last_result = msg
                self._save_rotation_file()
                self.log(f"[{account_id}] {msg}")
                return False, msg

            chosen_topic = _pick_theme_item(cfg.topic, st.rotation_index) if cfg.topic else ""
            topic_note = f" / トピック: {chosen_topic}" if chosen_topic else ""
            self.log(f"[{account_id}] AI生成成功({used_engine}, {len(post_text)}文字{topic_note}) → Threads公式APIへ投稿中...")
            ok_pub, pub_data, pub_err = ThreadsApiClient.publish_text_post(
                access_token=cfg.access_token,
                text=post_text,
                user_id=cfg.user_id,
                reply_control=cfg.reply_control,
                topic_tag=chosen_topic,
            )
            if not ok_pub:
                msg = f"API投稿失敗: {pub_err}"
                with self._lock:
                    st.last_failed_publish_sig = publish_sig
                    st.last_result = msg
                    self._save_rotation_file()
                self.log(f"[{account_id}] {msg}")
                self.handle_api_error_for_account(account_id, pub_err, context="publish")
                return False, msg

            # ユーザーIDが空欄または旧アカウントIDと不一致だった場合は自動取得値をExcelへ書き戻す
            resolved_uid = str(pub_data.get("user_id") or "").strip()
            if resolved_uid and resolved_uid != cfg.user_id:
                save_apiai_fields(excel_path, {"user_id": resolved_uid})
                if cfg.user_id:
                    self.log(f"[{account_id}] トークンに一致するユーザーID ({resolved_uid}) へ自動更新しました")

            now_dt = datetime.now()
            posted_at = now_dt.strftime(DT_FMT)
            media_id = str(pub_data.get("media_id", "") or "").strip()
            permalink = str(pub_data.get("permalink", "") or "").strip()

            # 自動削除設定から削除予定時刻を算出（秒精度で永続化）
            scheduled_delete_at = ""
            try:
                scheduled_delete_at = self._compute_scheduled_delete_str(del_cfg, now_dt)
            except Exception:
                pass

            # 永続状態へ削除対象ポスト・次回テーマを即時記録（Excelロック中でも引き継ぎ保証）
            today_day = now_dt.strftime("%Y-%m-%d")
            with self._lock:
                if media_id:
                    st.pending_deletes = [p for p in st.pending_deletes if p.get("media_id") != media_id]
                    st.pending_deletes.append({
                        "media_id": media_id,
                        "posted_at": posted_at,
                        "scheduled_delete_at": scheduled_delete_at,
                        "selected_theme": selected_theme,
                        "text": post_text[:500],
                        "permalink": permalink,
                        "force_now": "",
                        "fail_count": "0",
                        "retry_after": "",
                        "excel_pending_write": "1",
                        "engine_name": used_engine,
                    })
                st.post_count += 1
                st.last_post_at = now_dt
                st.last_theme = selected_theme
                st.rotation_index += 1
                st.next_theme = pick_selected_theme(cfg.prompts, st.rotation_index)
                st.consecutive_api_failures = 0
                st.last_failed_publish_sig = ""
                if st.today_date == today_day:
                    st.today_post_count = max(st.today_post_count, count_today_posts(cfg.history_rows, today_str=today_day)) + 1
                else:
                    st.today_date = today_day
                    st.today_post_count = count_today_posts(cfg.history_rows, today_str=today_day) + 1
                st.last_result = f"投稿成功 ({now_dt.strftime('%Y-%m-%d %H:%M')} / {used_engine})"
                self._save_rotation_file()

            ok_h, h_err = append_apiai_history(
                excel_path,
                posted_at=posted_at,
                media_id=media_id,
                text=post_text,
                status="投稿済",
                permalink=permalink,
                selected_theme=selected_theme,
                engine_name=used_engine,
                scheduled_delete_at=scheduled_delete_at,
                deleted_at="",
            )
            if ok_h:
                with self._lock:
                    for p in st.pending_deletes:
                        if str(p.get("media_id") or "") == media_id:
                            p["excel_pending_write"] = ""
                    self._save_rotation_file()
            elif h_err:
                self.log(f"[{account_id}] 履歴追記警告（JSON側には保存済のため再起動後も自動削除されます）: {h_err}")

            del_note = f" / 削除予定: {scheduled_delete_at}" if scheduled_delete_at else ""
            self.log(f"[{account_id}] 投稿完了! ID={media_id}{del_note} {permalink}")
            return True, f"投稿完了 (ID: {media_id})\n\n{post_text}"
        finally:
            self._release_busy(account_id)
            if self.is_safety_paused(account_id):
                st.status = self.get_safety_pause_summary(account_id)
            elif not from_scheduler:
                st.status = "監視中" if self._running else "待機中"
            self._notify()

    def run_auto_delete_for_account(
        self,
        account_id: str,
        excel_path: str,
        silent: bool = False,
        force_due_now: bool = False,
        ignore_enabled: bool = False,
        include_permission_skipped: bool = False,
    ) -> Tuple[int, str]:
        if self.is_safety_paused(account_id):
            if not silent:
                self.log(f"[{account_id}] 安全停止クールダウン中のため自動削除を見送りました")
            return 0, "安全停止クールダウン中のため自動削除を見送りました"

        del_cfg = load_auto_delete_config(excel_path)
        if not ignore_enabled and (not del_cfg.found or not del_cfg.enabled):
            return 0, "自動削除設定が無効です"
        cfg = load_apiai_config(excel_path, account_id)
        if not cfg.access_token:
            return 0, "アクセストークン未設定"

        cur_tok_fp = _token_fingerprint(cfg.access_token)
        retry_perm = bool(include_permission_skipped or not silent)
        self.sync_account_from_excel(
            account_id,
            excel_path,
            cfg=cfg,
            del_cfg=del_cfg,
            include_permission_skipped=retry_perm,
        )
        st = self.get_state(account_id)
        with self._lock:
            active_posts = [dict(p) for p in st.pending_deletes if p.get("media_id")]
        if not active_posts:
            return 0, "削除対象の投稿はありません"

        now = datetime.now()
        targets: List[Dict[str, str]] = []
        mode = del_cfg.mode

        if force_due_now:
            targets = list(active_posts)
        else:
            eligible_posts = []
            for row in active_posts:
                retry_dt = _parse_dt(row.get("retry_after", ""))
                if retry_dt is not None and now < retry_dt:
                    continue
                eligible_posts.append(row)

            if "件数" in mode or "上限" in mode:
                keep = max(0, del_cfg.max_keep)
                if len(active_posts) > keep:
                    excess = active_posts[: len(active_posts) - keep]
                    eligible_ids = {r["media_id"] for r in eligible_posts}
                    targets = [r for r in excess if r["media_id"] in eligible_ids]
            elif "日時" in mode and del_cfg.cutoff_datetime:
                cutoff = _parse_dt(del_cfg.cutoff_datetime)
                if cutoff:
                    for row in eligible_posts:
                        dt = _parse_dt(row.get("posted_at", ""))
                        if dt and dt <= cutoff:
                            targets.append(row)
            else:
                # デフォルト: 時間経過（リセット直後 or 削除予定時刻到達 or 投稿時刻+最小経過時間）
                min_sec = max(1.0, float(del_cfg.min_seconds))
                for row in eligible_posts:
                    if row.get("force_now") == "1":
                        targets.append(row)
                        continue
                    sched_dt = _parse_dt(row.get("scheduled_delete_at", ""))
                    if sched_dt is not None:
                        if now >= sched_dt:
                            targets.append(row)
                        continue
                    dt = _parse_dt(row.get("posted_at", ""))
                    if dt and (dt + timedelta(seconds=min_sec)) <= now:
                        targets.append(row)

        if not force_due_now and del_cfg.max_count_per_run > 0 and len(targets) > del_cfg.max_count_per_run:
            targets = targets[: del_cfg.max_count_per_run]

        deleted_count = 0
        failed_count = 0
        skipped_count = 0
        safety_triggered = False
        for row in targets:
            mid = row["media_id"]
            ok, err = ThreadsApiClient.delete_post(cfg.access_token, mid)
            if ok:
                done_at = datetime.now().strftime(DT_FMT)
                with self._lock:
                    if st.perm_delete_failed_token_fp:
                        st.perm_delete_failed_token_fp = ""
                self.mark_post_deleted_state(account_id, mid)
                ok_m, m_err = mark_apiai_history_deleted(excel_path, mid, deleted_at=done_at)
                if not ok_m and m_err and "開かれている" in m_err:
                    self.log(f"[{account_id}] 削除済のExcel反映保留（次回自動同期）: ID={mid}")
                deleted_count += 1
                self.log(f"[{account_id}] 自動削除完了: ID={mid} ({done_at})")
            else:
                err_info = classify_meta_api_error(err)
                # 制限・ブロック・認証系エラーは即座にアカウント安全停止＆以降の削除呼び出しを中断
                if err_info["trigger_safety_stop"]:
                    safety_triggered = True
                    failed_count += 1
                    self.trigger_safety_pause(
                        account_id,
                        category=err_info["category"],
                        reason=err,
                        cooldown_hours=int(err_info.get("cooldown_hours") or 6),
                        label=str(err_info.get("short_label") or "安全停止"),
                    )
                    break

                is_perm, status_lbl = _classify_delete_error(err)
                if is_perm:
                    skipped_count += 1
                    with self._lock:
                        st.pending_deletes = [p for p in st.pending_deletes if str(p.get("media_id") or "") != mid]
                        st.skipped_deletes[mid] = status_lbl
                        if status_lbl == "削除不可(権限)":
                            st.perm_delete_failed_token_fp = cur_tok_fp
                            # 同じトークンでは他の『削除不可(権限)』も同様に失敗するため一時除外し無駄なAPI連打を防止
                            rem_perm = [p for p in st.pending_deletes if p.get("was_perm_skipped") == "1"]
                            if rem_perm:
                                rem_ids = {str(p.get("media_id") or "") for p in rem_perm}
                                st.pending_deletes = [p for p in st.pending_deletes if str(p.get("media_id") or "") not in rem_ids]
                                for rmid in rem_ids:
                                    if rmid:
                                        st.skipped_deletes[rmid] = status_lbl
                        self._save_rotation_file()
                    mark_apiai_history_delete_skipped(excel_path, mid, status_label=status_lbl)
                    if status_lbl == "削除不可(権限)":
                        self.log(
                            f"[{account_id}] 自動削除スキップ (ID={mid} / {status_lbl}): {err} → 同じトークンでの無限リトライを防止しました（トークン変更時または手動再削除時に自動で再試行します）"
                        )
                        break
                    else:
                        self.log(
                            f"[{account_id}] 自動削除スキップ (ID={mid} / {status_lbl}): {err} → 無限リトライ防止のため自動削除対象から除外しました"
                        )
                else:
                    # 失敗してもやり直しは1回まで（初回 + やり直し1回 = 計2回で停止）
                    failed_count += 1
                    prev_fails = int(str(row.get("fail_count") or "0") or "0")
                    new_fails = prev_fails + 1
                    if new_fails >= 2 or not err_info["allow_retry"]:
                        with self._lock:
                            st.pending_deletes = [p for p in st.pending_deletes if str(p.get("media_id") or "") != mid]
                            st.skipped_deletes[mid] = "削除失敗(再試行済)"
                            self._save_rotation_file()
                        mark_apiai_history_delete_skipped(excel_path, mid, status_label="削除失敗(再試行済)")
                        self.log(f"[{account_id}] 自動削除失敗 (ID={mid}): {err} → やり直し上限(1回)に達したため自動再試行を停止しました")
                    else:
                        wait_m = 15
                        retry_at = (datetime.now() + timedelta(minutes=wait_m)).strftime(DT_FMT)
                        with self._lock:
                            for p in st.pending_deletes:
                                if str(p.get("media_id") or "") == mid:
                                    p["fail_count"] = str(new_fails)
                                    p["retry_after"] = retry_at
                                    p["force_now"] = ""
                                    break
                            self._save_rotation_file()
                        self.log(f"[{account_id}] 自動削除失敗 (ID={mid}): {err} → {wait_m}分後に1回だけ再試行します (やり直し残1回)")
            time.sleep(0.4)

        if deleted_count > 0 or failed_count > 0 or skipped_count > 0 or not silent:
            notes = []
            if safety_triggered:
                notes.append("🛡安全停止発動")
            if failed_count > 0:
                notes.append(f"失敗: {failed_count}件")
            if skipped_count > 0:
                notes.append(f"権限/不在スキップ: {skipped_count}件")
            suffix = f"（{' / '.join(notes)}）" if notes else ""
            msg = f"{deleted_count}件を削除しました{suffix}"
            self.log(f"[{account_id}] 自動削除チェック完了: {msg}")
            if deleted_count > 0 and not safety_triggered:
                st.last_result = f"自動削除完了 ({deleted_count}件 / {datetime.now().strftime('%H:%M')})"
                self._save_rotation_file()
            self._notify()
            return deleted_count, msg
        return deleted_count, f"{deleted_count}件を削除しました"

    def reset_post_wait_and_execute(
        self,
        account_id: str,
        excel_path: str,
        bypass_daily_limit: bool = True,
    ) -> Tuple[bool, str]:
        """ポスト待機時間をリセットして即時投稿を実行し、完了後に新しい待機時間を再設定して保存する"""
        if self.is_safety_paused(account_id):
            st = self.get_state(account_id)
            until_s = st.safety_paused_until.strftime("%m/%d %H:%M") if st.safety_paused_until else "-"
            msg = f"安全停止クールダウン中（解除予定: {until_s}）のため即時投稿をブロックしました。再開する場合は先に『🛡 安全停止解除』を押してください。"
            self.log(f"[{account_id}] {msg}")
            return False, msg

        st = self.get_state(account_id)
        now = datetime.now()
        with self._lock:
            st.next_run_at = now
            self._save_rotation_file()
        self.log(f"[{account_id}] ポスト待機時間をリセットしました → 即時投稿を実行します")
        self._notify()

        ok, msg = self.execute_post_once(account_id, excel_path, from_scheduler=False)
        refreshed_cfg = load_apiai_config(excel_path, account_id)
        if ok:
            post_day = datetime.now().strftime("%Y-%m-%d")
            after_cnt = self.get_today_post_count(account_id, refreshed_cfg, today_str=post_day)
            if not bypass_daily_limit and refreshed_cfg.daily_post_limit > 0 and after_cnt >= refreshed_cfg.daily_post_limit:
                st.status = f"本日上限({after_cnt}/{refreshed_cfg.daily_post_limit})"
                st.next_run_at = None
                self._save_rotation_file()
            else:
                self._schedule_next(st, refreshed_cfg)
                if st.next_run_at:
                    self.log(f"[{account_id}] 即時投稿完了 → 次回ポスト予定を {st.next_run_at.strftime('%m/%d %H:%M:%S')} に更新しました")
        elif not self.is_safety_paused(account_id):
            if self._running:
                self._schedule_next(st, refreshed_cfg)
        self._notify()
        return ok, msg

    def reset_delete_wait_and_execute(
        self,
        account_id: str,
        excel_path: str,
        ignore_disabled: bool = True,
        include_permission_skipped: bool = True,
    ) -> Tuple[int, str]:
        """削除待機時間をリセット(即時期限化)して対象ポスト（削除不可(権限)含む）を今すぐ削除する"""
        if self.is_safety_paused(account_id):
            st = self.get_state(account_id)
            until_s = st.safety_paused_until.strftime("%m/%d %H:%M") if st.safety_paused_until else "-"
            msg = f"安全停止クールダウン中（解除予定: {until_s}）のため即時削除をブロックしました。再開する場合は先に『🛡 安全停止解除』を押してください。"
            self.log(f"[{account_id}] {msg}")
            return 0, msg

        cfg = load_apiai_config(excel_path, account_id)
        del_cfg = load_auto_delete_config(excel_path)
        st = self.get_state(account_id)
        if include_permission_skipped:
            with self._lock:
                st.perm_delete_failed_token_fp = ""
        self.sync_account_from_excel(
            account_id,
            excel_path,
            cfg=cfg,
            del_cfg=del_cfg,
            include_permission_skipped=include_permission_skipped,
        )

        now_str = datetime.now().strftime(DT_FMT)
        reset_map: Dict[str, str] = {}
        with self._lock:
            for p in st.pending_deletes:
                mid = str(p.get("media_id") or "").strip()
                if mid:
                    p["scheduled_delete_at"] = now_str
                    p["force_now"] = "1"
                    reset_map[mid] = now_str
            self._save_rotation_file()

        if reset_map:
            try:
                update_apiai_history_scheduled_delete(excel_path, reset_map)
            except Exception:
                pass

        self.log(f"[{account_id}] 削除待機時間をリセットしました（対象: {len(reset_map)}件）→ 即時削除を実行します")
        self._notify()
        if not reset_map:
            return 0, "削除対象の投稿はありません"

        return self.run_auto_delete_for_account(
            account_id,
            excel_path,
            silent=False,
            force_due_now=True,
            ignore_enabled=ignore_disabled,
            include_permission_skipped=include_permission_skipped,
        )

    def reset_all_waits_and_execute(
        self,
        account_id: str,
        excel_path: str,
        ignore_disabled_delete: bool = True,
        bypass_daily_limit: bool = True,
    ) -> Tuple[bool, str]:
        """
        削除待機・ポスト待機の順に両方リセットして即時実行する。
        （先に既存ポストを削除してから新規投稿することで、新規投稿が直後に消えるのを防止）
        """
        del_cnt, del_msg = self.reset_delete_wait_and_execute(
            account_id,
            excel_path,
            ignore_disabled=ignore_disabled_delete,
        )
        ok_post, post_msg = self.reset_post_wait_and_execute(
            account_id,
            excel_path,
            bypass_daily_limit=bypass_daily_limit,
        )
        summary = f"【即時削除】{del_msg}\n\n【即時投稿】{'成功' if ok_post else '失敗'}: {post_msg}"
        return ok_post, summary
