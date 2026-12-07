# -*- coding: utf-8 -*-
"""
マルチアカウント APIAI スケジューラエンジン (scheduler_engine.py)
================================================================================
- バックグラウンドスレッドで複数アカウントを軽量同時監視
- 各アカウントごとの実行時間帯・曜日・ランダム間隔・NGフィルタ・自動削除を実行
"""
import hashlib
import json
import os
import random
import re
import threading
import time
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import Any, Callable, Dict, List, Optional, Tuple

from .excel_store import (
    ApiAiAccountConfig,
    append_apiai_history,
    count_today_posts,
    extract_timestamp_from_text,
    load_active_ng_phrases,
    load_apiai_config,
    load_auto_delete_config,
    mark_apiai_history_deleted,
    save_apiai_fields,
)
from .http_ai_generator import _pick_theme_item, generate_apiai_post_text, pick_selected_theme
from .threads_api import ThreadsApiClient


WEEKDAY_MAP = {"月": 0, "火": 1, "水": 2, "木": 3, "金": 4, "土": 5, "日": 6}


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


@dataclass
class AccountRuntimeState:
    account_id: str
    status: str = "待機中"
    next_run_at: Optional[datetime] = None
    last_result: str = "-"
    post_count: int = 0
    rotation_index: int = 0
    today_date: str = ""
    today_post_count: int = 0
    daily_limit_logged_date: str = ""
    last_token_refresh_at: str = ""
    token_fingerprint: str = ""
    last_token_check: Optional[datetime] = None
    last_delete_check: Optional[datetime] = None


class ApiAiSchedulerEngine:
    def __init__(
        self,
        log_dir: str,
        on_log: Optional[Callable[[str], None]] = None,
        on_state_change: Optional[Callable[[], None]] = None,
    ):
        self.log_dir = log_dir
        self._on_log = on_log
        self._on_state_change = on_state_change
        self._lock = threading.RLock()
        self._stop_event = threading.Event()
        self._thread: Optional[threading.Thread] = None
        self._running = False
        self._accounts: Dict[str, str] = {}  # account_id -> excel_path
        self._states: Dict[str, AccountRuntimeState] = {}
        self._state_file = os.path.join(os.path.dirname(os.path.abspath(log_dir)), "apiai_rotation_state.json")
        self._persisted_rotations: Dict[str, Dict[str, Any]] = self._load_rotation_file()

    def _load_rotation_file(self) -> Dict[str, Dict[str, Any]]:
        try:
            if os.path.isfile(self._state_file):
                with open(self._state_file, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                if isinstance(raw, dict):
                    out: Dict[str, Dict[str, Any]] = {}
                    for k, v in raw.items():
                        if isinstance(v, dict):
                            out[str(k)] = {
                                "rotation_index": max(0, int(v.get("rotation_index", 0))),
                                "post_count": max(0, int(v.get("post_count", 0))),
                                "today_date": str(v.get("today_date") or ""),
                                "today_post_count": max(0, int(v.get("today_post_count", 0))),
                                "last_token_refresh_at": str(v.get("last_token_refresh_at") or ""),
                                "token_fingerprint": str(v.get("token_fingerprint") or ""),
                            }
                        elif isinstance(v, int):
                            out[str(k)] = {
                                "rotation_index": max(0, v),
                                "post_count": 0,
                                "today_date": "",
                                "today_post_count": 0,
                                "last_token_refresh_at": "",
                                "token_fingerprint": "",
                            }
                    return out
        except Exception:
            pass
        return {}

    def _save_rotation_file(self) -> None:
        try:
            data: Dict[str, Dict[str, Any]] = dict(self._persisted_rotations)
            for acc_id, st in self._states.items():
                data[acc_id] = {
                    "rotation_index": int(st.rotation_index),
                    "post_count": int(st.post_count),
                    "today_date": str(st.today_date or ""),
                    "today_post_count": int(st.today_post_count),
                    "last_token_refresh_at": str(st.last_token_refresh_at or ""),
                    "token_fingerprint": str(st.token_fingerprint or ""),
                }
            self._persisted_rotations = data
            tmp_path = self._state_file + ".tmp"
            with open(tmp_path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            os.replace(tmp_path, self._state_file)
        except Exception:
            pass

    @property
    def is_running(self) -> bool:
        return self._running

    def log(self, msg: str) -> None:
        stamp = datetime.now().strftime("%H:%M:%S")
        line = f"[{stamp}] {msg}"
        try:
            os.makedirs(self.log_dir, exist_ok=True)
            log_file = os.path.join(self.log_dir, f"apiai_{datetime.now().strftime('%Y%m%d')}.log")
            with open(log_file, "a", encoding="utf-8") as f:
                f.write(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}\n")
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
        saved = self._persisted_rotations.get(account_id, {})
        return AccountRuntimeState(
            account_id=account_id,
            rotation_index=int(saved.get("rotation_index", 0)),
            post_count=int(saved.get("post_count", 0)),
            today_date=str(saved.get("today_date") or ""),
            today_post_count=int(saved.get("today_post_count", 0)),
            last_token_refresh_at=str(saved.get("last_token_refresh_at") or ""),
            token_fingerprint=str(saved.get("token_fingerprint") or ""),
        )

    def set_accounts(self, accounts: List[Tuple[str, str]]) -> None:
        with self._lock:
            self._accounts = {acc_id: path for acc_id, path in accounts}
            for acc_id in self._accounts:
                if acc_id not in self._states:
                    self._states[acc_id] = self._build_state_from_saved(acc_id)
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

    def get_today_post_count(self, account_id: str, cfg: ApiAiAccountConfig, today_str: str = "") -> int:
        day = today_str or datetime.now().strftime("%Y-%m-%d")
        excel_cnt = count_today_posts(cfg.history_rows, today_str=day)
        st = self.get_state(account_id)
        mem_cnt = st.today_post_count if st.today_date == day else 0
        return max(excel_cnt, mem_cnt)

    def record_token_refreshed(self, account_id: str, access_token: str, when: Optional[datetime] = None) -> None:
        now_dt = when or datetime.now()
        st = self.get_state(account_id)
        with self._lock:
            st.token_fingerprint = _token_fingerprint(access_token)
            st.last_token_refresh_at = now_dt.strftime("%Y-%m-%d %H:%M:%S")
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
                st.last_token_refresh_at = info["effective_last_at"].strftime("%Y-%m-%d %H:%M:%S")
                self._save_rotation_file()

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
            st.last_result = f"トークン自動延長済 ({now.strftime('%m/%d %H:%M')})"
            self.log(f"[{account_id}] 長期トークンを自動延長しました（有効期間 約{days}日 / 次回: {acc_cfg.token_refresh_days}日後）")
            self._notify()
            return True, f"延長完了 (約{days}日)"

        self.log(f"[{account_id}] 長期トークン自動延長失敗: {err}")
        return False, err

    def start(self) -> None:
        with self._lock:
            if self._running:
                return
            self._stop_event.clear()
            self._running = True
            now = datetime.now()
            today_str = now.strftime("%Y-%m-%d")
            for acc_id, path in self._accounts.items():
                st = self.get_state(acc_id)
                cfg = load_apiai_config(path, acc_id)
                if cfg.found and cfg.enabled and cfg.access_token:
                    today_cnt = self.get_today_post_count(acc_id, cfg, today_str=today_str)
                    if cfg.daily_post_limit > 0 and today_cnt >= cfg.daily_post_limit:
                        st.status = f"本日上限({today_cnt}/{cfg.daily_post_limit})"
                        st.next_run_at = None
                    else:
                        if st.next_run_at is None or st.next_run_at < now:
                            # 初回は 8〜35秒後に分散起動（同時集中を避ける）
                            st.next_run_at = now + timedelta(seconds=random.randint(8, 35))
                        st.status = "監視中"
                else:
                    st.status = "無効/未設定"
                    st.next_run_at = None
            self._thread = threading.Thread(target=self._loop, name="ApiAiScheduler", daemon=True)
            self._thread.start()
        self.log("自動監視を開始しました（純API・ブラウザ不使用モード）")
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
        self.log("自動監視を停止しました")
        self._notify()

    def _schedule_next(self, st: AccountRuntimeState, cfg: ApiAiAccountConfig) -> None:
        mins = random.randint(max(1, cfg.interval_min), max(cfg.interval_min, cfg.interval_max))
        st.next_run_at = datetime.now() + timedelta(minutes=mins)

    def _loop(self) -> None:
        while not self._stop_event.is_set():
            with self._lock:
                items = list(self._accounts.items())
            now = datetime.now()
            for acc_id, path in items:
                if self._stop_event.is_set():
                    break
                st = self.get_state(acc_id)
                try:
                    cfg = load_apiai_config(path, acc_id)
                except Exception as e:
                    st.last_result = f"Excel読込失敗: {e}"
                    continue

                if not cfg.found or not cfg.enabled or not cfg.access_token:
                    st.status = "無効/未設定"
                    st.next_run_at = None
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

                # 2. 自動削除チェック（分・秒設定にも対応し60秒ごとに確認）
                if st.last_delete_check is None or (now - st.last_delete_check) >= timedelta(seconds=60):
                    st.last_delete_check = now
                    try:
                        self.run_auto_delete_for_account(acc_id, path, silent=True)
                    except Exception as e:
                        self.log(f"[{acc_id}] 自動削除チェックエラー: {e}")

                # 3. 1日の最大投稿数上限チェック
                today_str = now.strftime("%Y-%m-%d")
                today_cnt = self.get_today_post_count(acc_id, cfg, today_str=today_str)
                if cfg.daily_post_limit > 0 and today_cnt >= cfg.daily_post_limit:
                    cap_status = f"本日上限({today_cnt}/{cfg.daily_post_limit})"
                    if st.status != cap_status or st.next_run_at is not None:
                        st.status = cap_status
                        st.next_run_at = None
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
                        self._notify()
                        continue
                    self.execute_post_once(acc_id, path, from_scheduler=True)
                    # 投稿直後に本日上限へ達したか確認
                    post_now = datetime.now()
                    post_day = post_now.strftime("%Y-%m-%d")
                    refreshed_cfg = load_apiai_config(path, acc_id)
                    after_cnt = self.get_today_post_count(acc_id, refreshed_cfg, today_str=post_day)
                    if refreshed_cfg.daily_post_limit > 0 and after_cnt >= refreshed_cfg.daily_post_limit:
                        st.status = f"本日上限({after_cnt}/{refreshed_cfg.daily_post_limit})"
                        st.next_run_at = None
                        st.daily_limit_logged_date = post_day
                        self.log(f"[{acc_id}] 本日の最大投稿数上限({after_cnt}/{refreshed_cfg.daily_post_limit}件)に達しました。明日まで自動投稿を待機します")
                    else:
                        self._schedule_next(st, refreshed_cfg)
                        if self._running:
                            st.status = "監視中"
                    self._notify()

            self._stop_event.wait(3.0)

    def execute_post_once(self, account_id: str, excel_path: str, from_scheduler: bool = False) -> Tuple[bool, str]:
        st = self.get_state(account_id)
        st.status = "投稿中"
        self._notify()
        try:
            cfg = load_apiai_config(excel_path, account_id)
            if not cfg.found:
                msg = "APIAIシートが見つかりません"
                st.last_result = msg
                self.log(f"[{account_id}] {msg}")
                return False, msg
            if not cfg.access_token:
                msg = "Threadsアクセストークンが未設定です（A8セル）"
                st.last_result = msg
                self.log(f"[{account_id}] {msg}")
                return False, msg

            ng_phrases = load_active_ng_phrases(excel_path)
            recent_texts = [h["text"] for h in reversed(cfg.history_rows[-5:]) if h.get("text")]
            selected_theme = pick_selected_theme(cfg.prompts, st.rotation_index)

            theme_log = f" / テーマ: {selected_theme}" if selected_theme else ""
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
                st.last_result = msg
                self.log(f"[{account_id}] {msg}")
                return False, msg

            # ユーザーIDが空欄だった場合は自動取得値をExcelへ書き戻す
            if not cfg.user_id and pub_data.get("user_id"):
                save_apiai_fields(excel_path, {"user_id": pub_data["user_id"]})

            now_dt = datetime.now()
            posted_at = now_dt.strftime("%Y-%m-%d %H:%M")
            media_id = pub_data.get("media_id", "")
            permalink = pub_data.get("permalink", "")

            # 自動削除設定から削除予定時刻を算出
            scheduled_delete_at = ""
            try:
                del_cfg = load_auto_delete_config(excel_path)
                if del_cfg.found and del_cfg.enabled:
                    if "件数" in del_cfg.mode or "上限" in del_cfg.mode:
                        scheduled_delete_at = f"上限{del_cfg.max_keep}件超過時"
                    elif "日時" in del_cfg.mode and del_cfg.cutoff_datetime:
                        scheduled_delete_at = del_cfg.cutoff_datetime
                    else:
                        lo_s = max(1.0, float(del_cfg.min_seconds))
                        hi_s = max(lo_s, float(del_cfg.max_seconds))
                        delay_sec = random.uniform(lo_s, hi_s)
                        scheduled_delete_at = (now_dt + timedelta(seconds=delay_sec)).strftime("%Y-%m-%d %H:%M")
            except Exception:
                pass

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
            if not ok_h and h_err:
                self.log(f"[{account_id}] 履歴追記警告: {h_err}")

            today_day = now_dt.strftime("%Y-%m-%d")
            st.post_count += 1
            st.rotation_index += 1
            if st.today_date == today_day:
                st.today_post_count = max(st.today_post_count, count_today_posts(cfg.history_rows, today_str=today_day)) + 1
            else:
                st.today_date = today_day
                st.today_post_count = count_today_posts(cfg.history_rows, today_str=today_day) + 1
            with self._lock:
                self._save_rotation_file()
            st.last_result = f"投稿成功 ({posted_at} / {used_engine})"
            self.log(f"[{account_id}] 投稿完了! ID={media_id} {permalink}")
            return True, f"投稿完了 (ID: {media_id})\n\n{post_text}"
        finally:
            if not from_scheduler:
                st.status = "監視中" if self._running else "待機中"
            self._notify()

    def run_auto_delete_for_account(self, account_id: str, excel_path: str, silent: bool = False) -> Tuple[int, str]:
        del_cfg = load_auto_delete_config(excel_path)
        if not del_cfg.found or not del_cfg.enabled:
            return 0, "自動削除設定が無効です"
        cfg = load_apiai_config(excel_path, account_id)
        if not cfg.access_token:
            return 0, "アクセストークン未設定"

        active_posts = [h for h in cfg.history_rows if h.get("media_id") and h.get("status") == "投稿済"]
        if not active_posts:
            return 0, "削除対象の投稿はありません"

        now = datetime.now()
        targets: List[Dict[str, str]] = []
        mode = del_cfg.mode

        if "件数" in mode or "上限" in mode:
            keep = max(0, del_cfg.max_keep)
            if len(active_posts) > keep:
                targets = active_posts[: len(active_posts) - keep]
        elif "日時" in mode and del_cfg.cutoff_datetime:
            cutoff = _parse_dt(del_cfg.cutoff_datetime)
            if cutoff:
                for row in active_posts:
                    dt = _parse_dt(row.get("posted_at", ""))
                    if dt and dt <= cutoff:
                        targets.append(row)
        else:
            # デフォルト: 時間経過（削除予定時刻があれば優先、なければ投稿時刻 + 最小経過時間）
            min_sec = max(1.0, float(del_cfg.min_seconds))
            for row in active_posts:
                sched_dt = _parse_dt(row.get("scheduled_delete_at", ""))
                if sched_dt is not None:
                    if now >= sched_dt:
                        targets.append(row)
                    continue
                dt = _parse_dt(row.get("posted_at", ""))
                if dt and (dt + timedelta(seconds=min_sec)) <= now:
                    targets.append(row)

        if del_cfg.max_count_per_run > 0 and len(targets) > del_cfg.max_count_per_run:
            targets = targets[: del_cfg.max_count_per_run]

        deleted_count = 0
        for row in targets:
            mid = row["media_id"]
            ok, err = ThreadsApiClient.delete_post(cfg.access_token, mid)
            if ok:
                done_at = datetime.now().strftime("%Y-%m-%d %H:%M")
                mark_apiai_history_deleted(excel_path, mid, deleted_at=done_at)
                deleted_count += 1
                self.log(f"[{account_id}] 自動削除完了: ID={mid} ({done_at})")
            else:
                self.log(f"[{account_id}] 自動削除失敗 (ID={mid}): {err}")
            time.sleep(0.5)

        if deleted_count > 0 or not silent:
            self.log(f"[{account_id}] 自動削除チェック完了: {deleted_count}件削除")
        return deleted_count, f"{deleted_count}件を削除しました"
