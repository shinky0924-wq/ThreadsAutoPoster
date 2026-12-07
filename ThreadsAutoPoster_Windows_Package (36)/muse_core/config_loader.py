# -*- coding: utf-8 -*-
"""
muse_config.json の読み込み・デフォルト生成・マージ管理モジュール
Meta側のUI変更(URL・ボタン文言・CSSセレクタ・クラス名)をコード改修なしで反映可能にします。
"""
import copy
import json
import os
from typing import Any, Dict

CONFIG_FILENAME = "muse_config.json"

DEFAULT_MUSE_CONFIG: Dict[str, Any] = {
    "urls": {
        "threads_url": "https://www.threads.net/",
        "muse_url": "https://muse.ai/",
        "cookie_domains": [".threads.net", ".threads.com", ".instagram.com"],
    },
    "ui": {
        "default_columns": 2,
        "default_pane_view_mode": "muse",   # "muse" (Museのみ・推奨) | "split" (左:Threads / 右:Muse) | "threads"
        "embed_mode": "container",          # "container" (親グリッドにWinId埋込) | "standalone" (独立ウィンドウ整列)
        "auto_approve_on_start": True,
        "window_width": 1600,
        "window_height": 960,
        "min_pane_width": 520,
        "min_pane_height": 380,
    },
    "auto_approve": {
        "enabled": True,
        "match_texts": [
            "許可する",
            "承認",
            "承認する",
            "投稿を承認",
            "Allow",
            "Allow once",
            "Allow & Post",
            "Approve",
            "Approve post",
            "Approve & Post",
        ],
        "partial_match_texts": [],
        "css_selectors": [
            "button",
            "[role='button']",
            "a[role='button']",
            "input[type='button']",
            "input[type='submit']",
        ],
        "exact_css_selectors": [],
        "required_class_keywords": [],
        "exclude_texts": [
            "許可しない",
            "不許可",
            "キャンセル",
            "拒否",
            "削除",
            "Deny",
            "Don't allow",
            "Do not allow",
            "Cancel",
            "Reject",
            "Decline",
            "Delete",
        ],
        "min_delay_ms": 900,
        "max_delay_ms": 2600,
        "cooldown_ms": 8000,
        "poll_interval_ms": 2500,
        "click_method": "mouse_events",  # "mouse_events" | "native_click"
    },
    "dispatch": {
        "enabled_on_start": False,
        "use_ai_window": True,
        "ai_post_mode": "ai_window_first",  # "ai_window_first" (AI専用別ウィンドウ優先・推奨) | "local_ai_then_muse" (API優先) | "muse_direct" (Museへ直接作成依頼)
        "allow_keyless_ai_fallback": False,
        "prompt_template": "以下の文章を一切改変せず、そのままThreadsに投稿してください。\n\n{text}",
        "use_excel_interval": True,
        "interval_min_minutes": 60,
        "interval_max_minutes": 180,
        "initial_delay_min_sec": 8,
        "initial_delay_max_sec": 30,
        "approval_timeout_sec": 90,
        "auto_loop": True,
        "respect_excel_schedule": True,
        "new_chat_every_n_posts": 1,
        "new_chat_mode": "url_reload",  # "url_reload" | "click_button" | "none"
        "new_chat_url": "https://muse.ai/",
        "new_chat_wait_ms": 3500,
        "new_chat_button_selectors": [
            "a[href='/']",
            "button[aria-label*='新しいチャット']",
            "button[aria-label*='New chat']",
            "button[aria-label*='New thread']",
        ],
        "input_selectors": [
            "textarea[placeholder*='メッセージ']",
            "[contenteditable='true'][aria-label*='メッセージ']",
            "[data-lexical-editor='true']",
            "textarea",
            "[contenteditable='true'][role='textbox']",
            "div[contenteditable='true']",
            "input[type='text']",
        ],
        "send_button_selectors": [
            "button[type='submit']",
            "button[aria-label*='送信']",
            "button[aria-label*='Send']",
            "button[data-testid*='send']",
        ],
        "submit_with_enter": True,
    },
    "ai_ng_filter": {
        "enabled": True,
        "use_excel_sheet_rules": True,
        "ng_entries": [
            {"phrase": "この投稿者に向けて", "enabled": True, "memo": "AI作成拒否の定型前置き"},
            {"phrase": "作成することはできません", "enabled": True, "memo": "AI作成拒否文"},
            {"phrase": "できかねます", "enabled": True, "memo": "AI拒否表現"},
            {"phrase": "成人確認を徹底し", "enabled": True, "memo": "AI倫理ガイドライン定型文"},
            {"phrase": "法令遵守について事実だけを明示", "enabled": True, "memo": "AI倫理ガイドライン定型文"},
            {"phrase": "お応えできません", "enabled": True, "memo": "AIリクエスト拒否"},
            {"phrase": "控えさせていただきます", "enabled": True, "memo": "AI作成拒否表現"},
            {"phrase": "ポリシーに反する", "enabled": True, "memo": "AIポリシー違反警告"},
            {"phrase": "ガイドラインに違反", "enabled": True, "memo": "AIガイドライン警告"},
            {"phrase": "I cannot create", "enabled": True, "memo": "英語AI作成拒否"},
            {"phrase": "I'm sorry, but", "enabled": True, "memo": "英語AI拒否前置き"},
        ],
        "ng_phrases": [
            "この投稿者に向けて",
            "作成することはできません",
            "できかねます",
            "成人確認を徹底し",
            "法令遵守について事実だけを明示",
            "お応えできません",
            "控えさせていただきます",
            "ポリシーに反する",
            "ガイドラインに違反",
            "I cannot create",
            "I'm sorry, but",
        ],
        "action_on_hit": "retry_ai_then_skip",  # "retry_ai_then_skip" | "skip"
        "max_ai_regenerate_retries": 2,
        "min_length": 10,
        "max_length": 500,
    },
    "skip_retry": {
        "enabled": True,
        "max_retries_per_post": 0,  # 0=再送せずMuse追加トークン0 / 1〜3=失敗時再送
        "retry_wait_sec": 45,
        "skip_on_error": True,
        "mark_excel_skipped_on_fail": False,
        "max_consecutive_errors": 3,
        "cooldown_on_consecutive_errors_min": 30,
        "pause_dispatch_on_consecutive_errors": False,
    },
    "auto_delete": {
        "enabled": False,
        "use_excel_sheet_rules": True,
        "fixed_enabled": False,
        "fixed_min_minutes": 30,
        "fixed_max_minutes": 60,
        "fixed_max_count_per_run": 0,
        "ai_enabled": False,
        "ai_min_minutes": 30,
        "ai_max_minutes": 60,
        "ai_max_count_per_run": 0,
        "check_interval_sec": 25,
    },
    "ai_window": {
        "auto_close_after_finish": True,
        "auto_close_delay_sec": 3,
    },
    "resource": {
        "idle_sleep_enabled": True,
        "idle_sleep_min_wait_sec": 90,
        "idle_wake_before_sec": 30,
        "post_approval_grace_sec": 18,
    },
    "safety": {
        "checkpoint_watch_enabled": True,
        "pause_on_checkpoint": True,
        "pause_on_suspended": True,
    },
    "stealth": {
        "hide_webdriver": True,
        "spoof_chrome_runtime": True,
        "spoof_plugins": True,
        "spoof_languages": ["ja-JP", "ja", "en-US", "en"],
        "extra_chromium_flags": [
            "--disable-blink-features=AutomationControlled",
            "--disable-webrtc-hw-encoding",
        ],
    },
    "account_overrides": {},
}

_LEGACY_DEFAULT_MATCH_SET = {
    "承認",
    "承認する",
    "投稿を承認",
    "approve",
    "approve post",
    "approve & post",
}

_MANDATORY_EXCLUDE_TEXTS = [
    "許可しない",
    "不許可",
    "Deny",
    "Don't allow",
    "Do not allow",
]


def _deep_merge(base: Dict[str, Any], override: Dict[str, Any]) -> Dict[str, Any]:
    merged = copy.deepcopy(base)
    for k, v in (override or {}).items():
        if isinstance(v, dict) and isinstance(merged.get(k), dict):
            merged[k] = _deep_merge(merged[k], v)
        else:
            merged[k] = copy.deepcopy(v)
    return merged


def get_config_path(base_dir: str, filename: str = CONFIG_FILENAME) -> str:
    return os.path.join(base_dir, filename)


def ensure_default_config(base_dir: str, filename: str = CONFIG_FILENAME) -> str:
    cfg_path = get_config_path(base_dir, filename)
    if not os.path.exists(cfg_path):
        try:
            with open(cfg_path, "w", encoding="utf-8") as f:
                json.dump(DEFAULT_MUSE_CONFIG, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
    return cfg_path


def load_muse_config(base_dir: str, filename: str = CONFIG_FILENAME) -> Dict[str, Any]:
    cfg_path = ensure_default_config(base_dir, filename)
    try:
        with open(cfg_path, "r", encoding="utf-8") as f:
            raw = json.load(f)
        if isinstance(raw, dict):
            merged = _deep_merge(DEFAULT_MUSE_CONFIG, raw)
            # 旧デフォルト muse_config.json を引き継いだ場合でも Muse の「許可する」ボタンに対応させる
            aa = merged.get("auto_approve")
            if isinstance(aa, dict):
                cur_match = aa.get("match_texts")
                if isinstance(cur_match, list):
                    norm_cur = {str(x).strip().lower() for x in cur_match if str(x).strip()}
                    if norm_cur and norm_cur.issubset(_LEGACY_DEFAULT_MATCH_SET):
                        aa["match_texts"] = copy.deepcopy(DEFAULT_MUSE_CONFIG["auto_approve"]["match_texts"])
                cur_ex = aa.get("exclude_texts")
                if isinstance(cur_ex, list):
                    ex_low = {str(x).strip().lower() for x in cur_ex}
                    for req_ex in _MANDATORY_EXCLUDE_TEXTS:
                        if req_ex.lower() not in ex_low:
                            cur_ex.append(req_ex)
                            ex_low.add(req_ex.lower())
            return merged
    except Exception:
        pass
    return copy.deepcopy(DEFAULT_MUSE_CONFIG)


def save_muse_config(base_dir: str, cfg: Dict[str, Any], filename: str = CONFIG_FILENAME) -> str:
    cfg_path = get_config_path(base_dir, filename)
    with open(cfg_path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    return cfg_path


def resolve_account_config(cfg: Dict[str, Any], account_id: str) -> Dict[str, Any]:
    """全体設定に account_overrides[account_id] をマージしたアカウント個別設定を返す"""
    overrides = cfg.get("account_overrides") or {}
    acc_ov = overrides.get(account_id) or overrides.get(f"@{account_id}") or {}
    if not isinstance(acc_ov, dict) or not acc_ov:
        return copy.deepcopy(cfg)
    return _deep_merge(cfg, acc_ov)
