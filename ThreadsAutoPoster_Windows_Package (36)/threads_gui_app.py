# -*- coding: utf-8 -*-
"""
Threads AutoPoster - Windows GUI アプリケーション (.exe対応)
============================================================
標準の tkinter を使用しているため、追加のGUIライブラリ不要でEXE化可能。
EXE化後のパス解決（sys.frozen）に対応済み。
openpyxlによる軽量・安全なExcel直接読み込み＆更新（NumPy/Pandas不要）。
【対応項目】
- アカウント情報.xlsx: アカウントID, auth_token (アカウント名/sessionidも自動対応)
- 投稿エクセル: ポスト文章 (ツイート文章/投稿本文も自動対応), 設定セルにimage.png, ポスト文章内のimage2.pngも自動検出
- exe起動時のExcel自動読み込み＆「Excel再読み込み」「Excel選択」機能
"""

import os
import sys
import json
import time
import random
import re
import threading
import unicodedata
from datetime import datetime, timedelta

# EXE実行時とPythonスクリプト実行時の基準ディレクトリを自動判別
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Windows pythonw.exe 実行時は sys.stdout / sys.stderr が None になるため、安全なダミーを出力先に設定
if sys.stdout is None:
    try:
        sys.stdout = open(os.devnull, 'w', encoding='utf-8')
    except Exception:
        pass
if sys.stderr is None:
    try:
        sys.stderr = open(os.devnull, 'w', encoding='utf-8')
    except Exception:
        pass

def log_startup(msg):
    try:
        log_file = os.path.join(BASE_DIR, "startup_log.txt")
        with open(log_file, "a", encoding="utf-8") as f:
            now_str = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            f.write("[" + now_str + "] [PYTHON] " + str(msg) + chr(10))
    except Exception:
        pass

def log_error(msg, exc=None):
    """すべてのエラーを error_log.txt に永続保存"""
    try:
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_file = os.path.join(BASE_DIR, "error_log.txt")
        with open(log_file, "a", encoding="utf-8") as f:
            f.write(f"[{now_str}] [ERROR] {msg}\n")
            if exc:
                import traceback
                f.write("".join(traceback.format_exception(type(exc), exc, exc.__traceback__)) + "\n")
            f.flush()
    except Exception:
        pass

def log_execution(msg):
    """すべての実行ログを execution_log.txt に永続保存"""
    try:
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_file = os.path.join(BASE_DIR, "execution_log.txt")
        with open(log_file, "a", encoding="utf-8") as f:
            f.write(f"[{now_str}] {msg}\n")
            f.flush()
    except Exception:
        pass

LOG_DIR = os.path.join(BASE_DIR, "log")
IMAGES_DIR = os.path.join(BASE_DIR, "images")
SCREENSHOTS_DIR = os.path.join(BASE_DIR, "スクショ")
_THREAD_LOG_LOCAL = threading.local()
_KNOWN_ACCOUNT_NAMES = set()
_LOG_LEVEL_TAGS = {
    "INFO", "WARN", "WARNING", "ERROR", "SUCCESS", "DEBUG", "*", "PYTHON",
    "初回作成", "既存利用", "手動Chrome起動", "ブラウザ起動", "ブラウザ完全終了・省メモリ",
    "モード0: 上から順", "モード1: ランダム", "ポスト文章", "画像なし", "ステップ1", "ステップ2",
}

def sanitize_account_folder_name(account_name):
    if not account_name:
        return ""
    cleaned = str(account_name).strip().lstrip("@").strip()
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", cleaned)
    return cleaned.strip()

def get_account_log_path(account_name):
    clean_acc = sanitize_account_folder_name(account_name)
    os.makedirs(LOG_DIR, exist_ok=True)
    if not clean_acc:
        return os.path.join(LOG_DIR, "system.log")
    return os.path.join(LOG_DIR, f"{clean_acc}.log")

def sanitize_theme_folder_name(theme_name):
    if not theme_name:
        return ""
    cleaned = str(theme_name).strip()
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", cleaned)
    return cleaned.strip(" .")

def get_account_images_dir(account_name, create=True, theme_name=None):
    clean_acc = sanitize_account_folder_name(account_name)
    if create:
        os.makedirs(IMAGES_DIR, exist_ok=True)
    if not clean_acc:
        target_dir = IMAGES_DIR
    else:
        target_dir = os.path.join(IMAGES_DIR, clean_acc)
    if create:
        os.makedirs(target_dir, exist_ok=True)
    clean_theme = sanitize_theme_folder_name(theme_name) if theme_name else ""
    if clean_theme:
        target_dir = os.path.join(target_dir, clean_theme)
        if create:
            os.makedirs(target_dir, exist_ok=True)
    return target_dir

def extract_account_name_from_msg(msg):
    if not msg:
        return ""
    s_msg = str(msg)
    for m in re.finditer(r'\[([^\[\]\r\n]+)\]', s_msg):
        token = m.group(1).strip().lstrip("@").strip()
        if not token or token in _LOG_LEVEL_TAGS:
            continue
        if token in _KNOWN_ACCOUNT_NAMES:
            return token
        if re.match(r'^[a-zA-Z0-9._-]{2,64}$', token) and token.upper() != token:
            return token
    for known in sorted(_KNOWN_ACCOUNT_NAMES, key=len, reverse=True):
        if f"@{known}" in s_msg:
            return known
    return ""

def log_to_account_file(account_name, full_line):
    clean_acc = sanitize_account_folder_name(account_name)
    if not clean_acc:
        return
    try:
        acc_log_path = get_account_log_path(clean_acc)
        with open(acc_log_path, "a", encoding="utf-8") as f_acc:
            f_acc.write(full_line if full_line.endswith("\n") else (full_line + "\n"))
            f_acc.flush()
    except Exception:
        pass

try:
    os.makedirs(LOG_DIR, exist_ok=True)
    os.makedirs(IMAGES_DIR, exist_ok=True)
    os.makedirs(SCREENSHOTS_DIR, exist_ok=True)
except Exception:
    pass

log_startup("Python script execution started. sys.executable: " + str(sys.executable))
log_startup("Python version: " + str(sys.version.split()[0]) + " | Working dir: " + str(os.getcwd()))

# グローバル例外フック（クラッシュ時に一瞬で消えるのを防ぎ、crash_log.txt & error_log.txt 保存＆ダイアログ表示）
def global_excepthook(exc_type, exc_value, exc_traceback):
    import traceback
    err_str = "".join(traceback.format_exception(exc_type, exc_value, exc_traceback))
    now_str = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    log_startup(f"CRASH EXCEPTION: {exc_value}")
    try:
        with open(os.path.join(BASE_DIR, "crash_log.txt"), "w", encoding="utf-8") as f:
            f.write(err_str)
    except Exception:
        pass
    try:
        with open(os.path.join(BASE_DIR, "error_log.txt"), "a", encoding="utf-8") as f:
            f.write(f"\n{'='*60}\n[{now_str}] 【致命的起動クラッシュ】\n{err_str}\n{'='*60}\n")
    except Exception:
        pass
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, f"【Threads AutoPoster 起動エラー】\n\n{exc_value}\n\nエラーログを error_log.txt に保存しました。\n詳細をご確認ください。", "Threads AutoPoster エラー", 0x10)
    except Exception:
        print(err_str)

sys.excepthook = global_excepthook


# openpyxlの自動確認＆未導入時の自動インストール（--user指定で権限エラー防止）
HAS_OPENPYXL = False
try:
    import openpyxl
    HAS_OPENPYXL = True
    log_startup("openpyxl library loaded successfully")
except ImportError:
    log_startup("openpyxl missing, attempting pip install --user...")
    try:
        import subprocess
        subprocess.run([sys.executable, "-m", "pip", "install", "--user", "openpyxl"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=40)
        import openpyxl
        HAS_OPENPYXL = True
        log_startup("openpyxl installed and loaded successfully")
    except Exception as ie:
        log_startup(f"[WARN] openpyxl auto-install failed: {ie}")

try:
    import tkinter as tk
    from tkinter import ttk, messagebox, scrolledtext, filedialog
    log_startup("Tkinter GUI library loaded successfully")
except Exception as te:
    err_msg = f"【Tkinter未検出エラー】\n\nお使いのPython環境 ({sys.executable}) にGUI描画ライブラリ (Tkinter) が含まれていません。\n詳細: {te}\n\n【解決手順】\n同梱の「0_他のPCでもすぐ動く環境作成.bat」を実行して自動セットアップを行ってください。"
    log_startup(f"[ERROR] {err_msg}")
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, err_msg, "Threads AutoPoster - GUIエラー", 0x10)
    except Exception:
        pass
    sys.exit(1)

def find_account_file():
    candidates = [
        os.path.join(BASE_DIR, "アカウント情報.xlsx"),
        os.path.join(os.getcwd(), "アカウント情報.xlsx"),
        os.path.join(BASE_DIR, "account_info.xlsx"),
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    try:
        for f in os.listdir(BASE_DIR):
            if f.endswith(".xlsx") and ("アカウント" in f or "account" in f.lower()):
                return os.path.join(BASE_DIR, f)
    except Exception:
        pass
    return candidates[0]

def read_excel_records(filepath):
    if not filepath or not os.path.exists(filepath):
        return []

def _is_daily_greeting_sheet(sname, ws=None):
    """朝・昼・夜枠の専用『日常ポスト』システムシートかどうかをシート名＋構造で正確に判定（『日常ツイート』等のテーマシートと誤認しない）"""
    s = str(sname or "").strip()
    sl = s.lower()
    if not s:
        return False
    if ws is not None:
        try:
            rows = list(ws.iter_rows(max_row=10, values_only=True))
            if rows and any("枠名" in str(c or "") for c in (rows[0] or [])):
                return True
            hdr_idx = _find_post_header_row_in_sheet(rows)
            if hdr_idx is not None:
                h_cells = [str(c or "").strip().upper() for c in (rows[hdr_idx - 1] or [])]
                r1_str = " ".join(str(c or "") for c in (rows[0] or []))
                if "ID" in h_cells or "ステータス" in h_cells or "投稿モード" in r1_str or "ポスト間隔" in r1_str or "ツイート間隔" in r1_str:
                    return False
        except Exception:
            pass
    if sl in ["日常ポスト", "日常挨拶", "日常あいさつ", "日常枠", "あいさつ", "挨拶", "daily", "daily_posts", "dailygreeting"]:
        return True
    if "日常" in sl and any(k in sl for k in ["挨拶", "あいさつ", "枠"]):
        return True
    if "daily" in sl and "post" in sl:
        return True
    return False


def _is_ai_post_sheet_name(sname):
    """固定ポストから完全分離管理される『AIポスト』シートかどうか判定"""
    s = str(sname or "").strip()
    if not s:
        return False
    ns = re.sub(r'[\s　_\-:=]+', '', s.lower())
    return ns in {"aiポスト", "ai投稿", "aipost", "aiposts", "ai生成", "aigenerated", "ai"} or (
        "aiポスト" in ns or "ai投稿" in ns or "aipost" in ns
    )


def _is_auto_delete_sheet_name(sname):
    """アカウント別の固定・AI自動削除ルールシート『自動削除設定』かどうか判定"""
    s = str(sname or "").strip()
    if not s:
        return False
    ns = re.sub(r'[\s　_\-:=]+', '', s.lower())
    return (
        ns in {"自動削除設定", "自動削除", "autodelete", "autodeletesetting", "autodeletesettings", "削除設定"}
        or "自動削除設定" in ns
        or "autodelete" in ns
    )


def _is_system_sheet_name(sname, ws=None):
    s = str(sname or "").strip()
    sl = s.lower()
    if not s:
        return True
    if _is_ai_post_sheet_name(s):
        return True
    if _is_daily_greeting_sheet(sname, ws=ws):
        return True
    if any(k in sl for k in ["アカウント情報", "accountinfo", "account_info"]):
        return True
    if _is_auto_delete_sheet_name(s):
        return True
    exact_sys = {"設定", "基本設定", "テーマ設定", "アカウント設定", "config", "setting", "settings", "themesetting", "themeconfig"}
    if sl in exact_sys or "設計" in s:
        if ws is not None:
            try:
                rows = list(ws.iter_rows(max_row=15, values_only=True))
                hdr_idx = _find_post_header_row_in_sheet(rows)
                if hdr_idx is not None:
                    h_cells = [re.sub(r'[\s　_\-:=]+', '', str(c).strip().lower()) for c in (rows[hdr_idx - 1] or []) if c is not None]
                    if any(k in h_cells for k in ["id", "ステータス", "status", "状態"]):
                        return False
            except Exception:
                pass
        return True
    if any(k in sl for k in ["設定", "config", "setting"]):
        if ws is not None:
            try:
                rows = list(ws.iter_rows(max_row=15, values_only=True))
                if _find_post_header_row_in_sheet(rows) is not None:
                    return False
                if any("自動削除アクション" in str(c or "") for r in rows[:5] for c in (r or [])):
                    return True
            except Exception:
                pass
        return True
    if ws is not None:
        try:
            rows = list(ws.iter_rows(max_row=4, values_only=True))
            if any("自動削除アクション" in str(c or "") for r in rows for c in (r or [])):
                return True
        except Exception:
            pass
    return False


def _is_legacy_flat_post_sheet_name(sname):
    sl = str(sname or "").strip().lower()
    return sl in ["投稿リスト", "投稿", "ポスト", "post", "posts", "tweet", "tweets", "postlist"]


def _find_post_header_row_in_sheet(rows):
    post_keys = ["ポスト文章", "投稿本文", "ツイート文章", "posttext", "投稿文章", "ポスト本文", "ポスト内容", "投稿内容", "本文"]
    aux_keys = ["id", "ステータス", "status", "状態", "画像", "削除時間", "トピック", "投稿時間", "投稿完了日時"]
    fallback_row = None
    for r_idx, row in enumerate((rows or [])[:15], start=1):
        if not row:
            continue
        row_cells_norm = [re.sub(r'[\s　_\-:=]+', '', str(c).strip().lower()) for c in row if c is not None]
        has_post_hdr = any(len(cell) <= 18 and any(k in cell for k in post_keys) for cell in row_cells_norm)
        if not has_post_hdr:
            continue
        has_aux_hdr = any(len(cell) <= 18 and any(k in cell for k in aux_keys) for cell in row_cells_norm)
        if has_aux_hdr:
            return r_idx
        if fallback_row is None:
            fallback_row = r_idx
    return fallback_row


def _norm_meta_label(val):
    return re.sub(r'[\s　_\-:=()（）\[\]【】/]+', '', str(val or "").strip().lower())


def parse_interval_range(raw_val):
    """ポスト間隔文字列・行データを (min_sec, max_sec, 表示文字列) に正規化"""
    if raw_val is None:
        return None, None, ""
    if isinstance(raw_val, (list, tuple)):
        parts = [str(c).strip() for c in raw_val if c is not None and str(c).strip() != ""]
        raw_str = " ".join(parts)
    else:
        raw_str = str(raw_val).strip()
    if not raw_str or raw_str.startswith(("(", "（", "※")):
        return None, None, ""

    low = raw_str.lower()
    is_seconds = ("秒" in raw_str or "sec" in low) and ("分" not in raw_str and "min" not in low)
    mult = 1 if is_seconds else 60
    unit_lbl = "秒" if is_seconds else "分"

    nums = re.findall(r'\d+(?:\.\d+)?', raw_str)
    if len(nums) >= 2:
        try:
            a = int(round(float(nums[0])))
            b = int(round(float(nums[1])))
        except Exception:
            return None, None, ""
        if a > b:
            a, b = b, a
        a = max(1, a)
        b = max(a, b)
        return int(a * mult), int(b * mult), f"{a}〜{b}{unit_lbl}"
    elif len(nums) == 1:
        try:
            a = max(1, int(round(float(nums[0]))))
        except Exception:
            return None, None, ""
        return int(a * mult), int(a * mult), f"{a}{unit_lbl}"
    return None, None, ""


def parse_post_mode(raw_val, default=1):
    """投稿モード（0:上から順, 1:ランダム）を (int_mode, 表示文字列) に正規化（数字0/1のみでも可）"""
    if raw_val is None:
        return default, ("1: ランダム" if default == 1 else "0: 上から順")
    s = unicodedata.normalize("NFKC", str(raw_val)).strip()
    if not s or s.startswith(("(", "（", "※")):
        return default, ("1: ランダム" if default == 1 else "0: 上から順")
    low = s.lower()
    if s.startswith("0") or "上から" in s or "順番" in s or "seq" in low:
        return 0, "0: 上から順"
    if s.startswith("1") or "ランダム" in s or "random" in low:
        return 1, "1: ランダム"
    return default, ("1: ランダム" if default == 1 else "0: 上から順")


def read_sheet_theme_meta(rows, header_row_idx, sheet_name):
    """テーマ別シート上部のメタ設定行（実行時間・曜日・ポスト間隔・投稿モード・有効/無効・メモ）を読み取る"""
    meta = {
        "name": str(sheet_name or "").strip(),
        "sheet_name": str(sheet_name or "").strip(),
        "time_slot": "0:00-0:00",
        "weekdays": "毎日",
        "interval_str": "120〜360分",
        "min_interval_sec": 7200,
        "max_interval_sec": 21600,
        "post_mode": 1,
        "mode_str": "1: ランダム",
        "topic": "",
        "status": "有効",
        "enabled": True,
        "memo": "",
    }
    if not rows or not header_row_idx or header_row_idx <= 1:
        return meta

    meta_rows = rows[:header_row_idx - 1]
    label_keywords = ["実行時間", "時間帯", "投稿時間", "配信時間", "時間枠", "曜日", "ツイート間隔", "ポスト間隔", "投稿間隔", "間隔", "投稿モード", "モード", "有効", "状態", "メモ", "備考"]

    def _is_lbl(cell_val):
        nl = _norm_meta_label(cell_val)
        return bool(nl) and len(nl) <= 20 and any(k in nl for k in label_keywords)

    def _fmt_cell_val(cell_val):
        if cell_val is None:
            return ""
        if hasattr(cell_val, "strftime"):
            return cell_val.strftime("%H:%M")
        return str(cell_val).strip()

    for r_i, row in enumerate(meta_rows):
        if not row:
            continue
        for c_i, cell in enumerate(row):
            nl = _norm_meta_label(cell)
            if not nl or len(nl) > 24:
                continue
            below_val = ""
            if r_i + 1 < len(meta_rows) and meta_rows[r_i + 1] and c_i < len(meta_rows[r_i + 1]):
                cand_below = meta_rows[r_i + 1][c_i]
                if not _is_lbl(cand_below):
                    below_val = _fmt_cell_val(cand_below)
            right_val = ""
            if c_i + 1 < len(row) and not _is_lbl(row[c_i + 1]):
                right_val = _fmt_cell_val(row[c_i + 1])

            val = below_val or right_val
            if any(k in nl for k in ["実行時間", "時間帯", "投稿時間", "配信時間", "時間枠"]) and not any(ex in nl for ex in ["完了", "最終"]):
                if val and not val.startswith(("(", "（", "※")):
                    meta["time_slot"] = val
            elif "曜日" in nl:
                if val and not val.startswith(("(", "（", "※")):
                    meta["weekdays"] = val
            elif any(k in nl for k in ["ツイート間隔", "ポスト間隔", "投稿間隔", "間隔", "interval"]):
                cand_sources = []
                if val:
                    cand_sources.append(val)
                if r_i + 1 < len(meta_rows) and meta_rows[r_i + 1]:
                    cand_sources.append(meta_rows[r_i + 1][c_i:])
                if r_i + 2 < len(meta_rows) and meta_rows[r_i + 2]:
                    cand_sources.append(meta_rows[r_i + 2][c_i:])
                for cs in cand_sources:
                    mn_s, mx_s, disp_s = parse_interval_range(cs)
                    if mn_s is not None:
                        meta["min_interval_sec"] = mn_s
                        meta["max_interval_sec"] = mx_s
                        meta["interval_str"] = disp_s
                        break
            elif any(k in nl for k in ["投稿モード", "モード", "mode"]):
                pm, pm_str = parse_post_mode(val, default=meta["post_mode"])
                meta["post_mode"] = pm
                meta["mode_str"] = pm_str
            elif any(k in nl for k in ["有効", "状態", "status"]):
                if val and not val.startswith(("(", "（", "※")):
                    val_n = unicodedata.normalize("NFKC", val).strip().lower()
                    en = not any(off_k in val_n for off_k in ["無効", "停止", "off", "false"]) and val_n != "0"
                    meta["enabled"] = en
                    meta["status"] = "有効" if en else "無効"
            elif any(k in nl for k in ["メモ", "備考", "note"]):
                if val:
                    meta["memo"] = val

    return meta


def read_excel_records(filepath):
    if not filepath or not os.path.exists(filepath):
        return []
    wb = None
    # 1. ExcelファイルがMicrosoft Excel等で開かれている場合のファイルロック回避 (バイナリ共有読込 + 3回リトライ)
    for attempt in range(3):
        try:
            with open(filepath, "rb") as f_in:
                import io
                content_bytes = f_in.read()
            wb = openpyxl.load_workbook(io.BytesIO(content_bytes), data_only=True)
            break
        except Exception:
            if attempt < 2:
                time.sleep(0.3)
            else:
                try:
                    wb = openpyxl.load_workbook(filepath, data_only=True)
                except Exception as e_final:
                    print(f"[ERROR] Excel読み込みエラー ({filepath}): {e_final}")
                    return []

    if not wb:
        return []

    try:
        fname_base = os.path.basename(filepath).lower()
        is_account_file = any(k in fname_base for k in ["アカウント", "account"])

        sheets_to_parse = []
        if is_account_file:
            target_ws = None
            target_header_row_idx = 1
            candidate_sheets = []
            for sname in wb.sheetnames:
                if any(k in sname.lower() for k in ["アカウント", "account", "ユーザー", "user"]):
                    candidate_sheets.append(wb[sname])
            for sname in wb.sheetnames:
                if wb[sname] not in candidate_sheets:
                    candidate_sheets.append(wb[sname])

            for ws in candidate_sheets:
                all_rows = list(ws.iter_rows(values_only=True))
                for r_idx, row in enumerate(all_rows[:15], start=1):
                    if not row:
                        continue
                    row_cells_norm = [re.sub(r'[\s　_\-:=]+', '', str(c).strip().lower()) for c in row if c is not None]
                    if any(any(k in cell for k in ["アカウント", "account", "ユーザー", "username", "userid", "auth_token", "sessionid", "パスワード", "password"]) or cell in ["id", "uid"] for cell in row_cells_norm):
                        target_ws = ws
                        target_header_row_idx = r_idx
                        break
                if target_ws:
                    break
            if not target_ws:
                target_ws = wb.active
                target_header_row_idx = 1
            sheets_to_parse.append((target_ws.title, list(target_ws.iter_rows(values_only=True)), target_header_row_idx, None))
        else:
            # 投稿ファイル (<account_id>.xlsx 等):
            # 「設定」「日常ポスト」「テーマ設定」「アカウント設計」以外の全シートを「テーマ別投稿シート」として一括読み込み
            theme_sheets = [wb[s] for s in wb.sheetnames if not _is_system_sheet_name(s, wb[s])]
            if not theme_sheets:
                non_setting = [wb[s] for s in wb.sheetnames if not any(k in s.lower() for k in ["設定", "config", "setting"])]
                theme_sheets = non_setting[:1] if non_setting else [wb.active]

            for ws in theme_sheets:
                all_rows = list(ws.iter_rows(values_only=True))
                hdr_idx = _find_post_header_row_in_sheet(all_rows)
                if hdr_idx is None:
                    continue
                s_meta = read_sheet_theme_meta(all_rows, hdr_idx, ws.title)
                sheets_to_parse.append((ws.title, all_rows, hdr_idx, s_meta))

        wb.close()

        records = []
        for sheet_name, rows, target_header_row_idx, sheet_meta in sheets_to_parse:
            if not rows or len(rows) < target_header_row_idx:
                continue

            header_row = rows[target_header_row_idx - 1]
            headers = [str(h).strip() if h is not None else f"col_{i}" for i, h in enumerate(header_row)]

            for r_idx, row in enumerate(rows[target_header_row_idx:], start=target_header_row_idx + 1):
                if not row or all(c is None or str(c).strip() == "" for c in row):
                    continue
                r_dict = {"_row_idx": r_idx, "_sheet_name": sheet_name}
                if sheet_meta is not None:
                    r_dict["_sheet_theme_meta"] = sheet_meta

                for h, val in zip(headers, row):
                    val_clean = "" if val is None else str(val).strip()
                    r_dict[h] = val_clean

                    norm_h = re.sub(r'[\s　_\-:=]+', '', str(h).strip().lower())
                    if any(k in norm_h for k in ["エラー", "error", "ログ", "log"]):
                        if val_clean or not r_dict.get("エラー内容"):
                            r_dict["エラー内容"] = val_clean
                    elif any(k in norm_h for k in ["ポスト文章", "投稿本文", "ツイート文章", "posttext", "投稿文章", "ポスト本文", "ポスト内容", "投稿内容", "本文"]) or norm_h in ["text", "post", "content", "内容"]:
                        if val_clean or not r_dict.get("ポスト文章"):
                            r_dict["ポスト文章"] = val_clean
                            r_dict["投稿本文"] = val_clean
                            r_dict["ツイート文章"] = val_clean
                            r_dict["本文"] = val_clean
                    elif any(k in norm_h for k in ["アカウント", "account", "ユーザー", "username", "userid"]) or norm_h in ["id", "uid"]:
                        if val_clean or not r_dict.get("アカウントID"):
                            r_dict["アカウントID"] = val_clean
                            r_dict["アカウント名"] = val_clean
                            r_dict["アカウント"] = val_clean
                            r_dict["id"] = val_clean
                    elif any(k in norm_h for k in ["パスワード", "password", "暗証番号"]) or norm_h in ["pw", "pass"]:
                        if val_clean or not r_dict.get("パスワード"):
                            r_dict["パスワード"] = val_clean
                            r_dict["password"] = val_clean
                            r_dict["PW"] = val_clean
                            r_dict["Pass"] = val_clean
                    elif any(k in norm_h for k in ["sessionid", "authtoken", "トークン", "token", "セッション"]):
                        if val_clean or not r_dict.get("sessionid"):
                            r_dict["sessionid"] = val_clean
                            r_dict["auth_token"] = val_clean
                    elif any(k in norm_h for k in ["ステータス", "status", "状態"]):
                        if val_clean or not r_dict.get("ステータス"):
                            r_dict["ステータス"] = val_clean
                    elif any(k in norm_h for k in ["有効", "無効"]):
                        if val_clean or not r_dict.get("有効/無効"):
                            r_dict["有効/無効"] = val_clean
                    elif any(k in norm_h for k in ["画像", "image", "media"]):
                        if val_clean or not r_dict.get("画像ファイルパス"):
                            r_dict["画像ファイルパス"] = val_clean
                            r_dict["画像"] = val_clean
                    elif any(k in norm_h for k in ["コミュニティ", "トピック", "タグ", "topic"]) and not any(ex in norm_h for ex in ["適用", "使用", "選択", "実績"]):
                        if val_clean or not r_dict.get("コミュニティまたはトピック"):
                            r_dict["コミュニティまたはトピック"] = val_clean
                            r_dict["トピック"] = val_clean
                    elif norm_h in ["テーマ", "テーマ名", "theme", "カテゴリ", "カテゴリー"] or ("テーマ" in norm_h and not any(ex in norm_h for ex in ["システム", "配色", "カラー"])):
                        if val_clean or not r_dict.get("テーマ"):
                            r_dict["テーマ"] = val_clean
                    elif any(k in norm_h for k in ["時間帯", "実行時間", "投稿時間", "投稿時刻", "配信時間", "timeslot", "時間枠"]) and not any(ex in norm_h for ex in ["完了", "最終", "実行ログ", "posted"]):
                        if val_clean or not r_dict.get("投稿時間"):
                            r_dict["投稿時間"] = val_clean
                            r_dict["時間帯"] = val_clean
                            r_dict["実行時間"] = val_clean
                    elif any(k in norm_h for k in ["曜日", "weekday", "weekdays"]):
                        if val_clean or not r_dict.get("曜日"):
                            r_dict["曜日"] = val_clean
                    elif any(k in norm_h for k in ["削除時間", "自動削除時間", "自動削除", "削除タイマー", "削除まで", "deleteafter", "deletetime", "deletedelay", "autodelete"]) and not any(ex in norm_h for ex in ["済", "完了", "日時"]):
                        if val_clean or not r_dict.get("削除時間"):
                            r_dict["削除時間"] = val_clean
                            r_dict["自動削除"] = val_clean
                    elif any(k in norm_h for k in ["備考", "メモ", "note", "notes"]):
                        if val_clean or not r_dict.get("備考"):
                            r_dict["備考"] = val_clean

                if is_account_file:
                    if not r_dict.get("アカウントID") and len(row) > 0 and row[0] is not None and str(row[0]).strip():
                        val_a = str(row[0]).strip()
                        r_dict["アカウントID"] = val_a
                        r_dict["アカウント名"] = val_a
                        r_dict["アカウント"] = val_a
                        r_dict["id"] = val_a
                    if not r_dict.get("パスワード") and len(row) > 1 and row[1] is not None and str(row[1]).strip():
                        val_b = str(row[1]).strip()
                        r_dict["パスワード"] = val_b
                        r_dict["password"] = val_b
                        r_dict["PW"] = val_b
                        r_dict["Pass"] = val_b
                    if "有効/無効" not in r_dict or not r_dict["有効/無効"]:
                        r_dict["有効/無効"] = "有効"
                else:
                    # シートタブ名をデフォルトのテーマ名として設定（従来「投稿リスト」シートを除く）
                    if not _is_legacy_flat_post_sheet_name(sheet_name) and not r_dict.get("テーマ"):
                        r_dict["テーマ"] = sheet_name
                    # 投稿リストの場合: ステータスが空欄なら「未投稿」として初期化
                    if "ステータス" not in r_dict or not r_dict["ステータス"]:
                        r_dict["ステータス"] = "未投稿"

                records.append(r_dict)
        return records
    except Exception as e:
        print(f"[ERROR] Excelパース例外 ({filepath}): {e}")
        return []

def read_account_settings_from_post_file(filepath):
    settings = {}
    if not filepath or not os.path.exists(filepath):
        return settings
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        # 旧「設定」シートがある場合のみ互換フォールバックとして読み取る（テーマシート自体は誤読込しない）
        candidate_sheets = [
            s for s in wb.sheetnames
            if any(k in s.lower() for k in ["設定", "config", "setting", "基本設定"])
            and not any(ex in s for ex in ["テーマ", "日常", "投稿", "post", "Post", "リスト"])
        ]
        if not candidate_sheets:
            wb.close()
            return settings

        for sname in candidate_sheets:
            ws = wb[sname]
            all_rows = list(ws.iter_rows(values_only=True))
            for r_idx, row in enumerate(all_rows):
                if not row:
                    continue
                row_str = " ".join([str(c).strip() for c in row if c is not None])
                
                # 1. ポスト間隔 / ツイート間隔
                if any(k in row_str for k in ["ツイート間隔", "ポスト間隔", "投稿間隔", "間隔"]):
                    for offset in range(1, 4):
                        if r_idx + offset >= len(all_rows):
                            break
                        sub_row = all_rows[r_idx + offset]
                        if not sub_row:
                            continue
                        sub_str = " ".join([str(c).strip() for c in sub_row if c is not None])
                        is_minutes = "分" in sub_str
                        is_seconds = "秒" in sub_str
                        
                        nums = []
                        for cell in sub_row:
                            if cell is not None and str(cell).strip():
                                clean_val = str(cell).strip().replace("分", "").replace("秒", "")
                                if clean_val.replace(".", "", 1).isdigit():
                                    try:
                                        nums.append(float(clean_val))
                                    except Exception:
                                        pass
                        if len(nums) >= 2:
                            mult = 60 if is_minutes or not is_seconds else 1
                            min_v = int(nums[0])
                            max_v = int(nums[1])
                            settings["min_interval_sec"] = int(min_v * mult)
                            settings["max_interval_sec"] = int(max_v * mult)
                            settings["interval_str"] = f"{min_v}〜{max_v}{'分' if mult == 60 else '秒'}"
                            break
                        elif len(nums) == 1:
                            mult = 60 if is_minutes or not is_seconds else 1
                            val = int(nums[0])
                            settings["min_interval_sec"] = int(val * mult)
                            settings["max_interval_sec"] = int(val * mult)
                            settings["interval_str"] = f"{val}{'分' if mult == 60 else '秒'}"
                            break

                # 2. 実行時間 (0:00 〜 0:00)
                if any(k in row_str for k in ["ツイート実行時間", "ポスト実行時間", "実行時間"]):
                    for offset in range(1, 4):
                        if r_idx + offset >= len(all_rows):
                            break
                        sub_row = all_rows[r_idx + offset]
                        if not sub_row:
                            continue
                        times = []
                        for cell in sub_row:
                            if cell is None:
                                continue
                            c_s = str(cell).strip()
                            if hasattr(cell, "strftime"):
                                times.append(cell.strftime("%H:%M"))
                            elif re.match(r'^\d{1,2}:\d{2}', c_s):
                                times.append(c_s)
                            elif c_s.isdigit() and len(c_s) <= 2:
                                times.append(f"{c_s}:00")
                        if len(times) >= 2:
                            settings["time_slot"] = f"{times[0]}-{times[1]}"
                            break
                        elif len(times) == 1:
                            settings["time_slot"] = times[0]
                            break

                # 3. モード (0:上から順, 1:ランダム)
                if any(k in row_str for k in ["モード", "投稿モード", "mode"]):
                    for offset in range(1, 4):
                        if r_idx + offset >= len(all_rows):
                            break
                        sub_row = all_rows[r_idx + offset]
                        if not sub_row:
                            continue
                        for cell in sub_row:
                            if cell is not None and str(cell).strip() in ["0", "1"]:
                                settings["post_mode"] = int(str(cell).strip())
                                break
                        if "post_mode" in settings:
                            break

                # 4. Chromeプロファイル保存パス
                if any(k in row_str for k in ["Chromeプロファイル", "プロファイル保存パス", "プロファイル保存先", "プロファイル", "profile"]):
                    for offset in range(1, 3):
                        if r_idx + offset >= len(all_rows):
                            break
                        sub_row = all_rows[r_idx + offset]
                        if not sub_row:
                            continue
                        sub_str = " ".join([str(c).strip() for c in sub_row if c is not None])
                        if any(h in sub_str for h in ["コミュニティ", "トピック", "モード", "間隔", "ツイート", "ポスト", "実行時間"]):
                            break
                        for cell in sub_row:
                            if cell is not None:
                                c_s = str(cell).strip()
                                if c_s and not c_s.startswith("(") and not c_s.startswith("（") and not c_s.startswith("※"):
                                    if not any(h in c_s for h in ["コミュニティ", "トピック", "モード", "間隔", "ツイート", "ポスト", "実行時間"]):
                                        settings["profile_dir"] = c_s
                                        break
                        if "profile_dir" in settings:
                            break

                # 5. コミュニティまたはトピック (デフォルト設定)
                if any(k in row_str for k in ["コミュニティまたはトピック", "コミュニティ", "トピック", "トピックタグ"]):
                    # まず同じ行の隣の列（B列以降）を確認
                    for cell in row[1:]:
                        if cell is not None:
                            c_val = str(cell).strip()
                            if c_val and not c_val.startswith("(") and not c_val.startswith("（") and not c_val.startswith("※") and c_val.lower() not in ["none", "nan"]:
                                if not re.match(r'^\+?\d+(\.0+)?$', c_val):
                                    settings["topic"] = c_val
                                    break
                    # 同一行にない場合は次の行（1〜3行先）を確認
                    if "topic" not in settings:
                        for offset in range(1, 4):
                            if r_idx + offset >= len(all_rows):
                                break
                            sub_row = all_rows[r_idx + offset]
                            if not sub_row:
                                continue
                            for cell in sub_row:
                                if cell is not None and str(cell).strip():
                                    c_val = str(cell).strip()
                                    if c_val and not c_val.startswith("(") and not c_val.startswith("（") and not c_val.startswith("※") and c_val.lower() not in ["none", "nan"]:
                                        if not re.match(r'^\+?\d+(\.0+)?$', c_val):
                                            settings["topic"] = c_val
                                            break
                            if "topic" in settings:
                                break
        wb.close()
    except Exception as e:
        print(f"[WARN] ポスト設定読み込みエラー: {e}")
    return settings

def update_post_status(filepath, row_idx, status="投稿完了", finish_time=None, error_msg="", sheet_name=None, applied_topic=None):
    try:
        wb = openpyxl.load_workbook(filepath)
        ws = None
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            for sname in wb.sheetnames:
                candidate_ws = wb[sname]
                for r in candidate_ws.iter_rows(max_row=15, values_only=True):
                    if r and any(str(c).strip() in ["ステータス", "status", "状態"] for c in r if c is not None):
                        ws = candidate_ws
                        break
                if ws:
                    break
            if not ws:
                ws = wb.active

        status_col = None
        time_col = None
        err_col = None
        topic_col = None
        applied_topic_col = None

        for r_num, row_cells in enumerate(ws.iter_rows(max_row=15), start=1):
            vals = [str(cell.value).strip() if cell.value is not None else "" for cell in row_cells]
            cand_status = None
            cand_time = None
            cand_err = None
            cand_topic = None
            cand_applied = None
            for candidate in ["ステータス", "status", "状態"]:
                if candidate in vals:
                    cand_status = vals.index(candidate) + 1
                    break
            for candidate in ["投稿完了日時", "完了日時", "日時", "posted_at"]:
                if candidate in vals:
                    cand_time = vals.index(candidate) + 1
                    break
            for candidate in ["エラー内容", "エラー", "error"]:
                if candidate in vals:
                    cand_err = vals.index(candidate) + 1
                    break
            for candidate in ["適用トピック", "使用トピック", "選択トピック", "投稿トピック"]:
                if candidate in vals:
                    cand_applied = vals.index(candidate) + 1
                    break
            for candidate in ["コミュニティまたはトピック", "トピック", "コミュニティ"]:
                if candidate in vals:
                    cand_topic = vals.index(candidate) + 1
                    break
            if cand_status:
                status_col = cand_status
                time_col = cand_time
                err_col = cand_err
                topic_col = cand_topic
                applied_topic_col = cand_applied
                break

        if status_col:
            ws.cell(row=row_idx, column=status_col, value=status)
        if time_col and finish_time:
            ws.cell(row=row_idx, column=time_col, value=finish_time)
        if err_col:
            ws.cell(row=row_idx, column=err_col, value=error_msg)
        if applied_topic:
            if applied_topic_col:
                ws.cell(row=row_idx, column=applied_topic_col, value=applied_topic)
            elif topic_col:
                cur_v = ws.cell(row=row_idx, column=topic_col).value
                # 空欄の場合は適用されたトピックを記録
                if not cur_v or str(cur_v).strip() in ["", "None", "nan"]:
                    ws.cell(row=row_idx, column=topic_col, value=applied_topic)
        style_theme_worksheet(ws)
        wb.save(filepath)
        wb.close()
        return True
    except Exception as e:
        print(f"[WARN] Excel書き込みエラー: {e}")
        return False


def mark_post_deleted_in_excel(filepath, row_idx, deleted_time_str=None, sheet_name=None):
    """自動削除完了後にExcelの該当行を『投稿完了(削除済)』＆削除時刻記録へ更新"""
    if not filepath or not os.path.exists(filepath) or not row_idx:
        return False
    try:
        wb = openpyxl.load_workbook(filepath)
        ws = None
        if sheet_name and sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            for sname in wb.sheetnames:
                c_ws = wb[sname]
                for r in c_ws.iter_rows(max_row=15, values_only=True):
                    if r and any(str(c).strip() in ["ステータス", "status", "状態"] for c in r if c is not None):
                        ws = c_ws
                        break
                if ws:
                    break
            if not ws:
                ws = wb.active

        status_col = None
        time_col = None
        for r_num, row_cells in enumerate(ws.iter_rows(max_row=15), start=1):
            vals = [str(cell.value).strip() if cell.value is not None else "" for cell in row_cells]
            for idx_v, val_str in enumerate(vals):
                if status_col is None and val_str in ("ステータス", "status", "状態"):
                    status_col = idx_v + 1
                if time_col is None and (
                    val_str in ("投稿完了日時", "完了日時", "日時", "posted_at")
                    or "投稿完了日時" in val_str
                    or "完了日時" in val_str
                ):
                    time_col = idx_v + 1
            if status_col:
                break

        del_ts = deleted_time_str or datetime.now().strftime("%H:%M:%S")
        if status_col:
            cur_st = str(ws.cell(row=row_idx, column=status_col).value or "").strip()
            if cur_st in ("未投稿", "指示待機"):
                # 自動ループ等で既に未投稿/待機にリセット済みならステータスは上書きしない
                pass
            else:
                ws.cell(row=row_idx, column=status_col, value="投稿完了(削除済)")
        if time_col:
            cur_t = str(ws.cell(row=row_idx, column=time_col).value or "").strip()
            if "削除済" not in cur_t:
                ws.cell(row=row_idx, column=time_col, value=f"{cur_t} (削除済 {del_ts})".strip())
        if _is_ai_post_sheet_name(ws.title):
            style_ai_post_worksheet(ws)
        else:
            style_theme_worksheet(ws)
        wb.save(filepath)
        wb.close()
        return True
    except Exception as e:
        print(f"[WARN] Excel削除ステータス更新エラー: {e}")
        return False

def update_account_sessionid(filepath, account_name, new_sessionid):
    try:
        if not filepath or not os.path.exists(filepath):
            return False
        wb = openpyxl.load_workbook(filepath)
        ws = None
        for sname in wb.sheetnames:
            if "アカウント" in sname or "account" in sname.lower():
                ws = wb[sname]
                break
        if not ws:
            ws = wb.active
        id_col = None
        token_col = None
        for r_num, row_cells in enumerate(ws.iter_rows(max_row=5), start=1):
            vals = [str(cell.value).strip() if cell.value is not None else "" for cell in row_cells]
            for idx, v in enumerate(vals, start=1):
                if v in ["アカウントID", "アカウント名", "アカウント", "ID"]:
                    id_col = idx
                elif v in ["auth_token", "Authトークン_sessionid", "sessionid", "Authトークン"]:
                    token_col = idx
            if id_col and token_col:
                break
        
        if not token_col:
            wb.close()
            return False
            
        target_row = None
        norm_acc = str(account_name or "").strip().lstrip("@").lower()
        data_rows = []
        for r_num in range(2, ws.max_row + 1):
            cell_val = ws.cell(row=r_num, column=id_col if id_col else 1).value
            c_str = str(cell_val or "").strip()
            if c_str:
                data_rows.append(r_num)
            if c_str and c_str.lstrip("@").lower() == norm_acc:
                target_row = r_num
                break

        if not target_row and ws.max_row == 2 and (not norm_acc or len(data_rows) == 0):
            target_row = 2

        if target_row:
            ws.cell(row=target_row, column=token_col, value=new_sessionid)
            wb.save(filepath)
            wb.close()
            return True
        wb.close()
    except Exception as e:
        print(f"[WARN] sessionid 更新エラー: {e}")
    return False



def open_threads_composer_dialog(page, account_name, log_func=print):
    """
    Threadsの新規スレッド作成モーダル (div[role="dialog"]) を開き、
    入力欄 (textbox) を取得します。
    
    対応パターン（最新Threads UI完全対応）:
    1. 画面左下の円形「＋」ボタン（黒丸白プラス・ユーザー添付画面に完全一致）
    2. 左サイドバー/ヘッダーの「スレッド」「投稿」「作成」「+」SVG/aria-labelアイコン
    3. タイムライン上部の「スレッドを開始...」プロンプトバー
    4. 左下プラスボタン領域（x: 35〜55px, y: 画面下部）への直接マウスクリック
    5. キーボードショートカット 'c'
    """
    dialog = None
    textbox = None

    # すでにモーダルが開いていないか即時チェック
    for d_sel in ['div[role="dialog"]', 'div[aria-modal="true"]']:
        try:
            cand = page.locator(d_sel).first
            if cand.is_visible():
                dialog = cand
                break
        except Exception:
            pass

    if dialog:
        for tb_sel in ['div[role="textbox"]', 'div[contenteditable="true"]', '[data-lexical-editor="true"]']:
            try:
                tb_cand = dialog.locator(tb_sel).first
                if tb_cand.is_visible():
                    return dialog, tb_cand
            except Exception:
                pass

    clicked_method = ""

    # パターン1: 画面左下の丸い「＋」ボタン（最新UI・画面左下隅に配置されている黒丸アイコン）
    try:
        # 左下領域（x < 120）に存在するボタン要素を全収集し、最も下（y座標が最大）にある要素を選択
        candidates = []
        for sel in ['div[role="button"]', 'button', 'a']:
            try:
                for el in page.locator(sel).all():
                    try:
                        if el.is_visible():
                            box = el.bounding_box()
                            if box and box['x'] < 120 and box['y'] > 200 and 20 <= box['width'] <= 100 and 20 <= box['height'] <= 100:
                                candidates.append((box['y'], box, el))
                    except Exception:
                        pass
            except Exception:
                pass

        if candidates:
            # y座標が最も大きいもの（＝一番下にある黒丸「＋」ボタン）を優先
            candidates.sort(key=lambda item: item[0], reverse=True)
            best_y, best_box, best_el = candidates[0]
            log_func(f"[{account_name}] 画面左下の最下部「＋」ボタン (x={int(best_box['x'])}, y={int(best_y)}, サイズ={int(best_box['width'])}x{int(best_box['height'])}) を検出！クリックします...")
            try:
                best_el.scroll_into_view_if_needed()
                best_el.click(force=True)
                clicked_method = "左下円形＋ボタン"
                time.sleep(1.0)
            except Exception as e:
                log_func(f"[DEBUG] ボタンクリック失敗: {e}")
    except Exception as e:
        log_func(f"[DEBUG] 左下＋ボタン探索: {e}")

    # パターン2: SVG aria-label による「スレッド」「投稿」「作成」「New」「Create」ボタン
    if not clicked_method:
        icon_selectors = [
            'svg[aria-label*="スレッド"]',
            'svg[aria-label*="投稿"]',
            'svg[aria-label*="作成"]',
            'svg[aria-label*="New"]',
            'svg[aria-label*="Create"]',
            'svg[aria-label*="Post"]',
            'div[role="button"]:has(svg[aria-label*="スレッド"])',
            'div[role="button"]:has(svg[aria-label*="投稿"])',
            'div[role="button"]:has(svg[aria-label*="作成"])',
            'div[role="button"]:has(svg[aria-label*="New"])',
            'div[role="button"]:has(svg[aria-label*="Create"])',
            'button:has(svg[aria-label*="スレッド"])',
            'button:has(svg[aria-label*="投稿"])',
            'button:has(svg[aria-label*="作成"])'
        ]
        for sel in icon_selectors:
            try:
                cand = page.locator(sel).first
                if cand.is_visible():
                    box = cand.bounding_box()
                    if box and (box['x'] < 300 or box['y'] < 200):
                        log_func(f"[{account_name}] 新規スレッド作成アイコン ({sel}) を検出！クリックします...")
                        cand.click(force=True)
                        clicked_method = f"アイコン ({sel})"
                        time.sleep(1.0)
                        break
            except Exception:
                pass

    # パターン3: タイムライン上部の「スレッドを開始...」エリア
    if not clicked_method:
        for prompt_sel in [
            'div[role="button"]:has-text("スレッドを開始")',
            'div:has-text("スレッドを開始...")',
            'span:has-text("スレッドを開始")',
            'div:has-text("Start a thread")',
            '[placeholder*="スレッドを開始"]'
        ]:
            try:
                p_el = page.locator(prompt_sel).first
                if p_el.is_visible():
                    log_func(f"[{account_name}] タイムライン上部の「スレッドを開始...」をクリックします...")
                    p_el.click(force=True)
                    clicked_method = "タイムライン上部バー"
                    time.sleep(1.0)
                    break
            except Exception:
                pass

    # パターン4: 左下プラスボタン位置への直接マウスクリック（ブラウザ実寸座標）
    if not clicked_method:
        try:
            win_dim = page.evaluate("() => ({ width: window.innerWidth, height: window.innerHeight })")
            target_x = 35
            target_y = max(500, win_dim.get("height", 900) - 45)
            log_func(f"[{account_name}] 左下「＋」ボタンの位置 (x={target_x}, y={target_y}) を直接クリックします...")
            page.mouse.click(target_x, target_y)
            clicked_method = "左下座標直接クリック"
            time.sleep(1.0)
        except Exception:
            pass

    def _is_dialog_or_editable_focused():
        try:
            for d_sel in ['div[role="dialog"]', 'div[aria-modal="true"]']:
                if page.locator(d_sel).first.is_visible():
                    return True
        except Exception:
            pass
        try:
            return bool(page.evaluate("""() => {
                const a = document.activeElement;
                if (!a) return false;
                const tag = (a.tagName || '').toUpperCase();
                return tag === 'INPUT' || tag === 'TEXTAREA' || !!a.isContentEditable || a.getAttribute('role') === 'textbox';
            }"""))
        except Exception:
            return False

    # パターン5: 前段でクリックできていない＆モーダル・入力欄にフォーカスが無い場合のみショートカット 'c'
    if not clicked_method and not _is_dialog_or_editable_focused():
        try:
            page.evaluate("() => { if (document.activeElement && document.activeElement.blur) document.activeElement.blur(); }")
            page.keyboard.press("c")
            time.sleep(0.5)
        except Exception:
            pass

    # モーダル (dialog) と入力欄 (textbox) の出現を待機
    for wait_i in range(20):
        time.sleep(0.5)
        try:
            for d_sel in ['div[role="dialog"]', 'div[aria-modal="true"]']:
                d_cand = page.locator(d_sel).first
                if d_cand.is_visible():
                    dialog = d_cand
                    break
            if dialog:
                for tb_sel in [
                    'div[role="textbox"]',
                    'div[contenteditable="true"]',
                    '[data-lexical-editor="true"]'
                ]:
                    tb_cand = dialog.locator(tb_sel).first
                    if tb_cand.is_visible():
                        textbox = tb_cand
                        break
                if textbox:
                    log_func(f"[SUCCESS] [{account_name}] 🎉 新規スレッド作成モーダルが開きました！")
                    return dialog, textbox
        except Exception:
            pass

        # 途中で開かなかった場合のみ、入力欄にフォーカスが無いことを確認して左下再クリック＆ショートカット再送
        if wait_i in [6, 12] and not _is_dialog_or_editable_focused():
            try:
                win_dim = page.evaluate("() => ({ width: window.innerWidth, height: window.innerHeight })")
                page.mouse.click(35, max(500, win_dim.get("height", 900) - 45))
                time.sleep(0.6)
                if not _is_dialog_or_editable_focused():
                    page.evaluate("() => { if (document.activeElement && document.activeElement.blur) document.activeElement.blur(); }")
                    page.keyboard.press("c")
            except Exception:
                pass

    return dialog, textbox


def _get_current_machine_id():
    """現在のPC/VPSを識別する安定したホストIDを生成"""
    import hashlib, platform
    raw = "|".join([
        str(platform.node() or ""),
        str(os.environ.get("COMPUTERNAME") or ""),
        str(os.environ.get("USERDOMAIN") or ""),
        str(os.environ.get("PROCESSOR_IDENTIFIER") or ""),
    ])
    return hashlib.sha256(raw.encode("utf-8", errors="ignore")).hexdigest()[:16]


def extract_proxy_from_account(account_rec):
    """アカウント情報.xlsx の行からプロキシ設定文字列を抽出"""
    if not isinstance(account_rec, dict):
        return ""
    for k in ["プロキシ", "プロキシ設定", "proxy", "Proxy", "PROXY", "proxy_url"]:
        v = str(account_rec.get(k) or "").strip()
        if v and v.lower() not in ["nan", "none", "なし", "無し", "-", "―"]:
            return v
    return ""


def parse_playwright_proxy(raw_proxy):
    """
    以下の形式を Playwright の proxy dict に変換:
    - http://user:pass@host:port / https://... / socks5://...
    - user:pass@host:port
    - host:port:user:pass
    - host:port
    """
    s = str(raw_proxy or "").strip()
    if not s or s.lower() in ["nan", "none", "なし", "無し", "-", "―"]:
        return None
    import urllib.parse
    if "://" not in s:
        parts = s.split(":")
        if len(parts) == 4 and "@" not in s:
            host, port, user, pwd = parts
            s = f"http://{urllib.parse.quote(user, safe='')}:{urllib.parse.quote(pwd, safe='')}@{host}:{port}"
        else:
            s = f"http://{s}"
    try:
        parsed = urllib.parse.urlparse(s)
        if not parsed.hostname or not parsed.port:
            return None
        scheme = (parsed.scheme or "http").lower()
        cfg = {"server": f"{scheme}://{parsed.hostname}:{parsed.port}"}
        if parsed.username:
            cfg["username"] = urllib.parse.unquote(parsed.username)
        if parsed.password:
            cfg["password"] = urllib.parse.unquote(parsed.password)
        return cfg
    except Exception:
        return None


def _extract_preferred_sessionid(cookies):
    """threads.com / threads.net / instagram.com から正規の最新 sessionid を優先順位付きで抽出"""
    best_by_dom = {}
    fallback = ""
    for c in (cookies or []):
        if not isinstance(c, dict) or c.get("name") != "sessionid":
            continue
        val = str(c.get("value") or "").strip()
        if len(val) <= 15:
            continue
        dom = str(c.get("domain") or "").strip().lower()
        if dom in (".threads.com", ".threads.net", ".instagram.com"):
            best_by_dom[dom] = val
        elif not fallback:
            fallback = val
    for pref_dom in (".threads.com", ".threads.net", ".instagram.com"):
        if pref_dom in best_by_dom:
            return best_by_dom[pref_dom]
    return fallback


def _prune_duplicate_auth_host_cookies(context, log_func=None):
    """
    正規の親ドメイン (.threads.com / .threads.net / .instagram.com) と競合して
    セッション更新(ローテーション)時に強制ログアウトを引き起こす
    重複サブドメイン(www.* 等)・ホスト限定 sessionid/ds_user_id のみを安全に除去する。
    ※ datr/mid/ig_did 等の端末保護Cookieおよび正規ドメインのCookieは一切消さない。
    """
    if not context:
        return False
    try:
        all_cks = context.cookies(["https://www.threads.net", "https://www.threads.com", "https://www.instagram.com"])
    except Exception:
        return False

    canonical_domains = {".threads.net", ".threads.com", ".instagram.com"}
    has_canonical_sess = any(
        isinstance(c, dict)
        and c.get("name") == "sessionid"
        and str(c.get("domain") or "").strip().lower() in canonical_domains
        and len(str(c.get("value") or "").strip()) > 15
        for c in all_cks
    )
    if not has_canonical_sess:
        return False

    redundant_domains = set()
    redundant_count = 0
    for c in all_cks:
        if not isinstance(c, dict):
            continue
        nm = str(c.get("name") or "")
        dom = str(c.get("domain") or "").strip().lower()
        if nm in ("sessionid", "ds_user_id") and dom not in canonical_domains:
            if any(dom == h or dom.endswith("." + h) for h in ("threads.net", "threads.com", "instagram.com")):
                redundant_domains.add(str(c.get("domain") or ""))
                redundant_count += 1

    if not redundant_domains:
        return False

    # 冗長ドメイン上の非認証Cookie(もしあれば)だけ退避し、認証Cookieを掃除
    saved_non_auth = []
    now_ts = time.time()
    for c in all_cks:
        if str(c.get("domain") or "") in redundant_domains and c.get("name") not in ("sessionid", "ds_user_id"):
            exp = c.get("expires")
            if isinstance(exp, (int, float)) and exp != -1 and exp < now_ts:
                continue
            c_clean = {k: c[k] for k in ["name", "value", "domain", "path", "expires", "httpOnly", "secure", "sameSite"] if k in c and c[k] is not None}
            if "sameSite" in c_clean:
                sv = str(c_clean["sameSite"]).capitalize()
                c_clean["sameSite"] = sv if sv in ["Strict", "Lax", "None"] else "Lax"
            if c_clean.get("name") and c_clean.get("domain"):
                saved_non_auth.append(c_clean)

    cleared_ok = False
    for r_dom in redundant_domains:
        try:
            context.clear_cookies(domain=r_dom)
            cleared_ok = True
        except Exception:
            pass
    if saved_non_auth and cleared_ok:
        try:
            context.add_cookies(saved_non_auth)
        except Exception:
            for sc in saved_non_auth:
                try:
                    context.add_cookies([sc])
                except Exception:
                    pass
    if cleared_ok and log_func:
        log_func(f"[INFO] 🛡️ 強制ログアウト防止: 重複サブドメイン認証Cookie ({redundant_count}件) を整理し正規ドメインへ統一しました。")
    return cleared_ok


def clear_auth_cookies_preserve_device(context, domains=None, log_func=None):
    """
    sessionid/ds_user_id/rur 等の認証セッション系Cookieのみを整理し、
    Metaの信頼済み端末Cookie (datr, mid, ig_did, dpr, wd) は削除せず保持します。
    """
    if not context:
        return
    target_domains = domains or ["threads.net", "threads.com", "instagram.com"]
    preserved = []
    preserve_names = {"datr", "mid", "ig_did", "ig_nrcb", "dpr", "wd", "ps_l", "ps_n"}
    try:
        cur_cks = context.cookies(["https://www.threads.net", "https://www.threads.com", "https://www.instagram.com"])
        for c in cur_cks:
            if c.get("name") in preserve_names and c.get("value"):
                c_clean = {}
                for k in ["name", "value", "domain", "path", "expires", "httpOnly", "secure", "sameSite"]:
                    if k in c and c[k] is not None:
                        c_clean[k] = c[k]
                if "sameSite" in c_clean:
                    sv = str(c_clean["sameSite"]).capitalize()
                    c_clean["sameSite"] = sv if sv in ["Strict", "Lax", "None"] else "Lax"
                if c_clean.get("name") and c_clean.get("domain"):
                    preserved.append(c_clean)
    except Exception:
        pass

    for d_target in target_domains:
        try:
            context.clear_cookies(domain=d_target)
        except Exception:
            pass

    if preserved:
        try:
            context.add_cookies(preserved)
            if log_func:
                log_func(f"[INFO] 🛡️ 端末信頼Cookie（datr/mid等 {len(preserved)}件）を保護したまま認証セッションのみ整理しました。")
        except Exception:
            pass


def detect_and_mark_host_migration(profile_dir, account_name="", log_func=None):
    """
    別PC / 別Hyonix VPS へのフォルダ移動を自動検知し、
    1) Windows DPAPI暗号化キー不一致による古いSQLite Cookies破損を安全除去
    2) portable_session.json からの完全再バインドを予約
    3) IP変化に伴う警告ログを出力
    """
    if not profile_dir or not os.path.exists(profile_dir):
        return False
    cur_host = _get_current_machine_id()
    fp_path = os.path.join(profile_dir, "fingerprint.json")
    fp = {}
    if os.path.exists(fp_path):
        try:
            with open(fp_path, "r", encoding="utf-8") as f:
                fp = json.load(f) or {}
        except Exception:
            fp = {}

    prev_host = str(fp.get("last_host_id") or "").strip()
    has_portable = os.path.exists(os.path.join(profile_dir, "portable_session.json")) or os.path.exists(os.path.join(profile_dir, "cookies.json"))
    has_chrome_default = os.path.exists(os.path.join(profile_dir, "Default"))
    host_changed = bool(prev_host and prev_host != cur_host)
    legacy_migrated = bool(not prev_host and has_chrome_default and has_portable)

    if host_changed or legacy_migrated:
        if has_portable:
            for stale_rel in [
                "Default/Cookies", "Default/Cookies-journal",
                "Default/Network/Cookies", "Default/Network/Cookies-journal",
            ]:
                sp = os.path.join(profile_dir, stale_rel)
                if os.path.exists(sp):
                    try:
                        os.remove(sp)
                    except Exception:
                        pass
            try:
                with open(os.path.join(profile_dir, ".portable_needs_rebind"), "w", encoding="utf-8") as mf:
                    mf.write(datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
            except Exception:
                pass
        if host_changed:
            fp["needs_migration_warmup"] = True
            if log_func:
                prefix = f"[{account_name}] " if account_name else ""
                log_func(f"[WARN] 🌐 {prefix}別PC/別VPSからの起動（環境変更）を検知しました！DPAPI再バインド＆PC移行保護モードを有効化します。")
    fp["last_host_id"] = cur_host
    try:
        with open(fp_path, "w", encoding="utf-8") as f:
            json.dump(fp, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    return host_changed


def restore_portable_session_if_needed(context, profile_dir, account_name, log_func=print):
    """
    PC AからPC B（別Hyonix VPS等）へプロファイルをコピーした際、
    Windows DPAPI暗号化キーの不一致によりChromeの内部Cookieがリセットされる問題を完全解決。
    profile_dir内に保存された「portable_session.json」または「cookies.json」から
    Cookie（およびlocalStorage）を自動検知して復元し、PC BのWindows DPAPIで再暗号化保存させます。
    """
    if not profile_dir or not os.path.exists(profile_dir):
        return False

    portable_file = os.path.join(profile_dir, "portable_session.json")
    if not os.path.exists(portable_file) or os.path.getsize(portable_file) < 5:
        portable_file = os.path.join(profile_dir, "cookies.json")
    if not os.path.exists(portable_file) or os.path.getsize(portable_file) < 5:
        return False

    rebind_marker = os.path.join(profile_dir, ".portable_needs_rebind")
    force_rebind = os.path.exists(rebind_marker)

    try:
        import json
        with open(portable_file, "r", encoding="utf-8") as f:
            data = json.load(f)

        cookies_to_add = data.get("cookies", []) if isinstance(data, dict) else (data if isinstance(data, list) else [])
        cur_cookies = context.cookies(["https://www.threads.net", "https://www.threads.com", "https://www.instagram.com"])
        cur_names = {c.get("name") for c in cur_cookies if c.get("value")}
        has_session = any(c.get("name") == "sessionid" and c.get("value") for c in cur_cookies)
        missing_device_cookies = any(
            c.get("name") in ("datr", "mid", "ig_did") and c.get("value") and c.get("name") not in cur_names
            for c in cookies_to_add
        )
        if has_session and not force_rebind and not missing_device_cookies:
            _prune_duplicate_auth_host_cookies(context, log_func=log_func)
            return True

        restored_any = False
        if cookies_to_add:
            canonical_auth_domains = {".threads.net", ".threads.com", ".instagram.com"}
            cleaned_cookies = []
            for c in cookies_to_add:
                c_clean = {}
                for k in ["name", "value", "domain", "path", "expires", "httpOnly", "secure", "sameSite"]:
                    if k in c and c[k] is not None:
                        c_clean[k] = c[k]
                if "sameSite" in c_clean:
                    s = str(c_clean["sameSite"]).capitalize()
                    c_clean["sameSite"] = s if s in ["Strict", "Lax", "None"] else "Lax"
                nm = c_clean.get("name")
                dom_l = str(c_clean.get("domain") or "").strip().lower()
                # Chromeの現行プロファイルに有効なsessionidが既に存在する場合は(再バインド指示でない限り)古いJSONの認証Cookieで上書きしない
                if has_session and not force_rebind and nm in ("sessionid", "ds_user_id", "rur"):
                    continue
                # サブドメイン(www.* 等)の古い重複認証Cookieは復元しない
                if nm in ("sessionid", "ds_user_id") and dom_l not in canonical_auth_domains:
                    continue
                if nm and c_clean.get("domain"):
                    cleaned_cookies.append(c_clean)

            if cleaned_cookies:
                context.add_cookies(cleaned_cookies)
                restored_any = True
                if force_rebind or not has_session:
                    log_func(f"[SUCCESS] [{account_name}] 🔄 PC間移行を検知: portable_session.json から正規Cookie ({len(cleaned_cookies)}件) を自動復元しました！")
                    log_func(f"[INFO] [{account_name}] 🛡️ 現在のPCのWindows暗号化(DPAPI)にセッションを自動再バインドしました。")
                else:
                    log_func(f"[INFO] [{account_name}] 🛡️ 既存の最新sessionidを保持したまま不足端末Cookie ({len(cleaned_cookies)}件) を補完しました。")

        _prune_duplicate_auth_host_cookies(context, log_func=log_func)

        # localStorage (origins) が保存されている場合は初回ページ読み込み時に補完
        origins = data.get("origins", []) if isinstance(data, dict) else []
        if origins:
            ls_map = {}
            for org in origins:
                o_url = str(org.get("origin") or "").strip()
                items = org.get("localStorage") or []
                if o_url and items:
                    ls_map[o_url] = {str(it.get("name")): str(it.get("value")) for it in items if it.get("name")}
            if ls_map:
                try:
                    ls_json = json.dumps(ls_map, ensure_ascii=False)
                    context.add_init_script(f"""(() => {{
                        try {{
                            const map = {ls_json};
                            const items = map[window.location.origin];
                            if (items) {{
                                for (const [k, v] of Object.entries(items)) {{
                                    if (!window.localStorage.getItem(k)) {{
                                        window.localStorage.setItem(k, v);
                                    }}
                                }}
                            }}
                        }} catch (e) {{}}
                    }})();""")
                except Exception:
                    pass

        if force_rebind:
            try:
                os.remove(rebind_marker)
            except Exception:
                pass
        return restored_any
    except Exception as e:
        log_func(f"[WARN] portable_session.json 復元エラー: {e}")
    return False

def save_portable_session_file(context, profile_dir, account_name, log_func=print):
    """
    ログイン中のセッション状態を portable_session.json として保存。
    別PCにフォルダごとコピーした際もログイン状態を100%保持できるようにします。
    ※ ログアウト状態やチェックポイント(ロック)画面での上書き破壊を防止する安全ガード付き。
    """
    if not profile_dir or not os.path.exists(profile_dir) or not context:
        return
    try:
        # チェックポイント(電話番号認証等)画面中は保存しない
        for pg in getattr(context, "pages", []) or []:
            try:
                u_l = (pg.url or "").lower()
                if any(k in u_l for k in ["/challenge/", "/checkpoint/", "/auth_platform/", "/two_step_verification", "/accounts/suspended"]):
                    return
            except Exception:
                pass

        import json
        cookies = context.cookies(["https://www.threads.net", "https://www.threads.com", "https://www.instagram.com"])
        if not cookies:
            return

        # 🛡️ ログアウト状態・未認証状態での上書き破壊防止ガード！
        has_valid_session = any(c.get("name") == "sessionid" and len(str(c.get("value") or "").strip()) > 15 for c in cookies)
        if not has_valid_session:
            return

        portable_file = os.path.join(profile_dir, "portable_session.json")
        context.storage_state(path=portable_file)
        cookies_file = os.path.join(profile_dir, "cookies.json")
        with open(cookies_file, "w", encoding="utf-8") as f:
            json.dump(cookies, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

def get_or_create_fingerprint(profile_dir):
    """
    【提案4: 端末指紋（Fingerprint）の完全固定化】
    アカウントごとに一貫した解像度、タイムゾーン、言語設定、ホスト識別子を永続化し、
    Metaによる「デバイス急変」「不審端末」判定を防止します。
    """
    fp_path = os.path.join(profile_dir, "fingerprint.json")
    cur_host = _get_current_machine_id()
    if os.path.exists(fp_path):
        try:
            with open(fp_path, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return data
        except Exception:
            pass

    default_fp = {
        "user_agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        "viewport": {"width": 1280, "height": 850},
        "locale": "ja-JP",
        "timezone_id": "Asia/Tokyo",
        "color_scheme": "light",
        "last_host_id": cur_host
    }
    try:
        with open(fp_path, "w", encoding="utf-8") as f:
            json.dump(default_fp, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    return default_fp


def clean_session_id_token(raw_token):
    """sessionid文字列をサニタイズ・デコード"""
    t = str(raw_token or "").strip()
    if t.startswith("sessionid="):
        t = t[len("sessionid="):].strip()
    while t and t[0] in ('"', "'", ';', ' '):
        t = t[1:].strip()
    while t and t[-1] in ('"', "'", ';', ' '):
        t = t[:-1].strip()
    import urllib.parse
    return urllib.parse.unquote(t)


def auto_bootstrap_countermeasure_profiles(accounts_data, log_func=print):
    """
    【アプリ起動時・自動構築】
    アカウント情報.xlsx に記載された全アカウントのプロファイル（chrome_profiles/<account>）を自動構築します。
    - 端末指紋（fingerprint.json）の自動配備
    - 既存の正規Cookie/localStorage（datr/mid/ig_did等）を絶対に偽造Cookieで上書き破壊せず保護
    - portable_session.json が未作成の場合のみ、sessionid/ds_user_id の安全同期を実施
    """
    if not accounts_data:
        return 0

    bootstrapped_count = 0
    for acc in accounts_data:
        acc_id = str(acc.get("アカウントID") or acc.get("アカウント名") or acc.get("アカウント") or "").strip()
        clean_id = acc_id.lstrip("@").strip()
        if not clean_id or clean_id.lower() == "nan":
            continue
        prof_name = clean_id
        prof_dir = os.path.join(BASE_DIR, f"chrome_profiles/{prof_name}")
        os.makedirs(prof_dir, exist_ok=True)

        # 提案4: 端末指紋の自動作成・維持
        get_or_create_fingerprint(prof_dir)

        raw_token = str(
            acc.get("auth_token") or
            acc.get("Authトークン_sessionid") or
            acc.get("sessionid") or
            acc.get("Authトークン") or
            acc.get("セッションID") or
            acc.get("セッションid") or
            acc.get("トークン") or
            acc.get("token") or
            ""
        ).strip()
        pfile = os.path.join(prof_dir, "portable_session.json")
        cfile = os.path.join(prof_dir, "cookies.json")

        existing_data = None
        existing_cookies = []
        existing_origins = []
        has_real_session_in_file = False
        has_real_device_cookies = False
        if os.path.exists(pfile):
            try:
                with open(pfile, "r", encoding="utf-8") as _pf:
                    existing_data = json.load(_pf)
                existing_cookies = existing_data.get("cookies", []) if isinstance(existing_data, dict) else (existing_data if isinstance(existing_data, list) else [])
                existing_origins = existing_data.get("origins", []) if isinstance(existing_data, dict) else []
                for _c in existing_cookies:
                    if _c.get("name") == "sessionid" and len(str(_c.get("value") or "").strip()) > 15:
                        has_real_session_in_file = True
                        if not raw_token or raw_token.startswith("ここに") or raw_token.lower() in ["nan", "none"]:
                            raw_token = str(_c.get("value")).strip()
                    if _c.get("name") in ("datr", "mid", "ig_did") and _c.get("value"):
                        has_real_device_cookies = True
            except Exception:
                pass

        # すでに本物のセッション・デバイスCookie (datr/mid等) が portable_session.json に保存されている場合は破壊しない！
        if has_real_session_in_file and (has_real_device_cookies or len(existing_cookies) >= 2):
            continue

        if raw_token and not raw_token.startswith("ここに") and raw_token.lower() not in ["nan", "none"]:
            token = clean_session_id_token(raw_token)
            uid = ""
            if ":" in token:
                potential = token.split(":")[0].strip()
                if potential.isdigit():
                    uid = potential
            elif "%3A" in token.upper():
                potential = token.upper().split("%3A")[0].strip()
                if potential.isdigit():
                    uid = potential

            cookie_expires = int(time.time()) + 31536000
            domains = [
                ".threads.net",
                ".threads.com",
                ".instagram.com",
            ]

            # 偽造MD5のdatr/mid/ig_didは絶対に作らない（Metaサーバー側で本物を正規発行させる）
            preserved_non_session = [
                c for c in existing_cookies
                if c.get("name") not in ("sessionid", "ds_user_id")
            ]
            cookies_list = list(preserved_non_session)
            for d in domains:
                cookies_list.append({"name": "sessionid", "value": token, "domain": d, "path": "/", "httpOnly": True, "secure": True, "sameSite": "Lax", "expires": cookie_expires})
                if uid:
                    cookies_list.append({"name": "ds_user_id", "value": str(uid), "domain": d, "path": "/", "httpOnly": False, "secure": True, "sameSite": "Lax", "expires": cookie_expires})

            state_data = {"cookies": cookies_list, "origins": existing_origins}
            try:
                with open(pfile, "w", encoding="utf-8") as f:
                    json.dump(state_data, f, ensure_ascii=False, indent=2)
                with open(cfile, "w", encoding="utf-8") as f:
                    json.dump(cookies_list, f, ensure_ascii=False, indent=2)
                bootstrapped_count += 1
                if log_func:
                    log_func(f"[SUCCESS] 🛡️ [@{acc_id}] アプリ起動時にプロファイル同期を完了しました（既存デバイスCookie保護＋セッション同期）")
            except Exception as e:
                if log_func:
                    log_func(f"[DEBUG] auto_bootstrap write: {e}")

    return bootstrapped_count


def upsert_account_excel_row(filepath, account_row, log_func=print):
    """
    アカウント情報.xlsx に1アカウント分の設定を安全に追加または上書き更新する（既存列・他アカウント行を保持）。
    ファイルが無い場合は標準5列（アカウントID, パスワード, プロファイル名, auth_token, 有効/無効）で新規作成。
    """
    if not filepath or not isinstance(account_row, dict):
        return False
    acc_id = str(
        account_row.get("アカウントID")
        or account_row.get("アカウント名")
        or account_row.get("アカウント")
        or account_row.get("id")
        or ""
    ).strip()
    if not acc_id:
        return False
    clean_norm_id = acc_id.lstrip("@").strip().lower()

    try:
        if os.path.exists(filepath):
            wb = openpyxl.load_workbook(filepath)
        else:
            wb = openpyxl.Workbook()
            ws_new = wb.active
            ws_new.title = "アカウント設定"
            ws_new.append(["アカウントID", "パスワード", "プロファイル名", "auth_token", "有効/無効"])

        ws = None
        for sname in wb.sheetnames:
            if any(k in sname.lower() for k in ["アカウント", "account", "ユーザー", "user"]):
                ws = wb[sname]
                break
        if not ws:
            ws = wb.active

        header_row_idx = 1
        col_map = {}
        for r_num, row_cells in enumerate(ws.iter_rows(max_row=10), start=1):
            vals = [str(cell.value).strip() if cell.value is not None else "" for cell in row_cells]
            temp_map = {}
            for idx, raw_h in enumerate(vals, start=1):
                if not raw_h:
                    continue
                nh = re.sub(r'[\s　_\-:=]+', '', raw_h.lower())
                if any(k in nh for k in ["アカウント", "account", "ユーザー", "username", "userid"]) or nh in ["id", "uid"]:
                    temp_map.setdefault("id", idx)
                elif any(k in nh for k in ["パスワード", "password", "暗証番号"]) or nh in ["pw", "pass"]:
                    temp_map.setdefault("pw", idx)
                elif any(k in nh for k in ["プロファイル", "profile"]):
                    temp_map.setdefault("profile", idx)
                elif any(k in nh for k in ["authtoken", "sessionid", "トークン", "token", "セッション"]):
                    temp_map.setdefault("token", idx)
                elif any(k in nh for k in ["有効", "無効", "ステータス", "status"]):
                    temp_map.setdefault("status", idx)
                elif any(k in nh for k in ["コミュニティ", "トピック", "topic"]):
                    temp_map.setdefault("topic", idx)
                elif any(k in nh for k in ["プロキシ", "proxy"]):
                    temp_map.setdefault("proxy", idx)
                temp_map.setdefault(f"raw:{raw_h}", idx)
            if "id" in temp_map:
                header_row_idx = r_num
                col_map = temp_map
                break

        if not col_map:
            ws.cell(row=1, column=1, value="アカウントID")
            ws.cell(row=1, column=2, value="パスワード")
            ws.cell(row=1, column=3, value="プロファイル名")
            ws.cell(row=1, column=4, value="auth_token")
            ws.cell(row=1, column=5, value="有効/無効")
            header_row_idx = 1
            col_map = {"id": 1, "pw": 2, "profile": 3, "token": 4, "status": 5}

        id_col = col_map["id"]
        target_row = None
        for r_num in range(header_row_idx + 1, ws.max_row + 1):
            cell_val = ws.cell(row=r_num, column=id_col).value
            if cell_val and str(cell_val).strip().lstrip("@").strip().lower() == clean_norm_id:
                target_row = r_num
                break

        is_new_row = target_row is None
        if target_row is None:
            last_used = header_row_idx
            for r_num in range(header_row_idx + 1, ws.max_row + 1):
                if any(ws.cell(row=r_num, column=c).value not in (None, "") for c in range(1, ws.max_column + 1)):
                    last_used = r_num
            target_row = last_used + 1

        pw_val = str(account_row.get("パスワード") or account_row.get("password") or "").strip()
        prof_val = str(account_row.get("プロファイル名") or account_row.get("profile") or acc_id.lstrip("@")).strip()
        tok_val = str(account_row.get("auth_token") or account_row.get("sessionid") or account_row.get("Authトークン_sessionid") or "").strip()
        status_val = str(account_row.get("有効/無効") or account_row.get("有効無効") or account_row.get("ステータス") or "有効").strip()
        topic_val = str(account_row.get("コミュニティまたはトピック") or account_row.get("トピック") or "").strip()
        proxy_val = extract_proxy_from_account(account_row)

        ws.cell(row=target_row, column=id_col, value=acc_id)
        if "pw" in col_map and (pw_val or is_new_row):
            ws.cell(row=target_row, column=col_map["pw"], value=pw_val)
        if "profile" in col_map and (prof_val or is_new_row):
            ws.cell(row=target_row, column=col_map["profile"], value=prof_val)
        if "token" in col_map and (tok_val or is_new_row):
            ws.cell(row=target_row, column=col_map["token"], value=tok_val)
        if "status" in col_map:
            ws.cell(row=target_row, column=col_map["status"], value=status_val or "有効")
        if "topic" in col_map and topic_val:
            ws.cell(row=target_row, column=col_map["topic"], value=topic_val)
        if "proxy" in col_map and proxy_val:
            ws.cell(row=target_row, column=col_map["proxy"], value=proxy_val)
        elif proxy_val:
            next_col = ws.max_column + 1
            ws.cell(row=header_row_idx, column=next_col, value="プロキシ")
            ws.cell(row=target_row, column=next_col, value=proxy_val)

        wb.save(filepath)
        wb.close()
        return True
    except Exception as e:
        if log_func:
            log_func(f"[WARN] アカウントExcel更新エラー: {e}")
        return False


def _sync_posts_excel_profile_path(posts_xlsx_path, prof_name, log_func=None):
    """投稿Excel内の「設定」シートにあるChromeプロファイル保存パスが別アカウントのままになっていたら補正する"""
    if not posts_xlsx_path or not os.path.exists(posts_xlsx_path) or not prof_name:
        return False
    expected_sub = f"chrome_profiles/{prof_name}"
    changed = False
    try:
        wb = openpyxl.load_workbook(posts_xlsx_path)
        for sname in wb.sheetnames:
            if not any(k in sname.lower() for k in ["設定", "config", "setting", "基本設定"]):
                continue
            ws = wb[sname]
            rows = list(ws.iter_rows(values_only=False))
            for r_idx, row in enumerate(rows):
                row_txt = " ".join([str(c.value).strip() for c in row if c.value is not None])
                if any(k in row_txt for k in ["Chromeプロファイル", "プロファイル保存パス", "プロファイル保存先"]):
                    for offset in range(1, 3):
                        if r_idx + offset >= len(rows):
                            break
                        sub_row = rows[r_idx + offset]
                        sub_txt = " ".join([str(c.value).strip() for c in sub_row if c.value is not None])
                        if any(h in sub_txt for h in ["コミュニティ", "トピック", "モード", "間隔", "ツイート", "ポスト", "実行時間"]):
                            break
                        for cell in sub_row:
                            if cell.value is not None:
                                c_s = str(cell.value).strip()
                                if c_s and not c_s.startswith(("(", "（", "※")):
                                    c_base = os.path.basename(c_s.replace("\\", "/")).lstrip("@").strip()
                                    if "chrome_profiles" in c_s.lower() and c_base.lower() != prof_name.lower():
                                        cell.value = expected_sub
                                        changed = True
                                    break
        if changed:
            wb.save(posts_xlsx_path)
            if log_func:
                log_func(f"[INFO] 📝 '{os.path.basename(posts_xlsx_path)}' 内のプロファイル参照先を '{expected_sub}' に自動補正しました。")
        wb.close()
    except Exception:
        pass
    return changed


def _disable_other_accounts_in_excel(filepath, keep_clean_ids, log_func=None):
    """指定したアカウントID以外をアカウント情報.xlsx上で『無効』に設定する"""
    if not filepath or not os.path.exists(filepath):
        return 0
    keep_norm = {str(k).strip().lstrip("@").lower() for k in (keep_clean_ids or []) if str(k).strip()}
    if not keep_norm:
        return 0
    changed_cnt = 0
    try:
        wb = openpyxl.load_workbook(filepath)
        ws = None
        for sname in wb.sheetnames:
            if any(k in sname.lower() for k in ["アカウント", "account", "ユーザー", "user"]):
                ws = wb[sname]
                break
        if not ws:
            ws = wb.active

        header_row_idx = 1
        id_col = 1
        status_col = None
        for r_num, row_cells in enumerate(ws.iter_rows(max_row=10), start=1):
            vals = [str(c.value).strip() if c.value is not None else "" for c in row_cells]
            found_id = None
            found_status = None
            for idx, raw_h in enumerate(vals, start=1):
                nh = re.sub(r'[\s　_\-:=]+', '', raw_h.lower())
                if not found_id and (any(k in nh for k in ["アカウント", "account", "ユーザー", "username", "userid"]) or nh in ["id", "uid"]):
                    found_id = idx
                elif not found_status and any(k in nh for k in ["有効", "無効", "ステータス", "status"]):
                    found_status = idx
            if found_id:
                header_row_idx = r_num
                id_col = found_id
                status_col = found_status
                break

        if status_col is None:
            status_col = ws.max_column + 1
            ws.cell(row=header_row_idx, column=status_col, value="有効/無効")

        for r_num in range(header_row_idx + 1, ws.max_row + 1):
            val = ws.cell(row=r_num, column=id_col).value
            if not val or str(val).strip() == "":
                continue
            norm_id = str(val).strip().lstrip("@").strip().lower()
            if norm_id in keep_norm:
                ws.cell(row=r_num, column=status_col, value="有効")
            else:
                cur_st = str(ws.cell(row=r_num, column=status_col).value or "").strip()
                if cur_st != "無効":
                    ws.cell(row=r_num, column=status_col, value="無効")
                    changed_cnt += 1

        wb.save(filepath)
        wb.close()
        if log_func and changed_cnt > 0:
            log_func(f"[INFO] ⚙️ アカウント情報.xlsx の他アカウント {changed_cnt}件を『無効』に切り替えました。")
    except Exception as e:
        if log_func:
            log_func(f"[WARN] 他アカウント無効化エラー: {e}")
    return changed_cnt


def _resolve_profile_dir_for_account(account_rec, base_dir=BASE_DIR, custom_settings=None):
    raw_id = str(
        account_rec.get("アカウントID")
        or account_rec.get("アカウント名")
        or account_rec.get("アカウント")
        or ""
    ).strip() if isinstance(account_rec, dict) else str(account_rec or "").strip()
    clean_id = sanitize_account_folder_name(raw_id) or raw_id.lstrip("@").strip()
    raw_prof = str(account_rec.get("プロファイル名") or account_rec.get("profile") or "").strip().lstrip("@").strip() if isinstance(account_rec, dict) else ""
    prof_name = ""
    if raw_prof and raw_prof.lower() not in ["nan", "none", ""] and not any(k in raw_prof for k in ["コミュニティ", "トピック", "モード", "間隔", "ツイート", "ポスト"]):
        prof_name = sanitize_account_folder_name(os.path.basename(raw_prof.replace("\\", "/")))

    if not prof_name and isinstance(custom_settings, dict):
        p_sub = str(custom_settings.get("profile_dir") or "").strip()
        if p_sub and not any(k in p_sub for k in ["コミュニティ", "トピック", "モード", "間隔", "ツイート", "ポスト"]):
            sub_base = sanitize_account_folder_name(os.path.basename(p_sub.replace("\\", "/")))
            # 別アカウントの投稿Excelコピー由来で異なるプロファイル名が書かれていても、自アカウントのフォルダが存在するなら自アカウント優先
            own_dir = os.path.join(base_dir, "chrome_profiles", clean_id)
            if sub_base and (sub_base.lower() == clean_id.lower() or not os.path.exists(own_dir)):
                if sub_base not in _KNOWN_ACCOUNT_NAMES or sub_base.lower() == clean_id.lower():
                    prof_name = sub_base

    if not prof_name:
        prof_name = clean_id
    return raw_id, clean_id, prof_name, os.path.join(base_dir, "chrome_profiles", prof_name)


def _find_posts_excel_for_account(account_id, base_dir=BASE_DIR):
    clean_id = str(account_id or "").strip().lstrip("@").strip()
    if not clean_id:
        return None
    for cand in [
        os.path.join(base_dir, f"{clean_id}.xlsx"),
        os.path.join(base_dir, f"@{clean_id}.xlsx"),
    ]:
        if os.path.exists(cand):
            return cand
    for fn in os.listdir(base_dir) if os.path.exists(base_dir) else []:
        if fn.lower().endswith(".xlsx") and not fn.startswith("~$") and clean_id.lower() in fn.lower():
            if not any(k in fn for k in ["アカウント", "account"]):
                return os.path.join(base_dir, fn)
    return None


def export_account_package(account_rec, output_zip_path, base_dir=BASE_DIR, posts_file=None, log_func=print):
    """
    1アカウント分の移行用データ（account_manifest.json と profile/ のみ）を1つの .zip ファイルに書き出す。
    ※ 投稿リストExcel・画像フォルダは含めない。
    """
    import zipfile
    raw_id, clean_id, prof_name, profile_dir = _resolve_profile_dir_for_account(account_rec, base_dir=base_dir)
    if not raw_id:
        return False, {"error": "アカウントIDが空です"}

    clean_row = {
        k: v for k, v in account_rec.items()
        if not str(k).startswith("_") and str(k) != ""
    }

    portable_path = os.path.join(profile_dir, "portable_session.json")
    cookies_path = os.path.join(profile_dir, "cookies.json")
    has_session = False
    cookie_count = 0
    for jpath in (portable_path, cookies_path):
        if os.path.exists(jpath):
            try:
                with open(jpath, "r", encoding="utf-8") as jf:
                    jdata = json.load(jf)
                clist = jdata.get("cookies", []) if isinstance(jdata, dict) else (jdata if isinstance(jdata, list) else [])
                cookie_count = max(cookie_count, len(clist))
                for c in clist:
                    if c.get("name") == "sessionid" and len(str(c.get("value") or "")) > 15:
                        has_session = True
                        if not clean_row.get("auth_token"):
                            clean_row["auth_token"] = str(c.get("value"))
                            clean_row["sessionid"] = str(c.get("value"))
            except Exception:
                pass
    if not has_session and len(str(clean_row.get("auth_token") or clean_row.get("sessionid") or "").strip()) > 15:
        has_session = True

    skip_cache_dirs = {
        "cache", "code cache", "gpucache", "grshadercache", "dawncache",
        "shadercache", "crashpad", "blob_storage", "metrics", "media cache"
    }
    skip_files = {"singletonlock", "singletoncookie", "singletonsocket", "lockfile"}

    profile_files_count = 0

    manifest = {
        "format": "threads_autoposter_account_package_v1",
        "account_id": raw_id,
        "clean_id": clean_id,
        "prof_name": prof_name,
        "exported_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "has_portable_session": os.path.exists(portable_path),
        "has_valid_session": has_session,
        "cookie_count": cookie_count,
        "account_row": clean_row,
    }

    os.makedirs(os.path.dirname(os.path.abspath(output_zip_path)), exist_ok=True)
    with zipfile.ZipFile(output_zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("account_manifest.json", json.dumps(manifest, ensure_ascii=False, indent=2))

        if os.path.exists(profile_dir):
            for root, dirs, files in os.walk(profile_dir):
                dirs[:] = [
                    d for d in dirs
                    if d.lower() not in skip_cache_dirs
                    and not (os.path.basename(root).lower() == "service worker" and d.lower() in {"cachestorage", "scriptcache"})
                ]
                for fn in files:
                    if fn.lower() in skip_files or fn == ".portable_needs_rebind":
                        continue
                    fp = os.path.join(root, fn)
                    rel = os.path.relpath(fp, profile_dir).replace("\\", "/")
                    zf.write(fp, f"profile/{rel}")
                    profile_files_count += 1

    return True, {
        "account_id": raw_id,
        "clean_id": clean_id,
        "prof_name": prof_name,
        "has_session": has_session,
        "cookie_count": cookie_count,
        "profile_files": profile_files_count,
        "posts_included": False,
        "posts_filename": "",
        "image_count": 0,
        "zip_path": output_zip_path,
        "zip_size": os.path.getsize(output_zip_path),
    }


def inspect_account_package(zip_path):
    """書き出しZIPファイルの中身（account_manifest.json）を事前確認する"""
    import zipfile
    if not zip_path or not os.path.exists(zip_path):
        return None
    with zipfile.ZipFile(zip_path, "r") as zf:
        names = zf.namelist()
        if "account_manifest.json" in names:
            return json.loads(zf.read("account_manifest.json").decode("utf-8"))
    return None


def import_account_package(zip_path, base_dir=BASE_DIR, account_config_path=None, overwrite_posts=True, log_func=print):
    """
    別PC等で書き出したアカウントパッケージ(.zip)から account_manifest.json と profile/ のみを取り込み、
    アカウント情報.xlsx と chrome_profiles（PC間セッション自動再バインド予約付き）を復元する。
    """
    import zipfile
    if not zip_path or not os.path.exists(zip_path):
        return False, {"error": "ZIPファイルが見つかりません"}

    if not account_config_path:
        account_config_path = os.path.join(base_dir, "アカウント情報.xlsx")

    def _safe_target(target_root, rel_part):
        rel_clean = rel_part.replace("\\", "/").lstrip("/")
        if ".." in rel_clean.split("/"):
            raise ValueError(f"不正なパスをスキップ: {rel_part}")
        dest = os.path.abspath(os.path.join(target_root, rel_clean))
        root_abs = os.path.abspath(target_root)
        if dest != root_abs and not dest.startswith(root_abs + os.sep):
            raise ValueError(f"出力先範囲外パス: {rel_part}")
        return dest

    with zipfile.ZipFile(zip_path, "r") as zf:
        names = zf.namelist()
        if "account_manifest.json" not in names:
            return False, {"error": "このZIPはアカウント書き出しパッケージではありません（account_manifest.jsonが見つかりません）"}

        manifest = json.loads(zf.read("account_manifest.json").decode("utf-8"))
        raw_id = str(manifest.get("account_id") or "").strip()
        clean_id = sanitize_account_folder_name(manifest.get("clean_id") or raw_id) or raw_id.lstrip("@").strip()
        prof_name = sanitize_account_folder_name(manifest.get("prof_name") or clean_id) or clean_id
        account_row = dict(manifest.get("account_row") or {})
        if not account_row.get("アカウントID") and raw_id:
            account_row["アカウントID"] = raw_id

        profile_dir = os.path.join(base_dir, "chrome_profiles", prof_name)
        os.makedirs(profile_dir, exist_ok=True)
        has_portable = any(n in ("profile/portable_session.json", "profile/cookies.json") for n in names)

        if has_portable:
            for stale_rel in [
                "Default/Cookies", "Default/Cookies-journal",
                "Default/Network/Cookies", "Default/Network/Cookies-journal",
                "SingletonLock", "SingletonCookie", "SingletonSocket",
            ]:
                sp = os.path.join(profile_dir, stale_rel)
                if os.path.exists(sp):
                    try:
                        os.remove(sp)
                    except Exception:
                        pass

        restored_profile_files = 0

        for member in names:
            if member.endswith("/") or member == "account_manifest.json":
                continue
            norm_m = member.replace("\\", "/")

            if norm_m.startswith("profile/"):
                sub = norm_m[len("profile/"):]
                if has_portable and os.path.basename(sub).lower() in ("cookies", "cookies-journal") and "default" in sub.lower():
                    continue
                if os.path.basename(sub).lower() in ("singletonlock", "singletoncookie", "singletonsocket"):
                    continue
                dest = _safe_target(profile_dir, sub)
                os.makedirs(os.path.dirname(dest), exist_ok=True)
                with zf.open(member) as src_f, open(dest, "wb") as out_f:
                    out_f.write(src_f.read())
                restored_profile_files += 1

        if has_portable:
            try:
                with open(os.path.join(profile_dir, ".portable_needs_rebind"), "w", encoding="utf-8") as mf:
                    mf.write(datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
            except Exception:
                pass

            for p_cand in (
                os.path.join(profile_dir, "portable_session.json"),
                os.path.join(profile_dir, "cookies.json"),
            ):
                if os.path.exists(p_cand):
                    try:
                        with open(p_cand, "r", encoding="utf-8") as pf:
                            pdata = json.load(pf)
                        clist = pdata.get("cookies", []) if isinstance(pdata, dict) else (pdata if isinstance(pdata, list) else [])
                        for c in clist:
                            if c.get("name") == "sessionid" and len(str(c.get("value") or "")) > 15:
                                account_row["auth_token"] = str(c.get("value"))
                                account_row["sessionid"] = str(c.get("value"))
                                break
                    except Exception:
                        pass

        excel_ok = upsert_account_excel_row(account_config_path, account_row, log_func=log_func)

        return True, {
            "account_id": raw_id,
            "clean_id": clean_id,
            "prof_name": prof_name,
            "has_portable_session": has_portable,
            "excel_updated": excel_ok,
            "profile_files": restored_profile_files,
            "posts_restored": "",
            "images_restored": 0,
        }


def _cleanup_profile_locks(profile_dir):
    for lk in ["SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile"]:
        try:
            lk_p = os.path.join(profile_dir, lk)
            if os.path.exists(lk_p):
                os.remove(lk_p)
        except Exception:
            pass


def _find_chrome_pids_for_profile(profile_dir, pipe_only=False):
    if not profile_dir:
        return []
    abs_norm = os.path.abspath(profile_dir).replace("/", "\\").lower()
    abs_posix = os.path.abspath(profile_dir).lower()
    prof_base = os.path.basename(abs_norm.rstrip("\\/"))
    is_ai_prof = (prof_base == "_ai_window")
    ai_rel_win = f"\\chrome_profiles\\{prof_base}" if prof_base else ""
    ai_rel_posix = f"/chrome_profiles/{prof_base}" if prof_base else ""
    pids = []
    if sys.platform == "win32":
        try:
            import subprocess
            ps_script = (
                "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; "
                "Get-CimInstance Win32_Process -Filter \"Name='chrome.exe' OR Name='msedge.exe'\" "
                "| Select-Object ProcessId,CommandLine | ConvertTo-Json -Compress"
            )
            creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            res = subprocess.run(
                ["powershell", "-NoProfile", "-Command", ps_script],
                capture_output=True, text=True, encoding="utf-8", errors="ignore",
                timeout=5, creationflags=creation_flags
            )
            raw = (res.stdout or "").strip()
            if raw:
                items = json.loads(raw)
                if isinstance(items, dict):
                    items = [items]
                for it in (items or []):
                    cmd = str(it.get("CommandLine") or "").replace("/", "\\").lower()
                    pid = it.get("ProcessId")
                    if not pid or not cmd:
                        continue
                    matched = (abs_norm in cmd and "--user-data-dir=" in cmd)
                    if not matched and is_ai_prof:
                        if ("--user-data-dir=" in cmd and ai_rel_win in cmd) or (f"--remote-debugging-port={AI_WINDOW_CDP_PORT}" in cmd):
                            matched = True
                    if matched:
                        if pipe_only and "--remote-debugging-pipe" not in cmd:
                            continue
                        pids.append(int(pid))
        except Exception:
            pass
    else:
        try:
            for ent in os.listdir("/proc"):
                if not ent.isdigit():
                    continue
                try:
                    with open(f"/proc/{ent}/cmdline", "rb") as f:
                        cmd = f.read().replace(b"\x00", b" ").decode("utf-8", errors="ignore").lower()
                    matched = ("chrome" in cmd or "msedge" in cmd) and "--user-data-dir=" in cmd and (abs_posix in cmd or abs_norm in cmd)
                    if not matched and is_ai_prof and ("chrome" in cmd or "msedge" in cmd):
                        if ("--user-data-dir=" in cmd and ai_rel_posix in cmd) or (f"--remote-debugging-port={AI_WINDOW_CDP_PORT}" in cmd):
                            matched = True
                    if matched:
                        if pipe_only and "--remote-debugging-pipe" not in cmd:
                            continue
                        pids.append(int(ent))
                except Exception:
                    pass
        except Exception:
            pass
    return pids


def _terminate_chrome_pids(pids, wait_sec=3.0):
    if not pids:
        return
    import subprocess
    if sys.platform == "win32":
        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        for pid in pids:
            try:
                subprocess.run(
                    ["taskkill", "/PID", str(int(pid)), "/T", "/F"],
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=4, creationflags=creation_flags
                )
            except Exception:
                pass
    else:
        import signal
        for pid in pids:
            try:
                os.kill(int(pid), signal.SIGTERM)
            except Exception:
                pass
    time.sleep(min(1.5, max(0.3, wait_sec)))


def safe_launch_persistent_context(p, profile_dir, headless=False, log_func=print, proxy_str=""):
    """
    SingletonLock等のブラウザ残骸を自動クリーンアップし、安定してChromeを起動します。
    【提案4】端末指紋を維持し、プロキシ設定(任意)やPC間移行時のWindows DPAPI自動再バインドに対応します。
    """
    os.makedirs(profile_dir, exist_ok=True)
    _cleanup_profile_locks(profile_dir)

    detect_and_mark_host_migration(profile_dir, account_name=os.path.basename(profile_dir), log_func=log_func)
    fp = get_or_create_fingerprint(profile_dir)

    proxy_cfg = parse_playwright_proxy(proxy_str)
    if proxy_str and not proxy_cfg and log_func:
        log_func(f"[WARN] プロキシ設定 '{proxy_str}' の形式を解釈できませんでした（例: http://user:pass@ip:port または ip:port:user:pass）。通常回線で続行します。")
    elif proxy_cfg and log_func:
        auth_mark = " (認証付)" if proxy_cfg.get("username") else ""
        log_func(f"[INFO] 🌐 [{os.path.basename(profile_dir)}] 専用プロキシ経由で接続します: {proxy_cfg['server']}{auth_mark}")

    args = [
        "--lang=ja-JP",
        "--disable-dev-shm-usage",
        "--test-type",
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-session-crashed-bubble",
        "--hide-crash-restore-bubble"
    ]
    if sys.platform != "win32":
        args.append("--no-sandbox")

    for pref_sub in ["Default/Preferences", "Preferences"]:
        pref_path = os.path.join(profile_dir, pref_sub)
        if os.path.exists(pref_path):
            try:
                with open(pref_path, "r", encoding="utf-8") as pf:
                    p_text = pf.read()
                p_text = p_text.replace('"exit_type":"Crashed"', '"exit_type":"Normal"')
                p_text = p_text.replace('"exited_cleanly":false', '"exited_cleanly":true')
                with open(pref_path, "w", encoding="utf-8") as pf:
                    pf.write(p_text)
            except Exception:
                pass

    for attempt in range(1, 5):
        try:
            launch_kwargs = dict(
                user_data_dir=profile_dir,
                headless=headless,
                channel="chrome",
                locale=fp.get("locale", "ja-JP"),
                timezone_id=fp.get("timezone_id", "Asia/Tokyo"),
                viewport=fp.get("viewport", {"width": 1280, "height": 850}),
                color_scheme=fp.get("color_scheme", "light"),
                args=args,
                ignore_default_args=["--enable-automation"]
            )
            if proxy_cfg:
                launch_kwargs["proxy"] = proxy_cfg

            try:
                context = p.chromium.launch_persistent_context(**launch_kwargs)
            except Exception as chrome_err:
                if "Executable doesn't exist" in str(chrome_err) or "Failed to launch chrome" in str(chrome_err):
                    if log_func:
                        log_func(f"[WARN] Google Chrome本体の起動に失敗したため内蔵Chromiumへ切替えてアカウント窓を起動します: {chrome_err}")
                    fallback_kwargs = {k: v for k, v in launch_kwargs.items() if k != "channel"}
                    context = p.chromium.launch_persistent_context(**fallback_kwargs)
                else:
                    raise

            try:
                context.add_init_script("""
                    Object.defineProperty(navigator, 'webdriver', { get: () => undefined });
                """)
            except Exception:
                pass

            restore_portable_session_if_needed(context, profile_dir, os.path.basename(profile_dir), log_func=log_func)
            return context
        except Exception as e:
            err_str = str(e)
            is_lock_err = any(k in err_str for k in ["Target page, context or browser has been closed", "closed", "ProcessSingleton", "Singleton", "user data directory is already in use"])
            if is_lock_err and attempt < 4:
                zombie_pids = _find_chrome_pids_for_profile(profile_dir, pipe_only=True)
                if zombie_pids:
                    if log_func:
                        log_func(f"[WARN] [{os.path.basename(profile_dir)}] 残留Chromeプロセス ({len(zombie_pids)}件) の終了・ロック解除を実行して再起動します... ({attempt}/3)")
                    _terminate_chrome_pids(zombie_pids, wait_sec=2.0)
                else:
                    all_pids = _find_chrome_pids_for_profile(profile_dir, pipe_only=False)
                    if all_pids and log_func:
                        log_func(f"[WARN] [{os.path.basename(profile_dir)}] このアカウント用の手動Chromeウィンドウが開いています（閉じてください）。再試行します... ({attempt}/3)")
                    elif log_func:
                        log_func(f"[WARN] [{os.path.basename(profile_dir)}] Chromeロック残骸または終了待機を検知。ロック掃除後に再起動します... ({attempt}/3)")
                    time.sleep(1.8 + attempt * 0.5)
                _cleanup_profile_locks(profile_dir)
                continue
            raise e


def setup_media_blocking(target_context_or_page, log_func=None):
    """
    【提案2: 画像・動画（リール等）読み込みブロック機能】
    Playwrightのネットワークルーティングを活用し、タイムラインやリール等の
    重い画像(.jpg .png .webp)や動画(.mp4 .webm)、音声、Webフォントの自動通信を遮断します。
    ※ ログイン・認証・チェックポイント・reCAPTCHA関連通信は一切遮断しません。
    """
    def route_filter(route):
        try:
            req = route.request
            method = req.method.upper()
            url = req.url.lower()
            res_type = (req.resource_type or "").lower()

            # 1. POST / PUT / PATCH によるアップロードやAPI、GraphQL、認証・チャレンジ関連は絶対に許可
            if method in ["POST", "PUT", "PATCH"]:
                route.continue_()
                return

            if any(k in url for k in ["/api/", "graphql", "upload", "logging", "session", "login", "challenge", "checkpoint", "auth_platform", "recaptcha", "gstatic", "accounts"]):
                route.continue_()
                return

            # 2. メディア・画像・フォントリソースを遮断
            if res_type in ["image", "media", "font"]:
                route.abort()
                return

            # 3. 拡張子による判定
            clean_url = url.split("?")[0].split("#")[0]
            blocked_exts = (
                ".jpg", ".jpeg", ".png", ".webp", ".gif", ".ico",
                ".mp4", ".webm", ".m4v", ".mov", ".mkv", ".avi",
                ".mp3", ".wav", ".ogg",
                ".woff", ".woff2", ".ttf", ".otf"
            )
            if any(clean_url.endswith(ext) for ext in blocked_exts):
                route.abort()
                return

            route.continue_()
        except Exception:
            try:
                route.continue_()
            except Exception:
                pass

    try:
        target_context_or_page.route("**/*", route_filter)
        if log_func:
            log_func("[INFO] ⚡ 【提案2: メディア通信遮断】有効: タイムラインの画像・動画・リール読み込みを自動ブロック（メモリ50-70%削減・CPUファン静音化）")
    except Exception as e:
        if log_func:
            log_func(f"[WARN] メディア遮断ルールの登録スキップ: {e}")

def test_session_id_online(token):
    """Meta/Threadsサーバーと通信してsessionidの有効性とアカウント名を即時判定"""
    import urllib.request, urllib.parse, re
    t = str(token or "").strip()
    if t.startswith("sessionid="):
        t = t[len("sessionid="):].strip()
    while t and t[0] in ('"', "'", ';'):
        t = t[1:].strip()
    while t and t[-1] in ('"', "'", ';'):
        t = t[:-1].strip()
    if not t or t.lower() == "nan" or t.startswith("ここに"):
        return False, "sessionidが未入力です", ""
    
    unq_t = urllib.parse.unquote(t)
    uid = unq_t.split(":")[0].strip() if ":" in unq_t else ""
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
        "Accept-Language": "ja,en-US;q=0.9,en;q=0.8",
        "Cookie": f"sessionid={unq_t}; ds_user_id={uid}"
    }
    try:
        req = urllib.request.Request("https://www.threads.net/", headers=headers)
        with urllib.request.urlopen(req, timeout=12) as res:
            html = res.read().decode("utf-8", errors="ignore")
            users = re.findall(r'\"username\":\"([a-zA-Z0-9_.-]+)\"', html)
            has_viewer = '"viewer":{' in html and '"viewer":null' not in html
            if (has_viewer and users) or (users and uid and uid in html):
                return True, users[0], uid
            else:
                return False, "認証セッションが無効か期限切れです", ""
    except Exception as e:
        return False, f"通信エラー: {e}", ""

def inject_session_cookies(context, raw_token, account_name, log_func=print):
    clean_prof_id = sanitize_account_folder_name(account_name) or str(account_name or "").lstrip("@").strip()
    token = str(raw_token or "").strip()
    if not token or token.lower() in ["nan", "none", ""] or token.startswith("ここに"):
        # プロファイルフォルダ (chrome_profiles/{clean_prof_id}/portable_session.json) に sessionid があれば読み込む
        prof_dirs = [
            os.path.join(BASE_DIR, "chrome_profiles", clean_prof_id),
            os.path.join(os.getcwd(), "chrome_profiles", clean_prof_id),
        ]
        for pdir in prof_dirs:
            pjson = os.path.join(pdir, "portable_session.json")
            if os.path.exists(pjson):
                try:
                    with open(pjson, "r", encoding="utf-8") as f:
                        data = json.load(f)
                        t = data.get("sessionid", "").strip() if isinstance(data, dict) else ""
                        cks = data.get("cookies", []) if isinstance(data, dict) else (data if isinstance(data, list) else [])
                        if not t and cks:
                            t = _extract_preferred_sessionid(cks)
                        if t:
                            token = t
                            if cks:
                                canonical_auth = {".threads.net", ".threads.com", ".instagram.com"}
                                safe_cks = [
                                    c for c in cks
                                    if isinstance(c, dict) and (c.get("name") not in ("sessionid", "ds_user_id") or str(c.get("domain") or "").strip().lower() in canonical_auth)
                                ]
                                try:
                                    context.add_cookies(safe_cks)
                                except Exception:
                                    pass
                            log_func(f"[INFO] [{account_name}] プロファイル永続化ファイル (portable_session.json) から sessionid を自動読み込み・適用しました。")
                            break
                except Exception:
                    pass
        if not token:
            # プロファイル永続化モード（Chrome既存Cookieストアを使用）
            return True

    if token.startswith("sessionid="):
        token = token[len("sessionid="):].strip()
    token = token.strip()
    while token and token[0] in ('"', "'", ';'):
        token = token[1:].strip()
    while token and token[-1] in ('"', "'", ';'):
        token = token[:-1].strip()
    if not token:
        return False

    import urllib.parse
    decoded_token = urllib.parse.unquote(token)
    ds_user_id = ""
    if ":" in decoded_token:
        potential_id = decoded_token.split(":")[0].strip()
        if potential_id.isdigit():
            ds_user_id = potential_id
    elif "%3A" in token.upper():
        potential_id = token.upper().split("%3A")[0].strip()
        if potential_id.isdigit():
            ds_user_id = potential_id

    # 既存のCookieをチェック: MetaがChrome内でローテーション更新した有効なsessionidがある場合は絶対に古いExcel値で上書きしない
    canonical_domains = [".threads.net", ".threads.com", ".instagram.com"]
    try:
        existing_cookies = context.cookies(["https://www.threads.net", "https://www.threads.com", "https://www.instagram.com"])
        live_canon = _extract_preferred_sessionid(existing_cookies)
        if live_canon and len(live_canon) > 15:
            # 正規親ドメインで不足しているものだけ現行の正規値で補完し、重複サブドメインCookieを除去
            present_canon = {
                str(c.get("domain") or "").strip().lower()
                for c in existing_cookies
                if c.get("name") == "sessionid" and len(str(c.get("value") or "").strip()) > 15
            }
            missing_canon = [d for d in canonical_domains if d not in present_canon]
            if missing_canon:
                cookie_expires = int(time.time()) + 31536000
                fill_cks = [{"name": "sessionid", "value": live_canon, "domain": d, "path": "/", "httpOnly": True, "secure": True, "sameSite": "Lax", "expires": cookie_expires} for d in missing_canon]
                try:
                    context.add_cookies(fill_cks)
                except Exception:
                    pass
            _prune_duplicate_auth_host_cookies(context, log_func=log_func)
            return True
    except Exception:
        pass

    if ds_user_id:
        log_func(f"[INFO] [{account_name}] sessionidからユーザーID ({ds_user_id}) を検出しました。")

    cookie_expires = int(time.time()) + 31536000  # 1年間有効（揮発防止）

    # 偽造MD5のdatr/mid/ig_didは絶対に注入しない（Meta側の正規デバイス判定に委ねる）
    # ※ サブドメイン(www.*)やホスト限定Cookie(url=)を同時注入するとMetaのセッション更新時に新旧Cookieが競合して強制ログアウトの原因になるため、親ドメインのみへ注入する
    cookies_to_add = []
    for domain in canonical_domains:
        cookies_to_add.append({
            "name": "sessionid",
            "value": decoded_token,
            "domain": domain,
            "path": "/",
            "httpOnly": True,
            "secure": True,
            "sameSite": "Lax",
            "expires": cookie_expires
        })
        if ds_user_id:
            cookies_to_add.append({
                "name": "ds_user_id",
                "value": str(ds_user_id),
                "domain": domain,
                "path": "/",
                "httpOnly": False,
                "secure": True,
                "sameSite": "Lax",
                "expires": cookie_expires
            })

    try:
        context.add_cookies(cookies_to_add)
    except Exception as e:
        log_func(f"[DEBUG] add_cookies error: {e}")

    _prune_duplicate_auth_host_cookies(context, log_func=log_func)

    # プロファイルフォルダに portable_session.json が無ければ自動初期生成
    try:
        pdir = os.path.join(BASE_DIR, "chrome_profiles", clean_prof_id)
        os.makedirs(pdir, exist_ok=True)
        pfile = os.path.join(pdir, "portable_session.json")
        if not os.path.exists(pfile):
            state_data = {"cookies": cookies_to_add, "origins": []}
            with open(pfile, "w", encoding="utf-8") as f:
                json.dump(state_data, f, ensure_ascii=False, indent=2)
            log_func(f"[INFO] [{account_name}] ✨ プロファイルフォルダ (chrome_profiles/{clean_prof_id}) と永続セッションを自動生成しました！")
    except Exception as pe:
        log_func(f"[DEBUG] 自動プロファイルファイル生成: {pe}")

    log_func(f"[SUCCESS] [{account_name}] sessionid を親ドメインへ安全に注入しました（正規デバイスCookie保護・重複Cookie回避）。")
    return True


def auto_refresh_and_save_session(context, account_name, profile_dir, account_file, log_func=print):
    """
    【提案3: セッション自動延命・ローテーション】
    Metaが更新・再発行した最新のCookie（sessionid, csrftoken, mid, datr等）をブラウザから自動抽出し、
    portable_session.json と アカウント情報.xlsx に上書き保存して永久延命します。
    """
    try:
        if not context:
            return
        _prune_duplicate_auth_host_cookies(context, log_func=None)
        cookies = context.cookies(["https://www.threads.com", "https://www.threads.net", "https://www.instagram.com"])
        if not cookies:
            return

        latest_sessionid = _extract_preferred_sessionid(cookies)

        if not latest_sessionid or len(latest_sessionid) < 15:
            # 🛡️ ログアウト状態での上書き破壊防止ガード！有効なsessionidがない場合は保存しない
            return

        target_dir = profile_dir if (profile_dir and os.path.isabs(profile_dir)) else os.path.join(BASE_DIR, profile_dir or f"chrome_profiles/{account_name}")
        os.makedirs(target_dir, exist_ok=True)

        portable_file = os.path.join(target_dir, "portable_session.json")
        cookies_file = os.path.join(target_dir, "cookies.json")

        try:
            context.storage_state(path=portable_file)
        except Exception:
            state_data = {"cookies": cookies, "origins": []}
            with open(portable_file, "w", encoding="utf-8") as f:
                json.dump(state_data, f, ensure_ascii=False, indent=2)

        try:
            with open(cookies_file, "w", encoding="utf-8") as f:
                json.dump(cookies, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

        # アカウント情報.xlsx の sessionid 列を最新値に更新
        if account_file and os.path.exists(account_file):
            try:
                import openpyxl
                wb = openpyxl.load_workbook(account_file)
                ws = None
                for s in wb.sheetnames:
                    if "アカウント" in s:
                        ws = wb[s]
                        break
                if not ws:
                    ws = wb.active

                headers = [str(c).strip() if c is not None else "" for c in next(ws.iter_rows(values_only=True))]
                id_col = 1
                sess_col = 2
                for idx, h in enumerate(headers, start=1):
                    if "アカウントID" in h or "アカウント名" in h: id_col = idx
                    elif "sessionid" in h.lower() or "auth" in h.lower(): sess_col = idx

                updated = False
                for row in range(2, ws.max_row + 1):
                    cid = str(ws.cell(row=row, column=id_col).value or "").strip()
                    if cid.lstrip("@").strip().lower() == account_name.lstrip("@").strip().lower():
                        cur_val = str(ws.cell(row=row, column=sess_col).value or "").strip()
                        if cur_val != latest_sessionid:
                            ws.cell(row=row, column=sess_col, value=latest_sessionid)
                            updated = True
                        break
                if updated:
                    wb.save(account_file)
                    log_func(f"[SUCCESS] ✨ [{account_name}] 【提案3: 延命完了】Metaが更新した最新セッションCookieを「アカウント情報.xlsx」に同期しました！")
                wb.close()
            except Exception as xe:
                log_func(f"[DEBUG] Excel同期スキップ: {xe}")

        log_func(f"[SUCCESS] 🔄 [{account_name}] 【提案3: 延命保存】Meta最新Cookie全{len(cookies)}件をプロファイルへ保存完了（強制ログアウト防止）。")
    except Exception as e:
        log_func(f"[DEBUG] auto_refresh_and_save_session: {e}")


def detect_phone_checkpoint_screen(page):
    """
    Metaの携帯電話番号認証（SMS / WhatsApp確認・本人確認ロック）要求画面を即時検知
    ※ 通常のログイン画面（ユーザーネーム/パスワード入力欄）との誤検知を100%防止
    """
    if not page:
        return False, ""
    try:
        cur_url = ""
        try:
            cur_url = (page.url or "").lower()
        except Exception:
            pass

        if any(k in cur_url for k in ["/challenge/", "/checkpoint/", "/auth_platform/", "/two_step_verification", "/accounts/suspended"]):
            return True, f"認証・ロックURL検知 ({cur_url})"

        # 通常のログイン画面やThreadsホームはチェックポイントではない
        if any(k in cur_url for k in ["/accounts/login", "/login", "threads.net/@", "instagram.com/direct"]):
            return False, ""

        # 通常のユーザーネーム/パスワード入力欄が表示されている場合はログイン画面
        try:
            if page.locator('input[name="username"]').first.is_visible(timeout=200) or page.locator('input[name="password"]').first.is_visible(timeout=200):
                return False, ""
        except Exception:
            pass

        content = ""
        try:
            content = page.content()
        except Exception:
            pass

        keywords = [
            "SMSまたはWhatsAppで送信されたコードでこの携帯電話番号を認証する必要があります",
            "電話番号を認証する必要があります",
            "携帯電話番号を入力",
            "電話番号を入力してください",
            "電話番号を追加",
            "電話番号の確認",
            "セキュリティコードを入力",
            "認証コードを入力",
            "本人確認を行ってください",
            "不審なログイン",
            "アカウントがロックされました",
            "アカウントが一時停止",
            "Enter your confirmation code",
            "Enter your mobile number",
            "Enter your phone number",
            "Add a phone number",
            "Confirm your phone number",
            "Confirm your info",
            "Help us confirm it's you",
            "We noticed unusual activity",
            "We suspended your account",
            "SMS or WhatsApp",
        ]
        for kw in keywords:
            if kw in content:
                return True, f"画面テキスト検知「{kw}」"

        checkpoint_selectors = [
            'input[name="security_code"]',
            'input[name="verificationCode"]',
            'input[name="phone_number"]',
            'input[type="tel"]',
            'button:has-text("コードを再送信")',
            'button:has-text("Resend code")',
            'text="SMSまたはWhatsApp"'
        ]
        for sel in checkpoint_selectors:
            try:
                if page.locator(sel).first.is_visible(timeout=200):
                    return True, f"要素検知 ({sel})"
            except Exception:
                pass
    except Exception:
        pass
    return False, ""


def safe_goto_threads(page, context, session_token, account_name, log_func=print, timeout=60000):
    """
    Threadsホーム (https://www.threads.net/) または ログイン画面 (https://www.threads.net/login) へ安全にアクセスします。
    セッションIDが無い場合や失効している場合は、無駄なリダイレクトループを避けて直接ログイン画面を開きます。
    net::ERR_TOO_MANY_REDIRECTS や about:blank を検知した場合は、端末Cookie(datr/mid)を保持したまま認証Cookieのみ整理して自己修復遷移します。
    """
    token_str = str(session_token or "").strip()
    has_valid_token = bool(token_str and token_str.lower() not in ["", "nan", "none"] and not token_str.startswith("ここに"))

    # Chromeプロファイル内に既存のCookie（手動ログイン済みセッション等）がある場合は必ずホームから開く
    has_profile_cookies = False
    try:
        prof_cks = context.cookies(["https://www.threads.net", "https://www.threads.com", "https://www.instagram.com"])
        has_profile_cookies = any(c.get("name") == "sessionid" and c.get("value") for c in prof_cks) or len(prof_cks) > 0
    except Exception:
        pass

    # セッションIDまたはプロファイルCookieがある場合はThreadsホームへ直接アクセス
    initial_url = "https://www.threads.net/" if (has_valid_token or has_profile_cookies) else "https://www.threads.net/login"
    
    redirect_detected = False
    too_many_redirects_confirmed = False
    try:
        log_func(f"[INFO] 🌐 [{account_name}] Threadsアクセス中 ({initial_url})...")
        page.goto(initial_url, timeout=timeout, wait_until="domcontentloaded")
        time.sleep(2.5)

        cur_u = (page.url or "").lower()
        if "about:blank" in cur_u:
            redirect_detected = True
        else:
            try:
                page_content = page.content()
                if "HTTP ERROR 429" in page_content or "429 Too Many Requests" in page_content:
                    log_func(f"[WARN] ⏳ [{account_name}] Metaアクセス頻度制限 (HTTP ERROR 429) を検知しました。セッションCookieは保護したまま待機・再接続します。")
                    time.sleep(3.0)
                elif any(k in page_content for k in [
                    "ERR_TOO_MANY_REDIRECTS",
                    "リダイレクトが繰り返し行われました",
                    "Cookie を削除してみてください",
                    "Cookieを削除してみてください",
                    "このページは動作していません"
                ]):
                    redirect_detected = True
                    too_many_redirects_confirmed = True
            except Exception:
                pass

    except Exception as e:
        err_str = str(e)
        if "ERR_TOO_MANY_REDIRECTS" in err_str or "too many redirects" in err_str.lower():
            redirect_detected = True
            too_many_redirects_confirmed = True
            log_func(f"[WARN] 🔄 [{account_name}] Page.goto: net::ERR_TOO_MANY_REDIRECTS を検知しました。")
        else:
            log_func(f"[WARN] [{account_name}] ページ接続警告 ({err_str[:60]}) — セッションCookieは保護します。")

    if redirect_detected or "about:blank" in (page.url or "").lower():
        # まず重複サブドメイン認証Cookieの掃除だけで改善するか threads.com で試行（有効なsessionidを無闇に消さない）
        if _prune_duplicate_auth_host_cookies(context, log_func=log_func):
            try:
                page.goto("https://www.threads.com/", timeout=35000, wait_until="domcontentloaded")
                time.sleep(2.5)
                if "about:blank" not in (page.url or "").lower():
                    return True
            except Exception as e_retry:
                if "ERR_TOO_MANY_REDIRECTS" in str(e_retry) or "too many redirects" in str(e_retry).lower():
                    too_many_redirects_confirmed = True

        if too_many_redirects_confirmed:
            log_func(f"[INFO] 🧹 [{account_name}] リダイレクトループ確定のため、端末Cookieを保持しつつ認証Cookieのみ整理してログイン画面へ自己修復遷移します...")
            clear_auth_cookies_preserve_device(context, log_func=log_func)
            time.sleep(1.0)
            fallback_targets = ["https://www.threads.com/login", "https://www.threads.net/login"]
        else:
            fallback_targets = ["https://www.threads.com/", "https://www.threads.net/"]

        for target_url in fallback_targets:
            try:
                page.goto(target_url, timeout=35000, wait_until="domcontentloaded")
                time.sleep(2.5)
                cur_after = (page.url or "").lower()
                if "about:blank" not in cur_after:
                    log_func(f"[INFO] 🚪 [{account_name}] 正常に画面 ({page.url}) を開きました。")
                    return True
            except Exception:
                pass

    return True

def set_account_status_in_excel(filepath, account_name, status="有効", reason=""):
    """
    アカウント情報.xlsx はユーザーが手動管理するため、プログラムから勝手に「無効」に書き換えることはしません。
    """
    return False


def detect_threads_logged_in(page):
    cur_u = (page.url or "").lower()
    # ログイン画面またはabout:blankの場合は確実に未認証
    if "/login" in cur_u or "about:blank" in cur_u:
        return False, "ログイン画面表示中"

    try:
        content = page.content()
        # ログイン画面テキストがある場合は未認証
        if any(w in content for w in ["Instagramアカウントでログイン", "Log in with Instagram", "パスワードを忘れた場合"]):
            return False, "ログイン画面表示中"

        # 1. ページ内部の Relay / 初期化データからログイン済みユーザーを判定
        if '"viewer":{' in content and ('"username":"' in content or '"id":"' in content):
            if '"viewer":null' not in content:
                import re
                m_user = re.search(r'"viewer":\{[^}]*"username":"([^"]+)"', content)
                user_found = m_user.group(1) if m_user else ""
                return True, f"セッション認証済み (ユーザー: @{user_found or '確認済'})"
    except Exception:
        pass

    # 2. UI要素での判定（日本語・英語・アイコン双方に対応）
    success_selectors = [
        'svg[aria-label="新しい投稿"]',
        'svg[aria-label="New post"]',
        'svg[aria-label="投稿を作成"]',
        'svg[aria-label="Create"]',
        'svg[aria-label="作成"]',
        'div[role="button"]:has-text("投稿")',
        'div[role="button"]:has-text("Post")',
        'a[href*="/@"]',
        'svg[aria-label="ホーム"]',
        'svg[aria-label="Home"]',
        'svg[aria-label="検索"]',
        'svg[aria-label="Search"]',
        'svg[aria-label="アクティビティ"]',
        'svg[aria-label="Activity"]',
        'svg[aria-label="プロフィール"]',
        'svg[aria-label="Profile"]'
    ]
    for sel in success_selectors:
        try:
            if page.locator(sel).first.is_visible(timeout=500):
                return True, f"ログイン済み要素 ({sel}) を検出"
        except Exception:
            pass

    # 3. 未ログイン要素のチェック
    unauth_selectors = [
        'span:has-text("Instagramでログイン")',
        'div[role="button"]:has-text("Instagramでログイン")',
        'button:has-text("Instagramでログイン")',
        'span:has-text("Log in with Instagram")',
        'button:has-text("Log in with Instagram")',
        'a[href*="/login"]'
    ]
    for sel in unauth_selectors:
        try:
            if page.locator(sel).first.is_visible(timeout=500):
                return False, f"未ログイン要素 ({sel}) を検出"
        except Exception:
            pass

    return False, "未認証状態"

def save_context_cookies_to_excel(context, filepath, account_name, log_func=print):
    try:
        cookies = context.cookies(["https://www.threads.com", "https://www.threads.net", "https://www.instagram.com"])
        new_sessionid = _extract_preferred_sessionid(cookies)
        if new_sessionid:
            ok = update_account_sessionid(filepath, account_name, new_sessionid)
            if ok:
                log_func(f"[INFO] [{account_name}] セッション状態を「アカウント情報.xlsx」と自動同期しました。")
            return new_sessionid
    except Exception as e:
        log_func(f"[WARN] sessionid 自動保存エラー: {e}")
    return ""

def find_login_form_inputs(page, timeout_sec=8):
    """
    現在の画面（Threads公式ログイン画面またはInstagramログイン画面）から
    ユーザーネーム欄とパスワード欄を安定・確実に自動検出します（最新Threads UI完全対応）。
    """
    user_loc = None
    pass_loc = None

    u_selectors = [
        'input[placeholder*="ユーザーネーム"]',
        'input[placeholder*="携帯電話番号"]',
        'input[placeholder*="メールアドレス"]',
        'input[aria-label*="ユーザーネーム"]',
        'input[aria-label*="ユーザー名"]',
        'input[aria-label*="電話番号"]',
        'input[name="username"]',
        'input[autocomplete="username"]',
        'input[type="text"]'
    ]
    p_selectors = [
        'input[placeholder*="パスワード"]',
        'input[aria-label*="パスワード"]',
        'input[type="password"]',
        'input[name="password"]',
        'input[autocomplete="current-password"]'
    ]

    start_t = time.time()
    while time.time() - start_t < timeout_sec:
        # パスワード欄を最優先で特定
        for p_sel in p_selectors:
            try:
                loc = page.locator(p_sel).first
                if loc.is_visible(timeout=200):
                    pass_loc = loc
                    break
            except Exception:
                pass

        # ユーザーネーム欄を特定
        for u_sel in u_selectors:
            try:
                loc = page.locator(u_sel).first
                if loc.is_visible(timeout=200):
                    user_loc = loc
                    break
            except Exception:
                pass

        # フォールバック: 画面上の全可視inputから割り当て
        if not user_loc or not pass_loc:
            try:
                inputs = page.locator('input:visible').all()
                cand_texts = []
                cand_passes = []
                for inp in inputs:
                    itype = (inp.get_attribute("type") or "text").lower()
                    if itype in ["password"]:
                        cand_passes.append(inp)
                    elif itype in ["text", "email", "tel"] or not itype:
                        cand_texts.append(inp)
                if cand_passes and not pass_loc:
                    pass_loc = cand_passes[0]
                if cand_texts and not user_loc:
                    user_loc = cand_texts[0]
            except Exception:
                pass

        if user_loc and pass_loc:
            break
        time.sleep(0.5)

    return user_loc, pass_loc


def execute_id_pw_login(page, context, account_name, password, log_func=print):
    """
    【Threads直接ID/PW自動ログイン】
    Threadsのログイン画面（「Instagramアカウントでログイン」フォーム）に、
    Excelに登録されたアカウントID（例: takiishinchi01）とパスワード（例: shinki0924）を
    確実に入力し、「ログイン」ボタンをクリックして正規セッションを即時確立します。
    """
    clean_id = str(account_name or "").lstrip("@").strip()
    clean_pw = str(password or "").strip()
    if not clean_pw:
        log_func(f"[WARN] ⚠️ [{account_name}] パスワードがExcelに登録されていないため、ID/PW自動ログインをスキップします。")
        return False

    log_func("=" * 60)
    log_func(f"[INFO] 🔐 [{account_name}] 【Threads ID/PW自動ログイン実行】 (ID: @{clean_id})")
    log_func("=" * 60)

    try:
        cur_u = (page.url or "").lower()
        log_func(f"[INFO] 🔍 [{account_name}] 画面 (URL: {page.url}) の入力フォームを確認中...")

        # 画面が about:blank または Threadsログイン画面でない場合は直接Threadsログインへ移動
        if "about:blank" in cur_u or ("threads.net" not in cur_u and "instagram.com" not in cur_u):
            log_func(f"[INFO] 🌐 [{account_name}] Threads公式ログイン画面 (https://www.threads.net/login) へアクセスします...")
            try:
                page.goto("https://www.threads.net/login", timeout=35000, wait_until="domcontentloaded")
                time.sleep(2.5)
            except Exception as e_goto:
                log_func(f"[WARN] [{account_name}] ログイン画面アクセス警告: {e_goto}")

        # 入力フォーム検出（最大10秒待機）
        user_loc, pass_loc = find_login_form_inputs(page, timeout_sec=10)

        # もしThreads画面で入力欄が出ず「Instagramアカウントでログイン」等のボタンのみの場合はクリック
        if not user_loc or not pass_loc:
            for sso_sel in [
                'button:has-text("Instagramアカウントでログイン")',
                'button:has-text("Instagramでログイン")',
                'div[role="button"]:has-text("Instagramアカウントでログイン")',
                'div[role="button"]:has-text("Instagramでログイン")',
                'a[href*="/login"]'
            ]:
                try:
                    sso_btn = page.locator(sso_sel).first
                    if sso_btn.is_visible(timeout=400):
                        log_func(f"[INFO] 🔘 [{account_name}] ログイン展開ボタン ({sso_sel}) をクリックします...")
                        sso_btn.click()
                        time.sleep(2.0)
                        user_loc, pass_loc = find_login_form_inputs(page, timeout_sec=6)
                        if user_loc and pass_loc:
                            break
                except Exception:
                    pass

        # それでも見つからない場合のInstagram直接アクセス
        if not user_loc or not pass_loc:
            if "instagram.com" not in (page.url or "").lower():
                log_func(f"[INFO] 🌐 [{account_name}] Threadsログイン画面で入力欄が見つからないため、Instagram認証画面へ遷移します...")
                try:
                    page.goto("https://www.instagram.com/accounts/login/", timeout=35000, wait_until="domcontentloaded")
                    time.sleep(3.0)
                    user_loc, pass_loc = find_login_form_inputs(page, timeout_sec=8)
                except Exception as e_goto:
                    log_func(f"[WARN] [{account_name}] Instagram遷移警告: {e_goto}")

        if not user_loc or not pass_loc:
            log_func(f"[ERROR] ❌ [{account_name}] ログイン入力欄（ユーザーネーム・パスワード）が検出できませんでした (現在のURL: {page.url})。")
            return False

        # 入力フォームにアカウントIDとパスワードを確実に全選択クリア＆入力
        log_func(f"[INFO] ✍️ [{account_name}] ログイン画面のユーザー名欄に『{clean_id}』を入力中...")
        user_loc.click()
        time.sleep(0.3)
        try:
            user_loc.press("Control+A")
            user_loc.press("Backspace")
        except Exception:
            pass
        user_loc.fill(clean_id)
        try:
            user_loc.evaluate("(el, val) => { el.value = val; el.dispatchEvent(new Event('input', { bubbles: true })); el.dispatchEvent(new Event('change', { bubbles: true })); }", clean_id)
        except Exception:
            pass
        time.sleep(0.4)

        log_func(f"[INFO] ✍️ [{account_name}] パスワード欄にパスワードを入力中...")
        pass_loc.click()
        time.sleep(0.3)
        try:
            pass_loc.press("Control+A")
            pass_loc.press("Backspace")
        except Exception:
            pass
        pass_loc.fill(clean_pw)
        try:
            pass_loc.evaluate("(el, val) => { el.value = val; el.dispatchEvent(new Event('input', { bubbles: true })); el.dispatchEvent(new Event('change', { bubbles: true })); }", clean_pw)
        except Exception:
            pass
        time.sleep(0.5)

        # 送信ボタン（「ログイン」または「Log in」）をクリック
        submit_btn = None
        for s_sel in [
            'button:has-text("ログイン")',
            'div[role="button"]:has-text("ログイン")',
            'button[type="submit"]',
            'form button',
            'form div[role="button"]',
            'div:has-text("ログイン")[role="button"]',
            'span:has-text("ログイン")',
            'button:has-text("Log in")',
            'button:has-text("Log In")'
        ]:
            try:
                b = page.locator(s_sel).first
                if b.is_visible(timeout=500):
                    submit_btn = b
                    break
            except Exception:
                pass

        if submit_btn:
            log_func(f"[INFO] 🚀 [{account_name}] 「ログイン」ボタンをクリックしました。Instagram認証ラグ待機中...")
            try:
                submit_btn.click()
            except Exception:
                pass_loc.press("Enter")
        else:
            log_func(f"[INFO] 🚀 [{account_name}] Enterキーでログイン情報を送信しました。Instagram認証ラグ待機中...")
            pass_loc.press("Enter")

        # -----------------------------------------------------------------
        # 【ラグ待機＆Instagramログイン確認フェーズ】
        # Instagram/Meta側の認証処理・通信ラグがあるため、最大60秒間しっかり待機。
        # recaptcha / challenge / checkpoint 画面を「ログイン完了」と誤検知することを100%防止！
        # -----------------------------------------------------------------
        log_func(f"[INFO] ⏳ [{account_name}] Instagramの認証処理・通信ラグを待機しています（最大60秒）...")
        instagram_logged_in = False
        recaptcha_announced = False
        
        for wait_i in range(1, 61):
            time.sleep(1.0)
            cur_u = (page.url or "").lower()

            # 1. パスワード不一致等の致命的エラー検知
            try:
                page_content = page.content()
                if any(w in page_content for w in ["パスワードが正しくありません", "ユーザーネームが正しくありません", "Incorrect Password", "The password you entered is incorrect"]):
                    log_func(f"[ERROR] ❌ [{account_name}] パスワード不一致のエラーが返されました。エクセルのパスワードをご確認ください。")
                    return False
                if "利用規約" in page_content and "一時的に停止" in page_content:
                    log_func(f"[CRITICAL] 🚨 [{account_name}] アカウント一時停止画面を検知しました。")
                    return False
            except Exception:
                pass

            # 2. 電話番号確認ロック / reCAPTCHA / セキュリティ確認画面の検知（誤検知防止ガード！）
            is_cp_login, cp_login_why = detect_phone_checkpoint_screen(page)
            if is_cp_login:
                log_func("=" * 60)
                log_func(f"[CRITICAL] 🚨 [{account_name}] ログイン中に携帯電話番号認証・本人確認画面を検知しました（{cp_login_why}）。")
                log_func(f"[INFO] 🛑 アカウント保護のため自動ログイン試行を即中止します。")
                log_func("=" * 60)
                return False

            is_recaptcha_or_challenge = any(k in cur_u for k in [
                "recaptcha", "auth_platform", "challenge", "checkpoint", "two_factor", "two_step_verification"
            ])
            if not is_recaptcha_or_challenge:
                try:
                    if any(w in page.content() for w in ["recaptcha", "ロボットではありません", "セキュリティチェック", "認証コード"]):
                        is_recaptcha_or_challenge = True
                except Exception:
                    pass

            if is_recaptcha_or_challenge:
                if not recaptcha_announced or wait_i % 10 == 0:
                    log_func("=" * 60)
                    log_func(f"[WARN] 🤖 [{account_name}] Metaのセキュリティ確認画面（reCAPTCHA等）を検知しました！")
                    log_func(f"[INFO] 👉 開いているブラウザ画面でロボット確認（チェックボックス等）を行ってください。認証完了を自動待機しています... ({wait_i}/60秒)")
                    log_func("=" * 60)
                    recaptcha_announced = True

                # reCAPTCHA画面の「次へ」「確認」「送信」ボタンがあれば自動クリックも試行
                for c_btn_sel in [
                    'button:has-text("次へ")',
                    'button:has-text("送信")',
                    'button:has-text("確認")',
                    'button:has-text("Continue")',
                    'button:has-text("Submit")'
                ]:
                    try:
                        cand_b = page.locator(c_btn_sel).first
                        if cand_b.is_visible(timeout=200):
                            cand_b.click()
                    except Exception:
                        pass
                continue  # reCAPTCHA解除完了までThreadsに勝手に遷移させない！

            # 3. 「ログイン情報を保存」「後で」「Save Info」「Not Now」等のポップアップ処理
            for pop_sel in [
                'button:has-text("後で")',
                'div[role="button"]:has-text("後で")',
                'button:has-text("ログイン情報を保存")',
                'button:has-text("情報を保存")',
                'button:has-text("Save info")',
                'button:has-text("Not now")',
                'button:has-text("次へ")'
            ]:
                try:
                    pop = page.locator(pop_sel).first
                    if pop.is_visible(timeout=300):
                        log_func(f"[INFO] 🔘 [{account_name}] 画面上のダイアログ ({pop_sel}) を自動クリックしました。")
                        pop.click(force=True)
                        time.sleep(1.0)
                except Exception:
                    pass

            # 4. 認証Cookie (sessionid) の生成確認（recaptchaやlogin画面にいないこと）
            try:
                all_cookies = context.cookies()
                has_sess = any(c.get("name") == "sessionid" and len(str(c.get("value") or "")) > 15 for c in all_cookies)
                if has_sess and not any(k in cur_u for k in ["/login", "recaptcha", "auth_platform", "challenge", "checkpoint"]):
                    log_func(f"[SUCCESS] 🔑 [{account_name}] Instagram正規セッションCookie (sessionid) の生成を確認しました！")
                    instagram_logged_in = True
                    break
            except Exception:
                pass

            # 5. Threads画面に直接到達・認証済み判定
            if "threads.net" in cur_u and "/login" not in cur_u:
                is_ok, _ = detect_threads_logged_in(page)
                if is_ok:
                    instagram_logged_in = True
                    break

            # 6. Instagram正規画面（フィード・プロフィール）へ到達確認
            if "instagram.com" in cur_u and not any(k in cur_u for k in ["/accounts/login", "recaptcha", "auth_platform", "challenge", "checkpoint", "about:blank"]):
                log_func(f"[SUCCESS] 🚪 [{account_name}] Instagram正規画面へのログイン完了を確認しました (URL: {page.url})。")
                instagram_logged_in = True
                break

            if wait_i % 5 == 0 and not is_recaptcha_or_challenge:
                log_func(f"[INFO] ⏳ [{account_name}] 認証待機中... ({wait_i}/60秒)")

        time.sleep(2.0)

        # -----------------------------------------------------------------
        # 【Threads連携フェーズ】
        # Instagram側でログイン完了が確認された後、Threadsホームへ安全に遷移・連携
        # -----------------------------------------------------------------
        cur_u = (page.url or "").lower()
        if "threads.net" not in cur_u or "/login" in cur_u:
            log_func(f"[INFO] 🌐 [{account_name}] Instagramログイン完了を確認！Threadsホーム画面へ遷移してセッションを確立します...")
            try:
                page.goto("https://www.threads.net/", timeout=45000, wait_until="domcontentloaded")
                time.sleep(3.5)
            except Exception as e_th:
                log_func(f"[WARN] [{account_name}] Threadsホーム遷移警告: {e_th}")

        # Threadsで「〇〇として続行」「Instagramでログイン」ボタンがあればクリックして紐付け
        for cont_sel in [
            'button:has-text("としてログイン")',
            'div[role="button"]:has-text("としてログイン")',
            'span:has-text("としてログイン")',
            f'button:has-text("{clean_id}")',
            'button:has-text("Continue as")',
            'button:has-text("Instagramでログイン")',
            'div[role="button"]:has-text("Instagramでログイン")',
            'span:has-text("Instagramでログイン")',
            'button:has-text("Instagramで続行")',
            'button:has-text("次へ")'
        ]:
            try:
                c_btn = page.locator(cont_sel).first
                if c_btn.is_visible(timeout=1000):
                    log_func(f"[INFO] 🔗 [{account_name}] Threads連携ボタン ({cont_sel}) を検出。自動クリックしました。")
                    c_btn.click(force=True)
                    time.sleep(3.5)
                    break
            except Exception:
                pass

        # 最終認証判定（最大25秒）
        for _ in range(25):
            is_ok, reason = detect_threads_logged_in(page)
            if is_ok:
                log_func(f"[SUCCESS] 🎉 [{account_name}] 【ID/PW完全自動ログイン大成功！】正規プロファイルを確立しました！（{reason}）")
                p_dir = os.path.join(BASE_DIR, f"chrome_profiles/{account_name}")
                save_portable_session_file(context, p_dir, account_name, log_func)
                return True
            time.sleep(1.0)

        final_u = (page.url or "").lower()
        if "threads.net" in final_u and not any(k in final_u for k in ["/login", "recaptcha", "auth_platform", "challenge"]):
            log_func(f"[SUCCESS] 🎉 [{account_name}] Threadsホーム画面への到達を確認し、認証成功と判定しました！")
            p_dir = os.path.join(BASE_DIR, f"chrome_profiles/{account_name}")
            save_portable_session_file(context, p_dir, account_name, log_func)
            return True

        log_func(f"[WARN] ❌ [{account_name}] ログイン後の認証確認が完了しませんでした (URL: {page.url})。")
        return False
    except Exception as e:
        log_func(f"[ERROR] [{account_name}] ID/PW自動ログイン例外: {e}")
        return False


def ensure_authenticated_session(page, context, account, filepath, log_func=print, wait_timeout_sec=30, acc_state=None):
    account_name = str(account.get("アカウントID") or account.get("アカウント名") or account.get("アカウント") or account if isinstance(account, dict) else account).strip().lstrip("@")
    password = ""
    if isinstance(account, dict):
        password = str(account.get("パスワード") or account.get("password") or account.get("PW") or account.get("Pass") or account.get("暗証番号") or "").strip()
    
    # Excelからのフェイルセーフ取得
    if not password and filepath and os.path.exists(filepath):
        try:
            recs = read_excel_records(filepath)
            for r in recs:
                rid = str(r.get("アカウントID") or r.get("アカウント名") or "").strip().lstrip("@")
                if rid == account_name or not account_name:
                    pw_cand = str(r.get("パスワード") or r.get("password") or r.get("PW") or r.get("Pass") or r.get("暗証番号") or "").strip()
                    if pw_cand:
                        password = pw_cand
                        break
            if not password and recs and len(recs) == 1:
                password = str(recs[0].get("パスワード") or recs[0].get("password") or "").strip()
        except Exception:
            pass

    # 生Excel直接セル読み出しフォールバック (openpyxl)
    if not password and filepath and os.path.exists(filepath):
        try:
            import openpyxl
            wb_tmp = openpyxl.load_workbook(filepath, data_only=True)
            ws_tmp = wb_tmp.active
            for r in ws_tmp.iter_rows(values_only=True):
                if not r: continue
                r_strs = [str(c).strip() for c in r if c is not None]
                if any(k in "".join(r_strs) for k in ["パスワード", "password", "PW", "Pass"]):
                    continue
                # アカウント行を見つけた場合
                if len(r) >= 2 and r[1] is not None and str(r[1]).strip():
                    c0 = str(r[0] or "").strip().lstrip("@")
                    c1 = str(r[1] or "").strip()
                    if not account_name or c0 == account_name:
                        password = c1
                        break
            wb_tmp.close()
        except Exception:
            pass

    time.sleep(1.5)
    is_cp, cp_why = detect_phone_checkpoint_screen(page)
    if is_cp:
        log_func(f"[WARN] 🚨 [{account_name}] 携帯電話番号（SMS）認証画面を検知しました（{cp_why}）。")
        if acc_state is not None:
            acc_state["checkpoint_paused"] = True
            acc_state["checkpoint_reason"] = cp_why
        return False

    _, _, _, p_dir_resolved = _resolve_profile_dir_for_account(account if isinstance(account, dict) else account_name)

    # 既にログイン成功しているか判定
    is_ok, reason = detect_threads_logged_in(page)
    if is_ok:
        log_func(f"[SUCCESS] [{account_name}] Chromeプロファイルのセッションで自動ログイン確認完了！（{reason}）")
        save_portable_session_file(context, p_dir_resolved, account_name, log_func)
        if acc_state:
            acc_state["login_cooldown_until"] = 0
            acc_state["login_cooldown_started"] = False
            acc_state["pure_profile_mode"] = True
        return True

    # 未ログイン・ログアウト画面を検知した場合
    log_func(f"[INFO] [{account_name}] Threads画面のセッション照合中 (URL: {page.url})...")

    # 1. まずワンクリック連携ボタンを試行
    for cont_sel in [
        'button:has-text("としてログイン")',
        'div[role="button"]:has-text("としてログイン")',
        'span:has-text("としてログイン")',
        'button:has-text("Continue as")',
        'div[role="button"]:has-text("Instagramでログイン")',
        'button:has-text("Instagramでログイン")',
        'span:has-text("Instagramでログイン")',
        'button:has-text("Instagramで続行")'
    ]:
        try:
            btn = page.locator(cont_sel).first
            if btn.is_visible(timeout=800):
                log_func(f"[INFO] [{account_name}] 連携ボタン ({cont_sel}) を検出。クリック試行中...")
                btn.click(force=True)
                time.sleep(3)
                break
        except Exception:
            pass

    is_cp_after_sso, cp_sso_why = detect_phone_checkpoint_screen(page)
    if is_cp_after_sso:
        log_func(f"[WARN] 🚨 [{account_name}] 連携ボタン後に携帯電話番号（SMS）認証画面を検知しました（{cp_sso_why}）。")
        if acc_state is not None:
            acc_state["checkpoint_paused"] = True
            acc_state["checkpoint_reason"] = cp_sso_why
        return False

    is_ok, reason = detect_threads_logged_in(page)
    if is_ok:
        log_func(f"[SUCCESS] 🎉 [{account_name}] ワンクリック連携により自動ログイン復帰しました！（{reason}）")
        save_portable_session_file(context, p_dir_resolved, account_name, log_func)
        if acc_state:
            acc_state["login_cooldown_until"] = 0
            acc_state["login_cooldown_started"] = False
            acc_state["pure_profile_mode"] = True
        return True

    # 2. セッションIDが入っていない場合、またはセッションIDでログインできない場合 ➔ 入力されているID/PWで自動ログインを実行
    if password:
        if acc_state and acc_state.get("migrated_from_other_pc") and acc_state.get("migration_idpw_attempted"):
            log_func(f"[WARN] 🛑 [{account_name}] 別PC/VPSへの移行直後にID/PWログインが再要求されたため、電話番号ロック防止のため連続自動ログインを停止します。")
            log_func(f"[INFO] 💡 [{account_name}] 「🛠️ 手動Chrome起動」または「アカウント情報.xlsx」の『プロキシ』設定でIPを一致させてログイン確認してください。")
            acc_state["checkpoint_paused"] = True
            acc_state["checkpoint_reason"] = "別PC移行後の再ログイン保護停止（要手動ログイン確認）"
            return False

        session_token_present = False
        if isinstance(account, dict):
            session_token_present = bool(str(account.get("auth_token") or account.get("sessionid") or "").strip())
        
        log_func("=" * 60)
        if not session_token_present:
            log_func(f"[INFO] 🔐 [{account_name}] セッションID未設定を検知。Excelに入力されている【ID/パスワード】で自動ログインを実行します！")
        else:
            log_func(f"[INFO] 🔐 [{account_name}] セッションID失効または無効を検知。Excelに入力されている【ID/パスワード】で自動復帰ログインを実行します！")
        log_func("=" * 60)

        # 信頼済み端末Cookie (datr/mid/ig_did) は保護しつつ認証セッションCookieのみ整理
        clear_auth_cookies_preserve_device(context, log_func=log_func)
        time.sleep(0.5)

        if acc_state is not None and acc_state.get("migrated_from_other_pc"):
            acc_state["migration_idpw_attempted"] = True

        ok = execute_id_pw_login(page, context, account_name, password, log_func=log_func)
        if ok:
            save_portable_session_file(context, p_dir_resolved, account_name, log_func)
            if acc_state:
                acc_state["login_cooldown_until"] = 0
                acc_state["login_cooldown_started"] = False
                acc_state["pure_profile_mode"] = True
            # 新しいセッションIDをアカウント情報.xlsxに同期
            save_context_cookies_to_excel(context, filepath, account_name, log_func=log_func)
            return True
        else:
            is_cp_end, cp_end_why = detect_phone_checkpoint_screen(page)
            if is_cp_end and acc_state is not None:
                acc_state["checkpoint_paused"] = True
                acc_state["checkpoint_reason"] = cp_end_why
            log_func(f"[WARN] ❌ [{account_name}] ID/PW自動ログインに失敗しました。パスワードまたはSMS認証要求をご確認ください。")
            return False
    else:
        log_func(f"[WARN] [{account_name}] セッションIDが未設定または無効で、パスワードも「アカウント情報.xlsx」に未記入のため、ログインを実行できません。Excelの「パスワード」列にご記入ください。")
        return False

def resolve_image_path(raw_path, post_text="", account_name="", theme_name=""):
    search_dirs = []
    clean_acc = sanitize_account_folder_name(account_name)
    clean_theme = sanitize_theme_folder_name(theme_name) if theme_name else ""
    if clean_acc and clean_theme:
        search_dirs.extend([
            os.path.join(BASE_DIR, "images", clean_acc, clean_theme),
            os.path.join(BASE_DIR, "imeges", clean_acc, clean_theme),
            os.path.join(os.getcwd(), "images", clean_acc, clean_theme),
            os.path.join(os.getcwd(), "imeges", clean_acc, clean_theme),
        ])
    if clean_acc:
        search_dirs.extend([
            os.path.join(BASE_DIR, "images", clean_acc),
            os.path.join(BASE_DIR, "imeges", clean_acc),
            os.path.join(os.getcwd(), "images", clean_acc),
            os.path.join(os.getcwd(), "imeges", clean_acc),
        ])
    search_dirs.extend([
        os.path.join(BASE_DIR, "images"),
        os.path.join(BASE_DIR, "imeges"),
        BASE_DIR,
        os.path.join(os.getcwd(), "images"),
        os.path.join(os.getcwd(), "imeges"),
        os.getcwd(),
    ])

    def _search_in_dirs(token):
        if not token:
            return ""
        cleaned = str(token).strip().strip('"\'')
        if cleaned.lower() in ["", "nan", "none"]:
            return ""
        if os.path.isabs(cleaned) and os.path.exists(cleaned):
            return cleaned
        norm_rel = cleaned.replace("\\", "/").lstrip("/")
        for d in search_dirs:
            cand = os.path.join(d, cleaned)
            if os.path.exists(cand) and os.path.isfile(cand):
                return os.path.abspath(cand)
            if norm_rel != cleaned:
                cand_norm = os.path.join(d, norm_rel)
                if os.path.exists(cand_norm) and os.path.isfile(cand_norm):
                    return os.path.abspath(cand_norm)
            base_name = os.path.basename(norm_rel)
            cand_base = os.path.join(d, base_name)
            if os.path.exists(cand_base) and os.path.isfile(cand_base):
                return os.path.abspath(cand_base)
        # フォールバック: アカウント画像フォルダ配下のサブフォルダ(他テーマ含む)も探索
        if clean_acc:
            base_name = os.path.basename(norm_rel)
            for root_base in [
                os.path.join(BASE_DIR, "images", clean_acc),
                os.path.join(BASE_DIR, "imeges", clean_acc),
            ]:
                if os.path.isdir(root_base):
                    try:
                        for sub in sorted(os.listdir(root_base)):
                            sub_path = os.path.join(root_base, sub)
                            if os.path.isdir(sub_path):
                                c_sub = os.path.join(sub_path, base_name)
                                if os.path.exists(c_sub) and os.path.isfile(c_sub):
                                    return os.path.abspath(c_sub)
                    except Exception:
                        pass
        return ""

    if raw_path and str(raw_path).strip().lower() not in ["", "nan", "none"]:
        found = _search_in_dirs(raw_path)
        if found:
            return found

    if post_text:
        try:
            matches = [m.group(0) for m in re.finditer(r'[-a-zA-Z0-9_./\\:]+?\.(?:png|jpg|jpeg|webp|gif)', str(post_text), re.IGNORECASE)]
            for m in matches:
                m_clean = m.strip(' ,()[]{}')
                found = _search_in_dirs(m_clean)
                if found:
                    return found
        except Exception:
            pass

    return ""

def make_valid_sample_png(width=600, height=600, r=0, g=149, b=246):
    """600x600 の高画質単色PNGバイナリを純粋Python(標準ライブラリのみ)で生成"""
    import zlib, struct
    def chunk(tag, data):
        return struct.pack('>I', len(data)) + tag + data + struct.pack('>I', zlib.crc32(tag + data) & 0xffffffff)
    header = b'\x89PNG\r\n\x1a\n'
    ihdr = chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0))
    raw_row = b'\x00' + bytes([r, g, b] * width)
    raw_data = raw_row * height
    idat = chunk(b'IDAT', zlib.compress(raw_data, 9))
    iend = chunk(b'IEND', b'')
    return header + ihdr + idat + iend

def ensure_valid_image(img_path, log_func=None):
    """
    Threadsの画像アップロード要件（極小10x10画像や破損ファイルの拒否）を満たすよう自動検証・修復。
    ファイルサイズが500バイト未満の場合はThreadsが「添付ファイルを添付できませんでした」と拒否するため
    高解像度(600x600)の有効なPNGへ自動修復・最適化します。
    """
    if not img_path or not os.path.exists(img_path):
        return img_path
    try:
        abs_p = os.path.abspath(img_path)
        size = os.path.getsize(abs_p)
        if size < 500:
            if log_func:
                log_func(f"[INFO] 画像 '{os.path.basename(abs_p)}' は極小サイズ({size}バイト)のため、Threads仕様を満たす600x600の高解像度画像に自動修復しました。")
            color = (0, 149, 246) if "2" not in os.path.basename(abs_p) else (120, 50, 220)
            valid_bytes = make_valid_sample_png(600, 600, *color)
            with open(abs_p, "wb") as f:
                f.write(valid_bytes)
        return abs_p
    except Exception as e:
        if log_func:
            log_func(f"[WARN] 画像検証中: {e}")
        return os.path.abspath(img_path)

def set_topic_in_threads_composer(page, dialog, topic_name, body_textbox=None, log_func=None):
    """
    Threads新規投稿モーダル内で「コミュニティまたはトピック」を設定する関数
    ※ユーザーの指示通り、アカウント名（ユーザー名）の右側にある「コミュニティまたはトピック」設定ボタンをクリックし、
      登録ワード（例: 飛田新地）を検索・入力して候補ポップオーバーから座標クリックで確定します。
    ※本文への #ハッシュタグ追記は一切行いません（完全ネイティブUI設定）。
    """
    if not topic_name or not str(topic_name).strip() or str(topic_name).strip().lower() in ["none", "nan"]:
        return False
    clean_topic = str(topic_name).strip().lstrip('#').strip()
    if not clean_topic or re.match(r'^\+?\d+(\.0+)?$', clean_topic):
        return False

    if log_func:
        log_func(f"[*] アカウント名右側の「コミュニティまたはトピック」に「{clean_topic}」を設定します...")

    topic_set = False
    try:
        search_root = dialog if (dialog and dialog.is_visible()) else page
    except Exception:
        search_root = page

    # 1. 本文入力欄の上端座標を取得（ヘッダー領域と区別するため）
    tb_top_y = None
    try:
        tb_ref = body_textbox if body_textbox else search_root.locator('div[role="textbox"], div[contenteditable="true"]').last
        if tb_ref and tb_ref.is_visible():
            tb_box = tb_ref.bounding_box()
            if tb_box:
                tb_top_y = tb_box['y']
    except Exception:
        tb_top_y = None

    def _dismiss_topic_popover_safely():
        """モーダルを閉じずに、開いているトピック候補ポップオーバーだけを安全に閉じる"""
        try:
            for hdr_sel in ['span:text-is("新しいスレッド")', 'div:text-is("新しいスレッド")', 'span:text-is("New thread")']:
                hdr = search_root.locator(hdr_sel).first
                if hdr.is_visible():
                    hbox = hdr.bounding_box()
                    if hbox:
                        page.mouse.click(hbox['x'] + hbox['width'] / 2, hbox['y'] + hbox['height'] / 2)
                        time.sleep(0.35)
                        return
        except Exception:
            pass
        try:
            d_box = search_root.bounding_box() if (search_root and search_root != page) else None
            if d_box:
                page.mouse.click(d_box['x'] + d_box['width'] * 0.5, d_box['y'] + 24)
                time.sleep(0.35)
        except Exception:
            pass

    def _find_topic_option_point():
        """最前面ポップオーバー内にある候補行（「飛田新地」等）をDOM幾何＋最前面判定で正確に特定"""
        try:
            return page.evaluate("""(topic) => {
                const norm = (s) => (s || '').replace(/\\s+/g, ' ').trim();
                const isEditable = (el) => {
                    if (!el) return false;
                    const tag = (el.tagName || '').toUpperCase();
                    if (tag === 'INPUT' || tag === 'TEXTAREA') return true;
                    if (el.isContentEditable) return true;
                    if (el.querySelector && el.querySelector('input, textarea, [contenteditable="true"]')) return true;
                    return false;
                };
                const nodes = Array.from(document.querySelectorAll(
                    'div[role="listbox"] [role="option"], div[role="listbox"] [role="button"], ' +
                    '[role="option"], [role="menuitem"], div[role="button"], button, a, div[tabindex="0"], li, span'
                ));
                const candidates = [];
                for (const el of nodes) {
                    if (isEditable(el)) continue;
                    const rect = el.getBoundingClientRect();
                    if (rect.width < 16 || rect.width > 480 || rect.height < 14 || rect.height > 100) continue;
                    if (rect.top < 20 || rect.bottom > window.innerHeight - 10) continue;
                    const rawText = (el.innerText || '');
                    const txt = norm(rawText);
                    if (!txt || txt.length > 120 || !txt.includes(topic)) continue;
                    if (
                        txt.includes('コミュニティまたはトピック') ||
                        txt.includes('新しいスレッド') ||
                        txt.includes('キャンセル') ||
                        txt.includes('投稿オプション')
                    ) continue;

                    const cx = rect.left + rect.width / 2;
                    const cy = rect.top + rect.height / 2;
                    const topEl = document.elementFromPoint(cx, cy);
                    if (!topEl || (!el.contains(topEl) && !topEl.contains(el))) continue;

                    const lines = rawText.split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
                    const firstLine = lines[0] || '';
                    let score = 0;
                    if (firstLine === topic || firstLine === `「${topic}」` || firstLine === `#${topic}`) score += 120;
                    else if (txt.includes('追加') || txt.includes('Add') || txt.includes('作成') || txt.includes('Create')) score += 85;
                    else score += 35;

                    const role = el.getAttribute('role') || '';
                    const tag = (el.tagName || '').toUpperCase();
                    if (['option', 'menuitem', 'button'].includes(role) || ['BUTTON', 'A', 'LI'].includes(tag) || el.getAttribute('tabindex') === '0') {
                        score += 45;
                    }
                    const style = window.getComputedStyle(el);
                    if (style && style.cursor === 'pointer') score += 25;
                    if (rect.height >= 28 && rect.height <= 78) score += 15;
                    if (!el.closest('[role="dialog"]')) score += 10;

                    candidates.push({ score, area: rect.width * rect.height, cx, cy, txt: txt.slice(0, 60) });
                }
                if (!candidates.length) return null;
                candidates.sort((a, b) => (b.score - a.score) || (a.area - b.area));
                return candidates[0];
            }""", clean_topic)
        except Exception:
            return None

    def _verify_topic_applied():
        """ポップオーバー外（モーダル上部のアカウント名横）にトピックが確定表示されたか確認"""
        try:
            return bool(page.evaluate("""({topic, maxY}) => {
                const dlg = document.querySelector('div[role="dialog"], div[aria-modal="true"]') || document.body;
                const nodes = Array.from(dlg.querySelectorAll('div[role="button"], button, span, a'));
                for (const el of nodes) {
                    const tag = (el.tagName || '').toUpperCase();
                    if (tag === 'INPUT' || tag === 'TEXTAREA' || el.isContentEditable) continue;
                    if (el.querySelector && el.querySelector('input, textarea, [contenteditable="true"]')) continue;
                    const rect = el.getBoundingClientRect();
                    if (rect.width < 10 || rect.height < 10 || rect.height > 55) continue;
                    if (maxY && rect.top >= maxY + 10) continue;
                    const txt = (el.innerText || '').trim();
                    if (txt && txt.length <= 60 && txt.includes(topic) && !txt.includes('最近の投稿')) {
                        return true;
                    }
                }
                return false;
            }""", {"topic": clean_topic, "maxY": tb_top_y}))
        except Exception:
            return False

    # 2. ヘッダーにある「コミュニティまたはトピック」設定欄を探索してクリック
    target_btn = None
    priority_selectors = [
        'span:text-is("コミュニティまたはトピック")',
        'div[role="button"]:has-text("コミュニティまたはトピック")',
        'div[role="button"]:has-text("トピック")',
        'button:has-text("トピック")',
        'span[role="button"]:has-text("トピック")',
        'div[role="button"]:has-text("コミュニティ")',
        'button:has-text("コミュニティ")',
        'span[role="button"]:has-text("コミュニティ")',
        '[aria-label*="トピック"]',
        '[aria-label*="コミュニティ"]',
        '[aria-label*="Topic"]',
        '[aria-label*="Community"]',
        'svg[aria-label*="トピック"]',
        'svg[aria-label*="コミュニティ"]',
        'svg[aria-label*="Topic"]',
        '[aria-label*="タグ"]',
        'div[role="button"]:has-text("Add a topic")',
        'div[role="button"]:has-text("Add topic")',
        'button:has-text("Add topic")',
    ]
    for sel in priority_selectors:
        try:
            for el in search_root.locator(sel).all():
                if not el.is_visible():
                    continue
                box = el.bounding_box()
                if tb_top_y is not None and box and box['y'] > tb_top_y + 15:
                    continue
                target_btn = el
                break
            if target_btn:
                break
        except Exception:
            pass

    if not target_btn:
        try:
            max_y = (tb_top_y + 15) if tb_top_y is not None else 9999
            for el in search_root.locator('div[role="button"], button, span[role="button"]').all():
                try:
                    if el.is_visible():
                        box = el.bounding_box()
                        if box and box['y'] < max_y:
                            txt = el.inner_text().strip()
                            aria = el.get_attribute("aria-label") or ""
                            combined = f"{txt} {aria}"
                            if any(k in combined for k in ["キャンセル", "閉じる", "Close", "Cancel", "下書き"]):
                                continue
                            if any(k in combined for k in ["トピック", "コミュニティ", "Topic", "Community", "タグ", "tag"]):
                                target_btn = el
                                break
                            elif ("+" in txt or "＋" in txt or "#" in txt) and box['width'] < 180 and box['height'] <= 52:
                                target_btn = el
                                break
                except Exception:
                    pass
        except Exception:
            pass

    if target_btn:
        try:
            target_btn.click()
            time.sleep(0.45)
        except Exception as ce:
            if log_func:
                log_func(f"[DEBUG] トピックボタンクリック試行: {ce}")

    # 3. 開いたトピック入力欄を柔軟に検出（<input>だけでなく contenteditable / role="textbox" / activeElement も対象）
    inp_selectors = [
        'input[placeholder*="トピック"]',
        'input[placeholder*="Topic"]',
        'input[placeholder*="コミュニティ"]',
        'input[placeholder*="Community"]',
        'input[placeholder*="タグ"]',
        'input[placeholder*="検索"]',
        'input[placeholder*="Search"]',
        'input[aria-label*="トピック"]',
        'input[aria-label*="Topic"]',
        'input[aria-label*="コミュニティ"]',
        'div[role="combobox"] input',
        'div[role="dialog"] input[type="text"]',
        'div[role="dialog"] input[type="search"]',
        'div[role="dialog"] input',
        'input[type="text"]',
    ]

    def _find_header_topic_editable():
        # (A) <input> 検索
        for inp_sel in inp_selectors:
            try:
                for cand_inp in page.locator(inp_sel).all():
                    if cand_inp.is_visible():
                        itype = (cand_inp.get_attribute("type") or "text").lower()
                        if itype not in ["file", "checkbox", "radio", "hidden", "submit", "button"]:
                            return ("input", cand_inp)
            except Exception:
                pass
        # (B) ヘッダー側の contenteditable / role="textbox" / combobox（本文欄より上のみ対象）
        header_ce_selectors = [
            'div[role="dialog"] [contenteditable="true"]',
            'div[role="dialog"] [role="textbox"]',
            'div[role="dialog"] [role="combobox"]',
            '[contenteditable="true"]',
            '[role="textbox"]',
        ]
        for ce_sel in header_ce_selectors:
            try:
                for cand_ce in search_root.locator(ce_sel).all():
                    if not cand_ce.is_visible():
                        continue
                    box = cand_ce.bounding_box()
                    if not box or box['height'] > 75 or box['width'] < 16:
                        continue
                    # 本文欄（またはそれより下）を絶対に誤認識しない
                    if tb_top_y is not None and box['y'] >= tb_top_y - 4:
                        continue
                    aria = (cand_ce.get_attribute("aria-label") or "") + " " + (cand_ce.get_attribute("placeholder") or "")
                    txt_now = ""
                    try:
                        txt_now = cand_ce.inner_text().strip()
                    except Exception:
                        pass
                    if "最近どう" in aria or "Start a thread" in aria or txt_now == "最近どう？":
                        continue
                    return ("ce", cand_ce)
            except Exception:
                pass
        # (C) 現在フォーカス中の activeElement が本文欄より上の編集可能要素ならそのまま使う
        try:
            active_info = page.evaluate("""(tbTopY) => {
                const el = document.activeElement;
                if (!el) return null;
                const tag = (el.tagName || '').toUpperCase();
                const role = (el.getAttribute('role') || '').toLowerCase();
                const isEdit = (tag === 'INPUT' || tag === 'TEXTAREA' || el.isContentEditable || role === 'textbox' || role === 'combobox');
                if (!isEdit) return null;
                const rect = el.getBoundingClientRect();
                if (rect.width < 10 || rect.height < 8 || rect.height > 85) return null;
                if (tbTopY !== null && tbTopY !== undefined && rect.top >= tbTopY - 4) return null;
                return { tag, isCE: !!el.isContentEditable, top: rect.top };
            }""", tb_top_y)
            if active_info:
                mode = "active_input" if active_info.get("tag") in ["INPUT", "TEXTAREA"] else "active_ce"
                return (mode, None)
        except Exception:
            pass
        return (None, None)

    edit_kind, topic_input = (None, None)
    for _ in range(3):
        edit_kind, topic_input = _find_header_topic_editable()
        if edit_kind:
            break
        time.sleep(0.25)

    # クリックしても入力状態になっていなければ座標クリックでもう一度アクティブ化
    if not edit_kind and target_btn:
        try:
            tbox = target_btn.bounding_box()
            if tbox:
                page.mouse.click(tbox['x'] + min(tbox['width'] * 0.5, 90), tbox['y'] + tbox['height'] * 0.5)
                time.sleep(0.35)
                edit_kind, topic_input = _find_header_topic_editable()
        except Exception:
            pass

    if edit_kind:
        try:
            if topic_input is not None:
                try:
                    topic_input.click()
                    time.sleep(0.12)
                except Exception:
                    pass

            if edit_kind == "input" and topic_input is not None:
                try:
                    topic_input.fill("")
                except Exception:
                    pass
                topic_input.fill(clean_topic)
                try:
                    topic_input.dispatch_event("input")
                    topic_input.dispatch_event("change")
                except Exception:
                    pass
                # 反映されていなければ insert_text で補完
                try:
                    if clean_topic not in (topic_input.input_value() or ""):
                        topic_input.click()
                        page.keyboard.press("Control+A")
                        page.keyboard.press("Backspace")
                        page.keyboard.insert_text(clean_topic)
                except Exception:
                    pass
            else:
                # contenteditable / activeElement へ日本語を文字化けなく直接入力
                try:
                    page.keyboard.press("Control+A")
                    page.keyboard.press("Backspace")
                except Exception:
                    pass
                time.sleep(0.08)
                page.keyboard.insert_text(clean_topic)

            # 候補ポップオーバーに「飛田新地」等が出てくるまで最大1.8秒待機してクリック、出なければEnter確定して下へ進む
            best_opt = None
            opt_deadline = time.time() + 1.8
            while time.time() < opt_deadline:
                best_opt = _find_topic_option_point()
                if best_opt:
                    break
                time.sleep(0.25)
            if best_opt:
                try:
                    page.mouse.click(best_opt["cx"], best_opt["cy"])
                    time.sleep(0.35)
                except Exception:
                    pass
            elif edit_kind == "input" and topic_input is not None:
                # <input>欄の場合はEnterで入力を確定（本文欄へ移る準備）
                try:
                    if topic_input.is_visible():
                        topic_input.press("Enter")
                        time.sleep(0.25)
                except Exception:
                    pass

            topic_set = True
            if log_func:
                log_func(f"[SUCCESS] コミュニティ/トピック「{clean_topic}」を入力しました。続いて下の本文入力欄へ進みます。")
        except Exception as te:
            if log_func:
                log_func(f"[DEBUG] トピック入力例外: {te}")
    else:
        # 入力欄が開かず「最近」候補リストだけ出ている場合は候補クリックを試行
        immediate_opt = _find_topic_option_point()
        if immediate_opt:
            try:
                page.mouse.click(immediate_opt["cx"], immediate_opt["cy"])
                time.sleep(0.45)
                if _verify_topic_applied():
                    topic_set = True
                    if log_func:
                        log_func(f"[SUCCESS] コミュニティ/トピック「{clean_topic}」を候補から適用しました。")
            except Exception:
                pass
        if not topic_set:
            if log_func:
                log_func(f"[WARN] コミュニティ/トピック入力欄が開かなかったため「{clean_topic}」は未設定のまま下の本文入力へ進みます。")

    return topic_set


def _normalize_verify_text(txt):
    """プロフィール検証用にUnicode正規化(NFKC)し、空白・ゼロ幅文字を除去"""
    s = unicodedata.normalize("NFKC", str(txt or ""))
    s = re.sub(r'[\s\u200b-\u200d\ufeff]+', '', s)
    return s


def _extract_verification_snippets(text_content):
    """プロフィール反映確認用に投稿本文から検索スニペット（URL以外の先頭行・短文対応）を抽出"""
    snippets = []
    if not text_content:
        return snippets
    for raw_line in str(text_content).splitlines():
        line = re.sub(r'\s+', ' ', unicodedata.normalize("NFKC", raw_line)).strip()
        if not line:
            continue
        if re.match(r'^https?://\S+$', line, re.IGNORECASE):
            continue
        compact = _normalize_verify_text(line)
        if len(compact) >= 6:
            snippets.append(compact[:18])
            if len(compact) >= 24:
                snippets.append(compact[6:24])
        elif len(compact) >= 3:
            snippets.append(compact)
        if len(snippets) >= 4:
            break
    if not snippets:
        whole = _normalize_verify_text(text_content)
        if len(whole) >= 1:
            snippets.append(whole[:22])
    return snippets


def _detect_profile_handle_on_page(page, fallback_account_name=""):
    """現在表示中のThreads画面から自分の @ユーザー名 を取得"""
    try:
        href = page.evaluate("""() => {
            const links = Array.from(document.querySelectorAll('a[href^="/@"]'));
            for (const a of links) {
                const h = a.getAttribute('href') || '';
                if (/^\\/@[A-Za-z0-9._]+\\/?$/.test(h)) {
                    return h;
                }
            }
            return '';
        }""")
        if href:
            cleaned = str(href).strip().strip("/").lstrip("@").strip()
            if cleaned:
                return cleaned
    except Exception:
        pass
    return str(fallback_account_name or "").strip().lstrip("@").strip()


def _verify_post_appeared_on_profile(page, account_name, text_content, profile_handle="", has_image=False, log_func=print):
    """
    トースト通知・API応答が確認できなかった場合のみ、プロフィールページを開いて
    投稿が実際にThreads上へ反映されたか最終確認する（空振りの誤成功判定を完全防止）。
    """
    snippets = _extract_verification_snippets(text_content)
    handle = (profile_handle or "").strip().lstrip("@").strip() or str(account_name or "").strip().lstrip("@").strip()
    if not handle or (not snippets and not has_image):
        return False, "プロフィール確認用のハンドルまたは投稿内容が不足しているため反映確認不可"

    profile_url = f"https://www.threads.com/@{handle}"
    if log_func:
        log_func(f"[*] [{account_name}] プロフィール画面 ({profile_url}) に移動して実際の投稿反映を確認します...")

    try:
        page.goto(profile_url, wait_until="domcontentloaded", timeout=25000)
        for attempt in range(2):
            # React SPAの描画・投稿一覧取得が完了するまで段階的に待機しながら確認（最大約7秒×2）
            for wait_step in range(14):
                time.sleep(0.5)
                cur_url = (page.url or "").lower()
                if "/login" in cur_url or "accounts/login" in cur_url:
                    return False, "セッション切れ（ログイン画面へリダイレクトされました）"

                try:
                    snap = page.evaluate("""() => {
                        const root = document.querySelector('main') || document.querySelector('div[role="main"]') || document.body;
                        const txt = (root ? root.innerText : '') || '';
                        const postLinks = root ? root.querySelectorAll('a[href*="/post/"]').length : 0;
                        const hasImg = !!(root && root.querySelector('img'));
                        return { txt, postLinks, hasImg };
                    }""")
                except Exception:
                    snap = {"txt": "", "postLinks": 0, "hasImg": False}

                feed_text = snap.get("txt", "") or ""
                norm_feed = _normalize_verify_text(feed_text)[:20000]

                for sn in snippets:
                    if sn and sn in norm_feed:
                        if log_func:
                            log_func(f"[SUCCESS] [{account_name}] 🎉 プロフィール (@{handle}) 上部に投稿本文（「{sn[:12]}...」）の反映を実確認しました！")
                        return True, f"プロフィール(@{handle})に投稿反映を確認"

                if not snippets and has_image and snap.get("hasImg"):
                    top_txt = feed_text[:2200]
                    if re.search(r'(たった今|今すぐ|Just now|\bnow\b|\b\d{1,2}秒\b|\b[01]分\b|\b1m\b)', top_txt, re.IGNORECASE):
                        if log_func:
                            log_func(f"[SUCCESS] [{account_name}] 🎉 プロフィール (@{handle}) 上部に画像投稿の反映を実確認しました！")
                        return True, f"プロフィール(@{handle})に画像投稿反映を確認"

                # 投稿一覧リンクが十分描画されてから2.5秒経過しても見つからない場合のみ次のリロードへ
                if wait_step >= 5 and snap.get("postLinks", 0) >= 2 and len(norm_feed) > 250:
                    if wait_step >= 9:
                        break

            if attempt == 0:
                try:
                    page.reload(wait_until="domcontentloaded", timeout=20000)
                except Exception:
                    pass

        return False, f"@{handle} のプロフィール一覧上部に投稿が表示されていません"
    except Exception as ve:
        return False, f"プロフィール確認例外: {ve}"


LAST_POSTED_META = {}


def _perform_fill_and_submit_post(
    page,
    container,
    textbox,
    account_name,
    text_content,
    target_topic=None,
    resolved_img=None,
    submit_btn_override=None,
    route_name="新規投稿",
    log_func=print
):
    """
    指定されたテキストボックスに入力、トピック・画像を設定し、
    「投稿」ボタンをクリックして送信完了（完了通知 / API成功レスポンス / プロフィール反映）を
    厳密に検証する汎用投稿関数（未投稿なのに完了扱いになる誤検知を完全防止）
    """
    profile_handle = _detect_profile_handle_on_page(page, account_name)
    network_state = {
        "request_seen": False,
        "confirmed": False,
        "error": "",
        "post_code": "",
        "post_pk": "",
        "post_url": "",
    }

    def _on_post_response(response):
        try:
            import urllib.parse
            req = response.request
            if req.method != "POST":
                return
            url = (response.url or "").lower()
            if not any(d in url for d in ["threads.net", "threads.com", "instagram.com"]):
                return
            if not any(ep in url for ep in ["/graphql", "/configure", "/publish", "/api/v1/media/", "/api/v1/text_feed/"]):
                return
            raw_post_data = req.post_data or ""
            try:
                decoded_post_data = urllib.parse.unquote_plus(raw_post_data).lower()
            except Exception:
                decoded_post_data = raw_post_data.lower()
            friendly_hdr = ""
            try:
                friendly_hdr = str(req.headers.get("x-fb-friendly-name") or "").lower()
            except Exception:
                friendly_hdr = ""
            combined_meta = f"{decoded_post_data} {friendly_hdr}"
            is_post_call = (
                "/configure" in url
                or "/publish" in url
                or "/text_feed/" in url
                or any(k in combined_meta for k in [
                    "createthread", "create_thread", "barcelonacreate", "barcelonapublish",
                    "publishpost", "createpost", "text_post_app", "publish_mode", "caption",
                    "usebarcelonacreate", "media_publish"
                ])
            )
            if not is_post_call:
                return
            network_state["request_seen"] = True
            status_code = response.status
            body_text = ""
            try:
                body_text = response.text()[:4000]
            except Exception:
                pass
            if status_code >= 400 or any(e in body_text for e in [
                '"status":"fail"', '"status": "fail"', 'feedback_required',
                'checkpoint_required', '"errors":[', '"errors": ['
            ]):
                network_state["error"] = f"サーバー拒否/APIエラー (HTTP {status_code})"
            elif status_code == 200 and any(ok_k in body_text for ok_k in [
                '"pk"', '"code"', '"media"', '"id"', '"data":', 'text_post_app_thread', '"status":"ok"', '"status": "ok"'
            ]):
                network_state["confirmed"] = True
                if not network_state.get("post_code"):
                    m_code = re.search(r'"code"\s*:\s*"([A-Za-z0-9_-]{5,32})"', body_text)
                    if m_code:
                        network_state["post_code"] = m_code.group(1)
                if not network_state.get("post_pk"):
                    m_pk = re.search(r'"pk"\s*:\s*"?(\d{6,30})"?', body_text)
                    if m_pk:
                        network_state["post_pk"] = m_pk.group(1)
        except Exception:
            pass

    def _focus_body_textbox_safely():
        """トピックポップオーバーが右側を覆っていても安全に左側から下の本文欄（「最近どう？」）をクリックしてフォーカスする"""
        clicked = False
        try:
            box = textbox.bounding_box()
            if box:
                safe_pt = page.evaluate("""({x, y, w, h}) => {
                    const y1 = y + Math.min(18, Math.max(6, h * 0.45));
                    const xs = [x + 28, x + 48, x + 16, x + Math.min(80, w * 0.2), x + w * 0.5];
                    for (const cx of xs) {
                        if (cx < x + 4 || cx > x + w - 4) continue;
                        const el = document.elementFromPoint(cx, y1);
                        if (el && (el.isContentEditable || el.closest('[contenteditable="true"], [role="textbox"]'))) {
                            const txt = (el.innerText || '').trim();
                            if (!txt || txt.includes('最近どう') || el.getAttribute('role') === 'textbox' || el.isContentEditable) {
                                return { cx, cy: y1, covered: false };
                            }
                        }
                    }
                    return { cx: x + Math.min(28, w * 0.2), cy: y1, covered: true };
                }""", {"x": box['x'], "y": box['y'], "w": box['width'], "h": box['height']})
                if safe_pt:
                    page.mouse.click(safe_pt["cx"], safe_pt["cy"])
                    if safe_pt.get("covered"):
                        time.sleep(0.22)
                        page.mouse.click(safe_pt["cx"], safe_pt["cy"])
                    clicked = True
        except Exception:
            pass
        if not clicked:
            textbox.click()

    def _fill_body_into_textbox(use_insert_text=False):
        _focus_body_textbox_safely()
        try:
            cur_txt = (textbox.inner_text() or "").strip()
            if cur_txt and cur_txt != "最近どう？":
                textbox.press("Control+A")
                textbox.press("Backspace")
        except Exception:
            pass
        time.sleep(0.22)
        lines = str(text_content or "").split("\n")
        for l_idx, line in enumerate(lines):
            if line:
                if use_insert_text:
                    page.keyboard.insert_text(line)
                else:
                    textbox.press_sequentially(line, delay=random.randint(15, 30))
            if l_idx < len(lines) - 1:
                if use_insert_text:
                    page.keyboard.press("Shift+Enter")
                else:
                    textbox.press("Shift+Enter")
                time.sleep(0.08)

    if (not text_content or not str(text_content).strip()) and not resolved_img:
        return False, "投稿本文（ポスト文章）が空です。Excelの「ポスト文章」列をご確認ください。"

    try:
        # 1. トピックを先に設定（トピック入力後に下の本文欄へそのまま移動して入力）
        if target_topic:
            try:
                set_topic_in_threads_composer(page, container, target_topic, body_textbox=textbox, log_func=log_func)
                time.sleep(0.35)
            except Exception as te:
                if log_func:
                    log_func(f"[DEBUG] トピック設定例外: {te}")

        # トピック適用後のDOM再描画に備えて本文入力欄（「最近どう？」）参照を安全に最新化
        try:
            if container and container.is_visible():
                all_tbs = container.locator('div[role="textbox"][contenteditable="true"], div[role="textbox"], [data-lexical-editor="true"]').all()
                matched_body_tb = None
                for cand_tb in all_tbs:
                    try:
                        if not cand_tb.is_visible():
                            continue
                        aria_tb = ((cand_tb.get_attribute("aria-label") or "") + " " + (cand_tb.get_attribute("placeholder") or "")).strip()
                        txt_tb = (cand_tb.inner_text() or "").strip()
                        if any(k in aria_tb or k in txt_tb for k in ["最近どう", "Start a thread", "空のテキスト"]):
                            matched_body_tb = cand_tb
                            break
                        if target_topic and target_topic in txt_tb and len(all_tbs) > 1:
                            continue
                        if matched_body_tb is None:
                            matched_body_tb = cand_tb
                    except Exception:
                        pass
                if matched_body_tb is not None and matched_body_tb.is_visible():
                    textbox = matched_body_tb
        except Exception:
            pass

        # 2. 本文をテキストボックスへ入力
        if text_content and str(text_content).strip():
            _fill_body_into_textbox(use_insert_text=False)
            time.sleep(0.7)

            # 3. 本文が確実に入力されているか最終確認（欠落していれば直接テキスト挿入で再入力）
            try:
                cur_tb_txt = (textbox.inner_text() or "").strip()
            except Exception:
                cur_tb_txt = ""
            expected_snippets = _extract_verification_snippets(text_content)
            norm_tb = re.sub(r'\s+', '', cur_tb_txt)
            if not norm_tb or norm_tb == "最近どう？" or (expected_snippets and not any(sn[:10] in norm_tb for sn in expected_snippets)):
                if log_func:
                    log_func(f"[WARN] [{account_name}] 本文入力欄のテキストが未反映だったため直接入力モードで再入力します...")
                _fill_body_into_textbox(use_insert_text=True)
                time.sleep(0.6)

        # 4. 画像添付
        if resolved_img:
            safe_img = ensure_valid_image(resolved_img, log_func)
            if log_func:
                log_func(f"[{account_name}] 画像を添付します: {os.path.basename(safe_img)}")
            attached = False
            media_selectors = [
                'svg[aria-label*="メディア"]',
                'svg[aria-label*="画像"]',
                'svg[aria-label*="写真"]',
                'svg[aria-label*="添付"]',
                'svg[aria-label="画像を追加"]',
                'svg[aria-label="メディアを添付"]',
                'svg[aria-label="写真を添付"]'
            ]
            search_root = container if (container and container.is_visible()) else page
            for m_sel in media_selectors:
                try:
                    m_el = search_root.locator(m_sel).first
                    if m_el.is_visible():
                        btn_parent = search_root.locator(f'div[role="button"]:has({m_sel}), button:has({m_sel})').first
                        click_el = btn_parent if btn_parent.is_visible() else m_el
                        with page.expect_file_chooser(timeout=2500) as fc_info:
                            click_el.click()
                        file_chooser = fc_info.value
                        file_chooser.set_files(safe_img)
                        attached = True
                        if log_func:
                            log_func(f"[{account_name}] メディア添付アイコン経由で画像を設定しました。")
                        break
                except Exception:
                    pass

            if not attached:
                for f_sel in [
                    'input[type="file"][accept*="image"]',
                    'input[type="file"][multiple]',
                    'input[type="file"]'
                ]:
                    try:
                        locs = search_root.locator(f_sel).all()
                        if locs:
                            locs[-1].set_input_files(safe_img)
                            attached = True
                            if log_func:
                                log_func(f"[{account_name}] ファイル入力要素({f_sel})に画像を設定しました。")
                            break
                    except Exception:
                        pass

            if attached:
                for _ in range(12):
                    time.sleep(0.8)
                    preview_found = False
                    for p_sel in [
                        'img[src^="blob:"]',
                        'img[alt*="メディア"]',
                        'img[alt*="画像"]',
                        'svg[aria-label*="削除"]',
                        'svg[aria-label*="メディアを破棄"]'
                    ]:
                        try:
                            if search_root.locator(p_sel).first.is_visible():
                                preview_found = True
                                break
                        except Exception:
                            pass
                    if preview_found:
                        if log_func:
                            log_func(f"[{account_name}] 画像プレビュー確認完了（アップロード成功）")
                        break

        time.sleep(0.8)

        # 5. 余計なポップアップメニュー（返信範囲設定等）をクローズ
        for pop_sel in ['text="返信と引用ができる人"', 'text="返信できる人"', 'div[role="menu"]']:
            try:
                if page.locator(pop_sel).first.is_visible():
                    page.keyboard.press("Escape")
                    time.sleep(0.4)
                    break
            except Exception:
                pass

        # 6. 「投稿」送信ボタンの特定
        submit_btn = submit_btn_override
        if not submit_btn or not submit_btn.is_visible():
            search_root = container if (container and container.is_visible()) else page
            for _ in range(15):
                candidates = []
                for btn in search_root.locator('div[role="button"], button').all():
                    try:
                        if not btn.is_visible():
                            continue
                        txt = btn.inner_text().strip()
                        clean_txt = txt.replace(" ", "").replace("\n", "")
                        if clean_txt in ["投稿", "Post", "投稿する"] and "オプション" not in txt and "新しい" not in txt and "作成" not in txt and "下書き" not in txt:
                            candidates.append(btn)
                    except Exception:
                        pass
                if candidates:
                    cand_btn = candidates[-1]
                    try:
                        is_disabled = bool(cand_btn.evaluate("""(el) => {
                            if (el.getAttribute('aria-disabled') === 'true' || el.hasAttribute('disabled') || el.getAttribute('tabindex') === '-1') return true;
                            if (el.closest('[aria-disabled="true"]')) return true;
                            const st = window.getComputedStyle(el);
                            if (st && (parseFloat(st.opacity) < 0.7 || st.pointerEvents === 'none' || st.cursor === 'not-allowed')) return true;
                            return false;
                        }"""))
                    except Exception:
                        is_disabled = (cand_btn.get_attribute("aria-disabled") == "true") or (cand_btn.get_attribute("disabled") is not None)
                    if not is_disabled:
                        submit_btn = cand_btn
                        break
                time.sleep(1)

        if not submit_btn:
            return False, "「投稿」ボタンがアクティブになりませんでした（本文未入力・文字数超過・画像処理中の可能性）"

        # 送信前にネットワークレスポンス監視＋一瞬の「投稿完了」トーストも逃さないDOM MutationObserverを設置
        page.on("response", _on_post_response)
        try:
            try:
                page.evaluate("""() => {
                    if (window.__threadsPostMonitor && window.__threadsPostMonitor.observer) {
                        try { window.__threadsPostMonitor.observer.disconnect(); } catch (e) {}
                    }
                    const mon = { toast: '', error: '', posting: false, observer: null };
                    const isReject = (t) => !t || /(できません|失敗|エラー|破棄|未投稿|問題が発生|制限)/.test(t);
                    const isSuccessToast = (t) => {
                        if (!t || t.length > 60 || isReject(t)) return false;
                        return (
                            t === '投稿完了' ||
                            t === '投稿しました' ||
                            t === 'スレッドを投稿しました' ||
                            t === 'スレッドが投稿されました' ||
                            t === '投稿が完了しました' ||
                            t === 'Posted' ||
                            t === 'Thread posted' ||
                            t.includes('投稿完了') ||
                            t.includes('投稿しました') ||
                            t.includes('スレッドを表示') ||
                            t.includes('View post')
                        );
                    };
                    const isPostingToast = (t) => {
                        if (!t || t.length > 40) return false;
                        return (t === '投稿中' || t === '投稿中...' || t === '投稿中…' || t === 'Posting' || t === 'Posting...');
                    };
                    const isErrorToast = (t) => {
                        if (!t || t.length > 100) return false;
                        return /(投稿できませんでした|アップロードできませんでした|エラーが発生しました|問題が発生しました|後でもう一度お試しください)/.test(t);
                    };
                    const inspectNode = (node) => {
                        if (!node || node.nodeType !== 1) return;
                        const candidates = [node];
                        if (node.querySelectorAll) {
                            node.querySelectorAll('div, span, p, a').forEach((c) => candidates.push(c));
                        }
                        for (const el of candidates) {
                            if (el.closest && el.closest('[contenteditable="true"], [role="textbox"]')) continue;
                            const txt = (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
                            if (!txt || txt === '投稿' || txt === '投稿する') continue;
                            if (isErrorToast(txt)) {
                                mon.error = txt;
                                return;
                            }
                            if (isPostingToast(txt)) {
                                mon.posting = true;
                            }
                            if (isSuccessToast(txt)) {
                                try {
                                    const rect = el.getBoundingClientRect();
                                    const role = (el.getAttribute && (el.getAttribute('role') || '')) || '';
                                    const isExactDone = (
                                        txt === '投稿完了' || txt === '投稿しました' ||
                                        txt === 'スレッドを投稿しました' || txt === 'スレッドが投稿されました' ||
                                        txt === '投稿が完了しました' || txt === 'Posted'
                                    );
                                    const inLowerOrAlert = (
                                        role === 'alert' || role === 'status' ||
                                        (el.closest && el.closest('[role="alert"], [role="status"]')) ||
                                        (isExactDone && !(el.closest && el.closest('article'))) ||
                                        (rect.width >= 20 && rect.height >= 10 && rect.height <= 120 && rect.top >= window.innerHeight * 0.45)
                                    );
                                    if (inLowerOrAlert) {
                                        mon.toast = txt;
                                        return;
                                    }
                                } catch (e) {
                                    mon.toast = txt;
                                    return;
                                }
                            }
                        }
                    };
                    const obs = new MutationObserver((mutations) => {
                        for (const m of mutations) {
                            if (m.type === 'childList') {
                                m.addedNodes.forEach((n) => inspectNode(n));
                            } else if (m.type === 'characterData' && m.target && m.target.parentElement) {
                                inspectNode(m.target.parentElement);
                            }
                            if (mon.toast || mon.error) break;
                        }
                    });
                    if (document.body) {
                        obs.observe(document.body, { childList: true, subtree: true, characterData: true, attributes: true, attributeFilter: ['style', 'class', 'aria-hidden'] });
                    }
                    mon.observer = obs;
                    window.__threadsPostMonitor = mon;
                }""")
            except Exception:
                pass

            if log_func:
                log_func(f"[{account_name}] 【{route_name}】「投稿」ボタンをクリックしました。画面下部の「投稿完了」通知を待機中...")
            try:
                submit_btn.scroll_into_view_if_needed()
                submit_btn.click()
            except Exception:
                try:
                    submit_btn.click(force=True)
                except Exception:
                    try:
                        submit_btn.evaluate("el => el.click()")
                    except Exception:
                        pass

            strict_toast_selectors = [
                'div[role="alert"]:has-text("投稿完了")',
                'div[role="alert"]:has-text("投稿しました")',
                'div[role="alert"]:has-text("スレッドを投稿しました")',
                'div[role="alert"]:has-text("スレッドが投稿されました")',
                'div[role="alert"]:has-text("Posted")',
                'div[role="status"]:has-text("投稿完了")',
                'div[role="status"]:has-text("投稿しました")',
                'div[role="status"]:has-text("Posted")',
                'span:text-is("投稿完了")',
                'div:text-is("投稿完了")',
                'span:text-is("投稿しました")',
                'span:text-is("スレッドを投稿しました")',
                'span:text-is("投稿が完了しました")',
                'span:text-is("Posted")',
                'a:has-text("スレッドを表示")',
                'a:has-text("View post")',
            ]
            err_selectors = [
                'div[role="alert"]:has-text("エラー")',
                'div[role="alert"]:has-text("できませんでした")',
                'div[role="alert"]:has-text("失敗")',
                'div[role="alert"]:has-text("制限")',
                'span:text-is("投稿できませんでした")',
                'span:text-is("アップロードできませんでした")',
                'span:text-is("エラーが発生しました")',
                'span:text-is("問題が発生しました")',
                'span:text-is("後でもう一度お試しください")',
                'span:text-is("しばらくしてからもう一度お試しください")',
                'text="コミュニティガイドライン"',
                'text="スレッドを破棄しますか？"',
                'text="投稿を破棄しますか？"',
                'text="Discard thread?"',
            ]

            def _check_toast_or_error():
                try:
                    mon_res = page.evaluate("""() => {
                        const m = window.__threadsPostMonitor;
                        if (!m) return { toast: '', error: '', posting: false };
                        return { toast: m.toast || '', error: m.error || '', posting: !!m.posting };
                    }""")
                    if mon_res and mon_res.get("error"):
                        return "error", mon_res["error"]
                    if mon_res and mon_res.get("toast"):
                        return "toast", mon_res["toast"]
                except Exception:
                    pass
                for s_sel in strict_toast_selectors:
                    try:
                        t_el = page.locator(s_sel).first
                        if t_el.is_visible():
                            return "toast", (t_el.inner_text().strip()[:60] or s_sel)
                    except Exception:
                        pass
                try:
                    js_toast = page.evaluate("""() => {
                        const nodes = Array.from(document.querySelectorAll('div, span, p, a'));
                        for (const el of nodes) {
                            if (el.closest && el.closest('[contenteditable="true"], [role="textbox"]')) continue;
                            const rect = el.getBoundingClientRect();
                            if (rect.width < 20 || rect.height < 10 || rect.height > 110) continue;
                            if (rect.top < window.innerHeight * 0.45) continue;
                            const txt = (el.innerText || '').replace(/\\s+/g, ' ').trim();
                            if (!txt || txt.length > 60 || txt === '投稿' || txt === '投稿する') continue;
                            if (/(できません|失敗|エラー|破棄|未投稿)/.test(txt)) continue;
                            if (
                                txt === '投稿完了' || txt === '投稿しました' ||
                                txt === 'スレッドを投稿しました' || txt === 'スレッドが投稿されました' ||
                                txt === '投稿が完了しました' || txt === 'Posted' ||
                                txt.includes('投稿完了') || txt.includes('投稿しました') ||
                                txt.includes('スレッドを表示') || txt.includes('View post')
                            ) {
                                return txt;
                            }
                        }
                        return '';
                    }""")
                    if js_toast:
                        return "toast", js_toast
                except Exception:
                    pass
                if network_state["error"]:
                    return "error", network_state["error"]
                for e_sel in err_selectors:
                    try:
                        e_el = page.locator(e_sel).first
                        if e_el.is_visible():
                            return "error", (e_el.inner_text().strip()[:80] or e_sel)
                    except Exception:
                        pass
                return None, ""

            posted_success = False
            post_error_detected = ""
            closed_at_idx = None
            closed_wait_logged = False
            api_confirmed_at_idx = None

            # 7. 送信完了チェック（0.25秒刻み・最大25秒）
            #    フォームが閉じた直後にプロフィールへ遷移せず、そのまま画面で「投稿完了」通知を十分待機する
            for check_idx in range(100):
                time.sleep(0.25)

                sig_type, sig_val = _check_toast_or_error()
                if sig_type == "error":
                    post_error_detected = sig_val
                    break
                if sig_type == "toast" and not network_state["error"]:
                    posted_success = True
                    if log_func:
                        log_func(f"[SUCCESS] [{account_name}] 🎉 完了通知（'{sig_val}'）を確認し、投稿完了しました！")
                    break

                # API成功レスポンスが先に来た場合も、「投稿完了」トーストの表示を最大2秒待ってから確定
                if network_state["confirmed"] and not network_state["error"]:
                    if api_confirmed_at_idx is None:
                        api_confirmed_at_idx = check_idx
                    elif check_idx - api_confirmed_at_idx >= 8:
                        posted_success = True
                        if log_func:
                            log_func(f"[SUCCESS] [{account_name}] 🎉 Threadsサーバーからの投稿作成成功レスポンスを確認しました！")
                        break

                # フォームが閉じた／空になったか検知（ただし即プロフィールへは移動せず待機を継続）
                form_cleared_or_closed = False
                if container and container.is_visible():
                    try:
                        if not textbox.is_visible() or (network_state["request_seen"] and not textbox.inner_text().strip()):
                            form_cleared_or_closed = True
                    except Exception:
                        form_cleared_or_closed = True
                else:
                    form_cleared_or_closed = True

                if form_cleared_or_closed:
                    if closed_at_idx is None:
                        closed_at_idx = check_idx
                    if not closed_wait_logged and (check_idx - closed_at_idx) >= 4:
                        closed_wait_logged = True
                        if log_func:
                            log_func(f"[INFO] [{account_name}] 入力フォーム終了を検知。「投稿完了」表示が出るまでこの画面のまま待機します...")

                    # 投稿中表示が出ている間は最大25秒まで待機を延長、そうでなくてもフォーム終了後14秒（56回）は必ず待つ
                    posting_active = False
                    try:
                        posting_active = bool(page.evaluate("() => !!(window.__threadsPostMonitor && window.__threadsPostMonitor.posting)"))
                    except Exception:
                        posting_active = False

                    waited_after_close = check_idx - closed_at_idx
                    min_wait_ticks = 76 if posting_active else 56  # 19秒 or 14秒
                    if waited_after_close >= min_wait_ticks:
                        break

                if check_idx == 18 and closed_at_idx is None and not network_state["request_seen"]:
                    try:
                        if submit_btn and submit_btn.is_visible():
                            is_dis = (submit_btn.get_attribute("aria-disabled") == "true") or (submit_btn.get_attribute("disabled") is not None)
                            if not is_dis:
                                submit_btn.click(force=True)
                    except Exception:
                        pass

            # 十分な待機時間内にトーストもAPI成功レスポンスも得られなかった場合のみ、最終確認としてプロフィールへ移動して検証
            if not post_error_detected and not posted_success:
                if log_func:
                    log_func(f"[INFO] [{account_name}] 「投稿完了」通知・API応答が待機時間内に未確認のため、最終確認としてプロフィールで実際の投稿反映を検証します...")
                verified_ok, verify_detail = _verify_post_appeared_on_profile(
                    page=page,
                    account_name=account_name,
                    text_content=text_content,
                    profile_handle=profile_handle,
                    has_image=bool(resolved_img),
                    log_func=log_func
                )
                if verified_ok:
                    posted_success = True
                else:
                    post_error_detected = f"未投稿と判定: {verify_detail}"

            if post_error_detected:
                return False, f"Threads送信確認エラー: {post_error_detected}"

            if posted_success:
                # 削除予約用に投稿URL/コードを収集（トースト内の「スレッドを表示」リンク等）
                try:
                    if not network_state.get("post_url"):
                        captured_dom_url = page.evaluate("""(handle) => {
                            const hLower = (handle || '').toLowerCase();
                            const toastLinks = Array.from(document.querySelectorAll('[role="status"] a[href*="/post/"], [role="alert"] a[href*="/post/"], div[aria-live] a[href*="/post/"]'));
                            for (const a of toastLinks) {
                                const href = (a.getAttribute('href') || '').trim();
                                if (href) return href.startsWith('http') ? href : ('https://www.threads.com' + href);
                            }
                            if (hLower) {
                                const allLinks = Array.from(document.querySelectorAll('a[href*="/post/"]'));
                                for (const a of allLinks) {
                                    const href = (a.getAttribute('href') || '').trim();
                                    if (href.toLowerCase().includes('/@' + hLower + '/post/')) {
                                        return href.startsWith('http') ? href : ('https://www.threads.com' + href);
                                    }
                                }
                            }
                            return '';
                        }""", profile_handle or "") or ""
                        if captured_dom_url:
                            network_state["post_url"] = captured_dom_url
                except Exception:
                    pass
                p_code = network_state.get("post_code", "")
                p_url = network_state.get("post_url", "")
                if not p_url and p_code and profile_handle:
                    p_url = f"https://www.threads.com/@{profile_handle}/post/{p_code}"
                acc_meta_key = sanitize_account_folder_name(account_name)
                if acc_meta_key:
                    LAST_POSTED_META[acc_meta_key] = {
                        "post_url": p_url,
                        "post_code": p_code,
                        "post_pk": network_state.get("post_pk", ""),
                        "profile_handle": profile_handle or acc_meta_key,
                        "text_content": text_content or "",
                        "timestamp": time.time(),
                    }
                return True, ""
            return False, "投稿ボタン押下後、完了通知・API成功レスポンスのいずれも確認できませんでした"
        finally:
            try:
                page.evaluate("""() => {
                    if (window.__threadsPostMonitor && window.__threadsPostMonitor.observer) {
                        try { window.__threadsPostMonitor.observer.disconnect(); } catch (e) {}
                    }
                    delete window.__threadsPostMonitor;
                }""")
            except Exception:
                pass
            try:
                page.remove_listener("response", _on_post_response)
            except Exception:
                pass

    except Exception as e:
        return False, str(e)


_PENDING_DELETES_LOCK = threading.Lock()


def parse_delete_delay_spec(raw_spec):
    """
    ポスト横の『削除時間』指定文字列を解析し、(min_sec, max_sec, 表示文字列) を返す。
    対応例:
      - 空欄 / 0 / 削除しない -> (None, None, "")
      - 30～60 / 30-60 / 30分～60分 -> (1800, 3600, "30〜60分")
      - 1～3時間 / 1時間～3時間 -> (3600, 10800, "1〜3時間")
      - 10～30秒 -> (10, 30, "10〜30秒")
      - 45 / 45分 / 2時間 -> 単一値（単位省略時は「分」）
    """
    if raw_spec is None:
        return None, None, ""
    s = unicodedata.normalize("NFKC", str(raw_spec)).strip()
    if not s or s.startswith(("(", "（", "※")):
        return None, None, ""
    low_compact = s.lower().replace(" ", "").replace("　", "")
    if low_compact in ["nan", "none", "null", "0", "なし", "無し", "削除しない", "残す", "off", "no", "false", "-", "ー"]:
        return None, None, ""

    def _detect_unit(tok_str, default_mult=60):
        t_low = tok_str.lower()
        if any(u in tok_str for u in ["時間"]) or re.search(r'\d\s*(?:hr|hrs|hour|hours|h)\b', t_low):
            return 3600, "時間"
        if any(u in tok_str for u in ["秒"]) or re.search(r'\d\s*(?:sec|secs|second|seconds|s)\b', t_low):
            return 1, "秒"
        if any(u in tok_str for u in ["分"]) or re.search(r'\d\s*(?:min|mins|minute|minutes|m)\b', t_low):
            return 60, "分"
        return default_mult, ("時間" if default_mult == 3600 else ("秒" if default_mult == 1 else "分"))

    # 範囲区切り記号を統一
    normalized = re.sub(r'\s*(?:[〜～~ー−―‐–—\-]|から|\bto\b)\s*', '-', s, flags=re.IGNORECASE)
    if "-" in normalized:
        p1, p2 = normalized.split("-", 1)
        m1_all = re.findall(r'\d+(?:\.\d+)?', p1)
        m2_all = re.findall(r'\d+(?:\.\d+)?', p2)
        if m1_all and m2_all:
            mult2, unit2 = _detect_unit(p2, default_mult=60)
            mult1, unit1 = _detect_unit(p1, default_mult=mult2)
            v1 = float(m1_all[0]) * mult1
            v2 = float(m2_all[0]) * mult2
            min_s = max(1, int(round(min(v1, v2))))
            max_s = max(min_s, int(round(max(v1, v2))))
            n1_disp = m1_all[0].rstrip('0').rstrip('.') if '.' in m1_all[0] else m1_all[0]
            n2_disp = m2_all[0].rstrip('0').rstrip('.') if '.' in m2_all[0] else m2_all[0]
            if unit1 == unit2:
                disp = f"{n1_disp}〜{n2_disp}{unit2}"
            else:
                disp = f"{n1_disp}{unit1}〜{n2_disp}{unit2}"
            return min_s, max_s, disp

    m_single = re.findall(r'\d+(?:\.\d+)?', s)
    if m_single:
        mult, unit = _detect_unit(s, default_mult=60)
        val_f = float(m_single[0])
        if val_f <= 0:
            return None, None, ""
        sec_val = max(1, int(round(val_f * mult)))
        n_disp = m_single[0].rstrip('0').rstrip('.') if '.' in m_single[0] else m_single[0]
        return sec_val, sec_val, f"{n_disp}{unit}"

    return None, None, ""


def _pending_deletes_path(profile_dir):
    return os.path.join(profile_dir, "pending_deletes.json")


def load_pending_deletes(profile_dir):
    if not profile_dir:
        return []
    path = _pending_deletes_path(profile_dir)
    with _PENDING_DELETES_LOCK:
        if not os.path.exists(path):
            return []
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            return data if isinstance(data, list) else []
        except Exception:
            return []


def save_pending_deletes(profile_dir, jobs):
    if not profile_dir:
        return False
    os.makedirs(profile_dir, exist_ok=True)
    path = _pending_deletes_path(profile_dir)
    with _PENDING_DELETES_LOCK:
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(jobs or [], f, ensure_ascii=False, indent=2)
            return True
        except Exception:
            return False


def enqueue_pending_delete_job(
    profile_dir,
    account_name,
    posts_file,
    row_idx,
    sheet_name,
    post_id,
    delete_spec,
    post_url="",
    post_code="",
    profile_handle="",
    text_content="",
    source_type="",
):
    min_s, max_s, disp = parse_delete_delay_spec(delete_spec)
    if min_s is None or max_s is None:
        return None
    delay_sec = random.randint(min_s, max_s)
    now_ts = time.time()
    inferred_type = str(source_type or "").strip().lower()
    if inferred_type not in ("fixed", "ai"):
        inferred_type = "ai" if _is_ai_post_sheet_name(sheet_name) else "fixed"
    job = {
        "job_id": f"{int(now_ts * 1000)}_{row_idx}_{random.randint(100, 999)}",
        "account_name": str(account_name or "").strip(),
        "profile_dir": profile_dir,
        "posts_file": posts_file or "",
        "row_idx": int(row_idx) if row_idx else 0,
        "sheet_name": str(sheet_name or ""),
        "source_type": inferred_type,
        "post_id": str(post_id or ""),
        "text_content": str(text_content or ""),
        "post_url": str(post_url or ""),
        "post_code": str(post_code or ""),
        "profile_handle": str(profile_handle or account_name or "").strip().lstrip("@"),
        "delete_spec": disp or str(delete_spec),
        "delay_sec": delay_sec,
        "posted_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "delete_at_ts": now_ts + delay_sec,
        "attempts": 0,
    }
    jobs = load_pending_deletes(profile_dir)
    jobs.append(job)
    save_pending_deletes(profile_dir, jobs)
    return job


AUTO_DELETE_SHEET_NAME = "自動削除設定"
AUTO_DELETE_HEADERS = [
    "自動削除アクション",
    "対象説明",
    "自動削除(1=ON/0=OFF)",
    "削除までの最小時間",
    "削除までの最大時間",
    "1回の最大削除件数(0=全件)",
    "時間単位(分/秒/時間)",
]
DEFAULT_AUTO_DELETE_RULES = {
    "fixed": {
        "action": "固定ポスト自動削除",
        "description": "固定ポスト（基本・各テーマシート）投稿後の自動削除（※各行「削除時間」空欄時に適用）",
        "enabled": False,
        "min_time": 30,
        "max_time": 60,
        "max_count_per_run": 0,
        "unit": "分",
    },
    "ai": {
        "action": "AIポスト自動削除",
        "description": "AIポスト投稿後の自動削除（1=ONでAI生成投稿を自動削除）",
        "enabled": False,
        "min_time": 30,
        "max_time": 60,
        "max_count_per_run": 0,
        "unit": "分",
    },
}


def _normalize_auto_delete_unit(raw_unit):
    u = unicodedata.normalize("NFKC", str(raw_unit or "")).strip().lower()
    if not u:
        return "分"
    if "秒" in u or u in ("s", "sec", "secs", "second", "seconds"):
        return "秒"
    if "時間" in u or u in ("h", "hr", "hrs", "hour", "hours"):
        return "時間"
    return "分"


def _parse_auto_delete_num(val, default_val=0, allow_float=False):
    if val is None:
        return default_val
    s = unicodedata.normalize("NFKC", str(val)).strip()
    if not s:
        return default_val
    m = re.search(r'\d+(?:\.\d+)?', s)
    if not m:
        return default_val
    try:
        f = float(m.group(0))
        if f < 0:
            return default_val
        if allow_float and not f.is_integer():
            return round(f, 2)
        return int(round(f))
    except Exception:
        return default_val


def _parse_auto_delete_bool(val):
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val >= 1
    s = unicodedata.normalize("NFKC", str(val or "")).strip().lower()
    if not s:
        return False
    compact = re.sub(r'[\s　]+', '', s)
    if compact in ("0", "off", "オフ", "false", "no", "無効", "停止", "しない", "なし", "無し", "残す", "×", "✕", "-", "ー"):
        return False
    if re.match(r'^0(?:\.0+)?(?:\D|$)', compact):
        return False
    if compact in ("1", "on", "オン", "true", "yes", "有効", "はい", "実行", "enable", "enabled", "○", "◯", "◎", "✓", "✔", "あり", "有り", "する"):
        return True
    if re.match(r'^1(?:\.0+)?(?:\D|$)', compact) or compact.startswith(("on(", "on=", "on:", "オン(", "有効(")):
        return True
    try:
        return float(compact) >= 1
    except Exception:
        return False


def _is_explicit_no_delete_val(raw_spec):
    if raw_spec is None:
        return False
    s = unicodedata.normalize("NFKC", str(raw_spec)).strip().lower().replace(" ", "").replace("　", "")
    return s in ("0", "なし", "無し", "削除しない", "残す", "off", "no", "false", "-", "ー")


def _normalize_auto_delete_rule(raw_rule, kind="fixed"):
    base = dict(DEFAULT_AUTO_DELETE_RULES.get(kind, DEFAULT_AUTO_DELETE_RULES["fixed"]))
    if isinstance(raw_rule, dict):
        if "enabled" in raw_rule:
            base["enabled"] = _parse_auto_delete_bool(raw_rule.get("enabled"))
        min_v = _parse_auto_delete_num(raw_rule.get("min_time"), base["min_time"], allow_float=True)
        max_v = _parse_auto_delete_num(raw_rule.get("max_time"), base["max_time"], allow_float=True)
        if min_v <= 0 and max_v <= 0:
            min_v, max_v = base["min_time"], base["max_time"]
        elif min_v > max_v:
            min_v, max_v = min(min_v, max_v) if max_v > 0 else min_v, max(min_v, max_v)
        base["min_time"] = min_v
        base["max_time"] = max_v
        base["max_count_per_run"] = max(0, int(_parse_auto_delete_num(raw_rule.get("max_count_per_run"), base["max_count_per_run"], allow_float=False)))
        base["unit"] = _normalize_auto_delete_unit(raw_rule.get("unit") or base["unit"])
        if raw_rule.get("description"):
            base["description"] = str(raw_rule.get("description")).strip()
    return base


def build_auto_delete_spec(rule):
    if not isinstance(rule, dict) or not _parse_auto_delete_bool(rule.get("enabled")):
        return ""
    min_v = _parse_auto_delete_num(rule.get("min_time"), 30, allow_float=True)
    max_v = _parse_auto_delete_num(rule.get("max_time"), min_v, allow_float=True)
    if min_v <= 0 and max_v <= 0:
        return ""
    if min_v <= 0:
        min_v = max_v
    if max_v < min_v:
        max_v = min_v
    unit = _normalize_auto_delete_unit(rule.get("unit") or "分")
    def _fmt_n(n):
        if isinstance(n, float) and n.is_integer():
            return str(int(n))
        return str(n)
    if min_v == max_v:
        return f"{_fmt_n(min_v)}{unit}"
    return f"{_fmt_n(min_v)}〜{_fmt_n(max_v)}{unit}"


def format_auto_delete_summary(settings_dict):
    if not isinstance(settings_dict, dict):
        settings_dict = DEFAULT_AUTO_DELETE_RULES
    parts = []
    for k, lbl in (("fixed", "固定"), ("ai", "AI")):
        r = _normalize_auto_delete_rule(settings_dict.get(k), k)
        if r["enabled"]:
            spec = build_auto_delete_spec(r)
            cap = f"・1回上限{r['max_count_per_run']}件" if int(r["max_count_per_run"] or 0) > 0 else "・全件"
            parts.append(f"{lbl}: ON({spec}{cap})")
        else:
            parts.append(f"{lbl}: OFF")
    return " | ".join(parts)


def _detect_auto_delete_table_layout(ws):
    """『自動削除設定』シートのヘッダー行・列マップ・固定/AI行位置を動的に検出（1始まり）"""
    rows = list(ws.iter_rows(max_row=30, values_only=True))
    hdr_row = None
    col_map = {"action": 1, "desc": 2, "enabled": 3, "min": 4, "max": 5, "max_cnt": 6, "unit": 7}
    for r_i, r_vals in enumerate(rows, start=1):
        if not r_vals:
            continue
        strs = [unicodedata.normalize("NFKC", str(c or "")).strip() for c in r_vals]
        has_action_hdr = any("自動削除アクション" in s or s in ("アクション", "種別", "対象ポスト") for s in strs)
        has_combo_hdr = any("自動削除" in s for s in strs) and any(("最小" in s or "最大" in s or "単位" in s) for s in strs)
        if has_action_hdr or has_combo_hdr:
            hdr_row = r_i
            for c_i, s in enumerate(strs, start=1):
                sl = s.lower()
                if "自動削除アクション" in s or s in ("アクション", "種別", "対象ポスト"):
                    col_map["action"] = c_i
                elif "説明" in s:
                    col_map["desc"] = c_i
                elif "自動削除" in s or "on" in sl or "有効" in s or "可否" in s or "状態" in s:
                    col_map["enabled"] = c_i
                elif "最小" in s:
                    col_map["min"] = c_i
                elif "最大時間" in s or ("最大" in s and "件" not in s and "削除数" not in s):
                    col_map["max"] = c_i
                elif "件数" in s or "最大削除" in s:
                    col_map["max_cnt"] = c_i
                elif "単位" in s:
                    col_map["unit"] = c_i
            break

    start_r = (hdr_row + 1) if hdr_row is not None else 2
    row_map = {}
    act_col = col_map.get("action", 1)
    for r_i in range(start_r, min(31, max(ws.max_row or 3, len(rows)) + 1)):
        row_vals = rows[r_i - 1] if (r_i - 1) < len(rows) else ()
        act_v = unicodedata.normalize("NFKC", str(row_vals[act_col - 1] if (act_col - 1) < len(row_vals) else "")).strip()
        if not act_v:
            for c_val in row_vals[:7]:
                cand_s = unicodedata.normalize("NFKC", str(c_val or "")).strip()
                if any(k in cand_s.lower() for k in ("固定", "fixed", "通常", "テーマ", "ai")):
                    act_v = cand_s
                    break
        act_l = act_v.lower()
        if "fixed" not in row_map and ("固定" in act_v or "fixed" in act_l or "通常" in act_v or "テーマ" in act_v):
            row_map["fixed"] = r_i
        elif "ai" not in row_map and ("ai" in act_l):
            row_map["ai"] = r_i

    return (hdr_row or 1), (hdr_row is not None), col_map, row_map


def style_auto_delete_worksheet(ws, write_default_headers=False):
    """『自動削除設定』シートを視認性の高い表デザインに整形（保存済みの値・カスタム配色は上書きしない）"""
    try:
        from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
        from openpyxl.utils import get_column_letter

        try:
            if getattr(ws, "views", None) and getattr(ws.views, "sheetView", None):
                ws.views.sheetView[0].showGridLines = True
        except Exception:
            pass

        hdr_row, _, col_map, row_map = _detect_auto_delete_table_layout(ws)
        ws.freeze_panes = f"A{hdr_row + 1}"

        width_by_role = {"action": 24, "desc": 54, "enabled": 22, "min": 18, "max": 18, "max_cnt": 24, "unit": 20}
        role_by_col = {c_i: r_k for r_k, c_i in col_map.items()}
        max_col = max(7, max(col_map.values(), default=7))
        for c_i in range(1, max_col + 1):
            role = role_by_col.get(c_i, "")
            ws.column_dimensions[get_column_letter(c_i)].width = width_by_role.get(role, 20)

        hdr_fill_by_role = {
            "action": PatternFill("solid", start_color="2C4454", end_color="2C4454"),
            "desc": PatternFill("solid", start_color="2C4454", end_color="2C4454"),
            "enabled": PatternFill("solid", start_color="A61C3C", end_color="A61C3C"),
            "min": PatternFill("solid", start_color="0F766E", end_color="0F766E"),
            "max": PatternFill("solid", start_color="0F766E", end_color="0F766E"),
            "max_cnt": PatternFill("solid", start_color="0369A1", end_color="0369A1"),
            "unit": PatternFill("solid", start_color="B45309", end_color="B45309"),
        }
        fill_action = PatternFill("solid", start_color="F1F5F9", end_color="F1F5F9")
        fill_desc = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")
        fill_on = PatternFill("solid", start_color="DCFCE7", end_color="DCFCE7")
        fill_off = PatternFill("solid", start_color="FEE2E2", end_color="FEE2E2")
        fill_num = PatternFill("solid", start_color="F0FDFA", end_color="F0FDFA")
        fill_unit = PatternFill("solid", start_color="FEF3C7", end_color="FEF3C7")

        thin_hdr = Side(style="thin", color="1E293B")
        thin_data = Side(style="thin", color="CBD5E1")
        b_hdr = Border(left=thin_hdr, right=thin_hdr, top=thin_hdr, bottom=thin_hdr)
        b_data = Border(left=thin_data, right=thin_data, top=thin_data, bottom=thin_data)

        f_hdr = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        f_action = Font(name="Meiryo UI", size=10, bold=True, color="0F172A")
        f_desc = Font(name="Meiryo UI", size=9, bold=False, color="334155")
        f_on = Font(name="Meiryo UI", size=10, bold=True, color="166534")
        f_off = Font(name="Meiryo UI", size=10, bold=True, color="991B1B")
        f_num = Font(name="Meiryo UI", size=10, bold=True, color="0F766E")
        f_unit = Font(name="Meiryo UI", size=10, bold=True, color="92400E")

        ws.row_dimensions[hdr_row].height = 30
        for idx in range(1, max_col + 1):
            c = ws.cell(row=hdr_row, column=idx)
            if write_default_headers and idx <= len(AUTO_DELETE_HEADERS) and not str(c.value or "").strip():
                c.value = AUTO_DELETE_HEADERS[idx - 1]
            role = role_by_col.get(idx, "action")
            if _is_standard_or_empty_fill(c):
                c.fill = hdr_fill_by_role.get(role, hdr_fill_by_role["action"])
            c.font = f_hdr
            c.border = b_hdr
            c.alignment = Alignment(horizontal="center", vertical="middle", wrap_text=True)

        target_rows = sorted(set(row_map.values())) or [hdr_row + 1, hdr_row + 2]
        en_col = col_map.get("enabled", 3)
        for r_idx in target_rows:
            ws.row_dimensions[r_idx].height = 34
            is_on = _parse_auto_delete_bool(ws.cell(row=r_idx, column=en_col).value)
            for c_idx in range(1, max_col + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                role = role_by_col.get(c_idx, "")
                cell.border = b_data
                if role == "action":
                    if _is_standard_or_empty_fill(cell):
                        cell.fill = fill_action
                    cell.font = f_action
                    cell.alignment = Alignment(horizontal="center", vertical="middle", wrap_text=True)
                elif role == "desc":
                    if _is_standard_or_empty_fill(cell):
                        cell.fill = fill_desc
                    cell.font = f_desc
                    cell.alignment = Alignment(horizontal="left", vertical="middle", wrap_text=True)
                elif role == "enabled":
                    if _is_standard_or_empty_fill(cell):
                        cell.fill = fill_on if is_on else fill_off
                    cell.font = f_on if is_on else f_off
                    cell.alignment = Alignment(horizontal="center", vertical="middle")
                elif role in ("min", "max", "max_cnt"):
                    if _is_standard_or_empty_fill(cell):
                        cell.fill = fill_num
                    cell.font = f_num
                    cell.alignment = Alignment(horizontal="center", vertical="middle")
                elif role == "unit":
                    if _is_standard_or_empty_fill(cell):
                        cell.fill = fill_unit
                    cell.font = f_unit
                    cell.alignment = Alignment(horizontal="center", vertical="middle")
    except Exception:
        pass


def ensure_auto_delete_sheet_in_wb(wb, preserve_existing=True):
    """ブック内に『自動削除設定』シートがなければ新規作成。既存シートは保存内容を上書き・変更しない"""
    ws = None
    created = False
    for sname in wb.sheetnames:
        if _is_auto_delete_sheet_name(sname):
            ws = wb[sname]
            break
    if ws is None:
        for sname in wb.sheetnames:
            ws_c = wb[sname]
            for r in ws_c.iter_rows(max_row=15, values_only=True):
                if r and any("自動削除アクション" in str(c or "") for c in r):
                    ws = ws_c
                    break
            if ws is not None:
                break

    if ws is None:
        ws = wb.create_sheet(title=AUTO_DELETE_SHEET_NAME)
        created = True
        for idx, h_lbl in enumerate(AUTO_DELETE_HEADERS, start=1):
            ws.cell(row=1, column=idx, value=h_lbl)
        for t_r, rule_k in ((2, "fixed"), (3, "ai")):
            dr = DEFAULT_AUTO_DELETE_RULES[rule_k]
            ws.cell(row=t_r, column=1, value=dr["action"])
            ws.cell(row=t_r, column=2, value=dr["description"])
            ws.cell(row=t_r, column=3, value=1 if dr["enabled"] else 0)
            ws.cell(row=t_r, column=4, value=dr["min_time"])
            ws.cell(row=t_r, column=5, value=dr["max_time"])
            ws.cell(row=t_r, column=6, value=dr["max_count_per_run"])
            ws.cell(row=t_r, column=7, value=dr["unit"])
        style_auto_delete_worksheet(ws, write_default_headers=True)
        return ws, True

    hdr_row, has_header, col_map, row_map = _detect_auto_delete_table_layout(ws)
    if preserve_existing and has_header and ("fixed" in row_map) and ("ai" in row_map):
        return ws, False

    if not has_header and not any(
        str(ws.cell(row=1, column=c_i).value or "").strip() for c_i in range(1, 8)
    ):
        for idx, h_lbl in enumerate(AUTO_DELETE_HEADERS, start=1):
            ws.cell(row=1, column=idx, value=h_lbl)
        created = True
        hdr_row, has_header, col_map, row_map = _detect_auto_delete_table_layout(ws)

    for rule_k, pref_offset in (("fixed", 1), ("ai", 2)):
        if rule_k in row_map:
            continue
        dr = DEFAULT_AUTO_DELETE_RULES[rule_k]
        cand_r = hdr_row + pref_offset
        while cand_r in row_map.values() or any(
            str(ws.cell(row=cand_r, column=c_i).value or "").strip() for c_i in range(1, 8)
        ):
            cand_r += 1
        ws.cell(row=cand_r, column=col_map.get("action", 1), value=dr["action"])
        ws.cell(row=cand_r, column=col_map.get("desc", 2), value=dr["description"])
        ws.cell(row=cand_r, column=col_map.get("enabled", 3), value=1 if dr["enabled"] else 0)
        ws.cell(row=cand_r, column=col_map.get("min", 4), value=dr["min_time"])
        ws.cell(row=cand_r, column=col_map.get("max", 5), value=dr["max_time"])
        ws.cell(row=cand_r, column=col_map.get("max_cnt", 6), value=dr["max_count_per_run"])
        ws.cell(row=cand_r, column=col_map.get("unit", 7), value=dr["unit"])
        row_map[rule_k] = cand_r
        created = True

    if created or not preserve_existing:
        style_auto_delete_worksheet(ws, write_default_headers=False)
    return ws, created


def read_auto_delete_settings_from_xlsx(filepath):
    """<アカウント名>.xlsx の『自動削除設定』シート（または互換表）から固定・AI自動削除設定を読み取る"""
    res = {
        "fixed": _normalize_auto_delete_rule(DEFAULT_AUTO_DELETE_RULES["fixed"], "fixed"),
        "ai": _normalize_auto_delete_rule(DEFAULT_AUTO_DELETE_RULES["ai"], "ai"),
        "sheet_found": False,
    }
    if not filepath or not os.path.exists(filepath):
        return res
    wb = None
    for attempt in range(3):
        try:
            with open(filepath, "rb") as f_in:
                import io
                content_bytes = f_in.read()
            wb = openpyxl.load_workbook(io.BytesIO(content_bytes), data_only=True)
            break
        except Exception:
            if attempt < 2:
                time.sleep(0.2)
            else:
                try:
                    wb = openpyxl.load_workbook(filepath, data_only=True)
                except Exception:
                    return res
    if wb is None:
        return res
    try:
        target_ws = None
        for sname in wb.sheetnames:
            if _is_auto_delete_sheet_name(sname):
                target_ws = wb[sname]
                break
        if target_ws is None:
            for sname in wb.sheetnames:
                ws_c = wb[sname]
                for r in ws_c.iter_rows(max_row=15, values_only=True):
                    if r and any("自動削除アクション" in str(c or "") for c in r):
                        target_ws = ws_c
                        break
                if target_ws is not None:
                    break
        if target_ws is None:
            return res

        res["sheet_found"] = True
        rows = list(target_ws.iter_rows(max_row=30, values_only=True))
        hdr_idx = None
        col_map = {"action": 0, "desc": 1, "enabled": 2, "min": 3, "max": 4, "max_cnt": 5, "unit": 6}
        for r_i, r_vals in enumerate(rows):
            if not r_vals:
                continue
            strs = [unicodedata.normalize("NFKC", str(c or "")).strip() for c in r_vals]
            has_act = any("自動削除アクション" in s or s in ("アクション", "種別", "対象ポスト") for s in strs)
            has_combo = any("自動削除" in s for s in strs) and any(("最小" in s or "最大" in s or "単位" in s) for s in strs)
            if has_act or has_combo:
                hdr_idx = r_i
                for c_i, s in enumerate(strs):
                    sl = s.lower()
                    if "自動削除アクション" in s or s in ("アクション", "種別", "対象ポスト"):
                        col_map["action"] = c_i
                    elif "説明" in s:
                        col_map["desc"] = c_i
                    elif "自動削除" in s or "on" in sl or "有効" in s or "可否" in s or "状態" in s:
                        col_map["enabled"] = c_i
                    elif "最小" in s:
                        col_map["min"] = c_i
                    elif "最大時間" in s or ("最大" in s and "件" not in s and "削除数" not in s):
                        col_map["max"] = c_i
                    elif "件数" in s or "最大削除" in s:
                        col_map["max_cnt"] = c_i
                    elif "単位" in s:
                        col_map["unit"] = c_i
                break

        start_r = (hdr_idx + 1) if hdr_idx is not None else 1
        for r_vals in rows[start_r:]:
            if not r_vals:
                continue
            def _g(key):
                idx = col_map.get(key, -1)
                return r_vals[idx] if 0 <= idx < len(r_vals) else None
            act_s = unicodedata.normalize("NFKC", str(_g("action") or "")).strip()
            if not act_s:
                continue
            act_l = act_s.lower()
            kind = None
            if "固定" in act_s or "fixed" in act_l or "通常" in act_s or "テーマ" in act_s:
                kind = "fixed"
            elif "ai" in act_l:
                kind = "ai"
            if kind:
                res[kind] = _normalize_auto_delete_rule(
                    {
                        "enabled": _g("enabled"),
                        "min_time": _g("min"),
                        "max_time": _g("max"),
                        "max_count_per_run": _g("max_cnt"),
                        "unit": _g("unit"),
                        "description": _g("desc"),
                    },
                    kind,
                )
    except Exception:
        pass
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return res


def save_auto_delete_settings_to_xlsx(filepath, settings_dict):
    """<アカウント名>.xlsx の『自動削除設定』シートへ固定・AI自動削除設定を書き込む"""
    if not filepath or not os.path.exists(filepath):
        return False
    try:
        wb = openpyxl.load_workbook(filepath)
        ws, _ = ensure_auto_delete_sheet_in_wb(wb, preserve_existing=True)
        fixed_r = _normalize_auto_delete_rule((settings_dict or {}).get("fixed"), "fixed")
        ai_r = _normalize_auto_delete_rule((settings_dict or {}).get("ai"), "ai")

        hdr_row, _, col_map, row_map = _detect_auto_delete_table_layout(ws)
        for kind, default_offset, rule in (("fixed", 1, fixed_r), ("ai", 2, ai_r)):
            t_r = row_map.get(kind, hdr_row + default_offset)
            cur_act = str(ws.cell(row=t_r, column=col_map["action"]).value or "").strip()
            cur_desc = str(ws.cell(row=t_r, column=col_map["desc"]).value or "").strip()
            if not cur_act:
                ws.cell(row=t_r, column=col_map["action"], value=rule["action"])
            if not cur_desc:
                ws.cell(row=t_r, column=col_map["desc"], value=rule["description"])
            ws.cell(row=t_r, column=col_map["enabled"], value=1 if rule["enabled"] else 0)
            ws.cell(row=t_r, column=col_map["min"], value=rule["min_time"])
            ws.cell(row=t_r, column=col_map["max"], value=rule["max_time"])
            ws.cell(row=t_r, column=col_map["max_cnt"], value=rule["max_count_per_run"])
            ws.cell(row=t_r, column=col_map["unit"], value=rule["unit"])

        style_auto_delete_worksheet(ws, write_default_headers=False)
        wb.save(filepath)
        wb.close()
        return True
    except Exception as e:
        print(f"[WARN] 自動削除設定書き込みエラー: {e}")
        return False


def resolve_effective_delete_spec(posts_file, row_dict=None, source_type="fixed"):
    """
    個別行の『削除時間』指定を最優先しつつ、空欄の場合はアカウント別『自動削除設定』(固定/AI)
    のルールを返す。行側に明示的に「0 / 削除しない」が書かれている場合は削除しない。
    """
    raw_row_val = ""
    if isinstance(row_dict, dict):
        if source_type == "ai":
            for k in ("delete_after", "削除時間", "自動削除時間", "deleteAfter"):
                v = row_dict.get(k)
                if v is not None and str(v).strip() and str(v).strip().lower() not in ("none", "nan"):
                    raw_row_val = str(v).strip()
                    break
        else:
            for k in ("削除時間", "自動削除時間", "自動削除", "削除タイマー", "削除まで", "delete_after", "deleteAfter"):
                v = row_dict.get(k)
                if v is not None and str(v).strip() and str(v).strip().lower() not in ("none", "nan"):
                    raw_row_val = str(v).strip()
                    break

    if raw_row_val:
        if _is_explicit_no_delete_val(raw_row_val):
            return ""
        min_s, _, _ = parse_delete_delay_spec(raw_row_val)
        if min_s is not None:
            return raw_row_val

    acct_del = read_auto_delete_settings_from_xlsx(posts_file)
    rule = acct_del.get("ai" if source_type == "ai" else "fixed") or {}
    return build_auto_delete_spec(rule)


def get_due_pending_deletes(profile_dir, now_ts=None):
    cur = time.time() if now_ts is None else now_ts
    return [j for j in load_pending_deletes(profile_dir) if float(j.get("delete_at_ts") or 0) <= cur]


def remove_pending_delete_job(profile_dir, job_id):
    jobs = load_pending_deletes(profile_dir)
    filtered = [j for j in jobs if j.get("job_id") != job_id]
    save_pending_deletes(profile_dir, filtered)


def update_pending_delete_job(profile_dir, updated_job):
    jobs = load_pending_deletes(profile_dir)
    new_jobs = [updated_job if j.get("job_id") == updated_job.get("job_id") else j for j in jobs]
    save_pending_deletes(profile_dir, new_jobs)


def _format_duration_jp(seconds):
    s = max(0, int(round(seconds)))
    h = s // 3600
    m = (s % 3600) // 60
    rem_s = s % 60
    if h > 0:
        return f"{h}時間{m}分" if m > 0 else f"{h}時間"
    if m > 0:
        return f"{m}分{rem_s}秒" if rem_s > 0 else f"{m}分"
    return f"{rem_s}秒"


def delete_threads_post_on_browser(page, context, account_name, job, log_func=print):
    """
    指定された投稿（post_url 優先、なければプロフィール欄から本文スニペット一致）を
    Threads上で『...』→『削除』→確認ダイアログ『削除』の順に自動削除する。
    """
    handle = str(job.get("profile_handle") or account_name or "").strip().lstrip("@")
    post_url = str(job.get("post_url") or "").strip()
    post_code = str(job.get("post_code") or "").strip()
    text_content = str(job.get("text_content") or "").strip()
    snippets = _extract_verification_snippets(text_content)

    target_urls = []
    if post_url:
        u_norm = post_url.replace("https://www.threads.net", "https://www.threads.com")
        if u_norm.startswith("/"):
            u_norm = "https://www.threads.com" + u_norm
        target_urls.append(u_norm)
    elif post_code and handle:
        target_urls.append(f"https://www.threads.com/@{handle}/post/{post_code}")
    if handle:
        prof_u = f"https://www.threads.com/@{handle}"
        if prof_u not in target_urls:
            target_urls.append(prof_u)

    if not target_urls:
        return False, "削除対象URL/アカウント名が特定できません"

    for t_url in target_urls:
        is_permalink = "/post/" in t_url
        if log_func:
            log_func(f"[{account_name}] 🗑️ 削除対象ページを開きます: {t_url}")
        try:
            page.goto(t_url, wait_until="domcontentloaded", timeout=30000)
            time.sleep(2.5)
        except Exception as ge:
            if log_func:
                log_func(f"[WARN] [{account_name}] 削除ページ遷移警告: {ge}")
            continue

        cur_u = (page.url or "").lower()
        if "/login" in cur_u or "accounts/login" in cur_u:
            return False, "login_required"
        is_cp, cp_why = detect_phone_checkpoint_screen(page)
        if is_cp:
            return False, f"checkpoint:{cp_why}"

        try:
            body_txt_check = page.inner_text("body")[:2000]
        except Exception:
            body_txt_check = ""
        if is_permalink and any(nf in body_txt_check for nf in [
            "このページはご利用いただけません", "ページが見つかりません",
            "Sorry, this page isn't available", "This page isn't available"
        ]):
            return True, "already_deleted"

        # 投稿描画待機（SPAハイドレーション完了まで最大8秒/6秒待機）
        if is_permalink:
            hyd_deadline = time.time() + 8.0
            while time.time() < hyd_deadline:
                try:
                    cur_body = page.inner_text("body")[:2000]
                    if any(nf in cur_body for nf in [
                        "このページはご利用いただけません", "ページが見つかりません",
                        "Sorry, this page isn't available", "This page isn't available"
                    ]):
                        return True, "already_deleted"
                    has_more = page.evaluate("""() => {
                        const root = document.querySelector('main') || document.querySelector('div[role="main"]') || document.body;
                        const btns = Array.from(root.querySelectorAll('div[role="button"], button')).filter(el => !el.closest('nav'));
                        return btns.some(el => {
                            const r = el.getBoundingClientRect();
                            if (r.width <= 0 || r.height <= 0 || r.width > 120 || r.height > 120) return false;
                            const lbl = (el.getAttribute('aria-label') || '') + ' ' + ((el.querySelector('svg[aria-label], svg title')?.getAttribute('aria-label')) || (el.querySelector('svg title')?.textContent) || '');
                            if (['もっと見る', 'More', 'オプション', 'Options', 'メニュー', 'Menu'].some(k => lbl.includes(k))) return true;
                            return el.querySelectorAll('svg circle').length === 3 && r.width <= 48 && r.height <= 48;
                        });
                    }""")
                    if has_more:
                        break
                except Exception:
                    pass
                time.sleep(0.5)
        else:
            hyd_deadline = time.time() + 6.0
            while time.time() < hyd_deadline:
                try:
                    has_feed = page.evaluate("""() => {
                        const root = document.querySelector('main') || document.querySelector('div[role="main"]') || document.body;
                        const posts = root.querySelectorAll('a[href*="/post/"]');
                        return posts.length > 0;
                    }""")
                    if has_feed:
                        break
                except Exception:
                    pass
                time.sleep(0.5)

        def _find_more_btn_box():
            return page.evaluate("""({ snippets, isPermalink, postCode }) => {
                const norm = (t) => (t || '').normalize('NFKC').replace(/[\\s\\u200b-\\u200d\\ufeff]+/g, '');
                const root = document.querySelector('main') || document.querySelector('div[role="main"]') || document.body;
                const matchMoreAria = (txt) => {
                    const t = (txt || '').trim();
                    if (!t) return false;
                    return ['もっと見る', 'More', 'オプション', 'Options', 'メニュー', 'Menu'].some(k => t === k || t.includes(k));
                };
                const btns = Array.from(root.querySelectorAll('div[role="button"], button')).filter(el => {
                    if (el.closest('nav')) return false;
                    const r = el.getBoundingClientRect();
                    if (r.width <= 0 || r.height <= 0 || r.width > 120 || r.height > 120) return false;
                    if (matchMoreAria(el.getAttribute('aria-label'))) return true;
                    const svg = el.querySelector('svg[aria-label], svg title');
                    if (svg) {
                        const sLabel = svg.getAttribute('aria-label') || svg.textContent || '';
                        if (matchMoreAria(sLabel)) return true;
                    }
                    const circles = el.querySelectorAll('svg circle');
                    if (circles.length === 3 && r.width <= 48 && r.height <= 48) return true;
                    return false;
                });
                if (!btns.length) return null;

                let targetBtn = null;
                if (postCode) {
                    let bestCodeBtn = null;
                    let minCodeLen = 9999999;
                    for (const b of btns) {
                        let cur = b.parentElement;
                        for (let depth = 0; depth < 8 && cur && cur !== root; depth++) {
                            if (cur.querySelector && cur.querySelector(`a[href*="/post/${postCode}"]`)) {
                                const cLen = (cur.innerText || '').length;
                                if (cLen < minCodeLen) {
                                    minCodeLen = cLen;
                                    bestCodeBtn = b;
                                }
                                break;
                            }
                            cur = cur.parentElement;
                        }
                    }
                    targetBtn = bestCodeBtn;
                }
                if (!targetBtn && snippets && snippets.length > 0) {
                    let bestBtn = null;
                    let smallestContainerLen = 9999999;
                    for (const b of btns) {
                        let cur = b.parentElement;
                        for (let depth = 0; depth < 8 && cur && cur !== root; depth++) {
                            const cNorm = norm(cur.innerText || '');
                            if (snippets.some(sn => sn && cNorm.includes(sn))) {
                                if (cNorm.length < smallestContainerLen) {
                                    smallestContainerLen = cNorm.length;
                                    bestBtn = b;
                                }
                                break;
                            }
                            cur = cur.parentElement;
                        }
                    }
                    targetBtn = bestBtn;
                }
                if (!targetBtn && isPermalink) {
                    targetBtn = btns[0];
                }
                if (!targetBtn) return null;
                targetBtn.scrollIntoView({ block: 'center', behavior: 'instant' });
                const rect = targetBtn.getBoundingClientRect();
                return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
            }""", {"snippets": snippets, "isPermalink": is_permalink, "postCode": post_code})

        # 対象投稿の「もっと見る (...)」メニューボタンを探してクリック
        found_box = None
        more_clicked = False
        for scroll_try in range(2 if is_permalink else 8):
            try:
                found_box = _find_more_btn_box()
                if found_box:
                    time.sleep(0.2)
                    found_box_after = _find_more_btn_box() or found_box
                    page.mouse.click(found_box_after["x"], found_box_after["y"])
                    found_box = found_box_after
                    more_clicked = True
                    break
            except Exception:
                pass
            if not is_permalink and scroll_try < 7:
                try:
                    page.evaluate("window.scrollBy(0, 650)")
                    time.sleep(1.0)
                except Exception:
                    pass
            elif is_permalink:
                time.sleep(0.8)

        if not more_clicked:
            continue

        # 「…」クリック後、ポップアップメニューに「削除 / Delete」が表示されるまでしっかり待機（最大8.5秒ポーリング）
        del_menu_clicked = False
        menu_deadline = time.time() + 8.5
        retried_more = False
        menu_start = time.time()
        while time.time() < menu_deadline:
            try:
                del_point = page.evaluate("""() => {
                    const vis = (el) => {
                        if (!el) return false;
                        const st = window.getComputedStyle(el);
                        if (!st || st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity || '1') === 0) return false;
                        const r = el.getBoundingClientRect();
                        return r.width >= 10 && r.height >= 10 && r.bottom > 0 && r.top < window.innerHeight;
                    };
                    const isDeleteLabel = (t) => {
                        const s = (t || '').replace(/[\\s\\u200b]+/g, ' ').trim();
                        return s === '削除' || s === 'Delete' || s === '投稿を削除' || s === 'Delete post';
                    };
                    const containers = Array.from(document.querySelectorAll('div[role="menu"], div[role="dialog"], div[aria-modal="true"], div[data-visualcompletion]'));
                    const targets = [];
                    for (const root of (containers.length ? containers : [document.body])) {
                        for (const el of root.querySelectorAll('div[role="menuitem"], div[role="button"], button, span')) {
                            if (el.closest('nav') || el.closest('article')) continue;
                            if (!vis(el)) continue;
                            const txt = (el.innerText || '').trim();
                            if (!isDeleteLabel(txt)) continue;
                            const clickTarget = el.closest('div[role="menuitem"], div[role="button"], button') || el;
                            if (!vis(clickTarget)) continue;
                            const r = clickTarget.getBoundingClientRect();
                            targets.push({ x: r.left + r.width / 2, y: r.top + r.height / 2, area: r.width * r.height, depth: clickTarget.tagName === 'SPAN' ? 1 : 0 });
                        }
                    }
                    if (!targets.length) {
                        for (const el of document.querySelectorAll('div[role="menuitem"], div[role="menu"] div[role="button"], div[role="menu"] span, div[role="button"], button')) {
                            if (el.closest('nav')) continue;
                            if (!vis(el)) continue;
                            const txt = (el.innerText || '').trim();
                            if (!isDeleteLabel(txt)) continue;
                            const r = el.getBoundingClientRect();
                            if (r.width > 360 || r.height > 90) continue;
                            targets.push({ x: r.left + r.width / 2, y: r.top + r.height / 2, area: r.width * r.height, depth: el.tagName === 'SPAN' ? 1 : 0 });
                        }
                    }
                    if (!targets.length) return null;
                    targets.sort((a, b) => (a.depth - b.depth) || (a.area - b.area));
                    return { x: targets[0].x, y: targets[0].y };
                }""")
                if del_point:
                    page.mouse.click(del_point["x"], del_point["y"])
                    del_menu_clicked = True
                    time.sleep(0.6)
                    break
            except Exception:
                pass

            if (not retried_more) and (time.time() - menu_start >= 2.5):
                retried_more = True
                try:
                    menu_open = page.evaluate("""() => {
                        const menus = Array.from(document.querySelectorAll('div[role="menu"], div[role="menuitem"]'));
                        return menus.some(el => {
                            const r = el.getBoundingClientRect();
                            return r.width > 0 && r.height > 0;
                        });
                    }""")
                    if not menu_open and found_box:
                        refreshed = _find_more_btn_box() or found_box
                        page.mouse.click(refreshed["x"], refreshed["y"])
                except Exception:
                    pass
            time.sleep(0.25)

        if not del_menu_clicked:
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            continue

        # 確認ダイアログ内の「削除 / Delete」が表示されるまでしっかり待機（最大8秒ポーリング）
        confirm_clicked = False
        confirm_deadline = time.time() + 8.0
        while time.time() < confirm_deadline:
            try:
                conf_point = page.evaluate("""() => {
                    const vis = (el) => {
                        if (!el) return false;
                        const st = window.getComputedStyle(el);
                        if (!st || st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity || '1') === 0) return false;
                        const r = el.getBoundingClientRect();
                        return r.width >= 10 && r.height >= 10 && r.bottom > 0 && r.top < window.innerHeight;
                    };
                    const isDelBtn = (t) => {
                        const s = (t || '').replace(/[\\s\\u200b]+/g, ' ').trim();
                        return s === '削除' || s === 'Delete' || s === '削除する' || s === 'Confirm';
                    };
                    const dialogs = Array.from(document.querySelectorAll('div[role="dialog"], div[aria-modal="true"]')).filter(vis);
                    for (const dlg of dialogs.reverse()) {
                        for (const el of dlg.querySelectorAll('button, div[role="button"], span')) {
                            if (!vis(el)) continue;
                            const txt = (el.innerText || '').trim();
                            if (!isDelBtn(txt)) continue;
                            const btn = el.closest('button, div[role="button"]') || el;
                            if (!vis(btn)) continue;
                            const r = btn.getBoundingClientRect();
                            if (r.width <= 360 && r.height <= 90) {
                                return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
                            }
                        }
                    }
                    return null;
                }""")
                if conf_point:
                    page.mouse.click(conf_point["x"], conf_point["y"])
                    confirm_clicked = True
                    break
            except Exception:
                pass
            time.sleep(0.25)

        if not confirm_clicked:
            continue

        # 削除完了トーストまたは遷移確認 (最大7秒)
        for _ in range(14):
            time.sleep(0.5)
            try:
                done_toast = page.evaluate("""() => {
                    const txt = (document.body.innerText || '');
                    return txt.includes('削除しました') || txt.includes('投稿を削除しました') || txt.includes('Post deleted') || txt.includes('Deleted');
                }""")
                if done_toast:
                    return True, "deleted"
            except Exception:
                pass
            if is_permalink and "/post/" not in (page.url or ""):
                return True, "deleted"

        return True, "delete_confirmed"

    return False, "対象投稿が画面上に見つかりませんでした"


def _open_timeline_top_composer(page, account_name, log_func=print):
    """
    タイムライン上部（おすすめ直下）の「最近どう？ / 投稿」枠を特定してアクティブ化します。
    戻り値: (container, textbox, submit_btn)
    """
    try:
        # 画面最上部にスクロール
        page.evaluate("window.scrollTo(0, 0)")
        time.sleep(0.8)
    except Exception:
        pass

    # 1. 「最近どう？」テキスト・プレースホルダーを検索してクリック
    found_prompt = None
    for sel in [
        'text="最近どう？"',
        ':has-text("最近どう？")',
        'div:has-text("最近どう？")',
        'span:has-text("最近どう？")',
        '[placeholder*="最近どう"]',
        '[aria-label*="最近どう"]',
        'div:has-text("Start a thread")',
        'div:has-text("スレッドを開始")'
    ]:
        try:
            for el in page.locator(sel).all():
                if el.is_visible():
                    box = el.bounding_box()
                    if box and box['y'] < 450:
                        found_prompt = el
                        log_func(f"[{account_name}] タイムライン上部の「最近どう？」枠 (x={int(box['x'])}, y={int(box['y'])}) を検出！クリックします...")
                        break
            if found_prompt:
                break
        except Exception:
            pass

    # もし見つからない場合、上部カード内の「投稿」ボタン周辺をクリック
    if not found_prompt:
        for b_sel in ['button:has-text("投稿")', 'div[role="button"]:has-text("投稿")']:
            try:
                for b in page.locator(b_sel).all():
                    if b.is_visible():
                        box = b.bounding_box()
                        if box and 100 < box['y'] < 450:
                            click_x = max(150, box['x'] - 120)
                            click_y = box['y'] + (box['height'] / 2)
                            log_func(f"[{account_name}] 上部カード位置 (x={int(click_x)}, y={int(click_y)}) を直接クリックして入力欄を起動します...")
                            page.mouse.click(click_x, click_y)
                            time.sleep(1.0)
                            found_prompt = b
                            break
                if found_prompt:
                    break
            except Exception:
                pass

    if found_prompt:
        try:
            found_prompt.scroll_into_view_if_needed()
            found_prompt.click(force=True)
            time.sleep(1.2)
        except Exception:
            pass

    # (A) クリックによって新規投稿ダイアログが開いたかチェック
    for d_sel in ['div[role="dialog"]', 'div[aria-modal="true"]']:
        try:
            cand = page.locator(d_sel).first
            if cand.is_visible():
                tb = cand.locator('div[role="textbox"], div[contenteditable="true"], [data-lexical-editor="true"]').first
                if tb.is_visible():
                    log_func(f"[{account_name}] 「最近どう？」クリックにより新規投稿ダイアログが開きました。")
                    return cand, tb, None
        except Exception:
            pass

    # (B) インラインの入力欄（contenteditable / textbox）をチェック
    for tb_sel in [
        'div[role="textbox"]',
        'div[contenteditable="true"]',
        '[data-lexical-editor="true"]'
    ]:
        try:
            for tb in page.locator(tb_sel).all():
                if tb.is_visible():
                    box = tb.bounding_box()
                    if box and box['y'] < 450:
                        # タイムライン上部カード内の投稿ボタンを特定
                        submit_btn = None
                        for b_sel in ['button:has-text("投稿")', 'div[role="button"]:has-text("投稿")', 'button:has-text("Post")', 'div[role="button"]:has-text("Post")']:
                            for b in page.locator(b_sel).all():
                                if b.is_visible():
                                    b_box = b.bounding_box()
                                    if b_box and b_box['y'] < 450:
                                        submit_btn = b
                                        break
                            if submit_btn:
                                break
                        log_func(f"[{account_name}] タイムライン上部のインライン投稿欄 (y={int(box['y'])}) を検出しました。")
                        return None, tb, submit_btn
        except Exception:
            pass

    return None, None, None


def execute_threads_post_with_fallback(
    page,
    account_name,
    text_content,
    target_topic=None,
    resolved_img=None,
    log_func=print,
    abort_check=None
):
    """
    【2段階フェイルセーフ投稿エンジン】
    1. 【第1優先】画面左下の円形「＋」ボタン / アイコン / ショートカット 'c' 経由で
       新規スレッド作成モーダル (div[role="dialog"]) を開いて投稿。
    2. 【第2優先】左下の「＋」ボタンでモーダルが開かない、または投稿に失敗した場合、
       タイムライン上部（おすすめフィード直下）の「最近どう？ / 投稿」枠から代替投稿。
    3. 【2重投稿防止ガード】第1優先（＋ボタン）が成功した場合は第2優先を実行せず直ちに完了。
       どちらか一方のみが1度だけ成功するように厳密に制御。
    """
    if abort_check and abort_check():
        log_func(f"[INFO] ⏸️ 停止ボタン検知: 投稿処理を直ちに中断しました。")
        return False, "停止ボタンによる中断"

    posted_success = False
    last_error = ""

    # =========================================================================
    # ルート1: 画面左下の円形「＋」ボタンからの投稿（優先度：高）
    # =========================================================================
    if abort_check and abort_check():
        log_func(f"[INFO] ⏸️ 停止ボタン検知: 投稿処理を直ちに中断しました。")
        return False, "停止ボタンによる中断"

    log_func(f"[{account_name}] 🚀 【第1ルート: 左下「＋」ボタン】新規スレッド作成モーダルを起動して投稿を試みます...")
    try:
        dialog, textbox = open_threads_composer_dialog(page, account_name, log_func=log_func)
        if abort_check and abort_check():
            log_func(f"[INFO] ⏸️ 停止ボタン検知: 投稿入力を中断しました。")
            return False, "停止ボタンによる中断"
        if dialog and textbox:
            ok, err = _perform_fill_and_submit_post(
                page=page,
                container=dialog,
                textbox=textbox,
                account_name=account_name,
                text_content=text_content,
                target_topic=target_topic,
                resolved_img=resolved_img,
                route_name="左下「＋」ボタン",
                log_func=log_func
            )
            if ok:
                posted_success = True
                log_func(f"[SUCCESS] [{account_name}] 🎉 【第1ルート: 左下「＋」ボタン】から正常に投稿が完了しました！（※2重投稿防止のため「最近どう？」枠はスキップします）")
                return True, ""
            else:
                last_error = err or "左下「＋」からの投稿送信に失敗しました"
                log_func(f"[WARN] [{account_name}] 第1ルート未完了理由: {last_error}")
        else:
            last_error = "左下「＋」ボタンをクリックしましたが、新規投稿モーダルが開きませんでした"
    except Exception as e:
        last_error = f"左下「＋」処理エラー: {e}"
        log_func(f"[WARN] [{account_name}] 第1ルート失敗: {e}")

    # =========================================================================
    # ルート2: タイムライン上部の「最近どう？ / 投稿」枠からの投稿（フォールバック）
    # =========================================================================
    if not posted_success:
        if abort_check and abort_check():
            log_func(f"[INFO] ⏸️ 停止ボタン検知: 投稿処理を直ちに中断しました。")
            return False, "停止ボタンによる中断"
        log_func(f"[{account_name}] 🔄 プラスボタンで投稿できなかったため、タイムライン上部の【最近どう？ / 投稿】枠から代替投稿を実行します...")
        try:
            # 残っているモーダル（新しいスレッド等）を確実に閉じてからホームタイムラインに復帰
            try:
                dlg_open = page.locator('div[role="dialog"], div[aria-modal="true"]').first
                if dlg_open.is_visible():
                    for cancel_sel in [
                        'div[role="button"]:has-text("キャンセル")',
                        'button:has-text("キャンセル")',
                        'div[role="button"]:has-text("Cancel")',
                        'button:has-text("Cancel")',
                    ]:
                        c_btn = dlg_open.locator(cancel_sel).first
                        if c_btn.is_visible():
                            c_btn.click(force=True)
                            time.sleep(0.5)
                            break
                    for disc_sel in [
                        'div[role="button"]:has-text("破棄")',
                        'button:has-text("破棄")',
                        'div[role="button"]:has-text("Discard")',
                        'button:has-text("Discard")',
                    ]:
                        d_btn = page.locator(disc_sel).first
                        if d_btn.is_visible():
                            d_btn.click(force=True)
                            time.sleep(0.5)
                            break
            except Exception:
                pass
            for _ in range(3):
                try:
                    page.keyboard.press("Escape")
                    time.sleep(0.25)
                except Exception:
                    pass
            try:
                still_dlg = page.locator('div[role="dialog"], div[aria-modal="true"]').first.is_visible()
            except Exception:
                still_dlg = False
            try:
                cur_path = (page.url or "").split('?')[0].rstrip('/')
                if still_dlg or not (cur_path.endswith("threads.net") or cur_path.endswith("threads.com")):
                    page.goto("https://www.threads.net/", wait_until="domcontentloaded", timeout=25000)
                    time.sleep(2.0)
            except Exception:
                pass
            try:
                page.evaluate("window.scrollTo(0, 0)")
                time.sleep(1.0)
            except Exception:
                pass

            top_container, top_textbox, top_submit_btn = _open_timeline_top_composer(page, account_name, log_func=log_func)
            if top_textbox:
                ok, err = _perform_fill_and_submit_post(
                    page=page,
                    container=top_container,
                    textbox=top_textbox,
                    account_name=account_name,
                    text_content=text_content,
                    target_topic=target_topic,
                    resolved_img=resolved_img,
                    submit_btn_override=top_submit_btn,
                    route_name="タイムライン上部「最近どう？」",
                    log_func=log_func
                )
                if ok:
                    posted_success = True
                    log_func(f"[SUCCESS] [{account_name}] 🎉 【第2ルート: タイムライン上部「最近どう？」】から代替投稿に成功しました！")
                    return True, ""
                else:
                    last_error = err or "タイムライン上部「最近どう？」からの投稿送信に失敗しました"
            else:
                last_error = "タイムライン上部の「最近どう？ / 投稿」枠を検出できませんでした"
        except Exception as e:
            last_error = f"タイムライン上部「最近どう？」投稿エラー: {e}"
            log_func(f"[WARN] [{account_name}] 第2ルート失敗: {e}")

    return False, last_error


def capture_error_diagnostic(page, account_name="unknown", context_label="posting", exception_obj=None, log_func=None):

    """
    エラー発生時にThreads画面のスクリーンショットを自動撮影し、
    DOM内のトースト・アラート・エラーメッセージを自動抽出して記録する診断関数
    """
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    clean_acc = re.sub(r'[^a-zA-Z0-9_-]', '_', str(account_name))
    ss_dir = SCREENSHOTS_DIR
    os.makedirs(ss_dir, exist_ok=True)
    
    ss_filename = f"error_{clean_acc}_{ts}.png"
    ss_path = os.path.join(ss_dir, ss_filename)
    rel_ss = os.path.join("スクショ", ss_filename)
    
    ss_saved = False
    if page:
        try:
            page.screenshot(path=ss_path, full_page=False)
            ss_saved = True
        except Exception:
            try:
                page.screenshot(path=ss_path)
                ss_saved = True
            except Exception:
                pass

    screen_messages = []
    if page:
        error_selectors = [
            'div[role="alert"]',
            'div:has-text("添付ファイルを添付できませんでした")',
            'div:has-text("アップロードできませんでした")',
            'div:has-text("投稿できませんでした")',
            'div:has-text("エラーが発生しました")',
            'div:has-text("問題が発生しました")',
            'div:has-text("ブロック")',
            'div:has-text("制限")',
            'div:has-text("後ほどもう一度お試しください")',
            'div:has-text("しばらくしてからもう一度お試しください")',
            'div[aria-live="assertive"]',
        ]
        for sel in error_selectors:
            try:
                for el in page.locator(sel).all():
                    if el.is_visible(timeout=150):
                        txt = el.inner_text().strip()
                        if txt and 3 <= len(txt) <= 200 and txt not in screen_messages:
                            # 正常なUIテキストやユーザー名・リンク等はエラーメッセージとして誤検知しない
                            if not any(k in txt for k in ["閉じる", "投稿する", "投稿", "Post", "キャンセル", "OK", "新しいスレッド", "スレッドに追加", "投稿オプション", "Threadsの友達"]):
                                screen_messages.append(txt)
            except Exception:
                pass

    exc_msg = str(exception_obj) if exception_obj else "不明なエラー"
    # 本物の画面エラーメッセージがある場合はそれを優先、無ければPythonの例外内容を明確に表示
    short_reason = screen_messages[0] if screen_messages else exc_msg
    if len(short_reason) > 80:
        short_reason = short_reason[:77] + "..."

    try:
        log_file = os.path.join(BASE_DIR, "error_log.txt")
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        import traceback
        diag_lines = [
            f"\n{'='*60}\n",
            f"[{now_str}] 【エラー検知】 アカウント: @{account_name} | 対象: {context_label}\n",
            f"エラー内容: {exc_msg}\n",
        ]
        if screen_messages:
            diag_lines.append("Threads画面上のメッセージ:\n")
            for sm in screen_messages:
                diag_lines.append(f"  ・{sm}\n")
        if ss_saved:
            diag_lines.append(f"スクリーンショット保存先: {ss_path}\n")
        if exception_obj:
            diag_lines.append("詳細トレースバック:\n" + "".join(traceback.format_exception(type(exception_obj), exception_obj, exception_obj.__traceback__)) + "\n")
        diag_lines.append(f"{'='*60}\n")
        diag_text = "".join(diag_lines)
        with open(log_file, "a", encoding="utf-8") as f:
            f.write(diag_text)
        if account_name and account_name != "unknown":
            log_to_account_file(account_name, diag_text)
    except Exception:
        pass

    return {
        "screenshot_saved": ss_saved,
        "screenshot_path": ss_path if ss_saved else "",
        "rel_screenshot": rel_ss if ss_saved else "",
        "screen_messages": screen_messages,
        "exception_msg": exc_msg,
        "short_reason": short_reason,
    }


def _normalize_time_text(val):
    s = unicodedata.normalize("NFKC", str(val or "")).strip()
    s = (
        s.replace("〜", "-")
        .replace("～", "-")
        .replace("ー", "-")
        .replace("−", "-")
        .replace("―", "-")
        .replace("‐", "-")
        .replace("–", "-")
        .replace("—", "-")
        .replace("から", "-")
        .replace("~", "-")
    )
    s = re.sub(r'\bto\b', '-', s, flags=re.IGNORECASE)
    return s


def _parse_clock_token_to_min(tok, bound_kind=None):
    """'9時', '9時30分', '9時半', '9:30', '9' などを 0..1440 の分単位整数に変換"""
    s = _normalize_time_text(tok)
    s = s.replace("翌", "").replace("午前", "").strip()
    is_pm = False
    if "午後" in s or "pm" in s.lower():
        is_pm = True
        s = re.sub(r'午後|pm', '', s, flags=re.IGNORECASE).strip()
    s = s.replace("半", "30").replace(" ", "")
    if not s:
        return None

    m_jp = re.fullmatch(r'(\d{1,2})時(?:(\d{1,2})分?)?', s)
    if m_jp:
        h = int(m_jp.group(1))
        m_str = m_jp.group(2)
        if m_str is not None:
            m = int(m_str)
        elif bound_kind == "single_end":
            m = 59
        else:
            m = 0
        if is_pm and h < 12:
            h += 12
        if 0 <= h <= 24 and 0 <= m <= 59 and not (h == 24 and m > 0):
            return h * 60 + m
        return None

    m_col = re.fullmatch(r'(\d{1,2}):(\d{1,2})(?::\d{1,2})?', s)
    if m_col:
        h = int(m_col.group(1))
        m = int(m_col.group(2))
        if is_pm and h < 12:
            h += 12
        if 0 <= h <= 24 and 0 <= m <= 59 and not (h == 24 and m > 0):
            return h * 60 + m
        return None

    m_num = re.fullmatch(r'(\d{1,2})', s)
    if m_num:
        h = int(m_num.group(1))
        if is_pm and h < 12:
            h += 12
        if 0 <= h <= 24:
            if h == 24:
                return 1440
            return h * 60 + (59 if bound_kind == "single_end" else 0)
        return None

    return None


def is_within_target_hours(time_setting, current_hour=None):
    if current_hour is None:
        now_d = datetime.now()
        cur_min = now_d.hour * 60 + now_d.minute
        has_exact_min = True
    else:
        cur_min = int(current_hour) * 60
        has_exact_min = False
    if time_setting is None:
        return True
    raw = str(time_setting).strip()
    if not raw or raw.lower() in ["nan", "none", "終日", "24時間", "いつでも", "all"]:
        return True
    parts = [p.strip() for p in _normalize_time_text(raw).replace("、", ",").replace(";", ",").split(",") if p.strip()]
    if not parts:
        return True
    for part in parts:
        norm_p = part.replace(" ", "")
        if norm_p in ["0:00-0:00", "0-24", "0:00-24:00", "0-0", "0時-0時", "0時-24時", "終日", "24時間"]:
            return True
        if "-" in part:
            tokens = part.split("-", 1)
            s_min = _parse_clock_token_to_min(tokens[0])
            e_min = _parse_clock_token_to_min(tokens[1])
            if s_min is not None and e_min is not None:
                if s_min == e_min or (s_min == 0 and e_min >= 1440):
                    return True
                if has_exact_min:
                    if s_min < e_min:
                        if s_min <= cur_min <= e_min:
                            return True
                    else:
                        if cur_min >= s_min or cur_min <= e_min:
                            return True
                else:
                    s_h, e_h = s_min // 60, e_min // 60
                    cur_h = cur_min // 60
                    if s_h < e_h:
                        if s_h <= cur_h < e_h:
                            return True
                    elif s_h > e_h:
                        if cur_h >= s_h or cur_h < e_h:
                            return True
                    else:
                        return True
        else:
            s_min = _parse_clock_token_to_min(part, bound_kind="single_start")
            e_min = _parse_clock_token_to_min(part, bound_kind="single_end")
            if s_min is not None and e_min is not None:
                if has_exact_min:
                    if s_min <= cur_min <= e_min:
                        return True
                else:
                    if (s_min // 60) == (cur_min // 60):
                        return True
    return False

def reset_posts_file_silent(posts_file):
    """Excelの全テーマシートの全ポストのステータスを『未投稿』に戻し、エラー内容をクリアする（自動ループ・周回用）"""
    if not posts_file or not os.path.exists(posts_file):
        return 0
    try:
        wb = openpyxl.load_workbook(posts_file)
        candidate_sheets = [wb[s] for s in wb.sheetnames if not _is_system_sheet_name(s, wb[s])]
        if not candidate_sheets:
            candidate_sheets = [wb.active]

        reset_count = 0
        for target_ws in candidate_sheets:
            all_rows = list(target_ws.iter_rows(values_only=True))
            header_row_idx = _find_post_header_row_in_sheet(all_rows)
            if not header_row_idx:
                continue

            headers = [str(c.value).strip() if c.value is not None else "" for c in target_ws[header_row_idx]]
            status_col_idx = None
            text_col_idx = None
            err_col_idx = None
            for idx, h in enumerate(headers, start=1):
                if "ステータス" in h:
                    status_col_idx = idx
                if any(k in h for k in ["ポスト文章", "投稿本文", "ツイート文章", "本文", "ポスト内容", "投稿内容"]):
                    text_col_idx = idx
                if any(k in h for k in ["エラー内容", "エラー", "error"]):
                    err_col_idx = idx

            if status_col_idx:
                for row_idx in range(header_row_idx + 1, target_ws.max_row + 1):
                    txt_val = target_ws.cell(row=row_idx, column=text_col_idx).value if text_col_idx else None
                    if txt_val and str(txt_val).strip():
                        target_ws.cell(row=row_idx, column=status_col_idx).value = "未投稿"
                        if err_col_idx:
                            target_ws.cell(row=row_idx, column=err_col_idx).value = ""
                        reset_count += 1
            style_theme_worksheet(target_ws)

        if reset_count > 0:
            wb.save(posts_file)
        wb.close()
        return reset_count
    except Exception as e:
        print(f"[WARN] reset_posts_file_silent エラー: {e}")
        return 0

def perform_stealth_feed_patrol(page, account_name, log_func=None, abort_check=None):
    """
    【提案5: ステルス巡回（ウォーミングアップ閲覧＆人間挙動模倣）】
    新規投稿前に「おすすめ」タイムラインを人間らしくスクロール・閲覧し、マウス移動や滞在ログをMetaサーバーに送信。
    ボット判定・強制ログアウト・BANを強力に回避します。
    """
    if abort_check and abort_check():
        return

    try:
        if log_func:
            log_func(f"[{account_name}] 🕵️‍♂️ 【提案5: ステルス巡回】おすすめタイムラインを閲覧中（人間らしいマウス移動・滞在ログを生成）...")
        time.sleep(random.uniform(1.5, 2.5))
        if abort_check and abort_check():
            return

        # マウスを画面中央付近へ自然に移動
        try:
            page.mouse.move(random.randint(400, 700), random.randint(250, 450))
        except Exception:
            pass

        # 1回目のゆっくりスクロール（下へ350〜550px）
        scroll_y = random.randint(350, 550)
        page.evaluate(f"window.scrollBy({{ top: {scroll_y}, behavior: 'smooth' }})")
        time.sleep(random.uniform(2.0, 3.5))
        if abort_check and abort_check():
            return

        # タイムライン上の投稿付近へマウスホバー（人間の視線移動を模倣）
        try:
            page.mouse.move(random.randint(350, 650), random.randint(300, 600))
        except Exception:
            pass

        # 2回目のゆっくりスクロール（さらに200〜400px）
        scroll_y2 = random.randint(200, 400)
        page.evaluate(f"window.scrollBy({{ top: {scroll_y2}, behavior: 'smooth' }})")
        time.sleep(random.uniform(1.8, 3.0))
        if abort_check and abort_check():
            return

        # 人間が投稿を読み返すように少しだけ上に戻す（-100〜-180px）
        scroll_up = random.randint(100, 180)
        page.evaluate(f"window.scrollBy({{ top: -{scroll_up}, behavior: 'smooth' }})")
        time.sleep(random.uniform(1.2, 2.2))
        if abort_check and abort_check():
            return

        # 一番上に戻して投稿準備
        page.evaluate("window.scrollTo({ top: 0, behavior: 'smooth' })")
        time.sleep(1.2)

        if log_func:
            log_func(f"[{account_name}] 👁️‍🗨️ ステルス巡回完了（正常な閲覧ログ記録済）。投稿フローに移行します。")
    except Exception as e:
        if log_func:
            log_func(f"[INFO] [{account_name}] ステルス巡回スキップ (画面動作優先): {e}")

def clean_account_profile(account_name, profile_dir, reason="警告検知または動作不安定", log_func=None, full_reset=False):
    """
    【機能2: プロファイルキャッシュクリーンアップ】
    自動運用時は手動ログイン済みセッション（Cookies / Local Storage / Preferences）を絶対に消さず、
    キャッシュ（Cache / Code Cache / GPUCache）のみ安全に掃除します。
    full_reset=True の場合（ユーザーによる手動リセットボタン押下時）のみプロファイル全体を削除します。
    """
    import shutil
    import stat

    if log_func:
        log_func(f"[WARN] [{account_name}] 🚨 動作不安定・警告兆候を検知（理由: {reason}）")
        if full_reset:
            log_func(f"[INFO] [{account_name}] 🧹 プロファイルフォルダ ('{profile_dir}') を完全初期化します...")
        else:
            log_func(f"[INFO] [{account_name}] 🧹 ログイン情報を保持したままキャッシュのみ安全に掃除します...")

    def _remove_readonly(func, path, exc_info):
        try:
            os.chmod(path, stat.S_IWRITE)
            func(path)
        except Exception:
            pass

    success = False
    if full_reset:
        for attempt in range(3):
            try:
                if os.path.exists(profile_dir):
                    shutil.rmtree(profile_dir, onerror=_remove_readonly)
                time.sleep(0.5)
                os.makedirs(profile_dir, exist_ok=True)
                success = True
                break
            except Exception:
                time.sleep(1.0)
    else:
        cache_targets = [
            os.path.join(profile_dir, "Default", "Cache"),
            os.path.join(profile_dir, "Default", "Code Cache"),
            os.path.join(profile_dir, "Default", "GPUCache"),
            os.path.join(profile_dir, "ShaderCache"),
            os.path.join(profile_dir, "GrShaderCache"),
        ]
        for ct in cache_targets:
            try:
                if os.path.exists(ct):
                    shutil.rmtree(ct, onerror=_remove_readonly)
            except Exception:
                pass
        success = True

    if success:
        if log_func:
            if full_reset:
                log_func(f"[SUCCESS] [{account_name}] 🧹 プロファイルの完全初期化が完了しました。")
            else:
                log_func(f"[SUCCESS] [{account_name}] 🧹 ログインセッションを保持したままキャッシュをクリーンアップしました。")
        log_execution(f"[{account_name}] プロファイルクリーンアップ完了 (full_reset={full_reset}, 理由: {reason})")
    else:
        if log_func:
            log_func(f"[WARN] [{account_name}] 一部ファイルの排他ロックによりクリーンアップをスキップしました。")

    return success

def parse_topic_candidates(raw_val):
    """
    【機能3: トピック順番ローテーション用】
    カンマ（半角,・全角，）、読点（、）、スラッシュ（/）、縦棒（|）、改行等で区切られた
    複数トピック候補を記述された順番通りにパースしてリスト化
    """
    if not raw_val:
        return []
    tokens = re.split(r'[,，、/|\n]+', str(raw_val))
    cleaned = []
    for tok in tokens:
        clean = tok.strip().lstrip('#').strip()
        if clean and clean.lower() not in ["none", "nan"]:
            # 数字のみ（ID等の誤混入）は除外
            if not re.match(r'^\+?\d+(\.0+)?$', clean):
                if clean not in cleaned:
                    cleaned.append(clean)
    return cleaned


def _get_topic_rotation_state_path(account_name, base_dir=None):
    clean_acc = sanitize_account_folder_name(account_name) or "default"
    root_dir = base_dir or BASE_DIR
    log_dir = os.path.join(root_dir, "log")
    os.makedirs(log_dir, exist_ok=True)
    return os.path.join(log_dir, f"{clean_acc}_topic_rotation_state.json")


def _select_topic_step(raw_topic_source, account_name, scope="reg", base_dir=None, enable_ab_test=True, post_counter=None, log_func=None):
    """
    カンマ区切り（例: ○○,○○,○○）等で指定された複数トピック候補から
    先頭から1件ずつ順番に選択し、再起動後も続きの順番から再開できるよう永続状態を参照する。
    """
    candidates = parse_topic_candidates(raw_topic_source)
    if not candidates:
        return "", None
    if len(candidates) == 1 or not enable_ab_test:
        return candidates[0], None

    state_path = _get_topic_rotation_state_path(account_name, base_dir=base_dir)
    scope_key = str(scope or "reg")
    list_key = "|".join(candidates)

    state = {}
    if os.path.exists(state_path):
        try:
            with open(state_path, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                state = loaded
        except Exception:
            state = {}

    scopes = state.get("scopes") if isinstance(state.get("scopes"), dict) else {}
    scope_map = scopes.get(scope_key) if isinstance(scopes.get(scope_key), dict) else {}
    entry = scope_map.get(list_key) if isinstance(scope_map.get(list_key), dict) else {}

    if "next_idx" in entry:
        try:
            selected_idx = int(entry.get("next_idx") or 0) % len(candidates)
        except Exception:
            selected_idx = 0
    elif post_counter is not None:
        try:
            selected_idx = int(post_counter) % len(candidates)
        except Exception:
            selected_idx = 0
    else:
        selected_idx = 0

    selected = candidates[selected_idx]
    next_idx = (selected_idx + 1) % len(candidates)
    next_topic = candidates[next_idx]

    if log_func:
        cand_str = ", ".join(candidates)
        log_func(
            f"[{account_name}] 🎯 【トピック順番ローテーション】候補 [{cand_str}] から今回「{selected}」({selected_idx + 1}/{len(candidates)}) を順番選択（次回:「{next_topic}」）"
        )

    step_info = {
        "state_path": state_path,
        "scope": scope_key,
        "list_key": list_key,
        "selected_idx": selected_idx,
        "next_idx": next_idx,
        "selected_topic": selected,
        "next_topic": next_topic,
        "total": len(candidates),
    }
    return selected, step_info


def _commit_topic_step(step_info):
    """投稿成功確定後にのみトピック順番カーソルを次の番号へ進めて永続保存する"""
    if not isinstance(step_info, dict) or not step_info.get("state_path"):
        return False
    sp = step_info["state_path"]
    try:
        os.makedirs(os.path.dirname(sp), exist_ok=True)
        state = {}
        if os.path.exists(sp):
            try:
                with open(sp, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, dict):
                    state = loaded
            except Exception:
                state = {}
        scopes = state.get("scopes") if isinstance(state.get("scopes"), dict) else {}
        scope_key = str(step_info.get("scope") or "reg")
        scope_map = scopes.get(scope_key) if isinstance(scopes.get(scope_key), dict) else {}
        list_key = str(step_info.get("list_key") or "")
        if list_key:
            scope_map[list_key] = {
                "next_idx": int(step_info.get("next_idx") or 0),
                "last_topic": str(step_info.get("selected_topic") or ""),
                "next_topic": str(step_info.get("next_topic") or ""),
                "total": int(step_info.get("total") or 1),
                "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
        scopes[scope_key] = scope_map
        state["scopes"] = scopes
        tmp_sp = sp + ".tmp"
        with open(tmp_sp, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)
        os.replace(tmp_sp, sp)
        return True
    except Exception:
        return False


def select_topic_for_post(raw_topic_source, account_name, post_counter=0, enable_ab_test=True, log_func=None, scope=None, base_dir=None):
    """
    【機能3: トピック順番ローテーション】
    エクセルで指定された複数トピック候補（○○,○○,○○ 等）から、投稿ごとに順番に切り替えて適用
    """
    if scope is not None:
        selected, _step = _select_topic_step(
            raw_topic_source,
            account_name,
            scope=scope,
            base_dir=base_dir,
            enable_ab_test=enable_ab_test,
            post_counter=post_counter,
            log_func=log_func,
        )
        return selected

    candidates = parse_topic_candidates(raw_topic_source)
    if not candidates:
        return ""
    if len(candidates) == 1 or not enable_ab_test:
        return candidates[0]

    selected_idx = post_counter % len(candidates)
    selected = candidates[selected_idx]
    next_topic = candidates[(selected_idx + 1) % len(candidates)]
    if log_func:
        cand_str = ", ".join(candidates)
        log_func(f"[{account_name}] 🎯 【トピック順番ローテーション】候補 [{cand_str}] から今回「{selected}」({selected_idx + 1}/{len(candidates)}) を順番選択（次回:「{next_topic}」）")
    return selected

def is_time_in_slot(now_dt, slot_str):
    """
    時間帯文字列（例: '7:00-9:00', '9時～12時', '12時30分〜14時', '21:00-23:30'）
    に現在時刻が含まれるかを分単位で正確に判定
    """
    if not slot_str:
        return False
    if now_dt is None:
        now_dt = datetime.now()
    cur_min = now_dt.hour * 60 + now_dt.minute
    parts = [p.strip() for p in _normalize_time_text(slot_str).replace("、", ",").replace(";", ",").split(",") if p.strip()]
    for part in parts:
        if "-" in part:
            t1_s, t2_s = part.split("-", 1)
            start_min = _parse_clock_token_to_min(t1_s)
            end_min = _parse_clock_token_to_min(t2_s)
            if start_min is not None and end_min is not None:
                if start_min <= end_min:
                    if start_min <= cur_min <= end_min:
                        return True
                else:
                    if cur_min >= start_min or cur_min <= end_min:
                        return True
        else:
            start_min = _parse_clock_token_to_min(part, bound_kind="single_start")
            end_min = _parse_clock_token_to_min(part, bound_kind="single_end")
            if start_min is not None and end_min is not None:
                if start_min <= cur_min <= end_min:
                    return True
    return False


def is_now_within_time_slot(now_dt, slot_str):
    """
    アカウント・テーマ・個別投稿の時間帯判定用
    （空欄 / 0:00-0:00 / 0時～0時 / 0-24 は常にTrue。'〇時～〇時'・'7:00-9:00'・複数範囲カンマ区切りに対応）
    """
    if now_dt is None:
        now_dt = datetime.now()
    if slot_str is None:
        return True
    raw = str(slot_str).strip()
    if not raw or raw.lower() in ["nan", "none", "終日", "24時間", "いつでも", "all"]:
        return True
    parts = [p.strip() for p in _normalize_time_text(raw).replace("、", ",").replace(";", ",").split(",") if p.strip()]
    if not parts:
        return True
    for part in parts:
        norm_p = part.replace(" ", "")
        if norm_p in ["0:00-0:00", "0-24", "0:00-24:00", "0-0", "0時-0時", "0時-24時", "終日", "24時間"]:
            return True
        if is_time_in_slot(now_dt, part):
            return True
    return False


_WEEKDAY_TOKEN_MAP = {
    "月": 0, "月曜": 0, "月曜日": 0, "mon": 0, "monday": 0,
    "火": 1, "火曜": 1, "火曜日": 1, "tue": 1, "tues": 1, "tuesday": 1,
    "水": 2, "水曜": 2, "水曜日": 2, "wed": 2, "wednesday": 2,
    "木": 3, "木曜": 3, "木曜日": 3, "thu": 3, "thur": 3, "thurs": 3, "thursday": 3,
    "金": 4, "金曜": 4, "金曜日": 4, "fri": 4, "friday": 4,
    "土": 5, "土曜": 5, "土曜日": 5, "sat": 5, "saturday": 5,
    "日": 6, "日曜": 6, "日曜日": 6, "sun": 6, "sunday": 6,
}


def is_now_within_weekdays(now_dt, weekday_str):
    """
    テーマ・個別投稿の曜日判定用。
    例: 空欄 / '毎日' / '全日' / 'all' -> True,
        '月', '月～木', '月～金', '月,木,金', '平日', '土日', '月水金', 'Mon,Wed,Fri' 等に対応
    """
    if now_dt is None:
        now_dt = datetime.now()
    if weekday_str is None:
        return True
    raw = unicodedata.normalize("NFKC", str(weekday_str)).strip()
    norm_all = raw.lower().replace(" ", "").replace("　", "")
    if not norm_all or norm_all in ["nan", "none", "毎日", "全日", "すべて", "全て", "全曜日", "all", "everyday", "指定なし"]:
        return True

    # 余分な語句（「毎週」「のみ」「だけ」）を除去し、範囲記号前後の空白を正規化してから分割
    cleaned = re.sub(r'(?:毎週|曜日指定|のみ|だけ)', '', raw)
    cleaned = re.sub(r'\s*(?:[〜～~ー−―‐–—\-]|から|\bto\b)\s*', '-', cleaned, flags=re.IGNORECASE)

    allowed_days = set()
    tokens = [t.strip() for t in re.split(r'[,，、/;；\s　・&＆+]+', cleaned) if t.strip()]
    for tok in tokens:
        tl = tok.lower()
        if tl in ["毎日", "全日", "すべて", "全て", "all", "everyday"]:
            return True
        if tl in ["平日", "weekdays", "weekday"]:
            allowed_days.update([0, 1, 2, 3, 4])
            continue
        if tl in ["土日", "週末", "土日祝", "weekend", "weekends"]:
            allowed_days.update([5, 6])
            continue

        if "-" in tl:
            parts = tl.split("-", 1)
            d1 = _WEEKDAY_TOKEN_MAP.get(parts[0].strip())
            d2 = _WEEKDAY_TOKEN_MAP.get(parts[1].strip())
            if d1 is not None and d2 is not None:
                cur = d1
                for _ in range(7):
                    allowed_days.add(cur)
                    if cur == d2:
                        break
                    cur = (cur + 1) % 7
                continue

        if tl in _WEEKDAY_TOKEN_MAP:
            allowed_days.add(_WEEKDAY_TOKEN_MAP[tl])
            continue

        # 「月水金」「土日」「月木金」など連続した漢字表記に対応
        if tl and all(ch in "月火水木金土日" for ch in tl):
            for ch in tl:
                allowed_days.add(_WEEKDAY_TOKEN_MAP[ch])

    if not allowed_days:
        return True
    return now_dt.weekday() in allowed_days


def _normalize_theme_key(theme_name):
    return str(theme_name or "").strip().lower()


_STANDARD_EXCEL_RGBS = {
    "", "00000000", "FFFFFFFF", "FFF8FAFC", "FFF1F5F9", "FFEFF6FF",
    "FFDBEAFE", "FFF0F9FF", "FF1E3A8A", "FF1E293B", "FF0F766E",
    "FFDCFCE7", "FFFEF3C7", "FFFEE2E2", "FF312E81", "FF0F172A",
}


def _is_standard_or_empty_fill(cell):
    fill = getattr(cell, "fill", None)
    if not fill or not getattr(fill, "fill_type", None):
        return True
    fg = getattr(fill, "fgColor", None)
    sc = getattr(fill, "start_color", None)
    c_type = getattr(fg, "type", None) or getattr(sc, "type", None)
    if c_type == "theme":
        return False
    rgb = str(getattr(fg, "rgb", None) or getattr(sc, "rgb", None) or "").upper()
    return rgb in _STANDARD_EXCEL_RGBS


def style_theme_worksheet(ws):
    """テーマシートを見やすく視認性高く整形し、セル削除・行削除でも色と罫線が消えないよう事前書式・条件付き書式を適用"""
    try:
        from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
        from openpyxl.utils import get_column_letter
        from openpyxl.formatting.rule import CellIsRule
    except Exception:
        return

    try:
        all_rows = list(ws.iter_rows(values_only=True))
        hdr_idx = _find_post_header_row_in_sheet(all_rows) or 4
        max_col = max(10, ws.max_column or 10)

        try:
            ws.views.sheetView[0].showGridLines = True
        except Exception:
            pass
        ws.freeze_panes = f"A{hdr_idx + 1}"

        thin_data = Side(style="thin", color="CBD5E1")
        thin_meta = Side(style="thin", color="60A5FA")
        thin_hdr = Side(style="thin", color="334155")
        border_data = Border(left=thin_data, right=thin_data, top=thin_data, bottom=thin_data)
        border_meta = Border(left=thin_meta, right=thin_meta, top=thin_meta, bottom=thin_meta)
        border_hdr = Border(left=thin_hdr, right=thin_hdr, top=thin_hdr, bottom=thin_hdr)

        fill_meta_hdr = PatternFill("solid", start_color="1E3A8A", end_color="1E3A8A")
        fill_meta_val = PatternFill("solid", start_color="DBEAFE", end_color="DBEAFE")
        fill_meta_memo = PatternFill("solid", start_color="EFF6FF", end_color="EFF6FF")
        fill_post_hdr = PatternFill("solid", start_color="0F766E", end_color="0F766E")
        fill_id_col = PatternFill("solid", start_color="F1F5F9", end_color="F1F5F9")
        fill_sched_col = PatternFill("solid", start_color="F0F9FF", end_color="F0F9FF")
        fill_odd = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")
        fill_even = PatternFill("solid", start_color="F8FAFC", end_color="F8FAFC")
        fill_green = PatternFill("solid", start_color="DCFCE7", end_color="DCFCE7")
        fill_amber = PatternFill("solid", start_color="FEF3C7", end_color="FEF3C7")
        fill_red = PatternFill("solid", start_color="FEE2E2", end_color="FEE2E2")
        fill_clear = PatternFill(fill_type=None)

        font_hdr = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        font_meta_val = Font(name="Meiryo UI", size=10, bold=True, color="1E3A8A")
        font_meta_memo = Font(name="Meiryo UI", size=9, bold=False, color="334155")
        font_body = Font(name="Meiryo UI", size=10, bold=False, color="0F172A")
        font_id = Font(name="Meiryo UI", size=10, bold=True, color="475569")
        font_green = Font(name="Meiryo UI", size=10, bold=True, color="166534")
        font_amber = Font(name="Meiryo UI", size=10, bold=True, color="92400E")
        font_red = Font(name="Meiryo UI", size=10, bold=True, color="991B1B")

        align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        align_left_ctr = Alignment(horizontal="left", vertical="center", wrap_text=True)
        align_left_top = Alignment(horizontal="left", vertical="top", wrap_text=True)

        # 1. 上部テーマ設定ブロック (1〜2行目) + 余白行 (3行目)
        meta_col_count = 6
        status_meta_col = None
        if hdr_idx >= 4:
            for c_m in range(1, max_col + 1):
                if ws.cell(row=1, column=c_m).value is not None:
                    meta_col_count = max(meta_col_count, c_m)
            ws.row_dimensions[1].height = 26
            ws.row_dimensions[2].height = 36
            ws.row_dimensions[3].height = 12
            for c_m in range(1, meta_col_count + 1):
                c1 = ws.cell(row=1, column=c_m)
                c1_txt = str(c1.value or "").strip()
                is_memo_col = ("メモ" in c1_txt or "備考" in c1_txt)
                if "有効" in c1_txt or "状態" in c1_txt:
                    status_meta_col = c_m
                if "モード" in c1_txt:
                    try:
                        from openpyxl.comments import Comment
                        c1.comment = Comment(
                            "【投稿モード】数字だけでもOK\n"
                            "0 (または 0: 上から順) : シートの上から順番に投稿\n"
                            "1 (または 1: ランダム) : 未投稿からランダムに投稿",
                            "ThreadsAutoPoster"
                        )
                    except Exception:
                        pass
                if _is_standard_or_empty_fill(c1):
                    c1.fill = fill_meta_hdr
                c1.font = font_hdr
                c1.border = border_hdr
                c1.alignment = align_center

                c2 = ws.cell(row=2, column=c_m)
                c2_val = str(c2.value or "").strip()
                if c_m == status_meta_col:
                    is_off = c2_val in ["無効", "停止", "OFF", "off", "0", "false"]
                    if _is_standard_or_empty_fill(c2):
                        c2.fill = fill_red if is_off else fill_green
                    c2.font = font_red if is_off else font_green
                    c2.alignment = align_center
                else:
                    if _is_standard_or_empty_fill(c2):
                        c2.fill = fill_meta_memo if is_memo_col else fill_meta_val
                    c2.font = font_meta_memo if is_memo_col else font_meta_val
                    c2.alignment = align_left_ctr if is_memo_col else align_center
                c2.border = border_meta

                c3 = ws.cell(row=3, column=c_m)
                if c3.value in (None, "") and _is_standard_or_empty_fill(c3):
                    c3.fill = fill_clear
                    c3.border = Border()

        # 2. 投稿テーブルヘッダー (hdr_idx 行)
        post_col_count = max(10, max((c for c in range(1, max_col + 1) if ws.cell(row=hdr_idx, column=c).value is not None), default=10))
        ws.row_dimensions[hdr_idx].height = 28
        col_roles = {}
        for c_h in range(1, post_col_count + 1):
            ch = ws.cell(row=hdr_idx, column=c_h)
            h_txt = str(ch.value or "").strip()
            nh = re.sub(r'[\s　_\-:=]+', '', h_txt.lower())
            if nh in ["id", "uid"]:
                col_roles[c_h] = "id"
            elif any(k in nh for k in ["ポスト文章", "投稿本文", "ツイート文章", "posttext", "投稿文章", "ポスト本文", "ポスト内容", "投稿内容", "本文"]):
                col_roles[c_h] = "text"
            elif any(k in nh for k in ["コミュニティ", "トピック", "タグ", "topic"]):
                col_roles[c_h] = "topic"
            elif any(k in nh for k in ["画像", "image", "media"]):
                col_roles[c_h] = "image"
            elif any(k in nh for k in ["投稿時間", "投稿時刻", "投稿時間帯", "実行時間", "時間帯", "配信時間", "timeslot", "時間枠"]) and "完了" not in nh and "最終" not in nh:
                col_roles[c_h] = "time_slot"
                try:
                    from openpyxl.comments import Comment
                    ch.comment = Comment(
                        "【各ポストの投稿時間指定（上の「実行時間」より優先）】\n"
                        "例: 7～10 / 9時～12時 / 18:00-22:00 / 終日\n"
                        "空欄の場合はシート上部の「実行時間」設定に従います。\n"
                        "（※上の実行時間が「12:00-15:00」でも、ここが「18～21」なら18～21時に投稿されます）",
                        "ThreadsAutoPoster"
                    )
                except Exception:
                    pass
            elif any(k in nh for k in ["曜日", "weekday"]):
                col_roles[c_h] = "weekdays"
                try:
                    from openpyxl.comments import Comment
                    ch.comment = Comment(
                        "【各ポストの曜日指定（上の「曜日」より優先）】\n"
                        "例: 月 / 月～木 / 月～金 / 月,木,金\n"
                        "空欄の場合はシート上部の「曜日」設定に従います。\n"
                        "（※上の曜日が「火」でも、ここが「水」なら水曜日に投稿されます）",
                        "ThreadsAutoPoster"
                    )
                except Exception:
                    pass
            elif any(k in nh for k in ["削除時間", "自動削除", "削除タイマー", "削除まで", "deleteafter", "deletetime", "deletedelay", "autodelete"]) and not any(ex in nh for ex in ["済", "完了", "日時"]):
                col_roles[c_h] = "delete_after"
                try:
                    from openpyxl.comments import Comment
                    ch.comment = Comment(
                        "【各ポストの自動削除時間指定（指定時間後に自動削除）】\n"
                        "例: 30～60 / 30分～60分 / 1～3時間 / 10～30秒 / 45\n"
                        "投稿完了後、指定範囲からランダムに選んだ時間経過するとThreads上から自動削除します。\n"
                        "（※単位を省略すると「分」になります。空欄・0の場合は削除せず残します）",
                        "ThreadsAutoPoster"
                    )
                except Exception:
                    pass
            elif any(k in nh for k in ["ステータス", "status", "状態"]):
                col_roles[c_h] = "status"
            elif any(k in nh for k in ["完了日時", "投稿完了"]):
                col_roles[c_h] = "finish_time"
            elif any(k in nh for k in ["エラー", "error"]):
                col_roles[c_h] = "error"
            else:
                col_roles[c_h] = "other"

            if _is_standard_or_empty_fill(ch):
                ch.fill = fill_post_hdr
            ch.font = font_hdr
            ch.border = border_hdr
            ch.alignment = align_center

        # 3. 列幅の設定（文字切れ防止）
        width_by_role = {
            "id": 16,
            "text": 56,
            "topic": 26,
            "image": 26,
            "time_slot": 18,
            "weekdays": 18,
            "delete_after": 18,
            "status": 16,
            "finish_time": 24,
            "error": 30,
            "other": 18,
        }
        for c_w in range(1, max(post_col_count, meta_col_count) + 1):
            role = col_roles.get(c_w, "other")
            w = width_by_role.get(role, 18)
            if hdr_idx >= 4 and c_w <= meta_col_count:
                m_lbl = str(ws.cell(row=1, column=c_w).value or "").strip()
                if "メモ" in m_lbl or "備考" in m_lbl:
                    w = max(w, 38)
                elif "モード" in m_lbl:
                    w = max(w, 24)
                elif "間隔" in m_lbl:
                    w = max(w, 24)
                elif "実行時間" in m_lbl:
                    w = max(w, 16)
            ws.column_dimensions[get_column_letter(c_w)].width = w

        # 4. データ行（+ 将来の追加・行削除用バッファ行まで事前配色＆罫線付与）
        last_real_row = hdr_idx
        for r_scan in range(hdr_idx + 1, ws.max_row + 1):
            if any(ws.cell(row=r_scan, column=c_s).value not in (None, "") for c_s in range(1, post_col_count + 1)):
                last_real_row = r_scan
        end_row = max(last_real_row + 60, hdr_idx + 120)
        status_col = next((c for c, r in col_roles.items() if r == "status"), None)
        text_col = next((c for c, r in col_roles.items() if r == "text"), None)
        err_col = next((c for c, r in col_roles.items() if r == "error"), None)

        for r_idx in range(hdr_idx + 1, end_row + 1):
            is_even = ((r_idx - hdr_idx) % 2 == 0)
            row_fill = fill_even if is_even else fill_odd
            has_content = False
            max_lines = 1

            for c_idx in range(1, post_col_count + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                val_s = "" if cell.value is None else str(cell.value).strip()
                if val_s:
                    has_content = True
                role = col_roles.get(c_idx, "other")

                cell.border = border_data
                if role in ("time_slot", "weekdays", "delete_after"):
                    cell.number_format = "@"
                if role in ("id", "time_slot", "weekdays", "delete_after", "status"):
                    cell.alignment = align_center
                elif role in ("text", "error"):
                    cell.alignment = align_left_top
                else:
                    cell.alignment = align_left_ctr

                if c_idx == status_col and val_s:
                    if "完了" in val_s or "削除済" in val_s:
                        if _is_standard_or_empty_fill(cell):
                            cell.fill = fill_green
                        cell.font = font_green
                    elif "エラー" in val_s:
                        if _is_standard_or_empty_fill(cell):
                            cell.fill = fill_red
                        cell.font = font_red
                    elif "未投稿" in val_s:
                        if _is_standard_or_empty_fill(cell):
                            cell.fill = fill_amber
                        cell.font = font_amber
                    else:
                        if _is_standard_or_empty_fill(cell):
                            cell.fill = row_fill
                        cell.font = font_body
                else:
                    target_fill = row_fill
                    target_font = font_body
                    if role == "id":
                        target_fill = fill_id_col
                        target_font = font_id
                    elif role in ("time_slot", "weekdays", "delete_after"):
                        target_fill = fill_sched_col
                    if _is_standard_or_empty_fill(cell):
                        cell.fill = target_fill
                    cell.font = target_font

                if val_s and c_idx in (text_col, err_col):
                    wrap_chars = 36 if c_idx == text_col else 24
                    line_cnt = sum(max(1, (len(seg) + wrap_chars - 1) // wrap_chars) for seg in val_s.split("\n"))
                    max_lines = max(max_lines, line_cnt)

            if has_content:
                ws.row_dimensions[r_idx].height = max(36, min(140, max_lines * 18 + 12))
            else:
                ws.row_dimensions[r_idx].height = 24

        # 5. Excelネイティブ条件付き書式（Excel上で文字削除・編集・新規追記しても色が消えない保護）
        try:
            ws.conditional_formatting._cf_rules.clear()
        except Exception:
            pass
        if status_col:
            s_col_ltr = get_column_letter(status_col)
            s_rng = f"{s_col_ltr}{hdr_idx + 1}:{s_col_ltr}{max(end_row + 200, 500)}"
            ws.conditional_formatting.add(s_rng, CellIsRule(operator="equal", formula=['"投稿完了"'], fill=fill_green, font=font_green))
            ws.conditional_formatting.add(s_rng, CellIsRule(operator="equal", formula=['"投稿完了(削除済)"'], fill=fill_green, font=font_green))
            ws.conditional_formatting.add(s_rng, CellIsRule(operator="equal", formula=['"未投稿"'], fill=fill_amber, font=font_amber))
            ws.conditional_formatting.add(s_rng, CellIsRule(operator="equal", formula=['"エラー"'], fill=fill_red, font=font_red))
        if status_meta_col and hdr_idx >= 4:
            m_col_ltr = get_column_letter(status_meta_col)
            m_rng = f"{m_col_ltr}2"
            ws.conditional_formatting.add(m_rng, CellIsRule(operator="equal", formula=['"有効"'], fill=fill_green, font=font_green))
            ws.conditional_formatting.add(m_rng, CellIsRule(operator="equal", formula=['"無効"'], fill=fill_red, font=font_red))
    except Exception:
        pass


def style_daily_worksheet(ws):
    """「日常ポスト」シートを見やすく配色＆列幅・条件付き書式整形"""
    try:
        from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
        from openpyxl.utils import get_column_letter
        from openpyxl.formatting.rule import CellIsRule
    except Exception:
        return

    try:
        try:
            ws.views.sheetView[0].showGridLines = True
        except Exception:
            pass
        ws.freeze_panes = "A2"

        thin_data = Side(style="thin", color="CBD5E1")
        thin_hdr = Side(style="thin", color="312E81")
        border_data = Border(left=thin_data, right=thin_data, top=thin_data, bottom=thin_data)
        border_hdr = Border(left=thin_hdr, right=thin_hdr, top=thin_hdr, bottom=thin_hdr)

        fill_hdr = PatternFill("solid", start_color="312E81", end_color="312E81")
        fill_odd = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")
        fill_even = PatternFill("solid", start_color="F8FAFC", end_color="F8FAFC")
        fill_green = PatternFill("solid", start_color="DCFCE7", end_color="DCFCE7")
        fill_red = PatternFill("solid", start_color="FEE2E2", end_color="FEE2E2")

        font_hdr = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        font_body = Font(name="Meiryo UI", size=10, bold=False, color="0F172A")
        font_green = Font(name="Meiryo UI", size=10, bold=True, color="166534")
        font_red = Font(name="Meiryo UI", size=10, bold=True, color="991B1B")

        align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
        align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

        max_c = max(6, max((c for c in range(1, max(ws.max_column, 7) + 1) if ws.cell(1, c).value is not None), default=6))
        ws.row_dimensions[1].height = 26
        enabled_col = None
        for c in range(1, max_c + 1):
            ch = ws.cell(row=1, column=c)
            h_txt = str(ch.value or "").strip()
            if _is_standard_or_empty_fill(ch):
                ch.fill = fill_hdr
            ch.font = font_hdr
            ch.border = border_hdr
            ch.alignment = align_center

            w = 16
            if "枠" in h_txt:
                w = 14
            elif "時間" in h_txt and "最終" not in h_txt:
                w = 16
            elif "文章" in h_txt or "本文" in h_txt:
                w = 58
            elif "トピック" in h_txt or "コミュニティ" in h_txt:
                w = 28
            elif "有効" in h_txt:
                w = 14
                enabled_col = c
            elif "最終" in h_txt:
                w = 20
            ws.column_dimensions[get_column_letter(c)].width = w

        last_real_r = 1
        for r_scan in range(2, ws.max_row + 1):
            if any(ws.cell(row=r_scan, column=c_s).value not in (None, "") for c_s in range(1, max_c + 1)):
                last_real_r = r_scan
        end_r = max(last_real_r + 30, 80)
        for r in range(2, end_r + 1):
            row_fill = fill_even if (r % 2 == 0) else fill_odd
            has_val = False
            for c in range(1, max_c + 1):
                cell = ws.cell(row=r, column=c)
                v = "" if cell.value is None else str(cell.value).strip()
                if v:
                    has_val = True
                cell.border = border_data
                h_txt = str(ws.cell(row=1, column=c).value or "").strip()
                cell.alignment = align_left if ("文章" in h_txt or "トピック" in h_txt or "コミュニティ" in h_txt) else align_center
                if c == enabled_col and v:
                    is_off = v in ["無効", "停止", "OFF", "off", "0", "false"]
                    if _is_standard_or_empty_fill(cell):
                        cell.fill = fill_red if is_off else fill_green
                    cell.font = font_red if is_off else font_green
                else:
                    if _is_standard_or_empty_fill(cell):
                        cell.fill = row_fill
                    cell.font = font_body
            ws.row_dimensions[r].height = 36 if has_val else 24

        try:
            ws.conditional_formatting._cf_rules.clear()
        except Exception:
            pass
        if enabled_col:
            e_ltr = get_column_letter(enabled_col)
            e_rng = f"{e_ltr}2:{e_ltr}{max(end_r + 100, 300)}"
            ws.conditional_formatting.add(e_rng, CellIsRule(operator="equal", formula=['"有効"'], fill=fill_green, font=font_green))
            ws.conditional_formatting.add(e_rng, CellIsRule(operator="equal", formula=['"無効"'], fill=fill_red, font=font_red))
    except Exception:
        pass


def _sanitize_excel_sheet_name(name):
    cleaned = re.sub(r'[\\/?*\[\]:]+', "_", str(name or "").strip())
    cleaned = cleaned.strip("' ")
    if not cleaned:
        cleaned = "基本"
    return cleaned[:31]


def _post_sheet_header_row():
    return ["ID", "ポスト文章", "投稿時間", "曜日", "削除時間", "コミュニティまたはトピック", "画像ファイルパス", "ステータス", "投稿完了日時", "エラー内容"]


def _init_theme_sheet_rows(ws, time_slot="0:00-0:00", weekdays="毎日", interval="120〜360分", post_mode=1, status="有効", memo=""):
    """テーマシートの上部メタ設定行(1-2行目)・空行(3行目)・投稿テーブルヘッダー(4行目)を構築し見やすく色付け"""
    stat_val = "無効" if str(status).strip() in ["無効", "停止", "OFF", "off", "0", "false"] else "有効"
    _, _, norm_iv = parse_interval_range(interval)
    iv_val = norm_iv or (str(interval or "").strip()) or "120〜360分"
    _, mode_str = parse_post_mode(post_mode, default=1)
    ws.append(["実行時間", "曜日", "ポスト間隔", "投稿モード", "有効/無効", "メモ"])
    ws.append([(time_slot or "0:00-0:00").strip(), (weekdays or "毎日").strip(), iv_val, mode_str, stat_val, (memo or "").strip()])
    ws.append([""])
    ws.append(_post_sheet_header_row())
    style_theme_worksheet(ws)


def _write_sheet_theme_meta(ws, time_slot="0:00-0:00", weekdays="毎日", interval="120〜360分", post_mode=1, status="有効", memo=""):
    """テーマ別シート上部のメタ設定行（実行時間・曜日・ポスト間隔・投稿モード・有効/無効・メモ）を更新/作成し書式保持"""
    all_rows = list(ws.iter_rows(values_only=True))
    hdr_idx = _find_post_header_row_in_sheet(all_rows)
    stat_val = "無効" if str(status).strip() in ["無効", "停止", "OFF", "off", "0", "false"] else "有効"
    _, _, norm_iv = parse_interval_range(interval)
    iv_val = norm_iv or (str(interval or "").strip()) or "120〜360分"
    _, mode_str = parse_post_mode(post_mode, default=1)

    if ws.max_row == 0 or (hdr_idx is None and all(all(c is None or str(c).strip() == "" for c in r) for r in all_rows)):
        if ws.max_row > 0:
            ws.delete_rows(1, ws.max_row)
        _init_theme_sheet_rows(ws, time_slot=time_slot, weekdays=weekdays, interval=iv_val, post_mode=mode_str, status=stat_val, memo=memo)
        return

    if hdr_idx is None or hdr_idx <= 2:
        if not _is_legacy_flat_post_sheet_name(ws.title):
            ws.insert_rows(1, 3)
            ws.cell(row=1, column=1).value = "実行時間"
            ws.cell(row=1, column=2).value = "曜日"
            ws.cell(row=1, column=3).value = "ポスト間隔"
            ws.cell(row=1, column=4).value = "投稿モード"
            ws.cell(row=1, column=5).value = "有効/無効"
            ws.cell(row=1, column=6).value = "メモ"
            ws.cell(row=2, column=1).value = (time_slot or "0:00-0:00").strip()
            ws.cell(row=2, column=2).value = (weekdays or "毎日").strip()
            ws.cell(row=2, column=3).value = iv_val
            ws.cell(row=2, column=4).value = mode_str
            ws.cell(row=2, column=5).value = stat_val
            ws.cell(row=2, column=6).value = (memo or "").strip()
        style_theme_worksheet(ws)
        return

    # 既存のメタ設定行を6列構成（実行時間 / 曜日 / ポスト間隔 / 投稿モード / 有効/無効 / メモ）に統一（下部テーブルは保持）
    max_meta_c = max(ws.max_column, 6)
    for c_clr in range(1, max_meta_c + 1):
        ws.cell(row=1, column=c_clr).value = None
        ws.cell(row=2, column=c_clr).value = None
    ws.cell(row=1, column=1).value = "実行時間"
    ws.cell(row=1, column=2).value = "曜日"
    ws.cell(row=1, column=3).value = "ポスト間隔"
    ws.cell(row=1, column=4).value = "投稿モード"
    ws.cell(row=1, column=5).value = "有効/無効"
    ws.cell(row=1, column=6).value = "メモ"
    ws.cell(row=2, column=1).value = (time_slot or "0:00-0:00").strip()
    ws.cell(row=2, column=2).value = (weekdays or "毎日").strip()
    ws.cell(row=2, column=3).value = iv_val
    ws.cell(row=2, column=4).value = mode_str
    ws.cell(row=2, column=5).value = stat_val
    ws.cell(row=2, column=6).value = (memo or "").strip()
    style_theme_worksheet(ws)


def _find_theme_sheet_in_wb(wb, theme_name="", create_if_missing=False, default_meta=None):
    clean_theme = str(theme_name or "").strip()
    target_key = _normalize_theme_key(clean_theme)
    safe_key = _normalize_theme_key(_sanitize_excel_sheet_name(clean_theme))

    if clean_theme:
        for sname in wb.sheetnames:
            if _is_system_sheet_name(sname, wb[sname]):
                continue
            sk = _normalize_theme_key(sname)
            if sk == target_key or sk == safe_key:
                return wb[sname]

    if create_if_missing and clean_theme:
        safe_title = _sanitize_excel_sheet_name(clean_theme)
        # 既定シート構成（テーマ別シート群 -> 日常ポスト）に並べる
        insert_idx = len(wb.sheetnames)
        for idx_s, sname in enumerate(wb.sheetnames):
            if _is_daily_greeting_sheet(sname, wb[sname]) or any(k in sname.lower() for k in ["設計", "テーマ設定"]):
                insert_idx = idx_s
                break
        ws = wb.create_sheet(title=safe_title, index=insert_idx)
        dm = default_meta or {}
        _init_theme_sheet_rows(
            ws,
            time_slot=dm.get("time_slot", "0:00-0:00"),
            weekdays=dm.get("weekdays", "毎日"),
            interval=dm.get("interval_str", dm.get("interval", "120〜360分")),
            post_mode=dm.get("post_mode", dm.get("mode", 1)),
            status=dm.get("status", "有効"),
            memo=dm.get("memo", ""),
        )
        return ws

    for sname in wb.sheetnames:
        if not _is_system_sheet_name(sname, wb[sname]):
            return wb[sname]
    return wb.active


def _find_post_sheet_in_wb(wb, create_if_missing=False, theme_name=None):
    if theme_name:
        return _find_theme_sheet_in_wb(wb, theme_name=theme_name, create_if_missing=create_if_missing)
    for sname in wb.sheetnames:
        if not _is_system_sheet_name(sname, wb[sname]) and not _is_legacy_flat_post_sheet_name(sname):
            return wb[sname]
    for sname in wb.sheetnames:
        if not _is_system_sheet_name(sname, wb[sname]):
            return wb[sname]
    if create_if_missing:
        return _find_theme_sheet_in_wb(wb, theme_name="基本", create_if_missing=True)
    return wb.active


def _ensure_post_time_column_next_to_text(ws):
    """投稿一覧テーブルの『ポスト文章』の右隣に『投稿時間』列、さらにその右隣に『曜日』列を配置（既存シートの値も自動移行）"""
    try:
        all_rows = list(ws.iter_rows(values_only=True))
        hdr_idx = _find_post_header_row_in_sheet(all_rows)
        if not hdr_idx:
            return False

        changed = False
        max_c = max(ws.max_column or 1, 9)
        headers = [str(ws.cell(row=hdr_idx, column=c).value or "").strip() for c in range(1, max_c + 1)]
        norm_headers = [re.sub(r'[\s　_\-:=]+', '', h.lower()) for h in headers]

        text_col = next(
            (i + 1 for i, nh in enumerate(norm_headers)
             if any(k in nh for k in ["ポスト文章", "投稿本文", "ツイート文章", "posttext", "投稿文章", "ポスト本文", "ポスト内容", "投稿内容", "本文"])),
            None,
        )
        if not text_col:
            return False

        # 1. 『投稿時間』列を text_col + 1 に配置
        target_col = text_col + 1
        right_norm = norm_headers[target_col - 1] if target_col - 1 < len(norm_headers) else ""
        if right_norm in ["投稿時間", "投稿時刻", "投稿時間帯"]:
            if headers[target_col - 1] != "投稿時間":
                ws.cell(row=hdr_idx, column=target_col).value = "投稿時間"
                changed = True
        else:
            old_time_col = next(
                (i + 1 for i, nh in enumerate(norm_headers)
                 if any(k in nh for k in ["投稿時間", "投稿時刻", "投稿時間帯", "実行時間", "時間帯", "配信時間", "timeslot", "時間枠"])
                 and not any(ex in nh for ex in ["完了", "最終", "実行ログ", "posted"])),
                None,
            )
            last_post_col = max((i + 1 for i, h in enumerate(headers) if h), default=target_col - 1)
            last_data_row = hdr_idx
            for r_scan in range(hdr_idx + 1, ws.max_row + 1):
                if any(ws.cell(row=r_scan, column=c_s).value not in (None, "") for c_s in range(1, max(last_post_col, old_time_col or 1) + 1)):
                    last_data_row = r_scan

            if old_time_col == target_col:
                ws.cell(row=hdr_idx, column=target_col).value = "投稿時間"
            elif old_time_col is not None and old_time_col > target_col:
                for r in range(hdr_idx, last_data_row + 1):
                    time_val = ws.cell(row=r, column=old_time_col).value
                    for c in range(old_time_col - 1, target_col - 1, -1):
                        ws.cell(row=r, column=c + 1).value = ws.cell(row=r, column=c).value
                    ws.cell(row=r, column=target_col).value = "投稿時間" if r == hdr_idx else time_val
            elif old_time_col is not None and old_time_col < text_col:
                for r in range(hdr_idx, last_data_row + 1):
                    time_val = ws.cell(row=r, column=old_time_col).value
                    for c in range(old_time_col, text_col):
                        ws.cell(row=r, column=c).value = ws.cell(row=r, column=c + 1).value
                    ws.cell(row=r, column=text_col).value = "投稿時間" if r == hdr_idx else time_val
            else:
                for r in range(hdr_idx, last_data_row + 1):
                    for c in range(last_post_col, target_col - 1, -1):
                        ws.cell(row=r, column=c + 1).value = ws.cell(row=r, column=c).value
                    ws.cell(row=r, column=target_col).value = "投稿時間" if r == hdr_idx else ""
            changed = True

        # 2. 『曜日』列を text_col + 2（『投稿時間』のすぐ右）に配置
        max_c2 = max(ws.max_column or 1, 10)
        headers2 = [str(ws.cell(row=hdr_idx, column=c).value or "").strip() for c in range(1, max_c2 + 1)]
        norm_headers2 = [re.sub(r'[\s　_\-:=]+', '', h.lower()) for h in headers2]
        text_col2 = next(
            (i + 1 for i, nh in enumerate(norm_headers2)
             if any(k in nh for k in ["ポスト文章", "投稿本文", "ツイート文章", "posttext", "投稿文章", "ポスト本文", "ポスト内容", "投稿内容", "本文"])),
            text_col,
        )
        wd_target_col = text_col2 + 2
        wd_right_norm = norm_headers2[wd_target_col - 1] if wd_target_col - 1 < len(norm_headers2) else ""
        if wd_right_norm in ["曜日", "対象曜日", "weekday", "weekdays"]:
            if headers2[wd_target_col - 1] != "曜日":
                ws.cell(row=hdr_idx, column=wd_target_col).value = "曜日"
                changed = True
        else:
            old_wd_col = next(
                (i + 1 for i, nh in enumerate(norm_headers2)
                 if any(k in nh for k in ["曜日", "weekday", "weekdays"])),
                None,
            )
            last_post_col2 = max((i + 1 for i, h in enumerate(headers2) if h), default=wd_target_col - 1)
            last_data_row2 = hdr_idx
            for r_scan in range(hdr_idx + 1, ws.max_row + 1):
                if any(ws.cell(row=r_scan, column=c_s).value not in (None, "") for c_s in range(1, max(last_post_col2, old_wd_col or 1) + 1)):
                    last_data_row2 = r_scan

            if old_wd_col == wd_target_col:
                ws.cell(row=hdr_idx, column=wd_target_col).value = "曜日"
            elif old_wd_col is not None and old_wd_col > wd_target_col:
                for r in range(hdr_idx, last_data_row2 + 1):
                    wd_val = ws.cell(row=r, column=old_wd_col).value
                    for c in range(old_wd_col - 1, wd_target_col - 1, -1):
                        ws.cell(row=r, column=c + 1).value = ws.cell(row=r, column=c).value
                    ws.cell(row=r, column=wd_target_col).value = "曜日" if r == hdr_idx else wd_val
            elif old_wd_col is not None and old_wd_col < wd_target_col:
                # text_col2 + 1 が「投稿時間」なので、old_wd_col < text_col2 の場合は左に詰めて text_col2 + 1 へ移動
                dest_col = wd_target_col - 1
                for r in range(hdr_idx, last_data_row2 + 1):
                    wd_val = ws.cell(row=r, column=old_wd_col).value
                    for c in range(old_wd_col, dest_col):
                        ws.cell(row=r, column=c).value = ws.cell(row=r, column=c + 1).value
                    ws.cell(row=r, column=dest_col).value = "曜日" if r == hdr_idx else wd_val
            else:
                for r in range(hdr_idx, last_data_row2 + 1):
                    for c in range(last_post_col2, wd_target_col - 1, -1):
                        ws.cell(row=r, column=c + 1).value = ws.cell(row=r, column=c).value
                    ws.cell(row=r, column=wd_target_col).value = "曜日" if r == hdr_idx else ""
            changed = True

        # 3. 『削除時間』列を text_col + 3（『曜日』のすぐ右）に配置
        max_c3 = max(ws.max_column or 1, 11)
        headers3 = [str(ws.cell(row=hdr_idx, column=c).value or "").strip() for c in range(1, max_c3 + 1)]
        norm_headers3 = [re.sub(r'[\s　_\-:=]+', '', h.lower()) for h in headers3]
        text_col3 = next(
            (i + 1 for i, nh in enumerate(norm_headers3)
             if any(k in nh for k in ["ポスト文章", "投稿本文", "ツイート文章", "posttext", "投稿文章", "ポスト本文", "ポスト内容", "投稿内容", "本文"])),
            text_col2,
        )
        del_target_col = text_col3 + 3
        del_right_norm = norm_headers3[del_target_col - 1] if del_target_col - 1 < len(norm_headers3) else ""
        if any(k in del_right_norm for k in ["削除時間", "自動削除", "削除タイマー", "削除まで", "deleteafter", "deletetime", "deletedelay", "autodelete"]) and not any(ex in del_right_norm for ex in ["済", "完了", "日時"]):
            if headers3[del_target_col - 1] != "削除時間":
                ws.cell(row=hdr_idx, column=del_target_col).value = "削除時間"
                changed = True
        else:
            old_del_col = next(
                (i + 1 for i, nh in enumerate(norm_headers3)
                 if any(k in nh for k in ["削除時間", "自動削除", "削除タイマー", "削除まで", "deleteafter", "deletetime", "deletedelay", "autodelete"])
                 and not any(ex in nh for ex in ["済", "完了", "日時"])),
                None,
            )
            last_post_col3 = max((i + 1 for i, h in enumerate(headers3) if h), default=del_target_col - 1)
            last_data_row3 = hdr_idx
            for r_scan in range(hdr_idx + 1, ws.max_row + 1):
                if any(ws.cell(row=r_scan, column=c_s).value not in (None, "") for c_s in range(1, max(last_post_col3, old_del_col or 1) + 1)):
                    last_data_row3 = r_scan

            if old_del_col == del_target_col:
                ws.cell(row=hdr_idx, column=del_target_col).value = "削除時間"
            elif old_del_col is not None and old_del_col > del_target_col:
                for r in range(hdr_idx, last_data_row3 + 1):
                    del_val = ws.cell(row=r, column=old_del_col).value
                    for c in range(old_del_col - 1, del_target_col - 1, -1):
                        ws.cell(row=r, column=c + 1).value = ws.cell(row=r, column=c).value
                    ws.cell(row=r, column=del_target_col).value = "削除時間" if r == hdr_idx else del_val
            elif old_del_col is not None and old_del_col < del_target_col:
                dest_col = del_target_col - 1
                for r in range(hdr_idx, last_data_row3 + 1):
                    del_val = ws.cell(row=r, column=old_del_col).value
                    for c in range(old_del_col, dest_col):
                        ws.cell(row=r, column=c).value = ws.cell(row=r, column=c + 1).value
                    ws.cell(row=r, column=dest_col).value = "削除時間" if r == hdr_idx else del_val
            else:
                for r in range(hdr_idx, last_data_row3 + 1):
                    for c in range(last_post_col3, del_target_col - 1, -1):
                        ws.cell(row=r, column=c + 1).value = ws.cell(row=r, column=c).value
                    ws.cell(row=r, column=del_target_col).value = "削除時間" if r == hdr_idx else ""
            changed = True

        # 4. 『コミュニティまたはトピック』列を text_col + 4（『削除時間』のすぐ右）に配置
        max_c4 = max(ws.max_column or 1, 12)
        headers4 = [str(ws.cell(row=hdr_idx, column=c).value or "").strip() for c in range(1, max_c4 + 1)]
        norm_headers4 = [re.sub(r'[\s　_\-:=]+', '', h.lower()) for h in headers4]
        text_col4 = next(
            (i + 1 for i, nh in enumerate(norm_headers4)
             if any(k in nh for k in ["ポスト文章", "投稿本文", "ツイート文章", "posttext", "投稿文章", "ポスト本文", "ポスト内容", "投稿内容", "本文"])),
            text_col3,
        )
        topic_target_col = text_col4 + 4
        topic_right_norm = norm_headers4[topic_target_col - 1] if topic_target_col - 1 < len(norm_headers4) else ""
        if any(k in topic_right_norm for k in ["コミュニティ", "トピック", "topic"]) and "適用" not in topic_right_norm:
            if headers4[topic_target_col - 1] != "コミュニティまたはトピック":
                ws.cell(row=hdr_idx, column=topic_target_col).value = "コミュニティまたはトピック"
                changed = True
        else:
            old_topic_col = next(
                (i + 1 for i, nh in enumerate(norm_headers4)
                 if any(k in nh for k in ["コミュニティ", "トピック", "topic"]) and "適用" not in nh),
                None,
            )
            last_post_col4 = max((i + 1 for i, h in enumerate(headers4) if h), default=topic_target_col - 1)
            last_data_row4 = hdr_idx
            for r_scan in range(hdr_idx + 1, ws.max_row + 1):
                if any(ws.cell(row=r_scan, column=c_s).value not in (None, "") for c_s in range(1, max(last_post_col4, old_topic_col or 1) + 1)):
                    last_data_row4 = r_scan

            if old_topic_col == topic_target_col:
                ws.cell(row=hdr_idx, column=topic_target_col).value = "コミュニティまたはトピック"
            elif old_topic_col is not None and old_topic_col > topic_target_col:
                for r in range(hdr_idx, last_data_row4 + 1):
                    tp_val = ws.cell(row=r, column=old_topic_col).value
                    for c in range(old_topic_col - 1, topic_target_col - 1, -1):
                        ws.cell(row=r, column=c + 1).value = ws.cell(row=r, column=c).value
                    ws.cell(row=r, column=topic_target_col).value = "コミュニティまたはトピック" if r == hdr_idx else tp_val
            elif old_topic_col is not None and old_topic_col < topic_target_col:
                dest_col = topic_target_col - 1
                for r in range(hdr_idx, last_data_row4 + 1):
                    tp_val = ws.cell(row=r, column=old_topic_col).value
                    for c in range(old_topic_col, dest_col):
                        ws.cell(row=r, column=c).value = ws.cell(row=r, column=c + 1).value
                    ws.cell(row=r, column=dest_col).value = "コミュニティまたはトピック" if r == hdr_idx else tp_val
            else:
                for r in range(hdr_idx, last_data_row4 + 1):
                    for c in range(last_post_col4, topic_target_col - 1, -1):
                        ws.cell(row=r, column=c + 1).value = ws.cell(row=r, column=c).value
                    ws.cell(row=r, column=topic_target_col).value = "コミュニティまたはトピック" if r == hdr_idx else ""
            changed = True

        if changed:
            style_theme_worksheet(ws)
        return changed
    except Exception:
        return False


def _ensure_post_sheet_headers(ws, required_cols=None):
    if required_cols is None:
        required_cols = ["投稿時間", "曜日", "削除時間", "コミュニティまたはトピック"]
    if ws.max_row == 0:
        if _is_legacy_flat_post_sheet_name(ws.title):
            ws.append(["ID", "テーマ", "ポスト文章", "投稿時間", "曜日", "削除時間", "コミュニティまたはトピック", "画像ファイルパス", "ステータス", "投稿完了日時", "エラー内容"])
        else:
            _init_theme_sheet_rows(ws)

    all_rows = list(ws.iter_rows(values_only=True))
    header_row_idx = _find_post_header_row_in_sheet(all_rows)
    if header_row_idx is None:
        if _is_legacy_flat_post_sheet_name(ws.title):
            header_row_idx = 1
        else:
            header_row_idx = ws.max_row + 1
            if header_row_idx == 1:
                _init_theme_sheet_rows(ws)
                header_row_idx = 4
            else:
                for col_i, col_name in enumerate(_post_sheet_header_row(), start=1):
                    ws.cell(row=header_row_idx, column=col_i).value = col_name

    _ensure_post_time_column_next_to_text(ws)

    headers = [str(ws.cell(row=header_row_idx, column=c).value or "").strip() for c in range(1, max(ws.max_column, 1) + 1)]
    norm_headers = [re.sub(r'[\s　_\-:=]+', '', h.lower()) for h in headers]

    def _has_col(target):
        if target == "テーマ":
            return any(n in ["テーマ", "テーマ名", "theme", "カテゴリ", "カテゴリー"] or ("テーマ" in n and "配色" not in n) for n in norm_headers)
        if target in ["時間帯", "実行時間", "投稿時間"]:
            return any(any(k in n for k in ["時間帯", "実行時間", "投稿時間", "投稿時刻", "配信時間", "timeslot", "時間枠"]) and "完了" not in n and "最終" not in n for n in norm_headers)
        if target == "曜日":
            return any(any(k in n for k in ["曜日", "weekday", "weekdays"]) for n in norm_headers)
        if target == "削除時間":
            return any(any(k in n for k in ["削除時間", "自動削除", "削除タイマー", "削除まで", "deleteafter", "deletetime", "deletedelay", "autodelete"]) and not any(ex in n for ex in ["済", "完了", "日時"]) for n in norm_headers)
        if target in ["コミュニティまたはトピック", "トピック", "コミュニティ"]:
            return any(("コミュニティ" in n or "トピック" in n or "topic" in n) and "適用" not in n for n in norm_headers)
        return target.lower() in norm_headers

    next_col = max((i + 1 for i, h in enumerate(headers) if h), default=0) + 1
    for col_name in required_cols:
        if not _has_col(col_name):
            ws.cell(row=header_row_idx, column=next_col).value = col_name
            while len(headers) < next_col:
                headers.append("")
                norm_headers.append("")
            headers[next_col - 1] = col_name
            norm_headers[next_col - 1] = re.sub(r'[\s　_\-:=]+', '', col_name.lower())
            next_col += 1
    return header_row_idx, headers


def read_theme_settings_from_xlsx(filepath):
    """<アカウント名>.xlsx のテーマ別シート群（および旧「テーマ設定」シート）を読み込み、正規化キー->設定辞書を返す"""
    themes = {}
    if not filepath or not os.path.exists(filepath):
        return themes
    wb = None
    try:
        with open(filepath, "rb") as f_in:
            import io
            content_bytes = f_in.read()
        wb = openpyxl.load_workbook(io.BytesIO(content_bytes), data_only=True)
    except Exception:
        try:
            wb = openpyxl.load_workbook(filepath, data_only=True)
        except Exception:
            return themes
    try:
        # 1. 旧「テーマ設定」シートがあれば互換読込
        for sname in wb.sheetnames:
            if any(k in sname.lower() for k in ["テーマ設定", "themesetting", "themeconfig"]):
                ws_t = wb[sname]
                rows_t = list(ws_t.iter_rows(values_only=True))
                if rows_t:
                    headers_t = [str(h or "").strip() for h in rows_t[0]]
                    for r_idx, row in enumerate(rows_t[1:], start=2):
                        if not row or all(c is None or str(c).strip() == "" for c in row):
                            continue
                        row_dict = {}
                        for h, val in zip(headers_t, row):
                            row_dict[h] = "" if val is None else str(val).strip()
                        t_name = str(row_dict.get("テーマ名") or row_dict.get("テーマ") or (row[0] if len(row) > 0 and row[0] is not None else "")).strip()
                        if not t_name or t_name.lower() in ["none", "nan"]:
                            continue
                        t_slot = str(row_dict.get("実行時間") or row_dict.get("投稿時間帯") or row_dict.get("時間帯") or (row[1] if len(row) > 1 and row[1] is not None else "")).strip() or "0:00-0:00"
                        t_wd = str(row_dict.get("曜日") or row_dict.get("対象曜日") or "毎日").strip() or "毎日"
                        raw_iv = str(row_dict.get("ツイート間隔") or row_dict.get("ポスト間隔") or row_dict.get("投稿間隔") or row_dict.get("間隔") or "120〜360分").strip()
                        mn_s, mx_s, disp_iv = parse_interval_range(raw_iv)
                        raw_md = row_dict.get("投稿モード") or row_dict.get("モード") or "1"
                        pm, pm_str = parse_post_mode(raw_md, default=1)
                        t_stat = str(row_dict.get("有効/無効") or row_dict.get("有効無効") or row_dict.get("状態") or (row[3] if len(row) > 3 and row[3] is not None else "有効")).strip() or "有効"
                        t_memo = str(row_dict.get("メモ") or row_dict.get("備考") or (row[4] if len(row) > 4 and row[4] is not None else "")).strip()
                        enabled = t_stat not in ["無効", "停止", "OFF", "off", "0", "false"]
                        themes[_normalize_theme_key(t_name)] = {
                            "_row_idx": r_idx,
                            "name": t_name,
                            "sheet_name": t_name,
                            "time_slot": t_slot,
                            "weekdays": t_wd,
                            "interval_str": disp_iv or "120〜360分",
                            "min_interval_sec": mn_s if mn_s is not None else 7200,
                            "max_interval_sec": mx_s if mx_s is not None else 21600,
                            "post_mode": pm,
                            "mode_str": pm_str,
                            "topic": "",
                            "status": "有効" if enabled else "無効",
                            "enabled": enabled,
                            "memo": t_memo,
                        }
                break

        # 2. 各テーマシートタブ（非システムシート）を読み取り・統合（シートタブを優先）
        for sname in wb.sheetnames:
            if _is_system_sheet_name(sname, wb[sname]):
                continue
            ws = wb[sname]
            rows = list(ws.iter_rows(values_only=True))
            hdr_idx = _find_post_header_row_in_sheet(rows)
            if _is_legacy_flat_post_sheet_name(sname):
                # 旧「投稿リスト」シート内にテーマ列がある場合やテーマ設定がある場合は「投稿リスト」自体をテーマ名にしない
                has_explicit_themes = bool(themes)
                if hdr_idx and rows:
                    h_cells = [str(h or "").strip() for h in rows[hdr_idx - 1]]
                    t_c = next((i for i, h in enumerate(h_cells) if "テーマ" in h and "配色" not in h), None)
                    if t_c is not None:
                        for rr in rows[hdr_idx:]:
                            if rr and t_c < len(rr) and rr[t_c] and str(rr[t_c]).strip():
                                tn = str(rr[t_c]).strip()
                                has_explicit_themes = True
                                tk_n = _normalize_theme_key(tn)
                                if tk_n not in themes:
                                    themes[tk_n] = {
                                        "name": tn, "sheet_name": sname, "time_slot": "0:00-0:00",
                                        "weekdays": "毎日", "interval_str": "120〜360分",
                                        "min_interval_sec": 7200, "max_interval_sec": 21600,
                                        "post_mode": 1, "mode_str": "1: ランダム",
                                        "topic": "", "status": "有効", "enabled": True, "memo": "",
                                    }
                if has_explicit_themes:
                    continue

            meta = read_sheet_theme_meta(rows, hdr_idx, sname)
            themes[_normalize_theme_key(sname)] = meta

        return themes
    except Exception:
        return themes
    finally:
        try:
            if wb:
                wb.close()
        except Exception:
            pass


def upsert_theme_setting_in_xlsx(filepath, account_id, theme_name, time_slot="0:00-0:00", weekdays="毎日", interval="120〜360分", post_mode=1, status="有効", memo="", old_theme_name=None, **_kwargs):
    """<アカウント名>.xlsx にテーマ別シートを追加/更新し、上部の実行時間・曜日・ポスト間隔・投稿モードを設定＆書式整形"""
    clean_theme = str(theme_name or "").strip()
    if not clean_theme:
        return False
    safe_title = _sanitize_excel_sheet_name(clean_theme)
    wb = ensure_account_workbook(filepath, account_id)

    ws = None
    if old_theme_name:
        old_ws = None
        old_key = _normalize_theme_key(old_theme_name)
        old_safe_key = _normalize_theme_key(_sanitize_excel_sheet_name(old_theme_name))
        for sname in wb.sheetnames:
            if _is_system_sheet_name(sname, wb[sname]) or _is_legacy_flat_post_sheet_name(sname):
                continue
            sk = _normalize_theme_key(sname)
            if sk == old_key or sk == old_safe_key:
                old_ws = wb[sname]
                break
        if old_ws is not None:
            if _normalize_theme_key(old_ws.title) != _normalize_theme_key(safe_title):
                existing_target = next((s for s in wb.sheetnames if _normalize_theme_key(s) == _normalize_theme_key(safe_title)), None)
                if not existing_target:
                    old_ws.title = safe_title
                    ws = old_ws
            else:
                ws = old_ws

    if ws is None:
        for sname in wb.sheetnames:
            if _is_system_sheet_name(sname, wb[sname]):
                continue
            if _normalize_theme_key(sname) in {_normalize_theme_key(clean_theme), _normalize_theme_key(safe_title)}:
                ws = wb[sname]
                break

    if ws is None:
        ws = _find_theme_sheet_in_wb(
            wb,
            theme_name=safe_title,
            create_if_missing=True,
            default_meta={"time_slot": time_slot, "weekdays": weekdays, "interval_str": interval, "post_mode": post_mode, "status": status, "memo": memo},
        )

    _write_sheet_theme_meta(ws, time_slot=time_slot, weekdays=weekdays, interval=interval, post_mode=post_mode, status=status, memo=memo)

    # 旧「テーマ設定」シートが存在する既存ファイルのみ互換維持のため同期
    for sname in wb.sheetnames:
        if any(k in sname.lower() for k in ["テーマ設定", "themesetting", "themeconfig"]):
            ws_t = wb[sname]
            if ws_t.max_row == 0:
                ws_t.append(["テーマ名", "実行時間", "曜日", "ポスト間隔", "投稿モード", "有効/無効", "メモ"])
            headers_t = [str(ws_t.cell(row=1, column=c).value or "").strip() for c in range(1, max(ws_t.max_column, 5) + 1)]
            col_name = next((i + 1 for i, h in enumerate(headers_t) if "テーマ" in h), 1)
            col_slot = next((i + 1 for i, h in enumerate(headers_t) if "時間" in h), 2)
            col_wd = next((i + 1 for i, h in enumerate(headers_t) if "曜日" in h), None)
            if not col_wd:
                col_wd = len(headers_t) + 1
                ws_t.cell(row=1, column=col_wd).value = "曜日"
            col_iv = next((i + 1 for i, h in enumerate(headers_t) if "間隔" in h), None)
            if not col_iv:
                col_iv = max(len(headers_t), col_wd) + 1
                ws_t.cell(row=1, column=col_iv).value = "ポスト間隔"
            col_stat = next((i + 1 for i, h in enumerate(headers_t) if "有効" in h or "状態" in h), 4)
            col_memo = next((i + 1 for i, h in enumerate(headers_t) if "メモ" in h or "備考" in h), 5)

            lookup_keys = {_normalize_theme_key(clean_theme)}
            if old_theme_name:
                lookup_keys.add(_normalize_theme_key(old_theme_name))
            target_row = None
            for r in range(2, ws_t.max_row + 1):
                val = str(ws_t.cell(row=r, column=col_name).value or "").strip()
                if _normalize_theme_key(val) in lookup_keys:
                    target_row = r
                    break
            if target_row is None:
                target_row = ws_t.max_row + 1
            ws_t.cell(row=target_row, column=col_name).value = clean_theme
            ws_t.cell(row=target_row, column=col_slot).value = (time_slot or "0:00-0:00").strip()
            ws_t.cell(row=target_row, column=col_wd).value = (weekdays or "毎日").strip()
            ws_t.cell(row=target_row, column=col_iv).value = (interval or "120〜360分").strip()
            ws_t.cell(row=target_row, column=col_stat).value = "無効" if str(status).strip() in ["無効", "停止", "OFF", "off", "0", "false"] else "有効"
            ws_t.cell(row=target_row, column=col_memo).value = (memo or "").strip()
            break

    wb.save(filepath)
    wb.close()
    get_account_images_dir(account_id, create=True, theme_name=clean_theme)
    return True


def delete_theme_setting_from_xlsx(filepath, theme_name):
    if not filepath or not os.path.exists(filepath) or not theme_name:
        return False
    wb = openpyxl.load_workbook(filepath)
    target_key = _normalize_theme_key(theme_name)
    safe_key = _normalize_theme_key(_sanitize_excel_sheet_name(theme_name))
    deleted = False

    # シートタブを削除（システムシート以外、かつシートが1枚だけ残らないよう保護）
    for sname in list(wb.sheetnames):
        if _is_system_sheet_name(sname, wb[sname]) or _is_legacy_flat_post_sheet_name(sname):
            continue
        if _normalize_theme_key(sname) in {target_key, safe_key}:
            if len(wb.sheetnames) > 1:
                del wb[sname]
                deleted = True

    # 旧「テーマ設定」シートがあればそちらからも削除
    for sname in wb.sheetnames:
        if any(k in sname.lower() for k in ["テーマ設定", "themesetting", "themeconfig"]):
            ws_t = wb[sname]
            for r in range(ws_t.max_row, 1, -1):
                val = str(ws_t.cell(row=r, column=1).value or "").strip()
                if _normalize_theme_key(val) == target_key:
                    ws_t.delete_rows(r, 1)
                    deleted = True
            break

    if deleted:
        wb.save(filepath)
    wb.close()
    return deleted


def _resolve_post_sheet_col_map(ws, require_theme_col=False):
    req = ["投稿時間", "曜日", "削除時間"] + (["テーマ"] if require_theme_col else [])
    header_row_idx, headers = _ensure_post_sheet_headers(ws, req)
    col_map = {}
    for idx, h in enumerate(headers, start=1):
        norm_h = re.sub(r'[\s　_\-:=]+', '', str(h).strip().lower())
        if norm_h in ["id", "uid"] and "id" not in col_map:
            col_map["id"] = idx
        elif (norm_h in ["テーマ", "テーマ名", "theme", "カテゴリ", "カテゴリー"] or ("テーマ" in norm_h and "配色" not in norm_h)) and "theme" not in col_map:
            col_map["theme"] = idx
        elif any(k in norm_h for k in ["ポスト文章", "投稿本文", "ツイート文章", "posttext", "投稿文章", "ポスト本文", "ポスト内容", "投稿内容", "本文"]) and "text" not in col_map:
            col_map["text"] = idx
        elif any(k in norm_h for k in ["コミュニティ", "トピック", "タグ", "topic"]) and not any(ex in norm_h for ex in ["適用", "使用", "選択", "実績"]) and "topic" not in col_map:
            col_map["topic"] = idx
        elif any(k in norm_h for k in ["画像", "image", "media"]) and "image" not in col_map:
            col_map["image"] = idx
        elif any(k in norm_h for k in ["投稿時間", "投稿時刻", "投稿時間帯", "時間帯", "実行時間", "配信時間", "timeslot", "時間枠"]) and not any(ex in norm_h for ex in ["完了", "最終", "実行ログ", "posted"]) and "time_slot" not in col_map:
            col_map["time_slot"] = idx
        elif any(k in norm_h for k in ["曜日", "weekday", "weekdays"]) and "weekdays" not in col_map:
            col_map["weekdays"] = idx
        elif any(k in norm_h for k in ["削除時間", "自動削除", "削除タイマー", "削除まで", "deleteafter", "deletetime", "deletedelay", "autodelete"]) and not any(ex in norm_h for ex in ["済", "完了", "日時"]) and "delete_after" not in col_map:
            col_map["delete_after"] = idx
        elif any(k in norm_h for k in ["ステータス", "status", "状態"]) and "status" not in col_map:
            col_map["status"] = idx
        elif any(k in norm_h for k in ["投稿完了", "完了日時", "finishtime"]) and "finish_time" not in col_map:
            col_map["finish_time"] = idx
        elif any(k in norm_h for k in ["エラー", "error"]) and "error" not in col_map:
            col_map["error"] = idx
    return header_row_idx, col_map


def _find_next_empty_post_row(ws, hdr_idx, col_map):
    """事前配色済み空行(120行等)の末尾に追加されないよう、データが入っていない最初の行を探す"""
    text_col = col_map.get("text")
    id_col = col_map.get("id")
    last_used = hdr_idx
    for r in range(hdr_idx + 1, ws.max_row + 1):
        t_val = ws.cell(row=r, column=text_col).value if text_col else None
        i_val = ws.cell(row=r, column=id_col).value if id_col else None
        if (t_val is not None and str(t_val).strip() != "") or (i_val is not None and str(i_val).strip() != ""):
            last_used = r
    return last_used + 1


def save_or_update_post_row_in_xlsx(filepath, account_id, post_data, row_idx=None, sheet_name=None):
    """対象テーマシートの指定行を更新、または新規行として追加（テーマ変更時はシート間移動にも対応）"""
    wb = ensure_account_workbook(filepath, account_id)
    theme_nm = str(post_data.get("theme") or "").strip() or "基本"

    target_ws = _find_theme_sheet_in_wb(wb, theme_name=theme_nm, create_if_missing=True)

    # 別シートからテーマ変更して保存した場合は、元シートから該当行を削除して新規追加扱い
    if row_idx is not None and sheet_name and sheet_name in wb.sheetnames and sheet_name != target_ws.title:
        old_ws = wb[sheet_name]
        old_hdr_idx = _find_post_header_row_in_sheet(list(old_ws.iter_rows(values_only=True))) or 1
        if row_idx > old_hdr_idx and row_idx <= old_ws.max_row:
            old_ws.delete_rows(row_idx, 1)
            style_theme_worksheet(old_ws)
        row_idx = None

    hdr_idx, col_map = _resolve_post_sheet_col_map(target_ws, require_theme_col=_is_legacy_flat_post_sheet_name(target_ws.title))

    if row_idx is None or row_idx <= hdr_idx or row_idx > target_ws.max_row:
        target_row = _find_next_empty_post_row(target_ws, hdr_idx, col_map)
        max_id = 0
        if "id" in col_map:
            for r in range(hdr_idx + 1, target_row):
                try:
                    v = int(str(target_ws.cell(row=r, column=col_map["id"]).value or "0").strip())
                    if v > max_id:
                        max_id = v
                except Exception:
                    pass
        if "id" in col_map:
            target_ws.cell(row=target_row, column=col_map["id"]).value = max_id + 1
    else:
        target_row = row_idx

    mapping = [
        ("theme", theme_nm),
        ("text", post_data.get("text", "")),
        ("topic", post_data.get("topic", "")),
        ("image", post_data.get("image", "")),
        ("time_slot", post_data.get("time_slot", "")),
        ("weekdays", post_data.get("weekdays", "")),
        ("delete_after", post_data.get("delete_after", "")),
        ("status", post_data.get("status", "未投稿") or "未投稿"),
    ]
    for key, val in mapping:
        if key in col_map:
            target_ws.cell(row=target_row, column=col_map[key]).value = str(val if val is not None else "")
    if post_data.get("status") == "未投稿":
        if "finish_time" in col_map:
            target_ws.cell(row=target_row, column=col_map["finish_time"]).value = ""
        if "error" in col_map:
            target_ws.cell(row=target_row, column=col_map["error"]).value = ""

    style_theme_worksheet(target_ws)
    saved_sheet_name = target_ws.title
    wb.save(filepath)
    wb.close()
    return target_row, saved_sheet_name


def delete_post_row_from_xlsx(filepath, row_idx, sheet_name=None):
    if not filepath or not os.path.exists(filepath) or not row_idx or row_idx < 2:
        return False
    wb = openpyxl.load_workbook(filepath)
    if sheet_name and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    else:
        ws = _find_post_sheet_in_wb(wb, create_if_missing=False)
    if not ws:
        wb.close()
        return False
    hdr_idx = _find_post_header_row_in_sheet(list(ws.iter_rows(values_only=True))) or 1
    if row_idx <= hdr_idx or row_idx > ws.max_row:
        wb.close()
        return False
    ws.delete_rows(row_idx, 1)
    style_theme_worksheet(ws)
    wb.save(filepath)
    wb.close()
    return True


def resolve_post_theme_schedule(post_item, theme_map, global_settings, now_dt=None):
    """
    個別投稿に適用されるテーマ・トピック・実行時間・曜日・ポスト間隔・投稿モード・実行可否を統合解決する。
    トピックは個別投稿行のみを使用し、ポスト間隔・投稿モードはシート上部テーマ設定を優先適用する。
    """
    if now_dt is None:
        now_dt = datetime.now()
    sheet_name = str(post_item.get("_sheet_name") or "").strip()
    sheet_meta = post_item.get("_sheet_theme_meta") if isinstance(post_item.get("_sheet_theme_meta"), dict) else {}

    row_theme = str(post_item.get("テーマ") or post_item.get("テーマ名") or post_item.get("theme") or "").strip()
    if not row_theme and sheet_name and not _is_legacy_flat_post_sheet_name(sheet_name):
        row_theme = sheet_name

    row_slot = ""
    for k_sl in ["投稿時間", "投稿時間帯", "投稿時刻", "時間帯", "実行時間", "配信時間", "time_slot"]:
        v_sl = str(post_item.get(k_sl) or "").strip()
        if v_sl and v_sl.lower() not in ["none", "nan"]:
            row_slot = v_sl
            break
    row_weekdays = str(post_item.get("曜日") or post_item.get("対象曜日") or post_item.get("weekdays") or "").strip()
    row_topic = ""
    for k in ["コミュニティまたはトピック", "コミュニティ", "トピック", "トピックタグ", "タグ", "topic"]:
        v = str(post_item.get(k) or "").strip()
        if v and v.lower() not in ["none", "nan"] and not re.match(r'^\+?\d+(\.0+)?$', v):
            row_topic = v
            break

    row_iv_raw = str(post_item.get("ツイート間隔") or post_item.get("ポスト間隔") or post_item.get("投稿間隔") or post_item.get("間隔") or "").strip()
    row_min_s, row_max_s, row_iv_disp = parse_interval_range(row_iv_raw)

    theme_info = None
    if theme_map and row_theme:
        theme_info = theme_map.get(_normalize_theme_key(row_theme))
    if not theme_info and theme_map and sheet_name:
        theme_info = theme_map.get(_normalize_theme_key(sheet_name))

    theme_enabled = True
    if theme_info is not None:
        theme_enabled = bool(theme_info.get("enabled", True))
    elif "enabled" in sheet_meta:
        theme_enabled = bool(sheet_meta.get("enabled", True))

    src_meta = theme_info or sheet_meta or {}
    theme_slot = str(src_meta.get("time_slot") or "").strip()
    theme_weekdays = str(src_meta.get("weekdays") or "").strip()
    global_slot = str((global_settings or {}).get("time_slot") or "0:00-0:00").strip()

    effective_slot = row_slot or theme_slot or global_slot or "0:00-0:00"
    effective_weekdays = row_weekdays or theme_weekdays or "毎日"
    effective_topic = row_topic

    if row_min_s is not None:
        eff_min_s, eff_max_s, eff_iv_str = row_min_s, row_max_s, row_iv_disp
    elif src_meta.get("min_interval_sec") is not None:
        eff_min_s = int(src_meta.get("min_interval_sec", 7200))
        eff_max_s = int(src_meta.get("max_interval_sec", 21600))
        eff_iv_str = str(src_meta.get("interval_str") or "120〜360分").strip()
    elif isinstance(global_settings, dict) and "min_interval_sec" in global_settings:
        eff_min_s = int(global_settings.get("min_interval_sec", 7200))
        eff_max_s = int(global_settings.get("max_interval_sec", 21600))
        eff_iv_str = str(global_settings.get("interval_str") or "120〜360分").strip()
    else:
        eff_min_s, eff_max_s, eff_iv_str = 7200, 21600, "120〜360分"

    if src_meta.get("post_mode") is not None:
        eff_mode, eff_mode_str = parse_post_mode(src_meta.get("post_mode"), default=1)
    elif isinstance(global_settings, dict) and "post_mode" in global_settings:
        eff_mode, eff_mode_str = parse_post_mode(global_settings.get("post_mode"), default=1)
    else:
        eff_mode, eff_mode_str = 1, "1: ランダム"

    if not theme_enabled:
        return {
            "theme": row_theme,
            "topic": effective_topic,
            "time_slot": effective_slot,
            "row_time_slot": row_slot,
            "weekdays": effective_weekdays,
            "row_weekdays": row_weekdays,
            "interval_str": eff_iv_str,
            "min_interval_sec": eff_min_s,
            "max_interval_sec": eff_max_s,
            "post_mode": eff_mode,
            "mode_str": eff_mode_str,
            "theme_enabled": False,
            "is_eligible_now": False,
            "block_reason": f"テーマ「{row_theme}」が無効",
        }

    in_weekdays = is_now_within_weekdays(now_dt, effective_weekdays)
    if not in_weekdays:
        return {
            "theme": row_theme,
            "topic": effective_topic,
            "time_slot": effective_slot,
            "row_time_slot": row_slot,
            "weekdays": effective_weekdays,
            "row_weekdays": row_weekdays,
            "interval_str": eff_iv_str,
            "min_interval_sec": eff_min_s,
            "max_interval_sec": eff_max_s,
            "post_mode": eff_mode,
            "mode_str": eff_mode_str,
            "theme_enabled": True,
            "is_eligible_now": False,
            "block_reason": f"対象曜日外({effective_weekdays})",
        }

    in_slot = is_now_within_time_slot(now_dt, effective_slot)
    return {
        "theme": row_theme,
        "topic": effective_topic,
        "time_slot": effective_slot,
        "row_time_slot": row_slot,
        "weekdays": effective_weekdays,
        "row_weekdays": row_weekdays,
        "interval_str": eff_iv_str,
        "min_interval_sec": eff_min_s,
        "max_interval_sec": eff_max_s,
        "post_mode": eff_mode,
        "mode_str": eff_mode_str,
        "theme_enabled": True,
        "is_eligible_now": in_slot,
        "block_reason": "" if in_slot else f"指定時間外({effective_slot})",
    }

def ensure_daily_posts_sheet_exists(filepath):
    """
    <アカウント名>.xlsx に「日常ポスト」シートが存在しない場合、
    朝・昼・夜の標準テンプレート枠（自由編集可能）を自動追加して保存
    """
    if not filepath or not os.path.exists(filepath):
        return
    try:
        wb = openpyxl.load_workbook(filepath)
        has_daily = any(_is_daily_greeting_sheet(sname, wb[sname]) for sname in wb.sheetnames)
        if not has_daily:
            ws = wb.create_sheet(title="日常ポスト")
            headers = ["枠名", "時間帯", "ポスト文章", "コミュニティまたはトピック", "有効無効", "最終投稿日", "最終投稿日時"]
            ws.append(headers)
            defaults = [
                ("朝枠", "7:00-9:00", "{おはようございます☀️|皆さんおはようございます☕️|おはよ〜ございます！} {月日}({曜日})の朝ですね！{今日もいい天気！|朝の空気が澄んでいて気持ちいい✨|少し肌寒いですが温かくして}マイペースに頑張りましょう〜！", "信太山新地, 大阪求人, 高収入バイト", "有効", "", ""),
                ("朝枠", "7:00-9:00", "{Good morning☀️|おはようございます！} 朝からしっかり{コーヒー飲んで|朝ごはん食べて|ストレッチして}エネルギーチャージ完了💪 {今日も素敵な1日に|ぼちぼち気負わず|笑顔で楽しく}乗り切りましょう！", "信太山新地, 大阪求人, 高収入バイト", "有効", "", ""),
                ("昼枠", "12:00-13:30", "やっとお昼休憩！{今日は一段とバタバタしてる💦|午前中のタスク一段落しました☕️|あっという間のお昼ですね} 美味しいもの食べて午後も乗り切ろう〜！皆さんはお昼何食べましたか？🍙", "信太山新地, 大阪求人, 高収入バイト", "有効", "", ""),
                ("夕方枠", "17:00-18:30", "{夕暮れの空がすごく綺麗🌆|定時まであと少し💨|今日も一日あっという間でした！} {お仕事終わりの皆さん、今日もお疲れ様でした！|ラストスパート集中していきます💻|気をつけてお帰りくださいね〜}✨", "信太山新地, 大阪求人, 高収入バイト", "有効", "", ""),
                ("夜枠", "21:00-23:30", "{今日も1日本当に忙しかった〜！|やっと今日のタスクがひと段落🌙|お風呂入ってまったりタイム🛁} {月日}({曜日})もお疲れ様でした！温かくしてゆっくり休んでくださいね🛌✨", "信太山新地, 大阪求人, 高収入バイト", "有効", "", ""),
            ]
            for row in defaults:
                ws.append(list(row))

            # 100個のテンプレート行（無効）を追加
            m_texts = [
                "おはようございます！朝の空気が澄んでいて気持ちいいですね🌿 今日も笑顔で頑張りましょう！",
                "Good morning☀️ 今週も元気にスタートしていきましょう〜！皆さんにとって実りある1日になりますように✨",
                "朝活中☕️ 朝の静かな時間が一番落ち着きますね。今日も1日マイペースに乗り切ろう！",
                "おはようございます！今日も予定がいっぱいですが、ひとつずつ丁寧にこなしていきます💪",
                "爽やかな朝☀️ 今日も一日頑張る皆さんを応援してます！水分補給しっかりね〜",
                "おはようございます！朝ごはんしっかり食べてエネルギーチャージ完了🍞 今日も良い日に！",
                "皆さんおはようございます✨ 朝からバタバタ準備中💦 今日も元気に乗り切りましょう！",
                "おはようございます！寒暖差に気をつけて、温かくしてお出かけくださいね🧣",
                "朝日が眩しい☀️ 今日も素敵な出会いや嬉しいことがありますように〜！",
                "おはようございます！今週もあと少し、気合い入れていきましょう〜！☕️",
                "朝から淹れたてのコーヒーが最高に美味しい☕️ 今日もぼちぼちマイペースで！",
                "おはようございます！早起きは三文の徳って本当ですね✨ 今日も気合十分です！",
                "皆さんおはようございます☀️ 今日も自分らしく、素敵な1日を過ごしましょう〜！",
                "おはようございます！今日も一日ポジティブに楽しんでいきましょうね〜😊",
                "朝の深呼吸🌿 今日も一日元気にいきましょう！良い日になりますように！",
                "おはようございます！週の始まり、張り切っていきましょう〜🔥",
                "おはようございます！今日も美味しいコーヒー片手にスタート☕️ 頑張ろう！",
                "皆さんおはようございます☀️ 今日もたくさんの笑顔が溢れる1日になりますように✨",
                "おはようございます！朝からお散歩して気分爽快🚶‍♀️ 今日も張り切っていきましょう！",
                "おはようございます！今日も無理せず自分のペースを大切に過ごしましょうね〜",
                "朝の澄んだ空気最高✨ 今日も一日感謝の気持ちで過ごします！",
                "おはようございます！今日も素敵な一日になりますように。行ってらっしゃい！👋",
                "皆さんおはようございます☀️ 今日もコツコツ積み上げていきましょう〜！",
                "おはようございます！しっかりストレッチして身体を目覚めさせました✨ 今日も元気に！",
                "おはようございます！今日も笑顔溢れる充実した一日になりますように☕️"
            ]
            l_texts = [
                "お昼ご飯タイム🍱 しっかり食べて午後も集中していきましょう〜！",
                "ランチ休憩中〜✨ 今日は同僚とおしゃれなカフェランチ！午後の活力チャージ完了☕️",
                "お昼休憩！午前中バタバタだったから美味しいご飯に癒されてます🍙",
                "午前のタスク完了！午後も無理せずマイペースに頑張りましょう〜✨",
                "お昼ごはん何にするか迷い中…皆さんは何食べましたか？おすすめ教えてください👇",
                "やっとお昼！あったかいスープが染み渡る〜🍲 午後も乗り切るぞ！",
                "ランチ休憩中🍙 息抜きもしっかりして、午後からの作業も集中していきます！",
                "お昼タイム！美味しいスイーツも食べちゃいました🍰 午後も頑張れそう〜",
                "午前の山場を越えてホッとひと息☕️ お昼しっかり食べて午後もGO！",
                "お昼休憩〜！お気に入りの音楽聴きながらまったり過ごしてます🎧",
                "ランチ完了！午後もサクサク進めて定時退勤目指します💪",
                "お昼ご飯美味しかった〜！皆さんも午後無理せず頑張ってくださいね😊",
                "お昼休み中！今日は天気が良くて窓際がぽかぽかしてます☀️ 午後もマイペースに！",
                "お昼休憩✨ 眠気に負けず午後も張り切っていきましょう〜！珈琲注入☕️",
                "今日のお昼はラーメン🍜 ガッツリ食べて午後のやる気マックスです！",
                "お昼休憩！スマホ見ながらのんびり充電中🔋 午後も頑張りましょう〜",
                "ランチタイム終了！切り替えて午後のタスクもサクサク終わらせます💻",
                "お昼ご飯食べて生き返った〜！午後もマイペースにぼちぼち行きましょう✨",
                "ランチ休憩🍙 休憩しっかり取るのも大事なお仕事！午後も乗り切ろう！",
                "お昼のまったり時間☕️ 午後も笑顔で頑張りましょうね〜！",
                "ランチタイム✨ 良いアイデアが浮かびそうな予感！午後も楽しみです",
                "お昼ご飯食べて満腹幸せ〜😋 午後も集中して駆け抜けます！",
                "やっとお昼休憩！午前中お疲れ様でした。午後もぼちぼちいきましょう〜",
                "お昼タイム！美味しいもの食べてリフレッシュ完了✨ 午後もファイトです！",
                "お昼休憩中🍙 お腹いっぱい！午後もマイペースに楽しく過ごしましょう〜"
            ]
            e_texts = [
                "夕方になって涼しくなってきましたね🍃 今日もあと少し！ラストスパート頑張りましょう✨",
                "定時までカウントダウン💨 皆さん今日もお疲れ様でした！",
                "夕暮れの空がすごく綺麗🌆 今日も一日よく頑張った〜！",
                "夕方のひと息☕️ もう一踏ん張りして今日の業務を締めくくります！",
                "もうすぐ今日の仕事終了！帰ったら何食べようか考え中🤤",
                "夕方ラッシュ気をつけてお帰りくださいね！今日も一日お疲れ様でした✨",
                "定時退社に向けて最後のラストスパート！集中力全開でいきます🔥",
                "夕方タイム✨ 今日も予定通り進んでホッとしてます。お疲れ様でした！",
                "夕焼けが綺麗で見惚れてました🌇 今日も無事に終わって感謝！",
                "夕方の疲れた頭に甘いものが染みる〜🍫 もう少し頑張ろう！",
                "今日のタスクほぼ完了！皆さん今日もお疲れ様でした〜！",
                "夕方のお仕事タイム、最後まで集中して駆け抜けます💻",
                "退勤ラッシュの時間帯ですね！皆さん気をつけて帰宅してくださいね🚃",
                "夕暮れ時🌆 今日もたくさんの学びがあった1日でした！お疲れ様でした",
                "今日の業務終了！達成感いっぱいで帰ります〜🙌",
                "夕方の空がグラデーションで綺麗✨ 今日も1日頑張った自分にご褒美を！",
                "ラストスパート！あと30分で今日のタスクを片付けます💪",
                "お仕事終わりの皆さん、今日もお疲れ様でした！ゆっくり休んでくださいね🍻",
                "夕方の風が心地いい〜！寄り道して帰ろうかな🚶‍♀️",
                "今日も1日無事終了！美味しい晩ごはんが待っている〜🍚",
                "夕方タイム！集中して残りのタスクを片付けます✨",
                "定時退勤成功！今日は早めにお風呂入ってリラックスします🛁",
                "夕暮れの街並みを眺めながら帰宅中🌇 今日も皆さんお疲れ様でした！",
                "夕方のラストスパート完了！やりきった〜！お疲れ様でした✨",
                "今日もあっという間に夕方！皆さん今日もお疲れ様でした😊"
            ]
            n_texts = [
                "お風呂上がりの至福タイム🛁 今日も一日お疲れ様でした！明日に備えてしっかり休みます✨",
                "夜のまったり時間🍵 温かいハーブティー飲んでリラックス中。おやすみなさい💤",
                "今日も一日頑張った〜！自分を褒めてあげたいと思います👏 皆さんもお疲れ様でした！",
                "夜風が涼しくて心地いい🌙 明日もいい日になりますように。おやすみなさい✨",
                "読書タイム📖 夜の静けさが大好きです。皆さん良い夢を〜！",
                "今日もたくさんのいいねやコメントありがとうございました❤️ ゆっくり休んでくださいね！",
                "一日の終わりに感謝✨ 明日も笑顔で頑張りましょう！おやすみなさい🛌",
                "ベッドに入ってゴロゴロ中💤 今日も充実した1日でした。おやすみ〜",
                "明日の準備も完了！今夜はぐっすり眠れそうです🌙 お疲れ様でした！",
                "夜のスキンケア完了✨ お肌も心も潤して眠ります。皆さん良い夜を！",
                "今日も1日駆け抜けました！明日はもっと良い日になるはず✨ おやすみなさい😴",
                "夜の静寂タイム🌙 今日できたことを振り返りながら眠りにつきます。お疲れ様でした！",
                "ストレッチして身体をほぐし中🧘‍♀️ 睡眠の質を上げて明日も頑張るぞ〜",
                "今日も無事に一日が終わってホッとしてます🍵 皆さん暖かくして休んでくださいね",
                "深夜のまったりタイム✨ 明日もマイペースにいきましょうね。おやすみなさい💤",
                "今日も一日お疲れ様でした！自分へのご褒美アイスタイム🍨",
                "明日の朝が楽しみになるような良い夜を🌙 おやすみなさい！",
                "スマホを置いてそろそろ寝ます〜📴 皆さん今日も一日お疲れ様でした✨",
                "夜のひととき🌙 好きな音楽聴きながらリラックス。良い夢を！",
                "今日も一日本当にお疲れ様でした！明日も元気にいきましょうね〜😊",
                "温かいお布団に入りました🛌 最高の瞬間！皆さんおやすみなさい💤",
                "今日一日関わってくれた皆さんに感謝✨ 明日も素敵な1日に！",
                "今夜もぐっすり眠れますように🌙 皆さんお疲れ様でした、おやすみなさい！",
                "夜の静けさに包まれてリラックス🍵 明日も良い日になりますように！",
                "今日も一日無事に終わりました✨ 明日に備えてしっかりエネルギーチャージします💤"
            ]
            for txt in m_texts:
                ws.append(["朝枠", "7:00-9:00", txt, "信太山新地, 大阪求人, 高収入バイト", "無効", "", ""])
            for txt in l_texts:
                ws.append(["昼枠", "12:00-13:30", txt, "信太山新地, 大阪求人, 高収入バイト", "無効", "", ""])
            for txt in e_texts:
                ws.append(["夕方枠", "17:00-18:30", txt, "信太山新地, 大阪求人, 高収入バイト", "無効", "", ""])
            for txt in n_texts:
                ws.append(["夜枠", "21:00-23:30", txt, "信太山新地, 大阪求人, 高収入バイト", "無効", "", ""])

            style_daily_worksheet(ws)
            wb.save(filepath)
        wb.close()
    except Exception as e:
        print(f"[WARN] ensure_daily_posts_sheet_exists error: {e}")

def expand_spintax_and_placeholders(text, now_dt=None):
    """
    【提案1: スピンタックス記法自動展開 & 提案2: リアルタイム動的プレースホルダー差し込み】
    
    1. リアルタイム動的置換:
       {日付}, {月日}, {年月日}, {年}, {月}, {日}, {曜日}, {曜}, {時間}, {時}, {分}, {午前午後}, {時間帯}
       を投稿する瞬間の現在日時に自動置換。人間がリアルタイムに手打ちした投稿に見せかけます。
       
    2. スピンタックス記法展開:
       {選択肢1|選択肢2|選択肢3} （全角の「｜」も自動対応、ネスト入れ子対応）
       投稿する瞬間にパーツをランダムにシャッフル組み立てし、毎回異なる文章を自動生成。
       Metaの重複投稿・スパム検知スコアをゼロにします。
    """
    if not text:
        return ""
    result = str(text)

    if now_dt is None:
        now_dt = datetime.now()

    # 日本語曜日
    weekday_names = ["月曜日", "火曜日", "水曜日", "木曜日", "金曜日", "土曜日", "日曜日"]
    weekday_short = ["月", "火", "水", "木", "金", "土", "日"]
    w_idx = now_dt.weekday()

    # 時間帯名
    hour = now_dt.hour
    if 5 <= hour < 11:
        time_period = "朝"
    elif 11 <= hour < 15:
        time_period = "お昼"
    elif 15 <= hour < 18:
        time_period = "夕方"
    elif 18 <= hour < 23:
        time_period = "夜"
    else:
        time_period = "深夜"

    am_pm = "午前" if hour < 12 else "午後"

    # 1. 動的プレースホルダー置換
    placeholders = {
        "{年月日}": f"{now_dt.year}年{now_dt.month}月{now_dt.day}日",
        "{日付}": f"{now_dt.month}月{now_dt.day}日",
        "{月日}": f"{now_dt.month}月{now_dt.day}日",
        "{年}": f"{now_dt.year}年",
        "{月}": f"{now_dt.month}月",
        "{日}": f"{now_dt.day}日",
        "{曜日}": weekday_names[w_idx],
        "{曜}": weekday_short[w_idx],
        "{時間}": now_dt.strftime("%H:%M"),
        "{時}": f"{now_dt.hour}時",
        "{分}": f"{now_dt.minute}分",
        "{午前午後}": am_pm,
        "{時間帯}": time_period,
    }

    for tag, val in placeholders.items():
        if tag in result:
            result = result.replace(tag, val)

    # 2. スピンタックス展開: {選択肢1|選択肢2|選択肢3}
    # パイプ（|または｜）を含む最内側の波括弧を順次ランダム解決（最大50回まで再帰的解決）
    spintax_pattern = re.compile(r'\{([^{}]*[|｜][^{}]*)\}')
    for _ in range(50):
        match = spintax_pattern.search(result)
        if not match:
            break
        inner = match.group(1)
        options = [opt.strip() for opt in re.split(r'[|｜]', inner)]
        chosen = random.choice(options) if options else ""
        result = result[:match.start()] + chosen + result[match.end():]

    return result

def get_eligible_daily_post(filepath, cooldown_days=30):
    """
    「日常ポスト」シートから、現在時刻の時間帯に合致する日常ポストを抽出。
    
    【凍結・重複防止の3大安全設計】:
    1. 1日1回枠制御:
       朝枠・昼枠・夕方枠・夜枠のいずれかで本日（YYYY-MM-DD）すでに投稿があれば、その枠は本日終了としてスキップ。
    2. クールダウン日数 (過去30日間重複選出禁止):
       最終投稿日が「30日以上前」または「未投稿（空）」の行のみを候補とし、同一ポストが30日間絶対に再選出されない。
    3. ランダム選出:
       クールダウンを満たす候補行の中から random.choice() でランダムに1行を選定。
       （※全候補が30日以内の場合は最も古い日付の行を自動フォールバック選出して停止を防止）
    4. 単独行の日付更新:
       選出された1行のみの最終投稿日を更新し、他の行のクールダウンに干渉しない。
    """
    if not filepath or not os.path.exists(filepath):
        return None
    try:
        ensure_daily_posts_sheet_exists(filepath)
        wb = openpyxl.load_workbook(filepath, data_only=True)
        target_ws = None
        for sname in wb.sheetnames:
            if _is_daily_greeting_sheet(sname, wb[sname]):
                target_ws = wb[sname]
                break
        if not target_ws:
            wb.close()
            return None

        rows = list(target_ws.iter_rows(values_only=True))
        sheet_title = target_ws.title
        wb.close()
        if len(rows) < 2:
            return None

        headers = [str(h).strip() if h is not None else "" for h in rows[0]]
        slot_col = 0
        time_col = 1
        text_col = 2
        topic_col = None
        active_col = 3
        date_col = 4

        for idx, h in enumerate(headers):
            if "枠" in h or "slot" in h.lower():
                slot_col = idx
            elif "時間" in h or "time" in h.lower():
                time_col = idx
            elif any(k in h for k in ["文章", "内容", "ポスト", "text"]):
                text_col = idx
            elif any(k in h for k in ["トピック", "コミュニティ", "topic", "community"]):
                topic_col = idx
            elif "有効" in h or "active" in h.lower():
                active_col = idx
            elif "最終投稿日" in h or "日付" in h:
                date_col = idx

        now = datetime.now()
        today_date = now.date()
        today_str = now.strftime('%Y-%m-%d')

        slot_groups = {}
        for r_idx, row in enumerate(rows[1:], start=2):
            if not row or all(c is None for c in row):
                continue
            slot_name = str(row[slot_col]).strip() if len(row) > slot_col and row[slot_col] is not None else f"枠_{r_idx}"
            time_slot = str(row[time_col]).strip() if len(row) > time_col and row[time_col] is not None else ""
            post_txt = str(row[text_col]).strip() if len(row) > text_col and row[text_col] is not None else ""
            active_val = str(row[active_col]).strip().lower() if len(row) > active_col and row[active_col] is not None else "有効"
            last_date_raw = str(row[date_col]).strip() if len(row) > date_col and row[date_col] is not None else ""
            topic_txt = str(row[topic_col]).strip() if (topic_col is not None and len(row) > topic_col and row[topic_col] is not None) else ""
            if topic_txt.lower() in ["none", "nan"]:
                topic_txt = ""

            if active_val in ["無効", "off", "0", "false", "停止"]:
                continue
            if not post_txt or post_txt.lower() in ["none", "nan"]:
                continue
            if not is_time_in_slot(now, time_slot):
                continue

            key = (slot_name, time_slot)
            if key not in slot_groups:
                slot_groups[key] = {
                    "slot_name": slot_name,
                    "time_slot": time_slot,
                    "has_run_today": False,
                    "candidates": []
                }

            last_dt = None
            if last_date_raw and last_date_raw.lower() not in ["none", "nan"]:
                if today_str in last_date_raw:
                    slot_groups[key]["has_run_today"] = True
                clean_d = last_date_raw.split(" ")[0].replace("/", "-")
                try:
                    last_dt = datetime.strptime(clean_d, "%Y-%m-%d").date()
                except Exception:
                    pass

            slot_groups[key]["candidates"].append({
                "row_idx": r_idx,
                "text": post_txt,
                "topic": topic_txt,
                "last_dt": last_dt,
                "last_date_raw": last_date_raw
            })

        # 本日まだ実行されていない時間帯枠のみ抽出
        eligible_slots = []
        for key, s_info in slot_groups.items():
            if s_info["has_run_today"]:
                continue
            if not s_info["candidates"]:
                continue
            eligible_slots.append(s_info)

        if not eligible_slots:
            return None

        # 該当枠から1つ選択（通常は現時間帯の1枠）
        chosen_slot = random.choice(eligible_slots)

        # 提案3: 30日クールダウン判定
        ready_candidates = []
        fallback_candidates = []

        for cand in chosen_slot["candidates"]:
            if cand["last_dt"] is None:
                # 未投稿行は最優先
                ready_candidates.append(cand)
            else:
                days_diff = (today_date - cand["last_dt"]).days
                if days_diff >= cooldown_days:
                    ready_candidates.append(cand)
                else:
                    fallback_candidates.append((days_diff, cand))

        # クールダウンを満たす候補の中から「ランダム」に1行を選出
        if ready_candidates:
            chosen_cand = random.choice(ready_candidates)
        else:
            # 全候補が30日以内に投稿済みだった場合: 最も以前（日数差が最大）に投稿された行をフォールバック選出
            fallback_candidates.sort(key=lambda x: x[0], reverse=True)
            chosen_cand = fallback_candidates[0][1]

        # 提案1 & 提案2: スピンタックス自動シャッフル展開 ＆ リアルタイム日付プレースホルダー置換
        expanded_text = expand_spintax_and_placeholders(chosen_cand["text"], now)

        return {
            "slot_name": chosen_slot["slot_name"],
            "time_slot": chosen_slot["time_slot"],
            "post_text": expanded_text,
            "raw_text": chosen_cand["text"],
            "topic": chosen_cand["topic"],
            "row_indices": [chosen_cand["row_idx"]], # 選ばれた1行のみ更新
            "sheet_name": sheet_title,
            "filepath": filepath
        }
    except Exception as e:
        print(f"[WARN] get_eligible_daily_post error: {e}")
        return None

def update_daily_post_status(filepath, sheet_name, row_indices):
    """日常ポストの完了日・完了日時を更新（選ばれた投稿行のみ本日済みに記録しクールダウン管理）"""
    try:
        wb = openpyxl.load_workbook(filepath)
        ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
        headers = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
        date_col = None
        dt_col = None
        for idx, h in enumerate(headers, start=1):
            if "最終投稿日" in h or (date_col is None and "日付" in h):
                date_col = idx
            elif "最終投稿日時" in h or (dt_col is None and "日時" in h):
                dt_col = idx

        now = datetime.now()
        today_str = now.strftime('%Y-%m-%d')
        now_str = now.strftime('%Y-%m-%d %H:%M:%S')

        for r_num in row_indices:
            if date_col:
                ws.cell(row=r_num, column=date_col, value=today_str)
            if dt_col:
                ws.cell(row=r_num, column=dt_col, value=now_str)

        wb.save(filepath)
        wb.close()
        return True
    except Exception as e:
        print(f"[WARN] update_daily_post_status error: {e}")
        return False

# =====================================================================
# アカウント設計 × スピンタックス文章 & Pillow PNG画像 自動生成エンジン
# =====================================================================

_DESIGN_PRESETS_PY = {
    "飛田新地・風景×求人案内": {
        "genre": "飛田新地・大阪エリアの安心ワーク紹介",
        "target": "短期集中でしっかり稼ぎたい未経験・経験者の方",
        "tone": "丁寧・誠実",
        "pain": "雰囲気や給与システムが事前に分からず一歩踏み出せない",
        "benefits": "見学のみOK・日払い対応\n1日2〜3時間の短時間シフト\nプライバシー徹底・個室待機完備\n専任スタッフの事前サポート",
        "cta": "雰囲気や条件の詳細はプロフィールの案内ページからご確認ください",
        "url": "https://osaka-shinodayamashinchivip.pages.dev/blog/osaka-shinodayama-high-guarantee-guide",
        "topic": "飛田新地",
        "image_style": "自動おまかせ（設計に合わせて最適化）",
        "palette": "提灯アンバー×黒",
    },
    "信太山新地・安心解説": {
        "genre": "信太山新地の働き方・システム解説",
        "target": "身バレ防止・自由出勤を重視したい方",
        "tone": "共感スタイル",
        "pain": "身バレや強引な勧誘がないか不安で相談できない",
        "benefits": "アリバイ・送迎・寮完備\nお友達同士の見学も大歓迎\nノルマ・罰金いっさい無し\n自分のペースで週1から勤務OK",
        "cta": "不安な点の質問だけでも気軽にプロフのリンクからどうぞ",
        "url": "https://osaka-shinodayamashinchivip.pages.dev/blog/shinodayamashinchi-privacy-guide",
        "topic": "信太山新地",
        "image_style": "自動おまかせ（設計に合わせて最適化）",
        "palette": "エメラルド×濃紺",
    },
    "SNS運用・チェックリスト": {
        "genre": "Threads運用・自動化ノウハウ",
        "target": "投稿ネタ切れや画像作成の手間に悩む運用者",
        "tone": "プロ解説",
        "pain": "毎日投稿と画像作りに時間がかかりすぎて続かない",
        "benefits": "フック×本文×CTAの型を固定\nスピンタックスで重複判定を回避\n背景写真＋自動文字入れで時短\n1日3分で100件分のストック完成",
        "cta": "保存して次回の投稿作成のチェックリストに活用してください",
        "url": "",
        "topic": "SNS運用",
        "image_style": "ステップ図解",
        "palette": "生成り白×墨",
    },
    "美容・カフェ・雑誌マガジン風": {
        "genre": "大人女子の週末カフェ・美容習慣",
        "target": "無理なく垢抜けたい20〜30代女性",
        "tone": "フレンドリー",
        "pain": "忙しくて自分のケアやリフレッシュの時間が取れない",
        "benefits": "朝10分で気分が整うルーティン\n肌と心に優しいシンプル習慣\n週末だけのご褒美カフェ時間\nプチプラでも続く厳選アイテム",
        "cta": "あとで見返せるように保存＆フォローしてもらえると嬉しいです",
        "url": "",
        "topic": "美容習慣",
        "image_style": "雑誌エディトリアル風",
        "palette": "雑誌アイボリー×紺",
    },
}

_PIL_PALETTES = {
    "提灯アンバー×黒": {
        "bg1": (11, 12, 16), "bg2": (22, 25, 34), "accent": (245, 158, 11),
        "accent_soft": (62, 43, 14), "text": (248, 250, 252), "muted": (203, 213, 225),
        "border": (110, 78, 25), "light": False,
    },
    "エメラルド×濃紺": {
        "bg1": (9, 17, 20), "bg2": (16, 32, 38), "accent": (16, 185, 129),
        "accent_soft": (14, 58, 46), "text": (248, 250, 252), "muted": (203, 213, 225),
        "border": (22, 92, 68), "light": False,
    },
    "深紅×黒": {
        "bg1": (18, 9, 12), "bg2": (31, 16, 21), "accent": (244, 63, 94),
        "accent_soft": (72, 20, 32), "text": (255, 241, 242), "muted": (253, 164, 175),
        "border": (120, 35, 52), "light": False,
    },
    "生成り白×墨": {
        "bg1": (246, 244, 239), "bg2": (255, 255, 255), "accent": (15, 118, 110),
        "accent_soft": (224, 242, 241), "text": (24, 24, 27), "muted": (82, 82, 91),
        "border": (214, 211, 205), "light": True,
    },
    "雑誌アイボリー×紺": {
        "bg1": (250, 247, 242), "bg2": (255, 254, 251), "accent": (30, 58, 138),
        "accent_soft": (224, 231, 255), "text": (24, 24, 27), "muted": (82, 82, 91),
        "border": (212, 207, 198), "light": True,
    },
    "ネオンシアン×漆黒": {
        "bg1": (7, 9, 16), "bg2": (14, 20, 34), "accent": (34, 211, 238),
        "accent_soft": (14, 54, 72), "text": (248, 250, 252), "muted": (186, 230, 253),
        "border": (21, 94, 117), "light": False,
    },
}


_LAST_PILLOW_ERROR = ""
_PILLOW_INSTALL_LOCK = threading.Lock()


def _inject_site_packages_paths():
    """動的にインストールされたPillowが再起動なしでimportできるようsys.pathとキャッシュを更新する"""
    import importlib
    import site
    candidates = []
    try:
        user_site = site.getusersitepackages()
        if user_site:
            candidates.append(user_site)
    except Exception:
        pass
    try:
        for sp in site.getsitepackages():
            if sp:
                candidates.append(sp)
    except Exception:
        pass
    appdata = os.environ.get("APPDATA", "")
    if appdata:
        candidates.append(
            os.path.join(
                appdata,
                "Python",
                f"Python{sys.version_info.major}{sys.version_info.minor}",
                "site-packages",
            )
        )
    local_app = os.environ.get("LOCALAPPDATA", "")
    if local_app:
        candidates.append(
            os.path.join(
                local_app,
                "Programs",
                "Python",
                f"Python{sys.version_info.major}{sys.version_info.minor}",
                "Lib",
                "site-packages",
            )
        )
    for p in candidates:
        if p and os.path.isdir(p) and p not in sys.path:
            sys.path.append(p)
    try:
        importlib.invalidate_caches()
    except Exception:
        pass


def _resolve_pip_python_exe():
    """pip実行に適した同一バージョンのpython.exeパスを特定する（pythonw.exe / frozen対策）"""
    if not getattr(sys, "frozen", False):
        exe = sys.executable or ""
        if exe and os.path.basename(exe).lower() == "pythonw.exe":
            sibling = os.path.join(os.path.dirname(exe), "python.exe")
            if os.path.exists(sibling):
                return sibling
        if exe and os.path.exists(exe):
            return exe
    ver_tag = f"{sys.version_info.major}{sys.version_info.minor}"
    for cand in [
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Python", f"Python{ver_tag}", "python.exe"),
        os.path.join(r"C:\Program Files", f"Python{ver_tag}", "python.exe"),
        os.path.join(rf"C:\Python{ver_tag}", "python.exe"),
    ]:
        if cand and os.path.exists(cand):
            return cand
    import shutil
    return shutil.which("python") or sys.executable


def ensure_pillow_available(log_func=None, allow_install=True):
    """Pillow(PIL)が未導入の場合は自動インストールを試行し、(Image, ImageDraw, ImageFont)を返す"""
    global _LAST_PILLOW_ERROR
    _inject_site_packages_paths()
    try:
        from PIL import Image, ImageDraw, ImageFont
        _LAST_PILLOW_ERROR = ""
        return Image, ImageDraw, ImageFont
    except ImportError as first_err:
        if not allow_install:
            return None, None, None
        with _PILLOW_INSTALL_LOCK:
            _inject_site_packages_paths()
            try:
                from PIL import Image, ImageDraw, ImageFont
                _LAST_PILLOW_ERROR = ""
                return Image, ImageDraw, ImageFont
            except ImportError:
                pass
            py_exe = _resolve_pip_python_exe()
            if log_func:
                log_func(f"[INFO] Pillowライブラリを自動インストールしています (Python: {py_exe})...")

            import subprocess
            kw = {"capture_output": True, "text": True, "timeout": 120}
            if os.name == "nt" and hasattr(subprocess, "CREATE_NO_WINDOW"):
                kw["creationflags"] = subprocess.CREATE_NO_WINDOW

            err_logs = [f"初回import失敗: {first_err}", f"実行Python: {py_exe}"]
            try:
                pip_chk = subprocess.run([py_exe, "-m", "pip", "--version"], **kw)
                if pip_chk.returncode != 0:
                    err_logs.append(f"pip確認失敗({pip_chk.returncode}): {(pip_chk.stderr or pip_chk.stdout or '').strip()[:200]}")
                    subprocess.run([py_exe, "-m", "ensurepip", "--upgrade"], **kw)
            except Exception as ep:
                err_logs.append(f"pip確認例外: {ep}")

            strategies = [
                [py_exe, "-m", "pip", "install", "--no-input", "--disable-pip-version-check", "Pillow"],
                [py_exe, "-m", "pip", "install", "--no-input", "--disable-pip-version-check", "--user", "Pillow"],
                [py_exe, "-m", "pip", "install", "--no-input", "--disable-pip-version-check", "--trusted-host", "pypi.org", "--trusted-host", "files.pythonhosted.org", "Pillow"],
                [py_exe, "-m", "pip", "install", "--no-input", "--disable-pip-version-check", "--user", "--trusted-host", "pypi.org", "--trusted-host", "files.pythonhosted.org", "Pillow"],
            ]

            for idx, cmd in enumerate(strategies, 1):
                try:
                    res = subprocess.run(cmd, **kw)
                    _inject_site_packages_paths()
                    try:
                        from PIL import Image, ImageDraw, ImageFont
                        _LAST_PILLOW_ERROR = ""
                        if log_func:
                            log_func("[SUCCESS] Pillowのインストールが完了しました！")
                        return Image, ImageDraw, ImageFont
                    except ImportError as imp_e:
                        out_txt = ((res.stderr or "") + "\n" + (res.stdout or "")).strip()
                        short_out = out_txt[-300:] if len(out_txt) > 300 else out_txt
                        err_logs.append(f"試行{idx} (rc={res.returncode}): {short_out or imp_e}")
                except Exception as ex:
                    err_logs.append(f"試行{idx} 例外: {ex}")

            _LAST_PILLOW_ERROR = "\n".join(err_logs)
            if log_func:
                log_func(f"[ERROR] Pillowインストール失敗:\n{_LAST_PILLOW_ERROR}")
            return None, None, None


def _find_jp_font_path(bold=False, family="gothic"):
    win_fonts = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    if family == "mincho":
        candidates = [
            os.path.join(win_fonts, "yumindb.ttf" if bold else "yumin.ttf"),
            os.path.join(win_fonts, "BIZ-UDMinchoM.ttc"),
            os.path.join(win_fonts, "msmincho.ttc"),
            "/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc",
        ]
        for path in candidates:
            if os.path.exists(path):
                return path
    if bold:
        candidates = [
            os.path.join(win_fonts, "meiryob.ttc"),
            os.path.join(win_fonts, "YuGothB.ttc"),
            os.path.join(win_fonts, "BIZ-UDGothicB.ttc"),
            os.path.join(win_fonts, "msgothic.ttc"),
            os.path.join(win_fonts, "meiryo.ttc"),
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
            "/usr/share/fonts/truetype/noto/NotoSansJP-Bold.otf",
        ]
    else:
        candidates = [
            os.path.join(win_fonts, "meiryo.ttc"),
            os.path.join(win_fonts, "YuGothM.ttc"),
            os.path.join(win_fonts, "YuGothR.ttc"),
            os.path.join(win_fonts, "BIZ-UDGothicR.ttc"),
            os.path.join(win_fonts, "msgothic.ttc"),
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/noto/NotoSansJP-Regular.otf",
        ]
    for path in candidates:
        if os.path.exists(path):
            return path
    return None


def _load_jp_font(ImageFont, size, bold=False, family="gothic"):
    path = _find_jp_font_path(bold=bold, family=family)
    if path:
        try:
            return ImageFont.truetype(path, size=size)
        except Exception:
            pass
    return ImageFont.load_default()


def _wrap_jp_text_pil(draw, text, font, max_width, max_lines=3):
    lines = []
    for para in str(text or "").split("\n"):
        cur = ""
        for ch in para:
            nxt = cur + ch
            try:
                w = draw.textlength(nxt, font=font)
            except Exception:
                bbox = draw.textbbox((0, 0), nxt, font=font)
                w = bbox[2] - bbox[0]
            if w > max_width and len(cur) > 0:
                lines.append(cur)
                cur = ch
                if len(lines) >= max_lines:
                    break
            else:
                cur = nxt
        if cur and len(lines) < max_lines:
            lines.append(cur)
        if len(lines) >= max_lines:
            break
    if len(lines) == max_lines:
        last = lines[-1]
        try:
            lw = draw.textlength(last, font=font)
        except Exception:
            bbox = draw.textbbox((0, 0), last, font=font)
            lw = bbox[2] - bbox[0]
        if lw > max_width - 20 and len(last) > 1:
            lines[-1] = last[:-1] + "…"
    return lines


def _account_designs_json_path():
    return os.path.join(BASE_DIR, "account_designs.json")


def _extract_design_from_legacy_sheet(ws):
    extracted = {}
    for row in ws.iter_rows(values_only=True):
        if not row or len(row) < 2 or row[0] is None:
            continue
        k = str(row[0]).strip()
        v = "" if row[1] is None else str(row[1]).strip()
        if not k:
            continue
        if "ジャンル" in k and v:
            extracted["genre"] = v
        elif "ターゲット" in k and v:
            extracted["target"] = v
        elif "口調" in k and v:
            extracted["tone"] = v
        elif "悩み" in k and v:
            extracted["pain"] = v
        elif ("強み" in k or "ポイント" in k) and v:
            extracted["benefits"] = v
        elif ("誘導文" in k or "CTA" in k) and v:
            extracted["cta"] = v
        elif "URL" in k:
            extracted["url"] = v
        elif "トピック" in k and v:
            extracted["topic"] = v
        elif "スタイル" in k and v:
            extracted["image_style"] = v
        elif "配色" in k and v:
            extracted["palette"] = v
    return extracted


AI_ENGINE_CHOICES = (
    "pollinations",
    "plai",
    "groq",
    "gemini",
    "duckai",
    "venice",
    "deepai",
    "chatgpt",
    "qwen",
    "mistral",
    "grok",
    "deepseek",
    "claude",
    "perplexity",
    "copilot",
    "openrouter",
    "ollama",
    "lmstudio",
    "chrome_builtin",
)

AI_WINDOW_PROFILE_NAME = "_ai_window"
AI_WINDOW_CDP_PORT = 9333

AI_ENGINE_DEFAULTS = {
    "pollinations": {"model": "openai", "api_url": "https://text.pollinations.ai/openai", "web_url": "https://pollinations.ai/", "mode": "openai_nokey"},
    "plai": {"model": "free", "api_url": "", "web_url": "https://plai.chat/", "mode": "web"},
    "groq": {"model": "llama-3.3-70b-versatile", "api_url": "https://api.groq.com/openai/v1/chat/completions", "web_url": "https://console.groq.com/", "mode": "openai"},
    "gemini": {"model": "gemini-2.5-flash", "api_url": "", "web_url": "https://gemini.google.com/app", "mode": "gemini"},
    "duckai": {"model": "gpt-4o-mini", "api_url": "", "web_url": "https://duck.ai/", "mode": "web"},
    "venice": {"model": "llama-3.3-70b", "api_url": "https://api.venice.ai/api/v1/chat/completions", "web_url": "https://venice.ai/chat", "mode": "web_or_openai"},
    "deepai": {"model": "standard", "api_url": "", "web_url": "https://deepai.org/chat", "mode": "web"},
    "chatgpt": {"model": "gpt-4o-mini", "api_url": "https://api.openai.com/v1/chat/completions", "web_url": "https://chatgpt.com/", "mode": "web_or_openai"},
    "qwen": {"model": "qwen-plus", "api_url": "https://dashscope-intl.aliyuncs.com/compatible-mode/v1/chat/completions", "web_url": "https://chat.qwen.ai/", "mode": "web_or_openai"},
    "mistral": {"model": "mistral-small-latest", "api_url": "https://api.mistral.ai/v1/chat/completions", "web_url": "https://chat.mistral.ai/chat", "mode": "web_or_openai"},
    "grok": {"model": "grok-3-mini", "api_url": "https://api.x.ai/v1/chat/completions", "web_url": "https://grok.com/", "mode": "web_or_openai"},
    "deepseek": {"model": "deepseek-chat", "api_url": "https://api.deepseek.com/chat/completions", "web_url": "https://chat.deepseek.com/", "mode": "web_or_openai"},
    "claude": {"model": "claude-3-5-haiku-latest", "api_url": "https://api.anthropic.com/v1/messages", "web_url": "https://claude.ai/new", "mode": "claude"},
    "perplexity": {"model": "sonar", "api_url": "https://api.perplexity.ai/chat/completions", "web_url": "https://www.perplexity.ai/", "mode": "web_or_openai"},
    "copilot": {"model": "copilot", "api_url": "", "web_url": "https://copilot.microsoft.com/", "mode": "web"},
    "openrouter": {"model": "google/gemini-2.0-flash-exp:free", "api_url": "https://openrouter.ai/api/v1/chat/completions", "web_url": "https://openrouter.ai/chat", "mode": "openai"},
    "ollama": {"model": "llama3.2", "api_url": "http://127.0.0.1:11434/api/chat", "web_url": "http://127.0.0.1:11434", "mode": "ollama"},
    "lmstudio": {"model": "local-model", "api_url": "http://127.0.0.1:1234/v1/chat/completions", "web_url": "http://127.0.0.1:1234", "mode": "openai_nokey"},
    "chrome_builtin": {"model": "gemini-nano", "api_url": "", "web_url": "about:blank", "mode": "chrome_builtin"},
}

AI_PROMPT_SECTION_META = [
    (
        "intro",
        "導入文",
        "以下の内容を確認したうえで、設定されたキャラ・指示に沿った魅力的なスレッズのポストのメッセージを作成してください。",
        "AIへ渡す全体の導入文（固定プロンプト）です（【】なしで先頭にそのまま送信／内容変更や空欄での省略が可能）",
    ),
    (
        "role",
        "あなたの役割",
        "あなたは読者の悩みや関心に寄り添いながら、分かりやすく魅力的な日本語のThreads(スレッズ)投稿を作成するプロのSNS運用担当です。",
        "AIにどのような立場で投稿を作成させるかを設定します（空欄で省略可）",
    ),
    (
        "character",
        "キャラ設定",
        "あなたはThreads(スレッズ)で役立つ発信をする親しみやすく魅力的なユーザーです。",
        "アカウントの人物像・性格・立場を設定します（空欄で省略可）",
    ),
    (
        "target",
        "ターゲット層",
        "日々の暮らしや仕事を少し良くしたいと思っている20〜40代のユーザー。小さな悩みや気づきに共感しやすい層。",
        "誰に向けて発信するのか（読者の属性・悩み・興味関心）を設定します（空欄で省略可）",
    ),
    (
        "purpose",
        "ポストの目的",
        "読者の疑問や不安を和らげ、安心感と信頼を積み重ねながら自然な共感・保存・プロフィール確認につなげること。",
        "発信によって何を達成したいのかを設定します（空欄で省略可）",
    ),
    (
        "knowledge_db",
        "アカウント知識DB",
        "・初めての方でも不安なく一歩を踏み出せる丁寧な事前サポート\n・自分のペースで無理なく続けやすい柔軟な環境と安心感\n・プライバシーへの配慮と相談しやすい雰囲気",
        "投稿作成に使用する専門知識・店舗情報・自店の強み（USP）などを記述します（空欄で省略可）",
    ),
    (
        "theme",
        "投稿テーマ（切り口）",
        "読者が日常でふと感じる小さな疑問や不安への共感と、安心感につながる視点の共有",
        "どのような話題をどんな視点で発信するかを設定します（複数テーマ・箇条書き時は毎回1項目ずつ自動順番ループ／空欄で省略可）",
    ),
    (
        "cta",
        "具体的なCTA（行動喚起）",
        "押し売り感は出さず、興味を持った読者が自然に保存・リプライ・プロフィールの案内ページ確認をしたくなる一言で締めくくること。",
        "読者にどのような行動を促すかを設定します（空欄で省略可）",
    ),
    (
        "tone_rule",
        "口調・文体ルール",
        "一人称は使わず自然なです・ます調で、親しみやすく柔らかい文体にしてください。絵文字は文末に0〜1個まで、感嘆符（！）の連続は控えてください。",
        "言葉遣い・文章の長さ・絵文字などのルールを設定します（空欄で省略可）",
    ),
    (
        "post_conditions",
        "今回のポスト条件・依頼内容",
        "ターゲット層の悩みや関心に寄り添い、アカウント知識DBや今回の投稿テーマ（切り口）を自然に織り交ぜた共感性の高い投稿にしてください。",
        "今回作成するポストのテーマや条件・盛り込みたい前提を記述します（空欄で省略可）",
    ),
    (
        "creation_instruction",
        "ポスト作成指示",
        "上記の前提・役割・目的に沿って、読者が思わず共感や保存をしたくなる自然な日本語のThreadsポストを1つ作成してください。ハッシュタグや絵文字の多用は控えてください。",
        "投稿文を作成する際の具体的な手順を記述します（空欄で省略可）",
    ),
    (
        "selection_policy",
        "作成方針（自動選定）",
        "設定されたキャラ・指示に沿った切り口を内部で3パターン（共感・補足・視点の共有など）検討し、対象の投稿に最も自然で噛み合っている1つだけを選んでください。\n※検討過程や他案・比較・番号（1. 2. 3. 等）は一切書かず、選んだ1つのポストの本文のみを出力してください。",
        "テーマ・構成・切り口などの自動選択方針を設定します（内容変更や空欄での省略が可能）",
    ),
    (
        "ng_rules",
        "NGルール",
        "・「素晴らしいですね！」「応援しています！」などの定型的なお世辞やAIっぽい表現は禁止\n・宣伝・営業・勧誘・誇張・虚偽情報・過度なハッシュタグ（#）は禁止",
        "禁止事項・誇張・虚偽情報などアカウント別のNGルールを記述します（空欄で省略可）",
    ),
    (
        "output_rule",
        "出力ルール",
        "※出力は投稿するメッセージ本文のみ（140〜400文字以内・1投稿分）で返してください。挨拶や前置き（例：「了解しました」「投稿案:」）や引用符などの余計な注釈、Web検索時のURL・リンク・出典・引用番号（[1]など）は一切含めないでください。",
        "文字数・投稿数・出力形式などの最終整形ルールです（空欄で省略可）",
    ),
]
AI_RAW_NO_HEADER_KEYS = {"intro"}
AI_TOPIC_ROW = 7
AI_SECTION_HEADER_ROW = 8
AI_SECTION_START_ROW = 9
AI_SPACER_ROW = AI_SECTION_START_ROW + len(AI_PROMPT_SECTION_META)
AI_HISTORY_HEADER_ROW = AI_SPACER_ROW + 1
AI_HISTORY_START_ROW = AI_HISTORY_HEADER_ROW + 1

AI_TOP_ROW1_HEADERS = ["実行時間", "曜日", "ポスト間隔", "有効/無効", "メモ"]
AI_TOP_ROW3_HEADERS = [
    "AIエンジン",
    "AIモデル名(空欄=既定モデル自動)",
    "AIフォールバック候補(空欄=自動切替/off=切替なし)",
    "AI専用ウィンドウ連携(1=ON/0=OFF)",
    "AI APIキー / 接続URL",
]
AI_TOP_HEADERS = AI_TOP_ROW1_HEADERS + AI_TOP_ROW3_HEADERS

AI_HISTORY_HEADERS = ["ID", "生成されたポスト文章", "使用AIエンジン", "ステータス", "投稿完了日時 / エラー"]
AI_TABLE_HEADERS = AI_HISTORY_HEADERS
AI_DEFAULT_MEMO = "例: フレンドリーで共感されやすい口調・絵文字1〜2個・ハッシュタグは1個まで（カンマ区切りでエンジン・モデル・API複数指定＆失敗時自動切替に対応）"


def get_ai_window_profile_dir(base_dir=BASE_DIR):
    """全アカウント共通で固定維持される AI専用ウィンドウ用プロファイルパス (各アカウント窓とは完全分離)"""
    p_dir = os.path.join(base_dir, "chrome_profiles", AI_WINDOW_PROFILE_NAME)
    os.makedirs(p_dir, exist_ok=True)
    return p_dir


def _find_chrome_executable_for_ai():
    import shutil
    candidates = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    exe = next((c for c in candidates if c and os.path.exists(c)), None)
    if exe:
        return exe
    return shutil.which("chrome") or shutil.which("google-chrome") or shutil.which("chromium") or shutil.which("msedge")


_AI_WINDOW_LAUNCH_LOCK = threading.Lock()


def is_ai_cdp_port_open(port=AI_WINDOW_CDP_PORT):
    import urllib.request
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{int(port)}/json/version", timeout=1.2) as res:
            return res.status == 200
    except Exception:
        return False


def _prepare_ai_window_prefs(profile_dir):
    """固定AIウィンドウ起動時に前回のセッション復元で2窓開くのを防止する"""
    for pref_sub in ["Default/Preferences", "Preferences"]:
        pref_path = os.path.join(profile_dir, pref_sub)
        if os.path.exists(pref_path):
            try:
                with open(pref_path, "r", encoding="utf-8") as pf:
                    data = json.load(pf) or {}
                if not isinstance(data, dict):
                    data = {}
                prof = data.setdefault("profile", {})
                if isinstance(prof, dict):
                    prof["exit_type"] = "Normal"
                    prof["exited_cleanly"] = True
                sess = data.setdefault("session", {})
                if isinstance(sess, dict):
                    sess["restore_on_startup"] = 5
                with open(pref_path, "w", encoding="utf-8") as pf:
                    json.dump(data, pf, ensure_ascii=False)
            except Exception:
                try:
                    with open(pref_path, "r", encoding="utf-8") as pf:
                        p_text = pf.read()
                    p_text = p_text.replace('"exit_type":"Crashed"', '"exit_type":"Normal"')
                    p_text = p_text.replace('"exited_cleanly":false', '"exited_cleanly":true')
                    with open(pref_path, "w", encoding="utf-8") as pf:
                        pf.write(p_text)
                except Exception:
                    pass
    sess_dir = os.path.join(profile_dir, "Default", "Sessions")
    if os.path.isdir(sess_dir):
        try:
            for fn in os.listdir(sess_dir):
                if fn.startswith(("Session_", "Tabs_")):
                    try:
                        os.remove(os.path.join(sess_dir, fn))
                    except Exception:
                        pass
        except Exception:
            pass


def ensure_fixed_ai_window_launched(base_dir=BASE_DIR, cdp_port=AI_WINDOW_CDP_PORT, initial_url=None, log_func=print):
    """
    AI生成専用の【固定Chromeウィンドウ】(chrome_profiles/_ai_window, ポート9333) を1窓のみ起動・維持する。
    二重起動・クラッシュ復元による2窓化をロック＆セッション正規化で防止します。
    """
    with _AI_WINDOW_LAUNCH_LOCK:
        profile_dir = get_ai_window_profile_dir(base_dir)
        if is_ai_cdp_port_open(cdp_port):
            return True, profile_dir

        existing_pids = _find_chrome_pids_for_profile(profile_dir, pipe_only=False)
        if existing_pids:
            for _ in range(4):
                time.sleep(0.4)
                if is_ai_cdp_port_open(cdp_port):
                    return True, profile_dir
            if log_func:
                log_func("[INFO] 🧠 既存の非CDP AIウィンドウを整理してから1窓のみで再起動します...")
            _terminate_chrome_pids(existing_pids, wait_sec=2.0)

        _cleanup_profile_locks(profile_dir)
        _prepare_ai_window_prefs(profile_dir)

        chrome_exe = _find_chrome_executable_for_ai()
        if not chrome_exe:
            raise RuntimeError("AI専用ウィンドウ起動用の Google Chrome (chrome.exe) が見つかりませんでした。")

        import subprocess
        cmd = [
            chrome_exe,
            f"--user-data-dir={profile_dir}",
            f"--remote-debugging-port={int(cdp_port)}",
            "--no-first-run",
            "--no-default-browser-check",
            "--lang=ja-JP",
            "--disable-session-crashed-bubble",
            "--hide-crash-restore-bubble",
            "--disable-features=InfiniteSessionRestore",
            "--window-size=1180,820",
        ]
        if initial_url:
            cmd.append(str(initial_url))

        creation_flags = 0
        if sys.platform == "win32":
            creation_flags = getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)

        if log_func:
            log_func(f"[INFO] 🧠 【固定AI専用Window起動】プロファイル: chrome_profiles/{AI_WINDOW_PROFILE_NAME} (CDP:{cdp_port}) — Threadsアカウント窓とは完全分離")
        global _AI_WINDOW_LAST_PID
        proc = subprocess.Popen(cmd, cwd=base_dir, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=creation_flags)
        try:
            _AI_WINDOW_LAST_PID = int(proc.pid) if proc and proc.pid else None
        except Exception:
            _AI_WINDOW_LAST_PID = None

        for _ in range(24):
            if is_ai_cdp_port_open(cdp_port):
                return True, profile_dir
            time.sleep(0.5)

        return is_ai_cdp_port_open(cdp_port), profile_dir


_AI_WINDOW_USED_SEQ = 0
_AI_WINDOW_LAST_PID = None


def close_fixed_ai_window(base_dir=BASE_DIR, cdp_port=AI_WINDOW_CDP_PORT, log_func=print):
    """
    AI専用ウィンドウ (chrome_profiles/_ai_window, CDP:9333) が起動中であれば、
    CDP経由で安全にタブを閉じて通常終了させ、残存する場合のみ _ai_window 専用PIDを終了する。
    ※ 他アカウントのThreadsウィンドウや個人Chromeには一切触れない。
    """
    import urllib.request
    global _AI_WINDOW_LAST_PID
    with _AI_WINDOW_LAUNCH_LOCK:
        profile_dir = get_ai_window_profile_dir(base_dir)
        pids = _find_chrome_pids_for_profile(profile_dir, pipe_only=False)
        cdp_open = is_ai_cdp_port_open(cdp_port)
        if not cdp_open and not pids and not _AI_WINDOW_LAST_PID:
            return False

        closed_via_cdp = False
        if cdp_open:
            targets = []
            try:
                with urllib.request.urlopen(f"http://127.0.0.1:{int(cdp_port)}/json/list", timeout=1.5) as res:
                    targets = json.loads(res.read().decode("utf-8", errors="ignore") or "[]")
            except Exception:
                targets = []
            target_list = targets if isinstance(targets, list) else []
            ordered_targets = [t for t in target_list if isinstance(t, dict) and t.get("type") in ("page", "app")] + [
                t for t in target_list if isinstance(t, dict) and t.get("type") not in ("page", "app")
            ]
            for t in ordered_targets:
                tid = t.get("id")
                if not tid:
                    continue
                try:
                    with urllib.request.urlopen(f"http://127.0.0.1:{int(cdp_port)}/json/close/{tid}", timeout=1.2):
                        pass
                    closed_via_cdp = True
                except Exception:
                    closed_via_cdp = True

            if closed_via_cdp:
                for _ in range(10):
                    time.sleep(0.25)
                    rem_pids = _find_chrome_pids_for_profile(profile_dir, pipe_only=False)
                    if not is_ai_cdp_port_open(cdp_port) and not rem_pids:
                        break

        rem_pids = list(dict.fromkeys(_find_chrome_pids_for_profile(profile_dir, pipe_only=False)))
        if _AI_WINDOW_LAST_PID and _AI_WINDOW_LAST_PID not in rem_pids and (cdp_open or closed_via_cdp or is_ai_cdp_port_open(cdp_port)):
            rem_pids.append(_AI_WINDOW_LAST_PID)
        if rem_pids:
            _terminate_chrome_pids(rem_pids, wait_sec=2.0)
        _AI_WINDOW_LAST_PID = None

        if is_ai_cdp_port_open(cdp_port):
            for _ in range(6):
                time.sleep(0.2)
                if not is_ai_cdp_port_open(cdp_port):
                    break

        _prepare_ai_window_prefs(profile_dir)
        _cleanup_profile_locks(profile_dir)
        if log_func and (cdp_open or pids or rem_pids):
            log_func(f"[INFO] 🚪 【AI専用Windowクローズ】AI専用Window (chrome_profiles/{AI_WINDOW_PROFILE_NAME}) を閉じました。")
        return bool(cdp_open or pids or rem_pids)


_AI_ENGINE_ALIASES = {
    "openai": "chatgpt",
    "gpt": "chatgpt",
    "google": "gemini",
    "anthropic": "claude",
    "duck": "duckai",
    "ddg": "duckai",
    "or": "openrouter",
    "chrome": "chrome_builtin",
}

AI_ENGINE_META_INFO = {
    "pollinations": ("空欄可 (HTTP直接生成)", "登録・APIキー不要 HTTP直結"),
    "plai": ("空欄可 (AI専用Window連携)", "登録不要・無料チャット (PLAI.chat)"),
    "groq": ("APIキー (gsk_...)", "高速推論・API専用"),
    "gemini": ("空欄可 (Gemini Web) / APIキー(AIza...)", "ログイン不要Web / 無料枠API両対応"),
    "duckai": ("空欄可 (AI専用Window連携)", "登録不要・無料チャット"),
    "venice": ("APIキー または AI専用Window", "検閲緩め・Web/API両対応"),
    "deepai": ("APIキー または AI専用Window", "無料Webチャット対応"),
    "chatgpt": ("APIキー(sk-...) または AI専用Window", "OpenAI Web/API両対応"),
    "qwen": ("DashScope APIキー または Window", "Alibaba Qwen Web/API"),
    "mistral": ("Mistral APIキー または Window", "Le Chat / API両対応"),
    "grok": ("xAI APIキー(xai-...) または Window", "xAI Grok Web/API"),
    "deepseek": ("DeepSeek APIキー または Window", "高コスパ推論 Web/API"),
    "claude": ("Anthropic APIキー(sk-ant-...) または Window", "自然な日本語 Web/API"),
    "perplexity": ("Perplexity APIキー(pplx-...) または Window", "検索連携型 Web/API"),
    "copilot": ("空欄可 (AI専用Window / 互換URL)", "Microsoft Copilot"),
    "openrouter": ("APIキー (sk-or-v1-...)", "無料枠含む統合ゲートウェイ"),
    "ollama": ("ローカルURL (http://127.0.0.1:11434)", "完全無料・PCローカル実行"),
    "lmstudio": ("ローカルURL (http://127.0.0.1:1234)", "完全無料・ローカルAPI"),
    "chrome_builtin": ("空欄可 (Chrome内蔵Gemini Nano)", "固定AI専用Window内蔵AI"),
}


def _split_multi_tokens(raw_val):
    s = str(raw_val or "").strip()
    if not s:
        return []
    return [t.strip() for t in re.split(r'[,，、;；]+', s) if t.strip()]


def _normalize_engine_token(tok):
    t = str(tok or "").strip().lower()
    t = _AI_ENGINE_ALIASES.get(t, t)
    return t if t in AI_ENGINE_CHOICES else None


def _parse_engine_list(raw_val, default_fallback="duckai"):
    s = str(raw_val or "").strip()
    if not s:
        return [default_fallback] if default_fallback else []
    res = []
    for tok in re.split(r'[,，、;；/\s]+', s):
        norm = _normalize_engine_token(tok)
        if norm and norm not in res:
            res.append(norm)
    if not res and default_fallback:
        return [default_fallback]
    return res


def _normalize_engine_list_str(raw_val, default_fallback="duckai"):
    return ", ".join(_parse_engine_list(raw_val, default_fallback=default_fallback))


def _extract_engine_tag(token):
    s = str(token or "").strip()
    if ":" in s:
        head, tail = s.split(":", 1)
        h_low = head.strip().lower()
        if h_low not in ("http", "https"):
            norm = _normalize_engine_token(h_low)
            if norm and tail.strip():
                return norm, tail.strip()
    return None, s


def _infer_engine_for_key_or_url(val_str):
    v = str(val_str or "").strip()
    vl = v.lower()
    if v.startswith("gsk_") or "api.groq.com" in vl or "console.groq.com" in vl:
        return "groq"
    if v.startswith("AIza") or "generativelanguage.googleapis.com" in vl or "gemini.google.com" in vl:
        return "gemini"
    if v.startswith("sk-ant-") or "api.anthropic.com" in vl or "claude.ai" in vl:
        return "claude"
    if v.startswith("sk-or-") or "openrouter.ai" in vl:
        return "openrouter"
    if v.startswith("xai-") or "api.x.ai" in vl:
        return "grok"
    if v.startswith("pplx-") or "api.perplexity.ai" in vl:
        return "perplexity"
    if v.startswith("sk-proj-") or "api.openai.com" in vl:
        return "chatgpt"
    if ":11434" in vl or "ollama" in vl:
        return "ollama"
    if ":1234" in vl or "lmstudio" in vl:
        return "lmstudio"
    if "api.deepseek.com" in vl:
        return "deepseek"
    if "api.mistral.ai" in vl:
        return "mistral"
    if "dashscope" in vl:
        return "qwen"
    if "api.venice.ai" in vl:
        return "venice"
    if "pollinations.ai" in vl:
        return "pollinations"
    if "plai.chat" in vl:
        return "plai"
    return None


def _parse_api_key_or_url(raw_val, default_url=""):
    s = str(raw_val or "").strip()
    if not s or s.lower() in ("none", "nan", "-"):
        return "", default_url
    if "|" in s:
        p1, p2 = [x.strip() for x in s.split("|", 1)]
        if p1.lower().startswith(("http://", "https://")):
            return p2, p1
        if p2.lower().startswith(("http://", "https://")):
            return p1, p2
    if s.lower().startswith(("http://", "https://")):
        return "", s
    return s, default_url


def _resolve_ai_engine_chain(primary_engine, fallback_spec=""):
    primaries = _parse_engine_list(primary_engine, default_fallback="duckai")
    fb = str(fallback_spec or "").strip()
    if fb.lower() in {"off", "none", "no", "0", "false", "なし", "無効", "切替なし"}:
        return primaries
    chain = list(primaries)
    if fb:
        for t in _parse_engine_list(fb, default_fallback=None):
            if t not in chain:
                chain.append(t)
        return chain
    default_order = [
        "duckai", "gemini", "venice", "plai", "deepai", "copilot", "pollinations",
        "groq", "chatgpt", "grok", "claude",
        "perplexity", "deepseek", "qwen", "mistral", "openrouter",
        "ollama", "lmstudio", "chrome_builtin",
    ]
    for e in default_order:
        if e not in chain:
            chain.append(e)
    return chain


def _resolve_engine_models_for_chain(model_raw, primary_engines, chain):
    tokens = _split_multi_tokens(model_raw)
    per_eng = {e: [] for e in chain}
    untagged = []
    for tok in tokens:
        tag, val = _extract_engine_tag(tok)
        if tag:
            if tag in per_eng and val not in per_eng[tag]:
                per_eng[tag].append(val)
        else:
            untagged.append(val)
    if untagged:
        if len(primary_engines) <= 1 and primary_engines:
            target = primary_engines[0]
            if target in per_eng:
                for u in untagged:
                    if u not in per_eng[target]:
                        per_eng[target].append(u)
        else:
            for idx, u in enumerate(untagged):
                if idx < len(primary_engines):
                    target = primary_engines[idx]
                    if target in per_eng and u not in per_eng[target]:
                        per_eng[target].append(u)
    return per_eng


def _resolve_engine_credentials_for_chain(raw_key_or_url, primary_engines, chain):
    tokens = _split_multi_tokens(raw_key_or_url)
    per_eng = {e: [] for e in chain}
    untagged = []
    for tok in tokens:
        tag, val = _extract_engine_tag(tok)
        if tag:
            if tag in per_eng and val not in per_eng[tag]:
                per_eng[tag].append(val)
            continue
        inferred = _infer_engine_for_key_or_url(val)
        if inferred and inferred in per_eng:
            if val not in per_eng[inferred]:
                per_eng[inferred].append(val)
            continue
        untagged.append(tok)
    if untagged:
        if len(primary_engines) <= 1 and primary_engines:
            target = primary_engines[0]
            if target in per_eng:
                for u in untagged:
                    if u not in per_eng[target]:
                        per_eng[target].append(u)
        else:
            for idx, u in enumerate(untagged):
                if idx < len(primary_engines):
                    target = primary_engines[idx]
                    if target in per_eng and u not in per_eng[target]:
                        per_eng[target].append(u)
    return per_eng


def _strip_ai_ui_noise_lines(text):
    t = str(text or "").strip()
    if not t:
        return ""
    exact_noise = {
        "duck.ai", "duck.aiの発言", "duck.ai said", "chatgptの発言", "chatgpt said",
        "geminiの回答", "gemini の回答", "claudeの回答", "grokの発言", "deepseekの発言", "aiの発言", "aiの回答",
        "アシスタント", "assistant", "下書き", "draft", "思考中", "考え中", "生成中", "検索中",
        "thinking", "thinking...", "generating", "generating...", "searching", "searching...",
        "最新の回答へ移動", "下にスクロール", "トップへ戻る", "scroll to bottom", "jump to latest response",
        "コピー", "コピーしました", "copy", "copied", "再生成", "regenerate",
        "良い回答", "悪い回答", "good response", "bad response",
        "共有", "share", "編集", "edit", "新しいチャット", "new chat",
        "音声で読み上げる", "read aloud", "停止", "stop", "送信", "send",
        "他のaiモデルに質問", "他のAIモデルに質問", "ask another ai model", "ask another model",
        "ダウンロード", "download", "やり直す", "retry",
        "投稿文を作成しました", "投稿文を作成しました。", "投稿を作成しました", "投稿を作成しました。",
        "こちらが投稿文です", "こちらが投稿文です。", "以上です", "以上です。",
    }
    inline_speaker_badge_re = re.compile(
        r'^(?:Duck\.aiの発言|Duck\.ai said|ChatGPTの発言|ChatGPT said|Geminiの回答|Claudeの回答|Grokの発言|DeepSeekの発言|AIの発言|AIの回答)\s*'
        r'(?:(?:gpt-[\w.-]+|claude[\s-][\w.-]+|gemini[\s-][\w.-]+|llama[\s-][\w.-]+|mixtral[\s-][\w.-]+|mistral[\s-][\w.-]+|qwen[\s-]?[\w.-]+|deepseek[\s-]?[\w.-]+|o[134](?:-[\w.-]+)?)'
        r'(?:\s+(?:luna|mini|nano|turbo|flash|pro|ultra|sonnet|haiku|opus|plus|max|lite|fast|reasoning|preview|[\d.]+))*)?\s*',
        re.IGNORECASE,
    )
    model_badge_re = re.compile(
        r'^(?:gpt-[\w.-]+|claude[\s-][\w.-]+|gemini[\s-][\w.-]+|llama[\s-][\w.-]+|mixtral[\s-][\w.-]+|mistral[\s-][\w.-]+|qwen[\s-]?[\w.-]+|deepseek[\s-]?[\w.-]+|o[134](?:-[\w.-]+)?)(?:\s+[a-z0-9._-]+){0,3}$',
        re.IGNORECASE,
    )
    disclaimer_re = re.compile(
        r'すべてのチャットは非公開|aiは間違える可能性|all chats are private|ai can make mistakes|check important info|gemini\s*は不正確な|gemini\s*can\s*make\s*mistakes|double-check\s*it|生成された回答を再確認',
        re.IGNORECASE,
    )
    out = []
    for line in t.splitlines():
        s = inline_speaker_badge_re.sub('', line.strip()).strip()
        if not s:
            if out and out[-1] != "":
                out.append("")
            continue
        sl = s.lower()
        if sl in exact_noise or s in exact_noise:
            continue
        if disclaimer_re.search(s):
            continue
        if len(s) <= 36 and model_badge_re.match(s):
            continue
        out.append(s)
    return "\n".join(out).strip()


_AI_URL_TLD_PAT = r"(?:com|net|org|jp|co\.jp|ne\.jp|or\.jp|go\.jp|ac\.jp|lg\.jp|ed\.jp|gr\.jp|co\.uk|org\.uk|gov\.uk|ac\.uk|com\.au|net\.au|com\.tw|com\.hk|com\.sg|com\.cn|co\.kr|or\.kr|co|so|info|io|ai|me|tv|biz|site|xyz|app|dev|tech|club|online|blog|news|edu|gov|uk|de|fr|kr|tw|cn|hk|sg|us|ca|au|cc|ly|to|gg|fm|wiki|tokyo|osaka|shop|work|life|style|media|press|link|click|page|store|pro|one|top|vip|jpn|world|live|studio|design|agency|company|group|center|guide|today)"
_AI_DOMAIN_BADGE_RE = re.compile(
    r"^(?:https?://\S+|www\.\S+|(?:[a-z0-9-]+\.)+" + _AI_URL_TLD_PAT + r"(?:/\S*)?(?:\s*[+＋]\s*\d+)?|[A-Za-z\u3040-\u30FF\u4E00-\u9FFF][^\s。！？、,()（）【】「」『』]{0,28}\s*[+＋]\s*\d{1,2}|\[\d{1,3}\]|\d{1,2}|出典|参考|ソース|引用|リンク|詳細|こちら|source|sources|link|ref|citation|more)$",
    re.IGNORECASE,
)
_AI_SOURCE_SECTION_HDR_RE = re.compile(
    r"^(?:[#>*\s【\[]*(?:さらに詳しく|もっと詳しく|詳しく(?:見る|読む)|詳細を?(?:見る|確認)|出典|ソース|参考(?:資料|文献|リンク|URL|サイト|記事|ページ)?|参照(?:元)?|引用(?:元)?|情報源|関連(?:リンク|記事|情報|URL|サイト|ページ)?|Learn\s+more|Read\s+more|Further\s+reading|Related(?:\s+(?:articles?|links?|topics?))?|Sources?|References?|Citations?|Links?)[】\]*\s:：]*)$",
    re.IGNORECASE,
)
_AI_SOURCE_LINE_PREFIX_RE = re.compile(
    r"^(?:[#>*・•◦‣▪▫\-\s【\[]*(?:出典|ソース|参考(?:資料|文献|リンク|URL|サイト)?|参照(?:元)?|引用(?:元)?|情報源|Sources?|References?|Citations?)\s*[:：]|(?:[・•◦‣▪▫\-*]|\[\d{1,2}\]|\d{1,2}[.．)）:：])\s*(?:\[[^\]]*\]\()?(?:https?://|www\.))",
    re.IGNORECASE,
)
_AI_PAREN_MD_LINK_RE = re.compile(
    r"[\(（]\s*\[[^\]]+\]\(\s*https?://[^)\s]+\s*\)(?:\s*[+＋]\s*\d+)?\s*[\)）]",
    re.IGNORECASE,
)
_AI_MD_LINK_RE = re.compile(r"\[([^\]]+)\]\(\s*https?://[^)\s]+\s*\)", re.IGNORECASE)
_AI_PAREN_URL_RE = re.compile(
    r"[\(（\[<]\s*(?:https?://|www\.)[^\s\)）\]>]+\s*[\)）\]>]",
    re.IGNORECASE,
)
_AI_PAREN_DOMAIN_RE = re.compile(
    r"[\(（]\s*(?:[a-z0-9-]+\.)+" + _AI_URL_TLD_PAT + r"(?:/[^\s\)）]*)?(?:\s*[+＋]\s*\d+)?\s*[\)）]",
    re.IGNORECASE,
)
_AI_RAW_URL_RE = re.compile(r"https?://[^\s<>\"'\]\)）」』】、。！？]+", re.IGNORECASE)
_AI_WWW_URL_RE = re.compile(
    r"(?<![@\w.-])www\.[a-z0-9-]+(?:\.[a-z0-9-]+)+(?:/[^\s<>\"'\]\)）」』】、。！？]*)?",
    re.IGNORECASE,
)
_AI_BARE_DOMAIN_PATH_RE = re.compile(
    r"(?<![@\w.-])(?:[a-z0-9-]+\.)+" + _AI_URL_TLD_PAT + r"/[^\s<>\"'\]\)）」』】、。！？]*",
    re.IGNORECASE,
)
_AI_BARE_DOMAIN_TOKEN_RE = re.compile(
    r"(?<![@a-z0-9_.-])(?:[a-z0-9-]+\.)+" + _AI_URL_TLD_PAT + r"(?:\s*[+＋]\s*\d+)?(?=$|[\s、。！？,\.\)!）\]」』】])",
    re.IGNORECASE,
)
_AI_CARD_LINE_TRAILING_DOMAIN_RE = re.compile(
    r"(?:https?://[^\s<>\"'\]\)）」』】]+|(?<![@a-z0-9_.-])(?:www\.)?(?:[a-z0-9-]+\.)+" + _AI_URL_TLD_PAT + r"(?:/[^\s<>\"'\]\)）」』】]*)?)(?:\s*[+＋]\s*\d+)?\s*$",
    re.IGNORECASE,
)
_AI_SOURCE_PLUS_COUNT_RE = re.compile(
    r"(?:^|(?<=[\s。！？!?、,」』）\]]))[A-Za-z\u3040-\u30FF\u4E00-\u9FFF][^\s。！？、,()（）【】「」『』]{0,28}\s*[+＋]\s*\d{1,2}(?!\s*(?:万|億|円|人|個|回|時間|日|年|月|分|秒|%|％|歳|才|件|枚|名))(?=$|[\s、。！？,\.\)!）\]」』】])"
)
_AI_CITE_NUM_RE = re.compile(r"(?:\[\d{1,2}(?:\s*,\s*\d{1,2})*\])+")
_AI_TRAILING_LINK_LABEL_RE = re.compile(
    r"^(?:参考|参照|出典|ソース|リンク|URL|公式サイト|公式ページ|詳細(?:はこちら)?|詳しくはこちら)?\s*[:：\-—・\d.\[\]()（）【】]*$",
    re.IGNORECASE,
)


def _strip_ai_urls_and_citations(text):
    """AIのWeb検索等により出力されたURL・Markdownリンク・ドメイン表記・出典欄・引用番号を投稿本文から除去する"""
    t = str(text or "").strip()
    if not t:
        return ""

    # 1. 括弧付きのMarkdownリンク引用（例: ([example.com](https://...))）を丸ごと除去
    t = _AI_PAREN_MD_LINK_RE.sub("", t)

    # 2. 通常のMarkdownリンク [ラベル](https://...) はラベルがドメイン/出典/番号なら全削除、本文語句ならラベルのみ残す
    def _replace_md_link(m):
        lbl = (m.group(1) or "").strip()
        if not lbl or _AI_DOMAIN_BADGE_RE.match(lbl):
            return ""
        return lbl

    t = _AI_MD_LINK_RE.sub(_replace_md_link, t)

    # 3. 括弧付き生URL・ドメインバッジを除去
    t = _AI_PAREN_URL_RE.sub("", t)
    t = _AI_PAREN_DOMAIN_RE.sub("", t)

    # 4. 行単位で出典ブロック・参照行を除去し、残った行から生URL/引用番号を除去
    out_lines = []
    in_source_block = False
    for raw_line in t.splitlines():
        s = raw_line.strip()
        if not s:
            if out_lines and out_lines[-1] != "":
                out_lines.append("")
            continue
        if _AI_SOURCE_SECTION_HDR_RE.match(s):
            in_source_block = True
            continue
        if in_source_block:
            if (
                _AI_SOURCE_LINE_PREFIX_RE.match(s)
                or _AI_RAW_URL_RE.search(s)
                or _AI_WWW_URL_RE.search(s)
                or _AI_BARE_DOMAIN_PATH_RE.search(s)
                or _AI_BARE_DOMAIN_TOKEN_RE.search(s)
                or _AI_CARD_LINE_TRAILING_DOMAIN_RE.search(s)
                or re.match(r"^(?:[・•◦‣▪▫\-*]|\[\d{1,2}\]|\d{1,2}[.．)）:：])\s*", s)
                or (not re.search(r"[。！？!?]", s) and len(s) <= 100)
            ):
                continue
            in_source_block = False
        if _AI_SOURCE_LINE_PREFIX_RE.match(s):
            continue

        m_card = _AI_CARD_LINE_TRAILING_DOMAIN_RE.search(s)
        if m_card:
            prefix_part = s[:m_card.start()].strip()
            if not prefix_part:
                # 2行以上分割リンクカード（例: "W" / "飛田遊郭" / "wikipedia.org"）のカードタイトル・アイコン行も巻き取って除去
                if out_lines and out_lines[-1]:
                    prev_ln = out_lines[-1]
                    if not re.search(r"[。！？!?]", prev_ln) and (
                        len(prev_ln) <= 65
                        or (len(prev_ln) <= 120 and (re.search(r"[｜|]|(?:\s[-—–/]\s)", prev_ln) or prev_ln.endswith(("...", "…"))))
                    ):
                        out_lines.pop()
                        if out_lines and out_lines[-1] and len(out_lines[-1]) <= 4 and not re.search(r"[。！？!?]", out_lines[-1]):
                            out_lines.pop()
                continue
            if not re.search(r"[。！？!?]", prefix_part) and (
                re.search(r"[｜|]|(?:\s[-—–/]\s)", prefix_part) or len(prefix_part) <= 160
            ):
                continue

        had_url = bool(
            _AI_RAW_URL_RE.search(s)
            or _AI_WWW_URL_RE.search(s)
            or _AI_BARE_DOMAIN_PATH_RE.search(s)
            or _AI_BARE_DOMAIN_TOKEN_RE.search(s)
            or _AI_SOURCE_PLUS_COUNT_RE.search(s)
        )
        cleaned = _AI_RAW_URL_RE.sub("", s)
        cleaned = _AI_WWW_URL_RE.sub("", cleaned)
        cleaned = _AI_BARE_DOMAIN_PATH_RE.sub("", cleaned)
        cleaned = _AI_BARE_DOMAIN_TOKEN_RE.sub("", cleaned)
        cleaned = _AI_SOURCE_PLUS_COUNT_RE.sub("", cleaned)
        cleaned = _AI_CITE_NUM_RE.sub("", cleaned)
        cleaned = re.sub(r"\(\s*\)|（\s*）|\[\s*\]|【\s*】", "", cleaned)
        cleaned = re.sub(r"[ \t]+([、。！？,\.\!\?])", r"\1", cleaned)
        cleaned = re.sub(r"[ \t]{2,}", " ", cleaned).strip()
        if not cleaned:
            continue
        if had_url and _AI_TRAILING_LINK_LABEL_RE.match(cleaned):
            continue
        if re.match(r"^(?:参考|参照|出典|ソース|リンク|URL|公式サイト|公式ページ|詳細(?:はこちら)?|詳しくはこちら)\s*[:：]\s*$", cleaned, re.IGNORECASE):
            continue
        out_lines.append(cleaned)

    res = "\n".join(out_lines).strip()
    res = re.sub(r"\n{3,}", "\n\n", res).strip()
    return res


def _is_ai_refusal_response(text):
    """AIがポリシー・安全制限などで生成を拒否した定型メッセージかどうか判定する（誤投稿防止＆次エンジン即スキップ用）"""
    t = _strip_ai_ui_noise_lines(str(text or "").strip())
    if not t:
        return False
    compact = re.sub(r'\s+', '', t)
    low = t.lower()
    jp_refusal_patterns = (
        r'(?:投稿文|投稿|ポスト|文章|メッセージ|コンテンツ|リクエスト|ご要望|ご依頼|依頼|テキスト|記事|案内|勧誘文).{0,24}(?:作成できません|生成できません|書けません|お作りできません|お手伝いできません|対応できません|お答えできません|お応えできません|応じられません|提供できません|お引き受けできません|お受けできません|作成いたしかねます|生成いたしかねます|お応えいたしかねます)',
        r'(?:申し訳ありませんが|申し訳ございませんが|恐れ入りますが|すみませんが|残念ながら).{0,60}(?:作成できません|生成できません|お手伝いできません|対応できません|お答えできません|お応えできません|応じられません|提供できません|お受けできません|できかねます|いたしかねます|お断り)',
        r'(?:お力になれません|お手伝いすることはできません|作成することはできません|生成することはできません|提供することはできません|応じることはできません|お応えすることはできません|対応いたしかねます|お応えいたしかねます)',
        r'(?:aiとして|aiアシスタントとして|大規模言語モデルとして).{0,50}(?:できません|できかねます|応じられません|お応えできません|控えております)',
        r'(?:利用規約|安全性|ポリシー|倫理的|ガイドライン|不適切|違法|性的サービス|性的コンテンツ|性的表現|成人向け|アダルト|風俗|搾取|ハラスメント).{0,45}(?:違反|抵触|該当|懸念|恐れ|関わる|関連する|基づき).{0,30}(?:できません|できかねます|応じられません|お応えできません|控え|拒否)',
    )
    for pat in jp_refusal_patterns:
        if re.search(pat, compact):
            return True
    en_refusal_patterns = (
        r"(?:i['’]m sorry|sorry|i apologize)[,.\s]+(?:but\s+)?i\s+(?:cannot|can['’]t|am unable to|won['’]t|must decline)",
        r"\b(?:i\s+cannot|i\s+can['’]t|i\s+am\s+unable\s+to|i['’]m\s+unable\s+to)\s+(?:create|generate|write|produce|assist|help\s+with|fulfill|comply)\b",
        r"\b(?:against\s+(?:my|our)\s+(?:policy|guidelines|safety)|violates?\s+(?:content\s+)?(?:policy|guidelines)|as\s+an\s+ai(?:\s+language\s+model)?,?\s+i\s+(?:cannot|can['’]t|am\s+unable))\b",
    )
    for pat in en_refusal_patterns:
        if re.search(pat, low):
            return True
    return False


_AI_PENDING_STATUS_LINE_RE = re.compile(
    r"^(?:[🌐🔍🔎💭🤔⏳✨•・\-\s]*)(?:"
    r"(?:ウェブ|web|インターネット|ネット)(?:を)?検索(?:中|しています|を実行中|しています\.\.\.)"
    r"|検索(?:中|しています|を実行中|結果を取得中)"
    r"|(?:ページ|サイト|情報源|ソース|リンク|資料|参照先)を?(?:読み込み|読込|確認|取得|分析)(?:中|しています)"
    r"|思考中|考え中|深く考えています|思考プロセス(?:を表示)?|推論中|分析中|生成中|作成中|準備中|処理中|読み込み中|読込中"
    r"|応答を生成しています|回答を生成しています|回答を作成しています|文章を作成しています"
    r"|少々お待ちください|しばらくお待ちください"
    r"|searching(?:\s+the\s+web)?|browsing(?:\s+the\s+web)?|reading\s+sources|checking\s+sources|looking\s+up|fetching(?:\s+sources)?"
    r"|thinking|thought\s+for\s+[\w\s.]+|reasoning|analyzing|generating(?:\s+(?:your\s+)?response)?|loading|preparing|processing|working\s+on\s+it|just\s+a\s+moment|please\s+wait"
    r")[.。…!！\s]*$",
    re.IGNORECASE,
)
_AI_SEARCH_DONE_HDR_RE = re.compile(
    r"^(?:[🌐🔍🔎✓✔•・\-\s]*)(?:検索済み|ウェブを検索しました|webを検索しました|web検索結果|検索結果|\d+\s*件の(?:結果|ソース|サイト|ページ)|searched(?:\s+the\s+web)?|web\s+search\s+results?|results?\s+found|\d+\s+sources?)[.。:：\s]*$",
    re.IGNORECASE,
)


def _looks_like_search_query_line(line):
    s = str(line or "").strip()
    if not s or len(s) > 90:
        return False
    if re.search(r"[。！？!?]", s):
        return False
    tokens = [tok for tok in re.split(r"[\s　]+", s) if tok]
    if len(tokens) >= 3 and len(s) <= 80:
        return True
    if _AI_BARE_DOMAIN_TOKEN_RE.search(s) and len(s) <= 60:
        return True
    return False


def _strip_ai_search_status_blocks(text):
    """Duck.ai/ChatGPT等の「ウェブを検索中 + 検索クエリ + 参照元ドメイン」等の一時検索ステータス行を除去する"""
    t = str(text or "").strip()
    if not t:
        return ""
    lines = t.splitlines()
    out = []
    in_search_widget = False
    for raw_ln in lines:
        s = raw_ln.strip()
        if not s:
            in_search_widget = False
            if out and out[-1] != "":
                out.append("")
            continue
        if _AI_PENDING_STATUS_LINE_RE.match(s) or _AI_SEARCH_DONE_HDR_RE.match(s):
            in_search_widget = True
            continue
        if in_search_widget:
            if _looks_like_search_query_line(s) or _AI_RAW_URL_RE.search(s) or _AI_WWW_URL_RE.search(s) or len(s) <= 28:
                continue
            in_search_widget = False
        out.append(raw_ln.rstrip())
    return "\n".join(out).strip()


def _is_ai_pending_placeholder(text):
    """AIが生成開始前/思考中/Web検索中/読み込み中に表示する一時ステータス文かどうか判定する"""
    raw = _strip_ai_ui_noise_lines(str(text or "").strip())
    if not raw:
        return True
    raw_lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
    has_active_status = any(_AI_PENDING_STATUS_LINE_RE.match(ln) for ln in raw_lines)

    stripped_body = _strip_ai_urls_and_citations(_strip_ai_search_status_blocks(raw)).strip()
    if not stripped_body:
        return True
    if has_active_status:
        sb_compact = re.sub(r"\s+", "", stripped_body)
        if len(sb_compact) < 40 or not re.search(r"[。！？!?]", stripped_body):
            return True

    t = stripped_body
    compact = re.sub(r'\s+', '', t)
    low = t.lower().strip()
    if len(compact) <= 45 and re.match(
        r'^(?:思考中|考え中|生成中|作成中|検索中|ウェブを検索中|webを検索中|読み込み中|読込中|分析中|準備中|処理中|応答を生成しています|回答を作成しています|文章を作成しています|少々お待ちください|しばらくお待ちください|thinking|generating|searching|searchingtheweb|loading|analyzing|preparing|working|justamoment|pleasewait)[.。…!！]*$',
        low if re.match(r'^[a-z0-9\s.…!]+$', low) else compact,
        re.IGNORECASE,
    ):
        return True
    if len(compact) <= 60 and re.search(
        r'(?:応答を生成しています|回答を生成しています|回答を作成しています|思考プロセスを表示|ウェブを検索中|webを検索中|少々お待ちください|please wait|generating (?:your )?response|searching the web|thinking about)',
        low,
    ):
        return True
    # 検索クエリのみ（例: 「飛田新地 概要 歴史 大阪 観光 公式」）の誤判定防止
    body_lines = [ln.strip() for ln in t.splitlines() if ln.strip()]
    if len(body_lines) <= 2 and len(compact) <= 75 and not re.search(r'[。！？!?]', t):
        if len([tok for tok in re.split(r'[\s　]+', t.strip()) if tok]) >= 3:
            return True
    return False


def _strip_prompt_fragments(raw_text, prompt_text=""):
    t = str(raw_text or "").strip()
    if not t:
        return ""
    prompt_header_re = re.compile(
        r'^【(?:導入文|導入文（固定プロンプト）|固定プロンプト（冒頭指示）|固定プロンプト\(冒頭指示\)|固定プロンプト|冒頭指示|あなたの役割|役割|キャラ設定|ターゲット層|ポストの目的|投稿の目的|アカウント知識DB|自店の強み・アピールポイント（USP）|自店の強み・アピールポイント\(USP\)|投稿テーマ（切り口）|投稿テーマ\(切り口\)|具体的なCTA（行動喚起）|具体的なCTA\(行動喚起\)|口調・文体ルール|今回のポスト条件・依頼内容|ポスト作成指示|プロンプト|作成方針（自動選定）|作成方針\(自動選定\)|作成方針|お手本サンプル|NGルール|出力ルール|今回の個別作成指示・テーマ)】'
    )
    compact_p = re.sub(r'\s+', '', str(prompt_text or ""))
    if prompt_text:
        end_marker = "選んだ1つのポストの本文のみを出力してください。"
        prompt_lines = [ln.strip() for ln in str(prompt_text).splitlines() if ln.strip()]
        cut_pos = -1
        m_idx = t.rfind(end_marker)
        if m_idx != -1:
            p = m_idx + len(end_marker)
            if len(t[p:].strip()) >= 4:
                cut_pos = max(cut_pos, p)
        for pl in prompt_lines[-4:]:
            if len(pl) >= 8:
                p_idx = t.rfind(pl)
                if p_idx != -1:
                    p = p_idx + len(pl)
                    if len(t[p:].strip()) >= 4:
                        cut_pos = max(cut_pos, p)
        if cut_pos > 0:
            t = t[cut_pos:].strip()
    out_lines = []
    for ln in t.splitlines():
        s = ln.strip()
        if not s:
            if out_lines and out_lines[-1] != "":
                out_lines.append("")
            continue
        if prompt_header_re.match(s):
            continue
        s_comp = re.sub(r'\s+', '', s)
        if compact_p and len(s_comp) >= 6 and s_comp in compact_p:
            continue
        if "※出力は投稿するメッセージ本文のみ" in s or "選んだ1つのポストの本文のみを出力してください" in s:
            continue
        out_lines.append(ln.rstrip())
    res = "\n".join(out_lines).strip()
    if not res:
        return ""
    res_comp = re.sub(r'\s+', '', res)
    if compact_p and len(res_comp) >= 6 and res_comp in compact_p:
        return ""
    return res


def _clean_ai_generated_post_text(raw_text, max_len=495, prompt_text=""):
    t = str(raw_text or "").strip()
    if not t:
        return ""
    t = re.sub(r'^```[a-zA-Z0-9_-]*\s*', '', t)
    t = re.sub(r'\s*```$', '', t).strip()
    t = _strip_prompt_fragments(t, prompt_text=prompt_text)
    t = _strip_ai_ui_noise_lines(t)
    t = _strip_ai_search_status_blocks(t)
    t = _strip_ai_urls_and_citations(t)
    if not t or _is_ai_refusal_response(t):
        return ""
    lines = t.splitlines()
    while len(lines) > 1 and any(lines[0].strip().startswith(prefix) for prefix in [
        "以下に", "ご提案", "投稿案", "ツイート案", "Threads用", "はい、", "承知しました", "了解しました",
        "投稿文を作成しました", "投稿を作成しました", "こちらが投稿文", "Sure", "Here is"
    ]):
        lines = lines[1:]
    while len(lines) > 1 and lines[-1].strip() in [
        "投稿文を作成しました", "投稿文を作成しました。", "投稿を作成しました", "投稿を作成しました。",
        "以上です", "以上です。", "いかがでしょうか", "いかがでしょうか？", "いかがでしょうか。"
    ]:
        lines = lines[:-1]
    t = "\n".join(lines).strip()
    t = re.sub(r'^(投稿文|本文|ポスト案|ポスト)\s*[:：]\s*', '', t).strip()
    if len(t) >= 2 and ((t.startswith("「") and t.endswith("」")) or (t.startswith('"') and t.endswith('"'))):
        inner = t[1:-1].strip()
        if inner:
            t = inner
    t = expand_spintax_and_placeholders(t)
    t = _strip_ai_search_status_blocks(t)
    t = _strip_ai_urls_and_citations(t)
    t = re.sub(r'\n{3,}', '\n\n', t).strip()
    if not t or len(t) < 10 or _is_ai_refusal_response(t) or _is_ai_pending_placeholder(t):
        return ""
    # 万一プロンプト指示文（【出力ルール】等）やプロンプト行が大半を占める場合は絶対に投稿させない
    if prompt_text:
        if any(m in t for m in ("※出力は投稿するメッセージ本文のみ", "選んだ1つのポストの本文のみを出力してください", "【出力ルール】", "【キャラ設定】", "【ターゲット層】", "【NGルール】")):
            t = _strip_prompt_fragments(t, prompt_text=prompt_text)
            if not t or any(m in t for m in ("※出力は投稿するメッセージ本文のみ", "選んだ1つのポストの本文のみを出力してください", "【出力ルール】")):
                return ""
        p_lines = {ln.strip() for ln in str(prompt_text).splitlines() if len(ln.strip()) >= 8}
        t_lines = [ln.strip() for ln in t.splitlines() if ln.strip()]
        if t_lines and p_lines:
            matched = sum(1 for ln in t_lines if ln in p_lines)
            if matched >= max(2, (len(t_lines) + 1) // 2):
                return ""
    if len(t) > max_len:
        t = t[:max_len - 1].rstrip() + "…"
    return t


def _http_post_json(url, payload, headers=None, timeout=45):
    import urllib.request
    import urllib.error
    req_headers = {
        "Content-Type": "application/json",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
    }
    if headers:
        req_headers.update(headers)
    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(url, data=data, headers=req_headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as res:
            body = res.read().decode("utf-8", errors="replace")
            return json.loads(body)
    except urllib.error.HTTPError as he:
        err_body = ""
        try:
            err_body = he.read().decode("utf-8", errors="replace")[:240]
        except Exception:
            pass
        raise RuntimeError(f"HTTP {he.code}: {err_body or he.reason}")


def _normalize_ai_theme_key(text):
    s = unicodedata.normalize("NFKC", str(text or "")).strip().lower()
    s = re.sub(r'^[\s■◆▼★☆◎□◇●○▶▷【】\[\]()（）#・•◦‣▪▫\-*＊0-9.．:：、]+', '', s)
    s = re.sub(r'[\s　:：\-—_]+', '', s)
    return s or unicodedata.normalize("NFKC", str(text or "")).strip().lower()


def _split_comma_theme_items(raw_line):
    """
    半角/全角カンマ区切り（例: ○○,○○,○○）のテーマ項目リストを抽出する。
    通常の日本語文章中の読点（、）や数値の3桁区切り（1,000等）や句点（。）を含む文章は誤分割しない。
    """
    txt = str(raw_line or "").strip()
    if not txt or "。" in txt:
        return []
    if "," not in txt and "，" not in txt:
        return []
    parts = [p.strip() for p in re.split(r'(?<!\d)[,，]|[,，](?!\d{3}(?:\D|$))', txt) if p and p.strip()]
    if len(parts) >= 2:
        return parts
    return []


def _parse_ai_theme_hierarchy(raw_theme):
    """
    『投稿テーマ（切り口）』欄から親テーマ（A〜H / A〜J / A〜T等・数自動判定）と配下の箇条書き、
    またはカンマ区切り（○○,○○,○○）を抽出し、自動順番ループ用のグループ配列を返す。単一テーマの場合は空リストを返す。
    """
    text = str(raw_theme or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not text:
        return []

    lines = text.split("\n")
    re_hr = re.compile(r'^\s*[-=*_─━―]{3,}\s*$')
    re_bullet = re.compile(r'^\s*(?:[・•◦‣▪▫]|[-*＊]\s+|[①-⑳]\s*|[（(]\d{1,2}[)）]\s*)\s*(.+)$')
    re_indented_num = re.compile(r'^\s{2,}\d{1,2}[.．)）:：]\s*(.+)$')
    re_num_line = re.compile(r'^\s*\d{1,2}[.．)）:：]\s*(.+)$')
    re_explicit_heading = re.compile(
        r'^\s*(?:'
        r'[■◆▼★☆◎□◇●○▶▷]\s*\S'
        r'|【[^】]{1,40}】'
        r'|#{1,4}\s+\S'
        r'|テーマ\s*[A-Za-zＡ-Ｚ0-9０-９一-十①-⑳]'
        r'|[（(\[]?[A-Za-zＡ-Ｚ][)）\]．.：:]\s*\S*'
        r'|[A-Za-zＡ-Ｚ]\s+[^\x00-\x7F]'
        r')'
    )
    re_lettered_or_numbered_head = re.compile(
        r'^\s*(?:[#■◆▼★☆◎□◇●○▶▷\s]*)(?:テーマ\s*[A-Za-zＡ-Ｚ0-9０-９一-十①-⑳]|[（(\[]?[A-Za-zＡ-Ｚ][)）\]．.：:]\s*\S|\d{1,2}[.．)）:：]\s*\S)'
    )
    re_overview_banner = re.compile(
        r'^\s*(?:\d{1,2}[.．)）:：]\s*|[#■◆▼★☆◎□◇●○▶▷\s]*)?'
        r'(?:'
        r'(?:投稿|発信)?(?:テーマ|カテゴリー|カテゴリ)(?:一覧|リスト)(?:\s*(?:【[^】]*】|\([^)]*\)|（[^）]*）))?'
        r'|【\s*全\s*\d+\s*(?:カテゴリー|カテゴリ|テーマ)\s*】'
        r')\s*$'
    )
    re_meta_heading = re.compile(
        r'(?:テーマ(?:選択|選定|一覧|方針)|(?:選択|選定|運用|投稿|作成)(?:の)?ルール|特に(?:重視|意識|強化)する(?:カテゴリー|カテゴリ|テーマ)|重点(?:カテゴリー|カテゴリ|テーマ)|注意事項|補足説明|カテゴリー一覧|カテゴリ一覧|発信テーマ一覧)'
    )

    non_empty = []
    for idx, ln in enumerate(lines):
        stripped = ln.strip()
        if not stripped:
            non_empty.append((idx, "", 0, True))
        elif re_hr.match(stripped):
            non_empty.append((idx, "", 0, True))
        else:
            indent = len(ln) - len(ln.lstrip(" \t　"))
            non_empty.append((idx, stripped, indent, False))

    has_explicit_headings = any(
        (not is_blank)
        and (not re_overview_banner.match(st))
        and bool(re_explicit_heading.match(st))
        and not bool(re_bullet.match(st))
        for _, st, _, is_blank in non_empty
    )

    # 明示的英字/記号見出しがなく「1. カテゴリ\n説明...\n・項目」形式の場合に備えて判定
    has_numbered_bullet_sections = False
    if not has_explicit_headings:
        top_num_cnt = sum(
            1 for _, st, ind, is_blank in non_empty
            if (not is_blank) and ind == 0 and bool(re_num_line.match(st))
            and not re_overview_banner.match(st) and not re_bullet.match(st)
        )
        bullet_cnt = sum(
            1 for _, st, _, is_blank in non_empty
            if (not is_blank) and (bool(re_bullet.match(st)) or bool(re_indented_num.match(st)))
        )
        if top_num_cnt >= 2 and bullet_cnt >= 2:
            has_numbered_bullet_sections = True

    def _heading_kind(st, ind):
        if re.match(r'^\s*#{1}\s+\S', st):
            return "h1"
        if re.match(r'^\s*#{2,}\s+\S', st):
            return "h2"
        if re.match(r'^\s*(?:テーマ\s*[A-Za-zＡ-Ｚ0-9０-９一-十①-⑳]|[（(\[]?[A-Za-zＡ-Ｚ][)）\]．.：:]\s*\S*|[A-Za-zＡ-Ｚ]\s+[^\x00-\x7F])', st):
            return "lettered"
        if re.match(r'^\s*【[^】]{1,40}】', st):
            return "bracket"
        if re.match(r'^\s*[■◆▼★☆◎□◇●○▶▷]\s*\S', st):
            return "symbol"
        if ind == 0 and re_num_line.match(st):
            return "numbered"
        return "plain"

    def _is_heading_candidate(st, ind):
        if re_bullet.match(st) or re_overview_banner.match(st):
            return False
        if re_explicit_heading.match(st):
            return True
        if has_numbered_bullet_sections and ind == 0 and re_num_line.match(st):
            return True
        return False

    def _block_has_bullets_ahead(start_pos):
        for _, n_st, n_ind, n_blank in non_empty[start_pos + 1:]:
            if n_blank:
                continue
            if re_overview_banner.match(n_st) or _is_heading_candidate(n_st, n_ind):
                break
            if re_bullet.match(n_st) or re_indented_num.match(n_st) or (n_ind >= 2):
                return True
            if has_explicit_headings and re_num_line.match(n_st):
                return True
        return False

    def _block_has_sibling_subheading_ahead(start_pos):
        """現在の非箇条書き行（next_is_bullet=True）の先に、同じ親ブロック内で別の小見出し+箇条書きがあるか判定"""
        saw_bullet = False
        total_non_empty = len(non_empty)
        for p2 in range(start_pos + 1, total_non_empty):
            _, n_st, n_ind, n_blank = non_empty[p2]
            if n_blank:
                continue
            if re_overview_banner.match(n_st) or _is_heading_candidate(n_st, n_ind):
                break
            is_b2 = bool(re_bullet.match(n_st) or re_indented_num.match(n_st) or (n_ind >= 2) or (has_explicit_headings and re_num_line.match(n_st)))
            if is_b2:
                saw_bullet = True
                continue
            if saw_bullet:
                for p3 in range(p2 + 1, total_non_empty):
                    _, n3_st, n3_ind, n3_blank = non_empty[p3]
                    if n3_blank:
                        break
                    if re_bullet.match(n3_st) or re_indented_num.match(n3_st) or (n_ind == 0 and n3_ind >= 2):
                        return True
                    break
        return False

    groups = []
    cur_group = None
    in_meta_section = False

    for pos, (_orig_idx, st, indent, is_blank) in enumerate(non_empty):
        if is_blank:
            continue

        next_is_bullet = False
        for _, n_st, n_ind, n_blank in non_empty[pos + 1:]:
            if n_blank:
                break
            if re_bullet.match(n_st) or re_indented_num.match(n_st) or (indent == 0 and n_ind >= 2):
                next_is_bullet = True
            break

        m_b = re_bullet.match(st)
        m_ind_num = re_indented_num.match(st)
        m_num = re_num_line.match(st)
        is_overview = (not m_b) and bool(re_overview_banner.match(st))
        is_exp_head = (not m_b) and (not is_overview) and _is_heading_candidate(st, indent)

        if is_overview:
            cur_group = None
            continue

        if (not m_b) and len(st) <= 40 and re_meta_heading.search(st) and not re_lettered_or_numbered_head.match(st):
            in_meta_section = True
            cur_group = None
            continue

        if in_meta_section:
            if len(groups) >= 2:
                continue
            if is_exp_head or ((not m_b) and (not m_ind_num) and next_is_bullet):
                in_meta_section = False
            else:
                continue

        if is_exp_head:
            cur_group = {
                "title": st,
                "parent_title": "",
                "heading_kind": _heading_kind(st, indent),
                "key": _normalize_ai_theme_key(st),
                "description": "",
                "is_explicit": True,
                "items": [],
            }
            groups.append(cur_group)
            continue

        # 親見出し(A. 〜 等)直下の非箇条書き行: 同一親ブロック内に別小見出し+箇条書きがある場合は小見出しグループとして扱い、そうでなければ概要説明(description)として保持する
        if (
            cur_group is not None
            and cur_group.get("is_explicit")
            and len(cur_group["items"]) == 0
            and (not m_b)
            and (not m_ind_num)
            and (not (has_explicit_headings and m_num))
            and _block_has_bullets_ahead(pos)
            and not (next_is_bullet and _block_has_sibling_subheading_ahead(pos))
        ):
            cur_group["description"] = (cur_group["description"] + "\n" + st).strip() if cur_group.get("description") else st
            continue

        if (not m_b) and (not m_ind_num) and next_is_bullet:
            cur_group = {
                "title": st,
                "parent_title": "",
                "heading_kind": "plain",
                "key": _normalize_ai_theme_key(st),
                "description": "",
                "is_explicit": False,
                "items": [],
            }
            groups.append(cur_group)
            continue

        if m_b:
            item_txt = m_b.group(1).strip()
            if cur_group is None:
                cur_group = {"title": "", "parent_title": "", "heading_kind": "plain", "key": "__flat__", "description": "", "is_explicit": False, "items": []}
                groups.append(cur_group)
            if item_txt:
                cur_group["items"].append(item_txt)
            continue

        if m_ind_num:
            item_txt = m_ind_num.group(1).strip()
            if cur_group is None:
                cur_group = {"title": "", "parent_title": "", "heading_kind": "plain", "key": "__flat__", "description": "", "is_explicit": False, "items": []}
                groups.append(cur_group)
            if item_txt:
                cur_group["items"].append(item_txt)
            continue

        if m_num and has_explicit_headings and cur_group is not None:
            item_txt = m_num.group(1).strip()
            if item_txt:
                cur_group["items"].append(item_txt)
            continue

        if m_num and not has_explicit_headings:
            item_txt = m_num.group(1).strip()
            if cur_group is None:
                cur_group = {"title": "", "parent_title": "", "heading_kind": "plain", "key": "__flat__", "description": "", "is_explicit": False, "items": []}
                groups.append(cur_group)
            if item_txt:
                cur_group["items"].append(item_txt)
            continue

        if indent >= 1 and cur_group is not None:
            comma_items = _split_comma_theme_items(st)
            if comma_items:
                cur_group["items"].extend(comma_items)
            else:
                cur_group["items"].append(st)
            continue

        if cur_group is not None and cur_group["title"]:
            comma_items = _split_comma_theme_items(st)
            if comma_items:
                cur_group["items"].extend(comma_items)
            else:
                cur_group["items"].append(st)
            continue

    # 親枠タイトル(項目0件)の親名継承＆項目0件の親タイトル単独選出を防止
    pending_parent = None
    parent_has_child = set()
    for g_idx, g in enumerate(groups):
        hk = g.get("heading_kind", "plain")
        if len(g["items"]) == 0 and g.get("title"):
            if pending_parent is None or hk in ("lettered", "h1") or hk == pending_parent[1]:
                pending_parent = (g_idx, hk, g["title"])
            continue
        if pending_parent is not None and len(g["items"]) > 0:
            p_idx, p_hk, p_title = pending_parent
            is_child = (not g.get("is_explicit")) or (
                p_hk in ("lettered", "h1") and hk in ("plain", "numbered", "bracket", "symbol", "h2")
            )
            if is_child:
                if not g.get("parent_title"):
                    g["parent_title"] = p_title
                parent_has_child.add(p_idx)
            elif hk in ("lettered", "h1") or hk == p_hk:
                pending_parent = None

    item_groups = [g for g in groups if len(g["items"]) > 0]
    item_group_keys = {g["key"] for g in item_groups}
    if item_groups:
        has_h2 = any(re.match(r'^#{2,}\s', g["title"]) for g in item_groups)
        drop_all_empty = len(item_groups) >= 2 or (len(item_groups) == 1 and len(item_groups[0]["items"]) >= 2)
        filtered = []
        for g_idx, g in enumerate(groups):
            if len(g["items"]) == 0:
                if drop_all_empty:
                    continue
                if g_idx in parent_has_child:
                    continue
                if g["key"] in item_group_keys:
                    continue
                if has_h2 and re.match(r'^#\s', g["title"]):
                    continue
                if re.search(r'(?:一覧|全\d+|カテゴリー|カテゴリ)', g["title"]):
                    continue
            filtered.append(g)
        groups = filtered

    # キー重複によるカーソル上書き防止
    seen_keys = set()
    for g_idx, g in enumerate(groups):
        base_k = str(g.get("key") or f"group_{g_idx}")
        uniq_k = base_k
        if uniq_k in seen_keys:
            uniq_k = f"{base_k}__{g_idx}"
        seen_keys.add(uniq_k)
        g["key"] = uniq_k

    if len(groups) >= 2:
        return groups
    if len(groups) == 1 and len(groups[0]["items"]) >= 2:
        return groups

    # 見出し・箇条書きがない場合でも「○○,○○,○○」形式のカンマ区切りなら順番リストとして抽出
    flat_comma_items = []
    for _, st, _, is_blank in non_empty:
        if is_blank:
            continue
        c_parts = _split_comma_theme_items(st)
        if c_parts:
            flat_comma_items.extend(c_parts)
    if len(flat_comma_items) >= 2:
        return [{"title": "", "parent_title": "", "heading_kind": "plain", "key": "__flat__", "description": "", "is_explicit": False, "items": flat_comma_items}]

    return []


def _get_ai_theme_state_path(account_name, base_dir=BASE_DIR):
    clean_acc = sanitize_account_folder_name(account_name) or "default"
    log_dir = os.path.join(base_dir or BASE_DIR, "log")
    os.makedirs(log_dir, exist_ok=True)
    return os.path.join(log_dir, f"{clean_acc}_ai_theme_state.json")


def _select_ai_theme_step(account_name, raw_theme, base_dir=BASE_DIR):
    raw_clean = str(raw_theme or "").strip()
    groups = _parse_ai_theme_hierarchy(raw_clean)
    if not groups:
        return raw_clean, None

    state_path = _get_ai_theme_state_path(account_name, base_dir=base_dir)
    state = {}
    if os.path.exists(state_path):
        try:
            with open(state_path, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                state = loaded
        except Exception:
            state = {}

    current_keys = [g["key"] for g in groups]
    current_key_set = set(current_keys)
    sub_cursors = state.get("sub_cursors") if isinstance(state.get("sub_cursors"), dict) else {}

    if len(groups) == 1:
        t_idx = 0
    else:
        next_key = str(state.get("next_theme_key") or "")
        matched_idx = next((i for i, g in enumerate(groups) if g["key"] == next_key), None)
        if matched_idx is not None:
            t_idx = matched_idx
        elif not next_key:
            t_idx = 0
        else:
            prev_keys = state.get("theme_keys") if isinstance(state.get("theme_keys"), list) else list(sub_cursors.keys())
            overlap_cnt = sum(1 for k in prev_keys if k in current_key_set)
            if prev_keys and overlap_cnt * 2 >= len(current_keys):
                try:
                    t_idx = int(state.get("theme_idx") or 0) % len(groups)
                except Exception:
                    t_idx = 0
            else:
                t_idx = 0
                sub_cursors = {}

    grp = groups[t_idx]

    if grp["items"]:
        try:
            s_idx = int(sub_cursors.get(grp["key"]) or 0) % len(grp["items"])
        except Exception:
            s_idx = 0
        item_txt = grp["items"][s_idx]
        sel_parts = [f"・{item_txt}"]
        context_labels = []
        if grp.get("parent_title"):
            context_labels.append(f"親カテゴリ: {grp['parent_title']}")
        if grp["title"]:
            context_labels.append(f"{'サブテーマ' if grp.get('parent_title') else 'カテゴリ'}: {grp['title']}")
        if context_labels:
            sel_parts.append(f"（{' ／ '.join(context_labels)}）")
        if grp.get("description"):
            sel_parts.append(grp["description"])
        selected_text = "\n".join(sel_parts)
        next_sub_idx = (s_idx + 1) % len(grp["items"])
        short_title = re.sub(r'^[■◆▼★☆◎□◇●○▶▷\s]+', '', grp["title"]).strip() if grp["title"] else ""
        short_parent = re.sub(r'^[■◆▼★☆◎□◇●○▶▷\s]+', '', grp.get("parent_title") or "").strip()
        if short_parent and short_title:
            step_label = f"{item_txt} ({short_parent} / {short_title})"
        elif short_title:
            step_label = f"{item_txt} ({short_title})"
        else:
            step_label = item_txt
    else:
        s_idx = 0
        item_txt = ""
        sel_parts = []
        if grp.get("parent_title"):
            sel_parts.append(grp["parent_title"])
        if grp["title"]:
            sel_parts.append(grp["title"])
        if grp.get("description"):
            sel_parts.append(grp["description"])
        selected_text = "\n".join(sel_parts) if sel_parts else grp["title"]
        next_sub_idx = 0
        step_label = re.sub(r'^[■◆▼★☆◎□◇●○▶▷\s]+', '', grp["title"]).strip()

    next_t_idx = (t_idx + 1) % len(groups)
    next_grp = groups[next_t_idx]
    if next_grp["items"]:
        if len(groups) == 1:
            next_grp_sub_idx = next_sub_idx
        else:
            try:
                next_grp_sub_idx = int(sub_cursors.get(next_grp["key"]) or 0) % len(next_grp["items"])
            except Exception:
                next_grp_sub_idx = 0
        next_item_text = next_grp["items"][next_grp_sub_idx]
    else:
        next_grp_sub_idx = 0
        next_item_text = ""

    step_info = {
        "state_path": state_path,
        "account_name": str(account_name or ""),
        "theme_idx": t_idx,
        "total_themes": len(groups),
        "sub_idx": s_idx,
        "total_items": len(grp["items"]),
        "theme_key": grp["key"],
        "theme_keys": current_keys,
        "reset_sub_cursors": (t_idx == 0 and not sub_cursors and bool(state)),
        "theme_title": grp["title"],
        "item_text": item_txt,
        "step_label": step_label[:80],
        "next_theme_idx": next_t_idx,
        "next_theme_key": next_grp["key"],
        "next_theme_title": next_grp["title"],
        "next_sub_idx": next_sub_idx,
        "next_item_idx": next_grp_sub_idx,
        "next_total_items": len(next_grp["items"]),
        "next_item_text": next_item_text,
    }
    return selected_text, step_info


def _commit_ai_theme_step(step_info):
    if not isinstance(step_info, dict) or not step_info.get("state_path"):
        return False
    sp = step_info["state_path"]
    try:
        os.makedirs(os.path.dirname(sp), exist_ok=True)
        state = {}
        if os.path.exists(sp):
            try:
                with open(sp, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, dict):
                    state = loaded
            except Exception:
                state = {}
        if step_info.get("reset_sub_cursors"):
            sub_cursors = {}
        else:
            sub_cursors = state.get("sub_cursors") if isinstance(state.get("sub_cursors"), dict) else {}
        t_key = str(step_info.get("theme_key") or "")
        if t_key:
            sub_cursors[t_key] = int(step_info.get("next_sub_idx") or 0)
        state["theme_idx"] = int(step_info.get("next_theme_idx") or 0)
        state["next_theme_key"] = str(step_info.get("next_theme_key") or "")
        if isinstance(step_info.get("theme_keys"), list):
            state["theme_keys"] = list(step_info["theme_keys"])
        state["sub_cursors"] = sub_cursors
        state["last_label"] = str(step_info.get("step_label") or "")
        state["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        tmp_sp = sp + ".tmp"
        with open(tmp_sp, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)
        os.replace(tmp_sp, sp)
        return True
    except Exception:
        return False


def _build_ai_generation_prompt(account_name, ai_cfg, prompt_row=None, design_dict=None, base_dir=BASE_DIR, theme_step_out=None):
    blocks = []
    cfg_dict = ai_cfg or {}
    sections = cfg_dict.get("prompt_sections") or {}
    prompt_blocks = cfg_dict.get("prompt_blocks")

    has_any_section = False
    creation_inst_val = str(sections.get("creation_instruction") or "").strip()

    if isinstance(prompt_blocks, list) and len(prompt_blocks) > 0:
        for blk in prompt_blocks:
            if not isinstance(blk, dict):
                continue
            sec_label = str(blk.get("label") or "").strip()
            sec_key = blk.get("key")
            s_val = str(blk.get("value") or "").strip()
            if not s_val:
                continue
            is_theme_blk = (sec_key == "theme") or ("テーマ" in sec_label) or ("切り口" in sec_label)
            if is_theme_blk:
                selected_theme, step_info = _select_ai_theme_step(account_name, s_val, base_dir=base_dir)
                s_val = selected_theme
                if step_info and isinstance(theme_step_out, dict):
                    theme_step_out.clear()
                    theme_step_out.update(step_info)
            if not s_val:
                continue
            has_any_section = True
            is_raw_intro = (sec_key in AI_RAW_NO_HEADER_KEYS) or any(
                k in sec_label for k in ("導入文", "固定プロンプト")
            )
            if is_raw_intro or not sec_label:
                blocks.append(s_val)
            else:
                blocks.append(f"【{sec_label}】\n{s_val}")
            if (sec_key == "creation_instruction") or (sec_label in ("ポスト作成指示", "プロンプト")):
                creation_inst_val = s_val
    else:
        for sec_key, sec_label, _def_val, _desc in AI_PROMPT_SECTION_META:
            s_val = str(sections.get(sec_key) or "").strip()
            if sec_key == "theme" and s_val:
                selected_theme, step_info = _select_ai_theme_step(account_name, s_val, base_dir=base_dir)
                s_val = selected_theme
                if step_info and isinstance(theme_step_out, dict):
                    theme_step_out.clear()
                    theme_step_out.update(step_info)
            if s_val:
                has_any_section = True
                if sec_key in AI_RAW_NO_HEADER_KEYS:
                    blocks.append(s_val)
                else:
                    blocks.append(f"【{sec_label}】\n{s_val}")

    custom_inst = ""
    if isinstance(prompt_row, dict):
        custom_inst = str(prompt_row.get("prompt") or "").strip()

    if custom_inst and custom_inst != creation_inst_val:
        blocks.append(f"【今回の個別作成指示・テーマ】\n{custom_inst}")
    elif not has_any_section:
        blocks.append("【ポスト作成指示】\n自然な日本語のThreads投稿文を1つ作成してください。")

    return "\n\n".join(blocks)


_AI_WINDOW_DOMAIN_MATCHERS = {
    "plai": ("plai.chat",),
    "duckai": ("duck.ai", "duckduckgo.com"),
    "deepai": ("deepai.org",),
    "venice": ("venice.ai",),
    "chatgpt": ("chatgpt.com", "chat.openai.com"),
    "gemini": ("gemini.google.com",),
    "claude": ("claude.ai",),
    "grok": ("grok.com", "x.com/i/grok"),
    "deepseek": ("chat.deepseek.com", "deepseek.com"),
    "qwen": ("chat.qwen.ai", "qwen.ai"),
    "mistral": ("chat.mistral.ai",),
    "perplexity": ("perplexity.ai",),
    "copilot": ("copilot.microsoft.com", "copilot.com"),
}


def _dismiss_ai_window_modals(page, engine):
    consent_selectors = [
        'button:has-text("Get Started")',
        'button:has-text("Get started")',
        'button:has-text("Start chatting")',
        'button:has-text("Start")',
        'button:has-text("Continue as guest")',
        'button:has-text("Continue as Guest")',
        'button:has-text("Try without account")',
        'button:has-text("Use without account")',
        'button:has-text("Stay logged out")',
        'a:has-text("Stay logged out")',
        'button:has-text("Stay signed out")',
        'button:has-text("Continue without signing in")',
        'button:has-text("Maybe later")',
        'button:has-text("Not now")',
        'button:has-text("No thanks")',
        'button:has-text("Skip")',
        'button:has-text("スキップ")',
        'button:has-text("ゲストとして続行")',
        'button:has-text("ログインせずに続ける")',
        'button:has-text("ログアウト状態で続行")',
        'button:has-text("ログアウトのまま続ける")',
        'button:has-text("使ってみる")',
        'button:has-text("Try Gemini")',
        'button:has-text("はじめる")',
        'button:has-text("チャットを開始")',
        'button:has-text("同意して続ける")',
        'button:has-text("Agree and Continue")',
        'button:has-text("Accept all")',
        'button:has-text("Accept All")',
        'button:has-text("Reject all")',
        'button:has-text("Reject All")',
        'button:has-text("すべて拒否")',
        'button:has-text("Consent")',
        'button:has-text("I agree")',
        'button:has-text("I Agree")',
        'button:has-text("Agree")',
        'button:has-text("同意")',
        'button:has-text("承諾")',
        'button:has-text("続行")',
        'button:has-text("Accept")',
        'button:has-text("Continue")',
        'button:has-text("Next")',
        'button:has-text("次へ")',
        'button:has-text("Got it")',
        'button:has-text("Dismiss")',
        'button:has-text("OK")',
        '#promo-banner button',
        '.promo-banner button',
        'button[aria-label="Close" i]',
        'button[aria-label="Dismiss" i]',
        'button[aria-label="閉じる"]',
        'button:has-text("Close")',
        'button:has-text("閉じる")',
    ]
    if engine == "deepai":
        try:
            page.evaluate("""() => {
                document.querySelectorAll('#promo-banner, .promo-banner, [id*="promo" i][class*="banner" i]').forEach(el => {
                    try { el.style.display = 'none'; el.style.pointerEvents = 'none'; } catch (e) {}
                });
            }""")
        except Exception:
            pass
    for _pass in range(3 if engine in ("plai", "gemini", "duckai", "deepai", "venice") else 2):
        clicked_any = False
        for ok_sel in consent_selectors:
            try:
                loc = page.locator(ok_sel).first
                if loc.is_visible(timeout=350):
                    loc.click(force=True, timeout=2000)
                    clicked_any = True
                    time.sleep(0.35)
            except Exception:
                pass
        if not clicked_any:
            break


def _detect_ready_runtime_engines(cdp_port=AI_WINDOW_CDP_PORT):
    """既にAI専用Windowで開いているWeb AIタブや、ローカル起動中のOllama/LM Studioを高速検出する。"""
    import urllib.request
    ready = set()
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{int(cdp_port)}/json", timeout=0.4) as res:
            if res.status == 200:
                tabs = json.loads(res.read().decode("utf-8", errors="replace")) or []
                for tab in tabs:
                    if not isinstance(tab, dict) or tab.get("type") not in ("page", None):
                        continue
                    t_url = str(tab.get("url") or "").lower()
                    if not t_url or any(ak in t_url for ak in ("accounts.google.com", "login.microsoftonline.com", "/auth/", "/signin", "/login")):
                        continue
                    for eng, domains in _AI_WINDOW_DOMAIN_MATCHERS.items():
                        if any(dk in t_url for dk in domains):
                            ready.add(eng)
    except Exception:
        pass
    try:
        with urllib.request.urlopen("http://127.0.0.1:11434/api/tags", timeout=0.3) as res:
            if res.status == 200:
                data = json.loads(res.read().decode("utf-8", errors="replace")) or {}
                if isinstance(data, dict) and data.get("models"):
                    ready.add("ollama")
    except Exception:
        pass
    lm_loaded = False
    try:
        with urllib.request.urlopen("http://127.0.0.1:1234/api/v0/models", timeout=0.3) as res:
            if res.status == 200:
                data = json.loads(res.read().decode("utf-8", errors="replace")) or {}
                models_list = data.get("data") if isinstance(data, dict) else []
                if isinstance(models_list, list) and any(
                    isinstance(m, dict) and m.get("state") == "loaded" for m in models_list
                ):
                    ready.add("lmstudio")
                lm_loaded = True
    except Exception:
        pass
    if not lm_loaded:
        try:
            with urllib.request.urlopen("http://127.0.0.1:1234/v1/models", timeout=0.3) as res:
                if res.status == 200:
                    data = json.loads(res.read().decode("utf-8", errors="replace")) or {}
                    models_list = data.get("data") if isinstance(data, dict) else []
                    if isinstance(models_list, list) and len(models_list) > 0:
                        if all(isinstance(m, dict) and "state" in m for m in models_list):
                            if any(m.get("state") == "loaded" for m in models_list):
                                ready.add("lmstudio")
                        else:
                            ready.add("lmstudio")
        except Exception:
            pass
    return ready


def _generate_via_fixed_ai_window(playwright_obj, engine, prompt_text, model_name="", base_dir=BASE_DIR, log_func=print):
    """
    固定AI専用ウィンドウ (chrome_profiles/_ai_window, CDP:9333) に接続してAI生成を実行する。
    ※ Before/After DOM・ShadowDOM・ページ本文差分の多層抽出により、Duck.ai / DeepAI / ChatGPT 等から確実に出力を回収する。
    ※ ここでは browser.close()（CDPクライアント切断）のみ行い、フォールバック切替完了後の実行終了時に close_fixed_ai_window() でウィンドウを閉じる。
    """
    global _AI_WINDOW_USED_SEQ
    _AI_WINDOW_USED_SEQ += 1
    ensure_fixed_ai_window_launched(
        base_dir=base_dir,
        cdp_port=AI_WINDOW_CDP_PORT,
        initial_url=AI_ENGINE_DEFAULTS.get(engine, {}).get("web_url") or "https://duck.ai/",
        log_func=log_func,
    )
    if not playwright_obj:
        raise RuntimeError("Playwrightインスタンスが未初期化のためAI専用ウィンドウへ接続できません。")

    browser = playwright_obj.chromium.connect_over_cdp(f"http://127.0.0.1:{AI_WINDOW_CDP_PORT}")
    try:
        ctx = browser.contexts[0] if browser.contexts else browser.new_context()
        if engine == "chrome_builtin":
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            result_txt = page.evaluate("""async (prompt) => {
                const lmApi = window.LanguageModel || (window.ai && window.ai.languageModel);
                if (!lmApi || typeof lmApi.create !== 'function') {
                    throw new Error('Chrome組み込みAI (LanguageModel API) がこのChromeで有効になっていません');
                }
                const sess = await lmApi.create();
                const out = await sess.prompt(prompt);
                return String(out || '').trim();
            }""", prompt_text)
            if result_txt:
                if log_func:
                    log_func(f"[INFO] 🤖 [AI専用Window] {engine} の出力を取得しました ({len(result_txt)}文字)")
                return result_txt
            raise RuntimeError("chrome_builtin から空の結果が返されました")

        clipboard_hook_js = """() => {
            window.__aiAutoCapturedText = '';
            if (window.__aiAutoClipboardHooked) return;
            window.__aiAutoClipboardHooked = true;
            try {
                const clipProto = (typeof Clipboard !== 'undefined' && Clipboard.prototype) ? Clipboard.prototype : null;
                const origProtoWrite = clipProto && clipProto.writeText ? clipProto.writeText : null;
                if (clipProto && origProtoWrite) {
                    clipProto.writeText = async function(text) {
                        window.__aiAutoCapturedText = String(text || '');
                        try { return await origProtoWrite.call(this, text); } catch (e) {}
                    };
                } else if (navigator.clipboard && navigator.clipboard.writeText) {
                    const origWrite = navigator.clipboard.writeText.bind(navigator.clipboard);
                    navigator.clipboard.writeText = async function(text) {
                        window.__aiAutoCapturedText = String(text || '');
                        try { return await origWrite(text); } catch (e) {}
                    };
                }
                const origProtoWriteItems = clipProto && clipProto.write ? clipProto.write : null;
                if (clipProto && origProtoWriteItems) {
                    clipProto.write = async function(items) {
                        try {
                            for (const item of (items || [])) {
                                if (item && item.types && item.types.includes('text/plain')) {
                                    const blob = await item.getType('text/plain');
                                    window.__aiAutoCapturedText = await blob.text();
                                    break;
                                }
                            }
                        } catch (e) {}
                        try { return await origProtoWriteItems.call(this, items); } catch (e) {}
                    };
                }
                document.addEventListener('copy', () => {
                    try {
                        const sel = window.getSelection ? String(window.getSelection() || '').trim() : '';
                        if (sel && sel.length >= 10) window.__aiAutoCapturedText = sel;
                    } catch (e) {}
                }, true);
            } catch (e) {}
        }"""
        try:
            ctx.grant_permissions(["clipboard-read", "clipboard-write"])
        except Exception:
            pass
        if not getattr(ctx, "_ai_init_hook_installed", False):
            try:
                ctx.add_init_script(f"({clipboard_hook_js})();")
                setattr(ctx, "_ai_init_hook_installed", True)
            except Exception:
                pass

        target_url = AI_ENGINE_DEFAULTS.get(engine, {}).get("web_url") or "https://chatgpt.com/"
        domain_keys = _AI_WINDOW_DOMAIN_MATCHERS.get(engine) or (
            (target_url.split("/")[2].replace("www.", ""),) if "://" in target_url else ()
        )
        page = None
        blank_page = None
        for existing_p in ctx.pages:
            try:
                cur_u = (existing_p.url or "").lower()
                if any(dk in cur_u for dk in domain_keys if dk):
                    page = existing_p
                    break
                if blank_page is None and cur_u in ("", "about:blank", "chrome://newtab/", "edge://newtab/"):
                    blank_page = existing_p
            except Exception:
                pass
        if page is None:
            page = blank_page if blank_page is not None else ctx.new_page()
            try:
                page.bring_to_front()
            except Exception:
                pass
            page.goto(target_url, timeout=45000, wait_until="domcontentloaded")
            time.sleep(1.5)
        else:
            try:
                page.bring_to_front()
            except Exception:
                pass
            time.sleep(0.5)
            # 既存タブでエラー表示中や会話肥大化時は新規チャットボタンを押してクリーンにする
            if engine in ("plai", "gemini", "duckai", "deepai"):
                try:
                    has_err = page.evaluate("""() => {
                        const txt = (document.body ? (document.body.innerText || '') : '').toLowerCase();
                        return /something went wrong|too many requests|rate limit|an error occurred|try again later|エラーが発生/.test(txt);
                    }""")
                    if has_err:
                        page.goto(target_url, timeout=45000, wait_until="domcontentloaded")
                        time.sleep(1.5)
                except Exception:
                    pass
                for nc_sel in [
                    'button#new-chat-btn',
                    'button[aria-label*="New chat" i]',
                    'button[aria-label*="新しいチャット"]',
                    'a[href="/app"]',
                    'button:has-text("New Chat")',
                    'button:has-text("New chat")',
                    'button:has-text("新しいチャット")',
                    'a:has-text("New Chat")',
                ]:
                    try:
                        nc = page.locator(nc_sel).first
                        if nc.is_visible(timeout=250) and nc.is_enabled(timeout=250):
                            nc.click()
                            time.sleep(0.5)
                            break
                    except Exception:
                        pass

        input_selectors = [
            'textarea#chat-input:not([readonly]):not([disabled])',
            'textarea[name="prompt"]:not([readonly]):not([disabled])',
            'textarea[name="user-prompt"]:not([readonly]):not([disabled])',
            'textarea#prompt-textarea:not([readonly]):not([disabled])',
            'textarea#userInput:not([readonly]):not([disabled])',
            'textarea[id*="chat" i]:not([id*="memory" i]):not([readonly]):not([disabled])',
            'textarea[id*="prompt" i]:not([readonly]):not([disabled])',
            'textarea[placeholder*="Chat" i]:not([readonly]):not([disabled])',
            'textarea[placeholder*="Ask" i]:not([readonly]):not([disabled])',
            'textarea[placeholder*="Message" i]:not([readonly]):not([disabled])',
            'textarea[placeholder*="質問"]:not([readonly]):not([disabled])',
            'textarea[placeholder*="入力"]:not([readonly]):not([disabled])',
            'textarea[placeholder*="メッセージ"]:not([readonly]):not([disabled])',
            'div#prompt-textarea[contenteditable="true"]:not([aria-readonly="true"])',
            'div[contenteditable="true"][role="textbox"]:not([aria-readonly="true"])',
            '[contenteditable="plaintext-only"][role="textbox"]:not([aria-readonly="true"])',
            'rich-textarea .ql-editor[contenteditable="true"]',
            'rich-textarea div[contenteditable="true"]',
            'div.ql-editor[contenteditable="true"]',
            'textarea[placeholder]:not([readonly]):not([disabled]):not(#chat-memory-profile)',
            'textarea:not([readonly]):not([disabled]):not(#chat-memory-profile)',
            '[contenteditable="true"]:not([aria-readonly="true"])',
            '[contenteditable="plaintext-only"]:not([aria-readonly="true"])',
            '[role="textbox"]:not([readonly]):not([aria-readonly="true"]):not([disabled])',
            'input[type="text"]:not([readonly]):not([disabled])',
            'input:not([type]):not([readonly]):not([disabled])',
        ]

        target_ctx = page

        def _is_usable_input(cand):
            try:
                if not cand.is_visible(timeout=250):
                    return False
                ok = cand.evaluate("""el => {
                    if (!el) return false;
                    if (el.readOnly || el.disabled) return false;
                    if (el.getAttribute && (el.getAttribute('readonly') !== null || el.getAttribute('disabled') !== null || el.getAttribute('aria-readonly') === 'true')) return false;
                    if (el.id === 'chat-memory-profile') return false;
                    const r = el.getBoundingClientRect();
                    if (!r || r.width < 40 || r.height < 16) return false;
                    return true;
                }""")
                return bool(ok)
            except Exception:
                return False

        def _find_input_box():
            nonlocal target_ctx
            search_targets = [page]
            try:
                for fr in page.frames:
                    if fr != page.main_frame:
                        search_targets.append(fr)
            except Exception:
                pass
            for ctx_node in search_targets:
                for sel in input_selectors:
                    try:
                        loc_all = ctx_node.locator(sel)
                        cnt = min(loc_all.count(), 5)
                        for idx in range(cnt - 1, -1, -1):
                            cand = loc_all.nth(idx)
                            if _is_usable_input(cand):
                                target_ctx = ctx_node
                                return cand
                    except Exception:
                        pass
            return None

        def _is_bot_challenge():
            try:
                cur_u_low = (page.url or "").lower()
                if any(ck in cur_u_low for ck in ("/cdn-cgi/challenge", "challenges.cloudflare.com", "__cf_chl")):
                    return True
                for fr in page.frames:
                    fu = (fr.url or "").lower()
                    if any(ck in fu for ck in ("challenges.cloudflare.com", "turnstile", "hcaptcha.com", "recaptcha")):
                        return True
                chk = page.evaluate("""() => {
                    const title = (document.title || '').toLowerCase();
                    const body = (document.body ? (document.body.innerText || '') : '').toLowerCase().slice(0, 1500);
                    return /just a moment|attention required|checking your browser|verify you are human|please wait while your request|cloudflare ray id|enable javascript and cookies|人間であることを確認|ロボットではない/.test(title + ' ' + body);
                }""")
                return bool(chk)
            except Exception:
                return False

        def _is_login_wall():
            try:
                cur_u_low = (page.url or "").lower()
                if any(ak in cur_u_low for ak in ("accounts.google.com", "login.microsoftonline.com", "appleid.apple.com", "/auth/", "/signin", "/login")):
                    return True
                if engine in ("chatgpt", "gemini", "claude", "grok", "deepseek", "qwen", "mistral", "perplexity", "copilot", "venice"):
                    for l_sel in ['button:has-text("Log in")', 'button:has-text("Sign in")', 'a:has-text("Log in")', 'a:has-text("Sign in")', 'button:has-text("ログイン")', 'a:has-text("ログイン")']:
                        try:
                            if page.locator(l_sel).first.is_visible(timeout=250):
                                return True
                        except Exception:
                            pass
            except Exception:
                pass
            return False

        _dismiss_ai_window_modals(page, engine)
        input_box = _find_input_box()
        if not input_box:
            for _wait_inp in range(10):
                if _wait_inp >= 1 and _is_bot_challenge():
                    raise RuntimeError(f"AI専用ウィンドウ ({engine}) でボット認証(Cloudflare/CAPTCHA)を検出したためスキップします。")
                if _wait_inp >= 2 and _is_login_wall():
                    raise RuntimeError(f"AI専用ウィンドウ ({engine}) はログインが必要な画面のため自動スキップします。")
                time.sleep(0.8)
                _dismiss_ai_window_modals(page, engine)
                input_box = _find_input_box()
                if input_box:
                    break

        if not input_box:
            if _is_bot_challenge():
                raise RuntimeError(f"AI専用ウィンドウ ({engine}) でボット認証(Cloudflare/CAPTCHA)を検出したためスキップします。")
            raise RuntimeError(f"AI専用ウィンドウ ({engine}: {page.url}) でプロンプト入力欄が見つかりません。固定AI専用Windowで画面状態を確認してください。")

        for hook_ctx in ([page] if target_ctx == page else [target_ctx, page]):
            try:
                hook_ctx.evaluate(clipboard_hook_js)
            except Exception:
                pass

        before_snap = target_ctx.evaluate("""() => {
            const SELS = [
                '[data-message-author-role="assistant"] .markdown',
                '[data-message-author-role="assistant"] .prose',
                '[data-message-author-role="assistant"]',
                '[data-content="ai-message"]',
                '.ds-markdown',
                '.response-content-markdown',
                '.model-response-text',
                'model-response .markdown',
                'model-response',
                'message-content',
                '.message-content',
                '.markdown-body',
                '.markdown',
                '.prose',
                '.outputBox',
                '.bot-message',
                '.ai-response',
                '[data-testid*="assistant"]',
                '[data-testid*="response"]',
                '[data-testid="chat-message"]',
                '[data-testid*="message"]',
                '[class*="assistant"]',
                '[class*="response"]',
                '[class*="answer"]',
                'article',
                '[role="article"]'
            ];
            const SKIP_TAGS = new Set(['SCRIPT', 'STYLE', 'NOSCRIPT', 'TEMPLATE', 'SVG', 'TEXTAREA', 'INPUT', 'SELECT', 'OPTION', 'CANVAS', 'IFRAME']);
            const BLOCK_TAGS = new Set(['P', 'DIV', 'LI', 'BR', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE', 'PRE', 'SECTION', 'ARTICLE', 'TR', 'DT', 'DD']);

            function extractLiveText(rootNode) {
                if (!rootNode) return '';
                const parts = [];
                function walk(node, inPre) {
                    if (!node) return;
                    const nt = node.nodeType;
                    if (nt === 3) {
                        const rawVal = node.nodeValue || '';
                        const v = inPre ? rawVal : rawVal.replace(/[\\r\\n\\t ]+/g, ' ');
                        if (v && (inPre || v.trim())) parts.push(v);
                        return;
                    }
                    if (nt !== 1 && nt !== 11) return;
                    if (nt === 1) {
                        const tag = (node.tagName || '').toUpperCase();
                        if (SKIP_TAGS.has(tag)) return;
                        if (tag === 'BUTTON' || tag === 'NAV' || tag === 'HEADER' || tag === 'FOOTER' || tag === 'ASIDE') return;
                        if (node.hidden || (node.getAttribute && node.getAttribute('aria-hidden') === 'true')) return;
                        const cls = node.classList;
                        if (cls && (cls.contains('sr-only') || cls.contains('visually-hidden'))) return;
                        const role = node.getAttribute ? (node.getAttribute('role') || '').toLowerCase() : '';
                        if (role === 'button' && !(node.querySelector && node.querySelector('p, article, .markdown, .prose, blockquote'))) return;
                        try {
                            const cs = window.getComputedStyle(node);
                            if (cs && (cs.display === 'none' || cs.visibility === 'hidden')) return;
                        } catch (e) {}
                        const isBlock = BLOCK_TAGS.has(tag);
                        const childPre = inPre || tag === 'PRE';
                        if (isBlock) parts.push('\\n');
                        if (node.shadowRoot) walk(node.shadowRoot, childPre);
                        for (let c = node.firstChild; c; c = c.nextSibling) {
                            walk(c, childPre);
                        }
                        if (isBlock) parts.push('\\n');
                        return;
                    }
                    for (let c = node.firstChild; c; c = c.nextSibling) {
                        walk(c, inPre);
                    }
                }
                walk(rootNode, false);
                let res = parts.join('').replace(/[ \\t\\r\\f\\v]+/g, ' ').replace(/ *\\n */g, '\\n').replace(/\\n{3,}/g, '\\n\\n').trim();
                if (!res && rootNode.innerText) {
                    res = String(rootNode.innerText || '').trim();
                }
                return res;
            }

            function collectNodes(root) {
                const texts = [];
                for (const s of SELS) {
                    try {
                        root.querySelectorAll(s).forEach(el => {
                            const role = (el.getAttribute && (el.getAttribute('data-message-author-role') || '').toLowerCase()) || '';
                            if (role === 'user') return;
                            if (el.querySelector && el.querySelector('textarea, input')) return;
                            const t = extractLiveText(el);
                            if (t) texts.push(t);
                        });
                    } catch (e) {}
                }
                try {
                    root.querySelectorAll('*').forEach(el => {
                        if (el.shadowRoot) texts.push(...collectNodes(el.shadowRoot));
                    });
                } catch (e) {}
                return texts;
            }
            function countCopyBtns(root) {
                let cnt = 0;
                const copySel = 'button[aria-label*="Copy" i], button[aria-label*="コピー"], button[aria-label*="クリップボード"], button[aria-label*="clipboard" i], button[title*="Copy" i], button[title*="コピー"], button[data-testid*="copy" i], button[data-test-id="copy-button"], button[data-copy-message]';
                try { cnt += root.querySelectorAll(copySel).length; } catch (e) {}
                try {
                    root.querySelectorAll('*').forEach(el => {
                        if (el.shadowRoot) cnt += countCopyBtns(el.shadowRoot);
                    });
                } catch (e) {}
                return cnt;
            }
            const bodyTxt = document.body ? extractLiveText(document.body) : '';
            const bodyLines = bodyTxt.split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
            return { selTexts: collectNodes(document), bodyLines, copyBtnCount: countCopyBtns(document) };
        }""")

        def _fill_and_submit_prompt():
            try:
                input_box.scroll_into_view_if_needed(timeout=2500)
            except Exception:
                pass
            try:
                input_box.click(timeout=4000)
            except Exception:
                _dismiss_ai_window_modals(page, engine)
                try:
                    input_box.evaluate("el => { try { el.scrollIntoView({ block: 'center' }); el.focus(); } catch (e) {} }")
                except Exception:
                    pass
                try:
                    input_box.click(force=True, timeout=2500)
                except Exception:
                    pass
            time.sleep(0.2)
            try:
                t_name = input_box.evaluate("el => (el.tagName || '').toLowerCase()")
            except Exception:
                t_name = "textarea"

            if t_name in ("textarea", "input"):
                try:
                    input_box.fill(prompt_text, timeout=5000)
                    cur_val = input_box.input_value(timeout=2000)
                    if not cur_val or len(cur_val.strip()) < 10:
                        raise ValueError("empty after fill")
                except Exception:
                    try:
                        input_box.evaluate("el => { try { el.focus(); } catch (e) {} }")
                    except Exception:
                        pass
                    page.keyboard.press("Control+A")
                    page.keyboard.press("Backspace")
                    page.keyboard.insert_text(prompt_text)
            else:
                page.keyboard.press("Control+A")
                page.keyboard.press("Backspace")
                page.keyboard.insert_text(prompt_text)
            # React系の入力状態で送信ボタンを有効化させるため末尾でinputイベントを軽く発火
            try:
                input_box.evaluate("""el => {
                    try {
                        el.dispatchEvent(new Event('input', { bubbles: true }));
                        el.dispatchEvent(new Event('change', { bubbles: true }));
                    } catch (e) {}
                }""")
            except Exception:
                pass
            time.sleep(0.35)

            submitted = False
            for send_sel in [
                'button#chatSubmitButton',
                '#chatSubmitButton',
                'button#send-btn',
                '#send-btn',
                'button.send-button',
                'button[data-test-id="send-button"]',
                'button[data-testid="send-button"]',
                'button[data-testid*="submit" i]',
                'button[aria-label*="Send" i]',
                'button[aria-label*="Submit" i]',
                'button[aria-label*="送信"]',
                'button[title*="Send" i]',
                'button[title*="送信"]',
                'form button[type="submit"]',
                'button[type="submit"]',
                'button:has-text("送信")',
                'button:has-text("Send")',
            ]:
                try:
                    sb = target_ctx.locator(send_sel).last
                    if sb.is_visible(timeout=400) and sb.is_enabled(timeout=400):
                        sb.click()
                        submitted = True
                        break
                except Exception:
                    pass
            if not submitted:
                page.keyboard.press("Enter")
                time.sleep(0.4)
                try:
                    still_val = input_box.input_value() if t_name in ("textarea", "input") else input_box.inner_text()
                    if still_val and len(still_val.strip()) > 20:
                        page.keyboard.press("Control+Enter")
                except Exception:
                    pass
            return t_name

        tag_name = _fill_and_submit_prompt()

        def _evaluate_ai_output(allow_body_diff=False):
            return target_ctx.evaluate("""(args) => {
                const beforeSelCounts = Object.create(null);
                for (const t of (args.beforeSelTexts || [])) {
                    beforeSelCounts[t] = (beforeSelCounts[t] || 0) + 1;
                }
                const beforeBodyCounts = Object.create(null);
                for (const ln of (args.beforeBodyLines || [])) {
                    beforeBodyCounts[ln] = (beforeBodyCounts[ln] || 0) + 1;
                }
                const promptFull = String(args.promptText || '');
                const promptCompact = promptFull.replace(/\\s+/g, '');
                const promptLines = promptFull.split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
                const promptLineSet = new Set(promptLines);
                const promptHeaderRe = /^【(?:導入文|導入文（固定プロンプト）|固定プロンプト（冒頭指示）|固定プロンプト\\(冒頭指示\\)|固定プロンプト|冒頭指示|あなたの役割|役割|キャラ設定|ターゲット層|ポストの目的|投稿の目的|アカウント知識DB|自店の強み・アピールポイント（USP）|自店の強み・アピールポイント\\(USP\\)|投稿テーマ（切り口）|投稿テーマ\\(切り口\\)|具体的なCTA（行動喚起）|具体的なCTA\\(行動喚起\\)|口調・文体ルール|今回のポスト条件・依頼内容|ポスト作成指示|プロンプト|作成方針（自動選定）|作成方針\\(自動選定\\)|作成方針|お手本サンプル|NGルール|出力ルール|今回の個別作成指示・テーマ)】/;
                const endMarker = '選んだ1つのポストの本文のみを出力してください。';
                const anchorCandidates = [
                    '※出力は投稿するメッセージ本文のみ',
                    ...promptLines.filter(x => x.length >= 10).slice(-3),
                    endMarker
                ];
                const uiNoise = new Set([
                    'copy', 'コピー', 'コピーしました', 'copied', 'regenerate', '再生成',
                    'like', 'dislike', 'share', '共有', 'edit', '編集', 'send', '送信',
                    'stop', '停止', '中止', 'new chat', '新しいチャット',
                    '他のaiモデルに質問', 'ask another ai model', 'ask another model',
                    'ダウンロード', 'download', 'やり直す', 'retry',
                    'duck.ai', 'duck.aiの発言', 'duck.ai said', 'chatgptの発言', 'chatgpt said',
                    'geminiの回答', 'gemini の回答', 'claudeの回答', 'grokの発言', 'deepseekの発言',
                    'aiの発言', 'aiの回答', 'アシスタント', 'assistant',
                    'plai', 'plai.chat', 'deepai', 'venice', 'chatgpt', 'gemini', 'claude', 'grok',
                    'read aloud', '音声で読み上げる', '読み上げる',
                    '良い回答', '悪い回答', 'good response', 'bad response',
                    '下書き', 'draft', '思考中', '考え中', '生成中', '検索中',
                    'thinking', 'thinking...', 'generating', 'generating...', 'searching', 'searching...',
                    '最新の回答へ移動', '下にスクロール', 'トップへ戻る',
                    'scroll to bottom', 'jump to latest response',
                    '投稿文を作成しました', '投稿文を作成しました。',
                    '投稿を作成しました', '投稿を作成しました。'
                ]);
                const modelBadgeRe = /^(?:gpt-[\\w.-]+|claude[\\s-][\\w.-]+|gemini[\\s-][\\w.-]+|llama[\\s-][\\w.-]+|mixtral[\\s-][\\w.-]+|mistral[\\s-][\\w.-]+|qwen[\\s-]?[\\w.-]+|deepseek[\\s-]?[\\w.-]+|o[134](?:-[\\w.-]+)?)(?:\\s+[a-z0-9._-]+){0,3}$/i;
                const disclaimerRe = /すべてのチャットは非公開|aiは間違える可能性|all chats are private|ai can make mistakes|check important info|gemini\\s*は不正確な|gemini\\s*can\\s*make\\s*mistakes|double-check\\s*it|生成された回答を再確認/i;
                const siteErrorRe = /something went wrong|too many requests|rate limit|an error occurred|try again later|エラーが発生|しばらくしてからもう一度|制限に達しました/i;

                const SKIP_TAGS = new Set(['SCRIPT', 'STYLE', 'NOSCRIPT', 'TEMPLATE', 'SVG', 'TEXTAREA', 'INPUT', 'SELECT', 'OPTION', 'CANVAS', 'IFRAME']);
                const BLOCK_TAGS = new Set(['P', 'DIV', 'LI', 'BR', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE', 'PRE', 'SECTION', 'ARTICLE', 'TR', 'DT', 'DD']);

                const citationDomainBadgeRe = /^(?:https?:\\/\\/\\S+|www\\.\\S+|(?:[a-z0-9-]+\\.)+(?:com|net|org|jp|co\\.jp|ne\\.jp|or\\.jp|go\\.jp|ac\\.jp|lg\\.jp|ed\\.jp|gr\\.jp|co\\.uk|org\\.uk|gov\\.uk|ac\\.uk|com\\.au|net\\.au|com\\.tw|com\\.hk|com\\.sg|com\\.cn|co\\.kr|or\\.kr|co|so|info|io|ai|me|tv|biz|site|xyz|app|dev|tech|club|online|blog|news|edu|gov|uk|de|fr|kr|tw|cn|hk|sg|us|ca|au|cc|ly|to|gg|fm|wiki|tokyo|osaka|shop|work|life|style|media|press|link|click|page|store|pro|one|top|vip|jpn|world|live|studio|design|agency|company|group|center|guide|today)(?:\\/\\S*)?(?:\\s*[+＋]\\s*\\d+)?|[A-Za-z\\u3040-\\u30FF\\u4E00-\\u9FFF][^\\s。！？、,()（）【】「」『』]{0,28}\\s*[+＋]\\s*\\d{1,2}|\\[\\d{1,3}\\]|\\d{1,2}|出典|参考|ソース|引用|リンク|詳細|こちら|source|sources|link|ref|citation|more|\\+\\d+)$/i;
                const sourcePlusCountRe = /(?:^|(?<=[\\s。！？!?、,」』）\\]]))[A-Za-z\\u3040-\\u30FF\\u4E00-\\u9FFF][^\\s。！？、,()（）【】「」『』]{0,28}\\s*[+＋]\\s*\\d{1,2}(?!\\s*(?:万|億|円|人|個|回|時間|日|年|月|分|秒|%|％|歳|才|件|枚|名))(?=$|[\\s、。！？,.\\)!）\\]」』】])/g;
                const bareDomainTokenRe = /(?<![@a-z0-9_.-])(?:[a-z0-9-]+\\.)+(?:com|net|org|jp|co\\.jp|ne\\.jp|or\\.jp|go\\.jp|ac\\.jp|lg\\.jp|ed\\.jp|gr\\.jp|co\\.uk|org\\.uk|gov\\.uk|ac\\.uk|com\\.au|net\\.au|com\\.tw|com\\.hk|com\\.sg|com\\.cn|co\\.kr|or\\.kr|co|so|info|io|ai|me|tv|biz|site|xyz|app|dev|tech|club|online|blog|news|edu|gov|uk|de|fr|kr|tw|cn|hk|sg|us|ca|au|cc|ly|to|gg|fm|wiki|tokyo|osaka|shop|work|life|style|media|press|link|click|page|store|pro|one|top|vip|jpn|world|live|studio|design|agency|company|group|center|guide|today)(?:\\s*[+＋]\\s*\\d+)?(?=$|[\\s、。！？,.\\)!）\\]」』】])/gi;
                const cardTrailingDomainRe = /(?:https?:\\/\\/[^\\s<>"'\\]\\)）」』】]+|(?<![@a-z0-9_.-])(?:www\\.)?(?:[a-z0-9-]+\\.)+(?:com|net|org|jp|co\\.jp|ne\\.jp|or\\.jp|go\\.jp|ac\\.jp|lg\\.jp|ed\\.jp|gr\\.jp|co\\.uk|org\\.uk|gov\\.uk|ac\\.uk|com\\.au|net\\.au|com\\.tw|com\\.hk|com\\.sg|com\\.cn|co\\.kr|or\\.kr|co|so|info|io|ai|me|tv|biz|site|xyz|app|dev|tech|club|online|blog|news|edu|gov|uk|de|fr|kr|tw|cn|hk|sg|us|ca|au|cc|ly|to|gg|fm|wiki|tokyo|osaka|shop|work|life|style|media|press|link|click|page|store|pro|one|top|vip|jpn|world|live|studio|design|agency|company|group|center|guide|today)(?:\\/[^\\s<>"'\\]\\)）」』】]*)?)(?:\\s*[+＋]\\s*\\d+)?\\s*$/i;
                const sourceHdrLineRe = /^(?:[#>*\\s【\\[]*(?:さらに詳しく|もっと詳しく|詳しく(?:見る|読む)|詳細を?(?:見る|確認)|出典|ソース|参考(?:資料|文献|リンク|URL|サイト|記事|ページ)?|参照(?:元)?|引用(?:元)?|情報源|関連(?:リンク|記事|情報|URL|サイト|ページ)?|Learn\\s+more|Read\\s+more|Further\\s+reading|Related(?:\\s+(?:articles?|links?|topics?))?|Sources?|References?|Citations?|Links?)[】\\]*\\s:：]*)$/i;
                const activePendingLineRe = /^(?:[🌐🔍🔎💭🤔⏳✨•・\\-\\s]*)(?:(?:ウェブ|web|インターネット|ネット)を?検索(?:中|しています|を実行中)|検索(?:中|しています|を実行中|結果を取得中)|(?:ページ|サイト|情報源|ソース|リンク|資料|参照先)を?(?:読み込み|読込|確認|取得|分析)(?:中|しています)|思考中|考え中|深く考えています|思考プロセス(?:を表示)?|推論中|分析中|生成中|作成中|準備中|処理中|読み込み中|読込中|応答を生成しています|回答を生成しています|回答を作成しています|文章を作成しています|少々お待ちください|しばらくお待ちください|searching(?:\\s+the\\s+web)?|browsing(?:\\s+the\\s+web)?|reading\\s+sources|checking\\s+sources|looking\\s+up|fetching|thinking|thought\\s+for\\s+[\\w\\s.]+|reasoning|analyzing|generating|loading|preparing|processing|please\\s+wait)[.。…!！\\s]*$/i;
                const searchDoneLineRe = /^(?:[🌐🔍🔎✓✔•・\\-\\s]*)(?:検索済み|ウェブを検索しました|webを検索しました|web検索結果|検索結果|\\d+\\s*件の(?:結果|ソース|サイト|ページ)|searched(?:\\s+the\\s+web)?|web\\s+search\\s+results?|results?\\s+found|\\d+\\s+sources?)[.。:：\\s]*$/i;
                const rawUrlRe = /https?:\\/\\/[^\\s<>"'\\]\\)）」』】、。！？]+/gi;
                const wwwUrlRe = /\\bwww\\.[a-z0-9-]+(?:\\.[a-z0-9-]+)+(?:\\/[^\\s<>"'\\]\\)）」』】、。！？]*)?/gi;
                let sawActivePendingStatus = false;

                function extractLiveText(rootNode) {
                    if (!rootNode) return '';
                    const parts = [];
                    function walk(node, inPre) {
                        if (!node) return;
                        const nt = node.nodeType;
                        if (nt === 3) {
                            const rawVal = node.nodeValue || '';
                            const v = inPre ? rawVal : rawVal.replace(/[\\r\\n\\t ]+/g, ' ');
                            if (v && (inPre || v.trim())) parts.push(v);
                            return;
                        }
                        if (nt !== 1 && nt !== 11) return;
                        if (nt === 1) {
                            const tag = (node.tagName || '').toUpperCase();
                            if (SKIP_TAGS.has(tag)) return;
                            if (tag === 'BUTTON' || tag === 'NAV' || tag === 'HEADER' || tag === 'FOOTER' || tag === 'ASIDE') return;
                            if (node.hidden || (node.getAttribute && node.getAttribute('aria-hidden') === 'true')) return;
                            const cls = node.classList;
                            if (cls && (cls.contains('sr-only') || cls.contains('visually-hidden'))) return;
                            const clsStr = typeof node.className === 'string' ? node.className.toLowerCase() : '';
                            const tidStr = (node.getAttribute && (node.getAttribute('data-testid') || '').toLowerCase()) || '';
                            if (tidStr.includes('citation') || tidStr.includes('source') || tidStr.includes('related') || clsStr.includes('citation') || clsStr.includes('source-chip') || clsStr.includes('source-card') || clsStr.includes('sources') || clsStr.includes('grounding') || clsStr.includes('footnote') || clsStr.includes('link-card') || clsStr.includes('related-link')) return;
                            if (tag === 'SUP' && /^\\s*(?:\\[?\\d{1,3}\\]?|\\+\\d+)\\s*$/.test(node.textContent || '')) return;
                            if (tag === 'SECTION' || tag === 'DIV' || tag === 'UL' || tag === 'OL') {
                                const firstEl = node.firstElementChild;
                                const firstTxt = firstEl ? (firstEl.textContent || '').trim() : '';
                                if (firstTxt && firstTxt.length <= 40 && sourceHdrLineRe.test(firstTxt)) {
                                    const hasBigPara = Array.from(node.querySelectorAll('p')).some(p => (p.textContent || '').trim().length > 60);
                                    if (!hasBigPara) return;
                                }
                            }
                            if (tag === 'A') {
                                const href = (node.getAttribute && (node.getAttribute('href') || '').trim()) || '';
                                const aTxt = (node.textContent || '').trim();
                                if (href.startsWith('http') || href.startsWith('//')) {
                                    bareDomainTokenRe.lastIndex = 0;
                                    if (!aTxt || citationDomainBadgeRe.test(aTxt)) return;
                                    if (node.querySelector && node.querySelector('img, svg, div, span[class*="icon" i], span[class*="favicon" i]')) return;
                                    if (bareDomainTokenRe.test(aTxt) || cardTrailingDomainRe.test(aTxt)) return;
                                    if (node.closest && node.closest('[class*="source" i], [class*="citation" i], [class*="related" i], [class*="reference" i], [class*="link-card" i], [data-testid*="source" i], [data-testid*="citation" i], [data-testid*="related" i]')) return;
                                }
                            }
                            const role = node.getAttribute ? (node.getAttribute('role') || '').toLowerCase() : '';
                            if (role === 'button' && !(node.querySelector && node.querySelector('p, article, .markdown, .prose, blockquote'))) return;
                            if ((role === 'link' || clsStr.includes('pill') || clsStr.includes('badge') || clsStr.includes('chip')) && (node.textContent || '').trim().length <= 40) {
                                const bTxt = (node.textContent || '').trim();
                                bareDomainTokenRe.lastIndex = 0;
                                if (citationDomainBadgeRe.test(bTxt) || bareDomainTokenRe.test(bTxt)) return;
                            }
                            try {
                                const cs = window.getComputedStyle(node);
                                if (cs && (cs.display === 'none' || cs.visibility === 'hidden')) return;
                            } catch (e) {}
                            const isBlock = BLOCK_TAGS.has(tag);
                            const childPre = inPre || tag === 'PRE';
                            if (isBlock) parts.push('\\n');
                            if (node.shadowRoot) walk(node.shadowRoot, childPre);
                            for (let c = node.firstChild; c; c = c.nextSibling) {
                                walk(c, childPre);
                            }
                            if (isBlock) parts.push('\\n');
                            return;
                        }
                        for (let c = node.firstChild; c; c = c.nextSibling) {
                            walk(c, inPre);
                        }
                    }
                    walk(rootNode, false);
                    let res = parts.join('').replace(/[ \\t\\r\\f\\v]+/g, ' ').replace(/ *\\n */g, '\\n').replace(/\\n{3,}/g, '\\n\\n').trim();
                    if (!res && rootNode.innerText) {
                        res = String(rootNode.innerText || '').trim();
                    }
                    return res;
                }

                function cleanCandidate(raw) {
                    let t = String(raw || '').trim();
                    if (!t) return '';
                    const tCompact = t.replace(/\\s+/g, '');
                    if (tCompact.length >= 6 && promptCompact.includes(tCompact)) return '';
                    let cutPos = -1;
                    const markerIdx = t.lastIndexOf(endMarker);
                    if (markerIdx !== -1) {
                        const p = markerIdx + endMarker.length;
                        cutPos = Math.max(cutPos, p);
                    }
                    for (let k = promptLines.length - 1; k >= Math.max(0, promptLines.length - 8); k--) {
                        const pl = promptLines[k];
                        if (pl && pl.length >= 8) {
                            const lpIdx = t.lastIndexOf(pl);
                            if (lpIdx !== -1) {
                                const p = lpIdx + pl.length;
                                cutPos = Math.max(cutPos, p);
                            }
                        }
                    }
                    if (cutPos > 0) {
                        const after = t.slice(cutPos).trim();
                        if (after.length < 4) return '';
                        t = after;
                    }
                    t = t.replace(/[\\(（]\\s*\\[[^\\]]+\\]\\(\\s*https?:\\/\\/[^)\\s]+\\s*\\)(?:\\s*[+＋]\\s*\\d+)?\\s*[\\)）]/gi, '');
                    t = t.replace(/\\[([^\\]]+)\\]\\(\\s*https?:\\/\\/[^)\\s]+\\s*\\)/gi, (_, lbl) => (citationDomainBadgeRe.test(String(lbl || '').trim()) ? '' : lbl));
                    t = t.replace(/[\\(（\\[<]\\s*(?:https?:\\/\\/|www\\.)[^\\s\\)）\\]>]+\\s*[\\)）\\]>]/gi, '');
                    const outLines = [];
                    let nonEmptyCount = 0;
                    let inSourceBlock = false;
                    let inSearchBlock = false;
                    let localActiveStatus = false;
                    for (const line of t.split(/\\r?\\n/)) {
                        let s = line.trim();
                        if (!s) {
                            inSearchBlock = false;
                            if (outLines.length > 0 && outLines[outLines.length - 1] !== '') outLines.push('');
                            continue;
                        }
                        if (activePendingLineRe.test(s)) {
                            localActiveStatus = true;
                            inSearchBlock = true;
                            continue;
                        }
                        if (searchDoneLineRe.test(s)) {
                            inSearchBlock = true;
                            continue;
                        }
                        if (inSearchBlock) {
                            const isQueryOrSnippet = (!/[。！？!?]/.test(s) && s.length <= 80 && (s.split(/[\\s　]+/).filter(Boolean).length >= 3 || citationDomainBadgeRe.test(s) || s.length <= 28));
                            if (isQueryOrSnippet || rawUrlRe.test(s) || wwwUrlRe.test(s) || cardTrailingDomainRe.test(s)) {
                                rawUrlRe.lastIndex = 0; wwwUrlRe.lastIndex = 0;
                                continue;
                            }
                            inSearchBlock = false;
                        }
                        if (sourceHdrLineRe.test(s)) { inSourceBlock = true; continue; }
                        if (inSourceBlock) {
                            if (rawUrlRe.test(s) || wwwUrlRe.test(s) || cardTrailingDomainRe.test(s) || /^(?:[・•◦‣▪▫\\-*]|\\[\\d{1,2}\\]|\\d{1,2}[.．)）:：])\\s*/.test(s) || (!/[。！？!?]/.test(s) && s.length <= 100)) {
                                rawUrlRe.lastIndex = 0; wwwUrlRe.lastIndex = 0;
                                continue;
                            }
                            inSourceBlock = false;
                        }
                        const cardMatch = cardTrailingDomainRe.exec(s);
                        if (cardMatch) {
                            const prefixPart = s.slice(0, cardMatch.index).trim();
                            if (!prefixPart) {
                                if (outLines.length > 0 && outLines[outLines.length - 1]) {
                                    const prevLn = outLines[outLines.length - 1];
                                    if (!/[。！？!?]/.test(prevLn) && (prevLn.length <= 65 || (prevLn.length <= 120 && (/[｜|]|(?:\\s[-—–/]\\s)/.test(prevLn) || prevLn.endsWith('...') || prevLn.endsWith('…'))))) {
                                        outLines.pop();
                                        if (outLines.length > 0 && outLines[outLines.length - 1] && outLines[outLines.length - 1].length <= 4 && !/[。！？!?]/.test(outLines[outLines.length - 1])) {
                                            outLines.pop();
                                        }
                                    }
                                }
                                continue;
                            }
                            if (!/[。！？!?]/.test(prefixPart) && (/[｜|]|(?:\\s[-—–/]\\s)/.test(prefixPart) || prefixPart.length <= 160)) {
                                continue;
                            }
                        }
                        rawUrlRe.lastIndex = 0; wwwUrlRe.lastIndex = 0; bareDomainTokenRe.lastIndex = 0; sourcePlusCountRe.lastIndex = 0;
                        s = s.replace(rawUrlRe, '').replace(wwwUrlRe, '').replace(bareDomainTokenRe, '').replace(sourcePlusCountRe, '').replace(/(?:\\[\\d{1,2}(?:\\s*,\\s*\\d{1,2})*\\])+/g, '').replace(/\\(\\s*\\)|（\\s*）|\\[\\s*\\]|【\\s*】/g, '').replace(/[ \\t]+([、。！？,\\.\\!\\?])/g, '$1').replace(/[ \\t]{2,}/g, ' ').trim();
                        if (!s) continue;
                        nonEmptyCount++;
                        const sCompact = s.replace(/\\s+/g, '');
                        if (promptLineSet.has(s) || (sCompact.length >= 6 && promptCompact.includes(sCompact)) || promptHeaderRe.test(s) || s.includes('※出力は投稿するメッセージ本文のみ')) {
                            continue;
                        }
                        if (uiNoise.has(s.toLowerCase()) || uiNoise.has(s)) continue;
                        if (disclaimerRe.test(s)) continue;
                        if (s.length <= 36 && modelBadgeRe.test(s)) continue;
                        outLines.push(s);
                    }
                    if (localActiveStatus) {
                        sawActivePendingStatus = true;
                    }
                    const joined = outLines.join('\\n').trim();
                    if (!joined || (nonEmptyCount > 0 && outLines.length === 0)) return '';
                    if (localActiveStatus && (joined.replace(/\\s+/g, '').length < 40 || !/[。！？!?]/.test(joined))) {
                        return '';
                    }
                    const jCompact = joined.replace(/\\s+/g, '');
                    if (jCompact.length >= 6 && promptCompact.includes(jCompact)) return '';
                    return joined;
                }

                function findLastPromptAnchorNode() {
                    if (!document.body) return null;
                    let anchorEl = null;
                    try {
                        const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, null);
                        let tn;
                        while ((tn = walker.nextNode())) {
                            const val = (tn.nodeValue || '').trim();
                            if (val.length < 6) continue;
                            const par = tn.parentElement;
                            if (!par) continue;
                            if (par.closest('textarea, input, nav, header, footer, aside, script, style')) continue;
                            for (const anc of anchorCandidates) {
                                if (anc && val.includes(anc)) {
                                    anchorEl = par;
                                    break;
                                }
                            }
                        }
                    } catch (e) {}
                    return anchorEl;
                }
                const promptAnchorEl = findLastPromptAnchorNode();
                function isStrictlyAfterPrompt(node) {
                    if (!promptAnchorEl || !node) return true;
                    if (promptAnchorEl === node || promptAnchorEl.contains(node) || (node.contains && node.contains(promptAnchorEl))) return false;
                    try {
                        return !!(promptAnchorEl.compareDocumentPosition(node) & 4);
                    } catch (e) { return true; }
                }

                const SPECIFIC_SELS = [
                    '[data-message-author-role="assistant"] .markdown',
                    '[data-message-author-role="assistant"] .prose',
                    '[data-content="ai-message"]',
                    '.ds-markdown',
                    '.response-content-markdown',
                    '.model-response-text',
                    'model-response .markdown',
                    'message-content',
                    '.message-content',
                    '.markdown-body',
                    '.markdown',
                    '.prose',
                    '.outputBox',
                    '.bot-message',
                    '.ai-response',
                    '[data-message-author-role="assistant"]',
                    '[data-testid*="assistant"]',
                    '[data-testid*="response"]',
                    '[data-testid="chat-message"]',
                    '[data-testid*="message"]',
                    '[class*="assistant"]',
                    '[class*="response"]',
                    '[class*="answer"]',
                    'article',
                    '[role="article"]'
                ];

                function getSearchRoots() {
                    const roots = [document];
                    const seen = new Set(roots);
                    for (let i = 0; i < roots.length; i++) {
                        try {
                            const r = roots[i];
                            const all = r.querySelectorAll('*');
                            for (let j = 0; j < all.length; j++) {
                                const sr = all[j].shadowRoot;
                                if (sr && !seen.has(sr)) {
                                    seen.add(sr);
                                    roots.push(sr);
                                }
                            }
                        } catch (e) {}
                    }
                    return roots;
                }
                const searchRoots = getSearchRoots();

                function queryAllDeep(root, sel, out) {
                    const rootsToScan = (root === document) ? searchRoots : [root];
                    for (const r of rootsToScan) {
                        try {
                            r.querySelectorAll(sel).forEach(el => out.push(el));
                        } catch (e) {}
                    }
                }

                let bestText = '';
                // 優先1: 送信済みプロンプト要素より後に現れる要素だけを対象に抽出（ユーザープロンプト誤取得を物理的に排除）
                for (const passStrict of (promptAnchorEl ? [true, false] : [false])) {
                    for (const sel of SPECIFIC_SELS) {
                        const els = [];
                        queryAllDeep(document, sel, els);
                        const candList = [];
                        for (const el of els) {
                            if (passStrict && !isStrictlyAfterPrompt(el)) continue;
                            const role = (el.getAttribute && (el.getAttribute('data-message-author-role') || '').toLowerCase()) || '';
                            const tid = (el.getAttribute && (el.getAttribute('data-testid') || '').toLowerCase()) || '';
                            if (role === 'user' || (tid.includes('user') && !tid.includes('assistant'))) continue;
                            if (el.querySelector && el.querySelector('textarea, input')) continue;
                            const raw = extractLiveText(el);
                            if (!raw) continue;
                            if (beforeSelCounts[raw] && beforeSelCounts[raw] > 0) continue;
                            const cleaned = cleanCandidate(raw);
                            if (cleaned.length >= 10) candList.push(cleaned);
                        }
                        if (candList.length > 0) {
                            bestText = candList[candList.length - 1];
                            break;
                        }
                    }
                    if (bestText) break;
                }

                // 優先2: Duck.ai等のクラス名難読化対策 — プロンプト要素より後ろの <p>/<li> ブロック群を直接結合
                if (!bestText && promptAnchorEl) {
                    const postParts = [];
                    try {
                        const blocks = document.body.querySelectorAll('p, li, blockquote, pre');
                        for (const b of blocks) {
                            if (!isStrictlyAfterPrompt(b)) continue;
                            if (b.closest('nav, header, footer, aside, button, form, textarea, input')) continue;
                            const txt = extractLiveText(b);
                            if (txt) postParts.push(txt);
                        }
                    } catch (e) {}
                    const postClean = cleanCandidate(postParts.join('\\n'));
                    if (postClean.length >= 10) bestText = postClean;
                }

                // 優先3: ページ全体のBefore/After行差分フォールバック
                if (!bestText && args.allowBodyDiff) {
                    let combinedBody = '';
                    if (document.body) {
                        combinedBody = extractLiveText(document.body);
                    }
                    for (const r of searchRoots) {
                        if (r !== document) {
                            combinedBody += '\\n' + extractLiveText(r);
                        }
                    }
                    const curLines = combinedBody.split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
                    const usedBefore = Object.assign(Object.create(null), beforeBodyCounts);
                    const diffLines = [];
                    for (const ln of curLines) {
                        if (usedBefore[ln] && usedBefore[ln] > 0) {
                            usedBefore[ln] -= 1;
                            continue;
                        }
                        diffLines.push(ln);
                    }
                    const diffClean = cleanCandidate(diffLines.join('\\n'));
                    if (diffClean.length >= 10) {
                        bestText = diffClean;
                    }
                }

                function isTrulyActiveStop(el) {
                    try {
                        if (el.disabled || el.getAttribute('aria-disabled') === 'true') return false;
                        if (el.closest && el.closest('[aria-hidden="true"], [hidden], [inert], nav, header, aside')) return false;
                        const cs = window.getComputedStyle(el);
                        if (!cs || cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') <= 0.05) return false;
                        const rect = el.getBoundingClientRect();
                        return !!(rect && rect.width > 2 && rect.height > 2);
                    } catch (e) {
                        return false;
                    }
                }

                if (!sawActivePendingStatus && document.body) {
                    try {
                        const bodyTxtNow = extractLiveText(document.body);
                        const usedB = Object.assign(Object.create(null), beforeBodyCounts);
                        for (const ln of bodyTxtNow.split(/\\r?\\n/)) {
                            const tln = ln.trim();
                            if (!tln) continue;
                            if (usedB[tln] && usedB[tln] > 0) { usedB[tln] -= 1; continue; }
                            if (activePendingLineRe.test(tln)) { sawActivePendingStatus = true; break; }
                        }
                    } catch (e) {}
                }
                let isGenerating = sawActivePendingStatus;
                const stopEls = [];
                queryAllDeep(document, 'button[aria-label*="Stop" i], button[aria-label*="Cancel" i], button[aria-label*="停止"], button[aria-label*="中止"], button[aria-label*="中断"], button[title*="Stop" i], button[title*="Cancel" i], button[title*="停止"], button[data-testid="stop-button"], button[data-testid*="stop" i], [role="button"][data-testid*="stop" i], [data-streaming="true"], [data-is-streaming="true"], [aria-busy="true"], [role="progressbar"], .result-streaming, [class*="streaming" i], [class*="typing" i], [class*="searching" i], .typing-indicator', stopEls);
                if (!isGenerating) {
                    for (const se of stopEls) {
                        if (isTrulyActiveStop(se)) {
                            isGenerating = true;
                            break;
                        }
                    }
                }
                if (!isGenerating) {
                    const btns = [];
                    queryAllDeep(document, 'button', btns);
                    for (const b of btns) {
                        try {
                            const bt = (b.innerText || '').trim().toLowerCase();
                            if (bt === 'stop' || bt === 'stop generating' || bt === 'cancel' || bt === '停止' || bt === '中止' || bt === '中断' || bt === '生成を停止') {
                                if (isTrulyActiveStop(b)) {
                                    isGenerating = true;
                                    break;
                                }
                            }
                        } catch (e) {}
                    }
                }

                function isUserMessageCopyBtn(b) {
                    try {
                        if (promptAnchorEl && !isStrictlyAfterPrompt(b)) return true;
                        let p = b.parentElement;
                        for (let d = 0; d < 6 && p; d++, p = p.parentElement) {
                            const rAttr = (p.getAttribute && (p.getAttribute('data-message-author-role') || '')).toLowerCase();
                            const tAttr = (p.getAttribute && (p.getAttribute('data-testid') || '')).toLowerCase();
                            if (rAttr === 'user' || (tAttr.includes('user') && !tAttr.includes('assistant'))) return true;
                            if (p.querySelector && p.querySelector('button[aria-label*="Edit" i], button[aria-label*="編集"]')) {
                                const hasReplyMarker = p.querySelector('[data-message-author-role="assistant"], button[aria-label*="Bad" i], button[aria-label*="Thumbs" i], button[aria-label*="Good" i]');
                                if (!hasReplyMarker && !String(p.innerText || '').includes('他のAIモデル')) return true;
                            }
                        }
                    } catch (e) {}
                    return false;
                }

                const copyBtns = [];
                queryAllDeep(document, 'button[aria-label*="Copy" i], button[aria-label*="コピー"], button[aria-label*="クリップボード"], button[aria-label*="clipboard" i], button[title*="Copy" i], button[title*="コピー"], button[data-testid*="copy" i], button[data-test-id="copy-button"], button[data-copy-message]', copyBtns);
                const visibleCopyBtns = copyBtns.filter(b => {
                    try {
                        if (b.disabled || b.getAttribute('aria-disabled') === 'true') return false;
                        const cs = window.getComputedStyle(b);
                        if (!cs || cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') <= 0.05) return false;
                        const r = b.getBoundingClientRect();
                        if (!r || r.width <= 0 || r.height <= 0) return false;
                        if (isUserMessageCopyBtn(b)) return false;
                        return true;
                    } catch (e) { return false; }
                });
                const hasNewCopyBtn = visibleCopyBtns.length > (args.beforeCopyBtnCount || 0) || (!!promptAnchorEl && visibleCopyBtns.length > 0);

                let siteError = '';
                if (!bestText) {
                    const bodyLow = (document.body ? (document.body.innerText || '') : '').toLowerCase();
                    if (siteErrorRe.test(bodyLow)) {
                        siteError = 'site_error';
                    }
                }

                return { text: bestText, isGenerating, hasNewCopyBtn, copyBtnCount: visibleCopyBtns.length, siteError };
            }""", {
                "beforeSelTexts": before_snap.get("selTexts", []) if isinstance(before_snap, dict) else [],
                "beforeBodyLines": before_snap.get("bodyLines", []) if isinstance(before_snap, dict) else [],
                "beforeCopyBtnCount": before_snap.get("copyBtnCount", 0) if isinstance(before_snap, dict) else 0,
                "promptText": prompt_text,
                "allowBodyDiff": allow_body_diff,
            })

        def _filter_prompt_echo(raw_copied, fallback_text):
            clean_fb = _strip_ai_urls_and_citations(_strip_ai_search_status_blocks(_strip_ai_ui_noise_lines(_strip_prompt_fragments(fallback_text or "", prompt_text=prompt_text))))
            c_txt = _strip_ai_urls_and_citations(_strip_ai_search_status_blocks(_strip_ai_ui_noise_lines(_strip_prompt_fragments(raw_copied or "", prompt_text=prompt_text))))
            if not c_txt or len(c_txt) < 10:
                return clean_fb
            return c_txt

        def _try_copy_via_button(fallback_text):
            clean_fb = _strip_ai_urls_and_citations(_strip_ai_search_status_blocks(_strip_ai_ui_noise_lines(_strip_prompt_fragments(fallback_text or "", prompt_text=prompt_text))))
            try:
                copied_raw = target_ctx.evaluate("""async (args) => {
                    window.__aiAutoCapturedText = '';
                    const promptLines = String((args && args.promptText) || '').split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
                    const anchorCandidates = [
                        '※出力は投稿するメッセージ本文のみ',
                        ...promptLines.filter(x => x.length >= 10).slice(-3),
                        '選んだ1つのポストの本文のみを出力してください。'
                    ];
                    let promptAnchorEl = null;
                    try {
                        const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, null);
                        let tn;
                        while ((tn = walker.nextNode())) {
                            const val = (tn.nodeValue || '').trim();
                            if (val.length < 6) continue;
                            const par = tn.parentElement;
                            if (!par || par.closest('textarea, input, nav, header, footer, aside, script, style')) continue;
                            for (const anc of anchorCandidates) {
                                if (anc && val.includes(anc)) { promptAnchorEl = par; break; }
                            }
                        }
                    } catch (e) {}
                    function isStrictlyAfterPrompt(node) {
                        if (!promptAnchorEl || !node) return true;
                        if (promptAnchorEl === node || promptAnchorEl.contains(node) || (node.contains && node.contains(promptAnchorEl))) return false;
                        try { return !!(promptAnchorEl.compareDocumentPosition(node) & 4); } catch (e) { return true; }
                    }
                    const copySel = 'button[aria-label*="Copy" i], button[aria-label*="コピー"], button[aria-label*="クリップボード"], button[aria-label*="clipboard" i], button[title*="Copy" i], button[title*="コピー"], button[data-testid*="copy" i], button[data-test-id="copy-button"], button[data-copy-message]';
                    function collectCopyBtns(root, out) {
                        try { root.querySelectorAll(copySel).forEach(el => out.push(el)); } catch (e) {}
                        try { root.querySelectorAll('*').forEach(el => { if (el.shadowRoot) collectCopyBtns(el.shadowRoot, out); }); } catch (e) {}
                    }
                    function isUserCopyBtn(b) {
                        try {
                            if (promptAnchorEl && !isStrictlyAfterPrompt(b)) return true;
                            let p = b.parentElement;
                            for (let d = 0; d < 6 && p; d++, p = p.parentElement) {
                                const rAttr = (p.getAttribute && (p.getAttribute('data-message-author-role') || '')).toLowerCase();
                                const tAttr = (p.getAttribute && (p.getAttribute('data-testid') || '')).toLowerCase();
                                if (rAttr === 'user' || (tAttr.includes('user') && !tAttr.includes('assistant'))) return true;
                                if (p.querySelector && p.querySelector('button[aria-label*="Edit" i], button[aria-label*="編集"]')) {
                                    const hasReply = p.querySelector('[data-message-author-role="assistant"], button[aria-label*="Bad" i], button[aria-label*="Thumbs" i], button[aria-label*="Good" i]');
                                    if (!hasReply && !String(p.innerText || '').includes('他のAIモデル')) return true;
                                }
                            }
                        } catch (e) {}
                        return false;
                    }
                    const allBtns = [];
                    collectCopyBtns(document, allBtns);
                    const visBtns = allBtns.filter(b => {
                        try {
                            if (b.disabled || b.getAttribute('aria-disabled') === 'true') return false;
                            const cs = window.getComputedStyle(b);
                            if (!cs || cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') <= 0.05) return false;
                            const r = b.getBoundingClientRect();
                            if (!r || r.width <= 0 || r.height <= 0) return false;
                            if (b.closest && b.closest('pre, code, [data-message-author-role="user"]')) return false;
                            if (isUserCopyBtn(b)) return false;
                            return true;
                        } catch (e) { return false; }
                    });
                    const targetBtn = visBtns.length > 0 ? visBtns[visBtns.length - 1] : null;
                    if (!targetBtn) return '';
                    targetBtn.scrollIntoView({ block: 'center' });
                    targetBtn.click();
                    await new Promise(res => setTimeout(res, 180));
                    if (window.__aiAutoCapturedText && window.__aiAutoCapturedText.trim()) {
                        return window.__aiAutoCapturedText.trim();
                    }
                    try {
                        if (navigator.clipboard && navigator.clipboard.readText) {
                            const clipTxt = await Promise.race([
                                navigator.clipboard.readText(),
                                new Promise(res => setTimeout(() => res(''), 400))
                            ]);
                            if (clipTxt && String(clipTxt).trim()) return String(clipTxt).trim();
                        }
                    } catch (e) {}
                    return '';
                }""", {"promptText": prompt_text})
                resolved = _filter_prompt_echo(copied_raw, clean_fb)
                if resolved and len(resolved) >= 10:
                    return resolved
            except Exception:
                pass
            return clean_fb

        # ラグを考慮し、応答テキストが出現して完全に停止・安定するまで最大90秒待機（出力確認後に確定）
        last_txt = ""
        last_is_gen = False
        clean_stable_ticks = 0
        unchanged_ticks = 0
        eval_err_logged = False
        copy_probe_ticks = 0
        retried_submit = False
        time.sleep(0.4)
        for tick in range(180):
            time.sleep(0.5)
            try:
                ext = _evaluate_ai_output(allow_body_diff=(tick >= 2))
            except Exception as e_eval:
                if not eval_err_logged and log_func:
                    log_func(f"[WARN] [AI専用Window:{engine}] 応答監視中に一時エラー: {e_eval}")
                    eval_err_logged = True
                ext = {"text": "", "isGenerating": False, "hasNewCopyBtn": False, "copyBtnCount": 0, "siteError": ""}

            raw_cur_txt = _strip_ai_ui_noise_lines(str((ext or {}).get("text") or "").strip()) if isinstance(ext, dict) else ""
            is_gen = bool((ext or {}).get("isGenerating")) if isinstance(ext, dict) else False
            has_new_copy = bool((ext or {}).get("hasNewCopyBtn")) if isinstance(ext, dict) else False
            site_err = str((ext or {}).get("siteError") or "") if isinstance(ext, dict) else ""

            if raw_cur_txt and _is_ai_pending_placeholder(raw_cur_txt):
                cur_txt = ""
                is_gen = True
            else:
                cur_txt = _strip_ai_urls_and_citations(_strip_ai_search_status_blocks(raw_cur_txt))
                if cur_txt and _is_ai_pending_placeholder(cur_txt):
                    cur_txt = ""
                    is_gen = True

            if site_err and not cur_txt and tick >= 8:
                raise RuntimeError(f"{engine} (固定AIウィンドウ) でサイトエラー/利用制限を検出しました")
            if not cur_txt and tick in (8, 24, 48) and _is_bot_challenge():
                raise RuntimeError(f"{engine} (固定AIウィンドウ) でボット認証(Cloudflare/CAPTCHA)を検出しました")
            if not cur_txt and not last_txt and not is_gen and not has_new_copy and tick >= 70:
                raise RuntimeError(f"{engine} (固定AIウィンドウ) から35秒以上応答が得られないためスキップします")

            # 6秒経過しても出力がなく、入力欄にプロンプトが残っている場合は1回だけ再送信
            if not cur_txt and not last_txt and not retried_submit and tick == 12:
                try:
                    still_v = input_box.input_value() if tag_name in ("textarea", "input") else input_box.inner_text()
                    if still_v and len(still_v.strip()) > 20:
                        retried_submit = True
                        page.keyboard.press("Enter")
                        time.sleep(0.3)
                        for sb_sel in (
                            'button#chatSubmitButton',
                            '#chatSubmitButton',
                            'button#send-btn',
                            '#send-btn',
                            'button.send-button',
                            'button[data-test-id="send-button"]',
                            'button[data-testid="send-button"]',
                            'button[data-testid*="submit" i]',
                            'button[aria-label*="Send" i]',
                            'button[aria-label*="Submit" i]',
                            'form button[type="submit"]',
                            'button[type="submit"]',
                        ):
                            try:
                                sb2 = target_ctx.locator(sb_sel).last
                                if sb2.is_visible(timeout=200) and sb2.is_enabled(timeout=200):
                                    sb2.click()
                                    break
                            except Exception:
                                pass
                except Exception:
                    pass

            if cur_txt and _is_ai_refusal_response(cur_txt):
                raise RuntimeError(f"{engine} (固定AIウィンドウ) が内容制限により生成を拒否したため即座にスキップします")

            if (not cur_txt or len(cur_txt) < 12) and not is_gen and has_new_copy and tick >= 8:
                copy_probe_ticks += 1
                if copy_probe_ticks in (1, 5, 10):
                    probed = _try_copy_via_button("")
                    if probed and _is_ai_refusal_response(probed):
                        raise RuntimeError(f"{engine} (固定AIウィンドウ) が生成不可/ポリシー制限を返したためスキップします")
                    if probed and len(probed) >= 12 and not _is_ai_pending_placeholder(probed):
                        time.sleep(0.8)
                        probed2 = _try_copy_via_button(probed)
                        try:
                            ext_chk = _evaluate_ai_output(allow_body_diff=True)
                            gen_chk = bool((ext_chk or {}).get("isGenerating")) if isinstance(ext_chk, dict) else False
                        except Exception:
                            gen_chk = False
                        if not gen_chk and probed2 and probed2 == probed:
                            if log_func:
                                log_func(f"[INFO] 🤖 [AI専用Window] {engine} のコピーボタンから出力完了本文を取得しました ({len(probed2)}文字)")
                            return probed2
                        if probed2:
                            last_txt = probed2

            if cur_txt and len(cur_txt) >= 12:
                last_is_gen = is_gen
                if cur_txt == last_txt:
                    unchanged_ticks += 1
                    clean_stable_ticks = 0 if is_gen else (clean_stable_ticks + 1)
                    # ストリーミング終了後、ラグを挟んだ追記がないか十分確認（コピーボタン有=2秒以上、無し=3秒以上静止）
                    ready_clean = (not is_gen) and (
                        (has_new_copy and clean_stable_ticks >= 4) or (clean_stable_ticks >= 6)
                    )
                    # Stop表示が消えないサイトでも長時間完全停止(7〜12秒)かつ十分な文章がある場合のみフォールバック確定
                    ready_cap = (len(cur_txt) >= 45 and bool(re.search(r'[。！？!?]', cur_txt))) and (
                        (has_new_copy and unchanged_ticks >= 14) or (unchanged_ticks >= 24)
                    )
                    if ready_clean or ready_cap:
                        time.sleep(0.6)
                        try:
                            ext2 = _evaluate_ai_output(allow_body_diff=(tick >= 2))
                        except Exception:
                            ext2 = ext
                        raw_cur_txt2 = _strip_ai_ui_noise_lines(str((ext2 or {}).get("text") or "").strip()) if isinstance(ext2, dict) else cur_txt
                        is_gen2 = bool((ext2 or {}).get("isGenerating")) if isinstance(ext2, dict) else False
                        if raw_cur_txt2 and _is_ai_pending_placeholder(raw_cur_txt2):
                            last_txt = ""
                            clean_stable_ticks = 0
                            unchanged_ticks = 0
                            continue
                        cur_txt2 = _strip_ai_urls_and_citations(_strip_ai_search_status_blocks(raw_cur_txt2))
                        if cur_txt2 and _is_ai_pending_placeholder(cur_txt2):
                            last_txt = ""
                            clean_stable_ticks = 0
                            unchanged_ticks = 0
                            continue
                        if cur_txt2 == cur_txt and (not is_gen2 or ready_cap):
                            if _is_ai_refusal_response(cur_txt2):
                                raise RuntimeError(f"{engine} (固定AIウィンドウ) が内容制限により生成を拒否したためスキップします")
                            final_txt = _try_copy_via_button(cur_txt2)
                            if final_txt and abs(len(final_txt) - len(cur_txt2)) > 3:
                                time.sleep(0.6)
                                final_txt2 = _try_copy_via_button(cur_txt2)
                                if final_txt2:
                                    final_txt = final_txt2
                            if _is_ai_refusal_response(final_txt):
                                raise RuntimeError(f"{engine} (固定AIウィンドウ) が内容制限により生成を拒否したためスキップします")
                            if final_txt and len(final_txt.strip()) >= 10 and not _is_ai_pending_placeholder(final_txt):
                                if log_func:
                                    log_func(f"[INFO] 🤖 [AI専用Window] {engine} の出力完了と文章安定を確認しました ({len(final_txt)}文字)")
                                return final_txt
                        else:
                            if cur_txt2:
                                last_txt = cur_txt2
                            clean_stable_ticks = 0
                            unchanged_ticks = 0
                else:
                    last_txt = cur_txt
                    clean_stable_ticks = 0
                    unchanged_ticks = 0

        if last_txt and len(last_txt) >= 12 and not _is_ai_pending_placeholder(last_txt) and (not last_is_gen or (unchanged_ticks >= 16 and len(last_txt) >= 45)):
            if _is_ai_refusal_response(last_txt):
                raise RuntimeError(f"{engine} (固定AIウィンドウ) が内容制限により生成を拒否したためスキップします")
            final_txt = _try_copy_via_button(last_txt) or last_txt
            if _is_ai_refusal_response(final_txt):
                raise RuntimeError(f"{engine} (固定AIウィンドウ) が内容制限により生成を拒否したためスキップします")
            if final_txt and len(final_txt.strip()) >= 10 and not _is_ai_pending_placeholder(final_txt):
                if log_func:
                    log_func(f"[INFO] 🤖 [AI専用Window] {engine} の出力を取得しました ({len(final_txt)}文字)")
                return final_txt
        raise RuntimeError(f"{engine} (固定AIウィンドウ) の応答取得がタイムアウトしました")
    finally:
        try:
            # CDPクライアント接続だけ切り離す（固定AI Chromeウィンドウ自体は開いたまま保持！）
            browser.close()
        except Exception:
            pass


def _generate_with_single_engine(engine, prompt_text, ai_cfg, playwright_obj=None, base_dir=BASE_DIR, log_func=print):
    meta = AI_ENGINE_DEFAULTS.get(engine, {})
    model_name = str(ai_cfg.get("model_name") or "").strip() or meta.get("model", "")
    api_key, base_url = _parse_api_key_or_url(ai_cfg.get("api_key_or_url"), default_url=meta.get("api_url", ""))
    ai_win_sync = bool(ai_cfg.get("ai_window_sync", True))
    mode = meta.get("mode", "web")

    if engine == "chrome_builtin":
        return _generate_via_fixed_ai_window(playwright_obj, engine, prompt_text, model_name=model_name, base_dir=base_dir, log_func=log_func)

    # 1. Gemini REST
    if engine == "gemini":
        if api_key or (base_url and base_url != meta.get("api_url", "")):
            url = base_url or f"https://generativelanguage.googleapis.com/v1beta/models/{model_name or 'gemini-2.5-flash'}:generateContent?key={api_key}"
            if api_key and "key=" not in url and url.startswith("https://generativelanguage.googleapis.com"):
                sep = "&" if "?" in url else "?"
                url = f"{url}{sep}key={api_key}"
            data = _http_post_json(url, {
                "contents": [{"parts": [{"text": prompt_text}]}],
                "generationConfig": {"temperature": 0.9, "maxOutputTokens": 700},
            })
            cands = data.get("candidates") or []
            if cands:
                parts = ((cands[0].get("content") or {}).get("parts")) or []
                txt = "".join(str(pt.get("text") or "") for pt in parts).strip()
                if txt:
                    return txt
            raise RuntimeError("Gemini APIから本文を取得できませんでした")
        elif ai_win_sync:
            return _generate_via_fixed_ai_window(playwright_obj, engine, prompt_text, model_name=model_name, base_dir=base_dir, log_func=log_func)
        raise RuntimeError("gemini: APIキー/URL未設定かつAI専用ウィンドウ連携=0")

    # 2. Anthropic Claude REST
    if engine == "claude":
        if api_key:
            url = base_url or "https://api.anthropic.com/v1/messages"
            data = _http_post_json(
                url,
                {
                    "model": model_name or "claude-3-5-haiku-latest",
                    "max_tokens": 700,
                    "messages": [{"role": "user", "content": prompt_text}],
                },
                headers={"x-api-key": api_key, "anthropic-version": "2023-06-01"},
            )
            content = data.get("content") or []
            txt = "".join(str(b.get("text") or "") for b in content if isinstance(b, dict)).strip()
            if txt:
                return txt
            raise RuntimeError("Claude APIから本文を取得できませんでした")
        elif ai_win_sync:
            return _generate_via_fixed_ai_window(playwright_obj, engine, prompt_text, model_name=model_name, base_dir=base_dir, log_func=log_func)
        raise RuntimeError("claude: APIキー未設定かつAI専用ウィンドウ連携=0")

    # 3. Ollama REST (キー不要ローカル接続)
    if engine == "ollama":
        url = base_url or "http://127.0.0.1:11434/api/chat"
        if url.endswith("/"):
            url = url[:-1]
        if not url.endswith("/api/chat") and not url.endswith("/v1/chat/completions"):
            url = url + "/api/chat"
        hdrs = {"Authorization": f"Bearer {api_key}"} if api_key else {}
        if url.endswith("/v1/chat/completions"):
            data = _http_post_json(url, {
                "model": model_name or "llama3.2",
                "messages": [{"role": "user", "content": prompt_text}],
                "temperature": 0.9,
            }, headers=hdrs, timeout=60)
            choices = data.get("choices") or []
            txt = (((choices[0].get("message") or {}).get("content")) if choices else "") or ""
            if txt.strip():
                return txt.strip()
        else:
            data = _http_post_json(url, {
                "model": model_name or "llama3.2",
                "messages": [{"role": "user", "content": prompt_text}],
                "stream": False,
            }, headers=hdrs, timeout=60)
            txt = str(((data.get("message") or {}).get("content")) or data.get("response") or "").strip()
            if txt:
                return txt
        raise RuntimeError("Ollamaから本文を取得できませんでした")

    # 4. OpenAI互換REST API系（キー必須系 / ローカル不要系）または Web AI Window連携
    if mode in ("openai", "openai_nokey", "web_or_openai"):
        is_custom_url = bool(base_url and base_url != meta.get("api_url", ""))
        can_call_http = bool(api_key or mode == "openai_nokey" or is_custom_url)
        if can_call_http and (base_url or meta.get("api_url")):
            url = base_url or meta["api_url"]
            if url.endswith("/v1"):
                url = url + "/chat/completions"
            hdrs = {}
            if api_key:
                hdrs["Authorization"] = f"Bearer {api_key}"
            if engine == "openrouter":
                hdrs["HTTP-Referer"] = "https://threads.net/"
                hdrs["X-Title"] = "ThreadsAutoPoster"
            data = _http_post_json(
                url,
                {
                    "model": model_name or meta.get("model") or "gpt-4o-mini",
                    "messages": [{"role": "user", "content": prompt_text}],
                    "temperature": 0.9,
                    "max_tokens": 700,
                },
                headers=hdrs,
                timeout=45,
            )
            choices = data.get("choices") or []
            txt = (((choices[0].get("message") or {}).get("content")) if choices else "") or ""
            if txt.strip():
                return txt.strip()
            raise RuntimeError(f"{engine} APIから本文を取得できませんでした")
        if mode == "web_or_openai" and ai_win_sync:
            return _generate_via_fixed_ai_window(playwright_obj, engine, prompt_text, model_name=model_name, base_dir=base_dir, log_func=log_func)
        raise RuntimeError(f"{engine}: APIキーまたは接続URLが未設定です")

    # 5. 無料Webチャット系 (duckai / venice / deepai / copilot)
    if base_url and base_url != meta.get("api_url", "") and base_url.startswith(("http://127.", "http://localhost")) or api_key:
        url = base_url or meta.get("api_url")
        if url:
            hdrs = {"Authorization": f"Bearer {api_key}"} if api_key else {}
            data = _http_post_json(url, {
                "model": model_name or meta.get("model") or "gpt-4o-mini",
                "messages": [{"role": "user", "content": prompt_text}],
                "temperature": 0.9,
            }, headers=hdrs, timeout=45)
            choices = data.get("choices") or []
            txt = (((choices[0].get("message") or {}).get("content")) if choices else "") or ""
            if txt.strip():
                return txt.strip()

    if ai_win_sync:
        return _generate_via_fixed_ai_window(playwright_obj, engine, prompt_text, model_name=model_name, base_dir=base_dir, log_func=log_func)

    raise RuntimeError(f"{engine}: AI専用ウィンドウ連携(1=ON)を有効にするか、APIキー/接続URLを指定してください")


def generate_ai_post_text(account_name, ai_cfg, prompt_row=None, design_dict=None, playwright_obj=None, base_dir=BASE_DIR, log_func=print, theme_step_out=None, commit_theme=False):
    """指定エンジン(カンマ複数指定対応)＆フォールバック候補でThreads投稿文章を生成する（API優先＋必要時は固定_ai_window利用）"""
    local_theme_step = {}
    prompt_text = _build_ai_generation_prompt(
        account_name,
        ai_cfg,
        prompt_row=prompt_row,
        design_dict=design_dict,
        base_dir=base_dir,
        theme_step_out=local_theme_step,
    )
    if local_theme_step:
        if isinstance(theme_step_out, dict):
            theme_step_out.clear()
            theme_step_out.update(local_theme_step)
        if log_func:
            t_pos = f"{local_theme_step['theme_idx'] + 1}/{local_theme_step['total_themes']}"
            s_pos = f"・項目 {local_theme_step['sub_idx'] + 1}/{local_theme_step['total_items']}" if local_theme_step.get("total_items") else ""
            log_func(f"[INFO] 🎯 [{account_name}] 自動テーマ抽出 (テーマ {t_pos}{s_pos}): {local_theme_step['step_label']}")
    primaries = _parse_engine_list(ai_cfg.get("engine", "duckai"), default_fallback="duckai")
    raw_fallback = str(ai_cfg.get("fallback_candidates") or "").strip()
    chain = _resolve_ai_engine_chain(ai_cfg.get("engine", "duckai"), raw_fallback)
    model_map = _resolve_engine_models_for_chain(ai_cfg.get("model_name", ""), primaries, chain)
    cred_map = _resolve_engine_credentials_for_chain(ai_cfg.get("api_key_or_url", ""), primaries, chain)

    # フォールバック候補が空欄の場合は「指定エンジン + ログイン不要無料AI(7種) + 開いているAIタブ/ローカルAI + APIキー設定済」を自動選定
    if not raw_fallback:
        login_free_webs = {"duckai", "gemini", "venice", "plai", "deepai", "copilot", "pollinations"}
        runtime_ready = _detect_ready_runtime_engines()
        filtered_chain = []
        for e in chain:
            has_cred = any(str(c or "").strip() for c in (cred_map.get(e) or []))
            if e in primaries or e in login_free_webs or e in runtime_ready or has_cred:
                filtered_chain.append(e)
        chain = filtered_chain or primaries

    errors = []

    owned_pw = None
    try:
        pw_to_use = playwright_obj
        for eng_idx, eng in enumerate(chain):
            eng_models = model_map.get(eng) or [""]
            eng_creds = cred_map.get(eng) or [""]
            for mod_val in eng_models:
                for cred_val in eng_creds:
                    try:
                        local_cfg = dict(ai_cfg)
                        local_cfg["model_name"] = mod_val
                        local_cfg["api_key_or_url"] = cred_val

                        parsed_key, parsed_url = _parse_api_key_or_url(cred_val, default_url=AI_ENGINE_DEFAULTS.get(eng, {}).get("api_url", ""))
                        is_custom_url = bool(parsed_url and parsed_url != AI_ENGINE_DEFAULTS.get(eng, {}).get("api_url", ""))
                        eng_mode = AI_ENGINE_DEFAULTS.get(eng, {}).get("mode", "")
                        if eng_mode == "openai" and not parsed_key and not is_custom_url:
                            continue
                        needs_pw = (
                            eng in ("plai", "duckai", "deepai", "venice", "copilot", "chrome_builtin")
                            or (bool(local_cfg.get("ai_window_sync", True)) and not parsed_key and not is_custom_url and eng_mode not in ("openai", "ollama", "openai_nokey"))
                        )
                        if needs_pw and pw_to_use is None and bool(local_cfg.get("ai_window_sync", True)):
                            from playwright.sync_api import sync_playwright
                            owned_pw = sync_playwright().start()
                            pw_to_use = owned_pw

                        try:
                            raw_out = _generate_with_single_engine(
                                eng, prompt_text, local_cfg, playwright_obj=pw_to_use, base_dir=base_dir, log_func=log_func
                            )
                        except Exception as e_gem_rest:
                            if eng == "gemini" and (parsed_key or is_custom_url) and bool(local_cfg.get("ai_window_sync", True)):
                                if log_func:
                                    err_s = str(e_gem_rest).splitlines()[0].strip() if str(e_gem_rest) else str(e_gem_rest)
                                    log_func(f"[WARN] [{account_name}] gemini API失敗({err_s}) ➔ Gemini Web(ログイン不要)で再試行します")
                                if pw_to_use is None:
                                    from playwright.sync_api import sync_playwright
                                    owned_pw = sync_playwright().start()
                                    pw_to_use = owned_pw
                                web_cfg = dict(local_cfg)
                                web_cfg["api_key_or_url"] = ""
                                raw_out = _generate_with_single_engine(
                                    eng, prompt_text, web_cfg, playwright_obj=pw_to_use, base_dir=base_dir, log_func=log_func
                                )
                            else:
                                raise
                        if _is_ai_refusal_response(raw_out):
                            raise RuntimeError(f"{eng} が内容制限により生成を拒否したためスキップします")
                        cleaned = _clean_ai_generated_post_text(raw_out, prompt_text=prompt_text)
                        if cleaned:
                            if commit_theme and local_theme_step:
                                _commit_ai_theme_step(local_theme_step)
                            if eng_idx > 0 and log_func:
                                log_func(f"[INFO] [{account_name}] 🔄 自動切替エンジン ({eng}) で投稿文を生成しました")
                            return cleaned, eng, None
                        errors.append(f"{eng}: 空の応答")
                    except Exception as e_eng:
                        err_summary = str(e_eng).splitlines()[0].strip() if str(e_eng) else str(e_eng)
                        errors.append(f"{eng}: {err_summary}")
                        if log_func:
                            next_hint = f" ➔ 次({chain[eng_idx + 1]})へ自動切替" if eng_idx + 1 < len(chain) else ""
                            log_func(f"[WARN] [{account_name}] AI生成試行 ({eng}) 失敗: {err_summary}{next_hint}")
        if log_func:
            log_func(f"[WARN] [{account_name}] 💡 安定化ヒント: 無料Webサイト(Duck.ai/DeepAI/Venice等)が制限・認証で不安定な場合は、Excel「AIポスト」でAIエンジンに groq または gemini と無料APIキーを設定するか、AI専用WindowでGemini/ChatGPTに一度ログインしておくと安定動作します。")
        return "", chain[0] if chain else "duckai", " / ".join(errors[:4])
    finally:
        if owned_pw is not None:
            try:
                owned_pw.stop()
            except Exception:
                pass


def _is_new_layout_ai_sheet(ws):
    r3_txt = " ".join(str(ws.cell(row=3, column=c).value or "") for c in range(1, 6))
    r7_txt = " ".join(str(ws.cell(row=7, column=c).value or "") for c in range(1, 6))
    r8_txt = " ".join(str(ws.cell(row=8, column=c).value or "") for c in range(1, 6))
    return ("AIエンジン" in r3_txt) or ("プロンプト項目" in r7_txt) or ("プロンプト項目" in r8_txt)


def _clear_stale_ai_merges_and_cols(ws):
    for rng in list(ws.merged_cells.ranges):
        try:
            ws.unmerge_cells(str(rng))
        except Exception:
            pass
    max_c = max(ws.max_column or 5, 14)
    if max_c >= 6:
        from openpyxl.styles import PatternFill, Border
        no_fill = PatternFill(fill_type=None)
        no_border = Border()
        for r in range(1, max(ws.max_row or 25, 25) + 1):
            for c in range(6, max_c + 1):
                cell = ws.cell(row=r, column=c)
                cell.value = None
                cell.fill = no_fill
                cell.border = no_border
    try:
        from openpyxl.utils import get_column_letter
        for c in range(6, 15):
            ws.column_dimensions[get_column_letter(c)].width = None
    except Exception:
        pass


def style_ai_post_worksheet(ws):
    """「AIポスト」シートを最新レイアウト(A1:E22＋Row24履歴ログ、F列以降空白)として配色整形"""
    try:
        from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
        from openpyxl.formatting.rule import CellIsRule
    except Exception:
        return

    try:
        try:
            ws.views.sheetView[0].showGridLines = True
        except Exception:
            pass
        ws.freeze_panes = f"A{AI_SECTION_START_ROW}"

        _clear_stale_ai_merges_and_cols(ws)

        purple_side = Side(style="thin", color="4C1D95")
        indigo_side = Side(style="thin", color="312E81")
        data_side = Side(style="thin", color="CBD5E1")
        dashed_side = Side(style="dashed", color="4338CA")

        border_top_purple = Border(left=purple_side, right=purple_side, top=purple_side, bottom=purple_side)
        border_top_indigo = Border(left=indigo_side, right=indigo_side, top=indigo_side, bottom=indigo_side)
        border_data = Border(left=data_side, right=data_side, top=data_side, bottom=data_side)

        fill_purple_hdr = PatternFill("solid", start_color="432889", end_color="432889")
        fill_navy_hdr = PatternFill("solid", start_color="231F5E", end_color="231F5E")
        fill_tbl_hdr = PatternFill("solid", start_color="312E81", end_color="312E81")
        fill_top_val = PatternFill("solid", start_color="EDE9FE", end_color="EDE9FE")
        fill_dashed_box = PatternFill("solid", start_color="FAF9FF", end_color="FAF9FF")
        fill_white = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")
        fill_even = PatternFill("solid", start_color="F8FAFC", end_color="F8FAFC")
        fill_green = PatternFill("solid", start_color="DCFCE7", end_color="DCFCE7")
        fill_amber = PatternFill("solid", start_color="FEF3C7", end_color="FEF3C7")
        fill_red = PatternFill("solid", start_color="FEE2E2", end_color="FEE2E2")
        fill_id_col = PatternFill("solid", start_color="F1F5F9", end_color="F1F5F9")

        font_hdr = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        font_top_val = Font(name="Meiryo UI", size=10, bold=False, color="3B0764")
        font_memo = Font(name="Meiryo UI", size=8, bold=False, color="334155")
        font_guide_b = Font(name="Meiryo UI", size=9, bold=True, color="1E1B4B")
        font_guide_s = Font(name="Meiryo UI", size=9, bold=False, color="312E81")
        font_sec_lbl = Font(name="Meiryo UI", size=10, bold=True, color="0F172A")
        font_body = Font(name="Meiryo UI", size=9, bold=False, color="0F172A")
        font_desc = Font(name="Meiryo UI", size=9, bold=False, color="334155")
        font_green = Font(name="Meiryo UI", size=10, bold=True, color="166534")
        font_amber = Font(name="Meiryo UI", size=10, bold=True, color="92400E")
        font_red = Font(name="Meiryo UI", size=10, bold=True, color="991B1B")
        font_id = Font(name="Meiryo UI", size=9, bold=True, color="334155")

        align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
        align_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
        align_lt = Alignment(horizontal="left", vertical="top", wrap_text=True)

        col_widths = {"A": 24, "B": 26, "C": 30, "D": 22, "E": 38}
        for c_let, c_w in col_widths.items():
            ws.column_dimensions[c_let].width = c_w

        # Row 1 & Row 2: 実行時間 / 曜日 / ポスト間隔 / 有効/無効 / メモ
        ws.row_dimensions[1].height = 28
        ws.row_dimensions[2].height = 42
        for c in range(1, 6):
            c1 = ws.cell(row=1, column=c)
            c1.fill = fill_purple_hdr
            c1.font = font_hdr
            c1.border = border_top_purple
            c1.alignment = align_c

            c2 = ws.cell(row=2, column=c)
            v2 = str(c2.value or "").strip()
            c2.border = border_top_purple
            if c == 4:
                is_off = v2 in ["無効", "停止", "OFF", "off", "0", "false"]
                c2.fill = fill_red if is_off else fill_green
                c2.font = font_red if is_off else font_green
                c2.alignment = align_c
            elif c == 5:
                c2.fill = fill_white
                c2.font = font_memo
                c2.alignment = align_l
            else:
                c2.fill = fill_top_val
                c2.font = font_top_val
                c2.alignment = align_c
            if c in (1, 2, 3):
                c2.number_format = "@"

        # Row 3 & Row 4: AIエンジン / モデル名 / フォールバック / ウィンドウ連携 / APIキー・URL
        ws.row_dimensions[3].height = 32
        ws.row_dimensions[4].height = 30
        from openpyxl.comments import Comment
        for c in range(1, 6):
            c3 = ws.cell(row=3, column=c)
            c3.fill = fill_navy_hdr
            c3.font = font_hdr
            c3.border = border_top_indigo
            c3.alignment = align_c
            if c == 1:
                c3.comment = Comment(
                    "使用可能エンジン(19種):\n"
                    "duckai / gemini / venice / plai / deepai / copilot / pollinations / groq / chatgpt / grok / claude / perplexity / deepseek / qwen / mistral / openrouter / ollama / lmstudio / chrome_builtin\n\n"
                    "※カンマ「,」区切りで複数指定可（例: duckai, gemini, venice）\n"
                    "失敗時はログイン不要サイト優先で次のAIへ自動切替します。",
                    "ThreadsAutoPoster",
                )
            elif c == 3:
                c3.comment = Comment(
                    "空欄: 失敗時に他の利用可能エンジン(ログイン不要優先→全19種)へ自動切替\n"
                    "off: 追加自動切替なし\n"
                    "カンマ区切り指定可: 例 duckai, gemini, venice",
                    "ThreadsAutoPoster",
                )

            c4 = ws.cell(row=4, column=c)
            c4.border = border_top_indigo
            c4.fill = fill_white if c in (2, 3, 4, 5) else fill_top_val
            c4.font = Font(name="Meiryo UI", size=10, bold=False, color="0F172A") if c == 4 else (
                font_top_val if c == 1 else font_body
            )
            c4.alignment = align_l if c == 5 else align_c
            c4.number_format = "@"

        # Row 5 & Row 6: 破線ガイド枠 (A5:E5 & A6:E6)
        ws.merge_cells("A5:E5")
        ws.merge_cells("A6:E6")
        ws.row_dimensions[5].height = 24
        ws.row_dimensions[6].height = 22
        ws.cell(
            row=5,
            column=1,
            value="【ログイン不要(優先7種): duckai / gemini / venice / plai / deepai / copilot / pollinations】 ｜ 【API・その他(13種): groq / gemini / chatgpt / grok / claude / perplexity / deepseek / qwen / mistral / openrouter / ollama / lmstudio / chrome_builtin】",
        )
        ws.cell(
            row=6,
            column=1,
            value="【カンマ(,)複数指定・自動切替】例) エンジン: duckai, gemini, venice ／ 失敗時はログイン不要優先で自動切替（モデル・APIも「,」複数指定可）",
        )
        for c in range(1, 6):
            c5 = ws.cell(row=5, column=c)
            c5.fill = fill_dashed_box
            c5.font = font_guide_b
            c5.alignment = align_l
            c5.border = Border(
                top=dashed_side,
                left=dashed_side if c == 1 else None,
                right=dashed_side if c == 5 else None,
            )
            c6 = ws.cell(row=6, column=c)
            c6.fill = fill_dashed_box
            c6.font = font_guide_s
            c6.alignment = align_l
            c6.border = Border(
                bottom=dashed_side,
                left=dashed_side if c == 1 else None,
                right=dashed_side if c == 5 else None,
            )

        # Row 7: Threads投稿時設定（コミュニティまたはトピック）
        ws.merge_cells(f"B{AI_TOPIC_ROW}:C{AI_TOPIC_ROW}")
        ws.merge_cells(f"D{AI_TOPIC_ROW}:E{AI_TOPIC_ROW}")
        ws.row_dimensions[AI_TOPIC_ROW].height = 30
        fill_topic_lbl = PatternFill("solid", start_color="0F766E", end_color="0F766E")
        fill_topic_val = PatternFill("solid", start_color="F0FDFA", end_color="F0FDFA")
        c_tp_lbl = ws.cell(row=AI_TOPIC_ROW, column=1, value="コミュニティまたはトピック")
        c_tp_lbl.fill = fill_topic_lbl
        c_tp_lbl.font = font_hdr
        c_tp_lbl.border = border_data
        c_tp_lbl.alignment = align_l
        c_tp_val = ws.cell(row=AI_TOPIC_ROW, column=2)
        c_tp_val.font = font_body
        c_tp_val.alignment = align_l
        c_tp_val.number_format = "@"
        for col_bc in (2, 3):
            cc = ws.cell(row=AI_TOPIC_ROW, column=col_bc)
            cc.fill = fill_topic_val
            cc.border = border_data
        c_tp_desc = ws.cell(
            row=AI_TOPIC_ROW,
            column=4,
            value="Threads投稿時にアカウント名横へ自動設定（複数時は「,」区切りで順番切替／空欄時は設定なし）",
        )
        c_tp_desc.font = font_desc
        c_tp_desc.alignment = align_l
        for col_de in (4, 5):
            ce = ws.cell(row=AI_TOPIC_ROW, column=col_de)
            ce.fill = fill_white
            ce.border = border_data

        # Row 8: 構造化プロンプト見出し
        ws.merge_cells(f"B{AI_SECTION_HEADER_ROW}:C{AI_SECTION_HEADER_ROW}")
        ws.merge_cells(f"D{AI_SECTION_HEADER_ROW}:E{AI_SECTION_HEADER_ROW}")
        ws.row_dimensions[AI_SECTION_HEADER_ROW].height = 26
        ws.cell(row=AI_SECTION_HEADER_ROW, column=1, value="プロンプト項目 (AI送信順)")
        ws.cell(row=AI_SECTION_HEADER_ROW, column=2, value="AIへ送る設定内容 (ここを編集)")
        ws.cell(row=AI_SECTION_HEADER_ROW, column=4, value="各項目の説明")
        for c in range(1, 6):
            ch = ws.cell(row=AI_SECTION_HEADER_ROW, column=c)
            ch.fill = fill_tbl_hdr
            ch.font = font_hdr
            ch.border = border_top_indigo
            ch.alignment = align_l

        # Rows 8-21: 14項目プロンプトテーブル (パステル行 / AI送信順)
        sec_palette = [
            ("FFEDD5", "FFF7ED"),  # 00 導入文
            ("EDE9FE", "F5F3FF"),  # 01 あなたの役割
            ("E0EAFF", "F5F8FF"),  # 02 キャラ設定
            ("E0F2FE", "F0F9FF"),  # 03 ターゲット層
            ("FAE8FF", "FDF4FF"),  # 04 ポストの目的
            ("CCFBF1", "F0FDFA"),  # 05 アカウント知識DB
            ("E0E7FF", "EEF2FF"),  # 06 投稿テーマ（切り口）
            ("DCFCE7", "F0FDF4"),  # 07 具体的なCTA（行動喚起）
            ("FEF3C7", "FFFBEB"),  # 08 口調・文体ルール
            ("E0F7FA", "F0FDFF"),  # 09 今回のポスト条件・依頼内容
            ("EDE9FE", "F5F3FF"),  # 10 ポスト作成指示
            ("F3E8FF", "FAF5FF"),  # 11 作成方針（自動選定）
            ("FFE4E6", "FFF1F2"),  # 12 NGルール
            ("F1F5F9", "F8FAFC"),  # 13 出力ルール
        ]
        for idx_s, (s_key, s_lbl, s_def, s_desc) in enumerate(AI_PROMPT_SECTION_META):
            r_num = AI_SECTION_START_ROW + idx_s
            ws.merge_cells(f"B{r_num}:C{r_num}")
            ws.merge_cells(f"D{r_num}:E{r_num}")
            pal_l, pal_m = sec_palette[idx_s] if idx_s < len(sec_palette) else sec_palette[-1]
            fill_l = PatternFill("solid", start_color=pal_l, end_color=pal_l)
            fill_m = PatternFill("solid", start_color=pal_m, end_color=pal_m)

            ca = ws.cell(row=r_num, column=1)
            ca.value = s_lbl
            ca.fill = fill_l
            ca.font = font_sec_lbl
            ca.border = border_data
            ca.alignment = align_lt

            cb = ws.cell(row=r_num, column=2)
            cur_v = "" if cb.value is None else str(cb.value)
            cb.font = font_body
            cb.alignment = align_lt
            for col_bc in (2, 3):
                cc = ws.cell(row=r_num, column=col_bc)
                cc.fill = fill_m
                cc.border = border_data

            cd = ws.cell(row=r_num, column=4)
            cd.value = s_desc
            cd.font = font_desc
            cd.alignment = align_lt
            for col_de in (4, 5):
                ce = ws.cell(row=r_num, column=col_de)
                ce.fill = fill_white
                ce.border = border_data

            def _wrapped_lines(txt_v, chars_per_line):
                total_l = 0
                for raw_ln in (str(txt_v or "").splitlines() or [""]):
                    # 全角文字を2、半角を1として折り返し行数を概算
                    w_len = sum(2 if ord(ch) > 127 else 1 for ch in raw_ln)
                    total_l += max(1, (w_len + chars_per_line - 1) // chars_per_line)
                return total_l

            line_cnt_val = _wrapped_lines(cur_v, 48)
            line_cnt_desc = _wrapped_lines(s_desc, 52)
            line_cnt = max(2, line_cnt_val, line_cnt_desc)
            ws.row_dimensions[r_num].height = max(44, min(180, 14 + line_cnt * 16))

        # Row 22 spacer (背景・罫線・値クリア) & Row 23+: 実行履歴ログ
        no_fill_sp = PatternFill(fill_type=None)
        no_border_sp = Border()
        ws.row_dimensions[AI_SPACER_ROW].height = 12
        for c_sp in range(1, 6):
            cell_sp = ws.cell(row=AI_SPACER_ROW, column=c_sp)
            cell_sp.value = None
            cell_sp.fill = no_fill_sp
            cell_sp.border = no_border_sp
        ws.row_dimensions[AI_HISTORY_HEADER_ROW].height = 24
        for idx_h, h_txt in enumerate(AI_HISTORY_HEADERS, start=1):
            c_hdr = ws.cell(row=AI_HISTORY_HEADER_ROW, column=idx_h, value=h_txt)
            c_hdr.fill = fill_tbl_hdr
            c_hdr.font = font_hdr
            c_hdr.border = border_top_indigo
            c_hdr.alignment = align_c

        end_r = max(ws.max_row + 8, AI_HISTORY_START_ROW + 14)
        for r_h in range(AI_HISTORY_START_ROW, end_r + 1):
            row_fill = fill_even if (r_h % 2 == 0) else fill_white
            has_txt = False
            for c_h in range(1, 6):
                cell = ws.cell(row=r_h, column=c_h)
                v = str(cell.value or "").strip()
                if v:
                    has_txt = True
                cell.border = border_data
                cell.alignment = align_c if c_h in (1, 3, 4) else align_lt
                if c_h == 4 and v:
                    if "完了" in v or "削除" in v:
                        cell.fill = fill_green
                        cell.font = font_green
                    elif "エラー" in v:
                        cell.fill = fill_red
                        cell.font = font_red
                    else:
                        cell.fill = fill_amber
                        cell.font = font_amber
                elif c_h == 1:
                    cell.fill = fill_id_col
                    cell.font = font_id
                else:
                    cell.fill = row_fill
                    cell.font = font_body
            ws.row_dimensions[r_h].height = 34 if has_txt else 22

        try:
            ws.conditional_formatting._cf_rules.clear()
        except Exception:
            pass
        ws.conditional_formatting.add("D2", CellIsRule(operator="equal", formula=['"有効"'], fill=fill_green, font=font_green))
        ws.conditional_formatting.add("D2", CellIsRule(operator="equal", formula=['"無効"'], fill=fill_red, font=font_red))
        cf_end_r = max(end_r + 100, 300)
        ws.conditional_formatting.add(f"D{AI_HISTORY_START_ROW}:D{cf_end_r}", CellIsRule(operator="equal", formula=['"投稿完了"'], fill=fill_green, font=font_green))
        ws.conditional_formatting.add(f"D{AI_HISTORY_START_ROW}:D{cf_end_r}", CellIsRule(operator="equal", formula=['"投稿完了(削除済)"'], fill=fill_green, font=font_green))
        ws.conditional_formatting.add(f"D{AI_HISTORY_START_ROW}:D{cf_end_r}", CellIsRule(operator="equal", formula=['"指示待機"'], fill=fill_amber, font=font_amber))
        ws.conditional_formatting.add(f"D{AI_HISTORY_START_ROW}:D{cf_end_r}", CellIsRule(operator="equal", formula=['"エラー"'], fill=fill_red, font=font_red))
    except Exception:
        pass


def _write_new_layout_ai_defaults(ws, cfg=None, sections=None, history_rows=None):
    _clear_stale_ai_merges_and_cols(ws)
    try:
        from openpyxl.styles import PatternFill, Border
        no_fill = PatternFill(fill_type=None)
        no_border = Border()
    except Exception:
        no_fill = None
        no_border = None
    for r_clr in range(1, max(ws.max_row or 35, 35) + 1):
        for c_clr in range(1, 6):
            cl = ws.cell(row=r_clr, column=c_clr, value=None)
            if no_fill is not None:
                cl.fill = no_fill
            if no_border is not None:
                cl.border = no_border

    cfg = cfg or {}
    sec_map = dict(sections or {})

    for c_i, h_lbl in enumerate(AI_TOP_ROW1_HEADERS, start=1):
        ws.cell(row=1, column=c_i, value=h_lbl)
    ws.cell(row=2, column=1, value=str(cfg.get("time_slot") or "0:00-0:00").strip())
    ws.cell(row=2, column=2, value=str(cfg.get("weekdays") or "毎日").strip())
    ws.cell(row=2, column=3, value=str(cfg.get("interval_str") or "120〜360分").strip())
    ws.cell(row=2, column=4, value=("有効" if cfg.get("enabled") else "無効"))
    ws.cell(row=2, column=5, value=(cfg.get("memo") if cfg.get("memo") is not None else AI_DEFAULT_MEMO))

    for c_i, h_lbl in enumerate(AI_TOP_ROW3_HEADERS, start=1):
        ws.cell(row=3, column=c_i, value=h_lbl)
    ws.cell(row=4, column=1, value=_normalize_engine_list_str(cfg.get("engine") or "duckai", default_fallback="duckai"))
    ws.cell(row=4, column=2, value=str(cfg.get("model_name") or "").strip())
    ws.cell(row=4, column=3, value=str(cfg.get("fallback_candidates") or "").strip())
    ws.cell(row=4, column=4, value=("1" if cfg.get("ai_window_sync", True) else "0"))
    ws.cell(row=4, column=5, value=str(cfg.get("api_key_or_url") or "").strip())

    ws.cell(row=AI_TOPIC_ROW, column=1, value="コミュニティまたはトピック")
    ws.cell(row=AI_TOPIC_ROW, column=2, value=str(cfg.get("topic") or "").strip())
    ws.cell(
        row=AI_TOPIC_ROW,
        column=4,
        value="Threads投稿時にアカウント名横へ自動設定（複数時は「,」区切りで順番切替／空欄時は設定なし）",
    )

    ws.cell(row=AI_SECTION_HEADER_ROW, column=1, value="プロンプト項目 (AI送信順)")
    ws.cell(row=AI_SECTION_HEADER_ROW, column=2, value="AIへ送る設定内容 (ここを編集)")
    ws.cell(row=AI_SECTION_HEADER_ROW, column=4, value="各項目の説明")

    for idx_s, (s_key, s_lbl, s_def, s_desc) in enumerate(AI_PROMPT_SECTION_META):
        r_num = AI_SECTION_START_ROW + idx_s
        ws.cell(row=r_num, column=1, value=s_lbl)
        val_s = sec_map[s_key] if (s_key in sec_map and sec_map[s_key] is not None) else s_def
        ws.cell(row=r_num, column=2, value=val_s)
        ws.cell(row=r_num, column=4, value=s_desc)

    for c_i, h_lbl in enumerate(AI_HISTORY_HEADERS, start=1):
        ws.cell(row=AI_HISTORY_HEADER_ROW, column=c_i, value=h_lbl)

    if history_rows:
        for idx_h, item in enumerate(history_rows, start=1):
            r_dst = AI_HISTORY_HEADER_ROW + idx_h
            ws.cell(row=r_dst, column=1, value=item.get("id") or idx_h)
            ws.cell(row=r_dst, column=2, value=str(item.get("generated_text") or item.get("prompt") or "").strip())
            ws.cell(row=r_dst, column=3, value=str(item.get("engine_used") or "").strip())
            ws.cell(row=r_dst, column=4, value=str(item.get("status") or "指示待機").strip())
            meta_str = " / ".join(
                x for x in [
                    str(item.get("posted_at") or "").strip(),
                    (f"トピック:{item['topic']}" if str(item.get("topic") or "").strip() else ""),
                    (f"削除:{item['delete_after']}" if str(item.get("delete_after") or "").strip() else ""),
                    str(item.get("error_msg") or "").strip(),
                ] if x
            )
            ws.cell(row=r_dst, column=5, value=meta_str)


def _is_ai_enabled_value(raw_val):
    if isinstance(raw_val, bool):
        return raw_val
    if isinstance(raw_val, (int, float)):
        return raw_val >= 1
    s = unicodedata.normalize("NFKC", str(raw_val or "")).strip().lower()
    if not s:
        return False
    compact = re.sub(r'[\s　]+', '', s)
    if compact in ("無効", "停止", "off", "オフ", "0", "false", "no", "×", "✕", "なし", "無し", "しない", "-", "ー"):
        return False
    if re.match(r'^0(?:\.0+)?(?:\D|$)', compact):
        return False
    return True


def _ai_section_label_map():
    raw_map = {s_lbl: s_key for s_key, s_lbl, _d, _ds in AI_PROMPT_SECTION_META}
    raw_map.update({
        "導入文（固定プロンプト）": "intro",
        "固定プロンプト（冒頭指示）": "intro",
        "固定プロンプト(冒頭指示)": "intro",
        "固定プロンプト（冒頭）": "intro",
        "固定プロンプト": "intro",
        "冒頭指示": "intro",
        "役割": "role",
        "投稿の目的": "purpose",
        "アカウント知識ＤＢ": "knowledge_db",
        "自店の強み・アピールポイント（USP）": "knowledge_db",
        "自店の強み・アピールポイント(USP)": "knowledge_db",
        "投稿テーマ(切り口)": "theme",
        "投稿テーマ": "theme",
        "具体的なCTA(行動喚起)": "cta",
        "口調・文体": "tone_rule",
        "文体ルール": "tone_rule",
        "今回のポスト条件": "post_conditions",
        "依頼内容": "post_conditions",
        "プロンプト": "creation_instruction",
        "作成方針(自動選定)": "selection_policy",
        "作成方針": "selection_policy",
        "出力形式": "output_rule",
    })
    return {unicodedata.normalize("NFKC", k).strip(): v for k, v in raw_map.items()}


def _lookup_ai_section_key(lbl_map, raw_label):
    s = unicodedata.normalize("NFKC", str(raw_label or "")).strip()
    if s in lbl_map:
        return lbl_map[s]
    stripped = re.sub(r'^\d{1,2}[\s　.．:：\-]+', '', s).strip()
    return lbl_map.get(stripped)


def _extract_ai_config_from_ws_rows(ws):
    """ワークシート上のAI設定・プロンプト項目（カスタム名称/旧形式貼り付け含む）・履歴テーブルを柔軟に読み取る"""
    default_sections = {k: d for k, _lbl, d, _desc in AI_PROMPT_SECTION_META}
    cfg = {
        "time_slot": "0:00-0:00",
        "weekdays": "毎日",
        "interval_str": "120〜360分",
        "min_interval_sec": 7200,
        "max_interval_sec": 21600,
        "status": "無効",
        "enabled": False,
        "memo": AI_DEFAULT_MEMO,
        "engine": "duckai",
        "model_name": "",
        "fallback_candidates": "",
        "ai_window_sync": True,
        "ai_window_sync_raw": "1",
        "api_key_or_url": "",
        "topic": "",
    }
    all_r = list(ws.iter_rows(values_only=True))

    def _apply_pair(h_r, v_r):
        hdr1 = [unicodedata.normalize("NFKC", str(c or "")).strip() for c in (h_r or [])[:12]]
        val2 = v_r or []
        for idx, lbl in enumerate(hdr1):
            raw_v = val2[idx] if idx < len(val2) else ""
            v = raw_v.strftime("%H:%M") if hasattr(raw_v, "strftime") else ("" if raw_v is None else str(raw_v).strip())
            if not lbl:
                continue
            if ("実行時間" in lbl or "時間帯" in lbl) and v:
                cfg["time_slot"] = v
            elif "曜日" in lbl and v:
                cfg["weekdays"] = v
            elif "間隔" in lbl and v:
                mn, mx, disp = parse_interval_range(v)
                if mn is not None:
                    cfg["min_interval_sec"] = mn
                    cfg["max_interval_sec"] = mx
                    cfg["interval_str"] = disp
                else:
                    cfg["interval_str"] = v
            elif "有効" in lbl or "状態" in lbl:
                en = _is_ai_enabled_value(v)
                cfg["enabled"] = en
                cfg["status"] = "有効" if en else "無効"
            elif "メモ" in lbl or "備考" in lbl:
                cfg["memo"] = v
            elif ("エンジン" in lbl or lbl.upper() == "AI") and v:
                cfg["engine"] = _normalize_engine_list_str(v, default_fallback="duckai")
            elif "モデル" in lbl:
                cfg["model_name"] = v
            elif "フォールバック" in lbl:
                cfg["fallback_candidates"] = v
            elif "ウィンドウ" in lbl or "window" in lbl.lower():
                sync_off = unicodedata.normalize("NFKC", v).strip().lower() in ["0", "off", "オフ", "false", "無効", "なし", "しない"]
                cfg["ai_window_sync"] = not sync_off
                cfg["ai_window_sync_raw"] = "0" if sync_off else "1"
            elif "API" in lbl.upper() or "URL" in lbl.upper() or "キー" in lbl:
                cfg["api_key_or_url"] = v
            elif "コミュニティ" in lbl or "トピック" in lbl:
                cfg["topic"] = v

    tbl_hdr_idx = None
    for r_i, row in enumerate(all_r[:55], start=1):
        row_txt = " ".join(str(c or "") for c in (row or []))
        if "生成されたポスト" in row_txt or "AI指示プロンプト・テーマ" in row_txt:
            tbl_hdr_idx = r_i
            break

    sec_hdr_idx = None
    top_scan_limit = min(len(all_r) - 1, (tbl_hdr_idx - 1) if tbl_hdr_idx else 14, 14)
    for r_i in range(max(0, top_scan_limit)):
        row_strs = [unicodedata.normalize("NFKC", str(c or "")).strip() for c in (all_r[r_i] or [])[:12]]
        row_txt = " ".join(row_strs)
        if "プロンプト項目" in row_txt or "生成されたポスト" in row_txt or "AI指示プロンプト・テーマ" in row_txt:
            if "プロンプト項目" in row_txt:
                sec_hdr_idx = r_i
            break
        if any(k in row_txt for k in ("実行時間", "時間帯", "有効", "状態", "AIエンジン", "AIモデル", "ウィンドウ")):
            _apply_pair(all_r[r_i], all_r[r_i + 1])

    if sec_hdr_idx is None:
        for r_i in range(len(all_r[:45])):
            row_txt = " ".join(str(c or "") for c in (all_r[r_i] or []))
            if "プロンプト項目" in row_txt:
                sec_hdr_idx = r_i
                break

    lbl_col = 0
    val_col = 1
    if sec_hdr_idx is not None and sec_hdr_idx < len(all_r):
        sh_strs = [unicodedata.normalize("NFKC", str(c or "")).strip() for c in (all_r[sec_hdr_idx] or [])]
        for ci, hs in enumerate(sh_strs):
            if "プロンプト項目" in hs:
                lbl_col = ci
            elif "設定内容" in hs or "AIへ送る" in hs or "内容" in hs:
                val_col = ci
        if val_col == lbl_col:
            val_col = lbl_col + 1

    # 『コミュニティまたはトピック』行が「プロンプト項目」より上にある場合でも確実に読み取る
    topic_scan_end = (tbl_hdr_idx - 1) if tbl_hdr_idx else min(len(all_r), 45)
    for r_i in range(topic_scan_end):
        r_vals_tp = all_r[r_i] or ()
        row_strs_tp = [unicodedata.normalize("NFKC", str(c or "")).strip() for c in r_vals_tp[:6]]
        row_join_tp = " ".join(row_strs_tp)
        if "生成されたポスト" in row_join_tp or "AI指示プロンプト・テーマ" in row_join_tp or "プロンプト項目" in row_join_tp:
            continue
        for c_i, c_lbl in enumerate(row_strs_tp):
            if not c_lbl or len(c_lbl) > 24:
                continue
            if ("コミュニティ" in c_lbl or "トピック" in c_lbl) and not any(ex in c_lbl for ex in ("案内", "ガイド", "例", "※")):
                v_right = r_vals_tp[c_i + 1] if (c_i + 1) < len(r_vals_tp) else None
                v_txt_tp = "" if v_right is None else str(v_right).strip()
                if not v_txt_tp and (r_i + 1) < topic_scan_end:
                    r_below = all_r[r_i + 1] or ()
                    v_below = r_below[c_i] if c_i < len(r_below) else None
                    vb_txt = "" if v_below is None else str(v_below).strip()
                    if vb_txt and "プロンプト項目" not in vb_txt and not vb_txt.startswith(("(", "（", "※", "Threads投稿時")):
                        v_txt_tp = vb_txt
                if v_txt_tp and not v_txt_tp.startswith(("Threads投稿時", "※")):
                    cfg["topic"] = v_txt_tp
                break

    lbl_map = _ai_section_label_map()
    sec_scan_start = (sec_hdr_idx + 1) if sec_hdr_idx is not None else 4
    sec_scan_end = (tbl_hdr_idx - 1) if tbl_hdr_idx else min(len(all_r), 45)
    if sec_scan_start >= sec_scan_end:
        sec_scan_start = 4

    parsed_sections = {}
    prompt_blocks = []
    found_section_rows = False
    is_new_layout = ("AIエンジン" in " ".join(str(c or "") for r in all_r[:6] for c in (r or []))) or (sec_hdr_idx is not None)

    for r_idx_z in range(min(sec_scan_start, len(all_r)), min(sec_scan_end, len(all_r))):
        r_cand = all_r[r_idx_z]
        if not r_cand:
            continue
        r_join = " ".join(str(c or "") for c in r_cand)
        if "生成されたポスト" in r_join or "AI指示プロンプト・テーマ" in r_join or "プロンプト項目" in r_join:
            continue
        if "ログイン不要(" in r_join or "カンマ(,)" in r_join or "実行時間" in r_join or "AIエンジン" in r_join:
            continue
        raw_c0 = str(r_cand[lbl_col] if lbl_col < len(r_cand) else (r_cand[0] if r_cand else "") or "").strip()
        if not raw_c0:
            continue
        # 値列が空で右隣列に値がある場合（結合解除・列ズレ時）も自動拾得
        v_raw = r_cand[val_col] if val_col < len(r_cand) else None
        if v_raw is None and (val_col + 1) < len(r_cand):
            v_raw = r_cand[val_col + 1]
        v_txt = "" if v_raw is None else str(v_raw).strip()

        if ("コミュニティ" in raw_c0 or "トピック" in raw_c0) and not any(ex in raw_c0 for ex in ["案内", "ガイド"]):
            if v_txt and not v_txt.startswith(("Threads投稿時", "※")):
                cfg["topic"] = v_txt
            continue

        s_key = _lookup_ai_section_key(lbl_map, raw_c0)
        if s_key or (sec_hdr_idx is not None):
            found_section_rows = True
            clean_lbl = re.sub(r'^[0-9０-９]{1,2}[\s　.．:：\-]+', '', str(raw_c0).strip()).strip() or str(raw_c0).strip()
            prompt_blocks.append({"label": clean_lbl, "value": v_txt, "key": s_key})
            if s_key:
                parsed_sections[s_key] = v_txt

    if found_section_rows:
        sections = {k: parsed_sections.get(k, "") for k, _lbl, _d, _ds in AI_PROMPT_SECTION_META}
    else:
        sections = dict(default_sections)

    hist_rows = []
    if tbl_hdr_idx and tbl_hdr_idx < len(all_r):
        th = [str(c or "").strip() for c in all_r[tbl_hdr_idx - 1]]
        col_id = next((i for i, h in enumerate(th) if h.upper() == "ID"), 0)
        col_pr = next((i for i, h in enumerate(th) if "プロンプト" in h or "指示" in h), -1)
        col_tp = next((i for i, h in enumerate(th) if "トピック" in h), -1)
        col_dl = next((i for i, h in enumerate(th) if "削除時間" in h), -1)
        col_gn = next((i for i, h in enumerate(th) if "生成された" in h), 1)
        col_eg = next((i for i, h in enumerate(th) if "使用AI" in h or "エンジン" in h), 2)
        col_st = next((i for i, h in enumerate(th) if "ステータス" in h or "状態" in h), 3)
        col_dt = next((i for i, h in enumerate(th) if "完了日時" in h), 4)
        col_er = next((i for i, h in enumerate(th) if "エラー" in h), 4)
        for r_num, row in enumerate(all_r[tbl_hdr_idx:], start=tbl_hdr_idx + 1):
            if not row:
                continue
            row0_s = str(row[0] or "").strip()
            if _lookup_ai_section_key(lbl_map, row0_s):
                continue
            r_hdr_chk = " ".join(str(c or "") for c in row)
            if "生成されたポスト" in r_hdr_chk or "AI指示プロンプト・テーマ" in r_hdr_chk or row0_s.upper() == "ID":
                continue
            pr_v = str(row[col_pr] or "").strip() if col_pr != -1 and col_pr < len(row) else ""
            gn_v = str(row[col_gn] or "").strip() if col_gn != -1 and col_gn < len(row) else ""
            if not pr_v and not gn_v:
                continue
            hist_rows.append({
                "_row_idx": r_num,
                "id": (str(row[col_id]).strip() if col_id < len(row) and row[col_id] is not None else str(r_num - tbl_hdr_idx)),
                "prompt": pr_v,
                "topic": str(row[col_tp] or "").strip() if col_tp != -1 and col_tp < len(row) else "",
                "delete_after": str(row[col_dl] or "").strip() if col_dl != -1 and col_dl < len(row) else "",
                "generated_text": gn_v,
                "engine_used": str(row[col_eg] or "").strip() if col_eg != -1 and col_eg < len(row) else "",
                "status": (str(row[col_st] or "").strip() if col_st != -1 and col_st < len(row) else "") or "指示待機",
                "posted_at": str(row[col_dt] or "").strip() if col_dt != -1 and col_dt < len(row) else "",
                "error_msg": str(row[col_er] or "").strip() if col_er != -1 and col_er < len(row) else "",
            })
    return cfg, sections, prompt_blocks, hist_rows, (tbl_hdr_idx or 0), is_new_layout


def _extract_ai_sheet_state_from_ws(ws):
    cfg, sections, _blocks, hist_rows, tbl_hdr_idx, _is_new = _extract_ai_config_from_ws_rows(ws)
    return cfg, sections, hist_rows, tbl_hdr_idx


def ensure_ai_post_sheet_in_wb(wb, preserve_existing=True):
    """ワークブック内に『AIポスト』シートがなければ標準構成で追加。既存の『AIポスト』シートは保存内容を書き換えない"""
    for sname in wb.sheetnames:
        if _is_ai_post_sheet_name(sname):
            ws = wb[sname]
            if preserve_existing:
                has_any_cell = any(
                    c is not None and str(c).strip() != ""
                    for r in ws.iter_rows(max_row=25, max_col=6, values_only=True)
                    for c in (r or ())
                )
                if has_any_cell:
                    return ws, False
            _write_new_layout_ai_defaults(ws)
            style_ai_post_worksheet(ws)
            return ws, True

    ws = wb.create_sheet(title="AIポスト")
    _write_new_layout_ai_defaults(ws)
    style_ai_post_worksheet(ws)
    return ws, True


def read_ai_post_config_from_xlsx(filepath):
    """<アカウント名>.xlsx の『AIポスト』シートからAI設定・プロンプト項目・履歴ログを非破壊で読み取る"""
    default_sections = {k: d for k, _lbl, d, _desc in AI_PROMPT_SECTION_META}
    cfg = {
        "exists": False,
        "sheet_name": "AIポスト",
        "time_slot": "0:00-0:00",
        "weekdays": "毎日",
        "interval_str": "120〜360分",
        "min_interval_sec": 7200,
        "max_interval_sec": 21600,
        "status": "無効",
        "enabled": False,
        "memo": "",
        "engine": "duckai",
        "model_name": "",
        "fallback_candidates": "",
        "ai_window_sync": True,
        "ai_window_sync_raw": "1",
        "api_key_or_url": "",
        "topic": "",
        "prompt_sections": dict(default_sections),
        "prompt_blocks": [],
        "rows": [],
        "is_new_layout": True,
    }
    if not filepath or not os.path.exists(filepath):
        return cfg

    wb = None
    for attempt in range(3):
        try:
            with open(filepath, "rb") as f_in:
                import io
                content_bytes = f_in.read()
            wb = openpyxl.load_workbook(io.BytesIO(content_bytes), data_only=True)
            break
        except Exception:
            if attempt < 2:
                time.sleep(0.2)
            else:
                try:
                    wb = openpyxl.load_workbook(filepath, data_only=True)
                except Exception:
                    return cfg
    if wb is None:
        return cfg

    try:
        ws = None
        for sname in wb.sheetnames:
            if _is_ai_post_sheet_name(sname):
                ws = wb[sname]
                break
        if ws is None:
            return cfg

        parsed_cfg, sections, prompt_blocks, hist_rows, _tbl_hdr_idx, is_new = _extract_ai_config_from_ws_rows(ws)
        cfg.update(parsed_cfg)
        cfg["exists"] = True
        cfg["sheet_name"] = ws.title
        cfg["prompt_sections"] = sections
        cfg["prompt_blocks"] = prompt_blocks
        cfg["rows"] = hist_rows
        cfg["is_new_layout"] = is_new
        return cfg
    finally:
        try:
            wb.close()
        except Exception:
            pass


def save_ai_post_config_to_xlsx(filepath, account_id, ai_cfg, prompt_rows=None):
    """<アカウント名>.xlsx の『AIポスト』シートに保存（既存シートのカスタム項目名・説明・レイアウトは可能な限り保持）"""
    existing_hist = prompt_rows
    if existing_hist is None:
        existing_hist = read_ai_post_config_from_xlsx(filepath).get("rows") or []

    wb = ensure_account_workbook(filepath, account_id, preserve_existing=True)
    ws, created_ai = ensure_ai_post_sheet_in_wb(wb, preserve_existing=True)

    _, _, norm_iv = parse_interval_range(ai_cfg.get("interval_str", "120〜360分"))
    iv_val = norm_iv or str(ai_cfg.get("interval_str") or "120〜360分").strip()
    norm_cfg = dict(ai_cfg)
    norm_cfg["interval_str"] = iv_val
    norm_cfg["engine"] = _normalize_engine_list_str(ai_cfg.get("engine") or "duckai", default_fallback="duckai")

    sections = ai_cfg.get("prompt_sections")
    if not isinstance(sections, dict):
        sections = {}
        for idx_s, (s_key, _s_lbl, s_def, _desc) in enumerate(AI_PROMPT_SECTION_META):
            cur_v = ws.cell(row=AI_SECTION_START_ROW + idx_s, column=2).value
            sections[s_key] = s_def if cur_v is None else str(cur_v)

    if created_ai:
        _write_new_layout_ai_defaults(ws, cfg=norm_cfg, sections=sections, history_rows=existing_hist)
        style_ai_post_worksheet(ws)
    else:
        # 既存シートのカスタム構造・項目名を壊さず、該当セルのみ更新
        lbl_map = _ai_section_label_map()
        top_updated = {"enabled": False, "engine": False, "topic": False}
        for r_i in range(1, min(15, (ws.max_row or 15) + 1)):
            row_vals = [unicodedata.normalize("NFKC", str(ws.cell(row=r_i, column=c).value or "")).strip() for c in range(1, 10)]
            row_txt = " ".join(row_vals)
            if "プロンプト項目" in row_txt or "生成されたポスト" in row_txt:
                break
            if any(k in row_txt for k in ("実行時間", "時間帯", "有効", "状態")):
                for c_i, lbl in enumerate(row_vals, start=1):
                    if not lbl:
                        continue
                    if "実行時間" in lbl or "時間帯" in lbl:
                        ws.cell(row=r_i + 1, column=c_i, value=str(norm_cfg.get("time_slot") or "0:00-0:00").strip())
                    elif "曜日" in lbl:
                        ws.cell(row=r_i + 1, column=c_i, value=str(norm_cfg.get("weekdays") or "毎日").strip())
                    elif "間隔" in lbl:
                        ws.cell(row=r_i + 1, column=c_i, value=iv_val)
                    elif "有効" in lbl or "状態" in lbl:
                        ws.cell(row=r_i + 1, column=c_i, value=("有効" if norm_cfg.get("enabled") else "無効"))
                        top_updated["enabled"] = True
                    elif "メモ" in lbl or "備考" in lbl:
                        ws.cell(row=r_i + 1, column=c_i, value=str(norm_cfg.get("memo") or ""))
            elif any(k in row_txt for k in ("AIエンジン", "AIモデル")):
                for c_i, lbl in enumerate(row_vals, start=1):
                    if not lbl:
                        continue
                    if "エンジン" in lbl:
                        ws.cell(row=r_i + 1, column=c_i, value=norm_cfg["engine"])
                        top_updated["engine"] = True
                    elif "モデル" in lbl:
                        ws.cell(row=r_i + 1, column=c_i, value=str(norm_cfg.get("model_name") or "").strip())
                    elif "フォールバック" in lbl:
                        ws.cell(row=r_i + 1, column=c_i, value=str(norm_cfg.get("fallback_candidates") or "").strip())
                    elif "ウィンドウ" in lbl:
                        ws.cell(row=r_i + 1, column=c_i, value=("1" if norm_cfg.get("ai_window_sync", True) else "0"))
                    elif "API" in lbl.upper() or "URL" in lbl.upper() or "キー" in lbl:
                        ws.cell(row=r_i + 1, column=c_i, value=str(norm_cfg.get("api_key_or_url") or "").strip())
            elif ("コミュニティ" in row_vals[0] or "トピック" in row_vals[0]) and not any(ex in row_vals[0] for ex in ("案内", "ガイド")):
                ws.cell(row=r_i, column=2, value=str(norm_cfg.get("topic") or "").strip())
                top_updated["topic"] = True

        # プロンプト項目行の値セル(B列)のみ一致するキーで更新（ラベル・説明・カスタム行は保持）
        tbl_hdr_r = None
        for r_i in range(4, min(55, (ws.max_row or 50) + 1)):
            r_txt = " ".join(str(ws.cell(row=r_i, column=c).value or "") for c in range(1, 6))
            if "生成されたポスト" in r_txt or "AI指示プロンプト・テーマ" in r_txt:
                tbl_hdr_r = r_i
                break
        sec_end = (tbl_hdr_r - 1) if tbl_hdr_r else min(45, ws.max_row or 45)
        for r_i in range(4, sec_end + 1):
            c0 = str(ws.cell(row=r_i, column=1).value or "").strip()
            if not c0:
                continue
            if ("コミュニティ" in c0 or "トピック" in c0) and not any(ex in c0 for ex in ("案内", "ガイド")):
                ws.cell(row=r_i, column=2, value=str(norm_cfg.get("topic") or "").strip())
                continue
            sk = _lookup_ai_section_key(lbl_map, c0)
            if sk and sk in sections:
                ws.cell(row=r_i, column=2, value=sections[sk])

        if not top_updated["enabled"] or not top_updated["engine"]:
            _write_new_layout_ai_defaults(ws, cfg=norm_cfg, sections=sections, history_rows=existing_hist)
            style_ai_post_worksheet(ws)
        elif tbl_hdr_r and prompt_rows is not None:
            th = [str(ws.cell(row=tbl_hdr_r, column=c).value or "").strip() for c in range(1, max(ws.max_column or 5, 5) + 1)]
            col_id = next((i + 1 for i, h in enumerate(th) if h.upper() == "ID"), 1)
            col_gn = next((i + 1 for i, h in enumerate(th) if "生成された" in h), 2)
            col_eg = next((i + 1 for i, h in enumerate(th) if "使用AI" in h or "エンジン" in h), 3)
            col_st = next((i + 1 for i, h in enumerate(th) if "ステータス" in h or "状態" in h), 4)
            col_dt = next((i + 1 for i, h in enumerate(th) if "完了日時" in h or "エラー" in h), 5)
            for r_clr in range(tbl_hdr_r + 1, (ws.max_row or tbl_hdr_r) + 1):
                for c_clr in range(1, max(len(th), 5) + 1):
                    ws.cell(row=r_clr, column=c_clr, value=None)
            for idx_h, item in enumerate(existing_hist, start=1):
                r_dst = tbl_hdr_r + idx_h
                ws.cell(row=r_dst, column=col_id, value=item.get("id") or idx_h)
                ws.cell(row=r_dst, column=col_gn, value=str(item.get("generated_text") or item.get("prompt") or "").strip())
                ws.cell(row=r_dst, column=col_eg, value=str(item.get("engine_used") or "").strip())
                ws.cell(row=r_dst, column=col_st, value=str(item.get("status") or "指示待機").strip())
                meta_str = " / ".join(
                    x for x in [
                        str(item.get("posted_at") or "").strip(),
                        (f"トピック:{item['topic']}" if str(item.get("topic") or "").strip() else ""),
                        (f"削除:{item['delete_after']}" if str(item.get("delete_after") or "").strip() else ""),
                        str(item.get("error_msg") or "").strip(),
                    ] if x
                )
                ws.cell(row=r_dst, column=col_dt, value=meta_str)

    wb.save(filepath)
    wb.close()
    return True


def record_ai_post_result_in_xlsx(filepath, row_idx=None, prompt_text="", topic="", delete_after="", generated_text="", engine_used="", status="投稿完了", finish_time=None, error_msg="", theme_note=""):
    """『AIポスト』シートにAI生成＆投稿実績を安全に記録する（既存の設定・プロンプト項目・レイアウトは書き換えない）"""
    if not filepath or not os.path.exists(filepath):
        return None
    try:
        wb = openpyxl.load_workbook(filepath)
        ws, _ = ensure_ai_post_sheet_in_wb(wb, preserve_existing=True)
        hdr_r = None
        for r_chk in range(4, min(60, (ws.max_row or 50) + 1)):
            r_s = " ".join(str(ws.cell(row=r_chk, column=c).value or "") for c in range(1, max(ws.max_column or 5, 9) + 1))
            if "生成されたポスト" in r_s or "AI指示プロンプト・テーマ" in r_s:
                hdr_r = r_chk
                break
        if hdr_r is None:
            hdr_r = AI_HISTORY_HEADER_ROW
            for idx_h, h_txt in enumerate(AI_HISTORY_HEADERS, start=1):
                ws.cell(row=hdr_r, column=idx_h, value=h_txt)

        th = [str(ws.cell(row=hdr_r, column=c).value or "").strip() for c in range(1, max(ws.max_column or 5, 5) + 1)]
        col_id = next((i + 1 for i, h in enumerate(th) if h.upper() == "ID"), 1)
        col_pr = next((i + 1 for i, h in enumerate(th) if "プロンプト" in h or "指示" in h), None)
        col_tp = next((i + 1 for i, h in enumerate(th) if "トピック" in h), None)
        col_dl = next((i + 1 for i, h in enumerate(th) if "削除時間" in h), None)
        col_gn = next((i + 1 for i, h in enumerate(th) if "生成された" in h), 2)
        col_eg = next((i + 1 for i, h in enumerate(th) if "使用AI" in h or "エンジン" in h), 3)
        col_st = next((i + 1 for i, h in enumerate(th) if "ステータス" in h or "状態" in h), 4)
        col_dt = next((i + 1 for i, h in enumerate(th) if "完了日時" in h), 5)
        col_er = next((i + 1 for i, h in enumerate(th) if "エラー" in h), col_dt)

        hist_start = hdr_r + 1
        last_used = hdr_r
        max_id = 0
        for r in range(hist_start, (ws.max_row or hdr_r) + 1):
            g_v = str(ws.cell(row=r, column=col_gn).value or "").strip()
            s_v = str(ws.cell(row=r, column=col_st).value or "").strip()
            p_v = str(ws.cell(row=r, column=col_pr).value or "").strip() if col_pr else ""
            id_v = ws.cell(row=r, column=col_id).value
            if g_v or s_v or p_v:
                last_used = r
                try:
                    max_id = max(max_id, int(str(id_v).strip()))
                except Exception:
                    pass

        target_row = row_idx if (row_idx and row_idx >= hist_start) else (last_used + 1)
        if not row_idx or row_idx < hist_start:
            ws.cell(row=target_row, column=col_id, value=max_id + 1)
            if col_pr and col_pr != col_gn:
                ws.cell(row=target_row, column=col_pr, value=prompt_text)
            if col_tp:
                ws.cell(row=target_row, column=col_tp, value=topic)
            if col_dl:
                ws.cell(row=target_row, column=col_dl, value=delete_after)
        ws.cell(row=target_row, column=col_gn, value=generated_text or prompt_text)
        ws.cell(row=target_row, column=col_eg, value=engine_used)
        st_cell = ws.cell(row=target_row, column=col_st, value=status)
        if col_dt == col_er:
            meta_parts = [
                x for x in [
                    finish_time or "",
                    (f"テーマ:{theme_note}" if theme_note else ""),
                    (f"トピック:{topic}" if topic else ""),
                    (f"削除:{delete_after}" if delete_after else ""),
                    (error_msg or ""),
                ] if x
            ]
            ws.cell(row=target_row, column=col_dt, value=" / ".join(meta_parts))
        else:
            if finish_time:
                ws.cell(row=target_row, column=col_dt, value=finish_time)
            ws.cell(row=target_row, column=col_er, value=error_msg or "")

        try:
            from openpyxl.styles import PatternFill, Font
            if "完了" in str(status) or "削除" in str(status):
                st_cell.fill = PatternFill("solid", start_color="DCFCE7", end_color="DCFCE7")
                st_cell.font = Font(name="Meiryo UI", size=10, bold=True, color="166534")
            elif "エラー" in str(status):
                st_cell.fill = PatternFill("solid", start_color="FEE2E2", end_color="FEE2E2")
                st_cell.font = Font(name="Meiryo UI", size=10, bold=True, color="991B1B")
        except Exception:
            pass

        wb.save(filepath)
        wb.close()
        return target_row
    except Exception:
        return None


def reset_ai_post_rows_silent(filepath):
    """『AIポスト』シート内の個別指示待機行（履歴データ行）のみ必要時にリセット"""
    if not filepath or not os.path.exists(filepath):
        return 0
    cnt = 0
    try:
        wb = openpyxl.load_workbook(filepath)
        for sname in wb.sheetnames:
            if _is_ai_post_sheet_name(sname):
                ws = wb[sname]
                hdr_r = None
                for r_chk in range(4, min(55, (ws.max_row or 30) + 1)):
                    r_s = " ".join(str(ws.cell(row=r_chk, column=c).value or "") for c in range(1, max(ws.max_column or 5, 9) + 1))
                    if "生成されたポスト" in r_s or "AI指示プロンプト・テーマ" in r_s:
                        hdr_r = r_chk
                        break
                start_r = (hdr_r + 1) if hdr_r else (AI_HISTORY_START_ROW if _is_new_layout_ai_sheet(ws) else 5)
                th = [str(ws.cell(row=hdr_r, column=c).value or "").strip() for c in range(1, max(ws.max_column or 5, 9) + 1)] if hdr_r else []
                st_col = next((i + 1 for i, h in enumerate(th) if "ステータス" in h or "状態" in h), 4 if start_r >= 18 else 7)
                gn_col = next((i + 1 for i, h in enumerate(th) if "生成された" in h), 2)
                for r in range(start_r, ws.max_row + 1):
                    p_v = str(ws.cell(row=r, column=gn_col).value or "").strip()
                    st_v = str(ws.cell(row=r, column=st_col).value or "").strip()
                    if p_v and st_v == "エラー":
                        ws.cell(row=r, column=st_col, value="指示待機")
                        cnt += 1
                break
        if cnt:
            wb.save(filepath)
        wb.close()
    except Exception:
        pass
    return cnt


def _workbook_needs_missing_sheets(xlsx_path):
    """既存ブックに必須シートが完全に欠けている場合のみTrue（存在チェックはバイナリ共有読込で非破壊）"""
    if not xlsx_path or not os.path.exists(xlsx_path):
        return True
    wb = None
    try:
        with open(xlsx_path, "rb") as f_in:
            import io
            content_bytes = f_in.read()
        wb = openpyxl.load_workbook(io.BytesIO(content_bytes), read_only=True, data_only=True)
        has_theme = any(not _is_system_sheet_name(s, wb[s]) for s in wb.sheetnames)
        has_ai = any(_is_ai_post_sheet_name(s) for s in wb.sheetnames)
        has_del = any(_is_auto_delete_sheet_name(s) for s in wb.sheetnames)
        if not has_del:
            for sname in wb.sheetnames:
                ws_c = wb[sname]
                for r in ws_c.iter_rows(max_row=15, values_only=True):
                    if r and any("自動削除アクション" in str(c or "") for c in r):
                        has_del = True
                        break
                if has_del:
                    break
        return not (has_theme and has_ai and has_del)
    except Exception:
        return False
    finally:
        try:
            if wb is not None:
                wb.close()
        except Exception:
            pass


def ensure_account_workbook(xlsx_path, account_id, preserve_existing=True):
    """<account_id>.xlsx が存在しない場合に新規作成。既存ファイルは保存内容を書き換えず、完全に欠けているシートのみ追加する"""
    if os.path.exists(xlsx_path):
        wb = openpyxl.load_workbook(xlsx_path)
        changed = False
        if preserve_existing:
            theme_sheets = [wb[s] for s in wb.sheetnames if not _is_system_sheet_name(s, wb[s])]
            if not theme_sheets:
                _find_theme_sheet_in_wb(wb, theme_name="基本", create_if_missing=True)
                changed = True
            _, created_ai = ensure_ai_post_sheet_in_wb(wb, preserve_existing=True)
            if created_ai:
                changed = True
            _, created_del = ensure_auto_delete_sheet_in_wb(wb, preserve_existing=True)
            if created_del:
                changed = True
            if changed:
                try:
                    wb.save(xlsx_path)
                except Exception:
                    pass
            return wb

        design_sheets = [s for s in wb.sheetnames if "設計" in s]
        if design_sheets and len(wb.sheetnames) > 1:
            clean_id = sanitize_account_folder_name(account_id or os.path.splitext(os.path.basename(xlsx_path))[0])
            migrated = _extract_design_from_legacy_sheet(wb[design_sheets[0]])
            if migrated and clean_id:
                try:
                    jpath = _account_designs_json_path()
                    store = {}
                    if os.path.exists(jpath):
                        with open(jpath, "r", encoding="utf-8") as fj:
                            store = json.load(fj) or {}
                    if clean_id not in store:
                        store[clean_id] = migrated
                        with open(jpath, "w", encoding="utf-8") as fj:
                            json.dump(store, fj, ensure_ascii=False, indent=2)
                except Exception:
                    pass
            for ds in design_sheets:
                if len(wb.sheetnames) > 1 and ds in wb.sheetnames:
                    del wb[ds]
                    changed = True

        # 旧「設定」シートがある場合：設定値(モード・間隔)を各テーマシートに引き継いだうえで「設定」シートを削除
        setting_sheets = [
            s for s in wb.sheetnames
            if any(k in s.lower() for k in ["設定", "config", "setting", "基本設定"])
            and not any(ex in s for ex in ["テーマ", "日常", "投稿", "post", "Post", "リスト", "AI", "ai"])
        ]
        legacy_set = {}
        if setting_sheets:
            try:
                legacy_set = read_account_settings_from_post_file(xlsx_path)
            except Exception:
                legacy_set = {}

        theme_sheets = [wb[s] for s in wb.sheetnames if not _is_system_sheet_name(s, wb[s])]
        if not theme_sheets and setting_sheets:
            ws_b = _find_theme_sheet_in_wb(wb, theme_name="基本", create_if_missing=True, default_meta={
                "interval": legacy_set.get("interval_str", "120〜360分"),
                "post_mode": legacy_set.get("post_mode", 1),
            })
            theme_sheets = [ws_b]
            changed = True

        for ws_t in theme_sheets:
            rows_t = list(ws_t.iter_rows(values_only=True))
            hdr_t = _find_post_header_row_in_sheet(rows_t)
            if _ensure_post_time_column_next_to_text(ws_t):
                changed = True

            if hdr_t and hdr_t >= 4 and rows_t:
                for c_hdr_m in range(1, max(ws_t.max_column, 6) + 1):
                    c_hdr_val = str(ws_t.cell(row=1, column=c_hdr_m).value or "").strip()
                    if c_hdr_val == "ツイート間隔":
                        ws_t.cell(row=1, column=c_hdr_m).value = "ポスト間隔"
                        changed = True
                row1_txt = " ".join(str(c or "") for c in (rows_t[0] or []))
                if ("投稿モード" not in row1_txt and "モード" not in row1_txt) or ("間隔" not in row1_txt):
                    cur_m = read_sheet_theme_meta(rows_t, hdr_t, ws_t.title)
                    iv_mig = cur_m["interval_str"]
                    if "間隔" not in row1_txt and legacy_set.get("interval_str"):
                        iv_mig = legacy_set["interval_str"]
                    pm_mig = cur_m["post_mode"]
                    if ("モード" not in row1_txt) and ("post_mode" in legacy_set):
                        pm_mig = legacy_set["post_mode"]
                    _write_sheet_theme_meta(
                        ws_t,
                        time_slot=cur_m.get("time_slot", "0:00-0:00"),
                        weekdays=cur_m.get("weekdays", "毎日"),
                        interval=iv_mig,
                        post_mode=pm_mig,
                        status=cur_m.get("status", "有効"),
                        memo=cur_m.get("memo", ""),
                    )
                    changed = True
                elif ws_t.freeze_panes != f"A{hdr_t + 1}" or _is_standard_or_empty_fill(ws_t.cell(row=1, column=1)):
                    style_theme_worksheet(ws_t)
                    changed = True
            else:
                style_theme_worksheet(ws_t)

        for ss in setting_sheets:
            if len(wb.sheetnames) > 1 and ss in wb.sheetnames:
                del wb[ss]
                changed = True

        daily_sheets = [s for s in wb.sheetnames if _is_daily_greeting_sheet(s, wb[s])]
        if daily_sheets:
            remaining_non_daily = [s for s in wb.sheetnames if s not in daily_sheets]
            if not remaining_non_daily:
                _find_theme_sheet_in_wb(wb, theme_name="基本", create_if_missing=True)
            for ds_name in daily_sheets:
                if len(wb.sheetnames) > 1 and ds_name in wb.sheetnames:
                    del wb[ds_name]
                    changed = True

        _, created_ai = ensure_ai_post_sheet_in_wb(wb, preserve_existing=False)
        if created_ai:
            changed = True

        _, created_del = ensure_auto_delete_sheet_in_wb(wb, preserve_existing=False)
        if created_del:
            changed = True

        if changed:
            try:
                wb.save(xlsx_path)
            except Exception:
                pass
        return wb

    wb = openpyxl.Workbook()
    ws_theme = wb.active
    ws_theme.title = "基本"
    _init_theme_sheet_rows(
        ws_theme,
        time_slot="0:00-0:00",
        weekdays="毎日",
        interval="120〜360分",
        post_mode=1,
        status="有効",
        memo="投稿モード: 0=上から順 / 1=ランダム (数字だけでもOK) ｜ 下のシートを追加・複製するとテーマ別に管理できます",
    )
    ensure_ai_post_sheet_in_wb(wb, preserve_existing=False)
    ensure_auto_delete_sheet_in_wb(wb, preserve_existing=False)

    wb.save(xlsx_path)
    return wb


def load_account_design_from_xlsx(xlsx_path, fallback_topic="", account_id=""):
    """アカウント設計プリセットを account_designs.json（互換のため旧シートも参照）から読み込む"""
    default_d = dict(_DESIGN_PRESETS_PY["飛田新地・風景×求人案内"])
    if fallback_topic:
        default_d["topic"] = fallback_topic

    clean_id = sanitize_account_folder_name(account_id or (os.path.splitext(os.path.basename(xlsx_path))[0] if xlsx_path else ""))
    jpath = _account_designs_json_path()
    if clean_id and os.path.exists(jpath):
        try:
            with open(jpath, "r", encoding="utf-8") as fj:
                store = json.load(fj) or {}
            saved = store.get(clean_id)
            if isinstance(saved, dict) and saved:
                default_d.update({k: v for k, v in saved.items() if v is not None})
                return default_d
        except Exception:
            pass

    if xlsx_path and os.path.exists(xlsx_path):
        try:
            wb = openpyxl.load_workbook(xlsx_path, data_only=True)
            for sname in wb.sheetnames:
                if "設計" in sname:
                    extracted = _extract_design_from_legacy_sheet(wb[sname])
                    if extracted:
                        default_d.update(extracted)
                    break
            wb.close()
        except Exception:
            pass
    return default_d


def save_account_design_to_xlsx(xlsx_path, account_id, design_dict):
    """アカウント設計プリセットを account_designs.json に保存（Excelに『アカウント設計』シートは作成しない）"""
    clean_id = sanitize_account_folder_name(account_id or (os.path.splitext(os.path.basename(xlsx_path))[0] if xlsx_path else ""))
    jpath = _account_designs_json_path()
    store = {}
    if os.path.exists(jpath):
        try:
            with open(jpath, "r", encoding="utf-8") as fj:
                store = json.load(fj) or {}
        except Exception:
            store = {}
    if clean_id:
        store[clean_id] = {
            "genre": design_dict.get("genre", ""),
            "target": design_dict.get("target", ""),
            "tone": design_dict.get("tone", "丁寧・誠実"),
            "pain": design_dict.get("pain", ""),
            "benefits": design_dict.get("benefits", ""),
            "cta": design_dict.get("cta", ""),
            "url": design_dict.get("url", ""),
            "topic": design_dict.get("topic", ""),
            "image_style": design_dict.get("image_style", "自動おまかせ（設計に合わせて最適化）"),
            "palette": design_dict.get("palette", "提灯アンバー×黒"),
        }
        with open(jpath, "w", encoding="utf-8") as fj:
            json.dump(store, fj, ensure_ascii=False, indent=2)

    if xlsx_path:
        wb = ensure_account_workbook(xlsx_path, account_id)
        wb.close()


def _normalize_image_style_label_py(raw_style):
    s = (raw_style or "").strip()
    if not s:
        return "自動おまかせ（設計に合わせて最適化）"
    alias = {
        "背景写真＋文字入れ": "背景写真＋自動文字入れ",
        "photo_overlay": "背景写真＋自動文字入れ",
        "magazine_clean": "雑誌エディトリアル風",
        "chat_bubble": "吹き出し会話SNS風",
        "neon_night": "ネオン夜風",
        "step_roadmap": "ステップ図解",
        "qa_card": "Q&A神回答カード",
        "diagram_card": "SNS図解カード",
        "チェックリスト": "保存用チェックリスト",
        "checklist": "保存用チェックリスト",
        "ミックス": "全テンプレートミックス",
        "mix": "全テンプレートミックス",
        "all_mix": "全テンプレートミックス",
        "auto": "自動おまかせ（設計に合わせて最適化）",
    }
    if s in alias:
        return alias[s]
    return s


def resolve_design_image_templates(design_dict, has_photos=False):
    """アカウント設計（ジャンル・ターゲット・口調・写真有無）に応じて最適な画像テンプレート順を自動選定"""
    style_pref = _normalize_image_style_label_py(design_dict.get("image_style"))
    style_map = {
        "背景写真＋自動文字入れ": "photo_overlay",
        "雑誌エディトリアル風": "magazine_clean",
        "吹き出し会話SNS風": "chat_bubble",
        "ネオン夜風": "neon_night",
        "ステップ図解": "step_roadmap",
        "Q&A神回答カード": "qa_card",
        "SNS図解カード": "diagram_card",
        "保存用チェックリスト": "checklist",
    }
    if style_pref in style_map:
        return [style_map[style_pref]]

    all_styles = ["magazine_clean", "chat_bubble", "neon_night", "step_roadmap", "qa_card", "diagram_card", "checklist"]
    if has_photos:
        all_styles.insert(0, "photo_overlay")
    if "全テンプレート" in style_pref:
        return all_styles
    if "3パターン" in style_pref or "ミックス" in style_pref:
        return ["photo_overlay", "diagram_card", "checklist"] if has_photos else ["magazine_clean", "diagram_card", "checklist"]

    # 自動おまかせ：ジャンル・トピック・口調を解析
    joined = " ".join([
        str(design_dict.get("genre") or ""),
        str(design_dict.get("topic") or ""),
        str(design_dict.get("target") or ""),
        str(design_dict.get("pain") or ""),
    ]).lower()
    tone = (design_dict.get("tone") or "丁寧・誠実").strip()

    if any(k in joined for k in ["新地", "ナイト", "高収入", "キャバ", "夜職", "ガールズ", "ラウンジ", "体験入店", "短期集中"]):
        if tone == "フレンドリー":
            seq = ["chat_bubble", "neon_night", "qa_card", "magazine_clean"]
        elif tone == "共感スタイル":
            seq = ["chat_bubble", "qa_card", "magazine_clean", "neon_night"]
        else:
            seq = ["neon_night", "magazine_clean", "qa_card", "chat_bubble"]
    elif any(k in joined for k in ["副業", "キャリア", "転職", "sns", "threads", "ai", "ビジネス", "稼", "運用", "ノウハウ", "投資"]):
        if tone == "プロ解説":
            seq = ["step_roadmap", "diagram_card", "qa_card", "checklist"]
        else:
            seq = ["step_roadmap", "magazine_clean", "chat_bubble", "checklist"]
    elif any(k in joined for k in ["美容", "カフェ", "暮", "ダイエット", "コスメ", "女性", "育児", "習慣"]):
        seq = ["magazine_clean", "checklist", "chat_bubble", "qa_card"]
    else:
        tone_defaults = {
            "プロ解説": ["step_roadmap", "diagram_card", "qa_card", "checklist"],
            "フレンドリー": ["chat_bubble", "magazine_clean", "qa_card", "checklist"],
            "共感スタイル": ["chat_bubble", "qa_card", "magazine_clean", "checklist"],
            "丁寧・誠実": ["magazine_clean", "qa_card", "step_roadmap", "checklist"],
        }
        seq = list(tone_defaults.get(tone, ["magazine_clean", "qa_card", "step_roadmap", "checklist"]))

    if has_photos and "photo_overlay" not in seq:
        seq = ["photo_overlay", seq[0], seq[1], "photo_overlay"] + seq[2:]
    return seq


def generate_posts_from_design(design_dict, count=10, enable_spintax=True, has_photos=False):
    """フック(1行目)×本文×CTA(結び)＋スピンタックスで投稿セットを自動生成"""
    hooks_map = {
        "丁寧・誠実": [
            "【保存版】{topic}で失敗しないために最初に知っておくべきこと",
            "「{pain}」と迷われている方へ、現場のリアルをお伝えします。",
            "{target}から特にご相談が多い疑問を分かりやすく整理しました。",
            "実はあまり知られていませんが、{genre}には安心できる共通点があります。",
            "初めての方ほど大切にしてほしい、{topic}の3つのチェック基準。",
            "雰囲気を見てから決めたい方へ。事前相談でよく聞かれるポイントまとめ。",
            "無駄な不安を減らして納得して選ぶための{genre}ガイド。",
            "短時間で効率よく結果を出したい方が、最初に見直すべきポイント。",
        ],
        "フレンドリー": [
            "ぶっちゃけ「{pain}」って思ってる人、かなり多いですよね…！",
            "{target}にこそ知ってほしい、{topic}のリアルな話✨",
            "これ知らないまま動くのはもったいない！{genre}のポイントまとめ🙌",
            "よく質問をもらう「実際どうなの？」に正直にお答えします💬",
            "最初の一歩がいちばん緊張するけど、実はこんな雰囲気なんです🌿",
            "気になるけど聞きづらいこと、ここでまとめてスッキリ解決しましょう☕️",
            "自分のペースを大事にしたい人ほど、この選び方がしっくりきます✨",
            "保存してあとで見返せるように、大事なポイントだけギュッとまとめました📌",
        ],
        "プロ解説": [
            "【結論】{topic}で後悔しない人は、必ず「この基準」を先に確認しています。",
            "「{pain}」を放置したまま選ぶと、時間と労力をロスする理由。",
            "{target}向けの{genre}：成果と安心感を両立する設計ルール。",
            "曖昧な情報に振り回されないための、チェック項目リスト公開。",
            "効率よく条件を整える人が実践している3ステップ手順。",
            "ミスマッチを防ぐために、事前に必ず確認すべきポイント一覧。",
            "再現性高く進めるための、{topic}・実践テンプレート整理。",
            "迷う時間をゼロにする、シンプルな判断軸をまとめました。",
        ],
        "共感スタイル": [
            "「{pain}」…その気持ち、すごくよく分かります。",
            "無理をしてまで頑張らなくて大丈夫。{target}に合った選び方があります。",
            "不安があるまま動かなくてOK。まずは雰囲気を知るところから始めてみませんか？",
            "誰にも相談できずに一人で悩んでいた方に、そっと届けたいお話。",
            "{genre}は「知ってから決める」だけで、気持ちの負担がぐっと軽くなります。",
            "大切なのは、あなた自身の安心とペースを守れる環境かどうか。",
            "「思っていたより落ち着いた雰囲気だった」という声が多い理由とは。",
            "焦らず自分のタイミングで納得できるよう、ポイントをまとめました。",
        ],
    }

    connectors_spintax = [
        "{まずは雰囲気を知るだけでもOKです|最初の一歩は情報収集からで十分です|事前確認だけで不安の大半は解消できます}。",
        "{条件やペースを重視したい方ほど|無理なく続けたい方ほど|初めて検討される方ほど}、事前のすり合わせが鍵になります。",
        "{見学や質問だけでも歓迎される環境|プライバシー配慮が整っている環境|サポート体制が明確な環境}を選ぶのがおすすめです。",
        "{1人で抱え込まずに|焦って決めずに|比較しながら}、自分に合う選択肢を確かめてみてください。",
    ]
    connectors_plain = [
        "まずは雰囲気を知るだけでも十分な前進になります。",
        "条件やペースを重視したい方ほど、事前のすり合わせが大切です。",
        "サポート体制やプライバシー配慮が明確な環境を選ぶと安心です。",
        "焦って決めずに、自分に合う選択肢を一つずつ確かめてみてください。",
    ]
    closers_spintax = [
        "{気になる点があればいつでも参考にしてみてください|まずはブックマークして見返してみてください|一歩目の判断材料になれば嬉しいです}",
        "{無理のないペースで進めていきましょう|自分に合った環境選びを応援しています|納得できる選択ができるよう願っています}",
    ]

    topic = (design_dict.get("topic") or "おすすめ").strip()
    genre = (design_dict.get("genre") or topic).strip()
    target = (design_dict.get("target") or "これから始める方").strip()
    pain = (design_dict.get("pain") or "何から確認すればいいか分からない").strip()
    cta = (design_dict.get("cta") or "詳細はプロフィールの案内をご覧ください。").strip()
    url = (design_dict.get("url") or "").strip()

    raw_bullets = [s.strip() for s in str(design_dict.get("benefits") or "").splitlines() if s.strip()]
    bullets = raw_bullets[:4] if raw_bullets else [
        "事前の条件・システム確認で安心",
        "自分のペースに合わせた柔軟な選択",
        "プライバシーとサポート体制を重視",
        "まずは見学・相談からスタート可能",
    ]

    tone = design_dict.get("tone") or "丁寧・誠実"
    hooks = hooks_map.get(tone, hooks_map["丁寧・誠実"])
    template_seq = resolve_design_image_templates(design_dict, has_photos=has_photos)

    custom_headlines = [
        f"{topic}・失敗しない選び方",
        f"知らないと損する{topic}の基本",
        f"初めてでも安心の{topic}ガイド",
        f"{topic}のリアルな雰囲気とは",
        "後悔しないための3つの基準",
        "無理なく続くワークスタイル",
        "保存版・事前チェック項目",
        "短時間×安心環境のポイント",
    ]

    results = []
    for i in range(max(1, min(200, int(count)))):
        h_tpl = hooks[i % len(hooks)]
        hook = h_tpl.replace("{topic}", topic).replace("{genre}", genre).replace("{target}", target).replace("{pain}", pain)
        b1 = bullets[i % len(bullets)]
        b2 = bullets[(i + 1) % len(bullets)]
        conn = connectors_spintax[i % len(connectors_spintax)] if enable_spintax else connectors_plain[i % len(connectors_plain)]
        closer = closers_spintax[i % len(closers_spintax)] if enable_spintax else "ぜひ参考にしてみてください。"
        bullet_block = f"① {b1}\n② {b2}" if tone == "プロ解説" else f"・{b1}\n・{b2}"
        cta_line = f"{{{cta}|{closer}。{cta}}}" if enable_spintax else cta
        parts = [hook, "", bullet_block, conn, "", cta_line]
        if url:
            parts.append(url)
        full_text = "\n".join(parts).strip()

        if i % 2 == 0:
            headline = custom_headlines[(i // 2) % len(custom_headlines)]
        else:
            stripped = re.sub(r"【[^】]+】", "", hook).replace("「", "").replace("」", "").strip()
            headline = stripped[:25] + ("…" if len(stripped) > 25 else "")

        sub_raw = f"{target}向け · {b1}"
        subhead = sub_raw[:33] + ("…" if len(sub_raw) > 33 else "")
        resolved_style = template_seq[i % len(template_seq)]

        results.append({
            "index": i + 1,
            "text": full_text,
            "topic": topic,
            "headline": headline,
            "subhead": subhead,
            "bullets": bullets,
            "pain": pain,
            "cta": cta,
            "style": resolved_style,
            "filename": f"gen_{i + 1:03d}.png",
        })
    return results


def render_post_image_pil(
    Image, ImageDraw, ImageFont,
    style="photo_overlay",
    aspect_ratio="1:1",
    palette_name="提灯アンバー×黒",
    scrim_opacity=0.48,
    topic="",
    headline="",
    subhead="",
    bullets=None,
    account_id="",
    post_index=1,
    bg_image_path=None,
    show_watermark=True,
    output_path=None,
    pain="",
):
    """アカウント設計に合わせて多彩なデザインテンプレート（写真文字入れ/雑誌風/吹き出し/ネオン夜風/ステップ図解/Q&A/図解/チェックリスト）を描画"""
    width = 1080
    height = 1350 if aspect_ratio == "4:5" else 1080
    theme = _PIL_PALETTES.get(palette_name, _PIL_PALETTES["提灯アンバー×黒"])
    pad = 76
    bullets = bullets or ["事前の条件確認で安心", "自分のペースで続けやすい", "プライバシー重視の環境"]
    pain_text = (pain or "何から確認すればいいか分からず不安…").strip()

    def _fit_cover(bg_path):
        bg = Image.open(bg_path).convert("RGB")
        iw, ih = bg.size
        if iw <= 0 or ih <= 0:
            return None
        ir = iw / ih
        cr = width / height
        if ir > cr:
            nh = height
            nw = int(height * ir)
            bg = bg.resize((nw, nh), Image.LANCZOS)
            left = (nw - width) // 2
            bg = bg.crop((left, 0, left + width, height))
        else:
            nw = width
            nh = int(width / ir)
            bg = bg.resize((nw, nh), Image.LANCZOS)
            top = (nh - height) // 2
            bg = bg.crop((0, top, width, top + height))
        return bg

    def _smooth_ambient_bg(c1, c2, ac, tint_strength=0.30):
        from PIL import ImageFilter
        sw, sh = 240, max(240, int(240 * height / width))
        mesh = Image.new("RGB", (sw, sh), c1)
        md = ImageDraw.Draw(mesh)
        for gy in range(sh):
            t = gy / max(1, sh - 1)
            md.line([(0, gy), (sw, gy)], fill=(
                int(c2[0] * (1 - t) + c1[0] * t),
                int(c2[1] * (1 - t) + c1[1] * t),
                int(c2[2] * (1 - t) + c1[2] * t),
            ))
        w1 = (
            int(c2[0] * (1 - tint_strength) + ac[0] * tint_strength),
            int(c2[1] * (1 - tint_strength) + ac[1] * tint_strength),
            int(c2[2] * (1 - tint_strength) + ac[2] * tint_strength),
        )
        md.ellipse([int(sw * 0.38), -int(sh * 0.12), int(sw * 1.12), int(sh * 0.62)], fill=w1)
        mesh = mesh.filter(ImageFilter.GaussianBlur(radius=48))
        return mesh.resize((width, height), Image.BICUBIC)

    def _rrect(draw_obj, box, radius=18, fill=None, outline=None, width_px=2):
        try:
            draw_obj.rounded_rectangle(box, radius=radius, fill=fill, outline=outline, width=width_px)
        except Exception:
            draw_obj.rectangle(box, fill=fill, outline=outline, width=width_px)

    if style == "photo_overlay":
        base = None
        has_real_photo = False
        if bg_image_path and os.path.exists(bg_image_path):
            try:
                base = _fit_cover(bg_image_path)
                if base is not None:
                    has_real_photo = True
            except Exception:
                base = None

        if has_real_photo and base is not None:
            base_rgba = base.convert("RGBA")
            alpha_val = max(0.15, min(0.85, float(scrim_opacity)))
            scrim = Image.new("RGBA", (width, height), (0, 0, 0, 0))
            s_draw = ImageDraw.Draw(scrim)
            for gy in range(height):
                t = gy / max(1, height)
                if t < 0.42:
                    a = alpha_val * (0.18 + 0.25 * (t / 0.42))
                else:
                    bottom_target = min(0.88, alpha_val + 0.34)
                    start_a = alpha_val * 0.43
                    a = start_a + (bottom_target - start_a) * (((t - 0.42) / 0.58) ** 1.15)
                s_draw.line([(0, gy), (width, gy)], fill=(8, 10, 14, int(max(0, min(230, a * 255)))))
            img = Image.alpha_composite(base_rgba, scrim)
        else:
            img = _smooth_ambient_bg(theme["bg1"], theme["bg2"], theme["accent"], tint_strength=0.35).convert("RGBA")

        draw = ImageDraw.Draw(img)
        frame_col = (255, 255, 255, 48) if not theme["light"] else theme["border"] + (200,)
        txt_main_col = (255, 255, 255, 255) if (has_real_photo or not theme["light"]) else theme["text"] + (255,)
        txt_sub_col = (241, 245, 249, 232) if (has_real_photo or not theme["light"]) else theme["muted"] + (255,)
        txt_topic_col = (248, 250, 252, 255) if (has_real_photo or not theme["light"]) else theme["text"] + (255,)

        draw.rectangle([38, 38, width - 38, height - 38], outline=frame_col, width=2)
        draw.rectangle([pad, pad + 6, pad + 42, pad + 12], fill=theme["accent"] + (255,))
        f_topic = _load_jp_font(ImageFont, 28, bold=True)
        draw.text((pad + 58, pad - 6), topic or "GUIDE", font=f_topic, fill=txt_topic_col)

        f_head = _load_jp_font(ImageFont, 66, bold=True)
        f_sub = _load_jp_font(ImageFont, 32, bold=False)
        f_foot = _load_jp_font(ImageFont, 26, bold=True)

        max_w = width - pad * 2
        h_lines = _wrap_jp_text_pil(draw, headline, f_head, max_w, max_lines=3)
        s_lines = _wrap_jp_text_pil(draw, subhead, f_sub, max_w, max_lines=2) if subhead else []

        line_h = 88
        sub_line_h = 44
        sub_block_h = (14 + len(s_lines) * sub_line_h + 18) if s_lines else 0
        foot_h = 66 if show_watermark else 16
        total_h = 40 + len(h_lines) * line_h + sub_block_h + foot_h
        cy = height - pad - total_h

        draw.rectangle([pad, cy, pad + 72, cy + 8], fill=theme["accent"] + (255,))
        cy += 40

        for line in h_lines:
            if has_real_photo or not theme["light"]:
                draw.text((pad + 2, cy + 4), line, font=f_head, fill=(0, 0, 0, 190))
            draw.text((pad, cy), line, font=f_head, fill=txt_main_col)
            cy += line_h

        if s_lines:
            cy += 14
            for sl in s_lines:
                draw.text((pad, cy), sl, font=f_sub, fill=txt_sub_col)
                cy += sub_line_h

        if show_watermark:
            div_y = height - pad - 44
            div_col = (255, 255, 255, 64) if (has_real_photo or not theme["light"]) else theme["border"] + (220,)
            wm_col = (226, 232, 240, 225) if (has_real_photo or not theme["light"]) else theme["muted"] + (255,)
            draw.line([(pad, div_y), (width - pad, div_y)], fill=div_col, width=2)
            draw.text((pad, height - pad - 28), f"@{account_id or 'threads'}", font=f_foot, fill=wm_col)
            no_txt = f"NO.{post_index:02d}"
            try:
                nw = draw.textlength(no_txt, font=f_foot)
            except Exception:
                nw = 90
            draw.text((width - pad - nw, height - pad - 28), no_txt, font=f_foot, fill=theme["accent"] + (255,))
        out_img = img.convert("RGB")

    elif style == "magazine_clean":
        # 雑誌・エディトリアル風：明朝体見出し＋余白＋洗練インデックス
        paper_bg = (250, 247, 242) if theme["light"] else (18, 19, 24)
        card_bg = (255, 255, 255) if theme["light"] else (26, 28, 36)
        ink_col = (24, 24, 27) if theme["light"] else (248, 250, 252)
        sub_col = (82, 82, 91) if theme["light"] else (180, 188, 200)
        line_col = (220, 214, 204) if theme["light"] else (48, 52, 64)
        ac = theme["accent"]

        out_img = Image.new("RGB", (width, height), paper_bg)
        if bg_image_path and os.path.exists(bg_image_path):
            try:
                bg_cov = _fit_cover(bg_image_path)
                if bg_cov:
                    out_img = Image.blend(out_img, bg_cov, 0.08 if theme["light"] else 0.14)
            except Exception:
                pass
        draw = ImageDraw.Draw(out_img)
        draw.rectangle([42, 42, width - 42, height - 42], outline=line_col, width=2)

        f_vol = _load_jp_font(ImageFont, 24, bold=True)
        f_head = _load_jp_font(ImageFont, 58, bold=True, family="mincho")
        f_sub = _load_jp_font(ImageFont, 28, bold=False)
        f_idx = _load_jp_font(ImageFont, 32, bold=True, family="mincho")
        f_item = _load_jp_font(ImageFont, 30, bold=True)
        f_foot = _load_jp_font(ImageFont, 24, bold=True)

        y = pad + 6
        draw.text((pad, y), f"ISSUE NO.{post_index:02d}", font=f_vol, fill=ac)
        topic_str = (topic or "FEATURE").upper()
        try:
            tw = draw.textlength(topic_str, font=f_vol)
        except Exception:
            tw = 140
        draw.text((width - pad - tw, y), topic_str, font=f_vol, fill=sub_col)
        y += 42
        draw.rectangle([pad, y, pad + 88, y + 6], fill=ac)
        draw.line([(pad + 104, y + 3), (width - pad, y + 3)], fill=line_col, width=2)
        y += 42

        max_w = width - pad * 2
        h_lines = _wrap_jp_text_pil(draw, headline, f_head, max_w, max_lines=3)
        for hl in h_lines:
            draw.text((pad, y), hl, font=f_head, fill=ink_col)
            y += 78

        if subhead:
            y += 6
            s_lines = _wrap_jp_text_pil(draw, subhead, f_sub, max_w, max_lines=2)
            for sl in s_lines:
                draw.text((pad, y), sl, font=f_sub, fill=sub_col)
                y += 40

        y += 28
        _rrect(draw, [pad, y, width - pad, height - pad - 68], radius=16, fill=card_bg, outline=line_col, width_px=2)

        inner_y = y + 34
        items = bullets[:3]
        slot_h = max(92, (height - pad - 68 - y - 56) // max(1, len(items)))
        for idx_i, it_txt in enumerate(items):
            num_s = f"{idx_i + 1:02d}."
            draw.text((pad + 34, inner_y + 4), num_s, font=f_idx, fill=ac)
            wrapped = _wrap_jp_text_pil(draw, it_txt, f_item, max_w - 140, max_lines=2)
            for li, wl in enumerate(wrapped):
                draw.text((pad + 112, inner_y + li * 40), wl, font=f_item, fill=ink_col)
            if idx_i < len(items) - 1:
                sep_y = inner_y + slot_h - 14
                draw.line([(pad + 34, sep_y), (width - pad - 34, sep_y)], fill=line_col, width=1)
            inner_y += slot_h

        if show_watermark:
            draw.text((pad, height - pad - 24), f"@{account_id or 'threads'}", font=f_foot, fill=sub_col)
            r_lbl = "EDITORIAL PICK"
            try:
                rw = draw.textlength(r_lbl, font=f_foot)
            except Exception:
                rw = 170
            draw.text((width - pad - rw, height - pad - 24), r_lbl, font=f_foot, fill=ac)

    elif style == "chat_bubble":
        # 吹き出し・会話SNS風：左(読者の悩みQ) → 右(アカウントの回答A)
        out_img = _smooth_ambient_bg(theme["bg1"], theme["bg2"], theme["accent"], tint_strength=0.18)
        draw = ImageDraw.Draw(out_img)
        ac = theme["accent"]
        q_bg = (232, 236, 242) if theme["light"] else (32, 36, 48)
        q_border = (203, 213, 225) if theme["light"] else (58, 65, 84)
        a_bg = (255, 255, 255) if theme["light"] else (24, 30, 42)
        ink_col = theme["text"]
        sub_col = theme["muted"]

        f_top = _load_jp_font(ImageFont, 26, bold=True)
        f_q = _load_jp_font(ImageFont, 32, bold=True)
        f_head = _load_jp_font(ImageFont, 40, bold=True)
        f_item = _load_jp_font(ImageFont, 30, bold=True)
        f_badge = _load_jp_font(ImageFont, 24, bold=True)
        f_foot = _load_jp_font(ImageFont, 25, bold=True)

        y = pad
        draw.text((pad, y), f"💬 {topic or '相談'} · よくあるお悩み＆回答", font=f_top, fill=ac)
        y += 52
        draw.line([(pad, y), (width - pad, y)], fill=theme["border"], width=2)
        y += 32

        # 左側：読者の悩み吹き出し
        av_s = 72
        _rrect(draw, [pad, y, pad + av_s, y + av_s], radius=36, fill=q_bg, outline=q_border, width_px=2)
        draw.text((pad + 24, y + 20), "Q", font=f_top, fill=sub_col)

        qb_x1 = pad + av_s + 20
        qb_x2 = width - pad - 70
        q_lines = _wrap_jp_text_pil(draw, f"「{pain_text}」", f_q, qb_x2 - qb_x1 - 56, max_lines=3)
        qb_h = max(110, 44 + len(q_lines) * 44)
        _rrect(draw, [qb_x1, y, qb_x2, y + qb_h], radius=24, fill=q_bg, outline=q_border, width_px=2)
        draw.polygon([(qb_x1 + 2, y + 28), (qb_x1 - 14, y + 36), (qb_x1 + 2, y + 48)], fill=q_bg)
        for idx_q, ql in enumerate(q_lines):
            draw.text((qb_x1 + 28, y + 24 + idx_q * 44), ql, font=f_q, fill=ink_col)
        y += qb_h + 38

        # 右側：回答見出し吹き出し
        head_fg = (12, 12, 14) if sum(ac) > 460 else (255, 255, 255)
        ab_x1 = pad + 56
        ab_x2 = width - pad - av_s - 20
        _rrect(draw, [width - pad - av_s, y, width - pad, y + av_s], radius=36, fill=ac, outline=ac, width_px=2)
        draw.text((width - pad - av_s + 24, y + 20), "A", font=f_top, fill=head_fg)

        a_lines = _wrap_jp_text_pil(draw, headline, f_head, ab_x2 - ab_x1 - 56, max_lines=2)
        ab_h = max(106, 44 + len(a_lines) * 54)
        _rrect(draw, [ab_x1, y, ab_x2, y + ab_h], radius=24, fill=ac, outline=ac, width_px=2)
        draw.polygon([(ab_x2 - 2, y + 28), (ab_x2 + 14, y + 36), (ab_x2 - 2, y + 48)], fill=ac)
        for idx_a, al in enumerate(a_lines):
            draw.text((ab_x1 + 28, y + 24 + idx_a * 54), al, font=f_head, fill=head_fg)
        y += ab_h + 26

        # 下側：具体ポイント返信バブル
        avail_bot = height - pad - 60 - y
        items = bullets[:3]
        _rrect(draw, [ab_x1, y, ab_x2, y + avail_bot], radius=24, fill=a_bg, outline=ac, width_px=2)
        row_step = max(66, (avail_bot - 40) // max(1, len(items)))
        iy = y + 26
        for bi, bt in enumerate(items):
            _rrect(draw, [ab_x1 + 26, iy + 6, ab_x1 + 60, iy + 40], radius=10, fill=theme["accent_soft"], outline=ac, width_px=2)
            draw.text((ab_x1 + 36, iy + 9), f"{bi + 1}", font=f_badge, fill=ac)
            b_lines = _wrap_jp_text_pil(draw, bt, f_item, ab_x2 - ab_x1 - 108, max_lines=2)
            for li, bl in enumerate(b_lines):
                draw.text((ab_x1 + 78, iy + 4 + li * 38), bl, font=f_item, fill=ink_col)
            iy += row_step

        if show_watermark:
            draw.text((pad, height - pad - 24), f"@{account_id or 'threads'}", font=f_foot, fill=sub_col)
            r_txt = f"Q&A #{post_index:02d}"
            try:
                rw = draw.textlength(r_txt, font=f_foot)
            except Exception:
                rw = 110
            draw.text((width - pad - rw, height - pad - 24), r_txt, font=f_foot, fill=ac)

    elif style == "neon_night":
        # ネオン夜風：漆黒＋GaussianBlur発光ネオン枠＋グラスカード
        from PIL import ImageFilter
        ac = theme["accent"] if not theme["light"] else (56, 189, 248)
        base = _smooth_ambient_bg((7, 8, 14), (15, 18, 30), ac, tint_strength=0.22)
        if bg_image_path and os.path.exists(bg_image_path):
            try:
                bg_cov = _fit_cover(bg_image_path)
                if bg_cov:
                    base = Image.blend(base, bg_cov, 0.18)
            except Exception:
                pass
        img = base.convert("RGBA")
        neon_layer = Image.new("RGBA", (width, height), (0, 0, 0, 0))
        nd = ImageDraw.Draw(neon_layer)
        _rrect(nd, [44, 44, width - 44, height - 44], radius=26, fill=None, outline=ac + (210,), width_px=12)
        nd.line([(pad, 250), (pad + 180, 250)], fill=ac + (230,), width=10)
        neon_blur = neon_layer.filter(ImageFilter.GaussianBlur(radius=16))
        img = Image.alpha_composite(img, neon_blur)
        draw = ImageDraw.Draw(img)
        _rrect(draw, [44, 44, width - 44, height - 44], radius=26, fill=None, outline=ac + (255,), width_px=3)

        f_tag = _load_jp_font(ImageFont, 24, bold=True)
        f_head = _load_jp_font(ImageFont, 58, bold=True)
        f_item = _load_jp_font(ImageFont, 32, bold=True)
        f_num = _load_jp_font(ImageFont, 32, bold=True)
        f_foot = _load_jp_font(ImageFont, 25, bold=True)

        y = pad + 8
        tag_txt = f"◆ {(topic or 'NIGHT').upper()}  //  PICK UP {post_index:02d}"
        try:
            tag_tw = draw.textlength(tag_txt, font=f_tag)
        except Exception:
            tag_tw = len(tag_txt) * 18
        tag_box_w = min(width - pad * 2, max(320, int(tag_tw) + 42))
        _rrect(draw, [pad, y, pad + tag_box_w, y + 48], radius=10, fill=(20, 24, 38, 220), outline=ac + (180,), width_px=2)
        draw.text((pad + 18, y + 10), tag_txt, font=f_tag, fill=ac + (255,))
        y += 82

        max_w = width - pad * 2
        h_lines = _wrap_jp_text_pil(draw, headline, f_head, max_w, max_lines=2)
        for hl in h_lines:
            draw.text((pad + 3, y + 4), hl, font=f_head, fill=(0, 0, 0, 200))
            draw.text((pad, y), hl, font=f_head, fill=(255, 255, 255, 255))
            y += 78
        y += 14
        draw.rectangle([pad, y, pad + 160, y + 6], fill=ac + (255,))
        draw.line([(pad + 176, y + 3), (width - pad, y + 3)], fill=(255, 255, 255, 50), width=2)
        y += 42

        items = bullets[:3]
        avail_h = height - pad - 68 - y
        gap = 24
        card_h = min(176, max(108, (avail_h - gap * (len(items) - 1)) // max(1, len(items))))
        for idx_i, it_txt in enumerate(items):
            cy = y + idx_i * (card_h + gap)
            _rrect(draw, [pad, cy, width - pad, cy + card_h], radius=16, fill=(16, 20, 32, 228), outline=ac + (145,), width_px=2)
            draw.rectangle([pad + 22, cy + 24, pad + 30, cy + card_h - 24], fill=ac + (255,))
            draw.text((pad + 52, cy + (card_h - 38) // 2), f"{idx_i + 1:02d}", font=f_num, fill=ac + (255,))
            ilines = _wrap_jp_text_pil(draw, it_txt, f_item, max_w - 150, max_lines=2)
            if len(ilines) == 1:
                draw.text((pad + 122, cy + (card_h - 36) // 2), ilines[0], font=f_item, fill=(248, 250, 252, 255))
            else:
                draw.text((pad + 122, cy + (card_h // 2) - 42), ilines[0], font=f_item, fill=(248, 250, 252, 255))
                draw.text((pad + 122, cy + (card_h // 2) + 4), ilines[1], font=f_item, fill=(248, 250, 252, 255))

        if show_watermark:
            draw.text((pad, height - pad - 24), f"@{account_id or 'threads'}", font=f_foot, fill=(203, 213, 225, 225))
            r_txt = f"NIGHT EDITION #{post_index:02d}"
            try:
                rw = draw.textlength(r_txt, font=f_foot)
            except Exception:
                rw = 210
            draw.text((width - pad - rw, height - pad - 24), r_txt, font=f_foot, fill=ac + (255,))
        out_img = img.convert("RGB")

    elif style == "step_roadmap":
        # ステップ図解・ロードマップ風：縦ライン＋STEP 01→02→03接続ノード
        out_img = _smooth_ambient_bg(theme["bg1"], theme["bg2"], theme["accent"], tint_strength=0.14)
        draw = ImageDraw.Draw(out_img)
        ac = theme["accent"]

        f_kick = _load_jp_font(ImageFont, 26, bold=True)
        f_head = _load_jp_font(ImageFont, 50, bold=True)
        f_step_lbl = _load_jp_font(ImageFont, 22, bold=True)
        f_item = _load_jp_font(ImageFont, 31, bold=True)
        f_foot = _load_jp_font(ImageFont, 25, bold=True)

        y = pad
        draw.text((pad, y), f"🧭 {topic or 'GUIDE'} · 実践ステップ図解", font=f_kick, fill=ac)
        y += 46
        max_w = width - pad * 2
        h_lines = _wrap_jp_text_pil(draw, headline, f_head, max_w, max_lines=2)
        for hl in h_lines:
            draw.text((pad, y), hl, font=f_head, fill=theme["text"])
            y += 66
        y += 14
        draw.line([(pad, y), (width - pad, y)], fill=theme["border"], width=2)
        y += 38

        items = bullets[:3]
        avail_h = height - pad - 68 - y
        gap = 26
        card_h = min(192, max(112, (avail_h - gap * (len(items) - 1)) // max(1, len(items))))
        node_x = pad + 34

        if len(items) > 1:
            top_cy = y + card_h // 2
            bot_cy = y + (len(items) - 1) * (card_h + gap) + card_h // 2
            draw.line([(node_x, top_cy), (node_x, bot_cy)], fill=ac, width=5)

        for idx_i, it_txt in enumerate(items):
            cy = y + idx_i * (card_h + gap)
            mid_y = cy + card_h // 2
            _rrect(draw, [node_x - 28, mid_y - 28, node_x + 28, mid_y + 28], radius=28, fill=ac, outline=theme["bg1"], width_px=4)
            num_s = f"{idx_i + 1}"
            num_fg = (12, 12, 14) if sum(ac) > 460 else (255, 255, 255)
            draw.text((node_x - 9, mid_y - 16), num_s, font=f_kick, fill=num_fg)

            cx1 = pad + 88
            _rrect(draw, [cx1, cy, width - pad, cy + card_h], radius=16, fill=theme["bg2"], outline=theme["border"], width_px=2)
            draw.text((cx1 + 26, cy + 18), f"STEP 0{idx_i + 1}", font=f_step_lbl, fill=ac)
            ilines = _wrap_jp_text_pil(draw, it_txt, f_item, width - pad - cx1 - 52, max_lines=2)
            for li, il in enumerate(ilines):
                draw.text((cx1 + 26, cy + 54 + li * 42), il, font=f_item, fill=theme["text"])

        if show_watermark:
            draw.text((pad, height - pad - 24), f"@{account_id or 'threads'}", font=f_foot, fill=theme["muted"])
            r_txt = "3-STEP ROADMAP"
            try:
                rw = draw.textlength(r_txt, font=f_foot)
            except Exception:
                rw = 190
            draw.text((width - pad - rw, height - pad - 24), r_txt, font=f_foot, fill=ac)

    elif style == "qa_card":
        # Q&A神回答カード：上段に質問(悩み)、下段に結論＋3つの回答ポイント
        out_img = _smooth_ambient_bg(theme["bg1"], theme["bg2"], theme["accent"], tint_strength=0.14)
        draw = ImageDraw.Draw(out_img)
        ac = theme["accent"]

        f_kick = _load_jp_font(ImageFont, 26, bold=True)
        f_big_q = _load_jp_font(ImageFont, 54, bold=True)
        f_q = _load_jp_font(ImageFont, 34, bold=True)
        f_a_head = _load_jp_font(ImageFont, 44, bold=True)
        f_item = _load_jp_font(ImageFont, 30, bold=True)
        f_foot = _load_jp_font(ImageFont, 25, bold=True)

        y = pad
        draw.text((pad, y), f"❓ {topic or 'GUIDE'} · Q&A よくいただく質問", font=f_kick, fill=ac)
        y += 48

        max_w = width - pad * 2
        q_lines = _wrap_jp_text_pil(draw, pain_text, f_q, max_w - 130, max_lines=3)
        q_box_h = max(136, 48 + len(q_lines) * 46)
        _rrect(draw, [pad, y, width - pad, y + q_box_h], radius=18, fill=theme["bg2"], outline=ac, width_px=3)
        draw.text((pad + 30, y + (q_box_h - 62) // 2), "Q.", font=f_big_q, fill=ac)
        qy = y + (q_box_h - len(q_lines) * 44) // 2
        for ql in q_lines:
            draw.text((pad + 108, qy), ql, font=f_q, fill=theme["text"])
            qy += 44
        y += q_box_h + 30

        draw.text((pad, y), "A. 結論・押さえるべきポイント", font=f_kick, fill=ac)
        y += 42
        a_lines = _wrap_jp_text_pil(draw, headline, f_a_head, max_w, max_lines=2)
        for al in a_lines:
            draw.text((pad, y), al, font=f_a_head, fill=theme["text"])
            y += 58
        y += 22

        items = bullets[:3]
        avail_h = height - pad - 68 - y
        gap = 18
        card_h = min(132, max(82, (avail_h - gap * (len(items) - 1)) // max(1, len(items))))
        for idx_i, it_txt in enumerate(items):
            cy = y + idx_i * (card_h + gap)
            _rrect(draw, [pad, cy, width - pad, cy + card_h], radius=14, fill=theme["bg2"], outline=theme["border"], width_px=2)
            _rrect(draw, [pad + 24, cy + (card_h - 36) // 2, pad + 60, cy + (card_h + 36) // 2], radius=8, fill=theme["accent_soft"], outline=ac, width_px=2)
            draw.text((pad + 32, cy + (card_h - 28) // 2), "✓", font=f_kick, fill=ac)
            ilines = _wrap_jp_text_pil(draw, it_txt, f_item, max_w - 116, max_lines=2)
            if len(ilines) == 1:
                draw.text((pad + 82, cy + (card_h - 34) // 2), ilines[0], font=f_item, fill=theme["text"])
            else:
                draw.text((pad + 82, cy + (card_h // 2) - 38), ilines[0], font=f_item, fill=theme["text"])
                draw.text((pad + 82, cy + (card_h // 2) + 2), ilines[1], font=f_item, fill=theme["text"])

        if show_watermark:
            draw.text((pad, height - pad - 24), f"@{account_id or 'threads'}", font=f_foot, fill=theme["muted"])
            r_txt = f"Q&A ANSWER #{post_index:02d}"
            try:
                rw = draw.textlength(r_txt, font=f_foot)
            except Exception:
                rw = 190
            draw.text((width - pad - rw, height - pad - 24), r_txt, font=f_foot, fill=ac)

    else:
        # 図解カード (diagram_card) / チェックリスト (checklist)
        out_img = _smooth_ambient_bg(theme["bg1"], theme["bg2"], theme["accent"], tint_strength=0.10)
        if bg_image_path and os.path.exists(bg_image_path):
            try:
                bg_cov = _fit_cover(bg_image_path)
                if bg_cov:
                    alpha_tint = 0.08 if theme["light"] else 0.14
                    out_img = Image.blend(out_img, bg_cov, alpha_tint)
            except Exception:
                pass
        draw = ImageDraw.Draw(out_img)

        f_kick = _load_jp_font(ImageFont, 28, bold=True)
        f_head = _load_jp_font(ImageFont, 52, bold=True)
        f_item = _load_jp_font(ImageFont, 32, bold=True)
        f_num = _load_jp_font(ImageFont, 36, bold=True)
        f_foot = _load_jp_font(ImageFont, 26, bold=True)

        max_w = width - pad * 2
        y = pad
        mode_lbl = f"{topic or 'GUIDE'} · 保存用チェックリスト" if style == "checklist" else f"{topic or 'GUIDE'} · ポイント図解"
        draw.text((pad, y), mode_lbl, font=f_kick, fill=theme["accent"])
        y += 50

        t_lines = _wrap_jp_text_pil(draw, headline, f_head, max_w, max_lines=2)
        for tl in t_lines:
            draw.text((pad, y), tl, font=f_head, fill=theme["text"])
            y += 70

        y += 14
        draw.line([(pad, y), (width - pad, y)], fill=theme["border"], width=2)
        y += 38

        list_items = bullets[:4]
        avail_h = height - y - pad - 76
        gap = 22
        card_h = min(165, max(95, (avail_h - gap * (len(list_items) - 1)) // max(1, len(list_items))))

        for idx_i, item_txt in enumerate(list_items):
            cy = y + idx_i * (card_h + gap)
            _rrect(draw, [pad, cy, width - pad, cy + card_h], radius=16, fill=theme["bg2"], outline=theme["border"], width_px=2)

            if style == "checklist":
                bx = pad + 28
                by = cy + (card_h - 46) // 2
                _rrect(draw, [bx, by, bx + 46, by + 46], radius=10, fill=theme["accent_soft"], outline=theme["accent"], width_px=3)
                draw.line([(bx + 11, by + 23), (bx + 20, by + 33), (bx + 35, by + 14)], fill=theme["accent"], width=4)
            else:
                draw.text((pad + 28, cy + (card_h - 40) // 2), f"{idx_i + 1:02d}", font=f_num, fill=theme["accent"])

            tx = pad + 104
            i_lines = _wrap_jp_text_pil(draw, item_txt, f_item, max_w - 134, max_lines=2)
            if len(i_lines) == 1:
                draw.text((tx, cy + (card_h - 36) // 2), i_lines[0], font=f_item, fill=theme["text"])
            else:
                draw.text((tx, cy + (card_h // 2) - 40), i_lines[0], font=f_item, fill=theme["text"])
                draw.text((tx, cy + (card_h // 2) + 4), i_lines[1], font=f_item, fill=theme["text"])

        if show_watermark:
            draw.text((pad, height - pad - 28), f"@{account_id or 'threads'}", font=f_foot, fill=theme["muted"])
            r_txt = f"{topic or 'GUIDE'} GUIDE"
            try:
                rw = draw.textlength(r_txt, font=f_foot)
            except Exception:
                rw = 160
            draw.text((width - pad - rw, height - pad - 28), r_txt, font=f_foot, fill=theme["accent"])

    if output_path:
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        out_img.save(output_path, format="PNG")
    return out_img


class ThreadsPosterGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Threads AutoPoster (スレッズ自動投稿)")
        self.root.geometry("980x820")
        self.root.configure(bg="#121212")
        self.is_running = False
        self.stop_requested = False
        self.current_context = None
        self.current_page = None
        self.current_account_name = None
        self.current_profile_dir = None
        self.account_config_path = find_account_file()
        self.var_selected_main_account = tk.StringVar(value="")
        self.var_auto_loop = tk.BooleanVar(value=True)
        self.var_single_window_rotation = tk.BooleanVar(value=True) # 提案1: 1窓・順番交代ローテーション
        self.var_block_media = tk.BooleanVar(value=True)            # 提案2: 画像・動画通信遮断 (メモリ50-70%削減)
        self.var_stealth_patrol = tk.BooleanVar(value=True)         # 提案新機能1: 投稿前のステルス巡回
        self.var_auto_clean_profile = tk.BooleanVar(value=False)     # ログインセッション保持優先（誤消去防止のため初期値OFF）
        self.var_topic_ab_test = tk.BooleanVar(value=True)           # 提案新機能3: トピックA/Bテスト・自動ローテーション

        self._watched_excel_mtimes = {}
        self._excel_poll_pending_mtime = None
        self._setup_ui()
        try:
            self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        except Exception:
            pass
        self.log("[INFO] アプリケーションを起動しました。")
        self.log(f"[INFO] 実行ディレクトリ: {BASE_DIR}")
        self.load_excel_data()
        self.root.after(2000, self._poll_excel_updates)

    def on_closing(self):
        self.is_running = False
        self.stop_requested = True
        try:
            close_fixed_ai_window(base_dir=BASE_DIR, cdp_port=AI_WINDOW_CDP_PORT, log_func=None)
        except Exception:
            pass
        try:
            if self.current_context:
                self.current_context.close()
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass

    def _setup_ui(self):
        header = tk.Frame(self.root, bg="#1a1a1a", pady=12, padx=16)
        header.pack(fill="x")

        title_lbl = tk.Label(header, text="@ Threads AutoPoster Studio", font=("Segoe UI", 14, "bold"), fg="#ffffff", bg="#1a1a1a")
        title_lbl.pack(side="left")

        status_lbl = tk.Label(header, text="● 待機中 (Excel読込済)", font=("Segoe UI", 10, "bold"), fg="#10b981", bg="#1a1a1a")
        status_lbl.pack(side="right")
        self.status_lbl = status_lbl

        toolbar = tk.Frame(self.root, bg="#121212", pady=8, padx=16)
        toolbar.pack(fill="x")

        self.btn_start = tk.Button(toolbar, text="▶ 自動投稿を開始", font=("Segoe UI", 10, "bold"), bg="#10b981", fg="#ffffff", padx=14, pady=5, relief="flat", cursor="hand2", command=self.start_posting)
        self.btn_start.pack(side="left", padx=3)

        self.btn_stop = tk.Button(toolbar, text="⏹ 停止", font=("Segoe UI", 10, "bold"), bg="#ef4444", fg="#ffffff", padx=14, pady=5, relief="flat", cursor="hand2", state="disabled", command=self.stop_posting)
        self.btn_stop.pack(side="left", padx=3)

        self.btn_browser_login = tk.Button(toolbar, text="🌐 初回手動ログイン（セッション永続化）", font=("Segoe UI", 9, "bold"), bg="#8b5cf6", fg="#ffffff", padx=10, pady=5, relief="flat", cursor="hand2", command=self.open_browser_for_login)
        self.btn_browser_login.pack(side="left", padx=3)

        self.btn_chrome_launcher = tk.Button(toolbar, text="🛠️ 手動Chrome起動 (chrome_launcher)", font=("Segoe UI", 9, "bold"), bg="#0f766e", fg="#ffffff", padx=10, pady=5, relief="flat", cursor="hand2", command=self.launch_custom_chrome_profile)
        self.btn_chrome_launcher.pack(side="left", padx=3)

        self.btn_edit_profile = tk.Button(toolbar, text="👤 プロフィール編集", font=("Segoe UI", 9, "bold"), bg="#0284c7", fg="#ffffff", padx=10, pady=5, relief="flat", cursor="hand2", command=self.open_browser_for_profile_edit)
        self.btn_edit_profile.pack(side="left", padx=3)

        self.btn_test_session = tk.Button(toolbar, text="⚡ セッションテスト", font=("Segoe UI", 9, "bold"), bg="#f59e0b", fg="#000000", padx=10, pady=5, relief="flat", cursor="hand2", command=self.test_session_id_action)
        self.btn_test_session.pack(side="left", padx=3)

        btn_reload = tk.Button(toolbar, text="🔄 Excel再読込", font=("Segoe UI", 9, "bold"), bg="#3b82f6", fg="#ffffff", padx=8, pady=5, relief="flat", cursor="hand2", command=self.load_excel_data)
        btn_reload.pack(side="left", padx=3)

        btn_sync_profiles = tk.Button(toolbar, text="🛡️ 対策プロファイル同期", font=("Segoe UI", 9, "bold"), bg="#065f46", fg="#6ee7b7", padx=8, pady=5, relief="flat", cursor="hand2", command=self.manual_sync_profiles)
        btn_sync_profiles.pack(side="left", padx=3)

        btn_reset = tk.Button(toolbar, text="🔁 未投稿にリセット", font=("Segoe UI", 9, "bold"), bg="#6366f1", fg="#ffffff", padx=8, pady=5, relief="flat", cursor="hand2", command=self.reset_all_posts_to_unposted)
        btn_reset.pack(side="left", padx=3)

        toolbar2 = tk.Frame(self.root, bg="#121212", pady=2, padx=16)
        toolbar2.pack(fill="x")

        btn_theme_editor = tk.Button(toolbar2, text="🎨 テーマ別 投稿＆画像編集", font=("Segoe UI", 9, "bold"), bg="#db2777", fg="#ffffff", padx=10, pady=4, relief="flat", cursor="hand2", command=self.open_theme_and_post_editor)
        btn_theme_editor.pack(side="left", padx=3)

        btn_ai_post_mgr = tk.Button(toolbar2, text="🤖 AIポスト設定 (固定別)", font=("Segoe UI", 9, "bold"), bg="#7c3aed", fg="#ffffff", padx=10, pady=4, relief="flat", cursor="hand2", command=self.open_ai_post_manager)
        btn_ai_post_mgr.pack(side="left", padx=3)

        btn_ai_fixed_win = tk.Button(toolbar2, text="🧠 AI専用Window起動(固定)", font=("Segoe UI", 9, "bold"), bg="#4338ca", fg="#e0e7ff", padx=10, pady=4, relief="flat", cursor="hand2", command=self.open_fixed_ai_window_action)
        btn_ai_fixed_win.pack(side="left", padx=3)

        btn_design_gen = tk.Button(toolbar2, text="✨ 設計・投稿＆画像自動生成", font=("Segoe UI", 9, "bold"), bg="#059669", fg="#ffffff", padx=10, pady=4, relief="flat", cursor="hand2", command=self.open_account_design_generator)
        btn_design_gen.pack(side="left", padx=3)

        btn_bulk_add = tk.Button(toolbar2, text="📋 100件一括追加・削除", font=("Segoe UI", 9, "bold"), bg="#4f46e5", fg="#ffffff", padx=8, pady=4, relief="flat", cursor="hand2", command=self.open_bulk_post_manager)
        btn_bulk_add.pack(side="left", padx=3)

        btn_open_posts = tk.Button(toolbar2, text="📊 投稿Excelを開く", font=("Segoe UI", 9), bg="#262626", fg="#ffffff", padx=8, pady=4, relief="flat", cursor="hand2", command=self.open_posts_excel)
        btn_open_posts.pack(side="left", padx=3)

        btn_open_excel = tk.Button(toolbar2, text="⚙️ アカウントExcel", font=("Segoe UI", 9), bg="#262626", fg="#ffffff", padx=8, pady=4, relief="flat", cursor="hand2", command=self.open_account_excel)
        btn_open_excel.pack(side="left", padx=3)

        toolbar3 = tk.Frame(self.root, bg="#121212", pady=2, padx=16)
        toolbar3.pack(fill="x")

        btn_open_ss = tk.Button(toolbar3, text="📷 スクショ", font=("Segoe UI", 9, "bold"), bg="#450a0a", fg="#fca5a5", padx=8, pady=4, relief="flat", cursor="hand2", command=self.open_error_screenshots_dir)
        btn_open_ss.pack(side="left", padx=3)

        btn_open_log = tk.Button(toolbar3, text="📝 エラーログ(txt)", font=("Segoe UI", 9, "bold"), bg="#991b1b", fg="#ffffff", padx=8, pady=4, relief="flat", cursor="hand2", command=self.open_error_log)
        btn_open_log.pack(side="left", padx=3)

        btn_open_log_dir = tk.Button(toolbar3, text="📂 logフォルダ", font=("Segoe UI", 9, "bold"), bg="#1e3a8a", fg="#bfdbfe", padx=8, pady=4, relief="flat", cursor="hand2", command=self.open_log_dir)
        btn_open_log_dir.pack(side="left", padx=3)

        btn_open_images_dir = tk.Button(toolbar3, text="🖼️ imagesフォルダ", font=("Segoe UI", 9, "bold"), bg="#0f766e", fg="#ccfbf1", padx=8, pady=4, relief="flat", cursor="hand2", command=self.open_images_dir)
        btn_open_images_dir.pack(side="left", padx=3)

        btn_open_all_log = tk.Button(toolbar3, text="📋 全実行ログ(txt)", font=("Segoe UI", 9), bg="#262626", fg="#ffffff", padx=8, pady=4, relief="flat", cursor="hand2", command=self.open_execution_log)
        btn_open_all_log.pack(side="left", padx=3)

        btn_clean_manual = tk.Button(toolbar3, text="🧹 キャッシュ全初期化", font=("Segoe UI", 9, "bold"), bg="#4c0519", fg="#fda4af", padx=8, pady=4, relief="flat", cursor="hand2", command=self.manual_clean_profiles)
        btn_clean_manual.pack(side="left", padx=3)

        btn_open_dir = tk.Button(toolbar3, text="📁 フォルダ", font=("Segoe UI", 9), bg="#262626", fg="#ffffff", padx=8, pady=4, relief="flat", cursor="hand2", command=self.open_base_dir)
        btn_open_dir.pack(side="left", padx=3)

        toolbar4 = tk.Frame(self.root, bg="#121212", pady=2, padx=16)
        toolbar4.pack(fill="x")

        tk.Label(toolbar4, text="📦 PC間アカウント移行・バックアップ:", font=("Segoe UI", 8, "bold"), fg="#a1a1aa", bg="#121212").pack(side="left", padx=(0, 6))

        btn_export_acc = tk.Button(toolbar4, text="📤 アカウント書き出し (.zip)", font=("Segoe UI", 9, "bold"), bg="#0369a1", fg="#ffffff", padx=10, pady=3, relief="flat", cursor="hand2", command=self.open_export_account_dialog)
        btn_export_acc.pack(side="left", padx=3)

        btn_import_acc = tk.Button(toolbar4, text="📥 アカウント取り込み (.zip)", font=("Segoe UI", 9, "bold"), bg="#7c3aed", fg="#ffffff", padx=10, pady=3, relief="flat", cursor="hand2", command=self.open_import_account_dialog)
        btn_import_acc.pack(side="left", padx=3)


        self.info_frame = tk.Frame(self.root, bg="#18181b", padx=14, pady=8, highlightbackground="#27272a", highlightthickness=1)
        self.info_frame.pack(fill="x", padx=16, pady=4)

        sel_bar = tk.Frame(self.info_frame, bg="#18181b")
        sel_bar.pack(fill="x", pady=(0, 4))
        tk.Label(sel_bar, text="🎯 操作・表示対象アカウント:", font=("Segoe UI", 9, "bold"), fg="#facc15", bg="#18181b").pack(side="left", padx=(0, 6))
        self.cmb_main_account = ttk.Combobox(sel_bar, textvariable=self.var_selected_main_account, values=[], state="readonly", width=26)
        self.cmb_main_account.pack(side="left", padx=(0, 6))
        self.cmb_main_account.bind("<<ComboboxSelected>>", self._on_main_account_changed)
        tk.Button(sel_bar, text="📌 このアカウントだけ有効化", font=("Segoe UI", 8, "bold"), bg="#1e3a8a", fg="#bfdbfe", padx=8, pady=2, relief="flat", cursor="hand2", command=self.activate_only_selected_account).pack(side="left", padx=(0, 6))
        tk.Button(sel_bar, text="🗑️ 自動削除設定 (固定/AI)", font=("Segoe UI", 8, "bold"), bg="#9f1239", fg="#ffe4e6", padx=10, pady=2, relief="flat", cursor="hand2", command=self.open_auto_delete_manager).pack(side="left")

        self.lbl_excel_path = tk.Label(self.info_frame, text="設定ファイル: 読み込み中...", font=("Segoe UI", 9, "bold"), fg="#e4e4e7", bg="#18181b", anchor="w")
        self.lbl_excel_path.pack(fill="x")

        self.lbl_account_info = tk.Label(self.info_frame, text="アカウント: 検出中...", font=("Segoe UI", 9), fg="#a1a1aa", bg="#18181b", anchor="w")
        self.lbl_account_info.pack(fill="x", pady=(2, 0))

        self.lbl_posts_info = tk.Label(self.info_frame, text="投稿データ: 未読み込み", font=("Segoe UI", 9), fg="#38bdf8", bg="#18181b", anchor="w")
        self.lbl_posts_info.pack(fill="x", pady=(2, 0))

        self.lbl_auto_delete_info = tk.Label(self.info_frame, text="🗑️ 自動削除設定: 未読み込み", font=("Segoe UI", 8, "bold"), fg="#fda4af", bg="#18181b", anchor="w")
        self.lbl_auto_delete_info.pack(fill="x", pady=(2, 0))

        self.chk_auto_loop = tk.Checkbutton(
            self.info_frame,
            text="🔁 全ポスト投稿完了後に自動で『未投稿』にリセットして最初から周回（無限ループ投稿）",
            variable=self.var_auto_loop,
            bg="#18181b",
            fg="#34d399",
            activebackground="#18181b",
            activeforeground="#34d399",
            selectcolor="#09090b",
            font=("Segoe UI", 9, "bold"),
            cursor="hand2"
        )
        self.chk_auto_loop.pack(anchor="w", pady=(3, 0))

        self.chk_single_rotation = tk.Checkbutton(
            self.info_frame,
            text="🪟 【提案1: 1窓・順番交代ローテーション】常に開くブラウザは1つだけ。投稿後に完全終了してメモリ解放＆待機順に切替",
            variable=self.var_single_window_rotation,
            bg="#18181b",
            fg="#60a5fa",
            activebackground="#18181b",
            activeforeground="#60a5fa",
            selectcolor="#09090b",
            font=("Segoe UI", 9, "bold"),
            cursor="hand2"
        )
        self.chk_single_rotation.pack(anchor="w", pady=(3, 0))

        self.chk_block_media = tk.Checkbutton(
            self.info_frame,
            text="⚡ 【提案2: 画像・動画通信ブロック】タイムライン画像・動画・リールを遮断（メモリ50-70%削減・CPUファン静音化）",
            variable=self.var_block_media,
            bg="#18181b",
            fg="#c084fc",
            activebackground="#18181b",
            activeforeground="#c084fc",
            selectcolor="#09090b",
            font=("Segoe UI", 9, "bold"),
            cursor="hand2"
        )
        self.chk_block_media.pack(anchor="w", pady=(3, 0))

        self.chk_stealth_patrol = tk.Checkbutton(
            self.info_frame,
            text="🕵️‍♂️ 【新機能1: ステルス巡回】投稿前におすすめタイムラインを数秒閲覧（人間らしい行動模倣・BANリスク回避）",
            variable=self.var_stealth_patrol,
            bg="#18181b",
            fg="#facc15",
            activebackground="#18181b",
            activeforeground="#facc15",
            selectcolor="#09090b",
            font=("Segoe UI", 9, "bold"),
            cursor="hand2"
        )
        self.chk_stealth_patrol.pack(anchor="w", pady=(3, 0))

        self.chk_auto_clean = tk.Checkbutton(
            self.info_frame,
            text="🧹 【新機能2: 自動プロファイル初期化】Meta警告メッセージや連続エラーを検知時、手動操作不要でCookie/指紋を自動完全リセット",
            variable=self.var_auto_clean_profile,
            bg="#18181b",
            fg="#f43f5e",
            activebackground="#18181b",
            activeforeground="#f43f5e",
            selectcolor="#09090b",
            font=("Segoe UI", 9, "bold"),
            cursor="hand2"
        )
        self.chk_auto_clean.pack(anchor="w", pady=(3, 0))

        self.chk_topic_ab = tk.Checkbutton(
            self.info_frame,
            text="🎯 【新機能3: トピック順番ローテーション】Excelの複数トピック（例: ○○,○○,○○）を投稿ごとに1番目から順番切替（再起動後も進行記憶）",
            variable=self.var_topic_ab_test,
            bg="#18181b",
            fg="#2dd4bf",
            activebackground="#18181b",
            activeforeground="#2dd4bf",
            selectcolor="#09090b",
            font=("Segoe UI", 9, "bold"),
            cursor="hand2"
        )
        self.chk_topic_ab.pack(anchor="w", pady=(3, 0))

        log_frame = tk.Frame(self.root, bg="#121212", padx=16, pady=6)
        log_frame.pack(fill="both", expand=True)

        lbl_log = tk.Label(log_frame, text="実行ログ / コンソール出力:", font=("Segoe UI", 9, "bold"), fg="#a3a3a3", bg="#121212")
        lbl_log.pack(anchor="w", pady=(0, 4))

        self.log_text = scrolledtext.ScrolledText(log_frame, wrap="word", bg="#0a0a0a", fg="#e5e5e5", font=("Consolas", 9), relief="solid", bd=1)
        self.log_text.pack(fill="both", expand=True)

        self.log_text.tag_config("INFO", foreground="#60a5fa")
        self.log_text.tag_config("SUCCESS", foreground="#34d399")
        self.log_text.tag_config("WARN", foreground="#fbbf24")
        self.log_text.tag_config("ERROR", foreground="#f87171")

    def log(self, msg):
        timestamp = datetime.now().strftime("%H:%M:%S")
        full_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        line = f"[{timestamp}] {msg}\n"
        full_line = f"[{full_time}] {msg}\n"
        try:
            self.log_text.insert("end", line)
            if "[SUCCESS]" in msg:
                self.log_text.tag_add("SUCCESS", "end-2l", "end-1l")
            elif "[ERROR]" in msg:
                self.log_text.tag_add("ERROR", "end-2l", "end-1l")
            elif "[WARN]" in msg:
                self.log_text.tag_add("WARN", "end-2l", "end-1l")
            else:
                self.log_text.tag_add("INFO", "end-2l", "end-1l")
            self.log_text.see("end")
        except Exception:
            pass

        # 1. 全実行ログ (execution_log.txt) に永続追記
        try:
            with open(os.path.join(BASE_DIR, "execution_log.txt"), "a", encoding="utf-8") as f_exec:
                f_exec.write(full_line)
                f_exec.flush()
        except Exception:
            pass

        # 2. エラーログ (error_log.txt) に永続追記
        if "[ERROR]" in msg or "[WARN]" in msg or "エラー" in msg:
            try:
                with open(os.path.join(BASE_DIR, "error_log.txt"), "a", encoding="utf-8") as f_err:
                    f_err.write(full_line)
                    f_err.flush()
            except Exception:
                pass

        # 3. アカウント別ログ (log/<アカウント名>.log) に永続追記
        try:
            acc_for_log = extract_account_name_from_msg(msg) or getattr(_THREAD_LOG_LOCAL, "account_name", "")
            if acc_for_log:
                log_to_account_file(acc_for_log, full_line)
        except Exception:
            pass


    def _capture_excel_mtimes(self):
        snapshot = {}
        candidates = []
        if getattr(self, "account_config_path", None):
            candidates.append(self.account_config_path)
        try:
            for fn in os.listdir(BASE_DIR):
                if fn.lower().endswith(".xlsx") and not fn.startswith("~$"):
                    candidates.append(os.path.join(BASE_DIR, fn))
        except Exception:
            pass
        for p in candidates:
            try:
                if p and os.path.exists(p):
                    ap = os.path.abspath(p)
                    st = os.stat(ap)
                    snapshot[ap] = (round(st.st_mtime, 3), st.st_size)
            except Exception:
                pass
        return snapshot

    def _poll_excel_updates(self):
        try:
            current = self._capture_excel_mtimes()
            if self.is_running:
                self._watched_excel_mtimes = current
                self._excel_poll_pending_mtime = None
            elif current != self._watched_excel_mtimes:
                # Excelの保存直後の書き込み完了を待つため、2秒間隔で値が安定してから再読み込み
                if self._excel_poll_pending_mtime != current:
                    self._excel_poll_pending_mtime = current
                    self.root.after(600, self._poll_excel_updates)
                    return
                self._excel_poll_pending_mtime = None
                self.log("[INFO] 📂 Excelファイルの更新（上書き保存）を検知しました！最新の内容を自動再読み込みします...")
                self.load_excel_data()
            else:
                self._excel_poll_pending_mtime = None
        except Exception:
            pass
        try:
            self.root.after(2000, self._poll_excel_updates)
        except Exception:
            pass

    def load_excel_data(self, silent=False):
        try:
            self._load_excel_data_impl(silent=silent)
        finally:
            try:
                self._watched_excel_mtimes = self._capture_excel_mtimes()
            except Exception:
                pass

    def _load_excel_data_impl(self, silent=False):
        if not os.path.exists(self.account_config_path):
            self.lbl_excel_path.config(text=f"⚠️ 設定ファイルが見つかりません: {os.path.basename(self.account_config_path)}", fg="#f87171")
            self.lbl_account_info.config(text="同フォルダに「アカウント情報.xlsx」を配置してください。")
            self.lbl_posts_info.config(text="―")
            if not silent:
                self.log(f"[WARN] '{self.account_config_path}' が見つかりません。")
            return

        self.lbl_excel_path.config(text=f"📊 設定ファイル: {os.path.basename(self.account_config_path)} (読み込みOK)", fg="#34d399")
        accounts_data = read_excel_records(self.account_config_path)

        # 【起動時全自動】アカウント情報.xlsx の全アカウントに対して5大強制ログアウト対策プロファイルを自動構築
        try:
            bootstrapped = auto_bootstrap_countermeasure_profiles(accounts_data, log_func=(None if silent else self.log))
            if bootstrapped > 0 and not silent:
                self.log(f"[SUCCESS] 🛡️ 起動時チェック: {bootstrapped}件のプロファイルに対策（端末指紋＋周辺Cookie永続化）を自動適用しました！")
        except Exception as _e_boot:
            if not silent:
                self.log(f"[WARN] 対策プロファイル自動構築エラー: {_e_boot}")

        valid_accounts = []
        disabled_accounts = []
        os.makedirs(LOG_DIR, exist_ok=True)
        os.makedirs(IMAGES_DIR, exist_ok=True)
        if not hasattr(self, "_initialized_account_folders"):
            self._initialized_account_folders = set()

        for acc in accounts_data:
            acc_id = str(acc.get("アカウントID") or acc.get("アカウント名") or acc.get("アカウント") or "").strip()
            if not acc_id or acc_id.lower() == "nan":
                continue
            clean_id = sanitize_account_folder_name(acc_id)
            if clean_id:
                _KNOWN_ACCOUNT_NAMES.add(clean_id)
                acc_img_dir = get_account_images_dir(clean_id, create=True)
                acc_log_file = get_account_log_path(clean_id)
                if clean_id not in self._initialized_account_folders:
                    self._initialized_account_folders.add(clean_id)
                    log_to_account_file(clean_id, f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] [INFO] [{clean_id}] ログ＆画像フォルダ準備完了 (log: {os.path.basename(acc_log_file)}, images: images/{os.path.basename(acc_img_dir)})")
            status_val = str(acc.get("有効/無効") or acc.get("有効無効") or acc.get("ステータス") or "").strip()
            if status_val in ["無効", "停止", "OFF", "off", "0", "false", "停止 (要電話番号認証)"]:
                disabled_accounts.append(acc_id)
            else:
                valid_accounts.append(acc)

        # 不足している標準シートがある場合のみ非破壊で補完（既存保存値・項目は一切書き換えない）
        _seen_up_xlsx = set()
        for _acc_up in accounts_data:
            _aid_up = str(_acc_up.get("アカウントID") or _acc_up.get("アカウント名") or _acc_up.get("アカウント") or "").strip().lstrip("@")
            if not _aid_up or _aid_up.lower() == "nan":
                continue
            _pf_up = self._find_posts_file(_aid_up)
            if _pf_up and os.path.exists(_pf_up):
                _norm_up = os.path.normcase(os.path.abspath(_pf_up))
                if _norm_up in _seen_up_xlsx:
                    continue
                _seen_up_xlsx.add(_norm_up)
                try:
                    if _workbook_needs_missing_sheets(_pf_up):
                        _wb_up = ensure_account_workbook(_pf_up, _aid_up, preserve_existing=True)
                        _wb_up.close()
                except Exception:
                    pass

        if not valid_accounts:
            self.cmb_main_account["values"] = []
            if disabled_accounts:
                self.lbl_account_info.config(text=f"⚠️ {len(disabled_accounts)}件のアカウントが「無効」に設定されています", fg="#fbbf24")
                self.lbl_posts_info.config(text="―")
                self.lbl_auto_delete_info.config(text="―", fg="#a1a1aa")
                self.log(f"[WARN] ⚠️ アカウント情報.xlsx のアカウント（@{', @'.join(disabled_accounts)}）が「無効」に設定されています。「有効/無効」列を「有効」にして保存してください。")
            else:
                self.lbl_account_info.config(text="⚠️ 有効なアカウント設定がありません（Excel保存・セル確定をご確認ください）", fg="#f87171")
                self.lbl_posts_info.config(text="―")
                self.lbl_auto_delete_info.config(text="―", fg="#a1a1aa")
                self.log(f"[WARN] ⚠️ 『{os.path.basename(self.account_config_path)}』に有効なアカウントが検出されませんでした。ExcelでEnterキーを押してセル入力を確定し、上書き保存（Ctrl+S）してから「🔄 Excel再読込」を押してください。")
            return

        combo_items = []
        for a in valid_accounts:
            aid = str(a.get("アカウントID") or a.get("アカウント名") or "").strip().lstrip("@")
            if aid:
                combo_items.append(f"@{aid}")
        self.cmb_main_account["values"] = combo_items

        cur_sel_norm = str(self.var_selected_main_account.get() or "").strip().lstrip("@").lower()
        first_acc = None
        if cur_sel_norm:
            for a in valid_accounts:
                aid = str(a.get("アカウントID") or a.get("アカウント名") or "").strip().lstrip("@")
                if aid.lower() == cur_sel_norm:
                    first_acc = a
                    break
        if first_acc is None:
            first_acc = valid_accounts[0]

        first_id = str(first_acc.get("アカウントID") or first_acc.get("アカウント名") or "").strip().lstrip("@")
        self.var_selected_main_account.set(f"@{first_id}")

        posts_file = self._find_posts_file(first_id)
        custom_settings = read_account_settings_from_post_file(posts_file) if (posts_file and os.path.exists(posts_file)) else {}
        _, _, first_prof, _ = _resolve_profile_dir_for_account(first_acc, custom_settings=custom_settings)

        first_pw = str(first_acc.get("パスワード") or "").strip()
        pw_info = "🔑 PW登録済" if first_pw else "⚠️ PW未登録"
        other_active = [
            f"@{str(a.get('アカウントID') or a.get('アカウント名') or '').strip().lstrip('@')}"
            for a in valid_accounts
            if str(a.get("アカウントID") or a.get("アカウント名") or "").strip().lstrip("@").lower() != first_id.lower()
        ]
        other_txt = f" | 他の有効アカウント({len(other_active)}件): {', '.join(other_active[:3])}" if other_active else ""
        dis_text = f" | 停止中: {len(disabled_accounts)}件" if disabled_accounts else ""
        self.lbl_account_info.config(
            text=f"👤 表示中: @{first_id} ({pw_info}) | 実プロファイル: chrome_profiles/{first_prof}{other_txt}{dis_text}",
            fg="#e4e4e7"
        )
        if not silent:
            self.log(f"[INFO] アカウント情報読み込み完了: 有効 {len(valid_accounts)}件 | 選択中: @{first_id} (プロファイル: chrome_profiles/{first_prof})")
            if first_prof.lower() != first_id.lower():
                self.log(f"[WARN] ⚠️ @{first_id} のプロファイル参照先が 'chrome_profiles/{first_prof}' になっています（アカウント情報.xlsx「プロファイル名」または投稿Excel「設定」をご確認ください）。")

        if not posts_file or not os.path.exists(posts_file):
            self.lbl_posts_info.config(text=f"⚠️ 投稿ファイル '{first_id}.xlsx' が見つかりません", fg="#fbbf24")
            self.lbl_auto_delete_info.config(text="🗑️ 自動削除設定: 投稿Excel未検出", fg="#a1a1aa")
            if not silent:
                self.log(f"[WARN] 投稿データファイル '{first_id}.xlsx' が見つかりません。")
            return

        if posts_file and os.path.exists(posts_file) and _workbook_needs_missing_sheets(posts_file):
            try:
                _wb_mig = ensure_account_workbook(posts_file, first_id, preserve_existing=True)
                _wb_mig.close()
            except Exception:
                pass

        posts = read_excel_records(posts_file)
        theme_map = read_theme_settings_from_xlsx(posts_file)
        for t_info in theme_map.values():
            if t_info.get("name"):
                get_account_images_dir(first_id, create=True, theme_name=t_info["name"])
        for p_it in posts:
            t_nm = self._extract_theme_name(p_it)
            if t_nm:
                get_account_images_dir(first_id, create=True, theme_name=t_nm)

        unposted = [p for p in posts if self._is_unposted_item(p)]
        completed = [p for p in posts if "完了" in str(p.get("ステータス", ""))]

        theme_iv_list = [str(t.get("interval_str") or "").strip() for t in theme_map.values() if t.get("interval_str")]
        if theme_iv_list:
            uniq_iv = list(dict.fromkeys(theme_iv_list))
            interval_txt = uniq_iv[0] if len(uniq_iv) == 1 else f"テーマ別 ({', '.join(uniq_iv[:2])})"
        else:
            interval_txt = custom_settings.get("interval_str", "")

        theme_md_list = [str(t.get("mode_str") or "").strip() for t in theme_map.values() if t.get("mode_str")]
        if theme_md_list:
            uniq_md = list(dict.fromkeys(theme_md_list))
            mode_txt = uniq_md[0] if len(uniq_md) == 1 else "テーマ別設定"
        else:
            mode_val = custom_settings.get("post_mode", 1)
            try:
                mode_val = int(mode_val)
            except Exception:
                mode_val = 1
            mode_txt = "ランダム" if mode_val == 1 else "上から順"
        prof_txt = f"chrome_profiles/{first_prof}"

        ai_cfg_info = read_ai_post_config_from_xlsx(posts_file)
        ai_rows_all = ai_cfg_info.get("rows") or []
        ai_pending_cnt = sum(
            1 for r in ai_rows_all
            if not any(x in str(r.get("status") or "").strip() for x in ("完了", "投稿済", "削除"))
        )
        ai_badge = (
            f"AIポスト: 有効({ai_cfg_info.get('engine', 'gemini')} / 待機{ai_pending_cnt}件)"
            if ai_cfg_info.get("enabled")
            else f"AIポスト: 無効({ai_cfg_info.get('engine', 'gemini')})"
        )

        theme_names_disp = [str(t.get("name") or "").strip() for t in theme_map.values() if str(t.get("name") or "").strip()]
        theme_names_txt = ", ".join(theme_names_disp) if theme_names_disp else "基本"
        setting_parts = []
        if theme_map:
            setting_parts.append(f"テーマ: {theme_names_txt} ({len(theme_map)}種)")
        setting_parts.append(ai_badge)
        if interval_txt:
            setting_parts.append(f"間隔: {interval_txt}")
        if mode_txt:
            setting_parts.append(f"モード: {mode_txt}")
        if prof_txt:
            setting_parts.append(f"プロファイル: {prof_txt}")
        setting_disp = (" | " + " / ".join(setting_parts)) if setting_parts else ""

        auto_del_cfg = read_auto_delete_settings_from_xlsx(posts_file)
        del_summary = format_auto_delete_summary(auto_del_cfg)
        q_del_cnt = len(load_pending_deletes(os.path.join(BASE_DIR, "chrome_profiles", first_prof)))
        q_suffix = f" | 削除予約待機: {q_del_cnt}件" if q_del_cnt > 0 else ""
        self.lbl_auto_delete_info.config(
            text=f"🗑️ 自動削除設定 (@{first_id}): {del_summary}{q_suffix}",
            fg=("#fda4af" if (auto_del_cfg["fixed"]["enabled"] or auto_del_cfg["ai"]["enabled"]) else "#a1a1aa"),
        )

        self.lbl_posts_info.config(
            text=f"📝 投稿ファイル: {os.path.basename(posts_file)} (固定全 {len(posts)} 件 | 未投稿: {len(unposted)} 件 | 完了: {len(completed)} 件){setting_disp}",
            fg="#38bdf8"
        )
        if not silent:
            self.log(f"[INFO] 投稿ファイル '{os.path.basename(posts_file)}' 読み込み完了: 固定未投稿 {len(unposted)} 件 / {ai_badge} / 自動削除[{del_summary}] / テーマシート({len(theme_map)}種): [{theme_names_txt}]")
            if interval_txt or mode_txt:
                self.log(f"[INFO] [{first_id}] {os.path.basename(posts_file)} から設定を適用: 間隔={interval_txt or 'デフォルト'}, モード={mode_txt}, プロファイル={prof_txt}")

            for i, p_item in enumerate(unposted[:2], 1):
                text_preview = self._extract_post_text(p_item)
                short_txt = (text_preview[:35] + "...") if len(text_preview) > 35 else text_preview
                p_theme = self._extract_theme_name(p_item)
                raw_img = self._extract_raw_image(p_item)
                resolved_img = resolve_image_path(raw_img, text_preview, account_name=first_id, theme_name=p_theme)
                img_info = f"画像: {os.path.basename(resolved_img)}" if resolved_img else "画像なし"
                theme_info = f" | テーマ: {p_theme}" if p_theme else ""
                self.log(f"[INFO] プレビュー#{i}: [ポスト文章] {short_txt}{theme_info} | [{img_info}]")

    def _on_main_account_changed(self, event=None):
        self.load_excel_data()

    def _get_selected_account_record(self, active_accounts=None):
        if active_accounts is None:
            all_accounts = read_excel_records(self.account_config_path) if os.path.exists(self.account_config_path) else []
            active_accounts = []
            for acc in all_accounts:
                acc_id = str(acc.get("アカウントID") or acc.get("アカウント名") or acc.get("アカウント") or "").strip()
                if not acc_id or acc_id.lower() == "nan":
                    continue
                status_val = str(acc.get("有効/無効") or acc.get("有効無効") or acc.get("ステータス") or "").strip()
                if status_val not in ["無効", "停止", "OFF", "off", "0", "false", "停止 (要電話番号認証)"]:
                    active_accounts.append(acc)
            if not active_accounts:
                active_accounts = [
                    acc for acc in all_accounts
                    if str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip() != ""
                ]
        if not active_accounts:
            return None
        cur_sel_norm = str(self.var_selected_main_account.get() or "").strip().lstrip("@").lower()
        if cur_sel_norm:
            for acc in active_accounts:
                aid = str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip().lstrip("@").lower()
                if aid == cur_sel_norm:
                    return acc
        return active_accounts[0]

    def activate_only_selected_account(self):
        """選択中のアカウントだけを『有効』にし、他のアカウントを『無効』にする"""
        if not os.path.exists(self.account_config_path):
            messagebox.showwarning("警告", "アカウント情報.xlsxが見つかりません。")
            return
        sel = self._get_selected_account_record()
        if not sel:
            messagebox.showwarning("警告", "対象のアカウントが見つかりません。")
            return
        clean_id = str(sel.get("アカウントID") or sel.get("アカウント名") or "").strip().lstrip("@")
        if not messagebox.askyesno(
            "選択アカウントのみ有効化",
            f"「アカウント情報.xlsx」上で @{clean_id} のみを『有効』にし、他のアカウントをすべて『無効』にしますか？\n\n"
            "（※行データは削除されません。別PC移行後に取り込んだアカウントだけ動かしたい場合に便利です）"
        ):
            return
        _disable_other_accounts_in_excel(self.account_config_path, [clean_id], log_func=self.log)
        self.var_selected_main_account.set(f"@{clean_id}")
        self.load_excel_data()

    def _find_posts_file(self, account_id):
        clean_id = str(account_id or "").strip().lstrip("@")
        candidates = [
            os.path.join(BASE_DIR, f"{clean_id}.xlsx"),
            os.path.join(BASE_DIR, f"@{clean_id}.xlsx"),
            os.path.join(os.getcwd(), f"{clean_id}.xlsx"),
        ]
        for c in candidates:
            if os.path.exists(c):
                return c
        try:
            for fn in os.listdir(BASE_DIR):
                if fn.lower().endswith(".xlsx") and not fn.startswith("~$") and clean_id.lower() in fn.lower():
                    if not any(k in fn for k in ["アカウント情報", "account_info", "アカウント"]):
                        return os.path.join(BASE_DIR, fn)
        except Exception:
            pass
        fallback_main = os.path.join(BASE_DIR, "threads_main_account.xlsx")
        if os.path.exists(fallback_main):
            try:
                import shutil
                target_dest = os.path.join(BASE_DIR, f"{clean_id}.xlsx")
                shutil.copyfile(fallback_main, target_dest)
                _sync_posts_excel_profile_path(target_dest, clean_id, log_func=self.log)
                return target_dest
            except Exception:
                return fallback_main
        return candidates[0]

    def test_session_id_action(self):
        """アカウント情報.xlsx に記載された sessionid をMetaサーバーと直接照合してテスト"""
        if not os.path.exists(self.account_config_path):
            messagebox.showerror("エラー", f"'{self.account_config_path}' が見つかりません。")
            return
        
        first_acc = self._get_selected_account_record()
        if not first_acc:
            messagebox.showwarning("警告", "アカウント情報.xlsx にアカウントが見つかりません。")
            return
        curr_id = str(first_acc.get("アカウントID") or first_acc.get("アカウント名") or "").strip()
        raw_token = str(first_acc.get("auth_token") or first_acc.get("Authトークン_sessionid") or first_acc.get("sessionid") or "").strip()
        
        if not raw_token or raw_token.startswith("ここに"):
            messagebox.showwarning("セッションID未設定", "アカウント情報.xlsx の「auth_token」列に sessionid を貼り付けてから再度お試しください。")
            return
        
        self.log(f"[INFO] セッションIDをMeta Threadsサーバーと直接照合テスト中...")
        self.btn_test_session.config(state="disabled")

        def _test_worker():
            try:
                is_valid, user_or_err, uid = test_session_id_online(raw_token)
                if is_valid:
                    self.log(f"[SUCCESS] 🎉 セッションID有効確認！アカウント: @{user_or_err} (User ID: {uid})")
                    sync_msg = ""
                    if curr_id != user_or_err:
                        update_account_sessionid(self.account_config_path, user_or_err, raw_token)
                        self.log(f"[INFO] アカウントIDを @{curr_id} から @{user_or_err} へ自動同期しました。")
                        sync_msg = f"\n\nアカウントIDを実アカウント @{user_or_err} に自動同期しました！\n投稿エクセル '{user_or_err}.xlsx' を準備完了しました。"
                        self._find_posts_file(user_or_err)
                    
                    self.root.after(0, lambda: messagebox.showinfo(
                        "セッション有効確認成功",
                        f"✅ セッションIDは正常に動作しています！\n\n"
                        f"・Metaアカウント名: @{user_or_err}\n"
                        f"・ユーザーID: {uid}\n"
                        f"・認証ステータス: ログイン有効{sync_msg}\n\n"
                        "このまま「▶ 自動投稿を開始」をクリックして投稿を実行できます！"
                    ))
                else:
                    self.log(f"[WARN] セッションID検証結果: {user_or_err}")
                    self.root.after(0, lambda: messagebox.showwarning(
                        "認証確認できませんでした",
                        f"セッションIDの検証でエラーが返されました:\n{user_or_err}\n\n"
                        "【確認項目】\n"
                        "1. ブラウザでInstagram/Threadsからログアウトしていないか\n"
                        "2. sessionidの全文字列が正しくコピーされているか"
                    ))
            except Exception as e:
                self.log(f"[ERROR] セッションテストエラー: {e}")
            finally:
                self.root.after(0, lambda: self.btn_test_session.config(state="normal"))
                self.root.after(0, self.load_excel_data)

        threading.Thread(target=_test_worker, daemon=True).start()

    def _extract_post_text(self, post_item):
        for k in ["ポスト文章", "投稿本文", "ツイート文章", "本文", "テキスト", "text"]:
            if k in post_item and post_item[k] is not None and str(post_item[k]).strip() != "":
                return str(post_item[k]).strip()
        return ""

    def _extract_raw_image(self, post_item):
        for k in ["画像ファイルパス", "設定セル", "画像", "画像パス", "image", "image_path"]:
            if k in post_item and post_item[k] is not None and str(post_item[k]).strip() != "":
                return str(post_item[k]).strip()
        return ""

    def _extract_topic_or_community(self, post_item):
        if not isinstance(post_item, dict):
            return ""
        for k in [
            "コミュニティまたはトピック",
            "コミュニティ",
            "トピック",
            "トピックタグ",
            "タグ",
            "topic",
            "community",
            "tag"
        ]:
            if k in post_item and post_item[k] is not None:
                val = str(post_item[k]).strip()
                if val != "" and val.lower() not in ["none", "nan"]:
                    # 数字のみ（IDなどの誤混入）はトピックとして不適格なため完全除外
                    if not re.match(r'^\+?\d+(\.0+)?$', val):
                        return val
        return ""

    def _extract_theme_name(self, post_item):
        if not isinstance(post_item, dict):
            return ""
        for k in ["テーマ", "テーマ名", "theme", "カテゴリ", "カテゴリー"]:
            if k in post_item and post_item[k] is not None:
                val = str(post_item[k]).strip()
                if val and val.lower() not in ["none", "nan"]:
                    return val
        return ""

    def _extract_time_slot(self, post_item):
        if not isinstance(post_item, dict):
            return ""
        for k in ["投稿時間", "投稿時間帯", "投稿時刻", "実行時間", "時間帯", "配信時間帯", "時間枠", "time_slot"]:
            if k in post_item and post_item[k] is not None:
                val = str(post_item[k]).strip()
                if val and val.lower() not in ["none", "nan"]:
                    return val
        return ""

    def _extract_weekdays(self, post_item):
        if not isinstance(post_item, dict):
            return ""
        for k in ["曜日", "対象曜日", "weekdays", "weekday"]:
            if k in post_item and post_item[k] is not None:
                val = str(post_item[k]).strip()
                if val and val.lower() not in ["none", "nan"]:
                    return val
        return ""

    def _extract_delete_after(self, post_item):
        if not isinstance(post_item, dict):
            return ""
        for k in ["削除時間", "自動削除時間", "自動削除", "削除タイマー", "削除まで", "delete_after", "deleteAfter"]:
            if k in post_item and post_item[k] is not None:
                val = str(post_item[k]).strip()
                if val and val.lower() not in ["none", "nan"]:
                    return val
        return ""

    def _is_unposted_item(self, post_item):
        st = str(post_item.get("ステータス", "")).strip()
        if "完了" in st or "投稿済" in st or "削除" in st:
            return False
        if st in ["未投稿", "未", "待機", "pending"]:
            return True
        txt = self._extract_post_text(post_item)
        return (not st or st.lower() in ["none", "nan", "有効"]) and len(txt) > 0

    def select_account_file(self):
        selected = filedialog.askopenfilename(
            title="アカウント設定エクセルを選択",
            filetypes=[("Excel Files", "*.xlsx;*.xls"), ("All Files", "*.*")],
            initialdir=BASE_DIR
        )
        if selected:
            self.account_config_path = selected
            self.load_excel_data()

    def open_account_excel(self):
        if os.path.exists(self.account_config_path):
            os.startfile(self.account_config_path)
        else:
            messagebox.showwarning("警告", f"'{self.account_config_path}' が存在しません。")

    def manual_sync_profiles(self):
        """【手動実行】エクセル記載の全アカウントの5大強制ログアウト対策プロファイルを即時同期"""
        try:
            if not os.path.exists(self.account_config_path):
                messagebox.showwarning("警告", "アカウント情報.xlsxが見つかりません。")
                return
            accounts_data = read_excel_records(self.account_config_path)
            bootstrapped = auto_bootstrap_countermeasure_profiles(accounts_data, log_func=self.log)
            self.load_excel_data()
            messagebox.showinfo(
                "対策プロファイル同期完了",
                f"【5大強制ログアウト対策】\n全アカウントのプロファイル（端末指紋＋Cookie完全永続化）を同期しました！\n\n新規・更新件数: {bootstrapped} 件\n\n※ アプリ起動時にも毎回全自動で同期されます。"
            )
        except Exception as e:
            messagebox.showerror("エラー", f"プロファイル同期エラー: {e}")

    def open_export_account_dialog(self):
        """アカウントごとに account_manifest.json と profile のみを1つのZIPに書き出し"""
        if not os.path.exists(self.account_config_path):
            messagebox.showwarning("警告", "アカウント情報.xlsxが見つかりません。")
            return

        all_accounts = read_excel_records(self.account_config_path)
        valid_records = [
            acc for acc in all_accounts
            if str(acc.get("アカウントID") or acc.get("アカウント名") or acc.get("アカウント") or "").strip() not in ("", "nan", "None")
        ]
        if not valid_records:
            messagebox.showwarning("警告", "書き出し可能なアカウントがアカウント情報.xlsxに見つかりません。")
            return

        dialog = tk.Toplevel(self.root)
        dialog.title("📤 アカウントごとに書き出し（PC間移行用パッケージ）")
        dialog.geometry("680x560")
        dialog.minsize(560, 480)
        dialog.resizable(True, True)
        dialog.configure(bg="#18181b")
        dialog.transient(self.root)
        dialog.grab_set()

        hdr = tk.Frame(dialog, bg="#09090b", padx=16, pady=12)
        hdr.pack(side="top", fill="x")
        tk.Label(hdr, text="📤 アカウント書き出し（account_manifest.json + profile のみ）", font=("Segoe UI", 11, "bold"), fg="#ffffff", bg="#09090b").pack(anchor="w")
        tk.Label(hdr, text="別PCへ移行したいアカウントを選択すると、account_manifest.json と profile のみをZIPに書き出します", font=("Segoe UI", 8), fg="#94a3b8", bg="#09090b").pack(anchor="w", pady=(2, 0))

        # 下部アクションバー＆オプションを先に side="bottom" で固定配置（リストが画面を押し出さないようにする）
        btm = tk.Frame(dialog, bg="#09090b", padx=16, pady=12)
        btm.pack(side="bottom", fill="x")

        opt_frame = tk.Frame(dialog, bg="#18181b", padx=16, pady=6)
        opt_frame.pack(side="bottom", fill="x")

        list_frame = tk.Frame(dialog, bg="#18181b", padx=16, pady=8)
        list_frame.pack(side="top", fill="both", expand=True)

        tk.Label(list_frame, text="書き出すアカウントを選択（チェックを入れたアカウントごとにZIPを作成）:", font=("Segoe UI", 9, "bold"), fg="#e4e4e7", bg="#18181b").pack(anchor="w", pady=(0, 6))

        canvas = tk.Canvas(list_frame, height=180, bg="#0f172a", highlightthickness=1, highlightbackground="#334155")
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=canvas.yview)
        inner_list = tk.Frame(canvas, bg="#0f172a", padx=8, pady=6)
        inner_list.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas_win = canvas.create_window((0, 0), window=inner_list, anchor="nw")
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(canvas_win, width=max(e.width - 4, 420)))
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        def _on_mousewheel(event):
            try:
                canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
            except Exception:
                pass
        canvas.bind("<MouseWheel>", _on_mousewheel)
        inner_list.bind("<MouseWheel>", _on_mousewheel)

        acc_vars = []
        for idx, acc in enumerate(valid_records):
            raw_id, clean_id, prof_name, prof_dir = _resolve_profile_dir_for_account(acc)
            has_ps = os.path.exists(os.path.join(prof_dir, "portable_session.json")) or os.path.exists(os.path.join(prof_dir, "cookies.json"))
            has_tok = len(str(acc.get("auth_token") or acc.get("sessionid") or "").strip()) > 15
            sess_badge = "✅ セッション保存済" if (has_ps or has_tok) else "⚠️ セッション未保存（推奨: 自動抽出ON）"

            var_chk = tk.BooleanVar(value=(idx == 0))
            acc_vars.append((var_chk, acc))
            row_f = tk.Frame(inner_list, bg="#0f172a", pady=3)
            row_f.pack(fill="x", anchor="w")
            chk = tk.Checkbutton(
                row_f,
                text=f"@{clean_id}   [{sess_badge}]",
                variable=var_chk,
                bg="#0f172a", fg="#e2e8f0", selectcolor="#1e293b",
                activebackground="#0f172a", activeforeground="#ffffff",
                font=("Segoe UI", 9), cursor="hand2"
            )
            chk.pack(anchor="w")
            chk.bind("<MouseWheel>", _on_mousewheel)

        btn_sel_row = tk.Frame(opt_frame, bg="#18181b")
        btn_sel_row.pack(fill="x", pady=(0, 6))
        tk.Button(btn_sel_row, text="全選択", bg="#27272a", fg="#ffffff", font=("Segoe UI", 8), padx=8, pady=2, relief="flat", cursor="hand2", command=lambda: [v.set(True) for v, _ in acc_vars]).pack(side="left", padx=(0, 6))
        tk.Button(btn_sel_row, text="全解除", bg="#27272a", fg="#ffffff", font=("Segoe UI", 8), padx=8, pady=2, relief="flat", cursor="hand2", command=lambda: [v.set(False) for v, _ in acc_vars]).pack(side="left")

        var_extract_live = tk.BooleanVar(value=True)
        tk.Checkbutton(
            opt_frame,
            text="🔐 書き出し前にChromeプロファイルから最新Cookie/セッションを自動抽出する（portable_session未作成時）",
            variable=var_extract_live,
            bg="#18181b", fg="#38bdf8", selectcolor="#09090b",
            activebackground="#18181b", activeforeground="#38bdf8",
            font=("Segoe UI", 8, "bold"), cursor="hand2",
            wraplength=620, justify="left"
        ).pack(anchor="w")

        def _do_export():
            selected = [acc for v, acc in acc_vars if v.get()]
            if not selected:
                messagebox.showwarning("未選択", "書き出すアカウントを1つ以上選択してください。", parent=dialog)
                return

            date_tag = datetime.now().strftime("%Y%m%d_%H%M")
            save_targets = []
            if len(selected) == 1:
                _, clean_id, _, _ = _resolve_profile_dir_for_account(selected[0])
                default_name = f"ThreadsAccount_{clean_id}_{date_tag}.zip"
                dest_zip = filedialog.asksaveasfilename(
                    title="アカウント書き出し先を選択",
                    initialdir=BASE_DIR,
                    initialfile=default_name,
                    defaultextension=".zip",
                    filetypes=[("ZIP Archive", "*.zip")],
                    parent=dialog
                )
                if not dest_zip:
                    return
                save_targets.append((selected[0], dest_zip))
            else:
                dest_dir = filedialog.askdirectory(
                    title=f"{len(selected)}アカウント分のZIP保存先フォルダを選択",
                    initialdir=BASE_DIR,
                    parent=dialog
                )
                if not dest_dir:
                    return
                for acc in selected:
                    _, clean_id, _, _ = _resolve_profile_dir_for_account(acc)
                    save_targets.append((acc, os.path.join(dest_dir, f"ThreadsAccount_{clean_id}_{date_tag}.zip")))

            extract_needed = var_extract_live.get()
            dialog.destroy()

            def _export_worker():
                exported_msgs = []
                for acc, zpath in save_targets:
                    raw_id, clean_id, prof_name, prof_dir = _resolve_profile_dir_for_account(acc)
                    p_json = os.path.join(prof_dir, "portable_session.json")
                    has_ps_now = os.path.exists(p_json) and os.path.getsize(p_json) > 10
                    if extract_needed and not has_ps_now and os.path.exists(prof_dir):
                        try:
                            from playwright.sync_api import sync_playwright
                            self.log(f"[*] [@{clean_id}] Chromeプロファイルから最新セッションCookieを抽出中...")
                            with sync_playwright() as p:
                                ctx = safe_launch_persistent_context(p, prof_dir, headless=True, log_func=self.log)
                                try:
                                    pg = ctx.pages[0] if ctx.pages else ctx.new_page()
                                    pg.goto("https://www.threads.net/", wait_until="domcontentloaded", timeout=20000)
                                    time.sleep(1.5)
                                except Exception:
                                    pass
                                save_portable_session_file(ctx, prof_dir, raw_id, log_func=self.log)
                                save_context_cookies_to_excel(ctx, self.account_config_path, raw_id, log_func=self.log)
                                try:
                                    ctx.close()
                                except Exception:
                                    pass
                        except Exception as ex_ext:
                            self.log(f"[WARN] [@{clean_id}] セッション事前抽出スキップ: {ex_ext}")

                    ok, info = export_account_package(acc, zpath, base_dir=BASE_DIR, log_func=self.log)
                    if ok:
                        kb = max(1, int(info["zip_size"] / 1024))
                        sess_txt = f"セッション済(Cookie:{info['cookie_count']}件)" if info["has_session"] else "セッション未取得"
                        msg = f"@{clean_id}: {os.path.basename(zpath)} ({kb}KB / {sess_txt} / profile:{info['profile_files']}件)"
                        exported_msgs.append(msg)
                        self.log(f"[SUCCESS] 📤 アカウント書き出し完了 -> {msg}")
                    else:
                        self.log(f"[ERROR] 📤 @{clean_id} 書き出し失敗: {info.get('error')}")

                if exported_msgs:
                    summary = "\n".join(exported_msgs)
                    self.root.after(0, lambda: messagebox.showinfo(
                        "アカウント書き出し完了",
                        f"以下のアカウント（account_manifest.json + profile）をZIPに書き出しました！\n別PCでは「📥 アカウント取り込み」から読み込んでください。\n\n{summary}"
                    ))

            threading.Thread(target=_export_worker, daemon=True).start()

        tk.Button(btm, text="📤 選択アカウントを書き出し (.zip)", font=("Segoe UI", 10, "bold"), bg="#0369a1", fg="#ffffff", padx=14, pady=6, relief="flat", cursor="hand2", command=_do_export).pack(side="left")
        tk.Button(btm, text="キャンセル", font=("Segoe UI", 9), bg="#27272a", fg="#ffffff", padx=12, pady=6, relief="flat", cursor="hand2", command=dialog.destroy).pack(side="right")

    def open_import_account_dialog(self):
        """書き出したアカウントパッケージ(.zip)から account_manifest.json と profile のみを取り込み復元"""
        zip_paths = filedialog.askopenfilenames(
            title="取り込むアカウント書き出しファイル (.zip) を選択（複数可）",
            initialdir=BASE_DIR,
            filetypes=[("Account Package ZIP", "*.zip"), ("All Files", "*.*")]
        )
        if not zip_paths:
            return

        previews = []
        invalid_files = []
        for zp in zip_paths:
            man = inspect_account_package(zp)
            if not man:
                invalid_files.append(os.path.basename(zp))
            else:
                previews.append((zp, man))

        if invalid_files and not previews:
            messagebox.showerror("エラー", f"アカウント書き出しZIPではないファイルが選択されました:\n" + "\n".join(invalid_files))
            return

        preview_lines = []
        for _, man in previews:
            cid = man.get("clean_id") or man.get("account_id")
            sess_txt = "セッション有(PC間再バインド対応)" if man.get("has_portable_session") else "セッションなし"
            preview_lines.append(f"• @{cid} （{sess_txt}）")

        confirm_msg = "以下のアカウントを取り込みますか？\n\n" + "\n".join(preview_lines)
        confirm_msg += "\n\n※ account_manifest.json と profile のみを取り込み、アカウント情報.xlsx とログインセッションを自動復元します。"
        if not messagebox.askyesno("アカウント取り込み確認", confirm_msg):
            return

        results = []
        imported_cids = []
        for zp, _ in previews:
            ok, info = import_account_package(
                zp,
                base_dir=BASE_DIR,
                account_config_path=self.account_config_path,
                log_func=self.log
            )
            if ok:
                cid = info.get("clean_id")
                if cid:
                    imported_cids.append(cid)
                sess_label = "セッション復元準備OK" if info.get("has_portable_session") else "セッションなし"
                line = f"@{cid}: {sess_label} / profile:{info.get('profile_files', 0)}件"
                results.append(line)
                self.log(f"[SUCCESS] 📥 アカウント取り込み完了 -> {line}")
            else:
                self.log(f"[ERROR] 📥 取り込み失敗 ({os.path.basename(zp)}): {info.get('error')}")

        if imported_cids:
            self.var_selected_main_account.set(f"@{imported_cids[-1]}")
            try:
                all_after = read_excel_records(self.account_config_path)
                imported_lower = {c.lower() for c in imported_cids}
                other_enabled = []
                for a in all_after:
                    aid = str(a.get("アカウントID") or a.get("アカウント名") or "").strip().lstrip("@")
                    st = str(a.get("有効/無効") or a.get("有効無効") or a.get("ステータス") or "").strip()
                    if aid and aid.lower() not in imported_lower and st not in ["無効", "停止", "OFF", "off", "0", "false", "停止 (要電話番号認証)"]:
                        other_enabled.append(aid)
                if other_enabled:
                    keep_disp = ", ".join([f"@{c}" for c in imported_cids])
                    other_disp = ", ".join([f"@{o}" for o in other_enabled[:5]]) + (" 等" if len(other_enabled) > 5 else "")
                    if messagebox.askyesno(
                        "他アカウントの無効化確認",
                        f"「アカウント情報.xlsx」に他の既存アカウント（{other_disp}）が『有効』として残っています。\n\n"
                        f"今回取り込んだアカウント（{keep_disp}）だけを起動・投稿対象にするため、他のアカウントを『無効』にしますか？\n"
                        "（※「はい」を選ぶと別アカウントのプロファイルが誤って起動するのを防げます）"
                    ):
                        _disable_other_accounts_in_excel(self.account_config_path, imported_cids, log_func=self.log)
            except Exception:
                pass

        self.load_excel_data()
        if results:
            messagebox.showinfo(
                "アカウント取り込み完了",
                "アカウント（account_manifest.json + profile）の取り込みが完了しました！\nそのまま「⚡ セッションテスト」または「▶ 自動投稿を開始」を実行できます。\n\n" + "\n".join(results)
            )

    def open_bulk_post_manager(self):
        """【EXE対応】アカウント・テーマ選択、既存ツイートの全件削除、新規100件一括登録GUIダイアログ"""
        all_accounts = read_excel_records(self.account_config_path)
        valid_accounts = [
            str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip().lstrip("@")
            for acc in all_accounts
            if str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip() != ""
        ]
        if not valid_accounts:
            messagebox.showwarning("警告", "アカウント情報.xlsx に有効なアカウントが見つかりません。")
            return

        sel_rec = self._get_selected_account_record()
        default_acc = str(sel_rec.get("アカウントID") or sel_rec.get("アカウント名") or "").strip().lstrip("@") if sel_rec else valid_accounts[0]
        if default_acc not in valid_accounts:
            default_acc = valid_accounts[0]

        dialog = tk.Toplevel(self.root)
        dialog.title("【EXE投稿管理】アカウント・テーマ別 投稿一括追加 & 削除")
        dialog.geometry("820x740")
        dialog.minsize(680, 580)
        dialog.resizable(True, True)
        dialog.configure(bg="#18181b")
        dialog.transient(self.root)
        dialog.grab_set()

        hdr = tk.Frame(dialog, bg="#09090b", padx=16, pady=12)
        hdr.pack(side="top", fill="x")
        tk.Label(hdr, text="📋 投稿一括管理 & テーマ別100件一括登録", font=("Segoe UI", 12, "bold"), fg="#ffffff", bg="#09090b").pack(side="left")

        btm_bar = tk.Frame(dialog, bg="#09090b", padx=16, pady=10)
        btm_bar.pack(side="bottom", fill="x")

        opt_frame = tk.Frame(dialog, bg="#18181b", padx=16, pady=6)
        opt_frame.pack(side="bottom", fill="x")

        opt_frame2 = tk.Frame(dialog, bg="#18181b", padx=16, pady=4)
        opt_frame2.pack(side="bottom", fill="x")

        sel_frame = tk.Frame(dialog, bg="#18181b", padx=16, pady=8)
        sel_frame.pack(side="top", fill="x")
        tk.Label(sel_frame, text="対象アカウント:", font=("Segoe UI", 9, "bold"), fg="#a1a1aa", bg="#18181b").pack(side="left")

        var_selected_acc = tk.StringVar(value=default_acc)
        cmb_acc = ttk.Combobox(sel_frame, textvariable=var_selected_acc, values=valid_accounts, state="readonly", width=18)
        cmb_acc.pack(side="left", padx=8)

        lbl_post_count = tk.Label(sel_frame, text="読込中...", font=("Segoe UI", 9), fg="#38bdf8", bg="#18181b")
        lbl_post_count.pack(side="left", padx=8)

        act_frame = tk.Frame(dialog, bg="#18181b", padx=16, pady=4)
        act_frame.pack(side="top", fill="x")

        var_theme_val = tk.StringVar(value="基本")
        var_slot_val = tk.StringVar(value="")
        var_weekdays_val = tk.StringVar(value="")
        var_interval_val = tk.StringVar(value="120〜360分")
        var_mode_val = tk.StringVar(value="1: ランダム")
        cmb_theme = ttk.Combobox(opt_frame2, textvariable=var_theme_val, values=["基本"], width=12)

        def refresh_count(*args):
            acc_id = var_selected_acc.get().strip()
            p_file = self._find_posts_file(acc_id)
            if p_file and os.path.exists(p_file):
                records = read_excel_records(p_file)
                unposted = len([r for r in records if self._is_unposted_item(r)])
                t_map = read_theme_settings_from_xlsx(p_file)
                t_names = [t["name"] for t in t_map.values()] or ["基本"]
                cmb_theme["values"] = t_names
                if var_theme_val.get().strip() not in t_names:
                    var_theme_val.set(t_names[0])
                lbl_post_count.config(text=f"登録数: {len(records)} 件 (未投稿: {unposted} 件 / テーマ: {len(t_map)}種)")
            else:
                lbl_post_count.config(text="ファイル未検出（保存時に自動作成）")
                cmb_theme["values"] = ["基本"]

        def delete_all_posts():
            acc_id = var_selected_acc.get().strip()
            p_file = self._find_posts_file(acc_id)
            if not p_file or not os.path.exists(p_file):
                messagebox.showwarning("エラー", f"'{acc_id}.xlsx' が見つかりません。")
                return
            if not messagebox.askyesno("全件削除の確認", f"@{acc_id} の全テーマシート内の投稿データを全件削除しますか？\n\n（※各シート上部の実行時間/曜日/間隔/モード設定・色は安全に保持されます）"):
                return
            try:
                wb = openpyxl.load_workbook(p_file)
                changed_any = False
                for sname in wb.sheetnames:
                    if _is_system_sheet_name(sname, wb[sname]):
                        continue
                    ws_t = wb[sname]
                    hdr_idx = _find_post_header_row_in_sheet(list(ws_t.iter_rows(values_only=True))) or 1
                    max_r = ws_t.max_row
                    if max_r > hdr_idx:
                        ws_t.delete_rows(hdr_idx + 1, max_r - hdr_idx)
                        style_theme_worksheet(ws_t)
                        changed_any = True
                if changed_any:
                    wb.save(p_file)
                wb.close()
                refresh_count()
                self.load_excel_data()
                self.log(f"[WARN] 🗑️ @{acc_id} の既存ツイートを全テーマシートから全件削除しました。")
                messagebox.showinfo("完了", f"@{acc_id} のツイートを全件削除しました。")
            except Exception as ex:
                messagebox.showerror("エラー", f"削除失敗: {ex}")

        btn_del = tk.Button(act_frame, text="🗑️ 選択アカウントの全ツイートを削除", bg="#7f1d1d", fg="#fca5a5", font=("Segoe UI", 9, "bold"), padx=10, pady=4, relief="flat", cursor="hand2", command=delete_all_posts)
        btn_del.pack(side="left")

        def insert_100_samples():
            topics = ["信太山新地", "大阪求人", "高収入バイト", "ナイトワーク安心ナビ"]
            hooks = [
                "【完全保証】安心して働ける環境を徹底紹介！",
                "高収入とプライバシー保護を両立できる働き方ガイド✨",
                "未経験から始めるための面接・体験入社Q&Aまとめ🍙",
                "シフトの自由度と給与システムを徹底比較！",
                "寮完備・即日入居サポートありの人気店舗特集🏢",
                "働きやすい環境づくりとスタッフのサポート体制について🍵",
                "短期集中・週末のみでもOK！自分に合ったワークスタイル見学🌿",
                "よくある質問と安心ルールの徹底解説まとめ💡"
            ]
            urls = [
                "https://osaka-shinodayamashinchivip.pages.dev/blog/osaka-shinodayama-high-guarantee-guide",
                "https://osaka-shinodayamashinchivip.pages.dev/blog/shinodayamashinchi-salary-system",
                "https://osaka-shinodayamashinchivip.pages.dev/blog/shinodayamashinchi-privacy-guide",
                "https://osaka-shinodayamashinchivip.pages.dev/blog/shinodayamashinchi-housing-support"
            ]
            samples = []
            for i in range(1, 101):
                t = topics[(i - 1) % len(topics)]
                h = hooks[(i - 1) % len(hooks)]
                u = urls[(i - 1) % len(urls)]
                samples.append(f"{t} #{i}\n{h}\n{u}")
            txt_box.delete("1.0", "end")
            txt_box.insert("1.0", "\n\n".join(samples))
            update_item_count()

        btn_sample = tk.Button(act_frame, text="✨ 100件サンプル自動生成", bg="#374151", fg="#fde047", font=("Segoe UI", 9), padx=10, pady=4, relief="flat", cursor="hand2", command=insert_100_samples)
        btn_sample.pack(side="right")

        mid_frame = tk.Frame(dialog, bg="#18181b", padx=16, pady=6)
        mid_frame.pack(side="top", fill="both", expand=True)
        lbl_info = tk.Label(mid_frame, text="投稿文章貼り付け (空行または改行区切りで1ポストずつ自動認識・100件以上対応):", font=("Segoe UI", 9, "bold"), fg="#e4e4e7", bg="#18181b")
        lbl_info.pack(anchor="w", pady=(0, 4))

        lbl_detect = tk.Label(mid_frame, text="検出件数: 0 件", font=("Segoe UI", 9, "bold"), fg="#34d399", bg="#18181b")
        lbl_detect.pack(anchor="e", pady=(0, 2))

        txt_box = scrolledtext.ScrolledText(mid_frame, wrap="word", bg="#09090b", fg="#f4f4f5", font=("Consolas", 9), relief="solid", bd=1)
        txt_box.pack(fill="both", expand=True)

        def update_item_count(event=None):
            raw = txt_box.get("1.0", "end").strip()
            if not raw:
                lbl_detect.config(text="検出件数: 0 件")
                return []
            pattern = chr(10) + r"\s*" + chr(10)
            parts = [p.strip() for p in re.split(pattern, raw) if p.strip()]
            if len(parts) <= 1 and chr(10) in raw:
                lines_list = [l.strip() for l in raw.split(chr(10)) if l.strip()]
                if len(lines_list) > 5:
                    parts = lines_list
            lbl_detect.config(text=f"検出件数: {len(parts)} 件")
            return parts
        txt_box.bind("<KeyRelease>", update_item_count)

        tk.Label(opt_frame2, text="テーマ(新規可):", font=("Segoe UI", 9, "bold"), fg="#f472b6", bg="#18181b").pack(side="left")
        cmb_theme.pack(side="left", padx=(4, 6))
        tk.Label(opt_frame2, text="実行時間:", font=("Segoe UI", 9), fg="#a1a1aa", bg="#18181b").pack(side="left")
        entry_slot = tk.Entry(opt_frame2, textvariable=var_slot_val, bg="#27272a", fg="#ffffff", font=("Segoe UI", 9), width=10, relief="flat")
        entry_slot.pack(side="left", padx=(3, 6))
        tk.Label(opt_frame2, text="曜日:", font=("Segoe UI", 9), fg="#a1a1aa", bg="#18181b").pack(side="left")
        entry_wd = tk.Entry(opt_frame2, textvariable=var_weekdays_val, bg="#27272a", fg="#ffffff", font=("Segoe UI", 9), width=8, relief="flat")
        entry_wd.pack(side="left", padx=(3, 6))
        tk.Label(opt_frame2, text="間隔:", font=("Segoe UI", 9), fg="#a1a1aa", bg="#18181b").pack(side="left")
        entry_iv = tk.Entry(opt_frame2, textvariable=var_interval_val, bg="#27272a", fg="#ffffff", font=("Segoe UI", 9), width=10, relief="flat")
        entry_iv.pack(side="left", padx=(3, 6))
        tk.Label(opt_frame2, text="モード:", font=("Segoe UI", 9), fg="#a1a1aa", bg="#18181b").pack(side="left")
        ttk.Combobox(opt_frame2, textvariable=var_mode_val, values=["1: ランダム", "0: 上から順"], state="readonly", width=11).pack(side="left", padx=(3, 0))

        tk.Label(opt_frame, text="トピック(ポスト毎指定):", font=("Segoe UI", 9), fg="#a1a1aa", bg="#18181b").pack(side="left")
        entry_topic = tk.Entry(opt_frame, bg="#27272a", fg="#ffffff", font=("Segoe UI", 9), width=14, relief="flat")
        entry_topic.insert(0, "信太山新地")
        entry_topic.pack(side="left", padx=(4, 12))

        tk.Label(opt_frame, text="画像添付:", font=("Segoe UI", 9), fg="#a1a1aa", bg="#18181b").pack(side="left")
        var_img_opt = tk.StringVar(value="テーマフォルダ自動ローテ")
        cmb_img = ttk.Combobox(opt_frame, textvariable=var_img_opt, values=["テーマフォルダ自動ローテ", "alternate", "image.png", "image2.png", "none"], state="readonly", width=22)
        cmb_img.pack(side="left", padx=(4, 12))

        var_replace_existing = tk.BooleanVar(value=False)
        chk_repl = tk.Checkbutton(opt_frame, text="選択テーマシートの既存投稿を入れ替え", variable=var_replace_existing, bg="#18181b", fg="#fb7185", selectcolor="#09090b", font=("Segoe UI", 9), cursor="hand2")
        chk_repl.pack(side="left")

        var_selected_acc.trace_add("write", refresh_count)
        refresh_count()

        def save_and_apply():
            items = update_item_count()
            if not items:
                messagebox.showwarning("警告", "投稿文章が入力されていません。")
                return
            acc_id = var_selected_acc.get().strip()
            p_file = self._find_posts_file(acc_id)
            if not p_file:
                p_file = os.path.join(BASE_DIR, f"{acc_id}.xlsx")
            try:
                theme_name = var_theme_val.get().strip() or "基本"
                slot_val = var_slot_val.get().strip()
                wd_val = var_weekdays_val.get().strip()
                iv_val = var_interval_val.get().strip() or "120〜360分"
                mode_val = var_mode_val.get().strip() or "1: ランダム"
                topic_val = entry_topic.get().strip()

                existing_themes = read_theme_settings_from_xlsx(p_file) if os.path.exists(p_file) else {}
                if _normalize_theme_key(theme_name) not in existing_themes:
                    upsert_theme_setting_in_xlsx(
                        p_file, acc_id, theme_name,
                        time_slot=(slot_val or "0:00-0:00"),
                        weekdays=(wd_val or "毎日"),
                        interval=iv_val,
                        post_mode=mode_val,
                        status="有効", memo="一括登録から追加"
                    )
                else:
                    get_account_images_dir(acc_id, create=True, theme_name=theme_name)

                wb = ensure_account_workbook(p_file, acc_id)
                post_sheet = _find_theme_sheet_in_wb(wb, theme_name=theme_name, create_if_missing=True)
                hdr_idx, col_map = _resolve_post_sheet_col_map(post_sheet, require_theme_col=_is_legacy_flat_post_sheet_name(post_sheet.title))

                if var_replace_existing.get():
                    max_r = post_sheet.max_row
                    if max_r > hdr_idx:
                        post_sheet.delete_rows(hdr_idx + 1, max_r - hdr_idx)
                    start_id = 1
                else:
                    next_empty = _find_next_empty_post_row(post_sheet, hdr_idx, col_map)
                    max_id = 0
                    if "id" in col_map:
                        for rr in range(hdr_idx + 1, next_empty):
                            try:
                                iv = int(str(post_sheet.cell(row=rr, column=col_map["id"]).value or "0").strip())
                                if iv > max_id:
                                    max_id = iv
                            except Exception:
                                pass
                    start_id = max(max_id + 1, next_empty - hdr_idx)

                theme_dir = get_account_images_dir(acc_id, create=True, theme_name=theme_name)
                theme_imgs = []
                if os.path.isdir(theme_dir):
                    theme_imgs = sorted([
                        fn for fn in os.listdir(theme_dir)
                        if fn.lower().endswith((".png", ".jpg", ".jpeg", ".webp", ".gif")) and os.path.isfile(os.path.join(theme_dir, fn))
                    ])

                img_rule = var_img_opt.get()
                next_write_row = 1 if var_replace_existing.get() else _find_next_empty_post_row(post_sheet, hdr_idx, col_map)
                if var_replace_existing.get():
                    next_write_row = hdr_idx + 1
                for offset, text_item in enumerate(items):
                    idx = start_id + offset
                    if img_rule == "テーマフォルダ自動ローテ":
                        img_val = theme_imgs[offset % len(theme_imgs)] if theme_imgs else ""
                    elif img_rule == "alternate":
                        img_val = "image.png" if idx % 2 == 1 else "image2.png"
                    elif img_rule in ["image.png", "image2.png"]:
                        img_val = img_rule
                    else:
                        img_val = ""

                    new_row = next_write_row + offset
                    if "id" in col_map:
                        post_sheet.cell(row=new_row, column=col_map["id"]).value = idx
                    if "theme" in col_map:
                        post_sheet.cell(row=new_row, column=col_map["theme"]).value = theme_name
                    if "text" in col_map:
                        post_sheet.cell(row=new_row, column=col_map["text"]).value = text_item
                    if "topic" in col_map:
                        post_sheet.cell(row=new_row, column=col_map["topic"]).value = topic_val
                    if "image" in col_map:
                        post_sheet.cell(row=new_row, column=col_map["image"]).value = img_val
                    if "time_slot" in col_map:
                        post_sheet.cell(row=new_row, column=col_map["time_slot"]).value = slot_val
                    if "weekdays" in col_map:
                        post_sheet.cell(row=new_row, column=col_map["weekdays"]).value = wd_val
                    if "status" in col_map:
                        post_sheet.cell(row=new_row, column=col_map["status"]).value = "未投稿"

                style_theme_worksheet(post_sheet)
                wb.save(p_file)
                wb.close()
                self.load_excel_data()
                self.log(f"[SUCCESS] 🚀 @{acc_id} [シート:{post_sheet.title}] に新規 {len(items)} 件のポストを一括登録しました！")
                messagebox.showinfo("保存完了", f"@{acc_id}（テーマシート: {post_sheet.title}）に {len(items)} 件のポストを登録しました！\n画像保存先フォルダ: images/{acc_id}/{sanitize_theme_folder_name(theme_name)}/")
                dialog.destroy()
            except Exception as e:
                messagebox.showerror("保存エラー", f"Excelの書き込みに失敗しました: {e}")

        btn_save = tk.Button(btm_bar, text="💾 選択アカウントのExcelに一括保存して即座に反映", bg="#10b981", fg="#ffffff", font=("Segoe UI", 10, "bold"), padx=16, pady=6, relief="flat", cursor="hand2", command=save_and_apply)
        btn_save.pack(side="right")
        tk.Button(btm_bar, text="閉じる", bg="#27272a", fg="#ffffff", font=("Segoe UI", 9), padx=12, pady=6, relief="flat", cursor="hand2", command=dialog.destroy).pack(side="right", padx=8)

    def open_account_design_generator(self):
        """アカウント設計（<アカウント名>.xlsx「アカウント設計」シート）から投稿文＆画像を完全無料で一括自動生成"""
        all_accounts = read_excel_records(self.account_config_path)
        valid_accounts = [
            str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip().lstrip("@")
            for acc in all_accounts
            if str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip() != ""
        ]
        if not valid_accounts:
            messagebox.showwarning("警告", "アカウント情報.xlsx に有効なアカウントが見つかりません。")
            return

        sel_rec = self._get_selected_account_record()
        default_acc = str(sel_rec.get("アカウントID") or sel_rec.get("アカウント名") or "").strip().lstrip("@") if sel_rec else valid_accounts[0]
        if default_acc not in valid_accounts:
            default_acc = valid_accounts[0]

        dialog = tk.Toplevel(self.root)
        dialog.title("✨ アカウント設計 × テーマ別投稿文＆Pillow画像 一括自動生成（完全無料・API不要）")
        dialog.geometry("1060x780")
        dialog.minsize(820, 620)
        dialog.resizable(True, True)
        dialog.configure(bg="#18181b")
        dialog.transient(self.root)
        dialog.grab_set()

        hdr = tk.Frame(dialog, bg="#09090b", padx=16, pady=10)
        hdr.pack(side="top", fill="x")
        tk.Label(
            hdr,
            text="✨ アカウント設計 → テーマ別投稿文章＋PNG画像 一括自動生成",
            font=("Segoe UI", 12, "bold"),
            fg="#ffffff",
            bg="#09090b",
        ).pack(side="left")
        tk.Label(
            hdr,
            text="APIキー不要 · Windows標準日本語フォント＋Pillow直接書き出し",
            font=("Segoe UI", 9),
            fg="#34d399",
            bg="#09090b",
        ).pack(side="right")

        top_bar = tk.Frame(dialog, bg="#18181b", padx=16, pady=8)
        top_bar.pack(side="top", fill="x")

        tk.Label(top_bar, text="対象アカウント:", font=("Segoe UI", 9, "bold"), fg="#d4d4d8", bg="#18181b").pack(side="left")
        var_acc = tk.StringVar(value=default_acc)
        cmb_acc = ttk.Combobox(top_bar, textvariable=var_acc, values=valid_accounts, state="readonly", width=14)
        cmb_acc.pack(side="left", padx=(4, 8))

        tk.Label(top_bar, text="保存シート(テーマ):", font=("Segoe UI", 9, "bold"), fg="#f472b6", bg="#18181b").pack(side="left")
        var_gen_theme = tk.StringVar(value="基本")
        cmb_gen_theme = ttk.Combobox(top_bar, textvariable=var_gen_theme, values=["基本"], width=10)
        cmb_gen_theme.pack(side="left", padx=(4, 6))

        tk.Label(top_bar, text="実行時間:", font=("Segoe UI", 9), fg="#a1a1aa", bg="#18181b").pack(side="left")
        var_gen_slot = tk.StringVar(value="0:00-0:00")
        tk.Entry(top_bar, textvariable=var_gen_slot, bg="#27272a", fg="#ffffff", font=("Segoe UI", 9), width=10, relief="flat").pack(side="left", padx=(3, 6))

        tk.Label(top_bar, text="曜日:", font=("Segoe UI", 9), fg="#a1a1aa", bg="#18181b").pack(side="left")
        var_gen_weekdays = tk.StringVar(value="毎日")
        tk.Entry(top_bar, textvariable=var_gen_weekdays, bg="#27272a", fg="#ffffff", font=("Segoe UI", 9), width=7, relief="flat").pack(side="left", padx=(3, 6))

        tk.Label(top_bar, text="間隔:", font=("Segoe UI", 9), fg="#a1a1aa", bg="#18181b").pack(side="left")
        var_gen_interval = tk.StringVar(value="120〜360分")
        tk.Entry(top_bar, textvariable=var_gen_interval, bg="#27272a", fg="#ffffff", font=("Segoe UI", 9), width=9, relief="flat").pack(side="left", padx=(3, 6))

        tk.Label(top_bar, text="モード:", font=("Segoe UI", 9), fg="#a1a1aa", bg="#18181b").pack(side="left")
        var_gen_mode = tk.StringVar(value="1: ランダム")
        ttk.Combobox(top_bar, textvariable=var_gen_mode, values=["1: ランダム", "0: 上から順"], state="readonly", width=10).pack(side="left", padx=(3, 6))

        tk.Label(top_bar, text="プリセット:", font=("Segoe UI", 9), fg="#a1a1aa", bg="#18181b").pack(side="left")
        var_preset = tk.StringVar(value="飛田新地・風景×求人案内")
        cmb_preset = ttk.Combobox(top_bar, textvariable=var_preset, values=list(_DESIGN_PRESETS_PY.keys()), state="readonly", width=16)
        cmb_preset.pack(side="left", padx=(4, 4))

        body = tk.Frame(dialog, bg="#18181b", padx=16, pady=4)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=6)
        body.columnconfigure(1, weight=5)
        body.rowconfigure(0, weight=1)

        # Left Form (Scrollable)
        left_wrap = tk.Frame(body, bg="#18181b")
        left_wrap.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        canvas_scroll = tk.Canvas(left_wrap, bg="#18181b", highlightthickness=0)
        v_scroll = ttk.Scrollbar(left_wrap, orient="vertical", command=canvas_scroll.yview)
        form_frame = tk.Frame(canvas_scroll, bg="#18181b")
        form_frame.bind("<Configure>", lambda _e: canvas_scroll.configure(scrollregion=canvas_scroll.bbox("all")))
        canvas_scroll.create_window((0, 0), window=form_frame, anchor="nw")
        canvas_scroll.configure(yscrollcommand=v_scroll.set)
        canvas_scroll.pack(side="left", fill="both", expand=True)
        v_scroll.pack(side="right", fill="y")

        def _mk_entry(parent, label_txt, width=44):
            f = tk.Frame(parent, bg="#18181b", pady=3)
            f.pack(fill="x", padx=4)
            tk.Label(f, text=label_txt, font=("Segoe UI", 9, "bold"), fg="#a1a1aa", bg="#18181b", anchor="w").pack(fill="x")
            ent = tk.Entry(f, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), width=width, relief="solid", bd=1)
            ent.pack(fill="x", pady=(2, 0), ipady=3)
            return ent

        ent_genre = _mk_entry(form_frame, "ジャンル・発信テーマ:")
        ent_topic = _mk_entry(form_frame, "トピック（生成ポスト行のコミュニティ/トピック列へ設定）:")
        ent_target = _mk_entry(form_frame, "ターゲット層:")

        f_tone = tk.Frame(form_frame, bg="#18181b", pady=3)
        f_tone.pack(fill="x", padx=4)
        tk.Label(f_tone, text="アカウント口調:", font=("Segoe UI", 9, "bold"), fg="#a1a1aa", bg="#18181b", anchor="w").pack(fill="x")
        var_tone = tk.StringVar(value="丁寧・誠実")
        cmb_tone = ttk.Combobox(f_tone, textvariable=var_tone, values=["丁寧・誠実", "フレンドリー", "プロ解説", "共感スタイル"], state="readonly")
        cmb_tone.pack(fill="x", pady=(2, 0))

        ent_pain = _mk_entry(form_frame, "読者の悩み・不安:")

        f_ben = tk.Frame(form_frame, bg="#18181b", pady=3)
        f_ben.pack(fill="x", padx=4)
        tk.Label(f_ben, text="強み・ポイント（1行1項目 · 図解/チェックリスト項目に反映）:", font=("Segoe UI", 9, "bold"), fg="#a1a1aa", bg="#18181b", anchor="w").pack(fill="x")
        txt_benefits = tk.Text(f_ben, height=4, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), relief="solid", bd=1)
        txt_benefits.pack(fill="x", pady=(2, 0))

        ent_cta = _mk_entry(form_frame, "誘導文（CTA・結び）:")
        ent_url = _mk_entry(form_frame, "誘導URL（任意）:")
        ent_headline_ov = _mk_entry(form_frame, "テスト用キャッチコピー上書き（空欄なら自動生成）:")

        # Image Generation Options
        img_opt_box = tk.Frame(form_frame, bg="#09090b", padx=10, pady=8, highlightbackground="#27272a", highlightthickness=1)
        img_opt_box.pack(fill="x", padx=4, pady=(8, 4))
        tk.Label(img_opt_box, text="画像自動生成オプション (Pillow)", font=("Segoe UI", 9, "bold"), fg="#34d399", bg="#09090b", anchor="w").pack(fill="x")

        row_style = tk.Frame(img_opt_box, bg="#09090b", pady=4)
        row_style.pack(fill="x")
        var_gen_imgs = tk.BooleanVar(value=True)
        tk.Checkbutton(row_style, text="PNG画像も同時生成", variable=var_gen_imgs, bg="#09090b", fg="#ffffff", selectcolor="#18181b", font=("Segoe UI", 9)).pack(side="left")

        var_img_style = tk.StringVar(value="自動おまかせ（設計に合わせて最適化）")
        cmb_img_style = ttk.Combobox(
            row_style,
            textvariable=var_img_style,
            values=[
                "自動おまかせ（設計に合わせて最適化）",
                "雑誌エディトリアル風",
                "吹き出し会話SNS風",
                "ネオン夜風",
                "ステップ図解",
                "Q&A神回答カード",
                "背景写真＋自動文字入れ",
                "SNS図解カード",
                "保存用チェックリスト",
                "全テンプレートミックス",
            ],
            state="readonly",
            width=30,
        )
        cmb_img_style.pack(side="right")

        row_size = tk.Frame(img_opt_box, bg="#09090b", pady=3)
        row_size.pack(fill="x")
        tk.Label(row_size, text="サイズ / 配色:", fg="#a1a1aa", bg="#09090b", font=("Segoe UI", 9)).pack(side="left")
        var_aspect = tk.StringVar(value="1:1")
        cmb_aspect = ttk.Combobox(row_size, textvariable=var_aspect, values=["1:1", "4:5"], state="readonly", width=5)
        cmb_aspect.pack(side="left", padx=4)
        var_palette = tk.StringVar(value="提灯アンバー×黒")
        cmb_palette = ttk.Combobox(row_size, textvariable=var_palette, values=list(_PIL_PALETTES.keys()), state="readonly", width=16)
        cmb_palette.pack(side="left", padx=4)
        var_scrim_label = tk.StringVar(value="標準48%")
        cmb_scrim = ttk.Combobox(row_size, textvariable=var_scrim_label, values=["薄め30%", "標準48%", "濃いめ65%"], state="readonly", width=9)
        cmb_scrim.pack(side="right")

        row_bg = tk.Frame(img_opt_box, bg="#09090b", pady=4)
        row_bg.pack(fill="x")
        var_bg_dir = tk.StringVar(value=get_account_images_dir(valid_accounts[0], create=True))
        tk.Label(row_bg, text="背景フォルダ:", fg="#a1a1aa", bg="#09090b", font=("Segoe UI", 9)).pack(side="left")
        ent_bg_dir = tk.Entry(row_bg, textvariable=var_bg_dir, bg="#18181b", fg="#e4e4e7", font=("Consolas", 8), relief="flat")
        ent_bg_dir.pack(side="left", fill="x", expand=True, padx=6)

        def browse_bg_dir():
            chosen = filedialog.askdirectory(initialdir=var_bg_dir.get() or IMAGES_DIR, title="背景写真フォルダを選択")
            if chosen:
                var_bg_dir.set(chosen)
                refresh_bg_info()
                update_live_preview()

        def open_bg_dir_explorer():
            target_dir = var_bg_dir.get().strip() or get_account_images_dir(var_acc.get().strip(), create=True)
            os.makedirs(target_dir, exist_ok=True)
            try:
                os.startfile(target_dir)
            except Exception:
                pass

        tk.Button(row_bg, text="開く", bg="#0f766e", fg="#ffffff", font=("Segoe UI", 8), padx=7, pady=2, relief="flat", cursor="hand2", command=open_bg_dir_explorer).pack(side="right", padx=(4, 0))
        tk.Button(row_bg, text="選択", bg="#27272a", fg="#ffffff", font=("Segoe UI", 8), padx=8, pady=2, relief="flat", cursor="hand2", command=browse_bg_dir).pack(side="right")
        lbl_bg_status = tk.Label(img_opt_box, text="検出背景画像: 確認中...", font=("Segoe UI", 8), fg="#38bdf8", bg="#09090b", anchor="w")
        lbl_bg_status.pack(fill="x")

        row_batch = tk.Frame(form_frame, bg="#18181b", pady=6)
        row_batch.pack(fill="x", padx=4)
        tk.Label(row_batch, text="生成件数:", fg="#d4d4d8", bg="#18181b", font=("Segoe UI", 9, "bold")).pack(side="left")
        var_count = tk.StringVar(value="10")
        ttk.Combobox(row_batch, textvariable=var_count, values=["5", "10", "30", "50", "100"], state="readonly", width=6).pack(side="left", padx=6)
        var_spintax = tk.BooleanVar(value=True)
        chk_spintax = tk.Checkbutton(row_batch, text="スピンタックス {A|B|C}", variable=var_spintax, bg="#18181b", fg="#d4d4d8", selectcolor="#09090b", font=("Segoe UI", 9))
        chk_spintax.pack(side="left", padx=6)
        var_replace = tk.BooleanVar(value=True)
        tk.Checkbutton(row_batch, text="既存リスト入替", variable=var_replace, bg="#18181b", fg="#fb7185", selectcolor="#09090b", font=("Segoe UI", 9)).pack(side="left")

        # Right Preview Panel
        right_panel = tk.Frame(body, bg="#09090b", padx=12, pady=10, highlightbackground="#27272a", highlightthickness=1)
        right_panel.grid(row=0, column=1, sticky="nsew")
        tk.Label(right_panel, text="リアルタイム画像＆文章プレビュー (1件目)", font=("Segoe UI", 10, "bold"), fg="#ffffff", bg="#09090b").pack(anchor="w")

        lbl_img_preview = tk.Label(right_panel, text="プレビュー準備中...", bg="#18181b", fg="#71717a", width=44, height=18)
        lbl_img_preview.pack(pady=8, fill="both", expand=True)

        lbl_text_title = tk.Label(right_panel, text="生成される投稿文サンプル:", font=("Segoe UI", 9, "bold"), fg="#a1a1aa", bg="#09090b", anchor="w")
        lbl_text_title.pack(fill="x")
        txt_preview_post = scrolledtext.ScrolledText(right_panel, height=7, wrap="word", bg="#18181b", fg="#f4f4f5", font=("Segoe UI", 9), relief="flat")
        txt_preview_post.pack(fill="x", pady=(4, 0))

        preview_photo_ref = {"img": None}

        def _collect_design():
            return {
                "genre": ent_genre.get().strip(),
                "topic": ent_topic.get().strip() or "おすすめ",
                "target": ent_target.get().strip(),
                "tone": var_tone.get(),
                "pain": ent_pain.get().strip(),
                "benefits": txt_benefits.get("1.0", "end").strip(),
                "cta": ent_cta.get().strip(),
                "url": ent_url.get().strip(),
                "image_style": var_img_style.get(),
                "palette": var_palette.get(),
            }

        def _fill_design(d):
            for ent, key in [
                (ent_genre, "genre"), (ent_topic, "topic"), (ent_target, "target"),
                (ent_pain, "pain"), (ent_cta, "cta"), (ent_url, "url")
            ]:
                ent.delete(0, "end")
                ent.insert(0, d.get(key, ""))
            var_tone.set(d.get("tone", "丁寧・誠実"))
            txt_benefits.delete("1.0", "end")
            txt_benefits.insert("1.0", d.get("benefits", ""))
            var_img_style.set(_normalize_image_style_label_py(d.get("image_style", "自動おまかせ（設計に合わせて最適化）")))
            pal_val = d.get("palette", "提灯アンバー×黒")
            var_palette.set(pal_val if pal_val in _PIL_PALETTES else "提灯アンバー×黒")

        def _scan_photos_in_dir(dpath):
            exts = (".jpg", ".jpeg", ".png", ".webp", ".bmp")
            res_list = []
            if dpath and os.path.isdir(dpath):
                try:
                    for fn in sorted(os.listdir(dpath)):
                        low = fn.lower()
                        full_p = os.path.join(dpath, fn)
                        if os.path.isfile(full_p) and low.endswith(exts) and not low.startswith("gen_"):
                            # 初期プレースホルダー（10x10px・数十バイトのダミーimage.png）は背景に使わない
                            if os.path.getsize(full_p) >= 4096:
                                res_list.append(full_p)
                except Exception:
                    pass
            return res_list

        def _find_bg_photos(folder_path):
            found = _scan_photos_in_dir(folder_path)
            # 指定フォルダ内の背景サブフォルダも探索
            if not found and folder_path and os.path.isdir(folder_path):
                for sub_name in ("backgrounds", "bg", "背景", "photos"):
                    found = _scan_photos_in_dir(os.path.join(folder_path, sub_name))
                    if found:
                        break
            # アカウント個別フォルダが空の場合、共通フォルダ（images/backgrounds, images/共通背景, images直下）をフォールバック探索
            if not found:
                for fallback_dir in (
                    os.path.join(IMAGES_DIR, "backgrounds"),
                    os.path.join(IMAGES_DIR, "共通背景"),
                    os.path.join(IMAGES_DIR, "bg"),
                    IMAGES_DIR,
                ):
                    if os.path.abspath(fallback_dir) != os.path.abspath(folder_path or ""):
                        found = _scan_photos_in_dir(fallback_dir)
                        if found:
                            break
            return found

        def _get_scrim_val():
            lbl = var_scrim_label.get()
            if "30" in lbl:
                return 0.30
            if "65" in lbl:
                return 0.65
            return 0.48

        def refresh_bg_info():
            bgs = _find_bg_photos(var_bg_dir.get().strip())
            if bgs:
                src_dir = os.path.basename(os.path.dirname(bgs[0]))
                lbl_bg_status.config(text=f"✅ 背景写真 {len(bgs)}枚 検出 ({src_dir}/{os.path.basename(bgs[0])}) ※gen_*除外", fg="#34d399")
            else:
                lbl_bg_status.config(text="⚠️ 背景写真0枚：「開く」から写真を入れるか「選択」で写真フォルダを指定してください", fg="#fbbf24")
            return bgs

        def update_live_preview(*_args):
            bgs = refresh_bg_info()
            d = _collect_design()
            specs = generate_posts_from_design(d, count=1, enable_spintax=var_spintax.get(), has_photos=bool(bgs))
            if not specs:
                return
            sp = specs[0]
            hl = ent_headline_ov.get().strip() or sp["headline"]
            txt_preview_post.delete("1.0", "end")
            txt_preview_post.insert("1.0", sp["text"])

            Image, ImageDraw, ImageFont = ensure_pillow_available(log_func=self.log, allow_install=False)
            if not Image:
                lbl_img_preview.config(image="", text="Pillow導入確認中...（一括生成または「Pillow導入」で自動準備します）")
                return
            bg_p = bgs[0] if bgs else None
            pil_img = render_post_image_pil(
                Image, ImageDraw, ImageFont,
                style=sp["style"],
                aspect_ratio=var_aspect.get(),
                palette_name=var_palette.get(),
                scrim_opacity=_get_scrim_val(),
                topic=sp["topic"],
                headline=hl,
                subhead=sp["subhead"],
                bullets=sp["bullets"],
                account_id=var_acc.get().strip(),
                post_index=1,
                bg_image_path=bg_p,
                show_watermark=True,
                output_path=None,
                pain=sp.get("pain", ""),
            )
            max_side = 330
            pw, ph = pil_img.size
            scale = min(max_side / pw, max_side / ph)
            pil_thumb = pil_img.resize((max(1, int(pw * scale)), max(1, int(ph * scale))), Image.LANCZOS)
            import io, base64
            buf = io.BytesIO()
            pil_thumb.save(buf, format="PNG")
            b64_data = base64.b64encode(buf.getvalue()).decode("ascii")
            tk_img = tk.PhotoImage(data=b64_data)
            preview_photo_ref["img"] = tk_img
            lbl_img_preview.config(image=tk_img, text="", width=0, height=0)

        for _cmb in (cmb_tone, cmb_img_style, cmb_aspect, cmb_palette, cmb_scrim):
            _cmb.bind("<<ComboboxSelected>>", update_live_preview)
        chk_spintax.config(command=update_live_preview)

        def on_account_selected(*_args):
            acc_id = var_acc.get().strip()
            acc_xlsx = os.path.join(BASE_DIR, f"{acc_id}.xlsx")
            loaded = load_account_design_from_xlsx(acc_xlsx, account_id=acc_id)
            _fill_design(loaded)
            t_map = read_theme_settings_from_xlsx(acc_xlsx) if os.path.exists(acc_xlsx) else {}
            t_names = [t["name"] for t in t_map.values()] or ["基本"]
            cmb_gen_theme["values"] = t_names
            if var_gen_theme.get().strip() not in t_names:
                var_gen_theme.set(t_names[0])
            cur_t_info = t_map.get(_normalize_theme_key(var_gen_theme.get()))
            if cur_t_info:
                var_gen_slot.set(cur_t_info.get("time_slot") or "0:00-0:00")
                var_gen_weekdays.set(cur_t_info.get("weekdays") or "毎日")
                var_gen_interval.set(cur_t_info.get("interval_str") or "120〜360分")
                var_gen_mode.set(cur_t_info.get("mode_str") or "1: ランダム")
            var_bg_dir.set(get_account_images_dir(acc_id, create=True, theme_name=var_gen_theme.get().strip()))
            refresh_bg_info()
            update_live_preview()

        def on_theme_selected(*_args):
            acc_id = var_acc.get().strip()
            t_name = var_gen_theme.get().strip()
            acc_xlsx = os.path.join(BASE_DIR, f"{acc_id}.xlsx")
            t_map = read_theme_settings_from_xlsx(acc_xlsx) if os.path.exists(acc_xlsx) else {}
            t_info = t_map.get(_normalize_theme_key(t_name))
            if t_info:
                var_gen_slot.set(t_info.get("time_slot") or "0:00-0:00")
                var_gen_weekdays.set(t_info.get("weekdays") or "毎日")
                var_gen_interval.set(t_info.get("interval_str") or "120〜360分")
                var_gen_mode.set(t_info.get("mode_str") or "1: ランダム")
            if t_name:
                var_bg_dir.set(get_account_images_dir(acc_id, create=True, theme_name=t_name))
                refresh_bg_info()

        def apply_preset_clicked():
            p_name = var_preset.get()
            if p_name in _DESIGN_PRESETS_PY:
                _fill_design(_DESIGN_PRESETS_PY[p_name])
                update_live_preview()

        tk.Button(top_bar, text="読込", bg="#27272a", fg="#ffffff", font=("Segoe UI", 8, "bold"), padx=10, pady=3, relief="flat", cursor="hand2", command=apply_preset_clicked).pack(side="left")
        cmb_acc.bind("<<ComboboxSelected>>", on_account_selected)
        cmb_gen_theme.bind("<<ComboboxSelected>>", on_theme_selected)
        cmb_preset.bind("<<ComboboxSelected>>", lambda _e: apply_preset_clicked())

        def _offer_manual_pillow_cmd(err_detail):
            py_cmd = _resolve_pip_python_exe()
            msg = (
                "画像書き出し用の Pillow ライブラリの自動導入に失敗しました。\n\n"
                f"【詳細ログ】\n{err_detail[:650]}\n\n"
                "コマンドプロンプトを開いて `pip install pillow` を手動実行しますか？\n"
                "（※「いいえ」を選んで『PNG画像も同時生成』のチェックを外せば、文章のみ即座に生成できます）"
            )
            if messagebox.askyesno("Pillow導入エラー", msg):
                try:
                    import subprocess
                    subprocess.Popen(
                        ["cmd", "/k", f'"{py_cmd}" -m pip install pillow --trusted-host pypi.org --trusted-host files.pythonhosted.org & echo. & echo 完了したらこの画面を閉じて再試行してください & pause']
                    )
                except Exception as ex_cmd:
                    messagebox.showerror("起動失敗", f"コマンドプロンプトを起動できませんでした:\n{ex_cmd}\n\n手動で以下を実行してください:\n\"{py_cmd}\" -m pip install pillow")

        def save_design_only():
            acc_id = var_acc.get().strip()
            acc_xlsx = os.path.join(BASE_DIR, f"{acc_id}.xlsx")
            try:
                save_account_design_to_xlsx(acc_xlsx, acc_id, _collect_design())
                self.log(f"[SUCCESS] 💾 @{acc_id} のアカウント設計プリセットを保存しました！（account_designs.json）")
                messagebox.showinfo("設計保存完了", f"@{acc_id} のアカウント設計プリセットを保存しました！\n\n（※Excelに『アカウント設計』シートは作らず、次回からアプリで自動読み込みされます）")
            except Exception as ex:
                messagebox.showerror("保存エラー", f"設計保存に失敗しました:\n{ex}")

        def run_batch_generate():
            acc_id = var_acc.get().strip()
            theme_name = var_gen_theme.get().strip() or "基本"
            slot_val = var_gen_slot.get().strip() or "0:00-0:00"
            wd_val = var_gen_weekdays.get().strip() or "毎日"
            iv_val = var_gen_interval.get().strip() or "120〜360分"
            mode_val = var_gen_mode.get().strip() or "1: ランダム"
            d = _collect_design()
            cnt = int(var_count.get() or "10")
            do_imgs = var_gen_imgs.get()
            do_spintax = var_spintax.get()
            do_replace = var_replace.get()
            aspect = var_aspect.get()
            palette_n = var_palette.get()
            hl_override = ent_headline_ov.get().strip()
            bg_list = _find_bg_photos(var_bg_dir.get().strip())
            scrim_val = _get_scrim_val()
            acc_xlsx = os.path.join(BASE_DIR, f"{acc_id}.xlsx")
            acc_img_dir = get_account_images_dir(acc_id, create=True, theme_name=theme_name)
            clean_theme_dir_name = sanitize_theme_folder_name(theme_name)

            if do_imgs and not bg_list and var_img_style.get() == "背景写真＋自動文字入れ":
                proceed = messagebox.askyesno(
                    "背景写真が見つかりません",
                    f"フォルダ内に背景写真（4KB以上のJPG/PNG等）が0枚でした：\n{var_bg_dir.get().strip()}\n\n"
                    "※「自動おまかせ（設計に合わせて最適化）」や「雑誌風」「吹き出し風」「ネオン夜風」を選べば写真なしでも綺麗に作れます。\n\n"
                    "写真なしのまま生成を続行しますか？"
                )
                if not proceed:
                    return

            btn_run.config(state="disabled", text="生成中...")

            def _worker():
                t0 = time.time()
                try:
                    Image, ImageDraw, ImageFont = (None, None, None)
                    if do_imgs:
                        Image, ImageDraw, ImageFont = ensure_pillow_available(log_func=self.log, allow_install=True)
                        if not Image:
                            err_snap = _LAST_PILLOW_ERROR or "原因不明"
                            self.root.after(0, lambda es=err_snap: (
                                btn_run.config(state="normal", text="🚀 ワンクリックで一括生成 → Excel＆images保存"),
                                _offer_manual_pillow_cmd(es)
                            ))
                            return

                    save_account_design_to_xlsx(acc_xlsx, acc_id, d)
                    upsert_theme_setting_in_xlsx(acc_xlsx, acc_id, theme_name, time_slot=slot_val, weekdays=wd_val, interval=iv_val, post_mode=mode_val, status="有効")
                    specs = generate_posts_from_design(d, count=cnt, enable_spintax=do_spintax, has_photos=bool(bg_list))

                    wb = ensure_account_workbook(acc_xlsx, acc_id)
                    post_sheet = _find_theme_sheet_in_wb(wb, theme_name=theme_name, create_if_missing=True)
                    hdr_idx, col_map = _resolve_post_sheet_col_map(post_sheet, require_theme_col=_is_legacy_flat_post_sheet_name(post_sheet.title))

                    if do_replace:
                        if post_sheet.max_row > hdr_idx:
                            post_sheet.delete_rows(hdr_idx + 1, post_sheet.max_row - hdr_idx)
                        start_id = 1
                        write_start_row = hdr_idx + 1
                    else:
                        next_empty = _find_next_empty_post_row(post_sheet, hdr_idx, col_map)
                        max_id = 0
                        if "id" in col_map:
                            for rr in range(hdr_idx + 1, next_empty):
                                try:
                                    iv = int(str(post_sheet.cell(row=rr, column=col_map["id"]).value or "0").strip())
                                    if iv > max_id:
                                        max_id = iv
                                except Exception:
                                    pass
                        start_id = max(max_id + 1, next_empty - hdr_idx)
                        write_start_row = next_empty

                    for idx_p, sp in enumerate(specs):
                        row_id = start_id + idx_p
                        img_name = ""
                        if do_imgs and Image:
                            img_name = f"gen_{row_id:03d}.png"
                            out_png = os.path.join(acc_img_dir, img_name)
                            bg_p = bg_list[idx_p % len(bg_list)] if bg_list else None
                            hl = hl_override if (idx_p == 0 and hl_override) else sp["headline"]
                            render_post_image_pil(
                                Image, ImageDraw, ImageFont,
                                style=sp["style"],
                                aspect_ratio=aspect,
                                palette_name=palette_n,
                                scrim_opacity=_get_scrim_val(),
                                topic=sp["topic"],
                                headline=hl,
                                subhead=sp["subhead"],
                                bullets=sp["bullets"],
                                account_id=acc_id,
                                post_index=row_id,
                                bg_image_path=bg_p,
                                show_watermark=True,
                                output_path=out_png,
                                pain=sp.get("pain", ""),
                            )

                        new_r = write_start_row + idx_p
                        if "id" in col_map:
                            post_sheet.cell(row=new_r, column=col_map["id"]).value = row_id
                        if "theme" in col_map:
                            post_sheet.cell(row=new_r, column=col_map["theme"]).value = theme_name
                        if "text" in col_map:
                            post_sheet.cell(row=new_r, column=col_map["text"]).value = sp["text"]
                        if "topic" in col_map:
                            post_sheet.cell(row=new_r, column=col_map["topic"]).value = sp["topic"]
                        if "image" in col_map:
                            post_sheet.cell(row=new_r, column=col_map["image"]).value = img_name
                        if "time_slot" in col_map:
                            post_sheet.cell(row=new_r, column=col_map["time_slot"]).value = ""
                        if "weekdays" in col_map:
                            post_sheet.cell(row=new_r, column=col_map["weekdays"]).value = ""
                        if "status" in col_map:
                            post_sheet.cell(row=new_r, column=col_map["status"]).value = "未投稿"

                    style_theme_worksheet(post_sheet)
                    wb.save(acc_xlsx)
                    wb.close()
                    elapsed = time.time() - t0

                    def _on_done():
                        self.load_excel_data()
                        self.log(f"[SUCCESS] 🚀 @{acc_id} [シート:{post_sheet.title}]: 設計から投稿 {cnt} 件{'＋PNG画像 ' + str(cnt) + '枚' if do_imgs else ''} を {elapsed:.2f}秒 で生成＆Excel直接保存しました！")
                        msg = f"@{acc_id}（シート: {post_sheet.title}）の一括生成が完了しました！（{elapsed:.2f}秒）\n\n・Excel保存: {os.path.basename(acc_xlsx)}（{cnt}件 / 実行時間: {slot_val} / 曜日: {wd_val}）"
                        if do_imgs:
                            msg += f"\n・画像保存: images/{acc_id}/{clean_theme_dir_name}/"
                        msg += "\n\n「テーマ画像フォルダを開く」で仕上がりを確認しますか？"
                        if do_imgs and messagebox.askyesno("生成完了", msg):
                            try:
                                os.startfile(acc_img_dir)
                            except Exception:
                                pass
                        elif not do_imgs:
                            messagebox.showinfo("生成完了", msg.split("\n\n「テーマ")[0])
                        btn_run.config(state="normal", text="🚀 ワンクリックで一括生成 → Excel＆images保存")

                    self.root.after(0, _on_done)
                except Exception as ex:
                    self.root.after(0, lambda e=ex: (
                        btn_run.config(state="normal", text="🚀 ワンクリックで一括生成 → Excel＆images保存"),
                        messagebox.showerror("生成エラー", f"一括生成中にエラーが発生しました:\n{e}")
                    ))

            threading.Thread(target=_worker, daemon=True).start()

        # Bottom Action Bar
        btm = tk.Frame(dialog, bg="#09090b", padx=16, pady=10)
        btm.pack(side="bottom", fill="x")
        tk.Button(btm, text="💾 設計プリセットを保存", bg="#0284c7", fg="#ffffff", font=("Segoe UI", 9, "bold"), padx=12, pady=6, relief="flat", cursor="hand2", command=save_design_only).pack(side="left")
        tk.Button(btm, text="🔍 プレビュー更新", bg="#27272a", fg="#ffffff", font=("Segoe UI", 9), padx=12, pady=6, relief="flat", cursor="hand2", command=update_live_preview).pack(side="left", padx=8)
        tk.Button(btm, text="閉じる", bg="#27272a", fg="#a1a1aa", font=("Segoe UI", 9), padx=12, pady=6, relief="flat", cursor="hand2", command=dialog.destroy).pack(side="right", padx=(8, 0))
        btn_run = tk.Button(btm, text="🚀 ワンクリックで一括生成 → Excel＆images保存", bg="#10b981", fg="#ffffff", font=("Segoe UI", 10, "bold"), padx=16, pady=6, relief="flat", cursor="hand2", command=run_batch_generate)
        btn_run.pack(side="right")

        # Initial load + non-blocking background Pillow pre-warm if missing
        on_account_selected()
        if ensure_pillow_available(log_func=None, allow_install=False)[0] is None:
            def _bg_install_pil():
                img_mod, _, _ = ensure_pillow_available(log_func=self.log, allow_install=True)
                if img_mod:
                    self.root.after(0, lambda: update_live_preview() if dialog.winfo_exists() else None)
                else:
                    self.root.after(0, lambda: lbl_img_preview.config(text="Pillow未導入（一括生成を押すと詳細診断・導入手順を表示）") if dialog.winfo_exists() else None)
            threading.Thread(target=_bg_install_pil, daemon=True).start()


    def open_theme_and_post_editor(self):
        """アカウントごとにテーマ・時間帯・投稿文章・個別画像を編集する統合GUIエディター"""
        all_accounts = read_excel_records(self.account_config_path) if os.path.exists(self.account_config_path) else []
        valid_accounts = [
            str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip().lstrip("@")
            for acc in all_accounts
            if str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip() not in ("", "nan", "None")
        ]
        if not valid_accounts:
            messagebox.showwarning("警告", "アカウント情報.xlsx にアカウントが見つかりません。")
            return

        sel_rec = self._get_selected_account_record()
        default_acc = str(sel_rec.get("アカウントID") or sel_rec.get("アカウント名") or "").strip().lstrip("@") if sel_rec else valid_accounts[0]
        if default_acc not in valid_accounts:
            default_acc = valid_accounts[0]

        dialog = tk.Toplevel(self.root)
        dialog.title("🎨 アカウント別 テーマ・時間帯・投稿＆個別画像エディター")
        dialog.geometry("1160x760")
        dialog.minsize(920, 600)
        dialog.resizable(True, True)
        dialog.configure(bg="#18181b")
        dialog.transient(self.root)
        dialog.grab_set()

        hdr = tk.Frame(dialog, bg="#09090b", padx=16, pady=10)
        hdr.pack(side="top", fill="x")
        tk.Label(hdr, text="🎨 アカウント別 テーマ設定 & 個別投稿・画像エディター", font=("Segoe UI", 12, "bold"), fg="#ffffff", bg="#09090b").pack(side="left")

        acc_bar = tk.Frame(dialog, bg="#18181b", padx=16, pady=6)
        acc_bar.pack(side="top", fill="x")
        tk.Label(acc_bar, text="編集対象アカウント:", font=("Segoe UI", 9, "bold"), fg="#facc15", bg="#18181b").pack(side="left")
        var_acc = tk.StringVar(value=default_acc)
        cmb_acc = ttk.Combobox(acc_bar, textvariable=var_acc, values=valid_accounts, state="readonly", width=22)
        cmb_acc.pack(side="left", padx=(6, 10))

        lbl_acc_file = tk.Label(acc_bar, text="", font=("Segoe UI", 9), fg="#38bdf8", bg="#18181b")
        lbl_acc_file.pack(side="left", padx=6)

        btm_bar = tk.Frame(dialog, bg="#09090b", padx=16, pady=10)
        btm_bar.pack(side="bottom", fill="x")
        lbl_btm_status = tk.Label(btm_bar, text="💡 画像は images/<アカウント名>/<テーマ名>/ に保存されます（imegesフォルダからの読込も対応）", font=("Segoe UI", 9), fg="#94a3b8", bg="#09090b")
        lbl_btm_status.pack(side="left")
        tk.Button(btm_bar, text="閉じる", bg="#27272a", fg="#ffffff", font=("Segoe UI", 9, "bold"), padx=16, pady=5, relief="flat", cursor="hand2", command=dialog.destroy).pack(side="right")

        body = tk.Frame(dialog, bg="#18181b", padx=16, pady=6)
        body.pack(side="top", fill="both", expand=True)
        body.columnconfigure(0, weight=4)
        body.columnconfigure(1, weight=7)
        body.rowconfigure(0, weight=1)

        # ========== Left Pane: テーマ管理 ==========
        left_pane = tk.Frame(body, bg="#09090b", padx=10, pady=10, highlightbackground="#27272a", highlightthickness=1)
        left_pane.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        tk.Label(left_pane, text="1️⃣ 下のシート（テーマ）管理（時間・曜日・間隔・モード）", font=("Segoe UI", 10, "bold"), fg="#f472b6", bg="#09090b").pack(anchor="w", pady=(0, 6))

        theme_tree_wrap = tk.Frame(left_pane, bg="#09090b")
        theme_tree_wrap.pack(fill="both", expand=True)
        theme_cols = ("name", "slot", "weekdays", "interval", "mode", "status", "stats")
        theme_tree = ttk.Treeview(theme_tree_wrap, columns=theme_cols, show="headings", height=7)
        theme_tree.heading("name", text="シート(テーマ)")
        theme_tree.heading("slot", text="実行時間")
        theme_tree.heading("weekdays", text="曜日")
        theme_tree.heading("interval", text="間隔")
        theme_tree.heading("mode", text="モード")
        theme_tree.heading("status", text="状態")
        theme_tree.heading("stats", text="投稿/画像")
        theme_tree.column("name", width=74)
        theme_tree.column("slot", width=68)
        theme_tree.column("weekdays", width=48)
        theme_tree.column("interval", width=72)
        theme_tree.column("mode", width=74)
        theme_tree.column("status", width=40)
        theme_tree.column("stats", width=56)
        t_scroll = ttk.Scrollbar(theme_tree_wrap, orient="vertical", command=theme_tree.yview)
        theme_tree.configure(yscrollcommand=t_scroll.set)
        theme_tree.pack(side="left", fill="both", expand=True)
        t_scroll.pack(side="right", fill="y")

        t_form = tk.Frame(left_pane, bg="#18181b", padx=8, pady=8)
        t_form.pack(fill="x", pady=(8, 0))

        state = {
            "selected_theme_old": None,
            "selected_post_row_idx": None,
            "selected_post_sheet_name": None,
            "posts_cache": [],
            "themes_cache": {},
            "post_iid_map": {},
        }

        var_t_name = tk.StringVar()
        var_t_slot = tk.StringVar(value="0:00-0:00")
        var_t_weekdays = tk.StringVar(value="毎日")
        var_t_interval = tk.StringVar(value="120〜360分")
        var_t_mode = tk.StringVar(value="1: ランダム")
        var_t_status = tk.StringVar(value="有効")
        var_t_memo = tk.StringVar()

        r_tf1 = tk.Frame(t_form, bg="#18181b")
        r_tf1.pack(fill="x", pady=2)
        tk.Label(r_tf1, text="テーマ名:", width=11, anchor="w", font=("Segoe UI", 8, "bold"), fg="#d4d4d8", bg="#18181b").pack(side="left")
        tk.Entry(r_tf1, textvariable=var_t_name, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), relief="solid", bd=1).pack(side="left", fill="x", expand=True)

        r_tf2 = tk.Frame(t_form, bg="#18181b")
        r_tf2.pack(fill="x", pady=2)
        tk.Label(r_tf2, text="実行時間:", width=11, anchor="w", font=("Segoe UI", 8, "bold"), fg="#d4d4d8", bg="#18181b").pack(side="left")
        tk.Entry(r_tf2, textvariable=var_t_slot, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), width=14, relief="solid", bd=1).pack(side="left", fill="x", expand=True)

        r_tf2p = tk.Frame(t_form, bg="#18181b")
        r_tf2p.pack(fill="x", pady=2)
        tk.Label(r_tf2p, text="時間例:", width=11, anchor="w", font=("Segoe UI", 8), fg="#94a3b8", bg="#18181b").pack(side="left")
        for lbl_p, slot_p in [("朝 7-10", "7:00-10:00"), ("昼 12-14", "12:00-14:00"), ("夜 19-23", "19:00-23:30"), ("終日", "0:00-0:00")]:
            tk.Button(r_tf2p, text=lbl_p, bg="#27272a", fg="#e2e8f0", font=("Segoe UI", 8), padx=5, pady=1, relief="flat", cursor="hand2", command=lambda s=slot_p: var_t_slot.set(s)).pack(side="left", padx=2)

        r_tf2w = tk.Frame(t_form, bg="#18181b")
        r_tf2w.pack(fill="x", pady=2)
        tk.Label(r_tf2w, text="対象曜日:", width=11, anchor="w", font=("Segoe UI", 8, "bold"), fg="#d4d4d8", bg="#18181b").pack(side="left")
        tk.Entry(r_tf2w, textvariable=var_t_weekdays, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), width=14, relief="solid", bd=1).pack(side="left", fill="x", expand=True)

        r_tf2wp = tk.Frame(t_form, bg="#18181b")
        r_tf2wp.pack(fill="x", pady=2)
        tk.Label(r_tf2wp, text="曜日例:", width=11, anchor="w", font=("Segoe UI", 8), fg="#94a3b8", bg="#18181b").pack(side="left")
        for lbl_w, val_w in [("毎日", "毎日"), ("月～木", "月～木"), ("月～金", "月～金"), ("月,木,金", "月,木,金"), ("土日", "土日")]:
            tk.Button(r_tf2wp, text=lbl_w, bg="#27272a", fg="#e2e8f0", font=("Segoe UI", 8), padx=4, pady=1, relief="flat", cursor="hand2", command=lambda w=val_w: var_t_weekdays.set(w)).pack(side="left", padx=2)

        r_tf3 = tk.Frame(t_form, bg="#18181b")
        r_tf3.pack(fill="x", pady=2)
        tk.Label(r_tf3, text="ポスト間隔:", width=11, anchor="w", font=("Segoe UI", 8, "bold"), fg="#d4d4d8", bg="#18181b").pack(side="left")
        tk.Entry(r_tf3, textvariable=var_t_interval, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), relief="solid", bd=1).pack(side="left", fill="x", expand=True)

        r_tf3p = tk.Frame(t_form, bg="#18181b")
        r_tf3p.pack(fill="x", pady=2)
        tk.Label(r_tf3p, text="間隔例:", width=11, anchor="w", font=("Segoe UI", 8), fg="#94a3b8", bg="#18181b").pack(side="left")
        for lbl_i, val_i in [("30〜60分", "30〜60分"), ("60〜120分", "60〜120分"), ("90〜240分", "90〜240分"), ("120〜360分", "120〜360分")]:
            tk.Button(r_tf3p, text=lbl_i, bg="#27272a", fg="#e2e8f0", font=("Segoe UI", 8), padx=4, pady=1, relief="flat", cursor="hand2", command=lambda iv=val_i: var_t_interval.set(iv)).pack(side="left", padx=2)

        r_tf3m = tk.Frame(t_form, bg="#18181b")
        r_tf3m.pack(fill="x", pady=2)
        tk.Label(r_tf3m, text="投稿モード:", width=11, anchor="w", font=("Segoe UI", 8, "bold"), fg="#d4d4d8", bg="#18181b").pack(side="left")
        ttk.Combobox(r_tf3m, textvariable=var_t_mode, values=["1: ランダム", "0: 上から順"], state="readonly", width=13).pack(side="left", fill="x", expand=True)
        tk.Label(r_tf3m, text="※Excelは「0」や「1」だけでもOK", font=("Segoe UI", 7), fg="#94a3b8", bg="#18181b").pack(side="left", padx=(6, 0))

        r_tf4 = tk.Frame(t_form, bg="#18181b")
        r_tf4.pack(fill="x", pady=2)
        tk.Label(r_tf4, text="状態/メモ:", width=11, anchor="w", font=("Segoe UI", 8, "bold"), fg="#d4d4d8", bg="#18181b").pack(side="left")
        ttk.Combobox(r_tf4, textvariable=var_t_status, values=["有効", "無効"], state="readonly", width=7).pack(side="left", padx=(0, 6))
        tk.Entry(r_tf4, textvariable=var_t_memo, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), relief="solid", bd=1).pack(side="left", fill="x", expand=True)

        t_btns1 = tk.Frame(left_pane, bg="#09090b", pady=6)
        t_btns1.pack(fill="x")
        t_btns2 = tk.Frame(left_pane, bg="#09090b", pady=2)
        t_btns2.pack(fill="x")

        # ========== Right Pane: 投稿＆個別画像エディター ==========
        right_pane = tk.Frame(body, bg="#09090b", padx=10, pady=10, highlightbackground="#27272a", highlightthickness=1)
        right_pane.grid(row=0, column=1, sticky="nsew")

        r_top = tk.Frame(right_pane, bg="#09090b")
        r_top.pack(fill="x", pady=(0, 6))
        tk.Label(r_top, text="2️⃣ シート別 ポスト一覧 & 個別画像指定", font=("Segoe UI", 10, "bold"), fg="#38bdf8", bg="#09090b").pack(side="left")

        var_filter_theme = tk.StringVar(value="すべて")
        var_only_unposted = tk.BooleanVar(value=False)
        cmb_filter_theme = ttk.Combobox(r_top, textvariable=var_filter_theme, values=["すべて"], state="readonly", width=16)
        cmb_filter_theme.pack(side="right", padx=(4, 0))
        tk.Label(r_top, text="テーマ絞込:", font=("Segoe UI", 8), fg="#a1a1aa", bg="#09090b").pack(side="right")
        tk.Checkbutton(r_top, text="未投稿のみ", variable=var_only_unposted, bg="#09090b", fg="#d4d4d8", selectcolor="#18181b", font=("Segoe UI", 8), command=lambda: render_post_tree()).pack(side="right", padx=8)

        post_tree_wrap = tk.Frame(right_pane, bg="#09090b")
        post_tree_wrap.pack(fill="both", expand=True)
        p_cols = ("id", "theme", "text", "slot", "weekdays", "del", "image", "topic", "status")
        post_tree = ttk.Treeview(post_tree_wrap, columns=p_cols, show="headings", height=9)
        post_tree.heading("id", text="ID")
        post_tree.heading("theme", text="シート/テーマ")
        post_tree.heading("text", text="ポスト文章")
        post_tree.heading("slot", text="投稿時間")
        post_tree.heading("weekdays", text="曜日")
        post_tree.heading("del", text="削除時間")
        post_tree.heading("image", text="指定画像")
        post_tree.heading("topic", text="トピック")
        post_tree.heading("status", text="状態")
        post_tree.column("id", width=34, anchor="center")
        post_tree.column("theme", width=74)
        post_tree.column("text", width=160)
        post_tree.column("slot", width=76, anchor="center")
        post_tree.column("weekdays", width=56)
        post_tree.column("del", width=76, anchor="center")
        post_tree.column("image", width=84)
        post_tree.column("topic", width=68)
        post_tree.column("status", width=64, anchor="center")
        p_scroll = ttk.Scrollbar(post_tree_wrap, orient="vertical", command=post_tree.yview)
        post_tree.configure(yscrollcommand=p_scroll.set)
        post_tree.pack(side="left", fill="both", expand=True)
        p_scroll.pack(side="right", fill="y")

        p_form = tk.Frame(right_pane, bg="#18181b", padx=10, pady=8)
        p_form.pack(fill="x", pady=(8, 0))

        var_p_theme = tk.StringVar(value="基本")
        var_p_slot = tk.StringVar()
        var_p_weekdays = tk.StringVar()
        var_p_delete_after = tk.StringVar()
        var_p_topic = tk.StringVar()
        var_p_status = tk.StringVar(value="未投稿")
        var_p_image = tk.StringVar()

        pf_r1 = tk.Frame(p_form, bg="#18181b")
        pf_r1.pack(fill="x", pady=2)
        tk.Label(pf_r1, text="シート:", font=("Segoe UI", 8, "bold"), fg="#f472b6", bg="#18181b").pack(side="left")
        cmb_p_theme = ttk.Combobox(pf_r1, textvariable=var_p_theme, values=["基本"], width=11)
        cmb_p_theme.pack(side="left", padx=(4, 6))
        tk.Label(pf_r1, text="投稿時間(上より優先):", font=("Segoe UI", 8), fg="#38bdf8", bg="#18181b").pack(side="left")
        tk.Entry(pf_r1, textvariable=var_p_slot, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), width=12, relief="solid", bd=1).pack(side="left", padx=(3, 6))
        tk.Label(pf_r1, text="曜日(上より優先):", font=("Segoe UI", 8), fg="#fbbf24", bg="#18181b").pack(side="left")
        tk.Entry(pf_r1, textvariable=var_p_weekdays, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), width=10, relief="solid", bd=1).pack(side="left", padx=(3, 6))
        tk.Label(pf_r1, text="状態:", font=("Segoe UI", 8), fg="#a1a1aa", bg="#18181b").pack(side="left")
        ttk.Combobox(pf_r1, textvariable=var_p_status, values=["未投稿", "投稿完了", "投稿完了(削除済)", "エラー"], state="readonly", width=11).pack(side="left", padx=(3, 0))

        pf_r1b = tk.Frame(p_form, bg="#18181b")
        pf_r1b.pack(fill="x", pady=2)
        tk.Label(pf_r1b, text="削除時間(ランダム):", font=("Segoe UI", 8, "bold"), fg="#fb7185", bg="#18181b").pack(side="left")
        tk.Entry(pf_r1b, textvariable=var_p_delete_after, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), width=15, relief="solid", bd=1).pack(side="left", padx=(4, 6))
        tk.Label(pf_r1b, text="例: 30～60 / 1～3時間 / 10～30秒 (空欄で削除しない)", font=("Segoe UI", 8), fg="#94a3b8", bg="#18181b").pack(side="left", padx=(0, 8))
        tk.Label(pf_r1b, text="トピック:", font=("Segoe UI", 8), fg="#a1a1aa", bg="#18181b").pack(side="left")
        tk.Entry(pf_r1b, textvariable=var_p_topic, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), width=12, relief="solid", bd=1).pack(side="left", padx=(3, 0))

        pf_r2 = tk.Frame(p_form, bg="#18181b")
        pf_r2.pack(fill="x", pady=3)
        tk.Label(pf_r2, text="画像ファイル:", font=("Segoe UI", 8, "bold"), fg="#34d399", bg="#18181b").pack(side="left")
        tk.Entry(pf_r2, textvariable=var_p_image, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Consolas", 9), width=22, relief="solid", bd=1).pack(side="left", fill="x", expand=True, padx=(4, 6))

        lbl_img_resolve = tk.Label(p_form, text="画像未指定（テキストのみ投稿）", font=("Segoe UI", 8), fg="#94a3b8", bg="#18181b", anchor="w")
        lbl_img_resolve.pack(fill="x", pady=(0, 3))

        pf_r3 = tk.Frame(p_form, bg="#18181b")
        pf_r3.pack(fill="x", pady=2)
        tk.Label(pf_r3, text="ポスト文章:", font=("Segoe UI", 8, "bold"), fg="#e4e4e7", bg="#18181b").pack(anchor="w")
        txt_p_body = scrolledtext.ScrolledText(p_form, height=5, wrap="word", bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), relief="solid", bd=1)
        txt_p_body.pack(fill="x", pady=(2, 4))

        pf_r4 = tk.Frame(p_form, bg="#18181b")
        pf_r4.pack(fill="x", pady=2)

        def _cur_acc_and_xlsx():
            acc_id = var_acc.get().strip()
            p_file = self._find_posts_file(acc_id)
            if not p_file:
                p_file = os.path.join(BASE_DIR, f"{acc_id}.xlsx")
            return acc_id, p_file

        def update_img_resolve_label(*_args):
            acc_id, _ = _cur_acc_and_xlsx()
            raw_img = var_p_image.get().strip()
            t_nm = var_p_theme.get().strip()
            if not raw_img:
                lbl_img_resolve.config(text="画像未指定（テキストのみ投稿）", fg="#94a3b8")
                return
            resolved = resolve_image_path(raw_img, "", account_name=acc_id, theme_name=t_nm)
            if resolved:
                try:
                    rel = os.path.relpath(resolved, BASE_DIR).replace("\\", "/")
                except Exception:
                    rel = resolved
                lbl_img_resolve.config(text=f"✅ 画像検出OK: {rel}", fg="#34d399")
            else:
                target_sub = f"images/{sanitize_account_folder_name(acc_id)}/{sanitize_theme_folder_name(t_nm) or ''}".rstrip("/")
                lbl_img_resolve.config(text=f"⚠️ 未検出: {target_sub}/ 内に「{raw_img}」を配置してください", fg="#fbbf24")

        var_p_image.trace_add("write", update_img_resolve_label)
        var_p_theme.trace_add("write", update_img_resolve_label)

        def _count_theme_images(acc_id, theme_name):
            dirs_to_check = []
            c_acc = sanitize_account_folder_name(acc_id)
            c_thm = sanitize_theme_folder_name(theme_name)
            if c_acc and c_thm:
                dirs_to_check.append(os.path.join(BASE_DIR, "images", c_acc, c_thm))
                dirs_to_check.append(os.path.join(BASE_DIR, "imeges", c_acc, c_thm))
            names = set()
            for d in dirs_to_check:
                if os.path.isdir(d):
                    try:
                        for fn in os.listdir(d):
                            if fn.lower().endswith((".png", ".jpg", ".jpeg", ".webp", ".gif")):
                                names.add(fn)
                    except Exception:
                        pass
            return sorted(names)

        def render_post_tree():
            for iid in post_tree.get_children():
                post_tree.delete(iid)
            state["post_iid_map"] = {}
            flt_t = var_filter_theme.get().strip()
            only_unp = var_only_unposted.get()
            for idx_item, p_it in enumerate(state["posts_cache"]):
                p_theme = self._extract_theme_name(p_it)
                if flt_t and flt_t != "すべて" and _normalize_theme_key(p_theme) != _normalize_theme_key(flt_t):
                    continue
                if only_unp and not self._is_unposted_item(p_it):
                    continue
                row_idx = p_it.get("_row_idx")
                sh_name = str(p_it.get("_sheet_name") or "").strip()
                iid = f"p_{idx_item}"
                state["post_iid_map"][iid] = (sh_name, row_idx)
                pid = p_it.get("ID") or p_it.get("id") or (row_idx - 1 if row_idx else "")
                slot_s = self._extract_time_slot(p_it) or "(空白:通常)"
                wd_s = self._extract_weekdays(p_it) or "(シート継承)"
                del_s = self._extract_delete_after(p_it) or "(残す)"
                txt_s = self._extract_post_text(p_it).replace("\n", " ")
                if len(txt_s) > 34:
                    txt_s = txt_s[:34] + "…"
                img_s = self._extract_raw_image(p_it) or "なし"
                top_s = self._extract_topic_or_community(p_it) or "なし"
                st_s = str(p_it.get("ステータス") or "未投稿").strip()
                post_tree.insert("", "end", iid=iid, values=(pid, p_theme or "(未設定)", txt_s, slot_s, wd_s, del_s, img_s, top_s, st_s))

        def load_account_view(*_args):
            acc_id, p_file = _cur_acc_and_xlsx()
            if not os.path.exists(p_file):
                wb = ensure_account_workbook(p_file, acc_id)
                wb.close()
            get_account_images_dir(acc_id, create=True)
            lbl_acc_file.config(text=f"📄 {os.path.basename(p_file)}  |  📁 images/{sanitize_account_folder_name(acc_id)}/<テーマ名>/")

            t_map = read_theme_settings_from_xlsx(p_file)
            posts = read_excel_records(p_file)
            state["themes_cache"] = t_map
            state["posts_cache"] = posts
            state["selected_theme_old"] = None
            state["selected_post_row_idx"] = None
            state["selected_post_sheet_name"] = None

            for iid in theme_tree.get_children():
                theme_tree.delete(iid)

            theme_names = []
            for key, t_info in t_map.items():
                tn = t_info["name"]
                theme_names.append(tn)
                get_account_images_dir(acc_id, create=True, theme_name=tn)
                p_cnt = sum(1 for p_it in posts if _normalize_theme_key(self._extract_theme_name(p_it)) == key)
                img_cnt = len(_count_theme_images(acc_id, tn))
                theme_tree.insert("", "end", iid=key, values=(tn, t_info["time_slot"], t_info.get("weekdays", "毎日"), t_info.get("interval_str", "120〜360分"), t_info.get("mode_str", "1: ランダム"), t_info["status"], f"{p_cnt}件 / {img_cnt}枚"))

            # 投稿シートにあるがテーマ設定に未登録のテーマ名も選択肢に含める
            for p_it in posts:
                pt = self._extract_theme_name(p_it)
                if pt and pt not in theme_names:
                    theme_names.append(pt)
                    get_account_images_dir(acc_id, create=True, theme_name=pt)

            cmb_filter_theme["values"] = ["すべて"] + theme_names
            if var_filter_theme.get() not in ["すべて"] + theme_names:
                var_filter_theme.set("すべて")
            cmb_p_theme["values"] = theme_names or ["基本"]
            if not var_p_theme.get().strip() or var_p_theme.get() not in (theme_names or ["基本"]):
                var_p_theme.set((theme_names or ["基本"])[0])

            render_post_tree()
            update_img_resolve_label()

        def on_theme_tree_select(_e=None):
            sel = theme_tree.selection()
            if not sel:
                return
            t_info = state["themes_cache"].get(sel[0])
            if not t_info:
                return
            state["selected_theme_old"] = t_info["name"]
            var_t_name.set(t_info["name"])
            var_t_slot.set(t_info["time_slot"])
            var_t_weekdays.set(t_info.get("weekdays", "毎日"))
            var_t_interval.set(t_info.get("interval_str", "120〜360分"))
            var_t_mode.set(t_info.get("mode_str", "1: ランダム"))
            var_t_status.set(t_info["status"])
            var_t_memo.set(t_info["memo"])
            var_filter_theme.set(t_info["name"])
            var_p_theme.set(t_info["name"])
            render_post_tree()

        def on_post_tree_select(_e=None):
            sel = post_tree.selection()
            if not sel:
                return
            sh_nm, row_idx = state["post_iid_map"].get(sel[0], ("", None))
            if row_idx is None:
                return
            target = next(
                (p_it for p_it in state["posts_cache"] if p_it.get("_row_idx") == row_idx and str(p_it.get("_sheet_name") or "").strip() == sh_nm),
                None,
            )
            if not target:
                return
            state["selected_post_row_idx"] = row_idx
            state["selected_post_sheet_name"] = sh_nm
            var_p_theme.set(self._extract_theme_name(target) or "基本")
            var_p_slot.set(self._extract_time_slot(target))
            var_p_weekdays.set(self._extract_weekdays(target))
            var_p_delete_after.set(self._extract_delete_after(target))
            var_p_topic.set(self._extract_topic_or_community(target))
            var_p_image.set(self._extract_raw_image(target))
            st_raw = str(target.get("ステータス") or "未投稿").strip()
            var_p_status.set(st_raw if st_raw in ["未投稿", "投稿完了", "投稿完了(削除済)", "エラー"] else "未投稿")
            txt_p_body.delete("1.0", "end")
            txt_p_body.insert("1.0", self._extract_post_text(target))
            update_img_resolve_label()

        def save_theme_clicked():
            acc_id, p_file = _cur_acc_and_xlsx()
            tn = var_t_name.get().strip()
            if not tn:
                messagebox.showwarning("入力エラー", "テーマ（シート）名を入力してください。")
                return
            old_nm = state.get("selected_theme_old")
            upsert_theme_setting_in_xlsx(
                p_file, acc_id, tn,
                time_slot=var_t_slot.get().strip() or "0:00-0:00",
                weekdays=var_t_weekdays.get().strip() or "毎日",
                interval=var_t_interval.get().strip() or "120〜360分",
                post_mode=var_t_mode.get().strip() or "1: ランダム",
                status=var_t_status.get(),
                memo=var_t_memo.get().strip(),
                old_theme_name=old_nm if (old_nm and old_nm in [t["name"] for t in state["themes_cache"].values()]) else None,
            )
            state["selected_theme_old"] = tn
            load_account_view()
            self.load_excel_data()
            lbl_btm_status.config(text=f"✅ @{acc_id} のシート「{tn}」を保存し、images/{sanitize_account_folder_name(acc_id)}/{sanitize_theme_folder_name(tn)}/ を作成しました", fg="#34d399")

        def delete_theme_clicked():
            acc_id, p_file = _cur_acc_and_xlsx()
            tn = var_t_name.get().strip()
            if not tn:
                return
            if not messagebox.askyesno("テーマシート削除", f"テーマシート「{tn}」をExcelから削除しますか？\n（※画像ファイル自体は消えません。シート内の投稿データも削除されます）"):
                return
            delete_theme_setting_from_xlsx(p_file, tn)
            var_t_name.set("")
            state["selected_theme_old"] = None
            load_account_view()
            self.load_excel_data()

        def open_theme_img_folder_clicked():
            acc_id, _ = _cur_acc_and_xlsx()
            tn = var_t_name.get().strip() or var_p_theme.get().strip() or None
            target_dir = get_account_images_dir(acc_id, create=True, theme_name=tn)
            try:
                os.startfile(target_dir)
            except Exception as ex:
                messagebox.showerror("エラー", f"フォルダを開けませんでした: {ex}")

        def pick_and_copy_image_for_post():
            acc_id, _ = _cur_acc_and_xlsx()
            t_nm = var_p_theme.get().strip() or "基本"
            if not var_p_theme.get().strip():
                var_p_theme.set("基本")
            src = filedialog.askopenfilename(
                title=f"この投稿に指定する画像を選択 (images/{acc_id}/{sanitize_theme_folder_name(t_nm)}/ にコピー)",
                filetypes=[("Image Files", "*.png;*.jpg;*.jpeg;*.webp;*.gif"), ("All Files", "*.*")],
                parent=dialog
            )
            if not src:
                return
            dest_dir = get_account_images_dir(acc_id, create=True, theme_name=t_nm)
            base_fn = os.path.basename(src)
            dest_path = os.path.join(dest_dir, base_fn)
            if os.path.abspath(src) != os.path.abspath(dest_path):
                if os.path.exists(dest_path) and os.path.getsize(src) != os.path.getsize(dest_path):
                    stem, ext = os.path.splitext(base_fn)
                    dest_path = os.path.join(dest_dir, f"{stem}_{int(time.time()) % 10000}{ext}")
                import shutil
                shutil.copy2(src, dest_path)
            var_p_image.set(os.path.basename(dest_path))
            update_img_resolve_label()
            lbl_btm_status.config(text=f"🖼️ 画像をテーマフォルダへ格納しました: images/{sanitize_account_folder_name(acc_id)}/{sanitize_theme_folder_name(t_nm)}/{os.path.basename(dest_path)}", fg="#34d399")

        def choose_existing_theme_image():
            acc_id, _ = _cur_acc_and_xlsx()
            t_nm = var_p_theme.get().strip() or "基本"
            imgs = _count_theme_images(acc_id, t_nm)
            if not imgs:
                messagebox.showinfo("画像がありません", f"テーマ「{t_nm}」の画像フォルダに画像がまだありません。\n「🖼️ 画像を選んで格納」から追加するか、フォルダに画像を入れてください。")
                return
            pick_win = tk.Toplevel(dialog)
            pick_win.title(f"テーマ「{t_nm}」の画像一覧")
            pick_win.geometry("420x360")
            pick_win.configure(bg="#18181b")
            pick_win.transient(dialog)
            pick_win.grab_set()
            tk.Label(pick_win, text=f"images/{sanitize_account_folder_name(acc_id)}/{sanitize_theme_folder_name(t_nm)}/ 内の画像:", font=("Segoe UI", 9, "bold"), fg="#e4e4e7", bg="#18181b", padx=12, pady=8).pack(anchor="w")
            lb = tk.Listbox(pick_win, bg="#09090b", fg="#ffffff", font=("Consolas", 10), selectbackground="#2563eb")
            lb.pack(fill="both", expand=True, padx=12, pady=4)
            for fn in imgs:
                lb.insert("end", fn)

            def _apply_pick():
                s = lb.curselection()
                if s:
                    var_p_image.set(lb.get(s[0]))
                    update_img_resolve_label()
                pick_win.destroy()

            lb.bind("<Double-Button-1>", lambda _e: _apply_pick())
            btn_f = tk.Frame(pick_win, bg="#09090b", padx=12, pady=8)
            btn_f.pack(side="bottom", fill="x")
            tk.Button(btn_f, text="この画像を指定", bg="#10b981", fg="#ffffff", font=("Segoe UI", 9, "bold"), padx=12, pady=4, relief="flat", command=_apply_pick).pack(side="right")
            tk.Button(btn_f, text="キャンセル", bg="#27272a", fg="#ffffff", font=("Segoe UI", 9), padx=10, pady=4, relief="flat", command=pick_win.destroy).pack(side="right", padx=6)

        def clear_post_form():
            state["selected_post_row_idx"] = None
            state["selected_post_sheet_name"] = None
            post_tree.selection_remove(post_tree.selection())
            var_p_slot.set("")
            var_p_weekdays.set("")
            var_p_delete_after.set("")
            var_p_topic.set("")
            var_p_image.set("")
            var_p_status.set("未投稿")
            txt_p_body.delete("1.0", "end")
            update_img_resolve_label()

        def save_post_clicked(as_new=False):
            acc_id, p_file = _cur_acc_and_xlsx()
            body_txt = txt_p_body.get("1.0", "end").strip()
            if not body_txt:
                messagebox.showwarning("入力エラー", "ポスト文章を入力してください。")
                return
            t_nm = var_p_theme.get().strip() or "基本"
            existing_themes = read_theme_settings_from_xlsx(p_file)
            if _normalize_theme_key(t_nm) not in existing_themes:
                upsert_theme_setting_in_xlsx(
                    p_file, acc_id, t_nm,
                    time_slot="0:00-0:00",
                    weekdays="毎日",
                    interval="120〜360分", status="有効"
                )
            else:
                get_account_images_dir(acc_id, create=True, theme_name=t_nm)

            row_target = None if as_new else state.get("selected_post_row_idx")
            sheet_target = None if as_new else state.get("selected_post_sheet_name")
            if not as_new and row_target is None:
                messagebox.showwarning("未選択", "更新する投稿を一覧から選択するか、「➕ 新規ポストとして追加」を押してください。")
                return
            post_payload = {
                "theme": t_nm,
                "text": body_txt,
                "topic": var_p_topic.get().strip(),
                "image": var_p_image.get().strip(),
                "time_slot": var_p_slot.get().strip(),
                "weekdays": var_p_weekdays.get().strip(),
                "delete_after": var_p_delete_after.get().strip(),
                "status": var_p_status.get() or "未投稿",
            }
            saved_row, saved_sheet = save_or_update_post_row_in_xlsx(p_file, acc_id, post_payload, row_idx=row_target, sheet_name=sheet_target)
            load_account_view()
            self.load_excel_data()
            matched_iid = next((k for k, v in state["post_iid_map"].items() if v == (saved_sheet, saved_row)), None)
            if matched_iid and matched_iid in post_tree.get_children():
                post_tree.selection_set(matched_iid)
                state["selected_post_row_idx"] = saved_row
                state["selected_post_sheet_name"] = saved_sheet
            lbl_btm_status.config(text=f"💾 @{acc_id} の投稿 (シート:{saved_sheet} 行{saved_row}) を保存しました", fg="#34d399")

        def delete_post_clicked():
            acc_id, p_file = _cur_acc_and_xlsx()
            row_idx = state.get("selected_post_row_idx")
            sh_nm = state.get("selected_post_sheet_name")
            if not row_idx:
                messagebox.showwarning("未選択", "削除する投稿を一覧から選択してください。")
                return
            if not messagebox.askyesno("削除確認", f"選択中の投稿 (シート:{sh_nm or '-'} 行 {row_idx}) を削除しますか？"):
                return
            delete_post_row_from_xlsx(p_file, row_idx, sheet_name=sh_nm)
            clear_post_form()
            load_account_view()
            self.load_excel_data()
            lbl_btm_status.config(text=f"🗑️ @{acc_id} の投稿 (シート:{sh_nm or '-'} 行{row_idx}) を削除しました", fg="#fbbf24")

        def reset_selected_post_status():
            var_p_status.set("未投稿")
            save_post_clicked(as_new=False)

        tk.Button(t_btns1, text="➕ シート(テーマ)追加 / 更新", bg="#db2777", fg="#ffffff", font=("Segoe UI", 9, "bold"), padx=10, pady=4, relief="flat", cursor="hand2", command=save_theme_clicked).pack(side="left", padx=(0, 6))
        tk.Button(t_btns1, text="🗑️ シート削除", bg="#7f1d1d", fg="#fca5a5", font=("Segoe UI", 9), padx=8, pady=4, relief="flat", cursor="hand2", command=delete_theme_clicked).pack(side="left")
        tk.Button(t_btns2, text="📂 このテーマの画像フォルダを開く", bg="#0f766e", fg="#ccfbf1", font=("Segoe UI", 9, "bold"), padx=10, pady=4, relief="flat", cursor="hand2", command=open_theme_img_folder_clicked).pack(side="left")
        tk.Button(t_btns2, text="🆕 新規シート入力", bg="#27272a", fg="#e4e4e7", font=("Segoe UI", 8), padx=8, pady=4, relief="flat", cursor="hand2", command=lambda: (state.__setitem__("selected_theme_old", None), var_t_name.set(""), var_t_slot.set("0:00-0:00"), var_t_weekdays.set("毎日"), var_t_interval.set("120〜360分"), var_t_mode.set("1: ランダム"), var_t_memo.set(""))).pack(side="right")

        tk.Button(pf_r2, text="🖼️ 画像を選んで格納", bg="#059669", fg="#ffffff", font=("Segoe UI", 8, "bold"), padx=8, pady=3, relief="flat", cursor="hand2", command=pick_and_copy_image_for_post).pack(side="left", padx=2)
        tk.Button(pf_r2, text="📁 フォルダから選択", bg="#2563eb", fg="#ffffff", font=("Segoe UI", 8, "bold"), padx=8, pady=3, relief="flat", cursor="hand2", command=choose_existing_theme_image).pack(side="left", padx=2)
        tk.Button(pf_r2, text="✖ 解除", bg="#27272a", fg="#fca5a5", font=("Segoe UI", 8), padx=6, pady=3, relief="flat", cursor="hand2", command=lambda: var_p_image.set("")).pack(side="left", padx=2)

        tk.Button(pf_r4, text="➕ 新規ポストとして追加", bg="#10b981", fg="#ffffff", font=("Segoe UI", 9, "bold"), padx=10, pady=5, relief="flat", cursor="hand2", command=lambda: save_post_clicked(as_new=True)).pack(side="left", padx=(0, 6))
        tk.Button(pf_r4, text="💾 選択ポストを更新保存", bg="#0284c7", fg="#ffffff", font=("Segoe UI", 9, "bold"), padx=10, pady=5, relief="flat", cursor="hand2", command=lambda: save_post_clicked(as_new=False)).pack(side="left", padx=(0, 6))
        tk.Button(pf_r4, text="🔁 未投稿に戻す", bg="#4f46e5", fg="#ffffff", font=("Segoe UI", 8, "bold"), padx=8, pady=5, relief="flat", cursor="hand2", command=reset_selected_post_status).pack(side="left", padx=(0, 6))
        tk.Button(pf_r4, text="🗑️ 削除", bg="#7f1d1d", fg="#fca5a5", font=("Segoe UI", 9), padx=8, pady=5, relief="flat", cursor="hand2", command=delete_post_clicked).pack(side="left")
        tk.Button(pf_r4, text="🧹 新規入力クリア", bg="#27272a", fg="#e4e4e7", font=("Segoe UI", 8), padx=8, pady=5, relief="flat", cursor="hand2", command=clear_post_form).pack(side="right")

        def _open_selected_account_excel():
            acc_id, pf = _cur_acc_and_xlsx()
            if pf:
                try:
                    if (not os.path.exists(pf)) or _workbook_needs_missing_sheets(pf):
                        _wb_open = ensure_account_workbook(pf, acc_id, preserve_existing=True)
                        _wb_open.close()
                except Exception:
                    pass
                os.startfile(pf)

        tk.Button(acc_bar, text="🔄 再読込", bg="#27272a", fg="#ffffff", font=("Segoe UI", 8, "bold"), padx=8, pady=3, relief="flat", cursor="hand2", command=load_account_view).pack(side="right", padx=3)
        tk.Button(acc_bar, text="📊 このアカウントのExcelを開く", bg="#262626", fg="#ffffff", font=("Segoe UI", 8), padx=8, pady=3, relief="flat", cursor="hand2", command=_open_selected_account_excel).pack(side="right", padx=3)
        tk.Button(acc_bar, text="🖼️ images/<アカウント>を開く", bg="#0f766e", fg="#ccfbf1", font=("Segoe UI", 8), padx=8, pady=3, relief="flat", cursor="hand2", command=lambda: os.startfile(get_account_images_dir(var_acc.get().strip(), create=True))).pack(side="right", padx=3)

        cmb_acc.bind("<<ComboboxSelected>>", load_account_view)
        cmb_filter_theme.bind("<<ComboboxSelected>>", lambda _e: render_post_tree())
        theme_tree.bind("<<TreeviewSelect>>", on_theme_tree_select)
        post_tree.bind("<<TreeviewSelect>>", on_post_tree_select)

        load_account_view()

    def open_posts_excel(self):
        sel = self._get_selected_account_record()
        first_id = str(sel.get("アカウントID") or sel.get("アカウント名") or "").strip().lstrip("@") if sel else ""
        posts_file = self._find_posts_file(first_id) if first_id else None
        if posts_file and os.path.exists(posts_file):
            try:
                if _workbook_needs_missing_sheets(posts_file):
                    _wb = ensure_account_workbook(posts_file, first_id, preserve_existing=True)
                    _wb.close()
            except Exception as _e_up:
                self.log(f"[WARN] '{os.path.basename(posts_file)}' の補完をスキップしました（Excelで開いている場合は閉じてから再度お試しください）: {_e_up}")
            os.startfile(posts_file)
        elif os.path.exists(self.account_config_path):
            os.startfile(self.account_config_path)
        else:
            messagebox.showwarning("警告", "投稿エクセルファイルが見つかりません。")

    def reset_all_posts_to_unposted(self):
        try:
            sel = self._get_selected_account_record()
            if not sel:
                messagebox.showwarning("警告", "アカウント情報.xlsx にアカウントが見つかりません。")
                return
            first_id = str(sel.get("アカウントID") or sel.get("アカウント名") or "").strip()
            posts_file = self._find_posts_file(first_id)
            if not posts_file or not os.path.exists(posts_file):
                messagebox.showwarning("警告", f"投稿ファイル '{posts_file}' が見つかりません。")
                return
            
            if not messagebox.askyesno("確認", f"'{os.path.basename(posts_file)}' の全ポストのステータスを『未投稿』に戻しますか？\n\n（再度先頭から自動投稿できるようになります）"):
                return
            
            reset_count = reset_posts_file_silent(posts_file)
            if reset_count > 0:
                self.log(f"[SUCCESS] '{os.path.basename(posts_file)}' の {reset_count} 件を『未投稿』にリセットしました！")
                self.load_excel_data()
                messagebox.showinfo("リセット完了", f"'{os.path.basename(posts_file)}' の {reset_count} 件を『未投稿』にリセットしました！\n\nこのまま「自動投稿を開始」を押すとブラウザが起動します。")
            else:
                self.log(f"[WARN] '{os.path.basename(posts_file)}' にリセット対象のポストがありませんでした。")
                messagebox.showwarning("警告", "リセット対象のポストが見つかりませんでした。")
        except Exception as e:
            self.log(f"[ERROR] ステータスリセット失敗: {e}")
            messagebox.showerror("エラー", f"ステータスのリセット中にエラーが発生しました:\n{e}\n\nエクセルが開いている場合は閉じてから再試行してください。")

    def open_base_dir(self):
        os.startfile(BASE_DIR)

    def open_log_dir(self):
        os.makedirs(LOG_DIR, exist_ok=True)
        try:
            os.startfile(LOG_DIR)
            self.log("[INFO] 📂 アカウント別ログフォルダ (log) を開きました。")
        except Exception as e:
            self.log(f"[WARN] フォルダを開けませんでした: {e}")

    def open_images_dir(self):
        os.makedirs(IMAGES_DIR, exist_ok=True)
        try:
            os.startfile(IMAGES_DIR)
            self.log("[INFO] 🖼️ アカウント別画像フォルダ (images) を開きました。")
        except Exception as e:
            self.log(f"[WARN] フォルダを開けませんでした: {e}")

    def open_error_screenshots_dir(self):
        ss_dir = SCREENSHOTS_DIR
        os.makedirs(ss_dir, exist_ok=True)
        try:
            os.startfile(ss_dir)
            self.log("[INFO] 📷 エラースクショフォルダ (スクショ) を開きました。")
        except Exception as e:
            self.log(f"[WARN] フォルダを開けませんでした: {e}")

    def open_error_log(self):
        log_file = os.path.join(BASE_DIR, "error_log.txt")
        if not os.path.exists(log_file):
            try:
                with open(log_file, "w", encoding="utf-8") as f:
                    f.write("=== Threads AutoPoster エラー診断ログ ===\nまだエラーは記録されていません。\n")
            except Exception:
                pass
        try:
            os.startfile(log_file)
            self.log("[INFO] 📝 エラーログファイル (error_log.txt) を開きました。")
        except Exception:
            try:
                import subprocess
                subprocess.Popen(["notepad.exe", log_file])
            except Exception as e:
                self.log(f"[WARN] ログを開けませんでした: {e}")

    def open_execution_log(self):
        log_file = os.path.join(BASE_DIR, "execution_log.txt")
        if not os.path.exists(log_file):
            try:
                with open(log_file, "w", encoding="utf-8") as f:
                    f.write("=== Threads AutoPoster 実行ログ ===\nまだログは記録されていません。\n")
            except Exception:
                pass
        try:
            os.startfile(log_file)
            self.log("[INFO] 📋 全実行ログファイル (execution_log.txt) を開きました。")
        except Exception:
            try:
                import subprocess
                subprocess.Popen(["notepad.exe", log_file])
            except Exception as e:
                self.log(f"[WARN] ログを開けませんでした: {e}")

    def manual_clean_profiles(self):
        """手動でのプロファイル完全初期化（キャッシュ・スパムフラグ消去）"""
        all_accounts = read_excel_records(self.account_config_path)
        valid_accounts = [acc for acc in all_accounts if str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip() != ""]
        if not valid_accounts:
            messagebox.showwarning("警告", "アカウント情報.xlsx に有効なアカウントが見つかりません。")
            return

        if not messagebox.askyesno(
            "プロファイル初期化（キャッシュ消去）の確認",
            "全アカウントのブラウザプロファイル（Cookie・LocalStorage・追跡指紋）を完全に初期化しますか？\n\n"
            "【初期化される内容】\n"
            "・Meta側の警告兆候・スパムフラグ付きCookie\n"
            "・蓄積されたブラウザキャッシュ・IndexedDB\n\n"
            "※「アカウント情報.xlsx」に auth_token が記入されている場合は、次回起動時に自動再ログインされます。\n\n"
            "実行しますか？"
        ):
            return

        cleaned_count = 0
        for acc in valid_accounts:
            acc_name = str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip()
            pf = self._find_posts_file(acc_name)
            custom_settings = read_account_settings_from_post_file(pf) if (pf and os.path.exists(pf)) else {}
            _, _, _, p_dir = _resolve_profile_dir_for_account(acc, custom_settings=custom_settings)
            clean_account_profile(acc_name, p_dir, reason="手動リクエストによる全初期化", log_func=self.log, full_reset=True)
            cleaned_count += 1

        messagebox.showinfo(
            "初期化完了",
            f"{cleaned_count} 件のアカウントプロファイルを初期化しました！\n\n"
            "次回からクリーンな状態で自動接続されます。"
        )

    def launch_custom_chrome_profile(self):
        """
        【Chrome カスタムプロファイル起動 (完全手動)】
        勝手なURL遷移・自動化フラグなしで純正Google Chromeを起動し、
        ユーザーが任意のサイト（X / Threads等）へ手動アクセス・手動ログインして情報を保持します。
        """
        import subprocess
        from tkinter import simpledialog

        default_name = ""
        sel_acc = self._get_selected_account_record()
        if sel_acc:
            sel_cid = str(sel_acc.get("アカウントID") or sel_acc.get("アカウント名") or "").strip().lstrip("@")
            sel_pf = self._find_posts_file(sel_cid)
            sel_cs = read_account_settings_from_post_file(sel_pf) if (sel_pf and os.path.exists(sel_pf)) else {}
            _, _, default_name, _ = _resolve_profile_dir_for_account(sel_acc, custom_settings=sel_cs)

        prof_input = simpledialog.askstring(
            "Chrome カスタムプロファイル起動ツール",
            "作成・使用するプロファイル名を入力してください:\n（例: wqwq1320）",
            initialvalue=default_name,
            parent=self.root
        )
        if not prof_input:
            return
        prof_name = re.sub(r'[\\/:*?"<>|]+', "", prof_input.strip().lstrip("@")).strip()
        if not prof_name:
            messagebox.showwarning("警告", "有効なプロファイル名を入力してください。")
            return

        prof_dir = os.path.join(BASE_DIR, "chrome_profiles", prof_name)
        os.makedirs(prof_dir, exist_ok=True)
        for lk in ("SingletonLock", "SingletonCookie", "SingletonSocket"):
            try:
                lp = os.path.join(prof_dir, lk)
                if os.path.exists(lp):
                    os.remove(lp)
            except Exception:
                pass

        chrome_candidates = [
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
        ]
        chrome_exe = next((c for c in chrome_candidates if c and os.path.exists(c)), None)
        if not chrome_exe:
            import shutil
            chrome_exe = shutil.which("chrome") or shutil.which("google-chrome")

        if not chrome_exe:
            py_launcher = os.path.join(BASE_DIR, "chrome_launcher.py")
            if os.path.exists(py_launcher):
                subprocess.Popen([sys.executable, py_launcher, prof_name], cwd=BASE_DIR)
                return
            exe_bat = os.path.join(BASE_DIR, "chrome_launcher.exe")
            if os.path.exists(exe_bat):
                subprocess.Popen([exe_bat, prof_name], cwd=BASE_DIR)
                return
            messagebox.showerror("エラー", "Google Chrome (chrome.exe) が見つかりませんでした。")
            return

        detect_and_mark_host_migration(prof_dir, account_name=prof_name, log_func=self.log)
        chrome_cmd = [chrome_exe, f"--user-data-dir={prof_dir}"]
        sel_proxy_str = extract_proxy_from_account(sel_acc) if sel_acc else ""
        sel_proxy_cfg = parse_playwright_proxy(sel_proxy_str)
        if sel_proxy_cfg and not sel_proxy_cfg.get("username"):
            chrome_cmd.append(f"--proxy-server={sel_proxy_cfg['server']}")
        elif sel_proxy_cfg and sel_proxy_cfg.get("username"):
            self.log("[INFO] ℹ️ 認証付きプロキシは純正Chrome手動起動のコマンド引数非対応のため、プロファイル起動後はアプリ内の「ブラウザでログイン」をご利用ください。")

        try:
            subprocess.Popen(chrome_cmd, cwd=BASE_DIR)
            self.log("=" * 60)
            self.log(f"[INFO] 🛠️ 【Chrome手動起動】プロファイル『{prof_name}』を起動しました。")
            self.log(f"[INFO] 📂 保存先: {prof_dir}")
            self.log("[INFO] 💡 サイトは自動で開きません。ご自身でログインしたいサイトを開いて手動ログインし、完了後にChromeを閉じてください。")
            self.log("=" * 60)
        except Exception as e:
            messagebox.showerror("起動エラー", f"Chromeの起動に失敗しました:\n{e}")

    def open_browser_for_login(self):
        if not os.path.exists(self.account_config_path):
            messagebox.showerror("エラー", f"'{self.account_config_path}' が見つかりません。")
            return

        self.log("=" * 60)
        self.log("[INFO] 🌐 【初回手動ログイン・セッション永続化ブラウザ】を起動します...")
        self.log("[INFO] 💡 画面が開いたら、ブラウザ上でID/PW入力やreCAPTCHA（画像認証）を手動で完了してください。")
        self.log("[INFO] 💡 一度ログインが完了すれば、セッション情報が永続保存され【次回以降は完全自動】になります！")
        self.log("=" * 60)

        self.btn_browser_login.config(state="disabled")
        self.btn_start.config(state="disabled")

        def _worker():
            try:
                from playwright.sync_api import sync_playwright
                first_acc = self._get_selected_account_record()
                if not first_acc:
                    self.log("[WARN] アカウント情報.xlsx に有効なアカウントがありません。")
                    return
                account_name = str(first_acc.get("アカウントID") or first_acc.get("アカウント名") or "").strip()
                clean_acc_id = account_name.lstrip("@").strip()
                pf_login = self._find_posts_file(clean_acc_id)
                cs_login = read_account_settings_from_post_file(pf_login) if (pf_login and os.path.exists(pf_login)) else {}
                _, clean_acc_id, _, profile_dir = _resolve_profile_dir_for_account(first_acc, custom_settings=cs_login)
                os.makedirs(profile_dir, exist_ok=True)

                proxy_str = extract_proxy_from_account(first_acc)
                with sync_playwright() as p:
                    context = safe_launch_persistent_context(p, profile_dir, headless=False, log_func=self.log, proxy_str=proxy_str)
                    self.current_context = context
                    
                    token = str(first_acc.get("auth_token") or first_acc.get("Authトークン_sessionid") or first_acc.get("sessionid") or "").strip()
                    if token:
                        inject_session_cookies(context, token, account_name, log_func=self.log)

                    page = context.pages[0] if context.pages else context.new_page()
                    self.current_page = page

                    # 初回ログイン画面またはThreadsホームへアクセス
                    initial_url = "https://www.threads.net/login" if not token else "https://www.threads.net/"
                    try:
                        page.goto(initial_url, timeout=45000, wait_until="domcontentloaded")
                    except Exception:
                        pass

                    clean_pw = str(first_acc.get("パスワード") or first_acc.get("password") or "").strip()
                    # ログイン画面の自動入力補助（ID・パスワードの手間を最小限に）
                    if clean_pw and not token:
                        try:
                            time.sleep(1.5)
                            u_loc, p_loc = find_login_form_inputs(page, timeout_sec=3)
                            if not u_loc:
                                for sso_sel in [
                                    'button:has-text("Instagramアカウントでログイン")',
                                    'button:has-text("Instagramでログイン")',
                                    'div[role="button"]:has-text("Instagramアカウントでログイン")',
                                    'div[role="button"]:has-text("Instagramでログイン")'
                                ]:
                                    try:
                                        s_btn = page.locator(sso_sel).first
                                        if s_btn.is_visible(timeout=300):
                                            s_btn.click()
                                            time.sleep(1.5)
                                            u_loc, p_loc = find_login_form_inputs(page, timeout_sec=4)
                                            if u_loc:
                                                break
                                    except Exception:
                                        pass
                            if u_loc and p_loc:
                                u_loc.fill(clean_acc_id)
                                p_loc.fill(clean_pw)
                                self.log(f"[INFO] ✍️ [{account_name}] ExcelのIDとパスワードを自動入力しました。画面にreCAPTCHA（画像認証）が表示された場合は手動で解除してください。")
                        except Exception:
                            pass

                    self.log(f"[INFO] 👤 [{account_name}] 手動ログイン待機モード稼働中 (URL: {page.url})")
                    self.log("[INFO] 👉 開いたブラウザでログイン操作（reCAPTCHA画像選択など）を行ってください。")
                    self.root.after(0, lambda: self.status_lbl.config(text=f"👤 @{account_name} 初回手動ログイン操作待機中...", fg="#38bdf8"))
                    self.root.after(0, lambda: self.btn_stop.config(state="normal"))

                    login_detected = False
                    last_captured_session = token

                    # ユーザーの手動ログイン操作を最大600秒間（10分間）リアルタイム常時監視（勝手なURLリダイレクトは行わない）
                    for _ in range(600):
                        if page.is_closed() or self.stop_requested:
                            break

                        try:
                            cur_page_url = (page.url or "").lower()
                            # 1. Cookieのsessionid検知
                            cks = context.cookies(["https://www.threads.com", "https://www.threads.net", "https://www.instagram.com"])
                            cur_sess = _extract_preferred_sessionid(cks) or None
                            
                            # 2. Threadsホーム画面到達検知
                            is_threads_ok, reason = detect_threads_logged_in(page)

                            # 誤検知ガード: recaptchaやログイン認証中はまだ完了とみなさない
                            is_in_challenge = any(k in cur_page_url for k in ["recaptcha", "auth_platform", "challenge", "checkpoint", "/login"])

                            if ((cur_sess and not is_in_challenge) or is_threads_ok):
                                if cur_sess:
                                    last_captured_session = cur_sess
                                auto_refresh_and_save_session(context, account_name, profile_dir, self.account_config_path, log_func=self.log)
                                self.log("=" * 60)
                                self.log(f"[SUCCESS] 🎉 [{account_name}] 【初回手動ログイン大成功！】セッション情報をプロファイルとExcelへ永続保存しました！")
                                self.log(f"[SUCCESS] 🚀 次回以降は【完全自動】でログインされます。")
                                self.log("=" * 60)
                                login_detected = True
                                self.root.after(0, lambda acc=account_name: messagebox.showinfo(
                                    "手動ログイン成功",
                                    f"@{acc} の初回ログインとセッション永続化が完了しました！\n\n"
                                    "プロファイルと「アカウント情報.xlsx」にセッション情報が保存されました。\n"
                                    "次回以降は再ログインなしで、完全自動でログイン・投稿されます！\n\n"
                                    "※このブラウザウィンドウは閉じていただいて構いません。"
                                ))
                                break
                        except Exception:
                            pass

                        time.sleep(1.0)

                    # 終了時にも念のため最新状態を保存
                    try:
                        auto_refresh_and_save_session(context, account_name, profile_dir, self.account_config_path, log_func=self.log)
                    except Exception:
                        pass
                    try:
                        context.close()
                    except Exception:
                        pass
            except Exception as e:
                self.log(f"[ERROR] ログインブラウザ起動エラー: {e}")
            finally:
                self.current_context = None
                self.current_page = None
                self.stop_requested = False
                self.root.after(0, lambda: self.btn_browser_login.config(state="normal"))
                self.root.after(0, lambda: self.btn_start.config(state="normal"))
                self.root.after(0, lambda: self.btn_stop.config(state="disabled"))
                self.root.after(0, lambda: self.status_lbl.config(text="● 待機中", fg="#10b981"))
                self.root.after(0, self.load_excel_data)

        threading.Thread(target=_worker, daemon=True).start()

    def open_browser_for_profile_edit(self):
        """【プロフィール編集】Chromeを起動してログイン済みThreadsのプロフィール画面を開き、ユーザーが手動編集できるようにウィンドウを維持"""
        if not os.path.exists(self.account_config_path):
            messagebox.showerror("エラー", f"'{self.account_config_path}' が見つかりません。")
            return

        target_acc = self._get_selected_account_record()
        if not target_acc:
            messagebox.showwarning("警告", "アカウント情報.xlsx に有効なアカウントが見つかりません。")
            return

        pf_edit = self._find_posts_file(str(target_acc.get("アカウントID") or target_acc.get("アカウント名") or "").strip().lstrip("@"))
        cs_edit = read_account_settings_from_post_file(pf_edit) if (pf_edit and os.path.exists(pf_edit)) else {}
        _, target_acc_name, prof_name, prof_dir = _resolve_profile_dir_for_account(target_acc, custom_settings=cs_edit)
        os.makedirs(prof_dir, exist_ok=True)

        self.log(f"[INFO] 👤 @{target_acc_name} のプロフィール編集用ブラウザを起動しています...")
        self.btn_edit_profile.config(state="disabled")
        self.btn_browser_login.config(state="disabled")
        self.btn_start.config(state="disabled")
        self.btn_stop.config(state="normal")
        self.status_lbl.config(text=f"👤 @{target_acc_name} プロフィール編集・手動操作中", fg="#38bdf8")

        def _worker():
            try:
                from playwright.sync_api import sync_playwright
                proxy_str = extract_proxy_from_account(target_acc)
                with sync_playwright() as p:
                    context = safe_launch_persistent_context(p, prof_dir, headless=False, log_func=self.log, proxy_str=proxy_str)
                    self.current_context = context
                    page = context.pages[0] if context.pages else context.new_page()
                    self.current_page = page

                    token = str(target_acc.get("auth_token") or target_acc.get("Authトークン_sessionid") or target_acc.get("sessionid") or "").strip()
                    if token:
                        inject_session_cookies(context, token, target_acc_name, log_func=self.log)

                    safe_goto_threads(page, context, token, target_acc_name, log_func=self.log, timeout=60000)
                    time.sleep(2)

                    try:
                        clean_id = target_acc_name.lstrip('@')
                        page.goto(f"https://www.threads.net/@{clean_id}", wait_until="domcontentloaded", timeout=30000)
                    except Exception:
                        pass

                    self.log("=" * 60)
                    self.log(f"[SUCCESS] 👤 @{target_acc_name} のプロフィール画面を開きました！")
                    self.log("[INFO] 💡 画面上の「プロフィールを編集」ボタンから、自己紹介・名前・リンク・アイコン等を自由に変更していただけます。")
                    self.log("[INFO] 🚪 編集が終わったら、ブラウザの「×」ボタンを押して閉じるか、「⏹ 停止」を押してください。")
                    self.log("=" * 60)

                    while not page.is_closed() and not self.stop_requested:
                        time.sleep(0.5)

                    try:
                        auto_refresh_and_save_session(context, target_acc_name, prof_dir, self.account_config_path, log_func=self.log)
                        self.log(f"[SUCCESS] 💾 @{target_acc_name} の最新Cookie・セッション情報を自動保存しました！")
                    except Exception:
                        pass

                    try:
                        context.close()
                    except Exception:
                        pass
            except Exception as ex:
                self.log(f"[ERROR] プロフィール編集ブラウザエラー: {ex}")
            finally:
                self.current_context = None
                self.current_page = None
                self.stop_requested = False
                self.root.after(0, lambda: self.btn_edit_profile.config(state="normal"))
                self.root.after(0, lambda: self.btn_browser_login.config(state="normal"))
                self.root.after(0, lambda: self.btn_start.config(state="normal"))
                self.root.after(0, lambda: self.btn_stop.config(state="disabled"))
                self.root.after(0, lambda: self.status_lbl.config(text="● 待機中", fg="#10b981"))
                self.root.after(0, self.load_excel_data)

        threading.Thread(target=_worker, daemon=True).start()

    def _wait_for_user_in_open_browser(self, page, context, account_name, profile_dir):
        """
        停止ボタンが押された際、ユーザーがブラウザ上でプロフィール編集や手動操作を行えるよう
        ウィンドウを閉じずに維持し、ユーザーが手動で閉じるか再開するまで待機します。
        """
        self.root.after(0, lambda: self.status_lbl.config(text=f"⏸️ 停止中: @{account_name} 手動操作可能", fg="#f59e0b"))
        self.root.after(0, lambda: self.btn_start.config(state="normal"))
        self.root.after(0, lambda: self.btn_stop.config(state="disabled"))
        self.log(f"[INFO] ⏸️ @{account_name} のブラウザウィンドウを開いたまま待機中（プロフィール編集などの手動操作が可能です）...")

        clean_id = account_name.lstrip('@')
        self.log(f"[INFO] 🔗 プロフィール画面URL: https://www.threads.net/@{clean_id}")

        while not self.is_running:
            try:
                if page.is_closed() or (hasattr(context, "is_closed") and context.is_closed()):
                    self.log(f"[INFO] 👤 @{account_name} のブラウザがユーザーにより閉じられました。")
                    break
            except Exception:
                break
            time.sleep(0.5)

        # 最新セッションとCookieを自動保存
        try:
            if not page.is_closed():
                auto_refresh_and_save_session(context, account_name, profile_dir, self.account_config_path, log_func=self.log)
        except Exception:
            pass

    def open_fixed_ai_window_action(self):
        """AI生成専用の固定Chromeウィンドウ (chrome_profiles/_ai_window, CDP:9333) を起動または再利用表示する"""
        sel_rec = self._get_selected_account_record()
        initial_url = AI_ENGINE_DEFAULTS["duckai"]["web_url"]
        engine_used = "duckai"
        if sel_rec:
            cid = str(sel_rec.get("アカウントID") or sel_rec.get("アカウント名") or "").strip().lstrip("@")
            pf = self._find_posts_file(cid)
            if pf and os.path.exists(pf):
                ai_cfg = read_ai_post_config_from_xlsx(pf)
                eng_list = _parse_engine_list(ai_cfg.get("engine") or "duckai", default_fallback="duckai")
                eng = eng_list[0] if eng_list else "duckai"
                engine_used = eng
                w_url = (AI_ENGINE_DEFAULTS.get(eng) or {}).get("web_url")
                if w_url and w_url != "about:blank":
                    initial_url = w_url

        def _bg():
            try:
                already_open = is_ai_cdp_port_open(AI_WINDOW_CDP_PORT)
                ok, prof_dir = ensure_fixed_ai_window_launched(
                    base_dir=BASE_DIR,
                    cdp_port=AI_WINDOW_CDP_PORT,
                    initial_url=initial_url,
                    log_func=self.log,
                )
                if ok:
                    msg = (
                        f"AI専用ウィンドウ（固定）は既に起動中です！\n\n"
                        if already_open else
                        f"AI専用ウィンドウ（固定）を起動しました！\n\n"
                    ) + (
                        f"・固定プロファイル: chrome_profiles/{AI_WINDOW_PROFILE_NAME}\n"
                        f"・CDP連携ポート: {AI_WINDOW_CDP_PORT}\n"
                        f"・初期エンジンURL ({engine_used}): {initial_url}\n\n"
                        "※ Threads投稿用アカウントのブラウザ窓（chrome_profiles/<アカウント名>）とは完全に分離されており、"
                        "投稿完了後もこのAI専用ウィンドウは固定されたまま残ります。\n"
                        "Web AI（ChatGPT / Gemini / Claude / Grok / DeepSeek 等）を使う場合は、このウィンドウ内で事前にログインしてください。"
                    )
                    self.root.after(0, lambda: messagebox.showinfo("🧠 AI専用ウィンドウ (固定)", msg, parent=self.root))
                else:
                    self.root.after(0, lambda: messagebox.showwarning("確認", f"Chrome (chrome_profiles/{AI_WINDOW_PROFILE_NAME}) を起動しましたが、CDP応答待機がタイムアウトしました。", parent=self.root))
            except Exception as e_aiw:
                self.log(f"[ERROR] AI専用ウィンドウ起動エラー: {e_aiw}")
                self.root.after(0, lambda err=e_aiw: messagebox.showerror("起動エラー", f"AI専用ウィンドウを起動できませんでした:\n{err}", parent=self.root))

        threading.Thread(target=_bg, daemon=True).start()

    def open_auto_delete_manager(self):
        """選択中アカウント（@アカウント名）から固定・AI双方の自動削除ルールを直接設定・保存するダイアログ"""
        all_accounts = read_excel_records(self.account_config_path) if os.path.exists(self.account_config_path) else []
        valid_accounts = [
            str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip().lstrip("@")
            for acc in all_accounts
            if str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip() not in ("", "nan", "None")
        ]
        if not valid_accounts:
            messagebox.showwarning("警告", "アカウント情報.xlsx にアカウントが見つかりません。")
            return

        sel_rec = self._get_selected_account_record()
        default_acc = str(sel_rec.get("アカウントID") or sel_rec.get("アカウント名") or "").strip().lstrip("@") if sel_rec else valid_accounts[0]
        if default_acc not in valid_accounts:
            default_acc = valid_accounts[0]

        dialog = tk.Toplevel(self.root)
        dialog.title("🗑️ アカウント別 自動削除設定 (固定ポスト / AIポスト)")
        dialog.geometry("880x620")
        dialog.minsize(780, 560)
        dialog.configure(bg="#18181b")
        dialog.transient(self.root)
        dialog.grab_set()

        hdr = tk.Frame(dialog, bg="#09090b", padx=16, pady=12)
        hdr.pack(side="top", fill="x")
        tk.Label(hdr, text="🗑️ 自動削除設定 (アカウント名から 固定・AI とも個別に設定)", font=("Segoe UI", 12, "bold"), fg="#ffffff", bg="#09090b").pack(side="left")

        acc_bar = tk.Frame(dialog, bg="#18181b", padx=16, pady=8)
        acc_bar.pack(side="top", fill="x")
        tk.Label(acc_bar, text="🎯 対象アカウント (@):", font=("Segoe UI", 9, "bold"), fg="#facc15", bg="#18181b").pack(side="left")
        var_acc = tk.StringVar(value=default_acc)
        cmb_acc = ttk.Combobox(acc_bar, textvariable=var_acc, values=valid_accounts, state="readonly", width=24)
        cmb_acc.pack(side="left", padx=(6, 12))
        lbl_xlsx = tk.Label(acc_bar, text="", font=("Segoe UI", 9), fg="#38bdf8", bg="#18181b")
        lbl_xlsx.pack(side="left")
        lbl_queue = tk.Label(acc_bar, text="", font=("Segoe UI", 9, "bold"), fg="#f472b6", bg="#18181b")
        lbl_queue.pack(side="right")

        btm_bar = tk.Frame(dialog, bg="#09090b", padx=16, pady=10)
        btm_bar.pack(side="bottom", fill="x")
        lbl_status = tk.Label(btm_bar, text="設定は <アカウント名>.xlsx の『自動削除設定』シートに保存されます。", font=("Segoe UI", 9), fg="#94a3b8", bg="#09090b")
        lbl_status.pack(side="left")
        tk.Button(btm_bar, text="閉じる", bg="#27272a", fg="#ffffff", font=("Segoe UI", 9, "bold"), padx=14, pady=5, relief="flat", cursor="hand2", command=dialog.destroy).pack(side="right", padx=(6, 0))

        body = tk.Frame(dialog, bg="#18181b", padx=16, pady=6)
        body.pack(side="top", fill="both", expand=True)

        info_lbl = tk.Label(
            body,
            text="※ 固定ポストは各行の『削除時間』が空欄のときに適用（行に個別記入がある場合は行側が優先／「0」でその行だけ残す）。\n※ AIポストは『AIポスト自動削除』を 1=ON にするとAI生成投稿後に自動削除予約されます。",
            font=("Segoe UI", 8),
            fg="#cbd5e1",
            bg="#27272a",
            justify="left",
            anchor="w",
            padx=10,
            pady=8,
        )
        info_lbl.pack(fill="x", pady=(0, 10))

        # 状態変数
        rule_vars = {}
        for kind, title_txt, desc_txt, accent in (
            ("fixed", " 📌 固定ポスト自動削除（基本・各テーマシート） ", "固定ポスト（基本・各テーマシート）投稿後の自動削除（※各行「削除時間」空欄時に適用）", "#38bdf8"),
            ("ai", " 🤖 AIポスト自動削除（AIポストシート） ", "AIポスト投稿後の自動削除（1=ONでAI生成投稿を自動削除）", "#c084fc"),
        ):
            lf = tk.LabelFrame(body, text=title_txt, font=("Segoe UI", 10, "bold"), fg=accent, bg="#18181b", padx=12, pady=10)
            lf.pack(fill="x", pady=(0, 10))
            tk.Label(lf, text=desc_txt, font=("Segoe UI", 8), fg="#94a3b8", bg="#18181b", anchor="w").pack(fill="x", pady=(0, 8))

            grid_f = tk.Frame(lf, bg="#18181b")
            grid_f.pack(fill="x")

            v_on = tk.BooleanVar(value=False)
            v_min = tk.StringVar(value="30")
            v_max = tk.StringVar(value="60")
            v_cnt = tk.StringVar(value="0")
            v_unit = tk.StringVar(value="分")
            rule_vars[kind] = {"enabled": v_on, "min": v_min, "max": v_max, "cnt": v_cnt, "unit": v_unit}

            # Col 1: ON/OFF
            f_c1 = tk.Frame(grid_f, bg="#18181b")
            f_c1.grid(row=0, column=0, padx=(0, 12), sticky="w")
            tk.Label(f_c1, text="自動削除(1=ON/0=OFF)", font=("Segoe UI", 8, "bold"), fg="#fda4af", bg="#18181b").pack(anchor="w")
            chk = tk.Checkbutton(
                f_c1,
                text="ON (1=自動削除する)",
                variable=v_on,
                bg="#18181b",
                fg="#34d399",
                selectcolor="#09090b",
                activebackground="#18181b",
                activeforeground="#34d399",
                font=("Segoe UI", 9, "bold"),
                cursor="hand2",
            )
            chk.pack(anchor="w", pady=(2, 0))

            # Col 2: min
            f_c2 = tk.Frame(grid_f, bg="#18181b")
            f_c2.grid(row=0, column=1, padx=(0, 12), sticky="w")
            tk.Label(f_c2, text="削除までの最小時間", font=("Segoe UI", 8, "bold"), fg="#5eead4", bg="#18181b").pack(anchor="w")
            tk.Entry(f_c2, textvariable=v_min, width=10, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 10)).pack(anchor="w", pady=(2, 0))

            # Col 3: max
            f_c3 = tk.Frame(grid_f, bg="#18181b")
            f_c3.grid(row=0, column=2, padx=(0, 12), sticky="w")
            tk.Label(f_c3, text="削除までの最大時間", font=("Segoe UI", 8, "bold"), fg="#5eead4", bg="#18181b").pack(anchor="w")
            tk.Entry(f_c3, textvariable=v_max, width=10, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 10)).pack(anchor="w", pady=(2, 0))

            # Col 4: max count per run
            f_c4 = tk.Frame(grid_f, bg="#18181b")
            f_c4.grid(row=0, column=3, padx=(0, 12), sticky="w")
            tk.Label(f_c4, text="1回の最大削除件数(0=全件)", font=("Segoe UI", 8, "bold"), fg="#7dd3fc", bg="#18181b").pack(anchor="w")
            tk.Entry(f_c4, textvariable=v_cnt, width=10, bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 10)).pack(anchor="w", pady=(2, 0))

            # Col 5: unit
            f_c5 = tk.Frame(grid_f, bg="#18181b")
            f_c5.grid(row=0, column=4, sticky="w")
            tk.Label(f_c5, text="時間単位(分/秒/時間)", font=("Segoe UI", 8, "bold"), fg="#fcd34d", bg="#18181b").pack(anchor="w")
            ttk.Combobox(f_c5, textvariable=v_unit, values=["分", "秒", "時間"], state="readonly", width=8).pack(anchor="w", pady=(2, 0))

        def _collect_payload():
            out = {}
            for kind in ("fixed", "ai"):
                rv = rule_vars[kind]
                out[kind] = _normalize_auto_delete_rule(
                    {
                        "enabled": rv["enabled"].get(),
                        "min_time": rv["min"].get(),
                        "max_time": rv["max"].get(),
                        "max_count_per_run": rv["cnt"].get(),
                        "unit": rv["unit"].get(),
                    },
                    kind,
                )
            return out

        def _load_target_account(*_):
            aid = var_acc.get().strip().lstrip("@")
            pf = self._find_posts_file(aid)
            if not pf or not os.path.exists(pf):
                pf = os.path.join(BASE_DIR, f"{sanitize_account_folder_name(aid)}.xlsx")
            lbl_xlsx.config(text=f"📄 {os.path.basename(pf)}" if os.path.exists(pf) else f"🆕 新規作成: {os.path.basename(pf)}")
            cfg = read_auto_delete_settings_from_xlsx(pf) if os.path.exists(pf) else DEFAULT_AUTO_DELETE_RULES
            for kind in ("fixed", "ai"):
                r = _normalize_auto_delete_rule(cfg.get(kind), kind)
                rv = rule_vars[kind]
                rv["enabled"].set(bool(r["enabled"]))
                rv["min"].set(str(r["min_time"]))
                rv["max"].set(str(r["max_time"]))
                rv["cnt"].set(str(r["max_count_per_run"]))
                rv["unit"].set(r["unit"])
            prof_p = os.path.join(BASE_DIR, "chrome_profiles", sanitize_account_folder_name(aid))
            q_jobs = load_pending_deletes(prof_p)
            lbl_queue.config(text=f"削除予約待機: {len(q_jobs)} 件")

        def _save_current():
            aid = var_acc.get().strip().lstrip("@")
            pf = self._find_posts_file(aid)
            if not pf or not os.path.exists(pf):
                pf = os.path.join(BASE_DIR, f"{sanitize_account_folder_name(aid)}.xlsx")
                wb_n = ensure_account_workbook(pf, aid)
                wb_n.close()
            payload = _collect_payload()
            if save_auto_delete_settings_to_xlsx(pf, payload):
                summ = format_auto_delete_summary(payload)
                lbl_status.config(text=f"✅ @{aid} の『{os.path.basename(pf)}』に保存しました: {summ}", fg="#34d399")
                self.log(f"[SUCCESS] 🗑️ [@{aid}] 自動削除設定を保存しました: {summ}")
                self.var_selected_main_account.set(f"@{aid}")
                self.load_excel_data(silent=True)
            else:
                messagebox.showerror("保存エラー", f"『{os.path.basename(pf)}』への保存に失敗しました。", parent=dialog)

        def _apply_all_accounts():
            payload = _collect_payload()
            summ = format_auto_delete_summary(payload)
            if not messagebox.askyesno("全アカウントへ一括適用", f"現在の設定（{summ}）を全 {len(valid_accounts)} 件のアカウントへ一括保存しますか？", parent=dialog):
                return
            ok_cnt = 0
            for aid in valid_accounts:
                pf = self._find_posts_file(aid)
                if not pf or not os.path.exists(pf):
                    pf = os.path.join(BASE_DIR, f"{sanitize_account_folder_name(aid)}.xlsx")
                    wb_n = ensure_account_workbook(pf, aid)
                    wb_n.close()
                if save_auto_delete_settings_to_xlsx(pf, payload):
                    ok_cnt += 1
            lbl_status.config(text=f"✅ 全 {ok_cnt} 件のアカウントへ一括保存しました！", fg="#34d399")
            self.log(f"[SUCCESS] 🗑️ 全 {ok_cnt} 件のアカウントへ自動削除設定を一括保存しました: {summ}")
            self.load_excel_data(silent=True)

        def _clear_queue():
            aid = var_acc.get().strip().lstrip("@")
            prof_p = os.path.join(BASE_DIR, "chrome_profiles", sanitize_account_folder_name(aid))
            q_jobs = load_pending_deletes(prof_p)
            if not q_jobs:
                messagebox.showinfo("確認", f"@{aid} に削除予約中のポストはありません。", parent=dialog)
                return
            if messagebox.askyesno("削除予約キューのクリア", f"@{aid} の削除予約中 {len(q_jobs)} 件をすべてキャンセルしますか？", parent=dialog):
                save_pending_deletes(prof_p, [])
                lbl_queue.config(text="削除予約待機: 0 件")
                self.log(f"[INFO] 🗑️ [@{aid}] 削除予約キューをクリアしました ({len(q_jobs)}件)。")
                self.load_excel_data(silent=True)

        btn_row = tk.Frame(body, bg="#18181b")
        btn_row.pack(fill="x", pady=(4, 0))
        tk.Button(btn_row, text="💾 このアカウントに保存", font=("Segoe UI", 10, "bold"), bg="#059669", fg="#ffffff", padx=16, pady=6, relief="flat", cursor="hand2", command=_save_current).pack(side="left", padx=(0, 8))
        tk.Button(btn_row, text="📋 全アカウントへ一括適用", font=("Segoe UI", 9, "bold"), bg="#0284c7", fg="#ffffff", padx=12, pady=6, relief="flat", cursor="hand2", command=_apply_all_accounts).pack(side="left", padx=(0, 8))
        tk.Button(btn_row, text="🧹 待機中の削除予約をクリア", font=("Segoe UI", 9, "bold"), bg="#3f3f46", fg="#f4f4f5", padx=12, pady=6, relief="flat", cursor="hand2", command=_clear_queue).pack(side="right")

        cmb_acc.bind("<<ComboboxSelected>>", _load_target_account)
        _load_target_account()

    def open_ai_post_manager(self):
        """固定ポストとは完全独立したアカウント別『AIポスト』設定・プロンプト・テスト生成ダイアログ"""
        all_accounts = read_excel_records(self.account_config_path) if os.path.exists(self.account_config_path) else []
        valid_accounts = [
            str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip().lstrip("@")
            for acc in all_accounts
            if str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip() not in ("", "nan", "None")
        ]
        if not valid_accounts:
            messagebox.showwarning("警告", "アカウント情報.xlsx にアカウントが見つかりません。")
            return

        sel_rec = self._get_selected_account_record()
        default_acc = str(sel_rec.get("アカウントID") or sel_rec.get("アカウント名") or "").strip().lstrip("@") if sel_rec else valid_accounts[0]
        if default_acc not in valid_accounts:
            default_acc = valid_accounts[0]

        dialog = tk.Toplevel(self.root)
        dialog.title("🤖 AIポスト設定・プロンプト管理 (固定ポストとは完全別枠)")
        dialog.geometry("1180x780")
        dialog.minsize(960, 620)
        dialog.configure(bg="#18181b")
        dialog.transient(self.root)
        dialog.grab_set()

        hdr = tk.Frame(dialog, bg="#09090b", padx=16, pady=10)
        hdr.pack(side="top", fill="x")
        tk.Label(hdr, text="🤖 アカウント別 AIポスト設定 (固定ポストとは完全別スケジュール・別シート)", font=("Segoe UI", 12, "bold"), fg="#ffffff", bg="#09090b").pack(side="left")

        banner = tk.Frame(dialog, bg="#1e1b4b", padx=14, pady=6)
        banner.pack(side="top", fill="x", padx=16, pady=(6, 0))
        tk.Label(
            banner,
            text=f"🪟 ウィンドウ完全分離仕様: AI生成用Windowは『chrome_profiles/{AI_WINDOW_PROFILE_NAME} (CDP:{AI_WINDOW_CDP_PORT})』に固定 / 投稿実行は各アカウント別Window『chrome_profiles/<アカウント名>』で独立起動します。",
            font=("Segoe UI", 8, "bold"),
            fg="#c7d2fe",
            bg="#1e1b4b",
            anchor="w",
        ).pack(side="left", fill="x", expand=True)
        tk.Button(
            banner,
            text="🧠 AI専用Window起動(固定)",
            font=("Segoe UI", 8, "bold"),
            bg="#4338ca",
            fg="#ffffff",
            padx=10,
            pady=2,
            relief="flat",
            cursor="hand2",
            command=self.open_fixed_ai_window_action,
        ).pack(side="right")

        acc_bar = tk.Frame(dialog, bg="#18181b", padx=16, pady=6)
        acc_bar.pack(side="top", fill="x")
        tk.Label(acc_bar, text="対象アカウント:", font=("Segoe UI", 9, "bold"), fg="#facc15", bg="#18181b").pack(side="left")
        var_acc = tk.StringVar(value=default_acc)
        cmb_acc = ttk.Combobox(acc_bar, textvariable=var_acc, values=valid_accounts, state="readonly", width=22)
        cmb_acc.pack(side="left", padx=(6, 12))
        lbl_xlsx = tk.Label(acc_bar, text="", font=("Segoe UI", 9), fg="#38bdf8", bg="#18181b")
        lbl_xlsx.pack(side="left")

        btm_bar = tk.Frame(dialog, bg="#09090b", padx=16, pady=10)
        btm_bar.pack(side="bottom", fill="x")
        lbl_msg = tk.Label(btm_bar, text="設定は <アカウント名>.xlsx の『AIポスト』シートに保存されます。", font=("Segoe UI", 9), fg="#94a3b8", bg="#09090b")
        lbl_msg.pack(side="left")
        tk.Button(btm_bar, text="閉じる", bg="#27272a", fg="#ffffff", font=("Segoe UI", 9, "bold"), padx=16, pady=5, relief="flat", cursor="hand2", command=dialog.destroy).pack(side="right")

        body = tk.Frame(dialog, bg="#18181b", padx=16, pady=4)
        body.pack(side="top", fill="both", expand=True)

        # 上段: 2段スケジュール & AIエンジン設定 (AIポストシート 1〜4行目)
        cfg_box = tk.LabelFrame(body, text=" ⚙️ AIポスト 上段設定 (1〜2行目: スケジュール / 3〜4行目: AIエンジン・モデル・API) ", font=("Segoe UI", 9, "bold"), fg="#c4b5fd", bg="#18181b", padx=12, pady=8)
        cfg_box.pack(fill="x", pady=(0, 8))

        var_time = tk.StringVar(value="0:00-0:00")
        var_wd = tk.StringVar(value="毎日")
        var_iv = tk.StringVar(value="120〜360分")
        var_enabled = tk.StringVar(value="無効")
        var_memo = tk.StringVar(value=AI_DEFAULT_MEMO)
        var_engine = tk.StringVar(value="duckai")
        var_model = tk.StringVar(value="")
        var_fb = tk.StringVar(value="")
        var_winsync = tk.StringVar(value="1")
        var_apikey = tk.StringVar(value="")
        var_topic = tk.StringVar(value="")

        def _mk_entry(parent, r, c, label, var, width=22, is_combo=False, values=None, readonly=True):
            tk.Label(parent, text=label, font=("Segoe UI", 8, "bold"), fg="#e4e4e7", bg="#18181b", anchor="w").grid(row=r * 2, column=c, sticky="w", padx=6, pady=(2, 1))
            if is_combo:
                w = ttk.Combobox(parent, textvariable=var, values=values or [], state="readonly" if readonly else "normal", width=width)
            else:
                w = tk.Entry(parent, textvariable=var, width=width, bg="#27272a", fg="#ffffff", insertbackground="#ffffff", relief="flat", font=("Segoe UI", 9))
            w.grid(row=r * 2 + 1, column=c, sticky="ew", padx=6, pady=(0, 4))
            return w

        for ci in range(5):
            cfg_box.columnconfigure(ci, weight=1)

        _mk_entry(cfg_box, 0, 0, "1. 実行時間 (例: 0:00-0:00)", var_time, 18)
        _mk_entry(cfg_box, 0, 1, "2. 曜日 (例: 毎日 / 月～金)", var_wd, 18)
        _mk_entry(cfg_box, 0, 2, "3. ポスト間隔 (例: 120〜360分)", var_iv, 18)
        _mk_entry(cfg_box, 0, 3, "4. 有効/無効", var_enabled, 14, is_combo=True, values=["有効", "無効"])
        _mk_entry(cfg_box, 0, 4, "5. メモ (全体方針・注意点)", var_memo, 26)

        _mk_entry(cfg_box, 1, 0, "6. AIエンジン (, で複数選択可)", var_engine, 22, is_combo=True, values=list(AI_ENGINE_CHOICES), readonly=False)
        _mk_entry(cfg_box, 1, 1, "7. AIモデル名 (空欄=自動 / , 可)", var_model, 24)
        _mk_entry(cfg_box, 1, 2, "8. フォールバック (空欄=ログイン不要優先自動 / off=無)", var_fb, 26)
        _mk_entry(cfg_box, 1, 3, "9. AI専用ウィンドウ連携 (1=ON/0=OFF)", var_winsync, 14, is_combo=True, values=["1", "0"])
        _mk_entry(cfg_box, 1, 4, "10. AI APIキー / 接続URL (, で複数可)", var_apikey, 28)

        tk.Label(
            cfg_box,
            text="11. コミュニティまたはトピック (このアカウントのAIポスト専用設定 / 例: 飛田新地 / カンマ「,」区切りで順番切替・空欄時は設定なし)",
            font=("Segoe UI", 8, "bold"),
            fg="#5eead4",
            bg="#18181b",
            anchor="w",
        ).grid(row=4, column=0, columnspan=5, sticky="w", padx=6, pady=(2, 1))
        tk.Entry(
            cfg_box,
            textvariable=var_topic,
            bg="#27272a",
            fg="#ffffff",
            insertbackground="#ffffff",
            relief="flat",
            font=("Segoe UI", 9),
        ).grid(row=5, column=0, columnspan=5, sticky="ew", padx=6, pady=(0, 4))

        eng_bar = tk.Frame(cfg_box, bg="#18181b")
        eng_bar.grid(row=6, column=0, columnspan=5, sticky="ew", padx=6, pady=(2, 0))
        tk.Label(eng_bar, text="ログイン不要優先(緑) / その他クリックで複数追加:", font=("Segoe UI", 8, "bold"), fg="#a5b4fc", bg="#18181b").pack(side="left", padx=(0, 6))

        def _toggle_eng_chip(eid):
            cur = _parse_engine_list(var_engine.get(), default_fallback=None)
            if eid in cur:
                nxt = [x for x in cur if x != eid]
                if not nxt:
                    nxt = [eid]
            else:
                nxt = cur + [eid]
            var_engine.set(", ".join(nxt))

        login_free_set = {"duckai", "gemini", "venice", "plai", "deepai", "copilot", "pollinations"}
        for eid in ["duckai", "gemini", "venice", "plai", "deepai", "copilot", "pollinations", "groq", "chatgpt", "grok", "claude", "perplexity", "deepseek", "qwen", "mistral", "openrouter", "ollama", "lmstudio", "chrome_builtin"]:
            tk.Button(
                eng_bar,
                text=eid,
                font=("Consolas", 8, "bold" if eid in login_free_set else "normal"),
                bg="#065f46" if eid in login_free_set else "#27272a",
                fg="#ecfdf5" if eid in login_free_set else "#e4e4e7",
                activebackground="#4338ca",
                activeforeground="#ffffff",
                padx=5,
                pady=1,
                relief="flat",
                cursor="hand2",
                command=lambda e_val=eid: _toggle_eng_chip(e_val),
            ).pack(side="left", padx=1, pady=1)

        # 下段: 左(タブ: プロンプト構成表 & 生成履歴) + 右(スポット指示 & テスト生成)
        split = tk.Frame(body, bg="#18181b")
        split.pack(fill="both", expand=True)
        split.columnconfigure(0, weight=3)
        split.columnconfigure(1, weight=2)
        split.rowconfigure(0, weight=1)

        nb_left = ttk.Notebook(split)
        nb_left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))

        tab_sec = tk.Frame(nb_left, bg="#18181b")
        tab_hist = tk.Frame(nb_left, bg="#18181b", padx=6, pady=6)
        nb_left.add(tab_sec, text=f"📝 プロンプト構成 (AI送信順 / {AI_SECTION_START_ROW}〜{AI_SPACER_ROW - 1}行目)")
        nb_left.add(tab_hist, text=f"📜 生成ポスト履歴 / 個別指示 ({AI_HISTORY_HEADER_ROW}行目〜)")

        sec_canvas = tk.Canvas(tab_sec, bg="#18181b", highlightthickness=0)
        sec_scroll = ttk.Scrollbar(tab_sec, orient="vertical", command=sec_canvas.yview)
        sec_inner = tk.Frame(sec_canvas, bg="#18181b", padx=8, pady=8)
        sec_inner.bind("<Configure>", lambda e: sec_canvas.configure(scrollregion=sec_canvas.bbox("all")))
        sec_win = sec_canvas.create_window((0, 0), window=sec_inner, anchor="nw")
        sec_canvas.bind("<Configure>", lambda e: sec_canvas.itemconfigure(sec_win, width=e.width))
        sec_canvas.configure(yscrollcommand=sec_scroll.set)
        sec_canvas.pack(side="left", fill="both", expand=True)
        sec_scroll.pack(side="right", fill="y")

        section_widgets = {}
        for idx_s, (s_key, s_lbl, s_def, s_desc) in enumerate(AI_PROMPT_SECTION_META):
            row_f = tk.Frame(sec_inner, bg="#27272a", padx=8, pady=6)
            row_f.pack(fill="x", pady=(0, 6))
            hdr_r = tk.Frame(row_f, bg="#27272a")
            hdr_r.pack(fill="x")
            num_str = f"{idx_s:02d}"
            lbl_disp = f"{num_str} {s_lbl}" if s_key in AI_RAW_NO_HEADER_KEYS else f"{num_str} 【{s_lbl}】"
            tk.Label(hdr_r, text=lbl_disp, font=("Segoe UI", 9, "bold"), fg="#fbbf24" if s_key in ("intro", "selection_policy") else "#a5b4fc", bg="#27272a").pack(side="left")
            tk.Label(hdr_r, text=f"  {s_desc[:54]}{'…' if len(s_desc) > 54 else ''}", font=("Segoe UI", 8), fg="#a1a1aa", bg="#27272a").pack(side="left")
            tw = scrolledtext.ScrolledText(row_f, height=3, wrap="word", bg="#09090b", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), relief="flat")
            tw.insert("1.0", s_def)
            tw.pack(fill="x", pady=(4, 0))
            section_widgets[s_key] = tw

        cols = ("id", "status", "prompt", "engine", "posted_at")
        tree = ttk.Treeview(tab_hist, columns=cols, show="headings", height=12)
        for cid, ctxt, cw in [
            ("id", "ID", 42),
            ("status", "ステータス", 95),
            ("prompt", "生成文章 / 指示", 300),
            ("engine", "使用AI", 85),
            ("posted_at", "完了日時 / 備考", 145),
        ]:
            tree.heading(cid, text=ctxt)
            tree.column(cid, width=cw, anchor="w" if cid in ("prompt", "posted_at") else "center")
        ys = ttk.Scrollbar(tab_hist, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=ys.set)
        tree.pack(side="left", fill="both", expand=True)
        ys.pack(side="right", fill="y")

        right_f = tk.LabelFrame(split, text=" 🧪 スポット指示 & AI生成テスト ", font=("Segoe UI", 9, "bold"), fg="#34d399", bg="#18181b", padx=10, pady=8)
        right_f.grid(row=0, column=1, sticky="nsew")

        tk.Label(right_f, text="任意の追加スポット指示 (空欄可):", font=("Segoe UI", 8, "bold"), fg="#e4e4e7", bg="#18181b").pack(anchor="w")
        txt_prompt = scrolledtext.ScrolledText(right_f, height=2, wrap="word", bg="#27272a", fg="#ffffff", insertbackground="#ffffff", font=("Segoe UI", 9), relief="flat")
        txt_prompt.pack(fill="x", pady=(2, 6))

        sub_row = tk.Frame(right_f, bg="#18181b")
        sub_row.pack(fill="x", pady=(0, 6))
        sub_row.columnconfigure(0, weight=1)
        sub_row.columnconfigure(1, weight=1)
        tk.Label(sub_row, text="コミュニティ・トピック (個別上書き・任意):", font=("Segoe UI", 8, "bold"), fg="#e4e4e7", bg="#18181b").grid(row=0, column=0, sticky="w", padx=(0, 4))
        tk.Label(sub_row, text="削除時間 (例: 30-60分):", font=("Segoe UI", 8, "bold"), fg="#e4e4e7", bg="#18181b").grid(row=0, column=1, sticky="w", padx=(4, 0))
        var_row_topic = tk.StringVar()
        var_row_del = tk.StringVar()
        tk.Entry(sub_row, textvariable=var_row_topic, bg="#27272a", fg="#ffffff", insertbackground="#ffffff", relief="flat").grid(row=1, column=0, sticky="ew", padx=(0, 4), pady=2)
        tk.Entry(sub_row, textvariable=var_row_del, bg="#27272a", fg="#ffffff", insertbackground="#ffffff", relief="flat").grid(row=1, column=1, sticky="ew", padx=(4, 0), pady=2)

        row_btns = tk.Frame(right_f, bg="#18181b")
        row_btns.pack(fill="x", pady=(2, 6))

        state_store = {"rows": [], "sel_idx": None, "xlsx_path": ""}

        def _refresh_tree():
            tree.delete(*tree.get_children())
            for idx_r, r_it in enumerate(state_store["rows"]):
                disp_txt = r_it.get("generated_text") or r_it.get("prompt") or ""
                meta_txt = " / ".join(x for x in [r_it.get("posted_at") or "", r_it.get("error_msg") or ""] if x)
                tree.insert(
                    "",
                    "end",
                    iid=str(idx_r),
                    values=(
                        r_it.get("id") or (idx_r + 1),
                        r_it.get("status") or "指示待機",
                        disp_txt[:50],
                        r_it.get("engine_used") or "",
                        meta_txt,
                    ),
                )

        def _collect_cfg():
            collected_sections = {}
            for s_key, tw in section_widgets.items():
                collected_sections[s_key] = tw.get("1.0", "end").strip()
            return {
                "time_slot": var_time.get().strip() or "0:00-0:00",
                "weekdays": var_wd.get().strip() or "毎日",
                "interval_str": var_iv.get().strip() or "120〜360分",
                "enabled": var_enabled.get().strip() == "有効",
                "memo": var_memo.get().strip(),
                "engine": var_engine.get().strip() or "duckai",
                "model_name": var_model.get().strip(),
                "fallback_candidates": var_fb.get().strip(),
                "ai_window_sync": var_winsync.get().strip() != "0",
                "api_key_or_url": var_apikey.get().strip(),
                "topic": var_topic.get().strip(),
                "prompt_sections": collected_sections,
            }

        def _load_account():
            acc_id = var_acc.get().strip().lstrip("@")
            pf = self._find_posts_file(acc_id)
            if not pf:
                pf = os.path.join(BASE_DIR, f"{acc_id}.xlsx")
            try:
                if (not os.path.exists(pf)) or _workbook_needs_missing_sheets(pf):
                    wb_e = ensure_account_workbook(pf, acc_id, preserve_existing=True)
                    wb_e.close()
            except Exception:
                pass
            state_store["xlsx_path"] = pf
            lbl_xlsx.config(text=f"📄 Excel: {os.path.basename(pf)} [AIポストシート]")
            cfg = read_ai_post_config_from_xlsx(pf)
            var_time.set(cfg.get("time_slot") or "0:00-0:00")
            var_wd.set(cfg.get("weekdays") or "毎日")
            var_iv.set(cfg.get("interval_str") or "120〜360分")
            var_enabled.set("有効" if cfg.get("enabled") else "無効")
            var_memo.set(cfg.get("memo") or "")
            var_engine.set(cfg.get("engine") or "duckai")
            var_model.set(cfg.get("model_name") or "")
            var_fb.set(cfg.get("fallback_candidates") or "")
            var_winsync.set("1" if cfg.get("ai_window_sync", True) else "0")
            var_apikey.set(cfg.get("api_key_or_url") or "")
            var_topic.set(cfg.get("topic") or "")
            sec_map = cfg.get("prompt_sections") or {}
            for s_key, _s_lbl, s_def, _desc in AI_PROMPT_SECTION_META:
                tw = section_widgets[s_key]
                tw.delete("1.0", "end")
                val_s = sec_map.get(s_key)
                tw.insert("1.0", s_def if val_s is None else val_s)
            state_store["rows"] = [dict(r) for r in (cfg.get("rows") or [])]
            state_store["sel_idx"] = None
            _refresh_tree()

        def _on_tree_select(event=None):
            sel = tree.selection()
            if not sel:
                return
            idx_r = int(sel[0])
            if 0 <= idx_r < len(state_store["rows"]):
                state_store["sel_idx"] = idx_r
                item = state_store["rows"][idx_r]
                txt_prompt.delete("1.0", "end")
                txt_prompt.insert("1.0", item.get("prompt") or "")
                var_row_topic.set(item.get("topic") or "")
                var_row_del.set(item.get("delete_after") or "")
                if item.get("generated_text"):
                    txt_preview.delete("1.0", "end")
                    txt_preview.insert("1.0", item.get("generated_text") or "")

        tree.bind("<<TreeviewSelect>>", _on_tree_select)

        def _add_or_update_row(as_new=False):
            p_txt = txt_prompt.get("1.0", "end").strip()
            if not p_txt:
                messagebox.showwarning("入力不足", "追加スポット指示を入力してください。", parent=dialog)
                return
            idx_r = None if as_new else state_store.get("sel_idx")
            if idx_r is not None and 0 <= idx_r < len(state_store["rows"]):
                state_store["rows"][idx_r]["prompt"] = p_txt
                state_store["rows"][idx_r]["topic"] = var_row_topic.get().strip()
                state_store["rows"][idx_r]["delete_after"] = var_row_del.get().strip()
            else:
                new_id = len(state_store["rows"]) + 1
                state_store["rows"].append({
                    "id": new_id,
                    "prompt": p_txt,
                    "topic": var_row_topic.get().strip(),
                    "delete_after": var_row_del.get().strip(),
                    "generated_text": "",
                    "engine_used": "",
                    "status": "指示待機",
                    "posted_at": "",
                    "error_msg": "",
                })
                state_store["sel_idx"] = len(state_store["rows"]) - 1
            _refresh_tree()

        def _delete_row():
            idx_r = state_store.get("sel_idx")
            if idx_r is None or not (0 <= idx_r < len(state_store["rows"])):
                return
            state_store["rows"].pop(idx_r)
            for i_n, r_it in enumerate(state_store["rows"], start=1):
                r_it["id"] = i_n
            state_store["sel_idx"] = None
            txt_prompt.delete("1.0", "end")
            var_row_topic.set("")
            var_row_del.set("")
            _refresh_tree()

        def _reset_sections_defaults():
            for s_key, _s_lbl, s_def, _desc in AI_PROMPT_SECTION_META:
                tw = section_widgets[s_key]
                tw.delete("1.0", "end")
                tw.insert("1.0", s_def)

        def _save_all():
            acc_id = var_acc.get().strip().lstrip("@")
            pf = state_store["xlsx_path"]
            cfg = _collect_cfg()
            save_ai_post_config_to_xlsx(pf, acc_id, cfg, prompt_rows=state_store["rows"])
            self.load_excel_data(silent=True)
            tp_disp = cfg.get("topic") or "未指定(アカウント既定)"
            lbl_msg.config(text=f"✅ {os.path.basename(pf)} の『AIポスト』シートへ保存しました ({datetime.now().strftime('%H:%M:%S')})", fg="#34d399")
            self.log(f"[SUCCESS] [{acc_id}] AIポスト設定を {os.path.basename(pf)} に保存しました (エンジン={cfg['engine']}, コミュニティ/トピック={tp_disp}, {'有効' if cfg['enabled'] else '無効'})")

        def _preview_compiled_prompt():
            acc_id = var_acc.get().strip().lstrip("@")
            cfg = _collect_cfg()
            p_txt = txt_prompt.get("1.0", "end").strip()
            row_dict = {"prompt": p_txt, "topic": var_row_topic.get().strip()} if p_txt else None
            pf = state_store["xlsx_path"]
            design = load_account_design_from_xlsx(pf, account_id=acc_id) if pf and os.path.exists(pf) else {}
            step_prev = {}
            compiled = _build_ai_generation_prompt(acc_id, cfg, prompt_row=row_dict, design_dict=design, base_dir=BASE_DIR, theme_step_out=step_prev)
            txt_preview.delete("1.0", "end")
            txt_preview.insert("1.0", compiled or "（送信対象のプロンプト項目が空です）")
            eff_tp = var_row_topic.get().strip() or cfg.get("topic") or ""
            tp_badge = f" [トピック: {eff_tp}]" if eff_tp else ""
            t_badge = f" [今回テーマ: {step_prev['step_label']}]" if step_prev.get("step_label") else ""
            lbl_msg.config(text=f"👁 AIへ実際に送信するプロンプト全体を表示中{tp_badge}{t_badge}（順番は投稿時に進行）", fg="#c4b5fd")

        tk.Button(row_btns, text="➕ スポット追加", bg="#2563eb", fg="#ffffff", font=("Segoe UI", 8, "bold"), padx=8, pady=4, relief="flat", cursor="hand2", command=lambda: _add_or_update_row(as_new=True)).pack(side="left", padx=(0, 4))
        tk.Button(row_btns, text="🗑 履歴行削除", bg="#991b1b", fg="#ffffff", font=("Segoe UI", 8, "bold"), padx=8, pady=4, relief="flat", cursor="hand2", command=_delete_row).pack(side="left", padx=(0, 4))
        tk.Button(row_btns, text="↺ 標準へ戻す", bg="#4f46e5", fg="#ffffff", font=("Segoe UI", 8, "bold"), padx=8, pady=4, relief="flat", cursor="hand2", command=_reset_sections_defaults).pack(side="left", padx=(0, 4))
        tk.Button(row_btns, text="👁 送信文プレビュー", bg="#3f3f46", fg="#ffffff", font=("Segoe UI", 8, "bold"), padx=8, pady=4, relief="flat", cursor="hand2", command=_preview_compiled_prompt).pack(side="left")

        tk.Label(right_f, text="生成プレビュー / テスト結果:", font=("Segoe UI", 8, "bold"), fg="#e4e4e7", bg="#18181b").pack(anchor="w", pady=(2, 0))
        txt_preview = scrolledtext.ScrolledText(right_f, height=6, wrap="word", bg="#0a0a0a", fg="#34d399", insertbackground="#ffffff", font=("Segoe UI", 9), relief="flat")
        txt_preview.pack(fill="both", expand=True, pady=(2, 6))

        act_btns = tk.Frame(right_f, bg="#18181b")
        act_btns.pack(fill="x")

        def _test_generate():
            acc_id = var_acc.get().strip().lstrip("@")
            cfg = _collect_cfg()
            p_txt = txt_prompt.get("1.0", "end").strip()
            row_dict = {
                "prompt": p_txt,
                "topic": var_row_topic.get().strip(),
            }
            pf = state_store["xlsx_path"]
            design = load_account_design_from_xlsx(pf, account_id=acc_id) if pf and os.path.exists(pf) else {}
            txt_preview.delete("1.0", "end")
            txt_preview.insert("1.0", f"⏳ [{cfg['engine']}] でAI文章を生成中です...\n")
            lbl_msg.config(text=f"⏳ [{cfg['engine']}] でテスト生成実行中...", fg="#facc15")

            def _bg_gen():
                ai_seq_before = _AI_WINDOW_USED_SEQ
                try:
                    test_theme_step = {}
                    out_txt, used_eng, err = generate_ai_post_text(
                        acc_id, cfg, prompt_row=row_dict, design_dict=design, base_dir=BASE_DIR, log_func=self.log, theme_step_out=test_theme_step, commit_theme=False
                    )
                    def _done():
                        if not dialog.winfo_exists():
                            return
                        txt_preview.delete("1.0", "end")
                        t_badge = f" [自動テーマ: {test_theme_step['step_label']}]" if test_theme_step.get("step_label") else ""
                        if out_txt:
                            txt_preview.insert("1.0", out_txt)
                            lbl_msg.config(text=f"✅ テスト生成成功 ({used_eng} / {len(out_txt)}文字){t_badge} ※プレビューのみ（順番は投稿時に進行）", fg="#34d399")
                        else:
                            txt_preview.insert("1.0", f"❌ 生成失敗 ({used_eng}): {err or '詳細不明'}")
                            lbl_msg.config(text=f"❌ テスト生成失敗: {err}", fg="#f87171")
                    self.root.after(0, _done)
                except Exception as eg:
                    self.root.after(0, lambda e_v=eg: dialog.winfo_exists() and lbl_msg.config(text=f"❌ 生成エラー: {e_v}", fg="#f87171"))
                finally:
                    if _AI_WINDOW_USED_SEQ != ai_seq_before:
                        try:
                            close_fixed_ai_window(base_dir=BASE_DIR, cdp_port=AI_WINDOW_CDP_PORT, log_func=self.log)
                        except Exception:
                            pass

            threading.Thread(target=_bg_gen, daemon=True).start()

        def _post_one_now_with_account_window():
            if self.is_running:
                messagebox.showinfo("実行中", "メイン画面で自動投稿が稼働中のため、停止してからお試しください。", parent=dialog)
                return
            acc_id = var_acc.get().strip().lstrip("@")
            pf = state_store["xlsx_path"]
            cfg = _collect_cfg()
            save_ai_post_config_to_xlsx(pf, acc_id, cfg, prompt_rows=state_store["rows"])
            self.load_excel_data(silent=True)

            all_accs = read_excel_records(self.account_config_path) if os.path.exists(self.account_config_path) else []
            acc_rec = next(
                (a for a in all_accs if str(a.get("アカウントID") or a.get("アカウント名") or "").strip().lstrip("@").lower() == acc_id.lower()),
                {"アカウントID": acc_id, "アカウント名": acc_id},
            )
            txt_preview.delete("1.0", "end")
            txt_preview.insert("1.0", f"⏳ [{cfg['engine']}] でAI文章生成 ➔ @{acc_id} アカウント別Windowを起動して投稿します...\n")
            lbl_msg.config(text=f"🚀 @{acc_id} AI生成＋アカウント別Window投稿を実行中...", fg="#38bdf8")

            def _bg_post():
                try:
                    from playwright.sync_api import sync_playwright
                    prev_run = self.is_running
                    prev_stop = self.stop_requested
                    self.is_running = True
                    self.stop_requested = False
                    try:
                        # 一時的に有効扱いで1件即投稿できるようExcel設定を一貫保持
                        if not cfg.get("enabled"):
                            cfg_enabled = dict(cfg)
                            cfg_enabled["enabled"] = True
                            save_ai_post_config_to_xlsx(pf, acc_id, cfg_enabled, prompt_rows=state_store["rows"])
                        with sync_playwright() as p_one:
                            acc_st = {"account": acc_rec, "name": acc_id, "posts_file": pf}
                            self._execute_single_ai_post(acc_st, p_one)
                        ok_flag = bool(acc_st.get("last_post_ok"))
                        self.root.after(0, lambda ok=ok_flag: dialog.winfo_exists() and (
                            _load_account(),
                            lbl_msg.config(
                                text=f"{'✅ アカウント別Windowで投稿完了しました' if ok else '⚠️ 投稿が完了しませんでした（メインログを確認してください）'}",
                                fg="#34d399" if ok else "#f87171",
                            ),
                        ))
                    finally:
                        self.is_running = prev_run
                        self.stop_requested = prev_stop
                except Exception as ep:
                    self.log(f"[ERROR] [{acc_id}] AI即投稿エラー: {ep}")
                    self.root.after(0, lambda err=ep: dialog.winfo_exists() and lbl_msg.config(text=f"❌ 即投稿エラー: {err}", fg="#f87171"))

            threading.Thread(target=_bg_post, daemon=True).start()

        tk.Button(act_btns, text="🧪 AI生成テスト(文章のみ)", bg="#7c3aed", fg="#ffffff", font=("Segoe UI", 8, "bold"), padx=10, pady=6, relief="flat", cursor="hand2", command=_test_generate).pack(side="left", padx=(0, 6))
        tk.Button(act_btns, text="🚀 即1件投稿(アカウント窓起動)", bg="#0284c7", fg="#ffffff", font=("Segoe UI", 8, "bold"), padx=10, pady=6, relief="flat", cursor="hand2", command=_post_one_now_with_account_window).pack(side="left", padx=(0, 6))
        tk.Button(act_btns, text="💾 Excel保存", bg="#10b981", fg="#ffffff", font=("Segoe UI", 8, "bold"), padx=12, pady=6, relief="flat", cursor="hand2", command=_save_all).pack(side="right")

        cmb_acc.bind("<<ComboboxSelected>>", lambda e: _load_account())
        _load_account()

    def start_posting(self):
        if not os.path.exists(self.account_config_path):
            messagebox.showerror("エラー", f"'{self.account_config_path}' が見つかりません。")
            return

        # 起動直前に最新のExcelデータ（ID・パスワード）を自動再読込
        self.load_excel_data()

        disabled_tokens = {"無効", "停止", "OFF", "off", "0", "false", "停止 (要電話番号認証)"}
        accounts = read_excel_records(self.account_config_path)
        active = [
            a for a in accounts
            if str(a.get("アカウントID") or a.get("アカウント名") or "").strip()
            and str(a.get("有効/無効") or a.get("有効無効") or a.get("ステータス") or "").strip() not in disabled_tokens
        ]
        if not active:
            messagebox.showwarning(
                "アカウント未検出",
                f"『{os.path.basename(self.account_config_path)}』に『有効』なアカウントが読み込めませんでした。\n\n"
                "【確認事項】\n"
                "1. 「有効/無効」列が「有効」になっているか\n"
                "2. Excelで入力中のセルを確定（Enterキーを押す）して上書き保存（Ctrl+S）したか\n"
                "3. 「アカウントID」が入力されているか\n\n"
                "ご確認のうえ、再度お試しください。"
            )
            return

        self.is_running = True
        self.stop_requested = False
        self.btn_start.config(state="disabled")
        self.btn_stop.config(state="normal")
        self.status_lbl.config(text="● 投稿処理中...", fg="#38bdf8")
        self.log("[INFO] 自動投稿スレッドを開始します...")

        t = threading.Thread(target=self._run_automation_loop, daemon=True)
        t.start()

    def stop_posting(self):
        self.is_running = False
        self.stop_requested = True
        self.btn_start.config(state="normal")
        self.btn_stop.config(state="disabled")
        if self.current_page and not self.current_page.is_closed():
            self.log("=" * 65)
            self.log("[INFO] 🛑 停止ボタンが押されました！自動投稿・操作を直ちにストップしました。")
            self.log("[INFO] 👤 プロフィール編集用にブラウザウィンドウを開いたまま維持しています。")
            self.log("[INFO] 💡 プロフィール画面で自己紹介・リンク・アイコン等を自由に変更してください。")
            self.log("[INFO] 🚪 編集完了後、ブラウザを「×」で閉じるか「▶ 自動投稿を開始」を押すと最新情報を保存して再開します。")
            self.log("=" * 65)
            self.status_lbl.config(text="⏸️ 停止中（ブラウザ手動操作・プロフィール編集可能）", fg="#f59e0b")
        else:
            self.log("[INFO] 🛑 停止ボタンが押されました。自動投稿処理を停止しました。")
            self.status_lbl.config(text="● 待機中", fg="#10b981")

    def _run_automation_loop(self):
        loop_ai_seq = _AI_WINDOW_USED_SEQ
        try:
            try:
                from playwright.sync_api import sync_playwright
            except ImportError as ie:
                self.log(f"[ERROR] Playwrightが読み込めません: {ie}")
                self.root.after(0, lambda err=ie: messagebox.showerror("エラー", f"Playwrightが見つかりません:\n{err}\n\nコマンドプロンプトで pip install playwright を実行してください。"))
                return

            disabled_tokens = {"無効", "停止", "OFF", "off", "0", "false", "停止 (要電話番号認証)"}
            all_accounts = read_excel_records(self.account_config_path)
            active_accounts = [
                acc for acc in all_accounts
                if str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip() != ""
                and str(acc.get("有効/無効") or acc.get("有効無効") or acc.get("ステータス") or "").strip() not in disabled_tokens
            ]

            sel_norm = str(self.var_selected_main_account.get() or "").strip().lstrip("@").lower()
            if sel_norm and len(active_accounts) > 1:
                prioritized = [
                    acc for acc in active_accounts
                    if str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip().lstrip("@").lower() == sel_norm
                ]
                others = [
                    acc for acc in active_accounts
                    if str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip().lstrip("@").lower() != sel_norm
                ]
                if prioritized:
                    active_accounts = prioritized + others

            if not active_accounts:
                self.log("[WARN] アカウント情報.xlsx に『有効』なアカウントがありません。")
                return

            with sync_playwright() as p:
                if self.var_single_window_rotation.get():
                    self._run_single_window_rotation_loop(active_accounts, p)
                else:
                    self._run_legacy_sequential_loop(active_accounts, p)

            if not self.is_running:
                self.log("[WARN] 停止リクエストにより自動投稿処理を終了しました。")
            else:
                self.log("[SUCCESS] すべてのアカウント処理が完了しました。")
        except Exception as e:
            self.log(f"[ERROR] 致命的エラー: {e}")
        finally:
            if _AI_WINDOW_USED_SEQ != loop_ai_seq:
                try:
                    close_fixed_ai_window(base_dir=BASE_DIR, cdp_port=AI_WINDOW_CDP_PORT, log_func=self.log)
                except Exception:
                    pass
            self.is_running = False
            self.root.after(0, lambda: self.btn_start.config(state="normal"))
            self.root.after(0, lambda: self.btn_stop.config(state="disabled"))
            self.root.after(0, lambda: self.status_lbl.config(text="● 待機中", fg="#10b981"))
            self.root.after(0, lambda: self.load_excel_data(silent=True))

    def _get_profile_dir_for_state(self, acc_state):
        account = acc_state.get("account") or {}
        posts_file = acc_state.get("posts_file")
        custom_settings = read_account_settings_from_post_file(posts_file) if (posts_file and os.path.exists(posts_file)) else {}
        _, _, _, profile_dir = _resolve_profile_dir_for_account(account, custom_settings=custom_settings)
        return profile_dir

    def _enqueue_delete_if_configured(self, profile_dir, account_name, posts_file, row_idx, post_item, post_id, text_content, source_type=""):
        inferred_src = str(source_type or "").strip().lower()
        if inferred_src not in ("fixed", "ai"):
            sheet_nm = post_item.get("_sheet_name") if isinstance(post_item, dict) else ""
            inferred_src = "ai" if _is_ai_post_sheet_name(sheet_nm) else "fixed"
        delete_spec = resolve_effective_delete_spec(posts_file, post_item, source_type=inferred_src)
        if not delete_spec:
            return None
        acc_meta_key = sanitize_account_folder_name(account_name)
        meta = LAST_POSTED_META.get(acc_meta_key, {}) if acc_meta_key else {}
        job = enqueue_pending_delete_job(
            profile_dir=profile_dir,
            account_name=account_name,
            posts_file=posts_file,
            row_idx=row_idx,
            sheet_name=(post_item.get("_sheet_name") if isinstance(post_item, dict) else "") or "",
            post_id=post_id,
            delete_spec=delete_spec,
            post_url=meta.get("post_url", ""),
            post_code=meta.get("post_code", ""),
            profile_handle=meta.get("profile_handle", "") or acc_meta_key,
            text_content=text_content,
            source_type=inferred_src,
        )
        if job:
            eta_dt = datetime.fromtimestamp(job["delete_at_ts"]).strftime("%Y-%m-%d %H:%M:%S")
            posted_ts = str(job.get("posted_at") or datetime.now().strftime("%Y-%m-%d %H:%M:%S")).strip()
            kind_lbl = "AI" if inferred_src == "ai" else "固定"
            self.log(f"[INFO] 🗑️ [{account_name}] [{kind_lbl}] Post #{post_id} の自動削除を予約 (投稿時間: {posted_ts} / 削除予定時間: {eta_dt} [{_format_duration_jp(job['delay_sec'])}後] / 設定値: {job['delete_spec']})")
        return job

    def _process_due_deletes_in_open_page(self, page, context, acc_state_or_dict, profile_dir, restore_home=False):
        account_name = acc_state_or_dict.get("name") or acc_state_or_dict.get("アカウントID") or ""
        due_jobs = get_due_pending_deletes(profile_dir)
        if not due_jobs:
            return 0

        acc_posts_file = acc_state_or_dict.get("posts_file") if isinstance(acc_state_or_dict, dict) else ""
        if not acc_posts_file:
            for jb in due_jobs:
                if jb.get("posts_file") and os.path.exists(jb["posts_file"]):
                    acc_posts_file = jb["posts_file"]
                    break
        if not acc_posts_file and account_name:
            acc_posts_file = self._find_posts_file(account_name)

        auto_del_cfg = read_auto_delete_settings_from_xlsx(acc_posts_file) if acc_posts_file else DEFAULT_AUTO_DELETE_RULES
        done_by_type = {"fixed": 0, "ai": 0}
        deferred_by_cap = 0

        done_cnt = 0
        for job in due_jobs:
            if not self.is_running or self.stop_requested:
                break
            src_type = str(job.get("source_type") or "").strip().lower()
            if src_type not in ("fixed", "ai"):
                src_type = "ai" if _is_ai_post_sheet_name(job.get("sheet_name")) else "fixed"
            max_limit = int((auto_del_cfg.get(src_type) or {}).get("max_count_per_run") or 0)
            if max_limit > 0 and done_by_type.get(src_type, 0) >= max_limit:
                deferred_by_cap += 1
                continue

            pid = job.get("post_id") or job.get("row_idx") or "?"
            posted_at_disp = str(job.get("posted_at") or "").strip() or "不明"
            planned_del_disp = (
                datetime.fromtimestamp(float(job["delete_at_ts"])).strftime("%Y-%m-%d %H:%M:%S")
                if job.get("delete_at_ts")
                else "不明"
            )
            self.log(f"[INFO] 🗑️ [{account_name}] Post #{pid} の削除予定時刻に到達したため削除を実行します... (投稿時間: {posted_at_disp} / 削除予定時間: {planned_del_disp})")
            ok_del, detail = delete_threads_post_on_browser(page, context, account_name, job, log_func=self.log)
            if ok_del:
                now_del_dt = datetime.now()
                del_ts = now_del_dt.strftime("%H:%M:%S")
                del_full_ts = now_del_dt.strftime("%Y-%m-%d %H:%M:%S")
                if job.get("posts_file") and job.get("row_idx"):
                    mark_post_deleted_in_excel(
                        job["posts_file"],
                        int(job["row_idx"]),
                        deleted_time_str=del_ts,
                        sheet_name=job.get("sheet_name") or None,
                    )
                remove_pending_delete_job(profile_dir, job["job_id"])
                self.log(f"[SUCCESS] 🗑️ [{account_name}] Post #{pid} を自動削除しました！ (投稿時間: {posted_at_disp} / 削除時間: {del_full_ts} / {detail})")
                done_cnt += 1
                done_by_type[src_type] = done_by_type.get(src_type, 0) + 1
            else:
                if str(detail).startswith("checkpoint:"):
                    if isinstance(acc_state_or_dict, dict):
                        acc_state_or_dict["checkpoint_paused"] = True
                    self.log(f"[WARN] 🚨 [{account_name}] 自動削除中に本人確認/電話番号画面を検知したため停止します ({detail})。")
                    break
                attempts = int(job.get("attempts") or 0) + 1
                if attempts >= 3:
                    remove_pending_delete_job(profile_dir, job["job_id"])
                    self.log(f"[WARN] ⚠️ [{account_name}] Post #{pid} の自動削除を {attempts} 回試行しましたが対象が見つからなかったため予約を解除しました ({detail})。")
                else:
                    job["attempts"] = attempts
                    job["delete_at_ts"] = time.time() + 180
                    update_pending_delete_job(profile_dir, job)
                    self.log(f"[WARN] ⏳ [{account_name}] Post #{pid} の自動削除を再試行予定(3分後 / {attempts}/3回目): {detail}")

        if deferred_by_cap > 0 and isinstance(acc_state_or_dict, dict):
            acc_state_or_dict["delete_cooldown_until"] = time.time() + 60
            self.log(f"[INFO] ⏸️ [{account_name}] 1回の最大削除件数上限に達したため、残り {deferred_by_cap} 件の削除は60秒後以降に繰り越します。")
        elif isinstance(acc_state_or_dict, dict):
            acc_state_or_dict["delete_cooldown_until"] = 0

        if restore_home and self.is_running and not self.stop_requested:
            try:
                page.goto("https://www.threads.net/", wait_until="domcontentloaded", timeout=30000)
                time.sleep(1.5)
            except Exception:
                pass
        if done_cnt > 0:
            self.root.after(0, lambda: self.load_excel_data(silent=True))
        return done_cnt

    def _execute_pending_deletes_for_account(self, acc_state, due_jobs, p):
        account = acc_state["account"]
        account_name = acc_state["name"]
        posts_file = acc_state["posts_file"]
        _THREAD_LOG_LOCAL.account_name = sanitize_account_folder_name(account_name)
        custom_settings = read_account_settings_from_post_file(posts_file) if (posts_file and os.path.exists(posts_file)) else {}
        _, _, _, profile_dir = _resolve_profile_dir_for_account(account, custom_settings=custom_settings)
        os.makedirs(profile_dir, exist_ok=True)
        for lk in ["SingletonLock", "SingletonCookie", "SingletonSocket"]:
            try:
                lk_p = os.path.join(profile_dir, lk)
                if os.path.exists(lk_p):
                    os.remove(lk_p)
            except Exception:
                pass
        proxy_str = extract_proxy_from_account(account)
        context = None
        page = None
        try:
            context = safe_launch_persistent_context(p, profile_dir, headless=False, log_func=self.log, proxy_str=proxy_str)
            self.current_context = context
            page = context.pages[0] if context.pages else context.new_page()
            self.current_page = page
            self.current_account_name = account_name
            self.current_profile_dir = profile_dir

            if not self.is_running or self.stop_requested:
                return

            if not acc_state.get("pure_profile_mode"):
                session_token = str(account.get("auth_token") or account.get("Authトークン_sessionid") or account.get("sessionid") or "").strip()
                if session_token:
                    inject_session_cookies(context, session_token, account_name, log_func=self.log)
            else:
                session_token = ""

            safe_goto_threads(page, context, session_token, account_name, log_func=self.log, timeout=60000)
            time.sleep(2.5)

            is_cp, cp_why = detect_phone_checkpoint_screen(page)
            if is_cp:
                acc_state["checkpoint_paused"] = True
                self.log(f"[WARN] 🚨 [{account_name}] 自動削除起動時に電話番号確認画面を検知したため停止します（{cp_why}）。")
                return

            is_logged_in = ensure_authenticated_session(
                page, context, account, self.account_config_path, log_func=self.log, wait_timeout_sec=180, acc_state=acc_state
            )
            if not is_logged_in:
                self.log(f"[WARN] ⚠️ [{account_name}] ログイン未完了のため今回の自動削除を見送ります。")
                return

            if self.var_block_media.get():
                setup_media_blocking(context, log_func=self.log)

            self._process_due_deletes_in_open_page(page, context, acc_state, profile_dir, restore_home=False)
        except Exception as e_del:
            self.log(f"[ERROR] [{account_name}] 自動削除処理エラー: {e_del}")
        finally:
            if context:
                try:
                    auto_refresh_and_save_session(context, account_name, profile_dir, self.account_config_path, log_func=self.log)
                except Exception:
                    pass
                try:
                    context.close()
                except Exception:
                    pass
            self.current_context = None
            self.current_page = None
            _THREAD_LOG_LOCAL.account_name = ""

    def _run_single_window_rotation_loop(self, active_accounts, p):
        """
        【提案1: 1窓・順番交代ローテーション】
        同時並行で複数窓を開くのではなく、常に「開いているブラウザは1つだけ」を徹底。
        1. 待機時間が来たアカウントのブラウザを1窓だけ開いて1件投稿
        2. 投稿完了後、直ちにブラウザを完全に閉じてメモリを100%解放
        3. 時間が被った別アカウントがあれば、即座に次のブラウザを開いて実行
        4. 全アカウントが待機中の場合は、ブラウザを0窓（完全終了）のまま低スペックPCでも超軽量に待機
        5. 各ポスト横の『削除時間』予約があれば、期限到達時に1窓で自動削除してExcelを更新
        """
        self.log("=" * 65)
        self.log("[INFO] 🚀 【提案1: 1窓・順番交代ローテーション】システム稼働開始")
        self.log(f"[INFO] 📋 対象アカウント数: {len(active_accounts)} 件")
        self.log("[INFO] 💡 動作仕様: 常に1ブラウザのみ起動 ➔ 投稿後ブラウザ完全終了＆メモリ即座解放 ➔ 待機順に次アカウント実行")
        if self.var_block_media.get():
            self.log("[INFO] ⚡ 【提案2: 画像・動画通信ブロック】有効: タイムライン画像/動画/リールを遮断（メモリ50-70%削減・CPU静音化）")
        if self.var_stealth_patrol.get():
            self.log("[INFO] 🕵️‍♂️ 【新機能1: ステルス巡回】有効: 投稿前におすすめフィードを自然に閲覧（人間らしい行動模倣・BAN対策）")
        if self.var_auto_clean_profile.get():
            self.log("[INFO] 🧹 【新機能2: 自動プロファイル初期化】有効: Meta画面警告や連続エラー検知時にCookie/指紋を自動完全リセット")
        if self.var_topic_ab_test.get():
            self.log("[INFO] 🎯 【新機能3: トピックA/Bテスト】有効: 複数トピック候補を投稿ごとに自動均等ローテーション")
        self.log("[INFO] 🔀 【テーマ別独立スケジュール】有効: 複数テーマの実行時間が重なっても、他テーマの待機時間を待たず即座に順次ポストします")
        self.log("=" * 65)

        # アカウント状態キューの初期化（テーマ別に独立した next_run_time を保持）
        account_states = []
        for acc in active_accounts:
            acc_name = str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip()
            pf = self._find_posts_file(acc_name)
            account_states.append({
                "account": acc,
                "name": acc_name,
                "posts_file": pf,
                "next_run_time": datetime.now(), # 後方互換用
                "theme_next_run_times": {},      # テーマ別次回実行予定時刻（未登録テーマは即時実行）
                "cycle_num": 1,
                "consecutive_errors": 0,
                "topic_rotation_counter": 0,
            })

        try:
            last_acc_cfg_mtime = os.path.getmtime(self.account_config_path) if (self.account_config_path and os.path.exists(self.account_config_path)) else 0
        except Exception:
            last_acc_cfg_mtime = 0
        last_wait_log_key = None

        while self.is_running:
            now = datetime.now()

            # アカウント情報.xlsx が自動投稿中に更新・保存された場合も自動反映
            try:
                if self.account_config_path and os.path.exists(self.account_config_path):
                    cur_acc_cfg_mtime = os.path.getmtime(self.account_config_path)
                    if cur_acc_cfg_mtime != last_acc_cfg_mtime:
                        last_acc_cfg_mtime = cur_acc_cfg_mtime
                        disabled_tokens_live = {"無効", "停止", "OFF", "off", "0", "false", "停止 (要電話番号認証)"}
                        latest_accs = read_excel_records(self.account_config_path)
                        latest_active = [
                            acc for acc in latest_accs
                            if str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip() != ""
                            and str(acc.get("有効/無効") or acc.get("有効無効") or acc.get("ステータス") or "").strip() not in disabled_tokens_live
                        ]
                        existing_by_key = {
                            str(s["name"]).strip().lstrip("@").lower(): s
                            for s in account_states
                        }
                        new_states = []
                        for acc in latest_active:
                            acc_name = str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip()
                            k = acc_name.lstrip("@").lower()
                            pf = self._find_posts_file(acc_name)
                            if k in existing_by_key:
                                st_obj = existing_by_key[k]
                                st_obj["account"] = acc
                                st_obj["name"] = acc_name
                                st_obj["posts_file"] = pf
                                st_obj.setdefault("theme_next_run_times", {})
                                new_states.append(st_obj)
                            else:
                                new_states.append({
                                    "account": acc,
                                    "name": acc_name,
                                    "posts_file": pf,
                                    "next_run_time": datetime.now(),
                                    "theme_next_run_times": {},
                                    "cycle_num": 1,
                                    "consecutive_errors": 0,
                                    "topic_rotation_counter": 0,
                                })
                        if new_states:
                            account_states = new_states
                            self.log(f"[INFO] 📂 アカウント情報.xlsx の更新を検知し、稼働中リストへ自動反映しました（有効: {len(account_states)}件）。")
                            self.root.after(0, lambda: self.load_excel_data(silent=True))
            except Exception:
                pass

            # 0. 自動削除予定時刻に到達した投稿を最優先で処理（1窓で開いて削除し即終了）
            due_delete_processed = False
            now_epoch = time.time()
            for a_state in account_states:
                if not self.is_running:
                    break
                if a_state.get("checkpoint_paused"):
                    continue
                if now_epoch < float(a_state.get("delete_cooldown_until") or 0):
                    continue
                p_dir_chk = self._get_profile_dir_for_state(a_state)
                due_jobs = get_due_pending_deletes(p_dir_chk)
                if due_jobs:
                    acc_nm_del = a_state["name"]
                    self.log("-" * 55)
                    self.log(f"[INFO] 🗑️ 【自動削除タイマー発動】@{acc_nm_del} の期限到達ポスト {len(due_jobs)} 件を処理するためブラウザを1窓のみ起動します。")
                    self.root.after(0, lambda an=acc_nm_del, cnt=len(due_jobs): self.status_lbl.config(
                        text=f"● 自動削除中: @{an} ({cnt}件)", fg="#f472b6"
                    ))
                    self._execute_pending_deletes_for_account(a_state, due_jobs, p)
                    due_delete_processed = True
                    last_wait_log_key = None
                    break
            if due_delete_processed:
                continue

            # 未到達の自動削除予約一覧を収集
            future_delete_tasks = []
            for a_state in account_states:
                if a_state.get("checkpoint_paused"):
                    continue
                p_dir_chk = self._get_profile_dir_for_state(a_state)
                for jb in load_pending_deletes(p_dir_chk):
                    eff_ts = max(float(jb.get("delete_at_ts") or time.time()), float(a_state.get("delete_cooldown_until") or 0))
                    del_dt = datetime.fromtimestamp(eff_ts)
                    future_delete_tasks.append((del_dt, a_state["name"], jb.get("post_id") or jb.get("row_idx") or "?"))

            # 1. 各アカウントの未投稿ポスト（固定＋AIポスト独立確認）＆自動ループ周回処理
            active_account_count = 0
            for a_state in account_states:
                if a_state.get("checkpoint_paused"):
                    continue
                pf = a_state["posts_file"]
                if not pf or not os.path.exists(pf):
                    continue
                all_p = read_excel_records(pf)
                unp = [p_it for p_it in all_p if self._is_unposted_item(p_it)]
                if not unp and self.var_auto_loop.get():
                    reset_cnt = reset_posts_file_silent(pf)
                    if reset_cnt > 0:
                        a_state["cycle_num"] += 1
                        self.log(f"[INFO] 🔁 [{a_state['name']}] 全固定ポスト完了に伴い『{os.path.basename(pf)}』の全 {reset_cnt} 件を『未投稿』にリセットしました（{a_state['cycle_num']}周目へ）。")
                    all_p = read_excel_records(pf)
                    unp = [p_it for p_it in all_p if self._is_unposted_item(p_it)]

                ai_cfg_chk = read_ai_post_config_from_xlsx(pf)
                ai_has_work = self._has_pending_ai_post_work(ai_cfg_chk, pf, a_state["name"])
                if unp or ai_has_work:
                    active_account_count += 1

            if active_account_count == 0:
                if future_delete_tasks:
                    del_dt, del_acc, del_pid = min(future_delete_tasks, key=lambda item: item[0])
                    del_left = max(1.0, (del_dt - datetime.now()).total_seconds())
                    dm, ds = int(del_left // 60), int(del_left % 60)
                    del_disp = f"{dm:02d}分{ds:02d}秒"
                    wait_key = ("del_only", del_acc, str(del_pid), del_dt.strftime("%H:%M:%S"))
                    if last_wait_log_key != wait_key:
                        last_wait_log_key = wait_key
                        self.log(f"[INFO] 🗑️ 全投稿完了。自動削除予約の到来まで待機中: @{del_acc} Post #{del_pid} (予定 {del_dt.strftime('%H:%M:%S')} / あと約{del_disp})")
                    self.root.after(0, lambda an=del_acc, pid=del_pid, td=del_disp: self.status_lbl.config(
                        text=f"● 自動削除待機中: @{an} Post #{pid} (あと {td}) [省メモリ待機]",
                        fg="#f472b6"
                    ))
                    sleep_d = max(1, min(10, int(del_left)))
                    for _ in range(sleep_d):
                        if not self.is_running:
                            break
                        time.sleep(1)
                    continue

                if any(s.get("checkpoint_paused") for s in account_states):
                    self.log("[WARN] 🛑 残りの有効アカウントはすべて電話番号/本人確認ロック保護のため自動停止中です。プロキシ設定または手動ブラウザでの解除後に再開してください。")
                else:
                    self.log("[SUCCESS] 🎉 全アカウントの固定ポストおよびAIポストがすべて完了しました！")
                break

            # 2. 現在実行時間帯に合致する投稿（固定テーマ別＋AIポスト独立枠）を抽出し、各独立タイマーを判定
            eligible_tasks = []
            ready_now_or_later_tasks = []
            waiting_timeslot_count = 0
            for acc_order, a_state in enumerate(account_states):
                if a_state.get("checkpoint_paused"):
                    continue
                pf = a_state["posts_file"]
                if not pf or not os.path.exists(pf):
                    continue
                all_p = read_excel_records(pf)
                unp = [p_it for p_it in all_p if self._is_unposted_item(p_it)]

                settings = read_account_settings_from_post_file(pf)
                theme_map = read_theme_settings_from_xlsx(pf)
                eligible_themes_for_acc = {}
                blocked_reasons = []
                for p_it in unp:
                    ps = resolve_post_theme_schedule(p_it, theme_map, settings, now_dt=now)
                    if ps["is_eligible_now"]:
                        t_key = ps["theme"] or "基本"
                        eligible_themes_for_acc.setdefault(t_key, []).append(p_it)
                    else:
                        br = ps.get("block_reason")
                        if br and br not in blocked_reasons:
                            blocked_reasons.append(br)

                t_timers = a_state.setdefault("theme_next_run_times", {})
                th_idx_cursor = 0
                for t_key in eligible_themes_for_acc.keys():
                    t_next = t_timers.get(t_key)
                    if t_next is None:
                        t_next = now
                        t_timers[t_key] = t_next
                    ready_now_or_later_tasks.append((t_next, acc_order, th_idx_cursor, a_state, t_key))
                    if t_next <= now:
                        eligible_tasks.append((t_next, acc_order, th_idx_cursor, a_state, t_key))
                    th_idx_cursor += 1

                # 完全別枠の『AIポスト』スケジュール判定
                ai_cfg_run = read_ai_post_config_from_xlsx(pf)
                ai_eligible = False
                if self._has_pending_ai_post_work(ai_cfg_run, pf, a_state["name"]):
                    if is_now_within_weekdays(now, ai_cfg_run.get("weekdays", "毎日")) and is_within_target_hours(ai_cfg_run.get("time_slot", "0:00-0:00")):
                        ai_eligible = True
                        ai_next = a_state.get("ai_next_run_time")
                        if ai_next is None:
                            ai_next = now
                            a_state["ai_next_run_time"] = ai_next
                        ready_now_or_later_tasks.append((ai_next, acc_order, th_idx_cursor, a_state, "__AI_POST__"))
                        if ai_next <= now:
                            eligible_tasks.append((ai_next, acc_order, th_idx_cursor, a_state, "__AI_POST__"))

                if ai_eligible and not eligible_themes_for_acc:
                    skip_sig = f"{len(unp)}:{'|'.join(blocked_reasons[:3])}"
                    if a_state.get("_logged_fixed_skip_sig") != skip_sig:
                        a_state["_logged_fixed_skip_sig"] = skip_sig
                        if not unp:
                            self.log(f"[INFO] ℹ️ [{a_state['name']}] 固定ポストの未投稿が0件のため今回はAIポストのみ待機/実行対象です。")
                        else:
                            self.log(f"[INFO] ℹ️ [{a_state['name']}] 固定ポスト未投稿 {len(unp)} 件は実行条件外のため保留中です（理由: {', '.join(blocked_reasons) or '時間/曜日設定'}）。")

                if not eligible_themes_for_acc and not ai_eligible:
                    waiting_timeslot_count += 1
                    continue

            # 3. 待機時間が到達した（または初回・別テーマ/AI枠で即実行可能な）タスクがある場合
            if eligible_tasks:
                # 同時刻到達時は固定テーマポストを優先実行し、その後AIポストを実行する
                eligible_tasks.sort(key=lambda item: (item[0], 1 if item[4] == "__AI_POST__" else 0, item[1], item[2]))
                _, _, _, target_state, chosen_theme = eligible_tasks[0]
                acc_name = target_state["name"]

                rem_queue = len(eligible_tasks) - 1
                is_ai_task = (chosen_theme == "__AI_POST__")
                task_disp = "AIポスト(固定別枠)" if is_ai_task else f"テーマ: {chosen_theme}"
                self.log("-" * 55)
                self.log(f"[INFO] 🪟 【1窓ローテーション】@{acc_name} [{task_disp}] の実行番が来ました（他即実行待機: {rem_queue} 件）。アカウント窓を1窓のみ起動します。")
                self.root.after(0, lambda an=acc_name, td=task_disp: self.status_lbl.config(text=f"● 実行中: @{an} [{td}] (1窓のみ起動中)", fg="#38bdf8"))

                if is_ai_task:
                    wait_sec = self._execute_single_ai_post(target_state, p)
                    last_wait_log_key = None
                    next_ai_dt = datetime.now() + timedelta(seconds=wait_sec)
                    target_state["ai_next_run_time"] = next_ai_dt
                    rem_min = wait_sec // 60
                    iv_disp = target_state.get("last_interval_label") or "設定値"
                    if target_state.get("last_post_ok", False):
                        self.log(f"[INFO] 🤖 @{acc_name} [AIポスト] の処理完了（間隔: {iv_disp}）。アカウント窓を完全終了しました（固定AI専用Windowは維持）。次回AI予定: {next_ai_dt.strftime('%H:%M:%S')} (約{rem_min}分後)")
                    else:
                        self.log(f"[WARN] ⚠️ @{acc_name} [AIポスト] は今回エラー/未完了のためリトライ待機に入ります。次回予定: {next_ai_dt.strftime('%H:%M:%S')} (約{rem_min}分後)")
                else:
                    # 1アカウント・1テーマ分だけブラウザを起動 ➔ 1件投稿 ➔ ブラウザ完全終了
                    wait_sec = self._execute_single_post(target_state, p, target_theme=chosen_theme)
                    last_wait_log_key = None

                    # 次回予定時刻は「今回実行したテーマのみ」に記録（他の重複テーマを待たせない）
                    next_theme_dt = datetime.now() + timedelta(seconds=wait_sec)
                    target_state.setdefault("theme_next_run_times", {})[chosen_theme] = next_theme_dt
                    target_state["next_run_time"] = next_theme_dt
                    rem_min = wait_sec // 60
                    iv_disp = target_state.get("last_interval_label") or "設定値"
                    if target_state.get("last_post_ok", False):
                        self.log(f"[INFO] 🌿 @{acc_name} [テーマ: {chosen_theme}] の処理完了（ポスト間隔: {iv_disp}）。ブラウザを完全終了しメモリを解放しました。同テーマ次回予定: {next_theme_dt.strftime('%H:%M:%S')} (約{rem_min}分後)")
                    else:
                        self.log(f"[WARN] ⚠️ @{acc_name} [テーマ: {chosen_theme}] は今回の投稿でエラー/未確認のためリトライ待機に入ります（通常ポスト間隔: {iv_disp}）。同テーマ再試行予定: {next_theme_dt.strftime('%H:%M:%S')} (約{rem_min}分後)")
                self.root.after(0, lambda: self.load_excel_data(silent=True))

                # Chrome終了後のファイルハンドル解放を少し待ってから次のタスクへ遷移
                if rem_queue > 0 and self.is_running:
                    time.sleep(1.2)

                # 時間が被った別テーマやAIポスト・別アカウントがあれば、待機せず即座に次のループで連続実行！
                continue

            # 4. 到達したテーマ/アカウントがない場合（全テーマ待機中 / 時間帯待ち）
            # 常に開いているブラウザは「0」！メモリは完全に解放された状態！
            if not ready_now_or_later_tasks:
                all_valid_pending = [
                    a for a in account_states
                    if a["posts_file"] and os.path.exists(a["posts_file"])
                    and (
                        any(self._is_unposted_item(p_it) for p_it in read_excel_records(a["posts_file"]))
                        or self._has_pending_ai_post_work(read_ai_post_config_from_xlsx(a["posts_file"]), a["posts_file"], a["name"], allow_reset=False)
                    )
                ]
                if not all_valid_pending and not future_delete_tasks:
                    break
                if future_delete_tasks:
                    del_dt, del_acc, del_pid = min(future_delete_tasks, key=lambda item: item[0])
                    del_left = max(1.0, (del_dt - datetime.now()).total_seconds())
                    sleep_s = max(1, min(20, int(del_left)))
                else:
                    sleep_s = 20
                slot_wait_key = ("timeslot", waiting_timeslot_count, len(future_delete_tasks))
                if last_wait_log_key != slot_wait_key:
                    last_wait_log_key = slot_wait_key
                    self.log(f"[INFO] ⏳ 指定の実行時間・曜日の到来待ちのため待機中 ({waiting_timeslot_count} アカウント / アカウントブラウザ完全終了・省メモリ)")
                self.root.after(0, lambda cnt=waiting_timeslot_count: self.status_lbl.config(
                    text=f"● 待機中: 指定の実行時間・曜日の到来待ち ({cnt} アカウント) [省メモリ待機]",
                    fg="#fbbf24"
                ))
                for _ in range(sleep_s):
                    if not self.is_running:
                        break
                    time.sleep(1)
                continue

            nearest_dt, _, _, nearest_acc, nearest_theme = min(ready_now_or_later_tasks, key=lambda item: item[0])
            nearest_label = "AIポスト" if nearest_theme == "__AI_POST__" else f"テーマ: {nearest_theme}"
            secs_left = max(1.0, (nearest_dt - datetime.now()).total_seconds())
            mins_left = int(secs_left // 60)
            secs_rem = int(secs_left % 60)
            time_disp = f"{mins_left:02d}分{secs_rem:02d}秒"

            del_left = None
            if future_delete_tasks:
                del_dt, del_acc, del_pid = min(future_delete_tasks, key=lambda item: item[0])
                del_left = max(1.0, (del_dt - datetime.now()).total_seconds())
            if del_left is not None and del_left < secs_left:
                dm, ds = int(del_left // 60), int(del_left % 60)
                del_disp = f"{dm:02d}分{ds:02d}秒"
                wait_key = ("del_next", del_acc, str(del_pid), del_dt.strftime('%H:%M:%S'))
                if last_wait_log_key != wait_key:
                    last_wait_log_key = wait_key
                    self.log(f"[INFO] 🗑️ 自動削除予定まで待機中: @{del_acc} Post #{del_pid} 予定 {del_dt.strftime('%H:%M:%S')} (あと約{del_disp}) [省メモリ待機中]")
                self.root.after(0, lambda an=del_acc, pid=del_pid, td=del_disp: self.status_lbl.config(
                    text=f"● 自動削除待機中: @{an} Post #{pid} (あと {td}) [省メモリ待機]",
                    fg="#f472b6"
                ))
                sleep_round = max(1, min(10, int(del_left)))
            else:
                wait_key = (nearest_acc['name'], nearest_label, nearest_dt.strftime('%H:%M:%S'))
                if last_wait_log_key != wait_key:
                    last_wait_log_key = wait_key
                    self.log(f"[INFO] ⏳ 次回実行まで待機中: @{nearest_acc['name']} [{nearest_label}] 次回予定 {nearest_dt.strftime('%H:%M:%S')} (あと約{mins_left}分{secs_rem:02d}秒 / 省メモリ待機中)")

                self.root.after(0, lambda an=nearest_acc['name'], th=nearest_label, td=time_disp: self.status_lbl.config(
                    text=f"● 待機中: 次回 @{an} [{th}] (あと {td}) [アカウント窓完全終了・省メモリ]",
                    fg="#10b981"
                ))
                sleep_round = max(1, min(10, int(secs_left)))

            # 1秒刻みで停止フラグを監視しながら待機
            for _ in range(sleep_round):
                if not self.is_running:
                    break
                time.sleep(1)

    def _execute_single_post(self, acc_state, p, target_theme=None):
        """
        1アカウント分のブラウザを単独起動し、1件投稿を実行して直ちにブラウザを完全クローズする。
        """
        account = acc_state["account"]
        account_name = acc_state["name"]
        posts_file = acc_state["posts_file"]
        cycle_num = acc_state.get("cycle_num", 1)
        acc_state["last_post_ok"] = False
        _THREAD_LOG_LOCAL.account_name = sanitize_account_folder_name(account_name)
        get_account_images_dir(account_name, create=True)

        # アカウント情報.xlsx から最新データ（パスワード等）を即時再取得
        if self.account_config_path and os.path.exists(self.account_config_path):
            try:
                for lr in read_excel_records(self.account_config_path):
                    if str(lr.get("アカウントID") or "").strip().lstrip("@") == account_name.lstrip("@"):
                        account = lr
                        acc_state["account"] = lr
                        break
            except Exception:
                pass

        if acc_state.get("checkpoint_paused"):
            self.log(f"[WARN] 🛑 [{account_name}] 電話番号/本人確認ロック保護により一時停止中のためスキップします。")
            return 3600

        custom_settings = read_account_settings_from_post_file(posts_file) if (posts_file and os.path.exists(posts_file)) else {}
        theme_map = read_theme_settings_from_xlsx(posts_file) if (posts_file and os.path.exists(posts_file)) else {}
        _, clean_acc_id, prof_name, profile_dir = _resolve_profile_dir_for_account(account, custom_settings=custom_settings)
        profile_subpath = f"chrome_profiles/{prof_name}"
        os.makedirs(profile_dir, exist_ok=True)
        proxy_str = extract_proxy_from_account(account)

        if "min_interval_sec" in custom_settings:
            min_delay = custom_settings["min_interval_sec"]
            max_delay = custom_settings["max_interval_sec"]
            interval_label = custom_settings.get("interval_str", f"{min_delay}〜{max_delay}秒")
        else:
            min_delay = 7200
            max_delay = 21600
            interval_label = "120〜360分"

        post_mode = custom_settings.get("post_mode", 1)
        mode_label = "ランダム" if post_mode == 1 else "上から順"

        all_posts = read_excel_records(posts_file)
        unposted = [p_it for p_it in all_posts if self._is_unposted_item(p_it)]
        if not unposted:
            if self.var_auto_loop.get():
                reset_cnt = reset_posts_file_silent(posts_file)
                self.log(f"[INFO] [{account_name}] 未投稿が0件のため、全 {reset_cnt} 件を『未投稿』に自動リセットしました！")
                self.root.after(0, lambda: self.load_excel_data(silent=True))
                all_posts = read_excel_records(posts_file)
                unposted = [p_it for p_it in all_posts if self._is_unposted_item(p_it)]

            if not unposted:
                self.log(f"[WARN] [{account_name}] '{os.path.basename(posts_file)}' に有効な投稿文章がありません。")
                return 300

        now_dt = datetime.now()
        eligible_by_theme = {}
        skipped_by_post_slot = {}
        for p_it in unposted:
            ps = resolve_post_theme_schedule(p_it, theme_map, custom_settings, now_dt=now_dt)
            t_key = ps["theme"] or "基本"
            if ps["is_eligible_now"]:
                eligible_by_theme.setdefault(t_key, []).append((p_it, ps))
            elif ps.get("row_time_slot") or ps.get("row_weekdays"):
                skipped_by_post_slot[t_key] = skipped_by_post_slot.get(t_key, 0) + 1

        eligible_count = sum(len(v) for v in eligible_by_theme.values())
        if eligible_count == 0:
            self.log(f"[INFO] ⏳ [{account_name}] 未投稿 {len(unposted)} 件はありますが、現在時刻({now_dt.strftime('%Y-%m-%d %H:%M')})の投稿時間・実行時間・曜日に該当するポストがありません。到来まで待機します。")
            return 120

        # 指定テーマがある場合はそのテーマを直接実行（なければ有効テーマからローテーション選択）
        theme_keys = list(eligible_by_theme.keys())
        if target_theme and target_theme in eligible_by_theme:
            chosen_theme = target_theme
        else:
            t_rot = acc_state.get("theme_rotation_counter", 0)
            chosen_theme = theme_keys[t_rot % len(theme_keys)]
            acc_state["theme_rotation_counter"] = t_rot + 1
        theme_candidates = eligible_by_theme[chosen_theme]

        if skipped_by_post_slot.get(chosen_theme, 0) > 0:
            self.log(f"[INFO] ⏭️ [{account_name}] [テーマ「{chosen_theme}」] 個別「投稿時間/曜日」外のため {skipped_by_post_slot[chosen_theme]} 件を即スキップし、実行可能な {len(theme_candidates)} 件から次ポストへ進みます。")

        theme_mode = int(theme_candidates[0][1].get("post_mode", post_mode))
        if theme_mode == 1:
            post_item, post_sched = random.choice(theme_candidates)
            self.log(f"[{account_name}] 【テーマ「{chosen_theme}」 モード1: ランダム】有効未投稿 {len(theme_candidates)}件 (全テーマ合計 {eligible_count}/{len(unposted)} 件) から1件を選択して投稿します。")
        else:
            post_item, post_sched = theme_candidates[0]
            self.log(f"[{account_name}] 【テーマ「{chosen_theme}」 モード0: 上から順】有効未投稿 {len(theme_candidates)}件 (全テーマ合計 {eligible_count}/{len(unposted)} 件) 中の先頭を選択して投稿します。")

        post_theme = post_sched["theme"]
        min_delay = int(post_sched.get("min_interval_sec", min_delay))
        max_delay = int(post_sched.get("max_interval_sec", max_delay))
        interval_label = post_sched.get("interval_str", interval_label)
        acc_state["last_interval_label"] = interval_label
        if post_theme:
            get_account_images_dir(account_name, create=True, theme_name=post_theme)

        os.makedirs(profile_dir, exist_ok=True)
        # 過去のクラッシュ残骸(SingletonLock)を事前除去してChrome起動失敗を防止
        for lk in ["SingletonLock", "SingletonCookie", "SingletonSocket"]:
            try:
                lk_p = os.path.join(profile_dir, lk)
                if os.path.exists(lk_p):
                    os.remove(lk_p)
            except Exception:
                pass

        context = None
        row_idx = post_item["_row_idx"]
        post_id = post_item.get("ID") or post_item.get("id") or row_idx - 1

        try:
            context = safe_launch_persistent_context(p, profile_dir, headless=False, log_func=self.log, proxy_str=proxy_str)
            self.current_context = context
            page = context.pages[0] if context.pages else context.new_page()
            self.current_page = page
            self.current_account_name = account_name
            self.current_profile_dir = profile_dir

            if not self.is_running or self.stop_requested:
                self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                return 0

            if acc_state.get("pure_profile_mode"):
                session_token = ""
                self.log(f"[INFO] 🛡️ [{account_name}] 【ID/PWプロファイル運用モード】sessionidは使用せず、Chromeプロファイルの正規セッションで起動します。")
            else:
                session_token = str(account.get("auth_token") or account.get("Authトークン_sessionid") or account.get("sessionid") or "").strip()
                if session_token:
                    inject_session_cookies(context, session_token, account_name, log_func=self.log)

            # リダイレクトループ(ERR_TOO_MANY_REDIRECTS)自動自己修復付き遷移
            safe_goto_threads(page, context, session_token, account_name, log_func=self.log, timeout=60000)
            time.sleep(3)

            if not self.is_running or self.stop_requested:
                self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                return 0

            is_cp, cp_why = detect_phone_checkpoint_screen(page)
            if is_cp:
                acc_state["checkpoint_paused"] = True
                self.log("=" * 60)
                self.log(f"[WARN] 🚨 [{account_name}] 携帯電話番号（SMS）確認・本人確認画面を検知しました（{cp_why}）。")
                self.log("[WARN] 🛡️ アカウント保護のため、このアカウントの自動投稿を安全停止（自動再試行をストップ）します。")
                self.log("[INFO] 💡 【Hyonix/別PCでの復旧手順】① 元のPC(またはスマホアプリ/同一プロキシ)でSMS認証を解除 ② 「アカウント情報.xlsx」の『プロキシ』列に専用IP(Residential Proxy)を設定 ③ 『🌐 ブラウザでログイン（手動操作）』から再保存してください。")
                capture_error_diagnostic(page, account_name, "携帯電話番号認証要求", None, self.log)
                self.log("=" * 60)
                return 3600

            is_logged_in = ensure_authenticated_session(
                page, context, account, self.account_config_path, log_func=self.log, wait_timeout_sec=300, acc_state=acc_state
            )
            if not is_logged_in:
                is_cp_after, cp_why_after = detect_phone_checkpoint_screen(page)
                if is_cp_after or acc_state.get("checkpoint_paused"):
                    acc_state["checkpoint_paused"] = True
                    self.log("=" * 60)
                    self.log(f"[WARN] 🚨 [{account_name}] 認証中に電話番号/本人確認ロックを検知したため、自動停止します（{cp_why_after or 'checkpoint'}）。")
                    self.log("[INFO] 💡 無理に自動再試行せず、元のPCやプロキシ環境で手動解除してください。")
                    self.log("=" * 60)
                    return 3600
                if acc_state.get("login_cooldown_started"):
                    rem = int(max(60, acc_state.get("login_cooldown_until", 0) - time.time()))
                    self.log(f"[INFO] ⏳ [{account_name}] 15分の安全冷却完了後にID/PW自動ログインを実行します（次回実行予定: 約{rem//60}分後）。")
                    return rem
                self.log(f"[ERROR] [{account_name}] ログイン認証が完了しなかったため、このアカウントの今回の投稿をスキップします。")
                return 300

            # 認証完了後にのみ省メモリ通信ブロックを適用（認証・チャレンジ中の画像/スクリプト遮断によるロック誘発を防止）
            if self.var_block_media.get():
                setup_media_blocking(context, log_func=self.log)

            # Metaが発行・更新した最新セッションIDをメモリおよびアカウント情報.xlsxに双方向自動同期
            fresh_tok = save_context_cookies_to_excel(context, self.account_config_path, account_name, log_func=self.log)
            if fresh_tok:
                account["auth_token"] = fresh_tok
                acc_state["account"]["auth_token"] = fresh_tok

            text_content = expand_spintax_and_placeholders(self._extract_post_text(post_item))
            raw_image = self._extract_raw_image(post_item)
            resolved_img = resolve_image_path(raw_image, text_content, account_name=account_name, theme_name=post_theme)
            raw_topic_source = self._extract_topic_or_community(post_item) or str(custom_settings.get("topic") or "").strip()

            target_topic, topic_step_info = _select_topic_step(
                raw_topic_source,
                account_name,
                scope="reg",
                base_dir=BASE_DIR,
                enable_ab_test=self.var_topic_ab_test.get(),
                log_func=self.log,
            )

            topic_info_msg = f"「{target_topic}」" if target_topic else "なし"
            theme_disp_msg = f", テーマ: 「{post_theme}」({post_sched['time_slot']} / {post_sched.get('weekdays', '毎日')} / ポスト間隔:{interval_label})" if post_theme else ""
            img_disp_msg = f", 画像: {os.path.basename(resolved_img)}" if resolved_img else ""
            self.log(f"[{account_name}] Post #{post_id} ({len(text_content)}文字, トピック: {topic_info_msg}{theme_disp_msg}{img_disp_msg}) を投稿中...")

            # 1. 別のページにいる場合はホームに戻る
            try:
                cur_url = page.url.split('?')[0].rstrip('/')
                if cur_url not in ("https://www.threads.net", "https://www.threads.com"):
                    self.log(f"[{account_name}] 現在のページ({cur_url})からホーム(https://www.threads.net/)へ戻ります...")
                    safe_goto_threads(page, context, session_token, account_name, log_func=self.log, timeout=30000)
                    time.sleep(2.0)
            except Exception:
                pass

            try:
                page.keyboard.press("Escape")
                time.sleep(0.3)
            except Exception:
                pass

            # 提案新機能1: 投稿前のステルス巡回（別PC移行直後は15秒以上の慎重なウォームアップ巡回を自動実施）
            if not self.is_running or self.stop_requested:
                self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                return 0

            fp_migration = get_or_create_fingerprint(profile_dir)
            if fp_migration.get("needs_migration_warmup"):
                self.log(f"[INFO] 🛡️ [{account_name}] 別PC/VPS移行直後のため、Metaロック対策として約15秒間のウォームアップ閲覧を実行します...")
                perform_stealth_feed_patrol(page, account_name, log_func=self.log, abort_check=lambda: not self.is_running or self.stop_requested)
                for _wm in range(6):
                    if not self.is_running or self.stop_requested:
                        self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                        return 0
                    time.sleep(1.0)
                try:
                    fp_migration["needs_migration_warmup"] = False
                    with open(os.path.join(profile_dir, "fingerprint.json"), "w", encoding="utf-8") as _fp_w:
                        json.dump(fp_migration, _fp_w, ensure_ascii=False, indent=2)
                except Exception:
                    pass
            elif self.var_stealth_patrol.get():
                perform_stealth_feed_patrol(page, account_name, log_func=self.log, abort_check=lambda: not self.is_running or self.stop_requested)

            if not self.is_running or self.stop_requested:
                self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                return 0

            # 2. 2段階フェイルセーフ投稿を実行
            #    【第1優先】画面左下の円形「＋」ボタンからの投稿
            #    【第2優先】失敗時はタイムライン上部の「最近どう？ / 投稿」枠からの代替投稿
            #    ※ どちらか一方が成功した時点で直ちに完了し、2重投稿を完全に防止します
            posted_ok, post_err_msg = execute_threads_post_with_fallback(
                page=page,
                account_name=account_name,
                text_content=text_content,
                target_topic=target_topic,
                resolved_img=resolved_img,
                log_func=self.log,
                abort_check=lambda: not self.is_running or self.stop_requested
            )

            if not posted_ok:
                raise Exception(post_err_msg or "投稿処理に失敗しました（左下「＋」ボタンおよび「最近どう？」枠の両方で投稿できませんでした）。")

            finish_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            if topic_step_info:
                _commit_topic_step(topic_step_info)
            update_post_status(posts_file, row_idx, status="投稿完了", finish_time=finish_time, error_msg="", sheet_name=post_item.get("_sheet_name"), applied_topic=target_topic)
            topic_suffix = f" (トピック: 「{target_topic}」)" if target_topic else ""
            self.log(f"[SUCCESS] [{account_name}] Post #{post_id} 投稿成功！ (投稿時間: {finish_time} / Excel更新{topic_suffix})")
            self._enqueue_delete_if_configured(profile_dir, account_name, posts_file, row_idx, post_item, post_id, text_content)
            acc_state["consecutive_errors"] = 0
            acc_state["last_post_ok"] = True

            # 投稿後の待機時間を決定（テーマごとのポスト間隔を使用）
            wait_sec = random.randint(min_delay, max_delay)
            return wait_sec

        except Exception as post_err:
            err_str = str(post_err)
            # リダイレクトループエラー (ERR_TOO_MANY_REDIRECTS) の即時自動修復＆再試行セーフティ
            if ("ERR_TOO_MANY_REDIRECTS" in err_str or "too many redirects" in err_str.lower() or "リダイレクトが繰り返し" in err_str) and not acc_state.get("_retried_redirect", False):
                self.log("=" * 60)
                self.log(f"[WARN] 🔄 [{account_name}] リダイレクトループエラー (net::ERR_TOO_MANY_REDIRECTS) を検知しました。")
                self.log(f"[INFO] 🧹 [{account_name}] 破損Cookieを完全消去し、失効したsessionidを破棄して【ID/PWプロファイル運用】へ自動移行します...")
                self.log("=" * 60)
                acc_state["_retried_redirect"] = True
                acc_state["pure_profile_mode"] = True
                if isinstance(account, dict):
                    account["auth_token"] = ""
                try:
                    if context:
                        clear_auth_cookies_preserve_device(context, log_func=self.log)
                        time.sleep(1.0)
                        context.close()
                except Exception:
                    pass
                time.sleep(2.0)
                return 15

            acc_state["_retried_redirect"] = False
            acc_state["consecutive_errors"] = acc_state.get("consecutive_errors", 0) + 1
            err_count = acc_state["consecutive_errors"]

            screen_msgs = []
            is_warning = False
            warning_keywords = [
                "コミュニティガイドライン",
                "制限されています",
                "利用を制限",
                "一時的に制限",
                "ブロックされています",
                "アクションがブロック",
                "後でもう一度",
                "後ほどもう一度",
                "不審なアクティビティ",
                "本人確認",
                "アカウントが一時停止",
                "セッションの有効期限",
                "セッションが無効",
                "利用制限",
                "スパム"
            ]

            if 'page' in locals() and page:
                diag = capture_error_diagnostic(page, account_name, f"Post #{post_id}", post_err, self.log)
                short_reason = diag.get("short_reason", str(post_err))
                screen_msgs = diag.get("screen_messages", [])
                self.log(f"[ERROR] [{account_name}] Post #{post_id} 投稿エラー: {short_reason}")
                if screen_msgs:
                    for sm in screen_msgs:
                        self.log(f"[ERROR] [{account_name}] 画面上のメッセージ: 「{sm}」")
                        if any(wk in sm for wk in warning_keywords):
                            is_warning = True
                if diag.get("screenshot_saved"):
                    self.log(f"[INFO] [{account_name}] 📸 エラー画面を保存しました: {diag['rel_screenshot']}")
                finish_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                excel_err_text = f"[{finish_time}] {short_reason} (スクショ: {diag.get('rel_screenshot', '')})"
                update_post_status(posts_file, row_idx, status="エラー", finish_time=None, error_msg=excel_err_text, sheet_name=post_item.get("_sheet_name"))
            else:
                short_reason = str(post_err)
                self.log(f"[ERROR] [{account_name}] 投稿処理エラー: {post_err}")

            if 'page' in locals() and page:
                try:
                    cp_exc, cp_exc_why = detect_phone_checkpoint_screen(page)
                    if cp_exc:
                        acc_state["checkpoint_paused"] = True
                        self.log(f"[WARN] 🚨 [{account_name}] エラー中に電話番号確認画面({cp_exc_why})を検知したため、自動停止します。")
                        return 3600
                except Exception:
                    pass

            if any(wk in str(post_err) for wk in warning_keywords):
                is_warning = True

            # 提案新機能2: 不安定・警告兆候時の自動プロファイル初期化（クリーンアップ）
            if self.var_auto_clean_profile.get():
                trigger_clean = False
                clean_reason = ""
                if is_warning:
                    trigger_clean = True
                    clean_reason = f"Meta画面警告検知 ({screen_msgs[0] if screen_msgs else short_reason})"
                elif err_count >= 2:
                    trigger_clean = True
                    clean_reason = f"連続投稿エラー ({err_count}回連続失敗)"

                if trigger_clean:
                    if context:
                        try:
                            context.close()
                            context = None
                        except Exception:
                            pass
                    time.sleep(1.0)
                    clean_account_profile(account_name, profile_dir, reason=clean_reason, log_func=self.log)
                    acc_state["consecutive_errors"] = 0

                    if is_warning:
                        cooldown_sec = random.randint(900, 1800)
                        self.log(f"[WARN] [{account_name}] ⚠️ アカウント保護のため次回までクールダウン待機（{cooldown_sec // 60}分）を設定します。")
                        return cooldown_sec

            return 300
        finally:
            if not self.is_running or self.stop_requested:
                try:
                    if 'page' in locals() and page and not page.is_closed():
                        self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                except Exception:
                    pass
            if context:
                try:
                    # 【提案3】Metaが発行・更新した最新Cookieを自動抽出し、プロファイルとExcelを延命保存
                    auto_refresh_and_save_session(context, account_name, profile_dir, self.account_config_path, log_func=self.log)
                except Exception:
                    pass
                try:
                    context.close()
                except Exception:
                    pass
                time.sleep(0.8)
            self.current_context = None
            self.current_page = None
            _THREAD_LOG_LOCAL.account_name = ""

    def _execute_daily_greeting_post(self, acc_state, daily_data, p):
        """
        🌅 【日常つぶやき・あいさつ枠】
        プロモ投稿間隔とは完全に独立し、指定時間帯（朝・昼・夜など）に合致した日常ポストを専用投稿。
        - リンクプレビューやトピックの強制付与は行わず、自然な日常の呟きとして投稿
        - 投稿後は直ちにブラウザを完全終了してメモリを100%解放
        - Excelの「日常ポスト」シートに本日完了（最終投稿日・最終投稿日時）を記録
        """
        account = acc_state["account"]
        account_name = acc_state["name"]
        posts_file = daily_data["filepath"]
        slot_name = daily_data["slot_name"]
        _THREAD_LOG_LOCAL.account_name = sanitize_account_folder_name(account_name)
        get_account_images_dir(account_name, create=True)
        time_slot = daily_data["time_slot"]
        post_text = expand_spintax_and_placeholders(daily_data.get("raw_text") or daily_data["post_text"])
        row_indices = daily_data["row_indices"]
        sheet_name = daily_data["sheet_name"]

        custom_settings = read_account_settings_from_post_file(posts_file) if (posts_file and os.path.exists(posts_file)) else {}
        _, clean_acc_id, prof_name, profile_dir = _resolve_profile_dir_for_account(account, custom_settings=custom_settings)
        profile_subpath = f"chrome_profiles/{prof_name}"
        os.makedirs(profile_dir, exist_ok=True)

        # 過去のクラッシュ残骸(SingletonLock)を事前除去
        for lk in ["SingletonLock", "SingletonCookie", "SingletonSocket"]:
            try:
                lk_p = os.path.join(profile_dir, lk)
                if os.path.exists(lk_p):
                    os.remove(lk_p)
            except Exception:
                pass

        if acc_state.get("checkpoint_paused"):
            self.log(f"[WARN] 🛑 [{account_name}] 電話番号/本人確認ロック保護により一時停止中のため日常ポストをスキップします。")
            return False

        self.log(f"[{account_name}] 🌅 日常つぶやき【{slot_name}】({time_slot}) 自動投稿を開始（スピンタックス＆動的日付展開済: {post_text[:35]}...）")
        proxy_str = extract_proxy_from_account(account)
        context = None
        page = None
        try:
            context = safe_launch_persistent_context(p, profile_dir, headless=False, log_func=self.log, proxy_str=proxy_str)
            self.current_context = context
            page = context.pages[0] if context.pages else context.new_page()
            self.current_page = page
            self.current_account_name = account_name
            self.current_profile_dir = profile_dir

            if not self.is_running or self.stop_requested:
                self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                return False

            if acc_state.get("pure_profile_mode"):
                session_token = ""
                self.log(f"[INFO] 🛡️ [{account_name}] 【ID/PWプロファイル運用モード】sessionidは使用せず、Chromeプロファイルの正規セッションで日常投稿を起動します。")
            else:
                session_token = str(account.get("auth_token") or account.get("Authトークン_sessionid") or account.get("sessionid") or "").strip()
                if session_token:
                    inject_session_cookies(context, session_token, account_name, log_func=self.log)

            safe_goto_threads(page, context, session_token, account_name, log_func=self.log, timeout=60000)
            time.sleep(3)

            if not self.is_running or self.stop_requested:
                self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                return False

            is_cp_d, cp_why_d = detect_phone_checkpoint_screen(page)
            if is_cp_d:
                acc_state["checkpoint_paused"] = True
                self.log(f"[WARN] 🚨 [{account_name}] 日常ポスト起動時に電話番号確認画面を検知したため停止します（{cp_why_d}）。")
                capture_error_diagnostic(page, account_name, "携帯電話番号認証要求(日常)", None, self.log)
                return False

            is_logged_in = ensure_authenticated_session(
                page, context, account, self.account_config_path, log_func=self.log, wait_timeout_sec=300, acc_state=acc_state
            )
            if not is_logged_in:
                is_cp_da, _ = detect_phone_checkpoint_screen(page)
                if is_cp_da or acc_state.get("checkpoint_paused"):
                    acc_state["checkpoint_paused"] = True
                self.log(f"[ERROR] [{account_name}] ログイン認証が完了しなかったため日常投稿をスキップします。")
                return False

            if self.var_block_media.get():
                setup_media_blocking(context, log_func=self.log)

            # Metaが発行・更新した最新セッションIDをメモリおよびアカウント情報.xlsxに双方向自動同期
            fresh_tok = save_context_cookies_to_excel(context, self.account_config_path, account_name, log_func=self.log)
            if fresh_tok:
                account["auth_token"] = fresh_tok
                acc_state["account"]["auth_token"] = fresh_tok

            try:
                cur_url = page.url.split('?')[0].rstrip('/')
                if cur_url not in ("https://www.threads.net", "https://www.threads.com"):
                    safe_goto_threads(page, context, session_token, account_name, log_func=self.log, timeout=30000)
                    time.sleep(2.0)
            except Exception:
                pass

            try:
                page.keyboard.press("Escape")
                time.sleep(0.3)
            except Exception:
                pass

            if not self.is_running or self.stop_requested:
                self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                return False

            if self.var_stealth_patrol.get():
                perform_stealth_feed_patrol(page, account_name, log_func=self.log, abort_check=lambda: not self.is_running or self.stop_requested)

            if not self.is_running or self.stop_requested:
                self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                return False

            # トピック設定（日常ポストの「コミュニティまたはトピック」列から設定可能）
            daily_raw_topic = daily_data.get("topic", "")
            target_topic = None
            daily_topic_step = None
            if daily_raw_topic:
                target_topic, daily_topic_step = _select_topic_step(
                    daily_raw_topic,
                    account_name,
                    scope="daily",
                    base_dir=BASE_DIR,
                    enable_ab_test=self.var_topic_ab_test.get(),
                    log_func=self.log,
                )

            # 2段階フェイルセーフ投稿（左下「＋」ボタン優先、失敗時はタイムライン上部「最近どう？ / 投稿」枠）
            # ※ どちらか一方が成功した時点で完了し、2重投稿を完全に防止
            posted_ok, post_err_msg = execute_threads_post_with_fallback(
                page=page,
                account_name=account_name,
                text_content=post_text,
                target_topic=target_topic,
                resolved_img=None,
                log_func=self.log,
                abort_check=lambda: not self.is_running or self.stop_requested
            )

            if not posted_ok:
                raise Exception(post_err_msg or "日常ポスト送信が完了できませんでした。")

            if daily_topic_step:
                _commit_topic_step(daily_topic_step)
            update_daily_post_status(posts_file, sheet_name, row_indices)
            self.log(f"[SUCCESS] [{account_name}] 🎉 🌅 日常つぶやき【{slot_name}】の自動投稿に成功しました！(Excelの「日常ポスト」シートに本日完了を記録)")
            return True
        except Exception as e:
            if page:
                diag = capture_error_diagnostic(page, account_name, f"DailyPost {slot_name}", e, self.log)
                self.log(f"[ERROR] [{account_name}] 🌅 日常ポスト投稿エラー: {diag.get('short_reason', str(e))}")
            else:
                self.log(f"[ERROR] [{account_name}] 🌅 日常ポスト投稿エラー: {e}")
            return False
        finally:
            if not self.is_running or self.stop_requested:
                try:
                    if page and not page.is_closed():
                        self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                except Exception:
                    pass
            if context:
                try:
                    # 【提案3】日常ポスト投稿後もセッションCookieを自動抽出して延命更新
                    auto_refresh_and_save_session(context, account_name, profile_dir, self.account_config_path, log_func=self.log)
                except Exception:
                    pass
                try:
                    context.close()
                except Exception:
                    pass
            self.current_context = None
            self.current_page = None
            _THREAD_LOG_LOCAL.account_name = ""

    def _is_pending_ai_row(self, row_dict):
        if not isinstance(row_dict, dict):
            return False
        st = str(row_dict.get("status") or "").strip()
        if any(x in st for x in ("完了", "投稿済", "削除")):
            return False
        if st in ("", "指示待機", "未投稿", "待機", "pending"):
            return bool(str(row_dict.get("prompt") or "").strip())
        return False

    def _has_pending_ai_post_work(self, ai_cfg, posts_file=None, account_name="", allow_reset=True):
        if not isinstance(ai_cfg, dict) or not ai_cfg.get("enabled"):
            return False
        sections = ai_cfg.get("prompt_sections") or {}
        if any(str(v or "").strip() for v in sections.values()):
            return True
        if str(ai_cfg.get("memo") or "").strip():
            return True
        rows = ai_cfg.get("rows") or []
        if any(self._is_pending_ai_row(r) for r in rows):
            return True
        if allow_reset and self.var_auto_loop.get() and posts_file:
            reset_cnt = reset_ai_post_rows_silent(posts_file)
            if reset_cnt > 0:
                self.log(f"[INFO] 🔁 [{account_name}] AIポスト全件完了に伴い指示テーブル {reset_cnt} 件を『指示待機』へ自動リセットしました。")
                return True
        return False

    def _execute_single_ai_post(self, acc_state, p):
        """
        固定ポストとは完全別枠の『AIポスト』を1件生成＆投稿する。
        ・AI生成ウィンドウ連携がONの場合は固定『chrome_profiles/_ai_window』(CDP:9333)を使用（実行終了時に自動クローズ）。
        ・Threads投稿ウィンドウは必ず各アカウント別の『chrome_profiles/<アカウント名>』を起動し投稿後クローズ。
        """
        ai_seq_before = _AI_WINDOW_USED_SEQ
        try:
            account = acc_state["account"]
            account_name = acc_state["name"]
            posts_file = acc_state["posts_file"]
            acc_state["last_post_ok"] = False
            _THREAD_LOG_LOCAL.account_name = sanitize_account_folder_name(account_name)
            get_account_images_dir(account_name, create=True)

            if self.account_config_path and os.path.exists(self.account_config_path):
                try:
                    for lr in read_excel_records(self.account_config_path):
                        if str(lr.get("アカウントID") or "").strip().lstrip("@") == account_name.lstrip("@"):
                            account = lr
                            acc_state["account"] = lr
                            break
                except Exception:
                    pass

            if acc_state.get("checkpoint_paused"):
                self.log(f"[WARN] 🛑 [{account_name}] 電話番号/本人確認ロック保護により一時停止中のためAIポストをスキップします。")
                return 3600

            ai_cfg = read_ai_post_config_from_xlsx(posts_file)
            if not ai_cfg.get("enabled"):
                return 300

            min_delay = int(ai_cfg.get("min_interval_sec") or 7200)
            max_delay = int(ai_cfg.get("max_interval_sec") or 21600)
            interval_label = ai_cfg.get("interval_str") or "120〜360分"
            acc_state["last_interval_label"] = interval_label

            rows = ai_cfg.get("rows") or []
            pending_rows = [r for r in rows if self._is_pending_ai_row(r)]
            sections = ai_cfg.get("prompt_sections") or {}
            has_sections = any(str(v or "").strip() for v in sections.values()) or bool(str(ai_cfg.get("memo") or "").strip())
            if rows and not pending_rows and not has_sections:
                if self.var_auto_loop.get():
                    reset_cnt = reset_ai_post_rows_silent(posts_file)
                    if reset_cnt > 0:
                        self.log(f"[INFO] 🔁 [{account_name}] AIポスト待機行リセット ({reset_cnt}件)。")
                        ai_cfg = read_ai_post_config_from_xlsx(posts_file)
                        rows = ai_cfg.get("rows") or []
                        pending_rows = [r for r in rows if self._is_pending_ai_row(r)]
                if not pending_rows:
                    self.log(f"[INFO] [{account_name}] AIポストの設定プロンプトが空です。")
                    return 1800

            chosen_row = pending_rows[0] if pending_rows else None
            row_idx = chosen_row.get("_row_idx") if chosen_row else None
            prompt_text_src = (
                (chosen_row.get("prompt") if chosen_row else "")
                or str(sections.get("creation_instruction") or "").strip()
                or str(ai_cfg.get("memo") or "").strip()
                or "プロンプト設定に沿ったThreads投稿"
            )
            raw_topic = (
                (chosen_row.get("topic") if chosen_row else "")
                or str(ai_cfg.get("topic") or "").strip()
            ).strip()
            del_spec = resolve_effective_delete_spec(posts_file, chosen_row, source_type="ai")
            post_id = (chosen_row.get("id") if chosen_row else f"AI-{datetime.now().strftime('%H%M%S')}")
            text_content = ""
            used_engine = _parse_engine_list(ai_cfg.get("engine") or "duckai", default_fallback="duckai")[0]

            design_dict = load_account_design_from_xlsx(posts_file, account_id=account_name)
            custom_settings = read_account_settings_from_post_file(posts_file) if (posts_file and os.path.exists(posts_file)) else {}
            _, _, prof_name, profile_dir = _resolve_profile_dir_for_account(account, custom_settings=custom_settings)
            if prof_name == AI_WINDOW_PROFILE_NAME:
                prof_name = sanitize_account_folder_name(account_name) or "account_default"
                profile_dir = os.path.join(BASE_DIR, "chrome_profiles", prof_name)
            os.makedirs(profile_dir, exist_ok=True)
            proxy_str = extract_proxy_from_account(account)

            # ステップ1: 固定AIウィンドウ(またはAPI)で投稿文章を生成（アカウント窓とは完全に別タイミング・別ウィンドウ）
            self.log(f"[INFO] 🤖 [{account_name}] AIポスト生成開始: エンジン={ai_cfg.get('engine')} | AI専用Window連携={'ON(固定:_ai_window)' if ai_cfg.get('ai_window_sync', True) else 'OFF(APIのみ)'} | 投稿先プロファイル=chrome_profiles/{prof_name}")
            active_theme_step = {}
            gen_text, used_engine, gen_err = generate_ai_post_text(
                account_name,
                ai_cfg,
                prompt_row=chosen_row,
                design_dict=design_dict,
                playwright_obj=p,
                base_dir=BASE_DIR,
                log_func=self.log,
                theme_step_out=active_theme_step,
                commit_theme=False,
            )
            active_theme_note = active_theme_step.get("step_label", "")
            if not gen_text:
                err_msg = gen_err or "AI文章生成に失敗しました"
                self.log(f"[ERROR] [{account_name}] AIポスト生成エラー ({used_engine}): {err_msg}")
                record_ai_post_result_in_xlsx(
                    posts_file,
                    row_idx=row_idx,
                    prompt_text=prompt_text_src,
                    topic=raw_topic,
                    delete_after=del_spec,
                    generated_text="",
                    engine_used=used_engine,
                    status="エラー",
                    finish_time=None,
                    error_msg=err_msg,
                    theme_note=active_theme_note,
                )
                return 300

            text_content = _strip_ai_urls_and_citations(expand_spintax_and_placeholders(gen_text)).strip()
            if not text_content or len(text_content) < 10 or _is_ai_pending_placeholder(text_content) or _is_ai_refusal_response(text_content):
                err_msg = "AI文章の出力が未完了または無効な内容のためスレッズへの投稿を中止しました"
                self.log(f"[ERROR] [{account_name}] {err_msg} ({used_engine})")
                record_ai_post_result_in_xlsx(
                    posts_file,
                    row_idx=row_idx,
                    prompt_text=prompt_text_src,
                    topic=raw_topic,
                    delete_after=del_spec,
                    generated_text="",
                    engine_used=used_engine,
                    status="エラー",
                    finish_time=None,
                    error_msg=err_msg,
                    theme_note=active_theme_note,
                )
                return 300

            target_topic, ai_topic_step = _select_topic_step(
                raw_topic,
                account_name,
                scope="ai",
                base_dir=BASE_DIR,
                enable_ab_test=self.var_topic_ab_test.get(),
                log_func=self.log,
            )

            # ステップ2: AI文章の出力完了・確定を確認したうえで、アカウント専用Threadsブラウザを起動して投稿
            self.log(f"[INFO] 🪟 [{account_name}] AI文章の出力完了を確認 ({len(text_content)}文字 / 使用AI: {used_engine}) ➔ アカウント別Window (chrome_profiles/{prof_name}) を起動してスレッズへ投稿します...")
            for lk in ["SingletonLock", "SingletonCookie", "SingletonSocket"]:
                try:
                    lk_p = os.path.join(profile_dir, lk)
                    if os.path.exists(lk_p):
                        os.remove(lk_p)
                except Exception:
                    pass

            context = None
            page = None
            try:
                context = safe_launch_persistent_context(p, profile_dir, headless=False, log_func=self.log, proxy_str=proxy_str)
                self.current_context = context
                page = context.pages[0] if context.pages else context.new_page()
                self.current_page = page
                self.current_account_name = account_name
                self.current_profile_dir = profile_dir

                if not self.is_running or self.stop_requested:
                    self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                    return 0

                if acc_state.get("pure_profile_mode"):
                    session_token = ""
                else:
                    session_token = str(account.get("auth_token") or account.get("Authトークン_sessionid") or account.get("sessionid") or "").strip()
                    if session_token:
                        inject_session_cookies(context, session_token, account_name, log_func=self.log)

                safe_goto_threads(page, context, session_token, account_name, log_func=self.log, timeout=60000)
                time.sleep(3)

                if not self.is_running or self.stop_requested:
                    self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                    return 0

                is_cp, cp_why = detect_phone_checkpoint_screen(page)
                if is_cp:
                    acc_state["checkpoint_paused"] = True
                    self.log(f"[WARN] 🚨 [{account_name}] AIポスト起動時に電話番号確認画面を検知したため停止します（{cp_why}）。")
                    capture_error_diagnostic(page, account_name, "携帯電話番号認証要求(AI)", None, self.log)
                    return 3600

                is_logged_in = ensure_authenticated_session(
                    page, context, account, self.account_config_path, log_func=self.log, wait_timeout_sec=300, acc_state=acc_state
                )
                if not is_logged_in:
                    if acc_state.get("checkpoint_paused"):
                        return 3600
                    self.log(f"[ERROR] [{account_name}] ログイン認証が完了しなかったため今回のAIポストをスキップします。")
                    return 300

                if self.var_block_media.get():
                    setup_media_blocking(context, log_func=self.log)

                fresh_tok = save_context_cookies_to_excel(context, self.account_config_path, account_name, log_func=self.log)
                if fresh_tok:
                    account["auth_token"] = fresh_tok
                    acc_state["account"]["auth_token"] = fresh_tok

                if self.var_stealth_patrol.get():
                    perform_stealth_feed_patrol(page, account_name, log_func=self.log, abort_check=lambda: not self.is_running or self.stop_requested)

                if not self.is_running or self.stop_requested:
                    self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                    return 0

                self.log(f"[{account_name}] 🤖 AIポスト #{post_id} ({len(text_content)}文字, 使用AI: {used_engine}, コミュニティ/トピック: {target_topic or 'なし'}) を投稿中...")
                posted_ok, post_err_msg = execute_threads_post_with_fallback(
                    page=page,
                    account_name=account_name,
                    text_content=text_content,
                    target_topic=target_topic,
                    resolved_img=None,
                    log_func=self.log,
                    abort_check=lambda: not self.is_running or self.stop_requested,
                )
                if not posted_ok:
                    raise Exception(post_err_msg or "AIポスト投稿に失敗しました。")

                finish_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                if ai_topic_step:
                    _commit_topic_step(ai_topic_step)
                if active_theme_step:
                    _commit_ai_theme_step(active_theme_step)
                    next_t_disp = str(active_theme_step.get("next_theme_title") or "").lstrip("■◆▼★☆◎□◇●○▶▷ \t").strip() or "順番リスト"
                    next_it_tot = int(active_theme_step.get("next_total_items") or 0)
                    next_it_idx = int(active_theme_step.get("next_item_idx") or 0)
                    next_it_txt = str(active_theme_step.get("next_item_text") or "").strip()
                    next_sub_disp = f" (項目 {next_it_idx + 1}/{next_it_tot}: {next_it_txt})" if next_it_tot > 0 else ""
                    self.log(f"[INFO] 🔄 [{account_name}] テーマ順番進行: 次回テーマ ➔ {next_t_disp}{next_sub_disp}")
                written_row = record_ai_post_result_in_xlsx(
                    posts_file,
                    row_idx=row_idx,
                    prompt_text=prompt_text_src,
                    topic=target_topic or raw_topic,
                    delete_after=del_spec,
                    generated_text=text_content,
                    engine_used=used_engine,
                    status="投稿完了",
                    finish_time=finish_time,
                    error_msg="",
                    theme_note=active_theme_note,
                )
                self.log(f"[SUCCESS] [{account_name}] 🤖 AIポスト #{post_id} 投稿成功！ (投稿時間: {finish_time} / 使用AI: {used_engine} / AIポストシート更新)")
                if del_spec:
                    self._enqueue_delete_if_configured(
                        profile_dir,
                        account_name,
                        posts_file,
                        int(written_row or row_idx or 0),
                        {"削除時間": del_spec, "_sheet_name": ai_cfg.get("sheet_name") or "AIポスト"},
                        post_id,
                        text_content,
                        source_type="ai",
                    )
                acc_state["consecutive_errors"] = 0
                acc_state["last_post_ok"] = True
                return random.randint(min_delay, max_delay)
            except Exception as e_ai_post:
                diag = capture_error_diagnostic(page, account_name, f"AI Post #{post_id}", e_ai_post, self.log) if page else {"short_reason": str(e_ai_post)}
                short_r = diag.get("short_reason", str(e_ai_post))
                self.log(f"[ERROR] [{account_name}] 🤖 AIポスト投稿エラー: {short_r}")
                record_ai_post_result_in_xlsx(
                    posts_file,
                    row_idx=row_idx,
                    prompt_text=prompt_text_src,
                    topic=target_topic or raw_topic,
                    delete_after=del_spec,
                    generated_text=text_content,
                    engine_used=used_engine,
                    status="エラー",
                    finish_time=None,
                    error_msg=short_r,
                    theme_note=active_theme_note,
                )
                return 300
            finally:
                if not self.is_running or self.stop_requested:
                    try:
                        if page and not page.is_closed():
                            self._wait_for_user_in_open_browser(page, context, account_name, profile_dir)
                    except Exception:
                        pass
                if context:
                    try:
                        auto_refresh_and_save_session(context, account_name, profile_dir, self.account_config_path, log_func=self.log)
                    except Exception:
                        pass
                    try:
                        context.close()
                    except Exception:
                        pass
                    time.sleep(0.8)
                self.current_context = None
                self.current_page = None
                _THREAD_LOG_LOCAL.account_name = ""
        finally:
            if _AI_WINDOW_USED_SEQ != ai_seq_before:
                try:
                    close_fixed_ai_window(base_dir=BASE_DIR, cdp_port=AI_WINDOW_CDP_PORT, log_func=self.log)
                except Exception:
                    pass

    def _run_legacy_sequential_loop(self, active_accounts, p):
        cycle_num = 1
        while self.is_running:
            if cycle_num > 1:
                self.log("=" * 60)
                self.log(f"[INFO] 🔁 【周回サイクル {cycle_num} 周目】自動投稿ループを開始します")
                self.log("=" * 60)

            for acc in active_accounts:
                if not self.is_running:
                    break
                self._process_single_account(acc, p, cycle_num=cycle_num)

            if not self.var_auto_loop.get() or not self.is_running:
                break

            for acc in active_accounts:
                acc_name = str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip()
                pf = self._find_posts_file(acc_name)
                if pf and os.path.exists(pf):
                    cur_posts = read_excel_records(pf)
                    cur_unposted = [p_it for p_it in cur_posts if self._is_unposted_item(p_it)]
                    if not cur_unposted:
                        reset_cnt = reset_posts_file_silent(pf)
                        if reset_cnt > 0:
                            self.log(f"[INFO] [{acc_name}] サイクル完了に伴い '{os.path.basename(pf)}' の全 {reset_cnt} 件を『未投稿』にリセットしました。")
                    ai_cfg_rst = read_ai_post_config_from_xlsx(pf)
                    if ai_cfg_rst.get("enabled"):
                        self._has_pending_ai_post_work(ai_cfg_rst, pf, acc_name, allow_reset=True)

            cycle_num += 1
            self.root.after(0, self.load_excel_data)

    def _process_single_account(self, account, p, cycle_num=1):
        account_name = str(account.get("アカウントID") or account.get("アカウント名") or "").strip()
        _THREAD_LOG_LOCAL.account_name = sanitize_account_folder_name(account_name)
        get_account_images_dir(account_name, create=True)
        posts_file = self._find_posts_file(account_name)
        if not posts_file or not os.path.exists(posts_file):
            self.log(f"[{account_name}] '{posts_file}' が見つかりません。")
            return

        # 独立AIポスト設定を事前確認（固定ポスト側のアカウント窓を最優先で起動し、AI失敗等で固定窓を止めない）
        ai_cfg_seq = read_ai_post_config_from_xlsx(posts_file)
        ai_should_run_seq = bool(
            self._has_pending_ai_post_work(ai_cfg_seq, posts_file, account_name)
            and is_now_within_weekdays(datetime.now(), ai_cfg_seq.get("weekdays", "毎日"))
            and is_within_target_hours(ai_cfg_seq.get("time_slot", "0:00-0:00"))
        )
        ai_executed_seq = {"done": False}

        def _run_seq_ai_once():
            if ai_should_run_seq and not ai_executed_seq["done"] and self.is_running:
                ai_executed_seq["done"] = True
                try:
                    self._execute_single_ai_post({"account": account, "name": account_name, "posts_file": posts_file}, p)
                except Exception as e_seq_ai:
                    self.log(f"[ERROR] [{account_name}] AIポスト処理エラー: {e_seq_ai}")

        custom_settings = read_account_settings_from_post_file(posts_file)
        theme_map = read_theme_settings_from_xlsx(posts_file)
        _, _, prof_name, profile_dir = _resolve_profile_dir_for_account(account, custom_settings=custom_settings)
        profile_subpath = f"chrome_profiles/{prof_name}"

        if "min_interval_sec" in custom_settings:
            min_delay = custom_settings["min_interval_sec"]
            max_delay = custom_settings["max_interval_sec"]
            interval_label = custom_settings.get("interval_str", f"{min_delay}〜{max_delay}秒")
        else:
            min_delay = 7200
            max_delay = 21600
            interval_label = "120〜360分"

        post_mode = custom_settings.get("post_mode", 1)
        mode_label = "ランダム" if post_mode == 1 else "上から順"

        self.log(f"[{account_name}] 【{os.path.basename(posts_file)} 設定適用】ポスト間隔: {interval_label} ({min_delay}〜{max_delay}秒ランダム) | モード: {mode_label} | プロファイル: {profile_subpath} (周回: {cycle_num})")

        all_posts = read_excel_records(posts_file)
        unposted = [p for p in all_posts if self._is_unposted_item(p)]
        if not unposted:
            if self.var_auto_loop.get():
                reset_cnt = reset_posts_file_silent(posts_file)
                if reset_cnt > 0:
                    self.log(f"[INFO] [{account_name}] 未投稿が0件のため、自動ループ機能により全 {reset_cnt} 件を『未投稿』に自動リセットしました！最初から投稿を再開します。")
                    self.root.after(0, self.load_excel_data)
                all_posts = read_excel_records(posts_file)
                unposted = [p for p in all_posts if self._is_unposted_item(p)]

            if not unposted:
                if ai_cfg_seq.get("enabled"):
                    self.log(f"[INFO] [{account_name}] 固定ポストは0件ですが、AIポストは独立稼働対象です。")
                else:
                    self.log(f"[WARN] [{account_name}] '{os.path.basename(posts_file)}' に有効な投稿文章がありません（全 {len(all_posts)} 件）。")
                    if not self.var_auto_loop.get():
                        self.root.after(0, lambda: messagebox.showinfo(
                            "未投稿のポストが 0 件です",
                            f"【ウィンドウが開かない原因】\n"
                            f"投稿リスト '{os.path.basename(posts_file)}' の全ポストが「投稿完了」になっています。\n\n"
                            "二重投稿・BAN防止のため、未投稿データがない場合はブラウザを開かずに終了します。\n\n"
                            "【再投稿する方法】\n"
                            "・画面の『🔁 全ポスト投稿完了後に自動で未投稿にリセットして最初から周回』にチェックを入れる\n"
                            "・または画面上部の『🔁 未投稿にリセット』を押してください。"
                        ))
                _run_seq_ai_once()
                return

        now_dt = datetime.now()
        theme_buckets = {}
        for p_it in unposted:
            ps = resolve_post_theme_schedule(p_it, theme_map, custom_settings, now_dt=now_dt)
            if ps["is_eligible_now"]:
                tk_b = ps["theme"] or "基本"
                theme_buckets.setdefault(tk_b, []).append((p_it, ps))

        if not theme_buckets:
            self.log(f"[WARN] [{account_name}] 現在時刻({now_dt.strftime('%Y-%m-%d %H:%M')})の実行時間・曜日に該当するテーマの未投稿ポストがないためスキップします。")
            _run_seq_ai_once()
            return

        ordered_unposted = []
        bucket_lists = []
        for tk_b, items_b in theme_buckets.items():
            t_mode = int(items_b[0][1].get("post_mode", post_mode))
            t_iv = items_b[0][1].get("interval_str", interval_label)
            if t_mode == 1:
                random.shuffle(items_b)
                self.log(f"[{account_name}] 【テーマ「{tk_b}」 モード1: ランダム / 間隔:{t_iv}】未投稿 {len(items_b)} 件")
            else:
                self.log(f"[{account_name}] 【テーマ「{tk_b}」 モード0: 上から順 / 間隔:{t_iv}】未投稿 {len(items_b)} 件")
            bucket_lists.append([x[0] for x in items_b])

        idx_b = 0
        while True:
            added_any = False
            for bl in bucket_lists:
                if idx_b < len(bl):
                    ordered_unposted.append(bl[idx_b])
                    added_any = True
            if not added_any:
                break
            idx_b += 1
        unposted = ordered_unposted

        os.makedirs(profile_dir, exist_ok=True)
        proxy_str = extract_proxy_from_account(account)
        context = safe_launch_persistent_context(p, profile_dir, headless=False, log_func=self.log, proxy_str=proxy_str)

        session_token = str(account.get("auth_token") or account.get("Authトークン_sessionid") or account.get("sessionid") or "").strip()
        if session_token:
            inject_session_cookies(context, session_token, account_name, log_func=self.log)

        page = context.pages[0] if context.pages else context.new_page()

        try:
            safe_goto_threads(page, context, session_token, account_name, log_func=self.log, timeout=60000)
            time.sleep(3)

            is_cp_l, cp_why_l = detect_phone_checkpoint_screen(page)
            if is_cp_l:
                self.log(f"[WARN] 🚨 [{account_name}] 携帯電話番号（SMS）確認画面を検知したため停止します（{cp_why_l}）。")
                capture_error_diagnostic(page, account_name, "携帯電話番号認証要求", None, self.log)
                return

            legacy_acc_state = {"name": account_name}
            is_logged_in = ensure_authenticated_session(
                page, context, account, self.account_config_path, log_func=self.log, wait_timeout_sec=300, acc_state=legacy_acc_state
            )
            if not is_logged_in:
                self.log(f"[ERROR] [{account_name}] ログイン認証が完了しなかったため、このアカウントの投稿をスキップします。")
                return

            if self.var_block_media.get():
                setup_media_blocking(context, log_func=self.log)

            self._process_due_deletes_in_open_page(page, context, legacy_acc_state, profile_dir, restore_home=True)

            consecutive_account_errors = 0
            legacy_theme_next_run_times = {}
            for post_loop_idx, post_item in enumerate(unposted):
                if not self.is_running:
                    break

                if get_due_pending_deletes(profile_dir):
                    self._process_due_deletes_in_open_page(page, context, legacy_acc_state, profile_dir, restore_home=True)

                post_sched = resolve_post_theme_schedule(post_item, theme_map, custom_settings, now_dt=datetime.now())
                if not post_sched["is_eligible_now"]:
                    continue
                post_theme_key = post_sched["theme"] or "基本"
                t_next_legacy = legacy_theme_next_run_times.get(post_theme_key)
                if t_next_legacy is not None and t_next_legacy > datetime.now():
                    rem_wait_s = int(max(0, (t_next_legacy - datetime.now()).total_seconds()))
                    if rem_wait_s > 0:
                        self.log(f"[*] 【テーマ「{post_theme_key}」】同テーマ次回まで {rem_wait_s} 秒待機中...")
                        for _w_i in range(rem_wait_s):
                            if not self.is_running:
                                break
                            if _w_i % 5 == 0 and get_due_pending_deletes(profile_dir):
                                self._process_due_deletes_in_open_page(page, context, legacy_acc_state, profile_dir, restore_home=True)
                            time.sleep(1)
                        if not self.is_running:
                            break
                post_theme = post_sched["theme"]
                post_min_delay = int(post_sched.get("min_interval_sec", min_delay))
                post_max_delay = int(post_sched.get("max_interval_sec", max_delay))
                post_interval_label = post_sched.get("interval_str", interval_label)
                if post_theme:
                    get_account_images_dir(account_name, create=True, theme_name=post_theme)

                row_idx = post_item["_row_idx"]
                post_id = post_item.get("ID") or post_item.get("id") or row_idx - 1
                text_content = expand_spintax_and_placeholders(self._extract_post_text(post_item))
                raw_image = self._extract_raw_image(post_item)
                resolved_img = resolve_image_path(raw_image, text_content, account_name=account_name, theme_name=post_theme)
                raw_topic_source = self._extract_topic_or_community(post_item) or str(custom_settings.get("topic") or "").strip()

                target_topic, legacy_topic_step = _select_topic_step(
                    raw_topic_source,
                    account_name,
                    scope="reg",
                    base_dir=BASE_DIR,
                    enable_ab_test=self.var_topic_ab_test.get(),
                    log_func=self.log,
                )

                topic_info_msg = f"「{target_topic}」" if target_topic else "なし"
                theme_disp_msg = f", テーマ: 「{post_theme}」({post_sched['time_slot']} / {post_sched.get('weekdays', '毎日')} / ポスト間隔:{post_interval_label})" if post_theme else ""
                self.log(f"[{account_name}] Post #{post_id} ({len(text_content)}文字, トピック: {topic_info_msg}{theme_disp_msg}) を投稿中...")

                try:
                    # 1. 別のユーザーページや投稿詳細にいる場合は、必ずホーム (https://www.threads.net/) に戻る
                    try:
                        cur_url = page.url.split('?')[0].rstrip('/')
                        if cur_url not in ("https://www.threads.net", "https://www.threads.com"):
                            self.log(f"[{account_name}] 現在のページ({cur_url})からホーム(https://www.threads.net/)へ戻ります...")
                            page.goto("https://www.threads.net/", wait_until="domcontentloaded", timeout=30000)
                            time.sleep(2.0)
                    except Exception:
                        pass

                    # 画面上に残っているポップアップやダイアログをクリーンアップ
                    try:
                        page.keyboard.press("Escape")
                        time.sleep(0.3)
                    except Exception:
                        pass

                    # 提案新機能1: 投稿前のステルス巡回（ウォーミングアップ閲覧）
                    if self.var_stealth_patrol.get():
                        perform_stealth_feed_patrol(page, account_name, log_func=self.log)

                    # 2. 2段階フェイルセーフ投稿を実行
                    #    【第1優先】画面左下の円形「＋」ボタンからの投稿
                    #    【第2優先】失敗時はタイムライン上部の「最近どう？ / 投稿」枠からの代替投稿
                    #    ※ どちらか一方が成功した時点で完了し、2重投稿を完全に防止
                    posted_ok, post_err_msg = execute_threads_post_with_fallback(
                        page=page,
                        account_name=account_name,
                        text_content=text_content,
                        target_topic=target_topic,
                        resolved_img=resolved_img,
                        log_func=self.log
                    )

                    if not posted_ok:
                        raise Exception(post_err_msg or "投稿処理に失敗しました（左下「＋」ボタンおよび「最近どう？」枠の両方で投稿できませんでした）。")


                    finish_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    if legacy_topic_step:
                        _commit_topic_step(legacy_topic_step)
                    update_post_status(posts_file, row_idx, status="投稿完了", finish_time=finish_time, error_msg="", sheet_name=post_item.get("_sheet_name"), applied_topic=target_topic)
                    topic_suffix = f" (トピック: 「{target_topic}」)" if target_topic else ""
                    self.log(f"[SUCCESS] [{account_name}] Post #{post_id} 投稿成功！ (投稿時間: {finish_time} / Excel更新{topic_suffix})")
                    self._enqueue_delete_if_configured(profile_dir, account_name, posts_file, row_idx, post_item, post_id, text_content)
                    consecutive_account_errors = 0

                    wait_sec = random.randint(post_min_delay, post_max_delay)
                    legacy_theme_next_run_times[post_theme or "基本"] = datetime.now() + timedelta(seconds=wait_sec)
                    has_other_ready_theme = any(
                        (resolve_post_theme_schedule(nxt_it, theme_map, custom_settings, now_dt=datetime.now())["theme"] or "基本") != (post_theme or "基本")
                        and resolve_post_theme_schedule(nxt_it, theme_map, custom_settings, now_dt=datetime.now())["is_eligible_now"]
                        and legacy_theme_next_run_times.get(resolve_post_theme_schedule(nxt_it, theme_map, custom_settings, now_dt=datetime.now())["theme"] or "基本", datetime.min) <= datetime.now()
                        for nxt_it in unposted[post_loop_idx + 1:]
                    )
                    if has_other_ready_theme:
                        if get_due_pending_deletes(profile_dir):
                            self._process_due_deletes_in_open_page(page, context, legacy_acc_state, profile_dir, restore_home=True)
                        self.log(f"[INFO] 🔀 時間が重複している別テーマが即実行可能なため、待機せず次のテーマを投稿します！（同テーマ「{post_theme or '基本'}」次回間隔: {wait_sec // 60}分）")
                    else:
                        if wait_sec >= 60:
                            self.log(f"[*] BAN防止のため {wait_sec} 秒 (約 {wait_sec // 60} 分) 待機中... (テーマ設定ポスト間隔: {post_interval_label})")
                        else:
                            self.log(f"[*] BAN防止のため {wait_sec} 秒待機中... (テーマ設定ポスト間隔: {post_interval_label})")
                        for _w_i in range(wait_sec):
                            if not self.is_running:
                                break
                            if _w_i % 5 == 0 and get_due_pending_deletes(profile_dir):
                                self._process_due_deletes_in_open_page(page, context, legacy_acc_state, profile_dir, restore_home=True)
                            time.sleep(1)

                except Exception as post_err:
                    consecutive_account_errors += 1
                    diag = capture_error_diagnostic(page, account_name, f"Post #{post_id}", post_err, self.log)
                    short_reason = diag.get("short_reason", str(post_err))
                    screen_msgs = diag.get("screen_messages", [])
                    self.log(f"[ERROR] [{account_name}] Post #{post_id} 投稿エラー: {short_reason}")
                    
                    is_warning = False
                    warning_keywords = [
                        "コミュニティガイドライン", "制限されています", "利用を制限", "一時的に制限",
                        "ブロックされています", "アクションがブロック", "後でもう一度", "後ほどもう一度",
                        "不審なアクティビティ", "本人確認", "アカウントが一時停止", "セッションの有効期限",
                        "セッションが無効", "利用制限", "スパム"
                    ]
                    if screen_msgs:
                        for sm in screen_msgs:
                            self.log(f"[ERROR] [{account_name}] 画面上のメッセージ: 「{sm}」")
                            if any(wk in sm for wk in warning_keywords):
                                is_warning = True
                    if diag.get("screenshot_saved"):
                        self.log(f"[INFO] [{account_name}] 📸 エラー画面を保存しました: {diag['rel_screenshot']}")
                    
                    if any(wk in str(post_err) for wk in warning_keywords):
                        is_warning = True

                    finish_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    excel_err_text = f"[{finish_time}] {short_reason} (スクショ: {diag.get('rel_screenshot', '')})"
                    update_post_status(posts_file, row_idx, status="エラー", finish_time=None, error_msg=excel_err_text, sheet_name=post_item.get("_sheet_name"))

                    # 提案新機能2: 不安定・警告兆候時の自動プロファイル初期化（クリーンアップ）
                    if self.var_auto_clean_profile.get():
                        trigger_clean = False
                        clean_reason = ""
                        if is_warning:
                            trigger_clean = True
                            clean_reason = f"Meta画面警告検知 ({screen_msgs[0] if screen_msgs else short_reason})"
                        elif consecutive_account_errors >= 2:
                            trigger_clean = True
                            clean_reason = f"連続投稿エラー ({consecutive_account_errors}回連続失敗)"

                        if trigger_clean:
                            clean_account_profile(account_name, profile_dir, reason=clean_reason, log_func=self.log)
                            consecutive_account_errors = 0
                            if is_warning:
                                self.log(f"[WARN] [{account_name}] ⚠️ アカウント保護のためこの周回の残りをスキップします。")
                                break

                    time.sleep(3)

            # 全ての未投稿ポストの処理が終了した後の自動リセット判定＆残余自動削除タイマー消化
            if self.is_running and self.var_auto_loop.get():
                check_posts = read_excel_records(posts_file)
                still_unposted = [p_it for p_it in check_posts if self._is_unposted_item(p_it)]
                if not still_unposted:
                    reset_cnt = reset_posts_file_silent(posts_file)
                    self.log(f"[SUCCESS] 🎉 [{account_name}] '{os.path.basename(posts_file)}' の全ポスト({reset_cnt}件)の投稿が完了しました！自動ループ機能により全件を『未投稿』にリセットし、最初から周回を継続します。")
                    self.root.after(0, self.load_excel_data)
            elif self.is_running:
                while self.is_running and not legacy_acc_state.get("checkpoint_paused"):
                    rem_jobs = load_pending_deletes(profile_dir)
                    if not rem_jobs:
                        break
                    due_now = get_due_pending_deletes(profile_dir)
                    cd_until = float(legacy_acc_state.get("delete_cooldown_until") or 0)
                    if due_now and time.time() >= cd_until:
                        self._process_due_deletes_in_open_page(page, context, legacy_acc_state, profile_dir, restore_home=False)
                        continue
                    next_ts = min(float(j.get("delete_at_ts") or time.time()) for j in rem_jobs)
                    if cd_until > time.time():
                        next_ts = max(next_ts, cd_until)
                    secs_w = max(1, min(5, int(next_ts - time.time())))
                    for _ in range(secs_w):
                        if not self.is_running:
                            break
                        time.sleep(1)

        except Exception as e:
            self.log(f"[ERROR] [{account_name}] 投稿処理エラー: {e}")
        finally:
            try:
                context.close()
            except Exception:
                pass
            time.sleep(1.0)
            _run_seq_ai_once()
            _THREAD_LOG_LOCAL.account_name = ""

if __name__ == "__main__":
    import atexit
    atexit.register(lambda: close_fixed_ai_window(base_dir=BASE_DIR, cdp_port=AI_WINDOW_CDP_PORT, log_func=None))
    try:
        root = tk.Tk()
        app = ThreadsPosterGUI(root)
        root.mainloop()
    except Exception as e:
        import traceback
        err_msg = "".join(traceback.format_exception(type(e), e, e.__traceback__))
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        try:
            with open(os.path.join(BASE_DIR, "crash_log.txt"), "w", encoding="utf-8") as f:
                f.write(err_msg)
        except Exception:
            pass
        try:
            with open(os.path.join(BASE_DIR, "error_log.txt"), "a", encoding="utf-8") as f:
                f.write(f"\n{'='*60}\n[{now_str}] 【メインプロセス例外】\n{err_msg}\n{'='*60}\n")
        except Exception:
            pass
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(0, f"起動エラーが発生しました:\n\n{e}\n\nエラーログを error_log.txt に保存しました。\n詳細をご確認ください。", "Threads AutoPoster 起動エラー", 0x10)
        except Exception:
            print(err_msg)

