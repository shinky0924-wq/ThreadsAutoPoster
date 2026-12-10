# -*- coding: utf-8 -*-
"""
APIAI Excel ストア (excel_store.py)
================================================================================
- ブラウザ不要・openpyxl のみで動作
- 標準5シート構成（順番固定）：
    1. アカウント設定  （スケジュール・1日上限・トークン自動延長・AIエンジン・Threads公式API・トピック）
    2. AIプロンプト    （13項目のAIプロンプト設定）
    3. 出力NGワード    （AI出力に含まれたら再生成するNGワード一覧）
    4. 自動削除設定    （AIポスト自動削除のON/OFF・経過時間・単位）
    5. ログ            （選択テーマ・生成文章・投稿ID・投稿日時・削除予定/完了時刻）
- 旧形式の独立版Excel（自動削除設定 / APIAI / APIAI出力NG語句 / APIlog 等）も
  データを1件も失わず自動で新5シート構成へ移行可能
- 既存の統合版 ThreadsAutoPoster アカウントExcel（Muse設定・基本等を含む12シート）も
  Muse/元ツールシートを一切壊さずそのまま読み書き可能
"""
import os
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from typing import Dict, List, Optional, Sequence, Tuple

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    HAS_OPENPYXL = True
except ImportError:
    openpyxl = None  # type: ignore
    HAS_OPENPYXL = False


STANDALONE_SHEET_ORDER: List[str] = [
    "アカウント設定",
    "AIプロンプト",
    "出力NGワード",
    "自動削除設定",
    "ログ",
]

PROMPT_DEFAULTS: List[Tuple[str, str, str, str]] = [
    ("導入文", "以下の内容を確認したうえで、設定されたキャラ・指示に沿った魅力的なスレッズのポストのメッセージを作成してください。", "AIへ渡す全体の導入文（空欄時はスキップ）", "FFEDD5"),
    ("あなたの役割", "あなたは読者の悩みや関心に寄り添いながら、分かりやすく魅力的な日本語のThreads(スレッズ)投稿を作成するプロのSNS運用担当です。", "AIにどのような立場で投稿を作成させるかを設定します（空欄時はスキップ）", "EDE9FE"),
    ("キャラ設定・発信スタンス", "親しみやすく誠実で、現場目線のリアルな体験を分かりやすく伝える発信者。", "アカウントの人物像・性格・発信スタンスを設定します（空欄時はスキップ）", "E0E7FF"),
    ("口調・文体ルール", "丁寧で温かみのある自然な話し言葉（「〜ですよね」「〜してみてください」）。押しつけがましさは出さない。", "語尾や口調・文体のルールを設定します（空欄時はスキップ）", "FEF3C7"),
    ("ターゲット層", "日々の暮らしや仕事を少し良くしたいと思っている20〜40代のユーザー。小さな悩みや気づきに共感しやすい層。", "誰に向けて発信するのか（読者の属性・悩み）を設定します（空欄時はスキップ）", "E0F2FE"),
    ("ポストの目的", "読者の疑問や不安を和らげ、安心感と信頼を積み重ねながら自然な共感・保存・プロフィール確認につなげること。", "発信によって何を達成したいのかを設定します（空欄時はスキップ）", "FAE8FF"),
    ("アカウント知識DB・DB、情報の取り扱いルール", "・初めての方でも不安なく一歩を踏み出せる丁寧な事前サポート\n・事実と異なる誇張や未確認情報は書かない", "投稿作成に使う専門知識・強み・情報の取り扱いルール（空欄時はスキップ）", "CCFBF1"),
    ("投稿テーマ・切り口", "・日々の小さな気づき\n・よくある失敗と対策\n・初心者向けの基本ポイント", "複数行・カンマ区切り時は毎回1項目ずつ自動順番ループ（空欄時はスキップ）", "DBEAFE"),
    ("Threads向け投稿設計", "1. 共感フック（1〜2行）\n2. 具体的な気づき・視点（2〜3行）\n3. 読みやすい改行でスマホ画面に最適化（150〜300文字目安）", "Threadsならではの構成・改行・冒頭フック設計（空欄時はスキップ）", "DCFCE7"),
    ("CTA（行動喚起）", "最後に押し付けにならない自然な一言で共感・保存・コメントを促す。", "保存・返信・プロフィール確認などの誘導指示（空欄時はスキップ）", "FCE7F3"),
    ("今回のポスト条件・作成方針（自動選定）", "毎回、書き出しの切り口・具体例・締めくくりの表現を少しずつ変え、同じ表現の繰り返しを避けること。", "今回の作成条件・バリエーション方針（空欄時はスキップ）", "F3E8FF"),
    ("NGルール", "・AIらしい前置き（「はい、承知しました」等）は書かない\n・過度な煽り表現や断定表現・外部リンク誘導を避ける", "使ってはいけない言葉や禁止事項を設定します（空欄時はスキップ）", "FEE2E2"),
    ("出力ルール", "前置き・説明・カギ括弧・マークダウン記号は一切付けず、そのままThreadsに投稿できる本文テキストのみを1件分出力してください。", "そのまま投稿に使える出力形式ルール（空欄時はスキップ）", "F1F5F9"),
]

DEFAULT_NG_ROWS: List[Tuple[str, str, str]] = [
    ("承知しました", "1=ON", "AI応答の前置き"),
    ("かしこまりました", "1=ON", "AI応答の前置き"),
    ("以下が投稿案", "1=ON", "AI応答の前置き"),
    ("以下のような投稿", "1=ON", "AI応答の前置き"),
    ("投稿案を作成", "1=ON", "AI応答の前置き"),
    ("申し訳ありませんが", "1=ON", "AI拒否メッセージ"),
    ("お答えできません", "1=ON", "AI拒否メッセージ"),
    ("As an AI", "1=ON", "英語AI定型文"),
    ("I'm sorry, but", "1=ON", "英語AI拒否前置き"),
]

APILOG_HEADERS: List[str] = [
    "ID",
    "選択テーマ",
    "生成されたポスト文章",
    "Threads投稿ID / AIエンジン",
    "ステータス",
    "投稿完了日時 / パーマリンク",
    "削除予定時刻",
    "削除完了時刻",
]


@dataclass
class ApiAiAccountConfig:
    account_id: str
    excel_path: str
    found: bool = False
    is_horizontal: bool = True
    enabled: bool = False
    schedule_time: str = "0:00-0:00"
    weekdays: str = "毎日"
    interval_text: str = "120〜360分"
    interval_min: int = 120
    interval_max: int = 360
    memo: str = ""
    ai_engine: str = "duckai, gemini, pollinations"
    ai_model: str = ""
    ai_fallback: str = ""
    use_ai_window: bool = False
    ai_api_key_or_url: str = ""
    ai_retry_count: int = 2
    access_token: str = ""
    user_id: str = ""
    app_secret: str = ""
    threads_app_id: str = ""
    oauth_redirect_uri: str = "https://oauth.pstmn.io/v1/callback"
    reply_control: str = "everyone"
    token_updated_at: str = ""
    token_refresh_days: int = 30
    daily_post_limit: int = 0
    topic: str = ""
    prompts: Dict[str, str] = field(default_factory=dict)
    history_rows: List[Dict[str, str]] = field(default_factory=list)


@dataclass
class AutoDeleteConfig:
    found: bool = False
    enabled: bool = False
    mode: str = "時間経過"
    hours: float = 24.0
    min_time: float = 24.0
    max_time: float = 24.0
    unit: str = "時間"
    min_seconds: float = 86400.0
    max_seconds: float = 86400.0
    max_count_per_run: int = 0
    max_keep: int = 10
    cutoff_datetime: str = ""
    source: str = ""


def _norm(val) -> str:
    return str(val or "").strip()


def _norm_id_str(val) -> str:
    """Excelが16桁IDを数値(float)で保持した場合も指数表記や.0なしで正確な文字列IDに戻す"""
    if val is None:
        return ""
    if isinstance(val, bool):
        return ""
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return str(val).strip()
    s = str(val).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        return s[:-2]
    return s


def _is_enabled_str(val) -> bool:
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val != 0
    s = unicodedata.normalize("NFKC", _norm(val)).lower()
    if not s:
        return False
    if s in ("有効", "on", "1", "1.0", "true", "yes", "○", "◯", "◎", "はい", "1=on"):
        return True
    return s.startswith(("有効", "1=on", "on(", "on ", "on/"))


def _is_e8_auto_delete_enabled(val) -> bool:
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val != 0
    raw = unicodedata.normalize("NFKC", _norm(val))
    if not raw:
        return False
    head = raw.split("/", 1)[0].strip()
    return _is_enabled_str(head)


def _normalize_del_unit(val) -> str:
    s = unicodedata.normalize("NFKC", _norm(val)).lower()
    if "秒" in s or s in ("s", "sec", "secs", "second", "seconds"):
        return "秒"
    if "分" in s or s in ("m", "min", "mins", "minute", "minutes"):
        return "分"
    if "日" in s or s in ("d", "day", "days"):
        return "日"
    return "時間"


def _unit_to_seconds(unit: str) -> float:
    if unit == "秒":
        return 1.0
    if unit == "分":
        return 60.0
    if unit == "日":
        return 86400.0
    return 3600.0


def _fmt_num(val: float) -> str:
    return str(int(val)) if float(val).is_integer() else f"{val:.1f}"


def format_auto_delete_badge(cfg: AutoDeleteConfig) -> str:
    if not cfg.enabled:
        return "OFF"
    if "件数" in cfg.mode or "上限" in cfg.mode:
        return f"ON (上限{cfg.max_keep}件)"
    if "日時" in cfg.mode and cfg.cutoff_datetime:
        return "ON (日時指定)"
    lo_s = _fmt_num(cfg.min_time)
    hi_s = _fmt_num(cfg.max_time)
    if lo_s == hi_s:
        return f"ON ({lo_s}{cfg.unit})"
    return f"ON ({lo_s}〜{hi_s}{cfg.unit})"


def parse_non_negative_int(val, default: int = 0) -> int:
    if isinstance(val, bool):
        return 1 if val else 0
    if isinstance(val, (int, float)):
        return max(0, int(val))
    s = unicodedata.normalize("NFKC", _norm(val)).lower()
    if not s:
        return default
    if s in ("off", "無効", "なし", "無制限", "false"):
        return 0
    m = re.search(r"(\d+)", s)
    return max(0, int(m.group(1))) if m else default


def extract_timestamp_from_text(val: str) -> Optional[datetime]:
    s = unicodedata.normalize("NFKC", _norm(val))
    if not s:
        return None
    m = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?", s)
    if not m:
        return None
    try:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        hh = int(m.group(4) or 0)
        mm = int(m.group(5) or 0)
        ss = int(m.group(6) or 0)
        return datetime(y, mo, d, hh, mm, ss)
    except ValueError:
        return None


def count_today_posts(history_rows: Sequence[Dict[str, str]], today_str: str = "") -> int:
    """本日の投稿件数を履歴から集計（自動削除済も当日投稿分としてカウント、エラー行は除外）"""
    target_day = today_str or datetime.now().strftime("%Y-%m-%d")
    alt_day = target_day.replace("-", "/")
    count = 0
    for row in history_rows or []:
        st = _norm(row.get("status", ""))
        if "エラー" in st or "失敗" in st:
            continue
        dt_str = unicodedata.normalize("NFKC", _norm(row.get("posted_at", "")))
        if not dt_str:
            continue
        if dt_str.startswith(target_day) or dt_str.startswith(alt_day):
            count += 1
    return count


def parse_interval_minutes(text: str, default_min: int = 120, default_max: int = 360) -> Tuple[int, int]:
    s = _norm(text)
    nums = [int(x) for x in re.findall(r"\d+", s)]
    if len(nums) >= 2:
        a, b = max(1, nums[0]), max(1, nums[1])
        return (min(a, b), max(a, b))
    if len(nums) == 1:
        v = max(1, nums[0])
        return (v, v)
    return (default_min, default_max)


def _sheet_key(name: str) -> str:
    return unicodedata.normalize("NFKC", _norm(name)).lower().replace(" ", "").replace("　", "")


def _is_account_settings_sheet(name: str) -> bool:
    """新『アカウント設定』シートまたは旧『APIAI』シートを判定"""
    n = _sheet_key(name)
    if not n or "ng" in n or "禁止" in n or "log" in n or "ログ" in n or "プロンプト" in n or "自動削除" in n:
        return False
    return n in ("アカウント設定", "apiai", "api_ai", "api-ai", "threadsapi", "apiaiポスト")


# 旧関数名エイリアス（外部テスト互換）
_is_apiai_sheet = _is_account_settings_sheet


def _is_ai_prompt_sheet(name: str) -> bool:
    """新『AIプロンプト』シートを判定"""
    n = _sheet_key(name)
    if not n:
        return False
    return n in ("aiプロンプト", "プロンプト", "apiaiプロンプト", "ai_prompt", "prompt")


def _is_apiai_ng_sheet(name: str) -> bool:
    """新『出力NGワード』または旧『APIAI出力NG語句』シートを判定"""
    n = _sheet_key(name)
    if not n or n.startswith("muse"):
        return False
    return n in ("出力ngワード", "ngワード", "出力ng語句", "apiai出力ng語句", "apiaing語句", "apiai_ng")


def _is_auto_delete_sheet(name: str) -> bool:
    n = _sheet_key(name)
    return "自動削除" in n


def _is_apilog_sheet(name: str) -> bool:
    """新『ログ』または旧『APIlog』シートを判定"""
    n = _sheet_key(name)
    return n in ("ログ", "log", "apilog", "api_log", "api-log", "apiログ", "apiaiログ", "apiailog")


def _is_full_integrated_workbook(wb) -> bool:
    """Muse設定・基本・AIポスト等を含む統合版 ThreadsAutoPoster Excel かどうか判定"""
    for s in wb.sheetnames:
        n = _sheet_key(s)
        if n in ("基本", "aiポスト", "muse設定", "muse設定基本", "muse設定aiポスト", "検知・ログアウト対策設定", "スキップ・再試行設定"):
            return True
    return False


def _find_settings_sheet(wb) -> Optional[str]:
    """『アカウント設定』を最優先、無ければ旧『APIAI』を返す"""
    for s in wb.sheetnames:
        if _sheet_key(s) == "アカウント設定":
            return s
    return next((s for s in wb.sheetnames if _is_account_settings_sheet(s)), None)


def _find_prompt_sheet(wb) -> Optional[str]:
    for s in wb.sheetnames:
        if _sheet_key(s) == "aiプロンプト":
            return s
    return next((s for s in wb.sheetnames if _is_ai_prompt_sheet(s)), None)


def _find_ng_sheet(wb) -> Optional[str]:
    for s in wb.sheetnames:
        if _sheet_key(s) == "出力ngワード":
            return s
    return next((s for s in wb.sheetnames if _is_apiai_ng_sheet(s)), None)


def _find_log_sheet(wb) -> Optional[str]:
    for s in wb.sheetnames:
        if _sheet_key(s) == "ログ":
            return s
    return next((s for s in wb.sheetnames if _is_apilog_sheet(s)), None)


def _find_legacy_history_header_row(ws) -> Optional[int]:
    """旧APIAIシート下部に残っている履歴テーブルのヘッダー行を検出する"""
    for row_idx in range(18, min(ws.max_row, 60) + 1):
        c1_v = _norm(ws.cell(row=row_idx, column=1).value)
        c2_v = _norm(ws.cell(row=row_idx, column=2).value)
        c3_v = _norm(ws.cell(row=row_idx, column=3).value)
        if "投稿日時" in c1_v or (
            c1_v.upper() == "ID" and any(k in (c2_v + c3_v) for k in ("テーマ", "生成", "ポスト", "本文"))
        ):
            return row_idx
    return None


def _read_prompt_rows_from_ws(ws, start_row: int = 2, end_row: Optional[int] = None) -> Dict[str, str]:
    """プロンプトシート（または旧APIAIシートの11〜23行目）から 項目→本文 辞書を読み込む"""
    prompts: Dict[str, str] = {}
    mr = end_row if end_row is not None else ws.max_row
    for row_idx in range(start_row, mr + 1):
        k = _norm(ws.cell(row=row_idx, column=1).value)
        v = _norm(ws.cell(row=row_idx, column=2).value)
        if not k:
            continue
        if any(skip in k for skip in ("プロンプト項目", "履歴", "投稿日時")) or k.upper() == "ID":
            continue
        prompts[k] = v
    return prompts


def _read_history_rows_from_ws(ws, hdr_row: int) -> List[Dict[str, str]]:
    """指定シート・ヘッダー行以降の履歴行を読み取る（8列・旧5列・旧投稿日時列すべて対応）"""
    rows_out: List[Dict[str, str]] = []
    if hdr_row is None or hdr_row < 1 or hdr_row > ws.max_row:
        return rows_out
    c1_hdr = _norm(ws.cell(row=hdr_row, column=1).value).upper()
    c2_hdr = _norm(ws.cell(row=hdr_row, column=2).value)
    is_8col = c1_hdr == "ID" and "テーマ" in c2_hdr
    is_web_5col = c1_hdr == "ID" and not is_8col

    for row_idx in range(hdr_row + 1, ws.max_row + 1):
        theme_v = ""
        sched_del_v = ""
        done_del_v = ""
        raw_mid = ""
        if is_8col:
            theme_v = _norm(ws.cell(row=row_idx, column=2).value)
            txt_v = _norm(ws.cell(row=row_idx, column=3).value)
            raw_mid = _norm_id_str(ws.cell(row=row_idx, column=4).value)
            mid_v = raw_mid.split(" ", 1)[0].split("(", 1)[0].strip()
            st_v = _norm(ws.cell(row=row_idx, column=5).value)
            dt_url = _norm(ws.cell(row=row_idx, column=6).value)
            sched_del_v = _norm(ws.cell(row=row_idx, column=7).value)
            done_del_v = _norm(ws.cell(row=row_idx, column=8).value)
            dt_v, url_v = dt_url, ""
            if "http" in dt_url:
                parts = dt_url.split("http", 1)
                dt_v = parts[0].strip(" /|")
                url_v = "http" + parts[1].strip()
        elif is_web_5col:
            txt_v = _norm(ws.cell(row=row_idx, column=2).value)
            raw_mid = _norm_id_str(ws.cell(row=row_idx, column=3).value)
            mid_v = raw_mid.split(" ", 1)[0].split("(", 1)[0].strip()
            st_v = _norm(ws.cell(row=row_idx, column=4).value)
            dt_url = _norm(ws.cell(row=row_idx, column=5).value)
            dt_v, url_v = dt_url, ""
            if "http" in dt_url:
                parts = dt_url.split("http", 1)
                dt_v = parts[0].strip(" /|")
                url_v = "http" + parts[1].strip()
        else:
            dt_v = _norm(ws.cell(row=row_idx, column=1).value)
            mid_v = _norm_id_str(ws.cell(row=row_idx, column=2).value)
            raw_mid = mid_v
            txt_v = _norm(ws.cell(row=row_idx, column=3).value)
            st_v = _norm(ws.cell(row=row_idx, column=4).value)
            url_v = _norm(ws.cell(row=row_idx, column=5).value)

        if any([dt_v, mid_v, txt_v, theme_v]):
            rows_out.append({
                "row": str(row_idx),
                "selected_theme": theme_v,
                "posted_at": dt_v,
                "media_id": mid_v,
                "raw_media_id": raw_mid,
                "text": txt_v,
                "status": st_v or "投稿済",
                "permalink": url_v,
                "scheduled_delete_at": sched_del_v,
                "deleted_at": done_del_v,
            })
    return rows_out


def scan_account_excels(folder: str) -> List[Tuple[str, str]]:
    """
    指定フォルダ内のアカウント用 .xlsx を列挙する。
    アカウント情報.xlsx / 一時ファイル(~$*) は自動除外。
    """
    if not folder or not os.path.isdir(folder):
        return []
    results: List[Tuple[str, str]] = []
    for fname in sorted(os.listdir(folder)):
        if not fname.lower().endswith(".xlsx"):
            continue
        if fname.startswith("~$"):
            continue
        stem = os.path.splitext(fname)[0]
        if stem in ("アカウント情報", "accounts", "account_info"):
            continue
        results.append((stem, os.path.join(folder, fname)))
    return results


def load_apiai_config(excel_path: str, account_id: str = "") -> ApiAiAccountConfig:
    acc_id = account_id or os.path.splitext(os.path.basename(excel_path))[0]
    cfg = ApiAiAccountConfig(account_id=acc_id, excel_path=excel_path)
    if not HAS_OPENPYXL or not os.path.isfile(excel_path):
        return cfg

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    try:
        sheet_name = _find_settings_sheet(wb)
        if not sheet_name:
            return cfg
        ws = wb[sheet_name]
        cfg.found = True

        a1 = _norm(ws["A1"].value)
        is_horiz = ("実行時間" in a1) or (_norm(ws["A3"].value) == "AIエンジン")
        cfg.is_horizontal = is_horiz

        hist_hdr_row: Optional[int] = None
        if is_horiz:
            cfg.schedule_time = _norm(ws["A2"].value) or "0:00-0:00"
            cfg.weekdays = _norm(ws["B2"].value) or "毎日"
            cfg.interval_text = _norm(ws["C2"].value) or "120〜360分"
            cfg.enabled = _is_enabled_str(ws["D2"].value)
            cfg.memo = _norm(ws["E2"].value)

            # 1日の最大投稿数 (F1/F2: 空欄時は0=無制限)
            f1_hdr = unicodedata.normalize("NFKC", _norm(ws["F1"].value))
            f2_val = ws["F2"].value
            if any(k in f1_hdr for k in ("最大", "上限", "1日", "投稿数")) or _norm(f2_val):
                cfg.daily_post_limit = parse_non_negative_int(f2_val, default=0)

            cfg.ai_engine = _norm(ws["A4"].value) or "duckai, gemini, pollinations"
            cfg.ai_model = _norm(ws["B4"].value)
            cfg.ai_fallback = _norm(ws["C4"].value)
            # D3/D4: AI専用ウィンドウ連携(1=ON/0=OFF)（旧「動作モード: 純API・ブラウザ不要」時はOFF）
            d3_hdr = unicodedata.normalize("NFKC", _norm(ws["D3"].value)).lower()
            d4_val = ws["D4"].value
            if any(k in d3_hdr for k in ("ウィンドウ", "window", "ai専用")):
                cfg.use_ai_window = _is_enabled_str(d4_val)
            else:
                d4_s = unicodedata.normalize("NFKC", _norm(d4_val)).lower()
                cfg.use_ai_window = d4_s in ("1", "on", "true", "有効", "1=on")
            cfg.ai_api_key_or_url = _norm(ws["E4"].value)
            # F3/F4: AI失敗時リトライ回数（既定2回、0=リトライせず即次モデルへ）
            f3_hdr = unicodedata.normalize("NFKC", _norm(ws["F3"].value)).lower()
            f4_val = ws["F4"].value
            if any(k in f3_hdr for k in ("リトライ", "retry", "再試行")) or _norm(f4_val) != "":
                cfg.ai_retry_count = parse_non_negative_int(f4_val, default=2)
            else:
                cfg.ai_retry_count = 2

            cfg.access_token = _norm(ws["A8"].value)
            cfg.user_id = _norm_id_str(ws["B8"].value)
            cfg.app_secret = _norm(ws["C8"].value)
            d7_hdr = _norm(ws["D7"].value)
            d8_val = ws["D8"].value
            if "返信" in d7_hdr or "reply" in d7_hdr.lower():
                cfg.reply_control = _norm(d8_val) or "everyone"
            else:
                cfg.reply_control = "everyone"

            # 長期トークン自動延長日数 (D7/D8 または G1/G2、未設定時は既定30日)
            g1_hdr = unicodedata.normalize("NFKC", _norm(ws["G1"].value))
            g2_val = ws["G2"].value
            if "更新" in d7_hdr or "延長" in d7_hdr:
                cfg.token_refresh_days = parse_non_negative_int(d8_val, default=30)
            elif any(k in g1_hdr for k in ("延長", "更新", "トークン")):
                cfg.token_refresh_days = parse_non_negative_int(g2_val, default=30)
            else:
                cfg.token_refresh_days = 30

            cfg.token_updated_at = _norm(ws["E8"].value)
            cfg.threads_app_id = _norm_id_str(ws["F8"].value)
            cfg.oauth_redirect_uri = _norm(ws["G8"].value) or "https://oauth.pstmn.io/v1/callback"
            cfg.topic = _norm(ws["B9"].value)

            hist_hdr_row = _find_legacy_history_header_row(ws)
        else:
            # 旧縦型レイアウト互換読み込み
            for row_idx in range(2, ws.max_row + 1):
                k = _norm(ws.cell(row=row_idx, column=1).value)
                v = _norm(ws.cell(row=row_idx, column=2).value)
                if "投稿日時" in k:
                    hist_hdr_row = row_idx
                    break
                if "有効/無効" in k:
                    cfg.enabled = _is_enabled_str(v)
                elif "アクセストークン" in k:
                    cfg.access_token = v
                elif "ユーザーID" in k:
                    cfg.user_id = v
                elif "App Secret" in k:
                    cfg.app_secret = v
                elif "返信制御" in k or "reply_control" in k.lower():
                    cfg.reply_control = v or "everyone"
                elif "実行時間" in k:
                    cfg.schedule_time = v or "0:00-0:00"
                elif "曜日" in k:
                    cfg.weekdays = v or "毎日"
                elif "間隔" in k:
                    cfg.interval_text = v or "120〜360分"
                elif "エンジン" in k:
                    cfg.ai_engine = v or "groq, gemini, pollinations"
                elif "モデル" in k:
                    cfg.ai_model = v
                elif "APIキー" in k:
                    cfg.ai_api_key_or_url = v
                elif k in dict((p[0], True) for p in PROMPT_DEFAULTS):
                    cfg.prompts[k] = v

        # プロンプトは『AIプロンプト』シートを最優先で読み込み、無ければ旧APIAIシート11〜23行目から読み込む
        prompt_sheet = _find_prompt_sheet(wb)
        if prompt_sheet:
            cfg.prompts.update(_read_prompt_rows_from_ws(wb[prompt_sheet], start_row=2))
        elif is_horiz and ws.max_row >= 11:
            prompt_end = (hist_hdr_row - 1) if hist_hdr_row else min(ws.max_row, 24)
            cfg.prompts.update(_read_prompt_rows_from_ws(ws, start_row=11, end_row=prompt_end))

        # 履歴は『ログ』（または旧『APIlog』）を最優先で読み込み、未移行時は旧シート下部も補完
        log_name = _find_log_sheet(wb)
        if log_name:
            cfg.history_rows.extend(_read_history_rows_from_ws(wb[log_name], 1))
        if hist_hdr_row:
            seen_keys = {
                (h.get("media_id", ""), h.get("posted_at", ""), h.get("text", "")[:40])
                for h in cfg.history_rows
            }
            for h in _read_history_rows_from_ws(ws, hist_hdr_row):
                key = (h.get("media_id", ""), h.get("posted_at", ""), h.get("text", "")[:40])
                if key not in seen_keys:
                    cfg.history_rows.append(h)
                    seen_keys.add(key)

        cfg.interval_min, cfg.interval_max = parse_interval_minutes(cfg.interval_text)
        return cfg
    finally:
        wb.close()


def _style_apilog_row(ws_log, r_idx: int) -> None:
    """ログシートの1行分のフォント・背景色・罫線・配置・行高さを固定スタイルに揃える"""
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center_cols = (1, 4, 5, 7, 8)
    row_bg = "FFFFFF" if r_idx % 2 == 0 else "F8FAFC"

    theme_v = _norm(ws_log.cell(row=r_idx, column=2).value)
    txt_v = _norm(ws_log.cell(row=r_idx, column=3).value)
    mid_v = _norm(ws_log.cell(row=r_idx, column=4).value)
    st_v = _norm(ws_log.cell(row=r_idx, column=5).value)
    dt_v = _norm(ws_log.cell(row=r_idx, column=6).value)
    has_data = any([theme_v, txt_v, mid_v, dt_v])

    if not has_data:
        # 削除・切り抜き後の空行に残ったステータス色やフォント崩れをリセットして固定化
        for c_idx in range(1, 9):
            c = ws_log.cell(row=r_idx, column=c_idx)
            c.border = border
            c.fill = PatternFill("solid", fgColor="F1F5F9" if c_idx == 1 else row_bg)
            c.font = Font(name="Meiryo UI", size=9, bold=(c_idx == 1), color="475569" if c_idx == 1 else "1E293B")
            c.alignment = Alignment(
                horizontal="center" if c_idx in center_cols else "left",
                vertical="center",
                wrap_text=True,
            )
        ws_log.row_dimensions[r_idx].height = 24
        return

    is_posted = st_v == "投稿済"
    is_deleted = "削除済" in st_v
    is_warn = any(k in st_v for k in ("削除不可", "削除失敗", "エラー", "失敗"))

    for c_idx in range(1, 9):
        c = ws_log.cell(row=r_idx, column=c_idx)
        c.border = border
        c.alignment = Alignment(
            horizontal="center" if c_idx in center_cols else "left",
            vertical="center",
            wrap_text=True,
        )
        if c_idx == 1:
            c.fill = PatternFill("solid", fgColor="F1F5F9")
            c.font = Font(name="Meiryo UI", size=9, bold=True, color="1F2937")
        elif c_idx == 5:
            if is_posted:
                c.fill = PatternFill("solid", fgColor="DCFCE7")
                c.font = Font(name="Meiryo UI", size=9, bold=True, color="166534")
            elif is_deleted:
                c.fill = PatternFill("solid", fgColor="F1F5F9")
                c.font = Font(name="Meiryo UI", size=9, bold=True, color="64748B")
            elif is_warn:
                c.fill = PatternFill("solid", fgColor="FEF3C7")
                c.font = Font(name="Meiryo UI", size=9, bold=True, color="92400E")
            else:
                c.fill = PatternFill("solid", fgColor="F1F5F9")
                c.font = Font(name="Meiryo UI", size=9, bold=True, color="1F2937")
        elif c_idx == 8:
            c.fill = PatternFill("solid", fgColor=row_bg)
            c8_color = "475569" if is_deleted else ("92400E" if is_warn else "1F2937")
            c.font = Font(name="Meiryo UI", size=9, color=c8_color)
        else:
            c.fill = PatternFill("solid", fgColor=row_bg)
            c.font = Font(name="Meiryo UI", size=9, color="1F2937")
    ws_log.row_dimensions[r_idx].height = 36


def _enforce_apilog_sheet_styles(ws_log) -> None:
    """ログシート全体のヘッダー・列幅・各行のフォント/色/罫線を固定スタイルで統一する"""
    c1_hdr = _norm(ws_log.cell(row=1, column=1).value).upper()
    c2_hdr = _norm(ws_log.cell(row=1, column=2).value)
    if c1_hdr and not (c1_hdr == "ID" and ("テーマ" in c2_hdr or not c2_hdr)):
        return

    ws_log.views.sheetView[0].showGridLines = True
    ws_log.freeze_panes = "A2"
    for col, w in [("A", 14), ("B", 28), ("C", 52), ("D", 28), ("E", 16), ("F", 38), ("G", 20), ("H", 20)]:
        ws_log.column_dimensions[col].width = w

    indigo_hdr = PatternFill("solid", fgColor="312E81")
    white_bold = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
    hdr_thin = Side(style="thin", color="1E1B4B")
    hdr_border = Border(left=hdr_thin, right=hdr_thin, top=hdr_thin, bottom=hdr_thin)

    ws_log.row_dimensions[1].height = 28
    for i, lbl in enumerate(APILOG_HEADERS, 1):
        c = ws_log.cell(row=1, column=i)
        if not _norm(c.value):
            c.value = lbl
        c.fill = indigo_hdr
        c.font = white_bold
        c.border = hdr_border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    last_row = max(ws_log.max_row, 21)
    for r_idx in range(2, last_row + 1):
        _style_apilog_row(ws_log, r_idx)


def _enforce_account_settings_styles(ws) -> None:
    """アカウント設定シート（横型レイアウト）のフォント・背景色・罫線・配置を固定スタイルに保つ"""
    a1 = _norm(ws["A1"].value)
    if not (("実行時間" in a1) or (_norm(ws["A3"].value) == "AIエンジン")):
        return

    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A3"
    for col, w in [("A", 28), ("B", 28), ("C", 38), ("D", 24), ("E", 34), ("F", 24), ("G", 24)]:
        ws.column_dimensions[col].width = w

    thin = Side(style="thin", color="CBD5E1")
    dashed = Side(style="dashed", color="94A3B8")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    dashed_border = Border(left=dashed, right=dashed, top=dashed, bottom=dashed)

    purple_hdr = PatternFill("solid", fgColor="4C1D95")
    purple_val = PatternFill("solid", fgColor="F5F3FF")
    navy_hdr = PatternFill("solid", fgColor="1E1B4B")
    teal_hdr = PatternFill("solid", fgColor="0F766E")
    teal_val = PatternFill("solid", fgColor="F0FDFA")
    white_bold = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")

    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 34
    max_r1 = 7 if _norm(ws["G1"].value) else (6 if _norm(ws["F1"].value) else 5)
    for i in range(1, max_r1 + 1):
        c1 = ws.cell(row=1, column=i)
        c1.fill = teal_hdr if i == 7 else purple_hdr
        c1.font = white_bold
        c1.border = border
        c1.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        c2 = ws.cell(row=2, column=i)
        c2.border = border
        if i == 4:
            is_on = _is_enabled_str(c2.value)
            c2.fill = PatternFill("solid", fgColor="DCFCE7" if is_on else "FEE2E2")
            c2.font = Font(name="Meiryo UI", size=10, bold=True, color="166534" if is_on else "991B1B")
        elif i == 7:
            c2.fill = teal_val
            c2.font = Font(name="Meiryo UI", size=10, bold=True, color="115E59")
        else:
            c2.fill = purple_val
            c2.font = Font(name="Meiryo UI", size=10, bold=(i != 5), color="3B0764")
        c2.alignment = Alignment(horizontal="left" if i == 5 else "center", vertical="center", wrap_text=True)

    ws.row_dimensions[3].height = 32
    ws.row_dimensions[4].height = 30
    max_r3 = 6 if _norm(ws["F3"].value) else 5
    for i in range(1, max_r3 + 1):
        c3 = ws.cell(row=3, column=i)
        c3.fill = navy_hdr
        c3.font = white_bold
        c3.border = border
        c3.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        c4 = ws.cell(row=4, column=i)
        c4.border = border
        if i == 4:
            win_on = _is_enabled_str(c4.value)
            c4.fill = PatternFill("solid", fgColor="DCFCE7" if win_on else "F1F5F9")
            c4.font = Font(name="Meiryo UI", size=10, bold=True, color="166534" if win_on else "475569")
        else:
            c4.fill = PatternFill("solid", fgColor="FFFFFF")
            c4.font = Font(name="Meiryo UI", size=10, bold=(i in (1, 6)), color="1E3A8A" if i in (1, 6) else "111827")
        c4.alignment = Alignment(horizontal="left" if i == 5 else "center", vertical="center", wrap_text=True)

    ws.row_dimensions[5].height = 34
    ws.row_dimensions[6].height = 24
    for r in (5, 6):
        c = ws.cell(row=r, column=1)
        c.fill = PatternFill("solid", fgColor="FAF9FF")
        c.font = Font(name="Meiryo UI", size=9, bold=(r == 5), color="312E81")
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        for col in range(1, 7):
            ws.cell(row=r, column=col).border = dashed_border

    ws.row_dimensions[7].height = 28
    ws.row_dimensions[8].height = 30
    if not _norm(ws["F7"].value):
        ws["F7"].value = "ThreadsアプリID (削除権限トークン取得用)"
    if not _norm(ws["G7"].value):
        ws["G7"].value = "リダイレクトURL (空欄=自動)"
    for i in range(1, 8):
        c7 = ws.cell(row=7, column=i)
        c7.fill = teal_hdr
        c7.font = white_bold
        c7.border = border
        c7.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        c8 = ws.cell(row=8, column=i)
        c8.fill = teal_val
        c8.border = border
        c8.font = Font(name="Meiryo UI", size=10, bold=(i in (1, 6)), color="115E59")
        c8.alignment = Alignment(horizontal="center" if i in (2, 4, 6) else "left", vertical="center", wrap_text=True)
        if i in (2, 6):
            c8.number_format = "@"

    ws.row_dimensions[9].height = 28
    ws["A9"].fill = teal_hdr
    ws["A9"].font = white_bold
    ws["A9"].alignment = Alignment(horizontal="left", vertical="center")
    ws["B9"].fill = teal_val
    ws["B9"].font = Font(name="Meiryo UI", size=10, color="115E59")
    ws["B9"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws["D9"].font = Font(name="Meiryo UI", size=9, color="475569")
    ws["D9"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    for col in range(1, 6):
        ws.cell(row=9, column=col).border = border


def _enforce_ai_prompt_styles(ws) -> None:
    """AIプロンプトシートのフォント・背景色・罫線を固定スタイルに保つ"""
    if not _norm(ws.cell(row=1, column=1).value):
        return
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    indigo_hdr = PatternFill("solid", fgColor="312E81")
    white_bold = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
    ws.row_dimensions[1].height = 28
    for c_idx in range(1, 4):
        c = ws.cell(row=1, column=c_idx)
        c.fill = indigo_hdr
        c.font = white_bold
        c.border = border
        c.alignment = Alignment(horizontal="left", vertical="center")
    bg_map = {lbl: hex_bg for lbl, _, _, hex_bg in PROMPT_DEFAULTS}
    for r_idx in range(2, ws.max_row + 1):
        lbl = _norm(ws.cell(row=r_idx, column=1).value)
        val = _norm(ws.cell(row=r_idx, column=2).value)
        desc = _norm(ws.cell(row=r_idx, column=3).value)
        if not any([lbl, val, desc]):
            continue
        hex_bg = bg_map.get(lbl, "F1F5F9")
        c1 = ws.cell(row=r_idx, column=1)
        c1.fill = PatternFill("solid", fgColor=hex_bg)
        c1.font = Font(name="Meiryo UI", size=10, bold=True, color="111827")
        c1.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c1.border = border
        c2 = ws.cell(row=r_idx, column=2)
        c2.fill = PatternFill("solid", fgColor="FFFFFF")
        c2.font = Font(name="Meiryo UI", size=10, color="111827")
        c2.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c2.border = border
        c3 = ws.cell(row=r_idx, column=3)
        c3.fill = PatternFill("solid", fgColor="F8FAFC")
        c3.font = Font(name="Meiryo UI", size=9, color="475569")
        c3.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c3.border = border


def _enforce_ng_sheet_styles(ws) -> None:
    """出力NGワードシートのフォント・背景色・罫線を固定スタイルに保つ"""
    if not _norm(ws.cell(row=1, column=1).value):
        return
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="8B1A1A")
    hdr_font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
    ws.row_dimensions[1].height = 28
    for c_idx in range(1, 4):
        c = ws.cell(row=1, column=c_idx)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = border
        c.alignment = Alignment(horizontal="center" if c_idx == 2 else "left", vertical="center")
    for r_idx in range(2, max(ws.max_row, 10) + 1):
        has_any = any(_norm(ws.cell(row=r_idx, column=ci).value) for ci in range(1, 4))
        ws.row_dimensions[r_idx].height = 24
        for c_idx in range(1, 4):
            c = ws.cell(row=r_idx, column=c_idx)
            c.border = border
            c.fill = PatternFill("solid", fgColor="FFF5F5" if (c_idx == 1 and has_any) else "FFFFFF")
            c.font = Font(name="Meiryo UI", size=10, bold=(c_idx <= 2 and has_any), color="111827")
            c.alignment = Alignment(horizontal="center" if c_idx == 2 else "left", vertical="center")


def _enforce_auto_delete_styles(ws) -> None:
    """自動削除設定シート（7列横型テーブル）のフォント・背景色・罫線を固定スタイルに保つ"""
    if "自動削除" not in _norm(ws.cell(row=1, column=1).value):
        return
    hdr_colors = ["2C4454", "2C4454", "A61C3C", "0F766E", "0F766E", "0369A1", "B45309"]
    hdr_font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="CBD5E1")
    hdr_thin = Side(style="thin", color="1E293B")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=hdr_thin, right=hdr_thin, top=hdr_thin, bottom=hdr_thin)
    ws.row_dimensions[1].height = 30
    for idx, hex_bg in enumerate(hdr_colors, 1):
        c = ws.cell(row=1, column=idx)
        c.fill = PatternFill("solid", fgColor=hex_bg)
        c.font = hdr_font
        c.border = hdr_border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for r_idx in range(2, ws.max_row + 1):
        if not any(_norm(ws.cell(row=r_idx, column=ci).value) for ci in range(1, 8)):
            continue
        ws.row_dimensions[r_idx].height = 34
        for c_idx in range(1, 8):
            c = ws.cell(row=r_idx, column=c_idx)
            c.border = border
            if c_idx == 1:
                c.fill = PatternFill("solid", fgColor="F1F5F9")
                c.font = Font(name="Meiryo UI", size=10, bold=True, color="0F172A")
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif c_idx == 2:
                c.fill = PatternFill("solid", fgColor="FFFFFF")
                c.font = Font(name="Meiryo UI", size=9, color="334155")
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif c_idx == 3:
                is_on = _is_enabled_str(c.value)
                c.fill = PatternFill("solid", fgColor="DCFCE7" if is_on else "FEE2E2")
                c.font = Font(name="Meiryo UI", size=10, bold=True, color="166534" if is_on else "991B1B")
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif 4 <= c_idx <= 6:
                c.fill = PatternFill("solid", fgColor="F0FDFA")
                c.font = Font(name="Meiryo UI", size=10, bold=True, color="0F766E")
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.fill = PatternFill("solid", fgColor="FEF3C7")
                c.font = Font(name="Meiryo UI", size=10, bold=True, color="92400E")
                c.alignment = Alignment(horizontal="center", vertical="center")


def _enforce_workbook_fixed_styles(wb) -> None:
    """ワークブック内の全標準シート（アカウント設定・AIプロンプト・出力NGワード・自動削除設定・ログ）のフォント・色・罫線を固定スタイルに保つ"""
    settings_name = _find_settings_sheet(wb)
    if settings_name:
        _enforce_account_settings_styles(wb[settings_name])
    log_name = _find_log_sheet(wb)
    if log_name:
        _enforce_apilog_sheet_styles(wb[log_name])
    if not _is_full_integrated_workbook(wb):
        prompt_name = _find_prompt_sheet(wb)
        if prompt_name:
            _enforce_ai_prompt_styles(wb[prompt_name])
        ng_name = _find_ng_sheet(wb)
        if ng_name:
            _enforce_ng_sheet_styles(wb[ng_name])
        del_name = next((s for s in wb.sheetnames if _is_auto_delete_sheet(s)), None)
        if del_name:
            _enforce_auto_delete_styles(wb[del_name])


def normalize_apiai_excel_styles(excel_path: str) -> bool:
    """
    手動での行削除・切り抜き・貼り付け後にフォントや色が崩れたExcelの書式を
    データを一切変更せず固定スタイル（Meiryo UI・色・罫線・行高さ）へ戻す。
    Excelが開かれている場合は安全にスキップする。
    """
    if not HAS_OPENPYXL or not os.path.isfile(excel_path):
        return False
    try:
        wb = openpyxl.load_workbook(excel_path)
    except Exception:
        return False
    try:
        if not _find_settings_sheet(wb) and not _find_log_sheet(wb):
            return False
        _enforce_workbook_fixed_styles(wb)
        wb.save(excel_path)
        return True
    except PermissionError:
        return False
    except Exception:
        return False
    finally:
        wb.close()


def _write_apilog_row(
    ws_log,
    target_row: int,
    selected_theme: str,
    text: str,
    id_eng: str,
    status: str,
    dt_link: str,
    scheduled_delete_at: str,
    deleted_at: str,
) -> None:
    row_id = f"API-{target_row - 1:03d}"
    vals = [row_id, selected_theme, text[:500], id_eng, status, dt_link, scheduled_delete_at, deleted_at]
    for idx, v in enumerate(vals, 1):
        ws_log.cell(row=target_row, column=idx, value=v)
    _style_apilog_row(ws_log, target_row)


def _find_next_empty_apilog_row(ws_log) -> int:
    """最後のデータ行の直下を返す（手動削除・切り抜き・移動後も末尾へ順番通りに追記する）"""
    last_data_row = 1
    for r in range(ws_log.max_row, 1, -1):
        if (
            _norm(ws_log.cell(row=r, column=2).value)
            or _norm(ws_log.cell(row=r, column=3).value)
            or _norm(ws_log.cell(row=r, column=4).value)
            or _norm(ws_log.cell(row=r, column=6).value)
        ):
            last_data_row = r
            break
    return last_data_row + 1


def _strip_rows_from(ws, del_start: int) -> None:
    """指定行以降の結合セルを解除して行ごと削除する"""
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= del_start or rng.max_row >= del_start:
            try:
                ws.unmerge_cells(str(rng))
            except Exception:
                pass
    if ws.max_row >= del_start:
        ws.delete_rows(del_start, ws.max_row - del_start + 1)


def _migrate_legacy_history_into_log(ws_api, ws_log) -> bool:
    """旧APIAIシート下部に履歴テーブルがあれば ws_log へ移行して元シートから削除する"""
    legacy_hdr = _find_legacy_history_header_row(ws_api)
    if legacy_hdr is None:
        return False
    legacy_rows = _read_history_rows_from_ws(ws_api, legacy_hdr)
    existing_log = _read_history_rows_from_ws(ws_log, 1)
    seen = {
        (h.get("media_id", ""), h.get("posted_at", ""), h.get("text", "")[:40])
        for h in existing_log
    }
    for h in legacy_rows:
        key = (h.get("media_id", ""), h.get("posted_at", ""), h.get("text", "")[:40])
        if key in seen:
            continue
        target_r = _find_next_empty_apilog_row(ws_log)
        dt_link = f"{h.get('posted_at', '')} / {h.get('permalink', '')}" if h.get("permalink") else h.get("posted_at", "")
        _write_apilog_row(
            ws_log,
            target_row=target_r,
            selected_theme=h.get("selected_theme", ""),
            text=h.get("text", ""),
            id_eng=h.get("raw_media_id") or h.get("media_id", ""),
            status=h.get("status", "投稿済"),
            dt_link=dt_link,
            scheduled_delete_at=h.get("scheduled_delete_at", ""),
            deleted_at=h.get("deleted_at", ""),
        )
        seen.add(key)

    del_start = legacy_hdr
    while del_start > 10:
        prev_vals = [_norm(ws_api.cell(row=del_start - 1, column=c).value) for c in range(1, 9)]
        joined = "".join(prev_vals).lower()
        if (not any(prev_vals)) or ("履歴" in joined) or ("apilog" in joined) or ("apiログ" in joined):
            del_start -= 1
        else:
            break
    _strip_rows_from(ws_api, del_start)
    return True


def _ensure_5sheet_structure_and_migrate(wb) -> Tuple[object, bool]:
    """
    独立版Excelを以下の5シート順番へ統一・自動移行し、(ws_log, changed) を返す：
      1. アカウント設定
      2. AIプロンプト
      3. 出力NGワード
      4. 自動削除設定
      5. ログ
    統合版 ThreadsAutoPoster Excel（Muse設定・基本等あり）は既存シートを壊さず、
    ログシート確保と旧履歴移行のみ安全に実行する。
    """
    changed = False

    # 統合版ワークブック（Muse設定/基本等あり）はシート構成を壊さずログ移行のみ実施
    if _is_full_integrated_workbook(wb):
        log_name = _find_log_sheet(wb)
        if log_name:
            ws_log = wb[log_name]
            if not _norm(ws_log.cell(row=1, column=1).value):
                _populate_apilog_sheet(ws_log)
                changed = True
        else:
            ng_idx = next((i for i, s in enumerate(wb.sheetnames) if _is_apiai_ng_sheet(s)), None)
            api_idx = next((i for i, s in enumerate(wb.sheetnames) if _is_account_settings_sheet(s)), None)
            insert_idx = (ng_idx + 1) if ng_idx is not None else ((api_idx + 1) if api_idx is not None else len(wb.sheetnames))
            ws_log = wb.create_sheet("ログ", index=insert_idx)
            ws_log.sheet_properties.tabColor = "312E81"
            _populate_apilog_sheet(ws_log)
            changed = True

        api_name = _find_settings_sheet(wb)
        if api_name and _migrate_legacy_history_into_log(wb[api_name], ws_log):
            changed = True
        return ws_log, changed

    # ---- 独立版 5シート構成への自動移行・並び替え ----
    # 1. アカウント設定（旧 APIAI をリネーム・プロンプト＆旧履歴を安全に抽出してから分離）
    legacy_prompts: Dict[str, str] = {}
    settings_name = _find_settings_sheet(wb)
    if settings_name:
        ws_acc = wb[settings_name]
        if settings_name != "アカウント設定":
            ws_acc.title = "アカウント設定"
            changed = True
        ws_acc.sheet_properties.tabColor = "0F766E"
    else:
        ws_acc = wb.create_sheet("アカウント設定")
        ws_acc.sheet_properties.tabColor = "0F766E"
        _populate_account_settings_sheet(ws_acc)
        changed = True

    # 5. ログ（旧履歴移行のため先に確保）
    log_name = _find_log_sheet(wb)
    if log_name:
        ws_log = wb[log_name]
        if log_name != "ログ":
            ws_log.title = "ログ"
            changed = True
        ws_log.sheet_properties.tabColor = "312E81"
        if not _norm(ws_log.cell(row=1, column=1).value):
            _populate_apilog_sheet(ws_log)
            changed = True
    else:
        ws_log = wb.create_sheet("ログ")
        ws_log.sheet_properties.tabColor = "312E81"
        _populate_apilog_sheet(ws_log)
        changed = True

    # 旧APIAIシート下部に残っている履歴があればログへ移行して削除
    if _migrate_legacy_history_into_log(ws_acc, ws_log):
        changed = True

    # 旧APIAIシート10行目以降にプロンプトが残っていれば抽出して削除
    is_horiz = ("実行時間" in _norm(ws_acc["A1"].value)) or (_norm(ws_acc["A3"].value) == "AIエンジン")
    if is_horiz and ws_acc.max_row >= 10:
        has_prompt_section = (
            "プロンプト" in _norm(ws_acc.cell(row=10, column=1).value)
            or any(
                _norm(ws_acc.cell(row=r, column=1).value) in {p[0] for p in PROMPT_DEFAULTS}
                for r in range(10, min(ws_acc.max_row, 25) + 1)
            )
        )
        if has_prompt_section:
            legacy_prompts = _read_prompt_rows_from_ws(ws_acc, start_row=11, end_row=min(ws_acc.max_row, 25))
            _strip_rows_from(ws_acc, 10)
            ws_acc.freeze_panes = "A3"
            changed = True

    # 2. AIプロンプト
    prompt_name = _find_prompt_sheet(wb)
    if prompt_name:
        ws_prompt = wb[prompt_name]
        if prompt_name != "AIプロンプト":
            ws_prompt.title = "AIプロンプト"
            changed = True
        ws_prompt.sheet_properties.tabColor = "4C1D95"
        if not _norm(ws_prompt.cell(row=1, column=1).value):
            _populate_ai_prompt_sheet(ws_prompt, initial_prompts=legacy_prompts or None)
            changed = True
    else:
        ws_prompt = wb.create_sheet("AIプロンプト")
        ws_prompt.sheet_properties.tabColor = "4C1D95"
        _populate_ai_prompt_sheet(ws_prompt, initial_prompts=legacy_prompts or None)
        changed = True

    # 3. 出力NGワード（旧 APIAI出力NG語句 をリネームしてデータ保持）
    ng_name = _find_ng_sheet(wb)
    if ng_name:
        ws_ng = wb[ng_name]
        if ng_name != "出力NGワード":
            ws_ng.title = "出力NGワード"
            changed = True
        ws_ng.sheet_properties.tabColor = "B91C1C"
    else:
        ws_ng = wb.create_sheet("出力NGワード")
        ws_ng.sheet_properties.tabColor = "B91C1C"
        _populate_ng_sheet(ws_ng)
        changed = True

    # 4. 自動削除設定
    del_name = next((s for s in wb.sheetnames if _is_auto_delete_sheet(s)), None)
    if del_name:
        ws_del = wb[del_name]
        if del_name != "自動削除設定":
            ws_del.title = "自動削除設定"
            changed = True
        ws_del.sheet_properties.tabColor = "BE123C"
    else:
        ws_del = wb.create_sheet("自動削除設定")
        ws_del.sheet_properties.tabColor = "BE123C"
        _populate_auto_delete_sheet(ws_del)
        changed = True

    # タブ順を厳密に [アカウント設定, AIプロンプト, 出力NGワード, 自動削除設定, ログ] (+その他任意シート) に揃える
    desired_sheets = [ws_acc, ws_prompt, ws_ng, ws_del, ws_log]
    desired_titles = {s.title for s in desired_sheets}
    extra_sheets = [wb[s] for s in wb.sheetnames if s not in desired_titles]
    new_order = desired_sheets + extra_sheets
    if [s.title for s in new_order] != list(wb.sheetnames):
        wb._sheets = new_order
        changed = True

    return ws_log, changed


# 旧関数名エイリアス（外部テスト互換）
def _ensure_apilog_and_migrate(wb):
    ws_log, _ = _ensure_5sheet_structure_and_migrate(wb)
    return ws_log


def migrate_standalone_excel_if_needed(excel_path: str) -> Tuple[bool, str]:
    """
    独立版アカウントExcelが旧シート構成・旧タブ順の場合のみ新5シート構成へ自動移行する。
    既に新5シート構成（アカウント設定 / AIプロンプト / 出力NGワード / 自動削除設定 / ログ）または
    統合版Excel（Muse設定・基本等あり）の場合は一切書き換えない。
    """
    if not HAS_OPENPYXL or not os.path.isfile(excel_path):
        return False, ""
    try:
        wb_ro = openpyxl.load_workbook(excel_path, read_only=True)
        try:
            names = list(wb_ro.sheetnames)
            is_integrated = _is_full_integrated_workbook(wb_ro)
        finally:
            wb_ro.close()

        if is_integrated:
            return False, ""
        if names[:5] == STANDALONE_SHEET_ORDER:
            return False, ""
        # APIAI / アカウント設定系シートを持たない無関係Excelは触らない
        if not any(_is_account_settings_sheet(s) for s in names):
            return False, ""

        wb = openpyxl.load_workbook(excel_path)
        try:
            _, changed = _ensure_5sheet_structure_and_migrate(wb)
            if changed:
                wb.save(excel_path)
                return True, "5シート構成（アカウント設定 / AIプロンプト / 出力NGワード / 自動削除設定 / ログ）へ自動移行しました"
            return False, ""
        finally:
            wb.close()
    except PermissionError:
        return False, ""
    except Exception:
        return False, ""


def save_apiai_fields(excel_path: str, updates: Dict[str, object]) -> Tuple[bool, str]:
    """アカウント設定シート（旧APIAIシート）の指定フィールドだけを非破壊で更新保存する"""
    if not HAS_OPENPYXL:
        return False, "openpyxl が未インストールです（0_セットアップ.bat を実行してください）"
    if not os.path.isfile(excel_path):
        return False, f"ファイルが見つかりません: {excel_path}"

    wb = openpyxl.load_workbook(excel_path)
    try:
        _ensure_5sheet_structure_and_migrate(wb)
        sheet_name = _find_settings_sheet(wb)
        if not sheet_name:
            ws = wb.create_sheet("アカウント設定", index=0)
            ws.sheet_properties.tabColor = "0F766E"
            _populate_account_settings_sheet(ws)
        else:
            ws = wb[sheet_name]

        a1 = _norm(ws["A1"].value)
        is_horiz = ("実行時間" in a1) or (_norm(ws["A3"].value) == "AIエンジン")

        if is_horiz:
            cell_map = {
                "schedule_time": "A2",
                "weekdays": "B2",
                "interval_text": "C2",
                "memo": "E2",
                "ai_engine": "A4",
                "ai_model": "B4",
                "ai_fallback": "C4",
                "ai_api_key_or_url": "E4",
                "access_token": "A8",
                "user_id": "B8",
                "app_secret": "C8",
                "reply_control": "D8",
                "token_updated_at": "E8",
                "threads_app_id": "F8",
                "oauth_redirect_uri": "G8",
                "topic": "B9",
            }
            d7_hdr = _norm(ws["D7"].value)
            e7_hdr = _norm(ws["E7"].value)
            for k, coord in cell_map.items():
                if k == "reply_control" and not ("返信" in d7_hdr or "reply" in d7_hdr.lower()):
                    continue
                if k == "token_updated_at" and ("自動削除" in e7_hdr or "ソース" in e7_hdr):
                    continue
                if k in updates:
                    ws[coord].value = str(updates[k] if updates[k] is not None else "")
                    if k in ("user_id", "threads_app_id"):
                        ws[coord].number_format = "@"
            if "enabled" in updates:
                is_on = bool(updates["enabled"])
                ws["D2"].value = "有効" if is_on else "無効"
                ws["D2"].fill = PatternFill("solid", fgColor="DCFCE7" if is_on else "FEE2E2")
                ws["D2"].font = Font(name="Meiryo UI", size=10, bold=True, color="166534" if is_on else "991B1B")
            if "daily_post_limit" in updates:
                lim = parse_non_negative_int(updates["daily_post_limit"], default=0)
                thin_s = Side(style="thin", color="CBD5E1")
                bdr_s = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)
                if not _norm(ws["F1"].value):
                    ws["F1"].value = "1日の最大投稿数(0=無制限)"
                    ws["F1"].fill = PatternFill("solid", fgColor="4C1D95")
                    ws["F1"].font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                    ws["F1"].border = bdr_s
                    ws["F1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                ws["F2"].value = str(lim)
                ws["F2"].fill = PatternFill("solid", fgColor="F5F3FF")
                ws["F2"].font = Font(name="Meiryo UI", size=10, bold=True, color="3B0764")
                ws["F2"].border = bdr_s
                ws["F2"].alignment = Alignment(horizontal="center", vertical="center")
            if "token_refresh_days" in updates:
                rdays = parse_non_negative_int(updates["token_refresh_days"], default=30)
                if "更新" in d7_hdr or "延長" in d7_hdr:
                    ws["D8"].value = str(rdays)
                else:
                    thin_s = Side(style="thin", color="CBD5E1")
                    bdr_s = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)
                    if not _norm(ws["G1"].value):
                        ws["G1"].value = "トークン自動延長日数(0=OFF)"
                        ws["G1"].fill = PatternFill("solid", fgColor="0F766E")
                        ws["G1"].font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                        ws["G1"].border = bdr_s
                        ws["G1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    ws["G2"].value = str(rdays)
                    ws["G2"].fill = PatternFill("solid", fgColor="F0FDFA")
                    ws["G2"].font = Font(name="Meiryo UI", size=10, bold=True, color="115E59")
                    ws["G2"].border = bdr_s
                    ws["G2"].alignment = Alignment(horizontal="center", vertical="center")
            if "use_ai_window" in updates:
                win_on = bool(updates["use_ai_window"])
                thin_s = Side(style="thin", color="CBD5E1")
                bdr_s = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)
                ws["D3"].value = "AI専用ウィンドウ表示(1=ON/0=OFF)"
                ws["D3"].fill = PatternFill("solid", fgColor="1E1B4B")
                ws["D3"].font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                ws["D3"].border = bdr_s
                ws["D3"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                ws["D4"].value = "1" if win_on else "0"
                ws["D4"].fill = PatternFill("solid", fgColor="DCFCE7" if win_on else "F1F5F9")
                ws["D4"].font = Font(name="Meiryo UI", size=10, bold=True, color="166534" if win_on else "475569")
                ws["D4"].border = bdr_s
                ws["D4"].alignment = Alignment(horizontal="center", vertical="center")
            if "ai_retry_count" in updates:
                rcnt = parse_non_negative_int(updates["ai_retry_count"], default=2)
                thin_s = Side(style="thin", color="CBD5E1")
                bdr_s = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)
                ws["F3"].value = "AI失敗時リトライ回数"
                ws["F3"].fill = PatternFill("solid", fgColor="1E1B4B")
                ws["F3"].font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                ws["F3"].border = bdr_s
                ws["F3"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                ws["F4"].value = str(rcnt)
                ws["F4"].fill = PatternFill("solid", fgColor="FFFFFF")
                ws["F4"].font = Font(name="Meiryo UI", size=10, bold=True, color="1E3A8A")
                ws["F4"].border = bdr_s
                ws["F4"].alignment = Alignment(horizontal="center", vertical="center")
            if isinstance(updates.get("prompts"), dict):
                pdict: Dict[str, str] = updates["prompts"]  # type: ignore
                prompt_sname = _find_prompt_sheet(wb)
                if prompt_sname:
                    ws_p = wb[prompt_sname]
                    for r in range(2, ws_p.max_row + 1):
                        label = _norm(ws_p.cell(row=r, column=1).value)
                        if label in pdict:
                            ws_p.cell(row=r, column=2).value = str(pdict[label] or "")
                else:
                    for r in range(11, 25):
                        label = _norm(ws.cell(row=r, column=1).value)
                        if label in pdict:
                            ws.cell(row=r, column=2).value = str(pdict[label] or "")
        else:
            for r in range(2, ws.max_row + 1):
                k = _norm(ws.cell(row=r, column=1).value)
                if "有効/無効" in k and "enabled" in updates:
                    ws.cell(row=r, column=2).value = "有効" if updates["enabled"] else "無効"
                elif "アクセストークン" in k and "access_token" in updates:
                    ws.cell(row=r, column=2).value = str(updates["access_token"] or "")
                elif "ユーザーID" in k and "user_id" in updates:
                    ws.cell(row=r, column=2).value = str(updates["user_id"] or "")
                elif "App Secret" in k and "app_secret" in updates:
                    ws.cell(row=r, column=2).value = str(updates["app_secret"] or "")
                elif ("返信制御" in k or "reply_control" in k.lower()) and "reply_control" in updates:
                    ws.cell(row=r, column=2).value = str(updates["reply_control"] or "everyone")
                elif "実行時間" in k and "schedule_time" in updates:
                    ws.cell(row=r, column=2).value = str(updates["schedule_time"] or "")
                elif "曜日" in k and "weekdays" in updates:
                    ws.cell(row=r, column=2).value = str(updates["weekdays"] or "")
                elif "間隔" in k and "interval_text" in updates:
                    ws.cell(row=r, column=2).value = str(updates["interval_text"] or "")
                elif "エンジン" in k and "ai_engine" in updates:
                    ws.cell(row=r, column=2).value = str(updates["ai_engine"] or "")
                elif "モデル" in k and "ai_model" in updates:
                    ws.cell(row=r, column=2).value = str(updates["ai_model"] or "")
                elif "APIキー" in k and "ai_api_key_or_url" in updates:
                    ws.cell(row=r, column=2).value = str(updates["ai_api_key_or_url"] or "")

        _enforce_workbook_fixed_styles(wb)
        wb.save(excel_path)
        return True, "Excelへ保存しました"
    except PermissionError:
        return False, "Excelファイルが開かれているため保存できません。Excelを閉じてから再実行してください。"
    except Exception as e:
        return False, f"Excel保存エラー: {e}"
    finally:
        wb.close()


def append_apiai_history(
    excel_path: str,
    posted_at: str,
    media_id: str,
    text: str,
    status: str = "投稿済",
    permalink: str = "",
    selected_theme: str = "",
    engine_name: str = "",
    scheduled_delete_at: str = "",
    deleted_at: str = "",
) -> Tuple[bool, str]:
    if not HAS_OPENPYXL or not os.path.isfile(excel_path):
        return False, "Excelファイルが利用できません"
    wb = openpyxl.load_workbook(excel_path)
    try:
        ws_log, _ = _ensure_5sheet_structure_and_migrate(wb)
        target_row = _find_next_empty_apilog_row(ws_log)
        id_eng = f"{media_id} ({engine_name})" if (media_id and engine_name) else str(media_id or engine_name or "")
        dt_link = f"{posted_at} / {permalink}" if permalink else posted_at
        _write_apilog_row(
            ws_log,
            target_row=target_row,
            selected_theme=selected_theme,
            text=text,
            id_eng=id_eng,
            status=status,
            dt_link=dt_link,
            scheduled_delete_at=scheduled_delete_at,
            deleted_at=deleted_at,
        )
        _enforce_workbook_fixed_styles(wb)
        wb.save(excel_path)
        return True, ""
    except PermissionError:
        return False, "Excelが開かれているため履歴を書き込めませんでした"
    except Exception as e:
        return False, str(e)
    finally:
        wb.close()


def mark_apiai_history_deleted(excel_path: str, media_id: str, deleted_at: str = "") -> Tuple[bool, str]:
    if not HAS_OPENPYXL or not os.path.isfile(excel_path):
        return False, "Excelファイルが利用できません"
    wb = openpyxl.load_workbook(excel_path)
    try:
        ws_log, _ = _ensure_5sheet_structure_and_migrate(wb)
        done_stamp = deleted_at or datetime.now().strftime("%Y-%m-%d %H:%M")
        updated = False
        target_mid = str(media_id).strip()
        for r in range(2, ws_log.max_row + 1):
            c4 = _norm_id_str(ws_log.cell(row=r, column=4).value)
            if target_mid and (c4 == target_mid or c4.startswith(target_mid + " ") or c4.startswith(target_mid + "(") or target_mid in c4):
                c = ws_log.cell(row=r, column=5, value="削除済")
                c.fill = PatternFill("solid", fgColor="F1F5F9")
                c.font = Font(name="Meiryo UI", size=9, bold=True, color="64748B")
                cd = ws_log.cell(row=r, column=8, value=done_stamp)
                cd.alignment = Alignment(horizontal="center", vertical="center")
                cd.font = Font(name="Meiryo UI", size=9, color="475569")
                updated = True
        if updated:
            _enforce_workbook_fixed_styles(wb)
            wb.save(excel_path)
        return updated, "" if updated else "対象の投稿IDがログシートに見つかりませんでした"
    except PermissionError:
        return False, "Excelが開かれているため状態を更新できませんでした"
    except Exception as e:
        return False, str(e)
    finally:
        wb.close()


def mark_apiai_history_delete_skipped(
    excel_path: str,
    media_id: str,
    status_label: str = "削除不可(権限)",
    note: str = "",
) -> Tuple[bool, str]:
    """権限不足・別アカウント・不在等で自動削除できない投稿のステータスを更新し無限再試行を防止する"""
    if not HAS_OPENPYXL or not os.path.isfile(excel_path):
        return False, "Excelファイルが利用できません"
    wb = openpyxl.load_workbook(excel_path)
    try:
        ws_log, _ = _ensure_5sheet_structure_and_migrate(wb)
        updated = False
        target_mid = str(media_id).strip()
        for r in range(2, ws_log.max_row + 1):
            c4 = _norm_id_str(ws_log.cell(row=r, column=4).value)
            if target_mid and (c4 == target_mid or c4.startswith(target_mid + " ") or c4.startswith(target_mid + "(") or target_mid in c4):
                c = ws_log.cell(row=r, column=5, value=status_label)
                c.fill = PatternFill("solid", fgColor="FEF3C7")
                c.font = Font(name="Meiryo UI", size=9, bold=True, color="92400E")
                if note:
                    cd = ws_log.cell(row=r, column=8, value=note)
                    cd.alignment = Alignment(horizontal="center", vertical="center")
                    cd.font = Font(name="Meiryo UI", size=9, color="92400E")
                updated = True
        if updated:
            _enforce_workbook_fixed_styles(wb)
            wb.save(excel_path)
        return updated, "" if updated else "対象の投稿IDがログシートに見つかりませんでした"
    except PermissionError:
        return False, "Excelが開かれているため状態を更新できませんでした"
    except Exception as e:
        return False, str(e)
    finally:
        wb.close()


def update_apiai_history_scheduled_delete(
    excel_path: str,
    updates_by_media_id: Dict[str, str],
) -> Tuple[bool, str]:
    """ログシートの『削除予定時刻』(7列目)を指定 media_id ごとに更新保存する"""
    if not HAS_OPENPYXL or not os.path.isfile(excel_path):
        return False, "Excelファイルが利用できません"
    clean_map = {str(k).strip(): str(v).strip() for k, v in (updates_by_media_id or {}).items() if str(k).strip()}
    if not clean_map:
        return False, ""
    wb = openpyxl.load_workbook(excel_path)
    try:
        ws_log, _ = _ensure_5sheet_structure_and_migrate(wb)
        updated = False
        for r in range(2, ws_log.max_row + 1):
            st_val = _norm(ws_log.cell(row=r, column=5).value)
            if "削除済" in st_val:
                continue
            c4 = _norm_id_str(ws_log.cell(row=r, column=4).value)
            mid = c4.split(" ", 1)[0].split("(", 1)[0].strip()
            new_sched = clean_map.get(mid)
            if new_sched is None:
                for k, v in clean_map.items():
                    if k and (c4 == k or c4.startswith(k + " ") or c4.startswith(k + "(")):
                        new_sched = v
                        break
            if new_sched is not None:
                cs = ws_log.cell(row=r, column=7, value=new_sched)
                cs.alignment = Alignment(horizontal="center", vertical="center")
                cs.font = Font(name="Meiryo UI", size=9, color="1F2937")
                updated = True
        if updated:
            _enforce_workbook_fixed_styles(wb)
            wb.save(excel_path)
        return updated, ""
    except PermissionError:
        return False, "Excelが開かれているため削除予定時刻を更新できませんでした"
    except Exception as e:
        return False, str(e)
    finally:
        wb.close()


def load_active_ng_phrases(excel_path: str) -> List[str]:
    if not HAS_OPENPYXL or not os.path.isfile(excel_path):
        return []
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    try:
        sheet_name = _find_ng_sheet(wb)
        if not sheet_name:
            sheet_name = next((s for s in wb.sheetnames if "ng語句" in s.lower() or "ngワード" in s.lower()), None)
        if not sheet_name:
            return []
        ws = wb[sheet_name]
        phrases: List[str] = []
        for r in range(2, ws.max_row + 1):
            phrase = _norm(ws.cell(row=r, column=1).value)
            flag = _norm(ws.cell(row=r, column=2).value)
            if not phrase:
                continue
            if flag == "" or _is_enabled_str(flag):
                phrases.append(phrase)
        return phrases
    finally:
        wb.close()


def _extract_float(val, default: float) -> float:
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    s = unicodedata.normalize("NFKC", _norm(val))
    m = re.search(r"(\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else default


def parse_auto_delete_rows(
    rows: Sequence[Sequence[object]],
    apiai_e7: str = "",
    apiai_e8: object = "",
) -> AutoDeleteConfig:
    """
    『自動削除設定』シートの全レイアウト（7列テーブル・旧縦型2列キー値）と
    『アカウント設定』/『APIAI』シート E7/E8（API自動削除(1=ON/0=OFF)）を統合解析する。
    """
    cfg = AutoDeleteConfig()

    non_empty_rows = [list(r) for r in (rows or []) if r and any(_norm(c) for c in r)]
    if non_empty_rows:
        cfg.found = True
        hdr = [unicodedata.normalize("NFKC", _norm(c)).lower() for c in non_empty_rows[0]]
        is_horiz_table = len(hdr) >= 3 and any(
            kw in h
            for h in hdr
            for kw in ("アクション", "自動削除(", "on/off", "最小時間", "最大時間", "時間単位")
        )

        if is_horiz_table:
            col_en = next(
                (
                    i
                    for i, h in enumerate(hdr)
                    if "自動削除(" in h
                    or "on/off" in h
                    or "有効" in h
                    or ("削除" in h and "アクション" not in h and "最小" not in h and "最大" not in h and "件数" not in h)
                ),
                2,
            )
            col_min = next((i for i, h in enumerate(hdr) if "最小" in h), 3)
            col_max = next((i for i, h in enumerate(hdr) if "最大時間" in h or ("最大" in h and "件数" not in h)), 4)
            col_cnt = next((i for i, h in enumerate(hdr) if "件数" in h), 5)
            col_unit = next((i for i, h in enumerate(hdr) if "単位" in h), 6)

            ai_row: Optional[List[object]] = None
            fixed_row: Optional[List[object]] = None
            for r in non_empty_rows[1:]:
                act = unicodedata.normalize("NFKC", _norm(r[0] if len(r) > 0 else "")).lower()
                if "ai" in act:
                    ai_row = r
                    break
                if "固定" in act and fixed_row is None:
                    fixed_row = r

            target_row = ai_row if ai_row is not None else fixed_row
            if target_row is not None:
                en_cell = target_row[col_en] if len(target_row) > col_en else 0
                lo = max(1.0, _extract_float(target_row[col_min] if len(target_row) > col_min else 30, 30.0))
                hi = max(lo, _extract_float(target_row[col_max] if len(target_row) > col_max else lo, lo))
                cnt = max(0, int(_extract_float(target_row[col_cnt] if len(target_row) > col_cnt else 0, 0.0)))
                unit = _normalize_del_unit(target_row[col_unit] if len(target_row) > col_unit else "分")
                mult = _unit_to_seconds(unit)

                cfg.enabled = _is_enabled_str(en_cell)
                cfg.mode = "時間経過"
                cfg.min_time = lo
                cfg.max_time = hi
                cfg.unit = unit
                cfg.min_seconds = lo * mult
                cfg.max_seconds = hi * mult
                cfg.hours = cfg.min_seconds / 3600.0
                cfg.max_count_per_run = cnt
                if cfg.enabled:
                    cfg.source = "自動削除設定(AI)"
        else:
            for r in non_empty_rows[:30]:
                k = unicodedata.normalize("NFKC", _norm(r[0] if len(r) > 0 else ""))
                v_raw = r[1] if len(r) > 1 else ""
                v = _norm(v_raw)
                if not k:
                    continue
                if "自動削除" in k and ("有効" in k or "on" in k.lower() or "機能" in k):
                    cfg.enabled = _is_enabled_str(v_raw)
                    if cfg.enabled:
                        cfg.source = "自動削除設定"
                elif "削除条件" in k or "モード" in k:
                    if v:
                        cfg.mode = v
                elif "時間" in k and ("経過" in k or "削除" in k):
                    hrs = _extract_float(v_raw, cfg.hours)
                    cfg.hours = hrs
                    cfg.min_time = hrs
                    cfg.max_time = hrs
                    cfg.unit = "時間"
                    cfg.min_seconds = hrs * 3600.0
                    cfg.max_seconds = hrs * 3600.0
                elif "保持" in k or "件数" in k or "上限" in k:
                    cfg.max_keep = max(0, int(_extract_float(v_raw, float(cfg.max_keep))))
                elif "基準日時" in k or "以前" in k:
                    cfg.cutoff_datetime = v

    e7_norm = unicodedata.normalize("NFKC", _norm(apiai_e7))
    if "自動削除" in e7_norm and _is_e8_auto_delete_enabled(apiai_e8):
        cfg.found = True
        cfg.enabled = True
        cfg.source = f"{cfg.source}+アカウント設定(E8)" if cfg.source else "アカウント設定(E8)"

    return cfg


def load_auto_delete_config(excel_path: str) -> AutoDeleteConfig:
    cfg = AutoDeleteConfig()
    if not HAS_OPENPYXL or not os.path.isfile(excel_path):
        return cfg
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    try:
        rows: List[Tuple[object, ...]] = []
        del_sheet = next((s for s in wb.sheetnames if _is_auto_delete_sheet(s)), None)
        if del_sheet:
            ws = wb[del_sheet]
            max_r = min(ws.max_row, 35)
            max_c = min(max(ws.max_column, 7), 12)
            for r in range(1, max_r + 1):
                rows.append(tuple(ws.cell(row=r, column=c).value for c in range(1, max_c + 1)))

        apiai_e7 = ""
        apiai_e8: object = ""
        api_sheet = _find_settings_sheet(wb)
        if api_sheet:
            ws_api = wb[api_sheet]
            apiai_e7 = _norm(ws_api["E7"].value)
            apiai_e8 = ws_api["E8"].value

        return parse_auto_delete_rows(rows, apiai_e7=apiai_e7, apiai_e8=apiai_e8)
    finally:
        wb.close()


# ==============================================================================
# 5シート生成ヘルパー（1.アカウント設定 / 2.AIプロンプト / 3.出力NGワード / 4.自動削除設定 / 5.ログ）
# ==============================================================================
def _populate_account_settings_sheet(ws) -> None:
    """1. アカウント設定シート（スケジュール・上限・延長・AIエンジン・Threads公式API・トピック）"""
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A3"
    for col, w in [("A", 28), ("B", 28), ("C", 38), ("D", 24), ("E", 34), ("F", 24), ("G", 24)]:
        ws.column_dimensions[col].width = w

    thin = Side(style="thin", color="CBD5E1")
    dashed = Side(style="dashed", color="94A3B8")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    dashed_border = Border(left=dashed, right=dashed, top=dashed, bottom=dashed)

    purple_hdr = PatternFill("solid", fgColor="4C1D95")
    purple_val = PatternFill("solid", fgColor="F5F3FF")
    navy_hdr = PatternFill("solid", fgColor="1E1B4B")
    teal_hdr = PatternFill("solid", fgColor="0F766E")
    teal_val = PatternFill("solid", fgColor="F0FDFA")
    white_bold = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")

    # Row 1-2: Schedule & Enabled & Daily Limit & Token Auto-Refresh
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 34
    r1_labels = ["実行時間", "曜日", "ポスト間隔", "有効/無効", "メモ", "1日の最大投稿数(0=無制限)", "トークン自動延長日数(0=OFF)"]
    r2_vals = ["0:00-0:00", "毎日", "120〜360分", "無効", "【アカウント設定】A8にトークン、E4にAIキーを入れ、D2を「有効」に変更", "5", "30"]
    for i, lbl in enumerate(r1_labels, 1):
        c = ws.cell(row=1, column=i, value=lbl)
        c.fill = teal_hdr if i == 7 else purple_hdr
        c.font = white_bold
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, val in enumerate(r2_vals, 1):
        c = ws.cell(row=2, column=i, value=val)
        c.border = border
        if i == 4:
            c.fill = PatternFill("solid", fgColor="FEE2E2")
            c.font = Font(name="Meiryo UI", size=10, bold=True, color="991B1B")
        elif i == 7:
            c.fill = teal_val
            c.font = Font(name="Meiryo UI", size=10, bold=True, color="115E59")
        else:
            c.fill = purple_val
            c.font = Font(name="Meiryo UI", size=10, bold=(i != 5), color="3B0764")
        c.alignment = Alignment(horizontal="left" if i == 5 else "center", vertical="center", wrap_text=True)

    # Row 3-4: AI Engine bar
    ws.row_dimensions[3].height = 32
    ws.row_dimensions[4].height = 30
    r3_labels = [
        "AIエンジン",
        "AIモデル名(空欄=既定自動)",
        "AIフォールバック候補(空欄=自動切替/off=切替なし)",
        "AI専用ウィンドウ表示(1=ON/0=OFF)",
        "AI APIキー / 接続URL",
        "AI失敗時リトライ回数",
    ]
    r4_vals = ["duckai, gemini, pollinations", "", "", "0", "", "2"]
    for i, lbl in enumerate(r3_labels, 1):
        c = ws.cell(row=3, column=i, value=lbl)
        c.fill = navy_hdr
        c.font = white_bold
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, val in enumerate(r4_vals, 1):
        c = ws.cell(row=4, column=i, value=val)
        c.border = border
        if i == 4:
            c.fill = PatternFill("solid", fgColor="F1F5F9")
            c.font = Font(name="Meiryo UI", size=10, bold=True, color="475569")
        else:
            c.fill = PatternFill("solid", fgColor="FFFFFF")
            c.font = Font(name="Meiryo UI", size=10, bold=(i in (1, 6)), color="1E3A8A" if i in (1, 6) else "111827")
        c.alignment = Alignment(horizontal="left" if i == 5 else "center", vertical="center", wrap_text=True)

    # Row 5-6: Engine Guide (画像と同一の順番・表記)
    ws.merge_cells("A5:F5")
    ws.merge_cells("A6:F6")
    ws.row_dimensions[5].height = 34
    ws.row_dimensions[6].height = 24
    ws["A5"].value = (
        "【ログイン不要(優先7種): duckai / gemini / venice / plai / deepai / copilot / pollinations】 ｜ "
        "【API・その他(13種): groq / gemini / chatgpt / grok / claude / perplexity / deepseek / qwen / mistral / openrouter / ollama / lmstudio / chrome_builtin】"
    )
    ws["A6"].value = (
        "【カンマ(,)複数指定・自動切替】例) エンジン: duckai, gemini, venice ／ "
        "失敗時はログイン不要優先で自動切替（モデル・APIも「,」複数指定可）"
    )
    for r in (5, 6):
        c = ws.cell(row=r, column=1)
        c.fill = PatternFill("solid", fgColor="FAF9FF")
        c.font = Font(name="Meiryo UI", size=9, bold=(r == 5), color="312E81")
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        for col in range(1, 7):
            ws.cell(row=r, column=col).border = dashed_border

    # Row 7-8: Threads Official API bar
    ws.row_dimensions[7].height = 28
    ws.row_dimensions[8].height = 30
    r7_labels = [
        "Threadsアクセストークン (長期60日 / 認可URL貼付で自動変換)",
        "ThreadsユーザーID (空欄=自動取得)",
        "Threads App Secret (長期変換・OAuth用)",
        "返信制御 (reply_control)",
        "トークン最終更新 / 備考",
        "ThreadsアプリID (削除権限トークン取得用)",
        "リダイレクトURL (空欄=自動)",
    ]
    r8_vals = ["", "", "", "everyone", "", "", "https://oauth.pstmn.io/v1/callback"]
    for i, lbl in enumerate(r7_labels, 1):
        c = ws.cell(row=7, column=i, value=lbl)
        c.fill = teal_hdr
        c.font = white_bold
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, val in enumerate(r8_vals, 1):
        c = ws.cell(row=8, column=i, value=val)
        c.fill = teal_val
        c.border = border
        c.font = Font(name="Meiryo UI", size=10, bold=(i in (1, 6)), color="115E59")
        c.alignment = Alignment(horizontal="center" if i in (2, 4, 6) else "left", vertical="center", wrap_text=True)
        if i in (2, 6):
            c.number_format = "@"

    # Row 9: Topic Tag
    ws.row_dimensions[9].height = 28
    ws.merge_cells("B9:C9")
    ws.merge_cells("D9:E9")
    ws.merge_cells("F9:G9")
    ws["A9"].value = "コミュニティまたはトピック"
    ws["A9"].fill = teal_hdr
    ws["A9"].font = white_bold
    ws["A9"].alignment = Alignment(horizontal="left", vertical="center")
    ws["B9"].value = ""
    ws["B9"].fill = teal_val
    ws["D9"].value = "Threads公式APIの topic_tag として付与（空欄時はトピックなし）"
    ws["D9"].font = Font(name="Meiryo UI", size=9, color="475569")
    ws["F9"].value = "※A8に認可後URL(?code=...)・C8にApp Secret・F8にアプリIDを入れて再読込すると自動で60日トークンへ変換"
    ws["F9"].font = Font(name="Meiryo UI", size=8, color="0F766E")
    ws["F9"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    for col in range(1, 8):
        ws.cell(row=9, column=col).border = border


# 旧関数名エイリアス
_populate_apiai_sheet = _populate_account_settings_sheet


def _populate_ai_prompt_sheet(ws, initial_prompts: Optional[Dict[str, str]] = None) -> None:
    """2. AIプロンプトシート（13項目のパステルプロンプト一覧）"""
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A2"
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 66
    ws.column_dimensions["C"].width = 44

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    indigo_hdr = PatternFill("solid", fgColor="312E81")
    white_bold = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")

    ws.row_dimensions[1].height = 28
    for col_idx, lbl in enumerate(["プロンプト項目 (AI送信順)", "AIへ送る設定内容 (ここを編集)", "各項目の説明"], 1):
        c = ws.cell(row=1, column=col_idx, value=lbl)
        c.fill = indigo_hdr
        c.font = white_bold
        c.border = border
        c.alignment = Alignment(horizontal="left", vertical="center")

    overrides = initial_prompts or {}
    known_labels = set()
    r_idx = 2
    for label, default_val, desc, hex_bg in PROMPT_DEFAULTS:
        known_labels.add(label)
        val = overrides[label] if label in overrides else default_val
        ws.row_dimensions[r_idx].height = 52 if "\n" in val else 40

        c1 = ws.cell(row=r_idx, column=1, value=label)
        c1.fill = PatternFill("solid", fgColor=hex_bg)
        c1.font = Font(name="Meiryo UI", size=10, bold=True, color="111827")
        c1.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c1.border = border

        c2 = ws.cell(row=r_idx, column=2, value=val)
        c2.fill = PatternFill("solid", fgColor="FFFFFF")
        c2.font = Font(name="Meiryo UI", size=10, color="111827")
        c2.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c2.border = border

        c3 = ws.cell(row=r_idx, column=3, value=desc)
        c3.fill = PatternFill("solid", fgColor="F8FAFC")
        c3.font = Font(name="Meiryo UI", size=9, color="475569")
        c3.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c3.border = border
        r_idx += 1

    # ユーザーが独自追加していたプロンプト項目があれば末尾に保持
    for k, v in overrides.items():
        if k in known_labels or not k:
            continue
        ws.row_dimensions[r_idx].height = 40
        c1 = ws.cell(row=r_idx, column=1, value=k)
        c1.fill = PatternFill("solid", fgColor="F1F5F9")
        c1.font = Font(name="Meiryo UI", size=10, bold=True, color="111827")
        c1.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c1.border = border

        c2 = ws.cell(row=r_idx, column=2, value=v)
        c2.fill = PatternFill("solid", fgColor="FFFFFF")
        c2.font = Font(name="Meiryo UI", size=10, color="111827")
        c2.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c2.border = border

        c3 = ws.cell(row=r_idx, column=3, value="カスタム項目")
        c3.fill = PatternFill("solid", fgColor="F8FAFC")
        c3.font = Font(name="Meiryo UI", size=9, color="475569")
        c3.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c3.border = border
        r_idx += 1


def _populate_ng_sheet(ws) -> None:
    """3. 出力NGワードシート"""
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A2"
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 34

    hdr_fill = PatternFill("solid", fgColor="8B1A1A")
    hdr_font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for idx, lbl in enumerate(["NG語句 (AI出力に含まれたら再生成)", "有効(1=ON/0=OFF)", "メモ・備考"], 1):
        c = ws.cell(row=1, column=idx, value=lbl)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = border
        c.alignment = Alignment(horizontal="center" if idx == 2 else "left", vertical="center")
    ws.row_dimensions[1].height = 28

    for r_idx, (phrase, flag, memo) in enumerate(DEFAULT_NG_ROWS, 2):
        ws.row_dimensions[r_idx].height = 24
        for c_idx, val in enumerate([phrase, flag, memo], 1):
            c = ws.cell(row=r_idx, column=c_idx, value=val)
            c.border = border
            c.fill = PatternFill("solid", fgColor="FFF5F5" if c_idx == 1 else "FFFFFF")
            c.font = Font(name="Meiryo UI", size=10, bold=(c_idx <= 2), color="111827")
            c.alignment = Alignment(horizontal="center" if c_idx == 2 else "left", vertical="center")


def _populate_auto_delete_sheet(ws) -> None:
    """4. 自動削除設定シート"""
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A2"
    for col, w in [("A", 24), ("B", 54), ("C", 22), ("D", 18), ("E", 18), ("F", 24), ("G", 20)]:
        ws.column_dimensions[col].width = w

    headers = [
        "自動削除アクション",
        "対象説明",
        "自動削除(1=ON/0=OFF)",
        "削除までの最小時間",
        "削除までの最大時間",
        "1回の最大削除件数(0=全件)",
        "時間単位(分/秒/時間)",
    ]
    hdr_colors = ["2C4454", "2C4454", "A61C3C", "0F766E", "0F766E", "0369A1", "B45309"]
    hdr_font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="CBD5E1")
    hdr_thin = Side(style="thin", color="1E293B")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=hdr_thin, right=hdr_thin, top=hdr_thin, bottom=hdr_thin)

    ws.row_dimensions[1].height = 30
    for idx, (lbl, hex_bg) in enumerate(zip(headers, hdr_colors), 1):
        c = ws.cell(row=1, column=idx, value=lbl)
        c.fill = PatternFill("solid", fgColor=hex_bg)
        c.font = hdr_font
        c.border = hdr_border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    rows = [
        (
            "固定ポスト自動削除",
            "固定ポスト（基本・各テーマシート）投稿後の自動削除（※APIAI専用アプリでは下のAIポスト自動削除を使用）",
            0,
            30,
            60,
            0,
            "分",
        ),
        (
            "AIポスト自動削除",
            "APIAI投稿後の公式DELETE API自動削除（1=ONで指定時間経過後に自動削除・アカウント安全）",
            0,
            30,
            60,
            0,
            "分",
        ),
    ]
    for r_idx, vals in enumerate(rows, 2):
        ws.row_dimensions[r_idx].height = 34
        for c_idx, val in enumerate(vals, 1):
            c = ws.cell(row=r_idx, column=c_idx, value=val)
            c.border = border
            if c_idx == 1:
                c.fill = PatternFill("solid", fgColor="F1F5F9")
                c.font = Font(name="Meiryo UI", size=10, bold=True, color="0F172A")
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif c_idx == 2:
                c.fill = PatternFill("solid", fgColor="FFFFFF")
                c.font = Font(name="Meiryo UI", size=9, color="334155")
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif c_idx == 3:
                c.fill = PatternFill("solid", fgColor="FEE2E2")
                c.font = Font(name="Meiryo UI", size=10, bold=True, color="991B1B")
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif 4 <= c_idx <= 6:
                c.fill = PatternFill("solid", fgColor="F0FDFA")
                c.font = Font(name="Meiryo UI", size=10, bold=True, color="0F766E")
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.fill = PatternFill("solid", fgColor="FEF3C7")
                c.font = Font(name="Meiryo UI", size=10, bold=True, color="92400E")
                c.alignment = Alignment(horizontal="center", vertical="center")


def _populate_apilog_sheet(ws) -> None:
    """5. ログシート（8列の投稿・削除履歴テーブル）"""
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A2"
    for col, w in [("A", 14), ("B", 28), ("C", 52), ("D", 28), ("E", 16), ("F", 38), ("G", 20), ("H", 20)]:
        ws.column_dimensions[col].width = w

    indigo_hdr = PatternFill("solid", fgColor="312E81")
    white_bold = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="CBD5E1")
    hdr_thin = Side(style="thin", color="1E1B4B")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=hdr_thin, right=hdr_thin, top=hdr_thin, bottom=hdr_thin)

    ws.row_dimensions[1].height = 28
    for i, lbl in enumerate(APILOG_HEADERS, 1):
        c = ws.cell(row=1, column=i, value=lbl)
        c.fill = indigo_hdr
        c.font = white_bold
        c.border = hdr_border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for r_idx in range(2, 22):
        ws.row_dimensions[r_idx].height = 24
        row_bg = "FFFFFF" if r_idx % 2 == 0 else "F8FAFC"
        for c_idx in range(1, 9):
            c = ws.cell(row=r_idx, column=c_idx, value="")
            c.border = border
            c.fill = PatternFill("solid", fgColor="F1F5F9" if c_idx == 1 else row_bg)
            c.font = Font(name="Meiryo UI", size=9, bold=(c_idx == 1), color="475569" if c_idx == 1 else "1E293B")
            c.alignment = Alignment(
                horizontal="center" if c_idx in (1, 4, 5, 7, 8) else "left",
                vertical="center",
                wrap_text=True,
            )


def create_standalone_account_excel(excel_path: str) -> Tuple[bool, str]:
    """5シート構成（アカウント設定 / AIプロンプト / 出力NGワード / 自動削除設定 / ログ）のアカウントExcelを新規作成する"""
    if not HAS_OPENPYXL:
        return False, "openpyxl が未インストールです（0_セットアップ.bat を実行してください）"
    if os.path.exists(excel_path):
        return False, f"同名ファイルが既に存在します: {os.path.basename(excel_path)}"
    try:
        os.makedirs(os.path.dirname(os.path.abspath(excel_path)), exist_ok=True)
        wb = openpyxl.Workbook()

        ws_acc = wb.active
        ws_acc.title = "アカウント設定"
        ws_acc.sheet_properties.tabColor = "0F766E"
        _populate_account_settings_sheet(ws_acc)

        ws_prompt = wb.create_sheet("AIプロンプト")
        ws_prompt.sheet_properties.tabColor = "4C1D95"
        _populate_ai_prompt_sheet(ws_prompt)

        ws_ng = wb.create_sheet("出力NGワード")
        ws_ng.sheet_properties.tabColor = "B91C1C"
        _populate_ng_sheet(ws_ng)

        ws_del = wb.create_sheet("自動削除設定")
        ws_del.sheet_properties.tabColor = "BE123C"
        _populate_auto_delete_sheet(ws_del)

        ws_log = wb.create_sheet("ログ")
        ws_log.sheet_properties.tabColor = "312E81"
        _populate_apilog_sheet(ws_log)

        wb.save(excel_path)
        wb.close()
        return True, f"作成しました: {os.path.basename(excel_path)}"
    except PermissionError:
        return False, f"保存先への書き込み権限がありません: {excel_path}"
    except Exception as e:
        return False, f"Excel作成エラー: {e}"
