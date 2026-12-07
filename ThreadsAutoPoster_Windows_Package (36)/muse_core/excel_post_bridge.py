# -*- coding: utf-8 -*-
"""
既存 <account_id>.xlsx 投稿キュー読み込み・Spintax展開・非破壊ステータス更新ブリッジ
====================================================================================
ThreadsAutoPoster 既存の Excel 構造（基本シート・複数テーマシート）をそのまま利用し、
PC側で未投稿1件を取得 → Muse へ極短プロンプト送信 → 自動承認完了後に「投稿済」へ更新します。
"""
import json
import os
import random
import re
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

SYSTEM_SHEET_KEYWORDS = {
    "aiポスト",
    "ai投稿",
    "aipost",
    "aiposts",
    "自動削除設定",
    "自動削除",
    "ai出力ng語句",
    "ng語句",
    "ng設定",
    "ngリスト",
    "aing",
    "muse設定",
    "musesetting",
    "musesettings",
    "アカウント設計",
    "設計",
    "日常ポスト",
    "日常枠",
    "日常あいさつ",
    "アカウント設定",
    "aiプロンプト",
    "出力ngワード",
    "ngワード",
    "ログ",
    "apilog",
    "apiai",
    "api_ai",
    "apiai設定",
    "apiai出力ng語句",
    "apiaing語句",
    "threadsapi",
    "検知・ログアウト対策設定",
    "検知・ログアウト対策",
    "検知対策設定",
    "検知ログアウト対策",
    "スキップ・再試行設定",
    "スキップ・再試行",
    "スキップ再試行設定",
    "再試行設定",
}

WEEKDAY_JA = ["月", "火", "水", "木", "金", "土", "日"]


@dataclass
class QueuedPost:
    xlsx_path: str
    sheet_name: str
    row_index: int        # 1-based Excel row number
    post_id: str
    raw_text: str
    expanded_text: str
    topic: str
    interval_min_sec: Optional[int]
    interval_max_sec: Optional[int]
    unposted_count: int
    total_count: int
    delete_after: str = ""


def _norm(s: object) -> str:
    return unicodedata.normalize("NFKC", str(s or "")).strip().lower().replace(" ", "").replace("　", "")


def _is_system_sheet(sheet_name: str) -> bool:
    n = _norm(sheet_name)
    if not n:
        return True
    for kw in SYSTEM_SHEET_KEYWORDS:
        if n == kw or n.startswith(kw):
            return True
    return False


def _is_muse_basic_sheet(sheet_name: str) -> bool:
    """Muse専用の固定ポストシート『Muse設定基本』（既存ツールの『基本』と分離）"""
    n = _norm(sheet_name)
    if not n:
        return False
    return (
        n in {"muse設定基本", "muse基本", "muse設定固定", "muse固定ポスト"}
        or n.startswith("muse設定基本")
    )


def _is_muse_ai_post_sheet(sheet_name: str) -> bool:
    """Muse専用のAIポストシート『Muse設定AIポスト』（既存ツールの『AIポスト』と分離）"""
    n = _norm(sheet_name)
    if not n:
        return False
    return (
        n in {"muse設定aiポスト", "muse設定ai投稿", "museaiポスト", "museaipost", "museaiposts"}
        or n.startswith("muse設定aiポスト")
        or n.startswith("muse設定ai投稿")
        or n.startswith("muse設定aipost")
    )


def _is_muse_ai_ng_sheet(sheet_name: str) -> bool:
    """Muse専用のAI出力NG語句シート『Muse設定AI出力NG語句』（既存ツールの『AI出力NG語句』と分離）"""
    n = _norm(sheet_name)
    if not n:
        return False
    return (
        n in {"muse設定ai出力ng語句", "muse設定ng語句", "museai出力ng語句", "museng語句"}
        or (n.startswith("muse") and ("ng語句" in n or "ai出力ng" in n or "ng設定" in n))
    )


def _is_apiai_ng_sheet(sheet_name: str) -> bool:
    """APIAI専用のNGワードシート『出力NGワード』または旧『APIAI出力NG語句』"""
    n = _norm(sheet_name)
    if not n or n.startswith("muse"):
        return False
    return (
        n in {"出力ngワード", "ngワード", "出力ng語句", "apiai出力ng語句", "apiaing語句", "apiai設定ng語句", "apiai_ng", "apiai_ng語句"}
        or (n.startswith("apiai") and ("ng語句" in n or "ngワード" in n or "ai出力ng" in n or "ng設定" in n or "ngリスト" in n))
    )


def _is_apiai_prompt_sheet(sheet_name: str) -> bool:
    """APIAI専用のプロンプトシート『AIプロンプト』"""
    n = _norm(sheet_name)
    if not n:
        return False
    return n in {"aiプロンプト", "プロンプト", "apiaiプロンプト", "ai_prompt"}


def _is_apilog_sheet(sheet_name: str) -> bool:
    """APIAI専用の投稿・削除ログシート『ログ』または旧『APIlog』"""
    n = _norm(sheet_name)
    if not n:
        return False
    return n in {"ログ", "log", "apilog", "api_log", "api-log", "apiログ", "apiaiログ", "apiailog"}


def _is_apiai_sheet(sheet_name: str) -> bool:
    """Threads公式API設定シート『アカウント設定』または旧『APIAI』"""
    n = _norm(sheet_name)
    if not n or _is_apiai_ng_sheet(sheet_name) or _is_apilog_sheet(sheet_name) or _is_apiai_prompt_sheet(sheet_name):
        return False
    return (
        n in {"アカウント設定", "apiai", "api_ai", "apiai設定", "threadsapi", "threads公式api"}
        or n.startswith("apiai")
    )


def _select_muse_fixed_post_sheets(sheetnames: List[str]) -> Tuple[List[str], bool]:
    """
    Muse用の固定ポスト対象シート一覧を返す。
    『Muse設定基本』が存在する場合は既存ツール用シート（基本等）と完全分離し、
    『Muse設定基本』のみを対象とする。存在しない旧形式ファイル時のみ従来通り非システムシートへフォールバック。
    Returns: (target_sheet_names, is_muse_separated)
    """
    muse_basic = [s for s in sheetnames if _is_muse_basic_sheet(s)]
    if muse_basic:
        return muse_basic, True
    return [s for s in sheetnames if not _is_system_sheet(s)], False


def expand_spintax_and_vars(text: str) -> str:
    """既存の {候補A|候補B} スピンタックスと {today} / {weekday} を展開"""
    result = str(text or "")
    now = datetime.now()
    result = result.replace("{today}", now.strftime("%m/%d"))
    result = result.replace("{weekday}", WEEKDAY_JA[now.weekday()])

    pattern = re.compile(r"\{([^{}]+)\}")
    for _ in range(10):
        m = pattern.search(result)
        if not m:
            break
        result = pattern.sub(
            lambda match: random.choice(match.group(1).split("|")),
            result,
        )
    return result.strip()


def _parse_interval_to_sec(raw: object) -> Tuple[Optional[int], Optional[int]]:
    s = unicodedata.normalize("NFKC", str(raw or "")).strip()
    if not s:
        return None, None
    is_sec = "秒" in s
    is_hour = "時間" in s
    mult = 1 if is_sec else (3600 if is_hour else 60)
    nums = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", s)]
    if len(nums) >= 2:
        lo = max(5, int(min(nums[0], nums[1]) * mult))
        hi = max(lo, int(max(nums[0], nums[1]) * mult))
        return lo, hi
    if len(nums) == 1:
        v = max(5, int(nums[0] * mult))
        return v, v
    return None, None


def _is_within_time_slot(slot_raw: object, now: Optional[datetime] = None) -> bool:
    s = unicodedata.normalize("NFKC", str(slot_raw or "")).strip()
    if not s or s in {"0:00-0:00", "00:00-00:00", "0:00-24:00", "00:00-24:00", "24時間", "常時", "-"}:
        return True
    m = re.search(r"(\d{1,2}):(\d{2})\s*[-〜~]\s*(\d{1,2}):(\d{2})", s)
    if not m:
        return True
    h1, m1, h2, m2 = map(int, m.groups())
    start_min = h1 * 60 + m1
    end_min = h2 * 60 + m2
    if start_min == end_min:
        return True
    dt = now or datetime.now()
    cur_min = dt.hour * 60 + dt.minute
    if start_min < end_min:
        return start_min <= cur_min <= end_min
    return cur_min >= start_min or cur_min <= end_min


def _is_matching_weekday(weekday_raw: object, now: Optional[datetime] = None) -> bool:
    s = unicodedata.normalize("NFKC", str(weekday_raw or "")).strip()
    if not s or "毎日" in s or "全" in s or s == "-":
        return True
    dt = now or datetime.now()
    today_ja = WEEKDAY_JA[dt.weekday()]
    return today_ja in s


def find_account_posts_excel(base_dir: str, account_id: str) -> Optional[str]:
    clean = str(account_id or "").strip().lstrip("@").strip()
    if not clean:
        return None
    direct = os.path.join(base_dir, f"{clean}.xlsx")
    if os.path.exists(direct):
        return direct
    target_lower = f"{clean.lower()}.xlsx"
    try:
        for fname in os.listdir(base_dir):
            if fname.lower() == target_lower:
                return os.path.join(base_dir, fname)
    except Exception:
        pass
    return None


POST_TEXT_SUBSTRING_KEYS = (
    "ポスト文章",
    "投稿本文",
    "ツイート文章",
    "posttext",
    "投稿文章",
    "ポスト本文",
    "ポスト内容",
    "投稿内容",
    "ツイート内容",
    "投稿テキスト",
    "投稿文",
)
POST_TEXT_EXACT_KEYS = {
    "文章",
    "本文",
    "内容",
    "テキスト",
    "text",
    "post",
    "ポスト",
    "投稿",
    "メッセージ",
}


def _find_post_header_and_cols(rows: List[Tuple]) -> Tuple[Optional[int], dict]:
    """
    ポスト表のヘッダー行(0-based index)と各列位置を自動検出。
    通常は4行目(index 3): ["ID","ポスト文章","投稿時間","曜日","削除時間","コミュニティまたはトピック","画像ファイルパス","ステータス","投稿完了日時","エラー内容"]
    旧フォーマット（1行目ヘッダーや「投稿本文」「ツイート文章」「ポスト内容」等）にも互換対応。
    """
    for r_idx in range(min(40, len(rows))):
        row = rows[r_idx]
        if not row:
            continue
        col_map = {}
        for c_idx, val in enumerate(row):
            h = _norm(val)
            if not h or len(h) > 24:
                continue
            if h == "id" or "ポストid" in h:
                col_map.setdefault("id", c_idx)
            elif any(k in h for k in POST_TEXT_SUBSTRING_KEYS) or h in POST_TEXT_EXACT_KEYS:
                if "text" not in col_map or any(k in h for k in POST_TEXT_SUBSTRING_KEYS):
                    col_map["text"] = c_idx
            elif "削除時間" in h or "delete" in h:
                col_map["delete_after"] = c_idx
            elif "トピック" in h or "コミュニティ" in h or "topic" in h:
                col_map["topic"] = c_idx
            elif "ステータス" in h or "状態" in h or h == "status":
                col_map["status"] = c_idx
            elif "完了日時" in h or "投稿日時" in h:
                col_map["completed_at"] = c_idx
            elif "エラー" in h or "error" in h:
                col_map["error"] = c_idx
        if "text" in col_map:
            return r_idx, col_map
    return None, {}


def _read_sheet_meta(rows: List[Tuple], hdr_idx: Optional[int] = None) -> dict:
    """1〜2行目のシート設定（実行時間・曜日・ポスト間隔・投稿モード・有効/無効）を取得"""
    meta = {
        "enabled": True,
        "time_slot": "0:00-0:00",
        "weekdays": "毎日",
        "interval_min_sec": None,
        "interval_max_sec": None,
        "random_mode": False,
    }
    if hdr_idx is not None and hdr_idx < 2:
        return meta
    if len(rows) < 2 or not rows[0] or not rows[1]:
        return meta
    hdrs = [_norm(c) for c in rows[0]]
    vals = rows[1]
    for idx, h in enumerate(hdrs):
        if idx >= len(vals):
            continue
        v = vals[idx]
        if "有効" in h:
            sv = str(v if v is not None else "有効").strip().lower()
            meta["enabled"] = sv not in {"無効", "停止", "off", "0", "false", "×", "✕"}
        elif "実行時間" in h:
            meta["time_slot"] = str(v or "0:00-0:00").strip()
        elif "曜日" in h:
            meta["weekdays"] = str(v or "毎日").strip()
        elif "間隔" in h:
            lo, hi = _parse_interval_to_sec(v)
            meta["interval_min_sec"] = lo
            meta["interval_max_sec"] = hi
        elif "モード" in h:
            sv = str(v or "0").strip()
            meta["random_mode"] = ("1" in sv) or ("ランダム" in sv)
    return meta


@dataclass
class AiPostConfig:
    xlsx_path: str
    sheet_name: str
    enabled: bool
    time_slot: str
    weekdays: str
    interval_min_sec: Optional[int]
    interval_max_sec: Optional[int]
    engine: str
    model: str
    fallback_engines: str
    api_key_or_url: str
    chosen_topic: str
    full_prompt: str
    compact_prompt: str
    use_ai_window: bool = True
    ai_retry_count: int = 2
    unposted_stock_count: int = 0
    theme_step: Optional[Dict[str, Any]] = None


def _is_ai_post_sheet(sheet_name: str) -> bool:
    n = _norm(sheet_name)
    if _is_muse_ai_post_sheet(sheet_name):
        return False
    return n in {"aiポスト", "ai投稿", "aipost", "aiposts"} or n.startswith("aiポスト") or n.startswith("ai投稿")


def _normalize_ai_theme_key(text: str) -> str:
    s = unicodedata.normalize("NFKC", str(text or "")).strip().lower()
    s = re.sub(r"^[\s■◆▼★☆◎□◇●○▶▷【】\[\]()（）#・•◦‣▪▫\-*＊0-9.．:：、]+", "", s)
    s = re.sub(r"[\s　:：\-—_]+", "", s)
    return s or unicodedata.normalize("NFKC", str(text or "")).strip().lower()


def _split_comma_theme_items(raw_line: str) -> List[str]:
    txt = str(raw_line or "").strip()
    if not txt or "。" in txt:
        return []
    if "," not in txt and "，" not in txt:
        return []
    parts = [p.strip() for p in re.split(r"(?<!\d)[,，]|[,，](?!\d{3}(?:\D|$))", txt) if p and p.strip()]
    return parts if len(parts) >= 2 else []


def _parse_ai_theme_hierarchy(raw_theme: str) -> List[Dict[str, Any]]:
    """
    元ツール (threads_gui_app.py) 準拠:
    『投稿テーマ（切り口）』欄から親テーマと配下の箇条書き、またはカンマ区切りを抽出し、
    自動順番ループ用のグループ配列を返す。単一テーマの場合は空リストを返す。
    """
    text = str(raw_theme or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not text:
        return []

    lines = text.split("\n")
    re_hr = re.compile(r"^\s*[-=*_─━―]{3,}\s*$")
    re_bullet = re.compile(r"^\s*(?:[・•◦‣▪▫]|[-*＊]\s+|[①-⑳]\s*|[（(]\d{1,2}[)）]\s*)\s*(.+)$")
    re_indented_num = re.compile(r"^\s{2,}\d{1,2}[.．)）:：]\s*(.+)$")
    re_num_line = re.compile(r"^\s*\d{1,2}[.．)）:：]\s*(.+)$")
    re_explicit_heading = re.compile(
        r"^\s*(?:"
        r"[■◆▼★☆◎□◇●○▶▷]\s*\S"
        r"|【[^】]{1,40}】"
        r"|#{1,4}\s+\S"
        r"|テーマ\s*[A-Za-zＡ-Ｚ0-9０-９一-十①-⑳]"
        r"|[（(\[]?[A-Za-zＡ-Ｚ][)）\]．.：:]\s*\S*"
        r"|[A-Za-zＡ-Ｚ]\s+[^\x00-\x7F]"
        r")"
    )
    re_lettered_or_numbered_head = re.compile(
        r"^\s*(?:[#■◆▼★☆◎□◇●○▶▷\s]*)(?:テーマ\s*[A-Za-zＡ-Ｚ0-9０-９一-十①-⑳]|[（(\[]?[A-Za-zＡ-Ｚ][)）\]．.：:]\s*\S|\d{1,2}[.．)）:：]\s*\S)"
    )
    re_overview_banner = re.compile(
        r"^\s*(?:\d{1,2}[.．)）:：]\s*|[#■◆▼★☆◎□◇●○▶▷\s]*)?"
        r"(?:"
        r"(?:投稿|発信)?(?:テーマ|カテゴリー|カテゴリ)(?:一覧|リスト)(?:\s*(?:【[^】]*】|\([^)]*\)|（[^）]*）))?"
        r"|【\s*全\s*\d+\s*(?:カテゴリー|カテゴリ|テーマ)\s*】"
        r")\s*$"
    )
    re_meta_heading = re.compile(
        r"(?:テーマ(?:選択|選定|一覧|方針)|(?:選択|選定|運用|投稿|作成)(?:の)?ルール|特に(?:重視|意識|強化)する(?:カテゴリー|カテゴリ|テーマ)|重点(?:カテゴリー|カテゴリ|テーマ)|注意事項|補足説明|カテゴリー一覧|カテゴリ一覧|発信テーマ一覧)"
    )

    non_empty = []
    for idx, ln in enumerate(lines):
        stripped = ln.strip()
        if not stripped or re_hr.match(stripped):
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

    def _heading_kind(st: str, ind: int) -> str:
        if re.match(r"^\s*#{1}\s+\S", st):
            return "h1"
        if re.match(r"^\s*#{2,}\s+\S", st):
            return "h2"
        if re.match(r"^\s*(?:テーマ\s*[A-Za-zＡ-Ｚ0-9０-９一-十①-⑳]|[（(\[]?[A-Za-zＡ-Ｚ][)）\]．.：:]\s*\S*|[A-Za-zＡ-Ｚ]\s+[^\x00-\x7F])", st):
            return "lettered"
        if re.match(r"^\s*【[^】]{1,40}】", st):
            return "bracket"
        if re.match(r"^\s*[■◆▼★☆◎□◇●○▶▷]\s*\S", st):
            return "symbol"
        if ind == 0 and re_num_line.match(st):
            return "numbered"
        return "plain"

    def _is_heading_candidate(st: str, ind: int) -> bool:
        if re_bullet.match(st) or re_overview_banner.match(st):
            return False
        if re_explicit_heading.match(st):
            return True
        if has_numbered_bullet_sections and ind == 0 and re_num_line.match(st):
            return True
        return False

    def _block_has_bullets_ahead(start_pos: int) -> bool:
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

    def _block_has_sibling_subheading_ahead(start_pos: int) -> bool:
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

    groups: List[Dict[str, Any]] = []
    cur_group: Optional[Dict[str, Any]] = None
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
        has_h2 = any(re.match(r"^#{2,}\s", g["title"]) for g in item_groups)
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
                if has_h2 and re.match(r"^#\s", g["title"]):
                    continue
                if re.search(r"(?:一覧|全\d+|カテゴリー|カテゴリ)", g["title"]):
                    continue
            filtered.append(g)
        groups = filtered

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


def _get_ai_theme_state_path(account_id: str, base_dir: str, muse_isolated: bool = False) -> str:
    clean_acc = re.sub(r'[<>:"/\\|?*\s]+', "_", str(account_id or "").lstrip("@").strip()) or "default"
    log_dir = os.path.join(base_dir or ".", "log")
    os.makedirs(log_dir, exist_ok=True)
    suffix = "muse_ai_theme_state.json" if muse_isolated else "ai_theme_state.json"
    return os.path.join(log_dir, f"{clean_acc}_{suffix}")


def _select_ai_theme_step(
    account_id: str,
    raw_theme: str,
    base_dir: str,
    muse_isolated: bool = False,
) -> Tuple[str, Optional[Dict[str, Any]]]:
    """元ツール準拠の順番ループで今回のテーマを1つ選び、(本文, step_info) を返す"""
    raw_clean = str(raw_theme or "").strip()
    groups = _parse_ai_theme_hierarchy(raw_clean)
    if not groups:
        return raw_clean, None

    state_path = _get_ai_theme_state_path(account_id, base_dir=base_dir, muse_isolated=muse_isolated)
    state: Dict[str, Any] = {}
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
        short_title = re.sub(r"^[■◆▼★☆◎□◇●○▶▷\s]+", "", grp["title"]).strip() if grp["title"] else ""
        short_parent = re.sub(r"^[■◆▼★☆◎□◇●○▶▷\s]+", "", grp.get("parent_title") or "").strip()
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
        step_label = re.sub(r"^[■◆▼★☆◎□◇●○▶▷\s]+", "", grp["title"]).strip()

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
        "account_name": str(account_id or ""),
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


def commit_ai_theme_step(step_info: Optional[Dict[str, Any]]) -> bool:
    """投稿承認完了後に AIテーマ順番ループのカーソルを1つ進めて保存する"""
    if not isinstance(step_info, dict) or not step_info.get("state_path"):
        return False
    sp = str(step_info["state_path"])
    try:
        os.makedirs(os.path.dirname(sp), exist_ok=True)
        state: Dict[str, Any] = {}
        if os.path.exists(sp):
            try:
                with open(sp, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, dict):
                    state = loaded
            except Exception:
                state = {}
        if step_info.get("reset_sub_cursors"):
            sub_cursors: Dict[str, Any] = {}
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


def load_ai_post_config(base_dir: str, account_id: str) -> Optional[AiPostConfig]:
    """<account_id>.xlsx の『Muse設定AIポスト』（未作成時は『AIポスト』）シート設定を読み込む"""
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path:
        return None
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    try:
        muse_ai_name = next((s for s in wb.sheetnames if _is_muse_ai_post_sheet(s)), None)
        target_name = muse_ai_name or next((s for s in wb.sheetnames if _is_ai_post_sheet(s)), None)
        if not target_name:
            return None
        ws = wb[target_name]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    if not rows:
        return None
    is_muse_ai_sheet = bool(muse_ai_name)

    meta = _read_sheet_meta(rows, hdr_idx=2)
    engine = "duckai"
    model = ""
    fallback = ""
    use_ai_window = True
    api_key_or_url = ""
    topic_raw = ""

    prompt_items: List[Tuple[str, str]] = []
    history_hdr_idx: Optional[int] = None
    sec_hdr_idx: Optional[int] = None
    lbl_col = 0
    val_col = 1

    # 1. 上部設定行（Row3-4 AIエンジン設定・トピック行・プロンプト項目ヘッダー・履歴ヘッダー）を検出
    for r_idx, r in enumerate(rows):
        if not r:
            continue
        r_join = " ".join(str(c or "") for c in r[:8])
        c0 = str(r[0] or "").strip()
        c0_norm = _norm(c0)

        if "aiエンジン" in c0_norm and r_idx + 1 < len(rows):
            vr = rows[r_idx + 1] or ()
            if len(vr) > 0 and vr[0]:
                engine = str(vr[0]).strip()
            if len(vr) > 1 and vr[1]:
                model = str(vr[1]).strip()
            if len(vr) > 2 and vr[2]:
                fallback = str(vr[2]).strip()
            if len(vr) > 3 and vr[3] is not None and str(vr[3]).strip() != "":
                wv = str(vr[3]).strip().lower()
                use_ai_window = wv not in {"0", "off", "false", "無効", "なし"}
            if len(vr) > 4 and vr[4]:
                api_key_or_url = str(vr[4]).strip()
            continue

        if "プロンプト項目" in r_join and sec_hdr_idx is None:
            sec_hdr_idx = r_idx
            for ci, cell_v in enumerate(r[:8]):
                hs = str(cell_v or "").strip()
                if "プロンプト項目" in hs:
                    lbl_col = ci
                elif "設定内容" in hs or "AIへ送る" in hs or "内容" in hs:
                    val_col = ci
            if val_col == lbl_col:
                val_col = lbl_col + 1
            continue

        if c0_norm == "id" and len(r) > 1 and ("ポスト" in _norm(r[1]) or "文章" in _norm(r[1]) or "本文" in _norm(r[1]) or "生成された" in r_join):
            history_hdr_idx = r_idx
            break

        if ("トピック" in c0_norm or "コミュニティ" in c0_norm) and not any(ex in c0 for ex in ("案内", "ガイド")):
            v_tp = r[1] if len(r) > 1 else None
            if v_tp is None and len(r) > 2:
                v_tp = r[2]
            vt_s = str(v_tp or "").strip()
            if vt_s and not vt_s.startswith(("Threads投稿時", "※")):
                topic_raw = vt_s
            continue

    # 2. プロンプト項目行を読み込み（元ツール同様、列ズレ・結合解除にも対応）
    scan_start = (sec_hdr_idx + 1) if sec_hdr_idx is not None else 7
    scan_end = history_hdr_idx if history_hdr_idx is not None else len(rows)
    for r_idx in range(min(scan_start, len(rows)), min(scan_end, len(rows))):
        r = rows[r_idx]
        if not r:
            continue
        r_join = " ".join(str(c or "") for c in r[:6])
        if any(skip in r_join for skip in ("プロンプト項目", "生成されたポスト", "AI指示プロンプト・テーマ", "ログイン不要(", "カンマ(,)", "AIエンジン")):
            continue
        raw_lbl = str(r[lbl_col] if lbl_col < len(r) else (r[0] if r else "") or "").strip()
        if not raw_lbl or raw_lbl.startswith(("【", "※")):
            continue
        v_raw = r[val_col] if val_col < len(r) else None
        if (v_raw is None or str(v_raw).strip() == "") and (val_col + 1) < len(r):
            v_raw = r[val_col + 1]
        val = str(v_raw or "").strip()
        if not val:
            continue
        if ("トピック" in _norm(raw_lbl) or "コミュニティ" in _norm(raw_lbl)) and not any(ex in raw_lbl for ex in ("案内", "ガイド")):
            if not val.startswith(("Threads投稿時", "※")):
                topic_raw = val
            continue
        clean_lbl = re.sub(r"^[0-9０-９]{1,2}[\s　.．:：\-]+", "", raw_lbl).strip() or raw_lbl
        prompt_items.append((clean_lbl, val))

    # トピック選択（カンマ区切り時はランダム1つ）
    topics = [t.strip() for t in re.split(r"[,、]+", topic_raw) if t.strip()]
    chosen_topic = random.choice(topics) if topics else ""

    # フルプロンプト & 省トークンプロンプト組み立て（テーマは元ツール準拠の順番ループで選出）
    full_parts: List[str] = []
    compact_parts: List[str] = []
    selected_theme_step: Optional[Dict[str, Any]] = None
    priority_labels = ("キャラ", "ターゲット", "知識", "テーマ", "条件", "口調", "cta", "ng", "出力")
    for label, val in prompt_items:
        if ("テーマ" in label or "切り口" in label) and selected_theme_step is None:
            v_use, step_info = _select_ai_theme_step(
                account_id,
                val,
                base_dir=base_dir,
                muse_isolated=is_muse_ai_sheet,
            )
            if step_info is not None:
                selected_theme_step = step_info
        else:
            v_use = val
        if "導入文" in label:
            full_parts.append(v_use)
        else:
            full_parts.append(f"【{label}】\n{v_use}")
        ln = _norm(label)
        if any(k in ln for k in priority_labels):
            compact_parts.append(f"・{label}: {v_use}")

    full_prompt = "\n\n".join(full_parts).strip()
    compact_prompt = "\n".join(compact_parts).strip() or full_prompt

    # Row 24+ の未投稿ストック件数を確認
    unposted_stock = 0
    if history_hdr_idx is not None:
        hdr_row = rows[history_hdr_idx]
        st_idx = next((i for i, h in enumerate(hdr_row) if "ステータス" in _norm(h) or "状態" in _norm(h)), 3)
        for rr in rows[history_hdr_idx + 1:]:
            if not rr or len(rr) <= 1 or not str(rr[1] or "").strip():
                continue
            st = str(rr[st_idx] or "").strip() if len(rr) > st_idx else ""
            if not st or st == "未投稿":
                unposted_stock += 1

    return AiPostConfig(
        xlsx_path=xlsx_path,
        sheet_name=target_name,
        enabled=bool(meta["enabled"]),
        time_slot=str(meta["time_slot"]),
        weekdays=str(meta["weekdays"]),
        interval_min_sec=meta["interval_min_sec"],
        interval_max_sec=meta["interval_max_sec"],
        engine=engine,
        model=model,
        fallback_engines=fallback,
        api_key_or_url=api_key_or_url,
        chosen_topic=chosen_topic,
        full_prompt=full_prompt,
        compact_prompt=compact_prompt,
        use_ai_window=use_ai_window,
        unposted_stock_count=unposted_stock,
        theme_step=selected_theme_step,
    )


def pick_unposted_ai_stock_post(
    base_dir: str,
    account_id: str,
    respect_schedule: bool = True,
) -> Optional[QueuedPost]:
    """AIポストシート下部（Row24以降）に生成済み「未投稿」行があれば1件返す"""
    ai_cfg = load_ai_post_config(base_dir, account_id)
    if not ai_cfg or not ai_cfg.enabled:
        return None
    if respect_schedule:
        now = datetime.now()
        if not (_is_within_time_slot(ai_cfg.time_slot, now) and _is_matching_weekday(ai_cfg.weekdays, now)):
            return None
    if ai_cfg.unposted_stock_count <= 0:
        return None

    import openpyxl

    wb = openpyxl.load_workbook(ai_cfg.xlsx_path, data_only=True, read_only=True)
    try:
        ws = wb[ai_cfg.sheet_name]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    hdr_idx = None
    for idx, r in enumerate(rows):
        if r and _norm(r[0]) == "id" and len(r) > 1 and ("ポスト" in _norm(r[1]) or "文章" in _norm(r[1])):
            hdr_idx = idx
            break
    if hdr_idx is None:
        return None

    hdr_row = rows[hdr_idx]
    st_idx = next((i for i, h in enumerate(hdr_row) if "ステータス" in _norm(h) or "状態" in _norm(h)), 3)

    for excel_row_num, r in enumerate(rows[hdr_idx + 1:], start=hdr_idx + 2):
        if not r or len(r) <= 1:
            continue
        raw_txt = str(r[1] or "").strip()
        if not raw_txt:
            continue
        st = str(r[st_idx] or "").strip() if len(r) > st_idx else ""
        if st and st != "未投稿":
            continue
        pid = str(r[0] or excel_row_num).strip()
        return QueuedPost(
            xlsx_path=ai_cfg.xlsx_path,
            sheet_name=ai_cfg.sheet_name,
            row_index=excel_row_num,
            post_id=pid,
            raw_text=raw_txt,
            expanded_text=expand_spintax_and_vars(raw_txt),
            topic=ai_cfg.chosen_topic,
            interval_min_sec=ai_cfg.interval_min_sec,
            interval_max_sec=ai_cfg.interval_max_sec,
            unposted_count=ai_cfg.unposted_stock_count,
            total_count=ai_cfg.unposted_stock_count,
        )
    return None


def append_ai_post_history_row(
    xlsx_path: str,
    sheet_name: str,
    post_text: str,
    engine_name: str,
    status: str = "投稿済",
) -> Optional[int]:
    """AIポストシートの履歴テーブル末尾へ1行追記し、書き込んだExcel行番号を返す"""
    if not xlsx_path or not os.path.exists(xlsx_path):
        return None
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path)
    try:
        if sheet_name not in wb.sheetnames:
            return None
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        hdr_idx = None
        for idx, r in enumerate(rows):
            if r and _norm(r[0]) == "id" and len(r) > 1 and ("ポスト" in _norm(r[1]) or "文章" in _norm(r[1])):
                hdr_idx = idx
                break
        if hdr_idx is None:
            next_row = max(25, ws.max_row + 1)
            next_id = 1
        else:
            last_used = hdr_idx + 1
            max_id = 0
            for excel_r, r in enumerate(rows[hdr_idx + 1:], start=hdr_idx + 2):
                if r and any(c is not None and str(c).strip() != "" for c in r):
                    last_used = excel_r
                    try:
                        max_id = max(max_id, int(float(str(r[0]))))
                    except Exception:
                        pass
            next_row = last_used + 1
            next_id = max_id + 1 if max_id > 0 else (next_row - (hdr_idx + 1))

        ws.cell(row=next_row, column=1, value=next_id)
        ws.cell(row=next_row, column=2, value=post_text)
        ws.cell(row=next_row, column=3, value=engine_name)
        ws.cell(row=next_row, column=4, value=status)
        ws.cell(row=next_row, column=5, value=datetime.now().strftime("%Y-%m-%d %H:%M:%S") if status == "投稿済" else "")
        wb.save(xlsx_path)
        return next_row
    finally:
        wb.close()


def inspect_account_posts_summary(base_dir: str, account_id: str) -> str:
    """デバッグ用: どのxlsxのどのシートをどう判定したかを1行で要約"""
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path:
        return f"{account_id}.xlsx が見つかりません"
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    parts: List[str] = []
    try:
        target_fixed_sheets, is_muse_sep = _select_muse_fixed_post_sheets(list(wb.sheetnames))
        target_fixed_set = set(target_fixed_sheets)
        has_muse_ai = any(_is_muse_ai_post_sheet(s) for s in wb.sheetnames)
        for sname in wb.sheetnames:
            if _is_muse_ai_post_sheet(sname) or (not has_muse_ai and _is_ai_post_sheet(sname)):
                ws = wb[sname]
                rows = list(ws.iter_rows(values_only=True))
                meta = _read_sheet_meta(rows, hdr_idx=2)
                parts.append(f"{sname}({'有効' if meta['enabled'] else '無効'})")
                continue
            if sname not in target_fixed_set:
                if is_muse_sep and not _is_system_sheet(sname):
                    parts.append(f"{sname}(既存ツール用)")
                elif has_muse_ai and _is_ai_post_sheet(sname):
                    parts.append(f"{sname}(既存ツール用)")
                else:
                    parts.append(f"{sname}(システム除外)")
                continue
            ws = wb[sname]
            rows = list(ws.iter_rows(values_only=True))
            hdr_idx, cols = _find_post_header_and_cols(rows)
            meta = _read_sheet_meta(rows, hdr_idx)
            if not meta["enabled"]:
                parts.append(f"{sname}(無効)")
                continue
            if hdr_idx is None:
                parts.append(f"{sname}(本文列なし)")
                continue
            t_col = cols["text"]
            st_col = cols.get("status")
            tot = 0
            unp = 0
            for r in rows[hdr_idx + 1:]:
                if not r or len(r) <= t_col:
                    continue
                if not str(r[t_col] or "").strip():
                    continue
                tot += 1
                st = str(r[st_col] or "").strip() if (st_col is not None and len(r) > st_col) else ""
                if not st or st == "未投稿":
                    unp += 1
            parts.append(f"{sname}(残{unp}/{tot}件)")
    finally:
        wb.close()
    return f"{os.path.basename(xlsx_path)}: " + ", ".join(parts)


def count_account_posts(base_dir: str, account_id: str) -> Tuple[int, int, Optional[str]]:
    """(未投稿件数, 総件数, xlsxパス) を返す（『Muse設定基本』がある場合は既存ツールシートと完全分離）"""
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path:
        return 0, 0, None
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    unposted = 0
    total = 0
    try:
        target_sheets, _ = _select_muse_fixed_post_sheets(list(wb.sheetnames))
        for sname in target_sheets:
            ws = wb[sname]
            rows = list(ws.iter_rows(values_only=True))
            hdr_idx, cols = _find_post_header_and_cols(rows)
            if hdr_idx is None:
                continue
            meta = _read_sheet_meta(rows, hdr_idx)
            if not meta["enabled"]:
                continue
            t_col = cols["text"]
            st_col = cols.get("status")
            for r in rows[hdr_idx + 1:]:
                if not r or len(r) <= t_col:
                    continue
                txt = str(r[t_col] or "").strip()
                if not txt:
                    continue
                total += 1
                st = str(r[st_col] or "").strip() if (st_col is not None and len(r) > st_col) else ""
                if not st or st == "未投稿":
                    unposted += 1
    finally:
        wb.close()
    return unposted, total, xlsx_path


def reset_all_posts_to_unposted(xlsx_path: str) -> int:
    """Muse用固定ポストシートの「投稿済」を「未投稿」へ非破壊リセット（auto_loop用）"""
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path)
    reset_count = 0
    try:
        target_sheets, _ = _select_muse_fixed_post_sheets(list(wb.sheetnames))
        for sname in target_sheets:
            ws = wb[sname]
            rows = list(ws.iter_rows(values_only=True))
            hdr_idx, cols = _find_post_header_and_cols(rows)
            if hdr_idx is None or "status" not in cols:
                continue
            meta = _read_sheet_meta(rows, hdr_idx)
            if not meta["enabled"]:
                continue
            t_col = cols["text"]
            st_col = cols["status"]
            comp_col = cols.get("completed_at")
            err_col = cols.get("error")
            for offset, r in enumerate(rows[hdr_idx + 1:], start=hdr_idx + 2):
                if not r or len(r) <= t_col or not str(r[t_col] or "").strip():
                    continue
                ws.cell(row=offset, column=st_col + 1, value="未投稿")
                if comp_col is not None:
                    ws.cell(row=offset, column=comp_col + 1, value="")
                if err_col is not None:
                    ws.cell(row=offset, column=err_col + 1, value="")
                reset_count += 1
        wb.save(xlsx_path)
    finally:
        wb.close()
    return reset_count


def pick_next_unposted_post(
    base_dir: str,
    account_id: str,
    auto_loop: bool = True,
    respect_schedule: bool = True,
) -> Optional[QueuedPost]:
    """
    <account_id>.xlsx の『Muse設定基本』（未作成時は従来シート）から次に送信すべき未投稿ポストを1件選択して返す。
    全件投稿済で auto_loop=True の場合は自動リセットして再取得する。
    """
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path:
        return None

    import openpyxl

    def _collect(check_sched: bool):
        wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
        candidates: List[QueuedPost] = []
        total_all = 0
        unposted_all = 0
        random_pref = False
        now = datetime.now()
        try:
            target_sheets, _ = _select_muse_fixed_post_sheets(list(wb.sheetnames))
            for sname in target_sheets:
                ws = wb[sname]
                rows = list(ws.iter_rows(values_only=True))
                hdr_idx, cols = _find_post_header_and_cols(rows)
                if hdr_idx is None:
                    continue
                meta = _read_sheet_meta(rows, hdr_idx)
                if not meta["enabled"]:
                    continue

                sched_ok = True
                if check_sched:
                    sched_ok = _is_within_time_slot(meta["time_slot"], now) and _is_matching_weekday(meta["weekdays"], now)

                t_col = cols["text"]
                st_col = cols.get("status")
                id_col = cols.get("id")
                tp_col = cols.get("topic")
                del_col = cols.get("delete_after")

                for excel_row_num, r in enumerate(rows[hdr_idx + 1:], start=hdr_idx + 2):
                    if not r or len(r) <= t_col:
                        continue
                    raw_txt = str(r[t_col] or "").strip()
                    if not raw_txt:
                        continue
                    total_all += 1
                    st = str(r[st_col] or "").strip() if (st_col is not None and len(r) > st_col) else ""
                    if st and st != "未投稿":
                        continue
                    unposted_all += 1
                    if not sched_ok:
                        continue
                    pid = str(r[id_col] or excel_row_num).strip() if (id_col is not None and len(r) > id_col) else str(excel_row_num)
                    topic_val = str(r[tp_col] or "").strip() if (tp_col is not None and len(r) > tp_col) else ""
                    del_val = str(r[del_col] or "").strip() if (del_col is not None and len(r) > del_col) else ""
                    if meta["random_mode"]:
                        random_pref = True
                    candidates.append(
                        QueuedPost(
                            xlsx_path=xlsx_path,
                            sheet_name=sname,
                            row_index=excel_row_num,
                            post_id=pid,
                            raw_text=raw_txt,
                            expanded_text=expand_spintax_and_vars(raw_txt),
                            topic=topic_val,
                            interval_min_sec=meta["interval_min_sec"],
                            interval_max_sec=meta["interval_max_sec"],
                            unposted_count=0,
                            total_count=0,
                            delete_after=del_val,
                        )
                    )
        finally:
            wb.close()
        return candidates, unposted_all, total_all, random_pref

    cands, unposted_all, total_all, random_pref = _collect(respect_schedule)

    if unposted_all == 0 and total_all > 0 and auto_loop:
        reset_all_posts_to_unposted(xlsx_path)
        cands, unposted_all, total_all, random_pref = _collect(respect_schedule)

    if not cands:
        return None

    chosen = random.choice(cands) if random_pref else cands[0]
    chosen.unposted_count = unposted_all
    chosen.total_count = total_all
    return chosen


def mark_post_status(
    xlsx_path: str,
    sheet_name: str,
    row_index: int,
    status: str = "投稿済",
    error_msg: str = "",
) -> bool:
    """対象行のステータス・投稿完了日時・エラー内容のみを非破壊更新する"""
    if not xlsx_path or not os.path.exists(xlsx_path):
        return False
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path)
    try:
        if sheet_name not in wb.sheetnames:
            return False
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        hdr_idx, cols = _find_post_header_and_cols(rows)
        if hdr_idx is None:
            return False

        st_col = cols.get("status")
        comp_col = cols.get("completed_at")
        err_col = cols.get("error")

        if st_col is not None:
            ws.cell(row=row_index, column=st_col + 1, value=status)
        if comp_col is not None and status == "投稿済":
            ws.cell(row=row_index, column=comp_col + 1, value=datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        if err_col is not None and (err_col != comp_col or status != "投稿済"):
            ws.cell(row=row_index, column=err_col + 1, value=error_msg or "")

        wb.save(xlsx_path)
        return True
    finally:
        wb.close()


# ==============================================================================
# Muse専用Excel連携: 「自動削除設定」シート & 「Muse設定」シートの読み書き
# ==============================================================================

DEFAULT_AUTO_DELETE_EXCEL_RULES: Dict[str, Dict[str, Any]] = {
    "fixed": {
        "enabled": False,
        "min_time": 30,
        "max_time": 60,
        "max_count_per_run": 0,
        "unit": "分",
    },
    "ai": {
        "enabled": False,
        "min_time": 30,
        "max_time": 60,
        "max_count_per_run": 0,
        "unit": "分",
    },
}


def _parse_toggle_cell(val: Any) -> Optional[bool]:
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return bool(int(val) != 0)
    s = unicodedata.normalize("NFKC", str(val if val is not None else "")).strip().lower()
    if not s:
        return None
    if (
        s in {"1", "on", "true", "yes", "有効", "○", "◯", "o"}
        or s.startswith("1=")
        or s.startswith("1:")
        or s.startswith("on")
    ):
        return True
    if (
        s in {"0", "off", "false", "no", "無効", "停止", "×", "✕", "x"}
        or s.startswith("0=")
        or s.startswith("0:")
        or s.startswith("off")
    ):
        return False
    return None


def _normalize_del_unit(raw: Any) -> str:
    s = unicodedata.normalize("NFKC", str(raw or "")).strip().lower()
    if "秒" in s or s in {"s", "sec", "second", "seconds"}:
        return "秒"
    if "時間" in s or "時" in s or s in {"h", "hr", "hour", "hours"}:
        return "時間"
    return "分"


def _is_auto_delete_sheet(sheet_name: str) -> bool:
    n = _norm(sheet_name)
    return n in {"自動削除設定", "自動削除", "autodelete", "autodeletesetting", "autodeletesettings"} or "自動削除設定" in n


def _is_ai_ng_sheet(sheet_name: str) -> bool:
    if _is_muse_ai_ng_sheet(sheet_name):
        return False
    n = _norm(sheet_name)
    return n in {"ai出力ng語句", "ng語句", "ng設定", "ngリスト", "aing"} or "ng語句" in n


def _is_muse_settings_sheet(sheet_name: str) -> bool:
    """Museマスター設定シート『Muse設定』のみに一致（Muse設定基本/Muse設定AIポスト/Muse設定AI出力NG語句は除外）"""
    n = _norm(sheet_name)
    return n in {"muse設定", "musesetting", "musesettings", "muse"}


DEFAULT_AI_NG_ROWS: List[Dict[str, Any]] = [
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
]


def _write_ai_ng_sheet(ws, rows: Optional[List[Dict[str, Any]]] = None) -> None:
    """『AI出力NG語句』シートを3列（NG語句 / 有効(1=ON/0=OFF) / メモ・備考）で整形書き込みする"""
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    items = rows if rows is not None else DEFAULT_AI_NG_ROWS
    headers = [
        "NG語句 (AI出力に含まれたらスキップ)",
        "有効(1=ON/0=OFF)",
        "メモ・備考",
    ]
    widths = [44, 20, 38]
    thin = Side(style="thin", color="CBD5E1")
    hdr_thin = Side(style="thin", color="7F1D1D")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=hdr_thin, right=hdr_thin, top=hdr_thin, bottom=hdr_thin)

    for ci, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=1, column=ci, value=h)
        c.fill = PatternFill("solid", fgColor="8B1A1A")
        c.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if ci == 2 else "left", vertical="center", wrap_text=True)
        c.border = hdr_border
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w
    ws.row_dimensions[1].height = 28

    total_rows = max(len(items) + 25, 36)
    for idx in range(total_rows):
        r_num = idx + 2
        item = items[idx] if idx < len(items) else None
        phrase = str(item.get("phrase") or "").strip() if isinstance(item, dict) else ""
        enabled = bool(item.get("enabled", True)) if isinstance(item, dict) and phrase else False
        memo = str(item.get("memo") or "").strip() if isinstance(item, dict) else ""

        c1 = ws.cell(row=r_num, column=1, value=phrase)
        c2 = ws.cell(row=r_num, column=2, value=("1=ON" if enabled else "0=OFF") if phrase else "")
        c3 = ws.cell(row=r_num, column=3, value=memo)

        c1.fill = PatternFill("solid", fgColor="FFF5F5")
        c1.font = Font(name="Meiryo UI", size=10, bold=bool(phrase), color="0F172A")
        c1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c1.border = border

        c2.fill = PatternFill("solid", fgColor="FFF5F5" if (not phrase or enabled) else "F1F5F9")
        c2.font = Font(name="Meiryo UI", size=10, bold=True, color="0F172A" if enabled else "64748B")
        c2.alignment = Alignment(horizontal="right", vertical="center")
        c2.border = border

        c3.fill = PatternFill("solid", fgColor="FFFFFF")
        c3.font = Font(name="Meiryo UI", size=10, color="334155")
        c3.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c3.border = border

        ws.row_dimensions[r_num].height = 24
    ws.freeze_panes = "A2"


def load_ai_ng_rows_from_excel(base_dir: str, account_id: str) -> Dict[str, Any]:
    """<account_id>.xlsx の『Muse設定AI出力NG語句』（未作成時は『AI出力NG語句』）シートを読み込む"""
    res: Dict[str, Any] = {
        "found_sheet": False,
        "sheet_name": "",
        "xlsx_path": None,
        "entries": [dict(x) for x in DEFAULT_AI_NG_ROWS],
        "active_phrases": [str(x["phrase"]) for x in DEFAULT_AI_NG_ROWS if x.get("enabled", True)],
    }
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path:
        return res
    res["xlsx_path"] = xlsx_path
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    try:
        sname = next((s for s in wb.sheetnames if _is_muse_ai_ng_sheet(s)), None)
        if not sname:
            sname = next((s for s in wb.sheetnames if _is_ai_ng_sheet(s)), None)
        if not sname:
            return res
        res["found_sheet"] = True
        res["sheet_name"] = sname
        ws = wb[sname]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    if len(rows) < 2:
        res["entries"] = []
        res["active_phrases"] = []
        return res

    hdr = [_norm(c) for c in (rows[0] or ())]
    col_phrase = next((i for i, h in enumerate(hdr) if "ng" in h or "語句" in h), 0)
    col_en = next((i for i, h in enumerate(hdr) if "有効" in h or "on/off" in h or "状態" in h), 1)
    col_memo = next((i for i, h in enumerate(hdr) if "メモ" in h or "備考" in h or "説明" in h), 2)

    entries: List[Dict[str, Any]] = []
    active: List[str] = []
    for r in rows[1:]:
        if not r or len(r) <= col_phrase:
            continue
        phrase = str(r[col_phrase] or "").strip()
        if not phrase:
            continue
        raw_en = r[col_en] if len(r) > col_en else "1=ON"
        parsed_en = _parse_toggle_cell(raw_en)
        is_on = True if parsed_en is None else bool(parsed_en)
        memo = str(r[col_memo] or "").strip() if len(r) > col_memo else ""
        entries.append({"phrase": phrase, "enabled": is_on, "memo": memo})
        if is_on:
            active.append(phrase)

    res["entries"] = entries
    res["active_phrases"] = active
    return res


def save_ai_ng_rows_to_excel(
    base_dir: str,
    account_id: str,
    entries: List[Dict[str, Any]],
) -> bool:
    """<account_id>.xlsx の『Muse設定AI出力NG語句』シートへ3列形式で保存する（既存ツールの『AI出力NG語句』とは分離）"""
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path or not os.path.exists(xlsx_path):
        return False
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path)
    try:
        sname = next((s for s in wb.sheetnames if _is_muse_ai_ng_sheet(s)), None)
        if sname:
            ws = wb[sname]
            if ws.max_row > 0:
                ws.delete_rows(1, ws.max_row)
        else:
            ws = wb.create_sheet("Muse設定AI出力NG語句")
        cleaned = [
            {
                "phrase": str(e.get("phrase") or "").strip(),
                "enabled": bool(e.get("enabled", True)),
                "memo": str(e.get("memo") or "").strip(),
            }
            for e in (entries or [])
            if isinstance(e, dict) and str(e.get("phrase") or "").strip()
        ]
        _write_ai_ng_sheet(ws, cleaned)
        wb.save(xlsx_path)
        return True
    finally:
        wb.close()


def load_apiai_ng_rows_from_excel(base_dir: str, account_id: str) -> Dict[str, Any]:
    """<account_id>.xlsx の『APIAI出力NG語句』シートを読み込む（未作成時は『Muse設定AI出力NG語句』へフォールバック）"""
    res: Dict[str, Any] = {
        "found_sheet": False,
        "sheet_name": "",
        "xlsx_path": None,
        "entries": [dict(x) for x in DEFAULT_AI_NG_ROWS],
        "active_phrases": [str(x["phrase"]) for x in DEFAULT_AI_NG_ROWS if x.get("enabled", True)],
    }
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path:
        return res
    res["xlsx_path"] = xlsx_path
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    try:
        sname = next((s for s in wb.sheetnames if _is_apiai_ng_sheet(s)), None)
        if not sname:
            wb.close()
            return load_ai_ng_rows_from_excel(base_dir, account_id)
        res["found_sheet"] = True
        res["sheet_name"] = sname
        ws = wb[sname]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        try:
            wb.close()
        except Exception:
            pass

    if len(rows) < 2:
        res["entries"] = []
        res["active_phrases"] = []
        return res

    hdr = [_norm(c) for c in (rows[0] or ())]
    col_phrase = next((i for i, h in enumerate(hdr) if "ng" in h or "語句" in h), 0)
    col_en = next((i for i, h in enumerate(hdr) if "有効" in h or "on/off" in h or "状態" in h), 1)
    col_memo = next((i for i, h in enumerate(hdr) if "メモ" in h or "備考" in h or "説明" in h), 2)

    entries: List[Dict[str, Any]] = []
    active: List[str] = []
    for r in rows[1:]:
        if not r or len(r) <= col_phrase:
            continue
        phrase = str(r[col_phrase] or "").strip()
        if not phrase:
            continue
        raw_en = r[col_en] if len(r) > col_en else "1=ON"
        parsed_en = _parse_toggle_cell(raw_en)
        is_on = True if parsed_en is None else bool(parsed_en)
        memo = str(r[col_memo] or "").strip() if len(r) > col_memo else ""
        entries.append({"phrase": phrase, "enabled": is_on, "memo": memo})
        if is_on:
            active.append(phrase)

    res["entries"] = entries
    res["active_phrases"] = active
    return res


def save_apiai_ng_rows_to_excel(
    base_dir: str,
    account_id: str,
    entries: List[Dict[str, Any]],
) -> bool:
    """<account_id>.xlsx の『APIAI出力NG語句』シートへ3列形式で保存する"""
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path or not os.path.exists(xlsx_path):
        return False
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path)
    try:
        sname = next((s for s in wb.sheetnames if _is_apiai_ng_sheet(s)), None)
        if sname:
            ws = wb[sname]
            if ws.max_row > 0:
                ws.delete_rows(1, ws.max_row)
        else:
            ws = wb.create_sheet("APIAI出力NG語句")
        cleaned = [
            {
                "phrase": str(e.get("phrase") or "").strip(),
                "enabled": bool(e.get("enabled", True)),
                "memo": str(e.get("memo") or "").strip(),
            }
            for e in (entries or [])
            if isinstance(e, dict) and str(e.get("phrase") or "").strip()
        ]
        _write_ai_ng_sheet(ws, cleaned)
        wb.save(xlsx_path)
        return True
    finally:
        wb.close()


def load_auto_delete_rules_from_excel(base_dir: str, account_id: str) -> Dict[str, Any]:
    """<account_id>.xlsx の『自動削除設定』シートから固定・AI自動削除ルールを読み込む"""
    res = {
        "found_sheet": False,
        "xlsx_path": None,
        "fixed": dict(DEFAULT_AUTO_DELETE_EXCEL_RULES["fixed"]),
        "ai": dict(DEFAULT_AUTO_DELETE_EXCEL_RULES["ai"]),
    }
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path:
        return res
    res["xlsx_path"] = xlsx_path
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    try:
        sname = next((s for s in wb.sheetnames if _is_auto_delete_sheet(s)), None)
        if not sname:
            return res
        res["found_sheet"] = True
        ws = wb[sname]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    if len(rows) < 2:
        return res

    hdr = [_norm(c) for c in (rows[0] or ())]
    col_en = next((i for i, h in enumerate(hdr) if "自動削除(" in h or "on/off" in h or "有効" in h or ("削除" in h and "アクション" not in h and "最小" not in h and "最大" not in h and "件数" not in h)), 2)
    col_min = next((i for i, h in enumerate(hdr) if "最小" in h), 3)
    col_max = next((i for i, h in enumerate(hdr) if "最大時間" in h or ("最大" in h and "件数" not in h)), 4)
    col_cnt = next((i for i, h in enumerate(hdr) if "件数" in h), 5)
    col_unit = next((i for i, h in enumerate(hdr) if "単位" in h), 6)

    def _num(v: Any, d: float) -> float:
        try:
            m = re.search(r"\d+(?:\.\d+)?", unicodedata.normalize("NFKC", str(v if v is not None else "")))
            return float(m.group(0)) if m else d
        except Exception:
            return d

    for r in rows[1:]:
        if not r:
            continue
        act = _norm(r[0] if len(r) > 0 else "")
        kind = None
        if "固定" in act:
            kind = "fixed"
        elif "ai" in act:
            kind = "ai"
        if not kind:
            continue
        en_val = _parse_toggle_cell(r[col_en]) if len(r) > col_en else False
        lo = max(1, _num(r[col_min] if len(r) > col_min else 30, 30))
        hi = max(lo, _num(r[col_max] if len(r) > col_max else 60, 60))
        cnt = max(0, int(_num(r[col_cnt] if len(r) > col_cnt else 0, 0)))
        unit = _normalize_del_unit(r[col_unit] if len(r) > col_unit else "分")
        res[kind] = {
            "enabled": bool(en_val),
            "min_time": lo,
            "max_time": hi,
            "max_count_per_run": cnt,
            "unit": unit,
        }
    return res


def save_auto_delete_rules_to_excel(
    base_dir: str,
    account_id: str,
    fixed_rule: Dict[str, Any],
    ai_rule: Dict[str, Any],
) -> bool:
    """<account_id>.xlsx の『自動削除設定』シートへ固定・AI自動削除設定を保存する"""
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path or not os.path.exists(xlsx_path):
        return False
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = openpyxl.load_workbook(xlsx_path)
    try:
        sname = next((s for s in wb.sheetnames if _is_auto_delete_sheet(s)), None)
        if not sname:
            ws = wb.create_sheet("自動削除設定")
        else:
            ws = wb[sname]

        headers = [
            "自動削除アクション",
            "対象説明",
            "自動削除(1=ON/0=OFF)",
            "削除までの最小時間",
            "削除までの最大時間",
            "1回の最大削除件数(0=全件)",
            "時間単位(分/秒/時間)",
        ]
        hdr_fills = ["2C4454", "2C4454", "A61C3C", "0F766E", "0F766E", "0369A1", "B45309"]
        widths = [24, 58, 22, 18, 18, 24, 20]
        thin = Side(style="thin", color="CBD5E1")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for idx, (h, fill_hex, w) in enumerate(zip(headers, hdr_fills, widths), start=1):
            c = ws.cell(row=1, column=idx, value=h)
            c.fill = PatternFill("solid", fgColor=fill_hex)
            c.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border
            ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = w
        ws.row_dimensions[1].height = 30

        rows_payload = [
            (
                "固定ポスト自動削除",
                "固定ポスト（基本・各テーマシート）投稿後の自動削除（※Museでは左ペインThreads直接削除・トークン消費0）",
                fixed_rule,
            ),
            (
                "AIポスト自動削除",
                "AIポスト投稿後の自動削除（1=ONで左ペインThreadsから直接削除・Museトークン消費0）",
                ai_rule,
            ),
        ]
        for r_idx, (act, desc, rule) in enumerate(rows_payload, start=2):
            en = bool(rule.get("enabled", False))
            lo = max(1, float(rule.get("min_time", 30) or 30))
            hi = max(lo, float(rule.get("max_time", 60) or 60))
            cnt = max(0, int(rule.get("max_count_per_run", 0) or 0))
            unit = _normalize_del_unit(rule.get("unit", "分"))
            vals = [
                act,
                desc,
                1 if en else 0,
                int(lo) if lo == int(lo) else lo,
                int(hi) if hi == int(hi) else hi,
                cnt,
                unit,
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=v)
                cell.border = border
                if c_idx == 1:
                    cell.fill = PatternFill("solid", fgColor="F1F5F9")
                    cell.font = Font(name="Meiryo UI", size=10, bold=True, color="0F172A")
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                elif c_idx == 2:
                    cell.fill = PatternFill("solid", fgColor="FFFFFF")
                    cell.font = Font(name="Meiryo UI", size=9, color="334155")
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                elif c_idx == 3:
                    cell.fill = PatternFill("solid", fgColor="DCFCE7" if en else "FEE2E2")
                    cell.font = Font(name="Meiryo UI", size=10, bold=True, color="166534" if en else "991B1B")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx in (4, 5, 6):
                    cell.fill = PatternFill("solid", fgColor="F0FDFA")
                    cell.font = Font(name="Meiryo UI", size=10, bold=True, color="0F766E")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.fill = PatternFill("solid", fgColor="FEF3C7")
                    cell.font = Font(name="Meiryo UI", size=10, bold=True, color="92400E")
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[r_idx].height = 34

        wb.save(xlsx_path)
        return True
    finally:
        wb.close()


def parse_delete_delay_to_sec(
    row_delete_after: str = "",
    rule: Optional[Dict[str, Any]] = None,
) -> Tuple[bool, int, int]:
    """
    個別行の『削除時間』または『自動削除設定』ルールから
    (削除対象か, ランダム待機秒数, 1回の最大削除件数) を返す。
    """
    raw = unicodedata.normalize("NFKC", str(row_delete_after or "")).strip()
    if raw:
        low = raw.lower()
        if low in {"0", "off", "false", "なし", "削除しない", "-"}:
            return False, 0, 0
        lo, hi = _parse_interval_to_sec(raw)
        if lo and hi:
            return True, random.randint(max(10, lo), max(lo, hi)), 0

    if isinstance(rule, dict) and rule.get("enabled"):
        unit = _normalize_del_unit(rule.get("unit", "分"))
        mult = 1 if unit == "秒" else (3600 if unit == "時間" else 60)
        lo_num = max(1.0, float(rule.get("min_time", 30) or 30))
        hi_num = max(lo_num, float(rule.get("max_time", 60) or 60))
        lo_sec = max(10, int(lo_num * mult))
        hi_sec = max(lo_sec, int(hi_num * mult))
        max_cnt = max(0, int(rule.get("max_count_per_run", 0) or 0))
        return True, random.randint(lo_sec, hi_sec), max_cnt

    return False, 0, 0


def load_muse_sheet_settings(base_dir: str, account_id: str) -> Dict[str, Any]:
    """
    <account_id>.xlsx の『Muse設定』シート（存在する場合）から
    アカウント別のON/OFF・ループ・NG語句・プロンプト等の設定を読み込む。
    """
    out: Dict[str, Any] = {"found_sheet": False}
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path:
        return out
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    try:
        sname = next((s for s in wb.sheetnames if _is_muse_settings_sheet(s)), None)
        if not sname:
            return out
        out["found_sheet"] = True
        ws = wb[sname]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    for r in rows[1:]:
        if not r or not r[0]:
            continue
        key = _norm(r[0])
        toggle = _parse_toggle_cell(r[1]) if len(r) > 1 else None
        val_str = str(r[2] if len(r) > 2 and r[2] is not None else "").strip()

        if "アカウント有効" in key or "muse有効" in key or key == "有効/無効":
            if toggle is not None:
                out["account_enabled"] = toggle
        elif "muse自動送信" in key or "自動送信" in key:
            if toggle is not None:
                out["muse_dispatch_enabled"] = toggle
            lo, hi = _parse_interval_to_sec(val_str)
            if lo and hi:
                out["interval_min_sec"] = lo
                out["interval_max_sec"] = hi
        elif "無限ループ" in key or "ループ" in key:
            if toggle is not None:
                out["auto_loop"] = toggle
        elif "新規チャット" in key:
            if toggle is not None:
                out["new_chat_enabled"] = toggle
            m = re.search(r"\d+", unicodedata.normalize("NFKC", val_str))
            if m:
                out["new_chat_every_n"] = int(m.group(0))
        elif "ai専用ウィンドウ" in key:
            if toggle is not None:
                out["use_ai_window"] = toggle
        elif "追加ng語句" in key or "アカウント別ng" in key:
            if toggle is True and val_str:
                phrases = [p.strip() for p in re.split(r"[,、\n]+", val_str) if p.strip()]
                out["extra_ng_phrases"] = phrases
        elif "ng語句" in key:
            if toggle is not None:
                out["ai_ng_filter_enabled"] = toggle
        elif "スキップ" in key or "再試行" in key:
            if toggle is not None:
                out["skip_retry_enabled"] = toggle
        elif "自動削除" in key:
            if toggle is not None:
                out["auto_delete_enabled"] = toggle
        elif "プロキシ" in key or "proxy" in key:
            if toggle is not False and val_str:
                out["proxy"] = val_str
        elif ("muse" in key and "url" in key) or key == "museurl":
            if toggle is not False and val_str and val_str.startswith(("http://", "https://")):
                out["muse_url"] = val_str
        elif "プロンプト" in key:
            if toggle is not False and val_str and "{text}" in val_str:
                out["prompt_template"] = val_str
    return out


def _write_muse_settings_sheet(ws, proxy: str = "", muse_url: str = "") -> None:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    headers = ["設定項目", "ON/OFF", "設定値", "説明・Muse向けメモ"]
    widths = [26, 14, 42, 62]
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ci, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=1, column=ci, value=h)
        c.fill = PatternFill("solid", fgColor="4C1D95")
        c.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w
    ws.row_dimensions[1].height = 28

    clean_px = str(proxy or "").strip()
    clean_url = str(muse_url or "").strip()
    default_rows = [
        ("Museアカウント有効", "ON", "", "ON: このアカウントのMuseペインを起動 / OFF: 起動対象から除外"),
        ("Muse自動送信", "ON", "60〜180分", "ON/OFFでこのアカウントのMuse自動送信を制御（既定の待機間隔）"),
        ("無限ループ投稿", "ON", "1", "ON: 全件投稿後に自動で未投稿へ戻して無限ループ / OFF: 1周で停止"),
        ("省トークン新規チャット切替", "ON", "1", "ON: 設定件数ごとに新規チャットを開いてMuseトークン消費を最小化 (1=毎回新規)"),
        ("AI専用ウィンドウ連携", "ON", "ai_window_first", "ON: Duck.ai等の別ウィンドウで本文生成→Museへ極短送信 / OFF: API優先"),
        ("AI出力NG語句フィルタ", "ON", "Muse設定AI出力NG語句シート参照", "ON: Muse送信前にPC側でNG語句をブロック（Museトークン消費0。語句一覧は『Muse設定AI出力NG語句』シート）"),
        ("スキップ・再試行制御", "ON", "再試行0回 / 連続3回で休止", "ON: エラー時にスキップ＆連続エラー保護（再試行0回で追加トークン0）"),
        ("左ペイン自動削除", "OFF", "自動削除設定シート参照", "ON: 左ペインThreads画面から直接削除（Museトークン消費0。詳細時間は自動削除設定シート）"),
        ("追加NG語句 (アカウント別)", "OFF", "", "ON時、カンマ区切りで記入した語句をこのアカウント専用NG語句へ追加"),
        ("プロキシ (任意)", "ON", clean_px, "ONかつ設定値入力時にそのプロキシで接続（空欄=直結 / 例: http://user:pass@ip:port / ip:port:user:pass）"),
        ("Muse URL (空欄=既定)", "ON" if clean_url else "OFF", clean_url, "ON時、設定値のMuse URLを使用（空欄時はmuse_config.jsonの既定URLを使用）"),
        ("Muse送信プロンプト", "ON", "以下の文章を一切改変せず、そのままThreadsに投稿してください。\n\n{text}", "Museへ渡す極短プロンプト（{text}が投稿本文に置換されます）"),
    ]
    for ri, (k, onoff, val, memo) in enumerate(default_rows, start=2):
        is_on = onoff == "ON"
        for ci, cell_val in enumerate((k, onoff, val, memo), start=1):
            cell = ws.cell(row=ri, column=ci, value=cell_val)
            cell.border = border
            if ci == 1:
                cell.fill = PatternFill("solid", fgColor="F5F3FF")
                cell.font = Font(name="Meiryo UI", size=10, bold=True, color="312E81")
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif ci == 2:
                cell.fill = PatternFill("solid", fgColor="DCFCE7" if is_on else "FEE2E2")
                cell.font = Font(name="Meiryo UI", size=10, bold=True, color="166534" if is_on else "991B1B")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif ci == 3:
                cell.fill = PatternFill("solid", fgColor="FFFFFF")
                cell.font = Font(name="Meiryo UI", size=10, color="0F172A")
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                cell.fill = PatternFill("solid", fgColor="F8FAFC")
                cell.font = Font(name="Meiryo UI", size=9, color="475569")
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[ri].height = 36 if "\n" in val else 28
    ws.freeze_panes = "A2"


def _write_muse_basic_sheet(ws) -> None:
    """Muse専用の固定ポストシート『Muse設定基本』を整形作成する（既存ツールの『基本』と完全分離）"""
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="CBD5E1")
    hdr_thin = Side(style="thin", color="312E81")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=hdr_thin, right=hdr_thin, top=hdr_thin, bottom=hdr_thin)

    meta_hdrs = ["実行時間", "曜日", "ポスト間隔", "投稿モード", "有効/無効", "メモ"]
    meta_vals = [
        "0:00-0:00",
        "毎日",
        "60〜180分",
        "0: 上から順",
        "有効",
        "【Muse専用】固定ポストシート（既存ツールの『基本』とは完全分離。下の表にMuse用投稿文を記入）",
    ]
    for ci, (h, v) in enumerate(zip(meta_hdrs, meta_vals), start=1):
        c1 = ws.cell(row=1, column=ci, value=h)
        c1.fill = PatternFill("solid", fgColor="4C1D95")
        c1.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        c1.alignment = Alignment(horizontal="center", vertical="center")
        c1.border = hdr_border

        c2 = ws.cell(row=2, column=ci, value=v)
        c2.fill = PatternFill("solid", fgColor="DCFCE7" if ci == 5 else "EDE9FE")
        c2.font = Font(name="Meiryo UI", size=10, bold=True, color="166534" if ci == 5 else "312E81")
        c2.alignment = Alignment(horizontal="left" if ci == 6 else "center", vertical="center", wrap_text=True)
        c2.border = border
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 34
    ws.row_dimensions[3].height = 12

    post_hdrs = [
        ("ID", 12),
        ("ポスト文章", 56),
        ("投稿時間", 20),
        ("曜日", 16),
        ("削除時間", 18),
        ("コミュニティまたはトピック", 24),
        ("画像ファイルパス", 24),
        ("ステータス", 16),
        ("投稿完了日時", 22),
        ("エラー内容", 28),
    ]
    for ci, (h, w) in enumerate(post_hdrs, start=1):
        c4 = ws.cell(row=4, column=ci, value=h)
        c4.fill = PatternFill("solid", fgColor="5B21B6")
        c4.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        c4.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c4.border = hdr_border
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w
    ws.row_dimensions[4].height = 28

    for r_idx in range(5, 65):
        base_hex = "FFFFFF" if (r_idx % 2 == 1) else "F8FAFC"
        for c_idx in range(1, 11):
            cell = ws.cell(row=r_idx, column=c_idx, value="")
            cell.border = border
            cell.font = Font(name="Meiryo UI", size=10, color="0F172A")
            if c_idx == 1:
                cell.fill = PatternFill("solid", fgColor="F1F5F9")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (3, 4, 5):
                cell.fill = PatternFill("solid", fgColor="F5F3FF")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 8:
                cell.fill = PatternFill("solid", fgColor=base_hex)
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.fill = PatternFill("solid", fgColor=base_hex)
                cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws.row_dimensions[r_idx].height = 24
    ws.freeze_panes = "A5"


def _write_muse_ai_post_sheet(ws) -> None:
    """Muse専用のAIポストシート『Muse設定AIポスト』を整形作成する（既存ツールの『AIポスト』と完全分離）"""
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="CBD5E1")
    hdr_thin = Side(style="thin", color="312E81")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=hdr_thin, right=hdr_thin, top=hdr_thin, bottom=hdr_thin)

    ai_widths = [24, 28, 34, 26, 44]
    for ci, w in enumerate(ai_widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w

    ai_r1 = ["実行時間", "曜日", "ポスト間隔", "有効/無効", "メモ"]
    ai_r2 = [
        "0:00-0:00",
        "毎日",
        "120〜360分",
        "無効",
        "【Muse専用】AIポストシート（既存ツールの『AIポスト』とは完全分離。使うとき「有効」に変更）",
    ]
    for ci, (h, v) in enumerate(zip(ai_r1, ai_r2), start=1):
        c1 = ws.cell(row=1, column=ci, value=h)
        c1.fill = PatternFill("solid", fgColor="432889")
        c1.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        c1.alignment = Alignment(horizontal="center", vertical="center")
        c1.border = hdr_border

        c2 = ws.cell(row=2, column=ci, value=v)
        c2.fill = PatternFill("solid", fgColor="FEE2E2" if ci == 4 else "EDE9FE")
        c2.font = Font(name="Meiryo UI", size=10, bold=True, color="991B1B" if ci == 4 else "4338CA")
        c2.alignment = Alignment(horizontal="left" if ci == 5 else "center", vertical="center", wrap_text=True)
        c2.border = border
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 36

    ai_r3 = [
        "AIエンジン",
        "AIモデル名(空欄=既定モデル自動)",
        "AIフォールバック候補(空欄=自動切替/off=切替なし)",
        "AI専用ウィンドウ連携(1=ON/0=OFF)",
        "AI APIキー / 接続URL",
    ]
    ai_r4 = ["duckai", "", "", "1", ""]
    for ci, (h, v) in enumerate(zip(ai_r3, ai_r4), start=1):
        c3 = ws.cell(row=3, column=ci, value=h)
        c3.fill = PatternFill("solid", fgColor="231F5E")
        c3.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        c3.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c3.border = hdr_border

        c4 = ws.cell(row=4, column=ci, value=v)
        c4.fill = PatternFill("solid", fgColor="FFFFFF")
        c4.font = Font(name="Meiryo UI", size=10, bold=(ci == 1), color="312E81" if ci == 1 else "0F172A")
        c4.alignment = Alignment(horizontal="center", vertical="center")
        c4.border = border
    ws.row_dimensions[3].height = 32
    ws.row_dimensions[4].height = 30

    ws.merge_cells("A5:E5")
    ws.merge_cells("A6:E6")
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
    for r_g in (5, 6):
        ws.row_dimensions[r_g].height = 22
        for ci in range(1, 6):
            cg = ws.cell(row=r_g, column=ci)
            cg.fill = PatternFill("solid", fgColor="FAF9FF")
            cg.font = Font(name="Meiryo UI", size=9, bold=(r_g == 5), color="312E81")
            cg.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            cg.border = border

    ws.merge_cells("B7:C7")
    ws.merge_cells("D7:E7")
    ws.row_dimensions[7].height = 28
    c_tp_l = ws.cell(row=7, column=1, value="コミュニティまたはトピック")
    c_tp_l.fill = PatternFill("solid", fgColor="0F766E")
    c_tp_l.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
    c_tp_l.border = border
    for ci in (2, 3):
        ws.cell(row=7, column=ci).fill = PatternFill("solid", fgColor="F0FDFA")
        ws.cell(row=7, column=ci).border = border
    ws.cell(row=7, column=4, value="Threads投稿時にアカウント名横へ自動設定（複数時は「,」区切りで順番切替／空欄時は設定なし）")
    for ci in (4, 5):
        ws.cell(row=7, column=ci).fill = PatternFill("solid", fgColor="FFFFFF")
        ws.cell(row=7, column=ci).font = Font(name="Meiryo UI", size=9, color="475569")
        ws.cell(row=7, column=ci).border = border

    ws.merge_cells("B8:C8")
    ws.merge_cells("D8:E8")
    ws.row_dimensions[8].height = 26
    ws.cell(row=8, column=1, value="プロンプト項目 (AI送信順)")
    ws.cell(row=8, column=2, value="AIへ送る設定内容 (ここを編集)")
    ws.cell(row=8, column=4, value="各項目の説明")
    for ci in range(1, 6):
        c8 = ws.cell(row=8, column=ci)
        c8.fill = PatternFill("solid", fgColor="312E81")
        c8.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        c8.alignment = Alignment(horizontal="left", vertical="center")
        c8.border = hdr_border

    prompt_rows = [
        ("00 導入文", "以下の設定に従って、Threadsの投稿文を1つ作成してください。", "AIへ最初に伝える導入指示", "FFEDD5", "FFF7ED"),
        ("01 あなたの役割", "Threadsで共感と保存が集まる自然な短文ポストを作成する運用者", "AIに与える役割", "EDE9FE", "F5F3FF"),
        ("02 キャラ設定", "親しみやすく誠実で、現場目線のリアルな体験を分かりやすく伝える発信者", "アカウントの人格・トーン", "E0EAFF", "F5F8FF"),
        ("03 ターゲット層", "日々の悩みや疑問を手軽に解消したいThreadsユーザー", "誰に向けて書くか", "E0F2FE", "F0F9FF"),
        ("04 ポストの目的", "読んだ人が共感・保存・返信したくなる有益な気づきを届けること", "投稿で達成したいゴール", "FAE8FF", "FDF4FF"),
        ("05 アカウント知識DB", "", "アカウント固有の知識・実績・ルールなど（任意）", "CCFBF1", "F0FDFA"),
        ("06 投稿テーマ（切り口）", "・日々の気づき\n・よくある失敗と対策\n・初心者向けの基本ポイント", "箇条書きで複数書くと順番にループします", "E0E7FF", "EEF2FF"),
        ("07 具体的なCTA（行動喚起）", "最後に自然な一言でコメントや保存を促す（押し付けない）", "返信・保存などの誘導", "DCFCE7", "F0FDF4"),
        ("08 口調・文体ルール", "です・ます調をベースに、スマホで読みやすい改行を入れる", "語り口・文体の指定", "FEF3C7", "FFFBEB"),
        ("09 今回のポスト条件・依頼内容", "文字数は150〜320文字程度。冒頭1行目で興味を引くこと。", "文字数や構成の条件", "E0F7FA", "F0FDFF"),
        ("10 ポスト作成指示", "体験談や具体例を1つ交えて、今日から使える視点で書くこと。", "書き方の具体的な指示", "EDE9FE", "F5F3FF"),
        ("11 作成方針（自動選定）", "毎回切り口や書き出しを変え、同じ表現の繰り返しを避けること。", "バリエーション方針", "F3E8FF", "FAF5FF"),
        ("12 NGルール", "過剰な煽り・断定・外部リンク誘導・AIっぽい前置き表現は禁止", "避けたい表現やルール", "FFE4E6", "FFF1F2"),
        ("13 出力ルール", "投稿本文のみを1〜3段落で出力してください。前置き・解説・ハッシュタグは不要です。", "出力形式ルール", "F1F5F9", "F8FAFC"),
    ]
    for idx, (lbl, val, desc, l_hex, m_hex) in enumerate(prompt_rows, start=9):
        ws.merge_cells(f"B{idx}:C{idx}")
        ws.merge_cells(f"D{idx}:E{idx}")
        c_l = ws.cell(row=idx, column=1, value=lbl)
        c_l.fill = PatternFill("solid", fgColor=l_hex)
        c_l.font = Font(name="Meiryo UI", size=10, bold=True, color="0F172A")
        c_l.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c_l.border = border

        ws.cell(row=idx, column=2, value=val)
        for ci in (2, 3):
            cm = ws.cell(row=idx, column=ci)
            cm.fill = PatternFill("solid", fgColor=m_hex)
            cm.font = Font(name="Meiryo UI", size=10, color="0F172A")
            cm.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            cm.border = border

        ws.cell(row=idx, column=4, value=desc)
        for ci in (4, 5):
            cd = ws.cell(row=idx, column=ci)
            cd.fill = PatternFill("solid", fgColor="FFFFFF")
            cd.font = Font(name="Meiryo UI", size=9, color="475569")
            cd.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            cd.border = border
        ws.row_dimensions[idx].height = 46 if "\n" in val else 34

    ws.row_dimensions[23].height = 12
    hist_hdrs = ["ID", "生成されたポスト文章", "使用AIエンジン", "ステータス", "投稿完了日時 / エラー"]
    for ci, h in enumerate(hist_hdrs, start=1):
        ch = ws.cell(row=24, column=ci, value=h)
        ch.fill = PatternFill("solid", fgColor="312E81")
        ch.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        ch.alignment = Alignment(horizontal="center", vertical="center")
        ch.border = hdr_border
    ws.row_dimensions[24].height = 24
    for r_h in range(25, 40):
        for ci in range(1, 6):
            ch = ws.cell(row=r_h, column=ci, value="")
            ch.border = border
            ch.fill = PatternFill("solid", fgColor="F1F5F9" if ci == 1 else ("FFFFFF" if r_h % 2 == 1 else "F8FAFC"))
        ws.row_dimensions[r_h].height = 22
    ws.freeze_panes = "A9"


DEFAULT_APIAI_PROMPT_ROWS: List[Tuple[str, str, str, str, str]] = [
    ("導入文", "以下の内容を確認したうえで、設定されたキャラ・指示に沿った魅力的なスレッズのポストのメッセージを作成してください。", "AIへ渡す全体の導入文（空欄時はスキップ）", "FFEDD5", "FFF7ED"),
    ("あなたの役割", "あなたは読者の悩みや関心に寄り添いながら、分かりやすく魅力的な日本語のThreads(スレッズ)投稿を作成するプロのSNS運用担当です。", "AIにどのような立場で投稿を作成させるかを設定します（空欄時はスキップ）", "EDE9FE", "F5F3FF"),
    ("キャラ設定・発信スタンス", "親しみやすく誠実で、現場目線のリアルな体験を分かりやすく伝える発信者。", "アカウントの人物像・性格・発信スタンスを設定します（空欄時はスキップ）", "E0EAFF", "F5F8FF"),
    ("口調・文体ルール", "丁寧で温かみのある自然な話し言葉（「〜ですよね」「〜してみてください」）。押しつけがましさは出さない。", "語尾や口調・文体のルールを設定します（空欄時はスキップ）", "FEF3C7", "FFFBEB"),
    ("ターゲット層", "日々の暮らしや仕事を少し良くしたいと思っている20〜40代のユーザー。小さな悩みや気づきに共感しやすい層。", "誰に向けて発信するのか（読者の属性・悩み）を設定します（空欄時はスキップ）", "E0F2FE", "F0F9FF"),
    ("ポストの目的", "読者の疑問や不安を和らげ、安心感と信頼を積み重ねながら自然な共感・保存・プロフィール確認につなげること。", "発信によって何を達成したいのかを設定します（空欄時はスキップ）", "FAE8FF", "FDF4FF"),
    ("アカウント知識DB・DB、情報の取り扱いルール", "・初めての方でも不安なく一歩を踏み出せる丁寧な事前サポート\n・事実と異なる誇張や未確認情報は書かない", "投稿作成に使う専門知識・強み・情報の取り扱いルール（空欄時はスキップ）", "CCFBF1", "F0FDFA"),
    ("投稿テーマ・切り口", "・日々の小さな気づき\n・よくある失敗と対策\n・初心者向けの基本ポイント", "箇条書き・カンマ区切りで複数書くと順番にループ（空欄時はスキップ）", "E0E7FF", "EEF2FF"),
    ("Threads向け投稿設計", "1. 共感フック（1〜2行）\n2. 具体的な気づき・視点（2〜3行）\n3. スマホで読みやすい改行で150〜300文字目安", "Threadsならではの構成・改行・冒頭フック設計（空欄時はスキップ）", "DCFCE7", "F0FDF4"),
    ("CTA（行動喚起）", "最後に押し付けにならない自然な一言で共感・保存・コメントを促す。", "返信・保存・プロフィール確認などの誘導指示（空欄時はスキップ）", "E0F7FA", "F0FDFF"),
    ("今回のポスト条件・作成方針（自動選定）", "毎回、書き出しの切り口・具体例・締めくくりの表現を少しずつ変え、同じ表現の繰り返しを避けること。", "今回の作成条件・バリエーション方針（空欄時はスキップ）", "F3E8FF", "FAF5FF"),
    ("NGルール", "・AIらしい前置き（「はい、承知しました」等）は書かない\n・過度な煽り表現や断定表現・外部リンク誘導を避ける", "避けたい表現や禁止事項（空欄時はスキップ）", "FFE4E6", "FFF1F2"),
    ("出力ルール", "前置き・説明・カギ括弧・マークダウン記号は一切付けず、そのままThreadsに投稿できる本文テキストのみを1件分出力してください。", "出力形式ルール（空欄時はスキップ）", "F1F5F9", "F8FAFC"),
]


def _write_apiai_prompt_rows(ws, start_row: int) -> int:
    """APIAIシートへ「▼ APIAI AIへ送るプロンプト設定（14項目）」ブロックを書き込む。戻り値は最終行番号。"""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_thin = Side(style="thin", color="115E59")
    hdr_border = Border(left=hdr_thin, right=hdr_thin, top=hdr_thin, bottom=hdr_thin)

    title_cell = ws.cell(
        row=start_row,
        column=1,
        value="▼ APIAI AIへ送るプロンプト設定（14項目・C列を直接編集 / 06の箇条書きは順番ループ）",
    )
    title_cell.font = Font(name="Meiryo UI", size=10, bold=True, color="0F766E")
    ws.row_dimensions[start_row].height = 24

    hdr_row = start_row + 1
    p_headers = ["プロンプト項目 (AI送信順)", "ON/OFF", "AIへ送る設定内容 (ここを編集)", "各項目の説明"]
    for ci, h in enumerate(p_headers, start=1):
        c = ws.cell(row=hdr_row, column=ci, value=h)
        c.fill = PatternFill("solid", fgColor="115E59")
        c.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center" if ci == 2 else "left", vertical="center", wrap_text=True)
        c.border = hdr_border
    ws.row_dimensions[hdr_row].height = 26

    cur_row = hdr_row
    for lbl, val, desc, l_hex, m_hex in DEFAULT_APIAI_PROMPT_ROWS:
        cur_row += 1
        c1 = ws.cell(row=cur_row, column=1, value=lbl)
        c1.fill = PatternFill("solid", fgColor=l_hex)
        c1.font = Font(name="Meiryo UI", size=10, bold=True, color="0F172A")
        c1.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c1.border = border

        c2 = ws.cell(row=cur_row, column=2, value="ON")
        c2.fill = PatternFill("solid", fgColor="DCFCE7")
        c2.font = Font(name="Meiryo UI", size=10, bold=True, color="166534")
        c2.alignment = Alignment(horizontal="center", vertical="center")
        c2.border = border

        c3 = ws.cell(row=cur_row, column=3, value=val)
        c3.fill = PatternFill("solid", fgColor=m_hex)
        c3.font = Font(name="Meiryo UI", size=10, color="0F172A")
        c3.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c3.border = border

        c4 = ws.cell(row=cur_row, column=4, value=desc)
        c4.fill = PatternFill("solid", fgColor="FFFFFF")
        c4.font = Font(name="Meiryo UI", size=9, color="475569")
        c4.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c4.border = border

        ws.row_dimensions[cur_row].height = 46 if "\n" in val else 32
    return cur_row


def _ensure_apiai_prompt_section(ws) -> bool:
    """既存のAPIAIシートに14項目プロンプト表が無い場合のみ、履歴の上へ非破壊で挿入する"""
    has_prompt = False
    hist_start_row = None
    for r in range(1, ws.max_row + 1):
        c1 = str(ws.cell(row=r, column=1).value or "").strip()
        if "プロンプト項目" in c1:
            has_prompt = True
            break
        if hist_start_row is None and (
            ("公式api投稿履歴" in _norm(c1)) or (_norm(c1) == "投稿日時")
        ):
            hist_start_row = r
    if has_prompt:
        return False

    block_rows = len(DEFAULT_APIAI_PROMPT_ROWS) + 3  # タイトル + ヘッダー + 14項目 + 空行1
    if hist_start_row is not None:
        ws.insert_rows(hist_start_row, amount=block_rows)
        _write_apiai_prompt_rows(ws, start_row=hist_start_row)
    else:
        start_r = max(19, ws.max_row + 2)
        _write_apiai_prompt_rows(ws, start_row=start_r)
    return True


def _is_detection_settings_sheet(sheet_name: str) -> bool:
    n = _norm(sheet_name)
    return n in {
        "検知・ログアウト対策設定",
        "検知・ログアウト対策",
        "検知対策設定",
        "検知ログアウト対策",
    } or n.startswith("検知・ログアウト対策") or n.startswith("検知ログアウト対策")


def _is_retry_skip_settings_sheet(sheet_name: str) -> bool:
    n = _norm(sheet_name)
    return n in {
        "スキップ・再試行設定",
        "スキップ・再試行",
        "スキップ再試行設定",
        "再試行設定",
    } or n.startswith("スキップ・再試行") or n.startswith("スキップ再試行")


def _reorder_common_sheets_left(wb) -> bool:
    """
    共通・保護設定シート（自動削除設定 / 検知・ログアウト対策設定 / スキップ・再試行設定）を
    Excelタブの一番左へ並べる（他のシートの相対順序は一切変えない）。
    """
    sheets = list(wb._sheets)
    auto_del = [s for s in sheets if _is_auto_delete_sheet(s.title)]
    detect = [s for s in sheets if _is_detection_settings_sheet(s.title) and s not in auto_del]
    retry = [s for s in sheets if _is_retry_skip_settings_sheet(s.title) and s not in auto_del and s not in detect]
    front = auto_del + detect + retry
    if not front:
        return False
    front_set = set(front)
    rest = [s for s in sheets if s not in front_set]
    new_order = front + rest
    if [s.title for s in new_order] == [s.title for s in sheets]:
        return False
    wb._sheets = new_order
    return True


def _write_apiai_sheet(
    ws,
    enabled: bool = False,
    access_token: str = "",
    user_id: str = "",
    app_id: str = "",
    app_secret: str = "",
) -> None:
    """
    Threads公式API × AI自動生成・自動投稿・自動削除の専用シート『APIAI』を作成。
    『Muse設定AIポスト』と完全同一の横5列デザイン（上部スケジュール・AIエンジン・Threads公式API認証バー・
    トピック・14項目パステルプロンプト表・下部投稿履歴）で統一。
    """
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="CBD5E1")
    hdr_thin = Side(style="thin", color="312E81")
    dashed = Side(style="dashed", color="94A3B8")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=hdr_thin, right=hdr_thin, top=hdr_thin, bottom=hdr_thin)
    guide_border = Border(left=dashed, right=dashed, top=dashed, bottom=dashed)

    ai_widths = [24, 28, 38, 26, 22, 34, 20, 20]
    for ci, w in enumerate(ai_widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w

    # Row 1-2: スケジュール・有効/無効・メモ（Muse設定AIポスト完全準拠）
    ai_r1 = ["実行時間", "曜日", "ポスト間隔", "有効/無効", "メモ"]
    ai_r2 = [
        "0:00-0:00",
        "毎日",
        "120〜360分",
        "有効" if enabled else "無効",
        "【APIAI公式API専用】Threads公式APIへ直接投稿（承認不要・Museトークン0・ブラウザ不要。使うとき「有効」に変更）",
    ]
    for ci, (h, v) in enumerate(zip(ai_r1, ai_r2), start=1):
        c1 = ws.cell(row=1, column=ci, value=h)
        c1.fill = PatternFill("solid", fgColor="432889")
        c1.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        c1.alignment = Alignment(horizontal="center", vertical="center")
        c1.border = hdr_border

        c2 = ws.cell(row=2, column=ci, value=v)
        if ci == 4:
            c2.fill = PatternFill("solid", fgColor="DCFCE7" if enabled else "FEE2E2")
            c2.font = Font(name="Meiryo UI", size=10, bold=True, color="166534" if enabled else "991B1B")
        else:
            c2.fill = PatternFill("solid", fgColor="EDE9FE")
            c2.font = Font(name="Meiryo UI", size=10, bold=True, color="4338CA")
        c2.alignment = Alignment(horizontal="left" if ci == 5 else "center", vertical="center", wrap_text=True)
        c2.border = border
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 36

    # Row 3-4: AIエンジン設定バー（Muse設定AIポスト完全準拠）
    ai_r3 = [
        "AIエンジン",
        "AIモデル名(空欄=既定モデル自動)",
        "AIフォールバック候補(空欄=自動切替/off=切替なし)",
        "AI専用ウィンドウ連携(1=ON/0=OFF)",
        "AI APIキー / 接続URL",
    ]
    ai_r4 = ["duckai", "", "", "1", ""]
    for ci, (h, v) in enumerate(zip(ai_r3, ai_r4), start=1):
        c3 = ws.cell(row=3, column=ci, value=h)
        c3.fill = PatternFill("solid", fgColor="231F5E")
        c3.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        c3.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c3.border = hdr_border

        c4 = ws.cell(row=4, column=ci, value=v)
        c4.fill = PatternFill("solid", fgColor="FFFFFF")
        c4.font = Font(name="Meiryo UI", size=10, bold=(ci == 1), color="312E81" if ci == 1 else "0F172A")
        c4.alignment = Alignment(horizontal="center", vertical="center")
        c4.border = border
    ws.row_dimensions[3].height = 32
    ws.row_dimensions[4].height = 30

    # Row 5-6: AIエンジン案内ガイド帯
    ws.merge_cells("A5:E5")
    ws.merge_cells("A6:E6")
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
    for r_g in (5, 6):
        ws.row_dimensions[r_g].height = 22
        for ci in range(1, 6):
            cg = ws.cell(row=r_g, column=ci)
            cg.fill = PatternFill("solid", fgColor="FAF9FF")
            cg.font = Font(name="Meiryo UI", size=9, bold=(r_g == 5), color="312E81")
            cg.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            cg.border = guide_border

    # Row 7-8: Threads公式API 認証情報バー（APIAI専用・1行にスッキリ集約）
    api_r7 = [
        "Threadsアクセストークン (長期60日)",
        "ThreadsユーザーID (空欄=自動取得)",
        "Threads App Secret (長期変換用・任意)",
        "長期トークン自動更新日数 (既定30日)",
        "API自動削除(1=ON/0=OFF) / 投稿ソース",
    ]
    api_r8 = [
        str(access_token or "").strip(),
        str(user_id or "").strip(),
        str(app_secret or "").strip(),
        "30",
        "0 / AIのみ",
    ]
    for ci, (h, v) in enumerate(zip(api_r7, api_r8), start=1):
        c7 = ws.cell(row=7, column=ci, value=h)
        c7.fill = PatternFill("solid", fgColor="0F766E")
        c7.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        c7.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c7.border = border

        c8 = ws.cell(row=8, column=ci, value=v)
        c8.fill = PatternFill("solid", fgColor="F0FDFA")
        c8.font = Font(name="Meiryo UI", size=10, bold=(ci in (1, 4)), color="0F172A")
        c8.alignment = Alignment(horizontal="center" if ci in (2, 4, 5) else "left", vertical="center", wrap_text=True)
        c8.border = border
    ws.row_dimensions[7].height = 30
    ws.row_dimensions[8].height = 28

    # Row 9: コミュニティまたはトピック
    ws.merge_cells("B9:C9")
    ws.merge_cells("D9:E9")
    ws.row_dimensions[9].height = 28
    c_tp_l = ws.cell(row=9, column=1, value="コミュニティまたはトピック")
    c_tp_l.fill = PatternFill("solid", fgColor="0F766E")
    c_tp_l.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
    c_tp_l.alignment = Alignment(horizontal="left", vertical="center")
    c_tp_l.border = border
    for ci in (2, 3):
        ctv = ws.cell(row=9, column=ci)
        ctv.fill = PatternFill("solid", fgColor="F0FDFA")
        ctv.font = Font(name="Meiryo UI", size=10, color="0F172A")
        ctv.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ctv.border = border
    ws.cell(row=9, column=4, value="Threads投稿時にアカウント名横へ自動設定（複数時は「,」区切りで順番切替／空欄時は設定なし）")
    for ci in (4, 5):
        ctd = ws.cell(row=9, column=ci)
        ctd.fill = PatternFill("solid", fgColor="FFFFFF")
        ctd.font = Font(name="Meiryo UI", size=9, color="475569")
        ctd.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ctd.border = border

    # Row 10: プロンプト項目ヘッダー
    ws.merge_cells("B10:C10")
    ws.merge_cells("D10:E10")
    ws.row_dimensions[10].height = 26
    ws.cell(row=10, column=1, value="プロンプト項目 (AI送信順)")
    ws.cell(row=10, column=2, value="AIへ送る設定内容 (ここを編集)")
    ws.cell(row=10, column=4, value="各項目の説明")
    for ci in range(1, 6):
        c10 = ws.cell(row=10, column=ci)
        c10.fill = PatternFill("solid", fgColor="312E81")
        c10.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        c10.alignment = Alignment(horizontal="left", vertical="center")
        c10.border = hdr_border

    # Row 11-24: 14項目パステルプロンプト設定（Muse設定AIポスト完全準拠）
    for idx, (lbl, val, desc, l_hex, m_hex) in enumerate(DEFAULT_APIAI_PROMPT_ROWS, start=11):
        ws.merge_cells(f"B{idx}:C{idx}")
        ws.merge_cells(f"D{idx}:E{idx}")
        c_l = ws.cell(row=idx, column=1, value=lbl)
        c_l.fill = PatternFill("solid", fgColor=l_hex)
        c_l.font = Font(name="Meiryo UI", size=10, bold=True, color="0F172A")
        c_l.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c_l.border = border

        ws.cell(row=idx, column=2, value=val)
        for ci in (2, 3):
            cm = ws.cell(row=idx, column=ci)
            cm.fill = PatternFill("solid", fgColor=m_hex)
            cm.font = Font(name="Meiryo UI", size=10, color="0F172A")
            cm.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            cm.border = border

        ws.cell(row=idx, column=4, value=desc)
        for ci in (4, 5):
            cd = ws.cell(row=idx, column=ci)
            cd.fill = PatternFill("solid", fgColor="FFFFFF")
            cd.font = Font(name="Meiryo UI", size=9, color="475569")
            cd.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            cd.border = border
        ws.row_dimensions[idx].height = 46 if "\n" in val else 34

    ws.freeze_panes = "A11"


def _write_apilog_sheet(ws) -> None:
    """APIAI出力NG語句の横に配置する『APIlog』シート（8列: 選択テーマ・削除予定時刻・削除完了時刻付き）を作成"""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A2"
    ws.sheet_properties.tabColor = "312E81"
    for col, w in [("A", 14), ("B", 28), ("C", 52), ("D", 28), ("E", 16), ("F", 38), ("G", 20), ("H", 20)]:
        ws.column_dimensions[col].width = w

    thin = Side(style="thin", color="CBD5E1")
    hdr_thin = Side(style="thin", color="1E1B4B")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_border = Border(left=hdr_thin, right=hdr_thin, top=hdr_thin, bottom=hdr_thin)

    hist_hdrs = [
        "ID",
        "選択テーマ",
        "生成されたポスト文章",
        "Threads投稿ID / AIエンジン",
        "ステータス",
        "投稿完了日時 / パーマリンク",
        "削除予定時刻",
        "削除完了時刻",
    ]
    for ci, h in enumerate(hist_hdrs, start=1):
        ch = ws.cell(row=1, column=ci, value=h)
        ch.fill = PatternFill("solid", fgColor="312E81")
        ch.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
        ch.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ch.border = hdr_border
    ws.row_dimensions[1].height = 28

    for r_h in range(2, 22):
        for ci in range(1, 9):
            ch = ws.cell(row=r_h, column=ci, value="")
            ch.border = border
            ch.fill = PatternFill("solid", fgColor="F1F5F9" if ci == 1 else ("FFFFFF" if r_h % 2 == 0 else "F8FAFC"))
            ch.alignment = Alignment(horizontal="center" if ci in (1, 4, 5, 7, 8) else "left", vertical="center", wrap_text=True)
        ws.row_dimensions[r_h].height = 24


def _build_apiai_prompt_bundle(
    prompt_items: List[Tuple[str, str]],
    account_id: str,
    base_dir: str,
) -> Tuple[str, str, Optional[Dict[str, Any]]]:
    """
    APIAIのプロンプト配列から (full_prompt, compact_prompt, theme_step) を組み立てる。
    - 内容が入力されている項目のみを対象にし、未入力(空欄)はスキップする
    - 採用された項目だけに連番 `1.【タイトル】` を付与し、項目間を3行改行 (`\\n\\n\\n\\n`) で区切る
    """
    if not prompt_items:
        return "", "", None
    full_parts: List[str] = []
    compact_parts: List[str] = []
    selected_theme_step: Optional[Dict[str, Any]] = None
    priority_labels = ("キャラ", "ターゲット", "知識", "テーマ", "条件", "口調", "cta", "ng", "出力", "設計")
    seq = 0
    for label, val in prompt_items:
        v_raw = str(val or "").strip()
        if not v_raw:
            continue
        clean_title = re.sub(r"^\d+[\s.．、・:：\-]+", "", str(label or "").strip()).strip()
        if not clean_title:
            continue
        if ("テーマ" in clean_title or "切り口" in clean_title) and selected_theme_step is None:
            v_use, step_info = _select_ai_theme_step(
                f"apiai_{account_id}",
                v_raw,
                base_dir=base_dir,
                muse_isolated=True,
            )
            if step_info is not None:
                selected_theme_step = step_info
        else:
            v_use = v_raw
        seq += 1
        full_parts.append(f"{seq}.【{clean_title}】\n{v_use}")
        if any(k in _norm(clean_title) for k in priority_labels):
            compact_parts.append(f"{seq}.【{clean_title}】\n{v_use}")
    full_prompt = "\n\n\n\n".join(full_parts).strip()
    compact_prompt = "\n\n\n\n".join(compact_parts).strip() or full_prompt
    return full_prompt, compact_prompt, selected_theme_step


def load_apiai_sheet_settings(base_dir: str, account_id: str) -> Dict[str, Any]:
    """
    <account_id>.xlsx の『APIAI』シートから Threads公式API × AI生成設定を読み込む。
    新横型レイアウト（Muse設定AIポスト準拠）と旧縦型レイアウトの両方に完全互換対応。
    """
    out: Dict[str, Any] = {
        "found_sheet": False,
        "xlsx_path": "",
        "enabled": False,
        "access_token": "",
        "user_id": "",
        "app_id": "",
        "app_secret": "",
        "auto_refresh_token": True,
        "refresh_interval_days": 30,
        "post_source": "ai_only",  # "ai_first" | "fixed_first" | "ai_only"
        "ai_engine": "duckai",
        "ai_model": "",
        "ai_fallback": "",
        "ai_api_key_or_url": "",
        "use_ai_window": True,
        "ai_retry_count": 2,
        "interval_min_sec": 7200,
        "interval_max_sec": 21600,
        "interval_text": "120〜360分",
        "auto_loop": True,
        "ai_ng_filter_enabled": True,
        "auto_delete_enabled": False,
        "time_slot": "0:00-0:00",
        "weekdays": "毎日",
        "chosen_topic": "",
        "custom_prompt": "",
        "full_prompt": "",
        "compact_prompt": "",
        "theme_step": None,
    }
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path or not os.path.exists(xlsx_path):
        return out
    out["xlsx_path"] = xlsx_path
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    prompt_sheet_rows: List[Tuple[Any, ...]] = []
    try:
        sname = next((s for s in wb.sheetnames if _norm(s) == "アカウント設定"), None)
        if not sname:
            sname = next((s for s in wb.sheetnames if _is_apiai_sheet(s)), None)
        if not sname:
            return out
        out["found_sheet"] = True
        ws = wb[sname]
        rows = list(ws.iter_rows(values_only=True))
        psname = next((s for s in wb.sheetnames if _is_apiai_prompt_sheet(s)), None)
        if psname:
            prompt_sheet_rows = list(wb[psname].iter_rows(values_only=True))
    finally:
        wb.close()

    if not rows:
        return out

    first_cell_norm = _norm(rows[0][0] if rows[0] else "")
    is_horizontal_layout = "実行時間" in first_cell_norm

    if is_horizontal_layout:
        # ---- 新レイアウト: Muse設定AIポスト準拠の横5列デザイン ----
        meta = _read_sheet_meta(rows, hdr_idx=2)
        out["enabled"] = bool(meta["enabled"])
        out["time_slot"] = str(meta["time_slot"] or "0:00-0:00")
        out["weekdays"] = str(meta["weekdays"] or "毎日")
        if meta["interval_min_sec"] and meta["interval_max_sec"]:
            out["interval_min_sec"] = meta["interval_min_sec"]
            out["interval_max_sec"] = meta["interval_max_sec"]
        if len(rows) > 1 and rows[1] and len(rows[1]) > 2 and rows[1][2]:
            out["interval_text"] = str(rows[1][2]).strip()

        topic_raw = ""
        prompt_hdr_idx: Optional[int] = None
        hist_start_idx: Optional[int] = None
        lbl_col = 0
        val_col = 1

        for r_idx, r in enumerate(rows):
            if not r:
                continue
            r_join = " ".join(str(c or "") for c in r[:6])
            c0_norm = _norm(r[0] if len(r) > 0 else "")

            # Row 3-4: AIエンジン設定行
            if "aiエンジン" in c0_norm and r_idx + 1 < len(rows):
                vr = rows[r_idx + 1] or ()
                if len(vr) > 0 and vr[0]:
                    out["ai_engine"] = str(vr[0]).strip()
                if len(vr) > 1 and vr[1]:
                    out["ai_model"] = str(vr[1]).strip()
                if len(vr) > 2 and vr[2]:
                    out["ai_fallback"] = str(vr[2]).strip()
                if len(vr) > 3 and vr[3] is not None and str(vr[3]).strip() != "":
                    wv = _parse_toggle_cell(vr[3])
                    if wv is not None:
                        out["use_ai_window"] = bool(wv)
                if len(vr) > 4 and vr[4]:
                    out["ai_api_key_or_url"] = str(vr[4]).strip()
                if len(vr) > 5 and vr[5] is not None and str(vr[5]).strip() != "":
                    raw_rt = unicodedata.normalize("NFKC", str(vr[5]).strip())
                    m_rt = re.search(r"\d+", raw_rt)
                    if m_rt:
                        out["ai_retry_count"] = max(0, int(m_rt.group(0)))
                continue

            # Row 7-8: Threads公式API認証バー
            if ("アクセストークン" in c0_norm or "accesstoken" in c0_norm) and r_idx + 1 < len(rows):
                vr = rows[r_idx + 1] or ()
                if len(vr) > 0 and vr[0]:
                    out["access_token"] = str(vr[0]).strip()
                if len(vr) > 1 and vr[1]:
                    out["user_id"] = str(vr[1]).strip()
                if len(vr) > 2 and vr[2]:
                    out["app_secret"] = str(vr[2]).strip()
                if len(vr) > 3 and vr[3] is not None and str(vr[3]).strip() != "":
                    raw_ref = unicodedata.normalize("NFKC", str(vr[3]).strip())
                    if raw_ref.lower() in {"0", "off", "false", "無効"}:
                        out["auto_refresh_token"] = False
                    else:
                        out["auto_refresh_token"] = True
                        m_ref = re.search(r"\d+", raw_ref)
                        if m_ref:
                            out["refresh_interval_days"] = max(7, min(55, int(m_ref.group(0))))
                if len(vr) > 4 and vr[4] is not None and str(vr[4]).strip() != "":
                    raw_c5 = str(vr[4]).strip()
                    parts_c5 = [p.strip() for p in re.split(r"[/／|｜]", raw_c5) if p.strip()]
                    if parts_c5:
                        del_flag = _parse_toggle_cell(parts_c5[0])
                        if del_flag is not None:
                            out["auto_delete_enabled"] = bool(del_flag)
                    src_token = _norm(parts_c5[1] if len(parts_c5) >= 2 else raw_c5)
                    if "固定" in src_token or "fixed" in src_token:
                        out["post_source"] = "fixed_first"
                    elif "ai優先" in src_token or "aifirst" in src_token:
                        out["post_source"] = "ai_first"
                    elif "aiのみ" in src_token or "aionly" in src_token:
                        out["post_source"] = "ai_only"
                continue

            if ("トピック" in c0_norm or "コミュニティ" in c0_norm) and not any(ex in str(r[0] or "") for ex in ("案内", "ガイド")):
                v_tp = r[1] if len(r) > 1 else None
                if v_tp is None and len(r) > 2:
                    v_tp = r[2]
                vt_s = str(v_tp or "").strip()
                if vt_s and not vt_s.startswith(("Threads投稿時", "※")):
                    topic_raw = vt_s
                continue

            if "プロンプト項目" in r_join and prompt_hdr_idx is None:
                prompt_hdr_idx = r_idx
                for ci, cell_v in enumerate(r[:6]):
                    hs = str(cell_v or "").strip()
                    if "プロンプト項目" in hs:
                        lbl_col = ci
                    elif "設定内容" in hs or "AIへ送る" in hs:
                        val_col = ci
                if val_col == lbl_col:
                    val_col = lbl_col + 1
                continue

            if c0_norm == "id" and len(r) > 1 and ("ポスト" in _norm(r[1]) or "文章" in _norm(r[1]) or "本文" in _norm(r[1])):
                hist_start_idx = r_idx
                break

        topics = [t.strip() for t in re.split(r"[,、]+", topic_raw) if t.strip()]
        out["chosen_topic"] = random.choice(topics) if topics else ""

        prompt_items: List[Tuple[str, str]] = []
        if prompt_sheet_rows:
            for r in prompt_sheet_rows[1:]:
                if not r:
                    continue
                raw_lbl = str(r[0] if len(r) > 0 else "" or "").strip()
                if not raw_lbl or raw_lbl.startswith(("▼", "【", "※")) or _norm(raw_lbl) == "id" or "プロンプト項目" in raw_lbl:
                    continue
                val_txt = str(r[1] if len(r) > 1 and r[1] is not None else "").strip()
                if not val_txt:
                    continue
                clean_lbl = re.sub(r"^[0-9０-９]{1,2}[\s　.．:：\-]+", "", raw_lbl).strip() or raw_lbl
                prompt_items.append((clean_lbl, val_txt))
        elif prompt_hdr_idx is not None:
            end_p = hist_start_idx if hist_start_idx is not None else len(rows)
            for r in rows[prompt_hdr_idx + 1: end_p]:
                if not r:
                    continue
                raw_lbl = str(r[lbl_col] if lbl_col < len(r) else (r[0] if r else "") or "").strip()
                if not raw_lbl or raw_lbl.startswith(("▼", "【", "※")) or _norm(raw_lbl) == "id":
                    continue
                v_raw = r[val_col] if val_col < len(r) else None
                if (v_raw is None or str(v_raw).strip() == "") and (val_col + 1) < len(r):
                    v_raw = r[val_col + 1]
                val_txt = str(v_raw or "").strip()
                if not val_txt:
                    continue
                clean_lbl = re.sub(r"^[0-9０-９]{1,2}[\s　.．:：\-]+", "", raw_lbl).strip() or raw_lbl
                prompt_items.append((clean_lbl, val_txt))

        if prompt_items:
            fp, cp, t_step = _build_apiai_prompt_bundle(prompt_items, account_id=account_id, base_dir=base_dir)
            out["full_prompt"] = fp
            out["compact_prompt"] = cp
            out["theme_step"] = t_step
        return out

    # ---- 旧縦型レイアウト互換パーサ ----
    out["post_source"] = "ai_first"
    out["ai_engine"] = "duckai,gemini,venice,plai,deepai,copilot,pollinations"
    out["interval_min_sec"] = 3600
    out["interval_max_sec"] = 10800
    out["interval_text"] = "60〜180分"
    out["time_slot"] = "08:00-23:00"
    out["weekdays"] = ""

    prompt_hdr_idx = None
    hist_start_idx = None
    prompt_val_col = 2
    prompt_toggle_col: Optional[int] = 1

    for idx_r, r in enumerate(rows[1:], start=1):
        if not r or not r[0]:
            continue
        raw_k = str(r[0]).strip()
        key = _norm(raw_k)
        if "プロンプト項目" in raw_k:
            prompt_hdr_idx = idx_r
            for ci, cell_v in enumerate(r[:6]):
                hs = str(cell_v or "").strip()
                if "設定内容" in hs or "AIへ送る" in hs:
                    prompt_val_col = ci
                elif "ON/OFF" in hs.upper():
                    prompt_toggle_col = ci
            if prompt_val_col == 1:
                prompt_toggle_col = None
            continue
        if ("公式api投稿履歴" in key) or (key == "投稿日時"):
            hist_start_idx = idx_r
            break
        if prompt_hdr_idx is not None or raw_k.startswith("▼"):
            continue

        toggle = _parse_toggle_cell(r[1]) if len(r) > 1 else None
        val_str = str(r[2] if len(r) > 2 and r[2] is not None else "").strip()

        if "api投稿モード" in key or "公式api" in key or key == "apiai有効":
            if toggle is not None:
                out["enabled"] = bool(toggle)
        elif "アクセストークン" in key or "accesstoken" in key or key == "トークン":
            if toggle is not False:
                out["access_token"] = val_str
        elif "ユーザーid" in key or "userid" in key:
            if toggle is not False:
                out["user_id"] = val_str
        elif "アプリid" in key or "appid" in key:
            if toggle is not False:
                out["app_id"] = val_str
        elif "secret" in key or "シークレット" in key:
            if toggle is not False:
                out["app_secret"] = val_str
        elif "トークン自動更新" in key or "リフレッシュ" in key:
            if toggle is not None:
                out["auto_refresh_token"] = bool(toggle)
            m = re.search(r"\d+", unicodedata.normalize("NFKC", val_str))
            if m:
                out["refresh_interval_days"] = max(7, min(55, int(m.group(0))))
        elif "投稿ソース" in key:
            vn = _norm(val_str)
            if "固定" in vn or "fixed" in vn:
                out["post_source"] = "fixed_first"
            elif "aiのみ" in vn or "aionly" in vn:
                out["post_source"] = "ai_only"
            else:
                out["post_source"] = "ai_first"
        elif "ai生成エンジン" in key or "aiエンジン" in key:
            if toggle is not False and val_str:
                out["ai_engine"] = val_str
        elif "ai専用ウィンドウ" in key:
            if toggle is not None:
                out["use_ai_window"] = bool(toggle)
            elif val_str:
                vt = _parse_toggle_cell(val_str)
                if vt is not None:
                    out["use_ai_window"] = bool(vt)
        elif "待機間隔" in key or "投稿間隔" in key:
            if val_str:
                out["interval_text"] = val_str
                lo, hi = _parse_interval_to_sec(val_str)
                if lo and hi:
                    out["interval_min_sec"] = lo
                    out["interval_max_sec"] = hi
        elif "無限ループ" in key or "ループ" in key:
            if toggle is not None:
                out["auto_loop"] = bool(toggle)
        elif "ng語句" in key:
            if toggle is not None:
                out["ai_ng_filter_enabled"] = bool(toggle)
        elif "自動削除" in key:
            if toggle is not None:
                out["auto_delete_enabled"] = bool(toggle)
        elif "実行時間帯" in key or "時間帯" in key:
            out["time_slot"] = val_str if toggle is not False else ""
        elif "実行曜日" in key or "曜日" in key:
            out["weekdays"] = val_str if toggle is not False else ""
        elif "専用テーマ" in key or "プロンプト指示" in key or "自由プロンプト" in key:
            out["custom_prompt"] = val_str if toggle is not False else ""

    if prompt_hdr_idx is not None:
        end_p = hist_start_idx if hist_start_idx is not None else len(rows)
        prompt_items = []
        for r in rows[prompt_hdr_idx + 1: end_p]:
            if not r or not r[0]:
                continue
            raw_lbl = str(r[0]).strip()
            if not raw_lbl or raw_lbl.startswith(("▼", "【", "※")) or _norm(raw_lbl) == "投稿日時":
                break
            if prompt_toggle_col is not None and len(r) > prompt_toggle_col:
                t_val = _parse_toggle_cell(r[prompt_toggle_col])
                if t_val is False:
                    continue
            val_txt = str(r[prompt_val_col] if len(r) > prompt_val_col and r[prompt_val_col] is not None else "").strip()
            if not val_txt:
                continue
            clean_lbl = re.sub(r"^[0-9０-９]{1,2}[\s　.．:：\-]+", "", raw_lbl).strip() or raw_lbl
            prompt_items.append((clean_lbl, val_txt))

        fp, cp, t_step = _build_apiai_prompt_bundle(prompt_items, account_id=account_id, base_dir=base_dir)
        out["full_prompt"] = fp
        out["compact_prompt"] = cp
        out["theme_step"] = t_step

    return out


def save_apiai_settings_to_excel(
    base_dir: str,
    account_id: str,
    updates: Dict[str, Any],
) -> bool:
    """<account_id>.xlsx の『APIAI』シートを作成/更新して設定・トークンを安全保存する（新横型・旧縦型両対応）"""
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path or not os.path.exists(xlsx_path):
        return False
    import openpyxl
    from openpyxl.styles import Font, PatternFill

    wb = openpyxl.load_workbook(xlsx_path)
    try:
        sname = next((s for s in wb.sheetnames if _is_apiai_sheet(s)), None)
        if not sname:
            ws = wb.create_sheet("APIAI")
            _write_apiai_sheet(ws)
        else:
            ws = wb[sname]

        is_horizontal = "実行時間" in _norm(ws.cell(row=1, column=1).value)
        if is_horizontal:
            if "time_slot" in updates:
                ws.cell(row=2, column=1, value=str(updates["time_slot"] or "0:00-0:00").strip())
            if "weekdays" in updates:
                ws.cell(row=2, column=2, value=str(updates["weekdays"] or "毎日").strip())
            if "interval_text" in updates:
                ws.cell(row=2, column=3, value=str(updates["interval_text"] or "120〜360分").strip())
            if "enabled" in updates:
                en = bool(updates["enabled"])
                c_en = ws.cell(row=2, column=4, value="有効" if en else "無効")
                c_en.fill = PatternFill("solid", fgColor="DCFCE7" if en else "FEE2E2")
                c_en.font = Font(name="Meiryo UI", size=10, bold=True, color="166534" if en else "991B1B")

            # Row 4: AIエンジン行
            if "ai_engine" in updates:
                ws.cell(row=4, column=1, value=str(updates["ai_engine"] or "duckai").strip())
            if "ai_model" in updates:
                ws.cell(row=4, column=2, value=str(updates["ai_model"] or "").strip())
            if "ai_fallback" in updates:
                ws.cell(row=4, column=3, value=str(updates["ai_fallback"] or "").strip())
            if "use_ai_window" in updates:
                ws.cell(row=4, column=4, value="1" if updates["use_ai_window"] else "0")
            if "ai_api_key_or_url" in updates:
                ws.cell(row=4, column=5, value=str(updates["ai_api_key_or_url"] or "").strip())
            if "ai_retry_count" in updates:
                ws.cell(row=4, column=3 + 3, value=str(max(0, int(updates["ai_retry_count"] or 0))))

            # Row 8: Threads公式API認証バーを探索して更新
            api_val_row = 8
            for r in range(5, min(ws.max_row, 15) + 1):
                if "アクセストークン" in _norm(ws.cell(row=r, column=1).value):
                    api_val_row = r + 1
                    break
            if "access_token" in updates:
                ws.cell(row=api_val_row, column=1, value=str(updates["access_token"] or "").strip())
            if "user_id" in updates:
                ws.cell(row=api_val_row, column=2, value=str(updates["user_id"] or "").strip())
            if "app_secret" in updates:
                ws.cell(row=api_val_row, column=3, value=str(updates["app_secret"] or "").strip())
            if "auto_refresh_token" in updates or "refresh_interval_days" in updates:
                if updates.get("auto_refresh_token") is False:
                    ws.cell(row=api_val_row, column=4, value="0")
                else:
                    days = int(updates.get("refresh_interval_days") or 30)
                    ws.cell(row=api_val_row, column=4, value=str(max(7, min(55, days))))
            if "auto_delete_enabled" in updates or "post_source" in updates:
                cur_c5 = str(ws.cell(row=api_val_row, column=5).value or "0 / AIのみ").strip()
                parts_c5 = [p.strip() for p in re.split(r"[/／|｜]", cur_c5) if p.strip()]
                cur_del = _parse_toggle_cell(parts_c5[0]) if parts_c5 else False
                cur_src_label = parts_c5[1] if len(parts_c5) >= 2 else "AIのみ"
                new_del = bool(updates["auto_delete_enabled"]) if "auto_delete_enabled" in updates else bool(cur_del)
                src_map = {"ai_first": "AI優先", "fixed_first": "固定優先", "ai_only": "AIのみ"}
                new_src = src_map.get(str(updates.get("post_source") or ""), cur_src_label) if "post_source" in updates else cur_src_label
                ws.cell(row=api_val_row, column=5, value=f"{'1' if new_del else '0'} / {new_src}")

            wb.save(xlsx_path)
            return True

        # ---- 旧縦型レイアウト更新 ----
        _ensure_apiai_prompt_section(ws)

        def _set_toggle_cell(cell, flag: bool) -> None:
            cell.value = "ON" if flag else "OFF"
            cell.fill = PatternFill("solid", fgColor="DCFCE7" if flag else "FEE2E2")
            cell.font = Font(name="Meiryo UI", size=10, bold=True, color="166534" if flag else "991B1B")

        for r in range(2, min(ws.max_row, 25) + 1):
            raw_k = str(ws.cell(row=r, column=1).value or "").strip()
            if not raw_k or raw_k.startswith("▼") or _norm(raw_k) == "投稿日時":
                break
            key = _norm(raw_k)
            if ("api投稿モード" in key or "公式api" in key) and "enabled" in updates:
                _set_toggle_cell(ws.cell(row=r, column=2), bool(updates["enabled"]))
            elif ("アクセストークン" in key or "accesstoken" in key) and "access_token" in updates:
                ws.cell(row=r, column=3, value=str(updates["access_token"] or "").strip())
            elif ("ユーザーid" in key or "userid" in key) and "user_id" in updates:
                ws.cell(row=r, column=3, value=str(updates["user_id"] or "").strip())
            elif ("アプリid" in key or "appid" in key) and "app_id" in updates:
                ws.cell(row=r, column=3, value=str(updates["app_id"] or "").strip())
            elif ("secret" in key or "シークレット" in key) and "app_secret" in updates:
                ws.cell(row=r, column=3, value=str(updates["app_secret"] or "").strip())
            elif ("トークン自動更新" in key or "リフレッシュ" in key) and "auto_refresh_token" in updates:
                _set_toggle_cell(ws.cell(row=r, column=2), bool(updates["auto_refresh_token"]))
            elif "投稿ソース" in key and "post_source" in updates:
                src_map = {"ai_first": "AI優先", "fixed_first": "固定優先", "ai_only": "AIのみ"}
                ws.cell(row=r, column=3, value=src_map.get(str(updates["post_source"]), str(updates["post_source"])))
            elif ("ai生成エンジン" in key or "aiエンジン" in key) and "ai_engine" in updates:
                ws.cell(row=r, column=3, value=str(updates["ai_engine"] or "").strip())
            elif "ai専用ウィンドウ" in key and "use_ai_window" in updates:
                _set_toggle_cell(ws.cell(row=r, column=2), bool(updates["use_ai_window"]))
                ws.cell(row=r, column=3, value="ON" if updates["use_ai_window"] else "OFF")
            elif ("待機間隔" in key or "投稿間隔" in key) and "interval_text" in updates:
                ws.cell(row=r, column=3, value=str(updates["interval_text"] or "").strip())
            elif "自動削除" in key and "auto_delete_enabled" in updates:
                _set_toggle_cell(ws.cell(row=r, column=2), bool(updates["auto_delete_enabled"]))
            elif ("専用テーマ" in key or "プロンプト指示" in key or "自由プロンプト" in key) and "custom_prompt" in updates:
                ws.cell(row=r, column=3, value=str(updates["custom_prompt"] or "").strip())

        wb.save(xlsx_path)
        return True
    finally:
        wb.close()


def _ensure_apilog_sheet_and_migrate(wb):
    """『APIAI出力NG語句』の横に『APIlog』を作成し、旧『APIAI』シート下部の履歴があれば移動して削除する"""
    log_sname = next((s for s in wb.sheetnames if _is_apilog_sheet(s)), None)
    if log_sname:
        ws_log = wb[log_sname]
        if not str(ws_log.cell(row=1, column=1).value or "").strip():
            _write_apilog_sheet(ws_log)
    else:
        ng_idx = next((i for i, s in enumerate(wb.sheetnames) if _is_apiai_ng_sheet(s)), None)
        api_idx = next((i for i, s in enumerate(wb.sheetnames) if _is_apiai_sheet(s)), None)
        insert_idx = (ng_idx + 1) if ng_idx is not None else ((api_idx + 1) if api_idx is not None else len(wb.sheetnames))
        ws_log = wb.create_sheet("APIlog", index=insert_idx)
        _write_apilog_sheet(ws_log)

    api_sname = next((s for s in wb.sheetnames if _is_apiai_sheet(s)), None)
    if api_sname:
        ws_api = wb[api_sname]
        legacy_hdr = None
        layout = "8col"
        for r in range(20, min(ws_api.max_row + 1, 60)):
            v1 = _norm(ws_api.cell(row=r, column=1).value)
            v2 = _norm(ws_api.cell(row=r, column=2).value)
            if v1 == "id" and "テーマ" in v2:
                legacy_hdr = r
                layout = "8col"
                break
            if v1 == "id" and ("ポスト" in v2 or "文章" in v2 or "本文" in v2):
                legacy_hdr = r
                layout = "5col"
                break
            if v1 == "投稿日時" and ("ステータス" in v2 or "状態" in v2):
                legacy_hdr = r
                layout = "6col"
                break

        if legacy_hdr is not None:
            for r in range(legacy_hdr + 1, ws_api.max_row + 1):
                vals = [str(ws_api.cell(row=r, column=c).value or "").strip() for c in range(1, 9)]
                if not any(vals):
                    continue
                target_row = 2
                while target_row <= ws_log.max_row + 1:
                    rvals = [ws_log.cell(row=target_row, column=c).value for c in range(1, 9)]
                    if not any(v is not None and str(v).strip() != "" for v in rvals):
                        break
                    target_row += 1
                next_id = target_row - 1
                if layout == "8col":
                    row_out = [vals[0] or next_id, vals[1], vals[2], vals[3], vals[4], vals[5], vals[6], vals[7]]
                elif layout == "5col":
                    row_out = [vals[0] or next_id, "", vals[1], vals[2], vals[3], vals[4], "", ""]
                else:
                    dt_link = f"{vals[0]} | {vals[5]}" if vals[5] else vals[0]
                    id_eng = f"{vals[2]} ({vals[3]})" if vals[2] and vals[3] else (vals[2] or vals[3])
                    row_out = [next_id, "", vals[4], id_eng, vals[1], dt_link, "", ""]
                for ci, v in enumerate(row_out, start=1):
                    ws_log.cell(row=target_row, column=ci, value=v)

            del_start = legacy_hdr
            while del_start > 24:
                prev_vals = [str(ws_api.cell(row=del_start - 1, column=c).value or "").strip() for c in range(1, 9)]
                joined = "".join(prev_vals).lower()
                if (not any(prev_vals)) or ("履歴" in joined) or ("apilog" in joined) or ("apiログ" in joined):
                    del_start -= 1
                else:
                    break
            for rng in list(ws_api.merged_cells.ranges):
                if rng.min_row >= del_start or rng.max_row >= del_start:
                    try:
                        ws_api.unmerge_cells(str(rng))
                    except Exception:
                        pass
            if ws_api.max_row >= del_start:
                ws_api.delete_rows(del_start, ws_api.max_row - del_start + 1)

    return ws_log


def append_apiai_history_row(
    xlsx_path: str,
    post_text: str,
    media_id: str,
    engine_name: str,
    status: str = "投稿済",
    permalink_or_note: str = "",
    selected_theme: str = "",
    scheduled_delete_at: str = "",
    deleted_at: str = "",
) -> Optional[int]:
    """『APIlog』シート（APIAI出力NG語句の横）に公式API投稿結果・選択テーマ・削除予定/完了時刻を記録する"""
    if not xlsx_path or not os.path.exists(xlsx_path):
        return None
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path)
    try:
        ws_log = _ensure_apilog_sheet_and_migrate(wb)
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        target_row = 2
        max_id = 0
        while target_row <= ws_log.max_row + 1:
            row_vals = [ws_log.cell(row=target_row, column=c).value for c in range(1, 9)]
            if not any(v is not None and str(v).strip() != "" for v in row_vals):
                break
            try:
                raw_id = str(row_vals[0] or "")
                m_id = re.search(r"\d+", raw_id)
                if m_id:
                    max_id = max(max_id, int(m_id.group(0)))
            except Exception:
                pass
            target_row += 1

        next_id = max_id + 1 if max_id > 0 else (target_row - 1)
        id_eng = f"{media_id} ({engine_name or 'api'})" if media_id else str(engine_name or "api")
        dt_link = f"{now_str} | {permalink_or_note}" if permalink_or_note else now_str

        ws_log.cell(row=target_row, column=1, value=next_id)
        ws_log.cell(row=target_row, column=2, value=str(selected_theme or ""))
        ws_log.cell(row=target_row, column=3, value=str(post_text or ""))
        ws_log.cell(row=target_row, column=4, value=id_eng)
        ws_log.cell(row=target_row, column=5, value=status)
        ws_log.cell(row=target_row, column=6, value=dt_link)
        ws_log.cell(row=target_row, column=7, value=str(scheduled_delete_at or ""))
        ws_log.cell(row=target_row, column=8, value=str(deleted_at or ""))
        wb.save(xlsx_path)
        return target_row
    finally:
        wb.close()


def mark_apiai_history_deleted(xlsx_path: str, media_id: str, deleted_at: str = "") -> bool:
    """『APIlog』シートから該当 media_id の行を『投稿済(API削除済)』＋削除完了時刻へ更新する"""
    if not xlsx_path or not os.path.exists(xlsx_path) or not media_id:
        return False
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path)
    try:
        ws_log = _ensure_apilog_sheet_and_migrate(wb)
        target_id = str(media_id).strip()
        done_str = deleted_at or datetime.now().strftime("%Y-%m-%d %H:%M")

        for r in range(ws_log.max_row, 1, -1):
            cid = str(ws_log.cell(row=r, column=4).value or "").strip()
            if cid == target_id or cid.startswith(target_id + " ") or cid.startswith(target_id + "(") or target_id in cid:
                ws_log.cell(row=r, column=5, value="投稿済(API削除済)")
                ws_log.cell(row=r, column=8, value=done_str)
                wb.save(xlsx_path)
                return True
        return False
    finally:
        wb.close()


def ensure_muse_sheet_in_excel(
    base_dir: str,
    account_id: str,
    proxy: str = "",
    muse_url: str = "",
) -> Tuple[bool, str]:
    """
    既存の <account_id>.xlsx へ既存ツールとは完全分離された Muse / APIAI 専用シート群
    『Muse設定』『Muse設定基本』『Muse設定AIポスト』『Muse設定AI出力NG語句』『APIAI』『APIAI出力NG語句』『自動削除設定』を
    非破壊で追加し、共通保護シート（自動削除設定・検知・ログアウト対策設定・スキップ・再試行設定）を左端へ整列する。
    """
    xlsx_path = find_account_posts_excel(base_dir, account_id)
    if not xlsx_path or not os.path.exists(xlsx_path):
        return False, f"{account_id}.xlsx が見つかりません"
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path)
    added: List[str] = []
    need_auto_delete = False
    try:
        if not any(_is_muse_settings_sheet(s) for s in wb.sheetnames):
            ws = wb.create_sheet("Muse設定")
            _write_muse_settings_sheet(ws, proxy=proxy, muse_url=muse_url)
            added.append("Muse設定")

        if not any(_is_muse_basic_sheet(s) for s in wb.sheetnames):
            ws_mb = wb.create_sheet("Muse設定基本")
            _write_muse_basic_sheet(ws_mb)
            added.append("Muse設定基本")

        if not any(_is_muse_ai_post_sheet(s) for s in wb.sheetnames):
            ws_mai = wb.create_sheet("Muse設定AIポスト")
            _write_muse_ai_post_sheet(ws_mai)
            added.append("Muse設定AIポスト")

        if not any(_is_muse_ai_ng_sheet(s) for s in wb.sheetnames):
            ws_mng = wb.create_sheet("Muse設定AI出力NG語句")
            _write_ai_ng_sheet(ws_mng, DEFAULT_AI_NG_ROWS)
            added.append("Muse設定AI出力NG語句")

        apiai_existing = next((s for s in wb.sheetnames if _is_apiai_sheet(s)), None)
        if not apiai_existing:
            ws_apiai = wb.create_sheet("APIAI")
            _write_apiai_sheet(ws_apiai)
            added.append("APIAI")
        else:
            ws_ex = wb[apiai_existing]
            if "実行時間" not in _norm(ws_ex.cell(row=1, column=1).value):
                if _ensure_apiai_prompt_section(ws_ex):
                    added.append("APIAI(14項目プロンプト追記)")

        if not any(_is_apiai_ng_sheet(s) for s in wb.sheetnames):
            ws_ang = wb.create_sheet("APIAI出力NG語句")
            _write_ai_ng_sheet(ws_ang, DEFAULT_AI_NG_ROWS)
            added.append("APIAI出力NG語句")

        if not any(_is_apilog_sheet(s) for s in wb.sheetnames):
            _ensure_apilog_sheet_and_migrate(wb)
            added.append("APIlog")

        need_auto_delete = not any(_is_auto_delete_sheet(s) for s in wb.sheetnames)
        reordered = _reorder_common_sheets_left(wb)
        if added or reordered or need_auto_delete:
            wb.save(xlsx_path)
    finally:
        try:
            wb.close()
        except Exception:
            pass

    if need_auto_delete:
        save_auto_delete_rules_to_excel(
            base_dir,
            account_id,
            DEFAULT_AUTO_DELETE_EXCEL_RULES["fixed"],
            DEFAULT_AUTO_DELETE_EXCEL_RULES["ai"],
        )
        wb2 = openpyxl.load_workbook(xlsx_path)
        try:
            if _reorder_common_sheets_left(wb2):
                wb2.save(xlsx_path)
        finally:
            wb2.close()
        added.append("自動削除設定")

    if added:
        return True, f"追加完了: {', '.join(added)}"
    return True, "既にMuse設定・Muse設定基本・Muse設定AIポスト・Muse設定AI出力NG語句・APIAI・APIAI出力NG語句・自動削除設定シートが存在します"


def create_muse_account_excel(
    base_dir: str,
    account_id: str,
    proxy: str = "",
    muse_url: str = "",
) -> Tuple[bool, str, str]:
    """
    アカウント名から Muse / APIAI 用 <アカウント名>.xlsx を新規作成する
    （『自動削除設定』『Muse設定基本』『Muse設定AIポスト』『Muse設定AI出力NG語句』『Muse設定』『APIAI』『APIAI出力NG語句』構成）。
    既に存在する場合はデータを壊さず不足シートのみ補完する。
    Returns: (created_new, xlsx_path, message)
    """
    clean_id = re.sub(r'[\\/:*?"<>|]+', "_", str(account_id or "").strip().lstrip("@").strip()).strip()
    if not clean_id:
        raise ValueError("アカウント名を入力してください。")

    existing = find_account_posts_excel(base_dir, clean_id)
    if existing and os.path.exists(existing):
        _, msg = ensure_muse_sheet_in_excel(base_dir, clean_id, proxy=proxy, muse_url=muse_url)
        return False, existing, f"既存の {os.path.basename(existing)} を使用 ({msg})"

    import openpyxl

    xlsx_path = os.path.join(base_dir, f"{clean_id}.xlsx")
    wb = openpyxl.Workbook()

    # 1. Muse設定基本（Muse専用の固定ポストシート）
    ws_basic = wb.active
    ws_basic.title = "Muse設定基本"
    _write_muse_basic_sheet(ws_basic)

    # 2. Muse設定AIポスト（Muse専用のAIポストシート）
    ws_ai = wb.create_sheet("Muse設定AIポスト")
    _write_muse_ai_post_sheet(ws_ai)

    # 3. Muse設定AI出力NG語句（Muse専用のNG語句シート）
    ws_ng = wb.create_sheet("Muse設定AI出力NG語句")
    _write_ai_ng_sheet(ws_ng, DEFAULT_AI_NG_ROWS)

    # 4. Muse設定（ON/OFF・プロキシ・Muse URL・プロンプト）
    ws_muse = wb.create_sheet("Muse設定")
    _write_muse_settings_sheet(ws_muse, proxy=proxy, muse_url=muse_url)

    # 5. APIAI（Threads公式API × AI生成・Muse設定AIポスト準拠デザイン）
    ws_apiai = wb.create_sheet("APIAI")
    _write_apiai_sheet(ws_apiai)

    # 6. APIAI出力NG語句（APIAI専用のNG語句シート）
    ws_apiai_ng = wb.create_sheet("APIAI出力NG語句")
    _write_ai_ng_sheet(ws_apiai_ng, DEFAULT_AI_NG_ROWS)

    # 7. APIlog（APIAI出力NG語句の横に配置する公式API投稿・削除ログシート）
    ws_apilog = wb.create_sheet("APIlog")
    _write_apilog_sheet(ws_apilog)

    wb.save(xlsx_path)
    wb.close()

    # 8. 共通『自動削除設定』シートを追加し一番左へ配置
    save_auto_delete_rules_to_excel(
        base_dir,
        clean_id,
        DEFAULT_AUTO_DELETE_EXCEL_RULES["fixed"],
        DEFAULT_AUTO_DELETE_EXCEL_RULES["ai"],
    )
    wb2 = openpyxl.load_workbook(xlsx_path)
    try:
        if _reorder_common_sheets_left(wb2):
            wb2.save(xlsx_path)
    finally:
        wb2.close()
    return True, xlsx_path, f"{clean_id}.xlsx を新規作成しました（自動削除設定 / Muse設定基本 / Muse設定AIポスト / Muse設定AI出力NG語句 / Muse設定 / APIAI / APIAI出力NG語句 / APIlog）"





