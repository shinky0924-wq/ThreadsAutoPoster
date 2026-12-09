# -*- coding: utf-8 -*-
"""
AI ポスト文面ジェネレーター (http_ai_generator.py)
================================================================================
- 標準はブラウザ不要・軽量HTTP（標準ライブラリ urllib のみで動作）
- アカウント設定シート D4『AI専用ウィンドウ連携』が 1(ON) の場合は、
  別プロセスで AI専用ウィンドウ(PySide6 QtWebEngine) を起動し Web系AI にも対応
- フォールバック順（ログイン不要優先7種 → API・その他13種）:
  1. ログイン不要(優先7種): duckai / gemini / venice / plai / deepai / copilot / pollinations
  2. API・その他(13種): groq / gemini / chatgpt / grok / claude / perplexity / deepseek /
                        qwen / mistral / openrouter / ollama / lmstudio / chrome_builtin
- カンマ区切りの複数エンジン・複数モデル指定、設定回数リトライ後の自動次モデル/次エンジン切替、
  13項目プロンプト構成、投稿テーマの自動順番ループ、出力NGワードチェックに対応
"""
import json
import random
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from typing import Callable, Dict, List, Optional, Tuple

from .ai_window_bridge import (
    LOGIN_FREE_WEB_ENGINES,
    WEB_AI_URLS,
    WEB_ONLY_ENGINES,
    generate_via_ai_window,
    is_any_web_backend_available,
)


PROMPT_SECTION_ORDER = [
    "導入文",
    "あなたの役割",
    "キャラ設定・発信スタンス",
    "口調・文体ルール",
    "ターゲット層",
    "ポストの目的",
    "アカウント知識DB・DB、情報の取り扱いルール",
    "投稿テーマ・切り口",
    "Threads向け投稿設計",
    "CTA（行動喚起）",
    "今回のポスト条件・作成方針（自動選定）",
    "NGルール",
    "出力ルール",
]

# ログイン不要（優先7種）
LOGIN_FREE_PRIORITY_ENGINES: List[str] = [
    "duckai",
    "gemini",
    "venice",
    "plai",
    "deepai",
    "copilot",
    "pollinations",
]

# API・その他（13種）
API_AND_OTHER_ENGINES: List[str] = [
    "groq",
    "gemini",
    "chatgpt",
    "grok",
    "claude",
    "perplexity",
    "deepseek",
    "qwen",
    "mistral",
    "openrouter",
    "ollama",
    "lmstudio",
    "chrome_builtin",
]

OPENAI_COMPAT_ENDPOINTS: Dict[str, Tuple[str, str]] = {
    "groq": ("https://api.groq.com/openai/v1/chat/completions", "llama-3.3-70b-versatile"),
    "chatgpt": ("https://api.openai.com/v1/chat/completions", "gpt-4o-mini"),
    "openai": ("https://api.openai.com/v1/chat/completions", "gpt-4o-mini"),
    "openrouter": ("https://openrouter.ai/api/v1/chat/completions", "meta-llama/llama-3.3-70b-instruct:free"),
    "deepseek": ("https://api.deepseek.com/chat/completions", "deepseek-chat"),
    "grok": ("https://api.x.ai/v1/chat/completions", "grok-2-latest"),
    "mistral": ("https://api.mistral.ai/v1/chat/completions", "mistral-small-latest"),
    "perplexity": ("https://api.perplexity.ai/chat/completions", "sonar"),
    "qwen": ("https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions", "qwen-plus"),
}

DEFAULT_MODELS: Dict[str, str] = {
    "gemini": "gemini-2.5-flash",
    "claude": "claude-3-5-haiku-latest",
    "ollama": "qwen2.5:7b",
    "lmstudio": "local-model",
    "pollinations": "openai",
    "duckai": "gpt-4o-mini",
    "venice": "web",
    "plai": "web",
    "deepai": "web",
    "copilot": "web",
    "chrome_builtin": "local",
    **{k: v[1] for k, v in OPENAI_COMPAT_ENDPOINTS.items()},
}

KEYLESS_HTTP_ENGINES = ["duckai", "pollinations"]


def _split_csv(raw: str) -> List[str]:
    if not raw:
        return []
    parts = re.split(r"[,、\n]+", str(raw))
    return [p.strip() for p in parts if p.strip()]


def _parse_provider_map_multi(raw: str) -> Tuple[List[str], Dict[str, List[str]]]:
    """
    "groq:llama-3.3-70b-versatile, groq:llama-3.1-8b-instant, gemini:gemini-2.5-flash"
    と "llama-3.3-70b-versatile, gemini-2.5-flash" の両形式を複数対応で解析する。
    """
    unnamed: List[str] = []
    named: Dict[str, List[str]] = {}
    known_engines = set(DEFAULT_MODELS.keys()) | set(LOGIN_FREE_PRIORITY_ENGINES) | set(API_AND_OTHER_ENGINES) | {"openai"}
    for item in _split_csv(raw):
        if re.match(r"^https?://", item, re.IGNORECASE):
            unnamed.append(item)
            continue
        m = re.match(r"^([a-zA-Z0-9_\-]+)\s*:\s*(.+)$", item)
        if m and m.group(1).lower() in known_engines:
            k = m.group(1).lower()
            named.setdefault(k, []).append(m.group(2).strip())
        else:
            unnamed.append(item)
    return unnamed, named


def _parse_provider_map(raw: str) -> Tuple[List[str], Dict[str, str]]:
    unnamed, named_multi = _parse_provider_map_multi(raw)
    named = {k: v[0] for k, v in named_multi.items() if v}
    return unnamed, named


def _resolve_api_key_for_engine(engine: str, raw_keys: str) -> str:
    eng = engine.lower().strip()
    unnamed, named = _parse_provider_map(raw_keys)
    if eng in named:
        return named[eng]
    if eng == "openai" and "chatgpt" in named:
        return named["chatgpt"]
    if eng == "chatgpt" and "openai" in named:
        return named["openai"]

    # キーのプレフィックスから自動推定
    for k in unnamed:
        if eng == "groq" and k.startswith("gsk_"):
            return k
        if eng == "gemini" and k.startswith("AIza"):
            return k
        if eng in ("chatgpt", "openai") and k.startswith("sk-") and not k.startswith("sk-ant-") and not k.startswith("sk-or-"):
            return k
        if eng == "claude" and k.startswith("sk-ant-"):
            return k
        if eng == "openrouter" and k.startswith("sk-or-"):
            return k
        if eng == "grok" and k.startswith("xai-"):
            return k
        if eng in ("ollama", "lmstudio") and re.match(r"^https?://", k, re.IGNORECASE):
            return k

    # 単一キー指定の場合はそのまま返す
    non_urls = [k for k in unnamed if not re.match(r"^https?://", k, re.IGNORECASE)]
    if len(non_urls) == 1 and eng not in ("ollama", "lmstudio", "duckai", "pollinations") and eng not in WEB_ONLY_ENGINES:
        return non_urls[0]
    return ""


def _resolve_model_for_engine(engine: str, raw_models: str) -> str:
    eng = engine.lower().strip()
    unnamed, named = _parse_provider_map(raw_models)
    if eng in named:
        return named[eng]
    if unnamed:
        return unnamed[0]
    return DEFAULT_MODELS.get(eng, "")


def _resolve_models_for_engine(
    engine: str,
    raw_models: str,
    primary_list: List[str],
) -> List[str]:
    """
    指定エンジンに対して試行すべきモデル一覧を返す（カンマ複数指定対応）。
    - "gemini:gemini-2.5-flash, gemini:gemini-2.0-flash" のようにエンジン名付きならその一覧を順に試行
    - エンジン1種＋モデル複数（例: engine="gemini", model="gemini-2.5-flash, gemini-2.0-flash"）なら全モデルを順に試行
    - エンジン複数＋モデル複数（例: engine="groq, gemini", model="llama-3.3-70b-versatile, gemini-2.5-flash"）なら
      対応位置のモデルを割り当て（フォールバック先エンジンには各エンジンの既定モデルを使用）
    """
    eng = engine.lower().strip()
    unnamed, named_multi = _parse_provider_map_multi(raw_models)
    if eng in named_multi:
        return list(named_multi[eng])
    if eng == "openai" and "chatgpt" in named_multi:
        return list(named_multi["chatgpt"])
    if eng == "chatgpt" and "openai" in named_multi:
        return list(named_multi["openai"])

    if unnamed and eng in primary_list:
        if len(primary_list) == 1:
            return list(unnamed)
        idx = primary_list.index(eng)
        if idx < len(unnamed):
            return [unnamed[idx]]
        return [DEFAULT_MODELS.get(eng, "")]

    return [DEFAULT_MODELS.get(eng, "")]


def build_engine_candidate_chain(
    engine_spec: str,
    fallback_spec: str = "",
) -> List[str]:
    """
    試行するエンジンの優先順リストを構築する。
    1. アカウント設定 A4『AIエンジン』に指定された順番
    2. C4『AIフォールバック候補』が off/none/なし でなければ:
       a) C4 に明示指定されたエンジン
       b) ログイン不要(優先7種): duckai / gemini / venice / plai / deepai / copilot / pollinations
       c) API・その他(13種): groq / gemini / chatgpt / grok / claude / perplexity / deepseek /
                             qwen / mistral / openrouter / ollama / lmstudio / chrome_builtin
    """
    primary_list = [e.lower() for e in _split_csv(engine_spec)] or ["duckai", "gemini", "pollinations"]
    fb_raw = str(fallback_spec or "").strip()
    candidates: List[str] = []

    def _add(name: str) -> None:
        nl = name.lower().strip()
        if nl and nl not in ("off", "none", "なし") and nl not in candidates:
            candidates.append(nl)

    for e in primary_list:
        _add(e)

    if fb_raw.lower() not in ("off", "none", "なし"):
        for e in _split_csv(fb_raw):
            _add(e)
        for e in LOGIN_FREE_PRIORITY_ENGINES:
            _add(e)
        for e in API_AND_OTHER_ENGINES:
            _add(e)

    return candidates


def _can_run_http(engine: str, raw_api_keys: str) -> bool:
    eng = engine.lower().strip()
    if eng in ("duckai", "pollinations"):
        return True
    if eng in ("ollama", "lmstudio"):
        # ローカルURL明示指定があるか、または明示エンジン指定時のみ HTTP 実行
        return True
    if eng in ("gemini", "claude") or eng in OPENAI_COMPAT_ENDPOINTS:
        return bool(_resolve_api_key_for_engine(eng, raw_api_keys))
    return False


_THEME_LETTER_HEADER_RE = re.compile(
    r"^\s*(?:[A-Za-zＡ-Ｚａ-ｚ](?:[.\uFF0E\uFF09\)\uFF1A:\u3001]|(?=\s+\S))|[\[【]\s*[A-Za-zＡ-Ｚａ-ｚ]\s*[\]】])\s*\S+"
)
_THEME_NUMBER_HEADER_RE = re.compile(
    r"^\s*(?:[0-9０-９]{1,2}(?:[.\uFF0E\uFF09\)\uFF1A:\u3001]|(?=\s+\S))|[\[【]\s*[0-9０-９]{1,2}\s*[\]】])\s*\S+"
)
_THEME_FOOTER_STOP_RE = re.compile(
    r"^(?:[■◆●▼▶★☆【\[]\s*)?"
    r"(?:投稿テーマ(?:の)?選定ルール|テーマ(?:の)?選定ルール|選定ルール|投稿ルール|運用ルール|作成ルール|注意事項|補足事項|前提条件|ガイドライン|ルール|注意)"
    r"(?:\s*[】\]：:])?$"
)


def _extract_grouped_themes(lines: List[str], header_re: re.Pattern) -> List[Tuple[str, List[str]]]:
    """
    指定パターンの見出し（A. ... / 1. ... 等）配下のサブ項目のみを抽出する。
    - 最初の見出しより前の前置き文は無視
    - 見出しの後に『投稿テーマの選定ルール』等のルール見出しが来たらグループ収集を終了
    """
    groups: List[Tuple[str, List[str]]] = []
    cur_header: Optional[str] = None
    cur_items: List[str] = []

    for raw_ln in lines:
        ln = raw_ln.strip()
        if not ln:
            continue
        if header_re.match(ln):
            if cur_header is not None and cur_items:
                groups.append((cur_header, cur_items))
            cur_header = ln
            cur_items = []
            continue
        if cur_header is None:
            # 最初の英語/数字見出しより前の説明文・前置きは無視
            continue
        if _THEME_FOOTER_STOP_RE.match(ln):
            # 末尾の『投稿テーマの選定ルール』等のブロックに入ったら収集を止める
            if cur_items:
                groups.append((cur_header, cur_items))
            cur_header = None
            cur_items = []
            continue
        cleaned_item = re.sub(r"^[・•\-*]\s*", "", ln).strip()
        if cleaned_item:
            cur_items.append(cleaned_item)

    if cur_header is not None and cur_items:
        groups.append((cur_header, cur_items))
    return groups


def format_theme_single_line(theme: str) -> str:
    """2行構成のテーマ('A. カテゴリ\\nサブ項目')をログ・1行表示向けに ' / ' 結合へ整形"""
    parts = [ln.strip() for ln in str(theme or "").splitlines() if ln.strip()]
    return " / ".join(parts)


def _split_theme_items(raw_theme: str) -> List[str]:
    """
    投稿テーマ (切り口) の文字列から順番ループ対象の全項目リストを返す。
    - 英語見出し(A. / B. / Ａ. 等)または数字見出し(1. / １. 等)の下に複数サブ項目がある構造の場合:
      1) 見出しより前の前置き文や末尾の『選定ルール』等は除外し、見出し配下のみを抽出
      2) 『見出し行\\nサブ項目行』を1セットとして扱う
      3) A1 → B1 → C1 … → A2 → B2 → C2 … の横断ローテーション順（全終了でA1へ戻る）に並べる
    - 上記の階層構造が無い通常のリスト（1行1項目やカンマ区切り）は従来通り順番に返す
    """
    text = str(raw_theme or "").strip()
    if not text:
        return []
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    if len(lines) > 1:
        # 1. まず英語見出し(A., B., ...)での階層構造を確認し、無ければ数字見出し(1., １., ...)を確認
        groups = _extract_grouped_themes(lines, _THEME_LETTER_HEADER_RE)
        if not groups:
            groups = _extract_grouped_themes(lines, _THEME_NUMBER_HEADER_RE)
        if groups:
            max_len = max(len(items) for _, items in groups)
            interleaved: List[str] = []
            for idx in range(max_len):
                for header, items in groups:
                    if idx < len(items):
                        interleaved.append(f"{header}\n{items[idx]}")
            if interleaved:
                return interleaved

        cleaned = [re.sub(r"^[・•\-*0-9０-９]+[.)．、\s]*", "", ln).strip() for ln in lines]
        cleaned = [c for c in cleaned if c]
        if cleaned:
            return cleaned
    if "、" in text or "," in text:
        parts = [p.strip() for p in re.split(r"[,、]+", text) if p.strip()]
        if len(parts) >= 2:
            return parts
    return [text]


def _pick_theme_item(raw_theme: str, rotation_index: int) -> str:
    """投稿テーマ (切り口) に複数項目があれば順番に1つ選んで返す"""
    items = _split_theme_items(raw_theme)
    if not items:
        return ""
    return items[rotation_index % len(items)]


def _clean_section_title(raw_title: str) -> str:
    """先頭の数字プレフィックス (例: '00 ', '1.') を外し、タイトル本文だけを返す"""
    t = str(raw_title or "").strip()
    t = re.sub(r"^\d+[\s.．、・:：\-]+", "", t).strip()
    return t


def list_theme_items(prompts: Dict[str, str]) -> List[str]:
    """プロンプト辞書から『投稿テーマ・切り口』の全項目リストを返す"""
    for k, v in (prompts or {}).items():
        title = _clean_section_title(k)
        if ("投稿テーマ" in title or "切り口" in title) and str(v or "").strip():
            return _split_theme_items(str(v))
    return []


def pick_selected_theme(prompts: Dict[str, str], rotation_index: int = 0) -> str:
    """プロンプト辞書から今回選定された『投稿テーマ・切り口』の1項目を返す"""
    items = list_theme_items(prompts)
    if not items:
        return ""
    return items[rotation_index % len(items)]


def build_prompt_from_sections(
    prompts: Dict[str, str],
    rotation_index: int = 0,
    avoid_phrases: Optional[List[str]] = None,
    previous_posts: Optional[List[str]] = None,
) -> str:
    """
    AIプロンプト項目から送信プロンプトを組み立てる。
    - 内容が入力されている項目のみを対象にし、未入力(空欄)の項目はスキップする
    - 採用された項目だけに連番 `1.【タイトル】` を付与する
    - 各項目ブロックの間は3行の空行 (`\\n\\n\\n\\n`) で区切る
    """
    ordered_entries: List[Tuple[str, str]] = []
    consumed_keys = set()

    for canonical in PROMPT_SECTION_ORDER:
        if canonical in prompts:
            consumed_keys.add(canonical)
            val = str(prompts.get(canonical) or "").strip()
            if val:
                ordered_entries.append((canonical, val))

    for raw_k, raw_v in prompts.items():
        if raw_k in consumed_keys:
            continue
        val = str(raw_v or "").strip()
        if not val:
            continue
        title = _clean_section_title(raw_k)
        if title:
            ordered_entries.append((title, val))

    blocks: List[str] = []
    seq = 0
    for title, val in ordered_entries:
        body = val
        if "投稿テーマ" in title or "切り口" in title:
            body = _pick_theme_item(val, rotation_index)
        seq += 1
        blocks.append(f"{seq}.【{title}】\n{body}")

    if previous_posts:
        recent = [p.strip()[:120] for p in previous_posts[:5] if p and p.strip()]
        if recent:
            seq += 1
            joined = "\n".join(f"- {r}" for r in recent)
            blocks.append(f"{seq}.【直近の投稿（内容・言い回しを重複させないこと）】\n{joined}")

    if avoid_phrases:
        sample_ng = [p for p in avoid_phrases[:20] if p]
        if sample_ng:
            seq += 1
            blocks.append(
                f"{seq}.【出力に含めてはいけないNG語句（厳守）】\n"
                + " / ".join(sample_ng)
            )

    if not blocks:
        return (
            "1.【導入文】\n"
            "Threads（スレッズ）向けの親しみやすく共感を呼ぶ日本語の投稿本文を1つだけ作成してください。"
            "前置きや説明は書かず、投稿本文のみを出力してください。"
        )
    return "\n\n\n\n".join(blocks)


def clean_generated_post(raw_text: str) -> str:
    """AI出力から余計な前置き・マークダウン・引用符を取り除く"""
    text = str(raw_text or "").strip()
    if not text:
        return ""
    m_code = re.match(r"^```[a-zA-Z0-9_\-]*\s*\n([\s\S]*?)\n```$", text)
    if m_code:
        text = m_code.group(1).strip()
    lines = text.splitlines()
    if len(lines) >= 2 and re.match(
        r"^(はい|了解|承知|以下|投稿案|ポスト案|作成しました|ご提案|出力結果|Threads投稿)",
        lines[0].strip(),
    ):
        lines = lines[1:]
        while lines and not lines[0].strip():
            lines.pop(0)
        text = "\n".join(lines).strip()
    if (text.startswith("「") and text.endswith("」")) or (text.startswith('"') and text.endswith('"')):
        inner = text[1:-1].strip()
        if len(inner) >= 10:
            text = inner
    text = re.sub(r"\*\*([^*]+)\*\*", r"\1", text)
    if len(text) > 500:
        text = text[:499].rstrip()
    return text.strip()


def _http_post_json(
    url: str,
    payload: dict,
    headers: Optional[Dict[str, str]] = None,
    timeout: float = 45.0,
) -> Tuple[bool, dict, str]:
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req_headers = {
        "Content-Type": "application/json; charset=utf-8",
        "Accept": "application/json",
        "User-Agent": "ThreadsAPIAI-Standalone/1.0",
    }
    if headers:
        req_headers.update(headers)
    req = urllib.request.Request(url, data=body, headers=req_headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
            data = json.loads(raw) if raw.strip() else {}
            return True, data if isinstance(data, dict) else {"data": data}, ""
    except urllib.error.HTTPError as e:
        err_body = ""
        try:
            err_body = e.read().decode("utf-8", errors="replace")[:260]
        except Exception:
            pass
        return False, {}, f"HTTP {e.code}: {err_body or str(e)}"
    except Exception as e:
        return False, {}, str(e)


def _call_gemini(prompt: str, api_key: str, model: str) -> Tuple[bool, str, str]:
    if not api_key:
        return False, "", "Gemini APIキーが未設定です"
    mdl = model or DEFAULT_MODELS["gemini"]
    url = (
        f"https://generativelanguage.googleapis.com/v1beta/models/"
        f"{urllib.parse.quote(mdl, safe='')}:generateContent?key={urllib.parse.quote(api_key, safe='')}"
    )
    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": 0.9, "maxOutputTokens": 1024},
    }
    ok, data, err = _http_post_json(url, payload)
    if not ok:
        return False, "", err
    try:
        cands = data.get("candidates") or []
        parts = cands[0]["content"]["parts"]
        text = "".join(str(p.get("text") or "") for p in parts).strip()
        if text:
            return True, text, ""
    except Exception:
        pass
    return False, "", f"Gemini応答の解析に失敗しました: {str(data)[:160]}"


def _call_claude(prompt: str, api_key: str, model: str) -> Tuple[bool, str, str]:
    if not api_key:
        return False, "", "Claude APIキーが未設定です"
    mdl = model or DEFAULT_MODELS["claude"]
    headers = {
        "x-api-key": api_key,
        "anthropic-version": "2023-06-01",
    }
    payload = {
        "model": mdl,
        "max_tokens": 1024,
        "temperature": 0.9,
        "messages": [{"role": "user", "content": prompt}],
    }
    ok, data, err = _http_post_json("https://api.anthropic.com/v1/messages", payload, headers=headers)
    if not ok:
        return False, "", err
    try:
        content = data.get("content") or []
        text = "".join(str(c.get("text") or "") for c in content if c.get("type") == "text").strip()
        if text:
            return True, text, ""
    except Exception:
        pass
    return False, "", f"Claude応答の解析に失敗しました: {str(data)[:160]}"


def _call_openai_compat(
    engine: str,
    prompt: str,
    api_key: str,
    model: str,
    custom_base_url: str = "",
) -> Tuple[bool, str, str]:
    if custom_base_url:
        base = custom_base_url.rstrip("/")
        url = base if base.endswith("/chat/completions") else f"{base}/v1/chat/completions"
        mdl = model or DEFAULT_MODELS.get(engine, "local-model")
    else:
        url, default_mdl = OPENAI_COMPAT_ENDPOINTS[engine]
        mdl = model or default_mdl
        if not api_key:
            return False, "", f"{engine} APIキーが未設定です"

    headers: Dict[str, str] = {}
    if api_key and not re.match(r"^https?://", api_key, re.IGNORECASE):
        headers["Authorization"] = f"Bearer {api_key}"
    if engine == "openrouter":
        headers["HTTP-Referer"] = "https://threads.net/"
        headers["X-Title"] = "ThreadsAPIAI-Standalone"

    payload = {
        "model": mdl,
        "temperature": 0.9,
        "max_tokens": 900,
        "messages": [
            {
                "role": "system",
                "content": "あなたは日本語のThreads投稿文ライターです。前置きや解説は一切書かず、投稿本文のみを出力してください。",
            },
            {"role": "user", "content": prompt},
        ],
    }
    ok, data, err = _http_post_json(url, payload, headers=headers)
    if not ok:
        return False, "", err
    try:
        text = str(data["choices"][0]["message"]["content"] or "").strip()
        if text:
            return True, text, ""
    except Exception:
        pass
    return False, "", f"{engine}応答の解析に失敗しました: {str(data)[:160]}"


def _call_pollinations(prompt: str, model: str) -> Tuple[bool, str, str]:
    mdl = model or "openai"
    payload = {
        "model": mdl,
        "seed": random.randint(1, 999999),
        "messages": [
            {
                "role": "system",
                "content": "あなたは日本語のThreads投稿文ライターです。前置きや解説は一切書かず、投稿本文のみを出力してください。",
            },
            {"role": "user", "content": prompt},
        ],
    }
    req = urllib.request.Request(
        "https://text.pollinations.ai/openai",
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={
            "Content-Type": "application/json; charset=utf-8",
            "User-Agent": "ThreadsAPIAI-Standalone/1.0",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=45.0) as resp:
            raw = resp.read().decode("utf-8", errors="replace").strip()
            try:
                data = json.loads(raw)
                if isinstance(data, dict) and data.get("choices"):
                    text = str(data["choices"][0]["message"]["content"] or "").strip()
                    if text:
                        return True, text, ""
            except Exception:
                pass
            if raw:
                return True, raw, ""
            return False, "", "Pollinations応答が空です"
    except Exception as e:
        return False, "", f"Pollinations通信エラー: {e}"


def _call_duckai_http(prompt: str, model: str) -> Tuple[bool, str, str]:
    """DuckDuckGo AI Chat 軽量HTTPエンドポイント (失敗時は次エンジンへ自動フォールバック)"""
    mdl = model or "gpt-4o-mini"
    headers_base = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
        "Accept": "text/event-stream",
        "Origin": "https://duckduckgo.com",
        "Referer": "https://duckduckgo.com/",
    }
    try:
        st_req = urllib.request.Request(
            "https://duckduckgo.com/duckchat/v1/status",
            headers={**headers_base, "x-vqd-accept": "1"},
            method="GET",
        )
        with urllib.request.urlopen(st_req, timeout=6.0) as resp:
            vqd = resp.headers.get("x-vqd-4", "")
        if not vqd:
            return False, "", "DuckAI トークン(vqd)取得不可"

        payload = {
            "model": mdl,
            "messages": [{"role": "user", "content": prompt}],
        }
        chat_req = urllib.request.Request(
            "https://duckduckgo.com/duckchat/v1/chat",
            data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
            headers={
                **headers_base,
                "Content-Type": "application/json",
                "x-vqd-4": vqd,
            },
            method="POST",
        )
        chunks: List[str] = []
        with urllib.request.urlopen(chat_req, timeout=45.0) as resp:
            for raw_line in resp:
                line = raw_line.decode("utf-8", errors="replace").strip()
                if not line.startswith("data:"):
                    continue
                body = line[5:].strip()
                if body == "[DONE]":
                    break
                try:
                    obj = json.loads(body)
                    msg = obj.get("message")
                    if msg:
                        chunks.append(str(msg))
                except Exception:
                    continue
        joined = "".join(chunks).strip()
        if joined:
            return True, joined, ""
        return False, "", "DuckAI応答が空です"
    except Exception as e:
        return False, "", f"DuckAI通信エラー: {e}"


def _invoke_single_engine_http(
    engine: str,
    prompt: str,
    model: str,
    raw_api_keys: str,
) -> Tuple[bool, str, str]:
    eng = engine.lower().strip()
    api_key = _resolve_api_key_for_engine(eng, raw_api_keys)
    mdl = model or DEFAULT_MODELS.get(eng, "")

    if eng == "gemini":
        return _call_gemini(prompt, api_key, mdl)
    if eng == "claude":
        return _call_claude(prompt, api_key, mdl)
    if eng in OPENAI_COMPAT_ENDPOINTS:
        return _call_openai_compat(eng, prompt, api_key, mdl)
    if eng == "ollama":
        base = api_key if re.match(r"^https?://", api_key, re.IGNORECASE) else "http://127.0.0.1:11434"
        return _call_openai_compat("ollama", prompt, "", mdl, custom_base_url=base)
    if eng == "lmstudio":
        base = api_key if re.match(r"^https?://", api_key, re.IGNORECASE) else "http://127.0.0.1:1234"
        return _call_openai_compat("lmstudio", prompt, "", mdl, custom_base_url=base)
    if eng == "pollinations":
        return _call_pollinations(prompt, mdl)
    if eng == "duckai":
        return _call_duckai_http(prompt, mdl)
    return False, "", f"HTTP非対応エンジンです: {eng}"


def _invoke_single_engine(
    engine: str,
    prompt: str,
    raw_models: str,
    raw_api_keys: str,
    model_override: Optional[str] = None,
    use_ai_window: bool = False,
    profile_dir: str = "",
    allow_web_fallback: bool = True,
) -> Tuple[bool, str, str]:
    eng = engine.lower().strip()
    mdl = model_override if model_override is not None else _resolve_model_for_engine(eng, raw_models)

    # 1. HTTP実行が可能な場合はまずHTTPを試行
    if _can_run_http(eng, raw_api_keys):
        ok, text, err = _invoke_single_engine_http(eng, prompt, mdl, raw_api_keys)
        if ok:
            return True, text, ""
        # HTTP失敗時、Web対応エンジン（duckai / gemini等）はウィンドウ表示(ON)または裏側ヘッドレス(OFF)で自動実行
        if allow_web_fallback and eng in WEB_AI_URLS and is_any_web_backend_available():
            ok_w, text_w, err_w = generate_via_ai_window(
                eng,
                prompt,
                profile_dir=profile_dir,
                show_window=use_ai_window,
            )
            if ok_w:
                return True, text_w, ""
            return False, "", f"{err} / Web自動生成: {err_w}"
        return False, "", err

    # 2. ログイン不要Web AI (geminiキーなし / venice / plai / deepai / copilot 等) または明示指定Web AI
    if allow_web_fallback and eng in WEB_AI_URLS and is_any_web_backend_available():
        return generate_via_ai_window(
            eng,
            prompt,
            profile_dir=profile_dir,
            show_window=use_ai_window,
        )

    if eng in WEB_ONLY_ENGINES or eng in WEB_AI_URLS:
        return False, "", f"Web AIバックエンド(Chrome/Edge/Playwright/PySide6)が見つかりません ({eng})"
    return False, "", f"未対応エンジンです: {eng}"


def check_ng_phrases(text: str, active_ng_phrases: List[str]) -> Optional[str]:
    low = str(text or "").lower()
    for phrase in active_ng_phrases:
        p = str(phrase or "").strip()
        if p and p.lower() in low:
            return p
    return None


_PROMPT_LEAK_UI_PATTERNS = [
    re.compile(r"Gemini\s*との会話", re.IGNORECASE),
    re.compile(r"Conversation\s+with\s+Gemini", re.IGNORECASE),
    re.compile(r"あなたのプロンプト", re.IGNORECASE),
    re.compile(r"^\s*Your\s+prompt\b", re.IGNORECASE | re.MULTILINE),
    re.compile(r"思考プロセスを表示", re.IGNORECASE),
    re.compile(r"(?:^|\s)\d+\s*[\.．]\s*【(?:導入文|あなたの役割|キャラ設定|口調|ターゲット層|ポストの目的|アカウント知識|投稿テーマ|Threads向け|CTA|今回のポスト条件|NGルール|出力ルール|直近の投稿|出力に含めてはいけない)", re.IGNORECASE),
    re.compile(r"【(?:導入文|あなたの役割|キャラ設定・発信スタンス|口調・文体ルール|ターゲット層|ポストの目的|投稿テーマ・切り口|Threads向け投稿設計|今回のポスト条件・作成方針|NGルール|出力ルール)】"),
]


def detect_prompt_leak_or_ui_noise(generated_text: str, sent_prompt: str = "") -> Optional[str]:
    """
    Web AI画面のUIラベル（『Gemini との会話』『あなたのプロンプト』等）や
    送信したプロンプト文そのものの誤取得・エコーバックを検知して投稿を阻止する。
    """
    txt = str(generated_text or "").strip()
    if not txt:
        return None
    for pat in _PROMPT_LEAK_UI_PATTERNS:
        m = pat.search(txt)
        if m:
            return f"プロンプト/UI文字の混入検知({m.group(0).strip()[:24]})"

    if sent_prompt:
        cand_compact = re.sub(r"\s+", "", txt).rstrip("….")
        prompt_compact = re.sub(r"\s+", "", str(sent_prompt))
        if len(cand_compact) >= 32 and len(prompt_compact) >= 40:
            # 送信プロンプトの先頭〜本文の長い連続一致（36文字以上）があればエコーと判定
            probe_len = min(36, len(cand_compact))
            starts = [0, max(0, (len(cand_compact) - probe_len) // 2), max(0, len(cand_compact) - probe_len)]
            for st_idx in starts:
                chunk = cand_compact[st_idx : st_idx + probe_len]
                if len(chunk) >= 32 and chunk in prompt_compact:
                    return "送信プロンプトの誤取得(エコー)を検知"
    return None


def generate_apiai_post_text(
    engine_spec: str,
    model_spec: str,
    fallback_spec: str,
    api_key_or_url: str,
    prompts: Dict[str, str],
    active_ng_phrases: Optional[List[str]] = None,
    rotation_index: int = 0,
    previous_posts: Optional[List[str]] = None,
    max_ng_retries: Optional[int] = None,
    use_ai_window: bool = False,
    ai_retry_count: int = 2,
    on_log: Optional[Callable[[str], None]] = None,
    profile_dir: str = "",
    retry_delay_sec: float = 0.8,
) -> Tuple[bool, str, str, str]:
    """
    アカウント設定のルールに従い AI 投稿文を生成する。
    - 優先順: 指定AIエンジン → 指定フォールバック → ログイン不要(優先7種) → API・その他(13種)
    - use_ai_window=False: ウィンドウを立ち上げず裏側(ヘッドレス)で duckai / gemini 等も実行
    - use_ai_window=True : AI専用ウィンドウを画面表示して実行
    - 各 (エンジン, モデル) で失敗・短文・NG語句一致時は最大 ai_retry_count 回リトライし、
      それでも失敗した場合は自動で次のモデル / 次のエンジンへ切り替える。
    - Returns: (ok, generated_text, used_engine_label, error_msg)
    """
    primary_list = [e.lower() for e in _split_csv(engine_spec)] or ["duckai", "gemini", "pollinations"]
    candidates = build_engine_candidate_chain(engine_spec, fallback_spec)
    ng_list = [p for p in (active_ng_phrases or []) if str(p).strip()]
    explicit_set = set(primary_list) | {e.lower() for e in _split_csv(fallback_spec)}
    has_web_backend = is_any_web_backend_available()

    # 後方互換: max_ng_retries のみが渡された場合の補正
    retries_per_model = max(0, int(ai_retry_count))
    if max_ng_retries is not None and ai_retry_count == 2 and max_ng_retries != 3:
        retries_per_model = max(0, int(max_ng_retries) - 1)
    max_tries = 1 + retries_per_model

    errors: List[str] = []
    prompt_step = 0

    def _emit(msg: str) -> None:
        if on_log:
            try:
                on_log(msg)
            except Exception:
                pass

    for eng in candidates:
        can_http = _can_run_http(eng, api_key_or_url)
        # ollama / lmstudio は明示指定（primary / fallback / URL指定）以外は自動フォールバックからスキップ
        if eng in ("ollama", "lmstudio") and eng not in explicit_set and not _resolve_api_key_for_engine(eng, api_key_or_url):
            continue
        if eng == "chrome_builtin":
            continue

        # ログイン不要Web AI (duckai / gemini / venice / plai / deepai / copilot) および明示指定Web AIは
        # AIウィンドウOFFでも裏側(ヘッドレス)で実行、ONなら画面表示で実行する
        allow_web = bool(
            has_web_backend
            and (eng in WEB_AI_URLS)
            and (eng in LOGIN_FREE_WEB_ENGINES or eng in explicit_set)
        )
        if not can_http and not allow_web:
            if eng in primary_list:
                reason = f"{eng}: APIキー未設定かつWeb AIバックエンド未検出のため次候補へ"
                errors.append(reason)
                _emit(reason)
            continue

        models_for_eng = _resolve_models_for_engine(eng, model_spec, primary_list)
        for mdl in models_for_eng:
            label = f"{eng}({mdl})" if (mdl and len(models_for_eng) > 1) else eng
            for try_idx in range(max_tries):
                prompt = build_prompt_from_sections(
                    prompts=prompts,
                    rotation_index=rotation_index,
                    avoid_phrases=ng_list,
                    previous_posts=previous_posts,
                )
                prompt_step += 1

                ok, raw_out, err = _invoke_single_engine(
                    eng,
                    prompt,
                    model_spec,
                    api_key_or_url,
                    model_override=mdl,
                    use_ai_window=use_ai_window,
                    profile_dir=profile_dir,
                    allow_web_fallback=allow_web,
                )

                fail_reason = ""
                if not ok:
                    fail_reason = err or "生成失敗"
                else:
                    cleaned = clean_generated_post(raw_out)
                    if not cleaned or len(cleaned) < 5:
                        fail_reason = "生成文が短すぎます"
                    else:
                        leak_reason = detect_prompt_leak_or_ui_noise(cleaned, prompt)
                        if leak_reason:
                            fail_reason = leak_reason
                        else:
                            hit = check_ng_phrases(cleaned, ng_list)
                            if hit:
                                fail_reason = f"NG語句「{hit}」に一致"
                            else:
                                return True, cleaned, label, ""

                errors.append(f"{label}: {fail_reason}")
                if try_idx < max_tries - 1:
                    _emit(f"AI出力失敗 [{label}] ({fail_reason}) → リトライ {try_idx + 1}/{retries_per_model}")
                    if retry_delay_sec > 0:
                        time.sleep(retry_delay_sec)
                else:
                    if retries_per_model > 0:
                        _emit(f"AI出力失敗 [{label}] リトライ上限({retries_per_model}回)超過 → 次のモデル/エンジンへ自動切替")
                    else:
                        _emit(f"AI出力失敗 [{label}] ({fail_reason}) → 次のモデル/エンジンへ自動切替")

    return False, "", "", " / ".join(errors[-4:]) or "AI生成に失敗しました"
