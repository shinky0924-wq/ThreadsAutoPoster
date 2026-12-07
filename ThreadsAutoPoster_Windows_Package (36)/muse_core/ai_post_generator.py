# -*- coding: utf-8 -*-
"""
既存 Excel の「AIポスト」シート設定を使って投稿文を生成する軽量クライアント。
- Python 標準ライブラリ (urllib.request / json) のみで動作（追加パッケージ不要）
- PC側で既存AI (Gemini / Groq / OpenAI / OpenRouter / DeepSeek / Claude / Ollama / Pollinations 等) を
  呼び出して本文だけを生成することで、Muse側のトークン消費を最小化します。
- PC側で生成できない場合（Web専用エンジンでAPIキー未設定など）は、
  AIポストシートの設定を要約した省トークン指示文を返し、Muse自身に生成＋投稿させます。
"""
import json
import re
import ssl
import time
import urllib.error
import urllib.request
from typing import Any, Dict, List, Optional, Tuple


OPENAI_COMPAT_URLS: Dict[str, Tuple[str, str]] = {
    "groq": ("https://api.groq.com/openai/v1/chat/completions", "llama-3.3-70b-versatile"),
    "chatgpt": ("https://api.openai.com/v1/chat/completions", "gpt-4o-mini"),
    "openai": ("https://api.openai.com/v1/chat/completions", "gpt-4o-mini"),
    "openrouter": ("https://openrouter.ai/api/v1/chat/completions", "google/gemini-2.0-flash-001"),
    "deepseek": ("https://api.deepseek.com/v1/chat/completions", "deepseek-chat"),
    "qwen": ("https://dashscope-intl.aliyuncs.com/compatible-mode/v1/chat/completions", "qwen-plus"),
    "grok": ("https://api.x.ai/v1/chat/completions", "grok-2-latest"),
    "xai": ("https://api.x.ai/v1/chat/completions", "grok-2-latest"),
    "mistral": ("https://api.mistral.ai/v1/chat/completions", "mistral-small-latest"),
    "perplexity": ("https://api.perplexity.ai/chat/completions", "sonar"),
    "ollama": ("http://127.0.0.1:11434/v1/chat/completions", "llama3.2"),
    "lmstudio": ("http://127.0.0.1:1234/v1/chat/completions", "local-model"),
}


REFUSAL_PATTERNS = (
    "i'm sorry",
    "i am sorry",
    "sorry, but i",
    "i cannot assist",
    "i can't assist",
    "i cannot help",
    "i can't help",
    "i cannot fulfill",
    "i can't fulfill",
    "i'm unable to",
    "i am unable to",
    "as an ai",
    "cannot comply",
    "against my guidelines",
    "content policy",
    "申し訳ありませんが",
    "申し訳ございませんが",
    "お手伝いできません",
    "お手伝いすることはできません",
    "作成できません",
    "生成できません",
    "対応できません",
    "お答えできません",
    "ガイドラインに違反",
    "ポリシーに違反",
    "不適切なコンテンツ",
    "アダルトコンテンツ",
    "性的なコンテンツ",
)


_AI_URL_TLD_PAT = r"(?:com|net|org|jp|co\.jp|ne\.jp|or\.jp|go\.jp|ac\.jp|lg\.jp|ed\.jp|gr\.jp|co\.uk|org\.uk|gov\.uk|ac\.uk|com\.au|net\.au|com\.tw|com\.hk|com\.sg|com\.cn|co\.kr|or\.kr|co|so|info|io|ai|me|tv|biz|site|xyz|app|dev|tech|club|online|blog|news|edu|gov|uk|de|fr|kr|tw|cn|hk|sg|us|ca|au|cc|ly|to|gg|fm|wiki|tokyo|osaka|shop|work|life|style|media|press|link|click|page|store|pro|one|top|vip|jpn|world|live|studio|design|agency|company|group|center|guide|today)"
_AI_DOMAIN_BADGE_RE = re.compile(
    r"^(?:https?://\S+|www\.\S+|(?:[a-z0-9-]+\.)+" + _AI_URL_TLD_PAT + r"(?:/\S*)?(?:\s*[+＋]\s*\d+)?|[A-Za-z\u3040-\u30FF\u4E00-\u9FFF][^\s。！？、,()（）【】「」『』]{0,28}\s*[+＋]\s*\d{1,2}|\[\d{1,3}\]|\d{1,2}|Wikipedia|ウィキペディア|出典|参考|ソース|引用|リンク|詳細|こちら|source|sources|link|ref|citation|more)$",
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
_AI_INLINE_SOURCE_CHIP_RE = re.compile(
    r"(?<=[\s。！？!?」』）\]])(?:Wikipedia|ウィキペディア)(?=$|[\s、。！？!?])",
    re.IGNORECASE,
)
_AI_TRAILING_LINK_LABEL_RE = re.compile(
    r"^(?:参考|参照|出典|ソース|リンク|URL|公式サイト|公式ページ|詳細(?:はこちら)?|詳しくはこちら)?\s*[:：\-—・\d.\[\]()（）【】]*$",
    re.IGNORECASE,
)
_AI_PENDING_STATUS_LINE_RE = re.compile(
    r"^(?:[🌐🔍🔎💭🤔⏳✨•・\-\s]*)(?:"
    r"(?:ウェブ|web|インターネット|ネット|xのポスト|ポスト|ページ)?を?検索(?:中|しています|を実行中|しています\.\.\.|結果を取得中)"
    r"|(?:ページ|サイト|情報源|ソース|リンク|資料|参照先|検索結果)を?(?:読み込み|読込|確認|取得|分析|調べ)(?:中|しています)"
    r"|\d+\s*件の(?:ウェブ)?(?:ページ|サイト|ソース|ポスト)を検索(?:中|しています)"
    r"|思考中|考え中|考えています|深く考えています|深度思考|正在思考|联网搜索|思考プロセス(?:を表示)?|推論中|分析中|生成中|作成中|準備中|処理中|読み込み中|読込中|調べています"
    r"|(?:gemini\s*は)?(?:応答|回答|文章)を(?:生成|作成)しています"
    r"|少々お待ちください|しばらくお待ちください|ちょっと待ってください|検索しています\s*[:：]?"
    r"|searching(?:\s+(?:the\s+web|for\s*:?))?|browsing(?:\s+the\s+web)?|reading(?:\s+sources)?|checking\s+sources|looking\s+up|fetching(?:\s+sources)?"
    r"|deepsearch|pro\s+search|show\s+thinking|thought\s+process"
    r"|thinking(?:\s+for\s+[\w\s.]+)?|thought\s+for\s+[\w\s.]+|reasoning|analyzing|generating(?:\s+(?:your\s+|answers?\s+for\s+you|response))?|loading|preparing|processing|working\s+on\s+it|just\s+a\s+(?:moment|second)|please\s+wait"
    r")[.。…!！:：\s]*$",
    re.IGNORECASE,
)
_AI_SEARCH_DONE_HDR_RE = re.compile(
    r"^(?:[🌐🔍🔎✓✔•・\-\s]*)(?:検索済み|ウェブを検索しました|webを検索しました|web検索結果|検索結果|已深度思考|\d+\s*秒間?思考しました|\d+\s*件の(?:結果|ソース|サイト|ページ)(?:を確認しました)?|searched(?:\s+the\s+web)?|reviewed\s+\d+\s+sources?|web\s+search\s+results?|results?\s+found|\d+\s+(?:sources?|web\s+pages?|x\s+posts?)|steps?|ステップ|ソース)[.。:：\s]*$",
    re.IGNORECASE,
)


def _looks_like_search_query_line(line: str) -> bool:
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


def strip_ai_search_status_blocks(text: str) -> str:
    """Duck.ai/ChatGPT等の「ウェブを検索中 + 検索クエリ + 参照元ドメイン」等の一時検索ステータス行を除去する"""
    t = str(text or "").strip()
    if not t:
        return ""
    lines = t.splitlines()
    out: List[str] = []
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


def strip_ai_urls_and_citations(text: str) -> str:
    """AIのWeb検索等により出力されたURL・Markdownリンク・ドメイン表記・出典欄・引用チップを除去する"""
    t = str(text or "").strip()
    if not t:
        return ""

    t = _AI_PAREN_MD_LINK_RE.sub("", t)

    def _replace_md_link(m: re.Match) -> str:
        lbl = (m.group(1) or "").strip()
        if not lbl or _AI_DOMAIN_BADGE_RE.match(lbl):
            return ""
        return lbl

    t = _AI_MD_LINK_RE.sub(_replace_md_link, t)
    t = _AI_PAREN_URL_RE.sub("", t)
    t = _AI_PAREN_DOMAIN_RE.sub("", t)

    out_lines: List[str] = []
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
        cleaned = _AI_INLINE_SOURCE_CHIP_RE.sub("", cleaned)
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


def is_ai_pending_placeholder(text: str) -> bool:
    """AIが生成開始前/思考中/Web検索中/検索クエリ表示中の一時ステータス文かどうか判定する"""
    raw = str(text or "").strip()
    if not raw:
        return True
    raw_lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
    has_active_status = any(_AI_PENDING_STATUS_LINE_RE.match(ln) for ln in raw_lines)

    stripped_body = strip_ai_urls_and_citations(strip_ai_search_status_blocks(raw)).strip()
    if not stripped_body:
        return True
    if has_active_status:
        sb_compact = re.sub(r"\s+", "", stripped_body)
        if len(sb_compact) < 40 or not re.search(r"[。！？!?]", stripped_body):
            return True

    t = stripped_body
    compact = re.sub(r"\s+", "", t)
    low = t.lower().strip()
    if len(compact) <= 45 and re.match(
        r"^(?:思考中|考え中|生成中|作成中|検索中|ウェブを検索中|webを検索中|読み込み中|読込中|分析中|準備中|処理中|応答を生成しています|回答を作成しています|文章を作成しています|少々お待ちください|しばらくお待ちください|thinking|generating|searching|searchingtheweb|loading|analyzing|preparing|working|justamoment|pleasewait)[.。…!！]*$",
        low if re.match(r"^[a-z0-9\s.…!]+$", low) else compact,
        re.IGNORECASE,
    ):
        return True
    if len(compact) <= 60 and re.search(
        r"(?:応答を生成しています|回答を生成しています|回答を作成しています|思考プロセスを表示|ウェブを検索中|webを検索中|少々お待ちください|please wait|generating (?:your )?response|searching the web|thinking about)",
        low,
    ):
        return True
    # Web検索クエリのみ（例: 「飛田新地 歴史 地域 特徴 大阪 公式」）の誤採用防止
    body_lines = [ln.strip() for ln in t.splitlines() if ln.strip()]
    if len(body_lines) <= 2 and len(compact) <= 75 and not re.search(r"[。！？!?]", t):
        if len([tok for tok in re.split(r"[\s　]+", t.strip()) if tok]) >= 3:
            return True
    return False


def is_refusal_or_invalid_post(text: str) -> bool:
    """AIの拒否文・エラー文・検索クエリ・極端に短い文・英語のみのエラー返答を厳密に弾く"""
    s = str(text or "").strip()
    if len(s) < 15:
        return True
    if is_ai_pending_placeholder(s):
        return True
    low = s.lower()
    for pat in REFUSAL_PATTERNS:
        if pat in low:
            return True
    # 日本語（ひらがな・カタカナ・漢字）が1文字も含まれず英語だけの場合はエラー/拒否とみなす
    if not re.search(r"[\u3040-\u30ff\u4e00-\u9fff]", s):
        return True
    return False


def clean_generated_post_text(raw: str, max_len: int = 495) -> str:
    """AI出力から検索ステータス・引用URL/出典カード・モデル名・UIフッター・コードブロックを取り除いて本文のみ抽出"""
    text = strip_ai_urls_and_citations(strip_ai_search_status_blocks(str(raw or "").strip()))
    if not text:
        return ""

    # よくある前置き行・モデル名バッジ行を除去（コードブロックの外側にある場合も含む）
    lines = text.splitlines()
    while lines:
        head = lines[0].strip()
        if not head:
            lines.pop(0)
            continue
        if re.match(
            r"^(了解しました|承知しました|はい[、。！]?|以下[はに]|投稿案|ポスト案|作成しました|Sure|Here is)",
            head,
            re.IGNORECASE,
        ):
            lines.pop(0)
            continue
        if len(head) <= 36 and re.match(
            r"^(?:GPT-[0-9a-zA-Z.\-\s]+|Claude[\s0-9a-zA-Z.\-]+|Gemini[\s0-9a-zA-Z.\-]+|Llama[\s0-9a-zA-Z.\-]+|Mistral[\s0-9a-zA-Z.\-]+|Grok[\s0-9a-zA-Z.\-]+|o[134]-mini|Duck\.ai(?:の発言)?)$",
            head,
            re.IGNORECASE,
        ):
            lines.pop(0)
            continue
        break

    # 末尾のUIボタン文言・免責表示を除去
    while lines:
        tail = lines[-1].strip()
        if not tail or tail in {
            "他のAIモデルに質問",
            "コピー",
            "Copy",
            "返信...",
            "ツール",
            "速い",
            "Wikipedia",
            "ウィキペディア",
        } or "すべてのチャットは非公開です" in tail or "AIは間違える可能性があります" in tail:
            lines.pop()
            continue
        break

    text = "\n".join(lines).strip()

    text = re.sub(r"^```[a-zA-Z0-9_-]*\s*", "", text)
    text = re.sub(r"\s*```$", "", text)
    text = text.strip()

    if len(text) >= 2 and ((text[0] == "「" and text[-1] == "」") or (text[0] == '"' and text[-1] == '"')):
        text = text[1:-1].strip()

    if len(text) > max_len:
        text = text[:max_len].rstrip()
    return text


def _http_post_json(
    url: str,
    payload: Dict[str, Any],
    headers: Optional[Dict[str, str]] = None,
    timeout: int = 35,
) -> Dict[str, Any]:
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req_headers = {
        "Content-Type": "application/json",
        "Accept": "application/json",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
    }
    if headers:
        req_headers.update(headers)
    req = urllib.request.Request(url, data=data, headers=req_headers, method="POST")
    ctx = ssl.create_default_context()
    with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
        raw = resp.read().decode("utf-8", errors="replace")
    return json.loads(raw)


def _call_gemini_api(prompt: str, api_key: str, model: str = "", custom_url: str = "") -> str:
    m = (model or "gemini-2.5-flash").strip()
    if custom_url and custom_url.startswith("http"):
        url = custom_url
        if api_key and "key=" not in url and "generativelanguage.googleapis.com" in url:
            sep = "&" if "?" in url else "?"
            url = f"{url}{sep}key={api_key}"
    else:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{m}:generateContent?key={api_key}"
    res = _http_post_json(
        url,
        {
            "contents": [{"parts": [{"text": prompt}]}],
            "generationConfig": {"temperature": 0.85, "maxOutputTokens": 700},
        },
    )
    cands = res.get("candidates") or []
    if not cands:
        raise RuntimeError("Gemini API returned empty candidates")
    parts = ((cands[0].get("content") or {}).get("parts") or [])
    return "".join(str(p.get("text") or "") for p in parts)


def _call_claude_api(prompt: str, api_key: str, model: str = "", custom_url: str = "") -> str:
    url = custom_url if (custom_url and custom_url.startswith("http")) else "https://api.anthropic.com/v1/messages"
    res = _http_post_json(
        url,
        {
            "model": (model or "claude-3-5-haiku-latest").strip(),
            "max_tokens": 700,
            "messages": [{"role": "user", "content": prompt}],
        },
        headers={
            "x-api-key": api_key,
            "anthropic-version": "2023-06-01",
        },
    )
    content = res.get("content") or []
    return "".join(str(b.get("text") or "") for b in content if isinstance(b, dict))


def _call_openai_compat(
    prompt: str,
    url: str,
    model: str,
    api_key: str = "",
) -> str:
    headers: Dict[str, str] = {}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    res = _http_post_json(
        url,
        {
            "model": model,
            "messages": [{"role": "user", "content": prompt}],
            "temperature": 0.85,
            "max_tokens": 700,
        },
        headers=headers,
    )
    choices = res.get("choices") or []
    if not choices:
        raise RuntimeError("OpenAI-compatible API returned empty choices")
    msg = choices[0].get("message") or {}
    return str(msg.get("content") or "")


def _call_pollinations(prompt: str, model: str = "openai") -> str:
    return _call_openai_compat(
        prompt,
        "https://text.pollinations.ai/openai",
        (model or "openai").strip(),
        api_key="",
    )


def _split_csv(raw: str) -> List[str]:
    return [x.strip() for x in re.split(r"[,、\n]+", str(raw or "")) if x.strip()]


LOGIN_FREE_PRIORITY_ENGINES: List[str] = [
    "duckai",
    "gemini",
    "venice",
    "plai",
    "deepai",
    "copilot",
    "pollinations",
]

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


def generate_post_locally_from_ai_config(
    ai_cfg: Any,
    allow_keyless_pollinations: bool = True,
) -> Tuple[str, str, str]:
    """
    AiPostConfig の設定に従って PC 側から HTTP 生成を試みる。
    - 優先順: 指定AIエンジン → 指定フォールバック → ログイン不要(優先7種) → API・その他(13種)
    - 各モデル/エンジンで失敗時は ai_retry_count 回リトライし、上限超過で次のモデル/エンジンへ自動切替。
    戻り値: (生成された本文, 使用エンジン名, エラー要約)
    """
    prompt = str(getattr(ai_cfg, "full_prompt", "") or "").strip()
    if not prompt:
        return "", "", "AIポストシートのプロンプト内容が空です"

    engines = [e.lower() for e in _split_csv(getattr(ai_cfg, "engine", ""))]
    fb_raw = str(getattr(ai_cfg, "fallback_engines", "") or "").strip()
    fb_disabled = fb_raw.lower() in {"off", "none", "なし"}
    fallbacks = [] if fb_disabled else [e.lower() for e in _split_csv(fb_raw)]
    models = _split_csv(getattr(ai_cfg, "model", ""))
    keys_or_urls = _split_csv(getattr(ai_cfg, "api_key_or_url", ""))
    ai_retry_count = max(0, int(getattr(ai_cfg, "ai_retry_count", 2) or 0))
    max_tries = 1 + ai_retry_count

    chain: List[str] = []

    def _add(name: str) -> None:
        nl = name.lower().strip()
        if nl and nl not in {"off", "none", "なし"} and nl not in chain:
            chain.append(nl)

    for e in engines + fallbacks:
        _add(e)

    if not fb_disabled:
        for e in LOGIN_FREE_PRIORITY_ENGINES:
            if e == "pollinations" and not allow_keyless_pollinations:
                continue
            _add(e)
        for e in API_AND_OTHER_ENGINES:
            _add(e)
    elif allow_keyless_pollinations and "pollinations" not in chain:
        _add("pollinations")

    # APIキー・URLを自動振り分け
    api_key = ""
    custom_url = ""
    for item in keys_or_urls:
        if item.startswith("http://") or item.startswith("https://"):
            custom_url = item
        elif not api_key:
            api_key = item

    errors: List[str] = []
    explicit_set = set(engines) | set(fallbacks)

    for idx, eng in enumerate(chain):
        # モデルの複数指定対応（単一エンジン指定時は全モデルを順に試行、複数エンジン時は位置対応）
        if eng in engines and models:
            if len(engines) == 1:
                eng_models = list(models)
            else:
                pos = engines.index(eng)
                eng_models = [models[pos]] if pos < len(models) else [""]
        else:
            eng_models = [""]

        # 実行不可能なエンジンはリトライを消費せず即スキップ
        if eng == "gemini" and not api_key and not custom_url:
            continue
        if eng == "claude" and not api_key:
            continue
        if eng == "pollinations" and not allow_keyless_pollinations and eng not in explicit_set:
            continue
        if eng in OPENAI_COMPAT_URLS:
            needs_key = eng not in {"ollama", "lmstudio"}
            if needs_key and not api_key:
                continue
            if not needs_key and eng not in explicit_set and not custom_url:
                continue
        elif eng not in {"gemini", "claude", "pollinations"}:
            # Web専用エンジン (duckai / venice / plai / deepai / copilot / chrome_builtin) はAI専用ウィンドウ側へ
            continue

        for mdl in eng_models:
            for try_idx in range(max_tries):
                try:
                    raw_out = ""
                    if eng == "gemini":
                        raw_out = _call_gemini_api(prompt, api_key, mdl, custom_url)
                    elif eng == "claude":
                        raw_out = _call_claude_api(prompt, api_key, mdl, custom_url)
                    elif eng == "pollinations":
                        raw_out = _call_pollinations(prompt, mdl or "openai")
                    elif eng in OPENAI_COMPAT_URLS:
                        def_url, def_model = OPENAI_COMPAT_URLS[eng]
                        target_url = custom_url if (custom_url and eng in engines) else def_url
                        raw_out = _call_openai_compat(prompt, target_url, mdl or def_model, api_key)

                    cleaned = clean_generated_post_text(raw_out)
                    if cleaned and not is_refusal_or_invalid_post(cleaned):
                        return cleaned, (f"{eng}({mdl})" if mdl and len(eng_models) > 1 else eng), ""
                    errors.append(f"{eng}: 出力が拒否文または不正({cleaned[:30]})")
                except urllib.error.HTTPError as he:
                    errors.append(f"{eng}: HTTP {he.code}")
                except Exception as exc:
                    errors.append(f"{eng}: {str(exc)[:80]}")
                if try_idx < max_tries - 1:
                    time.sleep(0.6)

    return "", "", " / ".join(errors[-4:]) if errors else "APIキー設定済みのHTTPエンジンなし"


def build_compact_muse_ai_prompt(ai_cfg: Any, include_topic: bool = False, topic_override: str = "") -> str:
    """
    PC側ローカルAIが使えない場合、または muse_direct モード時に
    「AIポスト」シートの設定をコンパクトにまとめて Muse へ直接作成＋投稿依頼するプロンプトを生成。
    """
    lines = [
        "以下の設定に沿って自然な日本語のThreads投稿文を1つ作成し、確認事項や解説は書かずにそのままThreadsに投稿してください。"
    ]
    compact = str(getattr(ai_cfg, "compact_prompt", "") or getattr(ai_cfg, "full_prompt", "")).strip()
    if compact:
        lines.append("")
        lines.append(compact)
    return "\n".join(lines).strip()
