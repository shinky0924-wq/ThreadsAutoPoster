# -*- coding: utf-8 -*-
"""
AI専用ウィンドウ (ai_window.py)
========================================================================
元の ThreadsAutoPoster (threads_gui_app.py) の「AI専用Window」仕様を
PySide6 独立別ウィンドウへ完全移植したモジュール。

確実動作の仕組み:
  1. AiWebPage(QWebEnginePage) の javaScriptConsoleMessage 経由で
     [AI_WIN_EVENT] JSON を受信（PySide6 runJavaScript ローカルクロージャGC問題を完全回避）
  2. クリップボード3重回収:
     (a) JS クリップボードフック (Clipboard.prototype.writeText / write / copy)
     (b) AIのコピーボタン押下前後の Qt OSクリップボード差分 (QApplication.clipboard())
     (c) 元ツール同一の3層DOM抽出 (既知セレクタ → Duck.ai難読化対策<p>/<li> → Before/After行差分)
  3. 送信6秒後の自動再送信、および複数エンジン指定（例: duckai,gemini）の自動切替に対応
  4. 独立永続プロファイル (qt_profiles/_shared_ai_window/) ＋ Cookieバックアップでログイン維持
"""
import json
import os
import re
from collections import deque
from typing import Any, Deque, Dict, List, Optional

from PySide6.QtCore import QDateTime, Qt, QTimer, QUrl, Signal
from PySide6.QtNetwork import QNetworkCookie
from PySide6.QtWebEngineCore import (
    QWebEnginePage,
    QWebEngineProfile,
    QWebEngineScript,
    QWebEngineSettings,
)
from PySide6.QtWebEngineWidgets import QWebEngineView
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from muse_core.account_bridge import DEFAULT_UA
from muse_core.ai_post_generator import (
    clean_generated_post_text,
    is_ai_pending_placeholder,
    is_refusal_or_invalid_post,
    strip_ai_search_status_blocks,
    strip_ai_urls_and_citations,
)
from muse_core.auto_approve_js import build_stealth_js


AI_EVENT_PREFIX = "[AI_WIN_EVENT]"

LOGIN_FREE_WEB_PRIORITY: List[str] = [
    "duckai",
    "gemini",
    "venice",
    "plai",
    "deepai",
    "copilot",
]

AI_ENGINE_PRESETS: Dict[str, Dict[str, str]] = {
    # ログイン不要(優先6Web種; pollinationsはAPI側)
    "duckai": {"label": "Duck.ai (duck.ai / ログイン不要)", "url": "https://duck.ai/"},
    "gemini": {"label": "Gemini (gemini.google.com / 優先)", "url": "https://gemini.google.com/app"},
    "venice": {"label": "Venice (venice.ai / ログイン不要)", "url": "https://venice.ai/chat"},
    "plai": {"label": "Plai (plai.chat / ログイン不要)", "url": "https://plai.chat/"},
    "deepai": {"label": "DeepAI (deepai.org / ログイン不要)", "url": "https://deepai.org/chat"},
    "copilot": {"label": "Copilot (copilot.microsoft.com / ログイン不要)", "url": "https://copilot.microsoft.com/"},
    # API・その他Web
    "chatgpt": {"label": "ChatGPT (chatgpt.com)", "url": "https://chatgpt.com/"},
    "grok": {"label": "Grok (grok.com)", "url": "https://grok.com/"},
    "claude": {"label": "Claude (claude.ai)", "url": "https://claude.ai/new"},
    "perplexity": {"label": "Perplexity (perplexity.ai)", "url": "https://www.perplexity.ai/"},
    "deepseek": {"label": "DeepSeek (chat.deepseek.com)", "url": "https://chat.deepseek.com/"},
    "qwen": {"label": "Qwen (chat.qwen.ai)", "url": "https://chat.qwen.ai/"},
    "mistral": {"label": "Mistral (chat.mistral.ai)", "url": "https://chat.mistral.ai/"},
}

COPY_BTN_SELECTOR = (
    'button[aria-label*="Copy" i], button[aria-label*="コピー"], '
    'button[aria-label*="クリップボード"], button[aria-label*="clipboard" i], '
    'button[title*="Copy" i], button[title*="コピー"], '
    'button[mattooltip*="Copy" i], button[mattooltip*="コピー"], '
    'button[data-testid*="copy" i], button[data-test-id="copy-button"], '
    'button[data-copy-message], copy-button button'
)


def _build_clipboard_hook_js() -> str:
    """元ツール(threads_gui_app.py)準拠: AIサイトのコピーボタン押下内容を横取りするフック"""
    return """
    (() => {
      window.__aiAutoCapturedText = window.__aiAutoCapturedText || '';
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
        document.addEventListener('copy', (ev) => {
          try {
            const sel = window.getSelection ? String(window.getSelection() || '').trim() : '';
            if (sel) window.__aiAutoCapturedText = sel;
            if (ev && ev.clipboardData) {
              const cd = ev.clipboardData.getData('text/plain');
              if (cd && cd.trim()) window.__aiAutoCapturedText = cd.trim();
            }
          } catch (e) {}
        }, true);
      } catch (e) {}
    })();
    """


def _build_snapshot_js(token: int) -> str:
    """送信前のDOMスナップショットを console.log([AI_WIN_EVENT]) で確実に返すJS"""
    copy_sel_json = json.dumps(COPY_BTN_SELECTOR)
    return f"""
    (() => {{
      const TOKEN = {int(token)};
      const COPY_SEL = {copy_sel_json};
      function emit(obj) {{
        console.log("{AI_EVENT_PREFIX}" + JSON.stringify(Object.assign({{ type: "snapshot", token: TOKEN }}, obj)));
      }}
      try {{
        window.__aiAutoCapturedText = '';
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
          '[data-testid*="assistant"]',
          '[data-testid*="response"]',
          '[data-testid="chat-message"]',
          'article'
        ];
        function collectTexts(root) {{
          const out = [];
          for (const s of SELS) {{
            try {{
              root.querySelectorAll(s).forEach(el => {{
                const role = (el.getAttribute && (el.getAttribute('data-message-author-role') || '').toLowerCase()) || '';
                if (role === 'user') return;
                if (el.querySelector && el.querySelector('textarea, input')) return;
                const t = String(el.innerText || '').trim();
                if (t) out.push(t);
              }});
            }} catch (e) {{}}
          }}
          return out.slice(-40);
        }}
        let copyCnt = 0;
        try {{ copyCnt = document.querySelectorAll(COPY_SEL).length; }} catch (e) {{}}
        const bodyTxt = document.body ? String(document.body.innerText || '') : '';
        const bodyLines = bodyTxt.split(/\\r?\\n/).map(x => x.trim()).filter(Boolean).slice(-250);
        emit({{ selTexts: collectTexts(document), bodyLines, copyBtnCount: copyCnt }});
      }} catch (err) {{
        emit({{ selTexts: [], bodyLines: [], copyBtnCount: 0, error: String(err) }});
      }}
    }})();
    """


def _build_send_prompt_js(token: int, prompt_text: str) -> str:
    """初回同意解除＋プロンプト入力＋送信し、結果を console.log([AI_WIN_EVENT]) で返すJS"""
    p_json = json.dumps(prompt_text, ensure_ascii=False)
    return f"""
    (() => {{
      const TOKEN = {int(token)};
      const PROMPT = {p_json};
      function emit(obj) {{
        console.log("{AI_EVENT_PREFIX}" + JSON.stringify(Object.assign({{ type: "send_result", token: TOKEN }}, obj)));
      }}
      try {{
        // Duck.ai などの初回同意・開始ボタンがあれば自動クリック
        try {{
          const btns = Array.from(document.querySelectorAll("button"));
          for (const b of btns) {{
            const t = (b.innerText || "").trim().toLowerCase();
            if (
              t === "get started" || t === "i agree" || t === "agree and continue" ||
              t === "同意する" || t === "同意して続ける" || t === "始める" || t === "次へ" || t === "続行"
            ) {{
              const r = b.getBoundingClientRect();
              if (r.width > 20 && r.height > 15) {{
                b.click();
                break;
              }}
            }}
          }}
        }} catch (e) {{}}

        function isVisible(el) {{
          if (!el || !el.isConnected) return false;
          const st = window.getComputedStyle(el);
          if (!st || st.display === "none" || st.visibility === "hidden" || parseFloat(st.opacity || "1") <= 0.05) return false;
          const r = el.getBoundingClientRect();
          return r.width > 24 && r.height > 14;
        }}

        const inputSels = [
          "textarea#chat-input:not([readonly]):not([disabled])",
          "textarea[name='prompt']:not([readonly]):not([disabled])",
          "textarea[name='user-prompt']:not([readonly]):not([disabled])",
          "textarea#prompt-textarea:not([readonly]):not([disabled])",
          "textarea#userInput:not([readonly]):not([disabled])",
          "textarea[name='input']:not([readonly]):not([disabled])",
          "rich-textarea .ql-editor[contenteditable='true']",
          "rich-textarea div[contenteditable='true']",
          ".ql-editor[contenteditable='true']",
          "div#prompt-textarea[contenteditable='true']",
          "textarea[placeholder*='Chat' i]:not([readonly]):not([disabled])",
          "textarea[placeholder*='Ask' i]:not([readonly]):not([disabled])",
          "textarea[placeholder*='Message' i]:not([readonly]):not([disabled])",
          "textarea[placeholder*='質問']:not([readonly]):not([disabled])",
          "textarea[placeholder*='返信']:not([readonly]):not([disabled])",
          "textarea[placeholder*='メッセージ']:not([readonly]):not([disabled])",
          "textarea:not([readonly]):not([disabled]):not(#chat-memory-profile)",
          "[contenteditable='true'][role='textbox']:not([aria-readonly='true'])",
          "div[contenteditable='true']:not([aria-readonly='true'])",
          "[role='textbox']:not([readonly]):not([aria-readonly='true'])"
        ];

        let inputEl = null;
        for (const sel of inputSels) {{
          try {{
            const list = Array.from(document.querySelectorAll(sel));
            for (const el of list) {{
              if (el.disabled || el.readOnly) continue;
              if (isVisible(el)) {{
                inputEl = el;
                break;
              }}
            }}
            if (inputEl) break;
          }} catch (e) {{}}
        }}

        if (!inputEl) {{
          emit({{ ok: false, reason: "AI入力欄が見つかりません（ログイン画面または読み込み中の可能性があります）" }});
          return;
        }}

        inputEl.scrollIntoView({{ behavior: "smooth", block: "center" }});
        inputEl.focus();
        inputEl.click();

        const tag = (inputEl.tagName || "").toUpperCase();
        if (tag === "TEXTAREA" || tag === "INPUT") {{
          const proto = tag === "TEXTAREA"
            ? window.HTMLTextAreaElement.prototype
            : window.HTMLInputElement.prototype;
          const desc = Object.getOwnPropertyDescriptor(proto, "value");
          if (desc && desc.set) {{
            desc.set.call(inputEl, PROMPT);
          }} else {{
            inputEl.value = PROMPT;
          }}
          inputEl.dispatchEvent(new InputEvent("input", {{ bubbles: true, inputType: "insertText", data: PROMPT }}));
          inputEl.dispatchEvent(new Event("change", {{ bubbles: true }}));
        }} else {{
          const sel = window.getSelection();
          const range = document.createRange();
          range.selectNodeContents(inputEl);
          sel.removeAllRanges();
          sel.addRange(range);
          let inserted = false;
          try {{
            inserted = document.execCommand("insertText", false, PROMPT);
          }} catch (e) {{}}
          if (!inserted) {{
            inputEl.textContent = PROMPT;
            inputEl.dispatchEvent(new InputEvent("input", {{ bubbles: true, inputType: "insertText", data: PROMPT }}));
          }}
        }}

        window.setTimeout(() => {{
          const sendSels = [
            "button#chatSubmitButton",
            "#chatSubmitButton",
            "button#send-btn",
            "#send-btn",
            "button.send-button",
            "button[data-test-id='send-button']",
            "button[data-testid='send-button']",
            "button[data-testid*='submit' i]",
            "button[data-testid*='send' i]",
            "button[aria-label*='プロンプトを送信']",
            "button[aria-label*='送信']",
            "button[aria-label*='Send' i]",
            "button[aria-label*='Submit' i]",
            "button[title*='送信']",
            "button[title*='Send' i]",
            "form button[type='submit']",
            "button[type='submit']"
          ];
          for (const sel of sendSels) {{
            try {{
              const nodes = Array.from(document.querySelectorAll(sel));
              for (let i = nodes.length - 1; i >= 0; i--) {{
                const b = nodes[i];
                if (b.disabled || b.getAttribute("aria-disabled") === "true") continue;
                if (!isVisible(b)) continue;
                b.click();
                return;
              }}
            }} catch (e) {{}}
          }}
          inputEl.focus();
          const ev = {{ key: "Enter", code: "Enter", keyCode: 13, which: 13, bubbles: true, cancelable: true }};
          inputEl.dispatchEvent(new KeyboardEvent("keydown", ev));
          inputEl.dispatchEvent(new KeyboardEvent("keypress", ev));
          inputEl.dispatchEvent(new KeyboardEvent("keyup", ev));
        }}, 450);

        emit({{ ok: true, reason: "sent" }});
      }} catch (err) {{
        emit({{ ok: false, reason: "送信JSエラー: " + String(err) }});
      }}
    }})();
    """


def _build_retry_submit_js() -> str:
    """送信6秒後も入力欄に本文が残っていた場合だけ1回だけ再送信するJS"""
    return """
    (() => {
      try {
        function isVisible(el) {
          if (!el || !el.isConnected) return false;
          const st = window.getComputedStyle(el);
          if (!st || st.display === "none" || st.visibility === "hidden" || parseFloat(st.opacity || "1") <= 0.05) return false;
          const r = el.getBoundingClientRect();
          return r.width > 12 && r.height > 12;
        }
        const inp = document.querySelector("textarea, [contenteditable='true'][role='textbox'], rich-textarea .ql-editor[contenteditable='true'], #prompt-textarea");
        if (!inp || !isVisible(inp)) return;
        const curVal = ((inp.tagName === "TEXTAREA" || inp.tagName === "INPUT") ? (inp.value || "") : (inp.innerText || "")).trim();
        if (curVal.length < 20) return;
        const sendSels = [
          "button#chatSubmitButton", "button.send-button", "button[data-testid='send-button']",
          "button[data-testid*='submit' i]", "button[aria-label*='送信']", "button[aria-label*='Send' i]",
          "form button[type='submit']", "button[type='submit']"
        ];
        for (const sel of sendSels) {
          const nodes = Array.from(document.querySelectorAll(sel));
          for (let i = nodes.length - 1; i >= 0; i--) {
            const b = nodes[i];
            if (b.disabled || b.getAttribute("aria-disabled") === "true" || !isVisible(b)) continue;
            b.click();
            return;
          }
        }
        inp.focus();
        const ev = { key: "Enter", code: "Enter", keyCode: 13, which: 13, bubbles: true, cancelable: true };
        inp.dispatchEvent(new KeyboardEvent("keydown", ev));
        inp.dispatchEvent(new KeyboardEvent("keyup", ev));
      } catch (e) {}
    })();
    """


def _build_evaluate_output_js(
    token: int,
    prompt_text: str,
    before_snap: Dict[str, Any],
    allow_body_diff: bool = True,
    event_type: str = "poll_result",
) -> str:
    """元ツール(threads_gui_app.py)の3層抽出＋コピーボタン検知を console.log([AI_WIN_EVENT]) で返すJS"""
    args_json = json.dumps(
        {
            "token": int(token),
            "eventType": event_type,
            "copySel": COPY_BTN_SELECTOR,
            "beforeSelTexts": before_snap.get("selTexts", []) if isinstance(before_snap, dict) else [],
            "beforeBodyLines": before_snap.get("bodyLines", []) if isinstance(before_snap, dict) else [],
            "beforeCopyBtnCount": int(before_snap.get("copyBtnCount", 0) or 0) if isinstance(before_snap, dict) else 0,
            "promptText": prompt_text or "",
            "allowBodyDiff": bool(allow_body_diff),
        },
        ensure_ascii=False,
    )
    return f"""
    (() => {{
      const args = {args_json};
      function emit(obj) {{
        console.log("{AI_EVENT_PREFIX}" + JSON.stringify(Object.assign({{ type: args.eventType, token: args.token }}, obj)));
      }}
      try {{
        const beforeSelCounts = Object.create(null);
        for (const t of (args.beforeSelTexts || [])) {{
          beforeSelCounts[t] = (beforeSelCounts[t] || 0) + 1;
        }}
        const beforeBodyCounts = Object.create(null);
        for (const ln of (args.beforeBodyLines || [])) {{
          beforeBodyCounts[ln] = (beforeBodyCounts[ln] || 0) + 1;
        }}
        const promptFull = String(args.promptText || '');
        const promptCompact = promptFull.replace(/\\s+/g, '');
        const promptLines = promptFull.split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
        const promptLineSet = new Set(promptLines);
        const promptHeaderRe = /^【(?:導入文|導入文（固定プロンプト）|固定プロンプト（冒頭指示）|固定プロンプト\\(冒頭指示\\)|固定プロンプト|冒頭指示|あなたの役割|役割|キャラ設定|ターゲット層|ポストの目的|投稿の目的|アカウント知識DB|自店の強み・アピールポイント（USP）|自店の強み・アピールポイント\\(USP\\)|投稿テーマ（切り口）|投稿テーマ\\(切り口\\)|具体的なCTA（行動喚起）|具体的なCTA\\(行動喚起\\)|口調・文体ルール|今回のポスト条件・依頼内容|ポスト作成指示|プロンプト|作成方針（自動選定）|作成方針\\(自動選定\\)|作成方針|お手本サンプル|NGルール|出力ルール|今回の個別作成指示・テーマ)】/;
        const endMarker = '選んだ1つのポストの本文のみを出力してください。';
        const anchorCandidates = [
          '※出力は投稿するメッセージ本文のみ',
          ...promptLines.filter(x => x.length >= 10).slice(-4),
          endMarker
        ];
        const uiNoise = new Set([
          'copy', 'コピー', 'コピーしました', 'copied', 'regenerate', '再生成',
          'like', 'dislike', 'share', '共有', 'edit', '編集', 'send', '送信',
          'stop', '停止', '中止', 'new chat', '新しいチャット', '新しいボイスチャット', '新しい画像',
          'チャット', 'チャットを新規作成', '画像', '設定', '設定・その他', 'free', '(duckduckgo)',
          'アプリをダウンロード', 'アプリを入手', 'ログイン', 'gemini について', '定期購入', 'ビジネス向け',
          '他のaiモデルに質問', 'ask another ai model', 'ask another model',
          '返信...', 'ツール', '速い', '自動モード', 'gemini に相談',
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
        const modelBadgeRe = /^(?:gpt-[\\w.-]+|claude[\\s-][\\w.-]+|gemini[\\s-][\\w.-]+|llama[\\s-][\\w.-]+|mixtral[\\s-][\\w.-]+|mistral[\\s-][\\w.-]+|qwen[\\s-]?[\\w.-]+|deepseek[\\s-]?[\\w.-]+|grok[\\s-]?[\\w.-]+|o[134](?:-[\\w.-]+)?)(?:\\s+[a-z0-9._-]+){{0,3}}$/i;
        const disclaimerRe = /すべてのチャットは非公開|aiは間違える可能性|all chats are private|ai can make mistakes|check important info|gemini\\s*は\\s*(?:ai\\s*であり|不正確な)|gemini\\s*can\\s*make\\s*mistakes|double-check\\s*it|生成された回答を再確認|ログインすると、google|アクティビティを保存するには/i;
        const siteErrorRe = /something went wrong|too many requests|rate limit|an error occurred|try again later|エラーが発生|しばらくしてからもう一度|制限に達しました/i;
        const activePendingLineRe = /^(?:[🌐🔍🔎💭🤔⏳✨•・\\-\\s]*)(?:(?:ウェブ|web|インターネット|ネット|xのポスト|ポスト|ページ)?を?検索(?:中|しています|を実行中|結果を取得中)|(?:ページ|サイト|情報源|ソース|リンク|資料|参照先|検索結果)を?(?:読み込み|読込|確認|取得|分析|調べ)(?:中|しています)|\\d+\\s*件の(?:ウェブ)?(?:ページ|サイト|ソース|ポスト)を検索(?:中|しています)|思考中|考え中|考えています|深く考えています|深度思考|正在思考|联网搜索|思考プロセス(?:を表示)?|推論中|分析中|生成中|作成中|準備中|処理中|読み込み中|読込中|調べています|(?:gemini\\s*は)?(?:応答|回答|文章)を(?:生成|作成)しています|少々お待ちください|しばらくお待ちください|ちょっと待ってください|searching(?:\\s+(?:the\\s+web|for\\s*:?))?|browsing(?:\\s+the\\s+web)?|reading(?:\\s+sources)?|checking\\s+sources|looking\\s+up|fetching|deepsearch|pro\\s+search|show\\s+thinking|thought\\s+process|thinking(?:\\s+for\\s+[\\w\\s.]+)?|thought\\s+for\\s+[\\w\\s.]+|reasoning|analyzing|generating(?:\\s+(?:your\\s+|answers?\\s+for\\s+you|response))?|loading|preparing|processing|just\\s+a\\s+(?:moment|second)|please\\s+wait)[.。…!！:：\\s]*$/i;
        const searchDoneLineRe = /^(?:[🌐🔍🔎✓✔•・\\-\\s]*)(?:検索済み|ウェブを検索しました|webを検索しました|web検索結果|検索結果|已深度思考|\\d+\\s*秒間?思考しました|\\d+\\s*件の(?:結果|ソース|サイト|ページ)(?:を確認しました)?|searched(?:\\s+the\\s+web)?|reviewed\\s+\\d+\\s+sources?|web\\s+search\\s+results?|results?\\s+found|\\d+\\s+(?:sources?|web\\s+pages?|x\\s+posts?)|steps?|ステップ|ソース)[.。:：\\s]*$/i;
        const sourceHdrLineRe = /^(?:[#>*\\s【\\[]*(?:さらに詳しく|もっと詳しく|詳しく(?:見る|読む)|詳細を?(?:見る|確認)|出典|ソース|参考(?:資料|文献|リンク|URL|サイト|記事|ページ)?|参照(?:元)?|引用(?:元)?|情報源|関連(?:リンク|記事|情報|URL|サイト|ページ)?|Learn\\s+more|Read\\s+more|Further\\s+reading|Related(?:\\s+(?:articles?|links?|topics?))?|Sources?|References?|Citations?|Links?)[】\\]*\\s:：]*)$/i;
        const rawUrlRe = /https?:\\/\\/[^\\s<>"'\\]\\)）」』】、。！？]+/gi;
        const wwwUrlRe = /\\bwww\\.[a-z0-9-]+(?:\\.[a-z0-9-]+)+(?:\\/[^\\s<>"'\\]\\)）」』】、。！？]*)?/gi;

        const SKIP_TAGS = new Set(['SCRIPT', 'STYLE', 'NOSCRIPT', 'TEMPLATE', 'SVG', 'TEXTAREA', 'INPUT', 'SELECT', 'OPTION', 'CANVAS', 'IFRAME']);
        const BLOCK_TAGS = new Set(['P', 'DIV', 'LI', 'BR', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE', 'PRE', 'SECTION', 'ARTICLE', 'TR', 'DT', 'DD']);
        let sawActivePendingStatus = false;

        function extractLiveText(rootNode) {{
          if (!rootNode) return '';
          const parts = [];
          function walk(node, inPre) {{
            if (!node) return;
            const nt = node.nodeType;
            if (nt === 3) {{
              const rawVal = node.nodeValue || '';
              const v = inPre ? rawVal : rawVal.replace(/[\\r\\n\\t ]+/g, ' ');
              if (v && (inPre || v.trim())) parts.push(v);
              return;
            }}
            if (nt !== 1 && nt !== 11) return;
            if (nt === 1) {{
              const tag = (node.tagName || '').toUpperCase();
              if (SKIP_TAGS.has(tag)) return;
              if (tag === 'BUTTON' || tag === 'NAV' || tag === 'HEADER' || tag === 'FOOTER' || tag === 'ASIDE' || tag === 'DETAILS' || tag === 'SUMMARY' || tag === 'MODEL-THOUGHTS') {{
                if (tag === 'MODEL-THOUGHTS' || tag === 'DETAILS') sawActivePendingStatus = true;
                return;
              }}
              if (node.hidden || (node.getAttribute && node.getAttribute('aria-hidden') === 'true')) return;
              const cls = node.classList;
              if (cls && (cls.contains('sr-only') || cls.contains('visually-hidden'))) return;
              const clsStr = typeof node.className === 'string' ? node.className.toLowerCase() : '';
              const tidStr = (node.getAttribute && (node.getAttribute('data-testid') || node.getAttribute('data-test-id') || '').toLowerCase()) || '';
              if (
                tidStr.includes('thinking') || tidStr.includes('reasoning') || tidStr.includes('thought') ||
                clsStr.includes('ds-think') || clsStr.includes('think-content') || clsStr.includes('thought-process') ||
                clsStr.includes('thinking-block') || clsStr.includes('reasoning-content')
              ) {{
                if (!(node.querySelector && node.querySelector('.markdown, .prose, .ds-markdown, message-content'))) {{
                  sawActivePendingStatus = true;
                  return;
                }}
              }}
              if (tidStr.includes('citation') || tidStr.includes('source') || tidStr.includes('related') || tidStr.includes('search-query') || tidStr.includes('web-search') || clsStr.includes('citation') || clsStr.includes('source-chip') || clsStr.includes('source-card') || clsStr.includes('grounding') || clsStr.includes('footnote')) return;
              if (tag === 'A' && node.getAttribute && node.getAttribute('target') === '_blank') {{
                const aTxt = String(node.textContent || '').trim();
                if (aTxt.length <= 32 && (/^(?:wikipedia|ウィキペディア|\+?\d+|\[\d+\]|出典|参考|ソース)$/i.test(aTxt) || /^[a-z0-9.-]+\.[a-z]{2,}(?:\/\S*)?$/i.test(aTxt))) return;
              }}
              if (tag === 'SUP' && /^\\s*(?:\\[?\\d{{1,3}}\\]?|\\+\\d+)\\s*$/.test(node.textContent || '')) return;
              const role = node.getAttribute ? (node.getAttribute('role') || '').toLowerCase() : '';
              if (role === 'button' && !(node.querySelector && node.querySelector('p, article, .markdown, .prose, blockquote'))) return;
              try {{
                const cs = window.getComputedStyle(node);
                if (cs && (cs.display === 'none' || cs.visibility === 'hidden')) return;
              }} catch (e) {{}}
              const isBlock = BLOCK_TAGS.has(tag);
              const childPre = inPre || tag === 'PRE';
              if (isBlock) parts.push('\\n');
              if (node.shadowRoot) walk(node.shadowRoot, childPre);
              for (let c = node.firstChild; c; c = c.nextSibling) walk(c, childPre);
              if (isBlock) parts.push('\\n');
              return;
            }}
            for (let c = node.firstChild; c; c = c.nextSibling) walk(c, inPre);
          }}
          walk(rootNode, false);
          let res = parts.join('').replace(/[ \\t\\r\\f\\v]+/g, ' ').replace(/ *\\n */g, '\\n').replace(/\\n{{3,}}/g, '\\n\\n').trim();
          if (!res && rootNode.innerText) res = String(rootNode.innerText || '').trim();
          return res;
        }}

        function cleanCandidate(raw) {{
          let t = String(raw || '').trim();
          if (!t) return '';
          const tCompact = t.replace(/\\s+/g, '');
          if (tCompact.length >= 6 && promptCompact.includes(tCompact)) return '';
          let cutPos = -1;
          const markerIdx = t.lastIndexOf(endMarker);
          if (markerIdx !== -1) cutPos = Math.max(cutPos, markerIdx + endMarker.length);
          for (let k = promptLines.length - 1; k >= Math.max(0, promptLines.length - 8); k--) {{
            const pl = promptLines[k];
            if (pl && pl.length >= 8) {{
              const lpIdx = t.lastIndexOf(pl);
              if (lpIdx !== -1) cutPos = Math.max(cutPos, lpIdx + pl.length);
            }}
          }}
          if (cutPos > 0) {{
            const after = t.slice(cutPos).trim();
            if (after.length < 4) return '';
            t = after;
          }}
          const outLines = [];
          let nonEmptyCount = 0;
          let inSourceBlock = false;
          let inSearchBlock = false;
          let localActiveStatus = false;
          const isSearchQueryLine = (lineStr) => {{
            if (!lineStr || lineStr.length > 85) return false;
            if (/[。！？!?、]/.test(lineStr)) return false;
            const toks = lineStr.split(/[\\s\\u3000]+/).filter(Boolean);
            return toks.length >= 3 && lineStr.length <= 80;
          }};
          for (const line of t.split(/\\r?\\n/)) {{
            let s = line.trim();
            if (!s) {{
              inSearchBlock = false;
              if (outLines.length > 0 && outLines[outLines.length - 1] !== '') outLines.push('');
              continue;
            }}
            if (activePendingLineRe.test(s)) {{ localActiveStatus = true; inSearchBlock = true; continue; }}
            if (searchDoneLineRe.test(s)) {{ inSearchBlock = true; continue; }}
            if (inSearchBlock) {{
              if (!/[。！？!?]/.test(s) && s.length <= 80) continue;
              inSearchBlock = false;
            }}
            if (sourceHdrLineRe.test(s)) {{ inSourceBlock = true; continue; }}
            if (inSourceBlock) {{
              if (!/[。！？!?]/.test(s) && s.length <= 100) continue;
              inSourceBlock = false;
            }}
            rawUrlRe.lastIndex = 0;
            wwwUrlRe.lastIndex = 0;
            s = s.replace(rawUrlRe, '').replace(wwwUrlRe, '').replace(/(?:\\[\\d{{1,2}}(?:\\s*,\\s*\\d{{1,2}})*\\])+/g, '').replace(/[ \\t]{{2,}}/g, ' ').trim();
            if (!s) continue;
            nonEmptyCount++;
            const sCompact = s.replace(/\\s+/g, '');
            if (promptLineSet.has(s) || (sCompact.length >= 6 && promptCompact.includes(sCompact)) || promptHeaderRe.test(s) || s.includes('※出力は投稿するメッセージ本文のみ')) continue;
            if (uiNoise.has(s.toLowerCase()) || uiNoise.has(s)) continue;
            if (disclaimerRe.test(s)) continue;
            if (s.length <= 36 && modelBadgeRe.test(s)) continue;
            outLines.push(s);
          }}
          if (localActiveStatus) sawActivePendingStatus = true;
          const joined = outLines.join('\\n').trim();
          if (!joined || (nonEmptyCount > 0 && outLines.length === 0)) return '';
          if (outLines.filter(Boolean).length <= 2 && isSearchQueryLine(joined.replace(/\\n+/g, ' '))) {{
            sawActivePendingStatus = true;
            return '';
          }}
          if (localActiveStatus && (joined.replace(/\\s+/g, '').length < 40 || !/[。！？!?]/.test(joined))) return '';
          const jCompact = joined.replace(/\\s+/g, '');
          if (jCompact.length >= 6 && promptCompact.includes(jCompact)) return '';
          return joined;
        }}

        function findLastPromptAnchorNode() {{
          if (!document.body) return null;
          let anchorEl = null;
          try {{
            const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, null);
            let tn;
            while ((tn = walker.nextNode())) {{
              const val = (tn.nodeValue || '').trim();
              if (val.length < 6) continue;
              const par = tn.parentElement;
              if (!par) continue;
              if (par.closest('textarea, input, nav, header, footer, aside, script, style')) continue;
              for (const anc of anchorCandidates) {{
                if (anc && val.includes(anc)) {{
                  anchorEl = par;
                  break;
                }}
              }}
            }}
          }} catch (e) {{}}
          return anchorEl;
        }}

        const promptAnchorEl = findLastPromptAnchorNode();
        function isStrictlyAfterPrompt(node) {{
          if (!promptAnchorEl || !node) return true;
          if (promptAnchorEl === node || promptAnchorEl.contains(node) || (node.contains && node.contains(promptAnchorEl))) return false;
          try {{ return !!(promptAnchorEl.compareDocumentPosition(node) & 4); }} catch (e) {{ return true; }}
        }}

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

        function getSearchRoots() {{
          const roots = [document];
          const seen = new Set(roots);
          for (let i = 0; i < roots.length; i++) {{
            try {{
              const all = roots[i].querySelectorAll('*');
              for (let j = 0; j < all.length; j++) {{
                const sr = all[j].shadowRoot;
                if (sr && !seen.has(sr)) {{ seen.add(sr); roots.push(sr); }}
              }}
            }} catch (e) {{}}
          }}
          return roots;
        }}
        const searchRoots = getSearchRoots();
        function queryAllDeep(sel, out) {{
          for (const r of searchRoots) {{
            try {{ r.querySelectorAll(sel).forEach(el => out.push(el)); }} catch (e) {{}}
          }}
        }}

        let bestText = '';
        let method = 'none';

        // 優先1: 送信済みプロンプトより後ろの既知AIセレクタ
        for (const passStrict of (promptAnchorEl ? [true, false] : [false])) {{
          for (const sel of SPECIFIC_SELS) {{
            const els = [];
            queryAllDeep(sel, els);
            const candList = [];
            for (const el of els) {{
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
            }}
            if (candList.length > 0) {{
              bestText = candList[candList.length - 1];
              method = 'sel:' + sel;
              break;
            }}
          }}
          if (bestText) break;
        }}

        // 優先2: Duck.ai等のクラス名難読化対策 — プロンプト要素より後ろの <p>/<li>/<blockquote>/<pre> 段落結合
        if (!bestText && promptAnchorEl) {{
          const postParts = [];
          try {{
            const blocks = document.body.querySelectorAll('p, li, blockquote, pre');
            for (const b of blocks) {{
              if (!isStrictlyAfterPrompt(b)) continue;
              if (b.closest('nav, header, footer, aside, button, form, textarea, input')) continue;
              const txt = extractLiveText(b);
              if (txt) postParts.push(txt);
            }}
          }} catch (e) {{}}
          const postClean = cleanCandidate(postParts.join('\\n'));
          if (postClean.length >= 10) {{
            bestText = postClean;
            method = 'after_prompt_blocks';
          }}
        }}

        // 優先3: ページ全体のBefore/After行差分フォールバック
        if (!bestText && args.allowBodyDiff) {{
          let combinedBody = document.body ? extractLiveText(document.body) : '';
          for (const r of searchRoots) {{
            if (r !== document) combinedBody += '\\n' + extractLiveText(r);
          }}
          const curLines = combinedBody.split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
          const usedBefore = Object.assign(Object.create(null), beforeBodyCounts);
          const diffLines = [];
          for (const ln of curLines) {{
            if (usedBefore[ln] && usedBefore[ln] > 0) {{
              usedBefore[ln] -= 1;
              continue;
            }}
            diffLines.push(ln);
          }}
          const diffClean = cleanCandidate(diffLines.join('\\n'));
          if (diffClean.length >= 10) {{
            bestText = diffClean;
            method = 'body_diff';
          }}
        }}

        function isTrulyActiveStop(el) {{
          try {{
            if (el.disabled || el.getAttribute('aria-disabled') === 'true') return false;
            if (el.closest && el.closest('[aria-hidden="true"], [hidden], [inert], nav, header, aside')) return false;
            const cs = window.getComputedStyle(el);
            if (!cs || cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') <= 0.05) return false;
            const rect = el.getBoundingClientRect();
            return !!(rect && rect.width > 2 && rect.height > 2);
          }} catch (e) {{ return false; }}
        }}

        let isGenerating = sawActivePendingStatus;
        const stopEls = [];
        queryAllDeep('button[aria-label*="Stop" i], button[aria-label*="Cancel" i], button[aria-label*="停止"], button[aria-label*="中止"], button[aria-label*="中断"], button[title*="Stop" i], button[title*="Cancel" i], button[title*="停止"], button[mattooltip*="停止"], button[mattooltip*="Stop" i], button[data-testid="stop-button"], button[data-testid*="stop" i], [role="button"][data-testid*="stop" i], [data-streaming="true"], [data-is-streaming="true"], [aria-busy="true"], [role="progressbar"], mat-progress-spinner, .result-streaming, [class*="streaming" i], .typing-indicator, [class*="thinking-indicator" i], [class*="loading-dots" i]', stopEls);
        if (!isGenerating) {{
          for (const se of stopEls) {{
            if (isTrulyActiveStop(se)) {{ isGenerating = true; break; }}
          }}
        }}

        function isUserMessageCopyBtn(b) {{
          try {{
            if (promptAnchorEl && !isStrictlyAfterPrompt(b)) return true;
            if (b.closest && b.closest('user-query, .user-query, [data-message-author-role="user"], [data-testid*="user-message" i], [data-testid*="human" i], [class*="user-message" i], [class*="user-query" i]')) return true;
            let p = b.parentElement;
            for (let d = 0; d < 6 && p; d++, p = p.parentElement) {{
              const tagL = (p.tagName || '').toLowerCase();
              const rAttr = (p.getAttribute && (p.getAttribute('data-message-author-role') || '')).toLowerCase();
              const tAttr = (p.getAttribute && (p.getAttribute('data-testid') || '')).toLowerCase();
              if (tagL === 'user-query' || rAttr === 'user' || (tAttr.includes('user') && !tAttr.includes('assistant'))) return true;
              if (p.querySelector && p.querySelector('button[aria-label*="Edit" i], button[aria-label*="編集"], button[title*="Edit" i], button[title*="編集"], button[mattooltip*="Edit" i], button[mattooltip*="編集"]')) {{
                const hasReplyMarker = p.querySelector('[data-message-author-role="assistant"], model-response, button[aria-label*="Bad" i], button[aria-label*="Thumbs" i], button[aria-label*="Good" i], button[aria-label*="良い"], button[aria-label*="悪い"]');
                if (!hasReplyMarker && !String(p.innerText || '').includes('他のAIモデル')) return true;
              }}
            }}
          }} catch (e) {{}}
          return false;
        }}

        const copyBtns = [];
        queryAllDeep(args.copySel, copyBtns);
        const visibleCopyBtns = copyBtns.filter(b => {{
          try {{
            if (b.disabled || b.getAttribute('aria-disabled') === 'true') return false;
            const cs = window.getComputedStyle(b);
            if (!cs || cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') <= 0.05) return false;
            const r = b.getBoundingClientRect();
            if (!r || r.width <= 0 || r.height <= 0) return false;
            if (isUserMessageCopyBtn(b)) return false;
            return true;
          }} catch (e) {{ return false; }}
        }});
        const hasNewCopyBtn = visibleCopyBtns.length > (args.beforeCopyBtnCount || 0) || (!!promptAnchorEl && visibleCopyBtns.length > 0);

        let siteError = '';
        if (!bestText) {{
          const bodyLow = (document.body ? (document.body.innerText || '') : '').toLowerCase();
          if (siteErrorRe.test(bodyLow)) siteError = 'site_error';
        }}

        emit({{
          text: bestText,
          isGenerating,
          hasNewCopyBtn,
          copyBtnCount: visibleCopyBtns.length,
          siteError,
          method
        }});
      }} catch (err) {{
        emit({{ text: '', isGenerating: false, hasNewCopyBtn: false, copyBtnCount: 0, siteError: '', error: String(err) }});
      }}
    }})();
    """


def _build_click_copy_button_js(token: int, prompt_text: str, is_probe: bool = False) -> str:
    """最新AI回答のコピーボタンをクリックし、250ms後に横取りテキストを console.log([AI_WIN_EVENT]) で返すJS"""
    args_json = json.dumps(
        {
            "token": int(token),
            "promptText": prompt_text or "",
            "copySel": COPY_BTN_SELECTOR,
            "isProbe": bool(is_probe),
        },
        ensure_ascii=False,
    )
    return f"""
    (() => {{
      const args = {args_json};
      function emit(obj) {{
        console.log("{AI_EVENT_PREFIX}" + JSON.stringify(Object.assign({{ type: "copy_result", token: args.token, isProbe: args.isProbe }}, obj)));
      }}
      try {{
        window.__aiAutoCapturedText = '';
        const promptLines = String(args.promptText || '').split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
        const anchorCandidates = [
          '※出力は投稿するメッセージ本文のみ',
          ...promptLines.filter(x => x.length >= 10).slice(-4),
          '選んだ1つのポストの本文のみを出力してください。'
        ];
        let promptAnchorEl = null;
        try {{
          const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, null);
          let tn;
          while ((tn = walker.nextNode())) {{
            const val = (tn.nodeValue || '').trim();
            if (val.length < 6) continue;
            const par = tn.parentElement;
            if (!par || par.closest('textarea, input, nav, header, footer, aside, script, style')) continue;
            for (const anc of anchorCandidates) {{
              if (anc && val.includes(anc)) {{ promptAnchorEl = par; break; }}
            }}
          }}
        }} catch (e) {{}}
        function isStrictlyAfterPrompt(node) {{
          if (!promptAnchorEl || !node) return true;
          if (promptAnchorEl === node || promptAnchorEl.contains(node) || (node.contains && node.contains(promptAnchorEl))) return false;
          try {{ return !!(promptAnchorEl.compareDocumentPosition(node) & 4); }} catch (e) {{ return true; }}
        }}
        function collectCopyBtns(root, out) {{
          try {{ root.querySelectorAll(args.copySel).forEach(el => out.push(el)); }} catch (e) {{}}
          try {{ root.querySelectorAll('*').forEach(el => {{ if (el.shadowRoot) collectCopyBtns(el.shadowRoot, out); }}); }} catch (e) {{}}
        }}
        function isUserCopyBtn(b) {{
          try {{
            if (promptAnchorEl && !isStrictlyAfterPrompt(b)) return true;
            if (b.closest && b.closest('user-query, .user-query, [data-message-author-role="user"], [data-testid*="user-message" i], [data-testid*="human" i], [class*="user-message" i], [class*="user-query" i]')) return true;
            let p = b.parentElement;
            for (let d = 0; d < 6 && p; d++, p = p.parentElement) {{
              const tagL = (p.tagName || '').toLowerCase();
              const rAttr = (p.getAttribute && (p.getAttribute('data-message-author-role') || '')).toLowerCase();
              const tAttr = (p.getAttribute && (p.getAttribute('data-testid') || '')).toLowerCase();
              if (tagL === 'user-query' || rAttr === 'user' || (tAttr.includes('user') && !tAttr.includes('assistant'))) return true;
              if (p.querySelector && p.querySelector('button[aria-label*="Edit" i], button[aria-label*="編集"], button[title*="Edit" i], button[title*="編集"], button[mattooltip*="Edit" i], button[mattooltip*="編集"]')) {{
                const hasReply = p.querySelector('[data-message-author-role="assistant"], model-response, button[aria-label*="Bad" i], button[aria-label*="Thumbs" i], button[aria-label*="Good" i], button[aria-label*="良い"], button[aria-label*="悪い"]');
                if (!hasReply && !String(p.innerText || '').includes('他のAIモデル')) return true;
              }}
            }}
          }} catch (e) {{}}
          return false;
        }}
        const allBtns = [];
        collectCopyBtns(document, allBtns);
        const visBtns = allBtns.filter(b => {{
          try {{
            if (b.disabled || b.getAttribute('aria-disabled') === 'true') return false;
            const cs = window.getComputedStyle(b);
            if (!cs || cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') <= 0.05) return false;
            const r = b.getBoundingClientRect();
            if (!r || r.width <= 0 || r.height <= 0) return false;
            if (b.closest && b.closest('pre, code, [data-message-author-role="user"]')) return false;
            if (isUserCopyBtn(b)) return false;
            return true;
          }} catch (e) {{ return false; }}
        }});
        const targetBtn = visBtns.length > 0 ? visBtns[visBtns.length - 1] : null;
        if (!targetBtn) {{
          emit({{ clicked: false, captured: '' }});
          return;
        }}
        targetBtn.scrollIntoView({{ block: 'center' }});
        targetBtn.click();
        window.setTimeout(() => {{
          emit({{ clicked: true, captured: String(window.__aiAutoCapturedText || '').trim() }});
        }}, 280);
      }} catch (err) {{
        emit({{ clicked: false, captured: '', error: String(err) }});
      }}
    }})();
    """


class AiWebPage(QWebEnginePage):
    """console.log([AI_WIN_EVENT]...) を確実に Python 側へ橋渡しする専用ページ"""

    ai_event_received = Signal(dict)

    def javaScriptConsoleMessage(self, level, message, lineNumber, sourceID):
        if isinstance(message, str) and message.startswith(AI_EVENT_PREFIX):
            try:
                data = json.loads(message[len(AI_EVENT_PREFIX):])
                if isinstance(data, dict):
                    self.ai_event_received.emit(data)
                    return
            except Exception:
                pass
        super().javaScriptConsoleMessage(level, message, lineNumber, sourceID)


class DedicatedAiWindow(QWidget):
    """元ツール準拠: 別ウィンドウでAIポストを生成する専用ブラウザウィンドウ（完了後自動終了・必要時自動再起動対応）"""

    generation_finished = Signal(str, str, bool, str, str)  # account_id, request_id, ok, text_or_err, engine_used
    log_message = Signal(str)
    idle_ready_to_close = Signal()

    def __init__(
        self,
        base_dir: str,
        parent: Optional[QWidget] = None,
        auto_close_after_finish: bool = True,
        auto_close_delay_sec: int = 3,
    ):
        super().__init__(parent, Qt.Window)
        self.base_dir = base_dir
        self._shutting_down = False
        self._auto_close_after_finish = bool(auto_close_after_finish)
        self._auto_close_delay_sec = max(1, int(auto_close_delay_sec or 3))
        self._has_processed_any_req = False
        self._queue: Deque[Dict[str, Any]] = deque()
        self._active_req: Optional[Dict[str, Any]] = None
        self._engine_candidates: List[str] = []
        self._engine_idx: int = 0
        self._attempt_token: int = 0
        self._before_snap: Dict[str, Any] = {}
        self._last_seen_text: str = ""
        self._pending_fallback_text: str = ""
        self._clip_before_copy: str = ""
        self._clean_stable_ticks: int = 0
        self._unchanged_ticks: int = 0
        self._poll_ticks: int = 0
        self._copy_probe_ticks: int = 0
        self._retried_submit: bool = False
        self._finalizing: bool = False
        self._verifying: bool = False
        self._verify_expected_text: str = ""
        self._verify_allow_cap: bool = False
        self._logged_detecting: bool = False
        self._current_engine_key: str = "duckai"

        self.setWindowTitle("🤖 AI専用ウィンドウ (Duck.ai / Gemini / Venice / ChatGPT / Grok)")
        self.resize(980, 760)
        self.setStyleSheet(
            "QWidget { background: #09090b; color: #f4f4f5; font-family: 'Segoe UI', 'Meiryo', sans-serif; }"
            "QLabel { color: #e4e4e7; }"
            "QComboBox { background: #18181b; color: #f4f4f5; border: 1px solid #3f3f46; border-radius: 4px; padding: 4px 8px; }"
            "QComboBox QAbstractItemView { background: #18181b; color: #f4f4f5; selection-background-color: #4f46e5; }"
        )

        # 独立永続プロファイル + Cookieバックアップ
        prof_root = os.path.abspath(os.path.join(base_dir, "qt_profiles", "_shared_ai_window"))
        storage_dir = os.path.join(prof_root, "storage")
        cache_dir = os.path.join(prof_root, "cache")
        os.makedirs(storage_dir, exist_ok=True)
        os.makedirs(cache_dir, exist_ok=True)

        self.profile = QWebEngineProfile("muse_shared_ai_window", self)
        self.profile.setPersistentStoragePath(storage_dir)
        self.profile.setCachePath(cache_dir)
        self.profile.setPersistentCookiesPolicy(QWebEngineProfile.ForcePersistentCookies)
        self.profile.setHttpCacheType(QWebEngineProfile.DiskHttpCache)
        self.profile.setHttpUserAgent(DEFAULT_UA)
        self.profile.setHttpAcceptLanguage("ja-JP,ja;q=0.9,en-US;q=0.8,en;q=0.7")

        # 旧 cookies_backup.json は host-only Cookie 重複・破損の原因になるため自動削除し、Chromiumネイティブ保存のみ使用
        legacy_backup = os.path.join(prof_root, "cookies_backup.json")
        for p_del in (legacy_backup, legacy_backup + ".tmp"):
            if os.path.exists(p_del):
                try:
                    os.remove(p_del)
                except Exception:
                    pass

        self.page = AiWebPage(self.profile, self)
        self.page.ai_event_received.connect(self._on_ai_page_event)
        st = self.page.settings()
        st.setAttribute(QWebEngineSettings.LocalStorageEnabled, True)
        st.setAttribute(QWebEngineSettings.JavascriptEnabled, True)
        st.setAttribute(QWebEngineSettings.AutoLoadImages, True)
        if hasattr(QWebEngineSettings, "JavascriptCanAccessClipboard"):
            st.setAttribute(QWebEngineSettings.JavascriptCanAccessClipboard, True)

        sc = QWebEngineScript()
        sc.setName("ai_window_stealth")
        sc.setInjectionPoint(QWebEngineScript.DocumentCreation)
        sc.setWorldId(QWebEngineScript.MainWorld)
        sc.setRunsOnSubFrames(True)
        sc.setSourceCode(build_stealth_js({"hide_webdriver": True}))
        self.page.scripts().insert(sc)

        sc_clip = QWebEngineScript()
        sc_clip.setName("ai_window_clipboard_hook")
        sc_clip.setInjectionPoint(QWebEngineScript.DocumentCreation)
        sc_clip.setWorldId(QWebEngineScript.MainWorld)
        sc_clip.setRunsOnSubFrames(True)
        sc_clip.setSourceCode(_build_clipboard_hook_js())
        self.page.scripts().insert(sc_clip)

        self.view = QWebEngineView(self)
        self.view.setPage(self.page)

        self.poll_timer = QTimer(self)
        self.poll_timer.setInterval(650)
        self.poll_timer.timeout.connect(self._poll_ai_response)

        self._idle_close_timer = QTimer(self)
        self._idle_close_timer.setSingleShot(True)
        self._idle_close_timer.timeout.connect(self._emit_idle_close_if_ready)

        self._build_ui()
        self._load_engine("duckai")

    def _build_ui(self) -> None:
        ly = QVBoxLayout(self)
        ly.setContentsMargins(8, 8, 8, 8)
        ly.setSpacing(6)

        bar1 = QHBoxLayout()
        bar1.setSpacing(6)

        self.engine_combo = QComboBox()
        for key, info in AI_ENGINE_PRESETS.items():
            self.engine_combo.addItem(info["label"], key)
        self.engine_combo.currentIndexChanged.connect(self._on_engine_combo_changed)

        self.chk_lock_site = QCheckBox("現在のAIサイトを固定使用")
        self.chk_lock_site.setChecked(False)
        self.chk_lock_site.setStyleSheet("color: #c4b5fd; font-size: 11px;")

        self.chk_auto_close = QCheckBox("完了後に自動で閉じる")
        self.chk_auto_close.setChecked(self._auto_close_after_finish)
        self.chk_auto_close.setToolTip("全リクエスト完了後にAIウィンドウを自動で閉じてメモリ解放し、次回実行時に自動再起動します")
        self.chk_auto_close.setStyleSheet("color: #34d399; font-size: 11px;")
        self.chk_auto_close.toggled.connect(self._on_auto_close_toggled)

        self.url_edit = QLineEdit(AI_ENGINE_PRESETS["duckai"]["url"])
        self.url_edit.setStyleSheet(
            "background: #18181b; color: #f4f4f5; border: 1px solid #3f3f46; border-radius: 4px; padding: 4px 8px; font-size: 11px;"
        )
        self.url_edit.returnPressed.connect(lambda: self.view.load(QUrl(self.url_edit.text().strip())))
        self.view.urlChanged.connect(lambda qurl: self.url_edit.setText(qurl.toString()))

        btn_go = self._mk_btn("移動", "#3f3f46", lambda: self.view.load(QUrl(self.url_edit.text().strip())))
        btn_new = self._mk_btn("新規チャット", "#4f46e5", self._open_new_chat)
        btn_reload = self._mk_btn("↻", "#27272a", self.view.reload)

        bar1.addWidget(QLabel("AIサイト:"))
        bar1.addWidget(self.engine_combo)
        bar1.addWidget(self.chk_lock_site)
        bar1.addWidget(self.chk_auto_close)
        bar1.addWidget(self.url_edit, stretch=1)
        bar1.addWidget(btn_go)
        bar1.addWidget(btn_new)
        bar1.addWidget(btn_reload)
        ly.addLayout(bar1)

        bar2 = QHBoxLayout()
        self.status_lbl = QLabel("待機中（AIポスト実行時に自動で本文を生成し、コピーボタン／本文抽出でMuseへ送信します）")
        self.status_lbl.setStyleSheet("color: #34d399; font-size: 11px; font-weight: bold;")

        self.btn_force_use = self._mk_btn(
            "⚡ 表示中の最新回答を採用してMuseへ送信",
            "#059669",
            self._force_accept_latest_response,
        )
        self.btn_cancel_req = self._mk_btn("中断", "#7f1d1d", self._cancel_active_request)

        bar2.addWidget(self.status_lbl, stretch=1)
        bar2.addWidget(self.btn_force_use)
        bar2.addWidget(self.btn_cancel_req)
        ly.addLayout(bar2)

        ly.addWidget(self.view, stretch=1)

    @staticmethod
    def _mk_btn(text: str, bg: str, slot) -> QPushButton:
        b = QPushButton(text)
        b.clicked.connect(slot)
        b.setStyleSheet(
            f"QPushButton {{ background: {bg}; color: #fff; border-radius: 4px; padding: 4px 9px; font-size: 11px; font-weight: bold; }}"
            "QPushButton:hover { opacity: 0.9; }"
        )
        return b

    # ---- エンジン切替・新規チャット ----
    def _on_engine_combo_changed(self, idx: int) -> None:
        key = str(self.engine_combo.itemData(idx) or "duckai")
        self.chk_lock_site.setChecked(True)
        self._load_engine(key)

    def _load_engine(self, engine_key: str) -> None:
        k = engine_key.lower().strip()
        if k not in AI_ENGINE_PRESETS:
            k = "duckai"
        self._current_engine_key = k
        url = AI_ENGINE_PRESETS[k]["url"]
        self.url_edit.setText(url)
        self.view.load(QUrl(url))

    def _open_new_chat(self) -> None:
        info = AI_ENGINE_PRESETS.get(self._current_engine_key)
        if info:
            self.view.load(QUrl(info["url"]))
        else:
            self.view.reload()

    def _resolve_engine_chain(self, raw_engines: str, fallback_engines: str = "") -> List[str]:
        if self.chk_lock_site.isChecked():
            return [self._current_engine_key]

        def _norm_tok(tok: str) -> str:
            t = tok.strip().lower()
            if t in ("duck", "ddg"):
                return "duckai"
            return t

        primary_items = [_norm_tok(x) for x in re.split(r"[,、\s]+", raw_engines or "") if x.strip()]
        fb_raw = str(fallback_engines or "").strip()
        fb_disable = fb_raw.lower() in ("off", "none", "なし", "false", "0")
        fb_items = [] if fb_disable else [_norm_tok(x) for x in re.split(r"[,、\s]+", fb_raw) if x.strip()]

        chain: List[str] = []
        for it in primary_items + fb_items:
            if it in ("off", "none", "なし"):
                continue
            if it in AI_ENGINE_PRESETS and it not in chain:
                chain.append(it)

        # 元ツール準拠: フォールバック欄が空欄時は「ログイン不要優先順」を自動補完
        if not fb_raw and not fb_disable:
            for e in LOGIN_FREE_WEB_PRIORITY:
                if e in AI_ENGINE_PRESETS and e not in chain:
                    chain.append(e)

        if not chain:
            chain.append(self._current_engine_key)
        return chain

    def is_busy(self) -> bool:
        return (self._active_req is not None) or (len(self._queue) > 0)

    def set_auto_close_options(self, enabled: bool, delay_sec: int = 3) -> None:
        self._auto_close_after_finish = bool(enabled)
        self._auto_close_delay_sec = max(1, int(delay_sec or 3))
        if hasattr(self, "chk_auto_close"):
            self.chk_auto_close.blockSignals(True)
            self.chk_auto_close.setChecked(self._auto_close_after_finish)
            self.chk_auto_close.blockSignals(False)
        if not self._auto_close_after_finish:
            self._idle_close_timer.stop()

    def _on_auto_close_toggled(self, checked: bool) -> None:
        self._auto_close_after_finish = bool(checked)
        if not checked:
            self._idle_close_timer.stop()

    def _emit_idle_close_if_ready(self) -> None:
        if self._shutting_down or self.is_busy():
            return
        if not self._auto_close_after_finish:
            return
        self.idle_ready_to_close.emit()

    # ---- リクエストキュー処理 ----
    def enqueue_request(self, req: Dict[str, Any]) -> None:
        self._idle_close_timer.stop()
        self._has_processed_any_req = True
        self._queue.append(req)
        self.show()
        self.raise_()
        if self._active_req is None:
            self._start_next_request()
        else:
            self.log_message.emit(
                f"[INFO] 🤖 [@{req.get('account_id')}] AI専用ウィンドウの待機キューに追加しました（待ち: {len(self._queue)}件）"
            )

    def _start_next_request(self) -> None:
        if not self._queue:
            self._active_req = None
            if self._has_processed_any_req and self._auto_close_after_finish and not self._shutting_down:
                sec = self._auto_close_delay_sec
                self.status_lbl.setText(
                    f"生成完了・{sec}秒後にAIウィンドウを閉じてメモリ解放します（次回自動再起動）"
                )
                self.status_lbl.setStyleSheet("color: #38bdf8; font-size: 11px; font-weight: bold;")
                self._idle_close_timer.start(sec * 1000)
            else:
                self.status_lbl.setText("待機中（次のAIポスト生成リクエストを待っています）")
                self.status_lbl.setStyleSheet("color: #34d399; font-size: 11px; font-weight: bold;")
            return

        req = self._queue.popleft()
        self._active_req = req
        self._engine_candidates = self._resolve_engine_chain(
            str(req.get("engine") or ""),
            str(req.get("fallback_engines") or ""),
        )
        self._engine_idx = 0
        self._run_current_engine_attempt()

    def _run_current_engine_attempt(self) -> None:
        if self._active_req is None:
            return
        self._attempt_token += 1
        my_token = self._attempt_token
        target_eng = self._engine_candidates[self._engine_idx]
        self._last_seen_text = ""
        self._pending_fallback_text = ""
        self._before_snap = {}
        self._clean_stable_ticks = 0
        self._unchanged_ticks = 0
        self._poll_ticks = 0
        self._copy_probe_ticks = 0
        self._retried_submit = False
        self._finalizing = False
        self._verifying = False
        self._verify_expected_text = ""
        self._verify_allow_cap = False
        self._logged_detecting = False

        acc = str(self._active_req.get("account_id") or "")
        need_nav = (target_eng != self._current_engine_key) or bool(self._active_req.get("new_chat", True))

        self.status_lbl.setText(f"🤖 @{acc} 用のAIポストを生成中... ({target_eng})")
        self.status_lbl.setStyleSheet("color: #38bdf8; font-size: 11px; font-weight: bold;")
        self.log_message.emit(f"[INFO] 🤖 [@{acc}] AI専用ウィンドウ ({target_eng}) で本文を生成します...")

        if need_nav:
            idx = self.engine_combo.findData(target_eng)
            if idx >= 0 and idx != self.engine_combo.currentIndex():
                self.engine_combo.blockSignals(True)
                self.engine_combo.setCurrentIndex(idx)
                self.engine_combo.blockSignals(False)
            self._load_engine(target_eng)
            QTimer.singleShot(4200, lambda t=my_token: self._capture_before_and_send(t))
        else:
            QTimer.singleShot(600, lambda t=my_token: self._capture_before_and_send(t))

    def _fail_or_try_next_engine(self, reason: str) -> None:
        self.poll_timer.stop()
        self._finalizing = False
        self._verifying = False
        if self._active_req is None:
            return
        if self._engine_idx + 1 < len(self._engine_candidates):
            prev_eng = self._engine_candidates[self._engine_idx]
            self._engine_idx += 1
            next_eng = self._engine_candidates[self._engine_idx]
            acc = str(self._active_req.get("account_id") or "")
            self.log_message.emit(
                f"[WARN] 🤖 [@{acc}] {prev_eng} で取得失敗（{reason}）→ 次のエンジン {next_eng} へ自動切替します"
            )
            self._run_current_engine_attempt()
            return
        self._finish_active(False, reason)

    def _capture_before_and_send(self, expected_token: int) -> None:
        if self._active_req is None or expected_token != self._attempt_token:
            return
        self.page.runJavaScript(_build_clipboard_hook_js())
        self.page.runJavaScript(_build_snapshot_js(self._attempt_token))

    def _trigger_copy_and_complete(self, fallback_text: str, is_probe: bool = False) -> None:
        if self._active_req is None or self._finalizing:
            return
        self._finalizing = True
        self.poll_timer.stop()
        self._pending_fallback_text = fallback_text
        try:
            cb = QApplication.clipboard()
            self._clip_before_copy = cb.text() if cb else ""
        except Exception:
            self._clip_before_copy = ""
        prompt = str(self._active_req.get("prompt") or "")
        self.page.runJavaScript(_build_click_copy_button_js(self._attempt_token, prompt, is_probe=is_probe))

    @staticmethod
    def _is_prompt_echo(cand: str, prompt_text: str) -> bool:
        """送信したプロンプト自身の文面をAIの回答本文と誤認しないためのチェック（全AI共通）"""
        c = re.sub(r"\s+", "", str(cand or ""))
        p = re.sub(r"\s+", "", str(prompt_text or ""))
        if not c or not p:
            return False
        if len(c) >= 10 and c in p:
            return True
        if "※出力は投稿するメッセージ本文のみ" in cand or "選んだ1つのポストの本文のみを出力してください" in cand:
            return True
        return False

    def _poll_ai_response(self) -> None:
        if self._active_req is None or self._finalizing or self._verifying:
            self.poll_timer.stop()
            return

        self._poll_ticks += 1
        # 最大120秒 (650ms * 185) — 思考型AI(Gemini/Grok/DeepSeek/ChatGPT/Perplexity等)のラグにも対応
        if self._poll_ticks > 185:
            self.poll_timer.stop()
            prompt_now = str(self._active_req.get("prompt") or "")
            if (
                self._last_seen_text
                and len(self._last_seen_text) >= 15
                and not is_ai_pending_placeholder(self._last_seen_text)
                and not self._is_prompt_echo(self._last_seen_text, prompt_now)
            ):
                self._trigger_copy_and_complete(self._last_seen_text, is_probe=False)
            else:
                self._fail_or_try_next_engine(
                    f"{self._current_engine_key} の応答タイムアウト（ログイン画面や利用制限が出ていないか確認してください）"
                )
            return

        prompt = str(self._active_req.get("prompt") or "")
        allow_diff = self._poll_ticks >= 3
        self.page.runJavaScript(
            _build_evaluate_output_js(
                self._attempt_token,
                prompt,
                self._before_snap,
                allow_body_diff=allow_diff,
                event_type="poll_result",
            )
        )

    # ---- 全 JS イベントの統一受信ハンドラ (GC問題ゼロ) ----
    def _on_ai_page_event(self, data: Dict[str, Any]) -> None:
        if self._active_req is None or not isinstance(data, dict):
            return
        ev_type = str(data.get("type") or "")
        tok = int(data.get("token") or -1)
        if tok != self._attempt_token:
            return

        if ev_type == "snapshot":
            self._before_snap = data
            prompt = str(self._active_req.get("prompt") or "")
            self.page.runJavaScript(_build_send_prompt_js(self._attempt_token, prompt))
            return

        if ev_type == "send_result":
            if not data.get("ok"):
                reason = str(data.get("reason") or "入力失敗")
                self._fail_or_try_next_engine(reason)
                return
            self._poll_ticks = 0
            self._clean_stable_ticks = 0
            self._unchanged_ticks = 0
            self.poll_timer.start()
            return

        if ev_type == "force_result":
            txt = str(data.get("text") or "").strip()
            self._trigger_copy_and_complete(txt, is_probe=False)
            return

        if ev_type == "copy_result":
            is_probe = bool(data.get("isProbe", False))
            cap_raw = str(data.get("captured") or "").strip()
            # OSクリップボード差分もフォールバック参照（ネイティブコピー対応）
            os_clip_raw = ""
            try:
                cb = QApplication.clipboard()
                now_clip = (cb.text() or "").strip() if cb else ""
                if now_clip and now_clip != (self._clip_before_copy or "").strip():
                    os_clip_raw = now_clip
            except Exception:
                os_clip_raw = ""

            prompt_now = str(self._active_req.get("prompt") or "")

            def _valid_cand(raw_val: str) -> str:
                if not raw_val or is_ai_pending_placeholder(raw_val) or self._is_prompt_echo(raw_val, prompt_now):
                    return ""
                cleaned_val = clean_generated_post_text(raw_val)
                if (
                    not cleaned_val
                    or len(cleaned_val) < 15
                    or is_ai_pending_placeholder(cleaned_val)
                    or self._is_prompt_echo(cleaned_val, prompt_now)
                ):
                    return ""
                return cleaned_val

            cap = _valid_cand(cap_raw)
            os_clip = _valid_cand(os_clip_raw)
            fb = _valid_cand(self._pending_fallback_text)

            chosen = ""
            src_label = ""
            if cap:
                chosen = cap
                src_label = "コピーボタン(JSフック)"
            elif os_clip:
                chosen = os_clip
                src_label = "コピーボタン(クリップボード)"
            elif fb:
                chosen = fb
                src_label = "本文DOM抽出"

            if (is_probe or self._poll_ticks < 165) and not chosen:
                self._finalizing = False
                self._verifying = False
                self.poll_timer.start()
                return

            if chosen and src_label:
                preview = chosen.replace("\n", " ")[:48]
                self.log_message.emit(
                    f"[INFO] 🤖 [AI専用Window] {self._current_engine_key} の{src_label}で本文確定 ({len(chosen)}文字): 「{preview}...」"
                )
            self._try_complete_with_text(chosen)
            return

        if ev_type == "verify_result":
            if not self._verifying or self._finalizing:
                return
            self._verifying = False
            prompt_now = str(self._active_req.get("prompt") or "")
            raw_txt2 = str(data.get("text") or "").strip()
            is_gen2 = bool(data.get("isGenerating", False))
            if not raw_txt2 or is_ai_pending_placeholder(raw_txt2) or self._is_prompt_echo(raw_txt2, prompt_now):
                self._last_seen_text = ""
                self._clean_stable_ticks = 0
                self._unchanged_ticks = 0
                self.poll_timer.start()
                return
            cur_txt2 = strip_ai_urls_and_citations(strip_ai_search_status_blocks(raw_txt2)).strip()
            if not cur_txt2 or is_ai_pending_placeholder(cur_txt2) or self._is_prompt_echo(cur_txt2, prompt_now):
                self._last_seen_text = ""
                self._clean_stable_ticks = 0
                self._unchanged_ticks = 0
                self.poll_timer.start()
                return
            if cur_txt2 == self._verify_expected_text and (not is_gen2 or self._verify_allow_cap):
                self._trigger_copy_and_complete(cur_txt2, is_probe=False)
                return
            # 1.2秒間のラグ確認中に追記・更新があった場合は引き続き出力完了まで待機
            self._last_seen_text = cur_txt2
            self._clean_stable_ticks = 0
            self._unchanged_ticks = 0
            self.poll_timer.start()
            return

        if ev_type == "poll_result":
            if self._finalizing or self._verifying:
                return
            if data.get("error"):
                self.log_message.emit(f"[WARN] 🤖 [AI専用Window] 抽出JS警告: {data.get('error')}")
            prompt_now = str(self._active_req.get("prompt") or "")
            raw_txt = str(data.get("text") or "").strip()
            is_gen = bool(data.get("isGenerating", False))
            has_new_copy = bool(data.get("hasNewCopyBtn", False))
            site_err = str(data.get("siteError") or "")

            # 全AI共通: 検索中・検索クエリ・思考中・プロンプト復唱は本文として採用せず待機継続
            if raw_txt and (is_ai_pending_placeholder(raw_txt) or self._is_prompt_echo(raw_txt, prompt_now)):
                self._last_seen_text = ""
                self._clean_stable_ticks = 0
                self._unchanged_ticks = 0
                return

            cur_txt = strip_ai_urls_and_citations(strip_ai_search_status_blocks(raw_txt)).strip() if raw_txt else ""
            if cur_txt and (is_ai_pending_placeholder(cur_txt) or self._is_prompt_echo(cur_txt, prompt_now)):
                self._last_seen_text = ""
                self._clean_stable_ticks = 0
                self._unchanged_ticks = 0
                return

            if site_err and not cur_txt and not is_gen and self._poll_ticks >= 10:
                self._fail_or_try_next_engine(f"{self._current_engine_key} でサイトエラー/利用制限を検出しました")
                return

            # 思考中/検索中(is_gen=True)のAIには再送信せず、無反応時のみ送信リトライ
            if not cur_txt and not self._last_seen_text and not is_gen and not self._retried_submit and self._poll_ticks == 10:
                self._retried_submit = True
                self.page.runJavaScript(_build_retry_submit_js())

            if (not cur_txt or len(cur_txt) < 15) and not is_gen and has_new_copy and self._poll_ticks >= 10:
                self._copy_probe_ticks += 1
                if self._copy_probe_ticks in (2, 6, 12):
                    self._trigger_copy_and_complete("", is_probe=True)
                    return

            if cur_txt and len(cur_txt) >= 15:
                if not self._logged_detecting:
                    self._logged_detecting = True
                    preview = cur_txt.replace("\n", " ")[:36]
                    self.log_message.emit(
                        f"[INFO] 🤖 [AI専用Window] {self._current_engine_key} の出力を検出 ({len(cur_txt)}文字 / {data.get('method', '')}): 「{preview}...」 完了待機中..."
                    )
                if is_refusal_or_invalid_post(cur_txt) and not is_gen and has_new_copy and self._clean_stable_ticks >= 4:
                    self._fail_or_try_next_engine(
                        f"{self._current_engine_key} が拒否文を返しました: 「{cur_txt[:45]}」"
                    )
                    return

                has_sentence_end = bool(re.search(r"[。！？!?]", cur_txt))
                looks_like_real_body = (len(cur_txt) >= 25 and (has_sentence_end or "\n" in cur_txt)) or len(cur_txt) >= 45
                if cur_txt == self._last_seen_text:
                    self._unchanged_ticks += 1
                    self._clean_stable_ticks = 0 if is_gen else (self._clean_stable_ticks + 1)

                    # 全AI共通ラグ対策:
                    # - 本物の本文が出て＋コピーボタン出現後は約2.6秒(4tick)静止で1.2秒最終確認へ
                    # - 短い断片のみ／コピーボタン未出現時は検索・思考ラグ中の誤確定を防ぐため十分待機
                    ready_clean = (not is_gen) and (
                        (has_new_copy and looks_like_real_body and self._clean_stable_ticks >= 4)
                        or (has_new_copy and self._clean_stable_ticks >= 12)
                        or (len(cur_txt) >= 45 and has_sentence_end and self._clean_stable_ticks >= 16)
                    )
                    ready_cap = (len(cur_txt) >= 45 and has_sentence_end) and (
                        (has_new_copy and self._unchanged_ticks >= 14) or (self._unchanged_ticks >= 24)
                    )
                    if ready_clean or ready_cap:
                        self._verifying = True
                        self._verify_expected_text = cur_txt
                        self._verify_allow_cap = bool(ready_cap)
                        self.poll_timer.stop()
                        tok_now = self._attempt_token

                        def _run_lag_verify(expected_tok: int = tok_now, p_txt: str = prompt_now) -> None:
                            if self._active_req is None or expected_tok != self._attempt_token or not self._verifying:
                                return
                            self.page.runJavaScript(
                                _build_evaluate_output_js(
                                    expected_tok,
                                    p_txt,
                                    self._before_snap,
                                    allow_body_diff=True,
                                    event_type="verify_result",
                                )
                            )

                        # ラグ後の追記がないか1.2秒待って本文一致を最終確認してからMuseへ渡す
                        QTimer.singleShot(1200, _run_lag_verify)
                        return
                else:
                    self._last_seen_text = cur_txt
                    self._clean_stable_ticks = 0
                    self._unchanged_ticks = 0

    def _force_accept_latest_response(self) -> None:
        if self._active_req is None:
            self.log_message.emit("[INFO] 🤖 現在待機中のAI生成リクエストはありません。")
            return
        self._verifying = False
        prompt = str(self._active_req.get("prompt") or "")
        self.page.runJavaScript(
            _build_evaluate_output_js(
                self._attempt_token,
                prompt,
                self._before_snap,
                allow_body_diff=True,
                event_type="force_result",
            )
        )

    def _cancel_active_request(self) -> None:
        if self._active_req is None:
            return
        self.poll_timer.stop()
        self._finalizing = False
        self._verifying = False
        self._finish_active(False, "ユーザーによりAI生成を中断しました")

    def _try_complete_with_text(self, raw_text: str) -> None:
        cleaned = clean_generated_post_text(raw_text)
        if not cleaned or is_refusal_or_invalid_post(cleaned):
            preview = cleaned[:60].replace("\n", " ")
            self._fail_or_try_next_engine(
                f"AIの回答が拒否文または不適切な内容のためMuse送信をブロックしました: 「{preview}」"
            )
            return
        self._finish_active(True, cleaned)

    def _finish_active(self, ok: bool, payload: str) -> None:
        req = self._active_req
        self._active_req = None
        self._finalizing = False
        self._verifying = False
        self.poll_timer.stop()
        if req is not None:
            self.generation_finished.emit(
                str(req.get("account_id") or ""),
                str(req.get("request_id") or ""),
                ok,
                payload,
                f"ai_window:{self._current_engine_key}",
            )
        QTimer.singleShot(500, self._start_next_request)

    def shutdown_clean(self) -> None:
        self._shutting_down = True
        try:
            self._idle_close_timer.stop()
            self.poll_timer.stop()
            try:
                self.view.setUrl(QUrl("about:blank"))
            except Exception:
                pass
            self.view.close()
            self.view.deleteLater()
            self.page.deleteLater()
            self.profile.deleteLater()
        except Exception:
            pass

    def closeEvent(self, event) -> None:
        if not self._shutting_down:
            if not self.is_busy() and self._auto_close_after_finish:
                event.ignore()
                self.hide()
                QTimer.singleShot(50, self.idle_ready_to_close.emit)
                return
            self.hide()
            event.ignore()
            return
        super().closeEvent(event)
