# -*- coding: utf-8 -*-
"""
Web AI 実行ブリッジ — ウィンドウ非表示(裏側実行) / 表示切替対応 (ai_window_bridge.py)
================================================================================
- アカウント設定 D4『AI専用ウィンドウ表示(1=ON/0=OFF)』に応じて動作を切り替え：
  - OFF (0): ウィンドウを立ち上げず、裏側（ヘッドレス/非表示）で duckai / gemini /
             venice / plai / deepai / copilot 等を実行
  - ON  (1): AI専用ウィンドウを画面に表示して実行（ログイン作業や動作目視に便利）
- 実行バックエンド自動選択（追加pip不要で動作）：
  1. Windows標準の Microsoft Edge / Google Chrome + 純Python標準ライブラリ CDP 制御
     （--headless=new で完全非表示、追加パッケージ一切不要）
  2. Playwright (インストール済みの場合)
  3. PySide6 QtWebEngine 別プロセス (インストール済みの場合)
"""
import argparse
import atexit
import base64
import hashlib
import json
import os
import shutil
import socket
import struct
import subprocess
import sys
import tempfile
import threading
import time
import urllib.request
from typing import Any, Dict, List, Optional, Set, Tuple


WEB_AI_URLS: Dict[str, str] = {
    "duckai": "https://duck.ai/",
    "gemini": "https://gemini.google.com/app",
    "venice": "https://venice.ai/chat",
    "plai": "https://plai.chat/",
    "deepai": "https://deepai.org/chat",
    "copilot": "https://copilot.microsoft.com/",
    "chatgpt": "https://chatgpt.com/",
    "grok": "https://grok.com/",
    "claude": "https://claude.ai/new",
    "perplexity": "https://www.perplexity.ai/",
    "deepseek": "https://chat.deepseek.com/",
    "qwen": "https://chat.qwen.ai/",
    "mistral": "https://chat.mistral.ai/",
}

WEB_ONLY_ENGINES = {"venice", "plai", "deepai", "copilot", "chrome_builtin"}
LOGIN_FREE_WEB_ENGINES = {"duckai", "gemini", "venice", "plai", "deepai", "copilot"}

_PROFILE_LOCK = threading.Lock()
_ACTIVE_PROCS_LOCK = threading.Lock()
_ACTIVE_PROCS: Set[subprocess.Popen] = set()
_ACTIVE_PROFILE_DIRS: Set[str] = set()


# ==============================================================================
# Browser / Backend Discovery
# ==============================================================================
def find_chromium_browser() -> str:
    """Windows / macOS / Linux 上の Microsoft Edge または Google Chrome 実行パスを検出"""
    candidates: List[str] = []
    if sys.platform == "win32":
        pf = os.environ.get("PROGRAMFILES", r"C:\Program Files")
        pf86 = os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")
        la = os.environ.get("LOCALAPPDATA", "")
        candidates.extend([
            os.path.join(pf, "Google", "Chrome", "Application", "chrome.exe"),
            os.path.join(pf86, "Google", "Chrome", "Application", "chrome.exe"),
            os.path.join(la, "Google", "Chrome", "Application", "chrome.exe"),
            os.path.join(pf86, "Microsoft", "Edge", "Application", "msedge.exe"),
            os.path.join(pf, "Microsoft", "Edge", "Application", "msedge.exe"),
            os.path.join(la, "Microsoft", "Edge", "Application", "msedge.exe"),
            os.path.join(pf, "BraveSoftware", "Brave-Browser", "Application", "brave.exe"),
        ])
    elif sys.platform == "darwin":
        candidates.extend([
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
            "/Applications/Chromium.app/Contents/MacOS/Chromium",
        ])
    else:
        for cmd in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "microsoft-edge"):
            found = shutil.which(cmd)
            if found:
                candidates.append(found)

    for p in candidates:
        if p and os.path.isfile(p):
            return p
    return ""


def is_playwright_available() -> bool:
    try:
        import importlib.util
        return importlib.util.find_spec("playwright") is not None
    except Exception:
        return False


def is_pyside6_available() -> bool:
    try:
        import importlib.util
        return (
            importlib.util.find_spec("PySide6") is not None
            and importlib.util.find_spec("PySide6.QtWebEngineWidgets") is not None
        )
    except Exception:
        return False


def is_any_web_backend_available() -> bool:
    return bool(find_chromium_browser()) or is_playwright_available() or is_pyside6_available()


def _resolve_python_exe() -> str:
    exe = sys.executable
    if sys.platform == "win32" and os.path.basename(exe).lower() == "pythonw.exe":
        cand = os.path.join(os.path.dirname(exe), "python.exe")
        if os.path.isfile(cand):
            return cand
    return exe


def _pick_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


# ==============================================================================
# Shared Battle-Tested JS Helpers (Duck.ai / Gemini / Venice / Plai / DeepAI / Copilot)
# ==============================================================================
def _build_dismiss_modals_js() -> str:
    return """
    (() => {
      const isVis = (el) => {
        if (!el || !el.isConnected) return false;
        const st = window.getComputedStyle(el);
        if (!st || st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity || '1') <= 0.05) return false;
        const r = el.getBoundingClientRect();
        return r.width > 16 && r.height > 12;
      };
      const exactOrPrefix = [
        'get started', 'start chatting', 'i agree', 'agree and continue', 'agree',
        'continue as guest', 'try without account', 'use without account',
        'stay logged out', 'stay signed out', 'continue without signing in',
        'accept all', 'accept', 'reject all', 'next', 'continue', 'got it', 'dismiss',
        'skip', 'maybe later', 'not now', 'no thanks', 'try gemini',
        'はじめる', '始める', 'チャットを開始', '同意する', '同意して続ける', 'すべて同意',
        '同意', '承諾', '次へ', '続行', 'スキップ', 'ゲストとして続行',
        'ログインせずに続ける', 'ログアウト状態で続行', 'ログアウトのまま続ける', '使ってみる'
      ];
      let clicked = 0;
      const nodes = Array.from(document.querySelectorAll('button, a[role="button"], [role="button"]')).filter(isVis);
      for (const b of nodes) {
        const txt = (b.innerText || b.getAttribute('aria-label') || '').trim().toLowerCase();
        if (!txt || txt.length > 48) continue;
        if (exactOrPrefix.some(k => txt === k || (k.length >= 4 && txt.includes(k)))) {
          try {
            b.click();
            clicked += 1;
            break;
          } catch (e) {}
        }
      }
      return clicked;
    })();
    """


def _build_snapshot_js() -> str:
    return """
    (() => {
      const USER_ANCESTOR_SEL = 'user-query, .user-query-container, .query-text, .query-content, [data-message-author-role="user"], [data-testid*="user-message"], [data-test-id*="user"], form, nav, aside, header, footer';
      const SELS = [
        '[data-message-author-role="assistant"] .markdown',
        '[data-message-author-role="assistant"] .prose',
        '[data-message-author-role="assistant"]',
        '[data-content="ai-message"]',
        '.ds-markdown',
        'model-response message-content .markdown',
        'model-response message-content',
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
      const selTexts = [];
      for (const s of SELS) {
        try {
          document.querySelectorAll(s).forEach(el => {
            const role = (el.getAttribute && (el.getAttribute('data-message-author-role') || '').toLowerCase()) || '';
            if (role === 'user') return;
            if (el.closest && el.closest(USER_ANCESTOR_SEL)) return;
            if (el.querySelector && el.querySelector('textarea, input, user-query')) return;
            const t = String(el.innerText || '').trim();
            if (t) selTexts.push(t);
          });
        } catch (e) {}
      }
      const bodyTxt = document.body ? String(document.body.innerText || '') : '';
      const bodyLines = bodyTxt.split(/\\r?\\n/).map(x => x.trim()).filter(Boolean).slice(-250);
      return JSON.stringify({ selTexts: selTexts.slice(-40), bodyLines });
    })();
    """


def _build_inject_prompt_js(prompt: str) -> str:
    prompt_json = json.dumps(prompt, ensure_ascii=False)
    return f"""
    (() => {{
      const PROMPT = {prompt_json};
      const isVis = (el) => {{
        if (!el || !el.isConnected) return false;
        const st = window.getComputedStyle(el);
        if (!st || st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity || '1') <= 0.05) return false;
        const r = el.getBoundingClientRect();
        return r.width > 24 && r.height > 14;
      }};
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
      let target = null;
      for (const s of inputSels) {{
        try {{
          const list = Array.from(document.querySelectorAll(s));
          for (const el of list) {{
            if (el.disabled || el.readOnly) continue;
            if (isVis(el)) {{ target = el; break; }}
          }}
          if (target) break;
        }} catch (e) {{}}
      }}
      if (!target) return "NO_INPUT";

      try {{
        target.scrollIntoView({{ behavior: 'instant', block: 'center' }});
      }} catch (e) {{}}
      target.focus();
      target.click();

      const tag = (target.tagName || '').toUpperCase();
      try {{
        if (tag === 'TEXTAREA' || tag === 'INPUT') {{
          const proto = tag === 'TEXTAREA' ? window.HTMLTextAreaElement.prototype : window.HTMLInputElement.prototype;
          const desc = Object.getOwnPropertyDescriptor(proto, 'value');
          if (desc && desc.set) desc.set.call(target, PROMPT);
          else target.value = PROMPT;
          target.dispatchEvent(new InputEvent('input', {{ bubbles: true, inputType: 'insertText', data: PROMPT }}));
          target.dispatchEvent(new Event('change', {{ bubbles: true }}));
        }} else {{
          const sel = window.getSelection();
          const range = document.createRange();
          range.selectNodeContents(target);
          sel.removeAllRanges();
          sel.addRange(range);
          let inserted = false;
          try {{ inserted = document.execCommand('insertText', false, PROMPT); }} catch (e) {{}}
          if (!inserted) {{
            target.textContent = PROMPT;
            target.dispatchEvent(new InputEvent('input', {{ bubbles: true, inputType: 'insertText', data: PROMPT }}));
          }}
        }}
      }} catch (e) {{
        return "SET_ERR:" + String(e);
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
        for (const ss of sendSels) {{
          try {{
            const nodes = Array.from(document.querySelectorAll(ss));
            for (let i = nodes.length - 1; i >= 0; i--) {{
              const b = nodes[i];
              if (b.disabled || b.getAttribute('aria-disabled') === 'true' || !isVis(b)) continue;
              b.click();
              return;
            }}
          }} catch (e) {{}}
        }}
        target.focus();
        const ev = {{ key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true, cancelable: true }};
        target.dispatchEvent(new KeyboardEvent('keydown', ev));
        target.dispatchEvent(new KeyboardEvent('keypress', ev));
        target.dispatchEvent(new KeyboardEvent('keyup', ev));
      }}, 420);
      return "SENT";
    }})();
    """


def _build_retry_submit_js() -> str:
    return """
    (() => {
      try {
        const isVis = (el) => {
          if (!el || !el.isConnected) return false;
          const st = window.getComputedStyle(el);
          if (!st || st.display === 'none' || st.visibility === 'hidden') return false;
          const r = el.getBoundingClientRect();
          return r.width > 12 && r.height > 12;
        };
        const inp = document.querySelector("textarea, [contenteditable='true'][role='textbox'], rich-textarea .ql-editor[contenteditable='true'], #prompt-textarea");
        if (!inp || !isVis(inp)) return false;
        const curVal = ((inp.tagName === 'TEXTAREA' || inp.tagName === 'INPUT') ? (inp.value || '') : (inp.innerText || '')).trim();
        if (curVal.length < 20) return false;
        const sendSels = [
          "button#chatSubmitButton", "button.send-button", "button[data-testid='send-button']",
          "button[data-testid*='submit' i]", "button[aria-label*='プロンプトを送信']",
          "button[aria-label*='送信']", "button[aria-label*='Send' i]",
          "form button[type='submit']", "button[type='submit']"
        ];
        for (const sel of sendSels) {
          const nodes = Array.from(document.querySelectorAll(sel));
          for (let i = nodes.length - 1; i >= 0; i--) {
            const b = nodes[i];
            if (b.disabled || b.getAttribute('aria-disabled') === 'true' || !isVis(b)) continue;
            b.click();
            return true;
          }
        }
        inp.focus();
        const ev = { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true, cancelable: true };
        inp.dispatchEvent(new KeyboardEvent('keydown', ev));
        inp.dispatchEvent(new KeyboardEvent('keyup', ev));
        return true;
      } catch (e) { return false; }
    })();
    """


def _build_extract_response_js(prompt_text: str, before_snap: Dict[str, Any]) -> str:
    args_json = json.dumps(
        {
            "beforeSelTexts": before_snap.get("selTexts", []) if isinstance(before_snap, dict) else [],
            "beforeBodyLines": before_snap.get("bodyLines", []) if isinstance(before_snap, dict) else [],
            "promptText": prompt_text or "",
        },
        ensure_ascii=False,
    )
    return f"""
    (() => {{
      const args = {args_json};
      const beforeSelSet = new Set(args.beforeSelTexts || []);
      const beforeBodySet = new Set(args.beforeBodyLines || []);
      const promptFull = String(args.promptText || '');
      const promptLines = promptFull.split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
      const promptLineSet = new Set(promptLines);
      const promptHead = promptLines.find(x => x.length >= 12) || promptFull.slice(0, 40);
      const normText = (s) => String(s || '').replace(/\\s+/g, '').trim();
      const promptCompact = normText(promptFull);
      const isGemini = /(^|\\.)gemini\\.google\\.com$/i.test(window.location.hostname || '');

      const USER_ANCESTOR_SEL = 'user-query, .user-query-container, .query-text, .query-content, model-thoughts, .thoughts-container, [data-message-author-role="user"], [data-testid*="user-message"], [data-test-id*="user"], form, nav, aside, header, footer';

      const uiNoise = new Set([
        'copy', 'コピー', 'コピーしました', 'copied', 'regenerate', '再生成',
        'like', 'dislike', 'share', '共有', 'edit', '編集', 'send', '送信',
        'stop', '停止', '中止', 'new chat', '新しいチャット', 'チャット',
        'duck.ai', 'duck.aiの発言', 'duck.ai said', 'geminiの回答', 'gemini の回答',
        'gemini との会話', 'geminiとの会話', 'gemini の発言', 'geminiの発言', 'gemini said',
        'conversation with gemini', 'あなたのプロンプト', 'your prompt', 'プロンプトを編集',
        '思考プロセスを表示', '思考を表示', 'show thinking', 'hide thinking', '回答案を表示', 'その他の回答案',
        'chatgptの発言', 'claudeの回答', 'aiの発言', 'aiの回答', 'アシスタント',
        '思考中', '考え中', '生成中', '検索中', 'thinking', 'generating', 'searching',
        '良い回答', '悪い回答', 'good response', 'bad response', 'ログイン',
        'free', '(duckduckgo)', '設定', 'ツール', '速い', '自動モード'
      ]);
      const disclaimerRe = /すべてのチャットは非公開|aiは間違える可能性|all chats are private|ai can make mistakes|check important info|gemini\\s*は\\s*(?:ai\\s*であり|不正確な)|gemini\\s*can\\s*make\\s*mistakes|double-check\\s*it|生成された回答を再確認|ログインすると、google/i;
      const pendingRe = /^(?:思考中|考え中|生成中|検索中|読み込み中|thinking|generating|searching|loading|please wait)[.。…!！\\s]*$/i;
      const promptLeakLineRe = /(?:^|\\s)(?:あなたのプロンプト|your\\s+prompt|gemini\\s*との会話|conversation\\s+with\\s+gemini)|\\d+\\s*[.．]\\s*【(?:導入文|あなたの役割|キャラ設定|口調|ターゲット層|ポストの目的|アカウント知識|投稿テーマ|threads向け|cta|今回のポスト条件|ngルール|出力ルール|直近の投稿|出力に含めてはいけない)/i;

      const looksLikePromptEcho = (candidate) => {{
        const s = String(candidate || '').trim();
        if (!s) return true;
        if (promptLeakLineRe.test(s)) return true;
        const cCompact = normText(s).replace(/[…\\.]{1,3}$/, '');
        if (cCompact.length >= 24 && promptCompact.length >= 30) {{
          // 候補の先頭・中盤から32文字ブロックがそのまま送信プロンプト内に含まれていればエコーと判定
          const probeLen = Math.min(32, cCompact.length);
          const probes = [
            cCompact.slice(0, probeLen),
            cCompact.slice(Math.floor(Math.max(0, cCompact.length - probeLen) / 2), Math.floor(Math.max(0, cCompact.length - probeLen) / 2) + probeLen),
          ];
          for (const pr of probes) {{
            if (pr.length >= 24 && promptCompact.includes(pr)) return true;
          }}
        }}
        return false;
      }};

      const cleanBlock = (raw) => {{
        const lines = String(raw || '').split(/\\r?\\n/).map(x => x.trim());
        const kept = [];
        for (const ln of lines) {{
          if (!ln) {{
            if (kept.length && kept[kept.length - 1] !== '') kept.push('');
            continue;
          }}
          const low = ln.toLowerCase();
          if (uiNoise.has(low)) continue;
          if (disclaimerRe.test(ln)) continue;
          if (pendingRe.test(ln)) continue;
          if (promptLineSet.has(ln)) continue;
          if (promptLeakLineRe.test(ln)) continue;
          if (/^\\d+[.．]【/.test(ln)) continue;
          kept.push(ln);
        }}
        return kept.join('\\n').trim();
      }};

      // 生成中インジケータ検出（Geminiの思考・ストリーミング状態も含む）
      const stopBtns = Array.from(document.querySelectorAll(
        'button[aria-label*="Stop" i], button[aria-label*="停止"], button[aria-label*="中止"], button[aria-label*="回答を停止"], button[data-testid*="stop" i], .stop-icon, mat-icon[data-mat-icon-name="stop"]'
      )).filter(b => {{
        const r = b.getBoundingClientRect();
        return r.width > 8 && r.height > 8 && !b.disabled;
      }});
      const loadingNodes = isGemini
        ? Array.from(document.querySelectorAll('bard-avatar[is-loading], .avatar_spinner_animation, model-response [aria-busy="true"], .response-streaming'))
            .filter(el => {{
              const r = el.getBoundingClientRect();
              return r.width > 4 && r.height > 4;
            }})
        : [];
      const isGenerating = stopBtns.length > 0 || loadingNodes.length > 0;

      const SELS = isGemini
        ? [
            'model-response message-content .markdown',
            'model-response message-content',
            'model-response .model-response-text',
            '.response-content-markdown',
            'model-response .markdown',
            'model-response'
          ]
        : [
            '[data-message-author-role="assistant"] .markdown',
            '[data-message-author-role="assistant"] .prose',
            '[data-message-author-role="assistant"]',
            '[data-content="ai-message"]',
            '.ds-markdown',
            'model-response message-content .markdown',
            'model-response message-content',
            'model-response .markdown',
            'model-response',
            '.response-content-markdown',
            '.model-response-text',
            'message-content',
            '.message-content',
            '.markdown-body',
            '.markdown',
            '.prose',
            '[data-testid*="assistant"]',
            '[data-testid*="response"]',
            'article'
          ];

      let best = '';
      for (const s of SELS) {{
        try {{
          const els = Array.from(document.querySelectorAll(s));
          for (let i = els.length - 1; i >= 0; i--) {{
            const el = els[i];
            const role = (el.getAttribute && (el.getAttribute('data-message-author-role') || '').toLowerCase()) || '';
            if (role === 'user') continue;
            if (el.closest && el.closest(USER_ANCESTOR_SEL)) continue;
            if (el.querySelector && el.querySelector('textarea, input, user-query')) continue;
            const rawTxt = String(el.innerText || '').trim();
            if (!rawTxt || beforeSelSet.has(rawTxt)) continue;
            if (promptHead && rawTxt.includes(promptHead) && rawTxt.length < promptFull.length + 40) continue;
            if (looksLikePromptEcho(rawTxt)) continue;
            const c = cleanBlock(rawTxt);
            if (c.length >= 12 && !looksLikePromptEcho(c)) {{
              best = c;
              break;
            }}
          }}
          if (best) break;
        }} catch (e) {{}}
      }}

      // Fallback: body diff（Geminiではユーザープロンプト誤取得防止のため無効化）
      if (!best && !isGemini && document.body) {{
        const curLines = String(document.body.innerText || '').split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
        const diffLines = curLines.filter(ln => !beforeBodySet.has(ln) && !promptLineSet.has(ln));
        const c = cleanBlock(diffLines.join('\\n'));
        if (c.length >= 15 && !looksLikePromptEcho(c)) best = c;
      }}

      return JSON.stringify({{ text: best, isGenerating }});
    }})();
    """


# ==============================================================================
# Pure-Stdlib Minimal RFC 6455 WebSocket Client for Chrome DevTools Protocol
# ==============================================================================
class _MiniCdpClient:
    def __init__(self, ws_url: str, timeout: float = 15.0):
        # ws://127.0.0.1:PORT/devtools/page/...
        if not ws_url.startswith("ws://"):
            raise RuntimeError(f"Unsupported WebSocket URL: {ws_url}")
        rest = ws_url[5:]
        slash = rest.find("/")
        host_port = rest if slash < 0 else rest[:slash]
        path = "/" if slash < 0 else rest[slash:]
        if ":" in host_port:
            host, port_s = host_port.rsplit(":", 1)
            port = int(port_s)
        else:
            host, port = host_port, 80

        self._sock = socket.create_connection((host, port), timeout=timeout)
        self._sock.settimeout(timeout)
        self._buf = bytearray()
        self._msg_id = 0

        key = base64.b64encode(os.urandom(16)).decode("ascii")
        req = (
            f"GET {path} HTTP/1.1\r\n"
            f"Host: {host}:{port}\r\n"
            f"Upgrade: websocket\r\n"
            f"Connection: Upgrade\r\n"
            f"Sec-WebSocket-Key: {key}\r\n"
            f"Sec-WebSocket-Version: 13\r\n\r\n"
        )
        self._sock.sendall(req.encode("ascii"))

        hdr = b""
        while b"\r\n\r\n" not in hdr:
            chunk = self._sock.recv(4096)
            if not chunk:
                raise RuntimeError("CDP WebSocket handshake closed unexpectedly")
            hdr += chunk
        head_part, leftover = hdr.split(b"\r\n\r\n", 1)
        if b"101" not in head_part.splitlines()[0]:
            raise RuntimeError(f"CDP handshake rejected: {head_part.decode('utf-8', 'replace')[:120]}")
        if leftover:
            self._buf.extend(leftover)

    def close(self) -> None:
        try:
            self._sock.close()
        except Exception:
            pass

    def _read_exact(self, n: int) -> bytes:
        while len(self._buf) < n:
            chunk = self._sock.recv(65536)
            if not chunk:
                raise RuntimeError("CDP WebSocket connection closed")
            self._buf.extend(chunk)
        out = bytes(self._buf[:n])
        del self._buf[:n]
        return out

    def _send_text(self, text: str) -> None:
        payload = text.encode("utf-8")
        mask = os.urandom(4)
        header = bytearray([0x81])
        length = len(payload)
        if length < 126:
            header.append(0x80 | length)
        elif length < 65536:
            header.append(0x80 | 126)
            header.extend(struct.pack("!H", length))
        else:
            header.append(0x80 | 127)
            header.extend(struct.pack("!Q", length))
        header.extend(mask)
        masked = bytes(b ^ mask[i & 3] for i, b in enumerate(payload))
        self._sock.sendall(bytes(header) + masked)

    def _recv_frame(self) -> Tuple[int, bytes]:
        while True:
            b1, b2 = self._read_exact(2)
            opcode = b1 & 0x0F
            masked = bool(b2 & 0x80)
            length = b2 & 0x7F
            if length == 126:
                length = struct.unpack("!H", self._read_exact(2))[0]
            elif length == 127:
                length = struct.unpack("!Q", self._read_exact(8))[0]
            mask = self._read_exact(4) if masked else b""
            payload = self._read_exact(length)
            if masked:
                payload = bytes(b ^ mask[i & 3] for i, b in enumerate(payload))
            if opcode == 0x9:  # ping -> pong
                self._send_pong(payload)
                continue
            if opcode == 0xA:  # pong
                continue
            return opcode, payload

    def _send_pong(self, payload: bytes) -> None:
        mask = os.urandom(4)
        header = bytearray([0x8A, 0x80 | min(125, len(payload))])
        header.extend(mask)
        pl = payload[:125]
        masked = bytes(b ^ mask[i & 3] for i, b in enumerate(pl))
        self._sock.sendall(bytes(header) + masked)

    def call(self, method: str, params: Optional[Dict[str, Any]] = None, timeout: float = 15.0) -> Dict[str, Any]:
        self._msg_id += 1
        cid = self._msg_id
        self._sock.settimeout(timeout)
        self._send_text(json.dumps({"id": cid, "method": method, "params": params or {}}, ensure_ascii=False))
        deadline = time.time() + timeout
        while time.time() < deadline:
            opcode, data = self._recv_frame()
            if opcode == 0x8:
                raise RuntimeError("CDP closed by peer")
            if opcode not in (0x1, 0x2):
                continue
            try:
                msg = json.loads(data.decode("utf-8", errors="replace"))
            except Exception:
                continue
            if msg.get("id") == cid:
                if "error" in msg:
                    raise RuntimeError(str(msg["error"]))
                return msg.get("result") or {}
        raise RuntimeError(f"CDP timeout calling {method}")

    def eval_js(self, expression: str, timeout: float = 12.0) -> Any:
        res = self.call(
            "Runtime.evaluate",
            {
                "expression": expression,
                "returnByValue": True,
                "awaitPromise": False,
            },
            timeout=timeout,
        )
        return (res.get("result") or {}).get("value")


# ==============================================================================
# Tier 1: Native Windows Edge/Chrome CDP Driver (Headless or Visible, Zero Pip!)
# ==============================================================================
def _register_proc(proc: subprocess.Popen, profile_dir: str = "") -> None:
    with _ACTIVE_PROCS_LOCK:
        _ACTIVE_PROCS.add(proc)
        if profile_dir:
            _ACTIVE_PROFILE_DIRS.add(os.path.abspath(profile_dir))


def _unregister_proc(proc: Optional[subprocess.Popen]) -> None:
    if proc is None:
        return
    with _ACTIVE_PROCS_LOCK:
        _ACTIVE_PROCS.discard(proc)


def _terminate_proc(proc: Optional[subprocess.Popen]) -> None:
    if proc is None:
        return
    pid = getattr(proc, "pid", None)
    try:
        if sys.platform == "win32" and pid:
            # Windowsでは親PIDのみ終了しても子プロセス(GPU/Crashpad/Renderer等)が残って
            # フォルダロックの原因になるため、プロセスツリーごと確実に終了する
            try:
                subprocess.run(
                    ["taskkill", "/F", "/T", "/PID", str(pid)],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    timeout=5.0,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
            except Exception:
                pass
        if proc.poll() is None:
            proc.terminate()
            try:
                proc.wait(timeout=2.0)
            except Exception:
                proc.kill()
                try:
                    proc.wait(timeout=1.5)
                except Exception:
                    pass
    except Exception:
        pass
    finally:
        _unregister_proc(proc)


def _kill_orphans_by_profile_dir(profile_dir: str) -> None:
    """
    Windowsで強制終了等により取り残された、このアプリ専用プロファイル
    (ai_window_profile) を掴んでいるブラウザ残骸プロセスのみを終了する。
    ※ ユーザーの通常ブラウザには一切触れない。
    """
    if sys.platform != "win32" or not profile_dir:
        return
    abs_prof = os.path.abspath(profile_dir)
    if "ai_window_profile" not in abs_prof.lower():
        return
    escaped = abs_prof.replace("'", "''")
    ps_cmd = (
        f"$p = '{escaped}'; "
        "Get-CimInstance Win32_Process | "
        "Where-Object { $_.Name -match '^(chrome|msedge|brave)\\.exe$' -and $_.CommandLine -and $_.CommandLine.IndexOf($p, [System.StringComparison]::OrdinalIgnoreCase) -ge 0 } | "
        "ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"
    )
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-WindowStyle", "Hidden", "-Command", ps_cmd],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=5.0,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except Exception:
        pass


def cleanup_all_web_ai_processes(profile_dir: str = "") -> None:
    """アプリ終了時に Web AI 用の子プロセスツリーをすべて解放し、フォルダロックを防ぐ"""
    with _ACTIVE_PROCS_LOCK:
        procs = list(_ACTIVE_PROCS)
        prof_dirs = set(_ACTIVE_PROFILE_DIRS)
    for proc in procs:
        _terminate_proc(proc)
    if profile_dir:
        prof_dirs.add(os.path.abspath(profile_dir))
    for pdir in prof_dirs:
        _kill_orphans_by_profile_dir(pdir)


atexit.register(cleanup_all_web_ai_processes)


def _generate_via_native_cdp(
    engine: str,
    prompt: str,
    show_window: bool = False,
    timeout_sec: int = 85,
    profile_dir: str = "",
) -> Tuple[bool, str, str]:
    browser_exe = find_chromium_browser()
    if not browser_exe:
        return False, "", "Chrome/Edgeブラウザが見つかりません"

    url = WEB_AI_URLS[engine]
    port = _pick_free_port()
    base_prof = profile_dir or os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "ai_window_profile")
    # 毎回競合しないようプロファイルをエンジン・モードで分離しつつログイン維持
    user_data_dir = os.path.abspath(os.path.join(base_prof, "cdp_profile"))
    os.makedirs(user_data_dir, exist_ok=True)

    args = [
        browser_exe,
        f"--remote-debugging-port={port}",
        f"--user-data-dir={user_data_dir}",
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-blink-features=AutomationControlled",
        "--disable-extensions",
        "--disable-popup-blocking",
        "--disable-crash-reporter",
        "--no-crash-upload",
        "--disable-background-networking",
        "--disable-component-update",
        "--disable-sync",
        "--metrics-recording-only",
        "--lang=ja-JP",
        "--window-size=1100,820",
    ]
    if not show_window:
        args.append("--headless=new")
        args.append("--disable-gpu")
    args.append(url)

    creation_flags = 0
    if sys.platform == "win32" and not show_window:
        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)

    proc: Optional[subprocess.Popen] = None
    cdp: Optional[_MiniCdpClient] = None
    with _PROFILE_LOCK:
        try:
            proc = subprocess.Popen(
                args,
                cwd=tempfile.gettempdir(),
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=creation_flags,
            )
            _register_proc(proc, base_prof)

            # CDP エンドポイント待機
            ws_url = ""
            start_t = time.time()
            while time.time() - start_t < 15.0:
                if proc.poll() is not None:
                    return False, "", f"ブラウザが予期せず終了しました (code={proc.returncode})"
                try:
                    with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/list", timeout=1.5) as resp:
                        tabs = json.loads(resp.read().decode("utf-8", errors="replace"))
                    for tab in tabs:
                        if tab.get("type") == "page" and tab.get("webSocketDebuggerUrl"):
                            ws_url = str(tab["webSocketDebuggerUrl"])
                            break
                    if ws_url:
                        break
                except Exception:
                    pass
                time.sleep(0.35)

            if not ws_url:
                return False, "", "ブラウザのCDP接続ポートに接続できませんでした"

            cdp = _MiniCdpClient(ws_url, timeout=15.0)
            cdp.call("Runtime.enable")
            try:
                cdp.call("Page.enable")
            except Exception:
                pass

            # ページ読込待機
            load_deadline = time.time() + 18.0
            while time.time() < load_deadline:
                rs = cdp.eval_js("document.readyState")
                if rs in ("interactive", "complete"):
                    break
                time.sleep(0.4)
            time.sleep(1.5)

            # 同意モーダル解除 & 入力欄検出ループ
            sent = False
            before_snap: Dict[str, Any] = {}
            inject_deadline = time.time() + 24.0
            while time.time() < inject_deadline:
                try:
                    cdp.eval_js(_build_dismiss_modals_js())
                except Exception:
                    pass
                time.sleep(0.5)
                try:
                    snap_raw = cdp.eval_js(_build_snapshot_js())
                    if isinstance(snap_raw, str) and snap_raw.startswith("{"):
                        before_snap = json.loads(snap_raw)
                except Exception:
                    pass
                res = cdp.eval_js(_build_inject_prompt_js(prompt))
                if res == "SENT":
                    sent = True
                    break
                time.sleep(1.2)

            if not sent:
                return False, "", f"入力欄が見つかりませんでした ({engine})"

            # 応答ポーリング（6秒後に入力欄に残っていれば再送信）
            poll_start = time.time()
            poll_deadline = poll_start + max(30, int(timeout_sec))
            retried_submit = False
            last_text = ""
            stable_ticks = 0

            while time.time() < poll_deadline:
                elapsed = time.time() - poll_start
                if not retried_submit and not last_text and elapsed >= 6.0:
                    retried_submit = True
                    try:
                        cdp.eval_js(_build_retry_submit_js())
                    except Exception:
                        pass

                raw_eval = cdp.eval_js(_build_extract_response_js(prompt, before_snap))
                cur_text = ""
                is_gen = False
                if isinstance(raw_eval, str) and raw_eval.startswith("{"):
                    try:
                        obj = json.loads(raw_eval)
                        cur_text = str(obj.get("text") or "").strip()
                        is_gen = bool(obj.get("isGenerating"))
                    except Exception:
                        pass

                if len(cur_text) >= 12:
                    if cur_text == last_text:
                        stable_ticks += 1
                        if (not is_gen and stable_ticks >= 3) or stable_ticks >= 7:
                            return True, cur_text, ""
                    else:
                        last_text = cur_text
                        stable_ticks = 0
                elif elapsed >= 45.0 and not is_gen:
                    return False, "", f"{engine} から応答が得られませんでした（45秒無応答）"

                time.sleep(1.3)

            if len(last_text) >= 12:
                return True, last_text, ""
            return False, "", f"{engine} 応答待機タイムアウト ({timeout_sec}秒)"
        except Exception as e:
            return False, "", f"ブラウザ自動生成エラー({engine}): {e}"
        finally:
            if cdp is not None:
                try:
                    cdp.call("Browser.close", timeout=2.0)
                except Exception:
                    pass
                cdp.close()
            if proc is not None:
                try:
                    proc.wait(timeout=1.5)
                except Exception:
                    pass
            _terminate_proc(proc)


# ==============================================================================
# Tier 2: Playwright Fallback Driver (Headless or Visible)
# ==============================================================================
def _generate_via_playwright(
    engine: str,
    prompt: str,
    show_window: bool = False,
    timeout_sec: int = 85,
    profile_dir: str = "",
) -> Tuple[bool, str, str]:
    if not is_playwright_available():
        return False, "", "Playwright未インストール"
    url = WEB_AI_URLS[engine]
    base_prof = profile_dir or os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "ai_window_profile")
    pw_prof = os.path.abspath(os.path.join(base_prof, "pw_profile"))
    os.makedirs(pw_prof, exist_ok=True)

    with _PROFILE_LOCK:
        try:
            from playwright.sync_api import sync_playwright

            with sync_playwright() as p:
                launch_kwargs: Dict[str, Any] = {
                    "headless": not show_window,
                    "args": ["--disable-blink-features=AutomationControlled", "--lang=ja-JP"],
                    "viewport": {"width": 1100, "height": 820},
                }
                ctx = None
                for ch in ("chrome", "msedge", None):
                    try:
                        kw = dict(launch_kwargs)
                        if ch:
                            kw["channel"] = ch
                        ctx = p.chromium.launch_persistent_context(pw_prof, **kw)
                        break
                    except Exception:
                        continue
                if ctx is None:
                    return False, "", "Playwrightブラウザの起動に失敗しました"
                try:
                    page = ctx.pages[0] if ctx.pages else ctx.new_page()
                    page.goto(url, wait_until="domcontentloaded", timeout=25000)
                    time.sleep(1.5)

                    sent = False
                    before_snap: Dict[str, Any] = {}
                    inject_deadline = time.time() + 22.0
                    while time.time() < inject_deadline:
                        try:
                            page.evaluate(_build_dismiss_modals_js())
                        except Exception:
                            pass
                        time.sleep(0.5)
                        try:
                            snap_raw = page.evaluate(_build_snapshot_js())
                            if isinstance(snap_raw, str) and snap_raw.startswith("{"):
                                before_snap = json.loads(snap_raw)
                        except Exception:
                            pass
                        res = page.evaluate(_build_inject_prompt_js(prompt))
                        if res == "SENT":
                            sent = True
                            break
                        time.sleep(1.2)

                    if not sent:
                        return False, "", f"入力欄が見つかりませんでした ({engine})"

                    poll_start = time.time()
                    poll_deadline = poll_start + max(30, int(timeout_sec))
                    retried = False
                    last_text = ""
                    stable = 0
                    while time.time() < poll_deadline:
                        elapsed = time.time() - poll_start
                        if not retried and not last_text and elapsed >= 6.0:
                            retried = True
                            try:
                                page.evaluate(_build_retry_submit_js())
                            except Exception:
                                pass
                        raw_eval = page.evaluate(_build_extract_response_js(prompt, before_snap))
                        cur_text = ""
                        is_gen = False
                        if isinstance(raw_eval, str) and raw_eval.startswith("{"):
                            obj = json.loads(raw_eval)
                            cur_text = str(obj.get("text") or "").strip()
                            is_gen = bool(obj.get("isGenerating"))
                        if len(cur_text) >= 12:
                            if cur_text == last_text:
                                stable += 1
                                if (not is_gen and stable >= 3) or stable >= 7:
                                    return True, cur_text, ""
                            else:
                                last_text = cur_text
                                stable = 0
                        elif elapsed >= 45.0 and not is_gen:
                            return False, "", f"{engine} から応答が得られませんでした"
                        time.sleep(1.3)

                    if len(last_text) >= 12:
                        return True, last_text, ""
                    return False, "", f"{engine} 応答待機タイムアウト"
                finally:
                    try:
                        ctx.close()
                    except Exception:
                        pass
        except Exception as e:
            return False, "", f"Playwright実行エラー({engine}): {e}"


# ==============================================================================
# Tier 3: PySide6 QtWebEngine Subprocess (Hidden or Visible)
# ==============================================================================
def _generate_via_pyside6_subproc(
    engine: str,
    prompt: str,
    show_window: bool = True,
    timeout_sec: int = 85,
    profile_dir: str = "",
) -> Tuple[bool, str, str]:
    if not is_pyside6_available():
        return False, "", "PySide6未インストール"

    tmp_prompt = ""
    try:
        with tempfile.NamedTemporaryFile("w", encoding="utf-8", suffix=".txt", delete=False) as tf:
            tf.write(prompt)
            tmp_prompt = tf.name

        script_path = os.path.abspath(__file__)
        cmd = [
            _resolve_python_exe(),
            script_path,
            "--engine",
            engine,
            "--prompt-file",
            tmp_prompt,
            "--timeout",
            str(max(30, int(timeout_sec))),
        ]
        if not show_window:
            cmd.append("--hidden")
        if profile_dir:
            cmd.extend(["--profile-dir", profile_dir])

        env = os.environ.copy()
        env["PYTHONIOENCODING"] = "utf-8"
        env["PYTHONUTF8"] = "1"
        env.setdefault("QTWEBENGINE_DISABLE_SANDBOX", "1")
        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if (sys.platform == "win32" and not show_window) else 0

        proc: Optional[subprocess.Popen] = None
        try:
            proc = subprocess.Popen(
                cmd,
                cwd=tempfile.gettempdir(),
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
                errors="replace",
                env=env,
                creationflags=creation_flags,
            )
            _register_proc(proc, profile_dir)
            stdout_txt, stderr_txt = proc.communicate(timeout=max(40, int(timeout_sec) + 20))
        except subprocess.TimeoutExpired:
            _terminate_proc(proc)
            return False, "", f"AI専用ウィンドウがタイムアウトしました({engine}, {timeout_sec}秒)"
        finally:
            _terminate_proc(proc)

        for line in reversed((stdout_txt or "").splitlines()):
            line = line.strip()
            if line.startswith("{") and line.endswith("}"):
                try:
                    obj = json.loads(line)
                    if obj.get("ok") and str(obj.get("text") or "").strip():
                        return True, str(obj["text"]).strip(), ""
                    return False, "", str(obj.get("error") or "AI専用ウィンドウ出力取得失敗")
                except Exception:
                    pass
        err_tail = (stderr_txt or stdout_txt or "").strip().splitlines()
        detail = err_tail[-1][:180] if err_tail else f"終了コード {proc.returncode if proc else -1}"
        return False, "", f"AI専用ウィンドウ取得失敗({engine}): {detail}"
    except Exception as e:
        return False, "", f"AI専用ウィンドウ起動エラー({engine}): {e}"
    finally:
        if tmp_prompt and os.path.exists(tmp_prompt):
            try:
                os.remove(tmp_prompt)
            except Exception:
                pass


# ==============================================================================
# Public Entry Point
# ==============================================================================
def generate_via_ai_window(
    engine: str,
    prompt: str,
    timeout_sec: int = 85,
    profile_dir: str = "",
    show_window: bool = True,
) -> Tuple[bool, str, str]:
    """
    Web AI (duckai / gemini / venice / plai / deepai / copilot 等) から本文を生成する。
    - show_window=False: ウィンドウを出さずにヘッドレス/裏側で実行
    - show_window=True : 専用ウィンドウを画面表示して実行
    Returns: (ok, raw_text, error_msg)
    """
    eng = str(engine or "").strip().lower()
    if eng not in WEB_AI_URLS:
        return False, "", f"Web AI未対応エンジン: {eng}"

    errors: List[str] = []

    # 1. Windows標準 Chrome/Edge CDP (追加pip不要・最軽量・--headless=new 完全非表示対応)
    if find_chromium_browser():
        ok, txt, err = _generate_via_native_cdp(
            eng,
            prompt,
            show_window=show_window,
            timeout_sec=timeout_sec,
            profile_dir=profile_dir,
        )
        if ok:
            return True, txt, ""
        errors.append(err)

    # 2. Playwright フォールバック
    if is_playwright_available():
        ok, txt, err = _generate_via_playwright(
            eng,
            prompt,
            show_window=show_window,
            timeout_sec=timeout_sec,
            profile_dir=profile_dir,
        )
        if ok:
            return True, txt, ""
        errors.append(err)

    # 3. PySide6 QtWebEngine フォールバック
    if is_pyside6_available():
        ok, txt, err = _generate_via_pyside6_subproc(
            eng,
            prompt,
            show_window=show_window,
            timeout_sec=timeout_sec,
            profile_dir=profile_dir,
        )
        if ok:
            return True, txt, ""
        errors.append(err)

    if not errors:
        return False, "", "Chrome / Edge / Playwright / PySide6 が見つかりません"
    return False, "", " / ".join(e for e in errors if e)[:220]


# ==============================================================================
# Subprocess Worker: PySide6 QtWebEngine AI Window Runner
# ==============================================================================
def _run_qt_worker(engine: str, prompt: str, timeout_sec: int, profile_dir: str, hidden: bool = False) -> int:
    os.environ.setdefault("QTWEBENGINE_DISABLE_SANDBOX", "1")
    from PySide6.QtCore import Qt, QTimer, QUrl
    from PySide6.QtWebEngineCore import QWebEnginePage, QWebEngineProfile
    from PySide6.QtWebEngineWidgets import QWebEngineView
    from PySide6.QtWidgets import QApplication

    url = WEB_AI_URLS[engine]
    app = QApplication(sys.argv[:1])

    prof_path = profile_dir or os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "ai_window_profile")
    os.makedirs(prof_path, exist_ok=True)
    profile = QWebEngineProfile("ThreadsAPIAI_WebAI", app)
    profile.setPersistentStoragePath(prof_path)
    profile.setCachePath(os.path.join(prof_path, "cache"))

    page = QWebEnginePage(profile)
    view = QWebEngineView()
    view.setPage(page)
    view.setWindowTitle(f"Threads APIAI - AI専用ウィンドウ ({engine})")
    view.resize(1040, 780)
    if hidden:
        view.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
        view.setWindowFlags(Qt.WindowType.Tool | Qt.WindowType.FramelessWindowHint)
        view.move(-32000, -32000)
    view.show()

    state: Dict[str, Any] = {
        "sent": False,
        "before_snap": {},
        "last_text": "",
        "stable_ticks": 0,
        "inject_tries": 0,
        "poll_ticks": 0,
        "retried_submit": False,
        "done": False,
    }

    def finish(ok: bool, text: str = "", error: str = "") -> None:
        if state["done"]:
            return
        state["done"] = True
        print(json.dumps({"ok": ok, "text": text, "error": error}, ensure_ascii=False), flush=True)
        try:
            view.close()
        except Exception:
            pass
        app.quit()

    def try_inject() -> None:
        if state["done"] or state["sent"]:
            return
        state["inject_tries"] += 1
        page.runJavaScript(_build_dismiss_modals_js())

        def on_snap(snap_raw) -> None:
            if isinstance(snap_raw, str) and snap_raw.startswith("{"):
                try:
                    state["before_snap"] = json.loads(snap_raw)
                except Exception:
                    pass

            def on_res(res) -> None:
                if res == "SENT":
                    state["sent"] = True
                elif state["inject_tries"] < 14:
                    QTimer.singleShot(1400, try_inject)
                else:
                    finish(False, error=f"入力欄が見つかりませんでした ({engine}: {res})")

            page.runJavaScript(_build_inject_prompt_js(prompt), on_res)

        page.runJavaScript(_build_snapshot_js(), on_snap)

    def poll_output() -> None:
        if state["done"] or not state["sent"]:
            return
        state["poll_ticks"] += 1
        if not state["retried_submit"] and not state["last_text"] and state["poll_ticks"] == 5:
            state["retried_submit"] = True
            page.runJavaScript(_build_retry_submit_js())

        def on_eval(raw_eval) -> None:
            cur = ""
            is_gen = False
            if isinstance(raw_eval, str) and raw_eval.startswith("{"):
                try:
                    obj = json.loads(raw_eval)
                    cur = str(obj.get("text") or "").strip()
                    is_gen = bool(obj.get("isGenerating"))
                except Exception:
                    pass
            if len(cur) >= 12:
                if cur == state["last_text"]:
                    state["stable_ticks"] += 1
                    if (not is_gen and state["stable_ticks"] >= 3) or state["stable_ticks"] >= 7:
                        finish(True, text=cur)
                else:
                    state["last_text"] = cur
                    state["stable_ticks"] = 0

        page.runJavaScript(_build_extract_response_js(prompt, state["before_snap"]), on_eval)

    page.loadFinished.connect(lambda _ok: QTimer.singleShot(1600, try_inject))

    poll_timer = QTimer()
    poll_timer.timeout.connect(poll_output)
    poll_timer.start(1300)

    QTimer.singleShot(int(timeout_sec) * 1000, lambda: finish(False, error=f"応答待機タイムアウト ({engine})"))

    view.setUrl(QUrl(url))
    app.exec()
    return 0


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--engine", required=True)
    parser.add_argument("--prompt-file", required=True)
    parser.add_argument("--timeout", type=int, default=85)
    parser.add_argument("--profile-dir", default="")
    parser.add_argument("--hidden", action="store_true")
    args = parser.parse_args()

    with open(args.prompt_file, "r", encoding="utf-8") as f:
        prompt = f.read()
    sys.exit(_run_qt_worker(args.engine.strip().lower(), prompt, args.timeout, args.profile_dir, hidden=args.hidden))


if __name__ == "__main__":
    main()
