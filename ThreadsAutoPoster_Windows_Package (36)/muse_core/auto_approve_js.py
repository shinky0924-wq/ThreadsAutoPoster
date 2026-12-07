# -*- coding: utf-8 -*-
"""
ステルス偽装 & Muse「承認」ボタン自動検出・クリック用 JavaScript 生成モジュール。
ハードコードを避け、muse_config.json の設定値をそのままランタイム注入＆動的更新できます。
"""
import json
from typing import Any, Dict


def build_stealth_js(stealth_cfg: Dict[str, Any]) -> str:
    """DocumentCreation 時に注入するステルス保護スクリプト（QtWebEngine特有のBOT判定シグナルを低減）"""
    hide_wd = bool(stealth_cfg.get("hide_webdriver", True))
    spoof_chrome = bool(stealth_cfg.get("spoof_chrome_runtime", True))
    spoof_plugins = bool(stealth_cfg.get("spoof_plugins", True))
    langs = stealth_cfg.get("spoof_languages") or ["ja-JP", "ja", "en-US", "en"]
    langs_json = json.dumps(langs, ensure_ascii=False)

    return f"""
    (() => {{
      try {{
        if ({'true' if hide_wd else 'false'}) {{
          Object.defineProperty(navigator, 'webdriver', {{
            get: () => undefined,
            configurable: true
          }});
        }}
        Object.defineProperty(navigator, 'languages', {{
          get: () => {langs_json},
          configurable: true
        }});
        if ({'true' if spoof_chrome else 'false'} && !window.chrome) {{
          Object.defineProperty(window, 'chrome', {{
            value: {{
              runtime: {{}},
              app: {{ isInstalled: false }},
              csi: () => ({{}}),
              loadTimes: () => ({{}})
            }},
            configurable: true
          }});
        }}
        if ({'true' if spoof_plugins else 'false'} && (!navigator.plugins || navigator.plugins.length === 0)) {{
          const fakePlugins = [
            {{ name: 'PDF Viewer', filename: 'internal-pdf-viewer', description: 'Portable Document Format' }},
            {{ name: 'Chrome PDF Viewer', filename: 'internal-pdf-viewer', description: 'Portable Document Format' }},
            {{ name: 'Chromium PDF Viewer', filename: 'internal-pdf-viewer', description: 'Portable Document Format' }}
          ];
          fakePlugins.item = (i) => fakePlugins[i] || null;
          fakePlugins.namedItem = (n) => fakePlugins.find((p) => p.name === n) || null;
          fakePlugins.refresh = () => {{}};
          Object.defineProperty(navigator, 'plugins', {{
            get: () => fakePlugins,
            configurable: true
          }});
        }}
        if (!navigator.hardwareConcurrency || navigator.hardwareConcurrency < 2) {{
          Object.defineProperty(navigator, 'hardwareConcurrency', {{
            get: () => 4,
            configurable: true
          }});
        }}
        if (typeof navigator.deviceMemory === 'undefined') {{
          Object.defineProperty(navigator, 'deviceMemory', {{
            get: () => 8,
            configurable: true
          }});
        }}
        if (navigator.permissions && typeof navigator.permissions.query === 'function') {{
          const origQuery = navigator.permissions.query.bind(navigator.permissions);
          navigator.permissions.query = (params) => {{
            if (params && params.name === 'notifications' && typeof Notification !== 'undefined') {{
              return Promise.resolve({{ state: Notification.permission }});
            }}
            return origQuery(params);
          }};
        }}
      }} catch (e) {{}}
    }})();
    """


_CHECKPOINT_DETECT_HELPER_JS = r"""
      function detectCheckpointOrSuspension() {
        try {
          const href = String(window.location.href || "").toLowerCase();
          if (!href || href.startsWith("about:")) return null;

          // 1. URLベースの確実な検知
          if (
            href.includes("/accounts/suspended") ||
            href.includes("/accounts/disabled") ||
            href.includes("/account_disabled")
          ) {
            return { kind: "account_suspended", detail: "アカウント停止ページURLを検出 (" + window.location.href + ")" };
          }
          if (
            href.includes("/challenge/") ||
            href.includes("/checkpoint/") ||
            href.includes("/confirm_human") ||
            href.includes("/captcha")
          ) {
            return { kind: "checkpoint_detected", detail: "人間確認/セキュリティチェックURLを検出 (" + window.location.href + ")" };
          }

          // 2. CAPTCHA iframe 検知
          const capIframe = document.querySelector(
            'iframe[src*="captcha"], iframe[src*="arkoselabs"], iframe[src*="recaptcha"], iframe[src*="hcaptcha"], iframe[src*="turnstile"]'
          );
          if (capIframe) {
            const r = capIframe.getBoundingClientRect();
            if (r.width > 20 && r.height > 20) {
              return { kind: "checkpoint_detected", detail: "CAPTCHA認証フレームを検出しました" };
            }
          }

          // 3. ページ本文・ダイアログ・見出しからの高精度テキスト検知
          // ユーザー自身の投稿本文やチャット入力欄による誤検知を防ぐため、
          // モーダル/見出し/フォーム領域を優先し、通常フィード投稿記事は除外する
          const collectTargetText = () => {
            const parts = [];
            const priorityNodes = document.querySelectorAll(
              '[role="dialog"], [role="alertdialog"], [aria-modal="true"], h1, h2, h3, form'
            );
            for (const el of priorityNodes) {
              if (!el || !el.isConnected) continue;
              if (el.closest("textarea, [contenteditable='true']")) continue;
              const t = String(el.innerText || "").trim();
              if (t && t.length <= 2200) parts.push(t);
            }
            // 通常フィード投稿(/post/)やMuseチャット入力欄が無い画面なら body 全体も参照
            const hasFeedPost = Boolean(document.querySelector('a[href*="/post/"]'));
            const hasMuseInput = Boolean(document.querySelector("textarea, [data-lexical-editor='true'], [contenteditable='true'][role='textbox']"));
            if (!hasFeedPost && !hasMuseInput && document.body) {
              parts.push(String(document.body.innerText || "").slice(0, 3500));
            }
            return parts.join("\n").replace(/\s+/g, " ").trim();
          };

          const rawText = collectTargetText();
          if (!rawText) return null;
          const low = rawText.toLowerCase();

          // 3a. アカウント停止・無効化
          const suspendPatterns = [
            "あなたのアカウントが停止されました",
            "アカウントが停止されました",
            "アカウントが一時停止されました",
            "アカウントは無効になりました",
            "この決定に対する再審査はリクエストできません",
            "コミュニティ規定に違反していると判断されました",
            "your account has been suspended",
            "we suspended your account",
            "your account has been disabled",
            "your account was disabled",
            "account has been suspended",
            "account has been disabled"
          ];
          for (const pat of suspendPatterns) {
            if (low.includes(pat.toLowerCase())) {
              return { kind: "account_suspended", detail: "アカウント停止画面を検出: 「" + pat + "」" };
            }
          }

          // 3b. 人間確認・不審なアクティビティ・電話番号SMS認証
          const humanPatterns = [
            "あなたが人間であることを確認",
            "人間であることを確認",
            "ロボットではないことを確認",
            "ロボットではありません",
            "セキュリティチェックを完了",
            "不審なアクティビティを検出",
            "不審なログインを検出",
            "confirm you're human",
            "confirm you are human",
            "verify you're human",
            "verify that you're human",
            "help us confirm it's you",
            "confirm it's you",
            "we detected unusual activity",
            "unusual login attempt",
            "suspicious activity"
          ];
          for (const pat of humanPatterns) {
            if (low.includes(pat.toLowerCase())) {
              return { kind: "checkpoint_detected", detail: "人間確認/セキュリティチェックを検出: 「" + pat + "」" };
            }
          }

          const phoneTriggers = [
            "電話番号を入力",
            "電話番号を追加",
            "電話番号を確認",
            "smsで確認コード",
            "確認コードを入力",
            "enter your phone number",
            "add a phone number",
            "verify your phone",
            "enter the confirmation code",
            "enter confirmation code"
          ];
          const hasTelInput = Boolean(document.querySelector('input[type="tel"], input[name*="phone"], input[autocomplete="tel"]'));
          const phoneVerifyContext = ["確認", "認証", "コード", "sms", "verify", "code", "confirm", "security"].some(
            (k) => low.includes(k)
          );
          for (const pat of phoneTriggers) {
            if (low.includes(pat.toLowerCase()) && (hasTelInput || phoneVerifyContext)) {
              return { kind: "checkpoint_detected", detail: "電話番号/SMS認証要求を検出: 「" + pat + "」" };
            }
          }
        } catch (e) {}
        return null;
      }
"""


def build_checkpoint_watch_js(account_id: str, safety_cfg: Dict[str, Any]) -> str:
    """
    Threads / ログインポップアップ / 任意ページに常駐させ、
    「人間であることを確認」「電話番号認証」「アカウント停止」を即座に検知してPythonへ通知する軽量監視JS。
    """
    acc_json = json.dumps(account_id, ensure_ascii=False)
    enabled = bool((safety_cfg or {}).get("checkpoint_watch_enabled", True))
    return f"""
    (() => {{
      const ACCOUNT_ID = {acc_json};
      const ENABLED = {'true' if enabled else 'false'};
      if (!ENABLED) return;
      if (window.__MUSE_CHECKPOINT_WATCH_INSTALLED__) return;
      window.__MUSE_CHECKPOINT_WATCH_INSTALLED__ = true;

      {_CHECKPOINT_DETECT_HELPER_JS}

      let lastSig = "";
      let lastEmitTs = 0;

      function scanCheckpoint() {{
        const hit = detectCheckpointOrSuspension();
        if (!hit) return;
        const sig = hit.kind + "|" + (window.location.href || "");
        const now = Date.now();
        if (sig === lastSig && now - lastEmitTs < 30000) return;
        lastSig = sig;
        lastEmitTs = now;
        try {{
          console.log("[MUSE_EVENT]" + JSON.stringify({{
            account: ACCOUNT_ID,
            type: hit.kind,
            detail: hit.detail,
            url: window.location.href,
            ts: now
          }}));
        }} catch (e) {{}}
      }}

      const obs = new MutationObserver(() => {{
        window.clearTimeout(window.__MUSE_CP_DEBOUNCE__);
        window.__MUSE_CP_DEBOUNCE__ = window.setTimeout(scanCheckpoint, 450);
      }});
      if (document.documentElement || document.body) {{
        obs.observe(document.documentElement || document.body, {{ childList: true, subtree: true }});
      }}
      window.setInterval(scanCheckpoint, 3500);
      window.setTimeout(scanCheckpoint, 900);
    }})();
    """



def build_muse_auto_approve_js(account_id: str, approve_cfg: Dict[str, Any]) -> str:
    """
    DocumentReady 時に注入する Muse 自動承認スクリプト。
    - MutationObserver + 定期スキャンで「承認」ボタン出現を検知
    - config.json 由来の match_texts / partial_match_texts / css_selectors /
      exact_css_selectors / required_class_keywords / exclude_texts で柔軟に判定
    - window.__MUSE_UPDATE_CONFIG__(newCfg) によりリロードなしで設定反映可能
    - console.log("[MUSE_EVENT]{...}") で Python 側へリアルタイム通知
    """
    acc_json = json.dumps(account_id, ensure_ascii=False)
    cfg_json = json.dumps(approve_cfg or {}, ensure_ascii=False)

    return f"""
    (() => {{
      const ACCOUNT_ID = {acc_json};
      const INITIAL_CFG = {cfg_json};

      function normalizeCfg(raw) {{
        const c = raw || {{}};
        return {{
          enabled: c.enabled !== false,
          matchTexts: (Array.isArray(c.match_texts) ? c.match_texts : ["許可する", "承認", "Allow", "Approve"])
            .map((s) => String(s || "").trim().toLowerCase())
            .filter(Boolean),
          partialTexts: (Array.isArray(c.partial_match_texts) ? c.partial_match_texts : [])
            .map((s) => String(s || "").trim().toLowerCase())
            .filter(Boolean),
          excludeTexts: Array.from(new Set([
            "許可しない",
            "不許可",
            "deny",
            "don't allow",
            "do not allow",
            ...(Array.isArray(c.exclude_texts) ? c.exclude_texts : [])
              .map((s) => String(s || "").trim().toLowerCase())
              .filter(Boolean)
          ])),
          cssSelectors: (Array.isArray(c.css_selectors) && c.css_selectors.length > 0)
            ? c.css_selectors
            : ["button", "[role='button']", "a[role='button']", "input[type='button']", "input[type='submit']"],
          exactCssSelectors: Array.isArray(c.exact_css_selectors) ? c.exact_css_selectors.filter(Boolean) : [],
          requiredClassKeywords: (Array.isArray(c.required_class_keywords) ? c.required_class_keywords : [])
            .map((s) => String(s || "").trim().toLowerCase())
            .filter(Boolean),
          minDelayMs: Math.max(100, Number(c.min_delay_ms || 900)),
          maxDelayMs: Math.max(200, Number(c.max_delay_ms || 2600)),
          cooldownMs: Math.max(1000, Number(c.cooldown_ms || 8000)),
          pollIntervalMs: Math.max(500, Number(c.poll_interval_ms || 2500)),
          clickMethod: String(c.click_method || "mouse_events")
        }};
      }}

      window.__MUSE_CFG__ = normalizeCfg(INITIAL_CFG);

      if (window.__MUSE_OBSERVER_INSTALLED__) {{
        if (typeof window.__MUSE_UPDATE_CONFIG__ === "function") {{
          window.__MUSE_UPDATE_CONFIG__(INITIAL_CFG);
        }}
        return;
      }}
      window.__MUSE_OBSERVER_INSTALLED__ = true;

      const clickedWeakMap = new WeakMap();
      let pendingTimer = null;
      let pollHandle = null;
      let lastCheckpointSig = "";
      let lastCheckpointEmitTs = 0;

      {_CHECKPOINT_DETECT_HELPER_JS}

      function emitEvent(type, detail) {{
        try {{
          console.log("[MUSE_EVENT]" + JSON.stringify({{
            account: ACCOUNT_ID,
            type,
            detail,
            url: window.location.href,
            ts: Date.now()
          }}));
        }} catch (e) {{}}
      }}

      function checkSafetyCheckpoint() {{
        const hit = detectCheckpointOrSuspension();
        if (!hit) return false;
        const sig = hit.kind + "|" + (window.location.href || "");
        const now = Date.now();
        if (sig !== lastCheckpointSig || now - lastCheckpointEmitTs >= 30000) {{
          lastCheckpointSig = sig;
          lastCheckpointEmitTs = now;
          emitEvent(hit.kind, hit.detail);
        }}
        return true;
      }}

      function isVisible(el) {{
        if (!el || !el.isConnected) return false;
        const style = window.getComputedStyle(el);
        if (
          style.display === "none" ||
          style.visibility === "hidden" ||
          parseFloat(style.opacity || "1") === 0 ||
          style.pointerEvents === "none"
        ) {{
          return false;
        }}
        const rect = el.getBoundingClientRect();
        return rect.width > 12 && rect.height > 12;
      }}

      function extractVisibleText(el) {{
        const parts = [
          el.innerText || "",
          el.textContent || "",
          el.value || ""
        ];
        for (const p of parts) {{
          const s = String(p).replace(/\\s+/g, " ").trim();
          if (s) return s;
        }}
        return "";
      }}

      function extractLabel(el) {{
        const vis = extractVisibleText(el);
        if (vis) return vis;
        const parts = [
          el.getAttribute("aria-label") || "",
          el.getAttribute("title") || ""
        ];
        for (const p of parts) {{
          const s = String(p).replace(/\\s+/g, " ").trim();
          if (s) return s;
        }}
        return "";
      }}

      function isNavOrTabElement(el) {{
        if (!el) return true;
        const role = String(el.getAttribute("role") || "").toLowerCase();
        if (role === "tab" || role === "menuitem" || role === "navigation") return true;
        if (el.hasAttribute("aria-selected") || el.hasAttribute("aria-current")) return true;
        if (el.closest("[role='tablist'], nav, [role='navigation']")) return true;
        const tag = String(el.tagName || "").toUpperCase();
        if (tag === "A" && el.getAttribute("href")) return true;
        return false;
      }}

      function matchesClassKeywords(el, keywords) {{
        if (!keywords || keywords.length === 0) return true;
        const cls = String(el.className || "").toLowerCase();
        return keywords.every((kw) => cls.includes(kw));
      }}

      function isExcluded(normText, excludeList) {{
        if (!normText || !excludeList || excludeList.length === 0) return false;
        return excludeList.some((ex) => normText === ex || normText.includes(ex));
      }}

      function findApproveTarget() {{
        const cfg = window.__MUSE_CFG__;
        const now = Date.now();

        // 1. exact_css_selectors が指定されていれば最優先で探索 (Meta UI 変更時の確実な指定用)
        for (const sel of cfg.exactCssSelectors) {{
          let nodes = [];
          try {{
            nodes = Array.from(document.querySelectorAll(sel));
          }} catch (e) {{
            continue;
          }}
          for (const el of nodes) {{
            if (el.disabled || el.getAttribute("aria-disabled") === "true") continue;
            if (!isVisible(el)) continue;
            if (now - (clickedWeakMap.get(el) || 0) < cfg.cooldownMs) continue;
            const label = extractLabel(el);
            const norm = label.toLowerCase();
            if (isExcluded(norm, cfg.excludeTexts)) continue;
            return {{ el, label: label || sel, matchedBy: "exact_css" }};
          }}
        }}

        // 2. 汎用セレクタ + テキスト/クラス一致探索
        // タブ切替ボタン(role=tab / aria-selected)やテキストを持たないアイコン専用ボタン(例: Muse右側の「承認」タブ)は誤クリック防止のため除外
        const joinedSel = cfg.cssSelectors.join(", ");
        let candidates = [];
        try {{
          candidates = Array.from(document.querySelectorAll(joinedSel));
        }} catch (e) {{
          return null;
        }}

        const exactSet = new Set(cfg.matchTexts);
        for (const el of candidates) {{
          if (el.disabled || el.getAttribute("aria-disabled") === "true") continue;
          if (!isVisible(el)) continue;
          if (isNavOrTabElement(el)) continue;
          if (now - (clickedWeakMap.get(el) || 0) < cfg.cooldownMs) continue;
          if (!matchesClassKeywords(el, cfg.requiredClassKeywords)) continue;

          const visText = extractVisibleText(el);
          if (!visText) continue;
          const norm = visText.toLowerCase();
          if (isExcluded(norm, cfg.excludeTexts)) continue;

          if (exactSet.has(norm)) {{
            return {{ el, label: visText, matchedBy: "exact_text" }};
          }}
          if (cfg.partialTexts.length > 0 && cfg.partialTexts.some((pt) => norm.includes(pt))) {{
            return {{ el, label: visText, matchedBy: "partial_text" }};
          }}
        }}
        return null;
      }}

      function dispatchHumanClick(el, method) {{
        el.scrollIntoView({{ behavior: "smooth", block: "center" }});
        try {{ el.focus({{ preventScroll: true }}); }} catch (e) {{}}
        if (method === "native_click") {{
          el.click();
          return;
        }}
        const rect = el.getBoundingClientRect();
        const cx = rect.left + rect.width * (0.35 + Math.random() * 0.3);
        const cy = rect.top + rect.height * (0.35 + Math.random() * 0.3);
        const common = {{
          bubbles: true,
          cancelable: true,
          view: window,
          clientX: cx,
          clientY: cy,
          button: 0
        }};
        try {{
          el.dispatchEvent(new PointerEvent("pointerdown", common));
          el.dispatchEvent(new MouseEvent("mousedown", common));
          el.dispatchEvent(new PointerEvent("pointerup", common));
          el.dispatchEvent(new MouseEvent("mouseup", common));
          el.dispatchEvent(new MouseEvent("click", common));
        }} catch (e) {{
          el.click();
        }}
      }}

      function scheduleScan() {{
        if (checkSafetyCheckpoint()) {{
          if (pendingTimer !== null) {{
            window.clearTimeout(pendingTimer);
            pendingTimer = null;
          }}
          return;
        }}
        const cfg = window.__MUSE_CFG__;
        if (!cfg || !cfg.enabled) return;
        if (pendingTimer !== null) return;

        const target = findApproveTarget();
        if (!target) return;

        const span = Math.max(1, cfg.maxDelayMs - cfg.minDelayMs);
        const delay = cfg.minDelayMs + Math.floor(Math.random() * span);
        emitEvent("detected", `「${{target.label}}」(${{target.matchedBy}}) を検出 → ${{delay}}ms後に自動クリック`);

        pendingTimer = window.setTimeout(() => {{
          pendingTimer = null;
          const curCfg = window.__MUSE_CFG__;
          if (!curCfg || !curCfg.enabled) return;
          if (!isVisible(target.el) || target.el.disabled || target.el.getAttribute("aria-disabled") === "true") {{
            return;
          }}

          clickedWeakMap.set(target.el, Date.now());
          try {{
            dispatchHumanClick(target.el, curCfg.clickMethod);
            emitEvent("approved", `「${{target.label}}」を自動承認クリック完了`);
          }} catch (err) {{
            emitEvent("error", `自動クリック失敗: ${{String(err)}}`);
          }}
        }}, delay);
      }}

      function restartPoll() {{
        if (pollHandle !== null) {{
          window.clearInterval(pollHandle);
        }}
        pollHandle = window.setInterval(scheduleScan, window.__MUSE_CFG__.pollIntervalMs);
      }}

      window.__MUSE_UPDATE_CONFIG__ = (newRawCfg) => {{
        window.__MUSE_CFG__ = normalizeCfg(newRawCfg);
        restartPoll();
        emitEvent("config_updated", `設定反映完了 (有効=${{window.__MUSE_CFG__.enabled}}, 対象文言=${{window.__MUSE_CFG__.matchTexts.join("/")}})`);
      }};

      window.__MUSE_SET_ENABLED__ = (flag) => {{
        window.__MUSE_CFG__.enabled = Boolean(flag);
        emitEvent("toggle", `自動承認を ${{window.__MUSE_CFG__.enabled ? "ON" : "OFF"}} に切替`);
      }};

      const observer = new MutationObserver(() => scheduleScan());
      observer.observe(document.documentElement || document.body, {{
        childList: true,
        subtree: true,
        attributes: true,
        attributeFilter: ["disabled", "aria-disabled", "style", "class"]
      }});

      restartPoll();
      emitEvent("ready", `Muse監視スクリプト稼働開始 (対象文言: ${{window.__MUSE_CFG__.matchTexts.join(", ")}})`);
    }})();
    """


def build_muse_new_chat_click_js(account_id: str, dispatch_cfg: Dict[str, Any]) -> str:
    """履歴トークン蓄積を防ぐため、Muse の新規チャットボタンをクリックする JS"""
    acc_json = json.dumps(account_id, ensure_ascii=False)
    sels_json = json.dumps(
        dispatch_cfg.get("new_chat_button_selectors") or [
            "a[href='/']",
            "button[aria-label*='新しいチャット']",
            "button[aria-label*='New chat']",
        ],
        ensure_ascii=False,
    )
    return f"""
    (() => {{
      const ACCOUNT_ID = {acc_json};
      const SELS = {sels_json};
      function isVis(el) {{
        if (!el || !el.isConnected) return false;
        const st = window.getComputedStyle(el);
        if (st.display === "none" || st.visibility === "hidden") return false;
        const r = el.getBoundingClientRect();
        return r.width > 8 && r.height > 8;
      }}
      for (const sel of SELS) {{
        try {{
          const nodes = Array.from(document.querySelectorAll(sel));
          for (const el of nodes) {{
            if (isVis(el) && !el.disabled) {{
              el.click();
              console.log("[MUSE_EVENT]" + JSON.stringify({{
                account: ACCOUNT_ID,
                type: "new_chat",
                detail: `新規チャットを開きました (${{sel}})`,
                ts: Date.now()
              }}));
              return true;
            }}
          }}
        }} catch (e) {{}}
      }}
      return false;
    }})();
    """


def build_muse_dispatch_js(
    account_id: str,
    prompt_text: str,
    dispatch_cfg: Dict[str, Any],
    post_meta_label: str = "",
) -> str:
    """
    方法B: ローカル Excel から読み込んだ1件分の投稿プロンプトを
    Muse チャット入力欄へ React/Lexical 互換で入力し、送信する JS。
    """
    acc_json = json.dumps(account_id, ensure_ascii=False)
    prompt_json = json.dumps(prompt_text, ensure_ascii=False)
    meta_json = json.dumps(post_meta_label, ensure_ascii=False)
    in_sels_json = json.dumps(
        dispatch_cfg.get("input_selectors") or [
            "textarea",
            "[contenteditable='true'][role='textbox']",
            "div[contenteditable='true']",
            "input[type='text']",
        ],
        ensure_ascii=False,
    )
    send_sels_json = json.dumps(
        dispatch_cfg.get("send_button_selectors") or [
            "button[type='submit']",
            "button[aria-label*='送信']",
            "button[aria-label*='Send']",
            "button[data-testid*='send']",
        ],
        ensure_ascii=False,
    )
    submit_enter = "true" if dispatch_cfg.get("submit_with_enter", True) else "false"

    return f"""
    (() => {{
      const ACCOUNT_ID = {acc_json};
      const PROMPT_TEXT = {prompt_json};
      const META_LABEL = {meta_json};
      const INPUT_SELS = {in_sels_json};
      const SEND_SELS = {send_sels_json};
      const SUBMIT_ENTER = {submit_enter};

      function emit(type, detail) {{
        console.log("[MUSE_EVENT]" + JSON.stringify({{
          account: ACCOUNT_ID,
          type,
          detail,
          ts: Date.now()
        }}));
      }}

      function isVisible(el) {{
        if (!el || !el.isConnected) return false;
        const st = window.getComputedStyle(el);
        if (st.display === "none" || st.visibility === "hidden" || parseFloat(st.opacity || "1") === 0) return false;
        const r = el.getBoundingClientRect();
        return r.width > 16 && r.height > 12;
      }}

      function findInput() {{
        for (const sel of INPUT_SELS) {{
          try {{
            const nodes = Array.from(document.querySelectorAll(sel));
            for (const el of nodes) {{
              if (el.disabled || el.readOnly) continue;
              if (!isVisible(el)) continue;
              return {{ el, sel }};
            }}
          }} catch (e) {{}}
        }}
        return null;
      }}

      function findSendButton() {{
        for (const sel of SEND_SELS) {{
          try {{
            const nodes = Array.from(document.querySelectorAll(sel));
            for (const el of nodes) {{
              if (el.disabled || el.getAttribute("aria-disabled") === "true") continue;
              if (!isVisible(el)) continue;
              return {{ el, sel }};
            }}
          }} catch (e) {{}}
        }}
        return null;
      }}

      const found = findInput();
      if (!found) {{
        emit("dispatch_failed", `Muse入力欄が見つかりません (${{META_LABEL}}) — ログイン状態または muse_config.json の dispatch.input_selectors を確認してください`);
        return;
      }}

      const el = found.el;
      el.scrollIntoView({{ behavior: "smooth", block: "center" }});
      el.focus();

      try {{
        const tag = (el.tagName || "").toUpperCase();
        if (tag === "TEXTAREA" || tag === "INPUT") {{
          const proto = tag === "TEXTAREA"
            ? window.HTMLTextAreaElement.prototype
            : window.HTMLInputElement.prototype;
          const desc = Object.getOwnPropertyDescriptor(proto, "value");
          if (desc && desc.set) {{
            desc.set.call(el, PROMPT_TEXT);
          }} else {{
            el.value = PROMPT_TEXT;
          }}
          el.dispatchEvent(new InputEvent("input", {{ bubbles: true, inputType: "insertText", data: PROMPT_TEXT }}));
          el.dispatchEvent(new Event("change", {{ bubbles: true }}));
        }} else {{
          const selObj = window.getSelection();
          const range = document.createRange();
          range.selectNodeContents(el);
          selObj.removeAllRanges();
          selObj.addRange(range);
          let ok = false;
          try {{
            ok = document.execCommand("insertText", false, PROMPT_TEXT);
          }} catch (e) {{}}
          if (!ok) {{
            el.textContent = PROMPT_TEXT;
            el.dispatchEvent(new InputEvent("input", {{ bubbles: true, inputType: "insertText", data: PROMPT_TEXT }}));
          }}
        }}
      }} catch (err) {{
        emit("dispatch_failed", `テキスト入力エラー (${{META_LABEL}}): ${{String(err)}}`);
        return;
      }}

      window.setTimeout(() => {{
        const sendBtn = findSendButton();
        if (sendBtn) {{
          try {{
            const r = sendBtn.el.getBoundingClientRect();
            const ev = {{ bubbles: true, cancelable: true, view: window, clientX: r.left + r.width / 2, clientY: r.top + r.height / 2, button: 0 }};
            sendBtn.el.dispatchEvent(new PointerEvent("pointerdown", ev));
            sendBtn.el.dispatchEvent(new MouseEvent("mousedown", ev));
            sendBtn.el.dispatchEvent(new PointerEvent("pointerup", ev));
            sendBtn.el.dispatchEvent(new MouseEvent("mouseup", ev));
            sendBtn.el.dispatchEvent(new MouseEvent("click", ev));
            emit("dispatch_sent", `Excel投稿文をMuseへ送信完了 (${{META_LABEL}} / 送信ボタン)`);
            return;
          }} catch (e) {{
            sendBtn.el.click();
            emit("dispatch_sent", `Excel投稿文をMuseへ送信完了 (${{META_LABEL}} / click)`);
            return;
          }}
        }}

        if (SUBMIT_ENTER) {{
          el.focus();
          const keyEv = {{ key: "Enter", code: "Enter", keyCode: 13, which: 13, bubbles: true, cancelable: true }};
          el.dispatchEvent(new KeyboardEvent("keydown", keyEv));
          el.dispatchEvent(new KeyboardEvent("keypress", keyEv));
          el.dispatchEvent(new KeyboardEvent("keyup", keyEv));
          emit("dispatch_sent", `Excel投稿文をMuseへ送信完了 (${{META_LABEL}} / Enter送信)`);
        }} else {{
          emit("dispatch_failed", `送信ボタンが見つかりません (${{META_LABEL}}) — dispatch.send_button_selectors を確認してください`);
        }}
      }}, 450);
    }})();
    """


def build_threads_auto_delete_js(account_id: str, job_id: str, snippets: list) -> str:
    """
    左ペイン(Threads画面)で指定スニペットを含む自分の投稿を検索し、
    「もっと見る(...)」→「削除」→確認ダイアログ「削除」を直接クリックするJS。
    Museチャットを一切使わないため Muse トークン消費は完全に 0 です。
    """
    acc_json = json.dumps(account_id, ensure_ascii=False)
    job_json = json.dumps(job_id, ensure_ascii=False)
    snips_json = json.dumps([str(s or "") for s in (snippets or []) if str(s or "").strip()], ensure_ascii=False)

    return f"""
    (async () => {{
      const ACCOUNT_ID = {acc_json};
      const JOB_ID = {job_json};
      const SNIPPETS = {snips_json};

      const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
      const norm = (t) => String(t || "").normalize("NFKC").replace(/[\\s\\u200b-\\u200d\\ufeff]+/g, "");
      const normSnips = SNIPPETS.map(norm).filter((s) => s.length >= 4);

      function emit(type, detail) {{
        console.log("[MUSE_EVENT]" + JSON.stringify({{
          account: ACCOUNT_ID,
          type,
          detail: JSON.stringify({{ job_id: JOB_ID, message: detail }}),
          ts: Date.now()
        }}));
      }}

      function isVisible(el) {{
        if (!el || !el.isConnected) return false;
        const st = window.getComputedStyle(el);
        if (!st || st.display === "none" || st.visibility === "hidden" || parseFloat(st.opacity || "1") === 0) return false;
        const r = el.getBoundingClientRect();
        return r.width >= 10 && r.height >= 10 && r.bottom > 0 && r.top < window.innerHeight + 60;
      }}

      function clickHuman(el) {{
        if (!el) return;
        try {{ el.scrollIntoView({{ block: "center", behavior: "instant" }}); }} catch (e) {{}}
        const r = el.getBoundingClientRect();
        const cx = r.left + r.width / 2;
        const cy = r.top + r.height / 2;
        const ev = {{ bubbles: true, cancelable: true, view: window, clientX: cx, clientY: cy, button: 0 }};
        try {{
          el.dispatchEvent(new PointerEvent("pointerdown", ev));
          el.dispatchEvent(new MouseEvent("mousedown", ev));
          el.dispatchEvent(new PointerEvent("pointerup", ev));
          el.dispatchEvent(new MouseEvent("mouseup", ev));
          el.dispatchEvent(new MouseEvent("click", ev));
        }} catch (e) {{
          try {{ el.click(); }} catch (e2) {{}}
        }}
      }}

      if (!normSnips.length) {{
        emit("auto_delete_failed", "削除対象の本文スニペットが空です");
        return;
      }}

      // 1. フィード描画待機（最大8秒・停止/人間確認画面なら即中断）
      const start = Date.now();
      while (Date.now() - start < 8000) {{
        const href = String(window.location.href || "").toLowerCase();
        const bodyTxt = String(document.body?.innerText || "").slice(0, 2000);
        const bodyLow = bodyTxt.toLowerCase();
        if (
          href.includes("/accounts/suspended") ||
          href.includes("/accounts/disabled") ||
          bodyTxt.includes("あなたのアカウントが停止されました") ||
          bodyTxt.includes("アカウントが一時停止されました") ||
          bodyLow.includes("account has been suspended") ||
          bodyLow.includes("account has been disabled")
        ) {{
          console.log("[MUSE_EVENT]" + JSON.stringify({{
            account: ACCOUNT_ID,
            type: "account_suspended",
            detail: "左ペイン(Threads)でアカウント停止画面を検出しました",
            ts: Date.now()
          }}));
          emit("auto_delete_failed", "アカウント停止画面を検出したため自動削除を中断しました");
          return;
        }}
        if (
          href.includes("/challenge/") ||
          href.includes("/checkpoint/") ||
          bodyTxt.includes("人間であることを確認") ||
          bodyTxt.includes("電話番号を入力") ||
          bodyLow.includes("confirm you're human")
        ) {{
          console.log("[MUSE_EVENT]" + JSON.stringify({{
            account: ACCOUNT_ID,
            type: "checkpoint_detected",
            detail: "左ペイン(Threads)で人間確認/電話番号認証画面を検出しました",
            ts: Date.now()
          }}));
          emit("auto_delete_failed", "人間確認/認証画面を検出したため自動削除を中断しました");
          return;
        }}
        if (href.includes("/login") || (bodyTxt.includes("Instagramでログイン") && !document.querySelector('a[href*="/post/"]'))) {{
          emit("auto_delete_login_required", "左ペイン(Threads)が未ログインです。2分割表示で左ペインにログインしてください");
          return;
        }}
        const root = document.querySelector("main") || document.querySelector('div[role="main"]') || document.body;
        if (root && root.querySelector('a[href*="/post/"]')) break;
        await sleep(500);
      }}

      const matchMoreAria = (txt) => {{
        const t = String(txt || "").trim();
        if (!t) return false;
        return ["もっと見る", "More", "オプション", "Options", "メニュー", "Menu"].some((k) => t === k || t.includes(k));
      }};

      function findTargetMoreBtn() {{
        const root = document.querySelector("main") || document.querySelector('div[role="main"]') || document.body;
        if (!root) return null;
        const btns = Array.from(root.querySelectorAll('div[role="button"], button')).filter((el) => {{
          if (el.closest("nav")) return false;
          const r = el.getBoundingClientRect();
          if (r.width <= 0 || r.height <= 0 || r.width > 120 || r.height > 120) return false;
          if (matchMoreAria(el.getAttribute("aria-label"))) return true;
          const svg = el.querySelector("svg[aria-label], svg title");
          if (svg && matchMoreAria(svg.getAttribute("aria-label") || svg.textContent || "")) return true;
          if (el.querySelectorAll("svg circle").length === 3 && r.width <= 48 && r.height <= 48) return true;
          return false;
        }});
        let bestBtn = null;
        let smallestLen = 9999999;
        for (const b of btns) {{
          let cur = b.parentElement;
          for (let d = 0; d < 8 && cur && cur !== root; d++) {{
            const cNorm = norm(cur.innerText || "");
            if (normSnips.some((sn) => cNorm.includes(sn))) {{
              if (cNorm.length < smallestLen) {{
                smallestLen = cNorm.length;
                bestBtn = b;
              }}
              break;
            }}
            cur = cur.parentElement;
          }}
        }}
        return bestBtn;
      }}

      // 2. スクロールしつつ対象投稿の「…」ボタンを探索
      let moreBtn = null;
      for (let sc = 0; sc < 7; sc++) {{
        moreBtn = findTargetMoreBtn();
        if (moreBtn) break;
        window.scrollBy(0, 650);
        await sleep(900);
      }}
      if (!moreBtn) {{
        emit("auto_delete_not_found", "プロフィール上で対象投稿が見つかりませんでした（既に削除済みまたは未反映）");
        return;
      }}

      clickHuman(moreBtn);
      await sleep(500);

      // 3. メニューの「削除 / Delete」をクリック（最大6秒待機）
      const isDelLabel = (t) => {{
        const s = String(t || "").replace(/[\\s\\u200b]+/g, " ").trim();
        return s === "削除" || s === "Delete" || s === "投稿を削除" || s === "Delete post";
      }};

      let delMenuClicked = false;
      const menuDeadline = Date.now() + 6000;
      while (Date.now() < menuDeadline) {{
        const containers = Array.from(document.querySelectorAll('div[role="menu"], div[role="dialog"], div[aria-modal="true"], div[data-visualcompletion]'));
        let hit = null;
        for (const cRoot of (containers.length ? containers : [document.body])) {{
          for (const el of cRoot.querySelectorAll('div[role="menuitem"], div[role="button"], button, span')) {{
            if (el.closest("nav") || el.closest("article")) continue;
            if (!isVisible(el)) continue;
            if (!isDelLabel(el.innerText || el.textContent || "")) continue;
            const target = el.closest('div[role="menuitem"], div[role="button"], button') || el;
            if (isVisible(target)) {{
              hit = target;
              break;
            }}
          }}
          if (hit) break;
        }}
        if (hit) {{
          clickHuman(hit);
          delMenuClicked = true;
          break;
        }}
        await sleep(350);
      }}

      if (!delMenuClicked) {{
        emit("auto_delete_failed", "投稿メニュー内に「削除」ボタンが見つかりませんでした（他人の投稿または権限不足の可能性）");
        return;
      }}

      await sleep(550);

      // 4. 確認ダイアログの「削除 / Delete」をクリック（最大6秒待機）
      let confirmClicked = false;
      const confDeadline = Date.now() + 6000;
      while (Date.now() < confDeadline) {{
        const dialogs = Array.from(document.querySelectorAll('div[role="dialog"], div[aria-modal="true"]'));
        let confBtn = null;
        for (const dlg of (dialogs.length ? dialogs : [document.body])) {{
          for (const el of dlg.querySelectorAll('button, div[role="button"]')) {{
            if (!isVisible(el)) continue;
            const txt = String(el.innerText || el.textContent || "").replace(/[\\s\\u200b]+/g, " ").trim();
            if (txt === "削除" || txt === "Delete") {{
              confBtn = el;
              break;
            }}
          }}
          if (confBtn) break;
        }}
        if (confBtn) {{
          clickHuman(confBtn);
          confirmClicked = true;
          break;
        }}
        await sleep(350);
      }}

      if (!confirmClicked) {{
        emit("auto_delete_failed", "削除確認ダイアログの「削除」ボタンが見つかりませんでした");
        return;
      }}

      await sleep(1200);
      emit("auto_delete_done", "左ペイン(Threads)から対象投稿を直接削除しました (Museトークン消費0)");
    }})();
    """


