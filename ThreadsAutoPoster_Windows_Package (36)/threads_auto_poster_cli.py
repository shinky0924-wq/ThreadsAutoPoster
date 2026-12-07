# -*- coding: utf-8 -*-
"""
Meta Threads 自動投稿システム (Playwright CLI版)
================================================
openpyxlによる軽量・安全なExcel直接読み込み＆更新（NumPy/Pandas不要）
- アカウント情報.xlsx: アカウントID, auth_token
- 投稿エクセル: ポスト文章, 画像ファイルパス (設定セルのimage.png, ポスト文章内のimage2.pngも自動検出)
"""
import os, sys, io, time, random, re, unicodedata, json, hashlib, platform, urllib.parse, threading, socket, sqlite3
from datetime import datetime
import openpyxl
from playwright.sync_api import sync_playwright

if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

LOG_DIR = os.path.join(BASE_DIR, "log")
IMAGES_DIR = os.path.join(BASE_DIR, "images")
os.makedirs(LOG_DIR, exist_ok=True)
os.makedirs(IMAGES_DIR, exist_ok=True)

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

def get_account_images_dir(account_name, create=True):
    clean_acc = sanitize_account_folder_name(account_name)
    if create:
        os.makedirs(IMAGES_DIR, exist_ok=True)
    if not clean_acc:
        return IMAGES_DIR
    acc_dir = os.path.join(IMAGES_DIR, clean_acc)
    if create:
        os.makedirs(acc_dir, exist_ok=True)
    return acc_dir

def make_account_logger(account_name):
    log_path = get_account_log_path(account_name)
    def _log(msg):
        print(msg)
        try:
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            with open(log_path, "a", encoding="utf-8") as f:
                f.write(f"[{now_str}] {msg}\n")
                f.flush()
        except Exception:
            pass
    return _log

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

ACCOUNT_CONFIG_FILE = find_account_file()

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
    ("intro", "導入文", "以下の内容を確認したうえで、設定されたキャラ・指示に沿った魅力的なスレッズのポストのメッセージを作成してください。"),
    ("role", "あなたの役割", "あなたは読者の悩みや関心に寄り添いながら、分かりやすく魅力的な日本語のThreads(スレッズ)投稿を作成するプロのSNS運用担当です。"),
    ("character", "キャラ設定", "あなたはThreads(スレッズ)で役立つ発信をする親しみやすく魅力的なユーザーです。"),
    ("target", "ターゲット層", "日々の暮らしや仕事を少し良くしたいと思っている20〜40代のユーザー。小さな悩みや気づきに共感しやすい層。"),
    ("purpose", "ポストの目的", "読者の疑問や不安を和らげ、安心感と信頼を積み重ねながら自然な共感・保存・プロフィール確認につなげること。"),
    ("knowledge_db", "アカウント知識DB", "・初めての方でも不安なく一歩を踏み出せる丁寧な事前サポート\n・自分のペースで無理なく続けやすい柔軟な環境と安心感\n・プライバシーへの配慮と相談しやすい雰囲気"),
    ("theme", "投稿テーマ（切り口）", "読者が日常でふと感じる小さな疑問や不安への共感と、安心感につながる視点の共有"),
    ("cta", "具体的なCTA（行動喚起）", "押し売り感は出さず、興味を持った読者が自然に保存・リプライ・プロフィールの案内ページ確認をしたくなる一言で締めくくること。"),
    ("tone_rule", "口調・文体ルール", "一人称は使わず自然なです・ます調で、親しみやすく柔らかい文体にしてください。絵文字は文末に0〜1個まで、感嘆符（！）の連続は控えてください。"),
    ("post_conditions", "今回のポスト条件・依頼内容", "ターゲット層の悩みや関心に寄り添い、アカウント知識DBや今回の投稿テーマ（切り口）を自然に織り交ぜた共感性の高い投稿にしてください。"),
    ("creation_instruction", "ポスト作成指示", "上記の前提・役割・目的に沿って、読者が思わず共感や保存をしたくなる自然な日本語のThreadsポストを1つ作成してください。ハッシュタグや絵文字の多用は控えてください。"),
    ("selection_policy", "作成方針（自動選定）", "設定されたキャラ・指示に沿った切り口を内部で3パターン（共感・補足・視点の共有など）検討し、対象の投稿に最も自然で噛み合っている1つだけを選んでください。\n※検討過程や他案・比較・番号（1. 2. 3. 等）は一切書かず、選んだ1つのポストの本文のみを出力してください。"),
    ("ng_rules", "NGルール", "・「素晴らしいですね！」「応援しています！」などの定型的なお世辞やAIっぽい表現は禁止\n・宣伝・営業・勧誘・誇張・虚偽情報・過度なハッシュタグ（#）は禁止"),
    ("output_rule", "出力ルール", "※出力は投稿するメッセージ本文のみ（140〜400文字以内・1投稿分）で返してください。挨拶や前置き（例：「了解しました」「投稿案:」）や引用符などの余計な注釈、Web検索時のURL・リンク・出典・引用番号（[1]など）は一切含めないでください。"),
]
AI_RAW_NO_HEADER_KEYS = {"intro"}
AI_HISTORY_HEADER_ROW_DEFAULT = 10 + len(AI_PROMPT_SECTION_META)



def _is_muse_sheet_name_cli(sname):
    s = unicodedata.normalize("NFKC", str(sname or "")).strip().lower()
    s = re.sub(r'[\s　_\-:=・]+', '', s)
    return bool(s) and (
        s == "muse"
        or s.startswith("muse設定")
        or s.startswith("muse")
        or s in {"apiai", "apiai設定", "threadsapi", "threads公式api"}
        or s.startswith("apiai")
    )


def _is_ai_post_sheet_name(sname):
    if _is_muse_sheet_name_cli(sname):
        return False
    s = unicodedata.normalize("NFKC", str(sname or "")).strip().lower().replace(" ", "").replace("　", "").replace("_", "")
    return s in {"aiポスト", "ai投稿", "aipost", "aiposts", "ai"} or s.startswith("aiポスト") or s.startswith("aipost")


def _parse_ai_interval_range(raw):
    s = unicodedata.normalize("NFKC", str(raw or "")).strip()
    if not s:
        return None, None, ""
    is_sec = "秒" in s
    nums = [float(x) for x in re.findall(r'\d+(?:\.\d+)?', s)]
    if len(nums) >= 2:
        mult = 1 if is_sec else 60
        lo = max(1, int(min(nums[0], nums[1]) * mult))
        hi = max(lo, int(max(nums[0], nums[1]) * mult))
        return lo, hi, s
    if len(nums) == 1:
        mult = 1 if is_sec else 60
        v = max(1, int(nums[0] * mult))
        return v, v, s
    return None, None, ""


def get_ai_window_profile_dir(base_dir=BASE_DIR):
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


def _cleanup_profile_locks(profile_dir):
    for lk in ("SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile"):
        try:
            lp = os.path.join(profile_dir, lk)
            if os.path.exists(lp):
                os.remove(lp)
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


def _prepare_ai_window_prefs(profile_dir):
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


def is_ai_cdp_port_open(port=AI_WINDOW_CDP_PORT):
    import urllib.request
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{int(port)}/json/version", timeout=1.2) as res:
            return res.status == 200
    except Exception:
        return False


def ensure_fixed_ai_window_launched(base_dir=BASE_DIR, cdp_port=AI_WINDOW_CDP_PORT, initial_url=None, log_func=print):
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
            raise RuntimeError("AI専用ウィンドウ起動用の Google Chrome が見つかりませんでした。")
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
            log_func(f"[INFO] 🧠 【固定AI専用Window起動】プロファイル: chrome_profiles/{AI_WINDOW_PROFILE_NAME} (CDP:{cdp_port})")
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
        return p1, (p2 or default_url)
    if s.lower().startswith(("http://", "https://")):
        return "", s
    return s, default_url


def _resolve_ai_engine_chain(primary_engine, fallback_raw):
    primaries = _parse_engine_list(primary_engine, default_fallback="duckai")
    fb_s = str(fallback_raw or "").strip()
    if fb_s.lower() in {"off", "none", "no", "0", "false", "なし", "無効", "切替なし"}:
        return primaries
    chain = list(primaries)
    if fb_s:
        for t in _parse_engine_list(fb_s, default_fallback=None):
            if t not in chain:
                chain.append(t)
        return chain
    for cand in [
        "duckai", "gemini", "venice", "plai", "deepai", "copilot", "pollinations",
        "groq", "chatgpt", "grok", "claude",
        "perplexity", "deepseek", "qwen", "mistral", "openrouter",
        "ollama", "lmstudio", "chrome_builtin",
    ]:
        if cand not in chain:
            chain.append(cand)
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

    t = _AI_PAREN_MD_LINK_RE.sub("", t)

    def _replace_md_link(m):
        lbl = (m.group(1) or "").strip()
        if not lbl or _AI_DOMAIN_BADGE_RE.match(lbl):
            return ""
        return lbl

    t = _AI_MD_LINK_RE.sub(_replace_md_link, t)
    t = _AI_PAREN_URL_RE.sub("", t)
    t = _AI_PAREN_DOMAIN_RE.sub("", t)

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
    if re.search(r"[。！？!?、#…]", s):
        return False
    if _AI_BARE_DOMAIN_TOKEN_RE.search(s) and len(s) <= 60:
        return True
    if re.search(r"(?:です|ます|でした|ました|ません|だよ|だね|よね|かな|かも|たい|ない|てる|てます|しよう|ましょう|ください|おすすめ)[!！。…\s]*$", s):
        return False
    if re.search(r"[\U0001F300-\U0001FAFF\u2600-\u27BF]", s):
        return False
    tokens = [tok for tok in re.split(r"[\s　]+", s) if tok]
    if len(tokens) >= 4 and len(s) <= 80 and all(len(tok) <= 14 for tok in tokens):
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
            is_short_noise = len(s) <= 16 and not re.search(r"[。！？!?、]", s) and not re.search(r"(?:です|ます|だよ|だね|よね|[\U0001F300-\U0001FAFF])", s)
            if _looks_like_search_query_line(s) or _AI_RAW_URL_RE.search(s) or _AI_WWW_URL_RE.search(s) or is_short_noise:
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
        if len(sb_compact) < 15 or _looks_like_search_query_line(stripped_body):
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
    body_lines = [ln.strip() for ln in t.splitlines() if ln.strip()]
    if len(body_lines) == 1 and _looks_like_search_query_line(body_lines[0]):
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
        if s in prompt_lines if prompt_text else False:
            continue
        if compact_p and len(s_comp) >= 16 and s_comp in compact_p:
            continue
        if "※出力は投稿するメッセージ本文のみ" in s or "選んだ1つのポストの本文のみを出力してください" in s:
            continue
        out_lines.append(ln.rstrip())
    res = "\n".join(out_lines).strip()
    if not res:
        return ""
    res_comp = re.sub(r'\s+', '', res)
    if compact_p and len(res_comp) >= 16 and res_comp in compact_p:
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
    t = re.sub(r'^(?:以下[、:]|投稿文[:：]?|本文[:：]|ポスト案[:：]|ポスト[:：]|案\d*[:：]|Threads投稿[:：])\s*\n?', '', t, flags=re.IGNORECASE).strip()
    if len(t) >= 2 and ((t[0] == "「" and t[-1] == "」") or (t[0] == '"' and t[-1] == '"')):
        inner = t[1:-1].strip()
        if inner:
            t = inner
    t = _strip_ai_search_status_blocks(t)
    t = _strip_ai_urls_and_citations(t)
    t = re.sub(r'\n{3,}', '\n\n', t).strip()
    if not t or len(t) < 10 or _is_ai_refusal_response(t) or _is_ai_pending_placeholder(t):
        return ""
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
    return (t[:max_len - 1].rstrip() + "…") if len(t) > max_len else t


def _http_post_json(url, payload, headers=None, timeout=45):
    import urllib.request
    import urllib.error
    req_headers = {"Content-Type": "application/json", "User-Agent": "Mozilla/5.0"}
    if headers:
        req_headers.update(headers)
    req = urllib.request.Request(url, data=json.dumps(payload).encode("utf-8"), headers=req_headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as res:
            return json.loads(res.read().decode("utf-8", errors="replace"))
    except urllib.error.HTTPError as he:
        raise RuntimeError(f"HTTP {he.code}: {he.reason}")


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


def _build_ai_generation_prompt(account_name, ai_cfg, prompt_row=None, base_dir=BASE_DIR, theme_step_out=None):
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
        for sec_key, sec_label, _def_val in AI_PROMPT_SECTION_META:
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


def _generate_via_fixed_ai_window(playwright_obj, engine, prompt_text, base_dir=BASE_DIR, log_func=print):
    global _AI_WINDOW_USED_SEQ
    _AI_WINDOW_USED_SEQ += 1
    ensure_fixed_ai_window_launched(
        base_dir=base_dir,
        cdp_port=AI_WINDOW_CDP_PORT,
        initial_url=AI_ENGINE_DEFAULTS.get(engine, {}).get("web_url") or "https://duck.ai/",
        log_func=log_func,
    )
    if not playwright_obj:
        raise RuntimeError("Playwright未初期化")
    browser = playwright_obj.chromium.connect_over_cdp(f"http://127.0.0.1:{AI_WINDOW_CDP_PORT}")
    try:
        ctx = browser.contexts[0] if browser.contexts else browser.new_context()
        if engine == "chrome_builtin":
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            out = page.evaluate("""async (prompt) => {
                const lmApi = window.LanguageModel || (window.ai && window.ai.languageModel);
                if (!lmApi || typeof lmApi.create !== 'function') throw new Error('LanguageModel API無効');
                const sess = await lmApi.create();
                return String(await sess.prompt(prompt) || '').trim();
            }""", prompt_text)
            if out:
                if log_func:
                    log_func(f"[INFO] 🤖 [AI専用Window] {engine} の出力を取得しました ({len(out)}文字)")
                return out
            raise RuntimeError("chrome_builtin から空応答")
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
                const captureActiveOrSelection = () => {
                    try {
                        const ae = document.activeElement;
                        if (ae && (ae.tagName === 'TEXTAREA' || ae.tagName === 'INPUT') && typeof ae.value === 'string') {
                            const v = String(ae.value || '').trim();
                            if (v && v.length >= 10) {
                                window.__aiAutoCapturedText = v;
                                return;
                            }
                        }
                        const sel = window.getSelection ? String(window.getSelection() || '').trim() : '';
                        if (sel && sel.length >= 10) window.__aiAutoCapturedText = sel;
                    } catch (e) {}
                };
                document.addEventListener('copy', captureActiveOrSelection, true);
                if (typeof document.execCommand === 'function') {
                    const origExecCommand = document.execCommand.bind(document);
                    document.execCommand = function(cmd, showUI, value) {
                        if (String(cmd || '').toLowerCase() === 'copy') {
                            captureActiveOrSelection();
                        }
                        try { return origExecCommand(cmd, showUI, value); } catch (e) { return false; }
                    };
                }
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
        for ep in ctx.pages:
            try:
                cur_u = (ep.url or "").lower()
                if any(dk in cur_u for dk in domain_keys if dk):
                    page = ep
                    break
                if blank_page is None and cur_u in ("", "about:blank", "chrome://newtab/", "edge://newtab/"):
                    blank_page = ep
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
                    raise RuntimeError(f"AI専用ウィンドウ({engine})でボット認証(Cloudflare/CAPTCHA)を検出したためスキップします")
                if _wait_inp >= 2 and _is_login_wall():
                    raise RuntimeError(f"AI専用ウィンドウ({engine})はログインが必要な画面のため自動スキップします")
                time.sleep(0.8)
                _dismiss_ai_window_modals(page, engine)
                input_box = _find_input_box()
                if input_box:
                    break
        if not input_box:
            if _is_bot_challenge():
                raise RuntimeError(f"AI専用ウィンドウ({engine})でボット認証(Cloudflare/CAPTCHA)を検出したためスキップします")
            raise RuntimeError(f"AI専用ウィンドウ({engine}: {page.url})で入力欄が見つかりません")

        for hook_ctx in ([page] if target_ctx == page else [target_ctx, page]):
            try:
                hook_ctx.evaluate(clipboard_hook_js)
            except Exception:
                pass

        before_snap = target_ctx.evaluate("""() => {
            const SELS = [
                '[data-message-author-role="assistant"] .markdown', '[data-message-author-role="assistant"] .prose',
                '[data-message-author-role="assistant"]', '[data-content="ai-message"]',
                '.ds-markdown', '.response-content-markdown', '.model-response-text',
                'model-response .markdown', 'model-response', 'message-content', '.message-content', '.markdown-body', '.markdown', '.prose',
                '.outputBox', '.bot-message', '.ai-response',
                '[data-testid*="assistant"]', '[data-testid*="response"]', '[data-testid="chat-message"]',
                '[data-testid*="message"]', '[class*="assistant"]', '[class*="response"]',
                '[class*="answer"]', 'article', '[role="article"]'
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
                    root.querySelectorAll('*').forEach(el => { if (el.shadowRoot) texts.push(...collectNodes(el.shadowRoot)); });
                } catch (e) {}
                return texts;
            }
            function countCopyBtns(root) {
                let cnt = 0;
                const copySel = 'button[aria-label*="Copy" i], button[aria-label*="コピー"], button[aria-label*="クリップボード"], button[aria-label*="clipboard" i], button[title*="Copy" i], button[title*="コピー"], button[data-testid*="copy" i], button[data-test-id="copy-button"], button[data-copy-message]';
                const seenBtns = new Set();
                try {
                    root.querySelectorAll(copySel).forEach(el => { seenBtns.add(el); cnt++; });
                } catch (e) {}
                try {
                    root.querySelectorAll('button, [role="button"]').forEach(el => {
                        if (seenBtns.has(el)) return;
                        const bt = String(el.innerText || el.textContent || '').trim().toLowerCase();
                        if (bt === 'copy' || bt === 'コピー' || bt === 'copy text' || bt === 'copy response' || bt === '回答をコピー') {
                            seenBtns.add(el);
                            cnt++;
                        }
                    });
                } catch (e) {}
                try { root.querySelectorAll('*').forEach(el => { if (el.shadowRoot) cnt += countCopyBtns(el.shadowRoot); }); } catch (e) {}
                return cnt;
            }
            const bodyTxt = document.body ? extractLiveText(document.body) : '';
            return {
                selTexts: collectNodes(document),
                bodyLines: bodyTxt.split(/\\r?\\n/).map(x => x.trim()).filter(Boolean),
                copyBtnCount: countCopyBtns(document),
            };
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
                'button#chatSubmitButton', '#chatSubmitButton',
                'button#send-btn', '#send-btn', 'button.send-button', 'button[data-test-id="send-button"]',
                'button[data-testid="send-button"]', 'button[data-testid*="submit" i]',
                'button[aria-label*="Send" i]', 'button[aria-label*="Submit" i]',
                'button[aria-label*="送信"]', 'button[title*="Send" i]', 'button[title*="送信"]',
                'form button[type="submit"]', 'button[type="submit"]',
                'button:has-text("送信")', 'button:has-text("Send")',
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
                for (const t of (args.beforeSelTexts || [])) beforeSelCounts[t] = (beforeSelCounts[t] || 0) + 1;
                const beforeBodyCounts = Object.create(null);
                for (const ln of (args.beforeBodyLines || [])) beforeBodyCounts[ln] = (beforeBodyCounts[ln] || 0) + 1;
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
                    if (tCompact.length >= 16 && promptCompact.includes(tCompact)) return '';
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
                        if (!s) { inSearchBlock = false; if (outLines.length > 0 && outLines[outLines.length - 1] !== '') outLines.push(''); continue; }
                        if (activePendingLineRe.test(s)) { localActiveStatus = true; inSearchBlock = true; continue; }
                        if (searchDoneLineRe.test(s)) { inSearchBlock = true; continue; }
                        if (inSearchBlock) {
                            const qTokens = s.split(/[\\s　]+/).filter(Boolean);
                            const isBareQuery = (!/[。！？!?、#…]/.test(s) && s.length <= 80 && qTokens.length >= 4 && qTokens.every(tok => tok.length <= 14) && !/(?:です|ます|だよ|だね|よね)/.test(s));
                            const isShortNoise = (!/[。！？!?、]/.test(s) && s.length <= 16 && !/(?:です|ます|だよ|だね|よね)/.test(s));
                            if (isBareQuery || citationDomainBadgeRe.test(s) || isShortNoise || rawUrlRe.test(s) || wwwUrlRe.test(s) || cardTrailingDomainRe.test(s)) {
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
                        if (promptLineSet.has(s) || (sCompact.length >= 16 && promptCompact.includes(sCompact)) || promptHeaderRe.test(s) || s.includes('※出力は投稿するメッセージ本文のみ')) continue;
                        if (uiNoise.has(s.toLowerCase()) || uiNoise.has(s)) continue;
                        if (disclaimerRe.test(s)) continue;
                        if (s.length <= 36 && modelBadgeRe.test(s)) continue;
                        outLines.push(s);
                    }
                    const joined = outLines.join('\\n').trim();
                    const jCompact = joined.replace(/\\s+/g, '');
                    if (!joined || (nonEmptyCount > 0 && outLines.length === 0)) {
                        if (localActiveStatus) sawActivePendingStatus = true;
                        return '';
                    }
                    if (localActiveStatus && jCompact.length < 12) {
                        sawActivePendingStatus = true;
                        return '';
                    }
                    if (jCompact.length >= 16 && promptCompact.includes(jCompact)) return '';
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
                            if (!par || par.closest('textarea, input, nav, header, footer, aside, script, style, form, button, [aria-hidden="true"], [hidden], .sr-only, .visually-hidden')) continue;
                            try {
                                const cs = window.getComputedStyle(par);
                                if (cs && (cs.display === 'none' || cs.visibility === 'hidden')) continue;
                            } catch (e) {}
                            for (const anc of anchorCandidates) {
                                if (anc && val.includes(anc)) { anchorEl = par; break; }
                            }
                        }
                    } catch (e) {}
                    return anchorEl;
                }
                const promptAnchorEl = findLastPromptAnchorNode();
                function isStrictlyAfterPrompt(node) {
                    if (!promptAnchorEl || !node) return true;
                    if (promptAnchorEl === node || promptAnchorEl.contains(node) || (node.contains && node.contains(promptAnchorEl))) return false;
                    try { return !!(promptAnchorEl.compareDocumentPosition(node) & 4); } catch (e) { return true; }
                }
                const SPECIFIC_SELS = [
                    '[data-message-author-role="assistant"] .markdown', '[data-message-author-role="assistant"] .prose',
                    '[data-content="ai-message"]', '.ds-markdown', '.response-content-markdown',
                    '.model-response-text', 'model-response .markdown', 'message-content', '.message-content', '.markdown-body', '.markdown',
                    '.prose', '.outputBox', '.bot-message', '.ai-response',
                    '[data-message-author-role="assistant"]', '[data-testid*="assistant"]', '[data-testid*="response"]',
                    '[data-testid="chat-message"]', '[data-testid*="message"]', '[class*="assistant"]', '[class*="response"]',
                    '[class*="answer"]', 'article', '[role="article"]'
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
                        try { r.querySelectorAll(sel).forEach(el => out.push(el)); } catch (e) {}
                    }
                }
                let bestText = '';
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
                        if (candList.length > 0) { bestText = candList[candList.length - 1]; break; }
                    }
                    if (bestText) break;
                }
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
                function collectCopyButtonsDeep() {
                    const found = [];
                    const seenB = new Set();
                    queryAllDeep(document, 'button[aria-label*="Copy" i], button[aria-label*="コピー"], button[aria-label*="クリップボード"], button[aria-label*="clipboard" i], button[title*="Copy" i], button[title*="コピー"], button[data-testid*="copy" i], button[data-test-id="copy-button"], button[data-copy-message]', found);
                    found.forEach(b => seenB.add(b));
                    const extraBtns = [];
                    queryAllDeep(document, 'button, [role="button"]', extraBtns);
                    for (const b of extraBtns) {
                        if (seenB.has(b)) continue;
                        try {
                            const bt = String(b.innerText || b.textContent || '').trim().toLowerCase();
                            if (bt === 'copy' || bt === 'コピー' || bt === 'copy text' || bt === 'copy response' || bt === '回答をコピー') {
                                seenB.add(b);
                                found.push(b);
                            }
                        } catch (e) {}
                    }
                    return found;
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
                                const hasReplyMarker = p.querySelector('[data-message-author-role="assistant"], button[aria-label*="Bad" i], button[aria-label*="Thumbs" i], button[aria-label*="Good" i], button[aria-label*="Regenerate" i], button[aria-label*="再生成"], button[title*="Regenerate" i], button[title*="再生成"]');
                                if (!hasReplyMarker && !String(p.innerText || '').includes('他のAIモデル')) return true;
                            }
                        }
                    } catch (e) {}
                    return false;
                }
                const copyBtns = collectCopyButtonsDeep();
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
                if (!bestText && visibleCopyBtns.length > 0) {
                    const lastCopyBtn = visibleCopyBtns[visibleCopyBtns.length - 1];
                    let pNode = lastCopyBtn ? lastCopyBtn.parentElement : null;
                    for (let step = 0; step < 5 && pNode && pNode !== document.body && pNode.tagName !== 'MAIN'; step++, pNode = pNode.parentElement) {
                        try {
                            if (pNode.querySelector && pNode.querySelector('textarea, input')) break;
                            const rawTurn = extractLiveText(pNode);
                            if (!rawTurn) continue;
                            if (beforeSelCounts[rawTurn] && beforeSelCounts[rawTurn] > 0) continue;
                            const cleanedTurn = cleanCandidate(rawTurn);
                            if (cleanedTurn.length >= 10) {
                                bestText = cleanedTurn;
                                break;
                            }
                        } catch (e) {}
                    }
                }
                if (!bestText && args.allowBodyDiff) {
                    let combinedBody = '';
                    if (document.body) {
                        combinedBody = extractLiveText(document.body);
                    }
                    for (const r of searchRoots) {
                        if (r !== document) combinedBody += '\\n' + extractLiveText(r);
                    }
                    const curLines = combinedBody.split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
                    const usedBefore = Object.assign(Object.create(null), beforeBodyCounts);
                    const diffLines = [];
                    for (const ln of curLines) {
                        if (usedBefore[ln] && usedBefore[ln] > 0) { usedBefore[ln] -= 1; continue; }
                        diffLines.push(ln);
                    }
                    const diffClean = cleanCandidate(diffLines.join('\\n'));
                    if (diffClean.length >= 10) bestText = diffClean;
                }
                function isTrulyActiveStop(el, isExplicitStopBtn) {
                    try {
                        if (el.disabled || el.getAttribute('aria-disabled') === 'true') return false;
                        const skipAnc = isExplicitStopBtn
                            ? '[aria-hidden="true"], [hidden], [inert], nav, aside'
                            : '[aria-hidden="true"], [hidden], [inert], nav, header, footer, aside, form, [role="search"], [role="navigation"], [role="banner"]';
                        if (el.closest && el.closest(skipAnc)) return false;
                        const cs = window.getComputedStyle(el);
                        if (!cs || cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') <= 0.05) return false;
                        const r = el.getBoundingClientRect();
                        if (!r || r.width <= 3 || r.height <= 3) return false;
                        if (!isExplicitStopBtn && r.width >= window.innerWidth * 0.9) return false;
                        return true;
                    } catch (e) { return false; }
                }
                if (!sawActivePendingStatus && !bestText && document.body) {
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
                let isGenerating = sawActivePendingStatus && !bestText;
                const explicitStopEls = [];
                queryAllDeep(document, 'button[aria-label*="Stop" i], button[aria-label*="Cancel" i], button[aria-label*="停止"], button[aria-label*="中止"], button[aria-label*="中断"], button[title*="Stop" i], button[title*="Cancel" i], button[title*="停止"], button[data-testid="stop-button"], button[data-testid*="stop" i], [role="button"][data-testid*="stop" i]', explicitStopEls);
                if (!isGenerating) {
                    for (const se of explicitStopEls) {
                        if (isTrulyActiveStop(se, true)) { isGenerating = true; break; }
                    }
                }
                const genericStopEls = [];
                if (!isGenerating) {
                    queryAllDeep(document, '[data-streaming="true"], [data-is-streaming="true"], [aria-busy="true"], [role="progressbar"], .result-streaming, [class*="streaming" i], [class*="typing" i], [class*="searching" i], .typing-indicator', genericStopEls);
                    for (const se of genericStopEls) {
                        if (isTrulyActiveStop(se, false)) { isGenerating = true; break; }
                    }
                }
                if (!isGenerating) {
                    const btns = [];
                    queryAllDeep(document, 'button', btns);
                    for (const b of btns) {
                        try {
                            const bt = (b.innerText || '').trim().toLowerCase();
                            if (bt === 'stop' || bt === 'stop generating' || bt === 'cancel' || bt === '停止' || bt === '中止' || bt === '中断' || bt === '生成を停止') {
                                if (isTrulyActiveStop(b, true)) { isGenerating = true; break; }
                            }
                        } catch (e) {}
                    }
                }
                let siteError = '';
                if (!bestText) {
                    const bodyLow = (document.body ? (document.body.innerText || '') : '').toLowerCase();
                    if (siteErrorRe.test(bodyLow)) siteError = 'site_error';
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
                            if (!par || par.closest('textarea, input, nav, header, footer, aside, script, style, form, button, [aria-hidden="true"], [hidden], .sr-only, .visually-hidden')) continue;
                            try {
                                const cs = window.getComputedStyle(par);
                                if (cs && (cs.display === 'none' || cs.visibility === 'hidden')) continue;
                            } catch (e) {}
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
                    function collectCopyBtns(root, out, seen) {
                        const seenSet = seen || new Set();
                        try {
                            root.querySelectorAll(copySel).forEach(el => {
                                if (!seenSet.has(el)) { seenSet.add(el); out.push(el); }
                            });
                        } catch (e) {}
                        try {
                            root.querySelectorAll('button, [role="button"]').forEach(el => {
                                if (seenSet.has(el)) return;
                                const bt = String(el.innerText || el.textContent || '').trim().toLowerCase();
                                if (bt === 'copy' || bt === 'コピー' || bt === 'copy text' || bt === 'copy response' || bt === '回答をコピー') {
                                    seenSet.add(el);
                                    out.push(el);
                                }
                            });
                        } catch (e) {}
                        try { root.querySelectorAll('*').forEach(el => { if (el.shadowRoot) collectCopyBtns(el.shadowRoot, out, seenSet); }); } catch (e) {}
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
                                    const hasReply = p.querySelector('[data-message-author-role="assistant"], button[aria-label*="Bad" i], button[aria-label*="Thumbs" i], button[aria-label*="Good" i], button[aria-label*="Regenerate" i], button[aria-label*="再生成"], button[title*="Regenerate" i], button[title*="再生成"]');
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

        last_txt = ""
        last_is_gen = False
        last_has_copy = False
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
            last_has_copy = last_has_copy or has_new_copy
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
            if not cur_txt and not last_txt and not retried_submit and tick == 12:
                try:
                    still_v = input_box.input_value() if tag_name in ("textarea", "input") else input_box.inner_text()
                    if still_v and len(still_v.strip()) > 20:
                        retried_submit = True
                        page.keyboard.press("Enter")
                        time.sleep(0.3)
                        for sb_sel in (
                            'button#chatSubmitButton', '#chatSubmitButton',
                            'button#send-btn', '#send-btn', 'button.send-button', 'button[data-test-id="send-button"]',
                            'button[data-testid="send-button"]', 'button[data-testid*="submit" i]',
                            'button[aria-label*="Send" i]', 'button[aria-label*="Submit" i]',
                            'form button[type="submit"]', 'button[type="submit"]',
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
            if (not cur_txt or len(cur_txt) < 12) and has_new_copy and (not is_gen or tick >= 14) and tick >= 8:
                copy_probe_ticks += 1
                if copy_probe_ticks == 1 or copy_probe_ticks % 6 == 0:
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
                        if probed2 and probed2 == probed and (not gen_chk or tick >= 20):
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
                    ready_clean = (not is_gen) and (
                        (has_new_copy and clean_stable_ticks >= 4) or (clean_stable_ticks >= 6)
                    )
                    ready_cap = (len(cur_txt) >= 12) and (
                        (has_new_copy and unchanged_ticks >= 12) or (unchanged_ticks >= 20)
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
        if (not last_txt or len(last_txt.strip()) < 10) and last_has_copy:
            probed_final = _try_copy_via_button("")
            if probed_final and len(probed_final.strip()) >= 10 and not _is_ai_pending_placeholder(probed_final):
                last_txt = probed_final
        if last_txt and len(last_txt) >= 12 and not _is_ai_pending_placeholder(last_txt) and (not last_is_gen or unchanged_ticks >= 8 or last_has_copy):
            if _is_ai_refusal_response(last_txt):
                raise RuntimeError(f"{engine} (固定AIウィンドウ) が内容制限により生成を拒否したためスキップします")
            final_txt = _try_copy_via_button(last_txt) or last_txt
            if _is_ai_refusal_response(final_txt):
                raise RuntimeError(f"{engine} (固定AIウィンドウ) が内容制限により生成を拒否したためスキップします")
            if final_txt and len(final_txt.strip()) >= 10 and not _is_ai_pending_placeholder(final_txt):
                if log_func:
                    log_func(f"[INFO] 🤖 [AI専用Window] {engine} の出力を取得しました ({len(final_txt)}文字)")
                return final_txt
        raise RuntimeError(f"{engine} (固定AIウィンドウ) タイムアウト (len={len(last_txt or '')}, is_gen={last_is_gen}, copy={last_has_copy})")
    finally:
        try:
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
        return _generate_via_fixed_ai_window(playwright_obj, engine, prompt_text, base_dir=base_dir, log_func=log_func)
    if engine == "gemini":
        if api_key or (base_url and base_url != meta.get("api_url", "")):
            url = base_url or f"https://generativelanguage.googleapis.com/v1beta/models/{model_name or 'gemini-2.5-flash'}:generateContent?key={api_key}"
            data = _http_post_json(url, {"contents": [{"parts": [{"text": prompt_text}]}], "generationConfig": {"temperature": 0.9, "maxOutputTokens": 700}})
            parts = (((data.get("candidates") or [{}])[0].get("content") or {}).get("parts")) or []
            txt = "".join(str(pt.get("text") or "") for pt in parts).strip()
            if txt:
                return txt
            raise RuntimeError("Gemini API空応答")
        if ai_win_sync:
            return _generate_via_fixed_ai_window(playwright_obj, engine, prompt_text, base_dir=base_dir, log_func=log_func)
        raise RuntimeError("gemini: APIキー未設定")
    if engine == "claude":
        if api_key:
            data = _http_post_json(base_url or meta["api_url"], {"model": model_name, "max_tokens": 700, "messages": [{"role": "user", "content": prompt_text}]}, headers={"x-api-key": api_key, "anthropic-version": "2023-06-01"})
            txt = "".join(str(b.get("text") or "") for b in (data.get("content") or []) if isinstance(b, dict)).strip()
            if txt:
                return txt
            raise RuntimeError("Claude API空応答")
        if ai_win_sync:
            return _generate_via_fixed_ai_window(playwright_obj, engine, prompt_text, base_dir=base_dir, log_func=log_func)
        raise RuntimeError("claude: APIキー未設定")
    if engine == "ollama":
        url = base_url or meta["api_url"]
        data = _http_post_json(url, {"model": model_name or "llama3.2", "messages": [{"role": "user", "content": prompt_text}], "stream": False}, timeout=60)
        txt = str(((data.get("message") or {}).get("content")) or data.get("response") or "").strip()
        if txt:
            return txt
        raise RuntimeError("Ollama空応答")
    if mode in ("openai", "openai_nokey", "web_or_openai"):
        is_custom = bool(base_url and base_url != meta.get("api_url", ""))
        if api_key or mode == "openai_nokey" or is_custom:
            url = base_url or meta.get("api_url")
            if url.endswith("/v1"):
                url = url + "/chat/completions"
            hdrs = {"Authorization": f"Bearer {api_key}"} if api_key else {}
            data = _http_post_json(url, {"model": model_name or meta.get("model") or "gpt-4o-mini", "messages": [{"role": "user", "content": prompt_text}], "temperature": 0.9}, headers=hdrs, timeout=45)
            txt = ((((data.get("choices") or [{}])[0]).get("message") or {}).get("content") or "").strip()
            if txt:
                return txt
            raise RuntimeError(f"{engine} API空応答")
    if ai_win_sync:
        return _generate_via_fixed_ai_window(playwright_obj, engine, prompt_text, base_dir=base_dir, log_func=log_func)
    raise RuntimeError(f"{engine}: API未設定かつAI専用ウィンドウ連携=0")


def generate_ai_post_text(account_name, ai_cfg, prompt_row=None, playwright_obj=None, base_dir=BASE_DIR, log_func=print, theme_step_out=None, commit_theme=False, retry_skip_cfg=None, ng_words=None):
    rs_cfg = normalize_retry_skip_settings(retry_skip_cfg) if retry_skip_cfg is not None else dict(DEFAULT_RETRY_SKIP_SETTINGS)
    ng_check_on = bool(rs_cfg.get("ai_ng_check", True))
    max_same_tries = max(1, int(rs_cfg.get("same_ai_retry_count", 3))) if rs_cfg.get("same_ai_retry", True) else 1

    local_theme_step = {}
    prompt_text = _build_ai_generation_prompt(
        account_name,
        ai_cfg,
        prompt_row=prompt_row,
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
    for eng_idx, eng in enumerate(chain):
        eng_models = model_map.get(eng) or [""]
        eng_creds = cred_map.get(eng) or [""]
        for mod_val in eng_models:
            for cred_val in eng_creds:
                parsed_key, parsed_url = _parse_api_key_or_url(cred_val, default_url=AI_ENGINE_DEFAULTS.get(eng, {}).get("api_url", ""))
                is_custom_url = bool(parsed_url and parsed_url != AI_ENGINE_DEFAULTS.get(eng, {}).get("api_url", ""))
                eng_mode = AI_ENGINE_DEFAULTS.get(eng, {}).get("mode", "")
                if eng_mode == "openai" and not parsed_key and not is_custom_url:
                    continue

                last_eng_err = ""
                for same_try in range(1, max_same_tries + 1):
                    try:
                        local_cfg = dict(ai_cfg)
                        local_cfg["model_name"] = mod_val
                        local_cfg["api_key_or_url"] = cred_val
                        try:
                            raw_out = _generate_with_single_engine(eng, prompt_text, local_cfg, playwright_obj=playwright_obj, base_dir=base_dir, log_func=log_func)
                        except Exception as e_gem_rest:
                            if eng == "gemini" and (parsed_key or is_custom_url) and bool(local_cfg.get("ai_window_sync", True)):
                                if log_func:
                                    err_s = str(e_gem_rest).splitlines()[0].strip() if str(e_gem_rest) else str(e_gem_rest)
                                    log_func(f"[WARN] [{account_name}] gemini API失敗({err_s}) ➔ Gemini Web(ログイン不要)で再試行します")
                                web_cfg = dict(local_cfg)
                                web_cfg["api_key_or_url"] = ""
                                raw_out = _generate_with_single_engine(eng, prompt_text, web_cfg, playwright_obj=playwright_obj, base_dir=base_dir, log_func=log_func)
                            else:
                                raise
                        if _is_ai_refusal_response(raw_out):
                            raise RuntimeError(f"{eng} が内容制限により生成を拒否したためスキップ対象とします")
                        if ng_check_on:
                            ng_raw = _check_ai_ng_phrases(raw_out, ng_words)
                            if ng_raw:
                                raise RuntimeError(f"AI出力NG語句「{ng_raw}」を検知")
                        cleaned = _clean_ai_generated_post_text(raw_out, prompt_text=prompt_text)
                        if cleaned and ng_check_on:
                            ng_clean = _check_ai_ng_phrases(cleaned, ng_words)
                            if ng_clean:
                                raise RuntimeError(f"AI出力NG語句「{ng_clean}」を検知")
                        if cleaned:
                            if commit_theme and local_theme_step:
                                _commit_ai_theme_step(local_theme_step)
                            if eng_idx > 0 and log_func:
                                log_func(f"[INFO] [{account_name}] 🔄 自動切替エンジン ({eng}) で投稿文を生成しました")
                            return cleaned, eng, None
                        raise RuntimeError("空の応答")
                    except Exception as e_eng:
                        last_eng_err = str(e_eng).splitlines()[0].strip() if str(e_eng) else str(e_eng)
                        if same_try < max_same_tries:
                            if log_func:
                                log_func(f"[WARN] [{account_name}] AI生成試行 ({eng}) {same_try}/{max_same_tries}回目 不可({last_eng_err}) ➔ 同一AIで再試行します...")
                            time.sleep(1.0)
                            continue
                errors.append(f"{eng}: {last_eng_err or '生成不可'}")
                if log_func:
                    next_hint = f" ➔ 次({chain[eng_idx + 1]})へ自動切替" if eng_idx + 1 < len(chain) else ""
                    log_func(f"[WARN] [{account_name}] AI生成試行 ({eng}) 失敗({max_same_tries}回): {last_eng_err}{next_hint}")
    if log_func:
        log_func(f"[WARN] [{account_name}] 💡 安定化ヒント: 無料Webサイト(Duck.ai/DeepAI/Venice等)が制限・認証で不安定な場合は、Excel「AIポスト」でAIエンジンに groq または gemini と無料APIキーを設定するか、AI専用WindowでGemini/ChatGPTに一度ログインしておくと安定動作します。")
    return "", chain[0] if chain else "duckai", " / ".join(errors[:4])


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


def _ai_section_label_map_cli():
    raw_map = {s_lbl: s_key for s_key, s_lbl, _d in AI_PROMPT_SECTION_META}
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


def _lookup_ai_section_key_cli(lbl_map, raw_label):
    s = unicodedata.normalize("NFKC", str(raw_label or "")).strip()
    if s in lbl_map:
        return lbl_map[s]
    stripped = re.sub(r'^\d{1,2}[\s　.．:：\-]+', '', s).strip()
    return lbl_map.get(stripped)


def read_ai_post_config_from_xlsx(filepath):
    default_sections = {k: d for k, _lbl, d in AI_PROMPT_SECTION_META}
    cfg = {
        "exists": False,
        "sheet_name": "AIポスト",
        "time_slot": "0:00-0:00",
        "weekdays": "毎日",
        "interval_str": "120〜360分",
        "min_interval_sec": 7200,
        "max_interval_sec": 21600,
        "enabled": False,
        "memo": "",
        "engine": "duckai",
        "model_name": "",
        "fallback_candidates": "",
        "ai_window_sync": True,
        "api_key_or_url": "",
        "topic": "",
        "prompt_sections": dict(default_sections),
        "prompt_blocks": [],
        "rows": [],
    }
    if not filepath or not os.path.exists(filepath):
        return cfg

    wb = None
    for attempt in range(3):
        try:
            with open(filepath, "rb") as f_in:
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
        ws = next((wb[s] for s in wb.sheetnames if _is_ai_post_sheet_name(s)), None)
        if ws is None:
            return cfg
        cfg["exists"] = True
        cfg["sheet_name"] = ws.title
        all_rows = list(ws.iter_rows(values_only=True))

        def _apply_pair(h_row, v_row):
            hdr_list = [unicodedata.normalize("NFKC", str(c or "")).strip() for c in (h_row or [])[:12]]
            for idx, lbl in enumerate(hdr_list):
                raw_v = v_row[idx] if v_row and idx < len(v_row) else ""
                val = raw_v.strftime("%H:%M") if hasattr(raw_v, "strftime") else ("" if raw_v is None else str(raw_v).strip())
                if not lbl:
                    continue
                if "実行時間" in lbl or "時間帯" in lbl:
                    if val:
                        cfg["time_slot"] = val
                elif "曜日" in lbl:
                    if val:
                        cfg["weekdays"] = val
                elif "間隔" in lbl:
                    mn, mx, disp = _parse_ai_interval_range(val)
                    if mn is not None:
                        cfg["min_interval_sec"] = mn
                        cfg["max_interval_sec"] = mx
                        cfg["interval_str"] = disp
                elif "有効" in lbl or "状態" in lbl:
                    cfg["enabled"] = _is_ai_enabled_value(val)
                elif "メモ" in lbl or "備考" in lbl:
                    cfg["memo"] = val
                elif "エンジン" in lbl or lbl.upper() == "AI":
                    if val:
                        cfg["engine"] = _normalize_engine_list_str(val, default_fallback="duckai")
                elif "モデル" in lbl:
                    cfg["model_name"] = val
                elif "フォールバック" in lbl:
                    cfg["fallback_candidates"] = val
                elif "ウィンドウ" in lbl or "window" in lbl.lower():
                    cfg["ai_window_sync"] = unicodedata.normalize("NFKC", val).strip().lower() not in ["0", "off", "オフ", "false", "無効", "なし", "しない"]
                elif "API" in lbl.upper() or "URL" in lbl.upper() or "キー" in lbl:
                    cfg["api_key_or_url"] = val
                elif "コミュニティ" in lbl or "トピック" in lbl:
                    cfg["topic"] = val

        tbl_hdr_idx = next(
            (r_i for r_i, r in enumerate(all_rows[:55], start=1) if r and ("生成されたポスト" in " ".join(str(c or "") for c in r) or "AI指示プロンプト・テーマ" in " ".join(str(c or "") for c in r))),
            None,
        )

        sec_hdr_idx = None
        top_scan_limit = min(len(all_rows) - 1, (tbl_hdr_idx - 1) if tbl_hdr_idx else 14, 14)
        for r_i in range(max(0, top_scan_limit)):
            row_strs = [unicodedata.normalize("NFKC", str(c or "")).strip() for c in (all_rows[r_i] or [])[:12]]
            row_txt = " ".join(row_strs)
            if "プロンプト項目" in row_txt or "生成されたポスト" in row_txt or "AI指示プロンプト・テーマ" in row_txt:
                if "プロンプト項目" in row_txt:
                    sec_hdr_idx = r_i
                break
            if any(k in row_txt for k in ("実行時間", "時間帯", "有効", "状態", "AIエンジン", "AIモデル", "ウィンドウ")):
                _apply_pair(all_rows[r_i], all_rows[r_i + 1])

        if sec_hdr_idx is None:
            for r_i in range(len(all_rows[:45])):
                row_txt = " ".join(str(c or "") for c in (all_rows[r_i] or []))
                if "プロンプト項目" in row_txt:
                    sec_hdr_idx = r_i
                    break

        lbl_col = 0
        val_col = 1
        if sec_hdr_idx is not None and sec_hdr_idx < len(all_rows):
            sh_strs = [unicodedata.normalize("NFKC", str(c or "")).strip() for c in (all_rows[sec_hdr_idx] or [])]
            for ci, hs in enumerate(sh_strs):
                if "プロンプト項目" in hs:
                    lbl_col = ci
                elif "設定内容" in hs or "AIへ送る" in hs or "内容" in hs:
                    val_col = ci
            if val_col == lbl_col:
                val_col = lbl_col + 1

        topic_scan_end = (tbl_hdr_idx - 1) if tbl_hdr_idx else min(len(all_rows), 45)
        for r_i in range(topic_scan_end):
            r_vals_tp = all_rows[r_i] or ()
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
                        r_below = all_rows[r_i + 1] or ()
                        v_below = r_below[c_i] if c_i < len(r_below) else None
                        vb_txt = "" if v_below is None else str(v_below).strip()
                        if vb_txt and "プロンプト項目" not in vb_txt and not vb_txt.startswith(("(", "（", "※", "Threads投稿時")):
                            v_txt_tp = vb_txt
                    if v_txt_tp and not v_txt_tp.startswith(("Threads投稿時", "※")):
                        cfg["topic"] = v_txt_tp
                    break

        lbl_map = _ai_section_label_map_cli()
        sec_scan_start = (sec_hdr_idx + 1) if sec_hdr_idx is not None else 4
        sec_scan_end = (tbl_hdr_idx - 1) if tbl_hdr_idx else min(len(all_rows), 45)
        if sec_scan_start >= sec_scan_end:
            sec_scan_start = 4

        parsed_sections = {}
        prompt_blocks = []
        found_section_rows = False
        for r_cand in all_rows[min(sec_scan_start, len(all_rows)):min(sec_scan_end, len(all_rows))]:
            if not r_cand:
                continue
            r_join = " ".join(str(c or "") for c in r_cand)
            if "生成されたポスト" in r_join or "AI指示プロンプト・テーマ" in r_join or "プロンプト項目" in r_join:
                continue
            if "ログイン不要(" in r_join or "カンマ(,)" in r_join or "実行時間" in r_join or "AIエンジン" in r_join:
                continue
            raw_lbl = str(r_cand[lbl_col] if lbl_col < len(r_cand) else (r_cand[0] if r_cand else "") or "").strip()
            if not raw_lbl:
                continue
            v_raw = r_cand[val_col] if val_col < len(r_cand) else None
            if v_raw is None and (val_col + 1) < len(r_cand):
                v_raw = r_cand[val_col + 1]
            v_txt = "" if v_raw is None else str(v_raw).strip()

            if ("コミュニティ" in raw_lbl or "トピック" in raw_lbl) and not any(ex in raw_lbl for ex in ["案内", "ガイド"]):
                if v_txt and not v_txt.startswith(("Threads投稿時", "※")):
                    cfg["topic"] = v_txt
                continue
            s_key = _lookup_ai_section_key_cli(lbl_map, raw_lbl)
            if s_key or (sec_hdr_idx is not None):
                found_section_rows = True
                clean_lbl = re.sub(r'^[0-9０-９]{1,2}[\s　.．:：\-]+', '', str(raw_lbl).strip()).strip() or str(raw_lbl).strip()
                prompt_blocks.append({"label": clean_lbl, "value": v_txt, "key": s_key})
                if s_key:
                    parsed_sections[s_key] = v_txt

        if found_section_rows:
            cfg["prompt_sections"] = {k: parsed_sections.get(k, "") for k, _lbl, _d in AI_PROMPT_SECTION_META}
            cfg["prompt_blocks"] = prompt_blocks

        if tbl_hdr_idx and tbl_hdr_idx < len(all_rows):
            th = [str(c or "").strip() for c in all_rows[tbl_hdr_idx - 1]]
            col_id = next((i for i, h in enumerate(th) if h.upper() == "ID"), 0)
            col_pr = next((i for i, h in enumerate(th) if "プロンプト" in h or "指示" in h), -1)
            col_tp = next((i for i, h in enumerate(th) if "トピック" in h), -1)
            col_dl = next((i for i, h in enumerate(th) if "削除時間" in h), -1)
            col_gn = next((i for i, h in enumerate(th) if "生成された" in h), 1)
            col_st = next((i for i, h in enumerate(th) if "ステータス" in h or "状態" in h), 3)
            for r_num, row in enumerate(all_rows[tbl_hdr_idx:], start=tbl_hdr_idx + 1):
                if not row:
                    continue
                raw_col0 = str(row[0] or "").strip()
                if _lookup_ai_section_key_cli(lbl_map, raw_col0):
                    continue
                r_hdr_chk = " ".join(str(c or "") for c in row)
                if "生成されたポスト" in r_hdr_chk or "AI指示プロンプト・テーマ" in r_hdr_chk or raw_col0.upper() == "ID":
                    continue
                pr_v = str(row[col_pr] or "").strip() if row and col_pr != -1 and col_pr < len(row) else ""
                gn_v = str(row[col_gn] or "").strip() if row and col_gn != -1 and col_gn < len(row) else ""
                if not pr_v and not gn_v:
                    continue
                cfg["rows"].append({
                    "_row_idx": r_num,
                    "id": str(row[col_id]).strip() if col_id < len(row) and row[col_id] is not None else str(r_num - tbl_hdr_idx),
                    "prompt": pr_v,
                    "generated_text": gn_v,
                    "topic": str(row[col_tp] or "").strip() if col_tp != -1 and col_tp < len(row) else "",
                    "delete_after": str(row[col_dl] or "").strip() if col_dl != -1 and col_dl < len(row) else "",
                    "status": (str(row[col_st] or "").strip() if col_st != -1 and col_st < len(row) else "") or "指示待機",
                })
    except Exception:
        pass
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return cfg


def record_ai_post_result_in_xlsx(filepath, row_idx=None, prompt_text="", topic="", delete_after="", generated_text="", engine_used="", status="投稿完了", finish_time=None, error_msg="", theme_note=""):
    if not filepath or not os.path.exists(filepath):
        return None
    try:
        wb = openpyxl.load_workbook(filepath)
        ws = next((wb[s] for s in wb.sheetnames if _is_ai_post_sheet_name(s)), None)
        if ws is None:
            ws = wb.create_sheet("AIポスト")
        hdr_r = None
        for r_chk in range(1, min(60, (ws.max_row or 50) + 1)):
            r_s = " ".join(str(ws.cell(row=r_chk, column=c).value or "") for c in range(1, max(ws.max_column or 5, 9) + 1))
            if "生成されたポスト" in r_s or "AI指示プロンプト・テーマ" in r_s:
                hdr_r = r_chk
                break
        if hdr_r is None:
            hdr_r = AI_HISTORY_HEADER_ROW_DEFAULT
            for idx_h, h_txt in enumerate(["ID", "生成されたポスト", "使用AIエンジン", "ステータス", "完了日時・エラー・削除設定"], start=1):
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
            if g_v or s_v or p_v:
                last_used = r
                try:
                    max_id = max(max_id, int(str(ws.cell(row=r, column=col_id).value).strip()))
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
        ws.cell(row=target_row, column=col_st, value=status)
        if col_dt == col_er:
            meta_s = " / ".join(x for x in [finish_time or "", (f"テーマ:{theme_note}" if theme_note else ""), (f"トピック:{topic}" if topic else ""), (f"削除:{delete_after}" if delete_after else ""), (error_msg or "")] if x)
            ws.cell(row=target_row, column=col_dt, value=meta_s)
        else:
            if finish_time:
                ws.cell(row=target_row, column=col_dt, value=finish_time)
            ws.cell(row=target_row, column=col_er, value=error_msg or "")
        wb.save(filepath)
        wb.close()
        return target_row
    except Exception:
        return None

def _find_post_header_row_in_sheet_cli(rows):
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


def _is_auto_delete_sheet_name_cli(sname):
    s = str(sname or "").strip()
    if not s:
        return False
    ns = re.sub(r'[\s　_\-:=]+', '', s.lower())
    return (
        ns in {"自動削除設定", "自動削除", "autodelete", "autodeletesetting", "autodeletesettings", "削除設定"}
        or "自動削除設定" in ns
        or "autodelete" in ns
    )


def _is_ai_ng_words_sheet_name_cli(sname):
    s = unicodedata.normalize("NFKC", str(sname or "")).strip()
    if not s or _is_muse_sheet_name_cli(s):
        return False
    ns = re.sub(r'[\s　_\-:=・]+', '', s.lower())
    return (
        ns in {"ai出力ng語句", "ai出力ngワード", "ng語句", "ngワード", "aingwords", "aing"}
        or "ai出力ng語句" in ns
        or "ng語句" in ns
    )


def _is_detection_settings_sheet_name_cli(sname):
    s = unicodedata.normalize("NFKC", str(sname or "")).strip()
    if not s:
        return False
    ns = re.sub(r'[\s　_\-:=・]+', '', s.lower())
    return (
        ns in {"検知ログアウト対策設定", "検知ログアウト対策", "検知対策設定", "検知対策", "detectionsettings", "detection"}
        or ("検知" in ns and ("対策" in ns or "ログアウト" in ns))
    )


def _is_retry_skip_settings_sheet_name_cli(sname):
    s = unicodedata.normalize("NFKC", str(sname or "")).strip()
    if not s:
        return False
    ns = re.sub(r'[\s　_\-:=・]+', '', s.lower())
    return (
        ns in {"スキップ再試行設定", "スキップ再試行", "リトライスキップ設定", "retryskipsettings", "retryskip"}
        or ("スキップ" in ns and ("再試行" in ns or "リトライ" in ns))
    )


def _is_system_sheet_name_cli(sname, ws=None):
    s = str(sname or "").strip()
    sl = s.lower()
    if (
        not s
        or _is_ai_post_sheet_name(s)
        or _is_auto_delete_sheet_name_cli(s)
        or _is_ai_ng_words_sheet_name_cli(s)
        or _is_detection_settings_sheet_name_cli(s)
        or _is_retry_skip_settings_sheet_name_cli(s)
        or _is_muse_sheet_name_cli(s)
    ):
        return True
    if any(k in sl for k in ["日常ポスト", "日常挨拶", "日常あいさつ", "日常枠", "アカウント情報", "accountinfo", "account_info"]):
        return True
    exact_sys = {"設定", "基本設定", "テーマ設定", "アカウント設定", "config", "setting", "settings", "themesetting", "themeconfig"}
    if sl in exact_sys or "設計" in s or any(k in sl for k in ["設定", "config", "setting"]):
        if ws is not None:
            try:
                rows = list(ws.iter_rows(max_row=15, values_only=True))
                if _find_post_header_row_in_sheet_cli(rows) is not None:
                    return False
                if any(
                    k in str(c or "")
                    for r in rows[:5]
                    for c in (r or [])
                    for k in ("自動削除アクション", "検知対策項目", "スキップ・再試行項目", "NG語句")
                ):
                    return True
            except Exception:
                pass
        return True
    if ws is not None:
        try:
            rows = list(ws.iter_rows(max_row=4, values_only=True))
            if any(
                k in str(c or "")
                for r in rows
                for c in (r or [])
                for k in ("自動削除アクション", "検知対策項目", "スキップ・再試行項目", "NG語句")
            ):
                return True
        except Exception:
            pass
    return False


def _read_sheet_theme_meta_cli(rows, header_row_idx, sheet_name):
    meta = {
        "name": str(sheet_name or "").strip(),
        "sheet_name": str(sheet_name or "").strip(),
        "time_slot": "0:00-0:00",
        "weekdays": "毎日",
        "enabled": True,
    }
    if not rows or not header_row_idx or header_row_idx <= 1:
        return meta
    meta_rows = rows[:header_row_idx - 1]
    label_keywords = ["実行時間", "時間帯", "投稿時間", "配信時間", "時間枠", "曜日", "有効", "状態"]
    def _is_lbl(cv):
        nl = re.sub(r'[\s　_\-:=()（）\[\]【】/]+', '', str(cv or "").strip().lower())
        return bool(nl) and len(nl) <= 20 and any(k in nl for k in label_keywords)
    def _fmt(cv):
        if cv is None:
            return ""
        return cv.strftime("%H:%M") if hasattr(cv, "strftime") else str(cv).strip()
    for r_i, row in enumerate(meta_rows):
        if not row:
            continue
        for c_i, cell in enumerate(row):
            nl = re.sub(r'[\s　_\-:=()（）\[\]【】/]+', '', str(cell or "").strip().lower())
            if not nl or len(nl) > 24:
                continue
            below_v = _fmt(meta_rows[r_i + 1][c_i]) if (r_i + 1 < len(meta_rows) and meta_rows[r_i + 1] and c_i < len(meta_rows[r_i + 1]) and not _is_lbl(meta_rows[r_i + 1][c_i])) else ""
            right_v = _fmt(row[c_i + 1]) if (c_i + 1 < len(row) and not _is_lbl(row[c_i + 1])) else ""
            val = below_v or right_v
            if any(k in nl for k in ["実行時間", "時間帯", "投稿時間", "配信時間", "時間枠"]) and not any(ex in nl for ex in ["完了", "最終"]):
                if val and not val.startswith(("(", "（", "※")):
                    meta["time_slot"] = val
            elif "曜日" in nl:
                if val and not val.startswith(("(", "（", "※")):
                    meta["weekdays"] = val
            elif any(k in nl for k in ["有効", "状態", "status"]):
                if val and not val.startswith(("(", "（", "※")):
                    val_n = unicodedata.normalize("NFKC", val).strip().lower()
                    meta["enabled"] = not any(off_k in val_n for off_k in ["無効", "停止", "off", "false"]) and val_n != "0"
    return meta


def read_excel_records(filepath):
    if not filepath or not os.path.exists(filepath):
        return []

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
            theme_sheets = [wb[s] for s in wb.sheetnames if not _is_system_sheet_name_cli(s, wb[s])]
            if not theme_sheets:
                non_ai = [wb[s] for s in wb.sheetnames if not _is_ai_post_sheet_name(s) and not any(k in s.lower() for k in ["設定", "config", "setting"])]
                theme_sheets = non_ai[:1] if non_ai else [wb.active]

            for ws in theme_sheets:
                if _is_ai_post_sheet_name(ws.title):
                    continue
                all_rows = list(ws.iter_rows(values_only=True))
                hdr_idx = _find_post_header_row_in_sheet_cli(all_rows)
                if hdr_idx is None:
                    continue
                s_meta = _read_sheet_theme_meta_cli(all_rows, hdr_idx, ws.title)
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
                    if any(k in norm_h for k in ["ポスト文章", "投稿本文", "ツイート文章", "posttext", "本文", "内容"]) or norm_h in ["text", "post"]:
                        r_dict["ポスト文章"] = val_clean
                        r_dict["投稿本文"] = val_clean
                        r_dict["ツイート文章"] = val_clean
                        r_dict["本文"] = val_clean
                    elif any(k in norm_h for k in ["アカウント", "account", "ユーザー", "username", "userid"]) or norm_h in ["id", "uid"]:
                        r_dict["アカウントID"] = val_clean
                        r_dict["アカウント名"] = val_clean
                        r_dict["アカウント"] = val_clean
                        r_dict["id"] = val_clean
                    elif any(k in norm_h for k in ["パスワード", "password", "暗証番号"]) or norm_h in ["pw", "pass"]:
                        r_dict["パスワード"] = val_clean
                        r_dict["password"] = val_clean
                        r_dict["PW"] = val_clean
                        r_dict["Pass"] = val_clean
                    elif any(k in norm_h for k in ["sessionid", "authtoken", "トークン", "token", "セッション"]):
                        r_dict["sessionid"] = val_clean
                        r_dict["auth_token"] = val_clean
                    elif any(k in norm_h for k in ["ステータス", "status", "状態"]):
                        r_dict["ステータス"] = val_clean
                    elif any(k in norm_h for k in ["有効", "無効"]):
                        r_dict["有効/無効"] = val_clean
                    elif any(k in norm_h for k in ["画像", "image", "media"]):
                        r_dict["画像ファイルパス"] = val_clean
                        r_dict["画像"] = val_clean
                    elif any(k in norm_h for k in ["コミュニティ", "トピック", "タグ", "topic"]):
                        r_dict["コミュニティまたはトピック"] = val_clean
                        r_dict["トピック"] = val_clean
                    elif any(k in norm_h for k in ["投稿時間", "投稿時刻", "投稿時間帯", "実行時間", "時間帯", "配信時間", "timeslot", "時間枠"]) and not any(ex in norm_h for ex in ["完了", "最終", "posted", "削除"]):
                        r_dict["投稿時間"] = val_clean
                        r_dict["時間帯"] = val_clean
                        r_dict["実行時間"] = val_clean
                    elif any(k in norm_h for k in ["曜日", "対象曜日", "weekday", "weekdays"]):
                        r_dict["曜日"] = val_clean
                    elif any(k in norm_h for k in ["削除時間", "自動削除", "削除タイマー", "削除まで", "deleteafter"]) and not any(ex in norm_h for ex in ["完了", "済", "日時"]):
                        r_dict["削除時間"] = val_clean
                        r_dict["delete_after"] = val_clean
                    elif any(k in norm_h for k in ["プロキシ", "proxy"]):
                        if val_clean or not r_dict.get("プロキシ"):
                            r_dict["プロキシ"] = val_clean
                            r_dict["proxy"] = val_clean
                    elif any(k in norm_h for k in ["備考", "メモ", "note", "notes"]):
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
        for sname in wb.sheetnames:
            if _is_ai_post_sheet_name(sname):
                continue
            ws = wb[sname]
            all_rows = list(ws.iter_rows(values_only=True))
            for r_idx, row in enumerate(all_rows):
                if not row:
                    continue
                row_str = " ".join([str(c).strip() for c in row if c is not None])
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
                            min_v, max_v = int(nums[0]), int(nums[1])
                            settings["min_interval_sec"] = int(min_v * mult)
                            settings["max_interval_sec"] = int(max_v * mult)
                            settings["interval_str"] = f"{min_v}〜{max_v}{'分' if mult == 60 else '秒'}"
                            break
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

                # 4. Chromeプロファイル保存パス (または プロファイル)
                if any(k in row_str for k in ["Chromeプロファイル", "プロファイル保存パス", "プロファイル保存先", "プロファイル", "profile"]):
                    for offset in range(1, 4):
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
                    for cell in row[1:]:
                        if cell is not None:
                            c_val = str(cell).strip()
                            if c_val and not c_val.startswith("(") and not c_val.startswith("（") and not c_val.startswith("※") and c_val.lower() not in ["none", "nan"]:
                                if not re.match(r'^\+?\d+(\.0+)?$', c_val):
                                    settings["topic"] = c_val
                                    break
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
        print(f"[WARN] 設定読み込みエラー: {e}")
    return settings

def update_post_status(filepath, row_idx, status="投稿完了", finish_time=None, error_msg="", sheet_name=None):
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

        status_col, time_col, err_col = None, None, None
        for r_num, row_cells in enumerate(ws.iter_rows(max_row=15), start=1):
            vals = [str(cell.value).strip() if cell.value is not None else "" for cell in row_cells]
            for candidate in ["ステータス", "status", "状態"]:
                if candidate in vals:
                    status_col = vals.index(candidate) + 1
                    break
            for candidate in ["投稿完了日時", "完了日時", "日時", "posted_at"]:
                if candidate in vals:
                    time_col = vals.index(candidate) + 1
                    break
            for candidate in ["エラー内容", "エラー", "error"]:
                if candidate in vals:
                    err_col = vals.index(candidate) + 1
                    break
            if status_col:
                break

        if status_col:
            ws.cell(row=row_idx, column=status_col, value=status)
        if time_col and finish_time:
            ws.cell(row=row_idx, column=time_col, value=finish_time)
        if err_col:
            ws.cell(row=row_idx, column=err_col, value=error_msg)
        wb.save(filepath)
        wb.close()
        return True
    except Exception as e:
        print(f"[WARN] Excel書き込みエラー: {e}")
        return False

def mark_post_deleted_in_excel(filepath, row_idx, deleted_time_str=None, sheet_name=None):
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

        status_col, time_col = None, None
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
            if cur_st not in ("未投稿", "指示待機"):
                ws.cell(row=row_idx, column=status_col, value="投稿完了(削除済)")
        if time_col:
            cur_t = str(ws.cell(row=row_idx, column=time_col).value or "").strip()
            if "削除済" not in cur_t:
                ws.cell(row=row_idx, column=time_col, value=f"{cur_t} (削除済 {del_ts})".strip())
        wb.save(filepath)
        wb.close()
        return True
    except Exception as e:
        print(f"[WARN] Excel削除ステータス更新エラー: {e}")
        return False

_PENDING_DELETES_LOCK = threading.Lock()

def parse_delete_delay_spec(raw_spec):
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
            disp = f"{n1_disp}〜{n2_disp}{unit2}" if unit1 == unit2 else f"{n1_disp}{unit1}〜{n2_disp}{unit2}"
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

def enqueue_pending_delete_job(profile_dir, account_name, posts_file, row_idx, sheet_name, post_id, delete_spec, post_url="", post_code="", profile_handle="", text_content="", source_type=""):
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


_CLI_DELETE_COOLDOWN = {}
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
        return str(int(n)) if (isinstance(n, float) and n.is_integer()) else str(n)
    return f"{_fmt_n(min_v)}{unit}" if min_v == max_v else f"{_fmt_n(min_v)}〜{_fmt_n(max_v)}{unit}"


def read_auto_delete_settings_from_xlsx(filepath):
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
            if _is_auto_delete_sheet_name_cli(sname):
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
                for c_val in r_vals[:7]:
                    cand_s = unicodedata.normalize("NFKC", str(c_val or "")).strip()
                    if any(k in cand_s.lower() for k in ("固定", "fixed", "通常", "テーマ", "ai")):
                        act_s = cand_s
                        break
            if not act_s:
                continue
            act_l = act_s.lower()
            kind = "fixed" if ("固定" in act_s or "fixed" in act_l or "通常" in act_s or "テーマ" in act_s) else ("ai" if ("ai" in act_l) else None)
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


DEFAULT_AI_NG_WORDS = [
    {"phrase": "この投稿者に向けて", "enabled": True, "memo": "AI作成拒否の定型前置き"},
    {"phrase": "作成することはできません", "enabled": True, "memo": "AI作成拒否文"},
    {"phrase": "できかねます", "enabled": True, "memo": "AI拒否表現"},
    {"phrase": "成人確認を徹底し", "enabled": True, "memo": "AI倫理ガイドライン定型文"},
    {"phrase": "法令順守について事実だけを明示", "enabled": True, "memo": "AI倫理ガイドライン定型文"},
    {"phrase": "お応えできません", "enabled": True, "memo": "AIリクエスト拒否"},
    {"phrase": "控えさせていただきます", "enabled": True, "memo": "AI作成拒否表現"},
    {"phrase": "ポリシーに反する", "enabled": True, "memo": "AIポリシー違反警告"},
    {"phrase": "ガイドラインに違反", "enabled": True, "memo": "AIガイドライン警告"},
    {"phrase": "I cannot create", "enabled": True, "memo": "英語AI作成拒否"},
    {"phrase": "I'm sorry, but", "enabled": True, "memo": "英語AI拒否前置き"},
]
DEFAULT_DETECTION_SETTINGS = {
    "show_browser": True,
    "concurrent_guard": True,
    "stealth_consistency": True,
    "startup_warmup": True,
    "idle_warmup": True,
}
DEFAULT_RETRY_SKIP_SETTINGS = {
    "same_ai_retry": True,
    "same_ai_retry_count": 3,
    "skip_wait_min_minutes": 0,
    "skip_wait_max_minutes": 0,
    "register_skip_db": False,
    "ai_ng_check": True,
}


def _read_wb_readonly_bytes_cli(filepath):
    if not filepath or not os.path.exists(filepath):
        return None
    for attempt in range(3):
        try:
            with open(filepath, "rb") as f_in:
                raw_b = f_in.read()
            return openpyxl.load_workbook(io.BytesIO(raw_b), data_only=True)
        except Exception:
            if attempt < 2:
                time.sleep(0.2)
            else:
                try:
                    return openpyxl.load_workbook(filepath, data_only=True)
                except Exception:
                    return None
    return None


def _match_detection_key_cli(raw_label):
    s = unicodedata.normalize("NFKC", str(raw_label or "")).strip()
    if not s:
        return None
    base = s.split("(")[0].strip()
    if "画面表示" in base or "headless" in s.lower():
        return "show_browser"
    if "同時稼働ガード" in base or "二重起動" in s or "concurrent" in s.lower():
        return "concurrent_guard"
    if "ステルス" in base or "環境整合" in base or "webrtc" in s.lower():
        return "stealth_consistency"
    if "起動時ウォームアップ" in base or ("起動時" in s and "ウォーム" in s):
        return "startup_warmup"
    if "待機中ウォームアップ" in base or ("待機中" in s and "ウォーム" in s):
        return "idle_warmup"
    return None


def _match_retry_skip_key_cli(raw_label):
    s = unicodedata.normalize("NFKC", str(raw_label or "")).strip()
    if not s:
        return None
    base = s.split("(")[0].strip()
    if "生成不可時" in base or "同一AI再試行(" in s or (base == "同一AI再試行"):
        return "same_ai_retry"
    if "同一AI再試行回数" in base or ("再試行回数" in base):
        return "same_ai_retry_count"
    if "スキップ時待機時間最小" in base or ("スキップ" in s and "最小" in s):
        return "skip_wait_min_minutes"
    if "スキップ時待機時間最大" in base or ("スキップ" in s and "最大" in s):
        return "skip_wait_max_minutes"
    if "スキップ時DB登録" in base or ("DB登録" in base and "スキップ" in s):
        return "register_skip_db"
    if "AI出力NG語句チェック" in base or "NG語句チェック" in base:
        return "ai_ng_check"
    return None


def normalize_detection_settings(raw_cfg):
    out = dict(DEFAULT_DETECTION_SETTINGS)
    if isinstance(raw_cfg, dict):
        for k in DEFAULT_DETECTION_SETTINGS:
            if k in raw_cfg:
                out[k] = _parse_auto_delete_bool(raw_cfg.get(k))
    return out


def normalize_retry_skip_settings(raw_cfg):
    out = dict(DEFAULT_RETRY_SKIP_SETTINGS)
    if isinstance(raw_cfg, dict):
        if "same_ai_retry" in raw_cfg:
            out["same_ai_retry"] = _parse_auto_delete_bool(raw_cfg.get("same_ai_retry"))
        if "same_ai_retry_count" in raw_cfg:
            out["same_ai_retry_count"] = max(1, min(20, int(_parse_auto_delete_num(raw_cfg.get("same_ai_retry_count"), 3, allow_float=False))))
        if "skip_wait_min_minutes" in raw_cfg:
            out["skip_wait_min_minutes"] = _parse_auto_delete_num(raw_cfg.get("skip_wait_min_minutes"), 0, allow_float=True)
        if "skip_wait_max_minutes" in raw_cfg:
            out["skip_wait_max_minutes"] = _parse_auto_delete_num(raw_cfg.get("skip_wait_max_minutes"), 0, allow_float=True)
        if float(out["skip_wait_max_minutes"]) < float(out["skip_wait_min_minutes"]):
            out["skip_wait_max_minutes"] = out["skip_wait_min_minutes"]
        if "register_skip_db" in raw_cfg:
            out["register_skip_db"] = _parse_auto_delete_bool(raw_cfg.get("register_skip_db"))
        if "ai_ng_check" in raw_cfg:
            out["ai_ng_check"] = _parse_auto_delete_bool(raw_cfg.get("ai_ng_check"))
    return out


def read_ai_ng_words_from_xlsx(filepath):
    wb = _read_wb_readonly_bytes_cli(filepath)
    if wb is None:
        return [dict(it) for it in DEFAULT_AI_NG_WORDS]
    try:
        ws = None
        for sname in wb.sheetnames:
            if _is_ai_ng_words_sheet_name_cli(sname):
                ws = wb[sname]
                break
        if ws is None:
            return [dict(it) for it in DEFAULT_AI_NG_WORDS]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return [dict(it) for it in DEFAULT_AI_NG_WORDS]
        hdr_idx, p_col, en_col, m_col = 0, 0, 1, 2
        for r_i, r_vals in enumerate(rows[:10]):
            strs = [unicodedata.normalize("NFKC", str(c or "")).strip() for c in (r_vals or ())]
            if any("NG語句" in s for s in strs):
                hdr_idx = r_i
                for ci, hs in enumerate(strs):
                    if "NG語句" in hs:
                        p_col = ci
                    elif "有効" in hs or "ON" in hs.upper():
                        en_col = ci
                    elif "メモ" in hs or "備考" in hs:
                        m_col = ci
                break
        items = []
        for r_vals in rows[hdr_idx + 1:]:
            if not r_vals:
                continue
            phrase = str(r_vals[p_col] if p_col < len(r_vals) else "" or "").strip()
            if not phrase or phrase.lower() in ("none", "nan"):
                continue
            en_raw = r_vals[en_col] if en_col < len(r_vals) else "1=ON"
            memo_raw = str(r_vals[m_col] if (m_col < len(r_vals) and r_vals[m_col] is not None) else "").strip()
            items.append({
                "phrase": phrase,
                "enabled": True if en_raw is None or str(en_raw).strip() == "" else _parse_auto_delete_bool(en_raw),
                "memo": memo_raw,
            })
        return items
    except Exception:
        return [dict(it) for it in DEFAULT_AI_NG_WORDS]
    finally:
        try:
            wb.close()
        except Exception:
            pass


def read_detection_settings_from_xlsx(filepath):
    res = dict(DEFAULT_DETECTION_SETTINGS)
    wb = _read_wb_readonly_bytes_cli(filepath)
    if wb is None:
        return res
    try:
        ws = None
        for sname in wb.sheetnames:
            if _is_detection_settings_sheet_name_cli(sname):
                ws = wb[sname]
                break
        if ws is None:
            for sname in wb.sheetnames:
                ws_c = wb[sname]
                for r in ws_c.iter_rows(max_row=15, values_only=True):
                    if r and any("検知対策項目" in str(c or "") or "検知・ログアウト対策設定" in str(c or "") for c in r):
                        ws = ws_c
                        break
                if ws is not None:
                    break
        if ws is None:
            return res
        for r in ws.iter_rows(max_row=40, values_only=True):
            if not r or len(r) < 2:
                continue
            k = _match_detection_key_cli(r[0])
            if k:
                res[k] = _parse_auto_delete_bool(r[1])
        return normalize_detection_settings(res)
    except Exception:
        return res
    finally:
        try:
            wb.close()
        except Exception:
            pass


def read_retry_skip_settings_from_xlsx(filepath):
    res = dict(DEFAULT_RETRY_SKIP_SETTINGS)
    wb = _read_wb_readonly_bytes_cli(filepath)
    if wb is None:
        return res
    try:
        candidate_sheets = []
        for sname in wb.sheetnames:
            if _is_retry_skip_settings_sheet_name_cli(sname):
                candidate_sheets.append(wb[sname])
        if not candidate_sheets:
            for sname in wb.sheetnames:
                if _is_detection_settings_sheet_name_cli(sname):
                    candidate_sheets.append(wb[sname])
        if not candidate_sheets:
            for sname in wb.sheetnames:
                ws_c = wb[sname]
                for r in ws_c.iter_rows(max_row=25, values_only=True):
                    if r and any("スキップ・再試行" in str(c or "") or "生成不可時" in str(c or "") for c in r):
                        candidate_sheets.append(ws_c)
                        break
        for ws in candidate_sheets:
            for r in ws.iter_rows(max_row=60, values_only=True):
                if not r or len(r) < 2:
                    continue
                k = _match_retry_skip_key_cli(r[0])
                if not k:
                    continue
                if k in ("same_ai_retry", "register_skip_db", "ai_ng_check"):
                    res[k] = _parse_auto_delete_bool(r[1])
                elif k == "same_ai_retry_count":
                    res[k] = max(1, int(_parse_auto_delete_num(r[1], 3, allow_float=False)))
                else:
                    res[k] = _parse_auto_delete_num(r[1], 0, allow_float=True)
        return normalize_retry_skip_settings(res)
    except Exception:
        return res
    finally:
        try:
            wb.close()
        except Exception:
            pass


def _check_ai_ng_phrases(text, ng_items):
    txt = str(text or "")
    if not txt or not ng_items:
        return None
    txt_low = unicodedata.normalize("NFKC", txt).lower()
    for it in ng_items:
        if isinstance(it, dict):
            if not _parse_auto_delete_bool(it.get("enabled", True)):
                continue
            phrase = str(it.get("phrase") or "").strip()
        else:
            phrase = str(it or "").strip()
        if not phrase:
            continue
        if unicodedata.normalize("NFKC", phrase).lower() in txt_low:
            return phrase
    return None


def _get_skip_db_path(profile_dir):
    return os.path.join(profile_dir, "skip_history.db")


def _ensure_skip_db_table(conn):
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS skipped_targets (
            target_key TEXT PRIMARY KEY,
            source_type TEXT,
            reason TEXT,
            prompt_preview TEXT,
            skipped_at TEXT
        )
        """
    )


def _build_ai_skip_target_key(prompt_row=None, prompt_text=""):
    if isinstance(prompt_row, dict) and prompt_row.get("id") not in (None, ""):
        rid = str(prompt_row.get("id")).strip()
        p_src = str(prompt_row.get("prompt") or prompt_text or "").strip()
        h = hashlib.sha1(p_src.encode("utf-8", errors="ignore")).hexdigest()[:10]
        return f"ai_row:{rid}:{h}"
    p_src = str(prompt_text or "").strip()
    h = hashlib.sha1(p_src.encode("utf-8", errors="ignore")).hexdigest()[:12]
    return f"ai_cfg:{h}"


def is_target_in_skip_db(profile_dir, target_key):
    if not profile_dir or not target_key:
        return False
    db_p = _get_skip_db_path(profile_dir)
    if not os.path.exists(db_p):
        return False
    try:
        conn = sqlite3.connect(db_p, timeout=5)
        try:
            _ensure_skip_db_table(conn)
            cur = conn.execute("SELECT 1 FROM skipped_targets WHERE target_key = ? LIMIT 1", (target_key,))
            return cur.fetchone() is not None
        finally:
            conn.close()
    except Exception:
        return False


def register_skipped_target_in_db(profile_dir, target_key, source_type="ai", reason="", prompt_preview=""):
    if not profile_dir or not target_key:
        return False
    os.makedirs(profile_dir, exist_ok=True)
    db_p = _get_skip_db_path(profile_dir)
    try:
        conn = sqlite3.connect(db_p, timeout=5)
        try:
            _ensure_skip_db_table(conn)
            now_s = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            conn.execute(
                "INSERT OR REPLACE INTO skipped_targets (target_key, source_type, reason, prompt_preview, skipped_at) VALUES (?, ?, ?, ?, ?)",
                (target_key, source_type, str(reason or "")[:300], str(prompt_preview or "")[:160], now_s),
            )
            conn.commit()
            return True
        finally:
            conn.close()
    except Exception:
        return False


def _is_local_pid_alive_cli(pid):
    try:
        pid = int(pid)
    except Exception:
        return False
    if pid <= 0:
        return False
    if pid == os.getpid():
        return True
    if sys.platform == "win32":
        try:
            import ctypes
            h = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)
            if not h:
                return False
            try:
                exit_code = ctypes.c_ulong()
                ok = ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(exit_code))
                return bool(ok and exit_code.value == 259)
            finally:
                ctypes.windll.kernel32.CloseHandle(h)
        except Exception:
            return True
    try:
        os.kill(pid, 0)
        return True
    except Exception:
        return False


def acquire_concurrent_account_lock(profile_dir, account_name="", concurrent_guard=True, log_func=print):
    if not concurrent_guard or not profile_dir:
        return True, None, ""
    os.makedirs(profile_dir, exist_ok=True)
    host = socket.gethostname()
    pid = os.getpid()
    now_ts = time.time()
    token = f"{host}:{pid}:{int(now_ts * 1000)}"
    lock_file = os.path.join(profile_dir, ".threads_active_lock.json")

    active_chrome = _find_chrome_pids_for_profile(profile_dir, pipe_only=False)
    if active_chrome:
        msg = f"同一PC上でこのアカウント用のChromeが既に稼働中のため同時起動をブロックしました (PID: {active_chrome[:3]})"
        if log_func:
            log_func(f"[WARN] 🛡️ [{account_name}] 【同時稼働ガード】{msg}")
        return False, None, msg

    if os.path.exists(lock_file):
        try:
            with open(lock_file, "r", encoding="utf-8") as lf:
                cur_lock = json.load(lf) or {}
            l_host = str(cur_lock.get("host") or "")
            l_pid = cur_lock.get("pid")
            l_ts = float(cur_lock.get("updated_at") or 0)
            is_stale = (now_ts - l_ts) > 900
            same_proc = (l_host == host and int(l_pid or 0) == pid)
            if not same_proc and not is_stale:
                if l_host != host:
                    msg = f"別PC({l_host})が同じアカウントを共有フォルダ経由で稼働中のため自動ブロックしました（強制ログアウト防止）"
                    if log_func:
                        log_func(f"[WARN] 🛡️ [{account_name}] 【同時稼働ガード】{msg}")
                    return False, None, msg
                elif _is_local_pid_alive_cli(l_pid):
                    msg = f"別プロセス(PID:{l_pid})がこのアカウントを稼働中のため二重起動をブロックしました"
                    if log_func:
                        log_func(f"[WARN] 🛡️ [{account_name}] 【同時稼働ガード】{msg}")
                    return False, None, msg
        except Exception:
            pass

    try:
        with open(lock_file, "w", encoding="utf-8") as lf:
            json.dump({"token": token, "host": host, "pid": pid, "account": account_name, "updated_at": now_ts}, lf, ensure_ascii=False, indent=2)
    except Exception:
        pass
    return True, token, ""


def release_concurrent_account_lock(profile_dir, lock_token=None):
    if not profile_dir:
        return
    lock_file = os.path.join(profile_dir, ".threads_active_lock.json")
    if not os.path.exists(lock_file):
        return
    try:
        if lock_token:
            with open(lock_file, "r", encoding="utf-8") as lf:
                cur = json.load(lf) or {}
            if cur.get("token") != lock_token:
                return
        os.remove(lock_file)
    except Exception:
        pass


def perform_idle_warmup_wait(page, account_name, wait_sec, idle_warmup=True, log_func=print, tick_callback=None):
    total_sec = max(0, int(wait_sec))
    if total_sec == 0:
        return
    can_browse = bool(idle_warmup and total_sec >= 8 and page is not None)
    try:
        if can_browse and page.is_closed():
            can_browse = False
    except Exception:
        can_browse = False
    if can_browse and log_func:
        log_func(f"[{account_name}] 🕵️‍♂️ 【待機中ウォームアップ】{total_sec}秒の待機枠内でタイムラインを自然に閲覧・スクロールします...")
    elapsed = 0
    next_action_at = 2 if can_browse else total_sec + 1
    while elapsed < total_sec:
        if tick_callback:
            try:
                if tick_callback(elapsed) is False:
                    break
            except Exception:
                pass
        if can_browse and elapsed >= next_action_at:
            try:
                if not page.is_closed():
                    delta = random.randint(180, 420) if random.random() < 0.72 else -random.randint(90, 200)
                    page.evaluate(f"window.scrollBy({{ top: {delta}, behavior: 'smooth' }})")
                    page.mouse.move(random.randint(320, 720), random.randint(240, 560))
            except Exception:
                pass
            next_action_at = elapsed + random.randint(4, 7)
        time.sleep(1)
        elapsed += 1
    if can_browse:
        try:
            if not page.is_closed():
                page.evaluate("window.scrollTo({ top: 0, behavior: 'smooth' })")
        except Exception:
            pass


def resolve_effective_delete_spec(posts_file, row_dict=None, source_type="fixed"):
    raw_row_val = ""
    if isinstance(row_dict, dict):
        if source_type == "ai":
            for k in ("delete_after", "削除時間", "自動削除時間", "deleteAfter"):
                v = row_dict.get(k)
                if v is not None and str(v).strip() and str(v).strip().lower() not in ("none", "nan"):
                    raw_row_val = str(v).strip()
                    break
        else:
            raw_row_val = _extract_delete_after_cli(row_dict)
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
    save_pending_deletes(profile_dir, [j for j in jobs if j.get("job_id") != job_id])

def update_pending_delete_job(profile_dir, updated_job):
    jobs = load_pending_deletes(profile_dir)
    save_pending_deletes(profile_dir, [updated_job if j.get("job_id") == updated_job.get("job_id") else j for j in jobs])

def _format_duration_jp(seconds):
    s = max(0, int(round(seconds)))
    h, m, rem_s = s // 3600, (s % 3600) // 60, s % 60
    if h > 0:
        return f"{h}時間{m}分" if m > 0 else f"{h}時間"
    if m > 0:
        return f"{m}分{rem_s}秒" if rem_s > 0 else f"{m}分"
    return f"{rem_s}秒"

def _extract_verification_snippets_cli(text_content):
    snippets = []
    if not text_content:
        return snippets
    for line in str(text_content).split("\n"):
        cleaned = unicodedata.normalize("NFKC", line).strip()
        cleaned = re.sub(r'[\s\u200b-\u200d\ufeff]+', '', cleaned)
        if not cleaned:
            continue
        if cleaned.startswith(("http://", "https://")):
            body_url = re.sub(r'^https?://', '', cleaned)
            if len(body_url) >= 8:
                snippets.append(body_url[:24])
            continue
        snippets.append(cleaned[:22])
    if not snippets:
        compact = re.sub(r'[\s\u200b-\u200d\ufeff]+', '', unicodedata.normalize("NFKC", str(text_content)))
        if compact:
            snippets.append(compact[:20])
    seen = set()
    uniq = []
    for sn in snippets:
        if len(sn) >= 4 and sn not in seen:
            seen.add(sn)
            uniq.append(sn)
    return uniq[:5]

def _extract_delete_after_cli(post_item):
    if not isinstance(post_item, dict):
        return ""
    for k in ["削除時間", "自動削除時間", "自動削除", "削除タイマー", "削除まで", "delete_after", "deleteAfter"]:
        v = post_item.get(k)
        if v is not None and str(v).strip() and str(v).strip().lower() not in ["none", "nan"]:
            return str(v).strip()
    return ""

def delete_threads_post_on_browser(page, context, account_name, job, log_func=print):
    handle = str(job.get("profile_handle") or account_name or "").strip().lstrip("@")
    post_url = str(job.get("post_url") or "").strip()
    post_code = str(job.get("post_code") or "").strip()
    snippets = _extract_verification_snippets_cli(job.get("text_content") or "")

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
        log_func(f"[{account_name}] 🗑️ 削除対象ページを開きます: {t_url}")
        try:
            page.goto(t_url, wait_until="domcontentloaded", timeout=30000)
            time.sleep(2.5)
        except Exception:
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
                        return root.querySelectorAll('a[href*="/post/"]').length > 0;
                    }""")
                    if has_feed:
                        break
                except Exception:
                    pass
                time.sleep(0.5)

        def _find_more_btn_box_cli():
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
                    let bestCodeBtn = null, minCodeLen = 9999999;
                    for (const b of btns) {
                        let cur = b.parentElement;
                        for (let depth = 0; depth < 8 && cur && cur !== root; depth++) {
                            if (cur.querySelector && cur.querySelector(`a[href*="/post/${postCode}"]`)) {
                                const cLen = (cur.innerText || '').length;
                                if (cLen < minCodeLen) { minCodeLen = cLen; bestCodeBtn = b; }
                                break;
                            }
                            cur = cur.parentElement;
                        }
                    }
                    targetBtn = bestCodeBtn;
                }
                if (!targetBtn && snippets && snippets.length > 0) {
                    let bestBtn = null, smallestLen = 9999999;
                    for (const b of btns) {
                        let cur = b.parentElement;
                        for (let depth = 0; depth < 8 && cur && cur !== root; depth++) {
                            const cNorm = norm(cur.innerText || '');
                            if (snippets.some(sn => sn && cNorm.includes(sn))) {
                                if (cNorm.length < smallestLen) { smallestLen = cNorm.length; bestBtn = b; }
                                break;
                            }
                            cur = cur.parentElement;
                        }
                    }
                    targetBtn = bestBtn;
                }
                if (!targetBtn && isPermalink) targetBtn = btns[0];
                if (!targetBtn) return null;
                targetBtn.scrollIntoView({ block: 'center', behavior: 'instant' });
                const rect = targetBtn.getBoundingClientRect();
                return { x: rect.left + rect.width / 2, y: rect.top + rect.height / 2 };
            }""", {"snippets": snippets, "isPermalink": is_permalink, "postCode": post_code})

        found_box = None
        more_clicked = False
        for scroll_try in range(2 if is_permalink else 8):
            try:
                found_box = _find_more_btn_box_cli()
                if found_box:
                    time.sleep(0.2)
                    found_box_after = _find_more_btn_box_cli() or found_box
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
                        refreshed = _find_more_btn_box_cli() or found_box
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

        for _ in range(14):
            time.sleep(0.5)
            try:
                if page.evaluate("() => { const t = document.body.innerText || ''; return t.includes('削除しました') || t.includes('投稿を削除しました') || t.includes('Post deleted') || t.includes('Deleted'); }"):
                    return True, "deleted"
            except Exception:
                pass
            if is_permalink and "/post/" not in (page.url or ""):
                return True, "deleted"

        return True, "delete_confirmed"

    return False, "対象投稿が画面上に見つかりませんでした"

def _cli_process_due_deletes(page, context, account_name, prof_dir, log_func, restore_home=False):
    if time.time() < float(_CLI_DELETE_COOLDOWN.get(prof_dir) or 0):
        return 0
    due_jobs = get_due_pending_deletes(prof_dir)
    if not due_jobs:
        return 0
    pf_ref = ""
    for jb in due_jobs:
        if jb.get("posts_file") and os.path.exists(jb["posts_file"]):
            pf_ref = jb["posts_file"]
            break
    auto_del_cfg = read_auto_delete_settings_from_xlsx(pf_ref) if pf_ref else DEFAULT_AUTO_DELETE_RULES
    done_by_type = {"fixed": 0, "ai": 0}
    deferred_by_cap = 0
    done_cnt = 0
    for job in due_jobs:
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
        log_func(f"[INFO] 🗑️ [{account_name}] Post #{pid} の削除予定時刻に到達したため削除を実行します... (投稿時間: {posted_at_disp} / 削除予定時間: {planned_del_disp})")
        ok_del, detail = delete_threads_post_on_browser(page, context, account_name, job, log_func=log_func)
        if ok_del:
            now_del_dt = datetime.now()
            del_ts = now_del_dt.strftime("%H:%M:%S")
            del_full_ts = now_del_dt.strftime("%Y-%m-%d %H:%M:%S")
            if job.get("posts_file") and job.get("row_idx"):
                mark_post_deleted_in_excel(job["posts_file"], int(job["row_idx"]), deleted_time_str=del_ts, sheet_name=job.get("sheet_name") or None)
            remove_pending_delete_job(prof_dir, job["job_id"])
            log_func(f"[SUCCESS] 🗑️ [{account_name}] Post #{pid} を自動削除しました！ (投稿時間: {posted_at_disp} / 削除時間: {del_full_ts} / {detail})")
            done_cnt += 1
            done_by_type[src_type] = done_by_type.get(src_type, 0) + 1
        else:
            if str(detail).startswith("checkpoint:"):
                log_func(f"[WARN] 🚨 [{account_name}] 自動削除中に本人確認画面を検知したため停止します ({detail})。")
                return -1
            attempts = int(job.get("attempts") or 0) + 1
            if attempts >= 3:
                remove_pending_delete_job(prof_dir, job["job_id"])
                log_func(f"[WARN] ⚠️ [{account_name}] Post #{pid} の自動削除を3回試行しましたが失敗したため予約解除しました ({detail})。")
            else:
                job["attempts"] = attempts
                job["delete_at_ts"] = time.time() + 180
                update_pending_delete_job(prof_dir, job)
                log_func(f"[WARN] ⏳ [{account_name}] Post #{pid} の自動削除を3分後に再試行します ({attempts}/3): {detail}")
    if deferred_by_cap > 0:
        _CLI_DELETE_COOLDOWN[prof_dir] = time.time() + 60
        log_func(f"[INFO] ⏸️ [{account_name}] 1回の最大削除件数上限に達したため、残り {deferred_by_cap} 件の削除は60秒後以降に繰り越します。")
    else:
        _CLI_DELETE_COOLDOWN[prof_dir] = 0
    if restore_home:
        try:
            page.goto("https://www.threads.net/", timeout=30000, wait_until="domcontentloaded")
            time.sleep(1.5)
        except Exception:
            pass
    return done_cnt

def resolve_image_path(raw_path, post_text="", account_name=""):
    search_dirs = []
    clean_acc = sanitize_account_folder_name(account_name)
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
    if raw_path and str(raw_path).strip().lower() not in ["", "nan", "none"]:
        cleaned = str(raw_path).strip()
        if os.path.isabs(cleaned) and os.path.exists(cleaned):
            return cleaned
        for d in search_dirs:
            cand = os.path.join(d, cleaned)
            if os.path.exists(cand):
                return os.path.abspath(cand)
            cand_base = os.path.join(d, os.path.basename(cleaned))
            if os.path.exists(cand_base):
                return os.path.abspath(cand_base)

    if post_text:
        matches = re.findall(r'([a-zA-Z0-9_-./\:]+.(?:png|jpg|jpeg|webp|gif))', str(post_text), re.IGNORECASE)
        for m in matches:
            m_clean = m.strip()
            for d in search_dirs:
                cand = os.path.join(d, m_clean)
                if os.path.exists(cand):
                    return os.path.abspath(cand)
                cand_base = os.path.join(d, os.path.basename(m_clean))
                if os.path.exists(cand_base):
                    return os.path.abspath(cand_base)
    return ""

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
    return re.sub(r'\bto\b', '-', s, flags=re.IGNORECASE)

def _parse_clock_token_to_min(tok, bound_kind=None):
    s = _normalize_time_text(tok).replace("翌", "").replace("午前", "").strip()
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
        m = int(m_jp.group(2)) if m_jp.group(2) is not None else (59 if bound_kind == "single_end" else 0)
        if is_pm and h < 12:
            h += 12
        if 0 <= h <= 24 and 0 <= m <= 59 and not (h == 24 and m > 0):
            return h * 60 + m
        return None
    m_col = re.fullmatch(r'(\d{1,2}):(\d{1,2})(?::\d{1,2})?', s)
    if m_col:
        h, m = int(m_col.group(1)), int(m_col.group(2))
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
            return 1440 if h == 24 else h * 60 + (59 if bound_kind == "single_end" else 0)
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
                    if (s_min < e_min and s_min <= cur_min <= e_min) or (s_min > e_min and (cur_min >= s_min or cur_min <= e_min)):
                        return True
                else:
                    s_h, e_h, cur_h = s_min // 60, e_min // 60, cur_min // 60
                    if (s_h < e_h and s_h <= cur_h < e_h) or (s_h > e_h and (cur_h >= s_h or cur_h < e_h)) or s_h == e_h:
                        return True
        else:
            s_min = _parse_clock_token_to_min(part, bound_kind="single_start")
            e_min = _parse_clock_token_to_min(part, bound_kind="single_end")
            if s_min is not None and e_min is not None:
                if has_exact_min and s_min <= cur_min <= e_min:
                    return True
                if not has_exact_min and (s_min // 60) == (cur_min // 60):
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
    if now_dt is None:
        now_dt = datetime.now()
    if weekday_str is None:
        return True
    raw = unicodedata.normalize("NFKC", str(weekday_str)).strip()
    norm_all = raw.lower().replace(" ", "").replace("　", "")
    if not norm_all or norm_all in ["nan", "none", "毎日", "全日", "すべて", "全て", "全曜日", "all", "everyday", "指定なし"]:
        return True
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
        if tl and all(ch in "月火水木金土日" for ch in tl):
            for ch in tl:
                allowed_days.add(_WEEKDAY_TOKEN_MAP[ch])
    if not allowed_days:
        return True
    return now_dt.weekday() in allowed_days

def update_account_sessionid(filepath, account_name, new_sessionid):
    try:
        if not filepath or not os.path.exists(filepath):
            return False
        wb = openpyxl.load_workbook(filepath)
        ws = None
        for s in wb.sheetnames:
            if "アカウント" in s:
                ws = wb[s]
                break
        if not ws:
            ws = wb.active
        id_col = None
        token_col = None
        header_row_idx = 1
        for r_num, row_cells in enumerate(ws.iter_rows(max_row=5), start=1):
            vals = [str(cell.value).strip() if cell.value is not None else "" for cell in row_cells]
            for idx, v in enumerate(vals, start=1):
                if v in ["アカウントID", "アカウント名", "アカウント", "ID"]:
                    id_col = idx
                elif v in ["auth_token", "Authトークン_sessionid", "sessionid", "Authトークン", "セッションID", "セッションid"]:
                    token_col = idx
            if id_col and token_col:
                header_row_idx = r_num
                break
        if not token_col:
            wb.close()
            return False
        target_row = None
        norm_acc = str(account_name or "").strip().lstrip("@").lower()
        data_rows = []
        for r_num in range(header_row_idx + 1, ws.max_row + 1):
            cell_val = ws.cell(row=r_num, column=id_col if id_col else 1).value
            c_str = str(cell_val or "").strip()
            if c_str:
                data_rows.append(r_num)
            if c_str and c_str.lstrip("@").lower() == norm_acc:
                target_row = r_num
                break
        if not target_row and ws.max_row == header_row_idx + 1 and (not norm_acc or len(data_rows) == 0):
            target_row = header_row_idx + 1
        if target_row:
            ws.cell(row=target_row, column=token_col, value=new_sessionid)
            wb.save(filepath)
            wb.close()
            return True
        wb.close()
    except Exception as e:
        print(f"[WARN] sessionid 更新エラー: {e}")
    return False

def _get_current_machine_id():
    raw = "|".join([
        platform.node() or os.environ.get("COMPUTERNAME", ""),
        os.environ.get("USERNAME", "") or os.environ.get("USER", ""),
        platform.machine() or "",
        sys.platform or "",
    ])
    return hashlib.sha256(raw.encode("utf-8", errors="ignore")).hexdigest()[:16]

def extract_proxy_from_account(account_rec):
    if not isinstance(account_rec, dict):
        return ""
    for k in ["プロキシ", "proxy", "Proxy", "PROXY", "プロキシ設定"]:
        val = str(account_rec.get(k) or "").strip()
        if val and val.lower() not in ["nan", "none", "-", "なし"] and not val.startswith(("(", "（", "※")):
            return val
    return ""

def parse_playwright_proxy(raw_proxy):
    s = str(raw_proxy or "").strip()
    if not s or s.lower() in ["nan", "none", "-", "なし"]:
        return None
    if not re.match(r'^(?:https?|socks5?)://', s, re.IGNORECASE):
        m_colon = re.fullmatch(r'([^:@/\s]+):(\d{2,5}):([^:@\s]+):([^@\s]+)', s)
        if m_colon:
            host, port, user, pw = m_colon.groups()
            return {"server": f"http://{host}:{port}", "username": user, "password": pw}
        m_at = re.fullmatch(r'([^:@\s]+):([^@\s]+)@([^:@/\s]+):(\d{2,5})', s)
        if m_at:
            user, pw, host, port = m_at.groups()
            return {"server": f"http://{host}:{port}", "username": user, "password": pw}
        s = "http://" + s
    try:
        u = urllib.parse.urlparse(s)
        if not u.hostname:
            return None
        scheme = (u.scheme or "http").lower()
        port_part = f":{u.port}" if u.port else ""
        cfg = {"server": f"{scheme}://{u.hostname}{port_part}"}
        if u.username is not None:
            cfg["username"] = urllib.parse.unquote(u.username)
        if u.password is not None:
            cfg["password"] = urllib.parse.unquote(u.password)
        return cfg
    except Exception:
        return None

def _extract_preferred_sessionid(cookies):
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
    if not context:
        return False
    try:
        all_cks = context.cookies(["https://www.threads.com", "https://www.threads.net", "https://www.instagram.com"])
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
    target_names = {"sessionid", "ds_user_id", "rur", "csrftoken"}
    target_domains = domains or ["threads.net", "threads.com", "instagram.com"]
    try:
        cur = context.cookies()
        kept = []
        removed = 0
        now_ts = time.time()
        for c in cur:
            dom = str(c.get("domain") or "").lower().lstrip(".")
            name = str(c.get("name") or "")
            is_meta = any(td in dom for td in target_domains)
            if is_meta and name in target_names:
                removed += 1
                continue
            c_exp = c.get("expires")
            if isinstance(c_exp, (int, float)) and c_exp != -1 and c_exp < now_ts:
                continue
            kept.append(c)
        context.clear_cookies()
        if kept:
            try:
                context.add_cookies(kept)
            except Exception:
                for kc in kept:
                    try:
                        context.add_cookies([kc])
                    except Exception:
                        pass
        if log_func and removed:
            log_func(f"[INFO] 🧹 端末保護Cookie(datr/mid/ig_did)を維持しつつ、認証Cookieのみ {removed} 件リセットしました。")
    except Exception:
        try:
            for d_target in target_domains:
                context.clear_cookies(domain=d_target)
        except Exception:
            pass

def detect_phone_checkpoint_screen(page):
    try:
        cur_u = (page.url or "").lower()
    except Exception:
        cur_u = ""
    if any(k in cur_u for k in [
        "/challenge/", "/checkpoint/", "auth_platform", "two_step_verification",
        "/accounts/suspended", "add_phone", "phone_number"
    ]):
        return True, f"URL検知: {cur_u[:120]}"
    try:
        for inp_sel in ['input[name="phone_number"]', 'input[type="tel"]', 'input[name="security_code"]', 'input[name="verificationCode"]']:
            try:
                if page.locator(inp_sel).first.is_visible(timeout=200):
                    return True, f"入力欄検知: {inp_sel}"
            except Exception:
                pass
        body_txt = ""
        try:
            body_txt = (page.inner_text("body") or "")[:3000]
        except Exception:
            try:
                body_txt = (page.content() or "")[:4000]
            except Exception:
                body_txt = ""
        low = body_txt.lower()
        for kw in [
            "電話番号を入力", "携帯電話番号を入力", "電話番号を確認", "本人確認が必要",
            "不審なログイン", "コードを入力", "認証コードを入力", "アカウントが一時的にロック",
            "enter your mobile number", "confirm your phone", "confirm your info",
            "check your notifications", "suspicious login", "we detected unusual"
        ]:
            if kw in low or kw in body_txt:
                return True, f"画面文言検知: {kw}"
    except Exception:
        pass
    return False, ""

def detect_and_mark_host_migration(profile_dir, account_name="", log_func=None):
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
            for stale_rel in ["Default/Cookies", "Default/Cookies-journal", "Default/Network/Cookies", "Default/Network/Cookies-journal"]:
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
                log_func(f"[WARN] 🌐 [{account_name}] 別PC/VPS起動を検知したためDPAPI再バインド＆移行保護を有効化します。")
    fp["last_host_id"] = cur_host
    try:
        with open(fp_path, "w", encoding="utf-8") as f:
            json.dump(fp, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    return host_changed

def restore_portable_session_if_needed(context, profile_dir, account_name, log_func=print):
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
        with open(portable_file, "r", encoding="utf-8") as f:
            data = json.load(f)
        cookies_to_add = data.get("cookies", []) if isinstance(data, dict) else (data if isinstance(data, list) else [])
        cur_cookies = context.cookies(["https://www.threads.com", "https://www.threads.net", "https://www.instagram.com"])
        cur_names = {c.get("name") for c in cur_cookies if c.get("value")}
        has_session = any(c.get("name") == "sessionid" and len(str(c.get("value") or "").strip()) > 15 for c in cur_cookies)
        missing_device_cookies = any(dn not in cur_names for dn in ("datr", "mid", "ig_did"))
        canonical_auth_domains = {".threads.net", ".threads.com", ".instagram.com"}
        if cookies_to_add and (force_rebind or not has_session or missing_device_cookies):
            skip_live_auth = has_session and not force_rebind
            valid_cks = []
            for c in cookies_to_add:
                if not isinstance(c, dict) or not c.get("name") or not c.get("value"):
                    continue
                cname = c.get("name")
                cdom = str(c.get("domain") or "").strip().lower()
                if skip_live_auth and cname in ("sessionid", "ds_user_id", "rur"):
                    continue
                if cname in ("sessionid", "ds_user_id") and cdom not in canonical_auth_domains:
                    continue
                c_copy = dict(c)
                if "sameSite" in c_copy and c_copy["sameSite"] not in ["Strict", "Lax", "None"]:
                    c_copy["sameSite"] = "Lax"
                valid_cks.append(c_copy)
            if valid_cks:
                try:
                    context.add_cookies(valid_cks)
                except Exception:
                    for c_item in valid_cks:
                        try:
                            context.add_cookies([c_item])
                        except Exception:
                            pass
                if log_func:
                    log_func(f"[INFO] ♻️ [{account_name}] portable_session.json から全 {len(valid_cks)} 件の正規Cookieを復元・再バインドしました。")
        _prune_duplicate_auth_host_cookies(context, log_func=log_func)
        if force_rebind and os.path.exists(rebind_marker):
            try:
                os.remove(rebind_marker)
            except Exception:
                pass
        return True
    except Exception:
        return False

def save_portable_session_file(context, profile_dir, account_name="", log_func=print):
    if not profile_dir:
        return False
    try:
        for pg in getattr(context, "pages", []):
            try:
                if not pg.is_closed():
                    pg_u = (pg.url or "").lower()
                    if any(k in pg_u for k in ["/challenge/", "/checkpoint/", "auth_platform", "two_step_verification", "/accounts/suspended"]):
                        return False
            except Exception:
                pass
        _prune_duplicate_auth_host_cookies(context, log_func=None)
        all_cks = context.cookies(["https://www.threads.com", "https://www.threads.net", "https://www.instagram.com"])
        has_sess = any(c.get("name") == "sessionid" and len(str(c.get("value") or "")) > 15 for c in all_cks)
        if not has_sess:
            return False
        os.makedirs(profile_dir, exist_ok=True)
        context.storage_state(path=os.path.join(profile_dir, "portable_session.json"))
        with open(os.path.join(profile_dir, "cookies.json"), "w", encoding="utf-8") as cf:
            json.dump(all_cks, cf, ensure_ascii=False, indent=2)
        return True
    except Exception:
        return False

def safe_launch_persistent_context(p, profile_dir, headless=False, log_func=print, proxy_str="", stealth_enabled=True):
    os.makedirs(profile_dir, exist_ok=True)
    _cleanup_profile_locks(profile_dir)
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
    detect_and_mark_host_migration(profile_dir, account_name=os.path.basename(profile_dir), log_func=log_func)
    fp_path = os.path.join(profile_dir, "fingerprint.json")
    fp = {}
    if os.path.exists(fp_path):
        try:
            with open(fp_path, "r", encoding="utf-8") as f:
                fp = json.load(f) or {}
        except Exception:
            fp = {}
    proxy_cfg = parse_playwright_proxy(proxy_str)
    if proxy_cfg and log_func:
        log_func(f"[INFO] 🌐 [{os.path.basename(profile_dir)}] 専用プロキシ経由で接続: {proxy_cfg['server']}")
    base_args = [
        "--lang=ja-JP",
        "--disable-dev-shm-usage",
        "--test-type",
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-session-crashed-bubble",
        "--hide-crash-restore-bubble",
    ]
    if stealth_enabled:
        base_args.extend([
            "--enforce-webrtc-ip-permission-check",
            "--webrtc-ip-handling-policy=disable_non_proxied_udp",
        ])
    launch_kwargs = dict(
        user_data_dir=profile_dir,
        headless=headless,
        channel="chrome",
        locale=fp.get("locale", "ja-JP"),
        args=base_args,
    )
    if stealth_enabled:
        launch_kwargs["timezone_id"] = fp.get("timezone_id", "Asia/Tokyo")
        launch_kwargs["viewport"] = fp.get("viewport", {"width": 1280, "height": 850})
        launch_kwargs["ignore_default_args"] = ["--enable-automation"]
    if proxy_cfg:
        launch_kwargs["proxy"] = proxy_cfg
    for attempt in range(1, 5):
        try:
            try:
                context = p.chromium.launch_persistent_context(**launch_kwargs)
            except Exception as chrome_err:
                if "Executable doesn't exist" in str(chrome_err) or "Failed to launch chrome" in str(chrome_err):
                    if log_func:
                        log_func(f"[WARN] Chrome起動失敗のため内蔵Chromiumで起動します: {chrome_err}")
                    fallback_kwargs = {k: v for k, v in launch_kwargs.items() if k != "channel"}
                    context = p.chromium.launch_persistent_context(**fallback_kwargs)
                else:
                    raise
            if stealth_enabled:
                try:
                    context.add_init_script("Object.defineProperty(navigator, 'webdriver', { get: () => undefined });")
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
                        log_func(f"[WARN] [{os.path.basename(profile_dir)}] 残留Chromeプロセス ({len(zombie_pids)}件) をクリーンアップして再起動します... ({attempt}/3)")
                    _terminate_chrome_pids(zombie_pids, wait_sec=2.0)
                else:
                    if log_func:
                        log_func(f"[WARN] [{os.path.basename(profile_dir)}] Chromeロック残骸または手動Chromeとの競合を検知しました（開いている場合は閉じてください）。再試行します... ({attempt}/3)")
                    time.sleep(1.8 + attempt * 0.5)
                _cleanup_profile_locks(profile_dir)
                continue
            raise

def inject_session_cookies(context, raw_token, account_name, log_func=print):
    token = str(raw_token or "").strip()
    if not token or token.lower() in ["nan", "none"] or token.startswith("ここに"):
        return False
    if token.startswith("sessionid="):
        token = token[len("sessionid="):].strip()
    token = token.strip("\"\x27 ;\t\r\n")
    if not token:
        return False
    canonical_domains = [".threads.net", ".threads.com", ".instagram.com"]
    try:
        cur_cks = context.cookies(["https://www.threads.com", "https://www.threads.net", "https://www.instagram.com"])
        live_canon = _extract_preferred_sessionid(cur_cks)
        if live_canon and len(live_canon) > 15:
            present_canon = {
                str(c.get("domain") or "").strip().lower()
                for c in cur_cks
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
    cookie_expires = int(time.time()) + 31536000
    cookies_by_domain = []
    for domain in canonical_domains:
        cookies_by_domain.append({
            "name": "sessionid",
            "value": decoded_token,
            "domain": domain,
            "path": "/",
            "httpOnly": True,
            "secure": True,
            "sameSite": "Lax",
            "expires": cookie_expires,
        })
        if ds_user_id:
            cookies_by_domain.append({
                "name": "ds_user_id",
                "value": str(ds_user_id),
                "domain": domain,
                "path": "/",
                "httpOnly": False,
                "secure": True,
                "sameSite": "Lax",
                "expires": cookie_expires,
            })
    try:
        context.add_cookies(cookies_by_domain)
    except Exception:
        pass
    _prune_duplicate_auth_host_cookies(context, log_func=log_func)
    log_func(f"[SUCCESS] [{account_name}] エクセルの sessionid を親ドメインへ安全に注入しました（正規デバイスCookie保護・重複回避）。")
    return True

def detect_threads_logged_in(page):
    cur_u = (page.url or "").lower()
    if "/login" in cur_u or "about:blank" in cur_u:
        return False, "ログイン画面表示中"

    try:
        content = page.content()
        if any(w in content for w in ["Instagramアカウントでログイン", "Log in with Instagram", "パスワードを忘れた場合"]):
            return False, "ログイン画面表示中"

        if '"viewer":{' in content and ('"username":"' in content or '"id":"' in content):
            if '"viewer":null' not in content:
                import re
                m_user = re.search(r'"viewer":\{[^}]*"username":"([^"]+)"', content)
                user_found = m_user.group(1) if m_user else ""
                return True, f"セッション認証済み (ユーザー: @{user_found or '確認済'})"
    except Exception:
        pass

    success_selectors = [
        'svg[aria-label="新しい投稿"]',
        'svg[aria-label="New post"]',
        'svg[aria-label="投稿を作成"]',
        'svg[aria-label="Create"]',
        'svg[aria-label="作成"]',
        'div[role="button"]:has-text("投稿")',
        'div[role="button"]:has-text("Post")',
        'a[href*="/@"]',
        'svg[aria-label="プロフィール"]',
        'svg[aria-label="ホーム"]',
        'div[role="textbox"]'
    ]
    for sel in success_selectors:
        try:
            if page.locator(sel).first.is_visible(timeout=500):
                return True, f"ログイン済み要素 ({sel}) を検出"
        except Exception:
            pass

    unauth_selectors = [
        'span:has-text("Instagramでログイン")',
        'div[role="button"]:has-text("Instagramでログイン")',
        'button:has-text("Instagramでログイン")',
        'h1:has-text("Threadsでもっと発信しよう")',
        'h2:has-text("Threadsでもっと発信しよう")',
        'div:has-text("Threadsでもっと発信しよう")',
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
        _prune_duplicate_auth_host_cookies(context, log_func=None)
        cookies = context.cookies(["https://www.threads.com", "https://www.threads.net", "https://www.instagram.com"])
        new_sessionid = _extract_preferred_sessionid(cookies)
        if new_sessionid:
            ok = update_account_sessionid(filepath, account_name, new_sessionid)
            if ok:
                log_func(f"[INFO] [{account_name}] セッション状態を「{os.path.basename(filepath)}」と自動同期しました。")
            return new_sessionid
    except Exception as e:
        log_func(f"[WARN] sessionid 自動保存エラー: {e}")
    return ""

def find_login_form_inputs(page, timeout_sec=8):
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
        for p_sel in p_selectors:
            try:
                loc = page.locator(p_sel).first
                if loc.is_visible(timeout=200):
                    pass_loc = loc
                    break
            except Exception:
                pass

        for u_sel in u_selectors:
            try:
                loc = page.locator(u_sel).first
                if loc.is_visible(timeout=200):
                    user_loc = loc
                    break
            except Exception:
                pass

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

        if "about:blank" in cur_u or ("threads.net" not in cur_u and "instagram.com" not in cur_u):
            log_func(f"[INFO] 🌐 [{account_name}] Threads公式ログイン画面 (https://www.threads.net/login) へアクセスします...")
            try:
                page.goto("https://www.threads.net/login", timeout=35000, wait_until="domcontentloaded")
                time.sleep(2.5)
            except Exception as e_goto:
                log_func(f"[WARN] [{account_name}] ログイン画面アクセス警告: {e_goto}")

        user_loc, pass_loc = find_login_form_inputs(page, timeout_sec=10)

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

        log_func(f"[INFO] ⏳ [{account_name}] Instagramの認証処理・通信ラグを待機しています（最大60秒）...")
        instagram_logged_in = False
        recaptcha_announced = False
        
        for wait_i in range(1, 61):
            time.sleep(1.0)
            cur_u = (page.url or "").lower()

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

            is_cp_pre, cp_why_pre = detect_phone_checkpoint_screen(page)
            if is_cp_pre:
                log_func(f"[WARN] 🚨 [{account_name}] 電話番号/本人確認画面を検知したためID/PWログインを即時中断します（{cp_why_pre}）。")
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
                continue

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

            try:
                all_cookies = context.cookies()
                has_sess = any(c.get("name") == "sessionid" and len(str(c.get("value") or "")) > 15 for c in all_cookies)
                if has_sess and not any(k in cur_u for k in ["/login", "recaptcha", "auth_platform", "challenge", "checkpoint"]):
                    log_func(f"[SUCCESS] 🔑 [{account_name}] Instagram正規セッションCookie (sessionid) の生成を確認しました！")
                    instagram_logged_in = True
                    break
            except Exception:
                pass

            if "threads.net" in cur_u and "/login" not in cur_u:
                is_ok, _ = detect_threads_logged_in(page)
                if is_ok:
                    instagram_logged_in = True
                    break

            if "instagram.com" in cur_u and not any(k in cur_u for k in ["/accounts/login", "recaptcha", "auth_platform", "challenge", "checkpoint", "about:blank"]):
                log_func(f"[SUCCESS] 🚪 [{account_name}] Instagram正規画面へのログイン完了を確認しました (URL: {page.url})。")
                instagram_logged_in = True
                break

            if wait_i % 5 == 0 and not is_recaptcha_or_challenge:
                log_func(f"[INFO] ⏳ [{account_name}] 認証待機中... ({wait_i}/60秒)")

        time.sleep(2.0)

        cur_u = (page.url or "").lower()
        if "threads.net" not in cur_u or "/login" in cur_u:
            log_func(f"[INFO] 🌐 [{account_name}] Instagramログイン完了を確認！Threadsホーム画面へ遷移してセッションを確立します...")
            try:
                page.goto("https://www.threads.net/", timeout=45000, wait_until="domcontentloaded")
                time.sleep(3.5)
            except Exception as e_th:
                log_func(f"[WARN] [{account_name}] Threadsホーム遷移警告: {e_th}")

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

        for _ in range(25):
            is_ok, reason = detect_threads_logged_in(page)
            if is_ok:
                log_func(f"[SUCCESS] 🎉 [{account_name}] 【ID/PW完全自動ログイン大成功！】正規プロファイルを確立しました！（{reason}）")
                p_dir = os.path.join(BASE_DIR, f"chrome_profiles/{account_name}")
                save_portable_session_file(context, p_dir, account_name, log_func)
                return True
            time.sleep(1.0)

        final_u = (page.url or "").lower()
        if ("threads.net" in final_u or "threads.com" in final_u) and not any(k in final_u for k in ["/login", "recaptcha", "auth_platform", "challenge"]):
            log_func(f"[SUCCESS] 🎉 [{account_name}] Threadsホーム画面への到達を確認し、認証成功と判定しました！")
            _pf_ok = sanitize_account_folder_name(account_name)
            if _pf_ok == AI_WINDOW_PROFILE_NAME:
                _pf_ok = f"account_{_pf_ok}"
            p_dir = os.path.join(BASE_DIR, f"chrome_profiles/{_pf_ok}")
            save_portable_session_file(context, p_dir, account_name, log_func)
            return True

        log_func(f"[WARN] ❌ [{account_name}] ログイン後の認証確認が完了しませんでした (URL: {page.url})。")
        return False
    except Exception as e:
        log_func(f"[ERROR] [{account_name}] ID/PW自動ログイン例外: {e}")
        return False


def _cli_profile_dir_for(account_name):
    pf = sanitize_account_folder_name(account_name) or str(account_name or "").lstrip("@").strip()
    if pf == AI_WINDOW_PROFILE_NAME:
        pf = f"account_{pf}"
    return os.path.join(BASE_DIR, f"chrome_profiles/{pf}")


def ensure_authenticated_session(page, context, account, filepath, log_func=print, wait_timeout_sec=30, acc_state=None):
    account_name = str(account.get("アカウントID") or account.get("アカウント名") or account.get("アカウント") or account if isinstance(account, dict) else account).strip().lstrip("@")
    password = ""
    if isinstance(account, dict):
        password = str(account.get("パスワード") or account.get("password") or account.get("PW") or account.get("Pass") or account.get("暗証番号") or "").strip()
    
    if not password and filepath and os.path.exists(filepath):
        try:
            recs = read_excel_records(filepath)
            for r in recs:
                rid = str(r.get("アカウントID") or r.get("アカウント名") or "").strip().lstrip("@")
                if rid.lower() == account_name.lower() or not account_name:
                    pw_cand = str(r.get("パスワード") or r.get("password") or r.get("PW") or r.get("Pass") or r.get("暗証番号") or "").strip()
                    if pw_cand:
                        password = pw_cand
                        break
            if not password and recs and len(recs) == 1:
                password = str(recs[0].get("パスワード") or recs[0].get("password") or "").strip()
        except Exception:
            pass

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
                if len(r) >= 2 and r[1] is not None and str(r[1]).strip():
                    c0 = str(r[0] or "").strip().lstrip("@")
                    c1 = str(r[1] or "").strip()
                    if not account_name or c0.lower() == account_name.lower():
                        password = c1
                        break
            wb_tmp.close()
        except Exception:
            pass

    time.sleep(1.5)
    is_cp, cp_why = detect_phone_checkpoint_screen(page)
    if is_cp:
        log_func(f"[WARN] 🚨 [{account_name}] 携帯電話番号（SMS）認証画面を検知しました（{cp_why}）。")
        return False

    # 既にログイン成功しているか判定
    is_ok, reason = detect_threads_logged_in(page)
    if is_ok:
        log_func(f"[SUCCESS] [{account_name}] Chromeプロファイルのセッションで自動ログイン確認完了！（{reason}）")
        p_dir = _cli_profile_dir_for(account_name)
        save_portable_session_file(context, p_dir, account_name, log_func)
        save_context_cookies_to_excel(context, filepath, account_name, log_func=log_func)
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

    is_ok, reason = detect_threads_logged_in(page)
    if is_ok:
        log_func(f"[SUCCESS] 🎉 [{account_name}] ワンクリック連携により自動ログイン復帰しました！（{reason}）")
        p_dir = _cli_profile_dir_for(account_name)
        save_portable_session_file(context, p_dir, account_name, log_func)
        save_context_cookies_to_excel(context, filepath, account_name, log_func=log_func)
        if acc_state:
            acc_state["login_cooldown_until"] = 0
            acc_state["login_cooldown_started"] = False
            acc_state["pure_profile_mode"] = True
        return True

    # 2. セッションIDが入っていない場合、またはセッションIDでログインできない場合 ➔ 入力されているID/PWで即座に自動ログインを実行！
    if password:
        session_token_present = False
        if isinstance(account, dict):
            session_token_present = bool(str(account.get("auth_token") or account.get("sessionid") or "").strip())
        
        log_func("=" * 60)
        if not session_token_present:
            log_func(f"[INFO] 🔐 [{account_name}] セッションID未設定を検知。Excelに入力されている【ID/パスワード】で自動ログインを実行します！")
        else:
            log_func(f"[INFO] 🔐 [{account_name}] セッションID失効または無効を検知。Excelに入力されている【ID/パスワード】で自動復帰ログインを実行します！")
        log_func("=" * 60)

        # 端末識別Cookie(datr/mid/ig_did)は維持したまま、壊れた認証Cookieのみリセット
        clear_auth_cookies_preserve_device(context, log_func=log_func)
        time.sleep(0.5)

        ok = execute_id_pw_login(page, context, account_name, password, log_func=log_func)
        if ok:
            p_dir = _cli_profile_dir_for(account_name)
            save_portable_session_file(context, p_dir, account_name, log_func)
            if acc_state is not None:
                acc_state["login_cooldown_until"] = 0
                acc_state["login_cooldown_started"] = False
                acc_state["pure_profile_mode"] = True
            # 新しいセッションIDをアカウント情報.xlsxに同期
            save_context_cookies_to_excel(context, filepath, account_name, log_func=log_func)
            return True
        else:
            is_cp_end, _ = detect_phone_checkpoint_screen(page)
            if is_cp_end and acc_state is not None:
                acc_state["checkpoint_paused"] = True
            log_func(f"[WARN] ❌ [{account_name}] ID/PW自動ログインに失敗しました。電話番号ロック画面やパスワードをご確認ください。")
            return False
    else:
        log_func(f"[WARN] [{account_name}] セッションIDが未設定または無効で、パスワードも「アカウント情報.xlsx」に未記入のため、ログインを実行できません。Excelの「パスワード」列にご記入ください。")
        return False

def parse_topic_candidates(raw_val):
    if not raw_val:
        return []
    tokens = re.split(r'[,，、/|\n]+', str(raw_val))
    cleaned = []
    for tok in tokens:
        clean = tok.strip().lstrip('#').strip()
        if clean and clean.lower() not in ["none", "nan"]:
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


def set_topic_in_threads_composer(page, dialog, topic_name, body_textbox=None, log_func=None):
    """Threads新規投稿モーダル内でアカウント名右側の『コミュニティまたはトピック』を設定"""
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

    tb_top_y = None
    try:
        tb_ref = body_textbox if body_textbox else search_root.locator('div[role="textbox"], div[contenteditable="true"]').last
        if tb_ref and tb_ref.is_visible():
            tb_box = tb_ref.bounding_box()
            if tb_box:
                tb_top_y = tb_box['y']
    except Exception:
        tb_top_y = None

    def _find_topic_option_point():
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
                    if (['option', 'menuitem', 'button'].includes(role) || ['BUTTON', 'A', 'LI'].includes(tag) || el.getAttribute('tabindex') === '0') score += 45;
                    const style = window.getComputedStyle(el);
                    if (style && style.cursor === 'pointer') score += 25;
                    if (rect.height >= 28 && rect.height <= 78) score += 15;
                    if (!el.closest('[role="dialog"]')) score += 10;
                    candidates.push({ score, area: rect.width * rect.height, cx, cy });
                }
                if (!candidates.length) return null;
                candidates.sort((a, b) => (b.score - a.score) || (a.area - b.area));
                return candidates[0];
            }""", clean_topic)
        except Exception:
            return None

    def _verify_topic_applied():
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
                    if (txt && txt.length <= 60 && txt.includes(topic) && !txt.includes('最近の投稿')) return true;
                }
                return false;
            }""", {"topic": clean_topic, "maxY": tb_top_y}))
        except Exception:
            return False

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
        except Exception:
            pass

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
        for inp_sel in inp_selectors:
            try:
                for cand_inp in page.locator(inp_sel).all():
                    if cand_inp.is_visible():
                        itype = (cand_inp.get_attribute("type") or "text").lower()
                        if itype not in ["file", "checkbox", "radio", "hidden", "submit", "button"]:
                            return ("input", cand_inp)
            except Exception:
                pass
        for ce_sel in [
            'div[role="dialog"] [contenteditable="true"]',
            'div[role="dialog"] [role="textbox"]',
            'div[role="dialog"] [role="combobox"]',
            '[contenteditable="true"]',
            '[role="textbox"]',
        ]:
            try:
                for cand_ce in search_root.locator(ce_sel).all():
                    if not cand_ce.is_visible():
                        continue
                    box = cand_ce.bounding_box()
                    if not box or box['height'] > 75 or box['width'] < 16:
                        continue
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
                return { tag };
            }""", tb_top_y)
            if active_info:
                return ("active_input" if active_info.get("tag") in ["INPUT", "TEXTAREA"] else "active_ce", None)
        except Exception:
            pass
        return (None, None)

    edit_kind, topic_input = (None, None)
    for _ in range(3):
        edit_kind, topic_input = _find_header_topic_editable()
        if edit_kind:
            break
        time.sleep(0.25)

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
                try:
                    if clean_topic not in (topic_input.input_value() or ""):
                        topic_input.click()
                        page.keyboard.press("Control+A")
                        page.keyboard.press("Backspace")
                        page.keyboard.insert_text(clean_topic)
                except Exception:
                    pass
            else:
                try:
                    page.keyboard.press("Control+A")
                    page.keyboard.press("Backspace")
                except Exception:
                    pass
                time.sleep(0.08)
                page.keyboard.insert_text(clean_topic)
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
                try:
                    if topic_input.is_visible():
                        topic_input.press("Enter")
                        time.sleep(0.25)
                except Exception:
                    pass
            topic_set = True
            if log_func:
                log_func(f"[SUCCESS] コミュニティ/トピック「{clean_topic}」を入力しました。")
        except Exception as te:
            if log_func:
                log_func(f"[DEBUG] トピック入力例外: {te}")
    else:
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
        if not topic_set and log_func:
            log_func(f"[WARN] コミュニティ/トピック入力欄が開かなかったため「{clean_topic}」は未設定のまま本文入力へ進みます。")

    return topic_set


def main():
    if not os.path.exists(ACCOUNT_CONFIG_FILE):
        print(f"[ERROR] '{ACCOUNT_CONFIG_FILE}' が見つかりません。")
        return
    all_accounts = read_excel_records(ACCOUNT_CONFIG_FILE)
    accounts = [
        acc for acc in all_accounts
        if str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip() != ""
    ]

    print(f"[*] 有効なアカウント設定数: {len(accounts)}")

    main_ai_seq = _AI_WINDOW_USED_SEQ
    try:
        with sync_playwright() as p:
            for acc in accounts:
                name = str(acc.get("アカウントID") or acc.get("アカウント名") or "").strip()
                posts_file = os.path.join(BASE_DIR, f"{name}.xlsx")
                if not os.path.exists(posts_file):
                    print(f"[{name}] '{posts_file}' が見つかりません。")
                    continue

                acc_ai_seq = _AI_WINDOW_USED_SEQ
                acc_log_ref = print
                try:

                    # <アカウント名>.xlsx からポスト間隔・モード・実行時間・Chromeプロファイル設定をすべて反映
                    custom_settings = read_account_settings_from_post_file(posts_file)
                    global_time_slot = custom_settings.get("time_slot", "0:00-0:00")

                    if "min_interval_sec" in custom_settings:
                        min_d = custom_settings["min_interval_sec"]
                        max_d = custom_settings["max_interval_sec"]
                        print(f"[{name}] 【ポスト間隔適用】{custom_settings.get('interval_str', '')} ({min_d}〜{max_d}秒) のランダム間隔で待機します。")
                    else:
                        min_d = 7200
                        max_d = 21600
                        print(f"[{name}] 【デフォルト間隔適用】120〜360分 ({min_d}〜{max_d}秒) のランダム間隔で待機します。")

                    post_mode = custom_settings.get("post_mode", 1)
                    prof_sub = custom_settings.get("profile_dir") or f"chrome_profiles/{name}"
                    prof_dir = os.path.join(BASE_DIR, prof_sub)
                    os.makedirs(prof_dir, exist_ok=True)

                    all_posts = read_excel_records(posts_file)
                    unposted = [p_it for p_it in all_posts if str(p_it.get("ステータス", "")).strip() == "未投稿"]
                    ai_cfg_cli = read_ai_post_config_from_xlsx(posts_file)
                    det_cfg_cli = read_detection_settings_from_xlsx(posts_file)
                    rs_cfg_cli = read_retry_skip_settings_from_xlsx(posts_file)
                    ng_words_cli = read_ai_ng_words_from_xlsx(posts_file)
                    now_dt_check = datetime.now()

                    prof_folder = sanitize_account_folder_name(name)
                    if prof_folder == "_ai_window":
                        prof_folder = f"account_{prof_folder}"
                    prof_dir = os.path.join(BASE_DIR, f"chrome_profiles/{prof_folder}")
                    os.makedirs(prof_dir, exist_ok=True)
                    use_skip_db_cli = bool(rs_cfg_cli.get("register_skip_db", False))

                    ai_pending_rows = [
                        r for r in (ai_cfg_cli.get("rows") or [])
                        if not any(x in str(r.get("status") or "").strip() for x in ("完了", "投稿済", "削除", "スキップ"))
                        and str(r.get("prompt") or "").strip()
                        and (not use_skip_db_cli or not is_target_in_skip_db(prof_dir, _build_ai_skip_target_key(r)))
                    ]
                    ai_has_sections = any(str(v or "").strip() for v in (ai_cfg_cli.get("prompt_sections") or {}).values())
                    ai_runnable_now = bool(
                        ai_cfg_cli.get("enabled")
                        and is_now_within_weekdays(now_dt_check, ai_cfg_cli.get("weekdays", "毎日"))
                        and is_within_target_hours(ai_cfg_cli.get("time_slot", "0:00-0:00"))
                        and (ai_pending_rows or ai_has_sections or ai_cfg_cli.get("memo"))
                    )

                    eligible_unposted = []
                    for p_it in unposted:
                        s_meta = p_it.get("_sheet_theme_meta") if isinstance(p_it.get("_sheet_theme_meta"), dict) else {}
                        if s_meta and not s_meta.get("enabled", True):
                            continue
                        row_slot = ""
                        for k_sl in ["投稿時間", "投稿時間帯", "投稿時刻", "実行時間", "時間帯"]:
                            v_sl = str(p_it.get(k_sl) or "").strip()
                            if v_sl and v_sl.lower() not in ["none", "nan"]:
                                row_slot = v_sl
                                break
                        row_wd = ""
                        for k_wd in ["曜日", "対象曜日", "weekdays", "weekday"]:
                            v_wd = str(p_it.get(k_wd) or "").strip()
                            if v_wd and v_wd.lower() not in ["none", "nan"]:
                                row_wd = v_wd
                                break
                        eff_wd = row_wd or str(s_meta.get("weekdays") or "").strip() or "毎日"
                        eff_slot = row_slot or str(s_meta.get("time_slot") or "").strip() or global_time_slot or "0:00-0:00"
                        if is_now_within_weekdays(now_dt_check, eff_wd) and is_within_target_hours(eff_slot):
                            eligible_unposted.append(p_it)

                    if not eligible_unposted and not ai_runnable_now:
                        print(f"[SKIP] [{name}] 実行可能な固定ポストおよびAIポストがありません。")
                        continue
                    unposted = eligible_unposted

                    if unposted:
                        if post_mode == 1:
                            random.shuffle(unposted)
                            print(f"[{name}] 【モード1: ランダム】未投稿 {len(unposted)} 件をランダム順序で投稿します。")
                        else:
                            print(f"[{name}] 【モード0: 上から順】未投稿 {len(unposted)} 件を先頭から順に投稿します。")

                    acc_log = make_account_logger(name)
                    acc_log_ref = acc_log
                    get_account_images_dir(name, create=True)

                    # AIポストが有効なら固定AI専用Window(_ai_window)またはAPIで投稿文を事前生成（例外発生時も固定ポスト窓起動は止めない）
                    ai_generated_payload = None
                    if ai_runnable_now:
                        try:
                            chosen_ai_row = ai_pending_rows[0] if ai_pending_rows else None
                            ai_prompt_src = (
                                (chosen_ai_row.get("prompt") if chosen_ai_row else "")
                                or str((ai_cfg_cli.get("prompt_sections") or {}).get("creation_instruction") or "").strip()
                                or str(ai_cfg_cli.get("memo") or "").strip()
                            )
                            ai_theme_step = {}
                            ai_txt, ai_used_eng, ai_gen_err = generate_ai_post_text(
                                name,
                                ai_cfg_cli,
                                prompt_row=chosen_ai_row,
                                playwright_obj=p,
                                base_dir=BASE_DIR,
                                log_func=acc_log,
                                theme_step_out=ai_theme_step,
                                commit_theme=False,
                                retry_skip_cfg=rs_cfg_cli,
                                ng_words=ng_words_cli,
                            )
                            ai_txt_clean = _strip_ai_urls_and_citations(ai_txt or "").strip()
                            ng_match_cli = _check_ai_ng_phrases(ai_txt_clean, ng_words_cli) if rs_cfg_cli.get("ai_ng_check", True) else None
                            if ai_txt_clean and len(ai_txt_clean) >= 10 and not _is_ai_pending_placeholder(ai_txt_clean) and not _is_ai_refusal_response(ai_txt_clean) and not ng_match_cli:
                                ai_generated_payload = {
                                    "text": ai_txt_clean,
                                    "engine": ai_used_eng,
                                    "row": chosen_ai_row,
                                    "theme_step": ai_theme_step,
                                }
                                acc_log(f"[INFO] 🤖 [{name}] AI文章の出力完了・確定を確認しました (使用AI: {ai_used_eng} / {len(ai_txt_clean)}文字)")
                            else:
                                skip_reason = f"AI出力NG語句「{ng_match_cli}」を検知" if ng_match_cli else (ai_gen_err or "生成スキップ")
                                acc_log(f"[WARN] ⏭️ [{name}] AIポスト生成スキップ ({ai_used_eng}): {skip_reason}")
                                if use_skip_db_cli:
                                    register_skipped_target_in_db(prof_dir, _build_ai_skip_target_key(chosen_ai_row, ai_prompt_src), source_type="ai", reason=skip_reason, prompt_preview=ai_prompt_src)
                                    if chosen_ai_row:
                                        record_ai_post_result_in_xlsx(
                                            posts_file,
                                            row_idx=chosen_ai_row.get("_row_idx"),
                                            prompt_text=ai_prompt_src,
                                            topic=chosen_ai_row.get("topic") or ai_cfg_cli.get("topic") or "",
                                            delete_after=resolve_effective_delete_spec(posts_file, chosen_ai_row, source_type="ai"),
                                            generated_text="",
                                            engine_used=ai_used_eng,
                                            status="スキップ",
                                            finish_time=None,
                                            error_msg=skip_reason,
                                            theme_note=ai_theme_step.get("step_label", ""),
                                        )
                                w_min_s = max(0.0, float(rs_cfg_cli.get("skip_wait_min_minutes", 0) or 0) * 60.0)
                                w_max_s = max(w_min_s, float(rs_cfg_cli.get("skip_wait_max_minutes", 0) or 0) * 60.0)
                                skip_w = int(round(random.uniform(w_min_s, w_max_s))) if w_max_s > 0 else 0
                                if skip_w > 0:
                                    acc_log(f"[INFO] ⏳ [{name}] スキップ時待機時間: {skip_w} 秒待機してから次へ進みます...")
                                    time.sleep(skip_w)
                        except Exception as e_ai_gen_cli:
                            acc_log(f"[ERROR] [{name}] AIポスト事前生成例外（固定ポストの実行は継続します）: {e_ai_gen_cli}")

                    if not unposted and not ai_generated_payload:
                        continue

                    guard_ok_cli, guard_tok_cli, _ = acquire_concurrent_account_lock(
                        prof_dir, account_name=name, concurrent_guard=det_cfg_cli.get("concurrent_guard", True), log_func=acc_log
                    )
                    if not guard_ok_cli:
                        continue

                    proxy_str = extract_proxy_from_account(acc)
                    acc_log(f"[INFO] 🪟 [{name}] アカウント別Window (chrome_profiles/{prof_folder}) を起動します (画面表示={'ON' if det_cfg_cli.get('show_browser', True) else 'OFF'} / ステルス={'ON' if det_cfg_cli.get('stealth_consistency', True) else 'OFF'})...")
                    context = None
                    try:
                        context = safe_launch_persistent_context(
                            p,
                            prof_dir,
                            headless=(not det_cfg_cli.get("show_browser", True)),
                            log_func=acc_log,
                            proxy_str=proxy_str,
                            stealth_enabled=det_cfg_cli.get("stealth_consistency", True),
                        )

                        # auth_token (sessionid) 注入
                        session_token = str(acc.get("auth_token") or acc.get("Authトークン_sessionid") or acc.get("sessionid") or "").strip()
                        if session_token:
                            inject_session_cookies(context, session_token, name, log_func=acc_log)

                        page = context.pages[0] if context.pages else context.new_page()
                        page.goto("https://www.threads.net/", timeout=60000)
                        time.sleep(3)

                        is_cp_cli, cp_why_cli = detect_phone_checkpoint_screen(page)
                        if is_cp_cli:
                            acc_log(f"[WARN] 🚨 [{name}] 携帯電話番号（SMS）確認画面を検知したためアカウント保護停止します（{cp_why_cli}）。")
                            continue

                        cli_acc_state = {"name": name}
                        is_ok = ensure_authenticated_session(page, context, acc, ACCOUNT_CONFIG_FILE, log_func=acc_log, wait_timeout_sec=300, acc_state=cli_acc_state)
                        if not is_ok or cli_acc_state.get("checkpoint_paused"):
                            acc_log(f"[ERROR] [{name}] ログイン認証が未完了またはロック検知のためスキップします。")
                            continue

                        if det_cfg_cli.get("startup_warmup", True):
                            acc_log(f"[INFO] 🕵️‍♂️ [{name}] 【起動時ウォームアップ】ホームタイムラインを自然に閲覧して慣らし運転を実施します...")
                            perform_idle_warmup_wait(page, name, random.randint(5, 8), idle_warmup=True, log_func=None)

                        _cli_process_due_deletes(page, context, name, prof_dir, acc_log, restore_home=True)

                        if ai_generated_payload:
                            try:
                                ai_txt_p = ai_generated_payload["text"]
                                ai_row_p = ai_generated_payload["row"]
                                ai_eng_p = ai_generated_payload["engine"]
                                raw_ai_topic = (
                                    (ai_row_p.get("topic") if ai_row_p else "")
                                    or str(ai_cfg_cli.get("topic") or "").strip()
                                ).strip()
                                ai_target_topic, cli_ai_topic_step = _select_topic_step(
                                    raw_ai_topic,
                                    name,
                                    scope="ai",
                                    base_dir=BASE_DIR,
                                    enable_ab_test=True,
                                    log_func=acc_log,
                                )

                                for close_s in ['svg[aria-label="閉じる"]', 'div[role="button"][aria-label="閉じる"]']:
                                    try:
                                        if page.locator(close_s).first.is_visible(timeout=500):
                                            page.locator(close_s).first.click()
                                            time.sleep(0.8)
                                    except Exception:
                                        pass
                                for s in ['svg[aria-label="新しい投稿"]', 'svg[aria-label="投稿を作成"]', 'div[role="button"]:has-text("投稿")', 'div[role="button"]:has-text("新しいスレッド")']:
                                    try:
                                        if page.locator(s).first.is_visible(timeout=1000):
                                            page.locator(s).first.click()
                                            break
                                    except Exception:
                                        pass
                                time.sleep(2)
                                dlg_ai = page.locator('div[role="dialog"], div[aria-modal="true"]').last
                                try:
                                    dlg_ai_ref = dlg_ai if dlg_ai.is_visible() else None
                                except Exception:
                                    dlg_ai_ref = None
                                tb_ai = (dlg_ai_ref if dlg_ai_ref is not None else page).locator('div[role="textbox"], div[contenteditable="true"]').last
                                if ai_target_topic:
                                    set_topic_in_threads_composer(
                                        page,
                                        dlg_ai_ref,
                                        ai_target_topic,
                                        body_textbox=tb_ai,
                                        log_func=acc_log,
                                    )
                                    time.sleep(0.4)
                                tb_ai.click()
                                for line_ai in ai_txt_p.split("\n"):
                                    tb_ai.press_sequentially(line_ai, delay=random.randint(15, 30))
                                    tb_ai.press("Enter")
                                    time.sleep(0.1)
                                time.sleep(1.5)
                                page.locator('div[role="button"]:has-text("投稿する"), div[role="button"]:has-text("投稿")').last.click()
                                time.sleep(4)
                                captured_url_ai = ""
                                try:
                                    captured_url_ai = page.evaluate("""(handle) => {
                                        const hLower = (handle || '').toLowerCase();
                                        const toastLinks = Array.from(document.querySelectorAll('[role="status"] a[href*="/post/"], [role="alert"] a[href*="/post/"], div[aria-live] a[href*="/post/"]'));
                                        for (const a of toastLinks) {
                                            const href = (a.getAttribute('href') || '').trim();
                                            if (href) return href.startsWith('http') ? href : ('https://www.threads.com' + href);
                                        }
                                        if (hLower) {
                                            const links = Array.from(document.querySelectorAll('a[href*="/post/"]'));
                                            for (const a of links) {
                                                const href = (a.getAttribute('href') || '').trim();
                                                if (href.toLowerCase().includes('/@' + hLower + '/post/')) {
                                                    return href.startsWith('http') ? href : ('https://www.threads.com' + href);
                                                }
                                            }
                                        }
                                        return '';
                                    }""", name or "") or ""
                                except Exception:
                                    captured_url_ai = ""
                                fin_ai = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                                if cli_ai_topic_step:
                                    _commit_topic_step(cli_ai_topic_step)
                                ai_t_step = ai_generated_payload.get("theme_step") or {}
                                if ai_t_step:
                                    _commit_ai_theme_step(ai_t_step)
                                    next_t_disp = str(ai_t_step.get("next_theme_title") or "").lstrip("■◆▼★☆◎□◇●○▶▷ \t").strip() or "順番リスト"
                                    next_it_tot = int(ai_t_step.get("next_total_items") or 0)
                                    next_it_idx = int(ai_t_step.get("next_item_idx") or 0)
                                    next_it_txt = str(ai_t_step.get("next_item_text") or "").strip()
                                    next_sub_disp = f" (項目 {next_it_idx + 1}/{next_it_tot}: {next_it_txt})" if next_it_tot > 0 else ""
                                    acc_log(f"[INFO] 🔄 [{name}] テーマ順番進行: 次回テーマ ➔ {next_t_disp}{next_sub_disp}")
                                del_ai = resolve_effective_delete_spec(posts_file, ai_row_p, source_type="ai")
                                w_row_ai = record_ai_post_result_in_xlsx(
                                    posts_file,
                                    row_idx=(ai_row_p.get("_row_idx") if ai_row_p else None),
                                    prompt_text=((ai_row_p.get("prompt") if ai_row_p else ai_cfg_cli.get("memo")) or ""),
                                    topic=ai_target_topic or raw_ai_topic,
                                    delete_after=del_ai,
                                    generated_text=ai_txt_p,
                                    engine_used=ai_eng_p,
                                    status="投稿完了",
                                    finish_time=fin_ai,
                                    theme_note=ai_t_step.get("step_label", ""),
                                )
                                acc_log(f"[SUCCESS] [{name}] 🤖 AIポスト投稿完了！ (投稿時間: {fin_ai} / 使用AI: {ai_eng_p}, コミュニティ/トピック: {ai_target_topic or 'なし'} / AIポストシート更新)")
                                if del_ai:
                                    del_ai_job = enqueue_pending_delete_job(
                                        profile_dir=prof_dir,
                                        account_name=name,
                                        posts_file=posts_file,
                                        row_idx=int(w_row_ai or (ai_row_p.get("_row_idx") if ai_row_p else 0) or 0),
                                        sheet_name=ai_cfg_cli.get("sheet_name") or "AIポスト",
                                        post_id=(ai_row_p.get("id") if ai_row_p else f"AI-{datetime.now().strftime('%H%M%S')}"),
                                        delete_spec=del_ai,
                                        post_url=captured_url_ai,
                                        profile_handle=name,
                                        text_content=ai_txt_p,
                                        source_type="ai",
                                    )
                                    if del_ai_job:
                                        acc_log(f"[INFO] 🗑️ [{name}] [AI] 自動削除を予約 (投稿時間: {del_ai_job.get('posted_at', fin_ai)} / 削除予定時間: {datetime.fromtimestamp(del_ai_job['delete_at_ts']).strftime('%Y-%m-%d %H:%M:%S')} [{_format_duration_jp(del_ai_job['delay_sec'])}後] / 設定値: {del_ai_job['delete_spec']})")
                            except Exception as e_ai_cli:
                                acc_log(f"[ERROR] [{name}] 🤖 AIポスト投稿エラー: {e_ai_cli}")

                        for post_item in unposted:
                            if get_due_pending_deletes(prof_dir):
                                if _cli_process_due_deletes(page, context, name, prof_dir, acc_log, restore_home=True) == -1:
                                    break
                            s_meta = post_item.get("_sheet_theme_meta") if isinstance(post_item.get("_sheet_theme_meta"), dict) else {}
                            row_slot = ""
                            for k_sl in ["投稿時間", "投稿時間帯", "投稿時刻", "実行時間", "時間帯"]:
                                v_sl = str(post_item.get(k_sl) or "").strip()
                                if v_sl and v_sl.lower() not in ["none", "nan"]:
                                    row_slot = v_sl
                                    break
                            row_wd = ""
                            for k_wd in ["曜日", "対象曜日", "weekdays", "weekday"]:
                                v_wd = str(post_item.get(k_wd) or "").strip()
                                if v_wd and v_wd.lower() not in ["none", "nan"]:
                                    row_wd = v_wd
                                    break
                            eff_wd = row_wd or str(s_meta.get("weekdays") or "").strip() or "毎日"
                            eff_slot = row_slot or str(s_meta.get("time_slot") or "").strip() or global_time_slot or "0:00-0:00"
                            post_id_skip = post_item.get("ID") or post_item.get("id") or post_item["_row_idx"] - 1
                            if not is_now_within_weekdays(datetime.now(), eff_wd):
                                acc_log(f"[INFO] ⏭️ [{name}] Post #{post_id_skip} は対象曜日 ({eff_wd}) 外のため即スキップして次のポストへ進みます。")
                                continue
                            if not is_within_target_hours(eff_slot):
                                acc_log(f"[INFO] ⏭️ [{name}] Post #{post_id_skip} は投稿時間 ({eff_slot}) 外のため即スキップして次のポストへ進みます。")
                                continue

                            row_idx = post_item["_row_idx"]
                            post_id = post_item.get("ID") or post_item.get("id") or row_idx - 1

                            # ポスト文章
                            text = ""
                            for k in ["ポスト文章", "投稿本文", "ツイート文章", "本文", "テキスト", "text"]:
                                if k in post_item and post_item[k] is not None and str(post_item[k]).strip() != "":
                                    text = str(post_item[k]).strip()
                                    break

                            # 画像
                            raw_img = ""
                            for k in ["画像ファイルパス", "設定セル", "画像", "画像パス", "image"]:
                                if k in post_item and post_item[k] is not None and str(post_item[k]).strip() != "":
                                    raw_img = str(post_item[k]).strip()
                                    break
                            resolved_img = resolve_image_path(raw_img, text, account_name=name)
                            raw_reg_topic = (
                                str(post_item.get("コミュニティまたはトピック") or post_item.get("トピック") or post_item.get("コミュニティ") or "").strip()
                                or str(acc.get("コミュニティまたはトピック") or acc.get("トピック") or acc.get("コミュニティ") or "").strip()
                                or str(custom_settings.get("topic") or "").strip()
                            ).strip()
                            reg_target_topic, cli_reg_topic_step = _select_topic_step(
                                raw_reg_topic,
                                name,
                                scope="reg",
                                base_dir=BASE_DIR,
                                enable_ab_test=True,
                                log_func=acc_log,
                            )

                            acc_log(f"[{name}] Post #{post_id} ({len(text)}文字, コミュニティ/トピック: {reg_target_topic or 'なし'}) 投稿中...")

                            for close_s in ['svg[aria-label="閉じる"]', 'div[role="button"][aria-label="閉じる"]']:
                                try:
                                    if page.locator(close_s).first.is_visible(timeout=500):
                                        page.locator(close_s).first.click()
                                        time.sleep(1)
                                except Exception:
                                    pass

                            for s in ['svg[aria-label="新しい投稿"]', 'svg[aria-label="投稿を作成"]', 'div[role="button"]:has-text("投稿")', 'div[role="button"]:has-text("新しいスレッド")']:
                                try:
                                    if page.locator(s).first.is_visible(timeout=1000):
                                        page.locator(s).first.click()
                                        break
                                except Exception:
                                    pass
                            time.sleep(2)

                            dlg_reg = page.locator('div[role="dialog"], div[aria-modal="true"]').last
                            try:
                                dlg_reg_ref = dlg_reg if dlg_reg.is_visible() else None
                            except Exception:
                                dlg_reg_ref = None
                            tb = (dlg_reg_ref if dlg_reg_ref is not None else page).locator('div[role="textbox"], div[contenteditable="true"]').last
                            if reg_target_topic:
                                set_topic_in_threads_composer(
                                    page,
                                    dlg_reg_ref,
                                    reg_target_topic,
                                    body_textbox=tb,
                                    log_func=acc_log,
                                )
                                time.sleep(0.4)
                            tb.click()
                            for line in text.split("\n"):
                                tb.press_sequentially(line, delay=random.randint(15, 30))
                                tb.press("Enter")
                                time.sleep(0.1)
                            time.sleep(1)

                            if resolved_img:
                                acc_log(f"[{name}] 画像添付: {os.path.basename(resolved_img)}")
                                file_input = page.locator('input[type="file"]').first
                                if file_input:
                                    file_input.set_input_files(resolved_img)
                                    time.sleep(2.5)

                            time.sleep(1.5)
                            page.locator('div[role="button"]:has-text("投稿する"), div[role="button"]:has-text("投稿")').last.click()
                            time.sleep(4)

                            captured_url = ""
                            try:
                                captured_url = page.evaluate("""(handle) => {
                                    const hLower = (handle || '').toLowerCase();
                                    const toastLinks = Array.from(document.querySelectorAll('[role="status"] a[href*="/post/"], [role="alert"] a[href*="/post/"], div[aria-live] a[href*="/post/"]'));
                                    for (const a of toastLinks) {
                                        const href = (a.getAttribute('href') || '').trim();
                                        if (href) return href.startsWith('http') ? href : ('https://www.threads.com' + href);
                                    }
                                    if (hLower) {
                                        const links = Array.from(document.querySelectorAll('a[href*="/post/"]'));
                                        for (const a of links) {
                                            const href = (a.getAttribute('href') || '').trim();
                                            if (href.toLowerCase().includes('/@' + hLower + '/post/')) {
                                                return href.startsWith('http') ? href : ('https://www.threads.com' + href);
                                            }
                                        }
                                    }
                                    return '';
                                }""", name or "") or ""
                            except Exception:
                                captured_url = ""

                            finish_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                            if cli_reg_topic_step:
                                _commit_topic_step(cli_reg_topic_step)
                            update_post_status(posts_file, row_idx, status="投稿完了", finish_time=finish_time, sheet_name=post_item.get("_sheet_name"))
                            acc_log(f"[SUCCESS] [{name}] Post #{post_id} 投稿完了！ (投稿時間: {finish_time} / Excel更新)")

                            del_spec_cli = resolve_effective_delete_spec(posts_file, post_item, source_type="fixed")
                            if del_spec_cli:
                                del_job = enqueue_pending_delete_job(
                                    profile_dir=prof_dir,
                                    account_name=name,
                                    posts_file=posts_file,
                                    row_idx=row_idx,
                                    sheet_name=post_item.get("_sheet_name") or "",
                                    post_id=post_id,
                                    delete_spec=del_spec_cli,
                                    post_url=captured_url,
                                    profile_handle=name,
                                    text_content=text,
                                    source_type="fixed",
                                )
                                if del_job:
                                    acc_log(f"[INFO] 🗑️ [{name}] [固定] Post #{post_id} の自動削除を予約 (投稿時間: {del_job.get('posted_at', finish_time)} / 削除予定時間: {datetime.fromtimestamp(del_job['delete_at_ts']).strftime('%Y-%m-%d %H:%M:%S')} [{_format_duration_jp(del_job['delay_sec'])}後] / 設定値: {del_job['delete_spec']})")

                            wait_sec = random.randint(min_d, max_d)
                            if wait_sec >= 60:
                                acc_log(f"[*] BAN防止のため {wait_sec} 秒 (約 {wait_sec // 60} 分) 待機中...")
                            else:
                                acc_log(f"[*] BAN防止のため {wait_sec} 秒待機中...")

                            def _cli_wait_tick(_el):
                                if _el % 5 == 0 and get_due_pending_deletes(prof_dir) and time.time() >= float(_CLI_DELETE_COOLDOWN.get(prof_dir) or 0):
                                    if _cli_process_due_deletes(page, context, name, prof_dir, acc_log, restore_home=True) == -1:
                                        return False
                                return True

                            perform_idle_warmup_wait(
                                page,
                                name,
                                wait_sec,
                                idle_warmup=det_cfg_cli.get("idle_warmup", True),
                                log_func=acc_log,
                                tick_callback=_cli_wait_tick,
                            )

                        while True:
                            rem_jobs_cli = load_pending_deletes(prof_dir)
                            if not rem_jobs_cli:
                                break
                            cd_cli = float(_CLI_DELETE_COOLDOWN.get(prof_dir) or 0)
                            if get_due_pending_deletes(prof_dir) and time.time() >= cd_cli:
                                if _cli_process_due_deletes(page, context, name, prof_dir, acc_log, restore_home=False) == -1:
                                    break
                                continue
                            next_ts = min(float(j.get("delete_at_ts") or time.time()) for j in rem_jobs_cli)
                            if cd_cli > time.time():
                                next_ts = max(next_ts, cd_cli)
                            time.sleep(max(1, min(5, int(next_ts - time.time()))))

                        try:
                            save_portable_session_file(context, prof_dir, name, log_func=acc_log)
                            save_context_cookies_to_excel(context, ACCOUNT_CONFIG_FILE, name, log_func=acc_log)
                        except Exception:
                            pass
                    finally:
                        if context:
                            try:
                                context.close()
                            except Exception:
                                pass
                        release_concurrent_account_lock(prof_dir, guard_tok_cli)
                finally:
                    if _AI_WINDOW_USED_SEQ != acc_ai_seq:
                        try:
                            close_fixed_ai_window(base_dir=BASE_DIR, cdp_port=AI_WINDOW_CDP_PORT, log_func=acc_log_ref)
                        except Exception:
                            pass
    finally:
        if _AI_WINDOW_USED_SEQ != main_ai_seq:
            try:
                close_fixed_ai_window(base_dir=BASE_DIR, cdp_port=AI_WINDOW_CDP_PORT, log_func=print)
            except Exception:
                pass

if __name__ == "__main__":
    import atexit
    atexit.register(lambda: close_fixed_ai_window(base_dir=BASE_DIR, cdp_port=AI_WINDOW_CDP_PORT, log_func=None) if _AI_WINDOW_USED_SEQ > 0 else False)
    main()
