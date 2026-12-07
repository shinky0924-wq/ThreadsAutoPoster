# -*- coding: utf-8 -*-
"""
既存の アカウント情報.xlsx / chrome_profiles/<acc>/fingerprint.json と
Muse マルチプロセスGUIを接続するアカウント・プロキシ読み込みブリッジ。
"""
import json
import os
import re
import urllib.parse
from dataclasses import asdict, dataclass
from typing import Any, Dict, List, Optional

DEFAULT_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/131.0.0.0 Safari/537.36"
)


@dataclass
class ProxyConfig:
    scheme: str
    host: str
    port: int
    username: str = ""
    password: str = ""

    @property
    def raw_url(self) -> str:
        return f"{self.scheme}://{self.host}:{self.port}"

    @property
    def display_label(self) -> str:
        auth_tag = " [Auth]" if self.username else ""
        return f"{self.scheme}://{self.host}:{self.port}{auth_tag}"

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: Optional[Dict[str, Any]]) -> Optional["ProxyConfig"]:
        if not data or not isinstance(data, dict):
            return None
        return cls(
            scheme=str(data.get("scheme") or "http"),
            host=str(data.get("host") or ""),
            port=int(data.get("port") or 0),
            username=str(data.get("username") or ""),
            password=str(data.get("password") or ""),
        )


@dataclass
class MuseAccountProfile:
    account_id: str
    session_id: str
    enabled: bool
    proxy: Optional[ProxyConfig]
    user_agent: str
    accept_language: str
    qt_profile_dir: str
    chrome_profile_dir: str
    log_path: str
    threads_url: str
    muse_url: str
    memo: str = ""
    muse_dispatch_enabled: Optional[bool] = None
    auto_delete_enabled: Optional[bool] = None

    def to_dict(self) -> Dict[str, Any]:
        d = asdict(self)
        d["proxy"] = self.proxy.to_dict() if self.proxy else None
        return d

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "MuseAccountProfile":
        md = data.get("muse_dispatch_enabled")
        ad = data.get("auto_delete_enabled")
        return cls(
            account_id=str(data["account_id"]),
            session_id=str(data.get("session_id") or ""),
            enabled=bool(data.get("enabled", True)),
            proxy=ProxyConfig.from_dict(data.get("proxy")),
            user_agent=str(data.get("user_agent") or DEFAULT_UA),
            accept_language=str(data.get("accept_language") or "ja-JP,ja;q=0.9,en-US;q=0.8,en;q=0.7"),
            qt_profile_dir=str(data["qt_profile_dir"]),
            chrome_profile_dir=str(data.get("chrome_profile_dir") or ""),
            log_path=str(data["log_path"]),
            threads_url=str(data.get("threads_url") or "https://www.threads.net/"),
            muse_url=str(data.get("muse_url") or "https://muse.ai/"),
            memo=str(data.get("memo") or ""),
            muse_dispatch_enabled=(None if md is None else bool(md)),
            auto_delete_enabled=(None if ad is None else bool(ad)),
        )


def sanitize_account_name(name: str) -> str:
    cleaned = str(name or "").strip().lstrip("@").strip()
    return re.sub(r'[\\/:*?"<>|]+', "_", cleaned).strip()


def parse_proxy(raw_proxy: str) -> Optional[ProxyConfig]:
    """
    既存の profile_launcher.py / threads_gui_app.py の parse_playwright_proxy と完全互換。
    対応形式:
      - host:port:user:pass
      - user:pass@host:port
      - http(s)://user:pass@host:port
      - socks5://user:pass@host:port
      - host:port
    """
    s = str(raw_proxy or "").strip()
    if not s or s.lower() in {"nan", "none", "-", "なし"} or s.startswith(("(", "（", "※")):
        return None

    if not re.match(r"^(?:https?|socks5?)://", s, re.IGNORECASE):
        m_colon = re.fullmatch(r"([^:@/\s]+):(\d{2,5}):([^:@\s]+):([^@\s]+)", s)
        if m_colon:
            host, port, user, pw = m_colon.groups()
            return ProxyConfig("http", host, int(port), user, pw)
        m_at = re.fullmatch(r"([^:@\s]+):([^@\s]+)@([^:@/\s]+):(\d{2,5})", s)
        if m_at:
            user, pw, host, port = m_at.groups()
            return ProxyConfig("http", host, int(port), user, pw)
        s = "http://" + s

    try:
        u = urllib.parse.urlparse(s)
        if not u.hostname or not u.port:
            return None
        return ProxyConfig(
            scheme=(u.scheme or "http").lower(),
            host=u.hostname,
            port=int(u.port),
            username=urllib.parse.unquote(u.username) if u.username is not None else "",
            password=urllib.parse.unquote(u.password) if u.password is not None else "",
        )
    except Exception:
        return None


def find_account_excel(base_dir: str) -> str:
    candidates = [
        os.path.join(base_dir, "アカウント情報.xlsx"),
        os.path.join(os.getcwd(), "アカウント情報.xlsx"),
        os.path.join(base_dir, "account_info.xlsx"),
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    try:
        for fname in os.listdir(base_dir):
            if fname.endswith(".xlsx") and ("アカウント" in fname or "account" in fname.lower()):
                return os.path.join(base_dir, fname)
    except Exception:
        pass
    return candidates[0]


def _load_fingerprint_ua(base_dir: str, clean_id: str, override_ua: str = "") -> tuple[str, str]:
    if override_ua:
        return override_ua, "ja-JP,ja;q=0.9,en-US;q=0.8,en;q=0.7"
    fp_path = os.path.join(base_dir, "chrome_profiles", clean_id, "fingerprint.json")
    if os.path.exists(fp_path):
        try:
            with open(fp_path, "r", encoding="utf-8") as f:
                fp = json.load(f)
            if isinstance(fp, dict):
                ua = str(fp.get("user_agent") or DEFAULT_UA).strip()
                locale = str(fp.get("locale") or "ja-JP").strip()
                return ua, f"{locale},ja;q=0.9,en-US;q=0.8,en;q=0.7"
        except Exception:
            pass
    return DEFAULT_UA, "ja-JP,ja;q=0.9,en-US;q=0.8,en;q=0.7"


def _load_optional_legacy_account_lookup(base_dir: str) -> Dict[str, Dict[str, Any]]:
    """
    同じフォルダに アカウント情報.xlsx があれば sessionid / プロキシ補完用の辞書のみ
    読み取り専用で取得する（アカウント情報.xlsx は必須ではなく、書き換えも行わない）。
    """
    xlsx_path = find_account_excel(base_dir)
    if not xlsx_path or not os.path.exists(xlsx_path):
        return {}
    lookup: Dict[str, Dict[str, Any]] = {}
    try:
        import openpyxl

        wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
        try:
            ws = wb.active
            for sname in wb.sheetnames:
                if "アカウント" in sname:
                    ws = wb[sname]
                    break
            rows = list(ws.iter_rows(values_only=True))
        finally:
            wb.close()
        if not rows:
            return {}
        headers = [str(c or "").strip() for c in rows[0]]
        id_col = 0
        sess_col = 2
        memo_col = 4
        px_col = 5
        for idx, h in enumerate(headers):
            hl = h.lower()
            if "アカウント" in h or hl == "id":
                id_col = idx
            elif "session" in hl or "auth_token" in hl:
                sess_col = idx
            elif "備考" in h or "メモ" in h or "memo" in hl:
                memo_col = idx
            elif "プロキシ" in h or "proxy" in hl:
                px_col = idx
        for row in rows[1:]:
            if not row or len(row) <= id_col:
                continue
            cid = sanitize_account_name(str(row[id_col] or ""))
            if not cid:
                continue
            sess_raw = str(row[sess_col] or "").strip() if len(row) > sess_col else ""
            if sess_raw.startswith("sessionid="):
                sess_raw = sess_raw[len("sessionid="):].strip()
            lookup[cid.lower()] = {
                "session_id": urllib.parse.unquote(sess_raw.strip("\"' ;")),
                "memo": str(row[memo_col] or "").strip() if len(row) > memo_col else "",
                "proxy": str(row[px_col] or "").strip() if len(row) > px_col else "",
            }
    except Exception:
        pass
    return lookup


def discover_account_excels(base_dir: str) -> List[tuple[str, str]]:
    """
    base_dir (および data / posts / excel サブフォルダ) から
    <アカウント名>.xlsx を自動検出して [(account_id, xlsx_path), ...] を返す。
    アカウント情報.xlsx / account_info.xlsx / Excel一時ファイル(~$) は除外する。
    """
    skip_stems = {"アカウント情報", "account_info", "accountinfo", "accounts"}
    search_dirs = [
        base_dir,
        os.path.join(base_dir, "data"),
        os.path.join(base_dir, "posts"),
        os.path.join(base_dir, "excel"),
    ]
    found: List[tuple[str, str]] = []
    seen = set()
    for d in search_dirs:
        if not d or not os.path.isdir(d):
            continue
        try:
            entries = sorted(os.listdir(d))
        except Exception:
            continue
        for fn in entries:
            if not fn.lower().endswith(".xlsx") or fn.startswith("~$"):
                continue
            stem = os.path.splitext(fn)[0].strip()
            stem_low = stem.lower()
            if not stem or stem_low in skip_stems or "アカウント情報" in stem or "account_info" in stem_low:
                continue
            clean_id = sanitize_account_name(stem)
            if not clean_id or clean_id.lower() in seen:
                continue
            seen.add(clean_id.lower())
            found.append((clean_id, os.path.join(d, fn)))
    return found


def build_account_profile_from_name(
    base_dir: str,
    account_id: str,
    muse_config: Dict[str, Any],
    proxy_override: str = "",
    muse_url_override: str = "",
    legacy_lookup: Optional[Dict[str, Dict[str, Any]]] = None,
) -> MuseAccountProfile:
    """
    アカウント名と <アカウント名>.xlsx の『Muse設定』シートから MuseAccountProfile を構築する。
    アカウント情報.xlsx は不要（存在する場合のみ sessionid/proxy の補助参照に利用）。
    """
    from muse_core.excel_post_bridge import load_muse_sheet_settings

    clean_id = sanitize_account_name(account_id)
    if not clean_id:
        raise ValueError("アカウント名が空です")

    ms = {}
    try:
        ms = load_muse_sheet_settings(base_dir, clean_id) or {}
    except Exception:
        ms = {}

    if legacy_lookup is None:
        legacy_lookup = _load_optional_legacy_account_lookup(base_dir)
    legacy = legacy_lookup.get(clean_id.lower()) or {}

    urls_cfg = muse_config.get("urls") or {}
    default_threads_url = str(urls_cfg.get("threads_url") or "https://www.threads.net/")
    default_muse_url = str(urls_cfg.get("muse_url") or "https://muse.ai/")
    account_overrides = muse_config.get("account_overrides") or {}
    acc_ov = account_overrides.get(clean_id) or account_overrides.get(f"@{clean_id}") or {}
    ov_urls = acc_ov.get("urls") if isinstance(acc_ov, dict) else {}
    ov_ua = str(acc_ov.get("user_agent") or "") if isinstance(acc_ov, dict) else ""

    proxy_raw = str(proxy_override or ms.get("proxy") or legacy.get("proxy") or "").strip()
    proxy_cfg = parse_proxy(proxy_raw)

    resolved_muse_url = str(
        muse_url_override
        or ms.get("muse_url")
        or (ov_urls or {}).get("muse_url")
        or default_muse_url
    ).strip()

    enabled = bool(ms.get("account_enabled", True))
    md_flag = ms.get("muse_dispatch_enabled")
    ad_flag = ms.get("auto_delete_enabled")

    ua, accept_lang = _load_fingerprint_ua(base_dir, clean_id, override_ua=ov_ua)

    qt_dir = os.path.join(base_dir, "qt_profiles", clean_id)
    os.makedirs(os.path.join(qt_dir, "storage"), exist_ok=True)
    os.makedirs(os.path.join(qt_dir, "cache"), exist_ok=True)

    chrome_dir = os.path.join(base_dir, "chrome_profiles", clean_id)
    log_dir = os.path.join(base_dir, "log")
    os.makedirs(log_dir, exist_ok=True)

    return MuseAccountProfile(
        account_id=clean_id,
        session_id=str(legacy.get("session_id") or ""),
        enabled=enabled,
        proxy=proxy_cfg,
        user_agent=ua,
        accept_language=accept_lang,
        qt_profile_dir=qt_dir,
        chrome_profile_dir=chrome_dir,
        log_path=os.path.join(log_dir, f"{clean_id}.log"),
        threads_url=str((ov_urls or {}).get("threads_url") or default_threads_url),
        muse_url=resolved_muse_url,
        memo=str(legacy.get("memo") or ""),
        muse_dispatch_enabled=(None if md_flag is None else bool(md_flag)),
        auto_delete_enabled=(None if ad_flag is None else bool(ad_flag)),
    )


def load_accounts_from_excel(
    base_dir: str,
    muse_config: Dict[str, Any],
    only_enabled: bool = True,
) -> List[MuseAccountProfile]:
    """
    <アカウント名>.xlsx を基準にMuse対象アカウント一覧を読み込む。
    （アカウント情報.xlsx には依存せず、同じフォルダの <アカウント名>.xlsx ごとにMuseペインを起動する）
    """
    discovered = discover_account_excels(base_dir)
    legacy_lookup = _load_optional_legacy_account_lookup(base_dir)

    results: List[MuseAccountProfile] = []
    seen = set()
    for clean_id, _xlsx_path in discovered:
        if clean_id.lower() in seen:
            continue
        seen.add(clean_id.lower())
        prof = build_account_profile_from_name(
            base_dir=base_dir,
            account_id=clean_id,
            muse_config=muse_config,
            legacy_lookup=legacy_lookup,
        )
        if only_enabled and not prof.enabled:
            continue
        results.append(prof)

    return results


