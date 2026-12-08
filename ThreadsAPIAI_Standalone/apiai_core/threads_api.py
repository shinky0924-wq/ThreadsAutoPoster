# -*- coding: utf-8 -*-
"""
Threads 公式 Graph API クライアント (threads_api.py)
================================================================================
- Meta公式 Threads API (https://graph.threads.net/v1.0) を標準ライブラリ(urllib)のみで実行
- ブラウザ・Chrome・PySide6・Playwright 一切不要
"""
import json
import time
import urllib.error
import urllib.parse
import urllib.request
from typing import Any, Dict, Optional, Tuple


THREADS_GRAPH_BASE = "https://graph.threads.net/v1.0"
THREADS_AUTH_BASE = "https://graph.threads.net"


def _parse_meta_error(exc: Exception) -> str:
    if isinstance(exc, urllib.error.HTTPError):
        raw = ""
        try:
            raw = exc.read().decode("utf-8", errors="replace")
        except Exception:
            raw = ""
        try:
            data = json.loads(raw) if raw else {}
            err = data.get("error") if isinstance(data, dict) else None
            if isinstance(err, dict):
                code = err.get("code")
                sub = err.get("error_subcode")
                msg = str(err.get("message") or "").strip()
                user_msg = str(err.get("error_user_msg") or "").strip()
                hint = ""
                low = msg.lower()
                if code == 190 or "expired" in low or "invalid oauth" in low:
                    hint = "（アクセストークンが無効または期限切れです。トークンを再設定・更新してください）"
                elif (
                    code in (368, 341, 459, 460, 2207026, 2207050, 2207051)
                    or sub in (1349220, 1404078, 1404102, 2207024, 2207051)
                    or any(k in low for k in ("temporarily blocked", "action blocked", "suspicious", "checkpoint", "challenge_required", "spam", "abusive", "restricted", "disabled", "suspended"))
                ):
                    hint = "（アカウント制限・ブロック系エラーを検知しました。安全停止してクールダウンします）"
                elif code == 100 and sub == 33:
                    hint = "（別アカウントのユーザーIDが残っている・Threadsテスター招待が未承認・threads_content_publish権限不足のいずれかです。ユーザーID欄を空欄にして再試行し、Meta側のテスター承認と権限を確認してください）"
                elif code in (10, 200) or "permission" in low:
                    hint = "（Metaアプリで threads_content_publish / threads_delete 権限とテスター承認を確認してください）"
                elif "private" in low or "public" in low:
                    hint = "（非公開アカウントはAPI投稿不可です。公開アカウントへ変更してください）"
                elif code in (4, 17, 32, 613, 80001, 80004, 80008, 80014) or exc.code == 429 or "rate limit" in low or "too many" in low:
                    hint = "（APIレート制限に達しました。安全停止してクールダウンします）"
                detail = user_msg or msg or f"HTTP {exc.code}"
                code_str = f"code={code}" + (f"/{sub}" if sub else "") if code is not None else f"HTTP {exc.code}"
                return f"Meta APIエラー [{code_str}]: {detail}{hint}"
        except Exception:
            pass
        return f"HTTPエラー {exc.code}: {raw[:220] or str(exc)}"
    return f"通信エラー: {exc}"


def classify_meta_api_error(err_msg: str) -> Dict[str, Any]:
    """
    Meta / Threads API のエラー文字列を分類し、安全停止・クールダウン・再試行可否を判定する。
    ポリシー:
    - 制限・ブロック・不審アクティビティ・認証失効 -> 即座に安全停止＆クールダウン（やり直し0回）
    - 権限不足・対象不在 -> やり直し0回
    - 一時的な通信/5xx/未完了エラーのみ -> やり直し最大1回まで
    """
    raw = str(err_msg or "")
    low = raw.lower()

    # 1. ブロック・不審アクティビティ・スパム制限・チェックポイント系 (24時間クールダウン)
    block_codes = (
        "[code=368]", "[code=368/",
        "[code=341]", "[code=341/",
        "[code=459]", "[code=459/",
        "[code=460]", "[code=460/",
        "[code=2207026]", "[code=2207050]", "[code=2207051]",
        "/1349220]", "/1404078]", "/1404102]", "/2207024]", "/2207051]",
    )
    block_words = (
        "temporarily blocked",
        "action blocked",
        "suspicious",
        "checkpoint",
        "challenge_required",
        "community standards",
        "policy violation",
        "abusive",
        "spam",
        "account restricted",
        "publishing restricted",
        "account is disabled",
        "account has been disabled",
        "suspended",
        "locked",
        "blocked",
        "不審なアクティビティ",
        "ブロック",
        "アカウント制限",
        "利用制限",
        "一時停止",
    )
    if any(c in low for c in block_codes) or any(w in low for w in block_words):
        return {
            "category": "block",
            "trigger_safety_stop": True,
            "allow_retry": False,
            "cooldown_hours": 24,
            "short_label": "安全停止(ブロック検知)",
        }

    # 2. レート制限・クォータ超過系 (6時間クールダウン)
    limit_codes = (
        "[code=4]", "[code=4/",
        "[code=17]", "[code=17/",
        "[code=32]", "[code=32/",
        "[code=613]", "[code=613/",
        "[code=80001]", "[code=80004]", "[code=80008]", "[code=80014]",
        "httpエラー 429", "[http 429]",
    )
    limit_words = (
        "rate limit",
        "too many",
        "limit reached",
        "quota",
        "throttle",
        "calls to this api have exceeded",
        "request limit",
        "レート制限",
        "呼び出し上限",
    )
    if any(c in low for c in limit_codes) or any(w in low for w in limit_words):
        return {
            "category": "rate_limit",
            "trigger_safety_stop": True,
            "allow_retry": False,
            "cooldown_hours": 6,
            "short_label": "安全停止(API制限検知)",
        }

    # 3. OAuth認証・トークン失効系 (24時間クールダウン / 新トークン保存で自動解除)
    auth_codes = (
        "[code=190]", "[code=190/",
        "[code=102]", "[code=102/",
        "[code=104]", "[code=104/",
        "[code=463]", "[code=467]",
        "httpエラー 401", "[http 401]",
    )
    auth_words = (
        "invalid oauth",
        "session has been invalidated",
        "access token has expired",
        "error validating access token",
        "logged out",
        "トークンが無効",
        "期限切れ",
    )
    if any(c in low for c in auth_codes) or any(w in low for w in auth_words):
        return {
            "category": "auth",
            "trigger_safety_stop": True,
            "allow_retry": False,
            "cooldown_hours": 24,
            "short_label": "安全停止(認証エラー)",
        }

    # 4. 権限不足系 (やり直し0回)
    if any(k in low for k in ("[code=10]", "[code=10/", "[code=200]", "[code=200/", "does not have permission", "missing permissions", "permission")):
        return {
            "category": "permission",
            "trigger_safety_stop": False,
            "allow_retry": False,
            "cooldown_hours": 12,
            "short_label": "権限不足",
        }

    # 5. 対象不在・削除済系 (やり直し0回)
    if any(k in low for k in ("[code=100/33]", "does not exist", "cannot be loaded", "not found", "already deleted", "unsupported delete")):
        return {
            "category": "not_found",
            "trigger_safety_stop": False,
            "allow_retry": False,
            "cooldown_hours": 0,
            "short_label": "対象不在/済",
        }

    # 6. 一時的な通信エラー・サーバー5xx・コンテナ処理中のみ (やり直し最大1回まで)
    if any(
        k in low
        for k in (
            "[code=1]", "[code=2]",
            "httpエラー 500", "httpエラー 502", "httpエラー 503", "httpエラー 504",
            "通信エラー", "timed out", "timeout", "connection", "temporarily unavailable",
            "in progress", "not ready", "please wait", "try again",
        )
    ):
        return {
            "category": "transient",
            "trigger_safety_stop": False,
            "allow_retry": True,
            "cooldown_hours": 1,
            "short_label": "一時エラー",
        }

    return {
        "category": "other",
        "trigger_safety_stop": False,
        "allow_retry": False,
        "cooldown_hours": 0,
        "short_label": "APIエラー",
    }


def _http_json(
    method: str,
    url: str,
    params: Optional[Dict[str, Any]] = None,
    timeout: float = 25.0,
) -> Tuple[bool, Dict[str, Any], str]:
    clean_params = {k: str(v) for k, v in (params or {}).items() if v is not None and str(v) != ""}
    req_url = url
    body_bytes: Optional[bytes] = None
    headers = {
        "User-Agent": "ThreadsAPIAI-Standalone/1.0",
        "Accept": "application/json",
    }

    if method.upper() in ("GET", "DELETE"):
        if clean_params:
            sep = "&" if "?" in req_url else "?"
            req_url = f"{req_url}{sep}{urllib.parse.urlencode(clean_params)}"
    else:
        body_bytes = urllib.parse.urlencode(clean_params).encode("utf-8")
        headers["Content-Type"] = "application/x-www-form-urlencoded; charset=utf-8"

    req = urllib.request.Request(req_url, data=body_bytes, headers=headers, method=method.upper())
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
            data = json.loads(raw) if raw.strip() else {}
            if not isinstance(data, dict):
                data = {"data": data}
            return True, data, ""
    except Exception as exc:
        return False, {}, _parse_meta_error(exc)


class ThreadsApiClient:
    """Meta公式 Threads Graph API クライアント"""

    @staticmethod
    def get_me(access_token: str) -> Tuple[bool, Dict[str, Any], str]:
        tok = str(access_token or "").strip()
        if not tok:
            return False, {}, "アクセストークンが空です（APIAIシートのA8セルに入力してください）"
        return _http_json(
            "GET",
            f"{THREADS_GRAPH_BASE}/me",
            {"fields": "id,username,name", "access_token": tok},
        )

    @staticmethod
    def get_publishing_limit(access_token: str, user_id: str) -> Tuple[bool, Dict[str, Any], str]:
        tok = str(access_token or "").strip()
        uid = str(user_id or "").strip()
        if not tok or not uid:
            return False, {}, "トークンまたはユーザーIDが空です"
        return _http_json(
            "GET",
            f"{THREADS_GRAPH_BASE}/{uid}/threads_publishing_limit",
            {"fields": "quota_usage,config", "access_token": tok},
        )

    @classmethod
    def publish_text_post(
        cls,
        access_token: str,
        text: str,
        user_id: str = "",
        reply_control: str = "",
        topic_tag: str = "",
    ) -> Tuple[bool, Dict[str, Any], str]:
        """
        Threads公式APIでテキスト投稿を実行する。
        - 試しの呼び出し（コンテナstatusの繰り返しポーリング等）は行わない
        - 失敗時のやり直しは最大1回まで（制限・ブロック・認証・権限エラーは0回で即停止）
        Returns: (ok, {"media_id": str, "user_id": str, "username": str, "permalink": str}, error_msg)
        """
        tok = str(access_token or "").strip()
        body = str(text or "").strip()
        if not tok:
            return False, {}, "Threadsアクセストークンが未設定です（APIAIシートのA8セルに設定してください）"
        if not body:
            return False, {}, "投稿本文が空です"
        if len(body) > 500:
            body = body[:500]

        uid = str(user_id or "").strip()
        username = ""
        resolved_from_me = False
        if not uid or not uid.isdigit():
            ok_me, me_data, me_err = cls.get_me(tok)
            if not ok_me or not me_data.get("id"):
                return False, {}, me_err or "ThreadsユーザーIDの自動取得に失敗しました"
            uid = str(me_data["id"]).strip()
            username = str(me_data.get("username") or "").strip()
            resolved_from_me = True

        create_params: Dict[str, Any] = {
            "media_type": "TEXT",
            "text": body,
            "access_token": tok,
        }
        rc_val = str(reply_control or "").strip().lower()
        if rc_val in ("everyone", "accounts_you_follow", "mentioned_only"):
            create_params["reply_control"] = rc_val
        clean_topic = (
            str(topic_tag or "")
            .strip()
            .lstrip("#")
            .replace(".", "")
            .replace("&", "")
            .strip()
        )
        if clean_topic:
            create_params["topic_tag"] = clean_topic[:50]

        # Step 1: コンテナ作成（失敗してもやり直しは最大1回まで・制限/ブロック系は0回）
        ok_c, c_data, c_err = _http_json("POST", f"{THREADS_GRAPH_BASE}/{uid}/threads", create_params)
        if not ok_c or not c_data.get("id"):
            err_info = classify_meta_api_error(c_err)
            if err_info["trigger_safety_stop"] or err_info["category"] == "permission":
                return False, {}, c_err or "投稿コンテナ作成(Step1)に失敗しました"

            retried_create = False
            # トークン変更後に古いユーザーIDがB8セルに残っていた場合のみ /me で1回補正してやり直し
            if not resolved_from_me and ("100/33" in c_err or "does not exist" in c_err.lower()):
                ok_me, me_data, _ = cls.get_me(tok)
                if ok_me and me_data.get("id"):
                    real_uid = str(me_data["id"]).strip()
                    if real_uid and real_uid != uid:
                        uid = real_uid
                        username = str(me_data.get("username") or "").strip()
                        resolved_from_me = True
                        retried_create = True
                        ok_c, c_data, c_err = _http_json("POST", f"{THREADS_GRAPH_BASE}/{uid}/threads", create_params)
            # topic_tag 拒否の可能性がある場合は topic_tag なしで1回だけやり直し
            elif clean_topic and "topic_tag" in create_params and ("topic" in c_err.lower() or "code=100" in c_err.lower()):
                create_params.pop("topic_tag", None)
                retried_create = True
                ok_c, c_data, c_err = _http_json("POST", f"{THREADS_GRAPH_BASE}/{uid}/threads", create_params)
            # 一時的な通信/5xxエラーのみ1回だけやり直し
            elif err_info["allow_retry"]:
                time.sleep(2.5)
                retried_create = True
                ok_c, c_data, c_err = _http_json("POST", f"{THREADS_GRAPH_BASE}/{uid}/threads", create_params)

            if not retried_create or not ok_c or not c_data.get("id"):
                return False, {}, c_err or "投稿コンテナ作成(Step1)に失敗しました"
        creation_id = str(c_data["id"]).strip()

        # Step 2: テキスト投稿はポーリング呼び出しを行わず短時間待機後に直接公開（失敗時は一時エラーのみ最大1回やり直し）
        time.sleep(2.5)
        ok_p, p_data, p_err = _http_json(
            "POST",
            f"{THREADS_GRAPH_BASE}/{uid}/threads_publish",
            {"creation_id": creation_id, "access_token": tok},
        )
        if not ok_p or not p_data.get("id"):
            pub_err_info = classify_meta_api_error(p_err)
            if pub_err_info["allow_retry"] and not pub_err_info["trigger_safety_stop"]:
                time.sleep(3.5)
                ok_p, p_data, p_err = _http_json(
                    "POST",
                    f"{THREADS_GRAPH_BASE}/{uid}/threads_publish",
                    {"creation_id": creation_id, "access_token": tok},
                )
            if not ok_p or not p_data.get("id"):
                return False, {}, p_err or "Threads投稿公開(Step2)に失敗しました"
        media_id = str(p_data["id"]).strip()

        permalink = ""
        ok_l, l_data, _ = _http_json(
            "GET",
            f"{THREADS_GRAPH_BASE}/{media_id}",
            {"fields": "permalink", "access_token": tok},
            timeout=10.0,
        )
        if ok_l and l_data.get("permalink"):
            permalink = str(l_data["permalink"]).strip()

        return True, {
            "media_id": media_id,
            "user_id": uid,
            "username": username,
            "permalink": permalink,
        }, ""

    @staticmethod
    def delete_post(access_token: str, media_id: str) -> Tuple[bool, str]:
        tok = str(access_token or "").strip()
        mid = str(media_id or "").strip()
        if not tok or not mid:
            return False, "トークンまたは投稿IDが空です"
        ok, data, err = _http_json(
            "DELETE",
            f"{THREADS_GRAPH_BASE}/{mid}",
            {"access_token": tok},
        )
        if not ok:
            return False, err
        if data.get("success") is False:
            return False, f"削除APIが失敗を返しました: {data}"
        return True, ""

    @staticmethod
    def exchange_short_to_long_token(short_token: str, app_secret: str) -> Tuple[bool, Dict[str, Any], str]:
        tok = str(short_token or "").strip()
        sec = str(app_secret or "").strip()
        if not tok or not sec:
            return False, {}, "短期トークンと Threads App Secret の両方が必要です"
        return _http_json(
            "GET",
            f"{THREADS_AUTH_BASE}/access_token",
            {
                "grant_type": "th_exchange_token",
                "client_secret": sec,
                "access_token": tok,
            },
        )

    @staticmethod
    def refresh_long_lived_token(long_token: str) -> Tuple[bool, Dict[str, Any], str]:
        tok = str(long_token or "").strip()
        if not tok:
            return False, {}, "アクセストークンが空です"
        return _http_json(
            "GET",
            f"{THREADS_AUTH_BASE}/refresh_access_token",
            {
                "grant_type": "th_refresh_token",
                "access_token": tok,
            },
        )
