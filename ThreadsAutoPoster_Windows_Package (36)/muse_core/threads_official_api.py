# -*- coding: utf-8 -*-
"""
Threads 公式 Graph API クライアント (threads_official_api.py)
================================================================================
- Meta公式 Threads API (https://graph.threads.net/v1.0) を標準ライブラリ(urllib)のみで実行
- 毎投稿の「承認」不要・Museトークン消費0・VPS(Hyonix)でも電話番号確認なしで安定投稿
- 主な機能:
  1. get_me(): アクセストークン検証＆ThreadsユーザーID / ユーザー名自動取得
  2. publish_text_post(): テキストコンテナ作成 → ステータス確認 → 公開(threads_publish)
  3. delete_post(): 投稿ID指定での公式API直接削除 (threads_delete権限)
  4. exchange_short_to_long_token(): 短期トークン(1時間) → 長期トークン(60日)変換
  5. refresh_long_lived_token(): 長期トークン(60日)の期限延長リフレッシュ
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
                    hint = "（アクセストークンが無効または期限切れです。APIAIシートのトークンを再設定・更新してください）"
                elif code in (10, 200) or "permission" in low:
                    hint = "（Metaアプリで threads_content_publish / threads_delete 権限とテスター承認を確認してください）"
                elif "private" in low or "public" in low:
                    hint = "（非公開アカウントはAPI投稿不可です。公開アカウントへ変更してください）"
                elif code in (4, 17, 32, 613) or "rate limit" in low:
                    hint = "（APIレート制限に達しました。少し時間をおいて再実行してください）"
                detail = user_msg or msg or f"HTTP {exc.code}"
                code_str = f"code={code}" + (f"/{sub}" if sub else "") if code is not None else f"HTTP {exc.code}"
                return f"Meta APIエラー [{code_str}]: {detail}{hint}"
        except Exception:
            pass
        return f"HTTPエラー {exc.code}: {raw[:220] or str(exc)}"
    return f"通信エラー: {exc}"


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
        "User-Agent": "ThreadsAutoPoster-OfficialAPI/1.0",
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


class ThreadsOfficialApiClient:
    """Meta公式 Threads API クライアント"""

    @staticmethod
    def get_me(access_token: str) -> Tuple[bool, Dict[str, Any], str]:
        tok = str(access_token or "").strip()
        if not tok:
            return False, {}, "アクセストークンが空です（APIAIシートに入力してください）"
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
        Returns: (ok, {"media_id": str, "user_id": str, "username": str, "permalink": str}, error_msg)
        """
        tok = str(access_token or "").strip()
        body = str(text or "").strip()
        if not tok:
            return False, {}, "Threadsアクセストークンが未設定です（APIAIシートに設定してください）"
        if not body:
            return False, {}, "投稿本文が空です"
        if len(body) > 500:
            body = body[:500]

        uid = str(user_id or "").strip()
        username = ""
        if not uid or not uid.isdigit():
            ok_me, me_data, me_err = cls.get_me(tok)
            if not ok_me or not me_data.get("id"):
                return False, {}, me_err or "ThreadsユーザーIDの自動取得に失敗しました"
            uid = str(me_data["id"]).strip()
            username = str(me_data.get("username") or "").strip()

        # Step 1: メディアコンテナ作成
        create_params: Dict[str, Any] = {
            "media_type": "TEXT",
            "text": body,
            "access_token": tok,
        }
        if reply_control:
            create_params["reply_control"] = reply_control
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

        ok_c, c_data, c_err = _http_json("POST", f"{THREADS_GRAPH_BASE}/{uid}/threads", create_params)
        if not ok_c or not c_data.get("id"):
            if clean_topic and "topic_tag" in create_params:
                create_params.pop("topic_tag", None)
                ok_c, c_data, c_err = _http_json("POST", f"{THREADS_GRAPH_BASE}/{uid}/threads", create_params)
            if not ok_c or not c_data.get("id"):
                return False, {}, c_err or "投稿コンテナ作成(Step1)に失敗しました"
        creation_id = str(c_data["id"]).strip()

        # Step 1.5: コンテナ準備完了を短時間待機・確認（公式推奨）
        time.sleep(1.8)
        for _ in range(5):
            ok_st, st_data, _ = _http_json(
                "GET",
                f"{THREADS_GRAPH_BASE}/{creation_id}",
                {"fields": "status,error_message", "access_token": tok},
                timeout=12.0,
            )
            if not ok_st:
                break
            status_val = str(st_data.get("status") or "").upper()
            if status_val in ("FINISHED", "PUBLISHED", ""):
                break
            if status_val in ("ERROR", "EXPIRED"):
                err_m = str(st_data.get("error_message") or status_val)
                return False, {}, f"Threads投稿コンテナがエラーになりました: {err_m}"
            time.sleep(1.5)

        # Step 2: 公開 (threads_publish)
        ok_p, p_data, p_err = _http_json(
            "POST",
            f"{THREADS_GRAPH_BASE}/{uid}/threads_publish",
            {"creation_id": creation_id, "access_token": tok},
        )
        if not ok_p or not p_data.get("id"):
            return False, {}, p_err or "Threads投稿公開(Step2)に失敗しました"
        media_id = str(p_data["id"]).strip()

        # 任意: パーマリンク取得（失敗しても投稿自体は成功扱い）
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
        """公式APIで投稿を直接削除する（threads_delete権限が必要）"""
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
        """短期アクセストークン(1時間)を長期トークン(60日)へ変換する"""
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
        """長期アクセストークン(60日)をリフレッシュして有効期限を60日延長する"""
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
