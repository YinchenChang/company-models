# -*- coding: utf-8 -*-
"""Claude API 驗證（2026-12-11 起）：GitHub Actions 以 Workload Identity Federation 換短效憑證，
repo 不再存 ANTHROPIC_API_KEY。

用法（各腳本）：
    import anthropic_auth
    if not anthropic_auth.available(): ...          # 沒有任何可用的驗證方式
    headers = {**anthropic_auth.headers(), "anthropic-version": "2023-06-01", ...}

順序：
1. 工作流程有 `permissions: id-token: write` 時，向 GitHub 取身分憑證（約 5 分鐘有效），
   到 api.anthropic.com/v1/oauth/token 換存取憑證；快到期前自動重換（長時間的 Batch 輪詢也適用）。
2. 否則若環境變數 ANTHROPIC_API_KEY 有值（本機或舊做法），用它。

下列四個 ID 是識別碼，不是密鑰（Console 的 Workload identity 頁可查）；可用同名環境變數覆寫。
規則只接受擁有者為 YinchenChang 的 repo 所發出的憑證。
"""
import json
import os
import time
import urllib.error
import urllib.parse
import urllib.request

AUDIENCE = "https://api.anthropic.com"
FEDERATION = {
    "federation_rule_id": os.environ.get("ANTHROPIC_FEDERATION_RULE_ID", "fdrl_013ZrTPbfeMPBMeqvTHGGVJm"),
    "organization_id": os.environ.get("ANTHROPIC_ORGANIZATION_ID", "cfbfab0a-866e-4d8c-be11-9cfb4679bf22"),
    "service_account_id": os.environ.get("ANTHROPIC_SERVICE_ACCOUNT_ID", "svac_01WJkuSkdxRsK9bmjJK5FE7c"),
    "workspace_id": os.environ.get("ANTHROPIC_WORKSPACE_ID", "wrkspc_01SVN4frSdHsHZpazCiCpqtb"),
}
REFRESH_MARGIN_S = 90          # 存取憑證剩不到這麼多秒就重換
_cache = {"token": "", "expires_at": 0.0}


def _federated():
    return bool(os.environ.get("ACTIONS_ID_TOKEN_REQUEST_URL") and os.environ.get("ACTIONS_ID_TOKEN_REQUEST_TOKEN"))


def available():
    """有任何一種可用的驗證方式。"""
    return _federated() or bool(os.environ.get("ANTHROPIC_API_KEY"))


def mode():
    return "federation" if _federated() else ("api_key" if os.environ.get("ANTHROPIC_API_KEY") else "none")


def _github_identity_token():
    url = os.environ["ACTIONS_ID_TOKEN_REQUEST_URL"] + "&audience=" + urllib.parse.quote(AUDIENCE, safe="")
    req = urllib.request.Request(url, headers={"Authorization": "Bearer " + os.environ["ACTIONS_ID_TOKEN_REQUEST_TOKEN"]})
    with urllib.request.urlopen(req, timeout=60) as r:
        return json.load(r)["value"]


def _exchange():
    body = dict(FEDERATION, grant_type="urn:ietf:params:oauth:grant-type:jwt-bearer", assertion=_github_identity_token())
    req = urllib.request.Request(AUDIENCE + "/v1/oauth/token", data=json.dumps(body).encode(),
                                 headers={"content-type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            d = json.load(r)
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"換取 Claude API 存取憑證失敗（HTTP {e.code}）；到 Console 的 Workload identity "
                           f"驗證紀錄看原因：{e.read()[:300].decode('utf-8', 'replace')}") from None
    _cache["token"] = d["access_token"]
    _cache["expires_at"] = time.time() + float(d.get("expires_in", 600))
    return d


def access_token():
    if not _cache["token"] or time.time() > _cache["expires_at"] - REFRESH_MARGIN_S:
        _exchange()
    return _cache["token"]


def headers():
    """回傳驗證用的 HTTP 標頭（每次呼叫 API 前取一次，才會自動換新）。"""
    if _federated():
        return {"authorization": "Bearer " + access_token()}
    key = os.environ.get("ANTHROPIC_API_KEY", "")
    if key:
        return {"x-api-key": key}
    raise RuntimeError("沒有可用的 Claude API 驗證：工作流程需 `permissions: id-token: write`，或設定 ANTHROPIC_API_KEY。")


if __name__ == "__main__":      # 自我檢查：python3 tools/anthropic_auth.py
    print("mode:", mode())
    if _federated():
        d = _exchange()
        print("expires_in:", d.get("expires_in"), "token_prefix:", d["access_token"][:13])
    if available():
        req = urllib.request.Request(AUDIENCE + "/v1/messages", data=json.dumps({
            "model": "claude-haiku-5-5", "max_tokens": 16,
            "messages": [{"role": "user", "content": "Reply with OK"}]}).encode(),
            headers={**headers(), "anthropic-version": "2023-06-01", "content-type": "application/json"})
        with urllib.request.urlopen(req, timeout=120) as r:
            out = json.load(r)
        print("reply:", "".join(b.get("text", "") for b in out.get("content", [])), "| usage:", out.get("usage"))
