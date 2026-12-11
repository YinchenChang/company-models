#!/usr/bin/env bash
# 給 Claude Code 用：把 GitHub 的身分憑證寫到 $ANTHROPIC_IDENTITY_TOKEN_FILE，並每 2 分鐘換新
# （GitHub 發的憑證約 5 分鐘到期；Claude Code 每次換存取憑證時會重讀這個檔）。
# 用法（同一個 step 內，在執行 claude 之前）：bash .github/scripts/refresh_identity_token.sh &
# 需要工作流程有 `permissions: id-token: write`。
set -u
: "${ANTHROPIC_IDENTITY_TOKEN_FILE:?需設定 ANTHROPIC_IDENTITY_TOKEN_FILE}"
: "${ACTIONS_ID_TOKEN_REQUEST_URL:?工作流程需 permissions: id-token: write}"
while true; do
  tok=$(curl -sS -H "Authorization: Bearer $ACTIONS_ID_TOKEN_REQUEST_TOKEN" \
    "$ACTIONS_ID_TOKEN_REQUEST_URL&audience=https://api.anthropic.com" | jq -r '.value // empty')
  if [ -n "$tok" ]; then
    printf '%s' "$tok" > "$ANTHROPIC_IDENTITY_TOKEN_FILE.tmp" && mv "$ANTHROPIC_IDENTITY_TOKEN_FILE.tmp" "$ANTHROPIC_IDENTITY_TOKEN_FILE"
  fi
  sleep 120
done
