#!/usr/bin/env bash
# 把五張 Nomics 閱讀頁（tools/nomics_pages/dist/）發布到 gh-pages：
#   https://yinchenchang.github.io/company-models/{tokenomics,wattonomics,siliconomics,software_ai/adoptonomics,physical_ai/robonomics}/
# 做法：在最新 origin/gh-pages 上「追加一個 commit」，只換這五個資料夾的 index.html；不 force、不動站上其他檔案。
# 發布前先跑 check.py：repo 內的成品必須等於從底層資料重新產生的結果，否則停止。
# 預設為 dry run（列出會變動的檔案後停止）；實際發布加 --push。對外發布需要專案負責人明確指示。
# 用法（repo 根目錄，main 的工作目錄）：bash tools/nomics_pages/publish_nomics_pages.sh [--push]
set -euo pipefail
PUSH=0; [ "${1:-}" = "--push" ] && PUSH=1
ROOT=$(git rev-parse --show-toplevel)
SHA=$(git -C "$ROOT" rev-parse --short HEAD)
N="$ROOT/tools/nomics_pages"
FOLDERS=(tokenomics wattonomics siliconomics software_ai/adoptonomics physical_ai/robonomics)
python3 "$N/check.py" || { echo "停止：check.py 未通過，不發布" >&2; exit 1; }

WT=$(mktemp -d)
git -C "$ROOT" fetch -q --depth=1 origin +gh-pages:refs/remotes/origin/gh-pages
git -C "$ROOT" worktree add -q --detach "$WT" origin/gh-pages
trap 'git -C "$ROOT" worktree remove --force "$WT" >/dev/null 2>&1 || true' EXIT
for d in "${FOLDERS[@]}"; do
  mkdir -p "$WT/$d"
  cp "$N/dist/$d/index.html" "$WT/$d/index.html"
done
cd "$WT"
git add -A
OUTSIDE=$(git diff --cached --name-only | grep -vE "^($(IFS='|'; echo "${FOLDERS[*]}"))/index\.html$" || true)
[ -z "$OUTSIDE" ] || { echo "停止：有五個 index.html 以外的變動：$OUTSIDE" >&2; exit 1; }
if git diff --cached --quiet; then echo "gh-pages 上的五張閱讀頁已與 repo 成品相同，沒有要發布的變動。"; exit 0; fi
echo "gh-pages 上會變動的檔案："; git status --short
if [ "$PUSH" != 1 ]; then echo "dry run：未 commit、未 push。加 --push 才發布。"; exit 0; fi
git -c user.name="Claude" -c user.email="noreply@anthropic.com" commit -q -m "發布 Nomics 閱讀頁（來源 main $SHA；只更新五個資料夾的 index.html）" -m "${PUBLISH_TRAILER:-Co-Authored-By: Claude <noreply@anthropic.com>}"
git push -q origin HEAD:gh-pages
echo "已發布 Nomics 閱讀頁到 gh-pages（來源 $SHA）：$(git rev-parse --short HEAD)"
