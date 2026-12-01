#!/usr/bin/env bash
# 發布 Adoptonomics 展示頁到 gh-pages 的 software_ai/adoptonomics/：
#   https://yinchenchang.github.io/company-models/software_ai/adoptonomics/
# 做法同 software_ai/map/publish_software_map.sh：在最新 origin/gh-pages 上「追加一個 commit」，只取代 software_ai/adoptonomics/，
# 不 force、不動站上其他目錄。預設為 dry run（列出會變動的檔案後停止）；實際發布加 --push。
# 需要 專案負責人 在對話中明確說「發布」。
# 用法（repo 根目錄，main 的工作目錄）：bash software_ai/adoptonomics/publish_adoptonomics.sh [--push]
set -euo pipefail
PUSH=0; [ "${1:-}" = "--push" ] && PUSH=1
ROOT=$(git rev-parse --show-toplevel)
SHA=$(git -C "$ROOT" rev-parse --short HEAD)
A="$ROOT/software_ai/adoptonomics"
mapfile -t XS < <(ls "$A"/dist/*.xlsx 2>/dev/null)
mapfile -t HS < <(ls "$A"/dist/*.html 2>/dev/null)
[ "${#XS[@]}" -eq 1 ] && [ "${#HS[@]}" -eq 1 ] || { echo "停止：dist/ 應剛好一個 xlsx 與一個 html" >&2; exit 1; }
[ "$(basename "${XS[0]}" .xlsx)" = "$(basename "${HS[0]}" .html)" ] || { echo "停止：html 與 xlsx 檔名不一致，先跑 build_html.py" >&2; exit 1; }
python3 "$A/check_adoptonomics.py" "${XS[0]}" >/dev/null || { echo "停止：check_adoptonomics.py 未通過" >&2; exit 1; }
VER=$(basename "${XS[0]}" .xlsx | sed 's/.*_//')

WT=$(mktemp -d)
git -C "$ROOT" fetch -q --depth=1 origin +gh-pages:refs/remotes/origin/gh-pages
git -C "$ROOT" worktree add -q --detach "$WT" origin/gh-pages
trap 'git -C "$ROOT" worktree remove --force "$WT" >/dev/null 2>&1 || true' EXIT
rm -rf "$WT/software_ai/adoptonomics"
mkdir -p "$WT/software_ai/adoptonomics"
cp "${HS[0]}" "$WT/software_ai/adoptonomics/index.html"
cp "${XS[0]}" "$WT/software_ai/adoptonomics/"
cd "$WT"
git add -A
echo "gh-pages 上會變動的檔案："; git status --short
if [ "$PUSH" != 1 ]; then echo "dry run：未 commit、未 push。加 --push 才發布。"; exit 0; fi
git -c user.name="Claude" -c user.email="noreply@anthropic.com" commit -q -m "發布 Adoptonomics $VER（來源 main $SHA；只更新 software_ai/adoptonomics/）" -m "${PUBLISH_TRAILER:-Co-Authored-By: Claude <noreply@anthropic.com>}"
git push -q origin HEAD:gh-pages
echo "已發布 Adoptonomics $VER 到 gh-pages software_ai/adoptonomics/（來源 $SHA）：$(git rev-parse --short HEAD)"
