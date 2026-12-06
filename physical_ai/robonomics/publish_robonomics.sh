#!/usr/bin/env bash
# 發布 Robonomics 展示頁到 gh-pages 的 physical_ai/robonomics/：
#   https://yinchenchang.github.io/company-models/physical_ai/robonomics/
# 做法同 software_ai/adoptonomics/publish_adoptonomics.sh：在最新 origin/gh-pages 上「追加一個 commit」，只取代 physical_ai/robonomics/，
# 不 force、不動站上其他目錄。預設為 dry run（列出會變動的檔案後停止）；實際發布加 --push。
# 需要 專案負責人 在對話中明確說「發布」。
# 用法（repo 根目錄，main 的工作目錄）：bash physical_ai/robonomics/publish_robonomics.sh [--push]
set -euo pipefail
PUSH=0; [ "${1:-}" = "--push" ] && PUSH=1
ROOT=$(git rev-parse --show-toplevel)
SHA=$(git -C "$ROOT" rev-parse --short HEAD)
A="$ROOT/physical_ai/robonomics"
mapfile -t XS < <(ls "$A"/dist/*_Robonomics_*.xlsx 2>/dev/null)
mapfile -t HS < <(ls "$A"/dist/*_Robonomics_*.html 2>/dev/null)
[ "${#XS[@]}" -eq 1 ] && [ "${#HS[@]}" -eq 1 ] || { echo "停止：dist/ 應剛好一個 xlsx 與一個 html" >&2; exit 1; }
[ "$(basename "${XS[0]}" .xlsx)" = "$(basename "${HS[0]}" .html)" ] || { echo "停止：html 與 xlsx 檔名不一致，先跑 build_html.py" >&2; exit 1; }
python3 "$A/check_robonomics.py" "${XS[0]}" >/dev/null || { echo "停止：check_robonomics.py 未通過" >&2; exit 1; }
VER=$(basename "${XS[0]}" .xlsx | sed 's/.*_//')

WT=$(mktemp -d)
git -C "$ROOT" fetch -q --depth=1 origin +gh-pages:refs/remotes/origin/gh-pages
git -C "$ROOT" worktree add -q --detach "$WT" origin/gh-pages
trap 'git -C "$ROOT" worktree remove --force "$WT" >/dev/null 2>&1 || true' EXIT
rm -rf "$WT/physical_ai/robonomics"
mkdir -p "$WT/physical_ai/robonomics"
cp "${HS[0]}" "$WT/physical_ai/robonomics/index.html"
cp "${XS[0]}" "$WT/physical_ai/robonomics/"
# 趨勢活頁簿（頁面開頭趨勢圖的唯一資料來源）一併發布
TR="$A/trend/$(head -1 "$A/trend/CURRENT")"
[ -f "$TR" ] || { echo "停止：trend/CURRENT 指向的趨勢活頁簿不存在" >&2; exit 1; }
python3 "$ROOT/tools/trend_charts/check_trend.py" "$TR" >/dev/null || { echo "停止：check_trend.py 未通過" >&2; exit 1; }
python3 "$A/trend/build_trend.py" --verify >/dev/null || { echo "停止：build_trend.py --verify 未通過" >&2; exit 1; }
grep -q "id='trend-band'" "${HS[0]}" || { echo "停止：展示頁沒有趨勢帶，先跑 build_html.py" >&2; exit 1; }
cp "$TR" "$WT/physical_ai/robonomics/"
cd "$WT"
git add -A
echo "gh-pages 上會變動的檔案："; git status --short
if [ "$PUSH" != 1 ]; then echo "dry run：未 commit、未 push。加 --push 才發布。"; exit 0; fi
git -c user.name="Claude" -c user.email="noreply@anthropic.com" commit -q -m "發布 Robonomics $VER（來源 main $SHA；只更新 physical_ai/robonomics/）" -m "${PUBLISH_TRAILER:-Co-Authored-By: Claude <noreply@anthropic.com>}"
git push -q origin HEAD:gh-pages
echo "已發布 Robonomics $VER 到 gh-pages physical_ai/robonomics/（來源 $SHA）：$(git rev-parse --short HEAD)"
