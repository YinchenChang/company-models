#!/usr/bin/env bash
# 發布個股閱讀頁到 gh-pages 的 stocks/：在現有 gh-pages 上追加一個 commit，只換 stocks/ 目錄，不動其他檔。
# 用法（在 main 的工作目錄）：bash markets/stock_pages/publish_stock_pages.sh
# 對外發布需要 Andy 明確指示（範圍規則第 9 條）。
set -euo pipefail
ROOT=$(git rev-parse --show-toplevel)
SHA=$(git -C "$ROOT" rev-parse --short HEAD)
python3 "$ROOT/markets/stock_pages/check.py" --body || { echo "停止：check.py 未通過（內文與地圖不一致時要先重出內文）" >&2; exit 1; }
N=$(ls "$ROOT/markets/stock_pages/site/"*.html | wc -l)
WT=$(mktemp -d)
git -C "$ROOT" fetch -q origin gh-pages
git -C "$ROOT" worktree add -q --detach "$WT" origin/gh-pages
trap 'git -C "$ROOT" worktree remove --force "$WT" >/dev/null 2>&1 || true' EXIT
rm -rf "$WT/stocks"; mkdir -p "$WT/stocks"
cp "$ROOT/markets/stock_pages/site/"*.html "$WT/stocks/"
python3 "$ROOT/markets/stock_pages/refresh_px.py" --daily --dir "$WT/stocks" >/dev/null   # 價格框用最新的每日收盤，不退回每週版
cd "$WT"
git add -A stocks
if git diff --cached --quiet; then echo "無變更，不發布"; exit 0; fi
git -c user.name="Claude" -c user.email="noreply@anthropic.com" commit -q -m "發布個股閱讀頁 $N 頁（來源 main $SHA；只更新 stocks/）"
git push -q origin HEAD:gh-pages
echo "已發布個股閱讀頁 $N 頁到 gh-pages/stocks（來源 $SHA）：$(git rev-parse --short HEAD)"
