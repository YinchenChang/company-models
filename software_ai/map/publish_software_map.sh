#!/usr/bin/env bash
# 發布 AI 軟體地圖到 gh-pages：在現有 gh-pages 上「追加一個 commit」，只動站上 software_ai/（index.html＋models/<公司>.html），
# 不 force、不動站根與 wattonomics/、siliconomics/、physical_ai/。比照 markets/invest_map/publish_map_only.sh。
# 先檢查：dist/index.html 存在、每個有連結的模型 HTML 來源檔都在，缺任何一份就停止。
# 用法（在 main 的工作目錄）：bash software_ai/map/publish_software_map.sh
# 一般發布：需要 專案負責人 在對話中明確說「發布」；本檔只是腳本，建置者不得自行執行。
# 每週近期重點（專案負責人 2026-12-02 同意 AI供應鏈 每週寫入「## 近期重大事件」並自動發布，常設授權限「價格與近期重點」）：
#   SOFTWARE_MAP_SCOPE=events bash software_ai/map/publish_software_map.sh
#   先跑 publish_scope_gate.py 與站上比對（內嵌資料、index.html 外殼、models/*.html）：除各公司檔案「近期重大事件」、「來源」末尾新增的出處與小數末位差異外，
#   有任何差異就不發布（結束碼 3；後兩項 2026-12-26 增訂），
#   該週略過、不算失敗；實質改版仍需專案負責人點名。
set -euo pipefail
ROOT=$(git rev-parse --show-toplevel)
SHA=$(git -C "$ROOT" rev-parse --short HEAD)
M="$ROOT/software_ai/map"
[ -f "$M/dist/index.html" ] || { echo "停止：找不到 dist/index.html，先跑 build_html.py 與 check_map.py" >&2; exit 1; }
python3 "$M/check_map.py" >/dev/null || { echo "停止：check_map.py 未通過" >&2; exit 1; }
VER=$(python3 -c "import json;print(json.load(open('$M/dist/data.json',encoding='utf-8'))['meta']['version'])")

if [ "${SOFTWARE_MAP_SCOPE:-}" = "events" ]; then
  git -C "$ROOT" fetch -q --depth=1 origin +gh-pages:refs/remotes/origin/gh-pages
  # 2026-12-03（Gemini S01-741-01）：除內嵌資料外，也比對 index.html 外殼與 models/*.html（本腳本會整批覆寫這兩者）
  SITE=$(mktemp -d)
  git -C "$ROOT" archive origin/gh-pages software_ai/index.html | tar -x -C "$SITE"
  if git -C "$ROOT" cat-file -e origin/gh-pages:software_ai/models 2>/dev/null; then
    git -C "$ROOT" archive origin/gh-pages software_ai/models | tar -x -C "$SITE"
  fi
  set +e
  python3 "$M/publish_scope_gate.py" "$SITE/software_ai/index.html" "$M/dist/data.json" --site "$SITE/software_ai" --root "$ROOT"; rc=$?
  set -e
  rm -rf "$SITE"
  if [ "$rc" -eq 3 ]; then echo "略過發布：本次內容超出每週授權範圍（近期重大事件），需專案負責人點名「發布」"; exit 3; fi
  [ "$rc" -eq 0 ] || { echo "停止：範圍檢查無法執行" >&2; exit 1; }
fi

python3 - "$ROOT" <<'PY'
import json, os, sys
root = sys.argv[1]
d = json.load(open(os.path.join(root, "software_ai/map/dist/data.json"), encoding="utf-8"))
x = json.load(open(os.path.join(root, "software_ai/map/data/models_extract.json"), encoding="utf-8"))["models"]
missing = [tk for tk, m in d["models"].items() if m.get("link") and not os.path.exists(os.path.join(root, x[tk]["html"]["file"]))]
if missing:
    print("停止：模型 HTML 來源檔不存在：", *missing, sep="\n  ", file=sys.stderr); sys.exit(1)
print("模型檔檢查通過")
PY

WT=$(mktemp -d)
git -C "$ROOT" fetch -q --depth=1 origin +gh-pages:refs/remotes/origin/gh-pages
git -C "$ROOT" worktree add -q --detach "$WT" origin/gh-pages
trap 'git -C "$ROOT" worktree remove --force "$WT" >/dev/null 2>&1 || true' EXIT
# 只清地圖自己的檔案；保留站上 software_ai/ 底下其他成品（例如 adoptonomics/，閱讀頁由 tools/nomics_pages/publish_nomics_pages.sh 發布）
rm -rf "$WT/software_ai/index.html" "$WT/software_ai/models"
mkdir -p "$WT/software_ai/models"
cp "$M/dist/index.html" "$WT/software_ai/index.html"
python3 - "$ROOT" "$WT" <<'PY'
import json, os, shutil, sys
root, wt = sys.argv[1], sys.argv[2]
d = json.load(open(os.path.join(root, "software_ai/map/dist/data.json"), encoding="utf-8"))
x = json.load(open(os.path.join(root, "software_ai/map/data/models_extract.json"), encoding="utf-8"))["models"]
n = 0
for tk, m in d["models"].items():
    if m.get("link"):
        shutil.copy2(os.path.join(root, x[tk]["html"]["file"]), os.path.join(wt, "software_ai", m["link"]))   # models/<資料夾>.html
        n += 1
print("已複製模型 HTML：", n, "家")
PY
cd "$WT"
git add -A
git -c user.name="Claude" -c user.email="noreply@anthropic.com" commit -q -m "發布 AI 軟體地圖 $VER（來源 main $SHA；只更新 software_ai/）" -m "${PUBLISH_TRAILER:-Co-Authored-By: Claude <noreply@anthropic.com>}"
git push -q origin HEAD:gh-pages
echo "已發布 AI 軟體地圖 $VER 到 gh-pages software_ai/（來源 $SHA）：$(git rev-parse --short HEAD)"
