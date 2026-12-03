#!/bin/bash
# 每週換價：重建一家個股模型（敏感度、反解一併重跑），市場輸入讀 data/ 下最新一份資料檔。
# 用法：bash software_ai/data/tools/weekly/run_one.sh <公司資料夾> [暫存根目錄，預設 /tmp/swai_wpx]
# 各公司建置腳本用的環境變數名稱不一，這裡全部給（多給的會被忽略）。影響拆解（DECOMP）是改版當時的紀錄，不重跑。
# 建置後把 _待刪除/ 還原成 git 上的內容（有些建置程式會把同版成品搬進去，造成複本）。
set -uo pipefail
ROOT="$(cd "$(dirname "$0")/../../../.." && pwd)"; cd "$ROOT"
S=${1:?需要公司資料夾}; BASE=${2:-/tmp/swai_wpx}; W="$BASE/$S"
MK=$(python3 -c "import json,sys;print(json.load(open('software_ai/data/tools/weekly/targets.json',encoding='utf-8'))['targets'][sys.argv[1]]['make'])" "$S") || exit 2
rm -rf "$W"; mkdir -p "$W/wd" "$W/tmp" "$W/lo"
export PYTHONDONTWRITEBYTECODE=1 SENS=1 KREQ=1 REV=1 DECOMP=0 WEEKLY_PX=1 JOBS=${JOBS:-1}
export WD="$W/wd" TMPDIR="$W/tmp" LO_PROFILE="$W/lo" LO="$W/lo" LOPROF="$W/lo" SWAI_LO_PROFILE="$W/lo" ZS_SCRATCH="$W/zs"
[ -n "${TOKENOMICS_DIR:-}" ] && export TOKENOMICS="$TOKENOMICS_DIR"
bash "software_ai/$S/$MK" > "$W/build.log" 2>&1; rc=$?
# _待刪除/ 還原：未追蹤的複本刪掉、被改動或刪除的已追蹤檔還原
git ls-files -o --exclude-standard -z -- "software_ai/$S" | while IFS= read -r -d '' f; do case "$f" in */_待刪除/*) rm -f -- "$f";; esac; done
git ls-files -m -d -z -- "software_ai/$S" | while IFS= read -r -d '' f; do case "$f" in */_待刪除/*) git checkout -q -- "$f";; esac; done
if [ $rc -ne 0 ]; then echo "BUILD_FAIL $S（結束碼 $rc）"; tail -25 "$W/build.log"; exit 1; fi
echo "BUILD_OK $S"
