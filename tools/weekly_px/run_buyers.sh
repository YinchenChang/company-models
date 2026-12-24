#!/bin/bash
# 每週換價：算力買賣方的上市個股（2026-12-17 接入：Alphabet、Amazon、Microsoft、Nebius、CoreWeave、智譜；2026-12-18 加 SpaceX、Tesla；2026-12-21 加 Qualcomm、Amphenol、Celestica、Anthropic；2026-12-24 加 MiniMax；2026-12-25 加 Oracle）。
# 這幾家的建置流程和硬體供應鏈不同（各自的 make 腳本：建置 → 重算 → 核對 → HTML；敏感度與反向 DCF 是另跑的整本重算快照），
# 不在 ai-semis-build 的 cascade 清單裡，所以另用本腳本：
#   1. 快照重跑（不設 WEEKLY_PX_STRICT：敏感度案例會改輸入，換價清單對不上的格依設計略過）
#   2. 正式建置（WEEKLY_PX_STRICT=1：錨點對不上就報錯，不猜）＋該家 make 腳本內建的全部核對與 HTML
# 一家失敗只隔離那一家（2026-12-19）：印 BUYERS_FAIL <資料夾>，把該家這次改過的檔還原（沿用上週版本），
#   並把資料夾記入 build/weekly_skip/buyers.csv；其他家照常。整週要不要停由 workflow 的 weekly 工作依隔離家數決定。
#   做法：每家開始前把工作樹 git add -A 存成檢查點；失敗時 git checkout -- . 與 git clean -fdq 回到檢查點，
#   所以前面成功的幾家不受影響。
# 用法：bash tools/weekly_px/run_buyers.sh <工作資料夾> [資料夾 …]（省略＝全部）
# 需要：python3＋openpyxl、numpy、python-docx、bs4、pyyaml；soffice（CI 用 tools/textdb/bin 的替身）；
#       智譜另需 Tokenomics 與 OpenAI 的固定版本（見 zhipu/tools/weekly_px.py）。
set -u
cd "$(dirname "$0")/../.."
export PYTHONDONTWRITEBYTECODE=1
W=${1:?需要工作資料夾}; shift
mkdir -p "$W/log"
ALL="alphabet amazon microsoft nebius coreweave zhipu anthropic spacex tesla qualcomm amphenol celestica meta minimax oracle"
LIST=${*:-$ALL}

snap() {
  case $1 in
    alphabet)  python3 alphabet/sens_v03.py "$W/sens_alphabet" alphabet/data/sens_v038_20261106.json ;;
    amazon)    python3 amazon/sens_v031.py "$W/sens_amazon" amazon/data/sens_v039_20261121.json ;;
    # Microsoft：C10 重解與變動拆解（attrib_v031.py）是重播舊版本，不隨換價重跑（px1113、px1120 同樣沿用 data/attrib_v031_20261029.json）
    microsoft) python3 microsoft/sens_v033.py ;;
    nebius)    python3 nebius/scripts/sens_v50.py --jobs "${JOBS:-2}" && python3 nebius/scripts/reverse_v50.py --jobs "${JOBS:-2}" ;;
    coreweave) python3 coreweave/scripts/sens_v50.py --jobs "${JOBS:-2}" && python3 coreweave/scripts/reverse_v50.py --jobs "${JOBS:-2}" ;;
    anthropic) true ;;   # Anthropic（2026-12-21 接入）：情境與敏感度快照在 anthropic/tools/weekly_px.py 內
    minimax)   true ;;   # MiniMax（2026-12-24 接入）：情境與敏感度快照在 minimax/scripts/build_all.sh 內
    oracle)    true ;;   # Oracle（2026-12-25 接入）：敏感度、反向 DCF、壓力表在 oracle/scripts/weekly_px.py 內重跑
    zhipu)     true ;;   # 智譜的快照在 zhipu/tools/weekly_px.py 內
    # SpaceX（2026-12-18 接入）：支持現價所需 k 的反解與敏感度都是整本重算快照，隨現價重跑
    # 檔名由 make_v02.sh 的 VER、VDATE 決定，這裡讀同一行，不另寫死（v0.3 改版後這裡還寫舊檔名，換價後敏感度會過期；2026-12-25）
    spacex)    ( eval "$(grep -E '^VER=' spacex/make_v02.sh)"; python3 spacex/kreq_v02.py "$W/kreq_spacex" "spacex/data/kreq_${VT}.json" && python3 spacex/sens_v02.py "$W/sens_spacex" "spacex/data/sens_v${VT}_${VDATE}.json" ) ;;
    tesla)     true ;;   # Tesla（2026-12-18 接入）：Sens 快照在 build_tesla.py 內整本重算
    # Qualcomm（2026-12-21 接入）：敏感度是整本重算快照（純程式），隨現價重跑；現價與同業 P/E 在 model_qualcomm.py 讀最新收盤換算
    qualcomm)  python3 qualcomm/sens_qualcomm.py qualcomm/data/sens_v01.json ;;
    # Amphenol（2026-12-21 接入）：同 Qualcomm（純程式；現價與同業 P/E 在 model_amphenol.py 讀最新收盤換算）
    amphenol)  python3 amphenol/sens_amphenol.py amphenol/data/sens_v01.json ;;
    # Celestica（2026-12-21 接入）：同 Amphenol（純程式；現價與同業 P/E 在 model_celestica.py 讀最新收盤換算）；
    # 另有三層協調兩讀數快照 coord_alt.json（Coord 頁以現行加權目標價比對快照，不同即 STALE），隨現價以 tools/coord/alt_run.py 重跑
    celestica) python3 celestica/sens_celestica.py celestica/data/sens_v01.json && python3 tools/coord/alt_run.py celestica "$W/coord_celestica" ;;
    # Meta（2026-12-21 接入）：支持現價所需 k 的反解（約 20 次整本重算）與敏感度（約 110 次）隨現價重跑；現價日在 build_meta.py 以最新收盤日寫入
    meta)      python3 meta/kreq_v020.py "$W/kreq_meta" meta/data/kreq_v024.json && python3 meta/sens_v02.py "$W/sens_meta" meta/data/sens_v024_20261206.json ;;
  esac
}
build() {
  case $1 in
    alphabet)  bash alphabet/make_v03.sh ;;
    amazon)    bash amazon/make_v031.sh ;;
    microsoft) bash microsoft/make_v03.sh ;;
    nebius)    bash nebius/make_v1.sh ;;
    coreweave) bash coreweave/make_v5.sh ;;
    zhipu)     python3 zhipu/tools/weekly_px.py ;;
    minimax)   python3 minimax/scripts/weekly_px.py ;;
    oracle)    python3 oracle/scripts/weekly_px.py --jobs "${JOBS:-2}" ;;
    anthropic) python3 anthropic/tools/weekly_px.py ;;
    spacex)    bash spacex/make_v02.sh ;;
    tesla)     bash physical_ai/tesla/make_tesla.sh ;;
    qualcomm)  bash qualcomm/make_v01.sh ;;
    amphenol)  bash amphenol/make_v01.sh ;;
    celestica) bash celestica/make_v01.sh ;;
    meta)      bash meta/make_v02.sh ;;
  esac
}
folder() { case $1 in tesla) echo physical_ai/tesla ;; *) echo "$1" ;; esac; }
SKIP=build/weekly_skip/buyers.csv
mkdir -p build/weekly_skip; : > "$SKIP"
fail() {   # $1＝代號、$2＝階段、$3＝紀錄檔：還原到檢查點、記入隔離清單
  git checkout -q -- . && git clean -fdq -e build/
  echo "$(folder "$1"),$2,$3" >> "$SKIP"
  echo "BUYERS_FAIL $1（$2；$3）"
}
for f in $LIST; do
  s=$(date +%s)
  git add -A -- . ':!build'   # 檢查點
  if ! (unset WEEKLY_PX_STRICT; snap "$f") > "$W/log/$f.snap.txt" 2>&1; then fail "$f" 快照 "$W/log/$f.snap.txt"; continue; fi
  if ! (export WEEKLY_PX_STRICT=1 SENS=0 REV=0; build "$f") > "$W/log/$f.build.txt" 2>&1; then fail "$f" 建置或核對 "$W/log/$f.build.txt"; continue; fi
  echo "BUYERS_OK $f $(( $(date +%s) - s ))s"
done
git reset -q   # 檢查點只是暫存，不留在索引（workflow 用 git status 收集變動檔）
echo DONE
