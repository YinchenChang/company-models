#!/bin/bash
# 每週換價：全部模型依 markets/prices/closes_latest.csv 重建（Andy 2026-11-30：每週一次、自動發布）。
# 用法：bash tools/weekly_px/run.sh <工作資料夾> [並行數，預設 4] [步驟：all／snap／build，預設 all] [分片 i/n，只用於 snap]
#   GitHub Actions 把快照拆成多個分片並行（snap），再在一個 job 做 build。
# 步驟：
#   1. 各模型快照重跑（有 sens_<資料夾>.py → 敏感度快照；有 coord_alt.json → tools/coord/alt_run.py）
#   2. siliconomics/tools/cascade.sh 三輪（第 1 輪後更新治理快照）（與 CI ai-semis-build 同順序：建檔 → LibreOffice 重算 → 有差異就覆寫 dist）
#   3. 有變動的模型重產 HTML（tools/company_html/build_company_html.py；html.json 沿用已提交版本）
#   4. markets/overview/extract.py
# 建置程式在存檔前呼叫 tools/weekly_px/hook.py 換價，所以這裡不直接改任何儲存格。
# 不需要 AI、不需要 API 額度；在 GitHub Actions（公開 repo 免費）或本機都可跑。
set -u
cd "$(dirname "$0")/../.."
export PYTHONDONTWRITEBYTECODE=1
W=${1:?需要工作資料夾}; N=${2:-4}; STEP=${3:-all}; SHARD=${4:-0/1}
mkdir -p "$W/log"
grep -oE '^\s+"[a-z0-9_]+\|python3 [^"]+\|[^"]+"' .github/workflows/ai-semis-build.yml | sed -E 's/^\s+"//; s/"$//' | cut -d'|' -f1 > "$W/targets.txt"

snap() {   # $1＝資料夾
  f=$1; W=$2
  export LO_PROFILE=file:///tmp/lo_wpx_$f
  if ls "$f"/sens_*.py >/dev/null 2>&1; then
    for s in "$f"/sens_*.py; do
      # 少數程式自己加 file:// 前綴（例：vrt），要給純路徑
      if grep -q "file://{os.environ" "$s"; then LP=/tmp/lo_wpx_$f; else LP=file:///tmp/lo_wpx_$f; fi
      LO_PROFILE=$LP python3 "$s" "/tmp/wpx_sens_$f" > "$W/log/$f.sens.txt" 2>&1 || echo "SENS_FAIL $f"
    done
  fi
  if [ -f "$f/coord_alt.py" ]; then          # 自帶另一側讀數程式者（NVIDIA）用自己的
    python3 "$f/coord_alt.py" "/tmp/wpx_coord_$f" > "$W/log/$f.coord.txt" 2>&1 || echo "COORD_FAIL $f"
  elif [ -f "$f/coord_alt.json" ]; then
    python3 tools/coord/alt_run.py "$f" "/tmp/wpx_coord_$f" > "$W/log/$f.coord.txt" 2>&1 || echo "COORD_FAIL $f"
  fi
  echo "SNAP $f"
}
export -f snap

# 1. 快照（只跑有換價清單的模型；彼此獨立，並行）
if [ "$STEP" != build ]; then
  i=${SHARD%/*}; n=${SHARD#*/}
  for f in $(cat "$W/targets.txt"); do [ -f "$f/px_inputs.json" ] && echo "$f"; done | awk -v i="$i" -v n="$n" '(NR-1)%n==i' > "$W/folders.txt"
  xargs -P "$N" -I{} bash -c 'snap {} '"$W" < "$W/folders.txt"
  [ "$STEP" = snap ] && { echo DONE; exit 0; }
fi

# 2. cascade：第 1 輪換價 → 更新治理快照（gov_snapshot.json，英特爾）→ 第 2 輪帶入快照 → 第 3 輪必須全部 SAME（已收斂）
for r in 1 2 3; do
  WEEKLY_PX_STRICT=1 bash siliconomics/tools/cascade.sh "$W/c$r" > "$W/cascade$r.txt" 2>&1
  echo "cascade 第 $r 輪：$(grep -c '^CHANGED' "$W/cascade$r.txt") 家變動；$(grep -c 'FAIL' "$W/cascade$r.txt") 家失敗"
  if [ "$r" = 1 ]; then python3 tools/weekly_px/gov_refresh.py || echo "GOV_REFRESH FAIL"; fi   # 失敗要讓 workflow 的 FAIL 檢查攔到（S01-729-03）
done
grep 'FAIL' "$W/cascade1.txt" "$W/cascade2.txt" "$W/cascade3.txt"

# 3. HTML（全部目標都重產：下游 HTML 會帶上游的 build_id，例 AMD、Broadcom 帶 NVIDIA；每家約 0.4 秒）
for f in $(cat "$W/targets.txt"); do
  [ -f "$f/html.json" ] || continue
  # html.json 沿用已提交版本（各公司的 gen_html_json.py 綁定特定版號，不在每週流程重跑）；
  # 頁面數字一律由 build_company_html.py 從新 xlsx 抽出，是否一致由 check_company_html.py 把關
  python3 tools/company_html/build_company_html.py "$f" > /dev/null 2>&1 || echo "HTML_FAIL $f"
done

# 4. 產業總表抽數
python3 markets/overview/extract.py > /dev/null 2>&1 || echo "OVERVIEW_FAIL"

# 5. 敏感度快照防呆（低／高案例不可以大面積等於基準；2026-12-13）
python3 tools/weekly_px/check_sens_flat.py || echo "SENS_FLAT_FAIL"
echo DONE
