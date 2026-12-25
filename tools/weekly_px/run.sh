#!/bin/bash
# 每週換價：全部模型依 markets/prices/closes_latest.csv 重建（Andy 2026-11-30：每週一次、自動發布）。
# 用法：bash tools/weekly_px/run.sh <工作資料夾> [並行數，預設 4] [步驟：all／snap／build，預設 all] [分片 i/n，只用於 snap]
#   GitHub Actions 把快照拆成多個分片並行（snap），再在一個 job 做 build。
# 步驟：
#   1. 各模型快照重跑（有 sens_<資料夾>.py → 敏感度快照；有 coord_alt.json → tools/coord/alt_run.py；有 readings.json → kyec/readings.py「合理讀法並列」）
#   2. siliconomics/tools/cascade.sh 三輪（第 1 輪後更新治理快照，並補跑因上游換價而過期的快照）（與 CI ai-semis-build 同順序：建檔 → LibreOffice 重算 → 有差異就覆寫 dist）
#   3. 有變動的模型重產 HTML（tools/company_html/build_company_html.py；html.json 沿用已提交版本）
#   4. markets/overview/extract.py
# 建置程式在存檔前呼叫 tools/weekly_px/hook.py 換價，所以這裡不直接改任何儲存格。
# 不需要 AI、不需要 API 額度；在 GitHub Actions（公開 repo 免費）或本機都可跑。
# 一檔失敗只隔離那一檔（2026-12-19；Andy 2026-11-30「一檔有問題只隔離那一檔，不擋整週發布」延伸到建置）：
#   快照、建置（BUILD／CALC／NAMES）、HTML 失敗的模型，資料夾還原成已提交版本（沿用上週價格），記入 build/weekly_skip/*.csv，
#   印 SKIP <資料夾>；其他模型照常。治理快照、產業總表、敏感度防呆等全體步驟失敗仍印 FAIL（workflow 整週停下）。
#   隔離家數是否過多（超過一成整週停下）由 tools/weekly_px/skip_report.py 判斷。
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
      LO_PROFILE=$LP python3 "$s" "/tmp/wpx_sens_$f" > "$W/log/$f.sens.txt" 2>&1 || { skip "$f" 敏感度快照 "$W/log/$f.sens.txt"; return 0; }
    done
  fi
  if [ -f "$f/coord_alt.py" ]; then          # 自帶另一側讀數程式者（NVIDIA）用自己的
    python3 "$f/coord_alt.py" "/tmp/wpx_coord_$f" > "$W/log/$f.coord.txt" 2>&1 || { skip "$f" 三層協調快照 "$W/log/$f.coord.txt"; return 0; }
  elif [ -f "$f/coord_alt.json" ]; then
    python3 tools/coord/alt_run.py "$f" "/tmp/wpx_coord_$f" > "$W/log/$f.coord.txt" 2>&1 || { skip "$f" 三層協調快照 "$W/log/$f.coord.txt"; return 0; }
  fi
  if [ -f "$f/readings.json" ]; then        # 京元電、Amkor、世芯：先以新收盤建一份，再逐項整本重算（2026-12-25）
    R=/tmp/wpx_readings_$f; rm -rf "$R"; mkdir -p "$R/out"
    { python3 "$f/build_$f.py" "$R/$f.xlsx" \
      && soffice "-env:UserInstallation=$LO_PROFILE" --headless --calc --convert-to xlsx:"Calc MS Excel 2007 XML" --outdir "$R/out" "$R/$f.xlsx" \
      && python3 kyec/readings.py "$f" "$R/out/$f.xlsx"; } > "$W/log/$f.readings.txt" 2>&1 || { skip "$f" 合理讀法快照 "$W/log/$f.readings.txt"; return 0; }
  fi
  echo "SNAP $f"
}
skip() {   # $1＝資料夾、$2＝階段、$3＝紀錄檔：資料夾還原成已提交版本，記入隔離清單（各程序寫自己的檔，並行安全）
  git checkout -q HEAD -- "$1" && git clean -fdq -- "$1"
  mkdir -p build/weekly_skip
  echo "$1,$2,$3" > "build/weekly_skip/${1//\//_}.$(echo "$2" | md5sum | cut -c1-6).csv"
  echo "SKIP $1（$2；$3）"
}
export -f skip
export -f snap

# 1. 快照（只跑有換價清單的模型；彼此獨立，並行）
if [ "$STEP" != build ]; then
  i=${SHARD%/*}; n=${SHARD#*/}
  for f in $(cat "$W/targets.txt"); do [ -f "$f/px_inputs.json" ] && echo "$f"; done | awk -v i="$i" -v n="$n" '(NR-1)%n==i' > "$W/folders.txt"
  xargs -P "$N" -I{} bash -c 'snap {} '"$W" < "$W/folders.txt"
  [ "$STEP" = snap ] && { echo DONE; exit 0; }
fi

# 前一步（快照分片、算力買賣方）已隔離的資料夾
pre_skip() { cat build/weekly_skip/*.csv 2>/dev/null | cut -d, -f1 | sort -u; }

# 2. cascade：第 1 輪換價 → 更新治理快照（gov_snapshot.json，英特爾）→ 第 2 輪帶入快照 → 第 3 輪必須全部 SAME（已收斂）
for r in 1 2 3; do
  WEEKLY_PX_STRICT=1 bash siliconomics/tools/cascade.sh "$W/c$r" > "$W/cascade$r.txt" 2>&1
  echo "cascade 第 $r 輪：$(grep -c '^CHANGED' "$W/cascade$r.txt") 家變動；$(grep -c 'FAIL' "$W/cascade$r.txt") 家失敗"
  if [ "$r" = 1 ]; then python3 tools/weekly_px/gov_refresh.py || echo "GOV_REFRESH FAIL"; fi   # 失敗要讓 workflow 的 FAIL 檢查攔到（S01-729-03）
  # 快照在 cascade 之前跑，讀的是其他公司上週的成品（例：緯創讀緯穎的現價與估值）；上游換價後快照狀態變 STALE 的，補跑一次，
  # 第 2 輪帶入。不補跑時 verify.py 會因 STALE 擋下整週（2026-12-25 以模擬股價預演抓到）
  if [ "$r" = 1 ]; then
    python3 tools/weekly_px/stale_folders.py > "$W/resnap.txt" || echo "STALE_SCAN FAIL"
    [ -s "$W/resnap.txt" ] && { echo "補跑快照：$(tr '\n' ' ' < "$W/resnap.txt")"; xargs -P "$N" -I{} bash -c 'snap {} '"$W" < "$W/resnap.txt"; }
  fi
done
# 建置失敗（BUILD_FAIL／CALC_FAIL／NAMES_FAIL <名>）只隔離該模型：dist 本來就沒被覆寫，再把資料夾整個還原（第 1 輪若曾覆寫也一併回復）
for r in 1 2 3; do grep -E '^[A-Z]+_FAIL ' "$W/cascade$r.txt" | while read -r tag name; do
  d=$(awk -F'|' -v n="$name" '$1==n{print $3}' <(grep -oE '^\s+"[a-z0-9_]+\|python3 [^"]+\|[^"]+"' .github/workflows/ai-semis-build.yml | sed -E 's/^\s+"//; s/"$//'))
  d=${d%/dist}; d=${d:-$name}
  # 沒有換價清單的上游（橋接表、網通、設備、記憶體市場等）失敗會影響一整串下游：屬全體問題，整週停下
  if [ ! -f "$d/px_inputs.json" ]; then echo "CASCADE_FAIL $name（第 $r 輪 $tag；上游，不隔離）"; continue; fi
  skip "$d" "cascade 第 $r 輪 ${tag%_FAIL}" "$W/c$r/$name.err"
done; done
# 前一步隔離的資料夾：cascade 已用新收盤重建，還原成已提交版本（快照沒跟著換，不能只換一半）
for d in $(pre_skip); do [ -d "$d" ] && git checkout -q HEAD -- "$d" && git clean -fdq -- "$d"; done

# 3. HTML（全部目標都重產：下游 HTML 會帶上游的 build_id，例 AMD、Broadcom 帶 NVIDIA；每家約 0.4 秒）
SKIPPED=" $(pre_skip | tr '\n' ' ') "
for f in $(cat "$W/targets.txt"); do
  [ -f "$f/html.json" ] || continue
  case "$SKIPPED" in *" $f "*) continue ;; esac
  # html.json 沿用已提交版本（各公司的 gen_html_json.py 綁定特定版號，不在每週流程重跑）；
  # 頁面數字一律由 build_company_html.py 從新 xlsx 抽出，是否一致由 check_company_html.py 把關
  python3 tools/company_html/build_company_html.py "$f" > "$W/log/$f.html.txt" 2>&1 || skip "$f" HTML "$W/log/$f.html.txt"
done

# 4. 產業總表抽數
python3 markets/overview/extract.py > /dev/null 2>&1 || echo "OVERVIEW_FAIL"

# 5. 敏感度快照防呆（低／高案例不可以大面積等於基準；2026-12-13）
python3 tools/weekly_px/check_sens_flat.py || echo "SENS_FLAT_FAIL"
echo DONE
