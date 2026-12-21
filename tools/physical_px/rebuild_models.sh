#!/usr/bin/env bash
# 實體 AI 個股模型每週以新收盤重算（2026-12-21 起；physical-px.yml 在 update_prices.py 之後、地圖重建之前呼叫）。
# 範圍：physical_ai/*/px_inputs.json 所列模型（Tesla 由 weekly-px 處理，不在此列）。
# 每檔：build_with_px.py（換價後重建活頁簿）→ excel_names.py --fix（Excel 不相容名稱；physical_ai/check_excel_names.sh）→ check_inputs_vs_dist.py --fix（輸入表裡由程式產生的副本，如隨同業收盤變的區間端點）→ gen_html_json.py → build_company_html.py → check_company_html.py。
# 一檔失敗只隔離該檔：資料夾還原成已提交版本（目標價沿用上一版），記入 /tmp/physical_models_skipped.txt；
# 失敗超過一成（含）時整份停下（回傳 1），不推 main、不發布。
set -u
cd "$(dirname "$0")/../.."
fails=(); n=0
for j in physical_ai/*/px_inputs.json; do
  f=$(basename "$(dirname "$j")")
  [ "$f" = tesla ] && continue
  n=$((n+1))
  echo "::group::$f"
  if python3 tools/physical_px/build_with_px.py "$f" \
     && ( for x in physical_ai/"$f"/dist/*.xlsx; do python3 tools/model_governance/excel_names.py --fix "$x" || exit 1; done ) \
     && python3 tools/textdb/check_inputs_vs_dist.py --fix "physical_ai/$f" > /dev/null \
     && python3 "physical_ai/$f/gen_html_json.py" \
     && python3 tools/company_html/build_company_html.py "physical_ai/$f" \
     && python3 tools/company_html/check_company_html.py "physical_ai/$f"; then
    echo "ok $f"
  else
    echo "::warning::$f 重算失敗，沿用上一版"
    git checkout -- "physical_ai/$f" && git clean -fdq "physical_ai/$f"
    fails+=("$f")
  fi
  echo "::endgroup::"
done
printf '%s\n' "${fails[@]:-}" > /tmp/physical_models_skipped.txt
echo "重算 $n 檔，失敗 ${#fails[@]} 檔：${fails[*]:-無}"
lim=$(( (n + 9) / 10 ))
[ "${#fails[@]}" -lt "$lim" ] || { echo "失敗達一成以上，整份停下"; exit 1; }
