#!/usr/bin/env bash
# physical_ai 現行成品的 Excel 具名範圍檢查（2026-12-06）
#
# 為什麼：Microsoft Excel 會把「像儲存格位址」的名稱當成位址。
#   A1 形（fix26、gm26：1–3 個字母接數字）→ 重算結果改變；
#   R1C1 形（c35_A、r9m26：R 或 C 緊接數字）→ 開檔觸發修復、公式被改成固定值。
#   LibreOffice 與 CI 都看不出來。
# 共用工具 tools/model_governance/excel_names.py 的 --all 依設計不掃 physical_ai/，所以本專案自己掃。
#
# 用法（在 repo 根目錄）：
#   bash physical_ai/check_excel_names.sh          # 檢查；有不相容名稱時結束碼 1
#   bash physical_ai/check_excel_names.sh --fix    # 就地修正（名稱前加底線；只改活頁簿 XML，快取值不變）
# 修正後要重產該模型的 HTML（tools/company_html/build_company_html.py physical_ai/<公司>），
# 因為 HTML 內嵌 xlsx 雜湊指紋。
#
# 規則：任何 physical_ai 模型存進 dist/ 之後、提交之前，跑一次本檢查。
set -euo pipefail
cd "$(git rev-parse --show-toplevel)"
mode="--check"
[ "${1:-}" = "--fix" ] && mode="--fix"
mapfile -d '' files < <(find physical_ai -name "*.xlsx" -path "*dist*" -not -path "*_待刪除*" -print0 | sort -z)
if [ "$mode" = "--fix" ]; then
  for f in "${files[@]}"; do python3 tools/model_governance/excel_names.py --fix "$f"; done
else
  python3 tools/model_governance/excel_names.py --check "${files[@]}"
fi
