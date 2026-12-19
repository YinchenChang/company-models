"""輸入表（2026-12-19 起）：SRC_OAI 與 Inputs 每一列的值、區間、標記、來源等欄由 data/inputs/*.csv 擁有。

依據：規則檔《範圍_AI供應鏈》第 28 條（資料以 CSV 儲存、計算由程式執行）。
v05_map.build_map() 仍照舊依 v0.5 JSON 與遷移規則組出每一列（ID、去處、對照表都靠它），最後一步改由本模組把每一列換成輸入表的內容：
改輸入一律改 CSV；v05_map 裡的常數只剩「首次搬家時匯出輸入表」的用途。
  TEXTDB_INPUTS_EXPORT=1 python3 builder/build.py …   依 v05_map 現況重新匯出輸入表（只在搬家或加新列時用）
檢查：兩邊的 ID 與順序必須完全相同（加列、刪列要同時改 v05_map 與 CSV），否則建置中止。
格式：tools/textdb/rows_csv.py（數字、日期、文字的寫法；trace_chain、cl 是 JSON 欄）。
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
sys.path.append(str(REPO.parent / "tools" / "textdb"))
import rows_csv  # noqa: E402

FILES = {"src_rows": (REPO / "data" / "inputs" / "src.csv", ("cl", "source_raw")),
         "inp_rows": (REPO / "data" / "inputs" / "inp.csv", ())}


def own(R):
    for attr, (path, sparse) in FILES.items():
        rows = getattr(R, attr)
        if os.environ.get("TEXTDB_INPUTS_EXPORT") == "1":
            path.parent.mkdir(parents=True, exist_ok=True)
            rows_csv.dump(rows, path, sparse=sparse)
            print(f"輸入表已匯出：{path.relative_to(REPO.parent)}（{len(rows)} 列）")
            continue
        if not path.exists():
            sys.exit(f"找不到輸入表 {path}（要重新匯出請設 TEXTDB_INPUTS_EXPORT=1 跑一次建置）")
        table = rows_csv.load(path, sparse=sparse)
        if [r["id"] for r in table] != [r["id"] for r in rows]:
            a, b = [r["id"] for r in table], [r["id"] for r in rows]
            sys.exit(f"{path.name} 的列與 v05_map 不一致（CSV {len(a)} 列、程式 {len(b)} 列；只在一邊：{sorted(set(a) ^ set(b))[:10]}）")
        for r, t in zip(rows, table):
            r.clear()
            r.update(t)
    return R
