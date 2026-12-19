#!/usr/bin/env python3
"""智譜每週換價（2026-12-17 接入 tools/weekly_px；由 tools/weekly_px/run_buyers.sh 呼叫，也可單獨執行）。

只換價格：智譜現價（2513.HK）與同業 MiniMax（0100.HK）報價換成 markets/prices/closes_latest.csv 的最新收盤
（builder/build.py 的 _weekly_px：先放回 2026-11-20 錨點，再由 tools/weekly_px/hook.py 換價）。其餘輸入不動：
Tokenomics 固定在 v0.1.9 建置用的提交 f2907cf、OpenAI 固定 v0.6.2、讀取日沿用 v0.1.9（README「v0.1.9」節）。

步驟（與 v0.1.8 px1120 相同順序）：
  1. 重建（換價；輸入只讀 data/inputs/*.csv，2026-12-19 起不再以前一版 xlsx 為底稿）
  2. tools/val_snapshots.py scen（讀上一步成品）→ 重建（情境 A／C 快照寫入 Val）
  3. tools/val_snapshots.py sens（讀上一步成品）→ 重建（敏感度快照寫入 Val）
  4. 覆寫 model/<CURRENT>，換過的 SRC_ZP 價格列的值回寫 data/inputs/src.csv
     （tests/parity/test_builder.py 要求兩者一致），tools/build_html_v13.py 重產 dist（xlsx 與兩份 HTML）
最新收盤與錨點相同時，結果與現行檔只差 Coord 頁的 Wattonomics 對照快照標籤（本模型不讀 Wattonomics）。

用法（repo 根目錄或 zhipu/ 皆可）：python3 zhipu/tools/weekly_px.py
環境變數 TOKENOMICS_DIR：已 checkout 的 Tokenomics（HEAD 必須是 f2907cf）；未設時自動 clone 到暫存資料夾。
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

Z = Path(__file__).resolve().parent.parent
TK_SHA = "f2907cf"
OAI = Z.parent / "openai" / "model" / "archive" / "20261022_OpenAI_v0.6.2.xlsx"
ARGS = ["--date", "2026-10-22", "--tk-date", "2026-12-13", "--oai-ref", "main@f645e19"]


def run(cmd):
    print("+", " ".join(map(str, cmd)), flush=True)
    subprocess.run([str(c) for c in cmd], check=True, cwd=Z)


def tokenomics():
    d = os.environ.get("TOKENOMICS_DIR")
    if not d:
        d = tempfile.mkdtemp(prefix="tk_")
        run(["git", "clone", "-q", "https://github.com/YinchenChang/Tokenomics", d])
        run(["git", "-C", d, "checkout", "-q", TK_SHA])
    head = subprocess.run(["git", "-C", d, "rev-parse", "--short=7", "HEAD"], capture_output=True, text=True, check=True).stdout.strip()
    if head != TK_SHA:
        sys.exit(f"Tokenomics 必須固定在 {TK_SHA}（v0.1.9 建置用），目前是 {head}；換 Tokenomics 版本屬模型改版，不在每週換價範圍")
    return d


def writeback_csv(model):
    """把換過價的 SRC_ZP 列（px_inputs.json 的 value 項）的值回寫輸入表 data/inputs/src.csv，只改 value 欄。
    期間（H 欄）不回寫：builder 由輸入表寫入 H 欄，hook 要在那裡找到 2026-11-20 錨點日期再換成最新日；
    值（D 欄）則由 builder 的 _weekly_px 每次先放回錨點，所以輸入表的值換成最新收盤不影響下次建置。"""
    import openpyxl
    sys.path.append(str(Z.parent / "tools" / "textdb"))
    import rows_csv
    ws = openpyxl.load_workbook(model)["SRC_ZP"]
    man = json.load(open(Z / "px_inputs.json", encoding="utf-8"))
    cp = Z / "data" / "inputs" / "src.csv"
    rows = rows_csv.load(cp, sparse=("supersedes",))
    by_id = {r["id"]: r for r in rows}
    for it in man["items"]:
        if it["sheet"] != "SRC_ZP" or it["kind"] != "value":
            continue
        r = int(re.sub(r"\D", "", it["cell"]))
        sid, val = ws.cell(r, 1).value, ws.cell(r, 4).value
        if sid not in by_id:
            sys.exit(f"輸入表找不到 {sid}")
        by_id[sid]["value"] = val
    rows_csv.dump(rows, cp, sparse=("supersedes",))


def main():
    cur = (Z / "model" / "CURRENT").read_text(encoding="utf-8").strip()
    model = Z / "model" / cur
    tk = tokenomics()
    wd = Path(tempfile.mkdtemp(prefix="zhipu_wpx_"))
    build = [sys.executable, "builder/build.py", "--tk-dir", tk, "--oai-xlsx", OAI] + ARGS
    prev = model
    for i, step in enumerate((None, "scen", "sens")):
        if step:
            run([sys.executable, "tools/val_snapshots.py", step, prev])
        out = wd / f"{i}_{cur}"
        run(build + ["--out", out])
        prev = out
    shutil.copyfile(prev, model)
    writeback_csv(model)
    run([sys.executable, "tools/build_html_v13.py"])
    print("zhipu weekly_px OK", model)


if __name__ == "__main__":
    main()
