#!/usr/bin/env python3
"""智譜每週換價（2026-12-17 接入 tools/weekly_px；由 tools/weekly_px/run_buyers.sh 呼叫，也可單獨執行）。

只換價格：智譜現價（2513.HK）與同業 MiniMax（0100.HK）報價換成 markets/prices/closes_latest.csv 的最新收盤
（builder/build.py 的 _weekly_px：先放回 2026-11-20 錨點，再由 tools/weekly_px/hook.py 換價）。其餘輸入不動：
Tokenomics 固定在 v0.1.9 建置用的提交 f2907cf、OpenAI 固定 v0.6.2、讀取日沿用 v0.1.9（README「v0.1.9」節）。

步驟（與 v0.1.8 px1120 相同順序）：
  1. 以現行 model/CURRENT 為 --base 重建（換價）
  2. tools/val_snapshots.py scen → 重建（情境 A／C 快照寫入 Val）
  3. tools/val_snapshots.py sens → 重建（敏感度快照寫入 Val）
  4. 覆寫 model/<CURRENT>，tools/build_html_v13.py 重產 dist（xlsx 與兩份 HTML）
最新收盤與錨點相同時，結果與現行檔只差 Coord 頁的 Wattonomics 對照快照標籤（本模型不讀 Wattonomics）。

用法（repo 根目錄或 zhipu/ 皆可）：python3 zhipu/tools/weekly_px.py
環境變數 TOKENOMICS_DIR：已 checkout 的 Tokenomics（HEAD 必須是 f2907cf）；未設時自動 clone 到暫存資料夾。
"""
from __future__ import annotations

import os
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


def main():
    cur = (Z / "model" / "CURRENT").read_text(encoding="utf-8").strip()
    model = Z / "model" / cur
    tk = tokenomics()
    wd = Path(tempfile.mkdtemp(prefix="zhipu_wpx_"))
    build = [sys.executable, "builder/build.py", "--tk-dir", tk, "--oai-xlsx", OAI] + ARGS
    base = model
    for i, step in enumerate((None, "scen", "sens")):
        if step:
            run([sys.executable, "tools/val_snapshots.py", step, base])
        out = wd / f"{i}_{cur}"
        run(build + ["--base", base, "--out", out])
        base = out
    shutil.copyfile(base, model)
    run([sys.executable, "tools/build_html_v13.py"])
    print("zhipu weekly_px OK", model)


if __name__ == "__main__":
    main()
