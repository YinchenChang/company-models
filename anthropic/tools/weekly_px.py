#!/usr/bin/env python3
"""Anthropic 每週換價（2026-12-21 接入 tools/weekly_px；由 tools/weekly_px/run_buyers.sh 呼叫，也可單獨執行）。

只換價格：現價（ANT）與五家同業（DDOG、PLTR、CRWD、NET、SNOW）換成 markets/prices/closes_latest.csv 的最新收盤
（builder/build.py 的 weekly_px＋px_inputs.json）。同業倍數、目標價、上檔空間、評等由活頁簿公式跟著重算。其餘輸入不動：
Tokenomics 固定 f2907cf、OpenAI 固定 v0.6.4（v0.2.6 的建置輸入）；換這兩個屬模型改版。

步驟：重建（換價）→ 情境快照 → 重建 → 敏感度快照 → 重建 → 覆寫 model/<CURRENT> → 重產 dist（xlsx、兩份 HTML）。
用法：python3 anthropic/tools/weekly_px.py；環境變數 TOKENOMICS_DIR＝已 checkout 的 Tokenomics（未設時自動 clone）。
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl

A = Path(__file__).resolve().parent.parent
TK_SHA = "f2907cf"
OAI = A.parent / "openai" / "model" / "archive" / "20261029_OpenAI_v0.6.4.xlsx"


def run(cmd):
    print("+", " ".join(map(str, cmd)), flush=True)
    subprocess.run([str(c) for c in cmd], check=True, cwd=A)


def tokenomics():
    src = os.environ.get("TOKENOMICS_DIR") or "https://github.com/YinchenChang/Tokenomics"
    d = tempfile.mkdtemp(prefix="tk_")      # 另開一份，不動別家共用的 checkout
    run(["git", "clone", "-q", src, d])
    run(["git", "-C", d, "checkout", "-q", TK_SHA])
    return d


def main():
    cur = (A / "model" / "CURRENT").read_text(encoding="utf-8").strip()
    model = A / "model" / cur
    link = openpyxl.load_workbook(model, read_only=True, data_only=True)["OAI_Link"]
    commit, date = link["B6"].value, str(link["B7"].value)
    tk = tokenomics()
    wd = Path(tempfile.mkdtemp(prefix="ant_wpx_"))
    prev = None
    for i, tool in enumerate((None, "val_snapshots.py", "val_sens.py")):
        if tool:
            run([sys.executable, f"tools/{tool}", prev])
        out = wd / str(i) / cur          # 檔名與現行檔相同（快照記錄檔名）
        out.parent.mkdir()
        run([sys.executable, "builder/build.py", "--tk-dir", tk, "--oai-xlsx", OAI, "--oai-commit", commit, "--date", date, "--out", out])
        prev = out
    shutil.copyfile(prev, model)
    run([sys.executable, "tools/build_html.py"])
    base = next((A / "dist").glob("*_Anthropic收支模型_v*.xlsx"))
    run([sys.executable, "tools/build_html_v2.py", "--html", base.with_suffix(".html"), "--xlsx", base,
         "--out", A / "dist" / (base.stem.replace("收支模型", "個股模型") + ".html")])
    shutil.rmtree(wd, ignore_errors=True)
    shutil.rmtree(tk, ignore_errors=True)
    print("anthropic weekly_px OK", model)


if __name__ == "__main__":
    main()
