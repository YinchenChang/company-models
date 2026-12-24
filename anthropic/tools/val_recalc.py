#!/usr/bin/env python3
"""估值頁（Val）建置快照的共用工具：改 Inputs（藍字）→ LibreOffice 重算整本活頁簿 → 讀值。

只執行與讀取 Excel（CLAUDE.md 第 1 節：Python 不另寫計算）。tools/val_snapshots.py（情境 A／C）與 tools/val_sens.py（敏感度表）共用。
"""
from __future__ import annotations

import shutil
import sys
import tempfile
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "builder"))
from common import lo_recalc  # noqa: E402


def inputs_rows(wb):
    ws = wb["Inputs"]
    return {ws.cell(r, 14).value: r for r in range(5, ws.max_row + 1) if ws.cell(r, 14).value}


def recalc_with(model: Path, overrides: dict, tag: str) -> Path:
    """overrides：{Inputs key: 值、'lo'／'hi'（取該列低／高欄）或 (值, 低, 高)}。回傳重算後的 xlsx 路徑（暫存目錄）。"""
    wb = openpyxl.load_workbook(model)
    rows = inputs_rows(wb)
    ws = wb["Inputs"]
    for k, v in overrides.items():
        r = rows[k]
        if isinstance(v, (tuple, list)):          # (值, 低, 高)：三欄一起換
            ws[f"E{r}"].value, ws[f"F{r}"].value, ws[f"G{r}"].value = v
            continue
        if v == "lo":
            v = ws[f"F{r}"].value
        elif v == "hi":
            v = ws[f"G{r}"].value
        ws[f"E{r}"].value = v
    d = Path(tempfile.mkdtemp(prefix=f"val_{tag}_"))
    raw = d / f"{tag}.xlsx"
    wb.save(raw)
    out = lo_recalc(raw, d / "out")
    return out


def recalc_cells(model: Path, overrides: dict, cells: dict, tag: str) -> Path:
    """同 recalc_with，另把 cells（{工作表!儲存格: 值}）寫入後一起重算。"""
    wb = openpyxl.load_workbook(model)
    for k, v in cells.items():
        sh, ref = k.split("!")
        wb[sh][ref].value = v
    d = Path(tempfile.mkdtemp(prefix=f"valc_{tag}_"))
    tmp = d / "in.xlsx"
    wb.save(tmp)
    try:
        return recalc_with(tmp, overrides, tag)
    finally:
        shutil.rmtree(d, ignore_errors=True)


def full_target(model: Path, overrides: dict, scn: dict, names, tag: str = "full", extra: dict | None = None) -> dict:
    """三個情境都在 overrides 之下重算，再把情境 A、C 的來源列換成新結果，讀加權目標價等名稱。

    敏感度表原本只動情境 B（A、C 是快照），會低估營收、成本這類假設的影響；本函式補上。
    scn：{情境: 該情境的 overrides}；extra：三個情境都要改寫的其他儲存格 {工作表!儲存格: 值或公式}。
    """
    from a11 import SRC_ZH, SRCK  # noqa: PLC0415

    def rows(path):
        ws = openpyxl.load_workbook(path, data_only=True)["Val"]
        lab = {ws.cell(r, 1).value: r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value}
        return ws, lab
    extra = extra or {}
    cells = dict(extra)
    for s in ("A", "C"):
        p = recalc_cells(model, {**overrides, **scn[s]}, extra, f"{tag}_{s}")
        ws, lab = rows(p)
        for k in SRCK:
            for col in "CDEFG":
                cells[f"Val!{col}{lab[f'{SRC_ZH[k]}（{s}）']}"] = float(ws[f"{col}{lab[f'{SRC_ZH[k]}（B）']}"].value)
        shutil.rmtree(p.parent.parent, ignore_errors=True)
    p = recalc_cells(model, overrides, cells, tag)
    res, _ = read_names(p, names)
    shutil.rmtree(p.parent.parent, ignore_errors=True)
    return res


def read_names(path: Path, names):
    wb = openpyxl.load_workbook(path, data_only=True)
    res = {}
    for n in names:
        sh, ref = wb.defined_names[n].attr_text.split("!")
        c = wb[sh.strip("'")][ref.replace("$", "")]
        res[n] = [x.value for row in c for x in row] if isinstance(c, tuple) else c.value
    return res, wb


def _one(a):
    model, tag, ov, reader = a
    p = recalc_with(model, ov, tag)
    try:
        return tag, reader(p)
    finally:
        shutil.rmtree(p.parent.parent, ignore_errors=True)


def run_many(model: Path, jobs: dict, reader, workers: int = 4):
    """jobs：{tag: overrides}；reader(path) → 結果。多行程平行重算。"""
    with ProcessPoolExecutor(workers) as ex:
        return dict(ex.map(_one, [(model, tag, ov, reader) for tag, ov in jobs.items()]))
