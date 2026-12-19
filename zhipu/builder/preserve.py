"""隱藏頁 _Defaults：記錄本次寫入 SRC_ZP（D–F）與 Inputs（F–H）的輸入值。

2026-12-19 起輸入只由 data/inputs/*.csv 決定，不再讀前一版 xlsx（原「Excel 優先」的 merge 已移除）；
_Defaults 頁保留，內容即本次由 CSV 寫入的值（換價前），供對照。
"""
from __future__ import annotations

SHEET = "_Defaults"
SRC_SHEET = "SRC_ZP"
INPUT_COLS = {SRC_SHEET: ("D", "E", "F"), "Inputs": ("F", "G", "H")}   # 值、低、高


def write_defaults(wb, defaults: dict):
    ws = wb.create_sheet(SHEET)
    ws.append(["sheet", "id", "col", "builder 預設值（上次寫入）"])
    for (sh, rid, col), v in defaults.items():
        ws.append([sh, rid, col, v])
    ws.sheet_state = "hidden"
