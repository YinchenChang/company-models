#!/usr/bin/env python3
"""Siliconomics 輸入表（CSV）：讀寫與一次性匯出（規則檔《範圍_AI供應鏈》第 28 條；2026-12-12 起輸入由 CSV 擁有）。

  python3 siliconomics/tools/inputs_csv.py export <現行.xlsx> [輸出.csv]   從活頁簿 In 頁匯出（搬家時用一次；之後改值直接改 CSV）
  python3 siliconomics/tools/inputs_csv.py check  <活頁簿.xlsx> [輸入.csv]  核對 CSV 與活頁簿 In 頁逐鍵逐欄相同

檔案：siliconomics/data/inputs/in.csv，一個輸入一列。欄位（前九欄依文字資料庫規格 v0.1 的輸入表）：
  name      鍵（＝In 頁 A 欄；活頁簿內的具名範圍）
  value     基準值（In 頁 E 欄）
  unit      單位（C 欄）
  tag       來源標記（G 欄，原文照錄）
  low,high  低／高（D、F 欄；沒有就留空）
  source    來源／說明（H 欄）
  date      取值日期（活頁簿沒有這一欄，搬家時留空）
  note_zh   項目名稱（B 欄）
  source2   第二來源／說明（J 欄）
值的型別：整數、小數照 Python repr 寫出；開頭是 = 的是活頁簿內寫成算式的輸入（原樣保留，搬家不改值）；其餘是文字。
"""
import csv
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT = os.path.join(os.path.dirname(HERE), "data", "inputs", "in.csv")
COLS = ["name", "value", "unit", "tag", "low", "high", "source", "date", "note_zh", "source2"]


def _enc(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        raise ValueError(f"輸入不得為布林值：{v!r}")
    if isinstance(v, (int, float)):
        return repr(v)
    s = str(v)
    if _dec(s) != s:
        raise ValueError(f"文字輸入會被讀成數值，無法無損存成 CSV：{s!r}")
    return s


def _dec(s):
    if s == "":
        return None
    try:
        return int(s)
    except ValueError:
        pass
    try:
        return float(s)
    except ValueError:
        return s


def read_xlsx(path):
    """活頁簿 In 頁 → [(鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 第二來源)]（與 builder 舊的 load_base_inputs 同一套列判定）"""
    ws = openpyxl.load_workbook(path, data_only=False)["In"]
    out = []
    for r in range(5, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if not k or ws.cell(r, 3).value is None and ws.cell(r, 5).value is None:
            continue
        out.append((k,) + tuple(ws.cell(r, c).value for c in (2, 3, 4, 5, 6, 7, 8, 10)))
    return out


def load(path=DEFAULT):
    """CSV → {鍵: (低, 基準, 高, 標記, 來源, 第二來源)}（builder 用；格式同舊的 load_base_inputs）"""
    out = {}
    with open(path, newline="", encoding="utf-8") as fh:
        rd = csv.DictReader(fh)
        if rd.fieldnames != COLS:
            sys.exit(f"{path}：欄位應為 {COLS}，實際 {rd.fieldnames}")
        for row in rd:
            k = row["name"]
            if k in out:
                sys.exit(f"{path}:{rd.line_num}：鍵重複 {k}")
            out[k] = (_dec(row["low"]), _dec(row["value"]), _dec(row["high"]),
                      row["tag"] or None, row["source"] or None, row["source2"] or None)
    return out


def export(xlsx, path=DEFAULT):
    rows = read_xlsx(xlsx)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, lineterminator="\n")
        w.writerow(COLS)
        for k, label, unit, lo, v, hi, tag, src, src2 in rows:
            w.writerow([k, _enc(v), unit or "", tag or "", _enc(lo), _enc(hi), src or "", "", label or "", src2 or ""])
    return len(rows)


def check(xlsx, path=DEFAULT):
    got = load(path)
    bad = []
    want = {}
    for k, label, unit, lo, v, hi, tag, src, src2 in read_xlsx(xlsx):
        want[k] = (lo, v, hi, tag, src, src2)
    for k in sorted(set(want) | set(got)):
        a, b = want.get(k), got.get(k)
        if a is None or b is None or any(type(x) is not type(y) and not (isinstance(x, (int, float)) and isinstance(y, (int, float))) or x != y
                                         for x, y in zip(a, b)):
            bad.append((k, a, b))
    print(f"{path}：{len(got)} 鍵；活頁簿 In 頁 {len(want)} 鍵；不同 {len(bad)}")
    for x in bad[:10]:
        print("  不同：", x)
    return 1 if bad else 0


if __name__ == "__main__":
    if len(sys.argv) < 3 or sys.argv[1] not in ("export", "check"):
        sys.exit(__doc__)
    p = sys.argv[3] if len(sys.argv) > 3 else DEFAULT
    if sys.argv[1] == "export":
        print(f"已匯出 {export(sys.argv[2], p)} 鍵 → {p}")
    else:
        sys.exit(check(sys.argv[2], p))
