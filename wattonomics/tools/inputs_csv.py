#!/usr/bin/env python3
"""Wattonomics 輸入表（CSV）：讀寫與一次性匯出（規則檔《範圍_AI供應鏈》第 28 條；2026-12-12 起輸入由 CSV 擁有）。

  python3 wattonomics/tools/inputs_csv.py export <現行.xlsx> [輸出.csv]   從活頁簿 In 頁匯出（搬家時用一次；之後改值直接改 CSV）
  python3 wattonomics/tools/inputs_csv.py check  <活頁簿.xlsx> [輸入.csv]  核對 CSV 與活頁簿 In 頁逐鍵逐欄相同

檔案：wattonomics/data/inputs/in.csv，In 頁每個輸入列一列（過渡期照 In 頁的欄位原樣攤開，不改結構）：
  name        鍵（In 頁 A 欄）
  label_zh    項目（B 欄）
  basis       口徑（C 欄：IT／設施／未說明／晶片）
  tag         來源標記（E 欄）
  source_id   來源 ID（F 欄；對應 Sources 頁）
  note_zh     說明（G 欄）
  col_H … col_Q  值（H–Q 欄）。純量列：H／I／J＝低／基準／高；年度列：H–Q＝2023–2032；T1 分配表、T2 園區表依各節標題
值的型別：整數、小數照 Python repr 寫出；開頭是 = 的是寫成算式的輸入（原樣保留）；其餘是文字；空白＝沒有值。
單位（D 欄）與列類型（S 欄）由建置程式依列的定義產生，不是輸入，所以不在本檔。
之後搬到算式表加程式計算時，本檔會依文字資料庫規格改成「一個輸入一列、年度為維度」的長表；現在先原樣搬，確保數值不變。
"""
import csv
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT = os.path.join(os.path.dirname(HERE), "data", "inputs", "in.csv")
XCOLS = [2, 3] + list(range(5, 18))          # B、C、E–Q（builder 讀回的欄）
COLS = ["name", "label_zh", "basis", "tag", "source_id", "note_zh"] + [f"col_{c}" for c in "HIJKLMNOPQ"]


def _enc(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        raise ValueError(f"輸入不得為布林值：{v!r}")
    if isinstance(v, (int, float)):
        return repr(v)
    s = str(v)
    if _dec(s) != s:
        raise ValueError(f"文字輸入會被讀成數值或空白，無法無損存成 CSV：{s!r}")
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
    """活頁簿 In 頁 → {鍵: {欄號: 值}}（與 builder 舊的 load_base_inputs 同一套列判定：A 欄有鍵且 S 欄有類型）"""
    ws = openpyxl.load_workbook(path, data_only=False)["In"]
    out = {}
    for r in range(5, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if not k or not ws.cell(r, 19).value:
            continue
        if k in out:
            sys.exit(f"In 頁鍵重複：{k}")
        out[k] = {c: ws.cell(r, c).value for c in XCOLS}
    return out


def load(path=DEFAULT):
    """CSV → {鍵: {欄號: 值}}（builder 用；格式同舊的 load_base_inputs）"""
    out = {}
    with open(path, newline="", encoding="utf-8") as fh:
        rd = csv.reader(fh)
        hdr = next(rd)
        if hdr != COLS:
            sys.exit(f"{path}：欄位應為 {COLS}，實際 {hdr}")
        for i, row in enumerate(rd, 2):
            if row[0] in out:
                sys.exit(f"{path}:{i}：鍵重複 {row[0]}")
            out[row[0]] = {c: _dec(x) for c, x in zip(XCOLS, row[1:])}
    return out


def export(xlsx, path=DEFAULT):
    d = read_xlsx(xlsx)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, lineterminator="\n")
        w.writerow(COLS)
        for k, cols in d.items():
            w.writerow([k] + [_enc(cols[c]) for c in XCOLS])
    return len(d)


def _same(x, y):
    if isinstance(x, (int, float)) and isinstance(y, (int, float)):
        return x == y
    return type(x) is type(y) and x == y


def check(xlsx, path=DEFAULT):
    want, got = read_xlsx(xlsx), load(path)
    bad = []
    for k in sorted(set(want) | set(got)):
        a, b = want.get(k), got.get(k)
        if a is None or b is None:
            bad.append((k, "只在一邊"))
            continue
        for c in XCOLS:
            if not _same(a[c], b[c]):
                bad.append((k, c, a[c], b[c]))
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
