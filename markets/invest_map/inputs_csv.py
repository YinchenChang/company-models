#!/usr/bin/env python3
"""AI 算力地圖 判斷輸入表（CSV）：讀寫、一次性匯出與核對（規則檔《範圍_AI供應鏈》第 28 條；2026-12-12 起判斷輸入由 CSV 擁有）。

  python3 markets/invest_map/inputs_csv.py export <現行.xlsx> [輸出.csv]   從活頁簿黃底儲存格匯出（搬家時用一次；之後改判斷直接改 CSV）
  python3 markets/invest_map/inputs_csv.py check  <活頁簿.xlsx> [輸入.csv]  核對 CSV 與活頁簿逐鍵同值同型別，且活頁簿黃底格全被 CSV 涵蓋

檔案：markets/invest_map/data/inputs/judgement.csv，一個輸入（一格黃底）一列。欄位：
  sheet   活頁簿工作表（參數、價值鏈、地位）
  key     列的鍵：參數＝名稱（A 欄）；價值鏈＝次產業（B 欄）；地位＝代號（A 欄）
  field   欄位名稱（該格的表頭文字；參數頁為「值」）
  value   判斷輸入的值；整數、小數照 Python repr 寫出，文字照寫，空白＝沒有值
  label   同列的辨識文字（價值鏈＝層級 A 欄；地位＝公司 B 欄；參數留空）
  note    同列現成的說明欄（參數＝說明 C 欄；價值鏈＝依據 H 欄；地位＝地位依據 G 欄）；活頁簿沒有就留空
（sheet, key, field）唯一定位一個輸入。
"""
import csv
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT = os.path.join(HERE, "data", "inputs", "judgement.csv")
COLS = ["sheet", "key", "field", "value", "label", "note"]
# 各工作表：(鍵欄, 輸入欄[(欄, 欄位名)], 辨識欄, 說明欄)；欄為 1 起算
LAYOUT = {
    "參數": (1, [(2, "值")], None, 3),
    "價值鏈": (2, [(6, "不可替代性（1–3）"), (7, "價值鏈分量分")], 1, 8),
    "地位": (1, [(5, "公司重要性（1–3）"), (6, "市場位置（1–4）")], 2, 7),
}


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


def read_xlsx(path):
    """活頁簿 → [(sheet, key, field, value, label, note)]；列判定與 build_xlsx 舊的 restore() 相同（鍵欄有值才算）。"""
    wb = openpyxl.load_workbook(path)
    out = []
    for sh, (kc, fields, lc, nc) in LAYOUT.items():
        for r in wb[sh].iter_rows(min_row=2):
            if not r[kc - 1].value:
                continue
            key = str(r[kc - 1].value)
            for c, name in fields:
                out.append((sh, key, name, r[c - 1].value,
                            None if lc is None else r[lc - 1].value, r[nc - 1].value))
    return out


def yellow_cells(path):
    """活頁簿所有黃底格（FFF2CC）→ {(sheet, 列號, 欄號)}；check 用來確認 CSV 沒有漏掉黃底輸入。"""
    wb = openpyxl.load_workbook(path)
    out = set()
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if c.fill.fill_type == "solid" and str(c.fill.fgColor.rgb).endswith("FFF2CC"):
                    out.add((ws.title, c.row, c.column))
    return out


def load_rows(path=DEFAULT):
    rows, seen = [], set()
    with open(path, newline="", encoding="utf-8") as fh:
        rd = csv.DictReader(fh)
        if rd.fieldnames != COLS:
            sys.exit(f"{path}：欄位應為 {COLS}，實際 {rd.fieldnames}")
        for row in rd:
            k = (row["sheet"], row["key"], row["field"])
            if k in seen:
                sys.exit(f"{path}:{rd.line_num}：鍵重複 {k}")
            seen.add(k)
            if row["sheet"] not in LAYOUT:
                sys.exit(f"{path}:{rd.line_num}：未知工作表 {row['sheet']}")
            rows.append((row["sheet"], row["key"], row["field"], _dec(row["value"]),
                         row["label"], row["note"]))
    return rows


def load(path=DEFAULT):
    """CSV → (參數 {名稱: 值}, 價值鏈 {次產業: (不可替代性, 分量分)}, 地位 {代號: (重要性, 市場位置)})；格式同舊的 restore()。"""
    p, seg, pos = {}, {}, {}
    part = {}
    for sh, key, field, v, _l, _n in load_rows(path):
        part.setdefault((sh, key), {})[field] = v
    for (sh, key), d in part.items():
        names = [n for _c, n in LAYOUT[sh][1]]
        if set(d) != set(names):
            sys.exit(f"{path}：{sh}／{key} 欄位不齊：{sorted(d)}，應為 {names}")
        if sh == "參數":
            p[key] = d["值"]
        elif sh == "價值鏈":
            seg[key] = (d[names[0]], d[names[1]])
        else:
            pos[key] = (d[names[0]], d[names[1]])
    return p, seg, pos


def export(xlsx, path=DEFAULT):
    rows = read_xlsx(xlsx)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, lineterminator="\n")
        w.writerow(COLS)
        for sh, key, field, v, label, note in rows:
            w.writerow([sh, key, field, _enc(v), "" if label is None else label, "" if note is None else note])
    return len(rows)


def check(xlsx, path=DEFAULT):
    got = {(a, b, c): (d, e, f) for a, b, c, d, e, f in load_rows(path)}
    want = {}
    for sh, key, field, v, label, note in read_xlsx(xlsx):
        want[(sh, key, field)] = (v, "" if label is None else label, "" if note is None else note)
    bad = []
    for k in sorted(set(want) | set(got)):
        a, b = want.get(k), got.get(k)
        if a is None or b is None or type(a[0]) is not type(b[0]) or a != b:
            bad.append((k, a, b))
    # 黃底格涵蓋：活頁簿每個黃底格都要對得到 CSV 的一列
    wb = openpyxl.load_workbook(xlsx)
    covered = set()
    for sh, (kc, fields, _lc, _nc) in LAYOUT.items():
        for r in wb[sh].iter_rows(min_row=2):
            if r[kc - 1].value:
                for c, _n in fields:
                    covered.add((sh, r[0].row, c))
    uncovered = sorted(yellow_cells(xlsx) - covered)
    print(f"{path}：{len(got)} 鍵；活頁簿 {len(want)} 鍵；不同 {len(bad)}；黃底格未涵蓋 {len(uncovered)}")
    for x in bad[:10]:
        print("  不同：", x)
    for x in uncovered[:10]:
        print("  黃底格未被 CSV 涵蓋：", x)
    return 1 if bad or uncovered else 0


if __name__ == "__main__":
    if len(sys.argv) < 3 or sys.argv[1] not in ("export", "check"):
        sys.exit(__doc__)
    p = sys.argv[3] if len(sys.argv) > 3 else DEFAULT
    if sys.argv[1] == "export":
        print(f"已匯出 {export(sys.argv[2], p)} 鍵 → {p}")
    else:
        sys.exit(check(sys.argv[2], p))
