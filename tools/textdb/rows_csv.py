#!/usr/bin/env python3
"""資料列（一列一個 dict）與 CSV 互轉，型別無損（2026-12-19；OpenAI、Anthropic、智譜三個模型的輸入表用）。

依據：規則檔《範圍_AI供應鏈》第 28 條：資料以 CSV 儲存、計算由程式執行。
這三個模型的輸入原本放在 yaml 或建置程式內，欄位比 textdb_inputs.py 的 In 頁格式多（來源、期間、日期、利害方……），
所以另用這個通用格式：CSV 第一列是欄名，之後一列一筆資料，欄位順序就是 dict 的鍵順序。

儲存格怎麼讀（與 Excel 輸入的直覺相同）：
  空白                      → 沒有值（None）
  像數字的（2025、0.3、1e-06） → 數字（整數或小數，照 Python repr 寫出，可無損還原）
  像日期的（2026-12-13）      → 日期
  其他                      → 文字
  文字本身像數字或日期、是空字串、或開頭是 ' 時，前面加一個 '（例：'2025 是文字「2025」，' 是空字串）。
  欄名以 :json 結尾的欄：值是 JSON（清單或字典），空白＝沒有這個鍵。
sparse：只有部分列才有的鍵（例：智譜的 supersedes）。這種欄空白＝該列沒有這個鍵。

命令列：
  python3 tools/textdb/rows_csv.py check <檔.csv>      讀一次再寫一次，確認逐字相同（格式自檢）
"""
from __future__ import annotations

import csv
import datetime as _dt
import json
import re
import sys

_NUM = re.compile(r"[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?|[-+]?(inf|nan)")
_DATE = re.compile(r"\d{4}-\d{2}-\d{2}")


def enc(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        raise ValueError(f"不支援布林值：{v!r}")
    if isinstance(v, int):
        return str(v)
    if isinstance(v, float):
        return repr(v)
    if isinstance(v, _dt.datetime):
        raise ValueError(f"不支援含時間的日期：{v!r}")
    if isinstance(v, _dt.date):
        return v.isoformat()
    if isinstance(v, str):
        if v == "" or v.startswith("'") or _NUM.fullmatch(v) or _DATE.fullmatch(v):
            return "'" + v
        return v
    raise ValueError(f"不支援的型別 {type(v).__name__}：{v!r}（清單、字典請放在 :json 欄）")


def dec(s):
    if s == "":
        return None
    if s.startswith("'"):
        return s[1:]
    if _DATE.fullmatch(s):
        return _dt.date.fromisoformat(s)
    if _NUM.fullmatch(s):
        try:
            return int(s)
        except ValueError:
            return float(s)
    return s


def dump(rows, path, sparse=()):
    """rows：list[dict]。欄位＝各列鍵的聯集（依第一次出現的順序）。"""
    cols = []
    for r in rows:
        for k in r:
            if k not in cols:
                cols.append(k)
    for r in rows:
        missing = [k for k in cols if k not in r and k not in sparse]
        if missing:
            raise ValueError(f"列 {r.get('key') or r.get('id')} 缺鍵 {missing}；只有部分列才有的鍵要列在 sparse")
    heads = [k + ":json" if any(isinstance(r.get(k), (list, dict)) for r in rows) else k for k in cols]
    with open(path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, lineterminator="\n")
        w.writerow(heads)
        for r in rows:
            out = []
            for k, h in zip(cols, heads):
                if k not in r:
                    out.append("")
                elif h.endswith(":json"):
                    out.append(json.dumps(r[k], ensure_ascii=False))
                else:
                    out.append(enc(r[k]))
            w.writerow(out)


def load(path, sparse=()):
    with open(path, newline="", encoding="utf-8") as fh:
        rd = csv.reader(fh)
        heads = next(rd)
        rows = []
        for line in rd:
            if len(line) != len(heads):
                sys.exit(f"{path}:{rd.line_num}：欄數 {len(line)} ≠ 表頭 {len(heads)}")
            r = {}
            for h, s in zip(heads, line):
                if h.endswith(":json"):
                    k = h[:-5]
                    if s != "":
                        r[k] = json.loads(s)
                    elif k not in sparse:
                        sys.exit(f"{path}:{rd.line_num}：JSON 欄 {k} 空白")
                elif h in sparse and s == "":
                    continue
                else:
                    r[h] = dec(s)
            rows.append(r)
    return rows


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "check":
        import tempfile, os
        p = sys.argv[2]
        rows = load(p)
        t = tempfile.mktemp(suffix=".csv")
        dump(rows, t)
        same = open(t, encoding="utf-8").read() == open(p, encoding="utf-8").read()
        os.remove(t)
        print("OK" if same else "不一致", p, len(rows), "列")
        sys.exit(0 if same else 1)
    print(__doc__)
