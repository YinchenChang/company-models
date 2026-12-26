#!/usr/bin/env python3
"""AI 算力地圖 判斷輸入表（CSV）的讀取與核對。判斷與說明文字只放在這一份 CSV，程式與活頁簿都不另存預設值。

  python3 markets/invest_map/inputs_csv.py check <活頁簿.xlsx> [輸入.csv]   核對活頁簿黃底格與 CSV 相同

檔案：data/inputs/judgement.csv，一個輸入一列（sheet, key, field, value, label, note）；（sheet, key, field）唯一。
  參數      key＝名稱；field＝值
  價值鏈    key＝次產業；欄位見 FIELDS（分量分規則：「依占比」＝由程式依占比給分，數字＝例外）
  地位      可選例外欄：地圖次產業（覆寫候選母體）、價值鏈分量例外（覆寫次產業的分量分）
  地位      key＝代號；市場位置依「子市場」判定：1 第一或近獨占／2 前二或寡占／3 主要參與者／4 追隨者
說明文字裡的 {名稱:格式} 在建置時換成上游現值（名稱見 data/inputs/refs.csv 與 build_xlsx.py 的 text_vars）。
缺鍵、重複、級距不在範圍、沒有依據或來源，都直接停止，不用預設值。
"""
import csv
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT = os.path.join(HERE, "data", "inputs", "judgement.csv")
COLS = ["sheet", "key", "field", "value", "label", "note"]
FIELDS = {
    "參數": ["值"],
    "價值鏈": ["不可替代性（1–3）", "分量分規則", "依據", "卡片說明"],
    "地位": ["公司重要性（1–3）", "市場位置（1–4）", "子市場", "地位依據", "標記", "來源", "檢查日期"],
}
OPTIONAL = {"地位": ["地圖次產業", "價值鏈分量例外"]}      # 公司層級的例外；沒寫就依候選母體的次產業與該次產業的分量分
NUMERIC = {"價值鏈分量例外", "值", "不可替代性（1–3）", "公司重要性（1–3）", "市場位置（1–4）"}


def _num(s, where):
    try:
        return int(s)
    except ValueError:
        try:
            return float(s)
        except ValueError:
            sys.exit(f"{where}：應為數字，實際 {s!r}")


def load(path=DEFAULT):
    """CSV → {工作表: {鍵: {欄位: 值, 'label':…, 'note':…}}}；鍵的順序＝CSV 順序。"""
    out = {k: {} for k in FIELDS}
    with open(path, newline="", encoding="utf-8") as fh:
        rd = csv.DictReader(fh)
        if rd.fieldnames != COLS:
            sys.exit(f"{path}：欄位應為 {COLS}，實際 {rd.fieldnames}")
        for r in rd:
            sh, k, f = r["sheet"], r["key"], r["field"]
            if sh not in FIELDS or f not in FIELDS[sh] + OPTIONAL.get(sh, []):
                sys.exit(f"{path}:{rd.line_num}：未知的工作表或欄位 {sh}／{f}")
            d = out[sh].setdefault(k, {"label": r["label"], "note": r["note"]})
            if f in d:
                sys.exit(f"{path}:{rd.line_num}：鍵重複 {sh}／{k}／{f}")
            if not r["value"].strip():
                sys.exit(f"{path}:{rd.line_num}：{sh}／{k}／{f} 空白")
            d[f] = _num(r["value"], f"{path}:{rd.line_num}") if f in NUMERIC else r["value"]
    for sh, ks in out.items():
        for k, d in ks.items():
            miss = [f for f in FIELDS[sh] if f not in d]
            if miss:
                sys.exit(f"{path}：{sh}／{k} 缺欄位 {miss}")
    for k, d in out["價值鏈"].items():
        if d["不可替代性（1–3）"] not in (1, 2, 3) or d["分量分規則"] not in ("依占比", "25", "50", "75", "100"):
            sys.exit(f"{path}：價值鏈／{k} 級距不在範圍")
    for k, d in out["地位"].items():
        if d["公司重要性（1–3）"] not in (1, 2, 3) or d["市場位置（1–4）"] not in (1, 2, 3, 4):
            sys.exit(f"{path}：地位／{k} 級距不在範圍")
        if d.get("地圖次產業", "運算") not in out["價值鏈"] or d.get("價值鏈分量例外", 25) not in (25, 50, 75, 100):
            sys.exit(f"{path}：地位／{k} 例外欄不在範圍")
    return out


def check(xlsx, path=DEFAULT):
    import openpyxl
    got = load(path)
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    bad = []
    for sh, kc, cols in (("參數", "名稱", ["值"]), ("價值鏈", "次產業", ["不可替代性（1–3）", "分量分規則"]),
                         ("地位", "代號", ["公司重要性（1–3）", "市場位置（1–4）"])):
        ws = wb[sh]
        h = {c.value: c.column for c in ws[1]}
        seen = {}
        for r in range(2, ws.max_row + 1):
            k = ws.cell(r, h[kc]).value
            if k:
                seen[str(k)] = [ws.cell(r, h[c]).value for c in cols]
        for k in sorted(set(seen) | set(got[sh])):
            want = [got[sh][k][c] for c in cols] if k in got[sh] else None
            if want is None or k not in seen or [str(x) for x in want] != [str(x) for x in seen[k]]:
                bad.append((sh, k, want, seen.get(k)))
    print(f"{path}：與活頁簿不同 {len(bad)}")
    for x in bad[:10]:
        print("  不同：", x)
    return 1 if bad else 0


if __name__ == "__main__":
    if len(sys.argv) < 3 or sys.argv[1] != "check":
        sys.exit(__doc__)
    sys.exit(check(sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else DEFAULT))
