"""產生 <資料夾>/px_inputs.json：列出模型裡哪些格是「隨收盤價變動的輸入」，供 hook.py 每週換價。

做法（不靠人工判斷，可重跑）：比對 px1120 換價（PR #711）前後的成品 xlsx，凡是換價時被改的格：
  - 常數格、新值等於某代號 2026-11-20 收盤（同列提到該代號、或是自身代號、或是匯率）→ value
  - 公式格、新公式多出等於某代號 2026-11-20 收盤的數字（依該數字的小數位數比對，含匯率）→ sub
  - 常數格、新值 ÷ 舊值＝同列提到的代號（或標籤含 P/E 的自身代號）11-20 ÷ 11-13 收盤 → scale
  - 文字或公式只差 11-13 → 11-20 的日期 → date；公式新出現 DATE(2026,11,20) → datefn
  - value／sub／scale 同列、含 2026-11-20 的長出處文字 → note
  另併入 tools/weekly_px/manual_items.json（比對抓不到的項目：px1120 前後收盤相同、或單位不同；kind＝skip 表示該格由建置程式自己換價，不列）。
Sens、Coord 快照頁的值不列（由快照程式重跑）。最後在現行成品上逐項驗證錨點仍在原位（列號位移時依 A、B 欄標題找新位置）。

用法：python3 tools/weekly_px/make_manifest.py <資料夾> <換價前 xlsx> <換價後 xlsx> [--own 代號]
"""
import collections
import csv
import glob
import json
import os
import re
import sys

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from hook import _TOK as NUM  # noqa: E402  與 hook.py 同一套「公式內數字」判定

ANCHOR = os.path.join(ROOT, "markets", "prices", "anchor_20261120.csv")
MANUAL = os.path.join(ROOT, "tools", "weekly_px", "manual_items.json")
NOVAL_SHEETS = re.compile(r"^(Sens|Coord|README|SensDetail|Snapshot)", re.I)   # 這些頁不列 value／sub／scale
DATEFN = re.compile(r"DATE\(\s*2026\s*,\s*11\s*,\s*20\s*\)")
RAT = {}


def closes():
    return {r["symbol"]: float(r["close"]) for r in csv.DictReader(open(ANCHOR, encoding="utf-8"))}


def ratios(P):
    """2026-11-20 ÷ 2026-11-13 收盤（px1120 換算倍數用的比值）。"""
    d = os.path.join(ROOT, "markets", "invest_map", "data")
    c13 = {}
    for f in ("closes_20261109_20261120.csv", "closes_20261020_20261113.csv", "closes_extra_20261113.csv"):
        p = os.path.join(d, f)
        if os.path.exists(p):
            for r in csv.DictReader(open(p, encoding="utf-8")):
                if r["date"] == "2026-11-13":
                    c13[r["symbol"]] = float(r["close"])
    return {s: P[s] / c13[s] for s in P if c13.get(s)}


def lit_match(t, P):
    """公式裡的數字字串 t 對到哪些代號的錨點收盤：有小數者依小數位數四捨五入比對（例 33.026 對 33.026299）；
    整數要相對差 1e-6 以內；至少 3 位有效數字（避免 1.1 之類的小數字誤配）。"""
    x = float(t)
    digits = t.lower().split("e")[0].replace(".", "").lstrip("0")
    if len(digits) < 3 or x == 0:
        return []
    if "." in t and "e" not in t.lower():
        dec = len(t.split(".")[1])
        tol = 0.5 * 10 ** -dec + 1e-12
        return sorted(s for s, p in P.items() if abs(p - x) <= tol)
    return sorted(s for s, p in P.items() if p and abs(x / p - 1) < 1e-6)


def num_match(n, P):
    return sorted(s for s, p in P.items() if p and abs(n / p - 1) < 1e-6)


def row_text(wb, sh, ref):
    r = int(re.sub(r"[A-Z]+", "", ref))
    return " ".join(str(c.value) for c in wb[sh][r] if isinstance(c.value, str))


def mentions(t, sym):
    root = sym.split(".")[0].split("=")[0]
    if len(root) < 2:
        return False
    return re.search(r"(?<![A-Za-z0-9])" + re.escape(root) + r"(?![A-Za-z0-9])", t) is not None


def pick(ms, sh, ref, wb, own):
    """同一數字對到多個代號時：同列文字提到的代號優先，其次自身代號；仍無法判定回傳清單（列為待人工）。"""
    if not ms:
        return None
    if len(ms) == 1:
        return ms[0]
    t = row_text(wb, sh, ref)
    hit = [m for m in ms if mentions(t, m)]
    if len(hit) == 1:
        return hit[0]
    if own in ms:
        return own
    return ms


def folder_symbol(folder):
    d = os.path.join(ROOT, "markets", "invest_map", "data")
    ext = json.load(open(os.path.join(d, "models_extract.json"), encoding="utf-8"))
    tk = next((t for t, v in ext.items() if isinstance(v, dict) and str(v.get("model", "")).split("/")[0] == folder), None)
    if not tk:
        return None
    for r in csv.DictReader(open(os.path.join(d, "prices.csv"), encoding="utf-8")):
        if r["ticker"] == tk:
            m = re.search(r"（([^；（）]+)；", r["source"])
            return m.group(1) if m else None
    return None


def cells(path):
    wb = openpyxl.load_workbook(path)
    out = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    out[(ws.title, c.coordinate)] = c.value
    return wb, out


def ok_at(wc, i, cell):
    if i["sheet"] not in wc.sheetnames:
        return False
    v = wc[i["sheet"]][cell].value
    k = i["kind"]
    if k in ("value", "scale"):
        return isinstance(v, (int, float)) and abs(v / i["anchor"] - 1) < 1e-9
    if k == "sub":
        return isinstance(v, str) and all(any(abs(float(t) - float(sb["text"])) <= 1e-12 * max(1, abs(float(sb["text"]))) for t in NUM.findall(v)) for sb in i["subs"])
    if k == "date":
        if i.get("need_px_formula"):
            return isinstance(v, str) and v.startswith("=") and i["anchor"] in v and re.search(r"(?<![A-Za-z0-9_])px(?![A-Za-z0-9_])", v) is not None
        return isinstance(v, str) and i["anchor"] in v
    if k == "datefn":
        return isinstance(v, str) and DATEFN.search(v) is not None
    if k == "note":
        return isinstance(v, str) and "2026-11-20" in v
    return False


def relocate(wa, wc, i):
    """模型改版後列號位移：用該列 A、B 欄標題在現行成品同一頁找同欄的新位置。"""
    if i["sheet"] not in wa.sheetnames or i["sheet"] not in wc.sheetnames:
        return None
    col = re.sub(r"\d+", "", i["cell"]); r = int(re.sub(r"[A-Z]+", "", i["cell"]))
    lab = tuple(wa[i["sheet"]].cell(r, k).value for k in (1, 2))
    if not any(isinstance(x, str) for x in lab):
        return None
    sc = wc[i["sheet"]]
    rows = [rr for rr in range(1, sc.max_row + 1) if tuple(sc.cell(rr, k).value for k in (1, 2)) == lab]
    if len(rows) != 1:
        return None
    return f"{col}{rows[0]}" if ok_at(wc, i, f"{col}{rows[0]}") else None


def date_item(o, n, sh, ref):
    if not isinstance(o, str) or NOVAL_SHEETS.match(sh):     # README 等頁列號每版位移，位置比對不可靠（改由公式規則）
        return None
    for ao, an in (("2026-11-13", "2026-11-20"), ("11-13", "11-20")):
        if an in n and o.replace(ao, an) == n:
            return dict(sheet=sh, cell=ref, kind="date", anchor=an)
    return None


def main():
    a = sys.argv[1:]
    folder, before, after = a[0].rstrip("/"), a[1], a[2]
    own = a[a.index("--own") + 1] if "--own" in a else folder_symbol(folder)
    P = closes()
    RAT.update(ratios(P))
    _, cb = cells(before)
    wba, ca = cells(after)
    items, amb = [], []
    for (sh, ref), n in ca.items():
        o = cb.get((sh, ref))
        if o == n:
            continue
        noval = NOVAL_SHEETS.match(sh) is not None
        if isinstance(n, (int, float)) and not isinstance(n, bool):
            if noval:
                continue
            m = pick(num_match(n, P), sh, ref, wba, own)
            if isinstance(m, str) and not (m == own or "=" in m or mentions(row_text(wba, sh, ref), m)):
                m = None                     # 數值剛好等於某檔收盤、但同列沒提到該代號：不當價格輸入（防巧合）
            if isinstance(m, str):
                items.append(dict(sheet=sh, cell=ref, kind="value", symbol=m, anchor=n, anchor_close=P[m]))
                continue
            if isinstance(m, list):
                amb.append((sh, ref, n, m)); continue
            if isinstance(o, (int, float)) and o and not isinstance(o, bool):
                r_ = n / o
                ms = [s_ for s_, x in RAT.items() if abs(r_ / x - 1) < 5e-3]
                t = row_text(wba, sh, ref)
                hit = [s_ for s_ in ms if mentions(t, s_)]
                if not hit and own in ms and "P/E" in t.upper():
                    hit = [own]              # 本公司「換算到收盤」的前瞻 P/E（cons_feps＝px÷fpe，fpe 要跟現價走）
                if len(hit) == 1:
                    items.append(dict(sheet=sh, cell=ref, kind="scale", symbol=hit[0], anchor=n, anchor_close=P[hit[0]]))
                elif len(hit) > 1:
                    amb.append((sh, ref, n, hit))
        elif isinstance(n, str) and n.startswith("="):
            if DATEFN.search(n) and not (isinstance(o, str) and DATEFN.search(o)):
                items.append(dict(sheet=sh, cell=ref, kind="datefn", symbol=own, anchor="2026-11-20"))
            if not noval:
                old = collections.Counter(NUM.findall(o)) if isinstance(o, str) else collections.Counter()
                new = collections.Counter(NUM.findall(n)) - old
                subs, unres = [], []
                for x in new:
                    m = pick(lit_match(x, P), sh, ref, wba, own)
                    if m is None:
                        continue
                    if isinstance(m, list):
                        unres.append((x, m)); continue
                    subs.append(dict(symbol=m, text=x, anchor_close=P[m]))
                if unres:
                    amb.append((sh, ref, n[:90], unres))
                elif subs:
                    items.append(dict(sheet=sh, cell=ref, kind="sub", subs=subs))
            d = date_item(o, n, sh, ref)
            if d:
                items.append(d)
        elif isinstance(n, str):
            d = date_item(o, n, sh, ref)
            if d:
                items.append(d)
    # README 等展示頁：以公式帶現價、文字寫「2026-11-20」者（列號每版位移，位置比對抓不到）→ date（只換第一處）
    taken0 = {(i["sheet"], i["cell"]) for i in items}
    for (sh, ref), n in ca.items():
        if (sh, ref) not in taken0 and isinstance(n, str) and n.startswith("=") and "2026-11-20" in n \
                and re.search(r"(?<![A-Za-z0-9_])px(?![A-Za-z0-9_])", n):
            items.append(dict(sheet=sh, cell=ref, kind="date", anchor="2026-11-20", symbol=own, need_px_formula=True))
    rows = {(i["sheet"], int(re.sub(r"[A-Z]+", "", i["cell"]))): (i.get("symbol") or i["subs"][0]["symbol"]) for i in items if i["kind"] in ("value", "sub", "scale")}
    for i in items:
        if i["kind"] == "date":
            r = int(re.sub(r"[A-Z]+", "", i["cell"]))
            if (i["sheet"], r) in rows:
                i["symbol"] = rows[(i["sheet"], r)]
    taken = {(i["sheet"], i["cell"]) for i in items}
    for (sh, ref), n in ca.items():
        r = int(re.sub(r"[A-Z]+", "", ref))
        if (sh, r) in rows and (sh, ref) not in taken and isinstance(n, str) and not n.startswith("=") and len(n) > 80 and "2026-11-20" in n:
            s = rows[(sh, r)]
            items.append(dict(sheet=sh, cell=ref, kind="note", symbol=s, anchor=P[s], anchor_close=P[s]))
    # 人工補列（同格同種類以人工為準）
    if os.path.exists(MANUAL):
        for i in json.load(open(MANUAL, encoding="utf-8")).get(folder, []):
            if i["kind"] == "skip":      # 這一格改由建置程式自己換價（例：Microsoft 同業中位數）：位置對齊現行成品後刪掉該格全部項目
                continue
            items = [x for x in items if not (x["sheet"] == i["sheet"] and x["cell"] == i["cell"] and x["kind"] == i["kind"])]
            i["_manual"] = True
            items.append(i)
    cur = glob.glob(os.path.join(ROOT, folder, "dist", "*.xlsx"))
    bad = []
    if len(cur) == 1:
        wc = openpyxl.load_workbook(cur[0])
        for i in items:
            if not ok_at(wc, i, i["cell"]):
                nc = relocate(wba, wc, i)
                if nc:
                    i["cell"] = nc
                else:
                    bad.append(i)
    items = [i for i in items if i not in bad]
    if os.path.exists(MANUAL):   # 位置對齊現行成品後再套一次人工補列：自動項目搬位後可能和人工項目落在同一格
        man = json.load(open(MANUAL, encoding="utf-8")).get(folder, [])
        skip = {(i["sheet"], i["cell"]) for i in man if i["kind"] == "skip"}
        mk = {(i["sheet"], i["cell"], i["kind"]) for i in man}
        items = [i for i in items if (i["sheet"], i["cell"]) not in skip
                 and (i.get("_manual") or (i["sheet"], i["cell"], i["kind"]) not in mk)]
    for i in items:
        i.pop("_manual", None)
    items.sort(key=lambda i: (i["sheet"], i["kind"], i["cell"]))
    out = dict(folder=folder, own_symbol=own, anchor_file="markets/prices/anchor_20261120.csv",
               source=f"make_manifest.py：比對 {os.path.basename(before)} → {os.path.basename(after)}（px1120）並以現行成品驗證",
               items=items)
    json.dump(out, open(os.path.join(ROOT, folder, "px_inputs.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    k = collections.Counter(i["kind"] for i in items)
    print(folder, "own", own, dict(k), "ambiguous", len(amb), "moved", len(bad))
    for x in amb[:10]:
        print("  AMB", x)
    for x in bad[:10]:
        print("  MOVED", x)


if __name__ == "__main__":
    main()
