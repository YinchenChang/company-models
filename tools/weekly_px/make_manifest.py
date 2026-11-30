"""產生 <資料夾>/px_inputs.json：列出模型裡哪些格是「隨收盤價變動的輸入」，供 hook.py 每週換價。

做法（不靠人工判斷，可重跑）：比對 px1120 換價（PR #711）前後的成品 xlsx，凡是換價時被改的格：
  - 常數格、新值等於某代號 2026-11-20 收盤 → value
  - 公式格、新公式多出等於某代號 2026-11-20 收盤（含匯率）的數字 → sub（每週把該數字換成最新收盤）
  - 常數格、新值 ÷ 舊值＝同列提到的代號 11-20 ÷ 11-13 收盤（程式算好寫入的同業倍數）→ scale
  - 文字格、只差 11-13 → 11-20 的日期 → date
  - 同列出處文字含 2026-11-20 → note
Sens、Coord 等快照頁不列（由快照程式重跑）。最後在現行成品上逐項驗證錨點仍在原位。

用法：python3 tools/weekly_px/make_manifest.py <資料夾> <換價前 xlsx> <換價後 xlsx> [--own 代號]
輸出：<資料夾>/px_inputs.json；印出各類數量與無法對位的項目。
"""
import csv
import glob
import json
import os
import re
import sys

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
ANCHOR = os.path.join(ROOT, "markets", "prices", "anchor_20261120.csv")
SKIP_SHEETS = re.compile(r"^(Sens|Coord|README|SensDetail|Snapshot)", re.I)
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from hook import _TOK as NUM  # noqa: E402  與 hook.py 同一套「公式內數字」判定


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


def closes():
    return {r["symbol"]: float(r["close"]) for r in csv.DictReader(open(ANCHOR, encoding="utf-8"))}


def match(n, P):
    return sorted(s for s, p in P.items() if p and abs(n / p - 1) < 1e-6)


def own_hint(folder):
    """資料夾 → 自身 Yahoo 代號（地圖 prices.csv 的代號對 Yahoo 代號；台股加 .TW 等由收盤檔比對）。"""
    return OWN.get(folder)


def row_text(wb, sh, ref):
    r = int(re.sub(r"[A-Z]+", "", ref))
    ws = wb[sh]
    return " ".join(str(c.value) for c in ws[r] if isinstance(c.value, str))


def mentions(t, sym):
    root = sym.split(".")[0].split("=")[0]
    if len(root) < 3 and not root.isdigit():
        return re.search(r"(?<![A-Za-z])" + re.escape(root) + r"(?![A-Za-z])", t) is not None and len(root) >= 2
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



def relocate(wa, wc, i):
    """模型改版後列號位移：用該列 A、B 欄標題在現行成品同一頁找同欄的新位置。"""
    col = re.sub(r"\d+", "", i["cell"]); r = int(re.sub(r"[A-Z]+", "", i["cell"]))
    sa = wa[i["sheet"]]
    lab = tuple(sa.cell(r, k).value for k in (1, 2))
    if not any(isinstance(x, str) for x in lab) or i["sheet"] not in wc.sheetnames:
        return None
    sc = wc[i["sheet"]]
    rows = [rr for rr in range(1, sc.max_row + 1) if tuple(sc.cell(rr, k).value for k in (1, 2)) == lab]
    if len(rows) != 1:
        return None
    v = sc[f"{col}{rows[0]}"].value
    ok = (i["kind"] in ("value", "scale") and isinstance(v, (int, float)) and abs(v / i["anchor"] - 1) < 1e-9) or \
         (i["kind"] == "sub" and isinstance(v, str) and all(sb["text"] in NUM.findall(v) for sb in i["subs"])) or \
         (i["kind"] in ("date", "note") and isinstance(v, str) and "2026-11-20" in v or (i["kind"] == "date" and isinstance(v, str) and i["anchor"] in v))
    return f"{col}{rows[0]}" if ok else None


def cells(path):
    wb = openpyxl.load_workbook(path)
    out = {}
    for ws in wb.worksheets:
        if SKIP_SHEETS.match(ws.title):
            continue
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None:
                    out[(ws.title, c.coordinate)] = c.value
    return wb, out


OWN = {}
RAT = {}


def folder_symbol(folder):
    """models_extract.json（地圖代號 → 模型檔）＋ prices.csv 出處欄（地圖代號 → Yahoo 代號）。"""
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


def main():
    a = sys.argv[1:]
    folder, before, after = a[0].rstrip("/"), a[1], a[2]
    own = a[a.index("--own") + 1] if "--own" in a else None
    if not own:
        own = folder_symbol(folder)
    if own:
        OWN[folder] = own
    P = closes()
    global RAT
    RAT = ratios(P)
    _, cb = cells(before)
    wba, ca = cells(after)
    items, amb = [], []
    for (sh, ref), n in ca.items():
        o = cb.get((sh, ref))
        if o == n:
            continue
        if isinstance(n, (int, float)) and not isinstance(n, bool):
            m = pick(match(n, P), sh, ref, wba, own_hint(folder))
            if isinstance(m, str) and not (m == own_hint(folder) or "=" in m or mentions(row_text(wba, sh, ref), m)):
                m = None                     # 數值剛好等於某檔收盤、但同列沒提到該代號：不當價格輸入（防巧合）
            if isinstance(m, str):
                items.append(dict(sheet=sh, cell=ref, kind="value", symbol=m, anchor=n))
            elif isinstance(m, list):
                amb.append((sh, ref, n, m))
            if m is None and isinstance(o, (int, float)) and o and not isinstance(o, bool):
                r_ = n / o
                ms = [s_ for s_, x in RAT.items() if abs(r_ / x - 1) < 5e-3]
                t = row_text(wba, sh, ref)
                hit = [s_ for s_ in ms if mentions(t, s_)]
                if len(hit) == 1:
                    items.append(dict(sheet=sh, cell=ref, kind="scale", symbol=hit[0], anchor=n, anchor_close=P[hit[0]]))
                elif len(hit) > 1:
                    amb.append((sh, ref, n, hit))
        elif isinstance(n, str) and n.startswith("="):
            old = set(NUM.findall(o)) if isinstance(o, str) else set()
            subs, unres = [], []
            for x in dict.fromkeys(t for t in NUM.findall(n) if t not in old):
                m = pick(match(float(x), P), sh, ref, wba, own_hint(folder))
                if m is None:
                    continue
                if isinstance(m, list):
                    unres.append((x, m)); continue
                cnt = sum(1 for t in NUM.findall(n) if abs(float(t) / float(x) - 1) < 1e-12)
                sb = dict(symbol=m, text=x, anchor=float(x))
                if cnt > 1:
                    sb.update(count=cnt, occ=cnt - 1)   # 換價鏈新增的一段在最後
                subs.append(sb)
            if unres:
                amb.append((sh, ref, n[:90], unres))
            elif subs:
                items.append(dict(sheet=sh, cell=ref, kind="sub", subs=subs))
        elif isinstance(n, str) and isinstance(o, str):
            for full in (True, False):
                ao, an = ("2026-11-13", "2026-11-20") if full else ("11-13", "11-20")
                if an in n and o.replace(ao, an) == n:
                    items.append(dict(sheet=sh, cell=ref, kind="date", anchor=an))
                    break
    # 自身代號：具名範圍 px／mkt_px 指到的 value 項
    if not own:
        for nm in ("px", "mkt_px", "PX"):
            if nm in wba.defined_names:
                s_, c_ = list(wba.defined_names[nm].destinations)[0]
                c_ = c_.replace("$", "")
                own = next((i["symbol"] for i in items if i["kind"] == "value" and i["sheet"] == s_ and i["cell"] == c_), None)
                if own:
                    break
    # 出處說明：value／factor 同列、含 2026-11-20 的長文字
    rows = {(i["sheet"], int(re.sub(r"[A-Z]+", "", i["cell"]))): (i.get("symbol") or i["subs"][0]["symbol"]) for i in items if i["kind"] in ("value", "sub", "scale")}
    for (sh, ref), n in ca.items():
        r = int(re.sub(r"[A-Z]+", "", ref))
        if (sh, r) in rows and isinstance(n, str) and not n.startswith("=") and len(n) > 80 and "2026-11-20" in n:
            items.append(dict(sheet=sh, cell=ref, kind="note", symbol=rows[(sh, r)], anchor=P[rows[(sh, r)]]))
    # 日期標籤若與 value／factor 同列，跟該列代號的收盤日（同業報價日可能與自身不同）
    for i in items:
        if i["kind"] == "date":
            r = int(re.sub(r"[A-Z]+", "", i["cell"]))
            if (i["sheet"], r) in rows:
                i["symbol"] = rows[(i["sheet"], r)]
    # 現行成品驗證
    cur = glob.glob(os.path.join(ROOT, folder, "dist", "*.xlsx"))
    bad = []
    if len(cur) == 1:
        wc = openpyxl.load_workbook(cur[0])
        for i in items:
            v = wc[i["sheet"]][i["cell"]].value if i["sheet"] in wc.sheetnames else None
            ok = (i["kind"] in ("value", "scale") and isinstance(v, (int, float)) and abs(v / i["anchor"] - 1) < 1e-9) or \
                 (i["kind"] == "sub" and isinstance(v, str) and all(sb["text"] in NUM.findall(v) for sb in i["subs"])) or \
                 (i["kind"] == "date" and isinstance(v, str) and i["anchor"] in v) or \
                 (i["kind"] == "note" and isinstance(v, str) and "2026-11-20" in v)
            if not ok:
                nc = relocate(wba, wc, i)
                if nc:
                    i["cell"] = nc
                else:
                    bad.append(i)
    items = [i for i in items if i not in bad]
    items.sort(key=lambda i: (i["sheet"], i["kind"], i["cell"]))
    out = dict(folder=folder, own_symbol=own, anchor_file="markets/prices/anchor_20261120.csv",
               source=f"make_manifest.py：比對 {os.path.basename(before)} → {os.path.basename(after)}（px1120）並以現行成品驗證",
               items=items)
    json.dump(out, open(os.path.join(ROOT, folder, "px_inputs.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    k = {}
    for i in items:
        k[i["kind"]] = k.get(i["kind"], 0) + 1
    print(folder, "own", own, k, "ambiguous", len(amb), "moved", len(bad))
    for x in amb[:10]:
        print("  AMB", x)
    for x in bad[:10]:
        print("  MOVED", x)


if __name__ == "__main__":
    main()
