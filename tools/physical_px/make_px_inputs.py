"""實體 AI 個股模型接上每週換價：產生 physical_ai/<資料夾>/px_inputs.json（2026-12-21，Andy 要求前 100 大個股模型更新到最新股價）。

做法與 tools/weekly_px/make_manifest.py 的換價清單相同（項目種類 value／sub／datefn／date／note，由 tools/weekly_px/hook.py 套用），
但實體 AI 模型沒有 px1120 換價前後的成品可比對，所以改為掃描現行成品的 In 頁：
  value ：鍵為 px 的列（現價）→ 本公司代號（該列文字裡寫的 Yahoo 代號）。
  datefn：In 頁任何含 =DATE(2026,11,20) 的格（現價日）。
  sub   ：公式裡有一個數字等於某代號 2026-11-20 收盤（依小數位數比對、至少 3 位有效數字），且同列文字寫著該代號 → 同業倍數換價鏈。
  date  ：上述各列標籤（B 欄）裡的「2026-11-20」。
  note  ：上述各列出處（H 欄）末尾加註已換至哪一天。
錨點收盤：physical_ai/data/closes*_20261109_20261120.csv 與 markets/prices/anchor_20261120.csv 的 2026-11-20 收盤。
另列「疑似漏列」：In 頁提到 2026-11-20 收盤、但沒有任何項目的列（例如程式算好寫入的同業倍數），由人判斷。

用法：python3 tools/physical_px/make_px_inputs.py <資料夾> ...   （資料夾＝physical_ai 底下的名稱）
"""
import csv, glob, json, os, re, sys
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.join(ROOT, "tools", "weekly_px"))
import hook  # noqa: E402

ANCHOR_DAY = "2026-11-20"


def anchors():
    a = {}
    for f in sorted(glob.glob(os.path.join(ROOT, "physical_ai", "data", "closes*_20261109_20261120.csv"))) + [hook.ANCHOR]:
        for r in csv.DictReader(open(f, encoding="utf-8")):
            if r["date"] == ANCHOR_DAY and r["close"]:
                a.setdefault(r["symbol"], float(r["close"]))
    return a


def mentions(text, sym):
    """列文字是否寫著這個代號：完整 Yahoo 代號，或交易所代碼（4 碼以上、前後不接數字字母）。"""
    if re.search(r"(?<![A-Za-z0-9._/!$-])" + re.escape(sym) + (r"(?![A-Za-z0-9_.!-])" if len(sym) <= 2 else r"(?![A-Za-z0-9_-])"), text):
        return True
    code = sym.split(".")[0]
    return "." in sym and len(code) >= 4 and re.search(r"(?<![A-Za-z0-9_/.-])" + re.escape(code) + r"(?![A-Za-z0-9_-])", text) is not None


def own_symbols():
    """{資料夾: Yahoo 代號}：讀實體 AI 地圖 data.json（代號→資料夾）與 prices.csv（代號→Yahoo 代號）。"""
    d = json.load(open(os.path.join(ROOT, "physical_ai", "map", "dist", "data.json"), encoding="utf-8"))
    y = {r["tk"]: r["yahoo"] for r in csv.DictReader(open(os.path.join(ROOT, "physical_ai", "map", "data", "prices.csv"), encoding="utf-8"))}
    return {m["folder"]: y[tk] for tk, m in d["models"].items() if y.get(tk)}


def dist_xlsx(folder):
    fs = sorted(glob.glob(os.path.join(ROOT, "physical_ai", folder, "dist", "*.xlsx")))
    if len(fs) != 1:
        sys.exit(f"{folder}：dist 有 {len(fs)} 本活頁簿，無法判斷現行版")
    return fs[0]


SKIP_SHEETS = {"In", "README", "Sens", "Risk", "Sources", "Hist", "Q", "對帳", "Recon"}
SCALE_LAB = re.compile(r"P/E|PE|倍|EV/")


def scan(folder, A, own):
    wb = openpyxl.load_workbook(dist_xlsx(folder))
    ws = wb["In"]
    items, suspect = [], []
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        cells = {c.column_letter: c for c in row if c.value is not None}
        if "A" not in cells:
            continue
        key = str(cells["A"].value)
        text = " ".join(str(c.value) for L, c in cells.items() if L not in "DEF")
        hit = False
        for L in "DEF":
            c = cells.get(L)
            if c is None:
                continue
            v = c.value
            if isinstance(v, str) and hook._DATEFN.search(v):
                items.append({"sheet": "In", "cell": c.coordinate, "kind": "datefn", "anchor": ANCHOR_DAY})
                hit = True
                continue
            if key == "px" and L == "E":
                if not (isinstance(v, (int, float)) and hook.same(v, A[own])):
                    sys.exit(f"{folder}：現價列 {c.coordinate}={v!r} 不等於 {own} 的 2026-11-20 收盤 {A[own]}")
                items.append({"sheet": "In", "cell": c.coordinate, "kind": "value", "symbol": own, "anchor": v, "anchor_close": A[own]})
                hit = True
                continue
            if isinstance(v, str) and v.startswith("="):
                subs = []
                for s, ac in A.items():
                    if not mentions(text, s):
                        continue
                    toks = [m.group(0) for m in hook._TOK.finditer(v) if hook._near(m.group(0), ac)]
                    if toks:
                        subs.append({"symbol": s, "anchor_close": ac, "text": toks[0]})
                if not subs and re.search(r"現行|自身|本公司", str(cells["B"].value) if "B" in cells else ""):
                    toks = [m.group(0) for m in hook._TOK.finditer(v) if hook._near(m.group(0), A[own])]
                    if toks:
                        subs.append({"symbol": own, "anchor_close": A[own], "text": toks[0]})
                if subs:
                    items.append({"sheet": "In", "cell": c.coordinate, "kind": "sub", "subs": subs})
                    hit = True
                continue
            # 程式算好寫入的倍數（同業或本公司「換算至 2026-11-20」的前瞻 P/E）：錨點值 × 最新收盤 ÷ 錨點收盤
            b = str(cells["B"].value) if "B" in cells else ""
            bh = b + " " + (str(cells["H"].value) if "H" in cells else "")
            if L != "E" or not isinstance(v, (int, float)) or isinstance(v, bool):
                continue
            named = [s for s in A if mentions(bh, s) and not s.endswith("=X")]      # 匯率是營運假設，不換
            # 同業或子公司股價本身（例：優必選 pxp_2432、現代汽車 kia_px）→ 換成最新收盤
            eq = [s for s in named if hook.same(v, A[s])]
            if len(eq) == 1:
                items.append({"sheet": "In", "cell": c.coordinate, "kind": "value", "symbol": eq[0], "anchor": v, "anchor_close": A[eq[0]]})
                hit = True
                continue
            # 程式算好寫入、且明寫以 2026-11-20 收盤計的倍數 → 錨點值 × 最新收盤 ÷ 錨點收盤（共識 EPS 不變）
            at_anchor = re.search(r"換算(?:至|到) ?2026-11-20|2026-11-20 收盤 Forward|報價日(?:皆為)? ?2026-11-20|（2026-11-20 收盤；原報價日", bh)
            if SCALE_LAB.search(b) and at_anchor and not re.search(r"報價日未更新|未取得|不進", bh):
                others = [s for s in named if s != own]
                sym = others[0] if len(others) == 1 else own if (not others and re.search(r"自身|現行|本公司", b)) else None
                if sym:
                    items.append({"sheet": "In", "cell": c.coordinate, "kind": "scale", "symbol": sym, "anchor": v, "anchor_close": A[sym]})
                    hit = True
        if hit:
            syms = [it.get("symbol") or it["subs"][0]["symbol"] for it in items[-3:] if it["kind"] in ("value", "sub", "scale")]
            b = cells.get("B")
            if b is not None and isinstance(b.value, str) and ANCHOR_DAY in b.value and syms:
                items.append({"sheet": "In", "cell": b.coordinate, "kind": "date", "anchor": ANCHOR_DAY, "symbol": syms[-1]})
            h = cells.get("H")
            if h is not None and isinstance(h.value, str) and syms:
                items.append({"sheet": "In", "cell": h.coordinate, "kind": "note", "symbol": syms[-1], "anchor": A[syms[-1]], "anchor_close": A[syms[-1]]})
        elif ANCHOR_DAY in text and re.search(r"收盤|P/E|倍|市值|換算", text) and any(isinstance(cells.get(L).value, (int, float)) for L in "DEF" if L in cells):
            suspect.append(f"{key}：{text[:90]}")
    # 其他頁的同業表（Comp、Val 等）：同一列有一格寫著代號、另一格的數字等於該代號 2026-11-20 收盤 → value；同列「2026-11-20」報價日 → date
    for ws2 in wb.worksheets:
        if ws2.title in SKIP_SHEETS:
            continue
        for row in ws2.iter_rows(min_row=1, max_row=ws2.max_row):
            vals = [c for c in row if c.value is not None]
            tick = [str(c.value).strip() for c in vals if isinstance(c.value, str)]
            syms = [t for t in tick if t in A] + [t + sfx for t in tick for sfx in (".T", ".HK", ".KS", ".SZ", ".SS", ".TW", ".TWO") if t + sfx in A and re.fullmatch(r"\d{4,6}", t)]
            if len(syms) != 1 or syms[0].endswith("=X"):
                continue
            sym = syms[0]
            done = {it["cell"] for it in items if it["sheet"] == ws2.title}
            hitrow = False
            for c in vals:
                if c.coordinate in done:
                    continue
                if isinstance(c.value, (int, float)) and not isinstance(c.value, bool) and hook.same(c.value, A[sym]):
                    items.append({"sheet": ws2.title, "cell": c.coordinate, "kind": "value", "symbol": sym, "anchor": c.value, "anchor_close": A[sym]})
                    hitrow = True
            if hitrow:
                for c in vals:
                    if c.value == ANCHOR_DAY and c.coordinate not in done:
                        items.append({"sheet": ws2.title, "cell": c.coordinate, "kind": "date", "anchor": ANCHOR_DAY, "symbol": sym})
    if not any(it["kind"] == "value" for it in items):
        sys.exit(f"{folder}：找不到現價列 px")
    # datefn 一律掛本公司代號（現價日）
    for it in items:
        if it["kind"] == "datefn":
            it["symbol"] = own
    return {"folder": f"physical_ai/{folder}", "own_symbol": own, "anchor_file": "physical_ai/data/closes*_20261109_20261120.csv＋markets/prices/anchor_20261120.csv",
            "source": "tools/physical_px/make_px_inputs.py：掃描現行成品 In 頁（2026-12-21）", "items": items}, suspect


if __name__ == "__main__":
    A = anchors()
    O = own_symbols()
    for f in sys.argv[1:]:
        if O.get(f) not in A:
            sys.exit(f"{f}：地圖代號 {O.get(f)} 沒有 2026-11-20 收盤")
        man, sus = scan(f, A, O[f])
        p = os.path.join(ROOT, "physical_ai", f, "px_inputs.json")
        json.dump(man, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        n = {}
        for it in man["items"]:
            n[it["kind"]] = n.get(it["kind"], 0) + 1
        peers = sorted({sb["symbol"] for it in man["items"] if it["kind"] == "sub" for sb in it["subs"]})
        print(f"{f}\t{man['own_symbol']}\t{n}\t同業 {peers}")
        for s in sus:
            print(f"  疑似漏列 {s}")
