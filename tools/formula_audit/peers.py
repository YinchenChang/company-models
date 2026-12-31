"""檢查 H：同業倍數乘到的是不是對的年度。

做法：不看公式寫法。用 tools/textdb/engine.py 把「Comparable 目標價」那一格重算，逐一微調它用到的每個年度數字
（每股盈餘、營收、EBITDA 等），看目標價跟著動多少，反推出模型實際給各年度的權重；再和日曆另外算出的權重比對：
  往後 12 個月＝目標日（股價日＋12 個月）起算一年；過去 12 個月＝到目標日為止的一年（倍數以近四季營收為分母時用）。
用哪一種由同業倍數的分母決定，逐檔登記在 basis.csv，沒登記的一律當「往後 12 個月」。只和登記的口徑比，不可以挑比較像的那一種：
2026-12-31 以前挑比較像的，越疆用前瞻倍數乘 FY2027（少算一年）看起來就像「過去 12 個月」，只差一個月，被當成年度落後放過。
差超過 1/12（一個月）列為「年度落後」提醒：多半是權重寫死、股價日往後移；差超過 1/4（三個月）就是不符。會計年度結束月在 fy_end.csv（沒列的是 12 月）。
每股盈餘另外核對反推出的倍數＝同業中位數 × 相對倍數係數。
"""
import collections
import csv
import datetime
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "textdb"))
import cols
import engine

num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)
METRIC = re.compile("EPS|每股盈餘|營收|EBITDA|淨利|營業利益|分部利益|NOPAT|毛利|每股淨值|BVPS")
SKIP = re.compile("率|÷|少數|業外|減項|成長|股票|扣|消去|隱含|目標價|Comparable|成本|折舊|FCFF|自由現金流|模組|終值|AMPC|客戶")
CALC = re.compile("Comparable|目標價|每股價值|TTM|NTM|股權價值|倍數|P ?[/／] ?[SE]|權重")   # 估值列上方可能剛好是別張表的年度表頭，不是年度格
CARRY = ("In", "Inputs", "Q", "README", "Sources")
FLOW = ("DCF", "CF", "Recon")   # 年度格照樣停下來，但那是折現用的現金流，不是倍數乘的數字


def fiscal(slug):
    with open(os.path.join(HERE, "fy_end.csv"), encoding="utf-8", newline="") as f: t = {r["模型"]: r["FY2027結束年月"] for r in csv.DictReader(f)}
    y, m = map(int, t.get(slug, "2027-12").split("-")); return datetime.date(y + m // 12, m % 12 + 1, 1) - datetime.timedelta(1)


def basis(slug, name):
    with open(os.path.join(HERE, "basis.csv"), encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            if r["模型"] == slug.split("/")[-1] and re.search(r["列"], name): return r["口徑"]
    return "往後12個月"


def day(v):
    if isinstance(v, datetime.datetime): return v.date()
    if num(v) and 45000 < v < 48000: return datetime.date(1899, 12, 30) + datetime.timedelta(int(v))
    m = re.match(r"(20\d\d)-(\d\d)-(\d\d)", str(v)); return datetime.date(*map(int, m.groups())) if m else None


def price_day(d, n):
    for k in ("px_date", "px_d", "h_asof"):
        if k in n and day(n[k][2]): return day(n[k][2])
    for k in ("tp_date", "tgt_date", "tgt_d", "roll_d2"):
        if k in n and day(n[k][2]): return day(n[k][2]) - datetime.timedelta(365)
    for r in d.get("Val", []):
        m = re.match(r"^現價（(20\d\d-\d\d-\d\d) 收盤", str(r[0]))
        if m: return day(m[1])
    R = [r for s in ("In", "Inputs") for r in d.get(s, [])]
    for rx in ("^(px|px_usd|現價)( |（|$)|^I\\d+ .*現價|^INP_\\d+ px ", "股價日|現價日|收盤"):
        for r in R:
            t = " ".join(str(x) for x in r if x is not None)
            if re.search(rx, t):
                m = re.search(r"20\d\d-\d\d-\d\d", t)
                if m: return day(m[0])
    return None


class Probe(engine.Book):
    """重算目標價；碰到「年度格」就停下來記錄，並可換成微調後的數值。"""
    def __init__(s, path, d): s.H = {t: cols.headers(v) for t, v in d.items()}; s.d = d; s.on = False; s.seen = set(); s.ov = {}; super().__init__(path); s.on = True
    def year(s, k):
        t, c, r = k; h = s.H.get(t, []); y = h[r - 1].get(c - 1) if t not in CARRY and r - 1 < len(h) else None
        if t == "Val" and y and sum(z[1] >= 2027 for z in h[r - 1].values()) < 4: return None   # Val 頁多數表頭是歷史倍數表
        if t == "Val" and y and sum(z[1] >= 2027 and j < len(s.d[t][r - 1]) and num(s.d[t][r - 1][j]) for j, z in h[r - 1].items()) < 4: return None   # 情境 A／B／C 並排的列，只是上方剛好有別張表的年度表頭
        if not y or y[0] != "Y" or y[1] < 2025: return None
        return None if CALC.search(" ".join(map(str, s.d[t][r - 1][:2]))) else y[1]
    def get(s, t, c, r):
        k = (t, c, r)
        if s.on and s.year(k):
            x = s.cells.get(k); v = s.cached.get(k) if isinstance(x, tuple) else x
            if num(v): s.seen.add(k); return s.ov.get(k, float(v))
        return super().get(t, c, r)


def weights(b, d, at):
    """at＝目標價那一格（欄, 列）；回傳（重算值, {年度列: {年度: 目標價對它的導數}}）。"""
    v0 = b.get("Val", *at); g = collections.defaultdict(dict); R = []
    for k in sorted(b.seen):
        l = str(d[k[0]][k[2] - 1][0] or d[k[0]][k[2] - 1][1])
        if k[0] not in FLOW and not SKIP.search(re.sub(r"（.*", "", l)): R.append((k, l))
    for k, l in [x for x in R if METRIC.search(x[1])] or [x for x in R if x[0][0].startswith("PL")]:   # 分部營收列常只寫分部名稱
        x = b.cells[k]; v = float(b.cached[k] if isinstance(x, tuple) else x); e = max(abs(v) * 1e-4, 1e-6); u = []
        for z in (v + e, v - e): b.val = {}; b.ov = {k: z}; u.append(b.get("Val", *at))
        b.val = {}; b.ov = {}; g[(k[0], k[2], l)][int(b.year(k))] = (u[0] - u[1]) / 2 / e
    return v0, g


def overlap(a, end):
    """從 a 起算一年，落在各會計年度的比例；end＝FY2027 結束日。"""
    out = {}
    for m in range(-3, 6):
        e = (end - a).days / 365 + m; o = min(e, 1) - max(e - 1, 0)
        if o > 1e-3: out[2027 + m] = o
    return out


def first(V, rx, no="$^"):
    for i, r in enumerate(V):
        if isinstance(r[0], str) and re.search(rx, r[0].strip()) and not re.search(no, r[0]):
            for j, x in enumerate(r[1:], 1):
                if num(x): return x, (j + 1, i + 1)
    return None, None


def cell(d, cm):
    """要反推的那一格：未調整的 Comparable 目標價優先（調整係數裡可能也用到本公司成長率）。"""
    v, at = first(d["Val"], r"^Comparable 目標價（(市場主流同業法|情境加權；未調整)", "不進")
    if at: return at
    if cm is not None:
        for i, r in enumerate(d["Val"]):
            for j, x in enumerate(r):
                if num(x) and abs(x - cm) <= 1e-9 * abs(cm): return j + 1, i + 1
    return first(d["Val"], r"^Comparable.*(進加權|每股|未調整)|^各情境目標價（分部加總|^分部加總每股|^加權目標價")[1]


def check(path, slug, d, n, cm):
    """回傳（不符清單, 寫法清單, 是否讀得到）。"""
    at = cell(d, cm); P = price_day(d, n)
    if not at or not P: return [], {}, False
    b = Probe(path, d); v0, g = weights(b, d, at); bad = []; pats = {}
    if abs(v0 - d["Val"][at[1] - 1][at[0] - 1]) > 1e-8 * abs(v0): bad.append(("重算", "Comparable 目標價重算", v0, d["Val"][at[1] - 1][at[0] - 1], None))
    T = datetime.date(P.year + 1, P.month, min(P.day, 28 if P.month == 2 else 31)); end = fiscal(slug)
    back = datetime.date(T.year - 1, T.month, T.day); win = {"往後12個月": overlap(T, end), "過去12個月": overlap(back, end), "本期年度": {2027: 1.0}}; got = 0; eps = 0
    for (s, r, l), w in g.items():
        tot = sum(w.values())
        if abs(tot) < 1e-12 * abs(v0): continue
        w = {y: x / tot for y, x in w.items() if abs(x / tot) > 1e-3}
        if min(w.values()) < 0 or max(w) >= 2030 or max(w) <= 2026: continue   # 成長率、折現用的遠年、評價日以前的滾動，都不是倍數乘的年度
        got += 1
        name = re.sub(r"情境 ?[ABC]｜?|（.*|\(.*|[ ｜　]", "", l)[:14]
        k = basis(slug, f"{s}!{r} {name}"); dev = max(abs(w.get(y, 0) - win[k].get(y, 0)) for y in {*w, *win[k]})
        sh = lambda o: "、".join(f"FY{y} {x:.0%}" for y, x in sorted(o.items()))
        if dev > 1 / 12: bad.append(("重算" if dev > 1 / 4 else "年度落後", f"同業倍數乘的年度：{name}", f"{k}：" + sh(win[k]), sh(w), None))
        else: pats[("同業年度", slug, f"{name}｜{k}")] = f"{s}!{r}"
        if re.search("EPS|每股盈餘", l): eps += tot
    if eps:
        med = first(d["Val"], r"^同業.*(P/E|本益比).*中位|^同業前瞻.*中位")[0]
        if med and abs(eps / med - 1) > 1e-4: pats[("同業倍數", slug, "每股盈餘實際乘的倍數不等於同業中位數（另有換匯、混合或調整）")] = f"Val!{at[1]}"
    return bad, pats, got > 0
