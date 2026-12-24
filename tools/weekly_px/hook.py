"""每週換價掛鉤（2026-11-30，Andy 指示「收盤價每週自動更新」）。

各公司建置程式在最後 `wb.save(...)` 之前呼叫 `hook.apply(wb, "<資料夾>")`。本程式依
`<資料夾>/px_inputs.json`（由 tools/weekly_px/make_manifest.py 產生）把價格相關的輸入格換成
`markets/prices/closes_latest.csv` 的最新收盤；建置程式裡寫的價格是「錨點」（2026-11-20 收盤），不再逐週改寫。

項目種類：
  value  ：輸入格本身就是收盤價（現價、子公司股價）→ 換成最新收盤。
  sub    ：公式裡寫著錨點收盤的數字（同業倍數的換價鏈、子公司或少數股權市值、換算匯率）→ 該數字的每一處都換成最新收盤
           （× unit；換價鏈是連乘，舊收盤若剛好與錨點同值，分子分母會互相抵銷，結果仍正確）。
  scale  ：程式算好寫入的同業倍數或本公司「換算到收盤」的前瞻 P/E → 錨點值 × 最新收盤 ÷ 錨點收盤（共識 EPS 不變）。
  date   ：標籤裡的收盤日期 → 該代號最新收盤日（同一格出現多次時只換第一處，其餘是版本沿革）。
  datefn ：公式 =DATE(2026,11,20) 這類現價日 → 最新收盤日。
  note   ：同列出處說明 → 末尾加註「已換至某日收盤」（原文保留為錨點說明）。
最新收盤與錨點收盤相差在 1e-6 以內時不動任何格（建置結果與改造前相同）。
錨點對不上：正式建置（環境變數 WEEKLY_PX_STRICT=1；run.sh 的 cascade 與 CI）直接報錯；敏感度等案例建置會改版面，略過該格。
錨點日後有股票分割：一律報錯，需人工處理（tools/weekly_px/README.md「股票分割」）。
觀察名單（markets/prices/observe_list.csv；2026-12-19 起）：列在名單、且有 frozen_closes 的資料夾，改讀該凍結收盤檔
（停止每週換價：上游改版時照常重建，但價格停在列入名單當週）；凍結日之後的股票分割不影響這些模型。
"""
import csv
import json
import os
import re

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
LATEST = os.environ.get("WEEKLY_PX_FILE", os.path.join(ROOT, "markets", "prices", "closes_latest.csv"))
SPLITS = os.path.join(ROOT, "markets", "prices", "splits_since_anchor.csv")
# 出處說明裡寫的收盤檔名稱（實體 AI 模型讀合併後的暫存收盤檔，見 tools/physical_px/build_with_px.py）
LABEL = os.environ.get("WEEKLY_PX_LABEL", "markets/prices/closes_latest.csv")
_NOTE = re.compile(r"〔每週換價：[^〕]*〕")
# 公式裡的數字（不含儲存格位址、名稱、函數裡的數字）
_TOK = re.compile(r"(?<![A-Za-z0-9_.$])\d+(?:\.\d+)?(?:[eE][-+]?\d+)?(?![\d.A-Za-z_(])")
_DATEFN = re.compile(r"DATE\(\s*2026\s*,\s*11\s*,\s*20\s*\)")


class _Skip(Exception):
    pass


def _fail(msg):
    if os.environ.get("WEEKLY_PX_STRICT") == "1":
        raise RuntimeError(msg)
    if os.environ.get("WEEKLY_PX_LOG"):
        with open(os.environ["WEEKLY_PX_LOG"], "a", encoding="utf-8") as f:
            f.write("SKIP\t" + msg + "\n")
    raise _Skip()


OBSERVE = os.path.join(ROOT, "markets", "prices", "observe_list.csv")


def observe():
    """觀察名單：{資料夾: 列}（停止每週換價與季報滾入；閱讀頁與地圖列保留並標「觀察」）。"""
    if not os.path.exists(OBSERVE):
        return {}
    return {r["folder"]: r for r in csv.DictReader(open(OBSERVE, encoding="utf-8"))}


def closes_file(folder=None):
    """該資料夾換價要讀的收盤檔：觀察名單且有凍結檔者讀凍結檔，其餘讀最新收盤。"""
    o = observe().get(folder) if folder else None
    if o and o.get("frozen_closes"):
        return os.path.join(ROOT, o["frozen_closes"])
    return LATEST


def _load(folder=None):
    px = {}
    src = closes_file(folder)
    for r in csv.DictReader(open(src, encoding="utf-8")):
        px[r["symbol"]] = (float(r["close"]), r["date"])
    sp = set()
    if os.path.exists(SPLITS):
        rows = list(csv.DictReader(open(SPLITS, encoding="utf-8")))
        if src != LATEST:     # 凍結者：只看凍結收盤日以前的分割（之後的分割不進入這份模型）
            last = max(d for _, d in px.values())
            rows = [r for r in rows if r["date"] <= last]
        sp = {r["symbol"] for r in rows}
    return px, sp


def _fmt(x):
    r = repr(round(float(x), 10))
    return r[:-2] if r.endswith(".0") else r


def _near(t, x):
    """公式裡的數字字串 t 是否就是 x（依 t 的小數位數四捨五入比對：33.026、33.026299 都算 33.026299）。"""
    v = float(t)
    if "." in t and "e" not in t.lower():
        return abs(v - x) <= 0.5 * 10 ** -len(t.split(".")[1]) + 1e-12 and len(t.replace(".", "").lstrip("0")) >= 3
    return abs(v - x) <= 1e-6 * max(1, abs(x))


def same(a, b):
    return abs(float(a) / float(b) - 1) < 1e-6 if b else a == b


def apply(wb, folder):
    path = os.path.join(ROOT, folder, "px_inputs.json")
    if not os.path.exists(path):
        return []
    man = json.load(open(path, encoding="utf-8"))
    px, splits = _load(folder)
    own = man.get("own_symbol")
    log = []
    for it in man["items"]:
        try:
            syms = [sb["symbol"] for sb in it.get("subs", [])] or [it.get("symbol") or own]
            for s in syms:
                if s in splits:
                    raise RuntimeError(f"{folder}：{s} 在錨點日後有股票分割，需人工處理（tools/weekly_px/README.md「股票分割」）")
            c = wb[it["sheet"]][it["cell"]]
            v = c.value
            k = it["kind"]
            if k == "sub":
                if not (isinstance(v, str) and v.startswith("=")):
                    _fail(f"{folder} {it['sheet']}!{it['cell']}：不是公式（模型已改版？重跑 make_manifest.py）")
                for sb in it["subs"]:
                    hit = [m for m in _TOK.finditer(v) if _near(m.group(0), sb["anchor_close"] * sb.get("unit", 1))]
                    if not hit:
                        _fail(f"{folder} {it['sheet']}!{it['cell']}：公式內找不到錨點 {sb['text']}（重跑 make_manifest.py）")
                    s = sb["symbol"]
                    if s in px and not same(px[s][0], sb["anchor_close"]):
                        now, d = px[s]
                        new = _fmt(now * sb.get("unit", 1))
                        for m in reversed(hit):
                            v = v[:m.start()] + new + v[m.end():]
                        log.append((it["sheet"], it["cell"], "sub", s, sb["anchor_close"], now, d))
                c.value = v
                continue
            sym = syms[0]
            if k in ("date", "datefn"):
                if sym not in px:
                    continue
                d = px[sym][1]
                if k == "datefn":
                    a = it.get("anchor", "2026-11-20")      # 錨點日多為 2026-11-20；滾入新一季後改錨點的模型（尼得科 2026-12-18）寫在項目裡
                    pat = re.compile(r"DATE\(\s*" + r"\s*,\s*".join(str(int(x)) for x in a.split("-")) + r"\s*\)")
                    if not (isinstance(v, str) and pat.search(v)):
                        _fail(f"{folder} {it['sheet']}!{it['cell']}：找不到錨點日 {a} 的 DATE()（重跑 make_manifest.py）")
                    if d != a:
                        y, mo, dd = d.split("-")
                        c.value = pat.sub(f"DATE({int(y)},{int(mo)},{int(dd)})", v)
                        log.append((it["sheet"], it["cell"], "datefn", d))
                    continue
                if len(it["anchor"]) == 5:          # 「11-20」短格式
                    d = d[5:]
                if d == it["anchor"]:
                    continue
                if not (isinstance(v, str) and it["anchor"] in v):
                    _fail(f"{folder} {it['sheet']}!{it['cell']}：找不到錨點日期 {it['anchor']}（重跑 make_manifest.py）")
                c.value = v.replace(it["anchor"], d, 1)
                log.append((it["sheet"], it["cell"], "date", d))
                continue
            if sym not in px:
                log.append((it["sheet"], it["cell"], "missing", sym))
                continue
            now, d = px[sym]
            ac = float(it.get("anchor_close", it["anchor"]))
            if k in ("value", "scale"):
                a = float(it["anchor"])
                if not isinstance(v, (int, float)) or abs(v / a - 1) > 1e-9:
                    _fail(f"{folder} {it['sheet']}!{it['cell']}：值 {v!r} 不等於錨點 {a}（模型已改版？重跑 make_manifest.py）")
                if not same(now, ac):
                    c.value = now if k == "value" else a * now / ac
                    log.append((it["sheet"], it["cell"], k, sym, ac, now, d))
            elif k == "note":
                if not same(now, ac) and isinstance(v, str):
                    tag = f"〔每週換價：已換至 {d} 收盤 {_fmt(now)}（{sym}；{LABEL}；本格其餘文字為 {man.get('anchor_date', '2026-11-20')} 錨點說明）〕"
                    c.value = _NOTE.sub("", v) + tag
            else:
                raise RuntimeError(f"未知項目種類 {k}")
        except _Skip:
            continue
    if log and os.environ.get("WEEKLY_PX_LOG"):
        with open(os.environ["WEEKLY_PX_LOG"], "a", encoding="utf-8") as f:
            for x in log:
                f.write(folder + "\t" + "\t".join(map(str, x)) + "\n")
    return log


# ---- 給「在建置程式裡用 Python 算好再寫入」的價格衍生數字（同業倍數中位數、市值法自身倍數）用（2026-12-17）----
# 這類數字不是單一儲存格 × 單一收盤比（例：Microsoft 同業中位數、Alphabet 自身倍數），換價清單表達不了；
# 建置程式改在算的時候讀最新收盤。最新收盤與錨點相差在 1e-6 以內時回傳錨點本身（建置結果與改造前相同）。
ANCHOR = os.path.join(ROOT, "markets", "prices", "anchor_20261120.csv")
_CACHE = {}


def _anchor():
    if "a" not in _CACHE:
        _CACHE["a"] = {r["symbol"]: float(r["close"]) for r in csv.DictReader(open(ANCHOR, encoding="utf-8"))}
    return _CACHE["a"]


def latest(symbol):
    """(收盤, 日期)：最新收盤；與錨點相同（或缺值）時回傳 (錨點收盤, "2026-11-20")。錨點日後有分割時報錯。"""
    px, splits = _load()
    if symbol in splits:
        raise RuntimeError(f"{symbol} 在錨點日後有股票分割，需人工處理（tools/weekly_px/README.md「股票分割」）")
    a = _anchor()[symbol]
    if symbol not in px or same(px[symbol][0], a):
        return a, "2026-11-20"
    return px[symbol]


def ratio(symbol):
    """最新收盤 ÷ 錨點收盤（相同時剛好 1.0）。"""
    now, _ = latest(symbol)
    a = _anchor()[symbol]
    return 1.0 if now == a else now / a
