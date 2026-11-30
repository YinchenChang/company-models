"""每週換價掛鉤（2026-11-30，Andy 指示「收盤價每週自動更新」）。

各公司建置程式在最後 `wb.save(...)` 之前呼叫 `hook.apply(wb, "<資料夾>")`。本程式依
`<資料夾>/px_inputs.json`（由 tools/weekly_px/make_manifest.py 產生）把價格相關的輸入格換成
`markets/prices/closes_latest.csv` 的最新收盤；建置程式裡寫的價格是「錨點」（2026-11-20 收盤），不再逐週改寫。

三種項目：
  value  ：輸入格本身就是收盤價（現價、子公司股價）→ 換成最新收盤。
  sub    ：公式內含錨點收盤（同業倍數 P/E＝原倍數 × 收盤比、換算匯率等）→ 把該數字直接換成最新收盤
           （共識 EPS 不變，與 px1113、px1120 工作單同一換算方法；公式裡看得到換進去的價格）。
  scale  ：程式算好寫入的同業倍數常數 → 錨點倍數 × 最新收盤 ÷ 錨點收盤。
  note   ：同一列的出處說明 → 末尾加註「已換至某日收盤」（原文保留為錨點說明）。
  date   ：標籤裡的收盤日期（例「股價（2026-11-20 收盤）」）→ 改成該公司最新收盤日。
最新收盤等於錨點時不動任何格（建置結果與改造前逐位元相同）。
錨點對不上（模型改版移動了儲存格）或期間有股票分割時直接報錯，不猜：重跑 make_manifest.py 或人工處理。
"""
import csv
import json
import os
import re

_NOTE = re.compile(r"〔每週換價：[^〕]*〕")
# 公式裡的數字（不含儲存格位址、名稱裡的數字）
_TOK = re.compile(r"(?<![A-Za-z0-9_.$])\d+(?:\.\d+)?(?:[eE][-+]?\d+)?(?![\d.A-Za-z_(])")

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
LATEST = os.environ.get("WEEKLY_PX_FILE", os.path.join(ROOT, "markets", "prices", "closes_latest.csv"))
SPLITS = os.path.join(ROOT, "markets", "prices", "splits_since_anchor.csv")


def _load():
    px = {}
    for r in csv.DictReader(open(LATEST, encoding="utf-8")):
        px[r["symbol"]] = (float(r["close"]), r["date"])
    sp = set()
    if os.path.exists(SPLITS):
        sp = {r["symbol"] for r in csv.DictReader(open(SPLITS, encoding="utf-8"))}
    return px, sp


def _fmt(x):
    r = repr(float(x))
    return r[:-2] if r.endswith(".0") else r


class _Skip(Exception):
    pass


def _fail(msg):
    """正式建置（WEEKLY_PX_STRICT=1，run.sh 的 cascade 與 CI）錨點對不上就停；敏感度等案例建置會改版面，略過該格並記錄。"""
    if os.environ.get("WEEKLY_PX_STRICT") == "1":
        raise RuntimeError(msg)
    if os.environ.get("WEEKLY_PX_LOG"):
        with open(os.environ["WEEKLY_PX_LOG"], "a", encoding="utf-8") as f:
            f.write("SKIP\t" + msg + "\n")
    raise _Skip()


def apply(wb, folder):
    path = os.path.join(ROOT, folder, "px_inputs.json")
    if not os.path.exists(path):
        return []
    man = json.load(open(path, encoding="utf-8"))
    px, splits = _load()
    own = man.get("own_symbol")
    log = []
    for it in man["items"]:
        try:
            if it["kind"] == "sub":
                c = wb[it["sheet"]][it["cell"]]
                v = c.value
                if not (isinstance(v, str) and v.startswith("=")):
                    _fail(f"{folder} {it['sheet']}!{it['cell']}：不是公式（模型已改版？重跑 make_manifest.py）")
                for sb in it["subs"]:
                    if sb["symbol"] in splits:
                        raise RuntimeError(f"{folder}：{sb['symbol']} 在錨點日後有股票分割，需人工處理")
                    hit = [m for m in _TOK.finditer(v) if abs(float(m.group(0)) / sb["anchor"] - 1) < 1e-12]
                    if not hit:
                        _fail(f"{folder} {it['sheet']}!{it['cell']}：公式內找不到錨點 {sb['text']}（重跑 make_manifest.py）")
                    if sb["symbol"] in px and px[sb["symbol"]][0] != sb["anchor"]:
                        now, d = px[sb["symbol"]]
                        if len(hit) != sb.get("count", 1):
                            _fail(f"{folder} {it['sheet']}!{it['cell']}：錨點 {sb['text']} 出現次數與清單不符（重跑 make_manifest.py）")
                        m = hit[sb.get("occ", 0)]        # 同一數字出現多次時，只換清單指定的那一個（換價鏈最後一段）
                        v = v[:m.start()] + _fmt(now) + v[m.end():]
                        log.append((it["sheet"], it["cell"], "sub", sb["symbol"], sb["anchor"], now, d))
                c.value = v
                continue
            sym = it.get("symbol") or own
            if sym in splits:
                raise RuntimeError(f"{folder}：{sym} 在錨點日後有股票分割，需人工處理（tools/weekly_px/README.md）")
            ws, ref = wb[it["sheet"]], it["cell"]
            c = ws[ref]
            if it["kind"] == "date":
                if sym not in px:
                    continue
                d = px[sym][1]
                if len(it["anchor"]) == 5:          # 「11-20」短格式
                    d = d[5:]
                if d == it["anchor"]:
                    continue
                v = c.value
                if not (isinstance(v, str) and it["anchor"] in v):
                    _fail(f"{folder} {it['sheet']}!{ref}：找不到錨點日期 {it['anchor']}（模型已改版？重跑 make_manifest.py）")
                c.value = v.replace(it["anchor"], d)
                log.append((it["sheet"], ref, "date", d))
                continue
            if sym not in px:
                log.append((it["sheet"], ref, "missing", sym))
                continue
            now, d = px[sym]
            a = float(it["anchor"])
            if it["kind"] == "value":
                v = c.value
                if not isinstance(v, (int, float)) or abs(v / a - 1) > 1e-9:
                    _fail(f"{folder} {it['sheet']}!{ref}：值 {v!r} 不等於錨點 {a}（模型已改版？重跑 make_manifest.py）")
                if now != a:
                    c.value = now
                    log.append((it["sheet"], ref, "value", sym, a, now, d))
            elif it["kind"] == "scale":
                v = c.value
                if not isinstance(v, (int, float)) or abs(v / a - 1) > 1e-9:
                    _fail(f"{folder} {it['sheet']}!{ref}：值 {v!r} 不等於錨點 {a}（重跑 make_manifest.py）")
                ac = float(it["anchor_close"])
                if now != ac:
                    c.value = a * now / ac
                    log.append((it["sheet"], ref, "scale", sym, ac, now, d))
            elif it["kind"] == "note":
                v = c.value
                if now != a and isinstance(v, str):
                    tag = f"〔每週換價：已換至 {d} 收盤 {_fmt(now)}（{sym}；markets/prices/closes_latest.csv；本格其餘文字為 2026-11-20 錨點說明）〕"
                    c.value = _NOTE.sub("", v) + tag
            else:
                raise RuntimeError(f"未知項目種類 {it['kind']}")
        except _Skip:
            continue

    if log and os.environ.get("WEEKLY_PX_LOG"):
        with open(os.environ["WEEKLY_PX_LOG"], "a", encoding="utf-8") as f:
            for x in log:
                f.write(folder + "\t" + "\t".join(map(str, x)) + "\n")
    return log
