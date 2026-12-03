"""把 explorer JSON 壓成頁面資料並替換 template.html 的 __DATA__。用法：python3 build_page.py <explorer.json> <out.html> [趨勢活頁簿.xlsx]

第三個參數省略時讀 wattonomics/trend/CURRENT 指向的趨勢活頁簿；頁面開頭的趨勢帶（__TREND__）只取自該活頁簿，
先跑 tools/trend_charts/check_trend.py 的檢查，有 ERROR 即停（規格：docs/plan/nomics趨勢圖規格.md）。"""
import json, sys, collections, pathlib
src, out = sys.argv[1], sys.argv[2]
d = json.load(open(src, encoding="utf-8")); R = d["records"]
f = lambda x: None if x in (None, "None", "") else round(float(x), 3)
o = {"src": d["source"]["file"], "sha": d["source"]["sha256"][:12]}
import re, datetime
_m = re.match(r"(\d{4})(\d{2})(\d{2})_Wattonomics_(v\d+(?:\.\d+)*)", o["src"])
o["ver"] = _m.group(4) if _m else None
o["date"] = f"{_m.group(1)}-{_m.group(2)}-{_m.group(3)}" if _m else None
o["built"] = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=8))).strftime("%Y-%m-%d %H:%M（台北）")
mk = collections.defaultdict(dict)
for r in R:
    if r["kind"] == "market_gw": mk[f"{r['path']}|{r['scen']}|{r['delay']}"][r["year"]] = f(r["value"])
o["mkt"] = mk
pg = collections.defaultdict(lambda: collections.defaultdict(dict)); names = {}
for r in R:
    if r["kind"] == "player_gw": pg[r["path"]][r["player"]][r["year"]] = f(r["value"]); names[r["player"]] = r["player_name"]
o["pgw"] = pg; o["pname"] = names
o["cov"] = {r["year"]: f(r["value"]) for r in R if r["kind"] == "coverage"}
o["campus"] = [{k: r.get(k) for k in ("key","name_","operator","user","mw","basis","online_year","online_month","known_delay_m","power_secured","tag","included","delay_evidence","delay_grade")} for r in R if r["kind"] == "campus"]
# 延遲逐站追蹤（v0.1.8；kind＝delay、delay_track）
o["delay"] = {r["player"]: {k: f(v) for k, v in r["values"].items()} for r in R if r["kind"] == "delay"}
o["delay_track"] = [{k: r.get(k) for k in ("id", "scope", "content", "status")} for r in R if r["kind"] == "delay_track"]
for k in ("capex_calendar", "capex_ai", "capex_gw"):
    t = collections.defaultdict(dict)
    for r in R:
        if r["kind"] == k: t[r["player"]][r["year"]] = f(r["value"])
    o[k] = t
sp = collections.defaultdict(dict)
for r in R:
    if r["kind"] == "spend": sp[r["item"]][r["year"]] = f(r["value"])
o["spend"] = sp
o["fund"] = [{"player": r["player"], "name": r["player_name"], "year": r["year"], "period": r["period"], "values": r["values"], "gross": r.get("gross"), "po": r.get("payment_order")} for r in R if r["kind"] == "funding"]
# 資金缺口（v0.1.7 起；v0.1.8 只用基準 A／D0，market 值含 add11；kind＝gap）
g = {"mk": collections.defaultdict(dict), "verdict": {}, "pergw": collections.defaultdict(dict), "player": collections.defaultdict(dict), "pmeta": {}, "total": {}}
for r in R:
    if r["kind"] != "gap": continue
    pt = r["part"]
    if pt == "market": g["mk"][f"{r['scen']}|{r['delay']}"][r["year"]] = {k: (v if isinstance(v, str) else f(v)) for k, v in r["values"].items()}
    elif pt == "verdict": g["verdict"][f"{r['scen']}|{r['delay']}"] = [r["verdict"], r.get("verdict_mc")]
    elif pt == "pergw": g["pergw"][r["item"]][r["year"]] = f(r["value"])
    elif pt == "player": g["player"][r["player"]][r["year"]] = {k: f(v) for k, v in r["values"].items()}
    elif pt == "player_meta": g["pmeta"][r["player"]] = {"cash": f(r["open_cash"]), "committed": f(r["committed"]), "verdict": r["verdict"]}
    elif pt == "total": g["total"] = {k: r[k] for k in ("open_cash", "committed", "ext2026_memo", "buffer_cum", "ocf_missing", "coverage")}
o["gap"] = g if g["mk"] else None
tpl = (pathlib.Path(__file__).parent / "template.html").read_text(encoding="utf-8")
# 趨勢帶（W1–W5）：只讀趨勢活頁簿的 Trend_Charts、Trend 兩張表，本程式不做任何計算
_root = pathlib.Path(__file__).resolve().parents[2]
sys.path.insert(0, str(_root / "tools" / "trend_charts"))
from trend_svg import load_trend, render_band  # noqa: E402
from check_trend import check as _check_trend  # noqa: E402
_tdir = _root / "wattonomics" / "trend"
trend_path = pathlib.Path(sys.argv[3]) if len(sys.argv) > 3 else _tdir / (_tdir / "CURRENT").read_text(encoding="utf-8").split()[0]
_chk = _check_trend(str(trend_path), datetime.date.today())
if _chk["errors"]:
    sys.exit("停止：趨勢活頁簿檢查有 ERROR，不建頁：\n" + "\n".join(_chk["errors"]))
# 頁面有淺色／深色主題（data-theme 與 prefers-color-scheme）：圖卡底色用頁面的 --panel，不用趨勢帶自己的深色規則
band = render_band(load_trend(str(trend_path)), stale_note=_chk["stale"], dark_auto=False, bg="var(--panel)")
if tpl.count("__TREND__") != 1 or tpl.count("__DATA__") != 1:
    sys.exit("停止：template.html 的 __TREND__ 與 __DATA__ 占位須各恰好一個")
pathlib.Path(out).write_text(tpl.replace("__TREND__", band).replace("__DATA__", json.dumps(o, ensure_ascii=False, default=str)), encoding="utf-8")
