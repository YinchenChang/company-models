"""實體 AI 地圖核對：用法 python3 physical_ai/map/check_map.py ；失敗＝結束碼 1。
1. data.json 線指標、個股目標價、收支關卡、分部價值都能回溯到出處儲存格（重新開檔讀值比對）；收盤＝data/prices.csv。
2. 評等只用五級（另收支不足、暫停評等、未上市）；兩種方法加權還原上檔空間、標記依級距重算；把握與暫停評等＝CSV；上檔空間＝目標價 ÷ 收盤 − 1、評等依門檻重算一致。
3. 地位分數、價值鏈分量由 CSV 與線模型獨立重算一致；門檻跨過年份獨立重算一致；低 ≤ 基準 ≤ 高；各級家數加總＝公司總數。
4. 跨圖列都有主圖模型目標價（AI 算力地圖 data.json）或為分部估值。
5. 頁面與 data.json 沒有內部路徑；公司檔案沒有寫死地位分數、名次；導讀每點不超過 150 字；人形回本期各情形獨立重算；公司檔案只引用最新版線模型與個股模型；悲觀情境用同一組輸入比較。
6. 公開 repo 無個人或工作情境字樣（data、dist、README、程式）。
"""
import csv, glob, json, os, re, sys
import openpyxl
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
D = json.load(open(os.path.join(HERE, "dist", "data.json"), encoding="utf-8"))
fail, cache = [], {}

def cell(path, ref):
    wb = cache.setdefault(path, openpyxl.load_workbook(os.path.join(ROOT, path), data_only=True))
    sh, a = ref.split("!")
    return wb[sh][a.split(":")[0]].value

def close(a, b, tol=1e-6):
    return isinstance(a, (int, float)) and isinstance(b, (int, float)) and abs(a - b) <= tol * max(1, abs(b))

# 頁面與 data.json 的出處只寫模型名稱與版號；核對時由名稱找回檔案（同名同版只能有一份內容）
sys.path.insert(0, os.path.join(ROOT, "markets", "invest_map"))
from profiles_md import public_text  # noqa: E402
IDX, NEW_LINE = {}, {}
for _p in sorted(glob.glob(os.path.join(ROOT, "**", "dist", "*.xlsx"), recursive=True)):
    IDX[public_text(os.path.basename(_p))] = os.path.relpath(_p, ROOT)
    if os.path.join("physical_ai", "lines") in _p:
        NEW_LINE[os.path.basename(_p)] = os.path.relpath(_p, ROOT)
real = lambda f: f if os.path.exists(os.path.join(ROOT, f)) else IDX.get(f) or sys.exit(f"出處「{f}」找不到對應的模型檔")

def refs(src):
    """「檔案｜頁!C3:E3；頁!A1、A2」→ 儲存格值清單"""
    f, _, rest = src.partition("｜"); f = real(f)
    out = []
    for part in rest.split("；"):
        sh, _, cs = part.partition("!")
        for a in cs.split("、"):
            m = re.fullmatch(r"([A-Z]+)(\d+)(?::([A-Z]+)\2)?", a)
            c0 = openpyxl.utils.column_index_from_string(m[1]); c1 = openpyxl.utils.column_index_from_string(m[3]) if m[3] else c0
            out += [cell(f, f"{sh}!{openpyxl.utils.get_column_letter(c)}{m[2]}") for c in range(c0, c1 + 1)]
    return out

# 1a 線指標：值都在出處儲存格裡、低 ≤ 基準 ≤ 高、單位不重複百分號
n = 0
for L in D["lines"]:
    if not L.get("concl"):
        fail.append(f"線 {L['code']} 沒有結論句")
    for m in L["metrics"]:
        want = [x for x in refs(m["src"]) if isinstance(x, (int, float))]
        have = [x for x in (m["lo"], m["base"], m["hi"]) if x is not None]
        n += 1
        if sorted(have) != have or not all(any(close(h, w) for w in want) for h in have) or len(want) != len(have):
            fail.append(f"線指標 {m['lab']} 與 {m['src']} 不符，或低高順序不對")
        if m["fmt"] == "pct" and "%" in m["unit"]:
            fail.append(f"線指標 {m['lab']} 單位重複百分號")
# 1a-2 門檻：獨立重讀線模型，重算跨過年份與狀態
LF = {k: next(real(m["src"].split("｜")[0]) for m in l["metrics"]) for k, l in ((l["code"], l) for l in D["lines"])}
def ds(k):
    wb = cache.setdefault(LF[k], openpyxl.load_workbook(os.path.join(ROOT, LF[k]), data_only=True))
    return {str(r[0]): r for r in wb["下游取數"].iter_rows(values_only=True) if r[0] is not None}
RT, T = ds("1"), {t["id"]: t for t in D["thresholds"]}
for key in ("WAYMO", "TSLA_MY", "TSLA_CC", "CN"):
    first = lambda pk: next((y for y in range(2026, 2033) if f"{pk}_{y}" in RT and RT[f"RT_CPM_{key}_{y}"][3] <= RT[f"{pk}_{y}"][3]), None)
    own, avg = first(f"RT_OPPRICE_{key}"), first("RT_PRICE")
    t = T[f"RT_{key}"]
    if t["own_year"] != own or t["year"] != own or t["avg_year"] != (None if key == "CN" else avg) or not close(t["thr"], RT[f"RT_OPPRICE_{key}_2030"][3]):
        fail.append(f"門檻 {key} 跨過年份與線模型重算不符")
    # 反證：樂觀成本（低欄）對基準車資、不計研發與平台的營運成本對自家車資；只在線模型有自家車資的年份比
    ys_ = [y for y in range(2026, 2033) if f"RT_OPPRICE_{key}_{y}" in RT]
    low_ = lambda pk, col: next((y for y in ys_ if RT[f"{pk}_{key}_{y}"][col] <= RT[f"RT_OPPRICE_{key}_{y}"][3]), None)
    if t["good_year"] != low_("RT_CPM", 2) or t["opex_year"] != low_("RT_OPEX", 3) or not close(t["opex0"], RT[f"RT_OPEX_{key}_{ys_[0]}"][3]) or not close(t["own0"], RT[f"RT_OPPRICE_{key}_{ys_[0]}"][3]):
        fail.append(f"門檻 {key} 樂觀成本或營運成本的跨過年份與線模型重算不符")
c1_ = next(l["concl"] for l in D["lines"] if l["code"] == "1")
if "基準情境" not in c1_ or "基準情境" not in D["lead"][1] or "樂觀情境" not in c1_:
    fail.append("Robotaxi 結論沒有標明基準情境，或線 1 沒有寫樂觀情境的反證")
if T["HUM"]["year"] != ds("4")["HUM_CROSS_YEAR"][3] or T["HUM"]["year"] != next((h["year"] for h in D["hum_cases"] if h["key"] == "base"), None):
    fail.append("人形跨過年份與線模型不符")
# 人形回本期：用線模型的輸入頁與情境頁獨立重算每年、每種情形（不引用 judge.py）
hw = cache[LF["4"]]; hi_ = {str(r[0]): r for r in hw["輸入"].iter_rows(values_only=True) if r[0]}; hv = lambda k, c=8: hi_[k][c]
def hum_block(name):
    on, out = False, {}
    for r in hw["情境"].iter_rows(values_only=True):
        if str(r[0]).startswith("情境："):
            on = str(r[0]) == f"情境：{name}"
        elif on and r[0] and str(r[0]).split("（")[0] in ("售價", "相對人工生產力", "一名監看人員可看幾台", "回本期", "累積中點"):
            out[str(r[0]).split("（")[0]] = r[1:11]
    return out
def hum_pay(price, prod, sup, util=None, down=None, soft=None):
    hrs = 8760 * (util or hv("util")); live = hrs * (1 - (down or hv("down")))
    net = live * prod * hv("wage_us") - hv("maint") * price - hv("pkw") * hrs * hv("elec") - (soft or hv("soft")) - live / sup * hv("wage_us")
    return price * (1 + hv("deploy")) / net if net > 0 else 99
HB = hum_block("基準"); CS = {h["key"]: h for h in D["hum_cases"]}
P_, G_, U_ = HB["售價"], HB["相對人工生產力"], HB["一名監看人員可看幾台"]
for name in ("低", "基準", "高"):      # 公式先對線模型三個情境逐年驗證
    b = hum_block(name)
    if len(b) != 5 or any(not close(hum_pay(b["售價"][i], b["相對人工生產力"][i], b["一名監看人員可看幾台"][i]), b["回本期"][i]) for i in range(10)):
        fail.append(f"人形回本公式與線模型{name}情境不符")
for key, f in dict(base=lambda i: (P_[i], G_[i], U_[i]), hold=lambda i: (P_[i], G_[0], U_[i]), holdsup=lambda i: (P_[i], G_[i], U_[0]), holdprice=lambda i: (P_[0], G_[i], U_[i]),
                   holdboth=lambda i: (P_[i], G_[0], U_[0]), low=lambda i: (P_[i], hv("prod", 4), U_[i]), high=lambda i: (P_[i], max(G_[i], hv("prod", 6)), U_[i])).items():
    want = [hum_pay(*f(i)) for i in range(10)]
    if any(not close(w, CS[key]["vals"][str(2026 + i)]) for i, w in enumerate(want)) or CS[key]["year"] != next((2026 + i for i, w in enumerate(want) if w <= hv("thr")), None):
        fail.append(f"人形情形「{CS[key]['name']}」與獨立重算不符")
# 只改一項的情形：一班、停機率與軟體費取輸入頁高值、學習率取情境頁低值（售價依累積出貨中點每倍增降幅重算）
LR = next(r for r in hw["情境"].iter_rows(values_only=True) if str(r[0]).startswith("學習率")); MP = HB["累積中點"]
import math
slow = [P_[0] * (1 - LR[1]) ** math.log2(MP[i] / MP[0]) for i in range(10)]
for key, f in dict(oneshift=lambda i: hum_pay(P_[i], G_[i], U_[i], util=hv("util", 4)), down_hi=lambda i: hum_pay(P_[i], G_[i], U_[i], down=hv("down", 6)),
                   soft_hi=lambda i: hum_pay(P_[i], G_[i], U_[i], soft=hv("soft", 6)), lr_lo=lambda i: hum_pay(slow[i], G_[i], U_[i])).items():
    want = [f(i) for i in range(10)]; yr_ = next((2026 + i for i, w in enumerate(want) if w <= hv("thr")), None)
    if any(not close(w, CS[key]["vals"][str(2026 + i)]) for i, w in enumerate(want)) or CS[key]["year"] != yr_ or T["HUM"]["one_year" if key == "oneshift" else f"{key}_year"] != yr_:
        fail.append(f"人形情形「{CS[key]['name']}」與獨立重算不符")
if T["HUM"]["shifts"] != round(hv("util") / hv("util", 4)) or (T["HUM"]["year"] and "每天開" not in next(l["concl"] for l in D["lines"] if l["code"] == "4")):
    fail.append("人形前提沒有寫每天幾班，或班數與線模型不符")
h = T["HUM"]
if not (close(h["base"], hum_pay(P_[0], G_[0], U_[0])) and close(h["lo"], hum_pay(P_[0], hv("prod", 6), U_[0])) and close(h["hi"], hum_pay(P_[0], hv("prod", 4), U_[0]))
        and close(h["sup_lo_pay"], hum_pay(P_[0], G_[0], hv("sup", 4))) and h["hold_year"] == CS["hold"]["year"] and h["both_year"] == CS["holdboth"]["year"]):
    fail.append("人形門檻列與獨立重算不符")
if abs(hv("wage_us") / ds("5")["WH_W_LOADED_US"][3] - 1) > 1e-3:
    fail.append("人形線與倉儲線的工人時薪不同")
_w5 = [r for r in cache[LF["5"]]["情境"].iter_rows(values_only=True)]; _i5 = next(i for i, r in enumerate(_w5) if str(r[0]).startswith("全負擔時薪"))
if not (close(h["wh_hr30"], ds("5")["WH_HUMANOID_COST_HR_2030"][3]) and close(h["wh_wage30"], next(r for r in _w5[_i5:] if r[0] == "基準")[[str(x) for x in _w5[_i5 + 1]].index("2030")]) and close(T["WH_AMR"]["pay_ramp"], ds("5")["WH_AMR_PAYBACK_RAMP"][3])):
    fail.append("倉儲線 2030 年人形時成本、時薪或首年爬坡回本期與線模型不符")
q_ = D["extra"]["CC_FARE_1204"]["值"]; qy = next((y for y in range(2026, 2033) if RT[f"RT_CPM_TSLA_CC_{y}"][3] <= q_), None)
if qy and f"{qy} 年成本就會低於它" not in next(l["concl"] for l in D["lines"] if l["code"] == "1"):
    fail.append("Cybercab 抽樣車資反證的年份與線模型不符")
for t in D["thresholds"]:
    if t["id"][:2] in ("IR", "WH") and (t["st"] in ("ok", "frag")) != (t["base"] <= t["thr"]):
        fail.append(f"門檻 {t['id']} 狀態與數值不符")
# 1a-3 前提是否過門檻：獨立重算（六軸兩項敏感度對線模型敏感度頁；倉儲悲觀情境用同一組輸入的人工成本）
wsx = lambda k, sh: cache[LF[k]][sh]
ds("3"); ds("5")
sens = {str(r[1]): r for r in wsx("3", "敏感度").iter_rows(values_only=True) if len(r) > 6 and str(r[1]) in ("FTE", "SHIFTS") and isinstance(r[5], (int, float))}
if not (close(T["IR_cn6ax"]["half"], sens["FTE"][5]) and close(T["IR_cn6ax"]["one"], sens["SHIFTS"][5])):
    fail.append("國產六軸的單班或減半人數回本期與線模型敏感度頁不符")
for k in ("IR_cn6ax", "IR_cncobot", "IR_for6ax"):
    f = "FTE_C" if "cobot" in k else "FTE"; kw = "KW_C" if "cobot" in k else "KW"; body = {"IR_cn6ax": "BODY_6AX", "IR_cncobot": "BODY_COBOT", "IR_for6ax": "BODY_6AX_F"}[k]
    ii = {str(r[0]): r for r in wsx("3", "輸入").iter_rows(values_only=True) if r[0]}
    inv0 = ii[body][4] * (1 + ii["INTEG_C" if "cobot" in k else "INTEG"][4])
    net = (ii["WAGE"][4] * ii["LOAD"][4] * ii[f][3] - ii[kw][4] * ii["HRS"][4] * ii["ELEC"][4]) * ii["SHIFTS"][3] - inv0 * ii["MAINT"][4]
    if not close(T[k]["both"], inv0 / net if net > 0 else 99) or bool(T[k]["bad_ok"]) != (T[k]["both"] <= T[k]["thr"]) or T[k]["both"] < max(T[k]["one"], T[k]["half"]):
        fail.append(f"{k} 前提判斷不符")
wi = {str(r[0]): r for r in wsx("5", "輸入").iter_rows(values_only=True) if r[0]}
for k, m_col in (("WH_AMR", 4), ("WH_ASRS", 3)):      # AMR 悲觀情境沒有動人工效率；立體倉儲把人工效率取低值
    man = wi["W0"][4] * wi["LF"][4] / wi["M"][m_col]
    if not close(T[k]["thr_bad"], man, 1e-9) or bool(T[k]["bad_ok"]) != (T[k]["hi"] <= man):
        fail.append(f"{k} 悲觀情境沒有和同一組輸入的人工成本比")
for t in D["thresholds"]:
    if t["st"] == "ok" and t.get("bad_ok") in (False, 0) or t["st"] == "frag" and t.get("bad_ok") in (True, 1):
        fail.append(f"{t['id']} 狀態與前提不符")
for i, x in enumerate(D["lead"], 1):
    k = len(re.sub(r"<[^>]+>", "", x))
    if k > 150:
        fail.append(f"導讀第 {i} 點 {k} 字，超過 150 字")
for m in D["market"]:
    if not m["lo"] <= m["base"] <= m["hi"] or m["base"] > 1000:
        fail.append(f"2030 市場 {m['name']} 低高順序或單位不對")
if len(D["lead"]) != 4 or len(D["invest_lead"]) != 3:
    fail.append("導讀不是四點，或可投資性開頭不是三點")
if not close(D["hum_rough"], ds("4")["SHIP_2030"][3] * ds("4")["HUM_PRICE_2030"][3] / 1e9):
    fail.append("人形整機粗算與線模型出貨 × 售價不符")
bad = re.search(r"None|nan|undefined|線 ?[123][ab]|線框架|待核", json.dumps([D["lead"], D["invest_lead"], [l["concl"] for l in D["lines"]], [p["basis"] for p in D["positions"]], [s["basis"] for s in D["segments"]]], ensure_ascii=False))
if bad:
    fail.append(f"頁面文字有「{bad.group(0)}」")
# 1b 個股
prices = {r["tk"]: r for r in csv.DictReader(open(os.path.join(HERE, "data", "prices.csv"), encoding="utf-8"))}
inv = json.load(open(os.path.join(ROOT, "markets/invest_map/dist/data.json"), encoding="utf-8"))
ib = {v["tk"]: v for v in inv["valuation"]}
CROSS = {"NVDA-C": "NVDA", "2330": "2330", "AMZN": "AMZN", "TER": "TER", "2308": "2308", "2317": "2317", "QCOM": "QCOM"}   # QCOM：2026-12-21 起讀 AI 算力地圖的 qualcomm/ 模型
TIERS = {"強力買進", "買進", "中立", "放空", "強力放空"}
rec5 = lambda u: "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"
book = openpyxl.load_workbook(sorted(glob.glob(os.path.join(HERE, "dist", "*_實體AI地圖_資料_*.xlsx")), key=lambda p: [int(x) for x in re.search(r"_v([\d.]+)\.xlsx$", p).group(1).split(".")])[-1], data_only=False)
Vb = {r[0].value: [c.value for c in r] for r in book["估值"].iter_rows(min_row=2) if r[0].value}
SUSP = {r["代號"]: r for r in csv.DictReader(open(os.path.join(HERE, "data", "suspended.csv"), encoding="utf-8"))}
CONF = {r["代號"]: r for r in csv.DictReader(open(os.path.join(HERE, "data", "confidence.csv"), encoding="utf-8"))}
LVL = ["強力放空", "放空", "中立", "買進", "強力買進"]
for tk, v in D["valuation"].items():
    if (v["conf"] or None) != (CONF[tk]["把握"] if tk in CONF else None) or bool(v["susp"]) != (tk in SUSP) or (v["conf"] and not v["conf_date"]):
        fail.append(f"{tk} 把握或暫停評等與 CSV 不符")
    if v["conf"] and (v["conf_new"] != CONF[tk]["檢查後變動"] or bool(v["conf_new"]) != bool(v["conf_new_date"])):
        fail.append(f"{tk} 檢查後變動與 CSV 不符")
    if v["dcf_up"] is not None:      # 兩種方法加權後要還原上檔空間；標記依評等級距重算
        if not close(v["dcf_w"] * (1 + v["dcf_up"]) + (1 - v["dcf_w"]) * (1 + v["cmp_up"]), 1 + v["up"], 1e-6):
            fail.append(f"{tk} 兩種方法加權還原不了上檔空間")
        g = abs(LVL.index(rec5(v["dcf_up"])) - LVL.index(rec5(v["cmp_up"])))
        if v["mflag"] != ("兩法不一致" if g >= 2 else "方向相反" if g == 1 and v["dcf_up"] * v["cmp_up"] < 0 else ""):
            fail.append(f"{tk} 兩種方法標記不符")
for tk, v in D["valuation"].items():
    tp = Vb[tk][4]
    if tk in CROSS:
        ok = close(tp, ib[CROSS[tk]]["center"]); pk = CROSS[tk]
    else:
        f, ref = Vb[tk][5].split("｜"); ok = close(tp, cell(f, ref)); pk = tk
        f, ref = v["gate_src"].split("｜")
        if not close(v["gate"], cell(real(f), ref)):
            fail.append(f"{tk} 收支關卡與 {v['gate_src']} 不符")
    if not ok:
        fail.append(f"{tk} 目標價不符出處")
    if not close(v["close"], float(prices[pk]["close"])) or v["close_date"] != prices[pk]["date"]:
        fail.append(f"{tk} 收盤與 prices.csv 不符")
    if not close(v["up"], tp / v["close"] - 1, 1e-9):
        fail.append(f"{tk} 上檔空間不等於目標價 ÷ 收盤 − 1")
    if v["vtier"] not in TIERS or v["vtier"] != rec5(v["up"]):
        fail.append(f"{tk} 估值評等 {v['vtier']} 與五級規則不符")
    exp = "暫停評等" if tk in SUSP else "收支不足" if (v["gate"] is not None and v["gate"] < 0 and v["vtier"] in ("強力買進", "買進")) else v["vtier"]
    if v["tier"] != exp:
        fail.append(f"{tk} 最終分級 {v['tier']} ≠ {exp}")
    if v["tw"] and v["tp"] is not None:
        fail.append(f"{tk} 台股不得顯示目標價")
for tk, s in D["segvals"].items():
    for val, src in zip((s["lo"], s["base"], s["hi"], s["mid"]), s["src"].split("；")):
        f, ref = src.split("｜")
        if not close(val, cell(real(f), ref)):
            fail.append(f"{tk} 分部價值不符 {src}")
# 2/3 地位與評等集合
pos_csv = {r["代號"]: r for r in csv.DictReader(open(os.path.join(HERE, "data", "positions.csv"), encoding="utf-8"))}
ALLOWED = TIERS | {"收支不足", "暫停評等", "未上市"}
seg_csv = {r["代碼"]: r for r in csv.DictReader(open(os.path.join(HERE, "data", "segments.csv"), encoding="utf-8"))}
S2 = {s["code"]: s for s in D["segments"]}
for c, r in seg_csv.items():
    x = S2[c]["bom"]
    want = float(r["價值鏈分量（判斷）"]) if x is None else 100 if x >= .2 else 75 if x >= .1 else 50 if x >= .03 else 25
    if (x is None) == bool(r["人形 BOM 對應列"]) or S2[c]["vc"] != want:
        fail.append(f"次產業 {c} 價值鏈分量不符級距")
if sum(D["meta"]["tiers"].values()) != len({p["val_key"] or p["seg_key"] or p["tk"] for p in D["positions"]}):
    fail.append("各級家數加總不等於公司總數")
for p in D["positions"]:
    if p["tier"] not in ALLOWED:
        fail.append(f"{p['tk']} 分級 {p['tier']} 不在允許集合")
    r = pos_csv[p["tk"]]; ir = {"1": 100, "2": 60, "3": 30}
    sc = .4 * (ir[seg_csv[p["seg"]]["不可替代性（1–3）"]] + ir[r["公司重要性（1–3）"]]) / 2 + .35 * (125 - 25 * int(r["市場位置（1–4）"])) + .25 * S2[p["seg"]]["vc"]
    if not close(p["score"], sc, 1e-9):
        fail.append(f"{p['tk']} 地位分數與 CSV 重算不符")
    if p["cross"] and not (p["val_key"] or p["seg_key"]):
        fail.append(f"跨圖列 {p['tk']} 沒有主圖模型")
    if p["cross"] and p["val_key"] and "算力" not in D["valuation"][p["val_key"]]["map"]:
        fail.append(f"跨圖列 {p['tk']} 主圖不是 AI 算力地圖")
# 5 v0.2：線號、分組、站際切換、公司檔案
codes = [g["code"] for g in D["groups"]]
if codes != ["1", "2", "3", "4", "5", "6A", "6B", "6C", "6D"]:
    fail.append(f"分組代碼 {codes} 不是 1–5、6A–6D")
if sorted(x for g in D["groups"] for x in g["subs"]) != sorted(s["code"] for s in D["segments"]):
    fail.append("分組未恰好涵蓋全部次產業")
if [l["code"] for l in D["lines"]] != ["1", "2", "3", "4", "5", "6"]:
    fail.append("線號不是 1–6")
html_txt = open(os.path.join(HERE, "dist", "index.html"), encoding="utf-8").read()
sw = re.search(r'<nav class="site-switch".*?</nav>', html_txt, re.S)
if not (sw and 'href="../"' in sw.group(0) and 'href="../software_ai/"' in sw.group(0) and '<span aria-current="page">實體 AI</span>' in sw.group(0) and 'class="tab' not in sw.group(0)):
    fail.append("頁首站際切換（算力｜實體 AI｜軟體 AI）不正確")
# 6 v0.3：個股模型 HTML（本專案 8 份都要有、檔案存在、與 xlsx 同版；跨圖連 AI 算力地圖 models/）；可投資性頁有散布圖與分級篩選
MD = D.get("models", {})
for k in ("TSLA", "6324", "6268", "2049", "6954", "6506", "WAYMO", "TSLA-RT", "MBLY", "9660", "PONY", "9880", "UNITREE", "2590", "SYM", "1316", "6481", "688017", "6273", "6861", "6383", "003021", "WRD", "6471", "NOVT", "AUTO", "KGX", "300124", "601100", "RRX", "603501", "2382.HK", "603667", "603728", "002050", "601689", "002747", "2498", "HSAI", "SHA0", "6594", "688322", "002472", "9868", "2015", "011070", "277810", "3665", "603596", "603662", "6474", "4585", "454910", "2432", "2464", "4576", "1504", "012330", "7012", "006400", "373220", "OCDO", "OUST", "3008", "3406", "1536", "1597", "002896", "603009", "300580", "300007"):
    m = MD.get(k)
    if not m:
        fail.append(f"{k} 沒有個股模型 HTML"); continue
    for fn in (m["file"], m["xlsx"]):
        if not os.path.exists(os.path.join(ROOT, "physical_ai", m["folder"], "dist", fn)):
            fail.append(f"{k} 模型檔不存在：{m['folder']}/dist/{fn}")
    if m["file"][:-5] != m["xlsx"][:-5] or not m["url"].startswith("models/"):
        fail.append(f"{k} 模型 HTML 與 xlsx 不同版或連結不在 models/")
if "const staleRead=" not in html_txt or "閱讀頁用的是舊版模型" not in html_txt:
    fail.append("閱讀頁版本舊於地圖時沒有提示")
for k, itk in CROSS.items():
    m = MD.get(k)
    if not m or not m["url"].startswith("../models/") or inv["models"][itk]["file"] != m["file"]:
        fail.append(f"跨圖 {k} 模型連結與 AI 算力地圖 data.json 不符")
for tk, v in D["valuation"].items():
    # 同日必須同值；每週換價（tools/physical_px）只換收盤、不重算模型，收盤日可晚於模型現價日，但不可早於
    if v["map"] == "實體 AI 地圖" and ((v["mpd"] == v["close_date"] and not close(v["mpx"], v["close"], 1e-6))
                                     or str(v["mpd"]) > str(v["close_date"])):
        fail.append(f"{tk} 模型現價（{v['mpx']}，{v['mpd']}）與收盤（{v['close']}，{v['close_date']}）同日不同值，或收盤早於模型現價日")
for need in ('function scatter(', 'data-if=', '["個股模型","MODEL"]', 'class="mframe"'):
    if need not in html_txt:
        fail.append(f"index.html 缺 {need}")
for k, v in D["profiles"].items():
    if v["missing"]:
        fail.append(f"公司檔案 {k} 缺章節 {v['missing']}")
# 7 公開頁不含 repo 內部路徑、檔名與內部用語（models 的連結欄位除外）；公司檔案不寫死本圖的地位分數、名次與舊占比
LEAK = re.compile(r"(?<![\w/.])(?:physical_ai|software_ai|markets|lines|tools|docs)/[\w.\-]|\d{8}_[^\s｜]*\.xlsx|[\w\-]+\.(?:csv|py|json)\b|Project 規則|工作單|下次地圖|下次模型")
# 公司檔案寫「第 N 名／第 N 大／排第 N」並引用線模型敏感度頁儲存格時，名次必須等於該列的排名；回本期擺幅也要對得上
CNN = {c: i for i, c in enumerate("一二三四五六七八九十", 1)}
nrank = 0
for p in sorted(glob.glob(os.path.join(HERE, "profiles", "*.md"))):
    last = None
    for ln_ in open(p, encoding="utf-8").read().split("\n"):
        for c_ in re.findall(r"\[本專案[^\]]*\]", ln_):
            m = re.search(r"\d{8}_[^\s`/!｜、；\[\]]+?單位經濟_v[\d.]+\.xlsx", c_)
            last = m.group(0) if m else last if "同檔" in c_ or "同上" in c_ else None
            r_ = re.search(r"敏感度!A(\d+)", c_)
            if not (last and r_ and last in NEW_LINE):
                continue
            k_ = re.search(r"(?:排第 ?|第 ?)(\d+|[一二三四五六七八九十])(?= ?(?:[大名），。；、的]|$))", ln_.split("[本專案")[0])
            row_ = [c.value for c in cache.setdefault(NEW_LINE[last], openpyxl.load_workbook(os.path.join(ROOT, NEW_LINE[last]), data_only=True))["敏感度"][int(r_[1])]]
            nm_ = str(row_[2] if row_[1] and re.fullmatch(r"[A-Za-z]\w*", str(row_[1])) else row_[1]); body_ = ln_.split("[本專案")[0]
            if not any(nm_[i:i + 2] in body_ for i in range(len(nm_) - 1) if nm_[i:i + 2] not in ("單價", "2026", "20", "02", "26", "30")):
                fail.append(f"公司檔案 {os.path.basename(p)} 引用敏感度頁 A{r_[1]}，該列是「{nm_}」，句子沒有提到")
            if k_:
                nrank += 1
                if row_[0] != (CNN.get(k_[1]) or int(k_[1])):
                    fail.append(f"公司檔案 {os.path.basename(p)} 寫第 {k_[1]}，敏感度頁 A{r_[1]} 是第 {row_[0]}（{row_[1]}）")
            s_ = re.search(r"回本期擺幅約 ([\d.]+) 年", ln_)
            if s_ and round(row_[6], len(s_[1].partition(".")[2])) != float(s_[1]):
                fail.append(f"公司檔案 {os.path.basename(p)} 回本期擺幅 {s_[1]} 年與敏感度頁 {row_[6]:.3f} 不符")
if nrank < 5:
    fail.append(f"公司檔案的敏感度名次只核到 {nrank} 處，規則可能失效")
# 公司檔案引用的本專案模型檔名必須是 dist 內同名最新版
NEW = {}
for _p in IDX.values():
    m = re.fullmatch(r"(\d{8})_(.+)_v([\d.]+)\.xlsx", os.path.basename(_p))
    if m:
        NEW[m[2]] = max(NEW.get(m[2], ([0], "")), ([int(x) for x in m[3].split(".")], os.path.basename(_p)))
for p in sorted(glob.glob(os.path.join(HERE, "profiles", "*.md"))):
    for m in set(re.findall(r"\d{8}_[^\s`/!｜、；\[\]]+?_v[\d.]+\.xlsx", open(p, encoding="utf-8").read())):
        k = re.fullmatch(r"\d{8}_(.+)_v[\d.]+\.xlsx", m)[1]
        if k not in NEW or NEW[k][1] != m:
            fail.append(f"{os.path.basename(p)} 引用的 {m} 不是最新版（{NEW.get(k, (0, '找不到'))[1]}）")
def walk(o, p):
    if isinstance(o, dict):
        for k, v in o.items():
            yield from walk(v, p + [str(k)])
    elif isinstance(o, list):
        for v in o:
            yield from walk(v, p)
    elif isinstance(o, str):
        yield "/".join(p), re.sub(r"https?://[^\s\"<）；]+", "", o)
for p, x in walk({k: v for k, v in D.items() if k != "models"}, []):
    m = LEAK.search(x)
    if m:
        fail.append(f"內部路徑或用語「{m.group(0)}」：{p}")
page = re.sub(r"const D=.*?;\nconst esc", "", html_txt, flags=re.S)
page = re.sub(r"<style>.*?</style>|/\*.*?\*/", "", page, flags=re.S)
if re.search(r"Project 規則|工作單|dist/|\.csv|最差情境|最好情境", page) or "最差情境" in json.dumps(D["lines"], ensure_ascii=False):
    fail.append("頁面程式的可見文字有內部路徑、內部用語或舊稱「最差情境」")
HARD = re.compile(r"地位分數|公司重要性 ?\d|市場位置 ?\d|價值鏈分量分|全圖排名|全體[^。；]{0,14}排(?:名)?第|(?:強力買進|強力放空|收支不足)|線 ?[12][ab](?!_)|BOM[^。；]{0,12}(?:10–20|3–7|15–25)%|約 4,000 台")
for f in glob.glob(os.path.join(HERE, "profiles", "*.md")):
    if not os.path.basename(f).startswith("00_"):
        body = open(f, encoding="utf-8").read().split("\n## 來源")[0]
        for m in HARD.finditer(body):
            fail.append(f"公司檔案 {os.path.basename(f)} 寫死「{m.group(0)}」（頁面上方已有現值）")
if D["positions"] and any(p["asia"] for p in D["positions"] if p["mkt"].startswith("歐") or p["mkt"] == "美"):
    fail.append("歐美掛牌的公司標成亞太掛牌")
for k, v in D["valuation"].items():
    if v["conf_moved"] and v["conf_why"]:
        fail.append(f"{k} 評等已變，仍顯示檢查時的原因")
# 4 無個人字樣
# 通用字樣寫在這裡；人名、雇主等私人字樣不寫進公開程式碼，改由環境變數 PRIVATE_TERMS（逗號分隔）提供
_terms = ["部位", "下注"] + [t for t in os.environ.get("PRIVATE_TERMS", "").split(",") if t]
PAT = re.compile("|".join(re.escape(t) for t in _terms))
for f in glob.glob(os.path.join(HERE, "**", "*"), recursive=True):
    if os.path.isfile(f) and f.endswith((".csv", ".json", ".html", ".md", ".py")) and not f.endswith("check_map.py"):
        t = open(f, encoding="utf-8", errors="ignore").read()
        m = PAT.search(t)
        if m:
            fail.append(f"個人字樣「{m.group(0)}」：{os.path.relpath(f, ROOT)}")
for f in glob.glob(os.path.join(HERE, "dist", "*.xlsx")):
    wb = openpyxl.load_workbook(f)
    for ws in wb:
        for row in ws.iter_rows(values_only=True):
            for x in row:
                if isinstance(x, str) and PAT.search(x):
                    fail.append(f"個人字樣：{os.path.basename(f)} {ws.title}：{x[:40]}"); break
print(f"線指標 {n} 項、估值 {len(D['valuation'])} 家、分部 {len(D['segvals'])}、個股列 {len(D['positions'])}、跨圖 {sum(p['cross'] for p in D['positions'])}")
print("核對：" + ("全部通過" if not fail else "失敗\n- " + "\n- ".join(fail)))
sys.exit(1 if fail else 0)
