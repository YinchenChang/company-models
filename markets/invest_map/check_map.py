#!/usr/bin/env python3
"""AI 算力地圖成品檢查（建置後跑；任何一項不成立即結束碼 1）。

用法：python3 markets/invest_map/check_map.py
核對 dist/data.json、dist/index.html 與輸入表、上游現行版：家數、占比加總、低≤基準≤高、兩種方法標籤、評等規則、
地位級距與依據、份額敘述與現值一致、導讀措辭與數值一致、頁面禁詞。
"""
import json
import math
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_html as BH  # noqa: E402
import inputs_csv  # noqa: E402
import upstream as UP  # noqa: E402

D = json.load(open(os.path.join(HERE, "dist", "data.json"), encoding="utf-8"))
HTML = open(os.path.join(HERE, "dist", "index.html"), encoding="utf-8").read()
J = inputs_csv.load()
P = {k: d["值"] for k, d in J["參數"].items()}
V, POS, G, U = D["valuation"], D["position"], D["pergw"], D["up"]
bad, n = [], 0


def ok(c, msg):
    global n
    n += 1
    if not c:
        bad.append(msg)


def near(a, b, t=1e-9):
    return abs(a - b) <= t * max(1, abs(b))


# 家數
tks = [v["tk"] for v in V]
ok(len(tks) == len(set(tks)) == len(POS) == len(J["地位"]) and set(tks) == set(J["地位"]) == {p["tk"] for p in POS}, "估值、地位、輸入表的公司不一致")
cnt = {t: sum(v["tier"] == t for v in V) for t in ("強力買進", "買進", "中立", "放空", "強力放空", "收支不足", "未上市")}
ok(sum(cnt.values()) == len(V), f"評等家數加總 {cnt} ≠ {len(V)}")
nodes = [x["tk"] for x in D["nodes"]]
ok(sorted(nodes) == sorted(tks), "地圖節點與公司清單不一致")
ok(U["uni_n"] <= len(V), "候選母體家數大於總數")

# 每 GW：低 ≤ 基準 ≤ 高
for k, r in G.items():
    xs = [r[c] for c in ("lo", "base", "hi") if r[c] is not None]
    if "上線 GW" in k or k.startswith(("實收每上線", "VR200 每 GW 營收：2026 Q2")):
        ok(len(xs) < 3 or xs == sorted(xs) or xs == sorted(xs, reverse=True), f"{k} 不單調")
    else:
        ok(xs == sorted(xs), f"{k} 低≤基準≤高 不成立：{xs}")
for gen in ("VR200", "GB300"):
    a, b, c = (G[f"每 GW 資本支出：{x}｜{gen}"]["base"] for x in ("合計", "IT 設備", "設施（電力、機房、冷卻）"))
    ok(near(a, b + c, 1e-6), f"{gen} 合計 ≠ IT＋廠房")
it = {g: G[f"每 GW 資本支出：IT 設備｜{g}"]["base"] for g in ("VR200", "GB300")}

# 價值鏈
L3 = [s for s in D["segments"] if s["mid"] is not None]
for m, u, g in (("mid", "usd", "VR200"), ("mid_gb", "usd_gb", "GB300")):
    ok(abs(sum(s[m] for s in L3) - 1) < 0.002, f"{g} 各塊占比合計不是 100%")
    ok(abs(sum(s[u] for s in L3) - it[g]) < 0.05, f"{g} 各塊金額合計 ≠ IT 設備")
SH, SX = UP.shares((P["abf_lo"], P["abf_base"], P["abf_hi"]))
EQ = UP.equipment()
for s in L3:
    ok(near(s["mid"], SH["VR200"][s["name"]]) and near(s["mid_gb"], SH["GB300"][s["name"]]), f"{s['name']} 占比不是上游現值（需重建）")
for s in D["segments"]:
    want = UP.grade(s["gshare"]) if s["rule"] == "依占比" else int(s["rule"])
    ok(s["vc"] == want, f"{s['name']} 價值鏈分數 {s['vc']} ≠ {want}")
ok(near(U["eq_base"], EQ["ai"]["基準"]) and near(U["eq_all"], EQ["share"]["B"]), "設備占比不是上游現值（需重建）")
ok(P["abf_lo"] <= P["abf_base"] <= P["abf_hi"] and U["nand_lo"] <= U["nand_base"] <= U["nand_hi"] and U["eq_lo"] <= U["eq_base"] <= U["eq_hi"] < U["eq_all_lo"] <= U["eq_all"] <= U["eq_all_hi"], "區間不成立")
# 每 GW 營收與回本：區間由兩本 token 帳推得；每一步都重算
g_ = lambda k: G[k + "｜VR200"]
PQ, HOLD, RNG = g_("VR200 每 GW 營收 P×Q：模型值（校準前；m＝2026 Q2、2026 牌價）")["base"], g_("每 GW 年經濟持有成本")["base"], g_("VR200 每 GW 年營收：2027 首年區間")
FY, LIFE = g_("首年營收 ÷ 年持有成本：區間"), g_("壽命期平均營收 ÷ 年持有成本：區間")
KO, KT = g_("校準係數：模型值 ÷ 實收校準值")["base"], g_("規格推得的 token 量 ÷ 實收對應量：Tokenomics 帳")["base"]
PX, LD = (1 + P["px_g"]) ** P["px_dt"], G["壽命期價格係數（折現；6 年）｜—"]["base"]
ok(0 < RNG["lo"] < RNG["hi"] < PQ and KT <= P["tok_ledger_max"], "首年營收區間應低於規格上限，token 帳應為新口徑")
ok(near(RNG["lo"], PQ / KT * PX, 1e-6) and near(RNG["hi"], PQ / KO * PX, 1e-6), "首年營收區間 ≠ 規格上限 ÷ token 帳倍數 × 牌價係數")
ok(near(RNG["hi"], g_("VR200 每 GW 年營收：2027 預估（校準後）")["base"], 1e-6), "區間上緣 ≠ OpenAI 實收推得的值")
ok(all(near(FY[c], RNG[c] / HOLD, 1e-6) and near(LIFE[c], FY[c] * LD, 1e-6) for c in ("lo", "hi")), "首年或壽命期倍數算錯")
RGB, RHC, RSL, RSU, HR = g_("首年營收 ÷ 年持有成本：產能只等於 GB300"), g_("首年營收 ÷ 年持有成本：持有成本在高端"), G["敏感度區間：由首年下緣起算｜敏感度"], G["敏感度區間（上列各情境的最小／最大）｜敏感度"], g_("每 GW 年經濟持有成本")
ok(all(near(RGB[c], FY[c] / g_("VR200 ÷ GB300 每 GW 有效產能倍數")["base"], 1e-6) and near(RHC[c], RNG[c] / HR["hi"], 1e-6) for c in ("lo", "hi")), "壓力測試兩列算錯")
ok(RSL["lo"] <= min(RGB["lo"], RHC["lo"]) + 1e-9 and RSL["hi"] <= RSU["hi"] and near(RSL["hi"], RNG["lo"] / HR["lo"], 1e-6), "由下緣起算的區間沒有包住壓力測試")
# 壽命期價格係數：用頁面寫出的條件（每年降價、第幾年後產值剩多少、折現率）重算必須等於上游值
a_, d_ = math.log(1 + P["px_g"]) - math.log(1 + P["l_wacc"]), -math.log(1 + P["l_wacc"])
ld = ((math.exp(a_ * P["l_t1"]) - 1 + P["l_rho"] * (math.exp(a_ * 6) - math.exp(a_ * P["l_t1"]))) / a_) / ((math.exp(d_ * 6) - 1) / d_)
ok(near(ld, LD, 1e-6), f"頁面寫的條件重算得 {ld:.4f}，不等於上游的壽命期價格係數 {LD:.4f}")
# 錢從哪裡來：全部是上游現值
F, SN = D["fund"], UP.S
ok(near(F["cap26"], SN["SIF_AIITCapex_Base"][0]) and near(F["gw26"], SN["SIF_DeployGW_Base"][0]) and near(F["gw27"], SN["SIF_DeployGW_Base"][1]), "資本支出或新增 GW 不是上游現值（需重建）")
ok(near(F["have"], U["oa_rr"] + 4 * U["ant_q3"]) and near(F["need26"], F["gw26"] * G["每 GW 年經濟持有成本｜GB300"]["base"]) and near(F["sell_lo"], F["gw27"] * RNG["lo"]) and near(F["sell_hi"], F["gw27"] * RNG["hi"]) and F["short"] == (F["have"] < F["need26"]), "錢從哪裡來的對照算錯")
ok(U["tok_src"].startswith("參數") == (KT == P["tok_ledger"]), "token 帳來源與採用值不符")

# 地位
seg = {s["name"]: s for s in D["segments"]}
SI, SP = {1: P["s_irr1"], 2: P["s_irr2"], 3: P["s_irr3"]}, {i: P[f"s_pos{i}"] for i in (1, 2, 3, 4)}
for p in POS:
    s = P["w_irr"] * (SI[seg[p["seg"]]["irr"]] + SI[p["imp"]]) / 2 + P["w_pos"] * SP[p["posn"]] + P["w_vc"] * J["地位"][p["tk"]].get("價值鏈分量例外", seg[p["seg"]]["vc"])
    ok(J["地位"][p["tk"]].get("地圖次產業", p["seg"]) == p["seg"] and [x["seg"] for x in D["nodes"] if x["tk"] == p["tk"]] == [p["seg"]], f"{p['tk']} 次產業在地位頁、地圖節點、輸入表不一致")
    ok(p["sub"] != "成熟製程代工" or p["vc_s"] == 25, f"{p['tk']} 成熟製程不適用先進製程的例外分")
    ok(near(s, p["score"], 1e-6), f"{p['tk']} 地位分數 {p['score']} ≠ {s}")
    ok(p["basis"] and p["src"] and p["sub"], f"{p['tk']} 缺依據、來源或子市場")
    ok(p["rank"] == 1 + sum(q["score"] > p["score"] + 1e-9 for q in POS), f"{p['tk']} 名次不對")
# 份額敘述：文字說「下降／下滑」者，所引數列須不增；說誰在前者，現值須成立
R = UP.refs()
for k, d in J["地位"].items():
    b = d["地位依據"]
    if re.search("逐年下", b):
        fam = [x for x in re.findall(r"\{(\w+?)\d\d:", b)]
        f0 = fam[0]
        xs = [R[x] for x in re.findall(r"\{(\w+?\d\d):", b) if x.startswith(f0)]
        ok(xs == sorted(xs, reverse=True) and xs[0] > xs[-1], f"{k} 寫「逐年下降」但現值為 {xs}，請改 judgement.csv")
ORDER = [("hbm_skh26", "hbm_ss26"), ("hbm_ss26", "hbm_mu26"), ("nvda27", "amd27"), ("zjxc26", "eop26"), ("eop26", "cohr26"), ("ibi26", "uni26"), ("uni26", "kin26"),
         ("emc26", "tuc26"), ("vg26", "gce26"), ("wus26", "gce26"), ("adv26", "ter26"), ("delta26", "liteon26"), ("qta26", "dell26"), ("hh26", "qta26"), ("qta26", "wis26"),
         ("cls_sw26", "anet26"), ("avgo26", "mrvl_oth26")]
for a, b in ORDER:
    ok(R[a] > R[b], f"市場位置的先後與現值不符：{a} {R[a]:.1%} ≤ {b} {R[b]:.1%}，請重審 judgement.csv")

# 估值
T = P["leg_t"]
for v in V:
    if v["center"] is None:
        continue
    ok(near(v["cu"], v["center"] / v["price"] - 1) and v["vtier"] == BH.rec5(v["cu"]), f"{v['tk']} 空間或評等不符規則")
    ok(near(v["center"], (v["dcf_tp"] + v["cmp_tp"]) / 2, 1e-6), f"{v['tk']} 中心價不是兩法各半")
    a, b = v["dcf_u"], v["cmp_u"]
    sg = [0 if abs(x) <= T else 1 if x > 0 else -1 for x in (a, b)]
    want = "同向（皆近現價）" if sg == [0, 0] else "同向" if sg[0] == sg[1] else "方向相反" if sg[0] * sg[1] < 0 else ""
    if not want:
        a_, b_, x = ("現金流折現", "同業", sg[0]) if sg[0] else ("同業", "現金流折現", sg[1])
        want = f"{a_}{'偏多' if x > 0 else '偏空'}、{b_}近現價" if v["vtier"] == "中立" else "只靠" + a_
    ok(v["legs"] == want, f"{v['tk']} 兩種方法 {v['legs']} ≠ {want}")
    if v["gb"] is None:
        ok((v["gminy"] > 0) == (v["gate"] != "不通過"), f"{v['tk']} 收支關卡與最低一年不符")
ok(sum(1 for v in V if v["legs"]) + sum(1 for v in V if not v["legs"]) == len(V) and all(v["legs"] for v in V if v["center"] is not None), "兩種方法標籤不齊")

# 導讀
L = [re.sub(r"<[^>]+>", "", x) for x in D["lead"]]
ok(L == [re.sub(r"<[^>]+>", "", x) for x in BH.make_lead(D)] and 3 <= len(L) <= 4, "導讀不是由現行資料產生")
ok(("現在還不夠" in L[0]) == F["short"] and ("成本偏高時" in L[0]) == (RHC["lo"] < 1 <= FY["lo"]), "導讀的資金來源或高成本說法與數值不符")
ok(D["payback"] == BH.payback(G) and ("就不一定" in D["payback"]) == (FY["lo"] >= 1 and min(RGB["lo"], RHC["lo"]) < 1) and ("回本線上下" in D["payback"]) == (LIFE["lo"] < 1 < LIFE["hi"]), "回本標題與比值不符")
sp = next(p for p in POS if p["tk"] == "SPCX")
spv = next(v for v in V if v["tk"] == "SPCX")
ok(("不足以支應" in sp["basis"]) == (spv["gb"] < 0) and (spv["gb"] >= 0 or f"−${-spv['gb']:.0f}B" in sp["basis"]), "SpaceX 的資金來源說法與收支關卡不符")
i_ = HTML.index("const D=")
raw = re.sub(r"https?://\S+", "", HTML[:i_] + HTML[HTML.index("\n", i_):])
ok(not re.search(r"markets/|counter/|\w+\.csv", raw) and "待上游新版合併" not in HTML and "快照未存" not in HTML, "網頁原始碼註解或資料含內部路徑、內部說明")
ok(max(map(len, L)) <= 150, f"導讀超過 150 字：{[len(x) for x in L]}")
nv = next(v for v in V if v["tk"] == "NVDA")
ok(("主要來自同業倍數" in L[3]) == (nv["legs"] == "只靠同業"), "導讀的 NVIDIA 說法與資料不符")

# 頁面禁詞（公司檔案內文另由 check_profiles.py 檢查）
pub = {k: x for k, x in D.items() if k not in ("profiles", "models")}
i, j = HTML.index("const D="), HTML.index("\n", HTML.index("const D="))
emb = json.loads(HTML[i + 8:j].rstrip().rstrip(";"))
vis = re.sub(r"/\*.*?\*/", "", HTML[HTML.index("<header"):i] + HTML[j:], flags=re.S) + json.dumps({k: x for k, x in emb.items() if k in pub}, ensure_ascii=False)
for w in ("Andy", "工作單", "px1113", "候選母體 v0.2.2", "持股", "閉門", "undefined", "外部稽核", "交流/"):
    ok(w not in vis, f"頁面出現禁詞：{w}")
# 公開內容不得有 repo 內部路徑、輸入檔名與內部規則字樣（只有站內連結欄位例外：models 的檔名、頁面程式碼）
PATH = re.compile(r"(?:[\w.\-\u3400-\u9fff]+/)+[\w.\-\u3400-\u9fff]+\.(?:xlsx|csv|md|py|json)\b|\b(?:judgement|positions|closes_latest)\.csv|README|Project 規則")
strs = lambda x: [y for v in (x.values() if isinstance(x, dict) else x) for y in strs(v)] if isinstance(x, (dict, list)) else [x] if isinstance(x, str) else []
hits = [m.group(0) for t in strs({k: x for k, x in D.items() if k != "models"}) + re.findall(r">[^<>]*<", HTML[:i] + HTML[j:]) for m in [PATH.search(re.sub(r"https?://\S+", "", t))] if m]
ok(not hits, f"公開內容出現內部路徑或檔名 {len(hits)} 處：{sorted(set(hits))[:6]}")
# 公司檔案不得寫死本地圖的分數、名次、評等（由頁面依資料顯示）
HARD = re.compile(r"(?:算力地圖|實體 AI 地圖|本地圖|本圖)[^。|]{0,60}(?:公司重要性|市場位置|地位分數|評等|排名)[^。|]{0,6}\d|(?:公司重要性|市場位置) ?[1-4](?!\d)|地位分數 ?\d")
for f_ in sorted(os.listdir(os.path.join(HERE, "profiles"))):
    if f_.endswith(".md"):
        m = HARD.search(open(os.path.join(HERE, "profiles", f_), encoding="utf-8").read())
        ok(not m, f"公司檔案 {f_} 寫死地圖分數或名次：{m and m.group(0)}")
ok(not re.search(r"\{[a-z_0-9]+(:[^{}\"]*)?\}", json.dumps([D["lead"], POS, D["segments"]], ensure_ascii=False)), "說明文字有未代換的 {名稱}")
ok(not any(k in v for v in emb["valuation"] for k in BH.PRIVATE), "內嵌資料含內部出處欄")
skin = lambda t: t[t.index("/* ===== Nomics 閱讀頁風格"):t.index("結束 ===== */")]
sw = os.path.join(UP.ROOT, "software_ai", "map", "template.html")
ok(skin(open(os.path.join(HERE, "template.html"), encoding="utf-8").read()) == skin(open(sw, encoding="utf-8").read()), "三張地圖共用樣式段不同")

# 評等是否取決於 AI 電力部署量：現評等和試算時不同就不顯示，提醒重算
import csv as _csv
RD = list(_csv.DictReader(open(os.path.join(HERE, "data", "rating_readings.csv"), encoding="utf-8-sig")))
VT = {v["tk"]: v for v in V}
ok(all(r["代號"] in VT for r in RD), "rating_readings.csv 有地圖上沒有的公司")
stale = [f"{r['公司']}（試算時{r['基準評等']}、現在{VT[r['代號']]['vtier']}）" for r in RD if r["類別"] == "依讀法而定" and VT[r["代號"]]["vtier"] != r["基準評等"]]
ok(all(bool(VT[r["代號"]]["rd"]) for r in RD if r["類別"] != "依讀法而定" or VT[r["代號"]]["vtier"] == r["基準評等"]), "取決於電力部署量的評等沒有標示")
if stale:
    print("提醒：評等和電力部署量試算時不同，頁面不顯示，請重算：", "、".join(stale))

print(f"檢查 {n} 項，失敗 {len(bad)}")
for b in bad:
    print("  失敗：", b)
sys.exit(1 if bad else 0)
