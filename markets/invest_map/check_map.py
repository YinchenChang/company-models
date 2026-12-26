#!/usr/bin/env python3
"""AI 算力地圖成品檢查（建置後跑；任何一項不成立即結束碼 1）。

用法：python3 markets/invest_map/check_map.py
核對 dist/data.json、dist/index.html 與輸入表、上游現行版：家數、占比加總、低≤基準≤高、兩種方法標籤、評等規則、
地位級距與依據、份額敘述與現值一致、導讀措辭與數值一致、頁面禁詞。
"""
import json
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
ok(near(U["eq_base"], EQ["share"]["B"]), "設備占比不是上游現值（需重建）")
ok(P["abf_lo"] <= P["abf_base"] <= P["abf_hi"] and U["nand_lo"] <= U["nand_base"] <= U["nand_hi"] and U["eq_lo"] <= U["eq_base"] <= U["eq_hi"], "區間不成立")
ok(P["rev_disc_lo"] <= P["rev_disc_hi"] <= G["VR200 每 GW 營收 P×Q：模型值（校準前；m＝2026 Q2、2026 牌價）｜VR200"]["base"], "折算區間應低於牌價口徑上限")

# 地位
seg = {s["name"]: s for s in D["segments"]}
SI, SP = {1: P["s_irr1"], 2: P["s_irr2"], 3: P["s_irr3"]}, {i: P[f"s_pos{i}"] for i in (1, 2, 3, 4)}
for p in POS:
    s = P["w_irr"] * (SI[seg[p["seg"]]["irr"]] + SI[p["imp"]]) / 2 + P["w_pos"] * SP[p["posn"]] + P["w_vc"] * seg[p["seg"]]["vc"]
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
         ("emc26", "tuc26"), ("vg26", "gce26"), ("wus26", "gce26"), ("adv26", "ter26"), ("delta26", "liteon26"), ("avc26", "auras26"), ("hh26", "qta26"), ("qta26", "wis26"),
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
    want = "同向（皆近現價）" if sg == [0, 0] else "同向" if sg[0] == sg[1] else "方向相反" if sg[0] * sg[1] < 0 else "只靠 DCF" if sg[0] else "只靠同業"
    ok(v["legs"] == want, f"{v['tk']} 兩種方法 {v['legs']} ≠ {want}")
    if v["gb"] is None:
        ok((v["gminy"] > 0) == (v["gate"] != "不通過"), f"{v['tk']} 收支關卡與最低一年不符")
ok(sum(1 for v in V if v["legs"]) + sum(1 for v in V if not v["legs"]) == len(V) and all(v["legs"] for v in V if v["center"] is not None), "兩種方法標籤不齊")

# 導讀
L = [re.sub(r"<[^>]+>", "", x) for x in D["lead"]]
ok(L == [re.sub(r"<[^>]+>", "", x) for x in BH.make_lead(D)] and 3 <= len(L) <= 4, "導讀不是由現行資料產生")
f = U["fleet_ratio"]
ok(("還付不出" in L[1]) == (f < 1) and ("勉強" in L[1]) == (1 <= f < 1.3), "導讀的回本措辭與比值不符")
nv = next(v for v in V if v["tk"] == "NVDA")
ok(("主要來自同業倍數" in L[0]) == (nv["legs"] == "只靠同業"), "導讀的 NVIDIA 說法與資料不符")

# 頁面禁詞（公司檔案內文另由 check_profiles.py 檢查）
pub = {k: x for k, x in D.items() if k not in ("profiles", "models")}
i, j = HTML.index("const D="), HTML.index("\n", HTML.index("const D="))
emb = json.loads(HTML[i + 8:j].rstrip().rstrip(";"))
vis = re.sub(r"/\*.*?\*/", "", HTML[HTML.index("<header"):i] + HTML[j:], flags=re.S) + json.dumps({k: x for k, x in emb.items() if k in pub}, ensure_ascii=False)
for w in ("Andy", "工作單", "px1113", "候選母體 v0.2.2", "持股", "閉門", "undefined", "外部稽核", "交流/"):
    ok(w not in vis, f"頁面出現禁詞：{w}")
ok(not re.search(r"\{[a-z_0-9]+(:[^{}\"]*)?\}", json.dumps([D["lead"], POS, D["segments"]], ensure_ascii=False)), "說明文字有未代換的 {名稱}")
ok(not any(k in v for v in emb["valuation"] for k in BH.PRIVATE), "內嵌資料含內部出處欄")
skin = lambda t: t[t.index("/* ===== Nomics 閱讀頁風格"):t.index("結束 ===== */")]
sw = os.path.join(UP.ROOT, "software_ai", "map", "template.html")
ok(skin(open(os.path.join(HERE, "template.html"), encoding="utf-8").read()) == skin(open(sw, encoding="utf-8").read()), "三張地圖共用樣式段不同")

print(f"檢查 {n} 項，失敗 {len(bad)}")
for b in bad:
    print("  失敗：", b)
sys.exit(1 if bad else 0)
