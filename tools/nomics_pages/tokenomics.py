"""Tokenomics 閱讀頁：一 GW 的算力，能產出多少 token、花多少錢、賺多少錢；靠舉債蓋的算力撐不撐得住。
資料：Tokenomics repo data/results/names_snapshot.json（文字資料庫計算程式的現行輸出，副本在 data/）、
data/tokenomics_extras_20261226.csv（快照沒有收的區間）、OpenAI 與 Anthropic 個股模型現行成品。"""
import os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # repo 根目錄
import csv, json, sys
import openpyxl
from lib import *

P = "Tokenomics"
DATE = "20261226"  # 名稱快照的取得日；升版時連同 data/ 的兩個副本與 data/SOURCE.md 一起改
SRC = os.path.join(ROOT, f"tools/nomics_pages/data/tokenomics_names_snapshot_{DATE}.json")
D = json.load(open(SRC))
IT = D["items"]
VER = D["source"]["version"]
GENS = [g["name"] for g in D["source"]["generations"]]
GS = ["H100", "GB200", "GB300", "VR200", "Rubin Ultra"]
VR = GENS[3]
SN = f"Tokenomics 名稱快照（{DATE}，{VER} 起改值）"
EX = {r["name"]: r for r in csv.DictReader(open(os.path.join(ROOT, f"tools/nomics_pages/data/tokenomics_extras_{DATE}.csv"), encoding="utf-8"))}


def T(name, gen=None, cost="基準", i=None):
    v = IT[name]["values"]
    if gen is not None:
        v = v[gen][cost]
    if i is not None:
        v = v[i]
    return v


def R(fig, label, name, gen=None, cost="基準", i=None, scale=1):
    v = T(name, gen, cost, i) * scale
    return reg(P, fig, label, v, f"{name}" + (f"［{gen}｜{cost}］" if gen else "") + (f"［第{i + 1}格］" if i is not None else "") + (f" ×{scale:g}" if scale != 1 else ""))


def RNG(fig, label, name):
    r = IT[name]["range"]
    return tuple(reg(P, fig, f"{label} {k}", r[k], f"{name} 區間{k}") for k in ("低", "高"))


def E(fig, label, name, k="base"):
    return reg(P, fig, f"{label}（{ {'low': '低', 'base': '基準', 'high': '高'}[k] }）", float(EX[name][k]), f"data/tokenomics_extras_{DATE}.csv {name}.{k}｜{EX[name]['source']}")


# ---------- 兩家模型商的個股模型（同名範圍、同一算法）
class Co:
    def __init__(self, folder, label):
        self.label = label
        self.file = open(os.path.join(ROOT, folder, "model/CURRENT"), encoding="utf-8").read().split()[0]
        self.wb = openpyxl.load_workbook(os.path.join(ROOT, folder, "model", self.file), data_only=True)

    def name(self, fig, label, n, i):
        sh, ref = self.wb.defined_names[n].attr_text.replace("'", "").split("!")
        v = [c.value for row in self.wb[sh][ref.replace("$", "")] for c in row][i]
        return reg(P, fig, f"{self.label} {2025 + i} {label}", v, f"{self.file} {n}［{2025 + i}］")

    def row(self, fig, label, sheet, text, i):
        """依 B 欄文字開頭找列（剛好一列），取第 i 個年度（D 欄＝2025）。"""
        hit = [r for r in self.wb[sheet].iter_rows() if isinstance(r[1].value, str) and r[1].value.startswith(text)]
        assert len(hit) == 1, (self.file, sheet, text, len(hit))
        return reg(P, fig, f"{self.label} {2025 + i} {label}", hit[0][3 + i].value, f"{self.file} {sheet}!{hit[0][3 + i].coordinate}")


    def cell(self, fig, label, sheet, key, col, key_col=0):
        """依某欄的代號找列（剛好一列），取指定欄。"""
        hit = [r for r in self.wb[sheet].iter_rows() if r[key_col].value == key]
        assert len(hit) == 1, (self.file, sheet, key, len(hit))
        return reg(P, fig, f"{self.label} {label}", hit[0][col].value, f"{self.file} {sheet}!{hit[0][col].coordinate}（{key}）")


OA, AN = Co("openai", "OpenAI"), Co("anthropic", "Anthropic")
YR = ["2025", "2026", "2027 預估"]


def lab_row(c, i):
    d = {"rev": c.name("圖4", "營收", "REV_Gross", i), "net": c.name("圖4", "營收（扣平台抽成或分成）", "REV_Net", i),
         "gw": c.name("圖4", "平均供給 GW", "CMP_SupplyGW", i), "pay": c.name("圖4", "合約付款＋自建持有成本（不含當年自有資本支出）", "COST_ComputeEcon", i)}
    own = c.name("圖4", "自建持有成本", "COST_OwnedHold", i) if c is OA else 0
    base = c.name("圖4", "供應商持有成本", "COST_SupplierHold", i)
    if c is OA:
        h, lo, hi = (c.row("圖4", f"世代加權每GW持有成本 {k}", "Cost", f"世代加權持有成本（{t}）", i) for k, t in (("基準", "基準"), ("低", "低成本"), ("高", "高成本")))
        assert abs(h * c.row("圖4", "合約供給 GW", "Cost", "合約供給 GW（不含自建）", i) / base - 1) < 1e-6
        d["hold"], k_lo, k_hi = base + own, lo / h, hi / h
    else:
        d["hold"] = base
        k_lo = c.row("圖4", "持有成本 低", "Cost", "供應商持有成本（低成本）", i) / base
        k_hi = c.row("圖4", "持有成本 高", "Cost", "供應商持有成本（高成本）", i) / base
    f = lambda k, v, s: reg(P, "圖4", f"{c.label} {2025 + i} {k}", v, s)
    d["r"] = f("營收 ÷ 持有成本", d["rev"] / d["hold"], "本頁換算")
    d["r_lo"] = f("營收 ÷ 持有成本（高成本）", d["r"] / k_hi, "本頁換算"); d["r_hi"] = f("營收 ÷ 持有成本（低成本）", d["r"] / k_lo, "本頁換算")
    d["rp"] = f("營收 ÷ 合約付款＋自建持有（模型）", d["rev"] / d["pay"], "本頁換算")
    d["rn"] = f("扣抽成後營收 ÷ 持有成本", d["net"] / d["hold"], "本頁換算")
    inf = c.name("圖4", "推論 GW", "CMP_InfGW", i) if c is AN else c.row("圖4", "推論 GW", "Compute", "有效推論 GW（未截頂）", i)
    d["inf"] = f("推論占供給 GW", inf / d["gw"], "本頁換算")
    return d


LAB = {(c.label, i): lab_row(c, i) for c in (OA, AN) for i in range(3)}
o25, o26, o27 = (LAB[("OpenAI", i)] for i in range(3)); a25, a26, a27 = (LAB[("Anthropic", i)] for i in range(3))

cards = []
TIER = [("Luna", "Luna（最便宜）"), ("Terra", "Terra（中低）"), ("Sol", "Sol（主力）"), ("Astra", "Astra（最高階）")]

# ---------- 圖1：每 GW 一年產出多少 token（Sol），逐世代，附區間
tok = [R("圖1", f"{g} 每GW年產出 Sol（兆token）", "IF_TokGW_Sol", G, scale=1e-6) for g, G in zip(GS, GENS)]
tr = [(E("圖1", g, f"tok_gw_sol_{g}", "low"), E("圖1", g, f"tok_gw_sol_{g}", "high")) for g in GS[:4]]
for g, v in zip(GS[:4], tok):
    assert abs(float(EX[f"tok_gw_sol_{g}"]["base"]) / v - 1) < 1e-9, g
ru2 = [E("圖1", "Rubin Ultra 雙晶粒情境", "ru2_tok_gw_sol", k) for k in ("base", "low", "high")]
mult = reg(P, "圖1", "VR200÷H100", tok[3] / tok[0], "本頁換算"); mult_min = reg(P, "圖1", "VR200低÷H100高", tr[3][0] / tr[0][1], "本頁換算")
gbvr = R("圖1", "VR200÷GB300", "L1_TokMW_Gen_ratio_VR200")
vg = RNG("圖1", "VR200÷GB300", "L1_TokMW_Gen_ratio_VR200")
W_ = 1e4  # 兆 → 萬兆
cards.append(card("c1", "圖 1｜物理產出", "同樣 1 GW 的電，新一代晶片一年能多產出多少 token？",
    f"用同一個主力模型（Sol）計算，VR200 每 GW 的產出是 H100 的 <b>{fmt(mult, 1)} 倍</b>，是上一代 GB300 的 {fmt(gbvr, 1)} 倍（區間 {fmt(vg[0], 1)}–{fmt(vg[1], 1)}）。但 H100 與 VR200 的區間都很寬，最保守的組合只有 <b>{fmt(mult_min, 1)} 倍</b>：H100 到 VR200 大幅進步站得住，「剛好幾倍」站不住；只看最近一代，連有沒有進步都還要等實測。Rubin Ultra 規格未定：產業報導多指向改用兩顆晶粒，若屬實，每 GW 產出與 VR200 差不多，不會再跳一階。",
    hbar_chart([(g, v / W_) for g, v in zip(GS[:4], tok)] + [("Rubin Ultra（兩晶粒，較可能）", ru2[0] / W_), ("Rubin Ultra（四晶粒展示版）", tok[4] / W_)], "萬兆 token／GW／年（滿載）",
               colors=[C[0]] * 4 + [GRAY, GRAY], lohi=[(a / W_, b / W_) for a, b in tr] + [(ru2[1] / W_, ru2[2] / W_), None]),
    "一顆晶片 → 一個機櫃 → 1 GW（IT 關鍵電力）逐層往上算，在 Sol 層級模型下滿載一年的總產出。細線是區間：GB200、GB300 有公開實測校準；VR200 沒有實測，由上一代類推（Analogy）；H100 的兩組實測方向相反，所以區間最寬。模型本身變大的效果不在這裡。Rubin Ultra：NVIDIA 2026 年 3 月展示四晶粒，之後 SemiAnalysis 與供應鏈報導稱改為兩晶粒，NVIDIA 沒有證實也沒有撤回；兩晶粒數值是情境試算，機架價格是假設。",
    f"{SN}：IF_TokGW_Sol、L1_TokMW_Gen_ratio_VR200；區間與兩晶粒情境見 data/tokenomics_extras_{DATE}.csv（來源逐列註明）。單位換算：1 萬兆＝10¹⁶。"))

# ---------- 圖2：單位成本逐代，與價格降幅對照
fc = {t: [R("圖2", f"{g} {t} 全成本$/M", f"IF_FullCostDefault_{t}", G) for g, G in zip(GS, GENS)] for t, _ in TIER}
drop = 1 - fc["Sol"][3] / fc["Sol"][0]
d2 = 1 - fc["Sol"][3] / fc["Sol"][2]
flat = fc["Sol"][2] / fc["Sol"][1] - 1
assert abs(flat) < 0.05 and d2 > 0.2, (flat, d2)
thr = R("圖2", "VR200 回本餘裕持平容許的年價格變化", "L1_GenPxThr_Pay_VR200"); thr_lo, thr_hi = RNG("圖2", "VR200 容許年價格變化", "L1_GenPxThr_Pay_VR200")
g0, g_lo, g_hi = (E("圖2", "模型假設的年價格變化", "price_change_g", k) for k in ("base", "low", "high"))
an_g = AN.cell("圖2", "牌價年變動（2027 起，假設）", "Inputs", "INP_098", 4)
px_g = {k: E("圖2", f"牌價年變化迴歸（{t}）", f"px_g_{k}") for k, t in (("oai", "OpenAI"), ("ant", "Anthropic"), ("goog", "Google"), ("2410", "2024-10 起算"), ("nocache", "去掉快取折扣"), ("event", "全期事件法"))}
assert px_g["event"] < thr, "圖2：全期估計與門檻的關係變了"
oa_g = OA.cell("圖2", "牌價年變動 高階（2027 起）", "Inputs", "INP_021", 4)
assert abs(oa_g - g0) < 1e-9 and all(abs(OA.cell("圖2", f"牌價年變動 {t}（2027 起）", "Inputs", k, 4) - g0) < 1e-9 for t, k in (("中階", "INP_022"), ("低階", "INP_023"))), "圖2：OpenAI 個股模型的牌價假設已不同於產業水準，重點句要改"
an_gr = [AN.cell("圖2", f"牌價年變動 {q}", "Inputs", "INP_098", j) for q, j in (("低", 5), ("高", 6))]
assert an_gr[0] < thr < an_gr[1] and px_g["ant"] < an_g < g0, "圖2：個股模型假設區間與門檻、迴歸值的關係變了"
assert thr < an_g < g0, "圖2：個股模型的牌價假設與門檻的關係變了，重點句要改"
assert thr < g0 < 0 < thr_hi and thr < g_lo, "圖2：容許降幅與假設降幅的關係變了，重點句要改"
cards.append(card("c2", "圖 2｜單位成本", "成本降得比價格快嗎？",
    f"要看牌價跌多快，門檻的中心值是每年跌 <b>{pct(-thr)}</b>，但區間很寬（跌 {pct(-thr_lo)} 到漲 {pct(thr_hi)}）。Sol 每百萬 token 全成本，GB300 到 VR200 降 {pct(d2)}；牌價年跌幅小於門檻，VR200 的回本餘裕才不會比上一代差。三家合併的產業水準是年跌 <b>{pct(-g0)}</b>，OpenAI 個股模型也用這個值；Anthropic 個股模型用 {pct(-an_g)}，因為它過去降得比同業多；以中心值看都過。但降價估計隨取樣時段差很多，門檻區間也寬，還不能說確定過關。GB200 到 GB300 成本沒有下降，換代不保證每一代都便宜。",
    bar_chart(GS[:4], [{"name": "Sol 每百萬 token 全成本", "y": fc["Sol"][:4]}], "美元／百萬 token（Sol 層級，利用率 60%）"),
    f"全成本＝服務成本＋快取儲存＋訓練與研發攤提（不含免費用戶）；持有成本含資本回收。容許降幅只看換代本身：（VR200 持有成本 ÷ GB300 持有成本 ÷ 產出倍數）再換成年率，區間 {pct(thr_lo)} 到 +{pct(thr_hi)}：VR200 產出若落在低端，牌價每年要漲 {pct(thr_hi)} 才夠。{pct(g0)} 是三家中階牌價 2024 年 5 月到 2026 年 10 月合併迴歸（Derived，區間 {pct(g_lo)} 到 +{pct(g_hi)}），主要反映換新模型時的價差，不是同一個模型上市後的降價；分開算，OpenAI {pct(px_g['oai'], 1)}、Anthropic {pct(px_g['ant'], 1)}、Google {pct(px_g['goog'], 1)}。它對時段很敏感：改從 2024 年 10 月起算是每年漲 {pct(px_g['2410'], 1)}，去掉快取折扣約為 {pct(px_g['nocache'])}；另一個方向，把 2023 年起每次調價都算進去的估法是每年 {pct(px_g['event'], 1)}，已超過門檻，主要來自 2023 到 2024 年的一次性大降價。Anthropic 個股模型的假設區間是 {pct(an_gr[0])} 到 {pct(an_gr[1])}，低端就過不了。",
    f"{SN}：IF_FullCostDefault_*、L1_GenPxThr_Pay_VR200；牌價年變化 ci_r226（data/tokenomics_extras_{DATE}.csv）、{OA.file} Inputs INP_021–023、{AN.file} Inputs INP_098。"))

# ---------- 圖3：token 漏斗（VR200，1 GW；OpenAI 2025 比例）
cap = R("圖3", "VR200 每GW付費組合產能（兆token）", "L1_TokGW_PaidCap_VR200", scale=1e-6)
serve = R("圖3", "對外服務占機隊", "IF_ServeShare"); free = R("圖3", "免費占服務", "IF_FreeShare"); util = R("圖3", "實際利用率", "IF_UtilActual")
u_lo = R("圖3", "實際利用率 低", "IF_UtilActual_Lo"); u_hi = R("圖3", "實際利用率 高", "IF_UtilActual_Hi")
prod = R("圖3", "VR200 生產折減", "IF_FleetProdRatio_VR200"); paidq = R("圖3", "VR200 每GW付費token實際產出（兆token）", "L1_TokGW_PaidPQ_VR200", scale=1e-6)
steps = [("滿載理論產能", cap), ("× 對外服務占比", cap * serve), ("×（1 − 免費占比）", cap * serve * (1 - free)),
         ("× 實際利用率", cap * serve * (1 - free) * util), ("× 生產保留率＝付費 token", cap * serve * (1 - free) * util * prod)]
for n_, v_ in steps[1:]:
    reg(P, "圖3", n_ + "（兆token，本頁連乘）", v_, "圖3 各項連乘")
assert abs(steps[-1][1] - paidq) / paidq < 1e-6
an_serve = reg(P, "圖3", "Anthropic 2025 推論占算力支出", AN.row("圖3", "推論算力成本", "Cost", "(b) 模型：2025 推論算力成本", 0) / a25["pay"], "推論算力成本 ÷ 合約付款＋自建持有")
an_free = reg(P, "圖3", "Anthropic 2025 免費占推論 GW", 1 - AN.row("圖3", "營收 ÷ 推論 VR 等值 GW", "Cost", "本模型：營收總額 ÷ 推論 VR 等值 GW（付費＋免費）", 0) / AN.row("圖3", "營收 ÷ 付費推論 VR 等值 GW", "Cost", "本模型：營收總額 ÷ 付費推論 VR 等值 GW", 0), "1 −（付費＋免費口徑 ÷ 付費口徑）")
po = serve * (1 - free); pa = an_serve * (1 - an_free)
reg(P, "圖3", "付費推論占算力 OpenAI 2025", po, "0.41 ×（1 − 0.46）"); reg(P, "圖3", "付費推論占算力 Anthropic 2025", pa, "本頁換算")
oa_free = reg(P, "圖3", "OpenAI 2025 免費占推論 GW（個股模型推算）", OA.row("圖3", "有效推論 GW 免費", "Compute", "有效推論 GW：免費", 0) / OA.row("圖3", "有效推論 GW", "Compute", "有效推論 GW（未截頂）", 0), "免費 ÷ 合計")
po2 = reg(P, "圖3", "付費推論占算力 OpenAI 2025（免費占比改用個股模型）", serve * (1 - oa_free), "0.41 ×（1 − 個股模型免費占比）")
assert oa_free < 0.1 and pa > 1.5 * po and abs(pa / po2 - 1) < 0.2, "圖3：說明要改"
cards.append(card("c3", "圖 3｜從產能到付費", "1 GW 的理論產能，最後有多少變成收得到錢的 token？",
    f"以 OpenAI 2025 年的比例計算，只有 <b>{pct(paidq / cap, 1)}</b>：{pct(serve)} 的算力對外服務（其餘做訓練與研發）、其中 {pct(free)} 給了免費用戶、實際利用率 {pct(util)}、延遲與批次限制下再保留 {pct(prod)}。最沒有把握的是兩項：實際利用率是假設值；免費占比報導是 {pct(free)}，OpenAI 個股模型由用量推算卻只有 {pct(oa_free)}。改用後者，付費 token 會變成 <b>{fmt((1 - oa_free) / (1 - free), 1)} 倍</b>。",
    hbar_chart([(a, b / W_) for a, b in steps], "萬兆 token／GW／年（VR200）"),
    f"對外服務占比＝推論支出 ÷（推論＋訓練支出）；免費占比＝非付費用戶推論支出 3.9 ÷ 8.4（十億美元，2025 年報導值）。實際利用率 {pct(util)} 是假設值（Assumed，區間 {pct(u_lo)}–{pct(u_hi)}），付費 token 量與它成正比，所以圖上最後一根的不確定性約為 −{pct(1 - u_lo / util)} 到 +{pct(u_hi / util - 1)}。Anthropic 的服務占比是公開說明書算力支出扣掉訓練支出，免費占比（約 {pct(an_free)}）是個股模型以用戶數與用量推算，不是揭露值。兩家免費占比的算法不同，不能直接比：服務占比都用支出口徑、免費占比都用個股模型推算時，2025 年用在付費服務的算力，OpenAI 約 {pct(po2)}、Anthropic 約 {pct(pa)}，差距不大；只有用報導的 {pct(free)}，OpenAI 才會低到 {pct(po)}。",
    f"{SN}：L1_TokGW_PaidCap_VR200、IF_ServeShare、IF_FreeShare、IF_UtilActual（含 _Lo／_Hi）、IF_FleetProdRatio_VR200、L1_TokGW_PaidPQ_VR200；{AN.file} Cost、Compute 頁。"))

# ---------- 圖4：主指標，兩家並列
YE = {n: [E("圖4", f"{n} {y} 年底 GW（報導）", f"lab_ye_{k}_{y}") for y in (2025, 2026, 2027)] for n, k in (("OpenAI", "oai"), ("Anthropic", "ant"))}
alt = {}
for n, d in (("OpenAI", o27), ("Anthropic", a27)):
    g_ = reg(P, "圖4", f"{n} 2027 平均 GW（報導年底值平均）", (YE[n][1] + YE[n][2]) / 2, "前後年底平均")
    k_ = d["gw"] / g_
    alt[n] = (g_,) + tuple(reg(P, "圖4", f"{n} 2027 營收 ÷ 持有成本（報導 GW）{q}", d[x] * k_, "營收不變，持有成本按 GW 等比縮小") for q, x in (("基準", "r"), ("低", "r_lo"), ("高", "r_hi")))
alt26 = {n: reg(P, "圖4", f"{n} 2026 營收 ÷ 持有成本（報導 GW）", d["r"] * d["gw"] / reg(P, "圖4", f"{n} 2026 平均 GW（報導年底值平均）", (YE[n][0] + YE[n][1]) / 2, "前後年底平均"), "營收不變，持有成本按 GW 等比縮放") for n, d in (("OpenAI", o26), ("Anthropic", a26))}
assert 0.95 < alt26["OpenAI"] < o26["r"] and 1.8 < alt26["Anthropic"] < a26["r"], "圖4：2026 年兩種 GW 讀數的說明要改"
cash = {n: reg(P, "圖4", f"{n} 2026 營收 ÷ 算力現金支出（含自有資本支出）", d["rev"] / c.name("圖4", "算力現金支出（合約付款＋自有資本支出）", "COST_Compute", 1), "本頁換算") for n, d, c in (("OpenAI", o26, OA), ("Anthropic", a26, AN))}
capex26 = OA.name("圖4", "自有資本支出", "COST_OwnedCapex", 1)
assert cash["OpenAI"] < 0.8 < o26["rp"] and capex26 > 0 and abs(cash["Anthropic"] - a26["rp"]) < 1e-9, "圖4：現金口徑的說明要改"
el, el_se = E("圖4", "價格彈性（學術估計）", "elas_nber"), E("圖4", "價格彈性標準誤", "elas_nber_se")
e05, e15 = E("圖4", "OpenAI 2030 營收（彈性 −0.5）", "oai_rev30_e05"), E("圖4", "OpenAI 2030 營收（彈性 −1.5）", "oai_rev30_e15"); r30 = OA.name("圖4", "營收", "REV_Gross", 5)
assert e05 < r30 < e15, "圖4：彈性敏感度與基準的關係變了"
act26 = OA.row("圖4", "全年營收（依實績推估，2026）", "Revenue", "FY2026 實績推估", 1)
items4, lohi4 = [], []
for n, d in (("OpenAI", o27), ("Anthropic", a27)):
    for i in range(2):
        items4.append((f"{n} {YR[i]}", LAB[(n, i)]["r"])); lohi4.append((LAB[(n, i)]["r_lo"], LAB[(n, i)]["r_hi"]))
    items4.append((f"{n} 2027（模型 {fmt(d['gw'], 1)} GW）", d["r"])); lohi4.append((d["r_lo"], d["r_hi"]))
    items4.append((f"{n} 2027（報導 {fmt(alt[n][0], 1)} GW）", alt[n][1])); lohi4.append(alt[n][2:])
_WS = open(os.path.join(ROOT, "wattonomics/data/CURRENT_SNAPSHOT"), encoding="utf-8").read().strip()
_WN = json.load(open(os.path.join(ROOT, "wattonomics/data", _WS), encoding="utf-8"))["names"]
orc26 = reg(P, "圖4", "Oracle 2026 年底已上線GW（全部客戶）", _WN["WIF_PlayerGW_YE_orcl_2026"], f"{_WS}：WIF_PlayerGW_YE_orcl_2026")
assert orc26 < 4.5, "圖4：Oracle 2026 年底上線量已達 4.5 GW，說明要改"
orc27 = OA.name("圖4", "Oracle 供給 GW", "CMP_Supply_Oracle", 2)
full = reg(P, "圖4", "OpenAI 2027 比值：Oracle 從年初就全額交付", o27["r"] * o27["gw"] / (o27["gw"] - orc27 + 4.5), "持有成本按 GW 等比放大；4.5 GW＝合約全額")
add_sh = reg(P, "圖4", "兩家 2027 年平均供給增加量 ÷ 中國以外新增算力（同為年平均口徑）", (o27["gw"] - o26["gw"] + a27["gw"] - a26["gw"]) / ((_WN["WIF_MktGW_AddExCN_2026"] + _WN["WIF_MktGW_AddExCN_2027"]) / 2), f"{_WS}：WIF_MktGW_AddExCN_2026、2027 平均")
assert a27["gw"] > alt["Anthropic"][0] and o27["gw"] < alt["OpenAI"][0], "圖4：模型與報導 GW 的高低關係變了"
assert orc27 < 2.5 and 0.45 < add_sh < 0.55, "圖4：Oracle 交付與兩家占新增算力的說明要改"
assert alt["OpenAI"][1] < 1 and full < o27["r"] and alt["Anthropic"][1] > 1.3 and alt["Anthropic"][2] > 1, "圖4：兩種 GW 讀數的結論變了"
assert a26["r"] > 1.3 * o26["r"] and o27["r"] < 1 and a27["r"] < a26["r"] and 1 < o26["r"] < 1.4 and a27["r_lo"] < 1 and o26["r_lo"] < 1 < a26["r_lo"], "圖4：兩家關係變了，重點句要改"
arr = OA.row("圖4", "11 月單月營收（2026 年 11 月，基準）", "Revenue", "2026-11 月營收", 1) * 12
need_x = reg(P, "圖4", "OpenAI 2027 打平營收 ÷ 2026-11 年化營收", o27["hold"] / arr, "本頁換算")
rev_x = reg(P, "圖4", "OpenAI 2027 模型營收 ÷ 2026-11 年化營收", o27["rev"] / arr, "本頁換算")
assert rev_x < 1.3, "圖4：OpenAI 2027 營收偏保守的說明要改"
an_loR = AN.row("圖4", "營收總額估計 低情境（2027）", "RevEst", "營收總額估計（低）", 2)
an_q4 = AN.cell("圖4", "2026 Q4 年化營收", "RevEst", "V01", 3)
a_low = [reg(P, "圖4", f"Anthropic 2027 低營收情境 ÷ 持有成本（{q}）", a27["r"] * k * an_loR / a27["rev"], "低營收 ÷ 持有成本") for q, k in (("模型 GW", 1), ("報導 GW", a27["gw"] / alt["Anthropic"][0]))]
an_x = reg(P, "圖4", "Anthropic 2027 模型營收 ÷ 2026 Q4 年化", a27["rev"] / an_q4, "本頁換算")
o_gen = [reg(P, "圖4", f"OpenAI 2027 營收改用 Anthropic 倍數 ÷ 持有成本（{q}）", v * an_x / rev_x, "年化營收 × 同一倍數 ÷ 持有成本") for q, v in (("模型 GW", o27["r"]), ("報導 GW", alt["OpenAI"][1]))]
span = lambda a, b, d: f"{fmt(min(a, b), d)}–{fmt(max(a, b), d)}"
o27r = span(o27["r"], alt["OpenAI"][1], 2)
assert max(o_gen) > 0.9, "圖4：「上緣已接近打平」的說明要改"
assert a_low[0] < 1 < a_low[1] and max(o_gen) < 1 and a27["r_lo"] < 1, "圖4：2027 年敏感度的說明要改"
cards.append(card("c4", "圖 4｜主指標", "1 GW 一年賺的錢，夠不夠付 1 GW 一年的成本？",
    f"以模型的自有機器成本計，2026 年 OpenAI 約打平（<b>{fmt(alt26['OpenAI'], 2)}–{fmt(o26['r'], 2)} 倍</b>，看平均 GW 怎麼估），Anthropic 明顯過 1（<b>{fmt(alt26['Anthropic'], 2)}–{fmt(a26['r'], 2)} 倍</b>）。2027 年新算力大量上線，模型預估兩家都下降：OpenAI <b>{o27r}</b>，兩種算法都蓋不過成本；Anthropic <b>{fmt(a27['r'], 2)}–{fmt(alt['Anthropic'][1], 2)}</b>，中心值仍過 1 但不穩：用模型的 GW 時，持有成本取高值是 {fmt(a27['r_lo'], 2)}，營收取低情境（${fmt(an_loR, 0)}B）是 {fmt(a_low[0], 2)}。OpenAI 要打平，2027 年營收得有 ${span(o27['hold'] * alt['OpenAI'][0] / o27['gw'], o27['hold'], 0)}B，是 2026 年 11 月年化營收的 {span(need_x * alt['OpenAI'][0] / o27['gw'], need_x, 1)} 倍。",
    hbar_chart(items4, "倍（全年營收 ÷ 全部算力的模型持有成本）", colors=[C[0]] * 4 + [C[1]] * 4, lohi=lohi4, ref=(1, "1 倍＝打平")),
    f"分子是全年營收，分母是該年平均供給 GW（含推論、免費、訓練、研發、閒置）× 各世代每 GW 年持有成本；細線只含持有成本的高低情境，沒有含 GW 的誤差。分母是「自己擁有機器」的成本，沒有雲端業者的利潤。改用個股模型的合約付款，2026 年是 {fmt(o26['rp'], 2)} 與 {fmt(a26['rp'], 2)} 倍（表 2）；再加上當年自有資本支出（OpenAI ${fmt(capex26, 0)}B，Anthropic 為 0），OpenAI 的現金口徑只有 <b>{fmt(cash['OpenAI'], 2)}</b> 倍。沒有計入人事、行銷等非算力成本，過 1 不等於賺錢。2026 年營收含第四季估計（OpenAI 是模型值，依實績推估為 {fmt(act26, 1)}），GW 與 2027 年全部數字是模型估計。2027 年的模型 GW：Anthropic 的 {fmt(a27['gw'], 1)} 高於報導推算的 {fmt(alt['Anthropic'][0], 1)}，可能偏高；OpenAI 的 {fmt(o27['gw'], 1)} 反而低於報導推算的 {fmt(alt['OpenAI'][0], 1)}。兩家合計的增加量約占中國以外新增算力的 {pct(add_sh)}（同為年平均口徑）。OpenAI 的 Oracle 合約照 Oracle 個股模型的交付速度計，2027 年平均 {fmt(orc27, 1)} GW，不是合約全額 4.5 GW；旁證是 Wattonomics 估 Oracle 供全部客戶的機房在 2026 年底合計只有約 {fmt(orc26, 1)} GW。Anthropic 2026 年的 GW 含一筆推算：SpaceX 合約只公布金額，GW 是用付款除以每 GW 價格換算；如果年初就全額交付，比值會是 {fmt(full, 2)} 倍。所以並列「報導 GW」：2026 與 2027 年底報導值的平均（OpenAI 的 2027 年底值是「低兩位數」的假設中點）；2026 年圖上用模型 GW，改用報導 GW 是 {fmt(alt26['OpenAI'], 2)} 與 {fmt(alt26['Anthropic'], 2)} 倍。最強的反證：OpenAI 2027 年營收只比 2026 年 11 月的年化營收高 {pct(rev_x - 1)}，可能估得太保守；改用 Anthropic 模型同樣寬鬆的倍數（2026 年底年化的 {fmt(an_x, 2)} 倍），是 {span(*o_gen, 2)} 倍，仍低於 1，但上緣已接近打平。OpenAI 模型的營收不受牌價影響，是因為假設價格彈性合計剛好是 −1（降價被用量抵銷）；學術估計短期是 {fmt(el, 2)}（標準誤 {fmt(el_se, 2)}，只看開源模型換供應商），整體市場較小。彈性若是 −0.5 或 −1.5，2030 年營收是 ${fmt(e05, 0)}B 或 ${fmt(e15, 0)}B（基準 ${fmt(r30, 0)}B）。Tokenomics 本身另以較低的平均 GW 估 OpenAI 2025 年為 {fmt(R('圖4', '2025 回本比', 'L1_PayRatio25'), 2)} 倍，差別在 GW 估法。揭露：本頁由 Anthropic 的 Claude 製作，Anthropic 是比較對象之一。",
    f"{OA.file}、{AN.file}：REV_Gross、CMP_SupplyGW、COST_SupplierHold、COST_OwnedHold、COST_ComputeEcon；{SN}：L1_PayRatio25。"))

# ---------- 圖5：VR200 每 GW 能賺多少，幾種算法
up = R("圖5", "VR200 每GW營收 P×Q 第一年（上限）$B", "L1_RevGW_PQ_VR200"); led = R("圖5", "token 帳（支出路線）2026Q2", "L1_TokLedger_2026Q2")
_x = [r for r in OA.wb["PxQ"].iter_rows() if r[0].value == "X240"]
assert len(_x) == 1
led_gw = reg(P, "圖5", "token 帳（GW 路線）2026Q2", _x[0][4].value, f"{OA.file} PxQ!{_x[0][4].coordinate}（X240 基準）")
hold = R("圖5", "VR200 每GW年持有成本 $B", "L1_HoldEconGW_VR200"); h_lo, h_hi = RNG("圖5", "VR200 每GW年持有成本", "L1_HoldEconGW_VR200")
L = R("圖5", "壽命期價格係數 L", "L1_LTotalDisc"); L_lo, L_hi = RNG("圖5", "壽命期價格係數 L", "L1_LTotalDisc")
lag = E("圖5", "2026 年第二季中點到 2027 年中點的年數", "px_lag_years")
adj = {k: reg(P, "圖5", f"牌價調整 {t}", (1 + g) ** lag, "(1＋牌價年變化)^年數") for k, t, g in (("base", "年跌 9%", g0), ("lo", "年跌 20%", g_lo), ("hi", "年漲 5%", g_hi))}
q1, q2 = reg(P, "圖5", "第一年，未調整牌價（支出路線）", up / led, "上限 ÷ token 帳"), reg(P, "圖5", "第一年，未調整牌價（GW 路線）", up / led_gw, "上限 ÷ token 帳")
f1, f2 = reg(P, "圖5", "第一年（支出路線）", q1 * adj["base"], "× 牌價調整"), reg(P, "圖5", "第一年（GW 路線）", q2 * adj["base"], "× 牌價調整")
adj0 = {k: reg(P, "圖5", f"牌價調整 {t}（2027 年初上線）", (1 + g) ** (lag - 0.5), "(1＋牌價年變化)^（年數 − 0.5）") for k, t, g in (("base", "年跌 9%", g0), ("lo", "年跌 20%", g_lo))}
d1, d2 = reg(P, "圖5", "第一年，年跌 20%（支出路線）", q1 * adj["lo"], "未調整第一年 × 牌價調整"), reg(P, "圖5", "第一年，年跌 20%（GW 路線）", q2 * adj["lo"], "未調整第一年 × 牌價調整")
l1, l2 = reg(P, "圖5", "壽命期年均（支出路線）", f1 * L, "× L"), reg(P, "圖5", "壽命期年均（GW 路線）", f2 * L, "× L")
assert l1 < hold < l2 and f1 > hold and L_lo * q2 * adj["lo"] < hold, "圖5：打平結論變了，重點句要改"
L20 = E("圖5", "壽命期價格係數 L（年降價 20%）", "life_L_g20")
e = {k: [reg(P, "圖5", f"壽命期回本倍數（2027 年初上線，{t}，{n}）", q * adj0[k] * L_ / hold, "未調整第一年 × 牌價調整（年初）× L ÷ 持有成本") for n, q in (("支出路線", q1), ("GW 路線", q2))] for k, t, L_ in (("base", "年跌 9%", L), ("lo", "年跌 20%", L20))}
assert e["base"][0] < 1 < e["base"][1] and 0.95 < e["lo"][1] < 1.05, "圖5：年初上線的說明要改"
assert g_lo == -0.2, "圖5：降價更快的情境取本層低端，低端已不是 20%"
s1, s2 = reg(P, "圖5", "壽命期年均（支出路線，年降價 20%）", q1 * adj["lo"] * L20, "未調整第一年 × 牌價調整（年跌 20%）× L20"), reg(P, "圖5", "壽命期年均（GW 路線，年降價 20%）", q2 * adj["lo"] * L20, "未調整第一年 × 牌價調整（年跌 20%）× L20")
assert s1 < s2 < hold, "圖5：年降價 20% 的結論變了"
half4 = R("圖5", "推論支出計價 ÷ 持有成本", "L1_GapSpendBasis")
need = reg(P, "圖5", "打平所需售出比例（GW 路線、壽命期）", hold / l2, "持有成本 ÷ 壽命期年均")
cards.append(card("c5", "圖 5｜新機回本", "現在買一座 VR200，整個壽命期賺得回來嗎？",
    f"只能說「大約打平，還沒證實」，而且取決於降價速度。用 OpenAI 2026 年第二季的實收、把牌價調到 2027 年換算，機器在 2027 年年中上線、牌價年跌 {pct(-g0)} 時，第一年每 GW 約 <b>${fmt(f1, 1)}–{fmt(f2, 1)}B</b>，壽命期年均是持有成本的 <b>{fmt(l1 / hold, 1)}–{fmt(l2 / hold, 1)} 倍</b>；若年跌 {pct(-g_lo)}（本層區間的低端），約 <b>{fmt(s1 / hold, 1)}–{fmt(s2 / hold, 1)} 倍</b>；就算年初就上線也只有 {fmt(e["lo"][0], 1)}–{fmt(e["lo"][1], 1)} 倍，中心值頂多打平。模型滿額推算的 ${fmt(up, 0)}B 只是上限，它需要的付費 token 是市場實際買走的 {fmt(led_gw, 1)}–{fmt(led, 1)} 倍。",
    hbar_chart([("每 GW 年持有成本", hold), ("第一年（以支出估）", f1), ("第一年（以 GW 估）", f2), ("壽命期年均（以支出估）", l1), ("壽命期年均（以 GW 估）", l2), ("壽命期（以 GW 估，年跌 20%）", s2), ("模型上限（需求未證實）", up)],
               "十億美元／GW／年", colors=[GRAY, C[0], C[0], C[2], C[2], C[3], "#d5d8dc"], lohi=[(h_lo, h_hi), None, None, (q1 * adj["lo"] * L_lo, q1 * adj["hi"] * L_hi), (q2 * adj["lo"] * L_lo, q2 * adj["hi"] * L_hi), None, None], ref=(hold, "持有成本"), clear_ref=True),
    f"上限＝付費 token 產能 × 實收單價。產能是供給端算的，實收單價是用需求端 token 算的，兩邊的 token 數沒有對上（2026 年第二季差 {fmt(led_gw, 1)} 倍或 {fmt(led, 1)} 倍，看怎麼估公司用了多少算力：由推論支出反推是 {fmt(led, 1)} 倍，由上線 GW 推是 {fmt(led_gw, 1)} 倍），所以要除掉這個倍數。再乘牌價調整 {fmt(adj["base"], 3)}：實收是 2026 年第二季的價格，VR200 的第一年是 2027 年，假設年中上線，隔約 {fmt(lag, 1)} 年（年跌 {pct(-g_lo)} 時，第一年是 ${fmt(d1, 1)}–{fmt(d2, 1)}B）。若年初上線，壽命期是 {fmt(e["base"][0], 2)}–{fmt(e["base"][1], 2)} 倍（年跌 {pct(-g0)}）與 {fmt(e["lo"][0], 2)}–{fmt(e["lo"][1], 2)} 倍（年跌 {pct(-g_lo)}）。沒有乘之前是 ${fmt(q1, 1)}–{fmt(q2, 1)}B、壽命期 {fmt(q1 * L / hold, 1)}–{fmt(q2 * L / hold, 1)} 倍，圖上的上限仍是第二季價格。以 GW 估的結果不受利用率假設影響，等於「OpenAI 目前每 GW 實收 × VR200 相對現有機隊的產能倍數 × 牌價調整」；以支出估的結果另外取決於「推論支出是持有成本的 {fmt(half4, 1)} 倍」這個假設，所以不能當成下限。兩者都假設多出來的產能能以相同單價賣掉；以 GW 估、年跌 {pct(-g0)} 時，全部產出至少要賣掉 {pct(need)} 才打平。壽命期係數 {fmt(L, 2)}（{fmt(L_lo, 2)}–{fmt(L_hi, 2)}）含每年降價 {pct(-g0)}、第 5 年起降級使用只剩一半價值、折現；年跌 {pct(-g_lo)} 時是 {fmt(L20, 2)}，牌價調整也改成 {fmt(adj["lo"], 2)}。Anthropic 的實收較高，但它的機隊多是 TPU 與 Trainium，沒有用同一算法換算。",
    f"{SN}：L1_RevGW_PQ_VR200、L1_TokLedger_2026Q2、L1_LTotalDisc、L1_HoldEconGW_VR200；{OA.file} PxQ X240（GW 路線 token 帳）。"))

# ---------- 表1：每 GW 規格與成本（逐世代）
rows = []
for g, G in zip(GS, GENS):
    rows.append([g + ("（四晶粒，可能過時）" if g == "Rubin Ultra" else ""), fmt(R("表1", f"{g} 機櫃/GW", "IF_RacksPerGW", G), 0), fmt(R("表1", f"{g} GPU/GW（萬顆）", "IF_GPUsPerGW", G, scale=1e-4), 1),
                 fmt(R("表1", f"{g} 機櫃價$M", "IF_RackPrice", G), 1), fmt(R("表1", f"{g} IT資本$B", "IF_CapexIT", G), 1), fmt(R("表1", f"{g} 廠房資本$B", "IF_CapexFacility", G), 1),
                 fmt(R("表1", f"{g} 資本合計$B", "IF_CapexTotal", G), 1),
                 f"{fmt(R('表1', f'{g} 年持有成本$B', 'IF_HoldEcon', G), 1)}（{fmt(R('表1', f'{g} 年持有成本低', 'IF_HoldEcon', G, '低成本'), 1)}–{fmt(R('表1', f'{g} 年持有成本高', 'IF_HoldEcon', G, '高成本'), 1)}）",
                 fmt(R("表1", f"{g} GPU小時成本$", "IF_GPUhrEcon", G), 2)])
capv = T("IF_CapexTotal", VR); caph = T("IF_CapexTotal", GENS[0])
cards.append(card("t1", "表 1｜蓋 1 GW 要多少錢", "每一代晶片蓋 1 GW、養 1 GW 各要多少錢？",
    f"蓋 1 GW VR200 資料中心約 <b>${fmt(capv, 0)}B</b>（H100 約 ${fmt(caph, 0)}B），其中 IT 設備占 {pct(T('IF_CapexIT', VR) / capv)}。每年持有成本（折舊、資金成本、電費、維護）約 ${fmt(T('IF_HoldEcon', VR), 1)}B。VR200 比 GB300 每 GW 的持有成本貴 {pct(T('IF_HoldEcon', VR) / T('IF_HoldEcon', GENS[2]) - 1)}，產出多 {pct(gbvr - 1)}（圖 1），這是每 token 成本下降的來源。Rubin Ultra 一列仍是四晶粒展示版的推算；若改兩晶粒，IT 設備約 ${fmt(E('表1', 'Rubin Ultra 雙晶粒 IT 資本', 'ru2_capex_it'), 0)}B，接近 VR200。",
    table(["世代", "機櫃數／GW", "GPU（萬顆）／GW", "每櫃價格（百萬美元）", "IT 設備（十億美元）", "廠房（十億美元）", "資本支出合計（十億美元）", "年持有成本（十億美元／年；低–高）", "每 GPU 小時成本（美元）"], rows),
    "1 GW＝IT 關鍵電力。年持有成本用經濟口徑：IT 與廠房的資本回收（含資金成本）＋電費＋維護＋人員＋稅與保險。括號為低成本與高成本情境。",
    f"{SN}：IF_RacksPerGW、IF_GPUsPerGW、IF_RackPrice、IF_CapexIT、IF_CapexFacility、IF_CapexTotal、IF_HoldEcon、IF_GPUhrEcon。"))

# ---------- 表2：兩家並列
def yr6(k, f):
    return [f(LAB[(n, i)][k]) for n in ("OpenAI", "Anthropic") for i in range(3)]
oa_ext = reg(P, "表2", "OpenAI 2025 營收 ÷ 報導的推論＋訓練支出", R("表2", "OpenAI 2025 營收 $B", "SRC_DEM_007") / (R("表2", "OpenAI 2025 推論支出（報導）$B", "SRC_DEM_004") + R("表2", "OpenAI 2025 訓練支出（約值）$B", "SRC_DEM_006")), "SRC_DEM_007 ÷（SRC_DEM_004 ＋ SRC_DEM_006）")
oa26x = reg(P, "表2", "OpenAI 2026 算力支出（公司證詞）$B", [c for r in OA.wb["PxQ"].iter_rows() if r[0].value == "X175" for c in r][5].value, f"{OA.file} PxQ X175（2026）")
oa_ext26 = reg(P, "表2", "OpenAI 2026 營收 ÷ 公司證詞的算力支出", o26["rev"] / oa26x, "本頁換算")
assert oa_ext < 1 and oa_ext26 < 1 and o26["rn"] < 1 < a26["rn"], "表2：重點句要改"
s1r = AN.cell("表2", "2026 前三季營收（S-1/A）", "SRC_ANT", "pros_rev_9m26", 4, 1); s1c = AN.cell("表2", "2026 前三季算力支出（推算）", "SRC_ANT", "cmp_s1_spend_2026_9m_derived", 4, 1)
s1x = reg(P, "表2", "Anthropic 2026 前三季營收 ÷ 算力支出", s1r / s1c, "本頁換算")
assert s1x > 1.5 and all(0.095 < LAB[(n, 2)]["inf"] < 0.22 for n in ("OpenAI", "Anthropic"))
rows = [["全年營收（十億美元）"] + yr6("rev", lambda v: fmt(v, 1)), ["平均供給（GW）"] + yr6("gw", lambda v: fmt(v, 1)),
        ["模型持有成本（十億美元）"] + yr6("hold", lambda v: fmt(v, 1)), ["模型合約付款（十億美元）"] + yr6("pay", lambda v: fmt(v, 1)),
        ["<b>營收 ÷ 持有成本</b>"] + yr6("r", lambda v: f"<b>{fmt(v, 2)}</b>"), ["營收 ÷ 模型合約付款"] + yr6("rp", lambda v: fmt(v, 2)),
        ["扣抽成後營收 ÷ 持有成本"] + yr6("rn", lambda v: fmt(v, 2)), ["推論占供給 GW"] + yr6("inf", pct)]
cards.append(card("t2", "表 2｜兩家並列", "OpenAI 與 Anthropic 的回本差在哪裡？換一個分母結論會不會變？",
    f"Anthropic 2026 年領先的結論換分母、扣抽成都不變；OpenAI 則站在邊緣：換成報導的實際算力支出，2025 年只有 <b>{fmt(oa_ext, 2)}</b>、2026 年 <b>{fmt(oa_ext26, 2)}</b>，扣掉給 Microsoft 的分成也低於 1。個股模型中，兩家 2027 年的供給是前一年的 {fmt(o27['gw'] / o26['gw'], 1)} 與 {fmt(a27['gw'] / a26['gw'], 1)} 倍，推論只占約一到兩成，其餘列為研發與閒置：新增算力大多不直接產生營收。",
    table(["項目"] + [f"{n} {YR[i]}" for n in ("OpenAI", "Anthropic") for i in range(3)], rows),
    f"兩家用同一算法、同名欄位。營收口徑不同：Anthropic 經雲端平台的銷售以總額認列，OpenAI 以淨額認列，所以另列「扣抽成後」（Anthropic 扣雲端平台抽成；OpenAI 扣 Microsoft 分成）。「合約付款」包含已上線自建機房的持有成本，不含當年自有資本支出；全部計入時，OpenAI 2026 年是 {fmt(cash['OpenAI'], 2)} 倍。OpenAI 2026 年報導口徑的分母是公司證詞的 {fmt(oa26x, 0)}（十億美元），可能含預付與非當年用量。Anthropic 有接近實績的數字可對照：公開說明書 2026 年前三季營收 {fmt(s1r, 1)} ÷ 算力支出約 {fmt(s1c, 1)}（十億美元，由上半年與第三季報導值推算）＝{fmt(s1x, 2)} 倍，與模型全年 {fmt(a26['rp'], 2)} 倍方向一致。研發占比是剩餘項（供給扣掉推論與閒置），不是觀察值。推論占比：OpenAI 個股模型 2025 年是 {pct(o25['inf'])}，圖 3 用的 {pct(serve)} 是支出口徑，兩者不同。免費用戶算力的差距見圖 3。",
    f"{OA.file}、{AN.file}（同圖 4，另加 REV_Net、Compute 頁推論 GW）；{SN}：SRC_DEM_004、006、007。"))

pr = {t: R("表3", f"{t} 參考請求有效牌價$/M", f"IF_PriceRef_{t}") for t, _ in TIER}
fcv = {t: fc[t][3] for t, _ in TIER}
ub = R("表3", "基準利用率", "IF_Util")
assert abs(ub - 0.60) < 1e-9 and abs(util - 0.41) < 1e-9, "表頭與圖 2 單位寫死 60%／41%，要改"
ratio = {t: reg(P, "表3", f"{t} 牌價÷全成本（VR200）", pr[t] / fcv[t], "IF_PriceRef_* ÷ IF_FullCostDefault_*［VR200｜基準］") for t in fcv}
ratio_a = {t: reg(P, "表3", f"{t} 牌價÷全成本（實際利用率，近似）", ratio[t] * util / ub, "× IF_UtilActual ÷ IF_Util") for t in fcv}
assert ratio_a["Luna"] < ratio["Luna"] and min(ratio, key=ratio.get) == "Luna" and max(ratio, key=ratio.get) == "Sol" and ratio_a["Astra"] > 1
# ---------- 表3：四層級
rows = []
for t, lab in TIER:
    rows.append([lab, fmt(R("表3", f"{t} 輸入牌價", f"IF_PriceFresh_{t}"), 2), fmt(R("表3", f"{t} 輸出牌價", f"IF_PriceOut_{t}"), 2), fmt(pr[t], 3),
                 fmt(fcv[t], 3), fmt(ratio[t], 1), fmt(ratio_a[t], 1), pct(R("表3", f"{t} 付費占比", f"IF_MixPaid_{t}")),
                 fmt(R("表3", f"{t} VR200每GW產出（兆）", f"IF_TokGW_{t}", VR, scale=1e-6), 0)])
pxmix = R("表3", "付費組合有效牌價 2026", "IF_PxEffMix"); px25 = R("表3", "付費組合有效牌價 2025", "IF_PxEffMix25")
cards.append(card("t3", "表 3｜四個價位的模型", "四個層級各賣多少、成本多少、占付費用量多少？",
    f"牌價相對成本，主力 Sol 最厚（<b>{fmt(ratio['Sol'], 1)} 倍</b>），最便宜的 Luna 最薄（<b>{fmt(ratio['Luna'], 1)} 倍</b>）；換成實際利用率，Luna 只剩約 {fmt(ratio_a['Luna'], 1)} 倍。這不是毛利率：成本已攤入訓練與研發算力（按 OpenAI 2025 年支出占比 {pct(1 - serve)}），但沒有計入免費用戶與人事、行銷，也假設產能賣得掉；整家公司回不回本要看圖 4，兩者算法不同，不能互相換算。付費 token 的平均有效牌價是每百萬 <b>${fmt(pxmix, 2)}</b>（2025 年 ${fmt(px25, 2)}），上升全來自最高階 Astra 換成更貴的新模型；Sol 與 Luna 的牌價其實下降。",
    table(["層級", "新輸入（折扣後，美元／百萬 token）", "輸出（折扣後，美元／百萬 token）", "參考請求有效牌價（美元／百萬 token）", "VR200 全成本（美元／百萬 token）", "牌價 ÷ 成本（利用率 60%）", "同左，利用率 41%", "占付費 token", "VR200 每 GW 年產出（兆 token，滿載）"], rows),
    "有效牌價＝表列牌價扣 20% 預設折扣，再以參考請求（輸入、快取、輸出固定組合）加權。利用率 41% 的欄位把全部成本按利用率放大，是偏保守的近似。Sol 與 Astra 的牌價已換成新一代模型，成本架構還沒同步更新，這兩層的倍數可能偏高。層級名稱是 OpenAI 現行四個價位的代號；其他模型商只用來比較前緣價格，不另建層級。",
    f"{SN}：IF_PriceFresh_*、IF_PriceOut_*、IF_PriceRef_*、IF_FullCostDefault_*［VR200］、IF_MixPaid_*、IF_TokGW_*［VR200］、IF_PxEffMix、IF_PxEffMix25。"))

# ---------- 表4：會推翻結論的缺口
rd = R("表4", "模型自下而上的研發算力成本 $B/年", "L1_Ans3"); rd_lo, rd_hi = RNG("表4", "研發算力成本", "L1_Ans3")
trn = R("表4", "OpenAI 2025 訓練支出（約值）$B", "SRC_DEM_006")
gu = R("表4", "推論落差未解釋倍數", "L1_GapUnexplained"); gu_lo, gu_hi = RNG("表4", "推論落差未解釋倍數", "L1_GapUnexplained")
m = R("表4", "收入面 m（2026Q2 年化）", "L1_M"); m_lo, m_hi = RNG("表4", "收入面 m", "L1_M")
Lf = R("表4", "機隊折現 L", "L1_LTotalFleetVDisc"); Lf_lo, Lf_hi = RNG("表4", "機隊折現 L", "L1_LTotalFleetVDisc"); Lreq = R("表4", "回本所需 L", "L1_LReqFleet_Full")
assert rd_hi < trn and gu_lo < 1 < gu_hi and Lf_lo < Lreq < Lf_hi and Lf < Lreq, "表4：說明要改"
sb = R("表4", "支出計價 ÷ 持有成本", "L1_GapSpendBasis")
rd_x = reg(P, "表4", "研發解釋比例", rd / trn, "L1_Ans3 ÷ SRC_DEM_006"); rd_y = reg(P, "表4", "研發解釋比例（同為持有成本）", rd / (trn / sb), "L1_Ans3 ÷（SRC_DEM_006 ÷ L1_GapSpendBasis）")
rd_xl, rd_xh = (reg(P, "表4", f"研發解釋比例 {q}", v / trn, "L1_Ans3 區間 ÷ SRC_DEM_006") for q, v in (("低", rd_lo), ("高", rd_hi)))
rd_yl, rd_yh = (reg(P, "表4", f"研發解釋比例（同為持有成本）{q}", v * sb / trn, "L1_Ans3 區間 ÷（SRC_DEM_006 ÷ L1_GapSpendBasis）") for q, v in (("低", rd_lo), ("高", rd_hi)))
assert rd_y < 0.2 and 0.5 < rd_xh < rd_yh < 1, "表4：研發缺口的說明要改"
rows = [["訓練與研發算力", f"${fmt(rd, 1)}B（{fmt(rd_lo, 1)}–{fmt(rd_hi, 1)}）", f"約 ${fmt(trn, 0)}B（OpenAI 2025）", f"模型只算正式訓練與改版，中心值是實際的 {pct(rd_x)}（區間 {pct(rd_xl)}–{pct(rd_xh)}）；實際值含雲端加價，換成持有成本後是 {pct(rd_y)}（{pct(rd_yl)}–{pct(rd_yh)}）。高值幾乎能補滿，所以缺口多大還不能確定；其餘可能是實驗、失敗與未公開的訓練。本頁因此不用模型推算研發占比"],
        ["付費 token 量（2026 年第二季）", f"市場買走的 {fmt(led_gw, 1)}–{fmt(led, 1)} 倍", "1 倍才對上", "模型產能推算偏高、實際利用率更低、GW 高估，或市場用量漏算（例如程式代理的用量）。圖 5 已除掉這個倍數"],
        ["推論算力（2025 年）", f"未解釋 {fmt(gu, 1)} 倍（{fmt(gu_lo, 1)}–{fmt(gu_hi, 1)}）", "1 倍才對上", "公司實際花的推論算力，扣掉已知口徑差後仍比模型推算多；區間跨過 1，還分不出是模型錯或資料少"],
        ["實收單價 ÷ 牌價（m）", f"{fmt(m, 2)}（{fmt(m_lo, 2)}–{fmt(m_hi, 2)}）", "—", "大於 1，可能因為訂閱戶付的錢比實際用量的牌價多；用量追上來時會下降"],
        ["壽命期價格係數（2025 機隊）", f"{fmt(Lf, 2)}（{fmt(Lf_lo, 2)}–{fmt(Lf_hi, 2)}）", f"需要 {fmt(Lreq, 2)} 才回本", f"中心值略低於所需，但區間跨過回本線。圖 4 的 2025 年 {fmt(o25['r'], 2)} 倍只看當年；這一列看整個壽命期，降價會吃掉餘裕"]]
cards.append(card("t4", "表 4｜還沒對上的帳", "模型和實際差在哪裡？哪一項最可能推翻前面的結論？",
    f"最大的缺口是訓練與研發：自下而上的中心值只有 OpenAI 實際支出的 <b>{pct(rd_x)}</b>（換成同一成本口徑是 {pct(rd_y)}），但輸入取高值時可到 {pct(rd_xh)}–{pct(rd_yh)}，缺口大小本身就很不確定。訓練算力占比因此只能看支出，還不能由模型預測，這也是 2027 年供給大增後最難判斷的部分。",
    table(["項目", "模型（區間）", "實際或門檻", "怎麼讀"], rows, text_cols=(1, 2, 3)),
    "這張表只列模型與實際對不上、而且會影響回本判讀的項目。區間是各輸入的低高值，不是統計信賴區間。",
    f"{SN}：L1_Ans3、SRC_DEM_006、L1_TokLedger_2026Q2、L1_GapUnexplained、L1_M、L1_LTotalFleetVDisc、L1_LReqFleet_Full；{OA.file} PxQ X240。"))

# ---------- 表5：非 NVIDIA 晶片：假設比例與自下而上
NV = [("AMD MI455X", "AMD", None), ("Google TPU v7", "TPU", "TPUv7"), ("AWS Trainium3", "Trn", "Trn3"), ("OpenAI／Broadcom 客製", "OAI", None), ("Microsoft Maia 200", "Maia", None), ("Cerebras WSE-3", "CS", None), ("華為昇騰 910C", "Ascend", None)]
rows, eff, bu = [], {}, {}
for lab, k, x in NV:
    o = [R("表5", f"{lab} 產出比 {q}", f"IF_NonNV_Out_{k}", i=j) for j, q in enumerate(["低", "基準", "高"])]
    h = [R("表5", f"{lab} 持有成本比 {q}", f"IF_NonNV_Hold_{k}", i=j) for j, q in enumerate(["低", "基準", "高"])]
    eff[lab] = reg(P, "表5", f"{lab} 每元產出比（基準）", o[1] / h[1], "產出比基準 ÷ 持有成本比基準")
    cell = "無公開實測"
    if x:
        b = [reg(P, "表5", f"{lab} 自下而上產出比 {q}", E("表5", f"{lab} 每GW產出", f"tok_gw_sol_{x}", q) / tok[3], "÷ VR200 基準") for q in ("base", "low", "high")]
        bu[lab] = (b[0], b[0] / h[1])
        reg(P, "表5", f"{lab} 自下而上每元產出比", b[0] / h[1], "自下而上產出比 ÷ 持有成本比基準")
        cell = f"{fmt(b[0], 2)}（{fmt(b[1], 2)}–{fmt(b[2], 2)}）"
    rows.append([lab, f"{fmt(o[1], 2)}（{fmt(o[0], 2)}–{fmt(o[2], 2)}）", cell, f"{fmt(h[1], 2)}（{fmt(h[0], 2)}–{fmt(h[2], 2)}）", fmt(eff[lab], 2) + (f"／{fmt(bu[lab][1], 2)}" if lab in bu else "")])
TP = "Google TPU v7"
over = [l for l in eff if eff[l] > 1]
assert bu[TP][0] < 0.5 * T("IF_NonNV_Out_TPU", i=1) and bu[TP][1] < 0.5 < eff[TP]
cards.append(card("t5", "表 5｜NVIDIA 以外的晶片", "同樣 1 GW，其他晶片的產出與成本相對 VR200 是多少？",
    (f"以基準值看，只有 {'、'.join(over)} 的「每一元產出」高過 VR200（{fmt(max(eff.values()), 2)} 倍）" if over else "以基準值看，沒有一種的「每一元產出」高過 VR200") + f"，但這些產出比<b>都是假設</b>。差最多的是 TPU v7：用規格假設是 VR200 的 {fmt(T('IF_NonNV_Out_TPU', i=1), 2)} 倍，用公開實測往上推只有 <b>{fmt(bu[TP][0], 2)}</b> 倍。Google 與 Anthropic 自用軟體的效率沒有公開，真值可能在兩者之間，現在不能下結論。",
    table(["晶片", "每 GW 產出 ÷ VR200：假設（低–高）", "同左：由公開實測推算（低–高）", "每 GW 持有成本 ÷ VR200（低–高）", "每元產出 ÷ VR200（假設／實測推算）"], rows),
    "同層級、同延遲要求下的比例。假設值（Assumed）取自規格、供應商說法或相近晶片；實測推算用公開軟體在公開硬體上的吞吐量，逐層算到 1 GW，代表外部使用者目前拿得到的效率，不代表原廠自用。",
    f"{SN}：IF_NonNV_Out_*、IF_NonNV_Hold_*；實測推算 data/tokenomics_extras_{DATE}.csv（Tokenomics perf_nonnv）。"))

lead = [f"<b>技術進步是真的，能不能變成利潤看降價</b>：同樣 1 GW，VR200 的 token 產出是 H100 的 {fmt(mult, 1)} 倍（最保守也有 {fmt(mult_min, 1)} 倍）；牌價每年跌幅要小於約 {pct(-thr)}（中心估計，區間很寬），換代才會改善回本。",
        f"<b>2026 年 Anthropic 有餘，OpenAI 用模型成本計約打平，換成公司證詞的算力支出就不到 1；2027 年模型預估 OpenAI 蓋不過</b>：營收 ÷ 算力持有成本，OpenAI 由 {fmt(alt26['OpenAI'], 2)}–{fmt(o26['r'], 2)} 降到 {o27r}，Anthropic 由 {fmt(alt26['Anthropic'], 2)}–{fmt(a26['r'], 2)} 降到 {fmt(a27['r'], 2)}–{fmt(alt['Anthropic'][1], 2)}，因為模型假設供給一年增為 {fmt(o27['gw'] / o26['gw'], 1)} 倍與 {fmt(a27['gw'] / a26['gw'], 1)} 倍，營收跟不上。OpenAI 2026 年若改除以公司證詞的算力支出（${fmt(oa26x, 0)}B），只有 {fmt(oa_ext26, 2)}。",
        f"<b>最弱的三個假設</b>：2027 年上線多少 GW、牌價每年跌多少、研發算力占多少（模型中心值只解釋實際支出的一成上下，高值卻可到 {pct(rd_xh)} 以上）。最該追蹤每季營收有沒有跟上新增 GW。"]
assert 2 < o27["gw"] / o26["gw"] < 4 and 3 < a27["gw"] / a26["gw"] < 4, "結論框：供給增幅的說明要改"
tiles = [("OpenAI 2026", f"{fmt(alt26['OpenAI'], 2)}–{fmt(o26['r'], 2)}", "倍", f"營收 ÷ 算力持有成本；2027 預估 {o27r}"), ("Anthropic 2026", f"{fmt(alt26['Anthropic'], 2)}–{fmt(a26['r'], 2)}", "倍", f"同一算法；2027 預估 {fmt(a27['r'], 2)}–{fmt(alt['Anthropic'][1], 2)}"),
         ("VR200 養 1 GW", f"${fmt(hold, 1)}B", "／年", f"蓋 1 GW 約 ${fmt(capv, 0)}B"), ("VR200 壽命期回本", f"{fmt(s1 / hold, 1)}–{fmt(l2 / hold, 1)}", "倍", "年跌 20% 到 9%；依 OpenAI 實收")]
navs = [("c1", "圖1 產出"), ("c2", "圖2 成本對價格"), ("c3", "圖3 漏斗"), ("c4", "圖4 主指標"), ("c5", "圖5 新機回本"), ("t1", "表1 每GW成本"), ("t2", "表2 兩家並列"), ("t3", "表3 四層級"), ("t4", "表4 沒對上的帳"), ("t5", "表5 其他晶片")]
foot = f"資料：Tokenomics 文字資料庫（{DATE}，以 {VER} 為底、之後的改值都已納入）、{OA.file}、{AN.file}。本頁數字由程式讀出或換算。GW 指 IT 關鍵電力。本頁由 Anthropic 的 Claude 製作，Anthropic 是比較對象之一。"
order = ["c1", "c2", "c3", "c4", "c5", "t1", "t2", "t3", "t4", "t5"]
cards.sort(key=lambda s: order.index(s.split('id="')[1].split('"')[0]))
out = page("Tokenomics｜一 GW 算力的產出、成本與營收", "第 0 層：物理與單位經濟。要回答的問題：靠大量資本與舉債蓋的算力，模型商的收入撐不撐得住？", lead, tiles, cards, foot, navs,
           meta_line(P, [("Tokenomics", f"{DATE}_Tokenomics文字資料庫_{VER}.xlsx"), ("OpenAI", OA.file), ("Anthropic", AN.file)]))
open(sys.argv[1], "w").write(out)
write_ledger(sys.argv[2])
print("ok", len(LEDGER))
