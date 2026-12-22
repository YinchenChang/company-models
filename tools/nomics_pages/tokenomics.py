"""Tokenomics 閱讀頁：一 GW 的算力，能產出多少 token、花多少錢、賺多少錢。
資料：Tokenomics repo data/results/names_snapshot_v22_6.json（文字資料庫計算程式的輸出）。"""
import os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # repo 根目錄
import json, sys
from lib import *

P = "Tokenomics"
SRC = os.path.join(ROOT, "tools/nomics_pages/data/tokenomics_names_snapshot_v22_6.json")  # Tokenomics repo data/results/names_snapshot_v22_6.json 的副本，見 data/SOURCE.md
D = json.load(open(SRC))
IT = D["items"]
VER = D["source"]["version"]
GENS = [g["name"] for g in D["source"]["generations"]]
GS = ["H100", "GB200", "GB300", "VR200", "Rubin Ultra"]
VR = GENS[3]
SN = f"Tokenomics {VER} 名稱快照"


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


cards = []
TIER = [("Luna", "Luna（最便宜）"), ("Terra", "Terra（中低）"), ("Sol", "Sol（主力）"), ("Astra", "Astra（最高階）")]

# ---------- 圖1：每 GW 一年產出多少 token（Sol），逐世代
tok = [R("圖1", f"{g} 每GW年產出 Sol（兆token）", "IF_TokGW_Sol", G, scale=1e-6) for g, G in zip(GS, GENS)]
mult = tok[3] / tok[0]
r1 = R("圖1", "GB200÷H100", "L1_TokMW_Gen_ratio_GB200")
r2 = R("圖1", "GB300÷GB200", "L1_TokMW_Gen_ratio_GB300")
r3 = R("圖1", "VR200÷GB300", "L1_TokMW_Gen_ratio_VR200")
cards.append(card("c1", "圖 1｜物理產出", "同樣 1 GW 的電，新一代晶片一年能多產出多少 token？",
    f"以主力層級 Sol 模型計算，VR200 每 GW 一年可產出 <b>{fmt(tok[3] / 1e6, 2)} 百萬兆</b>（{fmt(tok[3])} 兆）token，是 H100 的 <b>{fmt(mult, 1)} 倍</b>。最大的一跳在 H100→GB200（{fmt(r1, 1)} 倍），之後每代約 {fmt(r2, 1)}–{fmt(r3, 1)} 倍：電力不變，產出靠換代成長；第一跳最大，之後每代的倍數明顯小得多。",
    bar_chart(GS, [{"name": "每 GW 年產出（Sol，滿載）", "y": tok}], "兆 token／GW／年"),
    "每一代晶片各自由下而上計算：一顆晶片 → 一個機櫃 → 1 GW（IT 關鍵電力）在 Sol 層級模型下滿載（100% 利用率）一年的總產出。固定模型口徑：模型本身變大的效果不在這裡。Rubin Ultra 尚未量產，數值是模型的規格推算。",
    f"{SN}：IF_TokGW_Sol（各世代，基準欄）；相鄰世代倍數 L1_TokMW_Gen_ratio_*。單位換算：M tok ÷ 10⁶＝兆 token。"))

# ---------- 圖2：每百萬 token 全成本逐世代（四層級）→ 用 Sol 與 Astra、Luna 的指數（H100=100）
fc = {t: [R("圖2", f"{g} {t} 全成本$/M", f"IF_FullCostDefault_{t}", G) for g, G in zip(GS, GENS)] for t, _ in TIER}
idx = {t: [v / fc[t][0] * 100 for v in fc[t]] for t in fc}
drop = 1 - fc["Sol"][3] / fc["Sol"][0]
assert all(0.87 <= 1 - fc[t][3] / fc[t][0] <= 0.89 for t in fc), [1 - fc[t][3] / fc[t][0] for t in fc]
cards.append(card("c2", "圖 2｜單位成本", "產出一百萬個 token 的成本，隨晶片換代降了多少？",
    f"Sol 層級每百萬 token 全成本從 H100 的 <b>${fmt(fc['Sol'][0], 2)}</b> 降到 VR200 的 <b>${fmt(fc['Sol'][3], 3)}</b>，降幅 <b>{pct(drop)}</b>。其他三個層級的降幅幾乎相同（見表 3 的絕對金額）：成本下降來自硬體，不是來自哪一種模型。GB200→GB300 幾乎沒降，要到 VR200 才再降一階。",
    bar_chart(GS, [{"name": "Sol 每百萬 token 全成本", "y": fc["Sol"]}], "美元／百萬 token（Sol 層級）"),
    "全成本＝服務成本＋快取儲存＋訓練成本攤提，除以該世代在基準利用率下的 token 產出；持有成本用經濟口徑（含資本回收）。圖上只畫主力層級 Sol；四個層級相對 H100 的降幅都約 87%（程式內檢查）。",
    f"{SN}：IF_FullCostDefault_Luna／Terra／Sol／Astra（各世代，基準欄）。"))

# ---------- 圖3：token 漏斗（VR200，1 GW）
cap = R("圖3", "VR200 每GW付費組合產能（兆token）", "L1_TokGW_PaidCap_VR200", scale=1e-6)
serve = R("圖3", "對外服務占機隊", "IF_ServeShare")
free = R("圖3", "免費占服務", "IF_FreeShare")
util = R("圖3", "實際利用率", "IF_UtilActual")
prod = R("圖3", "VR200 生產折減", "IF_FleetProdRatio_VR200")
paidq = R("圖3", "VR200 每GW付費token實際產出（兆token）", "L1_TokGW_PaidPQ_VR200", scale=1e-6)
steps = [("滿載理論產能", cap), ("× 對外服務占比", cap * serve), ("×（1 − 免費占比）", cap * serve * (1 - free)),
         ("× 實際利用率", cap * serve * (1 - free) * util), ("× 生產環境保留率＝付費 token", cap * serve * (1 - free) * util * prod)]
for n_, v_ in steps[1:]:
    reg(P, "圖3", n_ + "（兆token，本頁連乘）", v_, "圖3 各項連乘")
assert abs(steps[-1][1] - paidq) / paidq < 1e-6
cards.append(card("c3", "圖 3｜從產能到付費", "1 GW 的理論產能，最後有多少變成收得到錢的 token？",
    f"VR200 1 GW 滿載可產出 {fmt(cap)} 兆 token，但只有 <b>{pct(paidq / cap, 1)}</b>（{fmt(paidq)} 兆）成為付費 token。四道折扣依序是：只有 {pct(serve)} 的算力對外服務（其餘做訓練與研發；這個比例是用支出比估的假設值）、其中 {pct(free)} 的服務算力花在免費用戶上、實際利用率 {pct(util)}、在實際延遲與批次限制下只保留理想產出的 {pct(prod)}（折掉 {pct(1 - prod)}）。<b>營收對這四個比例的敏感度，和對晶片產出一樣大。</b>",
    hbar_chart(steps, "兆 token／GW／年"),
    "付費 token Q＝每 GW 付費產能 × 對外服務占比 ×（1 − 免費占比）× 實際利用率 × 生產環境保留率。產能用付費層級組合（Luna 40%、Sol 30%、Astra 15%、Terra 15%）的調和平均。四個比例都是公司層級的參考值（以 OpenAI 2025 為錨），各家不同；區間見表 2。",
    f"{SN}：L1_TokGW_PaidCap_VR200、IF_ServeShare、IF_FreeShare、IF_UtilActual、IF_FleetProdRatio_VR200；連乘結果與 L1_TokGW_PaidPQ_VR200 相符（程式內斷言）。"))

# ---------- 圖4：每 GW 營收對成本
rev1 = R("圖4", "VR200 每GW營收 P×Q 第一年 $B", "L1_RevGW_PQ_VR200")
revL = R("圖4", "VR200 每GW營收 壽命期年均 $B", "L1_RevGW_PQ_VR200_Life")
hold = R("圖4", "VR200 每GW年持有成本（經濟）$B", "L1_HoldEconGW_VR200")
rev25 = R("圖4", "2025 每上線GW實際營收 $B", "L1_RevPerGW25")
pay25 = R("圖4", "2025 回本比", "L1_PayRatio25")
cost25 = rev25 / pay25
reg(P, "圖4", "2025 每GW全部算力持有成本（＝營收÷回本比）$B", cost25, "L1_RevPerGW25 ÷ L1_PayRatio25")
ledger = R("圖4", "token帳診斷 2026Q2", "L1_TokLedger_2026Q2")
pay_lo = reg(P, "圖4", "2025 回本比 低", IT["L1_PayRatio25"]["range"]["低"], "L1_PayRatio25 區間低"); pay_hi = reg(P, "圖4", "2025 回本比 高", IT["L1_PayRatio25"]["range"]["高"], "L1_PayRatio25 區間高")
rev25abs = R("圖4", "OpenAI 2025 營收 $B", "SRC_DEM_007"); inf25 = R("圖4", "OpenAI 2025 推論支出（報導）$B", "SRC_DEM_004"); trn25 = R("圖4", "OpenAI 2025 訓練支出（約值）$B", "SRC_DEM_006")
payspend = reg(P, "圖4", "2025 營收 ÷ 實際算力支出（推論＋訓練）", rev25abs / (inf25 + trn25), "SRC_DEM_007 ÷（SRC_DEM_004 ＋ SRC_DEM_006）")
rgw_lo = reg(P, "圖4", "2025 每上線GW營收 低", IT["L1_RevPerGW25"]["range"]["低"], "L1_RevPerGW25 區間低"); rgw_hi = reg(P, "圖4", "2025 每上線GW營收 高", IT["L1_RevPerGW25"]["range"]["高"], "L1_RevPerGW25 區間高")
sb = R("圖4", "推論支出計價 ÷ 持有成本", "L1_GapSpendBasis")
assert pay25 > 1 > payspend, "圖4：兩種口徑的回本比不再一個大於 1、一個小於 1，重點句要改"
cards.append(card("c4", "圖 4｜回本判讀（主指標）", "1 GW 一年賺的錢，夠不夠付 1 GW 一年的成本？",
    f"2025 年：OpenAI 營收（實績 ${fmt(rev25abs, 1)}B）除以平均上線 GW（估計值），每上線 GW 營收約 ${fmt(rev25, 1)}B，是<b>模型估計的</b>全部算力持有成本的 <b>{fmt(pay25, 2)} 倍</b>（區間 {fmt(pay_lo, 2)}–{fmt(pay_hi, 2)}），以這個口徑勉強回本。但這個分母是「自己擁有機器」的持有成本，不是 OpenAI 實際付給雲端業者的錢：用報導的實際算力支出（推論 ${fmt(inf25, 1)}B＋訓練約 ${fmt(trn25, 0)}B）當分母，營收只有 <b>{fmt(payspend, 2)} 倍</b>，方向相反。模型推算的 VR200 新機第一年可到 ${fmt(rev1, 1)}B、壽命期年均 ${fmt(revL, 1)}B，壽命期年均是年持有成本 ${fmt(hold, 1)}B 的 {fmt(revL / hold, 1)} 倍。<b>兩者差距很大，是本層最需要追蹤的事</b>：以 2026 年第二季整體來看，模型算出的付費 token 是需求面看到的 {fmt(ledger, 1)} 倍，代表模型的營收推算偏樂觀，或實際利用率遠低於假設。",
    hbar_chart([("2025：每上線 GW 營收（營收實績 ÷ 估計 GW）", rev25), ("2025：每 GW 全部算力持有成本（模型估計）", cost25), ("VR200：每 GW 年持有成本", hold), ("VR200 模型：壽命期年均營收", revL), ("VR200 模型：第一年營收", rev1)],
               "十億美元／GW／年", colors=[C[0], GRAY, GRAY, C[1], C[1]]),
    f"主指標＝每 GW 實際營收 ÷ 每 GW 全成本（全部算力：付費、免費、訓練、研發都算）。2025 的營收是 OpenAI 實績，平均上線 GW 是估計值（因此每 GW 營收的區間是 ${fmt(rgw_lo, 1)}–{fmt(rgw_hi, 1)}B），持有成本是模型估的「自有口徑」經濟持有成本（不含雲端業者的利潤加價；模型估推論支出的計價約為持有成本的 {fmt(sb, 1)} 倍）；實際算力支出取報導的推論支出與訓練支出約值，兩者相加，未含其他算力相關支出；VR200 兩根柱是模型以 P × Q 推算（P＝層級組合有效牌價 × 變現率 m；Q＝圖 3 的付費 token），壽命期年均再乘上價格逐年下跌的係數 L。2025 實績與 VR200 模型的機隊世代不同，不能直接當成同一條時間序列。",
    f"{SN}：L1_RevPerGW25、L1_PayRatio25、L1_HoldEconGW_VR200、L1_RevGW_PQ_VR200、L1_RevGW_PQ_VR200_Life、L1_TokLedger_2026Q2。2025 持有成本＝營收 ÷ 回本比（本頁換算，Derived）。"))

# ---------- 圖5：各層級牌價 ÷ 全成本（VR200）
pr = {t: R("圖5", f"{t} 參考請求有效牌價$/M", f"IF_PriceRef_{t}") for t, _ in TIER}
fcv = {t: fc[t][3] for t, _ in TIER}
ratio = [(lab, pr[t] / fcv[t]) for t, lab in TIER]
for (lab, v) in ratio:
    reg(P, "圖5", f"{lab} 牌價÷全成本（VR200）", v, "IF_PriceRef_* ÷ IF_FullCostDefault_*［VR200｜基準］")
best = max(ratio, key=lambda x: x[1]); worst = min(ratio, key=lambda x: x[1])
cards.append(card("c5", "圖 5｜層級單位經濟", "哪一個價位的模型，賣價相對成本最有餘裕？",
    f"在 VR200 上，{best[0].split('（')[0]} 的有效牌價是全成本的 <b>{fmt(best[1], 1)} 倍</b>，餘裕最大；{worst[0].split('（')[0]} 只有 <b>{fmt(worst[1], 2)} 倍</b>" + ("，低於 1 代表賣一個賠一個" if worst[1] < 1 else "，餘裕最小") + "。這裡的成本是基準利用率（60%）下的成本；實際利用率較低，換成實際值後成本會更高、餘裕會縮小。",
    hbar_chart(ratio, "倍（有效牌價 ÷ 全成本）", ref=(1, "1 倍＝損益兩平")),
    "有效牌價＝表列牌價 ×（1 − 折扣 20%），以參考請求（輸入、快取、輸出的固定組合）加權成每百萬 token 單價；全成本同圖 2（VR200、基準成本、基準利用率）。快照註明 Sol 與 Astra 的牌價已改取新一代模型（GPT-6.2）的價格，成本架構則未同步更新，所以這兩層的倍數含有口徑落差，不完全是毛利判斷。",
    f"{SN}：IF_PriceRef_*、IF_FullCostDefault_*［VR200｜基準］。"))

# ---------- 表1：每 GW 規格與成本（逐世代）
rows = []
for g, G in zip(GS, GENS):
    rows.append([g, fmt(R("表1", f"{g} 機櫃/GW", "IF_RacksPerGW", G), 0), fmt(R("表1", f"{g} GPU/GW（萬顆）", "IF_GPUsPerGW", G, scale=1e-4), 1),
                 fmt(R("表1", f"{g} 機櫃價$M", "IF_RackPrice", G), 1), fmt(R("表1", f"{g} IT資本$B", "IF_CapexIT", G), 1), fmt(R("表1", f"{g} 廠房資本$B", "IF_CapexFacility", G), 1),
                 fmt(R("表1", f"{g} 資本合計$B", "IF_CapexTotal", G), 1),
                 f"{fmt(R('表1', f'{g} 年持有成本$B', 'IF_HoldEcon', G), 1)}（{fmt(R('表1', f'{g} 年持有成本低', 'IF_HoldEcon', G, '低成本'), 1)}–{fmt(R('表1', f'{g} 年持有成本高', 'IF_HoldEcon', G, '高成本'), 1)}）",
                 fmt(R("表1", f"{g} GPU小時成本$", "IF_GPUhrEcon", G), 2)])
capv = T("IF_CapexTotal", VR); caph = T("IF_CapexTotal", GENS[0])
cards.append(card("t1", "表 1｜蓋 1 GW 要多少錢", "每一代晶片蓋 1 GW、養 1 GW 各要多少錢？",
    f"蓋 1 GW VR200 資料中心約 <b>${fmt(capv, 0)}B</b>（H100 約 ${fmt(caph, 0)}B），其中 IT 設備占 {pct(T('IF_CapexIT', VR) / capv)}。每年持有成本（折舊、資金成本、電費、維護）約 ${fmt(T('IF_HoldEcon', VR), 1)}B。成本每代只小幅上升，產出卻大增（圖 1），這是每 token 成本下降的來源。",
    table(["世代", "機櫃數／GW", "GPU（萬顆）／GW", "每櫃價格（百萬美元）", "IT 設備（十億美元）", "廠房（十億美元）", "資本支出合計（十億美元）", "年持有成本（十億美元／年；低–高）", "每 GPU 小時成本（美元）"], rows),
    "1 GW＝IT 關鍵電力。年持有成本用經濟口徑：IT 與廠房的資本回收（含資金成本）＋電費＋維護＋人員＋稅與保險。括號為低成本與高成本情境。",
    f"{SN}：IF_RacksPerGW、IF_GPUsPerGW、IF_RackPrice、IF_CapexIT、IF_CapexFacility、IF_CapexTotal、IF_HoldEcon、IF_GPUhrEcon。"))

# ---------- 表2：漏斗各項與區間
def lohi(name):
    lo = IT.get(name + "_Lo", {}).get("values"); hi = IT.get(name + "_Hi", {}).get("values")
    if lo is None or hi is None:
        return "未給區間"
    reg(P, "表2", name + " 低", lo, name + "_Lo"); reg(P, "表2", name + " 高", hi, name + "_Hi")
    return f"{pct(lo)}–{pct(hi)}"
conf = IT["IFC_Conf"]["values"]; use = IT["IFC_Use"]["values"]
cu = lambda k: f"{conf.get(k, '—')}｜{use.get(k, '—')}"
assert {(conf[k], use[k].split("；")[0]) for k in conf if k in use} == {("A", "基準輸入"), ("B", "情境、相對比較、反轉門檻")}, "表2：A／B 與用途不再一一對應，說明要改"
assert "Assumed" in IT["L1_GapUtil"]["condition"], "表2：實際利用率不再標為 Assumed，說明要改"
rows = [["對外服務占機隊", pct(serve), lohi("IF_ServeShare"), cu("IF_ServeShare"), "其餘算力做訓練與研發；占比上升＝同樣的 GW 賺更多"],
        ["免費占服務", pct(free), lohi("IF_FreeShare"), cu("IF_FreeShare"), "免費用戶占服務算力的比例（支出口徑，不是用戶數占比）；下降＝變現改善"],
        ["實際利用率", pct(util), lohi("IF_UtilActual"), cu("IF_UtilActual"), "實際產出 ÷ 產能（營運口徑，不限付費工作）。這個值是模型假設（Assumed），不是量到的"],
        ["生產環境保留率（VR200）", pct(prod), "未給區間", cu("IF_FleetProdRatio_VR200"), "實際延遲與批次限制下的產出 ÷ 理想產出；保留 " + pct(prod) + "、折掉 " + pct(1 - prod)],
        ["四項連乘", pct(paidq / cap, 1), "—", "—", "1 GW 理論產能中成為付費 token 的比例"]]
cards.append(card("t2", "表 2｜四道折扣", "圖 3 的四個比例各是多少、在模型裡怎麼用、往哪邊動是好事？",
    f"四項連乘只剩 <b>{pct(paidq / cap, 1)}</b>。這四項在快照中只有實際利用率附了區間：利用率從 {pct(util)} 升到區間上緣，營收等比例增加。<b>但實際利用率 {pct(util)} 本身是模型假設（Assumed）</b>，區間很寬，是四項裡最需要實測數字的一項。",
    table(["項目", "基準值", "區間（低–高）", "模型標記｜用途（不代表證據強度）", "怎麼讀"], rows),
    "基準值是 Tokenomics 第 0 層的參考值（以 OpenAI 2025 年的公開與報導數字為錨），個股模型會用各家自己的數字覆寫。「模型標記」欄的 A／B 在快照中對應的是用途（A＝基準輸入，B＝情境、相對比較、反轉門檻），不是來源品質或證據強度：例如實際利用率標 A，但它是假設值（Assumed）。對外服務占比是由 OpenAI 2025 年推論與訓練的支出比推估（快照標為 Assumed）。",
    f"{SN}：IF_ServeShare、IF_FreeShare、IF_UtilActual（含 _Lo／_Hi）、IF_FleetProdRatio_VR200、IFC_Conf、IFC_Use。"))

# ---------- 表3：四層級
rows = []
for t, lab in TIER:
    rows.append([lab, fmt(R("表3", f"{t} 輸入牌價", f"IF_PriceFresh_{t}"), 2), fmt(R("表3", f"{t} 輸出牌價", f"IF_PriceOut_{t}"), 2), fmt(pr[t], 3),
                 fmt(fcv[t], 3), fmt(pr[t] / fcv[t], 1), pct(R("表3", f"{t} 付費占比", f"IF_MixPaid_{t}")),
                 fmt(R("表3", f"{t} VR200每GW產出（兆）", f"IF_TokGW_{t}", VR, scale=1e-6), 0)])
pxmix = R("表3", "付費組合有效牌價 2026", "IF_PxEffMix"); px25 = R("表3", "付費組合有效牌價 2025", "IF_PxEffMix25")
cards.append(card("t3", "表 3｜四個價位的模型", "四個層級各賣多少、成本多少、占付費用量多少？",
    f"付費 token 依層級組合加權的有效牌價是每百萬 token <b>${fmt(pxmix, 2)}</b>（2025 年度為 ${fmt(px25, 2)}）。便宜的 Luna 占付費 token 四成，但每 GW 能產出的 token 也最多，所以各層級的每 GW 營收差距比單價差距小。",
    table(["層級", "新輸入（折扣後，美元／百萬 token）", "輸出（折扣後，美元／百萬 token）", "參考請求有效牌價（美元／百萬 token）", "VR200 全成本（美元／百萬 token）", "牌價 ÷ 成本（倍）", "占付費 token", "VR200 每 GW 年產出（兆 token，滿載）"], rows),
    "有效牌價已扣 20% 預設折扣。層級名稱是 OpenAI 現行四個價位的代號；其他模型商只用來比較前緣價格，不另建層級。",
    f"{SN}：IF_PriceFresh_*、IF_PriceOut_*、IF_PriceRef_*、IF_FullCostDefault_*［VR200］、IF_MixPaid_*、IF_TokGW_*［VR200］、IF_PxEffMix、IF_PxEffMix25。"))

# ---------- 表4：回本的診斷數字
m = R("表4", "收入面 m（2026Q2 年化）", "L1_M"); L = R("表4", "L 折現版", "L1_LTotalDisc"); Lf = R("表4", "機隊折現 L", "L1_LTotalFleetVDisc")
Lreq = R("表4", "回本所需 L（全部算力）", "L1_LReqFleet_Full"); pbe = R("表4", "回本所需實收單價", "L1_PriceReqBE")
thr = R("表4", "世代回本餘裕持平所需年價格變化", "L1_GenPxThr_Pay_VR200")
gaps = [("每則提示 token 數", "L1_GapPrompt"), ("推論支出計價含利潤", "L1_GapSpendBasis"), ("請求形狀", "L1_GapISL"), ("利用率", "L1_GapUtil"), ("未解釋", "L1_GapUnexplained")]
rows = [["2025 回本比（營收 ÷ 全部算力持有成本）", fmt(pay25, 2) + " 倍", "大於 1 才回本；看逐年趨勢，不看單年"],
        ["變現率 m（2026 Q2 年化）", fmt(m, 2), "實收單價 ÷ 有效牌價；大於 1 代表實收高於牌價；快照的文字註記顯示消費訂閱的 m 遠高於 1、API 低於 1"],
        ["壽命期價格係數 L（新世代）", fmt(L, 2), "價格逐年下跌下，壽命期年均營收占第一年的比例"],
        ["回本所需 L（2025 機隊）", fmt(Lreq, 2) + f"（模型估計 {fmt(Lf, 2)}）", "估計的 L 低於所需＝以整個壽命期看，價格跌得比回本容許的快；L 是模型估計不是實績，區間很寬"],
        ["回本所需實收單價", f"${fmt(pbe, 2)}／百萬 token", "2025 機隊口徑下，每百萬付費 token 實收要高於此才回本。這是 2025 年機隊的單價口徑，不能直接和本頁其他處的 2026 年牌價比"],
        ["VR200 回本餘裕持平容許的年降價", pct(thr), "GB300→VR200 的產出增幅，能吸收的每年降價幅度"]]
for nm, k in gaps:
    rows.append([f"模型對實際的落差分解：{nm}", fmt(R("表4", f"落差分解 {nm}", k), 2) + " 倍", "模型推算的服務量與公司實際支出對不上的原因之一" if "未解釋" not in nm else "扣掉上面各項後仍找不到原因的部分"])
cards.append(card("t4", "表 4｜回本的診斷數字", "除了主指標，還有哪些數字說明「為什麼回本或不回本」？",
    f"2025 機隊要回本，壽命期價格係數 L 需達 <b>{fmt(Lreq, 2)}</b>，實際估計為 {fmt(Lf, 2)}，略低於所需。模型與實際的落差分解中，仍有 <b>{fmt(T('L1_GapUnexplained'), 1)} 倍</b>找不到原因，這是模型目前最大的已知缺口。",
    table(["指標", "數值", "怎麼讀"], rows, num_from=1),
    "m 與 L 是診斷項：主指標是圖 4 的每 GW 營收 ÷ 每 GW 全成本。落差分解把「公司實際推論支出換算的服務 GW」與「模型由 token 需求推算的服務 GW」之間的倍數差，拆成四個可解釋的口徑差與一個未解釋項。",
    f"{SN}：L1_PayRatio25、L1_M、L1_LTotalDisc、L1_LTotalFleetVDisc、L1_LReqFleet_Full、L1_PriceReqBE、L1_GenPxThr_Pay_VR200、L1_Gap*。"))

# ---------- 表5：非 NVIDIA 晶片
NV = [("AMD MI455X", "AMD"), ("Google TPU v7", "TPU"), ("AWS Trainium3", "Trn"), ("OpenAI／Broadcom 客製", "OAI"), ("Microsoft Maia 200", "Maia"), ("Cerebras WSE-3", "CS"), ("華為昇騰 910C", "Ascend")]
rows = []
for lab, k in NV:
    o = [R("表5", f"{lab} 產出比 {x}", f"IF_NonNV_Out_{k}", i=j) for j, x in enumerate(["低", "基準", "高"])]
    h = [R("表5", f"{lab} 持有成本比 {x}", f"IF_NonNV_Hold_{k}", i=j) for j, x in enumerate(["低", "基準", "高"])]
    e = o[1] / h[1]
    reg(P, "表5", f"{lab} 每元產出比（基準）", e, "產出比基準 ÷ 持有成本比基準")
    rows.append([lab, f"{fmt(o[1], 2)}（{fmt(o[0], 2)}–{fmt(o[2], 2)}）", f"{fmt(h[1], 2)}（{fmt(h[0], 2)}–{fmt(h[2], 2)}）", fmt(e, 2), tag("Assumed")])
bestn = max(rows, key=lambda r: float(r[3]))
cards.append(card("t5", "表 5｜NVIDIA 以外的晶片", "同樣 1 GW，其他晶片的產出與成本相對 VR200 是多少？",
    (f"以基準值看，只有 {'、'.join(r[0] for r in rows if float(r[3]) > 1)} 的「每一元成本的產出」高過 VR200（最高 {bestn[0]} <b>{bestn[3]}</b>，VR200＝1），其餘 {sum(float(r[3]) <= 1 for r in rows)} 種都低於 1" if float(bestn[3]) > 1 else f"以基準值看，沒有一種非 NVIDIA 晶片的「每一元成本的產出」高過 VR200（最高是 {bestn[0]} 的 <b>{bestn[3]}</b>，VR200＝1）") + "。但區間都很寬、全部是假設值：這張表目前只能說方向，不能當結論。",
    table(["晶片", "每 GW 產出 ÷ VR200（低–高）", "每 GW 持有成本 ÷ VR200（低–高）", "每元產出 ÷ VR200（基準）", "來源性質"], rows),
    "同層級、同延遲要求下，每 GW 產出與每 GW 持有成本相對 VR200 的比例。這些比例目前仍是假設或由每 kW 設備價推導；之後應改為各晶片各自由下而上計算，才能當結論。",
    f"{SN}：IF_NonNV_Out_*、IF_NonNV_Hold_*（三格依序為低、基準、高）。"))

lead = [f"<b>物理面持續進步</b>：同樣 1 GW，VR200 的 token 產出是 H100 的 {fmt(mult, 1)} 倍，每 token 成本降 {pct(drop)}；最大的一跳已經發生在 H100→GB200，之後每代的倍數小得多。",
        f"<b>錢的面勉強打平</b>：2025 年單年每上線 GW 營收是模型估計的全部算力持有成本（自有口徑，不含雲端業者加價）的 {fmt(pay25, 2)} 倍（區間 {fmt(pay_lo, 2)}–{fmt(pay_hi, 2)}）；若改用報導的實際算力支出當分母只有 {fmt(payspend, 2)} 倍，方向相反。把壽命期內的降價算進去（估計 L {fmt(Lf, 2)}，回本需要 {fmt(Lreq, 2)}），依模型估計整個壽命期略低於回本；但估計 L 的區間是 {fmt(T('L1_LTotalFleetVDisc_Lo'), 2)}–{fmt(T('L1_LTotalFleetVDisc_Hi'), 2)}，橫跨回本線，還不能下定論。理論產能只有 {pct(paidq / cap, 1)} 變成付費 token，利用率與免費占比是關鍵。",
        f"<b>最該追蹤</b>：模型推算的新機營收遠高於實績（2026 年第二季，模型的付費 token 是需求面看到的 {fmt(ledger, 1)} 倍），之後每季要看實際每 GW 營收有沒有往模型靠近。"]
tiles = [("VR200 蓋 1 GW", f"${fmt(capv, 0)}B", "", "資本支出合計"), ("VR200 養 1 GW", f"${fmt(hold, 1)}B", "／年", "經濟持有成本"),
         ("2025 回本比", fmt(pay25, 2), "倍", "營收 ÷ 模型估計的算力持有成本"), ("理論產能變現比例", pct(paidq / cap, 1), "", "VR200，圖 3")]
navs = [("c1", "圖1 產出"), ("c2", "圖2 單位成本"), ("c3", "圖3 漏斗"), ("c4", "圖4 回本"), ("c5", "圖5 層級"), ("t1", "表1 每GW成本"), ("t2", "表2 四道折扣"), ("t3", "表3 四層級"), ("t4", "表4 診斷"), ("t5", "表5 其他晶片")]
foot = f"資料：Tokenomics {VER}（名稱快照擷取日 {D['source']['extractedAt']}）。本頁所有數字由程式自快照讀出或換算，未手寫。只呈現模型基準值與輸入區間，不含個股情境。"
order = ["c1", "c2", "c3", "c4", "c5", "t1", "t2", "t3", "t4", "t5"]
cards.sort(key=lambda s: order.index(s.split('id="')[1].split('"')[0]))
out = page("Tokenomics｜一 GW 算力的產出、成本與營收", "第 0 層：物理與單位經濟。讀法：先看 5 張圖，再看 5 張表；每張下方可展開看算法與來源。", lead, tiles, cards, foot, navs, meta_line(P, [("Tokenomics", D["source"]["file"])]))
open(sys.argv[1], "w").write(out)
write_ledger(sys.argv[2])
print("ok", len(LEDGER))
