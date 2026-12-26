"""Wattonomics 閱讀頁：全市場要蓋多少 GW、誰在蓋、錢夠不夠。
資料：company-models wattonomics/data/wattonomics_snapshot_v0.5.2.json（模型計算後匯出的快照）。"""
import os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # repo 根目錄
import csv, json, sys
import openpyxl
from lib import *

P = "Wattonomics"
SRC = os.path.join(ROOT, "wattonomics/data/wattonomics_snapshot_v0.5.2.json")
D = json.load(open(SRC))
N = D["names"]
VER = D["source"]["version"]
SN = f"Wattonomics {VER} 快照"
YA = list(range(2024, 2031))   # 只畫到 2030 年：2031 年以後沒有證據，只是假設成長率收斂
YG = list(range(2024, 2031))


def R(fig, label, name):
    v = N.get(name)
    if v in ("", None):
        return None
    return reg(P, fig, label, v, name)


def S(fig, label, pat, years):
    return [R(fig, f"{label} {y}", pat[:-1] + str(y)) for y in years]


PL = [("msft", "Microsoft"), ("googl", "Alphabet"), ("amzn", "Amazon"), ("meta", "Meta"), ("orcl", "Oracle"), ("crwv", "CoreWeave"),
      ("nbis", "Nebius"), ("wyfi", "WhiteFiber"), ("xai", "SpaceX／xAI"), ("oai", "OpenAI"), ("ant", "Anthropic")]
ORCL_UNAP = ("cp_orcl_pw_p27", "cp_orcl_pw", "cp_orcl_jup_p27", "cp_orcl_jup")   # 威斯康辛 Port Washington、新墨西哥 Doña Ana（未獲最終核准）
REST = [("cn", "中國業者"), ("neo", "其他新雲"), ("sov", "主權 AI"), ("oth", "其他（企業、學研）")]
cards = []

# ---------- Oracle 兩種算法的差額（wattonomics/tools/oracle_gap.py 產生）
with open(os.path.join(ROOT, f"wattonomics/data/oracle_gap_{VER}.csv"), encoding="utf-8", newline="") as _f:
    OG = {r["key"]: {"label": r["label_zh"]} | {k: float(r[k]) for k in ("base", "low", "high") if r[k]} for r in csv.DictReader(_f)}
assert abs(OG["own"]["base"] - (N["WIF_PlayerGW_YE_orcl_2028"] - N["WIF_PlayerGW_YE_orcl_2025"])) < 1e-3, "oracle_gap 檔與快照不是同一版，請重跑 oracle_gap.py"
for _k, _d in OG.items():
    for _c in ("base", "low", "high"):
        if _c in _d: reg(P, "表5", f"Oracle 差額拆解：{_d['label']}（{_c}）", _d[_c], f"oracle_gap_{VER}.csv：{_k}／{_c}")

# ---------- 敏感度（wattonomics/tools/gw_sensitivity.py 產生）
SENS = {}
with open(os.path.join(ROOT, f"wattonomics/data/gw_sensitivity_{VER}.csv"), encoding="utf-8", newline="") as _f:
    for _r in csv.DictReader(_f):
        SENS[(_r["case"], _r["name"])] = {int(k): float(v) for k, v in _r.items() if k.isdigit()} | {"label": _r["label_zh"]}
for _y in YA[1:]:
    assert abs(SENS[("base", "WIF_MktGW_Add")][_y] - N[f"WIF_MktGW_Add_{_y}"]) < 1e-4, "敏感度檔與快照不是同一版，請重跑 gw_sensitivity.py"


def SN_(fig, case, y, name="WIF_MktGW_Add"):
    d = SENS[(case, name)]
    return reg(P, fig, f"敏感度 {d['label']} {name} {y}", d[y], f"gw_sensitivity_{VER}.csv：{case}／{name}／{y}")


# ---------- 圖1 年底上線 GW
ye = S("圖1", "年底上線GW（毛額）", "WIF_MktGW_YE_Y", YA)
yex = [R("圖1", f"年底上線GW 不含中國 {y}", f"WIF_MktGW_YEExCN_{y}") for y in YA]
yecn = [reg(P, "圖1", f"中國 年底GW {y}", a - b, f"WIF_MktGW_YE_{y} − WIF_MktGW_YEExCN_{y}") for y, a, b in zip(YA, ye, yex)]
net = S("圖1", "年底在役GW（扣汰換）", "WIF_MktGW_YENet_Y", YA)
i28, i30 = YA.index(2028), YA.index(2030)
cost = {(c, y): SN_("圖1", c, y, "WIF_MktGW_YE") for c in ("cost_lo", "cost_hi") for y in (2028, 2030)}
assert cost[("cost_lo", 2030)] > ye[i30] > cost[("cost_hi", 2030)], "圖1：每 GW 成本低、高值的方向變了"
YS = [str(y) for y in YA]
cards.append(card("c1", "圖 1｜市場規模", "全球 AI 資料中心到每年年底會有多少 GW？",
    f"累計上線量從 2025 年底 <b>{fmt(ye[1], 1)} GW</b> 增加到 2028 年底約 <b>{fmt(ye[i28], 0)} GW（{fmt(cost[('cost_hi', 2028)], 0)}–{fmt(cost[('cost_lo', 2028)], 0)}）</b>、2030 年底約 {fmt(ye[i30], 0)} GW（{fmt(cost[('cost_hi', 2030)], 0)}–{fmt(cost[('cost_lo', 2030)], 0)}）。扣掉壽命到期的設備，2030 年底還在運轉的約 {fmt(net[i30], 0)} GW。中國占 2028 年底的 {pct(yecn[i28] / ye[i28])}，2026 年起新增的多為國產晶片，大多不會變成 NVIDIA 等供應鏈的訂單。括號是每 GW 成本取高值或低值的結果，<b>在表 2 測過的假設裡，這一項對累計量影響最大</b>。",
    bar_chart(YS, [{"name": "中國以外", "y": yex}, {"name": "中國（單一來源推估）", "y": yecn, "color": "#c9d3df"}], "年底 IT GW", stacked=True, line={"name": "扣汰換後在役", "y": net, "color": C[1]}, split=2),
    "GW＝IT 關鍵電力（設施電力約為 1.2 倍）。柱子是歷年上線的累計毛額，未扣汰換；折線扣掉到期設備（設備壽命是模型假設）。2026 年起的算法：Microsoft、Alphabet、Amazon、Meta、Nebius、SpaceX／xAI 用各自個股模型的 AI 資本支出除以每 GW 成本；Oracle、CoreWeave 用個股模型的已連網容量（2026 年底起都是預估；最後的實績是 Oracle 2026 年 8 月、CoreWeave 2026 年 9 月）；中國 2025、2026 年是參考 Rystad 總容量與 AI 占比後由本模型取值（2025 年為假設；2026 年低於直接相乘的結果），2027 年起按 Rystad 的 2030 年下限推估，中間年是內插（假設）；OpenAI 自建用站點清單；Anthropic 直接向 Broadcom 取得的 TPU 用 Broadcom 的說法扣掉已列站點（估計，見表 5）；其他新雲用站點清單加假設值；主權 AI 幾乎全是假設值；「其他（企業、學研）」假設隨市場成長。2029、2030 年再扣政治與融資折減（見圖 2）。本頁只到 2030 年，因為之後沒有證據。",
    f"{SN}：WIF_MktGW_YE_&lt;年&gt;、WIF_MktGW_YEExCN_&lt;年&gt;、WIF_MktGW_YENet_&lt;年&gt;；敏感度 gw_sensitivity_{VER}.csv。"))

# ---------- 圖2 年新增 GW：中國以外有證據／沒有證據／中國
add = S("圖2", "年新增GW", "WIF_MktGW_Add_Y", YA)
y2 = list(range(2026, 2031)); Y2 = [str(y) for y in y2]
a2 = [add[YA.index(y)] for y in y2]
ax = [R("圖2", f"年新增GW 不含中國 {y}", f"WIF_MktGW_AddExCN_{y}") for y in y2]
acn = [reg(P, "圖2", f"中國 年新增GW {y}", a - b, f"WIF_MktGW_Add_{y} − WIF_MktGW_AddExCN_{y}") for y, a, b in zip(y2, a2, ax)]
ev = {y: R("圖2", f"證據比例 {y}", f"WIF_Evidence_{y}") for y in y2}
evx = {y: R("圖2", f"證據比例（不含中國） {y}", f"WIF_Evidence_ExCN_{y}") for y in y2}
evp = [R("圖2", f"有證據支撐的新增GW（中國以外） {y}", f"WIF_Evidence_Num_{y}") for y in y2]
est = [reg(P, "圖2", f"尚無證據的新增GW（中國以外） {y}", a - e, f"WIF_MktGW_AddExCN_{y} − WIF_Evidence_Num_{y}") for a, e, y in zip(ax, evp, y2)]
evs26 = reg(P, "圖2", "只計具名站點的證據比例（不含中國） 2026", N["WIF_Evidence_Lo_2026"] * evx[2026] / ev[2026], "WIF_Evidence_Lo_2026 × WIF_Evidence_ExCN_2026 ÷ WIF_Evidence_2026（換成不含中國的分母）")
unc = R("圖2", "未涵蓋買方（分母另加） 2027", "WIF_Evidence_Uncov_2027")
nop = {y: R("圖2", f"完全不扣折減的年新增GW {y}", f"WIF_MktGW_AddNoPol_{y}") for y in (2029, 2030)}
old = {y: R("圖2", f"四大雲端 2030 年也扣 5% 的年新增GW {y}", f"WIF_MktGW_AddPolOld_{y}") for y in (2029, 2030)}
plo = {y: R("圖2", f"年新增GW 折減取高值 {y}", f"WIF_MktGW_AddPolLo_{y}") for y in (2029, 2030)}
orc = {y: reg(P, "圖2", f"Oracle 年新增GW {y}", N[f"WIF_PlayerGW_YE_orcl_{y}"] - N[f"WIF_PlayerGW_YE_orcl_{y - 1}"], f"WIF_PlayerGW_YE_orcl_{y} − 前一年") for y in (2028, 2029)}
_ROW = {r.get("id"): r for r in D["rows"] if r.get("id")}
pol = {k: reg(P, "圖2", f"折減比例 {k}", _ROW[k]["values"][1], f"In 列 {k}（基準；Assumed）") for k in ("pol_h_2029", "pol_h_2030", "pol_c_2029", "pol_c_2030")}
assert _ROW["pol_on"]["values"][1] == 1 and pol["pol_h_2030"] == 0, "圖2：折減的設定變了，說明要改"
tpu28 = R("圖2", "Anthropic 直接採購 TPU 年新增GW 2028", "WIF_AntDirectTPU_Add_2028")
_bs = json.load(open(os.path.join(ROOT, "siliconomics/data/baseline_status.json")))["years"]
conv27 = reg(P, "圖2", "Siliconomics 頁引用的機房側 GW 2027（換算後）", _bs["2027"]["converted"], "siliconomics/data/baseline_status.json years.2027.converted")
assert a2[2] == max(a2) and a2[3] < a2[2] and nop[2029] < a2[2] and nop[2030] < a2[2], "圖2：2028 年不再是模型路徑的最高年，重點句要改"
alt29 = reg(P, "圖2", "2029 年新增GW：不扣折減且 Oracle 維持 2028 年步調", nop[2029] + (orc[2028] - orc[2029] / (1 - pol["pol_c_2029"])), "WIF_MktGW_AddNoPol_2029 ＋（Oracle 2028 新增 − Oracle 2029 折減前新增）")
up29 = reg(P, "圖2", "2029 年新增GW：再加四大雲端資本支出高 10%", SENS[("up_nopol", "WIF_MktGW_Add")][2029] + alt29 - nop[2029], f"gw_sensitivity_{VER}.csv：up_nopol／2029 ＋ Oracle 維持 2028 年步調的差額")
assert 0 < up29 - SENS[("up_nopol", "WIF_MktGW_Add")][2028] < 0.5, "圖2：三個假設一起放寬後不再是略高於 2028 年，重點句要改"
assert abs(alt29 / a2[2] - 1) < 0.03, "圖2：兩個假設都拿掉後不再與 2028 年相當，重點句要改"
cards.append(card("c2", "圖 2｜成長速度與可信度", "每年新增多少 GW？其中多少有證據？",
    f"年新增從 2026 年 {fmt(a2[0], 1)} GW 增加到 2028 年 <b>{fmt(a2[2], 1)} GW</b>，2029、2030 年是 {fmt(a2[3], 1)}、{fmt(a2[4], 1)} GW。<b>2028 年以後是增是減，現在無法確定</b>：2029 年的下降主要來自兩個假設，一是模型扣掉的政治與融資折減（不扣是 {fmt(nop[2029], 1)} GW），二是 Oracle 只算已簽約站點，新增由 {fmt(orc[2028], 1)} 降到 {fmt(orc[2029], 1)} GW。不扣折減、Oracle 又能簽到新站點維持 2028 年的步調，2029 年是 {fmt(alt29, 1)} GW，與 2028 年幾乎一樣；四大雲端再多花 10%，就是 {fmt(up29, 1)} GW，略高於 2028 年。中國以外的新增量，有證據的比例 2026 年 {pct(evx[2026])}（只計具名站點是 {pct(evs26)}）、2027 年 {pct(evx[2027])}、2028 年 {pct(evx[2028])}，<b>2029 年以後只剩約 {pct(evx[2029])}</b>。",
    bar_chart(Y2, [{"name": "有證據", "y": evp}, {"name": "推估（無證據）", "y": est, "color": "#a9c4e6"}, {"name": "中國（第三方推估）", "y": acn, "color": "#c9d3df"}], "年新增 IT GW", stacked=True),
    f"年新增是毛額，未扣汰換。有證據＝有具名站點，或已公布的資本支出實績支撐（模型估計）；媒體報導已發不可抗力通知的 Oracle Project Jupiter（Oracle 稱仍如期）、CoreWeave 沒有具名園區的合約量，以及站點量超出該公司路徑的部分都不算。Siliconomics 頁引用的 2027 年 {fmt(conv27, 1)} GW，就是這裡中國以外的 {fmt(ax[1], 1)} GW 換成部署時點與成本等值後的數字，不是另一套估計（2026 年也是同樣換算）。比例的分母另含模型估計的未涵蓋買方，2027 年起每年約 {fmt(unc, 1)} GW，所以比例比圖上柱子的占比略低。中國沒有逐站點證據，單獨畫。折減是模型假設：方向的依據是美國各州審查趨嚴與新雲融資成本上升，幅度沒有實證。目前四大雲端 2029 年扣 {pct(pol['pol_h_2029'])}、2030 年不扣，靠融資的買方兩年各扣 {pct(pol['pol_c_2029'])}。2029 年另有一小部分下降，是因為 Anthropic 直接採購的 TPU 只算到 2028 年（少 {fmt(tpu28, 1)} GW），之後沒有查到新合約。三種做法的年新增：全部不扣 {fmt(nop[2029], 1)}／{fmt(nop[2030], 1)} GW；目前做法 {fmt(a2[3], 1)}／{fmt(a2[4], 1)} GW；四大雲端 2030 年也扣 5%，是 {fmt(old[2029], 1)}／{fmt(old[2030], 1)} GW。四大雲端 2030 年不扣，是因為由資本支出推得的新增本來就在放緩，再扣等於對同一個放緩扣兩次；這是預設，可以切回。",
    f"{SN}：WIF_MktGW_Add_&lt;年&gt;、WIF_MktGW_AddExCN_&lt;年&gt;、WIF_Evidence_ExCN_&lt;年&gt;、WIF_MktGW_AddNoPol_&lt;年&gt;、WIF_MktGW_AddPolOld_&lt;年&gt;。"))

# ---------- 圖3 錢夠不夠
need_ai = S("圖3", "11家AI資料中心資本支出", "WIF_Gap_NeedOwn_A_D0_Y", YG)
need_non = S("圖3", "11家非AI資本支出", "WIF_Gap_NonAI_Y", YG)
need = S("圖3", "需要合計", "WIF_Gap_Need_A_D0_Y", YG)
ocf = S("圖3", "營業現金流", "WIF_Gap_OCF_Y", YG)
short = S("圖3", "當年尚需新融資", "WIF_Gap_Short_A_D0_Y", YG)
for a, b, c in zip(need_ai, need_non, need):
    assert abs(a + b - c) < 0.01
tpuusd = {y: reg(P, "圖3", f"Anthropic 直接採購 TPU 的建置金額 {y}（十億美元，按市場平均成本）", SENS[("base", "WIF_Spend_total")][y] - SENS[("atpu_off", "WIF_Spend_total")][y], f"gw_sensitivity_{VER}.csv：WIF_Spend_total base − atpu_off／{y}") for y in (2027, 2028)}
sy = [y for y, s in zip(YG, short) if s > 0]
gp = {(k, y): N[f"WIF_Gap_Player_{k}_{y}_Gap"] for k, _ in PL for y in y2}
BIG = ("msft", "googl", "amzn", "meta", "orcl", "xai"); EXT = ("oai", "ant", "crwv", "nbis", "wyfi")
pbig = [reg(P, "圖3", f"缺錢的公司加總（大型雲端、Oracle、SpaceX） {y}", sum(max(gp[(k, y)], 0) for k in BIG), f"{'、'.join(BIG)} 的 WIF_Gap_Player_*_{y}_Gap 正值加總") for y in y2]
pext = [reg(P, "圖3", f"缺錢的公司加總（模型商與新雲） {y}", sum(max(gp[(k, y)], 0) for k in EXT), f"{'、'.join(EXT)} 的 WIF_Gap_Player_*_{y}_Gap 正值加總") for y in y2]
pos = [reg(P, "圖3", f"缺錢的公司加總 {y}", a + b, "上兩列相加") for y, a, b in zip(y2, pbig, pext)]
assert sy == [2026, 2027, 2028] and min(pos[3:]) > 100 and pext[4] > pext[0] and pbig[3] < 1 and pbig[4] < 1, "圖3：缺口的年份或結構變了，重點句要改"
oai30 = gp[("oai", 2030)]
flat = {y: reg(P, "圖3", f"大型雲端等缺口：資本支出停在 2028 年水準 {y}", sum(max(gp[(k, 2028)] + N[f"WIF_Gap_Player_{k}_2028_OCF"] - N[f"WIF_Gap_Player_{k}_{y}_OCF"], 0) for k in BIG), f"各家 max(0, 2028 年 Gap＋OCF − {y} 年 OCF) 加總") for y in (2029, 2030)}
assert max(flat.values()) < 40, "圖3：資本支出不降時大型雲端等的缺口變大，前提要改寫"
xo = [R("圖3", f"SpaceX 營業現金流 {y}", f"WIF_Gap_Player_xai_{y}_OCF") for y in (2026, 2027)]
reg(P, "圖3", "OpenAI 2030 缺口", oai30, "WIF_Gap_Player_oai_2030_Gap")
cards.append(card("c3", "圖 3｜錢夠不夠（主指標）", "缺錢的公司，每年一共缺多少？",
    f"缺錢的公司加總，2027 年最多，<b>${fmt(pos[1], 0)}B</b>；2029 年起大型雲端、Oracle、SpaceX 的現金流追上支出，<b>但模型商與新雲 2029、2030 年每年仍缺 ${fmt(pext[3], 0)}B、${fmt(pext[4], 0)}B，其中 OpenAI 一家 2030 年就占 ${fmt(oai30, 0)}B</b>。前提是營業現金流照各公司模型成長：就算資本支出停在 2028 年的水準不降，大型雲端等 2029、2030 年也只缺 ${fmt(flat[2029], 0)}B、${fmt(flat[2030], 0)}B（幾乎都是 SpaceX），但現金流成長落空就會重新缺錢。把 11 家當成一間公司會得到「2029 年起錢夠了」，但 Microsoft 多出來的現金不會自動借給 OpenAI。",
    bar_chart(Y2, [{"name": "模型商與新雲", "y": pext, "color": C[1]}, {"name": "大型雲端等", "y": pbig, "color": "#a9c4e6"}], "十億美元／年（只加總缺錢的公司）", stacked=True),
    f"缺口＝AI 與非 AI 資本支出 − 營業現金流，未扣買回與股利，也未扣融資租賃來源。模型商與新雲＝OpenAI、Anthropic、CoreWeave、Nebius、WhiteFiber；大型雲端等＝Microsoft、Alphabet、Amazon、Meta、Oracle、SpaceX／xAI。2027 年以後是各家個股模型的預估，其中最弱的假設是 OpenAI、Anthropic 的營收成長，以及 SpaceX 營業現金流由 2026 年 ${fmt(xo[0], 0)}B 跳到 2027 年 ${fmt(xo[1], 0)}B。OpenAI 付的算力費也是 Oracle、CoreWeave 等公司的收入，OpenAI 若籌不到錢，其他家的缺口也會變大。11 家合併計算（表 3）是 {sy[0]}–{sy[-1]} 年不夠付。Oracle 只算它自己出的錢，客戶自備的硬體不在內；它的 FY2028 資本支出已補上個股模型原先漏記的設備款約 ${fmt(OG["fix_usd"]["base"], 0)}B，這是推估，依公司已買、還沒連網的設備有多少，可能在 ${fmt(max(OG["fix_usd"]["low"], 0), 0)}B 到 ${fmt(OG["fix_usd"]["high"], 0)}B 之間；Oracle 2027 年的缺口因此約 ${fmt(OG["gap27"]["low"], 0)}–{fmt(OG["gap27"]["high"], 0)}B（按比例粗估，基準 ${fmt(OG["gap27"]["base"], 0)}B）。Oracle 2028 年起有餘，主因是模型只算已簽約的站點，資本支出大減；若再簽新站點，就要重新借錢。Anthropic 直接採購的 TPU 由另設公司出資，2027、2028 年約 ${fmt(tpuusd[2027], 0)}B、${fmt(tpuusd[2028], 0)}B（按市場平均成本，TPU 實際較便宜），也不在這裡的缺口內。注意：這裡的資本支出沒有扣圖 2 的折減；折減前的全市場 GW 比折減後 2029 年高 {pct(nop[2029] / a2[3] - 1)}、2030 年高 {pct(nop[2030] / a2[4] - 1)}，資本支出偏高的幅度也大致如此。中國與其他業者不在內。",
    f"{SN}：WIF_Gap_Player_&lt;玩家&gt;_&lt;年&gt;_Gap（只加正值）。"))

# ---------- 圖4 誰缺錢（2027）
gap27 = [(lab, R("圖4", f"{lab} 2027缺口", f"WIF_Gap_Player_{k}_2027_Gap")) for k, lab in PL]
gs = sorted(gap27, key=lambda x: -x[1])
tot27 = sum(v for _, v in gap27)
gd = dict(gap27)
gocf = {lab: reg(P, "圖4", f"{lab} 2027 缺口÷營業現金流", gd[lab] / N[f"WIF_Gap_Player_{k}_2027_OCF"], f"WIF_Gap_Player_{k}_2027_Gap ÷ WIF_Gap_Player_{k}_2027_OCF")
        for k, lab in PL if N[f"WIF_Gap_Player_{k}_2027_OCF"] > 0 and gd[lab] > 0}
B3 = [l for l in ("Alphabet", "Amazon", "Meta")]
b3 = [gd[l] for l in B3]; b3r = [gocf[l] for l in B3]
pos27 = reg(P, "圖4", "2027 正缺口合計", sum(v for v in gd.values() if v > 0), "11 家 WIF_Gap_Player_*_2027_Gap 中正值加總")
fl27 = R("圖4", "融資租賃來源 2027", "WIF_Gap_FinLeaseSrc_2027")
assert abs(tot27 - fl27 - short[3]) < 3, (tot27, fl27, short[3])
oai_cx = R("圖4", "OpenAI 2027 自有資本支出（模型假設，已含在自由現金流與缺口內）", "WIF_Gap_Player_oai_2027_CapexAIModel")
oai_pre = reg(P, "圖4", "OpenAI 2027 扣自有資本支出前的營業現金流", N["WIF_Gap_Player_oai_2027_OCF"] + oai_cx, "WIF_Gap_Player_oai_2027_OCF ＋ WIF_Gap_Player_oai_2027_CapexAIModel")
assert N["WIF_Gap_Player_oai_2027_CapexAI"] == 0 and abs(gd["OpenAI"] + N["WIF_Gap_Player_oai_2027_OCF"]) < 1e-6, "圖4：OpenAI 缺口不再等於負的自由現金流，說明要改"
xflat = reg(P, "圖4", "SpaceX 2027 缺口：營業現金流停在 2026 年水準", gd["SpaceX／xAI"] + xo[1] - xo[0], "WIF_Gap_Player_xai_2027_Gap ＋ 2027 OCF − 2026 OCF")
assert xflat > gd["OpenAI"], "圖4：SpaceX 現金流不成長時不再超過 OpenAI，重點句要改"
assert gs[0][0] == "OpenAI" and gd["Microsoft"] < 0 and max(b3r) < 0.30 and gocf["CoreWeave"] > 1 and gocf["Nebius"] > 1, "圖4：缺口結構變了，重點句要改"
cards.append(card("c4", "圖 4｜缺口在誰身上", "2027 年的資金缺口，集中在哪幾家？",
    f"依各公司模型，缺口最大的是 <b>OpenAI（${fmt(gs[0][1], 0)}B）</b>，占全部正缺口的 {pct(gs[0][1] / pos27)}，而且沒有正的營業現金流可以抵。Alphabet、Amazon、Meta 也缺 ${fmt(min(b3), 0)}–{fmt(max(b3), 0)}B，但只相當於各自營業現金流的 {pct(min(b3r))}–{pct(max(b3r))}；Oracle 缺 ${fmt(gd['Oracle'], 0)}B，是營業現金流的 {pct(gocf['Oracle'])}；SpaceX／xAI 缺 ${fmt(gd['SpaceX／xAI'], 0)}B，是營業現金流的 {pct(gocf['SpaceX／xAI'])}，但這是假設它的營業現金流由 2026 年 ${fmt(xo[0], 0)}B 跳到 ${fmt(xo[1], 0)}B；若停在 2026 年水準，缺口是 ${fmt(xflat, 0)}B，會超過 OpenAI。CoreWeave、Nebius 的缺口是營業現金流的 {fmt(gocf['CoreWeave'], 1)}、{fmt(gocf['Nebius'], 1)} 倍。<b>看金額大廠也缺錢，看還款能力，風險在 OpenAI、新雲與 SpaceX。</b>",
    hbar_chart(gs, "十億美元（正＝不夠，負＝有餘）", colors=[C[1] if v > 0 else C[2] for _, v in gs]),
    f"WhiteFiber 金額太小，這裡由站點推算，正負號不可靠（個股模型是小幅不夠）。缺口＝該玩家 2027 年的資本支出（AI＋非 AI）− 營業現金流。OpenAI 與 Anthropic 用的是各自模型的自由現金流（已扣自有資本支出），所以資本支出欄計為 0，缺口就是燒掉的現金。OpenAI 模型假設 2027 年自有資本支出 ${fmt(oai_cx, 0)}B，已含在缺口內；扣這筆之前的營業現金流約 −${fmt(-oai_pre, 0)}B（本頁計算）。11 家相加（含有餘的公司）${fmt(tot27, 0)}B；表 3 的 2027 年「尚需新融資」${fmt(short[3], 0)}B 再扣掉融資租賃來源 ${fmt(fl27, 1)}B。",
    f"{SN}：WIF_Gap_Player_&lt;玩家&gt;_2027_Gap。"))

# ---------- 圖5 錢花到哪
it = S("圖5", "IT設備支出", "WIF_Spend_it_sum_Y", YA)
fac = S("圖5", "廠房支出", "WIF_Spend_fac_sum_Y", YA)
gen = S("圖5", "自建發電支出", "WIF_Spend_self_gen_Y", YA)
tot = [a + b + c for a, b, c in zip(it, fac, gen)]
pg = {y: reg(P, "圖5", f"每新增 1 GW 建置支出 {y}", tot[YA.index(y)] / add[YA.index(y)], f"三項支出合計 ÷ WIF_MktGW_Add_{y}") for y in (2027, 2028, 2030)}
ch = {f"{a}_{h}": reg(P, "圖5", f"每 GW 成本取{'高' if h == 'hi' else '低'}值時，2029 年{'GW' if a == 'g' else '建置支出'}變動", SENS[(f"cost_{h}", nm)][2029] / SENS[("base", nm)][2029] - 1, f"gw_sensitivity_{VER}.csv：cost_{h}／{nm}／2029")
      for a, nm in (("g", "WIF_MktGW_Add"), ("s", "WIF_Spend_total")) for h in ("hi", "lo")}
assert ch["g_hi"] < 0 < ch["s_hi"] < 0.1 and ch["g_lo"] > 0 > ch["s_lo"] > -0.1, "圖5：每 GW 成本變動的方向說明要改"
assert tot[5] < tot[4] and tot[6] < tot[4] and abs(pg[2030] / pg[2028] - 1) < 0.02, "圖5：支出高點或每 GW 支出變了，重點句要改"
cards.append(card("c5", "圖 5｜錢流向哪裡", "蓋資料中心的錢，多少給晶片與伺服器、多少給廠房與電力？",
    f"2027 年全市場建置支出約 <b>${fmt(tot[3], 0)}B</b>，IT 設備（晶片、伺服器、網通）占 <b>{pct(it[3] / tot[3])}</b>、廠房與機電占 {pct(fac[3] / tot[3])}、自建發電占 {pct(gen[3] / tot[3])}。2028 年 ${fmt(tot[4], 0)}B，2029、2030 年 ${fmt(tot[5], 0)}B、${fmt(tot[6], 0)}B。<b>模型裡每 GW 支出 2028 年以後幾乎不變（約 ${fmt(pg[2028], 0)}B），所以這幾年的金額完全跟著 GW 走</b>，也就繼承圖 2 的不確定：各公司資本支出增加，或折減縮小，供應鏈營收就增加；反過來就減少。但每 GW 成本變動時，GW 與金額方向相反：成本取高值，2029 年 GW 少 {pct(-ch['g_hi'])}、金額多 {pct(ch['s_hi'])}；取低值，GW 多 {pct(ch['g_lo'])}、金額少 {pct(-ch['s_lo'])}。",
    bar_chart(YS, [{"name": "IT 設備", "y": it}, {"name": "廠房與機電", "y": fac, "color": C[2]}, {"name": "自建發電", "y": gen, "color": C[3]}], "十億美元／年", stacked=True, split=2),
    "全市場年新增 GW × 每 GW 建置成本（依 Tokenomics 的成本結構拆成 IT 設備與廠房），自建發電用本層自己的參數。每 GW 支出是各世代晶片、自研晶片與廠房的混合平均，不是單一機型的價格。含中國；中國假設同樣的每 GW 成本，實際多用國產晶片，金額與供應商都不同，所以不能整筆當成美系與台系供應鏈的市場。",
    f"{SN}：WIF_Spend_it_sum_&lt;年&gt;、WIF_Spend_fac_sum_&lt;年&gt;、WIF_Spend_self_gen_&lt;年&gt;。"))

# ---------- 表1 市場 GW 逐年
rows = []
for i, y in enumerate(YA):
    lo, hi = N.get(f"WIF_Evidence_Lo_{y}"), N.get(f"WIF_Evidence_Hi_{y}")
    if lo not in ("", None):
        reg(P, "表1", f"證據比例低 {y}", lo, f"WIF_Evidence_Lo_{y}"); reg(P, "表1", f"證據比例高 {y}", hi, f"WIF_Evidence_Hi_{y}")
    axx = reg(P, "表1", f"年新增GW 不含中國 {y}", N[f"WIF_MktGW_AddExCN_{y}"], f"WIF_MktGW_AddExCN_{y}")
    rows.append([str(y), fmt(ye[i], 1), fmt(yex[i], 1), fmt(net[i], 1), fmt(add[i], 1), fmt(axx, 1), f"{pct(ev[y])}（{pct(lo)}–{pct(hi)}）" if y in ev else "—"])
cards.append(card("t1", "表 1｜市場 GW 逐年", "圖 1、圖 2 的數字",
    f"2026–2028 三年合計新增 <b>{fmt(sum(add[2:5]), 0)} GW</b>，是 2025 年底存量的 {fmt(sum(add[2:5]) / ye[1], 1)} 倍。2025 年底比 2024 年底多 {fmt(ye[1] - ye[0], 1)} GW，大於當年新增 {fmt(add[1], 1)} GW：差額是 2025 年才納入統計的既有存量（主要是中國 {fmt(yecn[1], 1)} GW），所以 2024 年底的數字不能和之後相比。",
    table(["年", "年底上線（毛額）", "年底上線，不含中國", "年底在役（扣汰換）", "年新增", "年新增，不含中國", "證據比例，全市場（低–高）"], rows),
    "單位：IT GW。2025 年的年新增不含中國（中國當年列為新納入的既有存量）。證據比例的分母含中國與模型估計的未涵蓋買方，分子不含中國，所以比圖 2 的「中國以外」比例低。",
    f"{SN}：WIF_MktGW_YE_*、WIF_MktGW_YEExCN_*、WIF_MktGW_YENet_*、WIF_MktGW_Add_*、WIF_MktGW_AddExCN_*、WIF_Evidence_*（含 _Lo／_Hi）。"))

# ---------- 表2 假設換掉，答案變不變
CASES = ["base", "cost_lo", "cost_hi", "hyp29_up", "hyp29_dn", "pol_off", "pol_old", "pol_hi", "up_nopol", "ownmw_off", "atpu_off", "atpu_hi", "lag_lo", "lag_hi", "ru2", "capg0"]
rows = []; peak = {}
for c in CASES:
    v = [SN_("表2", c, y) for y in y2]; peak[c] = y2[v.index(max(v))]
    e30 = SN_("表2", c, 2030, "WIF_MktGW_YE")
    rows.append([SENS[(c, "WIF_MktGW_Add")]["label"]] + [fmt(x, 1) for x in v] + [fmt(e30, 0)])
assert set(peak.values()) == {2028}, f"表2：最高年不再都是 2028 年：{peak}"
nvr = {y: R("表2", f"本模型推得的 NVIDIA 資料中心營收 ÷ 實績或指引 {y}", f"WIF_Recon_NV_Ratio_{y}") for y in (2025, 2026, 2027)}
nva = R("表2", "NVIDIA 2027 資料中心營收（指引換算）", "WIF_Recon_NV_ActualRev_2027"); nvi = R("表2", "本模型推得的 NVIDIA 2027 資料中心營收", "WIF_Recon_NV_ImpliedRev_2027")
nvg = reg(P, "表2", "NVIDIA FY2028 營收年增（管理層口頭指引）", _ROW["nv_fy28_g"]["values"][1], "In 列 nv_fy28_g")
nvs = {y: reg(P, "表2", f"NVIDIA 占出貨 GW {y}", N[f"WIF_Recon_NV_NVGW_{y}"] / N[f"WIF_Recon_NV_ShipGW_{y}"], f"WIF_Recon_NV_NVGW_{y} ÷ ShipGW") for y in (2026, 2027)}
nvk = reg(P, "表2", "NVIDIA 占比維持 2026 年水準時，2027 年推得營收 ÷ 指引換算", nvr[2027] * nvs[2026] / nvs[2027], "WIF_Recon_NV_Ratio_2027 × 2026 占比 ÷ 2027 占比")
assert 0.9 < nvk < 1, "表2：NVIDIA 占比的說明要改"
nvup = reg(P, "表2", "單靠 NVIDIA GW（或單靠每 GW 內容）補滿 2027 年差距所需增幅", 1 / nvr[2027] - 1, "1 ÷ WIF_Recon_NV_Ratio_2027 − 1")
nvc = {k: R("表2", lab, f"WIF_Recon_NV_{k}_2027") for k, lab in (("NVGW", "NVIDIA 出貨 GW 2027"), ("ContentPerGW", "每 GW 的 NVIDIA 內容 2027（十億美元）"), ("ReqContent", "補滿差距所需的每 GW 內容 2027（十億美元）"))}
nvgr = reg(P, "表2", "照本模型 GW 推得的 NVIDIA 2027 年資料中心營收年增", nvi / R("表2", "NVIDIA 2026 資料中心營收（實績加指引）", "WIF_Recon_NV_ActualRev_2026") - 1, "WIF_Recon_NV_ImpliedRev_2027 ÷ ActualRev_2026 − 1")
_sm = openpyxl.load_workbook(os.path.join(ROOT, "siliconomics/model", open(os.path.join(ROOT, "siliconomics/model/CURRENT")).read().strip()), data_only=True, read_only=True)
_sr = [r for r in _sm["Deploy"].iter_rows(values_only=True) if str(r[0]).startswith("實體部署 GW")]
nvs_s = reg(P, "表2", "晶片側：NVIDIA 占 2027 年實體部署 GW", [r for r in _sr if "：NVIDIA" in r[0]][0][3] / [r for r in _sr if "（IT 電力" in r[0]][0][3], "Siliconomics 現行活頁簿 Deploy 頁：實體部署 GW：NVIDIA ÷ 實體部署 GW（2027）")
assert abs(nvs_s - nvs[2027]) < 0.05, "表2：兩層的 NVIDIA 占比不再接近，說明要改"
assert abs(SENS[("pol_hi", "WIF_MktGW_Add")][2029] - SENS[("cost_hi", "WIF_MktGW_Add")][2029]) < 1.5, "表2：折減與成本下檔不再相當"
assert abs(nvr[2025] - 1) < 0.1 and abs(nvr[2026] - 1) < 0.1 and nvr[2027] < 0.9, "表2：NVIDIA 對帳結果變了，重點句要改"
cards.append(card("t6", "表 2｜站不站得住", "把每個假設換掉，年新增 GW 會差多少？",
    f"看 2030 年底累計，影響最大的是每 GW 成本（{fmt(cost[('cost_hi', 2030)], 0)}–{fmt(cost[('cost_lo', 2030)], 0)} GW）；只看 2029、2030 年的下檔，折減取高值與成本取高值差不多。<b>另一個檢查是 NVIDIA</b>：用本模型的 GW 反推 NVIDIA 資料中心營收，2025、2026 年與實績加指引差在一成內，2027 年是 ${fmt(nvi, 0)}B，比公司口頭說的年增約 {pct(nvg)} 換算值 ${fmt(nva, 0)}B 少 {pct(1 - nvr[2027])}。原因還沒有定論，可能有四種：NVIDIA 的占比沒有降那麼多（本模型假設占出貨 GW 由 {pct(nvs[2026])} 降到 {pct(nvs[2027])}，若不降，差距縮到 {pct(1 - nvk)}）、總 GW 偏低、每 GW 裡的 NVIDIA 內容偏低，或公司說法偏樂觀。單靠 GW 或內容補滿，要多 {pct(nvup)}；若本模型是對的，公司年增只有約 {pct(nvgr)}。",
    table(["假設", "2026", "2027", "2028", "2029", "2030", "2030 年底累計"], rows),
    f"單位：年新增 IT GW（毛額）。除標明兩項同時換的一列外，每次只換一個假設。表中每一列的最高年都是 2028 年，但若兩個以上的假設同時改變就不一定（見圖 2）。Rubin Ultra 改兩顆運算晶粒是媒體與研調說法，NVIDIA 未證實，所以不放進基準。這裡固定資本支出，每 GW 變便宜，所以新增 GW 變多；Siliconomics 頁固定顆數，每顆耗電變少，所以部署量變少，兩個方向相反但不衝突。NVIDIA 的 2026 年是前三季實績加第四季指引；2027 年由管理層口頭的年增約 {pct(nvg)} 換算。晶片那一層（Siliconomics）的 NVIDIA 占比也約 {pct(nvs_s)}，但本模型的占比是用那一層的買方金額份額換算、再以本模型的 GW 加權，兩邊相近不算互相印證，也不能解釋兩層 GW 的差距。",
    f"gw_sensitivity_{VER}.csv（wattonomics/tools/gw_sensitivity.py）；{SN}：WIF_Recon_NV_*。"))

# ---------- 表3 資金缺口逐年
cum = S("表3", "累計尚未安排", "WIF_Gap_CumUnarranged_A_D0_Y", YG)
bb = S("表3", "股票買回與股利（備忘）", "WIF_Gap_Buyback_Y", YG)
rows = [[str(y), fmt(need_ai[i], 0), fmt(need_non[i], 0), fmt(need[i], 0), fmt(ocf[i], 0),
         f'<span class="{"bad" if short[i] > 0 else "good"}">{fmt(short[i], 0)}</span>', fmt(cum[i], 0) if cum[i] is not None else "—", fmt(bb[i], 0)] for i, y in enumerate(YG)]
cmax = max(c for c in cum if c is not None)
cards.append(card("t2", "表 3｜11 家合併計算的資金", "把 11 家當成一間公司，錢夠不夠？",
    f"合併計算，{sy[0]}–{sy[-1]} 年營業現金流不夠付資本支出，{sy[-1] + 1} 年起有餘。<b>這張表會把 Microsoft 等公司的餘錢拿去抵 OpenAI 與新雲的缺口，所以低估真正要借的錢</b>；判斷融資壓力請看圖 3。扣掉帳上現金後，累計尚未安排的資金在 {YG[cum.index(cmax)]} 年最高，約 ${fmt(cmax, 0)}B。2024、2025 年的營業現金流只涵蓋部分公司（各缺 {N['WIF_Gap_OCFMissing_2024']}、{N['WIF_Gap_OCFMissing_2025']} 家），不能和資本支出直接比。",
    table(["年", "AI 資料中心資本支出", "非 AI 資本支出", "需要合計", "營業現金流", "當年尚需新融資（正＝不夠）", "累計尚未安排", "買回與股利（備忘，未扣）"], rows),
    f"單位：十億美元。當年尚需新融資＝需要合計 − 營業現金流 − 融資租賃來源（2026 年起）；2024、2025 兩年另外扣掉已觀察到的外部融資（{fmt(R('表3', '已觀察外部融資 2024', 'WIF_Gap_ExtObs_2024'), 0)}、{fmt(R('表3', '已觀察外部融資 2025', 'WIF_Gap_ExtObs_2025'), 0)}），所以是負值。期初現金多數取 2025 年底；Microsoft 只有 2026 年 6 月底、Oracle 只有 2026 年 11 月底的數字，與 2026 年全年的現金流時點不一致，累計值有誤差，方向不確定。累計尚未安排＝2026 年起累計尚需新融資 − 期初現金；負值代表現金還有剩。",
    f"{SN}：WIF_Gap_*_A_D0_&lt;年&gt;、WIF_Gap_OCF_*、WIF_Gap_CumUnarranged_A_D0_*、WIF_Gap_Buyback_*。"))

# ---------- 表4 11 家 2027
rows = []
for k, lab in PL:
    g = N[f"WIF_Gap_Player_{k}_2027_Gap"]
    rows.append([lab, fmt(R("表4", f"{lab} 2027年底GW", f"WIF_PlayerGW_YE_{k}_2027"), 1), fmt(R("表4", f"{lab} 2027 AI資本支出", f"WIF_Gap_Player_{k}_2027_CapexAI"), 0),
                 fmt(R("表4", f"{lab} 2027 非AI資本支出", f"WIF_Gap_Player_{k}_2027_CapexNonAI"), 0), fmt(R("表4", f"{lab} 2027 營業現金流", f"WIF_Gap_Player_{k}_2027_OCF"), 0),
                 f'<span class="{"bad" if g > 0 else "good"}">{fmt(g, 0)}</span>', fmt(R("表4", f"{lab} 期初現金", f"WIF_Gap_PlayerCash_{k}"), 0),
                 esc(reg(P, "表4", f"{lab} 判讀", N[f"WIF_Gap_PlayerVerdict_{k}"], f"WIF_Gap_PlayerVerdict_{k}").replace("OpenAI 型", "持續需要外部融資").replace("Anthropic 型", "可轉為自足"))])
ext_t = [lab for k, lab in PL if N[f"WIF_Gap_PlayerVerdict_{k}"].startswith("OpenAI 型")]
assert ext_t and "OpenAI" in ext_t
_ocf = {lab: N[f"WIF_Gap_Player_{k}_2027_OCF"] for k, lab in PL}
cards.append(card("t3", "表 4｜11 家逐家（2027 年）", "每一家 2027 年要花多少、賺多少、缺多少？",
    f"到 2030 年仍要靠外部融資的有 {len(ext_t)} 家：<b>{'、'.join(ext_t)}</b>。其餘公司依各自模型在 2030 年以前可轉為自足，但 Anthropic 本身能不能轉正，取決於營收成長假設，是這一組裡把握最低的。",
    table(["玩家", "2027 年底 GW", "AI 資本支出", "非 AI 資本支出", "營業現金流（OpenAI、Anthropic 為自由現金流）", "缺口（正＝不夠）", "期初現金（多為 2025 年底；Microsoft 2026/6、Oracle 2026/11）", "模型判讀"], rows),
    f"金額單位：十億美元。OpenAI 與 Anthropic 向雲端業者租用算力，GW 計在擁有者（出租方）身上，所以自有 GW 與 AI 資本支出為 0 或很小；Anthropic 的 {fmt(N["WIF_PlayerGW_YE_ant_2027"], 1)} GW 是直接向 Broadcom 取得的 TPU，晶片由另設公司買下再出租，不在 Anthropic 的資本支出裡。這兩家的現金流欄是各自模型的自由現金流（已扣自有資本支出），其餘九家是營業現金流。",
    f"{SN}：WIF_PlayerGW_YE_*、WIF_Gap_Player_*_2027_*、WIF_Gap_PlayerCash_*、WIF_Gap_PlayerVerdict_*。"))

# ---------- 表5 各玩家年底 GW
yy = [2025, 2026, 2027, 2028, 2030]
rows = []
for k, lab in PL + REST:
    v = [R("表5", f"{lab} 年底GW {y}", f"WIF_PlayerGW_YE_{k}_{y}") or 0 for y in yy]
    rows.append([lab + ("（直接採購的 TPU，估計）" if k == "ant" else "")] + [fmt(x, 1) for x in v] + [pct(v[2] / ye[3])])
_sum = [sum(N.get(f"WIF_PlayerGW_YE_{k}_{y}") or 0 for k, _ in PL + REST) for y in yy]
_dif = [ye[YA.index(y)] - x for y, x in zip(yy, _sum)]
if max(abs(d) for d in _dif) > 0.05:
    for y, d in zip(yy, _dif):
        reg(P, "表5", f"未分配到各玩家 {y}", d, f"WIF_MktGW_YE_{y} − 各玩家 WIF_PlayerGW_YE_*_{y} 加總")
    rows.append(["未分配到各玩家（合計 − 各列加總）"] + [fmt(d, 1) for d in _dif] + ["—"])
rows.append(["全市場合計"] + [fmt(ye[YA.index(y)], 1) for y in yy] + ["100%"])
top4 = sum(N[f"WIF_PlayerGW_YE_{k}_2027"] for k in ("msft", "googl", "amzn", "meta")) / ye[3]
reg(P, "表5", "四大雲端 2027 占比", top4, "四家 WIF_PlayerGW_YE_*_2027 合計 ÷ WIF_MktGW_YE_2027")
omw = reg(P, "表5", "Oracle 2026–2028 新增GW（個股模型容量路徑）", N["WIF_PlayerGW_YE_orcl_2028"] - N["WIF_PlayerGW_YE_orcl_2025"], "WIF_PlayerGW_YE_orcl_2028 − 2025")
ocx = reg(P, "表5", "Oracle 2026–2028 新增GW（由資本支出推得，對照）", sum(N[f"WIF_PlayerGW_AddCapex_orcl_{y}"] for y in (2026, 2027, 2028)), "WIF_PlayerGW_AddCapex_orcl_2026–2028 加總")
ant = {y: R("表5", f"Anthropic 直接採購 TPU 年新增GW {y}", f"WIF_AntDirectTPU_Add_{y}") for y in (2027, 2028)}
anth = {y: R("表5", f"Anthropic 直接採購 TPU 年新增GW 高值 {y}", f"WIF_AntDirectTPU_AddHi_{y}") for y in (2027, 2028)}
_cx = {str(r[0]): r for r in openpyxl.load_workbook(os.path.join(ROOT, "wattonomics/model", D["source"]["file"]), data_only=True, read_only=True)["Pipeline"].iter_rows(values_only=True)}
unap = reg(P, "表5", "Oracle 威斯康辛＋新墨西哥兩站 IT GW（未獲最終核准）", sum(_cx[k][11] for k in ORCL_UNAP), "Pipeline 頁：" + "、".join(ORCL_UNAP))
assert OG["byo"]["base"] == max(OG[k]["base"] for k in ("facility", "mix", "byo", "timing")) and OG["fix_usd"]["low"] > -2, "表5：最大的差額項目變了"
assert ocx < 0.75 * omw, "表5：Oracle 兩種算法的差距變小，說明要改"
cards.append(card("t4", "表 5｜誰擁有這些 GW", "各玩家年底有多少 GW（算在機房營運者身上）？",
    f"2027 年底四大雲端（Microsoft、Alphabet、Amazon、Meta）占全市場 <b>{pct(top4)}</b>，中國占 {pct(N['WIF_PlayerGW_YE_cn_2027'] / ye[3])}。Oracle 2026–2028 年新增 {fmt(omw, 1)} GW，<b>其中公司實際揭露的約四分之一，其餘是個股模型依公司交付速度與部署計畫推估</b>；只看它自己的資本支出會算成 {fmt(ocx, 1)} GW，差額最大的一塊估計是客戶自己帶來的硬體，不經過 Oracle 的資本支出，但比例是假設值（拆解見下方說明）。下檔很大：威斯康辛與新墨西哥兩站共 {fmt(unap, 2)} GW 還沒拿齊許可，都延到 2028 年以後，Oracle 就只剩新增約 {fmt(omw - unap, 1)} GW。另外，Anthropic 直接向 Broadcom 取得的 TPU 是新補的一列，2027、2028 年各新增 {fmt(ant[2027], 1)}、{fmt(ant[2028], 1)} GW，沒有站點名稱，屬於估計。",
    table(["玩家", "2025", "2026", "2027", "2028", "2030", "2027 占比"], rows),
    "單位：年底上線 IT GW（毛額）。算在營運機房的一方，不論設備由誰出錢；租給別人用的也算在營運者；Anthropic 一列例外，營運者沒有揭露，暫列在使用者名下。Microsoft、Alphabet、Amazon、Meta、Nebius、SpaceX／xAI 由資本支出推得。"
    + f"<br><b>Oracle {fmt(ocx, 1)} → {fmt(omw, 1)} GW 的差額</b>：<br>" + "<br>".join(f"・{OG[k]['label']}：+{fmt(OG[k]['base'], 2)} GW" + (f"（{fmt(OG[k]['low'], 2).replace('-', '−')} 到 {fmt(OG[k]['high'], 2)}）" if "low" in OG[k] else "") + (f"，約 ${fmt(OG[k + '_usd']['base'], 1)}B" if k + "_usd" in OG else "") for k in ("facility", "mix", "byo", "timing")) + f"<br>由資本支出推得的 {fmt(ocx, 1)} GW 本身也有範圍（{fmt(OG['capex']['low'], 1)} 到 {fmt(OG['capex']['high'], 1)}），取決於兩個公司沒有揭露的數字：已買、還沒連網的設備有多少，以及客戶自備多少硬體；這兩個數字變動時，下面各項與推得值會一起動，合計不變。推得值原本只把廠房成本的兩成左右（融資租賃部分）算給 Oracle，第一項是把這部分也拿掉。「其餘」可能是 2026 年以前已付款的設備與單價差，沒有查證。客戶自備硬體，公司只說總額約 ${fmt(OG['byo_total']['base'], 0)}B，沒說落在哪一年。公司揭露的部分是到 2026 年 8 月的交付量，加上「上半年多於上一財年」的說法；公司 2026 年 12 月法說稱威斯康辛仍在爭取最後的許可，新墨西哥仍待空污許可與天然氣管線核准；媒體報導新墨西哥站（Project Jupiter）已發出不可抗力通知，Oracle 稱仍如期。"
    + f"<br><b>Anthropic 直接採購的 TPU</b>：Broadcom 稱 2026、2027 年各供 1 GW、逾 3 GW（賣方說法，取自轉載），另有公告稱 2027 年起約 3.5 GW、以 Anthropic 商業表現為條件。電力口徑沒有說明，讀成設施電力，換成 IT 電力並假設 2028 年底前全部上線，再扣掉已列在其他新雲的站點與假設值。低值是 0（可能都已算在 Alphabet 或其他新雲裡），高值 2027、2028 年是 {fmt(anth[2027], 1)}、{fmt(anth[2028], 1)} GW；2029 年以後沒有查到新合約，基準不再新增。",
    f"{SN}：WIF_PlayerGW_YE_&lt;玩家&gt;_&lt;年&gt;、WIF_MktGW_YE_&lt;年&gt;。"))

# ---------- 表6 資金來源結構（最新一期實績）
rows = []
COV = {}; YR6 = {}
PER = {"msft": "FY2026（至 2026/6）", "orcl": "FY2026（至 2026/5）", "googl": "2026 前三季", "amzn": "2026 前三季", "meta": "2026 前三季", "crwv": "2026 上半年", "nbis": "2026 上半年", "xai": "2026 上半年", "oai": "2026 迄今", "ant": "2026 迄今"}   # Funding 頁「期間標籤」欄
for k, lab in PL:
    ys = sorted({n.split("_")[3] for n in N if n.startswith(f"WIF_Funding_{k}_")})
    if not ys:
        continue
    y = ys[-1]; YR6[lab] = y
    assert y == "2026", f"表6：{lab} 最新年度變了，期間標籤要改"
    g = lambda f: R("表6", f"{lab} {y} {f}", f"WIF_Funding_{k}_{y}_{f}")
    cap, o, ext, ep = g("capex"), g("ocf"), g("gross_ext"), g("gross_ext_pct")
    own = reg(P, "表6", f"{lab} {y} 自己舉債＋增資", (g("debt_raised") or 0) + (g("equity_raised") or 0), f"WIF_Funding_{k}_{y}_debt_raised ＋ equity_raised")
    oth = reg(P, "表6", f"{lab} {y} 租賃、合資與開發商的債", ext - own, "gross_ext − 自己舉債＋增資") if ext is not None else None
    ep = reg(P, "表6", f"{lab} {y} 自己舉債＋增資 ÷ 資本支出", own / cap, "同期間") if cap else None
    per = PER[k]
    if f"fund9_ocf_{k}" in _ROW:   # 這三家的外部融資只收到 2026 上半年；營業現金流與資本支出用前三季實績
        o = reg(P, "表6", f"{lab} 2026 前三季營業現金流", _ROW[f"fund9_ocf_{k}"]["values"][1], f"In 列 fund9_ocf_{k}")
        cap = reg(P, "表6", f"{lab} 2026 前三季現金資本支出", _ROW[f"fund9_cap_{k}"]["values"][1], f"In 列 fund9_cap_{k}")
        per = "2026 前三季（融資：上半年）"
    cov = reg(P, "表6", f"{lab} {y} 營業現金流÷資本支出", o / cap, f"{per}：營業現金流 ÷ 資本支出") if (o is not None and cap) else None
    COV[lab] = cov
    rows.append([lab, per, fmt(cap, 1) if cap is not None else "—", fmt(o, 0) if o is not None else "—", pct(cov) if cov is not None else "—", fmt(own, 0), (fmt(oth, 0) if oth else "—"),
                 (fmt(ep, 2) + " 倍") if ep is not None else "—"])
hi = [r for r in rows if r[7] != "—" and float(r[7].split()[0]) > 1]; assert "Oracle" not in [r[0] for r in hi] and "Alphabet" in [r[0] for r in hi], "表6：重點句要改"
_cv = sorted(((l, v) for l, v in COV.items() if v is not None), key=lambda x: -x[1])
cv_hi = [(l, v) for l, v in _cv if v >= 0.8]; cv_mid = [(l, v) for l, v in _cv if 0.5 <= v < 0.8]; cv_lo = [(l, v) for l, v in _cv if v < 0.5]
cv_na = [r[0] for r in rows if COV.get(r[0]) is None and r[2] != "—"]
_j = lambda xs: "、".join(f"{l} {pct(v)}" for l, v in xs)
cards.append(card("t5", "表 6｜已經發生的融資", "到目前為止，各家實際向外面借了或募了多少錢？",
    f"判斷誰在「用別人的錢蓋」要看營業現金流付得起多少資本支出，不是看募了多少：<b>{_j(cv_lo)}</b> 主要靠外部資金；{_j(cv_mid)} 有一部分要靠外部資金；{_j(cv_hi)} 仍以自有現金流為主" + (f"（{'、'.join(cv_na)} 缺營業現金流資料）" if cv_na else "") + f"。自己舉債加增資超過同期資本支出的有 {'、'.join(r[0] for r in hi)}，但毛額未必用在資本支出：例如 Alphabet 募資毛額是資本支出的 {[r[7] for r in rows if r[0] == 'Alphabet'][0].split()[0]} 倍，營業現金流卻已付得起 {pct(COV['Alphabet'])}。各家期間不同，比例只能看量級。",
    table(["玩家", "期間", "資本支出", "營業現金流", "營業現金流 ÷ 資本支出", "自己舉債＋增資（毛額）", "租賃、合資與開發商的債", "自己舉債＋增資 ÷ 資本支出"], rows),
    f"金額單位：十億美元。這是財報與公告的實績（不是模型路徑）；各家期間不同，不宜橫向比較。OpenAI 的 ${fmt(N['WIF_Funding_oai_2026_equity_raised'], 0)}B 含附條件、尚未撥付的出資；媒體轉述、尚未簽約的 NVIDIA 擔保不計。Anthropic 的 ${fmt(N['WIF_Funding_ant_2026_gross_ext'], 0)}B 含特殊目的公司舉的債約 ${fmt(N['WIF_Funding_ant_2026_debt_raised'], 0)}B。Oracle 的合資與開發商債是由開發商借來蓋 Oracle 承租的機房。CoreWeave、Nebius、SpaceX 的外部融資只收到 2026 上半年，最後一欄的倍數是上半年融資 ÷ 上半年資本支出。融資毛額未扣還款，也未必用於資本支出（可能用於買回、併購或留作現金）。",
    f"{SN}：WIF_Funding_&lt;玩家&gt;_&lt;年&gt;_capex／ocf／gross_ext／debt_raised／equity_raised。"))

lead = [f"<b>規模</b>：2025 年底 {fmt(ye[1], 0)} GW，2028 年底約 {fmt(ye[i28], 0)} GW（其中中國 {fmt(yecn[i28], 0)} GW）。年新增 2028 年 {fmt(a2[2], 0)} GW，2029、2030 年約 {fmt(min(a2[3:]), 0)}–{fmt(max(nop.values()), 0)} GW（看扣不扣政治與融資折減）；若 Oracle 再簽到新站點、四大雲端又多花 10%，2029 年可到約 {fmt(up29, 1)} GW，所以是增是減，現在無法確定。",
        f"<b>錢</b>：缺錢的公司 2027 年一共缺 ${fmt(pos[1], 0)}B。依各公司模型，大型雲端 2029 年起可以自付；模型商與新雲 2027–2030 年每年都缺約 ${fmt(min(pext[1:]), 0)}–{fmt(max(pext[1:]), 0)}B。",
        f"<b>把握</b>：中國以外的新增量，2027 年只有 {pct(evx[2027])} 有證據，2029 年以後約 {pct(evx[2029])}。最該追蹤的是大廠資本支出指引、每 GW 成本，以及 OpenAI、Oracle 的站點能不能如期完工。"]
tiles = [("2025 年底上線", fmt(ye[1], 1), "GW", "全市場，毛額"), ("2028 年底上線", fmt(ye[i28], 0), "GW", f"中國 {fmt(yecn[i28], 0)} GW"), ("2027 年資金缺口", f"${fmt(pos[1], 0)}B", "", "只加總缺錢的公司"), ("2027 有證據的比例", pct(evx[2027]), "", "中國以外的新增 GW")]
navs = [("c1", "圖1 規模"), ("c2", "圖2 新增與證據"), ("c3", "圖3 錢夠不夠"), ("c4", "圖4 誰缺錢"), ("c5", "圖5 錢流向"), ("t1", "表1 GW逐年"), ("t6", "表2 換假設"), ("t2", "表3 合併資金"), ("t3", "表4 11家"), ("t4", "表5 誰擁有"), ("t5", "表6 已發生融資")]
foot = f"資料：Wattonomics {VER} 快照（{D['source']['file']}）與敏感度檔。圖表與重點句的數字由程式讀出或換算；情境名稱裡的百分比與單位換算（如設施電力 1.2 倍）是固定文字。"
out = page("Wattonomics｜全市場要蓋多少 GW、錢夠不夠", "第 1 層：把 Tokenomics 的 1 GW 放大到全市場。讀法：先看 5 張圖，再看 6 張表；每張下方可展開看算法與來源。", lead, tiles, cards, foot, navs, meta_line(P, [("Wattonomics", D["source"]["file"])]))
open(sys.argv[1], "w").write(out)
write_ledger(sys.argv[2])
print("ok", len(LEDGER))
