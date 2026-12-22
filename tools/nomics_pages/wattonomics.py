"""Wattonomics 閱讀頁：全市場要蓋多少 GW、誰在蓋、錢夠不夠。
資料：company-models wattonomics/data/wattonomics_snapshot_v0.4.0.json（模型計算後匯出的快照）。"""
import os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # repo 根目錄
import json, sys
from lib import *

P = "Wattonomics"
SRC = os.path.join(ROOT, "wattonomics/data/wattonomics_snapshot_v0.4.0.json")
D = json.load(open(SRC))
N = D["names"]
VER = D["source"]["version"]
SN = f"Wattonomics {VER} 快照"
YA = list(range(2024, 2033))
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
REST = [("cn", "中國業者"), ("neo", "其他新雲"), ("sov", "主權 AI"), ("oth", "其他（企業、學研）")]
cards = []

# ---------- 圖1 年底上線 GW
ye = S("圖1", "年底上線GW", "WIF_MktGW_YE_Y", YA)
site = S("圖1", "站點清單與公司目標 年底GW", "WIF_MktGW_YE_A_D0_SiteOnly_Y", YA)
# 這條線不只含已查證園區：中國整段是第三方總量推估（與基準相同），CoreWeave 用公司目標（高於基準）。把這兩塊登錄出來寫在頁上。
cn_s = {y: R("圖1", f"中國 站點線 年底GW {y}", f"WIF_PlayerGW_YE_cn_SiteOnly_{y}") for y in (2025, 2028, 2030)}
cn_b = {y: N[f"WIF_PlayerGW_YE_cn_{y}"] for y in (2025, 2028, 2030)}
cw_s = {y: R("圖1", f"CoreWeave 站點線 年底GW {y}", f"WIF_PlayerGW_YE_crwv_SiteOnly_{y}") for y in (2025, 2030)}
cw_b30 = R("圖1", "CoreWeave 基準 年底GW 2030", "WIF_PlayerGW_YE_crwv_2030")
assert all(abs(cn_s[y] - cn_b[y]) < 1e-6 for y in cn_s), "圖1：中國的站點線不再等於基準，說明要改"
assert cw_s[2030] > cw_b30, "圖1：CoreWeave 站點線不再高於基準，說明要改"
site_inc = site[6] - site[1]
nonsite_inc = reg(P, "圖1", "站點線 2025→2030 增量中屬中國推估與 CoreWeave 公司目標的 GW", (cn_s[2030] - cn_s[2025]) + (cw_s[2030] - cw_s[2025]), "（中國＋CoreWeave 的 SiteOnly 2030）−（同 2025）")
nonsite_share = reg(P, "圖1", "上列占站點線 2025→2030 增量的比例", nonsite_inc / site_inc, "÷（WIF_MktGW_YE_A_D0_SiteOnly_2030 − 同 2025）")
cards.append(card("c1", "圖 1｜市場規模", "全球 AI 資料中心到每年年底會有多少 GW 上線？",
    f"基準路徑從 2025 年底 <b>{fmt(ye[1], 1)} GW</b> 增加到 2028 年底 <b>{fmt(ye[4], 0)} GW</b>、2030 年底 {fmt(ye[6], 0)} GW。但只算「已列入站點清單或有公司目標」的部分，2028 年底只有 {fmt(site[4], 0)} GW、2030 年底 {fmt(site[6], 0)} GW：<b>兩條線的差距是連站點清單或公司目標都還沒有的部分</b>，越往後越大。這條線本身也不全是工地證據：2030 年底的 {fmt(site[6], 0)} GW 裡，中國 {fmt(cn_s[2030], 1)} GW 是第三方總量推估、CoreWeave {fmt(cw_s[2030], 1)} GW 是公司目標，真正有個別園區可查的量比這條線更少。",
    line_chart([str(y) for y in YA], [{"name": "基準路徑", "y": ye, "label_pts": [1, 2, 3, 4, 6]}, {"name": "站點清單與公司目標", "y": site, "dash": True}], "年底上線 IT GW", split=2),
    f"GW＝IT 關鍵電力（設施電力約為 1.2 倍）。基準路徑＝公司公告時程加上已確認延遲，2029、2030 年另扣模型假設的政治與融資折減（見圖 2 說明）；2027 年起主要七家雲端與新雲業者（Microsoft、Alphabet、Amazon、Meta、Oracle、CoreWeave、Nebius）以資本支出換算 GW 為主路徑。「站點清單與公司目標」這條線（模型內部名稱是「只計站點證據」）＝2025 年底存量＋已列入清單的個別園區（多數出自公司公告，部分上線時程是模型假設）＋中國（Rystad 總容量 × AI 占比的推估，整段與基準路徑相同）＋CoreWeave（公司目標 2030 年最多 8 GW 線性內插，{fmt(cw_s[2030], 1)} GW 高於基準路徑的 {fmt(cw_b30, 1)} GW）＋Nebius、SpaceX／xAI 的 2026 年公司目標；「其他（企業、學研）」持平不增。2025→2030 年這條線增加 {fmt(site_inc, 0)} GW，其中 {fmt(nonsite_inc, 0)} GW（{pct(nonsite_share)}）來自中國推估與 CoreWeave 公司目標，不是個別園區證據。2024–2025 年多數來自站點觀測與第三方推估，只有少數出自公司文件。",
    f"{SN}：WIF_MktGW_YE_&lt;年&gt;、WIF_MktGW_YE_A_D0_SiteOnly_&lt;年&gt;。"))

# ---------- 圖2 年新增 GW：有證據 vs 推估
add = S("圖2", "年新增GW", "WIF_MktGW_Add_Y", YA)
ev = {y: R("圖2", f"證據比例 {y}", f"WIF_Evidence_{y}") for y in range(2026, 2031)}
y2 = list(range(2026, 2031))
a2 = [add[YA.index(y)] for y in y2]
evp = [a * ev[y] for a, y in zip(a2, y2)]
est = [a - e for a, e in zip(a2, evp)]
for y, e in zip(y2, evp):
    reg(P, "圖2", f"有證據支撐的新增GW {y}", e, f"WIF_MktGW_Add_{y} × WIF_Evidence_{y}")
# 2029、2030 年的「政治與融資折減」（模型假設）：比例讀快照 In 列（低／基準／高），區間讀 WIF_MktGW_AddPolLo／Hi
_ROW = {r.get("id"): r for r in D["rows"] if r.get("id")}
pol = {k: reg(P, "圖2", f"折減比例 {k}", _ROW[k]["values"][1], f"In 列 {k}（基準；Assumed）") for k in ("pol_h_2029", "pol_h_2030", "pol_c_2029", "pol_c_2030")}
plo = {y: R("圖2", f"年新增GW 區間低 {y}", f"WIF_MktGW_AddPolLo_{y}") for y in (2029, 2030)}
phi = {y: R("圖2", f"年新增GW 區間高 {y}", f"WIF_MktGW_AddPolHi_{y}") for y in (2029, 2030)}
polhi = {k: reg(P, "圖2", f"折減比例（高情境） {k}", _ROW[k]["values"][0], f"In 列 {k}（低值＝高情境；負值＝比現行外推多；Assumed）") for k in ("pol_h_2029", "pol_h_2030", "pol_c_2029", "pol_c_2030")}
# 下面重點句的方向敘述由資料把關：換快照後若不成立，建置直接失敗，不會留下與數字矛盾的句子
assert a2[3] < a2[2] and a2[4] < a2[2], "圖2：2029、2030 年基準不再低於 2028 年，重點句要改"
assert phi[2029] > a2[2] and phi[2030] > a2[2], "圖2：高情境不再高於 2028 年，重點句要改"
assert all(abs(v / a2[2] - 1) <= 0.10 for v in (a2[3], a2[4], phi[2029], phi[2030])), "圖2：基準或高情境偏離 2028 年超過一成，「高原」敘述要改"
assert polhi["pol_h_2029"] < 0 and polhi["pol_h_2030"] < 0 and polhi["pol_c_2029"] == 0 and polhi["pol_c_2030"] == 0, "圖2：高情境的定義變了，說明要改"
POLNOTE = (f"2029、2030 年的年新增已扣掉「政治與融資折減」。這是模型假設，不是觀察到的事實：四大雲端（Microsoft、Alphabet、Amazon、Meta）2029 年少 {pct(pol['pol_h_2029'])}、2030 年少 {pct(pol['pol_h_2030'])}，"
           f"靠融資的買方（Oracle、OpenAI、SpaceX／xAI、CoreWeave、Nebius、其他新雲、主權 AI 等）2029 年少 {pct(pol['pol_c_2029'])}、2030 年少 {pct(pol['pol_c_2030'])}；中國與其他業者不扣。"
           f"方向的依據是各州對資料中心的審查趨嚴與新雲融資成本上升，幅度沒有實證，模型給的區間是 2029 年 {fmt(plo[2029], 1)}–{fmt(phi[2029], 1)} GW、2030 年 {fmt(plo[2030], 1)}–{fmt(phi[2030], 1)} GW。"
           f"區間高標不是「不扣」：它假設四大雲端比現行外推多 {pct(-polhi['pol_h_2029'])}（2029 年）、{pct(-polhi['pol_h_2030'])}（2030 年），靠融資的買方不扣；本頁沒有「完全不扣」的數字。")
cards.append(card("c2", "圖 2｜成長速度與可信度", "每年新增多少 GW？其中多少有證據支撐？",
    f"年新增量 2028 年 <b>{fmt(a2[2], 1)} GW</b>；2029、2030 年扣掉模型假設的政治與融資折減後是 {fmt(a2[3], 1)}、{fmt(a2[4], 1)} GW，都低於 2028 年。高點落在 2028 年取決於這個假設：模型的高情境（{fmt(phi[2029], 1)}、{fmt(phi[2030], 1)} GW）就高於 2028 年。<b>基準與高情境都在 2028 年水準的上下一成內，是「高原」，不是持續加速</b>；低情境（{fmt(plo[2029], 1)}、{fmt(plo[2030], 1)} GW）則是明顯下滑。當年新增 GW 中有證據支撐的比例（模型估計）2026 年 {pct(ev[2026])}、2027 年 {pct(ev[2027])}、2028 年 {pct(ev[2028])}、2029 年 {pct(ev[2029])}，2029 年以後的數字主要是推估。",
    bar_chart([str(y) for y in y2], [{"name": "有證據支撐", "y": evp}, {"name": "推估（尚無證據）", "y": est, "color": "#c9d3df"}], "年新增 IT GW", stacked=True),
    "年新增＝毛額，未扣汰換。有證據支撐＝年新增 × 證據比例；證據比例是模型對該年新增量中有站點、合約或資本支出指引支撐部分的估計（另有低、高區間，見表 1）。" + POLNOTE,
    f"{SN}：WIF_MktGW_Add_&lt;年&gt;、WIF_Evidence_&lt;年&gt;。"))

# ---------- 圖3 錢夠不夠
need_ai = S("圖3", "11家AI資料中心資本支出", "WIF_Gap_NeedOwn_A_D0_Y", YG)
need_non = S("圖3", "11家非AI資本支出", "WIF_Gap_NonAI_Y", YG)
need = S("圖3", "需要合計", "WIF_Gap_Need_A_D0_Y", YG)
ocf = S("圖3", "營業現金流", "WIF_Gap_OCF_Y", YG)
short = S("圖3", "當年尚需新融資", "WIF_Gap_Short_A_D0_Y", YG)
for a, b, c in zip(need_ai, need_non, need):
    assert abs(a + b - c) < 0.01
sy = [y for y, s in zip(YG, short) if s > 0]
cards.append(card("c3", "圖 3｜錢夠不夠（主指標）", "11 家主要玩家一年要花的錢，自己賺的現金流付得起嗎？",
    f"需要的資本支出從 2025 年 ${fmt(need[1], 0)}B 跳到 2026 年 <b>${fmt(need[2], 0)}B</b>、2028 年 ${fmt(need[4], 0)}B；營業現金流在 <b>{sy[0]}–{sy[-1]} 年不夠付</b>，缺口最大是 {YG[short.index(max(short))]} 年的 <b>${fmt(max(short), 0)}B</b>，要靠舉債、增資或租賃補上。依模型路徑，{sy[-1] + 1} 年起現金流重新超過支出。2024、2025 年的營業現金流線只涵蓋部分公司（各缺 {N['WIF_Gap_OCFMissing_2024']}、{N['WIF_Gap_OCFMissing_2025']} 家），不能和柱子直接比；2026 年起才是 11 家完整口徑。",
    bar_chart([str(y) for y in YG], [{"name": "AI 資料中心資本支出", "y": need_ai}, {"name": "非 AI 資本支出", "y": need_non, "color": "#c9d3df"}], "十億美元／年", stacked=True,
              line={"name": "營業現金流", "y": ocf, "color": C[1]}, split=2),
    "把 11 家代表玩家（Microsoft、Alphabet、Amazon、Meta、Oracle、CoreWeave、Nebius、WhiteFiber、SpaceX／xAI、OpenAI、Anthropic）當成一間公司：需要的錢＝AI 資料中心資本支出（2024–2025 年是財報現金實績；2026 年起由模型依各家新增 GW 與建置成本推算，只在擁有者計一次）＋非 AI 資本支出；錢的來源＝全公司營業現金流。不扣股票買回與股利（資金吃緊時可以減少）。中國與其他業者不在這張圖內。注意：2029、2030 年新增 GW 的政治與融資折減（見圖 2 說明）沒有反映在這張圖的資本支出，這張圖 2029、2030 年的資本支出與折減前相同，所以相對於折減後的 GW 可能偏高。",
    f"{SN}：WIF_Gap_NeedOwn_A_D0_&lt;年&gt;、WIF_Gap_NonAI_&lt;年&gt;、WIF_Gap_Need_A_D0_&lt;年&gt;、WIF_Gap_OCF_&lt;年&gt;、WIF_Gap_Short_A_D0_&lt;年&gt;。程式內檢查：兩段相加＝需要合計。"))

# ---------- 圖4 誰缺錢（2027）
gap27 = [(lab, R("圖4", f"{lab} 2027缺口", f"WIF_Gap_Player_{k}_2027_Gap")) for k, lab in PL]
gs = sorted(gap27, key=lambda x: -x[1])
tot27 = sum(v for _, v in gap27)
gd = dict(gap27)
gocf = {lab: reg(P, "圖4", f"{lab} 2027 缺口÷營業現金流", gd[lab] / N[f"WIF_Gap_Player_{k}_2027_OCF"], f"WIF_Gap_Player_{k}_2027_Gap ÷ WIF_Gap_Player_{k}_2027_OCF")
        for k, lab in PL if N[f"WIF_Gap_Player_{k}_2027_OCF"] > 0 and gd[lab] > 0}
b3 = [gd[l] for l in ("Alphabet", "Amazon", "Meta")]; b3r = [gocf[l] for l in ("Alphabet", "Amazon", "Meta")]
pos27 = reg(P, "圖4", "2027 正缺口合計", sum(v for v in gd.values() if v > 0), "11 家 WIF_Gap_Player_*_2027_Gap 中正值加總")
assert abs(tot27 - short[3]) < 3, (tot27, short[3])
oai_cx = R("圖4", "OpenAI 2027 自有資本支出（模型假設，已含在自由現金流與缺口內）", "WIF_Gap_Player_oai_2027_CapexAIModel")
oai_pre = reg(P, "圖4", "OpenAI 2027 扣自有資本支出前的營業現金流", N["WIF_Gap_Player_oai_2027_OCF"] + oai_cx, "WIF_Gap_Player_oai_2027_OCF ＋ WIF_Gap_Player_oai_2027_CapexAIModel")
assert N["WIF_Gap_Player_oai_2027_CapexAI"] == 0 and abs(gd["OpenAI"] + N["WIF_Gap_Player_oai_2027_OCF"]) < 1e-6, "圖4：OpenAI 缺口不再等於負的自由現金流，說明要改"
cards.append(card("c4", "圖 4｜缺口在誰身上", "2027 年的資金缺口，集中在哪幾家？",
    f"缺口最大的是 <b>{gs[0][0]}（${fmt(gs[0][1], 0)}B）</b>與 {gs[1][0]}（${fmt(gs[1][1], 0)}B），兩家都沒有足夠的本業現金流。Alphabet、Amazon、Meta 三家也有缺口（${fmt(min(b3), 0)}–{fmt(max(b3), 0)}B，合計占全部正缺口的 {pct(sum(b3) / pos27)}），但只相當於各自營業現金流的 {pct(min(b3r))}–{pct(max(b3r))}；Microsoft 有餘 ${fmt(-gd['Microsoft'], 0)}B。相對之下 CoreWeave 的缺口是營業現金流的 {fmt(gocf['CoreWeave'], 1)} 倍。<b>以金額看大廠也缺錢，但以還款能力看，風險在靠外部融資的模型商與新雲。</b>",
    hbar_chart(gs, "十億美元（正＝不夠，負＝有餘）", colors=[C[1] if v > 0 else C[2] for _, v in gs]),
    f"缺口＝該玩家 2027 年需要的資本支出（AI＋非 AI）− 營業現金流。OpenAI 與 Anthropic 的現金流用的是各自模型的自由現金流（已扣自有資本支出），不是營業現金流；所以這兩家的資本支出欄計為 0，缺口＝負的自由現金流（燒錢）。OpenAI 模型假設 2027 年自有資本支出 ${fmt(oai_cx, 0)}B，已經含在缺口 ${fmt(gd['OpenAI'], 0)}B 裡；扣這筆之前的營業現金流約 −${fmt(-oai_pre, 0)}B（本頁計算）。11 家合計 ${fmt(tot27, 0)}B；圖 3 與表 2 的 2027 年「尚需新融資」${fmt(short[3], 0)}B 是再扣掉融資租賃來源後的數字。",
    f"{SN}：WIF_Gap_Player_&lt;玩家&gt;_2027_Gap。"))

# ---------- 圖5 錢花到哪
it = S("圖5", "IT設備支出", "WIF_Spend_it_sum_Y", YA)
fac = S("圖5", "廠房支出", "WIF_Spend_fac_sum_Y", YA)
gen = S("圖5", "自建發電支出", "WIF_Spend_self_gen_Y", YA)
tot = [a + b + c for a, b, c in zip(it, fac, gen)]
assert tot[5] < tot[4] and tot[6] < tot[4], "圖5：2029、2030 年建置支出不再低於 2028 年，重點句要改"
cards.append(card("c5", "圖 5｜錢流向哪裡", "全市場蓋資料中心的錢，多少給晶片與伺服器、多少給廠房與電力？",
    f"2027 年全市場建置支出約 <b>${fmt(tot[3], 0)}B</b>，其中 IT 設備（晶片、伺服器、網通）占 <b>{pct(it[3] / tot[3])}</b>、廠房與機電占 {pct(fac[3] / tot[3])}。這筆錢就是下游硬體供應鏈（Siliconomics 與個股）的營收來源；自建發電占 {pct(gen[3] / tot[3])}。2028 年 ${fmt(tot[4], 0)}B，2029 年 ${fmt(tot[5], 0)}B、2030 年 ${fmt(tot[6], 0)}B 都低於它；這兩年的年新增 GW 含折減假設（見圖 2）。（推論）依這條路徑，供應鏈 2028 年以後的成長要靠每 GW 內容價值上升，不是靠 GW 數量。",
    bar_chart([str(y) for y in YA], [{"name": "IT 設備", "y": it}, {"name": "廠房與機電", "y": fac, "color": C[2]}, {"name": "自建發電", "y": gen, "color": C[3]}], "十億美元／年", stacked=True, split=2),
    "全市場（含中國與其他業者）年新增 GW × 每 GW 建置成本，依 Tokenomics 的每 GW 成本結構拆成 IT 設備與廠房；自建發電用本層自己的參數。2029、2030 年的年新增 GW 已扣政治與融資折減（模型假設，見圖 2 說明）。",
    f"{SN}：WIF_Spend_it_sum_&lt;年&gt;、WIF_Spend_fac_sum_&lt;年&gt;、WIF_Spend_self_gen_&lt;年&gt;。"))

# ---------- 表1 市場 GW 逐年
rows = []
for i, y in enumerate(YA):
    lo, hi = N.get(f"WIF_Evidence_Lo_{y}"), N.get(f"WIF_Evidence_Hi_{y}")
    if lo not in ("", None):
        reg(P, "表1", f"證據比例低 {y}", lo, f"WIF_Evidence_Lo_{y}"); reg(P, "表1", f"證據比例高 {y}", hi, f"WIF_Evidence_Hi_{y}")
    rows.append([str(y), fmt(ye[i], 1), fmt(add[i], 1), fmt(site[i], 1), fmt(ye[i] - site[i], 1),
                 f"{pct(ev[y])}（{pct(lo)}–{pct(hi)}）" if y in ev else "—"])
cards.append(card("t1", "表 1｜市場 GW 逐年", "圖 1、圖 2 的數字",
    f"2026–2028 三年合計新增 <b>{fmt(sum(add[2:5]), 0)} GW</b>，是 2025 年底存量的 {fmt(sum(add[2:5]) / ye[1], 1)} 倍。2025 年底比 2024 年底多 {fmt(ye[1] - ye[0], 1)} GW，大於當年新增 {fmt(add[1], 1)} GW，差額推測是模型在這兩年新納入統計的既有存量（快照沒有明寫），2024 年底的數字與之後口徑不連續；2026 年起年底差額就等於年新增。",
    table(["年", "年底上線（GW）", "年新增（GW）", "站點清單與公司目標的年底上線（GW）", "差距（GW）", "新增量的證據比例（低–高）"], rows),
    "差距＝基準路徑 − 站點清單與公司目標（後者的組成見圖 1 說明：含中國的第三方推估與 CoreWeave 等公司目標，不全是已查證園區）。證據比例只有 2026–2030 年有值。",
    f"{SN}：WIF_MktGW_YE_*、WIF_MktGW_Add_*、WIF_MktGW_YE_A_D0_SiteOnly_*、WIF_Evidence_*（含 _Lo／_Hi）。"))

# ---------- 表2 資金缺口逐年
cum = S("表2", "累計尚未安排", "WIF_Gap_CumUnarranged_A_D0_Y", YG)
bb = S("表2", "股票買回與股利（備忘）", "WIF_Gap_Buyback_Y", YG)
rows = [[str(y), fmt(need_ai[i], 0), fmt(need_non[i], 0), fmt(need[i], 0), fmt(ocf[i], 0),
         f'<span class="{"bad" if short[i] > 0 else "good"}">{fmt(short[i], 0)}</span>', fmt(cum[i], 0) if cum[i] is not None else "—", fmt(bb[i], 0)] for i, y in enumerate(YG)]
cmax = max(c for c in cum if c is not None)
cards.append(card("t2", "表 2｜資金缺口逐年", "圖 3 的數字，加上累計缺口",
    f"扣掉期初帳上現金後，累計尚未安排的資金在 {YG[cum.index(cmax)]} 年達到高點 <b>${fmt(cmax, 0)}B</b>。2026–2030 年每年還有約 ${fmt(min(bb[2:]), 0)}–{fmt(max(bb[2:]), 0)}B 的買回與股利可以挪用，但 2026–{YG[cum.index(cmax)]} 年累計只有 ${fmt(sum(bb[2:cum.index(cmax) + 1]), 0)}B，補不滿高點的缺口；要靠停掉買回之外再對外融資。注意 2024、2025 兩列的營業現金流只涵蓋部分公司（各缺 {N['WIF_Gap_OCFMissing_2024']}、{N['WIF_Gap_OCFMissing_2025']} 家的資料），這兩年的現金流與尚需新融資不能和資本支出直接相比。",
    table(["年", "AI 資料中心資本支出", "非 AI 資本支出", "需要合計", "營業現金流", "當年尚需新融資（正＝不夠）", "累計尚未安排", "買回與股利（備忘，未扣）"], rows),
    f"單位：十億美元。當年尚需新融資＝需要合計 − 營業現金流 − 融資租賃來源（2026 年起）；2024、2025 兩年另外扣掉已觀察到的外部融資（{fmt(R('表2', '已觀察外部融資 2024', 'WIF_Gap_ExtObs_2024'), 0)}、{fmt(R('表2', '已觀察外部融資 2025', 'WIF_Gap_ExtObs_2025'), 0)}），所以是負值。期初現金取各家最近一期財報，日期不完全相同。累計尚未安排＝2026 年起累計尚需新融資 − 期初現金；負值代表現金還有剩。",
    f"{SN}：WIF_Gap_*_A_D0_&lt;年&gt;、WIF_Gap_OCF_*、WIF_Gap_CumUnarranged_A_D0_*、WIF_Gap_Buyback_*。"))

# ---------- 表3 11 家 2027
rows = []
for k, lab in PL:
    g = N[f"WIF_Gap_Player_{k}_2027_Gap"]
    rows.append([lab, fmt(R("表3", f"{lab} 2027年底GW", f"WIF_PlayerGW_YE_{k}_2027"), 1), fmt(R("表3", f"{lab} 2027 AI資本支出", f"WIF_Gap_Player_{k}_2027_CapexAI"), 0),
                 fmt(R("表3", f"{lab} 2027 非AI資本支出", f"WIF_Gap_Player_{k}_2027_CapexNonAI"), 0), fmt(R("表3", f"{lab} 2027 營業現金流", f"WIF_Gap_Player_{k}_2027_OCF"), 0),
                 f'<span class="{"bad" if g > 0 else "good"}">{fmt(g, 0)}</span>', fmt(R("表3", f"{lab} 期初現金", f"WIF_Gap_PlayerCash_{k}"), 0),
                 esc(reg(P, "表3", f"{lab} 判讀", N[f"WIF_Gap_PlayerVerdict_{k}"], f"WIF_Gap_PlayerVerdict_{k}"))])
cards.append(card("t3", "表 3｜11 家逐家（2027 年）", "每一家 2027 年要花多少、賺多少、缺多少？",
    "判讀分兩型：「Anthropic 型」＝幾年後現金流轉正，缺口是暫時的；「OpenAI 型」＝預測期內多數年份仍要靠外部融資。這是模型給的分類，各家程度不同（例如 SpaceX／xAI 到 2030 年轉為有餘，WhiteFiber 金額很小）。<b>被歸為 OpenAI 型的五家（CoreWeave、Nebius、WhiteFiber、SpaceX／xAI、OpenAI）是融資市場轉緊時最先受影響的。</b>判讀欄裡的「轉正」指現金流轉正，也就是缺口轉為負值（有餘）。",
    table(["玩家", "2027 年底 GW", "AI 資本支出", "非 AI 資本支出", "營業現金流（OpenAI、Anthropic 為自由現金流）", "缺口（正＝不夠）", "期初現金（各家最近一期財報，日期不同）", "模型判讀"], rows),
    "金額單位：十億美元。OpenAI 與 Anthropic 向雲端業者租用算力，GW 計在擁有者（出租方）身上，所以自有 GW 與 AI 資本支出為 0 或很小。這兩家的現金流欄是各自模型的自由現金流（已扣自有資本支出），其餘九家是營業現金流。",
    f"{SN}：WIF_PlayerGW_YE_*、WIF_Gap_Player_*_2027_*、WIF_Gap_PlayerCash_*、WIF_Gap_PlayerVerdict_*。"))

# ---------- 表4 各玩家年底 GW
yy = [2025, 2026, 2027, 2028, 2030]
rows = []
for k, lab in PL + REST:
    v = [R("表4", f"{lab} 年底GW {y}", f"WIF_PlayerGW_YE_{k}_{y}") or 0 for y in yy]
    rows.append([lab] + [fmt(x, 1) for x in v] + [pct(v[2] / ye[3])])
_sum = [sum(N.get(f"WIF_PlayerGW_YE_{k}_{y}") or 0 for k, _ in PL + REST) for y in yy]
_dif = [ye[YA.index(y)] - x for y, x in zip(yy, _sum)]
if max(abs(d) for d in _dif) > 0.05:
    for y, d in zip(yy, _dif):
        reg(P, "表4", f"未分配到各玩家 {y}", d, f"WIF_MktGW_YE_{y} − 各玩家 WIF_PlayerGW_YE_*_{y} 加總")
    rows.append(["未分配到各玩家（合計 − 各列加總）"] + [fmt(d, 1) for d in _dif] + ["—"])
rows.append(["全市場合計"] + [fmt(ye[YA.index(y)], 1) for y in yy] + ["100%"])
top4 = sum(N[f"WIF_PlayerGW_YE_{k}_2027"] for k in ("msft", "googl", "amzn", "meta")) / ye[3]
reg(P, "表4", "四大雲端 2027 占比", top4, "四家 WIF_PlayerGW_YE_*_2027 合計 ÷ WIF_MktGW_YE_2027")
cards.append(card("t4", "表 4｜誰擁有這些 GW", "各玩家年底擁有多少 GW（以擁有者計）？",
    f"2027 年底四大雲端業者（Microsoft、Alphabet、Amazon、Meta）合計占全市場 <b>{pct(top4)}</b>，中國業者占 {pct(N['WIF_PlayerGW_YE_cn_2027'] / ye[3])}。",
    table(["玩家", "2025", "2026", "2027", "2028", "2030", "2027 占比"], rows),
    "單位：年底上線 IT GW。以擁有資料中心的一方計算，租給別人用的也算在擁有者。",
    f"{SN}：WIF_PlayerGW_YE_&lt;玩家&gt;_&lt;年&gt;、WIF_MktGW_YE_&lt;年&gt;。"))

# ---------- 表5 資金來源結構（最新一期實績）
rows = []
COV = {}
for k, lab in PL:
    ys = sorted({n.split("_")[3] for n in N if n.startswith(f"WIF_Funding_{k}_")})
    if not ys:
        continue
    y = ys[-1]
    g = lambda f: R("表5", f"{lab} {y} {f}", f"WIF_Funding_{k}_{y}_{f}")
    cap, o, ext, ep = g("capex"), g("ocf"), g("gross_ext"), g("gross_ext_pct")
    cov = reg(P, "表5", f"{lab} {y} 營業現金流÷資本支出", o / cap, f"WIF_Funding_{k}_{y}_ocf ÷ WIF_Funding_{k}_{y}_capex") if (o is not None and cap) else None
    COV[lab] = cov
    rows.append([lab, y, fmt(cap, 1) if cap is not None else "—", fmt(o, 0) if o is not None else "—", pct(cov) if cov is not None else "—", fmt(ext, 0) if ext is not None else "—",
                 (fmt(ep, 2) + " 倍") if ep is not None else "—"])
hi = [r for r in rows if r[6] != "—" and float(r[6].split()[0]) > 1]
_cv = sorted(((l, v) for l, v in COV.items() if v is not None), key=lambda x: -x[1])
cv_hi = [(l, v) for l, v in _cv if v >= 0.8]; cv_mid = [(l, v) for l, v in _cv if 0.5 <= v < 0.8]; cv_lo = [(l, v) for l, v in _cv if v < 0.5]
cv_na = [r[0] for r in rows if COV.get(r[0]) is None and r[2] != "—"]
_j = lambda xs: "、".join(f"{l} {pct(v)}" for l, v in xs)
cards.append(card("t5", "表 5｜已經發生的融資", "到目前為止，各家實際向外面借了或募了多少錢？",
    f"判斷誰在「用別人的錢蓋」要看營業現金流付得起多少資本支出，不是看募了多少：<b>{_j(cv_lo)}</b> 主要靠外部資金；{_j(cv_mid)} 有一部分要靠外部資金；{_j(cv_hi)} 仍以自有現金流為主" + (f"（{'、'.join(cv_na)} 缺營業現金流資料）" if cv_na else "") + f"。外部融資毛額超過資本支出的有 {'、'.join(r[0] for r in hi)}，但毛額未必用在資本支出：例如 Alphabet 募資毛額是資本支出的 {fmt(N['WIF_Funding_googl_' + [r[1] for r in rows if r[0] == 'Alphabet'][0] + '_gross_ext_pct'], 2)} 倍，營業現金流卻已付得起 {pct(COV['Alphabet'])}。各家「最新一期」涵蓋的月份不同（有的是上半年、有的是前三季），比例只能看量級。",
    table(["玩家", "最新年度", "資本支出", "營業現金流", "營業現金流 ÷ 資本支出", "外部融資毛額（舉債＋增資＋租賃與合資）", "外部融資毛額 ÷ 資本支出"], rows),
    "金額單位：十億美元。這是財報與公告的實績（不是模型路徑）；各家「最新年度」涵蓋的期間不同（有的是完整財年，有的只到已公布的季度），不宜橫向比較。外部融資毛額未扣還款，也未必用於資本支出（可能用於買回、併購或留作現金）。",
    f"{SN}：WIF_Funding_&lt;玩家&gt;_&lt;年&gt;_capex／ocf／gross_ext／gross_ext_pct。"))

lead = [f"<b>規模</b>：全球 AI 資料中心 2025 年底 {fmt(ye[1], 0)} GW，基準路徑 2028 年底 {fmt(ye[4], 0)} GW；年新增 2028 年 {fmt(a2[2], 1)} GW，2029、2030 年扣掉模型假設的政治與融資折減後是 {fmt(a2[3], 1)}、{fmt(a2[4], 1)} GW（模型區間 {fmt(plo[2029], 1)}–{fmt(phi[2029], 1)}、{fmt(plo[2030], 1)}–{fmt(phi[2030], 1)} GW），基準是高原不是加速。",
        f"<b>錢</b>：11 家主要玩家 {sy[0]}–{sy[-1]} 年營業現金流不夠付資本支出，單年缺口最高 ${fmt(max(short), 0)}B；2027 年缺口最大的是 {gs[0][0]}、{gs[1][0]}；大型雲端業者中 Alphabet、Amazon、Meta 也有缺口，但相對其現金流不大。",
        f"<b>最該追蹤</b>：當年新增的 GW 中有證據支撐的比例（模型估計），2027 年約一半（{pct(ev[2027])}），2029 年以後只剩約兩成（{pct(ev[2029])}）。每季看大廠資本支出指引與新站點公告，確認「推估」的部分有沒有變成「有證據」。"]
tiles = [("2025 年底上線", fmt(ye[1], 1), "GW", "全市場"), ("2028 年底上線", fmt(ye[4], 0), "GW", "基準路徑"), ("2027 年資金缺口", f"${fmt(short[3], 0)}B", "", "11 家合計"), ("2027 證據比例", pct(ev[2027]), "", "新增 GW 中有證據的部分")]
navs = [("c1", "圖1 規模"), ("c2", "圖2 新增與證據"), ("c3", "圖3 錢夠不夠"), ("c4", "圖4 誰缺錢"), ("c5", "圖5 錢流向"), ("t1", "表1 GW逐年"), ("t2", "表2 缺口逐年"), ("t3", "表3 11家"), ("t4", "表4 誰擁有"), ("t5", "表5 已發生融資")]
foot = f"資料：Wattonomics {VER} 快照（{D['source']['file']}）。本頁所有數字由程式自快照讀出或換算，未手寫。只呈現基準路徑（證據比例另附低、高區間）。"
out = page("Wattonomics｜全市場要蓋多少 GW、錢夠不夠", "第 1 層：把 Tokenomics 的 1 GW 放大到全市場。讀法：先看 5 張圖，再看 5 張表；每張下方可展開看算法與來源。", lead, tiles, cards, foot, navs, meta_line(P, [("Wattonomics", D["source"]["file"])]))
open(sys.argv[1], "w").write(out)
write_ledger(sys.argv[2])
print("ok", len(LEDGER))
