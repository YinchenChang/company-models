"""Robonomics 閱讀頁：實體 AI（人形機器人、Robotaxi、智慧車、倉儲）的單位經濟跨過商業化門檻了沒。
資料：company-models physical_ai/lines/*/dist/ 各線單位經濟模型現行成品的「下游取數」表（計算程式的輸出）。"""
import os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # repo 根目錄
import glob, os, sys
import openpyxl
from lib import *

P = "Robonomics"
PA = os.path.join(ROOT, "physical_ai/lines/")


def load(d):
    f = sorted(glob.glob(PA + d + "/dist/*.xlsx"))[-1]
    ws = openpyxl.load_workbook(f, data_only=True)["下游取數"]
    return os.path.basename(f), [r for r in ws.iter_rows(values_only=True) if any(c is not None for c in r)]


FH, HUM = load("humanoid")
FR, RT = load("robotaxi")
FS, SC = load("smart_car")
FW, WH = load("warehouse")
H = {r[0]: r for r in HUM if isinstance(r[0], str) and isinstance(r[3], (int, float))}
T = {r[0]: r for r in RT if isinstance(r[0], str) and isinstance(r[3], (int, float))}
W_ = {r[0]: r for r in WH if isinstance(r[0], str) and isinstance(r[3], (int, float))}
S = {(r[0], r[1]): r for r in SC if isinstance(r[0], str) and isinstance(r[3], (int, float))}


def g(tab, key, fig, label, col=3, src=""):
    v = tab[key][col]
    if v is None:
        return None
    return reg(P, fig, f"{label}（{['', '', '低', '基準', '高'][col]}）", v, f"{src}｜下游取數｜{key if isinstance(key, str) else '／'.join(map(str, key))}")


def tri(tab, key, fig, label, src):
    a = [g(tab, key, fig, label, c, src) for c in (2, 3, 4)]
    return a[1], min(a), max(a)


cards = []

# ---------- 圖1 人形每台 BOM 路徑
ys = [2026, 2028, 2030, 2035]
bom = [tri(H, f"HUM_BOM_{y}", "圖1", f"人形每台BOM {y}", FH) for y in ys]
req = g(H, "HUM_BOM_REQ", "圖1", "回本門檻所需BOM", 3, FH)
pay = g(H, "HUM_PAYBACK_2026", "圖1", "2026 對美國工人回本期（年）", 3, FH)
price26 = g(H, "HUM_PRICE_2026", "圖1", "2026 每台售價", 3, FH)
crs = tri(H, "HUM_CROSS_YEAR", "圖1", "人形回本期跨過門檻的年份", FH)
cross = int(crs[0])
cards.append(card("c1", "圖 1｜人形機器人成本", "一台人形機器人的零件成本，什麼時候降到「買得划算」？",
    f"2026 年全尺寸人形機器人每台零件成本（BOM）約 <b>${fmt(bom[0][0] / 1000, 0)}K</b>、售價約 ${fmt(price26 / 1000, 0)}K，取代一名美國工人要 <b>{fmt(pay, 1)} 年</b>回本。模型的回本門檻是 3 年。在 2026 年其他條件不變下，BOM 要降到 <b>${fmt(req / 1000, 1)}K</b> 才達標；模型算出的跨過年份是基準 <b>{cross} 年</b>（低出貨情境 {int(g(H, 'HUM_CROSS_YEAR', '圖1', '跨過年份（低出貨情境）', 2, FH))} 年、高出貨情境 {int(g(H, 'HUM_CROSS_YEAR', '圖1', '跨過年份（高出貨情境）', 4, FH))} 年），圖上 2028 年那一點（${fmt(bom[1][0] / 1000, 0)}K）已低於門檻線。2026 年的區間極寬（${fmt(bom[0][1] / 1000, 0)}K–{fmt(bom[0][2] / 1000, 0)}K），主因是關鍵零件（滾柱絲杠、靈巧手）的量產價格還沒有定論。",
    line_chart([str(y) for y in ys], [{"name": "每台 BOM（基準）", "y": [b[0] / 1000 for b in bom], "band": ([b[1] / 1000 for b in bom], [b[2] / 1000 for b in bom]), "label_pts": [0, 1, 2, 3]}], "千美元／台", ref=(req / 1000, f"回本門檻 {fmt(req / 1000, 1)}K"), split=1),
    "BOM＝全尺寸人形機器人（Optimus 第二代這一類）的硬體零件成本，不含軟體。回本期＝售價 ÷（取代人工每年省下的薪資 × 相對生產力 − 每年運維）。色帶是低與高的範圍：2026 年是全部輸入同時取低或取高，2028 年起是低、高出貨情境（出貨少則成本降得慢，BOM 較高）。回本門檻所需 BOM 是在 2026 年其他輸入不變下反推，之後各年的門檻會跟著售價與生產力假設變動，圖上的門檻線只是參考。橫軸四個年份不等距（2030 到 2035 被壓縮）。",
    f"{FH}｜下游取數：HUM_BOM_2026／2028／2030／2035、HUM_BOM_REQ、HUM_PAYBACK_2026、HUM_PRICE_2026。"))

# ---------- 圖2 人形出貨量
y2 = list(range(2026, 2034))
ship = [tri(H, f"SHIP_{y}", "圖2", f"全球人形出貨 {y}", FH) for y in y2]
cards.append(card("c2", "圖 2｜人形機器人出貨量", "全球人形機器人一年出貨多少台？",
    f"基準情境從 2026 年 <b>{fmt(ship[0][0] / 1e4, 1)} 萬台</b>增加到 2030 年 <b>{fmt(ship[4][0] / 1e4, 0)} 萬台</b>、2033 年 {fmt(ship[7][0] / 1e4, 0)} 萬台；2030 年的低到高情境是 {fmt(ship[4][1] / 1e4, 0)}–{fmt(ship[4][2] / 1e4, 0)} 萬台，差距超過四倍。<b>出貨量含小型機</b>，真正決定零組件需求的是全尺寸機何時進工廠量產。",
    line_chart([str(y) for y in y2], [{"name": "全球出貨（基準）", "y": [s[0] / 1e4 for s in ship], "band": ([s[1] / 1e4 for s in ship], [s[2] / 1e4 for s in ship]), "label_pts": [0, 2, 4, 7]}], "萬台／年", split=1),
    "全球全部人形機器人出貨，含小型機。色帶為低、高情境。2026 年為當年估計，其後為情境路徑。",
    f"{FH}｜下游取數：SHIP_2026–SHIP_2033。"))

# ---------- 圖3 Robotaxi 每英里
y3 = list(range(2026, 2033))
price = [g(T, f"RT_PRICE_{y}", "圖3", f"Robotaxi 每英里實收價格 {y}", 3, FR) for y in y3]
way = [g(T, f"RT_CPM_WAYMO_{y}", "圖3", f"Waymo 每英里全成本 {y}", 3, FR) for y in y3]
tsl = [g(T, f"RT_CPM_TSLA_MY_{y}", "圖3", f"Tesla Model Y 每英里全成本 {y}", 3, FR) for y in y3]
human = g(T, "RT_PRICE_HUMAN", "圖3", "人類叫車每英里價格", 3, FR)
own = g(T, "RT_PRICE_OWN_AVG", "圖3", "自有新車每英里全成本", 3, FR)
cw = next((y for y, c, p in zip(y3, way, price) if c <= p), None)
ct = next((y for y, c, p in zip(y3, tsl, price) if c <= p), None)
# 各家自己的定價（模型只給偶數年）：對自家定價比，到 2032 年跨過了沒
yo = [2026, 2028, 2030, 2032]
opw = {y: g(T, f"RT_OPPRICE_WAYMO_{y}", "圖3", f"Waymo 自家定價 {y}", 3, FR) for y in yo}
opt = {y: g(T, f"RT_OPPRICE_TSLA_MY_{y}", "圖3", f"Tesla（Model Y）自家定價 {y}", 3, FR) for y in yo}
assert all(way[y3.index(y)] > opw[y] for y in yo) and all(tsl[y3.index(y)] > opt[y] for y in yo), "圖3：對自家定價已有一家跨過，重點句要改"
assert cw is not None and ct is not None
mw = reg(P, "圖3", f"Waymo {cw} 年全成本低於全美平均價格的幅度", 1 - way[y3.index(cw)] / price[y3.index(cw)], f"1 − RT_CPM_WAYMO_{cw} ÷ RT_PRICE_{cw}")
mt = reg(P, "圖3", f"Tesla {ct} 年全成本低於全美平均價格的幅度", 1 - tsl[y3.index(ct)] / price[y3.index(ct)], f"1 − RT_CPM_TSLA_MY_{ct} ÷ RT_PRICE_{ct}")
assert mw < 0.02 and mt < 0.02, "圖3：跨過幅度不再低於 2%，重點句要改"
opx_w = g(T, "RT_OPEX_WAYMO_2026", "圖3", "Waymo 每英里營運成本 2026", 3, FR); opx_t = g(T, "RT_OPEX_TSLA_MY_2026", "圖3", "Tesla（Model Y）每英里營運成本 2026", 3, FR)
cards.append(card("c3", "圖 3｜Robotaxi 每英里（主指標）", "Robotaxi 每英里的成本，什麼時候低於收得到的價格？",
    f"2026 年 Waymo 每付費英里全成本約 <b>${fmt(way[0], 0)}</b>、Tesla 約 ${fmt(tsl[0], 0)}，都遠高於每英里實收價格 ${fmt(price[0], 2)}（縱軸是對數刻度）。依基準路徑，Tesla（現行 Model Y 車型）約在 <b>{ct} 年</b>、Waymo 約在 <b>{cw} 年</b>成本降到全美平均價格以下，但兩者跨過時都只低不到 2%（Tesla {pct(mt, 1)}、Waymo {pct(mw, 1)}），對假設非常敏感。而且這是對全美平均價格比：若改用模型裡各家自己較低的定價來比（2032 年 Waymo ${fmt(opw[2032], 2)}、Tesla ${fmt(opt[2032], 2)}），<b>兩家到 2032 年都還沒跨過</b>（2032 年全成本 Waymo ${fmt(way[-1], 2)}、Tesla ${fmt(tsl[-1], 2)}）。2026 年全成本與營運成本的差距很大（Waymo ${fmt(way[0], 0)} 對 ${fmt(opx_w, 2)}），顯示目前的成本主要是研發攤提等固定費用，要靠車隊規模攤薄。人類叫車現在每英里 ${fmt(human, 2)}，自己開車 ${fmt(own, 2)}：<b>要搶到自有車的里程，價格得再降一大截。</b>",
    line_chart([str(y) for y in y3], [{"name": "Waymo 全成本", "y": way}, {"name": "Tesla 全成本", "y": tsl}, {"name": "每英里實收價格", "y": price, "color": "#191919", "dash": True}], "美元／付費英里（對數）", log=True, split=1),
    "全成本＝每付費英里的車輛折舊與營運成本，加上研發攤提與平台抽成。實收價格是全美營運商平均（名目、不含小費），基準路徑逐年下降；模型另有各家自己的定價（只給 2026、2028、2030、2032 年），若用它比，Waymo 與 Tesla 到 2032 年都仍未跨過。Tesla 用的是現行 Model Y 車型的序列。奇數年是模型錨點之間的內插值。低與高情境的範圍非常寬（見表 3），尤其 Tesla。",
    f"{FR}｜下游取數：RT_PRICE_&lt;年&gt;、RT_CPM_WAYMO_&lt;年&gt;、RT_CPM_TSLA_MY_&lt;年&gt;、RT_PRICE_HUMAN、RT_PRICE_OWN_AVG。"))

# ---------- 圖4 Robotaxi 滲透率
y4 = list(range(2026, 2036))
pen = [tri(T, f"RT_PEN_{y}", "圖4", f"Robotaxi 滲透率 {y}", FR) for y in y4]
cards.append(card("c4", "圖 4｜Robotaxi 滲透率", "美國叫車市場有多少趟會變成 Robotaxi？",
    f"2026 年 Robotaxi 占美國叫車趟數約 <b>{pct(pen[0][0], 1)}</b>；基準情境 2030 年 <b>{pct(pen[4][0])}</b>、2035 年 {pct(pen[9][0])}。2030 年的低到高情境是 {pct(pen[4][1])}–{pct(pen[4][2])}：<b>方向明確，速度的不確定性很大</b>，取決於監理開放的城市數與圖 3 的成本下降速度。",
    line_chart([str(y) for y in y4], [{"name": "滲透率（基準）", "y": [p[0] * 100 for p in pen], "band": ([p[1] * 100 for p in pen], [p[2] * 100 for p in pen]), "label_pts": [0, 2, 4, 9]}], "% 美國叫車趟數", split=1),
    "滲透率＝Robotaxi 趟數 ÷ 叫車總趟數（分母由 Uber 與 Lyft 推估，含加拿大；2026 年為年中年化值）。只算替代既有叫車的部分，不含因降價誘發的新需求。色帶為低、高情境。",
    f"{FR}｜下游取數：RT_PEN_2026–RT_PEN_2035。"))

# ---------- 圖5 FSD 活躍數
y5 = [2026, 2027, 2028, 2030, 2032]
fsd = [tri(S, ("FSD 活躍數（年末，含早期買斷）", y), "圖5", f"FSD 活躍數 {y}", FS) for y in y5]
ad26 = g(S, ("FSD 採用率（活躍÷在用車隊）", 2026), "圖5", "FSD 採用率 2026", 3, FS)
ad30 = g(S, ("FSD 採用率（活躍÷在用車隊）", 2030), "圖5", "FSD 採用率 2030", 3, FS)
rev26 = g(S, ("FSD 年末年化營收", 2026), "圖5", "FSD 年化營收 2026", 3, FS)
rev30 = g(S, ("FSD 年末年化營收", 2030), "圖5", "FSD 年化營收 2030", 3, FS)
cards.append(card("c5", "圖 5｜Tesla FSD", "有多少 Tesla 車主在用 FSD？",
    f"2026 年底 FSD 活躍用戶估計約 <b>{fmt(fsd[0][0], 2)} 百萬</b>，占在用車隊 <b>{pct(ad26)}</b>，年化營收約 ${fmt(rev26, 1)}B。基準情境 2030 年 {fmt(fsd[3][0], 1)} 百萬（採用率 {pct(ad30)}）、年化營收 ${fmt(rev30, 1)}B。<b>在本頁涵蓋的幾條線中，FSD 是唯一已有經常性軟體營收的產品</b>（活躍用戶含早期一次買斷的車主，年化營收只算訂閱），採用率是最直接的追蹤指標。",
    line_chart([str(y) for y in y5], [{"name": "FSD 活躍用戶（基準）", "y": [f[0] for f in fsd], "band": ([f[1] for f in fsd], [f[2] for f in fsd]), "label_pts": [0, 2, 3, 4]}], "百萬用戶（年末）", split=1),
    "活躍用戶＝訂閱加上早期買斷，為 Tesla 揭露口徑。採用率＝活躍用戶 ÷ Tesla 全球在用車隊。年化營收＝（活躍 − 買斷戶）× 混合月費 × 12。橫軸年份不等距（2028 之後每兩年一點）。",
    f"{FS}｜下游取數：FSD 活躍數、FSD 採用率、FSD 年末年化營收。"))

# ---------- 表1 人形單位經濟
def row(tab, key, lab, unit, d, src, fig):
    b, lo, hi = tri(tab, key, fig, lab, src) if tab[key][2] is not None else (g(tab, key, fig, lab, 3, src), None, None)
    return [lab, fmt(b, d) + " " + unit, f"{fmt(lo, d)}–{fmt(hi, d)}" if lo is not None else "未給區間"]
rows = [row(H, "HUM_BOM_2026", "每台 BOM（2026）", "美元", 0, FH, "表1"), row(H, "HUM_MFG_2026", "每台製造成本", "美元", 0, FH, "表1"),
        row(H, "HUM_PRICE_2026", "每台出廠售價", "美元", 0, FH, "表1"), row(H, "HUM_PAYBACK_2026", "對美國工人的回本期", "年", 1, FH, "表1"),
        row(H, "HUM_BOM_REQ", "達回本門檻所需的 BOM", "美元", 0, FH, "表1"), row(H, "HUM_PROD_REQ", "現價下達門檻所需的相對生產力", "倍（一名工人＝1）", 2, FH, "表1"),
        row(H, "HUM_ACT_SHARE", "致動器占 BOM（比例，0.64＝64%）", "", 2, FH, "表1"),
        row(H, "HUM_BOM_2030", "每台 BOM（2030）", "美元", 0, FH, "表1"), row(H, "HUM_PRICE_2030", "每台售價（2030）", "美元", 0, FH, "表1")]
prodreq = H["HUM_PROD_REQ"][3]
cards.append(card("t1", "表 1｜人形機器人單位經濟", "一台人形機器人：成本、售價、回本",
    f"除了降成本，另一條路是提高生產力：以現在的售價，機器人只要做到一名工人 <b>{pct(prodreq)}</b> 的產出就達到回本門檻。<b>所以關鍵不只是 BOM，而是機器人實際能做多少事</b>；這一項目前沒有公開的量產實測數字。",
    table(["項目", "基準", "區間（低與高情境）"], rows),
    "致動器（減速機、絲杠、馬達等關節零件）占 BOM 以比例表示。區間的定義分兩種，不能直接比寬窄：2026 年各列是全部輸入同時取低或取高的極端值；「每台 BOM（2030）」「每台售價（2030）」兩列是低、高出貨情境的學習曲線結果（出貨少則 BOM 與售價較高），（推論）沒有同時把零件單價取極端值，所以看起來比 2026 年窄得多。",
    f"{FH}｜下游取數。"))

# ---------- 表2 人形零件價值
PARTS = [("V_HARMONIC", "諧波減速機"), ("V_ROLLER_SCREW", "行星滾柱絲杠"), ("V_MOTOR", "無框力矩馬達")]
rows = []
bom26 = H["HUM_BOM_2026"][3]
for k, lab in PARTS:
    b, lo, hi = tri(H, k, "表2", f"{lab} 每台價值", FH)
    rows.append([lab, fmt(b, 0), f"{fmt(lo, 0)}–{fmt(hi, 0)}", pct(reg(P, "表2", f"{lab} 占BOM", b / bom26, f"{k} ÷ HUM_BOM_2026"))])
for k, lab, mult_key in [("P_HAND", "靈巧手（每隻單價）", None), ("P_FT_SENSOR", "六維力感測器（每顆單價）", None), ("P_COMPUTE", "主控運算", None)]:
    b, lo, hi = tri(H, k, "表2", lab, FH)
    rows.append([lab, fmt(b, 0), f"{fmt(lo, 0)}–{fmt(hi, 0)}", "—"])
qh = g(H, "Q_HARMONIC_AVG_2026", "表2", "全球平均每台諧波減速機用量 2026", 3, FH); qhf = g(H, "Q_ROTARY", "表2", "全尺寸每台諧波減速機用量", 3, FH)
qs = g(H, "Q_SCREW_AVG_2026", "表2", "全球平均每台滾柱絲杠用量 2026", 3, FH); qsf = g(H, "Q_ROLLER_SCREW", "表2", "全尺寸每台線性關節數", 3, FH)
hm = {y: g(H, f"HARM_MKT_{y}", "表2", f"人形用諧波減速機市場 {y}（百萬美元）", 3, FH) for y in (2026, 2030)}
sm = {y: g(H, f"SCREW_MKT_{y}", "表2", f"人形用滾柱絲杠市場 {y}（百萬美元）", 3, FH) for y in (2026, 2030)}
over = [reg(P, "表2", f"{lab} {y} 直接相乘÷模型市場規模", H[vk][3] * H[f"SHIP_{y}"][3] / 1e6 / m[y], f"{vk} × SHIP_{y} ÷ {mk}_{y}")
        for vk, mk, lab, m in (("V_HARMONIC", "HARM_MKT", "諧波減速機", hm), ("V_ROLLER_SCREW", "SCREW_MKT", "滾柱絲杠", sm)) for y in (2026, 2030)]
assert min(over) > 1.5, "表2：直接相乘不再明顯高估，導言要改"
cards.append(card("t2", "表 2｜錢落在哪些零件", "一台人形機器人裡，各關鍵零件值多少錢？",
    f"以基準值看，單台價值最高的是{max(rows[:3], key=lambda r: float(r[1].replace(',', '')))[0]}（高情境下不一定）。三種關節零件合計（基準）約占 BOM 的 {pct(sum(H[k][3] for k, _ in PARTS) / bom26)}。這些是台、日、中零組件供應商（減速機、絲杠、馬達）的營收來源。<b>市場規模不能用本表的每台價值直接乘圖 2 的出貨量</b>：本表是全尺寸機，圖 2 的出貨含小型機，全球平均每台用量低得多（2026 年諧波減速機平均每台 {fmt(qh, 1)} 顆，全尺寸 {fmt(qhf, 0)} 顆；滾柱絲杠 {fmt(qs, 1)} 支對 {fmt(qsf, 0)} 支），單價也逐年下降。模型自己算的人形用市場規模（基準）：諧波減速機 2026 年 ${fmt(hm[2026], 0)}M、2030 年 ${fmt(hm[2030], 0)}M；滾柱絲杠 ${fmt(sm[2026], 0)}M、${fmt(sm[2030], 0)}M。直接相乘算出來會是模型值的 {fmt(min(over), 1)}–{fmt(max(over), 1)} 倍。",
    table(["零件", "每台價值（美元，基準）", "低–高", "占 2026 年 BOM"], rows),
    "前三列是每台用量 × 單價；後三列只列單價。",
    f"{FH}｜下游取數：V_HARMONIC、V_ROLLER_SCREW、V_MOTOR、P_HAND、P_FT_SENSOR、P_COMPUTE、HUM_BOM_2026。"))

# ---------- 表3 Robotaxi 每英里
rows = []
for i, y in enumerate(y3):
    wl, wh = g(T, f"RT_CPM_WAYMO_{y}", "表3", f"Waymo 全成本 {y}", 2, FR), g(T, f"RT_CPM_WAYMO_{y}", "表3", f"Waymo 全成本 {y}", 4, FR)
    tl, th = g(T, f"RT_CPM_TSLA_MY_{y}", "表3", f"Tesla 全成本 {y}", 2, FR), g(T, f"RT_CPM_TSLA_MY_{y}", "表3", f"Tesla 全成本 {y}", 4, FR)
    wo = g(T, f"RT_OPEX_WAYMO_{y}", "表3", f"Waymo 單位營運成本 {y}", 3, FR)
    rows.append([str(y), fmt(price[i], 2), f"{fmt(way[i], 2)}（{fmt(wl, 1)}–{fmt(wh, 1)}）", fmt(wo, 2), f"{fmt(tsl[i], 2)}（{fmt(tl, 1)}–{fmt(th, 1)}）",
                 f'<span class="{"good" if way[i] <= price[i] else "bad"}">{"是" if way[i] <= price[i] else "否"}</span>／<span class="{"good" if tsl[i] <= price[i] else "bad"}">{"是" if tsl[i] <= price[i] else "否"}</span>'])
cards.append(card("t3", "表 3｜Robotaxi 每英里逐年", "圖 3 的數字，加上只算營運成本的版本",
    f"只看每英里的營運成本（不攤研發與總部），Waymo 2026 年是 ${fmt(T['RT_OPEX_WAYMO_2026'][3], 2)}，已經低於實收價格 ${fmt(price[0], 2)}：<b>每多跑一英里是賺的，虧損來自規模還不夠攤固定費用。</b>",
    table(["年", "每英里實收價格", "Waymo 全成本（低–高）", "Waymo 單位營運成本", "Tesla 全成本（低–高）", "全成本低於價格？Waymo／Tesla"], rows),
    "單位：美元／付費英里。",
    f"{FR}｜下游取數：RT_PRICE_*、RT_CPM_WAYMO_*、RT_OPEX_WAYMO_*、RT_CPM_TSLA_MY_*。"))

# ---------- 表4 智慧車
rows = []
for nm, unit, f_ in [("中國城市 NOA 滲透率", "", pct), ("中國 L3 滲透率", "", lambda v: pct(v, 1)), ("中國線控轉向（SBW）滲透率", "", lambda v: pct(v, 1)), ("每車智能內容（中國新車平均）", "美元／車", lambda v: fmt(v, 0)), ("FSD 採用率（活躍÷在用車隊）", "", pct), ("FSD 年末年化營收", "十億美元", lambda v: fmt(v, 1))]:
    cells = []
    for y in (2026, 2028, 2030, 2032):
        if (nm, y) in S:
            b, lo, hi = tri(S, (nm, y), "表4", f"{nm} {y}", FS)
            cells.append(f"{f_(b)}（{f_(lo)}–{f_(hi)}）")
        else:
            cells.append("—")
    rows.append([nm + (f"（{unit}）" if unit else "")] + cells)
noa26, noa30 = S[("中國城市 NOA 滲透率", 2026)][3], S[("中國城市 NOA 滲透率", 2030)][3]
cards.append(card("t4", "表 4｜智慧車", "車上的自駕功能普及到哪裡？每台車多了多少內容？",
    f"中國新車的城市領航輔助（城市 NOA）滲透率 2026 年 <b>{pct(noa26)}</b>，基準情境 2030 年 {pct(noa30)}；每車智能內容（感測器、運算、線控）從 {fmt(S[('每車智能內容（中國新車平均）', 2026)][3], 0)} 增到 {fmt(S[('每車智能內容（中國新車平均）', 2030)][3], 0)} 美元。這是亞洲車用零組件與晶片供應商的成長來源。",
    table(["項目", "2026", "2028", "2030", "2032"], rows),
    "括號內為低–高情境；城市 NOA 2026 年的括號是兩種統計口徑（只算標配、含選裝與預埋硬體），基準取中點。城市 NOA＝在市區道路可自動導航駕駛的輔助駕駛功能；L3＝車廠負責任的有條件自動駕駛。",
    f"{FS}｜下游取數。"))

# ---------- 表5 門檻總表
amr, amr_lo, amr_hi = tri(W_, "WH_AMR_PAYBACK", "表5", "倉儲 AMR 回本期", FW)
cm = g(W_, "WH_COST_MANUAL", "表5", "人工揀貨每行成本", 3, FW); ca = g(W_, "WH_COST_AMR", "表5", "AMR 每行成本", 3, FW)
hh = g(W_, "WH_HUMANOID_COST_HR", "表5", "人形每人工當量小時成本", 3, FW); wage = g(W_, "WH_W_LOADED_US", "表5", "美國倉儲全負擔時薪", 3, FW)
ok = lambda b: f'<span class="{"good" if b else "bad"}">{"已跨過" if b else "尚未"}</span>'
rows = [["倉儲機器人（AMR）", "每訂單行成本：機器 vs 人工", f"${fmt(ca, 2)} vs ${fmt(cm, 2)}", f"回本期 {fmt(amr, 1)} 年", ok(ca < cm)],
        ["Tesla FSD", "已有付費用戶與經常性營收", f"採用率 {pct(ad26)}", f"年化營收 ${fmt(rev26, 1)}B", ok(True)],
        ["Robotaxi（Waymo）", "每英里全成本 vs 實收價格", f"${fmt(way[0], 1)} vs ${fmt(price[0], 2)}", f"對全美平均價格：基準 {cw} 年跨過；對自家定價：到 2032 年未跨過", ok(way[0] <= price[0])],
        ["Robotaxi（Tesla）", "每英里全成本 vs 實收價格", f"${fmt(tsl[0], 1)} vs ${fmt(price[0], 2)}", f"對全美平均價格：基準 {ct} 年跨過；對自家定價：到 2032 年未跨過", ok(tsl[0] <= price[0])],
        ["人形機器人（工廠）", "每台 BOM vs 回本門檻", f"${fmt(bom26, 0)} vs ${fmt(req, 0)}", f"回本期 {fmt(pay, 1)} 年；基準 {cross} 年跨過", ok(bom26 <= req)],
        ["人形機器人（倉儲，示意值，生產力為假設）", "每人工當量小時成本 vs 時薪", f"${fmt(hh, 0)} vs ${fmt(wage, 0)}", "—", ok(hh <= wage)]]
cards.append(card("t5", "表 5｜誰已經跨過商業化門檻", "把各條線放在一起看：哪些已經划算、哪些還沒？",
    f"已經跨過的是倉儲機器人（基準回本 {fmt(amr, 1)} 年，區間 {fmt(min(amr_lo, amr_hi), 1)}–{fmt(max(amr_lo, amr_hi), 1)} 年）與 FSD（門檻定義是已有付費用戶，不是成本對價格）；Waymo 每英里的營運成本（${fmt(opx_w, 2)}）已低於價格，但全成本還沒有，Tesla 連營運成本（${fmt(opx_t, 1)}）都還高於價格；人形機器人 2026 年還沒跨過，模型基準 {cross} 年跨過，但最缺實測佐證。<b>投資上的順序：倉儲與 FSD 看營收兌現，Robotaxi 看規模，人形看成本與實測生產力。</b>表中 Waymo 與 Tesla 的全成本都是對全美平均價格比；改用模型裡各家自己的定價，兩家到 2032 年都還沒跨過（見圖 3）。",
    table(["產品", "門檻怎麼定義", "2026 年讀數", "補充", "是否跨過"], rows, num_from=2),
    "各條線的門檻定義不同（回本期、每單位成本對價格），不能互相換算，只用來排先後。倉儲與人形（倉儲）的數字來自倉儲物流單位經濟模型。",
    f"{FW}、{FH}、{FR}、{FS}｜下游取數。"))

lead = [f"<b>已經跨過門檻的</b>：倉儲機器人（基準回本 {fmt(amr, 1)} 年，但悲觀情境要 {fmt(max(amr_lo, amr_hi), 1)} 年）與 Tesla FSD（採用率 {pct(ad26)}，已有經常性營收）。",
        f"<b>方向明確但還要好幾年的</b>：Robotaxi。Waymo 的營運成本（基準）已低於每英里價格，但全成本還差很遠（Waymo ${fmt(way[0], 0)} 對價格 ${fmt(price[0], 2)}），對全美平均價格，基準要到 {cw} 年才跨過（Tesla {ct} 年）；若改用模型裡各家自己的定價，兩家到 2032 年都還沒跨過；滲透率 2030 年基準 {pct(pen[4][0])}。",
        f"<b>模型最樂觀、但最缺實測佐證的</b>：人形機器人。BOM ${fmt(bom26 / 1000, 0)}K 對門檻 ${fmt(req / 1000, 1)}K，模型基準 {cross} 年就跨過，比 Robotaxi 還早；但這個結論建立在零件降價與生產力的假設上。最該追蹤的是關鍵零件量產價格與工廠實測生產力，兩者目前都沒有可靠的公開數字。"]
tiles = [("人形每台 BOM", f"${fmt(bom26 / 1000, 0)}K", "", f"門檻 ${fmt(req / 1000, 1)}K"), ("人形回本期", fmt(pay, 1), "年", "對美國工人，2026"), ("Waymo 每英里全成本", f"${fmt(way[0], 0)}", "", f"價格 ${fmt(price[0], 2)}"), ("FSD 採用率", pct(ad26), "", "2026 年底")]
navs = [("c1", "圖1 人形成本"), ("c2", "圖2 人形出貨"), ("c3", "圖3 Robotaxi每英里"), ("c4", "圖4 Robotaxi滲透"), ("c5", "圖5 FSD"), ("t1", "表1 人形經濟"), ("t2", "表2 零件價值"), ("t3", "表3 Robotaxi"), ("t4", "表4 智慧車"), ("t5", "表5 門檻總表")]
foot = f"資料：physical_ai/lines/ 各線單位經濟模型現行成品的下游取數表（{FH}、{FR}、{FS}、{FW}）。本頁所有數字由程式自各檔讀出或換算，未手寫。基準、低、高為各線模型的情境值；多數輸入是估計或假設，區間很寬。圖上灰底的「預估」區從 2027 年起；2026 年的值多數也是模型估計而不是全年實績。"
out = page("Robonomics｜實體 AI 的單位經濟：跨過商業化門檻了沒", "需求層（機器人、自駕、Tesla）。讀法：先看 5 張圖，再看 5 張表；每張下方可展開看算法與來源。", lead, tiles, cards, foot, navs)
open(sys.argv[1], "w").write(out)
write_ledger(sys.argv[2])
print("ok", len(LEDGER))
