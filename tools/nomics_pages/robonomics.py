"""Robonomics 閱讀頁：實體 AI（人形機器人、Robotaxi、智慧車、倉儲）的單位經濟跨過商業化門檻了沒。
資料：company-models physical_ai/lines/*/dist/ 各線單位經濟模型現行成品的「下游取數」表（計算程式的輸出）。"""
import os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # repo 根目錄
import csv, glob, os, sys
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


def wbk(d):
    return openpyxl.load_workbook(sorted(glob.glob(PA + d + "/dist/*.xlsx"))[-1], data_only=True)


cards = []

# ---------- 圖1 人形回本期路徑（情境頁）
_hw = wbk("humanoid")
HS, _s = {}, None
for r in _hw["情境"].iter_rows(values_only=True):
    if isinstance(r[0], str) and r[0].startswith("情境："):
        _s = r[0][3:]; HS[_s] = {}
    elif _s and isinstance(r[0], str) and all(isinstance(x, (int, float)) for x in r[1:11]):
        HS[_s].setdefault(r[0], dict(zip(range(2026, 2036), r[1:11])))
HC = {r[0]: r[1] for r in _hw["計算"].iter_rows(values_only=True) if isinstance(r[0], str) and isinstance(r[1], (int, float))}
HI = {r[0]: r[8] for r in _hw["輸入"].iter_rows(values_only=True) if isinstance(r[0], str) and isinstance(r[8], (int, float))}  # I 欄＝使用值
PBK = "回本期（99＝不回本）"
ys = [2026, 2027, 2028, 2029, 2030, 2032, 2035]
pb = {s: [reg(P, "圖1", f"人形回本期 {y}（{s}情境）", HS[s][PBK][y], f"{FH}｜情境｜情境：{s}｜{PBK}") for y in ys] for s in ("低", "基準", "高")}
thr = reg(P, "圖1", "回本門檻（年）", HI["thr"], f"{FH}｜輸入｜thr")
pay, price26, bom26 = pb["基準"][0], g(H, "HUM_PRICE_2026", "圖1", "2026 每台售價", 3, FH), g(H, "HUM_BOM_2026", "圖1", "2026 每台 BOM", 3, FH)
life = reg(P, "圖1", "使用壽命（年）", HI["life"], f"{FH}｜輸入｜life")
cross = int(g(H, "HUM_CROSS_YEAR", "圖1", "回本期跨過門檻的年份", 3, FH))


def hum_pay(price, prod, sup, wage=None):
    """回本期：與人形模型計算頁第 6 節同式，用來拆解 2026→2030 哪個因素有用。"""
    w = wage or HI["wage_us"]
    hrs = HC["年運轉時數"] * (1 - HI["down"])
    net = hrs * prod * w - HI["maint"] * price - HC["年電費"] - HI["soft"] - hrs / sup * w
    return price * (1 + HI["deploy"]) / net if net > 0 else None


hb = HS["基準"]
q0 = (hb["售價"][2026], hb["相對人工生產力"][2026], hb["一名監看人員可看幾台"][2026]); q1 = (hb["售價"][2030], hb["相對人工生產力"][2030], hb["一名監看人員可看幾台"][2030])
assert abs(hum_pay(*q0) - pay) < 1e-6 and abs(hum_pay(*q1) - hb[PBK][2030]) < 1e-6, "圖1：頁內公式與模型回本期不一致"
only_cost = reg(P, "圖1", "只有售價降到 2030 年水準時的回本期", hum_pay(q1[0], q0[1], q0[2]), "人形模型計算頁第 6 節同式")
only_prod = reg(P, "圖1", "只有生產力與監看人力改善到 2030 年水準時的回本期", hum_pay(q0[0], q1[1], q1[2]), "人形模型計算頁第 6 節同式")
q8 = (hb["售價"][2028], hb["相對人工生產力"][2028], hb["一名監看人員可看幾台"][2028])
c28 = reg(P, "圖1", "只有售價降到 2028 年水準時的回本期", hum_pay(q8[0], q0[1], q0[2]), "人形模型計算頁第 6 節同式")
p28 = reg(P, "圖1", "只有生產力與監看人力改善到 2028 年水準時的回本期", hum_pay(q0[0], q8[1], q8[2]), "人形模型計算頁第 6 節同式")
b28 = reg(P, "圖1", "2028 年回本期（基準）", hum_pay(*q8), "人形模型計算頁第 6 節同式")
s28 = reg(P, "圖1", "2028 年回本期：生產力只到 0.40", hum_pay(q8[0], 0.40, q8[2]), "人形模型計算頁第 6 節同式")
sup30 = reg(P, "圖1", "一人看 30 台時的 2026 回本期", hum_pay(q0[0], q0[1], 30), "人形模型敏感度頁第 3 列高值")
assert hum_pay(q0[0], q0[1], 4) is None and abs(b28 - hb[PBK][2028]) < 1e-6 and min(c28, p28) > thr > b28 and abs(s28 - thr) < 0.1, "圖1：2028 年的拆解方向變了"
p50 = reg(P, "圖1", "生產力 0.5 時的 2026 回本期", hum_pay(q0[0], 0.5, q0[2]), "人形模型敏感度頁第 1 列高值")
assert hum_pay(q0[0], 0.15, q0[2]) is None
assert pay > life and only_cost > thr > only_prod and cross == 2028 and pb["低"][-1] > thr, "圖1：結論方向變了，重點句要改"
cards.append(card("c1", "圖 1｜人形機器人回本期", "買一台人形機器人取代工人，幾年回本？",
    f"以 2026 年的假設算，要 <b>約 {fmt(pay, 0)} 年</b>，比機器人自己的壽命（假設 {fmt(life, 0)} 年）還長，<b>現在不划算</b>。這個數字只能看方向：每年省下的錢接近零，動一個假設就大幅跳動。<b>生產力是一名工人的 {pct(0.5)} 就變 {fmt(p50, 1)} 年，只有 {pct(0.15)} 或一人只能看 4 台就永遠不回本</b>。生產力 {pct(q0[1])}、一人看 {fmt(q0[2], 0)} 台、停機 {pct(HI['down'])} 都是我們的假設，沒有外部出處。基準情境 {cross} 年降到 {fmt(b28, 1)} 年，低於 {fmt(thr, 0)} 年門檻，<b>要降價與提升生產力同時發生才做得到</b>：只降價是 {fmt(c28, 1)} 年，只改善生產力與監看人力是 {fmt(p28, 1)} 年；生產力只到 40%（基準 {pct(q8[1])}）就剛好卡在 {fmt(s28, 1)} 年。做過 45 個人形試點的倉儲營運商 GXO，執行長 2026 年 8 月說還沒達到投資報酬、還要約兩年。",
    line_chart([str(y) for y in ys], [{"name": "回本期（基準）", "y": pb["基準"], "band": (pb["高"], pb["低"]), "label_pts": [0, 1, 2, 4, 6]}], "年（對數）", log=True, ref=(thr, f"門檻 {fmt(thr, 0)} 年"), split=1),
    f"回本期＝售價 ×（1＋部署費 {pct(HI['deploy'])}）÷ 每年淨節省。每年淨節省＝運轉工時 ×（1 − 停機 {pct(HI['down'])}）× 相對生產力 × 時薪 ${fmt(HI['wage_us'], 2)} − 維護、電費、軟體、監看人力。時薪用美國倉儲業全負擔時薪；監看人力 2026 年假設一人看 {fmt(q0[2], 0)} 台、2030 年 {fmt(q1[2], 0)} 台。色帶是低、高情境；2026 年三個情境用同一組起點，所以圖上 2026 年沒有色帶，不代表沒有不確定性。廠商自己的試算短得多（例如 Agility 自稱買斷約 1.1 年回本），但前提是機器人效率與人相當。橫軸在 2030 年後不等距。",
    f"{FH}｜情境、計算、輸入、下游取數（HUM_CROSS_YEAR）。GXO：2026 Q2 法說逐字稿（https://ca.investing.com/news/transcripts/earnings-call-transcript-gxo-logistics-q2-2026-revenue-miss-weighs-on-shares-93CH-4777844）。Agility：公司投資人日資料。"))

# ---------- 圖2 人形出貨量
y2 = list(range(2026, 2034))
ship = [tri(H, f"SHIP_{y}", "圖2", f"全球人形出貨 {y}", FH) for y in y2]
cards.append(card("c2", "圖 2｜人形機器人出貨量", "全球人形機器人一年出貨多少台？",
    f"基準情境從 2026 年 <b>{fmt(ship[0][0] / 1e4, 1)} 萬台</b>增加到 2030 年 <b>{fmt(ship[4][0] / 1e4, 0)} 萬台</b>、2033 年 {fmt(ship[7][0] / 1e4, 0)} 萬台；2030 年的低到高情境是 {fmt(ship[4][1] / 1e4, 0)}–{fmt(ship[4][2] / 1e4, 0)} 萬台，差距超過四倍。<b>出貨量含小型機，而且多數不是拿去做工</b>：IDC 估 2026 上半年約 2.5 萬台，其中 69% 賣給科研教育、表演展示與政府，出貨第一是智元，其次宇樹。2030 年的數字來自券商預測與推估，<b>要成立，圖 1 的回本期得先降到門檻以內</b>。",
    line_chart([str(y) for y in y2], [{"name": "全球出貨（基準）", "y": [s[0] / 1e4 for s in ship], "band": ([s[1] / 1e4 for s in ship], [s[2] / 1e4 for s in ship]), "label_pts": [0, 2, 4, 7]}], "萬台／年", split=1),
    "全球全部人形機器人出貨，含小型機。色帶為低、高情境。2026 年為當年估計，其後為情境路徑。",
    f"{FH}｜下游取數：SHIP_2026–SHIP_2033。2026 上半年用途占比與排名：IDC（經澎湃新聞轉述）。"))

# ---------- 圖3 Robotaxi：每英里全成本 ÷ 自家價格
yo = [2026, 2028, 2030, 2032]
OPS = [("WAYMO", "Waymo（美國）"), ("TSLA_CC", "Tesla Cybercab（美國）"), ("CN", "中國（百度、小馬平均）")]
RX = {}
for k, nm in OPS:
    for y in yo:
        RX[k, y] = {"cpm": tri(T, f"RT_CPM_{k}_{y}", "圖3", f"{nm} 每付費英里全成本 {y}", FR), "opex": tri(T, f"RT_OPEX_{k}_{y}", "圖3", f"{nm} 每付費英里營運成本 {y}", FR), "px": tri(T, f"RT_OPPRICE_{k}_{y}", "圖3", f"{nm} 自家價格 {y}", FR)}
rat = {k: [reg(P, "圖3", f"{nm} 全成本 ÷ 自家價格 {y}", RX[k, y]["cpm"][0] / RX[k, y]["px"][0], f"RT_CPM_{k}_{y} ÷ RT_OPPRICE_{k}_{y}") for y in yo] for k, nm in OPS}
price26rt = g(T, "RT_PRICE_2026", "圖3", "Robotaxi 每英里實收價格 2026（全美平均）", 3, FR)
human = g(T, "RT_PRICE_HUMAN", "圖3", "人類叫車每英里價格", 3, FR); own = g(T, "RT_PRICE_OWN_AVG", "圖3", "自有新車每英里全成本", 3, FR)
opx_ok = {k: next((y for y in yo if RX[k, y]["opex"][0] <= RX[k, y]["px"][0]), None) for k, _ in OPS}
assert all(min(v) > 1 for v in rat.values()), "圖3：基準已有車隊的全成本低於自家價格，重點句要改"
assert opx_ok["WAYMO"] == 2026 and opx_ok["CN"] == 2030 and opx_ok["TSLA_CC"] == 2032, f"圖3：營運成本跨過自家價格的年份變了 {opx_ok}"
cn28 = RX["CN", 2028]
assert cn28["opex"][0] / cn28["px"][0] < 1.1, "圖3：中國 2028 年營運成本不再接近價格"
# 2032 年要打平所需里程（倍）：研發總額不變，付費里程放大幾倍後每英里研發＝價格 − 營運成本 − 平台抽成
STK, _blk = {}, None
for r in wbk("robotaxi")["每英里成本堆疊"].iter_rows(min_row=1, max_row=94, values_only=True):
    if r[0] in ("Waymo", "Tesla Model Y（現行）", "Tesla Cybercab", "中國（百度／小馬平均）"):
        _blk = r[0]
    elif _blk and isinstance(r[0], str) and isinstance(r[3], (int, float)):
        STK[(_blk, r[0])] = {2026: r[3], 2028: r[6], 2030: r[9], 2032: r[12]}
SN = {"WAYMO": "Waymo", "TSLA_CC": "Tesla Cybercab", "CN": "中國（百度／小馬平均）"}
need = {}
for k, nm in OPS:
    rd, pf = STK[(SN[k], "9 軟體與研發攤提")][2032], STK[(SN[k], "10 平台抽成")][2032]
    assert abs(rd + pf + RX[k, 2032]["opex"][0] - RX[k, 2032]["cpm"][0]) < 1e-6
    need[k] = reg(P, "圖3", f"{nm} 2032 年打平所需付費里程（模型基準的倍數）", rd / (RX[k, 2032]["px"][0] - RX[k, 2032]["opex"][0] - pf), "每英里研發 ÷（價格 − 營運成本 − 平台抽成）")
assert all(v > 1 for v in need.values())
cc_lo = reg(P, "圖3", "Cybercab 2026 全成本 ÷ 抽樣報價 3.42", RX["TSLA_CC", 2026]["cpm"][0] / 3.42, "2026-11-30 奧斯汀 App 抽樣報價"); cc_hi = reg(P, "圖3", "Cybercab 2026 全成本 ÷ 抽樣報價 2.35", RX["TSLA_CC", 2026]["cpm"][0] / 2.35, "2026-12-04 奧斯汀 App 抽樣報價")
cards.append(card("c3", "圖 3｜Robotaxi 每英里（主指標）", "Robotaxi 每跑一英里的全部成本，是收到車資的幾倍？",
    f"把研發、擴城與管銷也攤進去，2026 年 Waymo 每付費英里的成本約是自己車資的 <b>{fmt(rat['WAYMO'][0], 0)} 倍</b>（${fmt(RX['WAYMO', 2026]['cpm'][0], 0)} 對 ${fmt(RX['WAYMO', 2026]['px'][0], 2)}）、中國車隊約 {fmt(rat['CN'][0], 0)} 倍、Tesla Cybercab 約 {fmt(rat['TSLA_CC'][0], 0)} 倍（車隊剛起步，攤提的分母很小；若改用 12 月奧斯汀抽樣報價 $2.35–3.42，是 {fmt(cc_lo, 0)}–{fmt(cc_hi, 0)} 倍）。<b>基準情境下，三者到 2032 年都還沒降到 1 倍</b>（Waymo {fmt(rat['WAYMO'][-1], 2)}、Tesla {fmt(rat['TSLA_CC'][-1], 2)}、中國 {fmt(rat['CN'][-1], 2)}）。所以商業化分兩關：第一關「不計研發，營運能不能打平」，中國的核心城市已過（小馬、文遠自述），Waymo 只在我們的估計裡過，Tesla 未過；第二關「攤完研發能不能打平」要靠規模，沒有一家過。<b>2032 年要打平，Waymo 的付費里程得是模型基準的 {fmt(need['WAYMO'], 1)} 倍、Tesla {fmt(need['TSLA_CC'], 1)} 倍、中國 {fmt(need['CN'], 1)} 倍</b>，而且價格不能再降；這是假設研發等支出固定、每趟約 6 英里，若每趟只有現在的 4–4.5 英里，倍數會更高。",
    line_chart([str(y) for y in yo], [{"name": nm.split("（")[0], "y": rat[k]} for k, nm in OPS], "全成本 ÷ 自家每英里價格（倍，對數）", log=True, ref=(1, "1 倍＝打平"), split=1),
    f"全成本＝車輛折舊、融資、能源、維修清潔、保險、遠端營運、安全員、場站，加研發與平台抽成；分母是各家自己的每付費英里價格，不是全美平均；Waymo 與 Tesla 的車資是由報價推估的假設值，中國 $0.43 由小馬深圳每日實收除以假設里程推得。2026 年多數成本輸入是估計：Waymo 從未公布每英里營運成本。用 Alphabet 財報反推（Other Bets 總成本的 70–100% 歸 Waymo，除以推估付費英里），2026 年第三季約每英里 51–73 美元，和模型的 ${fmt(RX['WAYMO', 2026]['cpm'][0], 0)} 同一量級但更高；兩者都出自 Alphabet 的虧損數字，不能當成互相驗證。Waymo 的「研發」是倒推的殘差：其他事業總成本的七成減去模型的營運成本，所以含擴城與管銷。Tesla 用對它最有利的 Cybercab；現行 Model Y 更貴。人類叫車現在每英里 ${fmt(human, 2)}、自己開車 ${fmt(own, 2)}。",
    f"{FR}｜下游取數：RT_CPM_*、RT_OPEX_*、RT_OPPRICE_*（WAYMO、TSLA_CC、CN）。Alphabet 2026 Q3 10-Q（https://www.sec.gov/Archives/edgar/data/1652044/000165204426000084/goog-20260930.htm）。"))

# ---------- 圖4 Robotaxi 滲透率
y4 = list(range(2026, 2036))
pen = [tri(T, f"RT_PEN_{y}", "圖4", f"Robotaxi 滲透率 {y}", FR) for y in y4]
w26 = g(T, "RT_WAYMO_TRIPS_2026", "圖4", "Waymo 美國趟數 2026（百萬趟）", 3, FR)
_n, w27 = False, None
for r in wbk("robotaxi")["情境"].iter_rows(values_only=True):
    if isinstance(r[0], str) and r[0].startswith("情境："):
        _n = r[0].startswith("情境：基準")
    elif _n and r[0] == "Waymo 每週趟數":
        w27 = reg(P, "圖4", "Waymo 每週趟數 2027（千趟，基準）", r[3], f"{FR}｜情境：基準｜Waymo 每週趟數")
tpv = reg(P, "圖4", "Waymo 每車每日付費趟數 2026（模型）", next(r[2] for r in wbk("robotaxi")["計算"].iter_rows(values_only=True) if r[0] == "Waymo 每車每日付費趟數 2026"), f"{FR}｜計算")
reg(P, "圖4", "Waymo 每車每日趟數（公司 2026 年底自述換算）", 925000 / 7 / 7000, "92.5 萬趟 ÷ 7 日 ÷ 7,000 台")
cards.append(card("c4", "圖 4｜Robotaxi 滲透率", "美國叫車市場有多少趟會變成 Robotaxi？",
    f"2026 年 Robotaxi 占美國叫車趟數約 <b>{pct(pen[0][0], 1)}</b>；基準情境 2030 年 <b>{pct(pen[4][0])}</b>、2035 年 {pct(pen[9][0])}。2030 年的低到高情境是 {pct(pen[4][1])}–{pct(pen[4][2])}：<b>方向明確，速度的不確定性很大</b>，取決於監理開放的城市數與圖 3 的成本下降速度。用現況對照：Waymo 2026 年 12 月第三週載客 92.5 萬趟以上、車隊 7,000 台以上、15 個城市（公司自述），模型 2026 年平均約 {fmt(w26 * 1e2 / 52, 0)} 萬、2027 年平均約 {fmt(w27 / 10, 0)} 萬趟／週，<b>成長路徑大致對得上</b>；但年底每台車每天只有約 {fmt(925000 / 7 / 7000, 0)} 趟，低於模型 2026 年平均的 {fmt(tpv, 1)} 趟，可能是擴車期稼動率下滑（推論）。",
    line_chart([str(y) for y in y4], [{"name": "滲透率（基準）", "y": [p[0] * 100 for p in pen], "band": ([p[1] * 100 for p in pen], [p[2] * 100 for p in pen]), "label_pts": [0, 2, 4, 9]}], "% 美國叫車趟數", split=1),
    "滲透率＝Robotaxi 趟數 ÷ 叫車總趟數（分母由 Uber 與 Lyft 推估，含加拿大；2026 年為年中年化值）。只算替代既有叫車的部分，不含因降價誘發的新需求。色帶為低、高情境。",
    f"{FR}｜下游取數：RT_PEN_2026–RT_PEN_2035；情境頁 Waymo 每週趟數。Waymo 2026 年終回顧（https://waymo.com/blog/2026/12/2026-year-in-review/）。"))

# ---------- 圖5 FSD：付費戶與營收，兩條路徑
y5 = [2026, 2027, 2028, 2030, 2032]
fsd = [tri(S, ("FSD 活躍數（年末，含早期買斷）", y), "圖5", f"FSD 活躍數 {y}（本層自估）", FS) for y in y5]
TSM = "FSD_ACT 基準路徑：FSD 活躍數（年末）"
fst = [g(S, (TSM, y), "圖5", f"FSD 活躍數 {y}（Tesla 個股模型路徑）", 3, FS) for y in y5]
ad26 = g(S, ("FSD 採用率（活躍÷在用車隊）", 2026), "圖5", "FSD 採用率 2026", 3, FS); ad30 = g(S, ("FSD 採用率（活躍÷在用車隊）", 2030), "圖5", "FSD 採用率 2030", 3, FS)
_si = {r[0]: r[4] for r in wbk("smart_car")["輸入"].iter_rows(values_only=True) if isinstance(r[0], str) and isinstance(r[4], (int, float))}
q3act = reg(P, "圖5", "FSD 活躍訂閱 2026Q3（百萬，公司揭露）", _si["act_q3"], f"{FS}｜輸入｜act_q3"); q3sub = reg(P, "圖5", "其中月訂閱戶（百萬）", _si["act_q3"] - _si["legacy"], "act_q3 − legacy（法說：訂閱占 50%）")
q3arr = reg(P, "圖5", "FSD 訂閱年化營收 2026Q3（十億美元）", q3sub * _si["arpu26"] * 12 / 1000, "月訂閱戶 × 月費 × 12"); mc = reg(P, "圖5", "FSD 每活躍車年服務成本（美元，假設）", _si["mc"], f"{FS}｜輸入｜mc")
churn = reg(P, "圖5", "FSD 訂閱戶年流失率（假設）", _si["churn"], f"{FS}｜輸入｜churn")
ro30 = g(S, ("FSD_OWN_REV_FY 線自估：FSD 營收（會計年度）", 2030), "圖5", "FSD 營收 2030（本層自估，百萬美元）", 3, FS); rt30 = g(S, ("FSD_REV_FY 基準路徑：FSD 營收（會計年度）", 2030), "圖5", "FSD 營收 2030（Tesla 個股模型路徑，百萬美元）", 3, FS)
ro35 = g(S, ("FSD_OWN_REV_FY 線自估：FSD 營收（會計年度）", 2035), "圖5", "FSD 營收 2035（本層自估，百萬美元）", 3, FS); rt35 = g(S, ("FSD_REV_FY 基準路徑：FSD 營收（會計年度）", 2035), "圖5", "FSD 營收 2035（Tesla 個股模型路徑，百萬美元）", 3, FS)
assert rt30 > 1.3 * ro30 and rt35 > 3 * ro35, "圖5：兩條路徑的差距變了，重點句要改"
cards.append(card("c5", "圖 5｜Tesla FSD", "有多少 Tesla 車主在付月費用 FSD？",
    f"Tesla 揭露 2026 年第三季活躍 <b>{fmt(q3act, 2)} 百萬</b>戶，但其中一半是早期一次買斷、不再付錢；<b>付月費的約 {fmt(q3sub, 2)} 百萬戶，年化營收約 ${fmt(q3arr, 1)}B</b>。每戶每年付約 ${fmt(_si['arpu26'] * 12, 0)}，遠高於估計的服務成本（每車每年約 ${fmt(mc, 0)}，假設），所以可以說<b>「每多一個訂戶是賺的」，不能說「FSD 已經獲利」</b>：研發與算力投資沒有單獨揭露，無從判定回收與否。往後看，最大的未知是退訂率，Tesla 沒有公布；我們假設每年 {pct(churn)}。本層自估 2030 年營收 ${fmt(ro30 / 1000, 1)}B，Tesla 個股模型用的路徑是 ${fmt(rt30 / 1000, 1)}B；到 2035 年差到 ${fmt(ro35 / 1000, 0)}B 對 ${fmt(rt35 / 1000, 0)}B，<b>Tesla 個股模型在 2030 年以後比本層樂觀很多</b>。",
    line_chart([str(y) for y in y5], [{"name": "本層自估", "y": [f[0] for f in fsd], "band": ([f[1] for f in fsd], [f[2] for f in fsd]), "label_pts": [0, 2, 3, 4]}, {"name": "Tesla 個股模型", "y": fst, "color": "#191919", "dash": True}], "百萬活躍戶（年末，含買斷）", split=1),
    f"本層自估：訂閱戶＝去年訂閱戶 ×（1 − 退訂率）＋ 可售市場新車 × 搭配率 ＋ 舊車轉訂；買斷戶只隨車輛報廢減少。2026 年底採用率（活躍 ÷ 在用車隊）約 {pct(ad26)}，2030 年 {pct(ad30)}。搭配率 75% 是北美交車時登記訂閱的比例，每台車附一個月免費，不等於免費期後仍付費；公司未公布續訂率。活躍戶數是執行長薪酬的里程碑，公司有推高的誘因。色帶為低、高情境。橫軸年份不等距。",
    f"{FS}｜下游取數、輸入。Tesla 2026 Q3 Update（https://www.sec.gov/Archives/edgar/data/1318605/000162828026066738/exhibit9914.htm）；買斷與訂閱各半：2026 Q3 法說逐字稿（https://www.fool.com/earnings/call-transcripts/2026/10/22/tesla-tsla-q3-2026-earnings-call-transcript/）。"))

# ---------- 表1 人形單位經濟
def row(tab, key, lab, unit, d, src, fig):
    b, lo, hi = tri(tab, key, fig, lab, src) if tab[key][2] is not None else (g(tab, key, fig, lab, 3, src), None, None)
    return [lab, fmt(b, d) + " " + unit, f"{fmt(lo, d)}–{fmt(hi, d)}" if lo is not None else "未給區間"]
rows = [row(H, "HUM_BOM_2026", "每台 BOM（2026）", "美元", 0, FH, "表1"), row(H, "HUM_MFG_2026", "每台製造成本", "美元", 0, FH, "表1"),
        row(H, "HUM_PRICE_2026", "每台出廠售價", "美元", 0, FH, "表1"), row(H, "HUM_PAYBACK_2026", "對美國工人的回本期", "年", 1, FH, "表1"),
        row(H, "HUM_BOM_REQ", "達回本門檻所需的 BOM", "美元", 0, FH, "表1"), row(H, "HUM_PROD_REQ", "現價下達門檻所需的相對生產力", "倍（一名工人＝1）", 2, FH, "表1"),
        row(H, "HUM_ACT_SHARE", "致動器占 BOM（比例，0.60＝60%）", "", 2, FH, "表1"),
        row(H, "HUM_BOM_2030", "每台 BOM（2030）", "美元", 0, FH, "表1"), row(H, "HUM_PRICE_2030", "每台售價（2030）", "美元", 0, FH, "表1")]
prodreq = H["HUM_PROD_REQ"][3]
rows[3][2] = f"{fmt(p50, 1)} 年到不回本（只改生產力 50%／15%）"
rows.insert(3, ["美國倉儲業全負擔時薪", fmt(HI["wage_us"], 2) + " 美元", "33.83–46.89"])
rows.insert(5, ["現在假設的相對生產力（2026）", fmt(q0[1], 2) + " 倍（一名工人＝1）", "0.15–0.50"])
rows.insert(6, ["一名監看人員可看幾台（2026）", fmt(q0[2], 0) + " 台", "4–30"])
assert (HI["wage_us"], q0[1], q0[2]) == (35.13, 0.3, 10), "表1：手列區間對應的輸入變了"
assert prodreq > 2 * q0[1] and H["HUM_BOM_REQ"][3] < 0.3 * bom26
cards.append(card("t1", "表 1｜人形機器人單位經濟", "一台人形機器人：成本、售價、回本，差多遠才划算？",
    f"要在 {fmt(thr, 0)} 年內回本，若只動一個因素，兩條路都很難：要嘛<b>成本降到 ${fmt(H['HUM_BOM_REQ'][3], 0)}</b>（現在的 {pct(H['HUM_BOM_REQ'][3] / bom26)}），要嘛<b>生產力提高到一名工人的 {pct(prodreq)}</b>（現在假設 {pct(q0[1])}）。兩端都還沒有好證據：成本端有些零件（馬達、軸承、結構件、良率）是假設，而且 Agility 現行機型的材料成本約 12.5 萬美元，是本表的兩倍；生產力端<b>沒有客戶公布過跨任務的實測</b>，廠商自述從優必選的 30–50%（搬箱、品檢）到 Figure 單一分揀任務接近人工。",
    table(["項目", "基準", "區間（低與高）"], rows),
    "BOM＝一台的材料與零件成本。致動器（減速機、絲杠、馬達等關節零件）占 BOM 以比例表示。「達回本門檻所需的 BOM」是其他假設不變、只降成本；「所需的相對生產力」是只提高生產力。區間的定義分兩種：2026 年各列是該輸入或全部零件輸入取低、取高；「每台 BOM（2030）」「每台售價（2030）」是低、高出貨情境的學習曲線結果，沒有同時把零件單價取極端值，所以看起來窄得多。學習率（累積產量每倍增降 15%）借自工業機器人與車用電池，沒有人形自己的數據。",
    f"{FH}｜下游取數、輸入、敏感度。優必選：FT 報導轉述（VnExpress 2026-01）；Agility 材料成本：上市文件經二手整理；出處見模型 README。"))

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
hrm800 = reg(P, "表2", "諧波減速機若為 800 美元時的每台價值", 800 * qhf, "人形線 2026 年單價高值 × 用量")
_pr = price26 + (hrm800 - H["V_HARMONIC"][3]) / HI["yld"] / (1 - HI["gm"])
pay800 = reg(P, "表2", "諧波減速機若為 800 美元時的 2026 回本期", hum_pay(_pr, q0[1], q0[2]), "售價加上價差 ÷ 良率 ÷（1 − 毛利率）後代入同式")
assert H["V_HARMONIC"][3] < H["V_ROLLER_SCREW"][3] < hrm800 and pay800 > pay > 3 * thr
assert min(over) > 1.5, "表2：直接相乘不再明顯高估，導言要改"
cards.append(card("t2", "表 2｜錢落在哪些零件", "一台人形機器人裡，各關鍵零件值多少錢？",
    f"以基準值看，單台價值最高的是{max(rows[:3], key=lambda r: float(r[1].replace(',', '')))[0]}（順序不穩，見下）。三種關節零件合計（基準）約占 BOM 的 {pct(sum(H[k][3] for k, _ in PARTS) / bom26)}。這些是台、日、中零組件供應商（減速機、絲杠、馬達）的營收來源。<b>市場規模不能用本表的每台價值直接乘圖 2 的出貨量</b>：本表是全尺寸機，圖 2 的出貨含小型機，全球平均每台用量低得多（2026 年諧波減速機平均每台 {fmt(qh, 1)} 顆，全尺寸 {fmt(qhf, 0)} 顆；滾柱絲杠 {fmt(qs, 1)} 支對 {fmt(qsf, 0)} 支），單價也逐年下降。模型自己算的人形用市場規模（基準）：諧波減速機 2026 年 ${fmt(hm[2026], 0)}M、2030 年 ${fmt(hm[2030], 0)}M；滾柱絲杠 ${fmt(sm[2026], 0)}M、${fmt(sm[2030], 0)}M。<b>諧波減速機的單價最不確定</b>：本表用 350 美元（150–800），對應進口件 2,000–3,000 元人民幣（約 280–420 美元）；前一版用 800 美元，是把人民幣報價當成美元。若真的是 800 美元，每台價值會到約 {fmt(hrm800, 0)} 美元、變成第一，人形回本期約 {fmt(pay800, 0)} 年，結論不變。直接相乘算出來會是模型值的 {fmt(min(over), 1)}–{fmt(max(over), 1)} 倍。",
    table(["零件", "每台價值（美元，基準）", "低–高", "占 2026 年 BOM"], rows),
    "前三列是每台用量 × 單價；後三列只列單價。諧波減速機 350 美元由蓋世汽車列的人民幣報價換算（國產件 800–1,500 元、進口件 2,000–3,000 元），區間 150–800 美元；沒有廠商公布的人形專用成交價。",
    f"{FH}｜下游取數：V_HARMONIC、V_ROLLER_SCREW、V_MOTOR、P_HAND、P_FT_SENSOR、P_COMPUTE、HUM_BOM_2026。"))

# ---------- 表3 Robotaxi：兩道關卡逐年
yn = lambda b: f'<span class="{"good" if b else "bad"}">{"過" if b else "未過"}</span>'
OP3 = OPS[:1] + [("TSLA_MY", "Tesla Model Y（現行車）")] + OPS[1:]
for y in yo:
    RX["TSLA_MY", y] = {"cpm": tri(T, f"RT_CPM_TSLA_MY_{y}", "表3", f"Tesla Model Y 每付費英里全成本 {y}", FR), "opex": tri(T, f"RT_OPEX_TSLA_MY_{y}", "表3", f"Tesla Model Y 每付費英里營運成本 {y}", FR), "px": tri(T, f"RT_OPPRICE_TSLA_MY_{y}", "表3", f"Tesla Model Y 自家價格 {y}", FR)}
rows = []
for k, nm in OP3:
    for y in yo:
        a = RX[k, y]
        rows.append([nm.split("（")[0] if k != "TSLA_MY" else "Tesla Model Y", str(y), fmt(a["px"][0], 2)] + [f"{fmt(a[c][0], 2)}（{fmt(a[c][1], 1)}–{fmt(a[c][2], 1)}）" for c in ("opex", "cpm")] + [yn(a["opex"][0] <= a["px"][0]), yn(a["cpm"][0] <= a["px"][0])])


def stk(op, item, label):
    return reg(P, "表3", f"{label}（2026 基準）", STK[(op, item)][2026], f"{FR}｜每英里成本堆疊｜{op}｜{item}｜2026 基準")


TM = "Tesla Model Y（現行）"
t_safe, t_remote = stk(TM, "7 安全員／追車（過渡）", "Tesla 安全員／追車每英里"), stk(TM, "6 遠端營運", "Tesla 遠端營運每英里")
t_util, w_util = stk(TM, "備忘：每車每日付費英里（稼動率）", "Tesla 每車每日付費英里"), stk("Waymo", "備忘：每車每日付費英里（稼動率）", "Waymo 每車每日付費英里")
w_rd = stk("Waymo", "9 軟體與研發攤提", "Waymo 研發攤提每英里")
wa, tm = RX["WAYMO", 2026], RX["TSLA_MY", 2026]
assert w_rd > 0.9 * wa["cpm"][0] and t_safe + t_remote > 0.5 * tm["opex"][0] and wa["opex"][0] < wa["px"][0] < wa["opex"][2], "表3：重點句的方向變了"
assert all(RX["TSLA_MY", y]["opex"][0] > RX["TSLA_MY", y]["px"][0] for y in yo)
wfrag = reg(P, "表3", "Waymo 第一關翻轉所需：研發分攤中屬營運成本的比例", (wa["px"][0] - wa["opex"][0]) / w_rd, "（車資 − 營運成本）÷ 每英里研發分攤")
cards.append(card("t3", "表 3｜Robotaxi 兩道關卡", "哪一年、哪一家、過了哪一關？",
    f"Waymo 每英里營運成本 ${fmt(wa['opex'][0], 2)}，低於車資 ${fmt(wa['px'][0], 2)}，全成本的 {pct(w_rd / wa['cpm'][0])} 是研發、擴城與管銷的分攤。<b>但車資與營運成本都是本模型的估計，Waymo 沒有公布過，這一關很脆弱</b>：研發那一塊是由 Alphabet 虧損倒推的殘差，只要其中約 {pct(wfrag)} 其實是營運成本，就沒有過關；高成本情境（${fmt(wa['opex'][2], 1)}）也沒有過。Tesla 現行 Model Y 的營運成本 ${fmt(tm['opex'][0], 1)}，有 {pct((t_safe + t_remote) / tm['opex'][0])} 是安全員、追車與遠端人力，加上假設每台車一天只跑約 {fmt(t_util, 0)} 付費英里（Waymo 假設 {fmt(w_util, 0)}）；而且 Tesla 定價低，基準情境到 2032 年營運成本才降到與車資大致相同，<b>要靠專用車 Cybercab 與撤掉人力才過得了第一關</b>。中國全國平均在 2028 到 2030 年之間過第一關，但小馬在廣州、深圳與文遠在廣州已自述單車打平（含車輛折舊、不含研發）。",
    table(["車隊", "年", "自家車資", "營運成本（低–高）", "全成本（低–高）", "第一關：營運成本低於車資", "第二關：全成本低於車資"], rows, num_from=1),
    "「過／未過」只看基準情境；若成本取低情境、車資維持基準，中國與 Cybercab 2028 年、Waymo 與 Model Y 2030 年能過第二關；車資若同時走低就過不了。單位：美元／付費英里（只算有乘客付費的里程）；括號為低、高成本情境。營運成本＝車輛折舊、融資、能源、維修清潔、保險、遠端營運、安全員、場站；全成本再加研發攤提與平台抽成。Waymo 遠端人車比 2026 年假設一人看 30 台（公司 2026 年 2 月答覆國會：在班約 70 人對 3,000 多台車，約 1 比 43）。Tesla 安全員、追車與遠端人力是過渡期成本，模型假設隨無人化逐年下降；Tesla 沒有揭露任何一項。",
    f"{FR}｜下游取數：RT_CPM_*、RT_OPEX_*、RT_OPPRICE_*；每英里成本堆疊。小馬 2025 Q4 公告（https://www.sec.gov/Archives/edgar/data/1969302/000110465926034888/tm269906d1_ex99-1.htm）；文遠 2026 Q3 6-K（SEC 0001104659-26-130438）；Waymo 答覆國會（https://www.markey.senate.gov/imo/media/doc/company_responses_to_rao_letter.pdf）。"))

# ---------- 表4 智慧車
_farr, _b2 = {}, False
for r in wbk("smart_car")["計算"].iter_rows(values_only=True):
    if isinstance(r[0], str) and r[0].startswith("情境："):
        _b2 = r[0].startswith("情境：基準")
    elif _b2 and isinstance(r[0], str) and "FSD" in r[0] and "年化營收" in r[0] and isinstance(r[2], (int, float)):
        _farr = dict(zip(range(2026, 2033), r[2:9]))
rows = []
for nm, unit, f_ in [("中國城市 NOA 滲透率", "", pct), ("中國 L3 滲透率", "", lambda v: pct(v, 1)), ("中國線控轉向（SBW）滲透率", "", lambda v: pct(v, 1)), ("每車智能內容（中國新車平均）", "美元／車", lambda v: fmt(v, 0)), ("FSD 採用率（活躍÷在用車隊）", "", pct), ("FSD 年末年化營收", "十億美元", lambda v: fmt(v, 1))]:
    cells = []
    for y in (2026, 2028, 2030, 2032):
        if (nm, y) in S:
            b, lo, hi = tri(S, (nm, y), "表4", f"{nm} {y}", FS)
            cells.append(f"{f_(b)}（{f_(lo)}–{f_(hi)}）")
        else:
            cells.append("試點，約 0%" if "L3" in nm and y == 2026 else (fmt(reg(P, "表4", f"{nm} {y}", _farr[y], f"{FS}｜計算｜情境：基準"), 1) + "（區間未列）" if "年化營收" in nm else "—"))
    rows.append([nm + (f"（{unit}）" if unit else "")] + cells)
noa26, noa30 = S[("中國城市 NOA 滲透率", 2026)][3], S[("中國城市 NOA 滲透率", 2030)][3]
avg26, avg30 = S[("每車智能內容（中國新車平均）", 2026)][3], S[("每車智能內容（中國新車平均）", 2030)][3]

# 每車智能內容拆成環節（基準情境）：照智慧車模型式 A，用輸入頁的內容單價與計算頁的滲透率、價格指數重算，再驗證加總等於下游取數。
_wb = wbk("smart_car")
INP = {r[0]: r[4] for r in _wb["輸入"].iter_rows(values_only=True) if isinstance(r[0], str) and isinstance(r[4], (int, float))}  # E 欄＝基準
CAL, _blk = {}, None
for r in _wb["計算"].iter_rows(values_only=True):
    if isinstance(r[0], str) and r[0].startswith("情境："):
        _blk = r[0]
    elif _blk and _blk.startswith("情境：基準") and isinstance(r[0], str) and isinstance(r[2], (int, float)):
        CAL[r[0]] = dict(zip(range(2026, 2033), r[2:9]))
def cal(item, y):
    return reg(P, "表4b", f"{item} {y}（基準）", CAL[item][y], f"{FS}｜計算｜情境：基準｜{item}")
def inp(k, label):
    return reg(P, "表4b", f"{label}（基準，2026 年價）", INP[k], f"{FS}｜輸入｜{k}")
fxr = inp("fx", "人民幣兌美元")
u = {k: inp(k, lab) for k, lab in [("sens_city", "城市 NOA 相機＋雷達"), ("sens_hwy", "高速 NOA 感測"), ("comp_city", "城市 NOA 運算"), ("comp_hwy", "高速 NOA 運算"),
                                    ("lic_city", "城市 NOA 方案授權"), ("lic_hwy", "高速 NOA 方案授權"), ("sbw_v26", "SBW 整套價值 2026"), ("sbw_inc26", "SBW 相對既有 EPS 的增量 2026"), ("emb_v25", "EMB 整套價值 2025"), ("emb_inc25", "EMB 相對既有 EHB 的增量 2025"), ("lidar_att", "城市 NOA 車搭 LiDAR 比例"), ("lidar_n", "每車 LiDAR 數"), ("lidar_asp", "LiDAR 單價")]}
def parts(y):
    c, h, idx = cal("城市 NOA 滲透率", y), cal("高速 NOA（不含城市）滲透率", y), cal("電子內容價格指數（2026＝1）", y)
    return {"sens": (c * u["sens_city"] + h * u["sens_hwy"]) * idx, "lidar": c * u["lidar_att"] * u["lidar_n"] * u["lidar_asp"] * idx,
            "comp": (c * u["comp_city"] + h * u["comp_hwy"]) * idx, "lic": (c * u["lic_city"] + h * u["lic_hwy"]) * idx,
            "l3": cal("L3 滲透率（城市 NOA 子集）", y) * cal("L3 冗餘增量", y),
            "sbw": cal("SBW 滲透率", y) * cal("SBW 每套價值", y) * u["sbw_inc26"] / u["sbw_v26"] / fxr, "emb": cal("EMB 滲透率", y) * cal("EMB 每車價值", y) * u["emb_inc25"] / u["emb_v25"] / fxr}
pa = {y: parts(y) for y in (2026, 2030)}
for y, tot in ((2026, avg26), (2030, avg30)):
    assert abs(sum(pa[y].values()) - tot) < 1e-6 * tot, f"表4：{y} 環節加總不等於下游取數的每車智能內容"
SUP = {r["環節鍵"]: r for r in csv.DictReader(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "robonomics_smartcar_suppliers.csv"), encoding="utf-8"))}
assert set(SUP) == set(pa[2026]), "表4：供應商表的環節與模型拆解對不上"
order = sorted(pa[2026], key=lambda k: -(pa[2030][k] - pa[2026][k]))
drows = []
for k in order:
    a, b = pa[2026][k], pa[2030][k]
    reg(P, "表4b", f"{SUP[k]['環節']} 每車內容 2026（基準）", a, f"式 A 環節拆解｜{k}")
    reg(P, "表4b", f"{SUP[k]['環節']} 每車內容 2030（基準）", b, f"式 A 環節拆解｜{k}")
    tag = SUP[k]["標記"]
    srcs = f'{esc(SUP[k]["口徑與期間"])}；{esc(SUP[k]["出處"])} [{esc(tag)}]'
    drows.append([esc(SUP[k]["環節"]), fmt(a, 0), fmt(b, 0), ("+" if b >= a else "") + fmt(b - a, 0), pct((b - a) / (avg30 - avg26)),
                  f'<span>{esc(SUP[k]["供應商與份額"])}</span><div class="src small">{srcs}</div>'])
drows.append(["<b>合計</b>", f"<b>{fmt(avg26, 0)}</b>", f"<b>{fmt(avg30, 0)}</b>", f"<b>+{fmt(avg30 - avg26, 0)}</b>", "100%", ""])
inc = {k: pa[2030][k] - pa[2026][k] for k in pa[2026]}
wire = reg(P, "表4b", "線控底盤（SBW＋EMB）占 2026→2030 增量", (inc["sbw"] + inc["emb"]) / (avg30 - avg26), "式 A 環節拆解")
sbw_pen = {y: S[("中國線控轉向（SBW）滲透率", y)] for y in (2026, 2030)}
emb = {y: cal("EMB 滲透率", y) for y in (2026, 2030)}
top2 = (inc[order[0]] + inc[order[1]]) / (avg30 - avg26)
assert order[0] == "comp" and set(order[:3]) == {"comp", "sbw", "sens"}, f"表4：增量排序變了 {order}"
sbwx = reg(P, "表4b", "線控轉向成為第一大增量所需的 2030 滲透率", sbw_pen[2030][3] * (inc["comp"] + pa[2026]["sbw"]) / pa[2030]["sbw"], "運算增量不變時反推")
cards.append(card("t4", "表 4｜智慧車", "車上的自駕功能普及到哪裡？每台車多出來的錢給了哪些供應商？",
    f"中國新車的城市領航輔助（城市 NOA）滲透率 2026 年約 <b>{pct(noa26, 1)}</b>，基準情境 2030 年 {pct(noa30)}；每車智能內容從 {fmt(avg26, 0)} 增到 {fmt(avg30, 0)} 美元。<b>增量最大的是運算（晶片與域控，{pct(inc['comp'] / (avg30 - avg26))}）</b>，其次是線控轉向（{pct(inc['sbw'] / (avg30 - avg26))}）與相機、雷達（{pct(inc['sens'] / (avg30 - avg26))}）。前三名的順序不穩：若 2030 年線控轉向滲透率高於約 {pct(sbwx)}，它就變成第一。線控轉向（方向盤與車輪之間改用電子訊號）2026 上半年裝車約 4.2 萬套；下半年兩個統計差一倍，全年取中點約 {pct(sbw_pen[2026][3], 1)}，2030 年 {pct(sbw_pen[2030][3])} 是假設，不是已經發生的趨勢。各環節供應商：<b>LiDAR 前四名都是中國公司</b>；城市 NOA 晶片最大單一供應商是英偉達，但地平線加華為合計與它相當；智駕方案這一列只算付給第三方的授權費，車廠自研的部分沒有算進來。",
    table(["項目", "2026", "2028", "2030", "2032"], rows) +
    '<h3 class="sub2">每車智能內容拆解（中國新車平均，基準情境，美元／車）與主要供應商</h3>' +
    table(["環節", "2026", "2030", "增加", "占增量", "主要供應商（份額）"], drows, num_from=1, text_cols=(5,)),
    "上表括號內為低–高情境。城市 NOA＝在市區道路可自動導航駕駛的輔助駕駛功能，含選裝；2026 年基準依前三季裝車 23.0% 與第四季較高推估。L3＝車廠負責任的有條件自動駕駛，目前只有指定路段試點。"
    f"下表：每車智能內容＝各功能滲透率 × 每車內容單價 × 電子降價指數，加上線控轉向、線控煞車的滲透率 × 相對傳統系統的增量價格 ÷ 匯率（傳統電動助力轉向與煞車本來就有，所以只算差額），本頁照模型輸入重算並驗證加總與模型相同；各數分別四捨五入，相減或加總可能差 1。線控煞車 2026 年滲透率約 {pct(emb[2026], 1)}（車型加總與供應商交付推估，可能偏高，沒有裝車統計）、2030 年假設 {pct(emb[2030])}。運算列的份額只涵蓋城區 NOA 晶片，不含高速 NOA 晶片與域控。<b>每車內容單價多為模型假設 [Assumed]，運算基準 350 美元、區間 250–700，所以各環節金額只能看量級</b>。供應商份額取自外部報告（見各列），口徑與期間各不相同，不能互相加總。",
    f"{FS}｜下游取數、輸入、計算（基準情境）。線控轉向裝車：NE時代上險統計（https://www.ne-time.cn/web/article/39695）；城市 NOA：高工智能汽車研究院（https://finance.eastmoney.com/a/202612053948396948.html）；供應商份額：tools/nomics_pages/data/robonomics_smartcar_suppliers.csv（各列附出處與網址）。"))

# ---------- 表5 商業化分級
amrr = g(W_, "WH_AMR_PAYBACK_RAMP", "表5", "倉儲 AMR 回本期（含第一年爬坡）", 3, FW)
amr, amr_lo, amr_hi = tri(W_, "WH_AMR_PAYBACK", "表5", "倉儲 AMR 回本期", FW)
cm = g(W_, "WH_COST_MANUAL", "表5", "人工揀貨每行成本", 3, FW); ca = g(W_, "WH_COST_AMR", "表5", "AMR 每行成本", 3, FW)
cmL, caL = g(W_, "WH_COST_MANUAL", "表5", "人工揀貨每行成本", 2, FW), g(W_, "WH_COST_AMR", "表5", "AMR 每行成本", 2, FW)
hh = g(W_, "WH_HUMANOID_COST_HR", "表5", "人形每人工當量小時成本", 3, FW); wage = g(W_, "WH_W_LOADED_US", "表5", "美國倉儲全負擔時薪", 3, FW)
assert ca < cm and caL > cmL and 1 <= amr <= 2 and hh > 2 * wage, "表5：倉儲或人形的方向變了"
G = lambda c, s: f'<span class="{c}">{s}</span>'
wR, cR, tR = RX["WAYMO", 2026], RX["CN", 2026], RX["TSLA_CC", 2026]
rows = [["倉儲搬運機器人（AMR）", G("good", "基準划算，悲觀情境不划算"), f"每訂單行 ${fmt(ca, 2)}，人工 ${fmt(cm, 2)}；回本 {fmt(amr, 1)} 年（{fmt(min(amr_lo, amr_hi), 1)}–{fmt(max(amr_lo, amr_hi), 1)}），含第一年爬坡 {fmt(amrr, 1)} 年", "沒有同口徑的外部數字（GXO 投資人日說的 1–2 年回本是指人形機器人，且是目標）", "沒有獨立的事後驗證；供應商海柔仍虧損；Ocado 的客戶關掉大型固定式自動化倉（不同型態）"],
        ["Tesla FSD", G("good", "有付費營收，獲利未知"), f"月訂閱年化約 ${fmt(q3arr, 1)}B", "公司揭露活躍戶與訂閱占比；增量服務成本低（假設）", "研發與算力未單獨揭露；退訂率未公布；免費月後的留存未知"],
        ["Robotaxi：Waymo", G("bad", "第一關過（模型估計），第二關未過"), f"營運成本 ${fmt(wR['opex'][0], 2)}、全成本 ${fmt(wR['cpm'][0], 0)}，車資 ${fmt(wR['px'][0], 2)}", "年底每週 92.5 萬趟以上、7,000 台以上", "Alphabet 其他事業 2026 年前三季營業虧損 59.5 億美元"],
        ["Robotaxi：中國", G("bad", "核心城市第一關過（公司自述），第二關未過"), f"全國平均營運成本 ${fmt(cR['opex'][0], 2)}、全成本 ${fmt(cR['cpm'][0], 2)}，車資 ${fmt(cR['px'][0], 2)}", "小馬（廣州、深圳）、文遠（廣州）自述單車打平", "打平不含研發與總部費用；公司整體仍虧損"],
        ["Robotaxi：Tesla", G("bad", "兩關都未過"), f"Cybercab 營運成本 ${fmt(tR['opex'][0], 1)}，車資 ${fmt(tR['px'][0], 2)}", "專用車已投產", "財務長 2026 年 10 月承認還沒到每英里 0.3 美元的目標，未揭露實際值"],
        ["人形機器人（工廠、倉儲）", G("bad", "未過"), f"回本 {fmt(pay, 0)} 年，門檻 {fmt(thr, 0)} 年；租用一台每人工當量小時 ${fmt(hh, 0)}，工人 ${fmt(wage, 0)}", "Figure 自辦的單一分揀任務接近人工速度（廠商自述）", "上半年出貨約 69% 賣給科研、展演、政府；GXO 做過 45 個試點，執行長說尚未達到投資報酬"]]
cards.append(card("t5", "表 5｜誰已經跨過商業化門檻", "把各條線放在一起看：哪些真的賺錢、哪些只是模型說會賺？",
    f"<b>六條線裡，沒有一條可以說「已經被獨立證實」</b>。最接近的是倉儲搬運機器人：基準 {fmt(amr, 1)} 年回本（含第一年爬坡 {fmt(amrr, 1)} 年），但靠的是類比供應商說法的揀貨效率與假設的每站 5 台，悲觀情境比人工還貴。FSD 確定的是有人付費，不確定的是賺不賺。Robotaxi 的中國核心城市自述不計研發已打平，Waymo 只在我們的估計裡打平，兩者離攤完研發都還遠。人形機器人最遠。<b>追蹤順序：倉儲看事後回本數字，FSD 看退訂率，Robotaxi 看車隊里程與每車每日趟數，人形看工廠實測生產力。</b>",
    table(["產品", "現在到哪裡", "2026 年讀數（模型基準）", "最強的支持", "最強的反證"], rows, num_from=9, text_cols=(1, 2, 3, 4)),
    "各條線的門檻定義不同（回本期、每單位成本對價格），不能互相換算。「第一關」＝營運成本低於自家車資；「第二關」＝加上研發攤提後仍低於車資。倉儲的人形租用成本用 Agility 示意年費 10 萬美元，工時與生產力沿用人形模型同一組假設，未計監看人力。",
    f"{FW}、{FH}、{FR}、{FS}｜下游取數。GXO 投資人日（https://www.sec.gov/Archives/edgar/data/1852244/000185224426000058/gxo2026investordaypresen.htm）；Ocado 2026 半年報；Alphabet 2026 Q3 10-Q；小馬、文遠 2026 Q3 公告；IDC（經澎湃新聞轉述）。"))

lead = [f"<b>最接近賺錢的是倉儲搬運機器人與 FSD</b>：倉儲基準 {fmt(amr, 1)} 年回本（含第一年爬坡 {fmt(amrr, 1)} 年），但悲觀情境不划算、也沒有獨立驗證；FSD 有約 {fmt(q3sub, 2)} 百萬戶在付月費（年化約 ${fmt(q3arr, 1)}B），是否賺回研發沒有揭露。",
        f"<b>Robotaxi 最多過了一半</b>：中國核心城市自述不計研發已打平，Waymo 只在我們的估計裡打平，而且很脆弱；把研發等支出攤進去，Waymo 的成本約是車資的 {fmt(rat['WAYMO'][0], 0)} 倍，基準情境到 2032 年三家都還沒打平。Tesla 連第一關都還沒過。",
        f"<b>人形機器人最遠</b>：以 2026 年的假設算，回本約 {fmt(pay, 0)} 年，但換一個假設就從 {fmt(p50, 0)} 年到永遠不回本。基準情境 {cross} 年低於 {fmt(thr, 0)} 年，要降價與提升生產力同時做到；而生產力還沒有客戶公布過跨任務的實測。"]
tiles = [("倉儲 AMR 回本期", fmt(amr, 1), "年", "基準；悲觀 " + fmt(max(amr_lo, amr_hi), 1) + " 年"), ("FSD 付月費戶數", fmt(q3sub, 2), "百萬", "2026 年第三季"), ("Waymo 全成本 ÷ 車資", fmt(rat["WAYMO"][0], 0), "倍", "2026 年估計，含研發等"), ("人形回本期", "約 " + fmt(pay, 0), "年", f"2026 年假設；約 {fmt(p50, 0)} 年到不回本")]
navs = [("c1", "圖1 人形回本"), ("c2", "圖2 人形出貨"), ("c3", "圖3 Robotaxi每英里"), ("c4", "圖4 Robotaxi滲透"), ("c5", "圖5 FSD"), ("t1", "表1 人形經濟"), ("t2", "表2 零件價值"), ("t3", "表3 兩道關卡"), ("t4", "表4 智慧車"), ("t5", "表5 商業化分級")]
foot = f"資料：physical_ai/lines/ 各線單位經濟模型現行成品（{FH}、{FR}、{FS}、{FW}）。模型數字由程式自各檔讀出或換算；公司揭露與外部統計在各卡片下方附出處。基準、低、高為各線模型的情境值；多數輸入是估計或假設，區間很寬。圖上灰底的「預估」區從 2027 年起；2026 年的值多數也是模型估計而不是全年實績。"
out = page("Robonomics｜實體 AI 的單位經濟：跨過商業化門檻了沒", "需求層（機器人、自駕、Tesla）。讀法：先看 5 張圖，再看 5 張表；每張下方可展開看算法與來源。", lead, tiles, cards, foot, navs, meta_line(P, [("人形", FH), ("Robotaxi", FR), ("智慧車", FS), ("倉儲", FW)]))
open(sys.argv[1], "w").write(out)
write_ledger(sys.argv[2])
print("ok", len(LEDGER))
