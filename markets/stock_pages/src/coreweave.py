"""CoreWeave 個股閱讀頁 v1.0（從底層資料重做）。
資料：company-models coreweave/dist 的個股模型活頁簿（計算程式輸出）、wattonomics/data/wattonomics_snapshot_v0.4.0.json、markets/prices/closes_latest.csv。
不讀任何舊 HTML、html.json、版面程式。用法：python3 coreweave.py 輸出.html 清單.json"""
import json, sys, re, csv, glob
import lib
from stocklib import *

P = "CoreWeave"
wb = WB(P, "coreweave/dist/*CoreWeave個股模型_v*.xlsx")
N, S = wb.n, wb.s
WSNAP = "wattonomics/data/wattonomics_snapshot_v0.4.0.json"
WT = json.load(open(REPO + "/" + WSNAP))
RCOL["收支不足"] = "#8e6bbf"
SC = ["樂觀（A）", "基準（B）", "保守（C）"]


def W(fig, label, name):
    return reg(P, fig, label, float(WT["names"][name]), f"{WSNAP} 名稱 {name}")


def row(fig, label, sheet, r, cols, names=None):
    out = []
    for i, c in enumerate(cols):
        v = wb.raw(sheet, f"{c}{r}")
        out.append(reg(P, fig, f"{label} {names[i] if names else c}", v, f"{sheet}!{c}{r}") if isinstance(v, float) else None)
    return out


def F(v, d=1):
    return "—" if v is None else fmt(v, d)


def PC(v, d=1):
    return "—" if v is None else pct(v, d)


def RR(sheet, prefix, col="A"):
    """依 A 欄標籤（開頭相符、唯一）找列號：模型改版會插列（v5.0.9 Sens 頁多兩列，原寫死 C39 變成 KeyError），不寫死列號。"""
    hits = [r for r in range(1, 600) if str(wb.raw(sheet, f"A{r}") or "").startswith(prefix)]
    assert len(hits) == 1, (sheet, prefix, hits)
    return hits[0]


r_delay = RR("Sens", "融資受限：建置延後一年")
r_k = RR("Sens", "定價倍數 k 調整")
r_mult = RR("Sens", "Comparable 倍數 ±20%")
r_claim = RR("Sens", "J4")
r_altnd = RR("Sens", "同業淨負債改用 MarketScreener")
r_snap = RR("Sens", "快照檢查：data/sens_v50.json")
r_status = RR("Sens", "模型狀態")
r_bid = RR("Sens", "build_id")
def KR(key):
    """In 頁依 A 欄鍵（完全相同）找列號。"""
    hits = [r for r in range(1, 600) if wb.raw("In", f"A{r}") == key]
    assert len(hits) == 1, (key, hits)
    return hits[0]


c_wdcf = f"E{KR('w_dcf')}"


# ───────── 基本數字 ─────────
px = N("橫幅", "現價", "Val", "C4")
px_date = re.search(r"(\d{4}-\d{2}-\d{2}) 收盤", S("橫幅", "現價說明", "Val", "F4")).group(1)
tp = N("橫幅", "加權目標價", "Val", "C64")
up = N("橫幅", "上檔空間", "Val", "C66")
rate_val = S("橫幅", "估值評等", "Val", "C68")
rate = S("橫幅", "投資建議", "Val", "C71")
assert rate_val == rating(up) == "中立" and rate == "中立", (rate_val, rate)
gap_pt = N("橫幅", "距最近級距邊界（百分點，小數）", "Val", "C72")
tp_dcf = N("估值", "DCF 目標價", "Val", "C99")
tp_cmp = N("估值", "Comparable 目標價", "Val", "C100")
tp_cons = N("估值", "市場共識目標價", "Val", "C102")
w_dcf = N("估值", "DCF 權重", "In", c_wdcf)
mult = N("估值", "同業中位數倍數", "Val", "D45")
mult_dn = N("估值", "降一級所需同業倍數", "Val", "C90")
gate = row("收支", "收支關卡 FY2026–FY2030 自由現金流合計", "Fund", 5, "CDE", SC)
tpS = row("估值", "情境目標價", "Val", 60, "CDE", SC)
wacc = N("估值", "WACC", "Val", "C9")
build_id = S("資料狀態", "build_id", "Sens", f"D{r_bid}")
status = S("資料狀態", "模型狀態", "Sens", f"D{r_status}")
ver = build_id.split("-")[0]
bnd_dn = reg(P, "橫幅", "變成放空的目標價門檻（現價 ×0.75）", px * 0.75, "本頁計算：Val!C4 × 0.75")
bnd_up = reg(P, "橫幅", "估值評等升到買進的目標價門檻（現價 ×1.25）", px * 1.25, "本頁計算：Val!C4 × 1.25")
mult_up = N("估值", "升一級所需同業倍數", "Val", "C89")
# 每 MW 年收入的幾個讀數（第四季、每計費 MW 口徑）；In 頁 M 節
def ref_tp(prefix, c=None):
    r_ = RR("Sens", prefix)
    c = c or ("E" if isinstance(wb.raw("Sens", f"E{r_}"), float) else "C")
    return reg(P, "敏感度", str(wb.raw("Sens", f"A{r_}")), wb.raw("Sens", f"{c}{r_}"), f"Sens!{c}{r_}")


_ro = KR("p_own_q4")
q_lo = N("圖1", "第三季實績：每計費 MW 年收入", "In", f"D{_ro}"); q_base = N("圖1", "模型 FY2027 起採用：每計費 MW 年收入（中點）", "In", f"E{_ro}"); q_hi = N("圖1", "第四季指引換算：每計費 MW 年收入", "In", f"F{_ro}")
q_inc = N("圖1", "對照：今年新增產能平均", "In", f"E{KR('p_inc')}")
q_iren = N("圖1", "對照：IREN–Microsoft 合約每 MW 年收入", "In", f"E{KR('p_long')}"); q_arr = N("圖1", "對照：年底年化營收指引換算", "In", f"E{KR('p_arr')}"); q_rpo = N("圖1", "對照：未來 24 個月已簽訂單認列額換算（下限）", "In", f"E{KR('p_rpo')}")
q_need = reg(P, "圖1", "現價成立所需（換算成採用值的口徑）", q_base * wb.raw("RevDCF", "D5"), f"本頁計算：In!E{_ro} × RevDCF!D5")
q_neu = reg(P, "圖1", "變成放空的界線（換算成採用值的口徑）", q_base * wb.raw("RevDCF", "D7"), f"本頁計算：In!E{_ro} × RevDCF!D7")


def _cons_px_txt():
    """共識目標價日期當天的收盤（invest_map 的日線檔）與現價相比，由程式判斷高低。找不到該日收盤就不寫。"""
    for f_ in sorted(glob.glob(REPO + "/markets/invest_map/data/closes_*.csv")):
        for r_ in csv.DictReader(open(f_)):
            if r_["symbol"] == "CRWV" and r_["date"] == cons_date:
                c_ = reg(P, "資料狀態", f"共識目標價日（{cons_date}）收盤", float(r_["close"]), f"{f_[len(REPO) + 1:]} CRWV {cons_date}")
                d_ = reg(P, "資料狀態", "共識目標價日收盤相對現價", c_ / px - 1, "本頁計算：該日收盤 ÷ Val!C4 − 1")
                return f"當時股價 {fmt(c_, 2)} 美元，比現在{'高' if d_ >= 0 else '低'}約 {pct(abs(d_), 0)}。"
    return ""


# 最新收盤（模型若已接每週換價，即等於現價）
px2 = px2_date = None
for r in csv.DictReader(open(REPO + "/markets/prices/closes_latest.csv")):
    if r["symbol"] == "CRWV":
        px2 = reg(P, "資料狀態", "最新收盤（closes_latest）", float(r["close"]), "markets/prices/closes_latest.csv CRWV")
        px2_date = r["date"]
up2 = reg(P, "資料狀態", "以 closes_latest 收盤計的上檔空間", tp / px2 - 1, "本頁計算：Val!C64 ÷ 最新收盤 − 1")
SAMEPX = px2_date == px_date and abs(px2 - px) < 1e-6   # 模型已接每週換價（2026-12-17 起）：現價就是最新收盤


def U(v):
    return v / px - 1


def RG(u):
    """先看收支、再看估值：三情境收支都不過，估值評等為買進以上者改列「收支不足」。"""
    r = rating(u)
    return "收支不足" if r in ("買進", "強力買進") else r


def rspan(r):
    return f'<span style="color:{RCOL[r]};font-weight:650">{r}</span>'


# ───────── 1 命題與核心問題 ─────────
delay_tp = N("圖1", "建置延後一年的加權目標價", "Sens", f"C{r_delay}")
delay_txt = S("圖1", "建置延後一年的路徑", "Sens", f"B{r_delay}")
delay_mw = [float(x.replace(",", "")) for x in re.findall(r"[\d,]{4,}", delay_txt)]
assert len(delay_mw) == 4
k_lo = N("圖1", "每 MW 收入 ×0.9", "Sens", f"C{r_k}"); k_hi = N("圖1", "每 MW 收入 ×1.2", "Sens", f"E{r_k}")
m_lo = N("圖1", "同業倍數 −20%", "Sens", f"C{r_mult}"); m_hi = N("圖1", "同業倍數 +20%", "Sens", f"E{r_mult}")
claim_tp = N("圖1", "新增產能改用公司宣稱價格", "Sens", f"E{r_claim}")
wtxt = S("圖1", "情境權重說明", "Val", "F64")
wS = [float(x) / 100 for x in re.search(r"情境 (\d+)%／(\d+)%／(\d+)%", wtxt).groups()]
assert abs(sum(w * t for w, t in zip(wS, tpS)) - tp) < 1e-6
delay_single = reg(P, "圖1", "基準情境延後一年的單一情境目標價（反推）", (delay_tp - wS[0] * tpS[0] - wS[2] * tpS[2]) / wS[1], f"本頁計算：（Sens!C{r_delay} − 25% × Val!C60 − 25% × Val!E60）÷ 50%")
cases = [
    ("三情境加權＝模型目標價", tp),
    ("量：樂觀情境單獨（2030 年底 8 GW）", tpS[0]),
    ("量：基準情境單獨（5.6 GW）", tpS[1]),
    ("量：保守情境單獨（4.6 GW，只做已簽約）", tpS[2]),
    ("量：基準情境延後一年，單獨（反推）", delay_single),
    ("量：基準情境延後一年，三情境加權", delay_tp),
    ("價：每 MW 年收入高兩成", k_hi),
    ("價：每 MW 年收入低一成", k_lo),
    ("倍數：同業倍數高兩成", m_hi),
    ("倍數：同業倍數低兩成", m_lo),
    ("只看同業比較（不放現金流折現）", tp_cmp),
]
KEY1 = [0, 1, 3, 4, 7, 6]                        # 圖上只畫影響結論的六條，其餘在收合的表內
c_up = [reg(P, "圖1", f"{nm} 上檔", U(v), "本頁計算：目標價 ÷ Val!C4 − 1") for nm, v in cases]
c_rate = [RG(u) for u in c_up]
c_rows = [[esc(nm), fmt(v, 2), spct(u), rspan(rating(u)), rspan(r)] for (nm, v), u, r in zip(cases, c_up, c_rate)]

yrs5 = ["2026", "2027", "2028", "2029", "2030"]
_mw = [r for r in range(1, 400) if wb.raw("Thesis", f"A{r}") == "在役 MW（期末）"]   # 三個情境區塊各一列（A、B、C）；v5.0.9 插列後不寫死列號
assert len(_mw) == 3, _mw
mwA = row("圖2", "在役 MW A", "Thesis", _mw[0], "EFGHI", yrs5)
mwB = row("圖2", "在役 MW B", "Thesis", _mw[1], "EFGHI", yrs5)
mwC = row("圖2", "在役 MW C", "Thesis", _mw[2], "EFGHI", yrs5)
gwL = [W("圖2", f"Wattonomics v0.4.0 CoreWeave 年底在役 GW {y}", f"WIF_PlayerGW_YE_crwv_{y}") for y in yrs5]
gwSite = W("圖2", "Wattonomics v0.4.0 只看站點讀數 2030", "WIF_PlayerGW_YE_crwv_SiteOnly_2030")
gwD = [mwB[0] / 1000] + [reg(P, "圖2", f"建置延後一年路徑 {y}", v / 1000, f"Sens!B{r_delay}（字串內的 MW）÷ 1000") for y, v in zip(yrs5[1:], delay_mw)]
g = lambda arr: [v / 1000 for v in arr]
dl = [reg(P, "圖2", f"層級讀數 ÷ 延後一年路徑 − 1｜{y}", gwL[i] / gwD[i] - 1, "本頁計算") for i, y in enumerate(yrs5) if i > 0]
j49 = S("圖2", "模型對帳頁對主路徑讀數的註記", "Coord", "J49")
old_main = float(re.search(r"WIF_PlayerGW_YE_crwv_2030＝([\d.]+) GW", j49).group(1))
layer_vs_B = reg(P, "圖2", "層級讀數 ÷ 基準情境 2030", gwL[4] / (mwB[4] / 1000) - 1, "本頁計算")
old_layer30 = N("圖2", "模型讀的 Wattonomics v0.3.5 2030 年底 MW", "Coord", "E11")

_rs = [rating(v / px - 1) for v in tpS]
assert all(x == "中立" for x in _rs), _rs
S3 = "都是中立"
DLY = "低於放空門檻" if delay_tp < bnd_dn else "仍高於放空門檻"
LEAN = (f"較低的一端已經是放空（門檻 {fmt(bnd_dn, 2)} 美元）" if delay_single < bnd_dn else f"兩端都高於放空門檻 {fmt(bnd_dn, 2)} 美元")
LEAN2 = "會往放空靠" if delay_single < bnd_dn else "不變"
c1 = card("c1", "圖 1b", "把「量」換掉，評等會變嗎？",
          f"2030 年底建到多少（{F(mwA[4] / 1000, 1)}／{F(mwB[4] / 1000, 1)}／{F(mwC[4] / 1000, 1)} GW）影響不大：三個情境單獨的目標價 {fmt(tpS[0], 2)}／{fmt(tpS[1], 2)}／{fmt(tpS[2], 2)} 美元，{S3}。<b>影響大的是 2027–2028 年上線的快慢</b>：基準情境整條延後一年，單獨目標價從 {fmt(tpS[1], 2)} 掉到約 {fmt(delay_single, 1)} 美元（{spct(c_up[4])}，{c_rate[4]}）；連同另兩個情境加權後是 {fmt(delay_tp, 2)} 美元，{DLY} {fmt(bnd_dn, 2)} 美元。價格與同業倍數的影響更大：低一成或倍數低兩成，都會變成放空。",
          hbar_chart([cases[i] for i in KEY1], "美元", colors=[RCOL[c_rate[i]] for i in KEY1], ref=(px, f"現價 {fmt(px, 2)}"), ml=300) +
          fold(table(["讀法", "目標價（美元）", "相對現價", "只看估值的評等", "套收支關卡後"], c_rows), "展開全部 11 種讀法與評等"),
          f"口徑：「單獨」＝只看那一個情境的目標價（模型同一次計算的情境值）；「三情境加權」＝樂觀 {pct(wS[0])}／基準 {pct(wS[1])}／保守 {pct(wS[2])} 加權，評等依加權值判定。價與倍數各列都是模型換掉該輸入後整本重算的三情境加權值。延後一年一案模型只後移基準情境的路徑、另兩個情境不動，只給了加權值 {fmt(delay_tp, 2)}；「單獨（反推）」是本頁用加權公式倒推的，模型沒有直接輸出。延後一年影響這麼大，是因為同業比較法用的是 FY2028 的 EBITDA，上線慢一年，那一年的 EBITDA 就少一截，而淨負債照扣。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。收支關卡：FY2026–FY2030 自由現金流合計為負就不能列買進；這裡每一案的基準情境合計都是負的（基準 {fmt(gate[1], 1)} 十億美元），所以估值評等算出買進以上的，一律改列「收支不足」。顏色＝套關卡後的評等。量的三個情境共用同一組各世代單價與成本，只有在役 MW 路徑不同。另有一案沒有畫進圖：新增產能若照公司宣稱的每 MW 年收入計價，目標價 {fmt(claim_tp, 0)} 美元，尺度差太多，見表 4。",
          f"Val!C60:E60、C64、C100、C4；Sens!C{r_k}、E{r_k}、C{r_mult}、E{r_mult}、C{r_delay}、E{r_claim}；Fund!C5:E5。")

c2 = card("c2", "圖 2", "資料中心層現在給 CoreWeave 的量，落在哪一個情境？",
          f"<b>比模型的基準情境低、上線也慢</b>：Wattonomics 主路徑讀 CoreWeave 2030 年底在役 {F(gwL[4], 2)} GW，比基準情境 {F(mwB[4] / 1000, 1)} GW 少 {pct(-layer_vs_B)}。四條模型路徑中它最接近「延後一年」：2029–2030 年幾乎重合，2027、2028 年比延後一年高 {pct(dl[0])}、{pct(dl[1])}。<b>推論</b>：單看這條路徑，目標價會落在延後一年（約 {fmt(delay_single, 1)} 美元）與基準情境（{fmt(tpS[1], 1)} 美元）之間，較靠近前者；{LEAN}。模型沒有照這條路徑重跑過。",
          line_chart(yrs5, [
              {"name": "樂觀（A）", "y": g(mwA), "color": C[2]},
              {"name": "基準（B）", "y": g(mwB), "color": C[0], "label_pts": [1, 2, 3, 4]},
              {"name": "保守（C）", "y": g(mwC), "color": C[1]},
              {"name": "建置延後一年", "y": gwD, "color": "#9aa0a6", "dash": True},
              {"name": "Wattonomics 主路徑", "y": gwL, "color": "#191919", "label_pts": [1, 2, 3, 4]},
          ], "GW（年底在役，IT 口徑）", split=0),
          f"三個情境與延後路徑取自模型（情境的 2030 年底值是假設）。資料中心層對 CoreWeave 有兩個讀數：「只看站點」2030 年底 {F(gwSite, 0)} GW（＝公司目標上緣），與「主路徑」{F(gwL[4], 2)} GW（圖上黑線，取自 Wattonomics v0.4.0 快照）。模型的對帳頁對照的是前者（{F(old_layer30 / 1000, 0)} GW）；主路徑讀數在模型建立時已是 {fmt(reg(P, '圖2', '模型建立時的主路徑讀數 2030', old_main, 'Coord!J49（字串內數字）'), 2)} GW，模型把它列為參考、沒有用來設情境。所以這不是版本新舊的問題，而是模型選了哪一個讀數來對照。同業比較法取 FY2028 的 EBITDA，所以 2027–2028 年的差距比 2030 年的終點更要緊。2026 年底：模型 {F(mwB[0] / 1000, 2)} GW（公司年底目標）、層級 {F(gwL[0], 2)} GW（公司 9 月底實績）。圖上的資料中心層讀數已是 Wattonomics v0.4.0（2026-12-16）。",
          f"Thesis!E{_mw[0]}:I{_mw[0]}、E{_mw[1]}:I{_mw[1]}、E{_mw[2]}:I{_mw[2]}；Sens!B{r_delay}；{WSNAP} 的 CoreWeave 年底在役 GW（主路徑 2026～2030、只看站點 2030）；Coord!E11、J49。")

roicB = N("命題", "FY2029 稅後 ROIC B", "Thesis", f"D{RR('Thesis', '稅後 ROIC FY2029')}")
ext = row("命題", "Q4 2026–FY2030 外部融資合計", "Fund", 6, "CDE", SC)
ig = N("命題", "新增投資級債 B", "Fund", "D7"); eq = N("命題", "新股 B", "Fund", "D8"); hy = N("命題", "高息債 B", "Fund", "D9")
dil = row("命題", "累計稀釋", "Fund", 16, "CDE", SC)
p_need = N("命題", "支持現價所需 FY2030 每 MW 年收入", "RevDCF", "G5")
p_model = N("命題", "模型 FY2030 每 MW 年收入", "RevDCF", "H5")
p_claim = N("命題", "公司宣稱新約中點", "RevDCF", "J5")
gw_ab = N("命題", "每多 1 GW 的 DCF 企業價值 A 對 B", "Val", "C81")
gw_bc = N("命題", "每多 1 GW 的 DCF 企業價值 B 對 C", "Val", "C82")
props = table(["模型的三個命題", "模型現在的答案", "判讀"], num_from=9, rows=[
    ["每增加 1 MW，收入扣掉營運費用、租金與折舊後，報酬是否高於資金成本", f"基準情境 FY2029 稅後投入資本報酬率 {pct(roicB, 1)}，資金成本 {pct(wacc, 1)}。現金流折現口徑下，每多 1 GW 企業價值變動 {fmt(gw_ab, 1)}（樂觀對基準）、{fmt(gw_bc, 1)}（基準對保守）十億美元", "低於資金成本；這是模型在所列價格與成本假設下的輸出，不是獨立證據"],
    ["建置的資金缺口靠多少新債與新股補、股東被稀釋多少", f"基準情境 2026 年第四季～FY2030 需外部融資 {fmt(ext[1], 1)} 十億美元（借款 {fmt(ig, 1)}、新股 {fmt(eq, 1)}、高息債 {fmt(hy, 1)}），2030 年底累計稀釋 {pct(dil[1], 1)}", f"三個情境的 FY2026–FY2030 自由現金流合計都是負的（{fmt(gate[0], 1)}／{fmt(gate[1], 1)}／{fmt(gate[2], 1)}），收支關卡不過"],
    ["公司說新約每 MW 年收入遠高於模型，現價是否已反映公司說法", f"支撐現價所需的 FY2030 每 MW 年收入 {fmt(p_need, 2)} 百萬美元；模型 {fmt(p_model, 2)}；公司宣稱新約中點 {fmt(p_claim, 1)}", f"現價要求的價格比模型高 {pct(p_need / p_model - 1, 1)}，幾乎一樣：現價大致反映第三季實績與第四季指引的中間值，沒有反映公司宣稱的新約價"],
])
q3_act = N("圖1", "2026 年第三季每 MW 年營收實績（營收 × 4 ÷ 平均在役 MW）", "Recon", "B26")
need_gap = reg(P, "圖1", "支撐現價所需 ÷ 模型 − 1", p_need / p_model - 1, "本頁計算：RevDCF!G5 ÷ RevDCF!H5 − 1")
claim_x = reg(P, "圖1", "公司宣稱 ÷ 模型 FY2030", p_claim / p_model, "本頁計算：RevDCF!J5 ÷ RevDCF!H5")
ways0 = [("對照：IREN 的合約（舊版借用）", q_iren), ("第三季實績", q_lo), ("低於這裡就是放空", q_neu), ("模型採用（實績與指引的中點）", q_base), ("現價成立所需", q_need), ("第四季指引換算", q_hi), ("對照：今年新增產能的平均", q_inc), ("公司宣稱的新約（中點）", p_claim)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "CoreWeave 每 MW 一年收多少錢？現價又要求多少？",
          f"<b>第三季實際收 {fmt(q_lo, 2)} 百萬美元，第四季指引換算是 {fmt(q_hi, 2)}；模型從 FY2027 起取中點 {fmt(q_base, 2)}，現價要求 {fmt(q_need, 2)}，兩者幾乎一樣，所以評等是中立。</b>但低於 {fmt(q_neu, 2)}（比採用值少 {pct(1 - q_neu / q_base, 0)}）就變成放空，而第三季實績就在這條線以下。取中點是判斷，公司沒有揭露每 MW 的價格。",
          hbar_chart(ways0, "百萬美元／計費 MW·年", colors=["#9aa0a6", C[0], RCOL["放空"], RCOL[rate], "#191919", C[2], "#9aa0a6", C[1]], ml=260),
          f"分母都是計費 MW（在役 MW × 92%），以 2026 年第四季的機隊為準；第四季本身用指引值，FY2027 起用中點並依機隊的世代組合調整，模型 FY2030 是 {fmt(p_model, 2)}，現價成立所需 {fmt(p_need, 2)}。第四季指引換算＝（全年營收指引中點 − 前三季實績）× 4 ÷ 第四季平均計費 MW；指引是公司說法，而且含短約的高價，不能直接套用到以後各年。今年新增產能的平均＝前後兩季營收差 ÷ 計費 MW 差，雜訊大，只作對照（目標價 {fmt(ref_tp("對照：每 MW 年收入改用今年新增產能"), 2)} 美元）。另外兩個公司數據的換算：年底年化營收指引 {fmt(q_arr, 2)}；未來 24 個月已簽訂單認列額 {fmt(q_rpo, 2)}（分母含還沒簽約的產能，是下限）。「現價成立所需」與「放空的界線」是其他輸入不變、整本重算反解的結果。公司宣稱的新約價只講新約，口徑沒有說明。換成平均在役 MW 的口徑，第三季實績年化是 {fmt(q3_act, 2)} 百萬美元。",
          f"In!D{_ro}:F{_ro} 與 p_long、p_arr、p_rpo 各列；RevDCF!D5:H7、J5；Recon!B26。")
sec1 = sec("s1", "1　命題與核心問題", "模型的命題：已簽約的訂單能不能以高於資金成本的報酬轉成營收與現金，同時不讓資金缺口失控。營收＝在役 MW × 計費比例 × 每 MW 年收入。<b>核心問題：每 MW 一年收多少錢、多快上線。</b>會計年度＝日曆年。") + c0 + c1 + c2 + \
    tcard("t1", "表 1", "模型的三個命題，現在各自的答案是什麼？", f"前兩題的答案偏負面：<b>報酬率 {pct(roicB, 1)} 低於資金成本 {pct(wacc, 1)}</b>，到 FY2030 還要對外籌 {fmt(ext[1], 0)} 十億美元；第三題中性：現價要求的價格和模型差不多，不需要公司宣稱的高價。", props,
         "「公司宣稱」為公司說法（Interested-party），模型只拿來對照與做敏感度，不進基準。", f"Thesis!D{RR('Thesis', '稅後 ROIC FY2029')}；Val!C9、C81、C82；Fund!C5:E9、C16:E16；RevDCF!G5、H5、J5。")

# ───────── 2 估值 ─────────
four = [("① 現金流折現（DCF，情境加權）", tp_dcf), ("② 同業比較（情境加權）", tp_cmp), ("③ 加權目標價（評等依此）", tp), ("④ 市場共識目標價", tp_cons)]
a_dcf = N("圖3", "上檔歸因：DCF", "Val", "C73"); a_cmp = N("圖3", "上檔歸因：同業比較", "Val", "C74")
cons_txt = S("圖3", "共識目標價說明", "Val", "A102")
cons_date = re.search(r"(\d{4}-\d{2}-\d{2})", cons_txt).group(1)
c3 = card("c3", "圖 3", "四個目標價各是多少，離現價多遠？",
          f"<b>兩種方法完全不一致</b>：現金流折現是 0 美元（企業價值低於淨負債），同業比較 {fmt(tp_cmp, 2)} 美元，各占一半得加權目標價 {fmt(tp, 2)} 美元。只看現金流折現是強力放空，只看同業比較是{rating(U(tp_cmp))}（{spct(U(tp_cmp))}）。市場共識 {fmt(tp_cons, 0)} 美元是 {cons_date} 的數字，只能當歷史對照。",
          hbar_chart(four, "美元", colors=[C[0], C[1], "#191919", C[6]], ref=(px, f"現價 {fmt(px, 2)}（{px_date}）"), ml=260),
          f"上檔 {spct(up)}＝現金流折現貢獻 {spct(a_dcf)}＋同業比較貢獻 {spct(a_cmp)}。沒有使用歷史相對倍數（同業倍數不加減調整），所以「不用相對倍數」的結果與目標價相同。① 三情境現金流折現的股權價值都是負值，依有限責任取 0。② 同業前瞻企業價值 ÷ EBITDA 中位數 {fmt(mult, 2)} 倍 × FY2028 調整後 EBITDA，扣淨負債、除以股數，折回目標價時點；樂觀 25%／基準 50%／保守 25% 加權。③＝① × {pct(w_dcf)}＋② × {pct(1 - w_dcf)}（權重為 Assumed）。④ 為賣方平均（Interested-party）。目標價時點＝現價日後 12 個月。",
          f"Val!C99:C102、C73、C74、D45；In!{c_wdcf}。")

fy = ["FY2026 第四季", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
dcf_rows = []
for i, lab in enumerate(fy):
    dcf_rows.append([f"企業自由現金流 {lab}（十億美元）"] + [F(v, 1) for v in row("表2", f"FCFF {lab}", "Val", 19 + i, "CDE", SC)])
for lab, r in [("永續價值，FY2032 年底（十億美元）", 27), ("企業價值，評價日（十億美元）", 28), ("股權價值＝企業價值 − 淨負債＋稅盾（十億美元）", 32), ("每股價值（美元；負值取 0）", 33)]:
    dcf_rows.append([lab] + [F(v, 1) for v in row("表2", lab, "Val", r, "CDE", SC)])
ke = N("表2", "股權成本", "Val", "C5"); kd = N("表2", "稅後債務成本", "Val", "C6"); nd = N("表2", "淨負債", "Val", "C11"); mcap = N("表2", "股權市值", "Val", "C7"); debt = N("表2", "負債", "Val", "C8")
evB = N("表2", "企業價值 B", "Val", "D28")
npv_mw = N("表2", "換新 1 MW 的淨現值（稅後）", "Runoff", "C7"); be_mw = N("表2", "換新設備打平資金成本所需的每計費 MW 年收入", "Runoff", "C8"); md_mw = N("表2", "模型：新設備每計費 MW 年收入", "Runoff", "C9")
evS = row("表2", "企業價值", "Val", 28, "CDE", SC)
assert all(v < nd for v in evS) and evS[0] < 0 < evS[1]
t2 = tcard("t2", "表 2", "現金流折現為什麼還是 0？",
          f"因為<b>企業價值（{fmt(evS[0], 1)}／{fmt(evS[1], 1)}／{fmt(evS[2], 1)} 十億美元）都低於淨負債 {fmt(nd, 1)} 十億美元</b>，股權價值為負，每股取 0。這次改成：設備到期後若換新會虧，就停止換新、把現有設備用到報廢。改了之後企業價值變高，但仍蓋不過債；樂觀情境建得最多，企業價值反而是負的。",
          table(["項目"] + SC, dcf_rows),
          f"企業自由現金流＝稅後營業利益＋折舊 − 資本支出 − 營運資金增加（未扣利息；股票薪酬視為現金成本）。這和第 7 章收支關卡用的自由現金流（營業現金流 − 資本支出，已扣利息）口徑不同。折現率 {pct(wacc, 1)}（股權成本 {pct(ke, 1)}、稅後債務成本 {pct(kd, 1)}，依市值 {fmt(mcap, 1)} 與負債 {fmt(debt, 1)} 十億美元加權）。評價日 2026-09-30。表中逐年現金流與永續價值是「持續換新」的走法，FY2031、FY2032 因早年設備滿 6 年開始汰換而變差；企業價值取「持續換新」與「停止換新」較高者，三個情境都是後者較高。換新一台新設備，每計費 MW 一年要收 {fmt(be_mw, 2)} 百萬美元才打平資金成本，模型是 {fmt(md_mw, 2)}。停止換新的算法假設機房租約可以轉租或退場、不另計成本，偏樂觀。",
          "Val!C19:E28、C32:E33、C5:C11；Runoff!C7:C9、C26、C43、C60。")
peers = []
for r in (38, 39, 40):
    nm = S("表3", f"同業 {r}", "Val", f"A{r}")
    v = row("表3", nm, "Val", r, "CDGHJ", ["企業價值", "倍數", "EBITDA 率", "淨負債÷EBITDA", "營收成長"])
    peers.append([esc(nm), F(v[0], 1), F(v[1], 2), PC(v[2], 0), F(v[3], 2), PC(v[4], 0)])
v = row("表3", "CoreWeave 自身", "Val", 44, "CDGHJ", ["企業價值", "倍數", "EBITDA 率", "淨負債÷EBITDA", "營收成長"])
peers.append(["CoreWeave 自身（對照，不進中位數）", F(v[0], 1), F(v[1], 2), PC(v[2], 0), F(v[3], 2), PC(v[4], 0)])
own_mult = v[1]
alt_mult = N("表3", "替代口徑中位數", "Val", "D43"); alt_tp = N("表3", "替代口徑加權目標價", "Sens", f"E{r_altnd}")
t3 = tcard("t3", "表 3", "同業比較法用了哪些同業、倍數多少？",
          f"三家同業，中位數 {fmt(mult, 2)} 倍<b>剛好就是 Nebius 一家的數字</b>；倍數降到 {fmt(mult_dn, 2)} 倍就變成放空，升到 {fmt(mult_up, 2)} 倍估值評等升到買進（收支不過，會列「收支不足」）。同業淨負債換一個口徑，中位數變 {fmt(alt_mult, 2)} 倍、加權目標價 {fmt(alt_tp, 2)} 美元。",
          table(["同業", "企業價值（十億美元）", "企業價值 ÷ 未來一年 EBITDA（倍）", "EBITDA 率", "淨負債 ÷ EBITDA（倍）", "下一年營收成長"], peers),
          f"同業估值日 {px_date}，共識數字擷取於 2026-11-13、股價換成 {px_date} 收盤，未來 12 個月的 EBITDA 從 {px_date} 起算。Oracle 是混合業務（雲端以外的軟體占多數），可比性有限。「替代口徑」＝同業淨負債改用資料商的年底預估值（時點不一致），只作敏感度。CoreWeave 自身一列：企業價值＝現價市值＋淨負債，倍數的分母是財報前的 2027 年共識 EBITDA；後三欄為模型基準情境 FY2027。模型沒有 CoreWeave 的十年歷史倍數，所以不做歷史溢價調整。",
          f"Val!A38:J40、C44:J44、D43、D45、C90；Sens!E{r_altnd}。")
two = box("兩種估值方法一不一致：不一致，而且差距極大", [
    f"<b>只看現金流折現：0 美元，強力放空。</b>設備用 {pct(wacc, 1)} 的資金成本折現，換新一台賺不回本（每 MW 淨現值 {fmt(npv_mw, 2)} 百萬美元），企業價值蓋不過淨負債。",
    f"<b>只看同業比較：{fmt(tp_cmp, 2)} 美元，{rating(U(tp_cmp))}（收支不過，會列「收支不足」）。</b>用 Nebius 的 {fmt(mult, 2)} 倍乘 FY2028 的 EBITDA；EBITDA 沒有扣折舊，看不到設備會老舊這件事。",
    f"<b>目標價是兩者各半。</b>現金流折現的權重 30% 是 {fmt(wb.raw('Sens', f'C{RR('Sens', 'DCF 權重')}'), 2)} 美元，70% 是 {fmt(wb.raw('Sens', f'E{RR('Sens', 'DCF 權重')}'), 2)} 美元（放空）。這個目標價應當看成一個很寬的範圍，不是精確的數字。",
], cls="pend")
sec2 = sec("s2", "2　估值") + c3 + two + t2 + t3

# ───────── 3 敏感度 ─────────
# v5.0.8 的 Sens 列號 → 現行成品的列號（依 A 欄標籤開頭找；v5.0.9 在第 10 列前插入兩列分批定價案例）
SENS_LAB = {4: '相對倍數係數', 5: 'IF_HoldEcon 四世代', 6: '定價倍數 k 調整', 7: '每 MW 年收入（公司自己的數據）', 8: '舊法對照：每 MW 年收入借 IREN', 9: '舊法對照：設備到期一律換新', 10: 'J4', 11: '每 MW 年租金', 12: '管銷與研發費用率', 13: '股票薪酬 ÷ 營收', 14: '成長型資本支出提前', 15: 'AI 設備折舊年限', 16: 'AI 設備經濟汰換', 17: '2026-06-30 世代占比：H100', 18: '2026-06-30 世代占比：GB200', 19: '2027 年新增 GB300', 20: '2028 年起新增 GB300', 21: 'J5：', 22: 'Q4 額外客戶預付', 23: '客戶預付覆蓋比', 24: '營運資金增加', 25: '每年新股上限', 26: '高息債利率', 27: '投資級債上限', 28: '稅前債務成本', 29: '長期現金稅率', 30: '選擇權、RSU', 31: '無槓桿 β', 32: '股權風險溢酬', 33: 'WACC ±1pt', 34: 'RONIC − WACC', 35: '永續成長率 g', 36: 'DCF 權重', 37: '同業淨負債改用 MarketScreener', 38: 'Comparable 倍數 ±20%', 39: '融資受限：建置延後一年'}
M = {k: RR("Sens", v) for k, v in SENS_LAB.items()}
# v5.0.9 新增的分批定價兩案（新長約價套到新增產能與續約；與 J4 同屬「價格改用新約」、尺度大），不進龍捲風圖
NEWP = {r for r in range(1, 100) if str(wb.raw("Sens", f"A{r}") or "").startswith("分批定價")}
VAL_ROWS = {M[x] for x in (4, 28, 31, 32, 33, 34, 35, 36, 37, 38)}
biz, par, sens_all = [], [], {}
for r in range(4, M[39] + 1):
    nm = wb.raw("Sens", f"O{r}") or wb.raw("Sens", f"A{r}")
    if not isinstance(nm, str):
        continue
    a, b = wb.raw("Sens", f"D{r}"), wb.raw("Sens", f"F{r}")
    a = reg(P, "圖4-5", f"{nm} 低案", a, f"Sens!D{r}") if isinstance(a, float) else None
    b = reg(P, "圖4-5", f"{nm} 高案", b, f"Sens!F{r}") if isinstance(b, float) else None
    if a is None and b is None:
        continue
    sens_all[r] = (nm, a, b)
    if r == M[10] or r in NEWP or str(wb.raw("Sens", f"A{r}")).startswith("對照："):
        continue                                     # 公司宣稱價格案（+673%）尺度過大，另列表 5
    (par if r in VAL_ROWS else biz).append((nm, a, b))
mag = lambda t: max(abs(x) for x in t[1:] if x is not None)
NAMES = {"每 MW 年持有成本（Tokenomics） 四世代同時（Tokenomics 低／高成本）": "每 MW 年持有成本（上游低／高成本情境）", "每 MW 年收入（公司自己的數據）：第三季實績／第四季指引換算": "每 MW 年收入（第三季實績／第四季指引）", "舊法對照：每 MW 年收入借 IREN–Microsoft 合約（v5.0.9 以前的基準）": "舊法：每 MW 年收入借 IREN 合約", "舊法對照：設備到期一律換新（不允許停止汰換）": "舊法：設備到期一律換新",
         "每 MW 年租金（高＝Q2 實際租賃費用比率，A11）": "機房每 MW 年租金", "融資受限：建置延後一年（情境 B 路徑後移；原則 9）": "融資受限：建置延後一年",
         "Q4 額外客戶預付（公司稱逾 10.5）": "第四季額外客戶預付（公司稱逾 105 億美元）", "DCF 權重（A1）": "現金流折現的權重（30%／70%）", "同業淨負債改用 MarketScreener 當年度預估（替代口徑）": "同業淨負債改用年底預估（替代口徑）",
         "Comparable 倍數 ±20%": "同業倍數 ±20%", "管銷與研發費用率（扣 SBC）": "管銷與研發費用率（扣股票薪酬）", "無槓桿 β（自算產業 β ±0.3）": "β（±0.3）", "每年新股上限占市值（A12、原則 62）": "每年新股上限占市值", "選擇權、RSU、認股權證淨股數（低＝只計 RSU、高＝三項全額）": "員工股權稀釋股數", "定價倍數 k 調整": "每 MW 年收入（×0.9／×1.2）"}
ren = lambda t: (NAMES.get(t[0], t[0]),) + t[1:]
biz_top = [ren(t) for t in sorted(biz, key=mag, reverse=True)[:8]]
par_s = [ren(t) for t in sorted(par, key=mag, reverse=True) if mag(t) > 0]
n_zero = sum(1 for r in VAL_ROWS if r != M[4] and r in sens_all and mag(sens_all[r]) == 0)
c4 = card("c4", "圖 4", "哪些業務假設最能撼動目標價？",
          f"<b>每 MW 年收入壓過其他所有項目</b>：回到第三季實績 {spct(sens_all[M[7]][1])}，全期用第四季指引 {spct(sens_all[M[7]][2])}；改回舊版借 IREN 合約的做法是 {spct(sens_all[M[8]][1])}。在役量的項目只有建置延後一年（{spct(sens_all[M[39]][1])}；這是只後移基準情境的加權值）。目標價對價格這麼敏感，是因為負債很重：EBITDA 每動一點，扣掉固定的淨負債後，股權價值動得更多。",
          tornado(biz_top),
          "每一項都是把該輸入換成低值或高值後整本重算的加權目標價，除以基準。只列影響最大的 8 項。「低案／高案」指輸入的低值與高值，不是目標價的高低（例如機房租金高案使目標價下降）。每 MW 年收入的低案是第三季實績，高案是第四季指引換算（公司說法），基準是兩者的中點。公司宣稱價格、新增產能分批定價與標「對照」的各案不在圖內；公司宣稱價格一案見表 4。",
          f"Sens!A5:F{M[39]}（模型敏感度頁「低／高：相對基準」兩欄；分批定價兩案、J4 與標「對照」的列不列）。")
c5 = card("c5", "圖 5", "折現率、權重這些估值參數影響多大？",
          f"影響大的只有三項：同業淨負債口徑（{spct(sens_all[M[37]][2])}）、同業倍數 ±20%（{spct(sens_all[M[38]][1])}／{spct(sens_all[M[38]][2])}）、<b>現金流折現的權重</b>（30% 時 {spct(sens_all[M[36]][1])}、70% 時 {spct(sens_all[M[36]][2])}）。整體折現率 ±1 個百分點、永續成長率、永續期報酬率這 {n_zero} 項完全不動目標價，因為現金流折現已經是 0，再怎麼調還是 0；β 與股權風險溢酬只動" + (lambda a, b: f"約 {a}" if a == b else f" {a}～{b}")(pct(abs(sens_all[M[32]][1]), 1), pct(abs(sens_all[M[31]][1]), 1)) + "。",
          tornado(par_s),
          "β 與股權風險溢酬的小幅影響來自同業比較目標價折回目標價時點的那一小段折現。現金流折現權重影響這麼大的原因：現金流折現每股是 0，權重等於直接決定同業比較目標價要打幾折。權重 50% 為 Assumed。",
          f"Sens!A{M[4]}:F{M[38]}。")
t4rows = []
for r in [M[x] for x in (7, 6, 8, 9, 5, 11, 23, 39, 38, 36, 37, 10)]:
    nm = NAMES.get(sens_all[r][0], sens_all[r][0])
    lo_tp, hi_tp = wb.raw("Sens", f"C{r}"), wb.raw("Sens", f"E{r}")
    lo_g, hi_g = wb.raw("Sens", f"J{r}"), wb.raw("Sens", f"K{r}")
    cell = lambda tpv, gv, c: "—" if not isinstance(tpv, float) else f"{fmt(reg(P, '表4', f'{nm} 目標價 {c}', tpv, f'Sens!{c}{r}'), 2)}｜{rspan(RG(U(tpv)))}"
    gc = lambda gv, c: "—" if not isinstance(gv, float) else fmt(reg(P, "表4", f"{nm} 收支 {c}", gv, f"Sens!{c}{r}"), 1)
    if r == M[10]:
        nm = "新增產能每 MW 年收入改用公司宣稱中點"
    t4rows.append([esc(nm), esc(str(wb.raw("Sens", f"B{r}")).replace("Tokenomics ", "上游").replace("B 路徑", "基準路徑（MW）")), cell(lo_tp, lo_g, "C"), cell(hi_tp, hi_g, "E"), gc(lo_g, "J"), gc(hi_g, "K")])
n34 = S("表4", "評等脆弱點說明", "Val", "C95")
t4 = tcard("t4", "表 4", "各項假設變動時，評等與收支關卡會怎樣？",
          f"<b>沒有任何一案能讓五年自由現金流轉正</b>：連公司宣稱價格成立，合計仍是 {fmt(wb.raw('Sens', f'K{M[10]}'), 1)} 十億美元。所以估值算出買進以上，照規則也只能列「收支不足」。往下：每 MW 年收入回到第三季實績，目標價 {fmt(wb.raw('Sens', f'C{M[7]}'), 2)} 美元；低一成，{fmt(k_lo, 2)} 美元；兩者評等都是{RG(U(k_lo))}。EBITDA 率一直停在第三季實績，{fmt(ref_tp("對照：FY2027 調整後 EBITDA 率"), 2)} 美元，也剛好跌進放空。",
          table(["假設", "低／高設定", "低案：目標價（美元）｜評等", "高案：目標價（美元）｜評等", "低案：五年自由現金流合計（十億美元）", "高案：五年自由現金流合計（十億美元）"], t4rows, num_from=4),
          "目標價為三情境加權值；五年自由現金流合計＝基準情境 FY2026–FY2030。「低／高設定」的單位：每 MW 年收入與公司宣稱中點為百萬美元／MW·年，租金為百萬美元／MW·年，其餘為比例或倍數。評等欄已套收支關卡（估值評等為買進以上而收支為負者列「收支不足」）。",
          f"Sens!B、C、E、J、K 欄第 {'、'.join(str(M[x]) for x in (5, 6, 7, 8, 9, 10, 11, 23, 36, 37, 38, 39))} 列。")
sec3 = sec("s3", "3　敏感度") + c4 + c5 + t4

assert max(v for r in range(4, M[39] + 1) for v in (wb.raw("Sens", f"J{r}"), wb.raw("Sens", f"K{r}")) if isinstance(v, float)) < 0
assert RG(U(k_lo)) == RG(U(wb.raw("Sens", f"C{M[7]}"))) == "放空"
# ───────── 4 反向 DCF ─────────
rv = []
for r, lab in ((5, "加權目標價＝現價"), (6, "估值評等升到買進（上檔 +25%）"), (7, "變成放空（上檔 −25%）")):
    x = row("表5", lab, "RevDCF", r, "CDGHI", ["目標加權目標價", "價格係數", "FY2030 每 MW 年收入", "模型基準", "相對基準"])
    rv.append([lab, F(x[0], 2), F(x[1], 3), F(x[2], 2), F(x[3], 2), spct(x[4])])
sec4 = sec("s4", "4　反向 DCF：現價隱含什麼") + tcard("t5", "表 5", "要讓現價合理，每 MW 年收入要多少？",
    f"FY2030 每 MW 年收入要 {fmt(p_need, 2)} 百萬美元，只比模型的 {fmt(p_model, 2)} 高 {pct(wb.raw('RevDCF', 'I5'), 1)}。<b>比模型低 {pct(-wb.raw('RevDCF', 'I7'), 1)} 就變成放空</b>，高 {pct(wb.raw('RevDCF', 'I6'), 1)} 估值評等才升到買進。評等對價格假設非常敏感。公司宣稱的 {fmt(p_claim, 1)} 遠在這個區間之外：若新增產能真的照公司宣稱計價，目標價是 {fmt(claim_tp, 0)} 美元。",
    table(["反解目標", "目標加權目標價（美元）", "所需價格係數（基準＝1）", "FY2030 每 MW 年收入（百萬美元）", "模型基準（百萬美元）", "相對基準"], rv),
    "做法：其他輸入不變，只動每 MW 年收入的調整係數，整本重算，反解加權目標價等於目標值時的係數。因為現金流折現是 0，這張表實際上是在反解同業比較法。反解值是「現價隱含什麼」，不是評等門檻的依據。公司宣稱值為公司說法（Interested-party）；公司沒有說明分母是 IT 還是設施 MW。",
    f"RevDCF!C5:I7、J5；Sens!E{M[10]}。")

# ───────── 5 損益 ─────────
ys8 = ["FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]
revA = row("圖6", "營收 A", "PL", 11, "CDEFGHIJ", ys8); revB = row("圖6", "營收 B", "PL", 36, "CDEFGHIJ", ys8); revC = row("圖6", "營收 C", "PL", 61, "CDEFGHIJ", ys8)
c6 = card("c6", "圖 6", "三個情境的營收差在哪一年拉開？",
          f"FY2027 以前三情境相同（{fmt(revB[2], 1)} 十億美元），FY2028 起拉開：<b>FY2030 樂觀 {fmt(revA[5], 0)}、基準 {fmt(revB[5], 0)}、保守 {fmt(revC[5], 0)} 十億美元</b>。保守情境建到已簽約的 {F(mwC[4] / 1000, 1)} GW 就停，FY2030 以後營收幾乎持平。",
          line_chart(ys8, [{"name": "樂觀（A）", "y": revA, "color": C[2]}, {"name": "基準（B）", "y": revB, "color": C[0], "label_pts": [0, 1, 2, 3, 4, 5]}, {"name": "保守（C）", "y": revC, "color": C[1]}], "十億美元", split=0),
          "FY2025 為 10-K 實績；FY2026＝前三季實績加第四季模型；其後＝計費 MW × 每 MW 年收入。三情境共用同一組每 MW 價格與成本，差別只在在役 MW 路徑。",
          "PL!C11:J11、C36:J36、C61:J61。")
y7 = ys8[1:]
ebB = row("圖7", "調整後 EBITDA B", "PL", 41, "DEFGHIJ", y7); daB = row("圖7", "折舊攤銷 B", "PL", 44, "DEFGHIJ", y7); inB = row("圖7", "利息費用 B", "PL", 48, "DEFGHIJ", y7); niB = row("圖7", "淨利 B", "PL", 54, "DEFGHIJ", y7)
c7 = card("c7", "圖 7", "EBITDA 很大，為什麼到 FY2030 還在虧損？（基準情境）",
          f"FY2030 調整後 EBITDA {fmt(ebB[4], 1)} 十億美元，但折舊攤銷 {fmt(daB[4], 1)}、利息 {fmt(inB[4], 1)}，再扣股票薪酬後<b>仍虧 {fmt(-niB[4], 1)} 十億美元</b>；FY2026、FY2027 分別虧 {fmt(-niB[0], 1)}、{fmt(-niB[1], 1)}。公司的說法是「調整後」（不扣股票薪酬）淨利 2027 年仍虧、2028 上半年轉正；模型同口徑 FY2027 補計少算的利息後約 {fmt(N('圖7', 'FY2027 調整後淨利（補計半年利息）B', 'Recon', 'E50'), 1)}、FY2028 約 {fmt(reg(P, '圖7', 'FY2028 調整後淨利 B', niB[2] + wb.raw('PL', 'F43'), '本頁計算：PL!F54 + PL!F43'), 1)}（還沒補計利息），前者一致，後者比公司說法保守一些。模型的 EBITDA 率由第三季實績 {pct(N('圖7', 'Q3 調整後 EBITDA 率實績', 'Recon', 'B27'), 0)} 升到 FY2027 的 {pct(N('圖7', '模型 FY2027 調整後 EBITDA 率', 'Recon', 'E27'), 0)}，還沒發生。",
          line_chart(y7, [{"name": "調整後 EBITDA", "y": ebB, "color": C[2], "label_pts": [0, 2, 4, 6]}, {"name": "折舊攤銷", "y": daB, "color": C[1], "label_pts": [4]}, {"name": "利息費用", "y": inB, "color": C[6], "label_pts": [4]}, {"name": "淨利", "y": niB, "color": C[0], "label_pts": [0, 2, 4, 6]}], "十億美元", split=0),
          "調整後 EBITDA 是公司口徑（扣股票薪酬前）。折舊依會計年限 6 年攤提。利息以期初借款餘額計（模型慣例；新增借款當年不計息，利息略被低估，見風險登錄）。預測期的稅先用過去虧損扣抵，所以稅額很小。",
          "PL!D41:J41、D44:J44、D48:J48、D54:J54。")
ysI = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
IS, is_rows = {}, []
for lab, r, unit, kind in [("營收", 86, "十億美元", 1), ("營收年增率", 87, "%", 0), ("營業成本（不含折舊）", 88, "十億美元", 1), ("毛利", 89, "十億美元", 1), ("毛利率", 90, "%", 0), ("營業費用（含折舊）", 91, "十億美元", 1), ("營業利益", 92, "十億美元", 1), ("營業利益率", 93, "%", 0), ("利息費用淨額", 94, "十億美元", 1), ("其他收入", 95, "十億美元", 1), ("稅前利益", 96, "十億美元", 1), ("所得稅", 97, "十億美元", 1), ("稅後淨利", 98, "十億美元", 1), ("淨利率", 99, "%", 0), ("每股盈餘（完全稀釋）", 100, "美元", 2), ("完全稀釋加權股數", 101, "十億股", 2)]:
    IS[lab] = row("表6", lab, "PL", r, "CDEFGHIJ", ysI)
    is_rows.append([f"{lab}（{unit}）"] + [PC(v, 1) if kind == 0 else F(v, 2 if kind == 2 or (v is not None and abs(v) < 1) else 1) for v in IS[lab]])
t6 = tcard("t6", "表 6", "標準損益表（GAAP；基準情境；3 年實績＋5 年預估）",
          f"營收 FY2025 {fmt(IS['營收'][2], 1)} → FY2027 {fmt(IS['營收'][4], 1)} → FY2030 {fmt(IS['營收'][7], 1)} 十億美元；營業利益率到 FY2030 是 {pct(IS['營業利益率'][7], 1)}，<b>每股由 FY2025 虧損 {fmt(-IS['每股盈餘（完全稀釋）'][2], 2)} 美元，到 FY2027 縮小為虧損 {fmt(-IS['每股盈餘（完全稀釋）'][4], 2)} 美元、FY2030 虧損 {fmt(-IS['每股盈餘（完全稀釋）'][7], 2)} 美元</b>。",
          table(["項目"] + ysI, is_rows),
          "口徑 GAAP：公司的損益表與每股盈餘以 GAAP 為主（公司另揭露的調整後指標是 EBITDA 與營業利益，不是每股盈餘）。公司的營業成本不含折舊（折舊列在營業費用），所以毛利率偏高，營業利益率才是可比的獲利指標。FY2023–FY2025 為 10-K 實績；FY2026＝前三季實績加第四季模型，該欄的稅前利益與所得稅含前三季實際數。預測期其他收入設為 0。",
          "PL!C86:J101（模型「標準損益表」區塊）。")
sec5 = sec("s5", "5　損益") + c6 + c7 + t6

# ───────── 6 驅動因子 ─────────
ys7 = ["FY2026（第四季）", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
sg = {}
for lab, r in [("計費 MW", 30), ("每 MW 年持有成本", 31), ("長約每 MW 年收入", 32), ("隨需每 MW 年收入", 33), ("隨需占計費產能", 34), ("長約營收", 36), ("隨需營收", 37), ("合計營收", 39)]:
    sg[lab] = row("表7", lab, "Seg", r, "DEFGHIJ", ys7)
yb = ["FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
act9 = N("表7", "FY2026 前三季實績營收", "Seg", "D35")
c8 = card("c8", "圖 8", "營收是怎麼堆出來的？（基準情境）",
          f"公司只有一個報導分部（AI 雲端平台）；模型依合約型態拆成長約與隨需。<b>長約占 {pct(N('圖8', '長約占營收', 'Seg', 'E40'))}</b>，隨需雖只占計費產能 {pct(sg['隨需占計費產能'][1])}，單價約是長約的 {fmt(reg(P, '圖8', '隨需÷長約單價', sg['隨需每 MW 年收入'][1] / sg['長約每 MW 年收入'][1], '本頁計算：Seg!E33 ÷ Seg!E32'), 1)} 倍。FY2030 營收 {fmt(sg['合計營收'][4], 1)} 十億美元。",
          bar_chart(yb, [{"name": "前三季實績（未拆分）", "y": [act9] + [0] * 6, "color": "#9aa0a6"}, {"name": "長約", "y": sg["長約營收"], "color": C[0]}, {"name": "隨需", "y": sg["隨需營收"], "color": C[1]}], "十億美元", stacked=True, split=0),
          "營收＝計費 MW ×〔（1 − 隨需占比）× 長約每 MW 年收入＋隨需占比 × 隨需每 MW 年收入〕。FY2026 只拆第四季，前三季是公司未拆分的實績。兩者的加權合計校準到每 MW 年收入（第四季用指引，FY2027 起用中點）；拆分只是依相對價差分攤，不影響合計。隨需占比 10% 是假設；第三季 10-Q 說承諾合約占營收 98%，推得隨需約 2%。",
          "Seg!D30:J39、D35、E40。")
sg["合計營收"][0] = N("表7", "FY2026 第四季模型營收", "RPO", "D7")
fy26_full = N("表7", "FY2026 全年營收", "Seg", "D39")
t7rows = []
for lab, unit, d in [("計費 MW", "MW", 0), ("每 MW 年持有成本", "百萬美元", 2), ("長約每 MW 年收入", "百萬美元", 2), ("隨需每 MW 年收入", "百萬美元", 2), ("長約營收", "十億美元", 1), ("隨需營收", "十億美元", 1), ("合計營收", "十億美元", 1)]:
    t7rows.append([f"{lab}（{unit}）"] + [F(v, d) for v in sg[lab]])
t7 = tcard("t7", "表 7", "分部營收推導：量與價各是多少？（基準情境）",
          f"量：計費 MW 從 FY2027 的 {F(sg['計費 MW'][1], 0)} 增到 FY2030 的 {F(sg['計費 MW'][4], 0)}。價：長約每 MW 年收入 {F(sg['長約每 MW 年收入'][1], 2)} → {F(sg['長約每 MW 年收入'][4], 2)} 百萬美元，<b>比每 MW 年持有成本（{F(sg['每 MW 年持有成本'][1], 2)} → {F(sg['每 MW 年持有成本'][4], 2)}）還低 {pct(1 - sg['長約每 MW 年收入'][1] / sg['每 MW 年持有成本'][1], 0)}</b>，要靠單價較高的隨需補足；持有成本用上游的一般資金成本算，CoreWeave 的資金成本更高，所以報酬仍不夠。",
          table(["項目"] + ys7, t7rows),
          f"計費 MW＝平均在役 MW × 計費比例。FY2026 欄各列都是第四季；FY2026 全年營收 {fmt(fy26_full, 1)} 十億美元＝前三季實績 {fmt(act9, 1)}＋第四季。每 MW 年持有成本取自 Tokenomics（在役世代加權，經濟口徑，含資金成本）。長約與隨需每 MW 年收入＝持有成本 × 各自的定價倍數，加權後的總倍數由公司的實績與指引校準；兩者的相對價差取自 H100 現貨租金與長約價格。",
          "Seg!D30:J39；RPO!D7。")
pm = {}
for lab, r in [("模型", 43), ("Tokenomics 持有成本", 44), ("公司宣稱新約中點", 45), ("支撐現價所需", 46)]:
    pm[lab] = row("圖9", lab, "Recon", r, "CDEFGH", yb[1:])
c9 = card("c9", "圖 9", "每 MW 年收入：模型、公司說法、現價隱含值差多少？",
          f"公司宣稱新約 {F(pm['公司宣稱新約中點'][0], 1)} 百萬美元，是模型 FY2027 {F(pm['模型'][0], 2)} 的 {fmt(reg(P, '圖9', '公司宣稱 ÷ 模型 FY2027', pm['公司宣稱新約中點'][0] / pm['模型'][0], '本頁計算：Recon!C45 ÷ Recon!C43'), 1)} 倍。<b>現價隱含的值（{F(pm['支撐現價所需'][0], 2)}）只比模型高 {pct(pm['支撐現價所需'][0] / pm['模型'][0] - 1, 0)}</b>，離公司說法很遠。這個差距是全頁最大的不確定。",
          line_chart(yb[1:], [{"name": "公司宣稱新約中點", "y": pm["公司宣稱新約中點"], "color": C[1], "dash": True, "label_pts": [0]}, {"name": "支撐現價所需", "y": pm["支撐現價所需"], "color": "#191919"}, {"name": "模型", "y": pm["模型"], "color": C[0], "label_pts": [0]}], "百萬美元／MW·年", ymin=0),
          f"模型＝Tokenomics 每 MW 年持有成本 × 定價倍數，倍數由第三季實績與第四季指引的中點換算。模型高於實績：2026 年第三季每 MW 年營收（營收 × 4 ÷ 平均在役 MW）{fmt(N('圖9', 'Q3 每 MW 年營收實績', 'Recon', 'B26'), 2)} 百萬美元，模型同口徑 {fmt(N('圖9', '模型同口徑', 'Recon', 'E26'), 2)}（高 {pct(wb.raw('Recon', 'F26'), 0)}），差距要靠價格繼續上升才會補上。公司宣稱值為公司說法（Interested-party），分母口徑未說明。",
          "Recon!C43:H46、B26、E26。")
drv = []
for key_row, nm, note in [(KR('mwB_30'), "2030 年底在役 MW（基準情境）", "三情境 8,000／5,600／4,600；樂觀＝公司目標上緣"), (KR('u_bill'), "計費比例", "公司未揭露計費 MW"), (KR('he_gb300'), "每 MW 年持有成本（GB300）", "百萬美元／MW·年；讀 Tokenomics v22.0"), (KR('p_own_q4'), "每計費 MW 年收入（FY2027 起）", "百萬美元；低＝第三季實績，高＝第四季指引換算（公司說法），基準＝兩者中點"), (KR('k_mix'), "定價倍數（長約與隨需加權）", "倍；＝收入 ÷ 持有成本；大於 1 表示價格高於上游口徑的持有成本"), (KR('life_ai'), "AI 設備折舊年限（年）", "會計年限，不等於經濟壽命"), (KR('rent_mw'), "租賃機房每 MW 年租金", "百萬美元／MW·年"), (KR('prepay_cov'), "客戶預付覆蓋比（預付 ÷ 資本支出）", "沿用舊版設定"), (KR('w_dcf'), "現金流折現的權重", "其餘為同業比較")]:
    v = row("表8", nm, "In", key_row, "DEF", ["低", "基準", "高"])
    t = S("表8", f"{nm} 標記", "In", f"G{key_row}")
    f2 = lambda x: "—" if x is None else (pct(x, 0) if key_row in (KR("u_bill"), KR("prepay_cov"), KR("w_dcf")) else fmt(x, 0) if x > 100 or key_row == 64 else fmt(x, 2))
    drv.append([esc(nm), f2(v[1]), f"{f2(v[0])}～{f2(v[2])}" if v[0] is not None and v[2] is not None else "—", tag(t), esc(note)])
t8 = tcard("t8", "表 8", "主要驅動因子的來源等級", "量（在役 MW）、計費比例、預付比例、權重都是<b>假設</b>；價格取<b>公司實績與指引的中點</b>，也是判斷；持有成本與折舊年限讀上游模型。",
           table(["驅動因子", "基準", "敏感度低～高", "來源等級", "說明"], drv, num_from=9),
           "來源等級取自模型輸入頁每列的單一主要標記。Derived＝由其他數字換算，強度取決於換算；Analogy＝由可比對象類推；Assumed＝沒有實證基礎；本頁其他地方的 Interested-party＝來源有利害關係（如公司自己的說法）。數值單位見各列名稱與說明欄。",
           "In!D:G 欄 mwB_30、u_bill、he_gb300、life_ai、p_own_q4、k_mix、rent_mw、prepay_cov、w_dcf 各列。")
sec6 = sec("s6", "6　驅動因子", "營收＝在役 MW × 計費比例 × 每 MW 年收入；以下只列基準情境。") + c8 + t7 + c9 + t8

# ───────── 7 專屬模組：資金缺口與融資 ─────────
cf = {s: row("圖10", f"累計自由現金流 {s}", "CF", r, "DEFGH", yrs5) for s, r in zip(SC, (111, 112, 113))}
c10 = card("c10", "圖 10｜模組一：收支關卡", "五年下來，現金缺口累積到多少？",
           f"到 FY2030 累計自由現金流：樂觀 {fmt(cf[SC[0]][4], 0)}、基準 {fmt(cf[SC[1]][4], 0)}、保守 {fmt(cf[SC[2]][4], 0)} 十億美元。<b>建得越多，缺口越大</b>；五年之內，只有保守情境的 FY2030 單年為正。三情境合計都是負的，收支關卡不過，照規則不能列買進。",
           line_chart(["FY" + y for y in yrs5], [{"name": "樂觀（A）", "y": cf[SC[0]], "color": C[2], "label_pts": [4]}, {"name": "基準（B）", "y": cf[SC[1]], "color": C[0], "label_pts": [0, 4]}, {"name": "保守（C）", "y": cf[SC[2]], "color": C[1], "label_pts": [4]}], "十億美元（自 FY2026 起累計）", ref=(0, "收支平衡")),
           f"自由現金流＝營業現金流 − 現金資本支出（無股利）。FY2026 含前三季實績。對照股權市值 {fmt(mcap, 1)} 十億美元（評價日股數 × 現價）：基準情境的五年缺口約是市值的 {fmt(reg(P, '圖10', '基準缺口 ÷ 市值', -gate[1] / mcap, '本頁計算：−Fund!D5 ÷ Val!C7'), 1)} 倍。",
           "CF!D111:H113；Fund!C5:E5；Val!C7。")
fb = {lab: row("圖11", lab, "Fund", r, "DEFGHIJ", ys7) for lab, r in [("新增投資級債", 24), ("新股", 25), ("高息債", 26), ("借款合計", 28), ("淨負債÷EBITDA", 29), ("利息保障倍數", 30), ("累計稀釋", 32)]}
c11 = card("c11", "圖 11｜模組二：缺口怎麼補", "缺口靠什麼錢補？（基準情境）",
           f"主要靠舉債：2026 年第四季～FY2030 外部融資 {fmt(ext[1], 1)} 十億美元中，一般借款（模型稱投資級債）{fmt(ig, 1)}、高息債 {fmt(hy, 1)}、新股 {fmt(eq, 1)}。借款從 {fmt(fb['借款合計'][0], 0)} 增到 FY2030 的 {fmt(fb['借款合計'][4], 0)} 十億美元。<b>模型假設債市每年都願意借</b>；FY2027 一年就要籌 {fmt(N('圖11', 'FY2027 外部融資需求', 'Fund', 'E23'), 1)} 十億美元。",
           bar_chart(ys7, [{"name": "投資級債", "y": fb["新增投資級債"], "color": C[0]}, {"name": "高息債", "y": fb["高息債"], "color": C[1]}, {"name": "新股", "y": fb["新股"], "color": C[2]}], "十億美元", stacked=True),
           "補缺口的順序（模型規則）：先用現金（保留 20 億美元），再借投資級債（借款不超過 EBITDA 的 4.5 倍），再發新股（每年不超過市值 20%），最後才是高息債。「投資級債」是模型對這一層借款的稱呼，利率用公司 2032 年到期票據的票面利率；不代表公司有投資級信評。",
           "Fund!D23:J26、D28:J28、D6:D9。")
frows = []
for lab, r, d, isp in [("FY2026–FY2030 自由現金流合計（十億美元）", 5, 1, 0), ("外部融資合計（十億美元）", 6, 1, 0), ("　投資級債", 7, 1, 0), ("　新股", 8, 1, 0), ("　高息債", 9, 1, 0), ("最大單年新增舉債（十億美元）", 10, 1, 0), ("淨負債 ÷ 調整後 EBITDA，最差年（倍；警戒 4.5）", 12, 2, 0), ("利息保障倍數，最差年（倍；警戒 3）", 13, 2, 0), ("2030 年底累計稀釋", 16, 1, 1)]:
    v = row("表9", lab, "Fund", r, "CDE", SC)
    frows.append([lab] + [PC(x, 1) if isp else F(x, d) for x in v])
lev = row("表9", "淨負債÷EBITDA 最差年", "Fund", 12, "CDE", SC); cov = row("表9", "利息保障最差年", "Fund", 13, "CDE", SC)
t9 = tcard("t9", "表 9｜模組三：融資可行性", "三個情境各要籌多少錢、槓桿會到哪裡？",
          f"三個情境的淨負債 ÷ EBITDA 最差年 {F(lev[0], 2)}／{F(lev[1], 2)}／{F(lev[2], 2)} 倍，<b>都在 4.5 倍警戒之下，但差得不多</b>；利息保障倍數最差 {F(cov[1], 2)} 倍（警戒 3 倍）。樂觀情境要籌 {fmt(ext[0], 0)} 十億美元。價格若停在第三季實績，EBITDA 變小，槓桿會更高。",
          table(["項目"] + SC, frows),
          "警戒只是提示，模型不會因為超過警戒就停止借款。第四季已完成的 12 月增資（5,000 萬股、29.6 億美元）與市價發行（約 6.5 億美元，股數是估計）已放進期初股數與現金，不在「新股」一列；累計稀釋一列有包含。另附的 5,000 萬股認股權證履約價 95 美元，現價低於它，沒有計入。模型推估的未來新股（只有樂觀情境有）算進同業比較法的股數，不算進現金流折現的每股價值。",
          "Fund!C5:E16。")
rp = {lab: row("表10", lab, "RPO", r, "DEFGHIJ", ys7) for lab, r in [("合約排程", 5), ("模型營收 B", 7), ("覆蓋率", 9), ("未被合約覆蓋", 10)]}
mat = row("表10", "既有借款到期", "Debt", 30, "DEFGH", ["2026Q4", "2027", "2028", "2029", "2030"])
t10 = tcard("t10", "表 10｜模組四：訂單與到期債", "已簽的訂單撐得起模型的營收嗎？既有借款何時到期？",
           f"FY2027 模型營收約 {pct(rp['覆蓋率'][1], 0)} 由已簽訂單覆蓋；<b>FY2030 只剩 {pct(rp['覆蓋率'][4], 0)}</b>，另外 {F(rp['未被合約覆蓋'][4], 1)} 十億美元要靠新簽或隨需。既有借款 FY2027 到期 {F(mat[1], 1)} 十億美元，模型假設全部以原利率展延。",
           table(["項目"] + ys7, [["已簽訂單排程（十億美元）"] + [F(v, 1) for v in rp["合約排程"]], ["模型營收，基準情境（十億美元）"] + [F(v, 1) for v in rp["模型營收 B"]], ["覆蓋率（倍）"] + [F(v, 2) for v in rp["覆蓋率"]], ["未被訂單覆蓋的營收（十億美元）"] + [F(v, 1) for v in rp["未被合約覆蓋"]], ["既有借款到期／攤還（十億美元）"] + [F(v, 1) for v in mat] + ["—", "—"]]),
           "已簽訂單＝公司揭露的剩餘履約義務，依公司分桶平均攤到各年（Interested-party 的分桶）。覆蓋率大於 1＝已排程金額高於模型營收。借款到期表取自 10-Q 附註；2031 年以後另有到期，未列。",
           "RPO!D5:J10；Debt!D30:H30。")
sec7 = sec("s7", "7　CoreWeave 專屬模組：資金缺口與融資", "先看收支、再看估值：收支不過就不能列買進。") + c10 + c11 + t9 + t10

# ───────── 8 對帳 ─────────
g_rows = []
for r, lab in [(5, "FY2026 營收（十億美元）"), (7, "FY2026 調整後營業利益（十億美元）"), (9, "FY2026 資本支出，公司口徑（十億美元）"), (12, "2026 年底年化營收（十億美元）"), (13, "2026 年第四季利息費用（十億美元）")]:
    v = row("表11", lab, "Recon", r, "BEF", ["指引中點", "模型", "差距"])
    g_rows.append([lab, F(v[0], 2), F(v[1], 2), spct(v[2])])
rev_g = row("表11", "FY2026 營收", "Recon", 5, "BEF"); q4need = N("表11", "達指引所需 Q4 每 MW 年收入", "Recon", "C19"); q4mod = N("表11", "模型 Q4 每 MW 年收入", "Recon", "B19")
t11 = tcard("t11", "表 11", "模型和公司 FY2026 指引對得上嗎？",
           f"<b>營收 {F(rev_g[1], 2)} 十億美元等於指引中點，這是設定出來的，不是驗證</b>：第四季的每 MW 年收入就是用這個指引校準的（{fmt(q4mod, 2)} 百萬美元）。沒有拿來校準的兩項有出入：調整後營業利益{esc(S('表11', '營業利益相對指引區間', 'Recon', 'E8').replace(" pt", " 個百分點"))}，第四季利息{esc(S('表11', '利息相對指引區間', 'Recon', 'E15'))} 十億美元，兩者都讓模型偏樂觀。<b>第四季財報（預計 2027 年 2 月前後）會直接檢驗。</b>",
           table(["項目", "公司指引中點", "模型", "模型相對指引"], g_rows),
           "除營收外，其他指引只作對照。年化營收口徑不同：公司是年底單月 × 12，模型是第四季平均 × 4。利息差距的機制：模型以期初餘額計息，當季新增借款不計息。",
           "Recon!B5:F13、E8、E15、B19、C19。")
c0 = []
for r, lab in [(38, "營收：前三季累計（十億美元）"), (39, "營收：第三季年化（十億美元）"), (41, "每 GW 資本支出：公司口徑（十億美元／GW）"), (51, "每 MW 年收入：前三季實績隱含（百萬美元）")]:
    v = row("表12", lab, "Coord", r, "DEF", ["公司實績", "層級隱含", "差距"])
    c0.append([lab, F(v[0], 2), F(v[1], 2), spct(v[2]), esc(str(wb.raw("Coord", f"G{r}")))])
lv = []
for r in range(6, 12):
    lv.append([esc(S("表12", f"讀取項 {r}", "Coord", f"A{r}").split("｜")[0].replace(" IF_HoldEcon", "").replace(" IF_CapexIT", "").replace(" IF_OpexGW", "").replace("（mw_crwv）", "") + ("｜" + wb.raw("Coord", f"A{r}").split("｜")[1] if "｜" in wb.raw("Coord", f"A{r}") else "")), esc(S("表12", f"版本 {r}", "Coord", f"B{r}")), F(N("表12", f"採用值 {r}", "Coord", f"D{r}"), 2 if r < 10 else 0), esc(S("表12", f"單位 {r}", "Coord", f"C{r}").replace("US$M", "百萬美元"))])
t12 = tcard("t12", "表 12", "模型讀了哪一版的上游資料？和公司實績對得上嗎？",
           f"模型讀 Tokenomics v22.0 的價格與成本；<b>模型的量（在役 MW）是自設的情境假設，不讀 Wattonomics</b>，Wattonomics v0.3.5 只在對帳頁當對照（2030 年底 {F(old_layer30 / 1000, 0)} GW＝公司目標上緣）。當時的主路徑讀數只列參考；現行 v0.4.0 的主路徑是 {F(gwL[4], 2)} GW（圖 2）。實績對帳兩項（營收、每 GW 資本支出）都在 ±{pct(N('表12', '對帳門檻', 'Coord', 'D15'), 0)} 門檻內。",
           table(["讀取項", "層級與版本", "模型採用值", "單位"], lv, num_from=2) + table(["實績對帳", "公司實績", "層級隱含值", "差距", "狀態"], c0),
           "三層取值方向：Tokenomics → Wattonomics → 個股。量的部分是「同源」：Wattonomics v0.3.5 的 CoreWeave 值本身就讀公司實績與公司目標，所以量的對帳不是獨立檢驗；實際被檢驗的只有單位經濟（每 MW 收入對持有成本、每 GW 資本支出）。每 MW 年收入一列：前三季實績低於持有成本，模型 FY2027 起採用的中點略高於持有成本，兩者的差就是本頁最大的不確定。",
           "Coord!A6:D11、D15、D38:G41、D51:G51。")
sec8 = sec("s8", "8　對帳", "") + t11 + t12

# ───────── 9 資料狀態 ─────────
chk = [("分部合計 − 合併營收（損益頁）", "PL", "J5"), ("加權上檔三段相加 − 上檔空間", "Val", "C76"), ("外部融資 − 三項合計（基準情境）", "Fund", "D17"), ("FY2030 累計自由現金流 − 收支關卡", "CF", "H114"), ("債務逐檔合計 − 10-Q 本金", "Debt", "E26"), ("敏感度快照基準 − 現值", "Sens", f"C{r_snap}"), ("反解快照基準 − 現值", "RevDCF", "C9"), ("營收前三季實績 − 命題頁實績", "Coord", "D54")]
chk_rows = []
for nm, sh, ce in chk:
    v = N("表13", nm, sh, ce)
    chk_rows.append([nm, f"{v:.2g}", '<span class="good">通過</span>' if abs(v) < 1e-6 else '<span class="bad">不為 0</span>'])
dcf_ok = S("表13", "DCF 有效性", "Val", "C80")
chk_rows.append(["現金流折現有效性（企業價值大於 0、永續價值占比低於 100%）", "—", f'<span class="bad">{esc(dcf_ok.replace("有情境 DCF 失效：A B", "樂觀、基準兩個情境不適用（永續價值占比超過 100%）"))}</span>'])
rf_txt = S("表13", "ke 說明", "Val", "F5")
rf_date = re.search(r"美債 10 年期 (\d{4}-\d{2}-\d{2})", rf_txt).group(1)
dates = [["股價與同業股價（模型採用）", px_date], ] + ([] if SAMEPX else [[f"最新收盤（模型未採用）：{fmt(px2, 2)} 美元", px2_date]]) + [["財報", "2026 年第三季（新聞稿 2026-11-10、10-Q 2026-11-12）"], ["同業共識擷取日", "2026-11-13"], ["無風險利率", rf_date], ["市場共識目標價", cons_date], ["上游版本", "Tokenomics v22.0、Wattonomics v0.3.5"]]
t13 = tcard("t13", "表 13", "模型自己的核對列都通過嗎？這份資料多新？",
           f"模型版本 {ver}，建置代號 {build_id}，狀態 <b>{status}</b>（＝敏感度快照與現行輸入一致）。數字核對列全數為 0；核對列中不通過的是現金流折現有效性：樂觀與基準兩個情境的永續價值超過企業價值，持續換新的走法不成立，所以企業價值改取停止換新的算法（表 2）。" + (f"股價與同業股價都已用每週換價的 {px_date} 收盤（{fmt(px, 2)} 美元）。" if SAMEPX else f"<b>股價停在 {px_date}</b>（{fmt(px, 2)} 美元）；{px2_date} 收盤是 {fmt(px2, 2)} 美元，若只換現價、其他不動，上檔 {spct(up2)}。"),
           table(["核對列（應為 0）", "值", "結果"], chk_rows) + table(["資料項", "資料日期"], dates, num_from=9),
           "核對列取自模型各頁。" + ("" if SAMEPX else f"「只換現價」是本頁的簡化計算：同業比較目標價用的同業股價也停在 {px_date}，同業股價變動後目標價也會變，所以這個數字只表示方向。"),
           f"PL!J5；Val!C76、C80、F5、A102；Fund!D17；CF!H114；Debt!E26；Sens!C{r_snap}、D{r_status}、D{r_bid}；RevDCF!C9；Coord!D54；markets/prices/closes_latest.csv。")
px_trig = reg(P, "失效", "使上檔＝−25% 的股價", tp / 0.75, "本頁計算：Val!C64 ÷ 0.75")
px_gap = reg(P, "失效", "最新收盤距該股價", px_trig / px2 - 1, "本頁計算")
inval = box("什麼情況會推翻現在的評等（可觀察）", [
    f"<b>價格（最關鍵）</b>：每計費 MW 年收入回到 {fmt(q_neu, 2)} 百萬美元以下（採用 {fmt(q_base, 2)}，第三季實績 {fmt(q_lo, 2)}），就變成放空。可觀察：2027 年 2 月前後第四季財報的營收 ÷ 平均計費 MW，以及 2027 年營收指引。",
    f"<b>獲利率</b>：模型 FY2027 的 EBITDA 率 {pct(wb.raw('Recon', 'E27'), 0)}，第三季實績 {pct(wb.raw('Recon', 'B27'), 0)}。若一直停在第三季水準，目標價 {fmt(ref_tp('對照：FY2027 調整後 EBITDA 率'), 2)} 美元，也剛好是放空。可觀察：每季調整後 EBITDA 率。",
    f"<b>同業倍數與股價</b>：同業倍數由 {fmt(mult, 2)} 降到 {fmt(mult_dn, 2)} 倍，或股價漲過 {fmt(px_trig, 2)} 美元而模型不變（還差 {pct(px_gap, 0)}），就變成放空。",
    f"<b>要變成買進</b>：估值評等升到買進，要每 MW 年收入高 {pct(wb.raw('RevDCF', 'I6'), 0)} 或同業倍數升到 {fmt(mult_up, 2)} 倍；但五年自由現金流仍是負的，到時只會列「收支不足」。敏感度頁沒有任何一案能讓收支轉正。",
    "<b>資金（模型自列）</b>：若淨負債 ÷ EBITDA 超過 4.5 倍仍能以投資級利率借到錢，或客戶預付明顯高於資本支出的 8%，模型的融資成本與稀釋就估得太高。可觀察：公司票據殖利率、10-Q 的遞延收入。",
    "<b>設備壽命（模型自列）</b>：若 GPU 實際汰換早於 6 年，折舊與汰換支出被低估。可觀察：二手 H100 租金指數。",
])
pend = box("新證據可能要改模型輸入的地方（先列出，尚未決定；這次沒有動）", [
    f"<b>基準情境的量，要不要改對照資料中心層的主路徑讀數。</b>模型對帳頁對照的是公司目標讀數（2030 年底 {F(old_layer30 / 1000, 0)} GW）；主路徑讀數是 {F(gwL[4], 2)} GW，比基準情境低 {pct(-layer_vs_B)}，2027–2028 年上線也較慢。推論：基準若改照這條路徑，單一情境目標價介於約 {fmt(delay_single, 1)} 與 {fmt(tpS[1], 1)} 美元之間，估值評等{LEAN2}。Wattonomics v0.4.0 的新 GW 已出來（2026-12-16），本頁的資料中心層讀數已改讀 v0.4.0；個股模型本身還沒重讀。建議模型端更新時把這條路徑做成正式情境重跑。",
] + ([] if SAMEPX else [f"<b>現價過期。</b>模型用 {px_date} 收盤 {fmt(px, 2)} 美元，{px2_date} 收盤 {fmt(px2, 2)} 美元。預設：下次每週換價更新。"]) + [
    f"<b>現金流折現是 0 時，權重 50% 還合不合理。</b>現在的加權目標價等於同業比較目標價直接打對折。權重 30% 時目標價 {fmt(wb.raw('Sens', f'C{M[36]}'), 2)} 美元、70% 時 {fmt(wb.raw('Sens', f'E{M[36]}'), 2)} 美元。這是估值方法的判斷，尚未決定。預設：維持 50%，並列兩個數字。",
    f"<b>市場共識目標價過期。</b>{fmt(tp_cons, 0)} 美元是 {cons_date} 的數字，" + _cons_px_txt() + "預設：下次改版更新（只影響對照，不影響目標價）。",
    f"<b>同業中位數只靠一家。</b>三家同業中 Oracle 是混合業務，中位數等於 Nebius 的倍數；共識數字是 11-13 擷取的，已超過一個月。預設：維持，下次改版檢查有沒有更合適的同業。",
    f"<b>105 億美元客戶預付要不要計入。</b>公司 12-07 說三個月內可收逾 105 億美元客戶預付與押金，基準沒有計。若第四季全數收到，目標價 {fmt(wb.raw('Sens', f'E{M[22]}'), 2)} 美元，仍是中立。預設：看到財報的遞延收入再計。",
    "<b>公司還沒給 2027 年營收指引。</b>第三季法說只說 2027 年仍虧損、2028 上半年轉正。正式指引出來後，要用它重算每 MW 年收入。",
], cls="pend")
risk = box("沒有進目標價的風險（模型風險登錄）", [
    "客戶集中：第二季 10-Q 最大客戶占 36%、次大 26%；未建模（合約條款未揭露）。",
    "虧損扣抵的使用限制（股權變動後可能受限）：未建模，資料未揭露。",
    "可轉債轉股與市價發行計畫剩餘額度的稀釋：部分建模（第四季約 6.5 億美元已估入）。",
    "站點交付延誤（房東交付進度）：以保守情境代表。",
    "利率與信用利差：以敏感度處理（債務成本、高息債利率），未進基準。",
    f"利息少算：模型以期初餘額計息，FY2027 基準情境約少算 {fmt(N('風險', '未計的半年利息 B', 'Recon', 'E16'), 1)} 十億美元。",
])
sec9 = sec("s9", "9　資料狀態") + t13 + inval + pend + risk

# ───────── 橫幅、重點觀察 ─────────
up_lo, up_hi = U(wb.raw("Sens", f"C{M[7]}")), U(wb.raw("Sens", f"E{M[7]}"))
assert rating(up_lo) == "放空" and rating(up_hi) == "中立"
banner = (f"<p><b>偏空的中立，把握低。</b>目標價 <b>{fmt(tp, 2)} 美元</b>，比 {px_date} 收盤 {fmt(px, 2)} 低 {pct(-up, 1)}。合理範圍 {fmt(wb.raw('Sens', f'C{M[7]}'), 0)}～{fmt(wb.raw('Sens', f'E{M[7]}'), 0)} 美元：價格停在第三季實績是放空，維持第四季指引是中立，不宜單獨作為方向依據。現金流折現是 0，目標價全部來自同業倍數。</p>")
assert textlen(banner) <= 200, textlen(banner)
obs = [
    f"<b>評等：{rate}，把握低。</b>目標價 {fmt(tp, 2)} 美元，比現價低 {pct(-up, 1)}。每計費 MW 年收入用第三季實績 {fmt(q_lo, 2)} 算是 {fmt(wb.raw('Sens', f'C{M[7]}'), 2)} 美元（{spct(up_lo)}，放空），用第四季指引 {fmt(q_hi, 2)} 算是 {fmt(wb.raw('Sens', f'E{M[7]}'), 2)} 美元（{spct(up_hi)}，中立）；模型取中點 {fmt(q_base, 2)}。",
    f"<b>不再借別家的合約。</b>舊版每 MW 年收入借 IREN 的 {fmt(q_iren, 2)} 百萬美元。現在用公司自己的數字，並計入 12 月增資的 5,000 萬股與 29.6 億美元現金。",
    f"<b>現金缺口大。</b>FY2026–FY2030 自由現金流合計 {fmt(gate[1], 0)} 十億美元，到 FY2030 還要對外籌 {fmt(ext[1], 0)} 十億美元。就算估值變便宜，照規則也不能列買進。",
    f"<b>兩種估值方法不一致。</b>現金流折現 0 美元（強力放空），同業比較 {fmt(tp_cmp, 2)} 美元（強力買進）。換新設備賺不回資金成本：FY2029 稅後報酬率 {pct(roicB, 1)}，資金成本 {pct(wacc, 1)}。",
    "<b>最需要觀察：</b>第四季財報的每 MW 年營收與在役 MW（檢驗價格與上線速度）、2027 年營收指引、新增借款的利率。",
]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)

tiles = [
    ("現價", fmt(px, 2), "美元", f"{px_date} 收盤" + ("（每週換價）" if SAMEPX else f"（最新 {fmt(px2, 2)}）")),
    ("加權目標價", fmt(tp, 2), "美元", f"上檔 {spct(up)}；範圍 {fmt(wb.raw('Sens', f'C{M[7]}'), 0)}～{fmt(wb.raw('Sens', f'E{M[7]}'), 0)}"),
    ("現金流折現", fmt(tp_dcf, 0), "美元", "企業價值低於淨負債"),
    ("同業比較", fmt(tp_cmp, 2), "美元", f"中位數 {fmt(mult, 2)} 倍"),
    ("五年自由現金流", fmt(gate[1], 0), "十億美元", "基準情境 FY2026–FY2030"),
    ("市場共識目標價", fmt(tp_cons, 0), "美元", f"{cons_date}，已過期"),
]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 資金缺口"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v1.0（從底層資料重做）｜模型 {ver}｜現價日 {px_date}｜讀 Tokenomics v22.0（量是模型自設；資料中心層只作對照）｜金額單位：十億美元；每股：美元"
foot = (f"資料：{wb.rel}（個股模型計算程式的輸出，建置代號 {build_id}）、{WSNAP}、markets/prices/closes_latest.csv。"
        "本頁數字由程式自上述資料讀出或換算（頁首「這次改了什麼」取自本次修正的紀錄）；標「本頁計算」者為讀出後的加減乘除，標「推論」者未經模型重跑。本頁沒有改動模型的任何輸入。"
        "目標價與評等是模型在所列假設下的計算結果，不含借券、流通量與時點的判斷。")
out = page("CoreWeave（CRWV）個股閱讀頁", sub, rate, banner, tiles, obs, navs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
