# Uber（UBER）個股模型 v0.2 — AI實體應用 Project（線 1 Robotaxi：需求聚合平台；整家公司模型）
# 用法：python3 physical_ai/uber/build_uber.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑各項核對
# 會計年度：12 月決算，US GAAP；FY2026＝2026 日曆年（前三季實績＋第四季公司指引推估）。
# 金額：百萬美元（$M）；股數：百萬股；EPS、股價：美元。
# 結構：README、In、Hist、Q（官方分部實績與第三季）、PL（三情境：三個官方分部營收（Mobility 拆成人類司機與自駕平台兩個子列）→ 分部營業利益 → 標準損益表 → 現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 範本：physical_ai/denso/build_denso.py（第五批，整家公司模型；收支關卡、具名儲存格、跨頁範圍寫法）。
# 本模型適用 docs/plan/高不確定性預估工作原則.md；DCF 公式同 docs/plan/個股DCF標準規格.md（評價日 2026-09-30＝最近取得的資產負債表日）。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics
import re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261225"
NAME = f"{DATE}_Uber個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
K10 = "公司 10-K FY2025（2026-02 提出；SEC EDGAR 0001543151-26-000015）https://www.sec.gov/Archives/edgar/data/1543151/000154315126000015/uber-20251231.htm"
Q10 = "公司 10-Q 2026 第三季（期末 2026-09-30；SEC EDGAR 0001543151-26-000041）https://www.sec.gov/Archives/edgar/data/0001543151/000154315126000041/uber-20260930.htm"
PR3 = "公司 2026 第三季財報新聞稿（2026-11-04；含第四季指引）https://investingnews.com/uber-announces-results-for-third-quarter-2026/"
PR4 = "公司 2025 第四季及全年財報新聞稿（2026-02-04）https://seekingalpha.com/pr/20387263（同文另見 businesswire 2026-02-04）"
RMK = "公司 2026 第三季準備稿（2026-11-04）https://s23.q4cdn.com/407969754/files/doc_earnings/2026/q3/transcript/Uber-Q3-26-Prepared-Remarks.pdf"
DHN = "Stocktwits 2026-11-27：Uber 取得 Delivery Hero 約 87.13% 股份（每股 41.50 歐元現金；預計 2027 下半年交割）https://stocktwits.com/news-articles/markets/equity/uber-secures-87-stake-in-delivery-hero-what-investors-need-to-know/cNbCtZOR9Nw"
SAS = "stockanalysis.com UBER statistics（資料商；頁面 2026-11-27 收盤 66.63）https://stockanalysis.com/stocks/uber/statistics"
INV = "investing.com Uber Technologies（資料商；頁面 2026-10-23 收盤 66.70）https://www.investing.com/equities/uber-technologies-inc"
LYQ = "Lyft 8-K 附件 2026 第三季財報新聞稿（2026-11-05）https://www.sec.gov/Archives/edgar/data/0001759509/000162828026071043/lyft-20260930xpressrelease.htm"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
DASHQ = "DoorDash 第三季 2026 財報新聞稿（Business Wire，2026-10-29）https://www.morningstar.com/news/business-wire/20261029344001/doordash-releases-third-quarter-2026-financial-results"
GRABQ = "Grab 6-K 第三季 2026 財報新聞稿 https://www.sec.gov/Archives/edgar/data/0001855612/000185561226000148/a2026q3-earningspressrelea.htm"
YCL1 = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes_20261109_20261120.csv；第一批收盤檔，同一資料源、同一日；closes2、closes3 沒有 LYFT）"
UST = "美國 10 年期公債殖利率 5.00%（2026-10-23；與 physical_ai/tesla、pony 同一取值，跨模型一致；逾期）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整（立場：中立彙整，但來源為賣方或公司）"
SELL = "賣方分析師（立場：券商研究與交易關係）"
PEERCO = "同業發行公司（立場：自家業績與前景）"
MEDIA = "媒體轉述（立場：轉述公司與交易方說法）"
L1 = "physical_ai/lines/robotaxi/dist/20261206_Robotaxi單位經濟_v0.2.1.xlsx"


# ---------------- 線 1 Robotaxi：下游取數（以 ID 取數）與輸入頁平台占比 ----------------
def line_vals():
    wb = openpyxl.load_workbook(os.path.join(ROOT, L1), data_only=True)
    ws = wb["下游取數"]; out = {}
    for r in range(2, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if isinstance(k, str):
            out[k] = dict(lo=ws.cell(r, 3).value, base=ws.cell(r, 4).value, hi=ws.cell(r, 5).value, row=r, name=ws.cell(r, 2).value, unit=ws.cell(r, 6).value, basis=ws.cell(r, 7).value)
    wi = wb["輸入"]
    for r in range(1, wi.max_row + 1):
        k = wi.cell(r, 1).value
        if k in ("R_PLAT_2026", "S_PLAT_2030", "M_TAKE", "M_UBER_SPEND"):
            out[k] = dict(lo=wi.cell(r, 4).value, base=wi.cell(r, 5).value, hi=wi.cell(r, 6).value, row=r, name=wi.cell(r, 2).value, tag=wi.cell(r, 7).value, sheet="輸入")
    return out
LV = line_vals()
# 對 Uber 的情境方向：A（樂觀）＝滲透低（線模型低）＋經平台占比高；C（保守）＝滲透高（線模型高）＋經平台占比低
PEN_COL = {"A": ("lo", "C", "低"), "B": ("base", "D", "基準"), "C": ("hi", "E", "高")}
PLAT_COL = {"A": ("hi", "F", "高"), "B": ("base", "E", "基準"), "C": ("lo", "D", "低")}

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

# 官方報告分部（10-K Note 分部資訊）：(鍵, 名稱, FY2023, FY2024, FY2025, 前三季 2026, 第三季 2026, 前三季分部營業利益, 第三季分部營業利益)
SEG = [("p_mob", "Mobility（叫車）", 19832.0, 25087.0, 29670.0, 21681.0, 7520.0, 6606.0, 2362.0),
       ("p_del", "Delivery（外送）", 12204.0, 13750.0, 17248.0, 15801.0, 5488.0, 3073.0, 1057.0),
       ("p_fr", "Freight（貨運）", 5245.0, 5141.0, 5099.0, 4678.0, 1758.0, -87.0, -33.0)]
SEGN = {k: n for k, n, *_ in SEG}
SK = {"p_mob": "mob", "p_del": "del", "p_fr": "fr"}

sec("A. FY2026 錨點：前三季實績（10-Q）＋第四季公司指引（2026-11-04；Interested-party）")
for k, n, a, b, c, m9, q3, o9, oq3 in SEG:
    s = SK[k]
    inp(f"rev9_{s}", f"前三季 2026 營收：{n}", "$M", None, m9, None, "Verified", Q10 + "（分部營收，九個月）", "")
    inp(f"revq3_{s}", f"第三季 2026 營收：{n}", "$M", None, q3, None, "Verified", PR3 + "（分部營收）", "")
    inp(f"sop9_{s}", f"前三季 2026 分部營業利益：{n}", "$M", None, o9, None, "Verified", Q10 + "（分部營業利益，九個月；2026 起的新分部衡量）", "")
    inp(f"sopq3_{s}", f"第三季 2026 分部營業利益：{n}", "$M", None, oq3, None, "Verified", PR3, "")
inp("op_9m", "前三季 2026 營業利益（GAAP）", "$M", None, 5260.0, None, "Verified", Q10, "")
inp("cogs_9m", "前三季 2026 營業成本（不含折舊攤銷）", "$M", None, 23422.0, None, "Verified", Q10, "")
inp("tax_9m", "前三季 2026 所得稅", "$M", None, 1278.0, None, "Verified", Q10, "")
inp("ni_9m", "前三季 2026 歸屬 Uber 淨利", "$M", None, 3169.0, None, "Verified", Q10, "其他收入淨額前三季 −768（含投資公允價值變動）、利息費用 387")
inp("gbk_q3", "第三季 2026 總訂單金額（Gross Bookings）", "$M", None, 59819.0, None, "Verified", PR3, "Mobility 29,512、Delivery 28,539、Freight 1,768；年增 20%")
inp("gbk_q4g", "第四季 2026 總訂單金額指引中點（632.5–652.5 億美元）", "$M", 63250.0, 64250.0, 65250.0, "Interested-party", PR3 + "：Q4 Gross Bookings 63.25–65.25 十億美元（固定匯率年增 18%–22%）", "第四季營收＝指引 × 第三季各分部營收 ÷ 總訂單金額（假設組合不變）", CO)
inp("ebit_q4g", "第四季 2026 調整後 EBITDA 指引中點（31.3–32.3 億美元）", "$M", 3130.0, 3180.0, 3230.0, "Interested-party", PR3 + "：Q4 Adjusted EBITDA 3.13–3.23 十億美元", "", CO)
inp("brg_q4", "第四季調整後 EBITDA − GAAP 營業利益（折舊攤銷、股票報酬與其他調整項）", "$M", 745.0, 790.0, 1250.0, "Derived",
    "折舊攤銷 212＋股票報酬 529（第三季實績）＋其他約 49（前兩季平均：前三季其他 868 − 第三季 775，÷ 2）（" + PR3 + " 調節表）", "第三季其他 775＝法律與稅務準備 484、重組 186、併購費用 55、舊獎酬結清 50，多屬一次性，不再當成每季都有；低＝沒有其他項，高＝再認列一次約 460 的準備（Assumed）")
inp("g_anc", "第四季實績相對指引（營收、調整後 EBITDA 同比例）", "%", -0.05, 0.0, 0.05, "Assumed", "基準＝指引中點；第四季實績預計 2027-02 公布", "低／高 ±5%")
inp("nonop_q4", "第四季 2026 業外（利息、其他收入淨額、權益法損益）", "$M", -600.0, -100.0, 300.0, "Assumed", "前三季稅前與營業利益之差約 −1,155 加利息收入（Derived：其他收入淨額 −768、利息費用 −387，含投資公允價值變動）", "投資（Didi、Grab、Aurora 等）公允價值變動計入其他收入，無法預測；基準 −100")
inp("sh_fy26", "FY2026 EPS 股數（前三季稀釋加權平均）", "百萬股", None, 2057.222, None, "Verified", Q10 + "：九個月稀釋加權 2,057,222 千股", "")

sec("B. 命題模組：Mobility 的自駕雙向效果（線 1 Robotaxi；美國）。Mobility＝未計自駕的基準營收 ×［1 − 有效曝險 × 滲透率 ×（1 − 經平台占比 × 每趟營收比）］")
for y in range(2026, 2033):
    for s in SC:
        if y == 2026 and s != "B": continue
        code, col, nm = PEN_COL[s]
        d = LV[f"RT_PEN_{y}"]
        k = f"pen_fy{str(y)[2:]}_{s}" if y > 2026 else "pen_fy26"
        lab = f"情境 {s}：美國 Robotaxi 趟數滲透率 {y}（線 1；線模型{nm}情境）" if y > 2026 else "美國 Robotaxi 趟數滲透率 2026（線 1；三情境相同）"
        inp(k, lab, "%", None, d[code], None, "Derived", f"{L1} 下游取數!{col}{d['row']}（ID RT_PEN_{y}；口徑：{d['basis']}）",
            "對 Uber 的情境方向：A＝線模型低滲透、C＝線模型高滲透（滲透越高，被自營 Robotaxi 分走的訂單越多）")
for yy, key in ((26, "R_PLAT_2026"), (30, "S_PLAT_2030")):
    for s in SC:
        code, col, nm = PLAT_COL[s]
        d = LV[key]
        inp(f"plat_fy{yy}_{s}", f"情境 {s}：經 Uber／Lyft 平台的 Robotaxi 趟數占比 20{yy}（線 1；線模型{nm}值）", "%", None, d[code], None, "Derived",
            f"{L1} 輸入!{col}{d['row']}（ID {key}；線模型標記 {d['tag']}）", "2027–2029 線性內插、2030 起持平；A＝高、C＝低（對 Uber 有利的方向）")
inp("us_sh", "Mobility 營收中美國與加拿大的比重（線 1 只建美國）", "%", 0.40, 0.50, 0.60, "Assumed",
    "全公司美國與加拿大營收 FY2025 26,469 ÷ 52,017＝50.9%、前三季 2026 22,552 ÷ 42,160＝53.5%（Derived；" + K10 + "；" + Q10 + "）", "Mobility 分地區營收未揭露（查過 10-K FY2025、10-Q 2026 Q3）；Freight 以美國為主，故 Mobility 的美國比重可能略低於全公司")
inp("intl_k", "美國以外的 Robotaxi 滲透率 ÷ 美國滲透率", "x", 0.0, 0.0, 0.5, "Assumed", "線 1 只建美國；海外（中東、歐洲、日本）有百度、文遠、小馬經 Uber 的合作，但規模未建模", "基準 0＝海外不計；高案 0.5")
for s, v, lo, hi, note in (("A", 0.9, None, None, "樂觀：Uber 負責車隊營運與調度、拿較高分成"),
                           ("B", 0.7, 0.4, 1.0, "基準：線模型平台抽成 22.44%（Gridwise 司機樣本中位數）÷ Uber Mobility 營收對訂單金額比 25.5%（第三季 7,520 ÷ 29,512）≈ 0.88，再乘自駕每英里價格相對人類叫車的折讓"),
                           ("C", 0.5, None, None, "保守：自駕業者議價力上升，Uber 只拿導流費")):
    inp(f"k_av_{s}", f"情境 {s}：經 Uber 平台的自駕趟次每趟營收 ÷ 人類司機趟次每趟營收", "x", lo, v, hi, "Assumed", note,
        "自設值（線模型沒有）：Waymo 與 Uber 的實際分潤未揭露；線模型以人類司機抽成類比（" + L1 + " 成本輸入!T30）")
inp("avx", "自駕滲透率乘數（三情境同動；反解與敏感度用）", "x", 0.0, 1.0, 2.0, "Assumed", "基準 1.00；0＝沒有自駕（命題不存在）；2＝滲透加倍", "用於顯示結論對自駕命題的依賴程度")

sec("C. 分部營收（未計自駕影響）年增 FY2027 起；FY2032 遞減到起始值的 1 − 遞減比例")
GTXT = {"g_mob": ("Mobility（未計自駕影響）", (0.15, 0.12, 0.07), (0.07, 0.15), "公司自己的第三季：帳面 −2%，但英國改制把付給司機的錢改列營收減項，少認約 11 億美元；加回後 (7,520＋1,100) ÷ 7,682 ＝ +12.2%（" + RMK + "），訂單金額 +18%。改制影響預計 2027 年起不再出現在年增率（推論：前三季帳面 +1.0%，全年都受影響；公司未給日期）"),
        "g_del": ("Delivery", (0.19, 0.15, 0.10), (0.10, 0.19), "第三季 2026 營收 +23%、訂單金額 +22%（含併購；公司稱自有成長加速但未給拆分）；第四季推估年化已比 FY2026 高約 9%，15% 等於之後每季再增約 2–3%（" + PR3 + "）"),
        "g_fr": ("Freight", (0.18, 0.12, 0.05), (0.05, 0.18), "第三季 2026 營收 +34%、前三季 +22.2%；第四季推估年化已比 FY2026 高約 15%；FY2023–FY2025 −2.7%、−0.8%（循環性高）")}
for f, (who, vs, rng, note) in GTXT.items():
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        inp(f"{f}_{s}", f"情境 {s}：{who}營收年增 FY2027 起始值", "%/年", lo, v, hi, "Assumed", note if s == "B" else "A／C 以 B ± 約 3–7pt 設定", "")
inp("gfade", "成長遞減比例（FY2027 起始值到 FY2032 線性遞減）", "x", 0.2, 0.5, 0.8, "Assumed", "基準 0.5：FY2032 年增為起始值的一半，接近終值成長率", "")

sec("D. 分部營業利益率（FY2026 實績推估起線性收斂到 FY2030，之後持平）與全公司調節")
for f, who, vs, rng, note in (("m_mob", "Mobility", (0.34, 0.32, 0.26), (0.27, 0.34), "前三季 2026 30.5%（6,606 ÷ 21,681）、第三季 31.4%；分部營業利益第三季年增 27%、占訂單金額由 7.4% 升到 8.0%（Derived）；基準只再升約 0.6 個百分點，反映自駕競爭；C：自駕業者價格競爭"),
                              ("m_del", "Delivery", (0.23, 0.21, 0.16), (0.17, 0.23), "前三季 2026 19.4%（3,073 ÷ 15,801）；第三季 19.3%、去年同季 18.1%（年升約 1.2 個百分點）；基準四年只再升約 1.6 個百分點；待併 Delivery Hero 不計"),
                              ("m_fr", "Freight", (0.02, 0.0, -0.02), (-0.02, 0.02), "前三季 2026 −1.9%（−87 ÷ 4,678）")):
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        inp(f"{f}_{s}", f"情境 {s}：FY2030 {who}分部營業利益率", "%", lo, v, hi, "Assumed", note if s == "B" else "A／C 以 B ± 2–5pt 設定", "")
inp("corp_r", "公司 G&A、平台研發與其他調節 ÷ 營收（分部營業利益合計 − GAAP 營業利益；FY2027 起）", "%", 0.085, 0.094, 0.110, "Derived",
    "前三季 2026：(9,592 − 5,260 − 一次性 372) ÷ 42,160＝9.4%；一次性 372＝重組 202、併購 111、舊獎酬結清 50、租賃與減損 9（" + PR3 + " 調節表）", "含股票報酬與每年約 500 的法律與稅務準備（2025、2026 前三季各 507、496，視為經常性）；低 8.5%（規模效益：第三季公司費用只增 13%）、高 11.0%（Assumed）")
inp("madj", "FY2027 起營業利益率額外調整（三情境同動；反解與敏感度用）", "pt", -0.01, 0.0, 0.01, "Assumed", "基準 0；±1pt", "")
inp("cogs_r", "營業成本（不含折舊攤銷）÷ 營收（FY2027 起；只決定毛利拆分）", "%", 0.53, 0.556, 0.58, "Derived", "前三季 2026 23,422 ÷ 42,160＝55.6%；FY2025 31,338 ÷ 52,017＝60.2%（" + K10 + "）", "只決定毛利與營業費用的拆分，不影響營業利益")
inp("nonop", "業外（利息費用、利息收入、其他收入淨額、權益法損益；FY2027 起每年）", "$M", -600.0, -150.0, 300.0, "Assumed",
    "FY2023 1,259、FY2024 1,326、FY2025 −13（含投資公允價值變動；Derived＝淨利＋所得稅＋非控制 − 營業利益）；利息費用 FY2025 440、前三季 2026 387", "投資公允價值變動不預測；基準＝利息費用約 520 扣利息收入約 370")
inp("tax_w", "有效稅率（FY2027 起；NOPAT 亦用）", "%", 0.19, 0.23, 0.27, "Assumed",
    "FY2024、FY2025 因釋放評價備抵認列所得稅利益（−5,758、−4,346）；前三季 2026 1,278 ÷ 約 4,447＝約 29%（含不可扣抵的投資損失）", "美國聯邦 21%＋州稅與海外；遞延所得稅資產總額 12,915、評價備抵 1,312（2025-12-31，" + K10 + "），現金稅可能低於本稅率（未建模）")
inp("nci_fc", "非控制權益損益（FY2026 起每年）", "$M", 0.0, 30.0, 80.0, "Assumed", "FY2023 269、FY2024 −11、FY2025 40（Derived）；2026-07 起 Careem 40% 為可贖回非控制權益", "")

sec("E. 現金流、調整後 EBITDA 與股東回饋")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2026 起）", "%", 0.012, 0.014, 0.016, "Derived", "FY2025 損益表 719 ÷ 52,017＝1.4%；前三季 2026 584 ÷ 42,160＝1.4%（" + K10 + "；" + Q10 + "）", "")
inp("fc_cx", "資本支出 ÷ 營收（FY2026 起；不含自駕車隊投資）", "%", 0.005, 0.007, 0.010, "Derived", "FY2025 336 ÷ 52,017＝0.65%；前三季 2026 239 ÷ 42,160＝0.57%（" + K10 + "；" + Q10 + "）", "")
inp("av_cx", "自駕車隊與場站投資（FY2027–FY2030 每年，資本支出）", "$M", 0.0, 500.0, 1500.0, "Assumed",
    "公司稱對自駕承諾投入約 100 億美元（含入股自駕公司與採購車隊；公司檔案引用 Stocktwits 2026-11-04，未查核，不作依據）", "入股部分以公允價值取得、視為價值中性不計；車輛與場站列資本支出，金額與時點未揭露（未找到）")
inp("fc_wc", "營運資金增加 ÷ 營收增量（FY2026 起；負值＝營運資金流入）", "%", -0.20, -0.10, 0.0, "Assumed",
    "營業現金流 FY2025 10,099 高於調整後 EBITDA 8,730（保險準備與應付司機款隨規模增加）；營運資金逐項變動合計未取得原文合計列", "負營運資金模式：營收成長帶來現金流入；基準 −10%")
inp("adj_r", "股票報酬與其他調整項 ÷ 營收（調整後 EBITDA − 營業利益 − 折舊攤銷；FY2027 起，Comparable 用）", "%", 0.043, "=(ebitda_9m-op_9m-584-372)/42160", 0.0574, "Derived",
    "前三季 2026 實績：調整後 EBITDA 8,263 − 營業利益 5,260 − 折舊攤銷 584 − 一次性 372（重組、併購、舊獎酬結清、租賃與減損），÷ 營收 42,160＝4.9%（" + PR3 + " 調節表）",
    "與公司調節 corp_r 同口徑（兩邊都不含一次性）；股票報酬約 3.7%、法律與稅務準備約 1.2%；高＝含一次性 5.7%；只進調整後 EBITDA（Comparable 腿），不進 DCF（DCF 以 GAAP 營業利益扣股票報酬）")
inp("stub_w", "Stub 期（2026-10 至 2026-12）FCFF ＝ FY2026 情境 FCFF × 本比例", "x", 0.20, 0.25, 0.30, "Assumed", "第三季自由現金流 2,535、前三季營業現金流 7,852（" + PR3 + "；" + Q10 + "）", "基準＝一季")

sec("F. 估值輸入（評價日 2026-09-30＝最近取得的資產負債表日；目標時點＝股價日後 12 個月，見 tp_date）")
inp("px", "股價（2026-11-20 收盤）", "$", None, 63.47, None, "Verified", YCL + "：UBER 2026-11-20 收盤 63.47", "未還原；收盤檔 .splits.txt 無 UBER 記錄；2026-11-16 至 11-20 全球 AI 與半導體股大跌（NVIDIA 當週約 −23%），本股當週 68.76（11-18）→ 63.47")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_out", "流通股數（封面，2026-10-30）", "百萬股", None, 2041.89807, None, "Verified", Q10 + "：2,041,898,070 股（封面；已扣庫藏股）", "")
inp("rsu_v", "未歸屬 RSU（2026-09-30）", "百萬股", None, 65.539, None, "Verified", Q10 + "：65,539 千股", "DCF 標準規格第 3 節：只有服務條件者全額計入（績效條件未單列，全數視為服務條件）")
inp("opt_v", "流通選擇權（2026-09-30）", "百萬股", None, 5.549, None, "Verified", Q10 + "：5,549 千股，加權履約價 52.23 美元", "")
inp("opt_k", "選擇權加權履約價", "$", None, 52.23, None, "Verified", Q10, "")
inp("sh_dil", "稀釋加權平均股數（第三季 2026）", "百萬股", None, 2050.324, None, "Verified", Q10 + "：2,050,324 千股", "DCF 標準規格 3a 的另一條規則；與 11-09 規則差 2.8%（超過 1%），兩數並列，待專案負責人決定")
inp("sh_sel", "評價日股數規則（0＝稀釋加權平均，基準；1＝11-09 規則：流通＋RSU＋選擇權庫藏股法，對照）", "x", None, 0.0, 1.0, "Assumed", "DCF 標準規格 3a：兩規則差距超過 1% 時並列請示；專案負責人尚未回覆前，基準暫用稀釋加權（核對者指示的預設），待確認", "敏感度高案＝11-09 規則 2,108.4 百萬股")
inp("sh_v", "評價日股數", "百萬股", None, "=IF(sh_sel=1,sh_out+rsu_v+opt_v*MAX(0,1-opt_k/px),sh_dil)", None, "Derived", "DCF 標準規格第 3 節；2028 可轉債（轉換價約 72.54 美元）價外，不計股數、列債務", "")
inp("bv_v", "歸屬 Uber 股東權益（2026-09-30）", "$M", None, 27659.0, None, "Verified", Q10, "只用於現價 ÷ 每股淨值對照")
inp("cash_v", "現金及約當現金（2026-09-30；不含受限現金）", "$M", None, 9558.0, None, "Verified", Q10 + "：9,558（受限現金流動 616、非流動 1,988 排除）", "DCF 標準規格 3a：受限現金排除")
inp("sti_v", "短期投資（2026-09-30）", "$M", None, 510.0, None, "Verified", Q10, "")
inp("debt_v", "債務本金（2026-09-30；2028 可轉債 1,725、2028 可交換債本金 1,150（帳列 1,200）、優先票據與歐元票據）", "$M", None, "=15787-1200+1150", None, "Derived",
    Q10 + "：債務合計 15,787（其中 2028 可交換債帳列 1,200；發行本金 1,150，含 150 超額配售）、未攤銷折價與發行成本 123、長期債務帳面 15,664", "用本金（面額），不用帳面；2028 可交換債可交換為 Aurora 股票（交換價約 8.50 美元，Aurora 股票全數質押）")
inp("lease_fin", "融資租賃負債（流動 138＋非流動 84；2025-12-31）", "$M", None, "=138+84", None, "Verified", K10 + "（其他流動與其他長期負債）",
    "2026-09-30 值未找到（查過：10-Q 2026 Q3 資產負債表、債務附註、財務工具附註、流動性段落；前三季融資租賃本金支付 124），沿用 2025 年底")
inp("lease_op", "營業租賃負債（流動 176＋非流動 1,897；2026-09-30）", "$M", None, "=176+1897", None, "Verified", Q10, "淨現金橋全額扣除（DCF 標準規格 3a）；WACC 負債權重不計（統一口徑：只算有息借款與融資租賃）")
inp("lease_v", "租賃負債合計（營業＋融資；淨現金橋用）", "$M", None, "=lease_op+lease_fin", None, "Derived", "DCF 標準規格 3a：租賃全額計入淨現金橋", "")
inp("grab_sh", "持有 Grab 股數（2026-09-30）", "百萬股", None, 535.9, None, "Verified", "Uber 13F（期末 2026-09-30，2026-11-16 申報；businessquant 轉錄）https://businessquant.com/institutions/uber-technologies-inc-1543151/", "13F 市值 1,670 與 10-Q 公允價值 1,667 相符")
inp("aur_sh", "持有 Aurora 股數（2026-09-30）", "百萬股", None, 157.1, None, "Verified", "Uber 13F（同上）", "全數質押予 2028 可交換債；交換價 8.50 高於現價，以市值計")
inp("grab_px", "Grab 股價（2026-11-20 收盤）", "$", None, 2.75, None, "Verified", "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes4_20261109_20261120.csv）", "")
inp("aur_px", "Aurora 股價（2026-11-20 收盤）", "$", None, 3.505, None, "Verified", "同上（closes4）", "")
inp("oth_mkt", "其他上市持股：Lime 418.6、Lucid 153.7、Joby 43.2 以 2026-09-30 公允價值；Rivian 19.55 百萬股 × 10.33、文遠 11.19 百萬股 × 2.985 以 2026-11-20 收盤；其餘約 112.9", "$M", None,
    "=1080-292.14-59.44+19.55*10.33+11.19*2.985", None, "Derived", "10-Q 其他上市權益 1,080；13F 股數（同上）；收盤檔 closes_（RIVN）、closes2（WRD）", "Lime、Lucid、Joby 不在收盤檔，市值日期為 2026-09-30")
inp("inv_v", "非流動投資（市值口徑）：Didi 2,061、其他非上市 2,297（帳面）＋Grab、Aurora、其他上市（市值）", "$M", None, "=2061+2297+grab_sh*grab_px+aur_sh*aur_px+oth_mkt", None, "Derived",
    Q10 + "：Investments 7,975（2026-09-30：Grab 1,667、Aurora 870、其他上市 1,080 為 Level 1 公允價值；非上市以帳面）", "第六批補充第 3 節第 3 點：上市持股以收盤檔市值計；會計分類：權益證券，公允價值變動列入損益（其他收入）")
inp("inv_k", "非流動投資計入比例（扣出售稅負與非上市流動性折價）", "x", 0.5, 0.8, 1.0, "Assumed", "基準 0.8；非上市占 4,358（55%），帳面不等於可變現價值", "低案 0.5；高案 1.0＝全額")
inp("dh_pct", "Delivery Hero 持股比例（2026-09-30）", "%", None, 0.245, None, "Verified", Q10 + "：24.5%；以報價計市值約 31 億美元（帳面 3,372）", "")
inp("dh_shs", "Delivery Hero 完全稀釋股數（要約權益價值 130 億歐元 ÷ 每股 41.50 歐元）", "百萬股", None, "=13000/41.5", None, "Derived", DHN, "以完全稀釋股數乘持股比例，可能略高估持有股數")
inp("dh_px", "Delivery Hero 股價（2026-11-20 收盤，歐元）", "€", None, 36.37, None, "Verified", "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes4_20261109_20261120.csv）", "要約價 41.50 歐元；換算匯率見 eqi_v 列公式（EURUSD，與股價同一收盤日，一起每週更新）")
inp("eqi_v", "權益法投資（市值口徑）：Delivery Hero 持股市值 ＋ 其他 126（帳面）", "$M", None, "=dh_pct*dh_shs*dh_px*1.096972+126", None, "Derived",
    Q10 + "：權益法投資帳面 3,498（Delivery Hero 3,372、其他 126）；Delivery Hero 2026-09-30 報價市值約 3,100", "第六批補充第 3 節第 3 點：上市持股用市值；歐元股價與歐元兌美元匯率同一收盤日")
inp("eqi_k", "權益法投資計入比例", "x", 0.7, 1.0, 1.3, "Assumed", "基準 1.0＝市值；持股比例與股數口徑的不確定（完全稀釋或基本股數）及要約價 41.50 歐元與收盤價的差距", "")
inp("mi_v", "非控制權益（不可贖回，2026-09-30 帳面）", "$M", None, 916.0, None, "Verified", Q10, "第五批補充第 4 節：以帳面值扣除")
inp("rnci_v", "可贖回非控制權益（夾層權益，2026-09-30；含 Careem Technologies（e& 約 40%）與 Trendyol GO）", "$M", None, 388.0, None, "Verified", Q10 + "：Redeemable non-controlling interests 388（組成由核對者提供，本次未逐項取得原文）", "第六批補充第 3 節第 1 點：可贖回的少數股東權益要扣除")
inp("dh_shk", "尾端事件：Delivery Hero 收購（100% 權益價值 148 億美元，扣已持 24.5% 約 112 億美元現金；預計 2027 下半年交割）溢價造成的價值減損（基準 0）", "$M", -3000.0, 0.0, None, "Assumed",
    Q10 + "：每股 41.50 歐元、100% 權益價值 148 億美元；過渡性貸款承諾 142 億歐元，2026-08-06 簽 40 億歐元定期貸款後剩約 102 億歐元，2026-09-30 未動用；" + DHN,
    "基準視為以公平價格收購（價值中性，未併入營收、債務與股數）；低案＝溢價約兩成未能回收；第 10 節第 19 條：事件型尾端風險進 Sens 不進基準")
inp("stub_frac", "Stub 期（2026-09-30 → FY2026 年底 2026-12-31）年數", "年", None, "=(DATE(2026,12,31)-DATE(2026,9,30))/365", None, "Derived", "", "只用於折現年數")
inp("rf", "無風險利率（美國 10 年期公債）", "%", None, 0.05051, None, "Verified", "美國 10 年期公債殖利率 5.051%（2026-11-19；Morningstar／道瓊報導，核對者提供出處，本次未重新開啟）", "距股價日 1 個交易日（未逾期）；其他美股模型仍用 2026-10-23 的 5.00%，跨模型差 0.05pt")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
BETA_RAW = (1.31, 1.26)
BETA_B = statistics.median([0.67 * b + 0.33 for b in BETA_RAW])
inp("beta", "β（Uber 兩個來源，Blume 調整後中位數）", "x", round(BETA_B - 0.3, 4), "=MEDIAN(0.67*1.31+0.33,0.67*1.26+0.33)", round(BETA_B + 0.3, 4), "Derived",
    SAS + "：5 年 β 1.31；" + INV + "：β 1.26", "Blume 0.67β＋0.33；敏感度 ±0.3（Assumed）", DV)
inp("kd", "稅前負債成本", "%", None, "=rf+0.008", None, "Assumed", "rf ＋ 0.8pt（投資等級）；現有票據票面 0%–5.35%", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（基準 0；Sens 用 −1pt／+2pt）", "pt", -0.01, 0.0, 0.02, "Assumed", "檢驗結論對折現率的依賴", "")
inp("wacc_ovr", "WACC 指定值（0＝不指定；高案 9%＝第五批補充第 4 節要求列出的評等）", "%", None, 0.0, 0.09, "Assumed", "第五批補充第 4 節：README 要列 WACC 9% 時的評等", "大於 0 時取代 CAPM 計算的 WACC（wacc_adj 仍加上）")
inp("dps_tgt", "12 個月內每股股利", "$", None, 0.0, None, "Verified", K10 + "：公司從未宣告或支付現金股利", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, "=(tp_date-DATE(2026,9,30))/365", None, "Derived", "評價日 2026-09-30 → tp_date", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業 EV ÷ 調整後 EBITDA）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺 Uber 對 Lyft 的同期歷史 EV／調整後 EBITDA 比值）", "第五批補充第 4 節統一口徑；第 10 節第 18 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 同業 EV ÷ 調整後 EBITDA（最新換價日收盤；分母＝公司第四季 2026 指引中點 × 4＝當季年化；Comparable 用目標時點的當季年化）")
inp("lyft_px", "Lyft 股價（2026-11-20 收盤）", "$", None, 16.48, None, "Verified", YCL1 + "：LYFT 16.48", "", "")
inp("lyft_sh", "Lyft A 類流通股（2026-09-30）", "百萬股", None, 379.2, None, "Verified", LYQ, "", PEERCO)
inp("lyft_nc", "Lyft 淨現金（現金 1,308.9＋短期投資 596.0 − 長期債務 999.5 − 營業租賃 179.9；2026-09-30）", "$M", None, "=1308.9+596.0-999.5-(148.1+31.8)", None, "Derived", LYQ, "受限現金 833.4 排除（與 Uber 同口徑）；長期債務為帳面（新聞稿未列本金）", PEERCO)
inp("lyft_eb", "Lyft 前瞻十二個月調整後 EBITDA（第四季 2026 指引 188–213 中點 × 4）", "$M", None, "=4*(188+213)/2", None, "Derived", LYQ + "：Q4 Adjusted EBITDA 188–213", "第三季實績 203.9；公司未給全年或 2027 指引", PEERCO)
inp("evm_lyft", "EV ÷ 前瞻調整後 EBITDA：Lyft LYFT（美國叫車）", "x", None, "=(lyft_px*lyft_sh-lyft_nc)/lyft_eb", None, "Derived", "分子 2026-11-20 收盤市值 − 淨現金；分母上列",
    "會計口徑：US GAAP 調整後 EBITDA（兩家都加回股票報酬；Lyft 另調整保險準備變動，口徑相近但不完全相同）；分母＝當季（2026 年第四季）年化；Uber 用目標時點的當季年化（cmp_w28），口徑一致", PEERCO)
inp("dash_px", "DoorDash 股價（2026-11-20 收盤）", "$", None, 152.60, None, "Verified", "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes4_20261109_20261120.csv）", "")
inp("dash_sh", "DoorDash 稀釋加權股數（第三季 2026）", "百萬股", None, 440.314, None, "Verified", DASHQ, "新聞稿未列期末流通股，用稀釋加權", PEERCO)
inp("dash_nc", "DoorDash 淨現金（現金 5,053＋短期投資 929＋長期投資 805 − 可轉債帳面 2,728 − 營業租賃 570；2026-09-30）", "$M", None, "=5053+929+805-2728-570", None, "Derived", DASHQ, "受限現金 301 排除；可轉債為帳面（新聞稿未列本金）", PEERCO)
inp("dash_eb", "DoorDash 前瞻十二個月調整後 EBITDA（第四季 2026 指引 900–1,100 中點 × 4）", "$M", None, "=4*(900+1100)/2", None, "Derived", DASHQ + "：Q4 Adjusted EBITDA 0.9–1.1 十億美元", "第三季實績 1,060；調整後 EBITDA 加回股票報酬", PEERCO)
inp("evm_dash", "EV ÷ 前瞻調整後 EBITDA：DoorDash DASH（美國外送）", "x", None, "=(dash_px*dash_sh-dash_nc)/dash_eb", None, "Derived", "分子 2026-11-20 收盤市值 − 淨現金；分母上列",
    "US GAAP 調整後 EBITDA（加回股票報酬）；已宣布以約 170 億美元收購 Instacart（預計 2027 年底至 2028 上半年交割），未調整", PEERCO)
inp("grab_ish", "Grab 稀釋股數（期末 A 類 3,942＋B 類 95，加員工股票稀釋 81.4；不含價外可轉債；2026-09-30）", "百萬股", None, "=3942+95+(4391.811-4081.422-229.008)", None, "Derived", GRABQ + "；可轉債股數：Grab 6-K 2026 上半年 https://www.sec.gov/Archives/edgar/data/0001855612/000185561226000131/ck0001855612-20260630_d2.htm", "員工股票稀釋 81.4＝第三季稀釋加權 4,391.8 − 基本加權 4,081.4 − 可轉債 229.0（面額 15 億美元 × 每千美元 152.6252 股；轉換價 6.55 美元、遠高於現價，本金已列借款，不重複計股數）", PEERCO)
inp("grab_nc", "Grab 淨現金（公司稱淨現金流動性 50 億美元；2026-09-30）", "$M", None, 5000.0, None, "Interested-party", GRABQ + "：net cash liquidity 5.0 十億美元（現金 2,848、其他投資 4,603、借款 2,070）", "公司自定義口徑，只到一位小數；租賃負債未單列", PEERCO)
inp("grab_eb", "Grab 前瞻十二個月調整後 EBITDA（第四季 2026 隱含指引 230–240 中點 × 4）", "$M", None, "=4*(230+240)/2", None, "Derived", GRABQ + "：全年指引 790–800、前三季 560", "IFRS 調整後 EBITDA（加回股票報酬）", PEERCO)
inp("evm_grab", "EV ÷ 前瞻調整後 EBITDA：Grab GRAB（東南亞叫車與外送）", "x", None, "=(grab_px*grab_ish-grab_nc)/grab_eb", None, "Derived", "分子 2026-11-20 收盤市值 − 淨現金；分母上列", "IFRS；與 US GAAP 同業口徑不同（租賃處理），只差在調整後 EBITDA 的租賃費用，未調整", PEERCO)
inp("evm_med", "同業 EV ÷ 前瞻調整後 EBITDA（進 Comparable；叫車用 Lyft 與 Grab 平均、外送用 DoorDash，依 Uber 兩分部營業利益加權）", "x", 5.0, "=IF(evm_mix=1,(sop9_mob*AVERAGE(evm_lyft,evm_grab)+sop9_del*evm_dash)/(sop9_mob+sop9_del),MEDIAN(evm_lyft,evm_dash,evm_grab))", 16.0, "Derived",
    "納入：Lyft、DoorDash、Grab（都有 2026-11-20 收盤與原始財報新聞稿指引）。排除：Instacart CART（DoorDash 以每股 65 美元收購的標的，股價由要約決定）；Delivery Hero（Uber 以 41.50 歐元要約、已取得 87%，股價由要約決定）；MercadoLibre MELI（電商與金融為主，業務不可比）；滴滴（收盤檔無報價）；Bolt 未上市",
    "三家取中位數等於只看 Lyft 一家（沒有外送業務），所以改為業務加權；中位數作法見敏感度 evm_mix。低＝5.0、高＝16.0（Assumed）")
inp("evm_self", "Uber 現行 EV ÷ 前瞻調整後 EBITDA（第四季指引中點年化）", "x", None,
    "=(px*sh_v+debt_v+lease_v+mi_v+rnci_v-cash_v-sti_v-inv_v-eqi_v)/(4*ebit_q4g)", None, "Derived", "現價市值＋債務本金＋租賃＋非控制 − 現金 − 短期投資 − 投資（市值口徑）", "只作對照，不進模型", DV)
inp("cons_tp", "賣方平均目標價（50 位；資料商 2026-11-28 頁面，第三季財報後）", "$", None, 98.16, None, "Interested-party", SAS + "：98.16、共識 Buy（50 位）；" + INV + "（2026-10-26）：100.86（50 位）", "只作對照，不進模型", SELL)

sec("H. 2026-12-25 修正新增（放在最尾，不移動既有輸入的儲存格）")
inp("ebitda_9m", "前三季 2026 調整後 EBITDA", "$M", None, 8263.0, None, "Verified", PR3 + "（調節表，九個月；第三季 2,963）", "去年同期 6,243，年增 32%")
inp("vat_v", "英國增值稅爭議款（預計第四季支付；9 月底現金尚未扣除）", "$M", 0.0, 1500.0, None, "Interested-party", RMK + "：約 15 億美元，預計第四季支付", "全額扣除（未假設日後退回）；低案 0＝日後全數退回", CO)
inp("dta_v", "遞延所得稅資產（帳面，2026-09-30）", "$M", None, 10118.0, None, "Verified", PR3 + "（資產負債表；2025 年底 10,951）", "代表日後可以少付的稅")
inp("dta_k", "遞延所得稅資產計入 DCF 的比例（折現與能否用完）", "x", 0.3, 0.6, 0.8, "Assumed", "前三季 2026 所得稅 1,278 中有 889 是遞延（沒有付現）；照年化約 1,185 的速度約 8.5 年用完，以 10.3% 折現約 68%（Derived），再打折為 60%", "本模型每年按 23% 全額扣稅，若不加回這一項就等於假設稅務資產沒有價值；同業倍數不加（同業也有）")
inp("cmp_w28", "目標時點當季年化調整後 EBITDA＝FY2027 ＋ 本比例 ×（FY2028 − FY2027）", "x", 0.0, 0.375, 1.0, "Derived", "2027 年第四季的中點（11 月中）距 FY2027 年中 4.5 個月，÷ 12＝0.375", "同業倍數的分母是當季年化，Uber 也用目標時點的當季年化；高案 1＝用 FY2028 全年（原則第 26 條的前瞻十二個月）、低案 0＝用 FY2027（舊作法）")
inp("evm_mix", "同業倍數作法（1＝依分部業務加權；0＝三家中位數，舊作法）", "x", 0.0, 1.0, None, "Assumed", "中位數等於只看 Lyft；Uber 約三成分部營業利益來自外送，對應同業是 DoorDash", "低案＝三家中位數")


def nu(t):
    """含「未找到」的說明文字不放網址（HTML 自含，網址見 Sources 頁）。"""
    return re.sub(r"https?://[^\s；）)、]+", "（網址見 Sources 頁）", t) if isinstance(t, str) and "未找到" in t else t


FAM = ([(f"pen_fy{y}", f"美國 Robotaxi 趟數滲透率 20{y}（線 1；A＝低、B＝基準、C＝高）") for y in range(27, 33)] +
       [("plat_fy26", "經平台占比 2026（線 1；A＝高、C＝低）"), ("plat_fy30", "經平台占比 2030（線 1；A＝高、C＝低）"), ("k_av", "自駕趟次每趟營收 ÷ 人類趟次")] +
       [(f, f"{who}營收年增起始值") for f, (who, _v, _r, _n) in GTXT.items()] +
       [("m_mob", "FY2030 Mobility 分部營業利益率"), ("m_del", "FY2030 Delivery 分部營業利益率"), ("m_fr", "FY2030 Freight 分部營業利益率")])


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額 $M（百萬美元）、股數百萬股、EPS 與股價美元"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未找到」"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源1", "來源2／說明", "來源誘因"])
    r = 4; KR = {}
    for row in ROWS:
        if row[0] == "sec":
            IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
        k, lab, u, lo, b, hi, tag, s1, s2, inc = row
        if k in ov: b = ov[k]
        IN.cell(r, 1, k); IN.cell(r, 2, lab); IN.cell(r, 3, u)
        for col, v in ((4, lo), (5, b), (6, hi)):
            if v is None: continue
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, nu(s1)); IN.cell(r, 9, nu(s2)); IN.cell(r, 10, nu(inc))
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    for f, lab in FAM:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 60

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（年度；$M；12 月決算，US GAAP）。公式只引用本頁（定義名稱 h_*）；業外＝淨利＋所得稅＋非控制 − 營業利益（含利息、其他收入淨額與權益法損益）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    S2 = K10 + "（合併損益表、現金流量表與分部資訊附註，三年）"
    HR = [("h_rev", "營收", 37281.0, 43978.0, 52017.0, "Verified", S2),
          ("h_cogs", "營業成本（不含折舊攤銷）", 22457.0, 26651.0, 31338.0, "Verified", S2 + "；FY2024 取 " + PR4),
          ("h_op", "營業利益", 1110.0, 2799.0, 5565.0, "Verified", S2),
          ("h_tax", "所得稅（負值＝利益）", 213.0, -5758.0, -4346.0, "Verified", S2 + "；FY2024、FY2025 為釋放評價備抵的所得稅利益"),
          ("h_nci", "非控制權益損益", 269.0, "=4125+5758-38-9856", "=5800+4346-53-10053", "Verified",
           S2 + "；FY2023 原文 269；FY2024、FY2025＝稅前 − 所得稅 ＋ 權益法 − 歸屬 Uber 淨利（稅前 4,125／5,800、權益法 −38／−53；該兩格 Derived）"),
          ("h_ni", "歸屬 Uber 淨利", 1887.0, 9856.0, 10053.0, "Verified", S2),
          ("h_eps", "稀釋 EPS（美元）", 0.87, 4.56, 4.73, "Verified", S2),
          ("h_da", "折舊攤銷（損益表）", 823.0, 711.0, 719.0, "Verified", S2),
          ("h_cx", "資本支出（購置不動產廠房設備）", 223.0, 242.0, 336.0, "Verified", S2 + "（現金流量表）"),
          ("h_sbc", "股票報酬", 1935.0, 1796.0, 1826.0, "Verified", S2 + "（現金流量表）"),
          ("h_ebitda", "調整後 EBITDA（公司 Non-GAAP）", "未找到", 6484.0, 8730.0, "Interested-party", PR4 + "（FY2023 未在本次查過的文件中找到）")] + \
         [(f"h_{k}", f"分部營收：{n}", a, b_, c_, "Verified", K10 + "（分部資訊附註）") for k, n, a, b_, c_, *_ in SEG]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, nu(src))
        dn(k + "_23", f"Hist!$B${i}"); dn(k + "_24", f"Hist!$C${i}"); dn(k + "_25", f"Hist!$D${i}")
    hx = 3 + len(HR) + 1
    H.cell(hx, 1, "FY2022 對照：營收／歸屬 Uber 淨利（只用於 FY2023 年增率）")
    H.cell(hx, 2, 31877.0).font = BLUE; H.cell(hx, 3, -9141.0).font = BLUE; H.cell(hx, 5, "Verified")
    H.cell(hx, 6, "公司 10-K FY2023（FY2022 欄）；本次未重新開啟原文核對，只用於 FY2023 年增率")
    dn("h_rev_22", f"Hist!$B${hx}"); dn("h_ni_22", f"Hist!$C${hx}")
    H.column_dimensions["A"].width = 50

    # ---------------- Q（官方分部實績、第三季與分部營業利益、地區） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方報告分部（Mobility、Delivery、Freight）營收實績 FY2023–FY2025、前三季與第三季 2026、2026 起的分部營業利益（$M）"
    hdr(Q, 2, ["項目", "FY2023", "FY2024", "FY2025", "前三季 2026", "第三季 2026", "標記", "來源", "來源誘因"])
    q = 3; QS = {}
    for k, n, a, b_, c_, m9, q3, o9, oq3 in SEG:
        s = SK[k]
        Q.cell(q, 1, f"分部營收：{n}")
        for j, v in enumerate((f"=h_{k}_23", f"=h_{k}_24", f"=h_{k}_25", f"=rev9_{s}", f"=revq3_{s}")): Q.cell(q, 2 + j, v)
        Q.cell(q, 7, "Verified"); Q.cell(q, 8, nu(K10 + "；" + Q10)); QS[k] = q; q += 1
    Q.cell(q, 1, "合併營收"); Q.cell(q, 2, "=h_rev_23"); Q.cell(q, 3, "=h_rev_24"); Q.cell(q, 4, "=h_rev_25"); Q.cell(q, 5, 42160.0).font = BLUE; Q.cell(q, 6, 14766.0).font = BLUE
    Q.cell(q, 7, "Verified"); Q.cell(q, 8, nu(Q10)); qt = q; q += 1
    Q.cell(q, 1, "檢查：分部合計 − 合併營收（應為 0）")
    for c in "BCDEF": Q[f"{c}{q}"] = f"=ROUND(" + "+".join(f"{c}{QS[k]}" for k in QS) + f"-{c}{qt},6)"
    Q.cell(q, 7, "Derived"); Q.cell(q, 8, "三個分部 − 合併營收"); q += 2
    hdr(Q, q, ["分部營業利益（2026 起的新分部衡量）", "", "", "", "前三季 2026", "第三季 2026", "標記", "來源", "來源誘因"]); q += 1
    for k, n, *_ in SEG:
        s = SK[k]
        Q.cell(q, 1, f"分部營業利益：{n}"); Q.cell(q, 5, f"=sop9_{s}"); Q.cell(q, 6, f"=sopq3_{s}"); Q.cell(q, 7, "Verified"); Q.cell(q, 8, nu(Q10 + "；" + PR3)); q += 1
    Q.cell(q, 1, "分部營業利益合計 − GAAP 營業利益（公司 G&A、平台研發與其他調節）"); Q.cell(q, 5, "=sop9_mob+sop9_del+sop9_fr-op_9m"); Q.cell(q, 6, "=sopq3_mob+sopq3_del+sopq3_fr-1447")
    Q.cell(q, 7, "Derived"); Q.cell(q, 8, "第三季 GAAP 營業利益 1,447（" + Q10 + "）"); q += 2
    hdr(Q, q, ["地區別營收", "FY2023", "FY2024", "FY2025", "前三季 2026", "", "標記", "來源", "來源誘因"]); q += 1
    for lab, vals in (("美國與加拿大", (20436.0, 23618.0, 26469.0, 22552.0)), ("拉丁美洲", (2512.0, 2795.0, 3327.0, 3099.0)),
                      ("歐洲、中東與非洲", (9904.0, 12529.0, 16364.0, 11147.0)), ("亞太", (4429.0, 5036.0, 5857.0, 5362.0))):
        Q.cell(q, 1, f"地區別營收：{lab}")
        for j, v in enumerate(vals): Q.cell(q, 2 + j, v).font = BLUE
        Q.cell(q, 7, "Verified"); Q.cell(q, 8, nu(K10 + "；" + Q10)); q += 1
    Q.cell(q, 1, "註：Mobility 第三季 2026 營收 7,520（年減 2%），但 Mobility 總訂單金額 29,512（年增 18%）：營收對訂單金額比由 30.6% 降到 25.5%，原因是英國改制：付給司機的錢改列營收減項，第三季少認約 11 億美元，不影響獲利（公司準備稿）；加回後 Mobility 營收年增約 12%。2026-07-31 併入 Careem Technologies（e& 保留約 40%，列可贖回非控制權益）。2026-11-24 對 Delivery Hero 的收購要約取得約 87.13%，預計 2027 下半年交割，本模型未併入。")
    Q.column_dimensions["A"].width = 56

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：官方分部營收（Mobility＝人類司機子列＋自駕平台子列，由線 1 Robotaxi 滲透率與經平台占比推導）→ 分部營業利益 → 標準損益表（US GAAP）→ 現金流（$M；FY2023–FY2025 實績、FY2026＝前三季實績＋第四季指引、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = ["s_hum", "s_av", "p_mob", "p_del", "p_fr", "rev", "chk1", "chk2", "gr",
            "o_mob", "o_del", "o_fr", "o_seg", "corp", "op", "opm",
            "cogs", "gp", "gm", "opex", "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig",
            "da", "sbca", "ebitda", "cx", "dwc", "fcff", "div", "fcfad",
            "mobb", "avloss", "pen", "plat", "factor", "avsh", "mm_mob", "mm_del", "mm_fr"]
    LAB = ["營收：Mobility 子列｜人類司機與其他（命題模組；扣除被 Robotaxi 分走後）", "營收：Mobility 子列｜經 Uber 平台的自駕趟次（命題模組）",
           f"營收：{SEGN['p_mob']}", f"營收：{SEGN['p_del']}", f"營收：{SEGN['p_fr']}",
           "營收（合併）", "檢查：分部合計 − 合併營收", "檢查：Mobility 子列合計 − Mobility", "營收年增率",
           "分部營業利益：Mobility", "分部營業利益：Delivery", "分部營業利益：Freight", "分部營業利益合計", "公司 G&A、平台研發與其他調節（分部合計 − 營業利益）",
           "營業利益", "營業利益率",
           "營業成本", "毛利", "毛利率", "營業費用（營運支援、行銷、研發、管理、折舊攤銷）",
           "業外：利息、其他收入淨額與權益法損益（其他收入淨額）", "稅前利益", "所得稅", "稅後淨利（含非控制）", "非控制權益損益", "稅後淨利（歸屬 Uber）", "淨利率",
           "股數（百萬股；稀釋）", "EPS（稀釋，美元）", "淨利年增率", "折舊攤銷", "股票報酬與其他調整項（調整後 EBITDA 加回）", "調整後 EBITDA（公司 Non-GAAP 口徑；Comparable 用）",
           "資本支出（含自駕車隊與場站）", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "股利", "自由現金流扣股利（收支關卡用）",
           "參考：Mobility 未計自駕影響的基準營收", "參考：被 Robotaxi 分走的 Mobility 營收（減項）", "參考：美國 Robotaxi 趟數滲透率（線 1）",
           "參考：經 Uber／Lyft 平台的 Robotaxi 趟數占比（線 1）", "參考：Mobility 自駕淨效果係數", "參考：自駕平台營收占合併營收",
           "參考：Mobility 分部營業利益率", "參考：Delivery 分部營業利益率", "參考：Freight 分部營業利益率"]
    assert len(KEYS) == len(LAB)
    PK = [k for k, *_ in SEG]
    EFF = "(us_sh+(1-us_sh)*intl_k)"
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            psum = "+".join(cell(k) for k in PK)
            yy = str(y)[2:]
            if y <= 2025:
                for k in ("cogs", "op", "tax", "nci", "ni", "eps", "da", "cx") + tuple(PK):
                    w(k, f"=h_{k}_{yy}")
                w("rev", f"=h_rev_{yy}")
                w("fin", f"={cell('ni')}+{cell('tax')}+{cell('nci')}-{cell('op')}")
                for k in ("s_hum", "s_av"): w(k, "未揭露")
                for k in ("o_mob", "o_del", "o_fr", "o_seg", "corp", "mm_mob", "mm_del", "mm_fr"): w(k, "未揭露（新分部口徑）")
                w("gp", f"={cell('rev')}-{cell('cogs')}"); w("gm", f"={cell('gp')}/{cell('rev')}"); w("opex", f"={cell('gp')}-{cell('op')}")
                w("opm", f"={cell('op')}/{cell('rev')}"); w("pbt", f"={cell('op')}+{cell('fin')}")
                w("cont", f"={cell('pbt')}-{cell('tax')}"); w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", f"={cell('ni')}/{cell('eps')}")
                if y == 2023:
                    w("sbca", "未找到"); w("ebitda", "未找到")
                else:
                    w("ebitda", f"=h_ebitda_{yy}"); w("sbca", f"={cell('ebitda')}-{cell('op')}-{cell('da')}")
                w("chk1", f"=ROUND({psum}-{cell('rev')},6)")
                w("chk2", f'=IF(ISNUMBER({cell("s_av")}),ROUND({cell("s_hum")}+{cell("s_av")}-{cell("p_mob")},6),"未揭露")')
                w("pen", "不用")
                if y == 2023:
                    w("gr", f"={cell('rev')}/h_rev_22-1"); w("nig", f'=IF(h_ni_22>0,{cell("ni")}/h_ni_22-1,"N/M（前一年為虧損）")')
                else:
                    w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M\")")
                continue
            if y == 2026:
                q4 = "(gbk_q4g*(1+g_anc)/gbk_q3)"
                for k in PK:
                    sk = SK[k]
                    w(k, f"=rev9_{sk}+{q4}*revq3_{sk}")
                    w("o_" + sk, f"=sop9_{sk}+{q4}*sopq3_{sk}")
                w("pen", "=pen_fy26"); w("plat", f"=plat_fy26_{s}")
                w("factor", f"=1-{EFF}*{cell('pen')}*(1-{cell('plat')}*k_av_{s})")
                w("s_av", f"={cell('p_mob')}/{cell('factor')}*{EFF}*{cell('pen')}*{cell('plat')}*k_av_{s}")
                w("mobb", f"={cell('p_mob')}/{cell('factor')}")
                w("avloss", f"={cell('mobb')}*{EFF}*{cell('pen')}")
                w("s_hum", f"={cell('p_mob')}-{cell('s_av')}")
                q4rev = f"({q4}*(revq3_mob+revq3_del+revq3_fr))"
                q4op = "(ebit_q4g*(1+g_anc)-brg_q4)"
                w("op", f"=op_9m+{q4op}")
                w("corp", f"={cell('o_seg')}-{cell('op')}")
                w("cogs", f"=cogs_9m+cogs_r*{q4rev}")
                w("tax", f"=tax_9m+MAX(0,{q4op}+nonop_q4)*tax_w")
                w("nci", "=nci_fc")
                w("ni", f"=ni_9m+({q4op}+nonop_q4)-MAX(0,{q4op}+nonop_q4)*tax_w-nci_fc/4")
                w("pbt", f"={cell('ni')}+{cell('tax')}+{cell('nci')}")
                w("fin", f"={cell('pbt')}-{cell('op')}")
                w("cont", f"={cell('pbt')}-{cell('tax')}")
                w("sh", "=sh_fy26")
                w("cx", f"=fc_cx*{cell('rev')}")
            else:
                n = y - 2027
                fade = f"(1-gfade*{n}/5)"
                w("mobb", f"={prev('mobb')}*(1+g_mob_{s}*{fade})")
                w("pen", f"=pen_fy{yy}_{s}*avx")
                w("plat", f"=plat_fy26_{s}+(plat_fy30_{s}-plat_fy26_{s})*{min(y - 2026, 4)}/4")
                w("factor", f"=1-{EFF}*{cell('pen')}*(1-{cell('plat')}*k_av_{s})")
                w("avloss", f"={cell('mobb')}*{EFF}*{cell('pen')}")
                w("s_av", f"={cell('mobb')}*{EFF}*{cell('pen')}*{cell('plat')}*k_av_{s}")
                w("s_hum", f"={cell('mobb')}-{cell('avloss')}")
                w("p_mob", f"={cell('s_hum')}+{cell('s_av')}")
                for k, gk in (("p_del", "g_del"), ("p_fr", "g_fr")):
                    w(k, f"={prev(k)}*(1+{gk}_{s}*{fade})")
                for sk in ("mob", "del", "fr"):
                    base = f"$F{R['mm_' + sk]}"
                    w("mm_" + sk, f"={base}+(m_{sk}_{s}-{base})*{min(y - 2026, 4)}/4")
                    w("o_" + sk, f"={cell('p_' + sk)}*{cell('mm_' + sk)}")
                w("corp", f"=corp_r*{cell('rev')}")
                w("op", f"={cell('o_seg')}-{cell('corp')}+madj*{cell('rev')}")
                w("cogs", f"=cogs_r*{cell('rev')}")
                w("fin", "=nonop"); w("pbt", f"={cell('op')}+{cell('fin')}")
                w("tax", f"=MAX(0,{cell('pbt')})*tax_w"); w("nci", "=nci_fc")
                w("cont", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('cont')}-{cell('nci')}")
                w("sh", "=sh_v")
                avc = "+av_cx" if y <= 2030 else ""
                w("cx", f"=fc_cx*{cell('rev')}{avc}")
            for sk in ("mob", "del", "fr"):
                if y == 2026: w("mm_" + sk, f"={cell('o_' + sk)}/{cell('p_' + sk)}")
            w("o_seg", f"={cell('o_mob')}+{cell('o_del')}+{cell('o_fr')}")
            w("rev", f"={psum}")
            w("chk1", f"=ROUND({psum}-{cell('rev')},6)")
            w("chk2", f"=ROUND({cell('s_hum')}+{cell('s_av')}-{cell('p_mob')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("opm", f"={cell('op')}/{cell('rev')}")
            w("gp", f"={cell('rev')}-{cell('cogs')}"); w("gm", f"={cell('gp')}/{cell('rev')}"); w("opex", f"={cell('gp')}-{cell('op')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("eps", f"={cell('ni')}/{cell('sh')}")
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M（前一年為虧損）\")")
            w("da", f"=fc_da*{cell('rev')}"); 
            if y == 2026: w("ebitda", "=ebitda_9m+ebit_q4g*(1+g_anc)"); w("sbca", f"={cell('ebitda')}-{cell('op')}-{cell('da')}")
            else: w("sbca", f"=adj_r*{cell('rev')}"); w("ebitda", f"={cell('op')}+{cell('da')}+{cell('sbca')}")
            w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcff", f"={cell('op')}-MAX(0,{cell('op')})*tax_w+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("div", "=dps_tgt*0"); w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("avsh", f"={cell('s_av')}/{cell('rev')}")
        for y in YRS[:3]:
            for k in ("plat", "factor", "avsh", "mobb", "avloss"): P[f"{COL[y]}{R[k]}"] = "不用"
        P.cell(R["s_av"], 2, "命題模組：未計自駕基準 × 有效曝險 × 滲透率 × 經平台占比 × 每趟營收比；FY2026 為實績內的推估")
        P.cell(R["s_hum"], 2, "FY2027 起＝未計自駕基準 −（被分走：基準 × 有效曝險 × 滲透率）")
        P.cell(R["p_mob"], 2, "FY2026＝前三季實績＋第四季（指引 × 第三季營收 ÷ 訂單金額）；FY2027 起＝兩子列合計")
        P.cell(R["p_del"], 2, "FY2027 起＝前一年 ×(1＋年增 × 遞減因子)")
        P.cell(R["op"], 2, "FY2026＝前三季實績＋第四季（調整後 EBITDA 指引 − 調節項）；FY2027 起＝分部營業利益合計 − 公司調節 ＋ 額外調整")
        P.cell(R["gp"], 2, "FY2026 起毛利拆分用營業成本率（不影響營業利益）")
        P.cell(R["tax"], 2, "FY2027 起＝MAX(0, 稅前) × 有效稅率")
        P.cell(R["sh"], 2, "FY2023–25＝淨利 ÷ 稀釋 EPS；FY2026＝前三季稀釋加權；FY2027 起＝評價日股數")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 − MAX(0, 營業利益) × 稅率（虧損年度不認列稅盾）；業外不在 FCFF 內")
        P.cell(R["div"], 2, "公司不發現金股利；庫藏股買回不進收支關卡")
        P.cell(R["dwc"], 2, "FY2023–25 未填（不進估值）")
        for k in ("gr", "gm", "opm", "nim", "nig", "pen", "plat", "factor", "avsh", "mm_mob", "mm_del", "mm_fr"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 60; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "ebitda"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")
        dn(f"pl_avrev_{s}", f"PL!$C${PR[s]['s_av']}:$L${PR[s]['s_av']}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-09-30，明確期 FY2027–FY2032（12 月決算，期中慣例），Stub（2026-10 至 2026-12）＝FY2026 情境 FCFF × 一季比例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*erp"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（$M）"; D["B4"] = "=px*sh_v"
    D["A5"] = "負債 D（有息借款本金＋融資租賃；營業租賃不計）"; D["B5"] = "=debt_v+lease_fin"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=IF(wacc_ovr>0,wacc_ovr,(B4*ke+B5*B6)/(B4+B5))+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金與投資（2026-09-30）＝現金 ＋ 短期投資 − 債務本金 − 租賃 − 非控制（帳面）− 可贖回非控制 ＋ 非流動投資 × 計入比例 ＋ 權益法投資 × 計入比例 ＋ Delivery Hero 尾端調整 − 英國增值稅爭議款"
    D["B10"] = "=cash_v+sti_v-debt_v-lease_v-mi_v-rnci_v+inv_k*inv_v+eqi_k*eqi_v+dh_shk-vat_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"
    D["B11"] = "=ROUND(IF(wacc_ovr>0,wacc_ovr,((px*sh_v)*(rf+beta*erp)+(debt_v+lease_fin)*kd*(1-tax_w))/((px*sh_v)+debt_v+lease_fin))+wacc_adj-wacc,9)"
    for rr_ in range(3, 11): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0"
    DR = {}; rr = 13
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（營業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}"; D[f"{c}{b+1}"] = f"={c}{b}-MAX(0,{c}{b})*tax_w"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},9)"
            D[f"{c}{b+7}"] = f"=stub_frac+0.5+{j}"; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底，2032-12-31）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^(stub_frac+6)"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金與投資（2026-09-30）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（2026-10 至 2026-12；FY2026 情境 FCFF × 一季比例）", f"=PL!F{R['fcff']}*stub_w"),
                 ("＋遞延所得稅資產（帳面 × 計入比例；買回以市價進行、對每股中性，不扣）", "=dta_k*dta_v"),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}"),
                 ("每股價值（評價日）", f"=MAX(0,B{t+8})/sh_v"),
                 ("DCF 情境價值推到目標時點（×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到目標時點）", f"=MAX(0,(B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^(stub_frac+6))+B{t+5}+B{t+6}+B{t+7})/sh_v*(1+ke)^t_tgt-dps_tgt"),
                 ("終值假設自洽檢查（終端年 EBIT ＞ 0）", f"=IF(G{b}>0,\"自洽\",\"終值假設不自洽：該情境 DCF 不作估值依據\")")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.cell(rr, 1, "檢查：三情境企業價值排序（A ≥ B ≥ C）"); D.cell(rr, 2, f'=IF(AND(B{DR["A"]["ev"]}>=B{DR["B"]["ev"]},B{DR["B"]["ev"]}>=B{DR["C"]["ev"]}),"自洽","終值假設不自洽")')
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF（預設權重一半）＋ Comparable（同業 EV ÷ 調整後 EBITDA × 目標時點當季年化調整後 EBITDA ＋ 目標時點淨現金與投資，除以評價日股數；其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到目標時點", [f"=dcf_{s}" for s in SC], "DCF 頁")
    r_cu = vrow("Comparable（未調整）：(同業 EV ÷ 調整後 EBITDA × 目標時點當季年化調整後 EBITDA ＋ 目標時點淨現金與投資) ÷ 股數", [f"=(evm_med*(PL!G{PR[s]['ebitda']}+cmp_w28*(PL!H{PR[s]['ebitda']}-PL!G{PR[s]['ebitda']}))+dcf_nc+PL!F{PR[s]['fcff']}*stub_w+PL!G{PR[s]['fcff']})/sh_v" for s in SC],
                "同業分母＝第四季 2026 指引年化；Uber 用目標時點的當季年化（FY2027 與 FY2028 之間，cmp_w28）；淨現金推到 FY2027 年底（加第四季與 FY2027 自由現金流）")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺歷史相對倍數）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ 其餘權重 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（美元）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權，進加權）", f"=E{r_ca}")
    r_cons = one("市場共識目標價（賣方 50 位平均；資料商 2026-11-28 頁面）", "=cons_tp", "只作對照（Interested-party；第三季財報後）")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（$M；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")   # 補充 7：跨頁範圍只在開頭寫工作表名
    V.cell(vr, 6, "PL 頁 FY2026–FY2030 五格相加（F 到 J 欄）；FCFF 扣股利（公司不發股利），庫藏股買回不計；權益法投資收到的現金股利未找到，未計入")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gchk = one("檢查：收支關卡情境 B − PL 頁 FY2026–FY2030 五格逐格相加（應為 0）",
                 f"=ROUND(C{r_gate}-(" + "+".join(f"PL!{c}{PR['B']['fcfad']}" for c in "FGHIJ") + "),9)", "補充工作單第 7 點的自我檢查")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"0.00"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"0.00"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    one('="期間：模型折現（評價日 2026-09-30 → 目標時點 "&TEXT(tp_date,"yyyy-mm-dd")&"，年）"', "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    B_ = PR["B"]
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{B_['eps']}", "分母：模型情境 B FY2027 GAAP EPS")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{B_['eps']}", "分母：模型情境 B FY2027 GAAP EPS")
    r_pe2 = one("Uber 現行 EV ÷ 前瞻調整後 EBITDA ÷ 同業倍數（業務加權）", "=evm_self/evm_med", "只作對照；兩者分母都是第四季 2026 指引年化")
    r_pb = one("現價 ÷ 每股淨值（2026-09-30 歸屬 Uber 權益 ÷ 評價日股數）", "=px/(bv_v/sh_v)", "只作對照")
    r_tvb = one("DCF 終值占 EV（情境 B）", f"=DCF!B{DR['B']['tvs']}", "超過 80% 時在報告標示")
    r_ncps = one("淨現金與投資每股（美元）", "=dcf_nc/sh_v", "DCF 與 Comparable 兩腿都加（後者再推到 FY2027 年底）")
    r_invps = one("非流動投資 × 計入比例 ＋ 權益法投資 × 計入比例 每股（美元）", "=(inv_k*inv_v+eqi_k*eqi_v)/sh_v", "Didi、Grab、Aurora、Delivery Hero 等")
    r_ai1 = one("自駕平台營收（經 Uber 平台的自駕趟次）占 FY2026 合併營收（模型推估）", f"=PL!F{B_['avsh']}", "公司未揭露自駕營收；FY2026 為線 1 滲透率與平台占比推估（Derived）")
    r_ai2 = one("自駕平台營收占情境 B FY2027 合併營收", f"=PL!G{B_['avsh']}", "")
    r_ai3 = one("自駕平台營收占情境 B FY2030 合併營收", f"=PL!J{B_['avsh']}", "")
    r_ai4 = one("被 Robotaxi 分走的營收占情境 B FY2030 Mobility 未計自駕營收", f"=PL!J{B_['avloss']}/PL!J{B_['mobb']}", "減項；未計自駕基準營收為假設路徑")
    r_ai5 = one("Mobility 自駕淨效果係數（情境 B FY2030；1＝沒有影響）", f"=PL!J{B_['factor']}", "")
    if sens and sens.get("avx0_row"):
        r_ai6 = one("自駕命題對加權目標價的淨影響（基準 ÷ 自駕滲透設為 0 的整本重算 − 1）", f"=Sens!B2/Sens!D{sens['avx0_row']}-1", "負值＝自駕對 Uber 淨不利；Sens 頁快照")
    else:
        r_ai6 = one("自駕命題對加權目標價的淨影響（基準 ÷ 自駕滲透設為 0 的整本重算 − 1）", 0, "Sens 未建")
    r_sh = {}
    for k in PK:
        r_sh[k] = one(f"{SEGN[k]}占情境 B FY2027 合併營收", f"=PL!G{B_[k]}/PL!G{B_['rev']}", "")
    for rr_ in [r_up, r_a1, r_a2, r_a3, r_ai1, r_ai2, r_ai3, r_ai4, r_ai5, r_ai6, r_tvb] + list(r_sh.values()): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "0.00"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_ncps, r_invps): V[f"B{rr_}"].number_format = "0.00"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe2=r_pe2, gj=r_gj, cons=r_cons, wk=r_wk,
              ai1=r_ai1, ai2=r_ai2, ai3=r_ai3, ai4=r_ai4, ai5=r_ai5, ai6=r_ai6, pb=r_pb, tvb=r_tvb, gchk=r_gchk, ncps=r_ncps, invps=r_invps, **{"sh_" + k: v for k, v in r_sh.items()})

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司指引、市場共識對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或共識", "差", "說明"])
    q4r = f"(PL!F{B_['rev']}-42160)"
    rc = [("第四季 2026 營收（模型推估 vs 第三季實績）", q4r, 14766.0, "模型＝指引訂單金額 × 第三季營收比；第三季實績 14,766（Verified）"),
          ("第四季 2026 調整後 EBITDA（模型 vs 指引中點）", f"=PL!F{B_['ebitda']}-ebitda_9m", "=ebit_q4g", "模型 FY2026 調整後 EBITDA 扣前三季實績 8,263"),
          ("FY2026 營業利益（模型 B）", f"=PL!F{B_['op']}", "=op_9m", "前三季實績 5,260 ＋ 第四季推估"),
          ("FY2027 EPS（模型 B，GAAP）vs 賣方共識", f"=PL!G{B_['eps']}", "未找到", "賣方逐年共識 GAAP EPS 未找到（資料商前瞻 P/E 16.18，2026-11-27，未查核，不作依據）"),
          ("FY2027 營收（模型 B）vs 賣方共識", f"=PL!G{B_['rev']}", "未找到", "未找到"),
          ("加權目標價 vs 賣方平均目標價", "=tp", "=cons_tp", "賣方 50 位平均（資料商 2026-11-28，第三季財報後；只作對照）")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a if str(a).startswith("=") else "=" + a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}" if b_ != "未找到" else "未找到"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置程式批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 60; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（建置程式以 LibreOffice 批次重算每一案例）；結果為常數快照"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，美元）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，美元）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.005,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等", "收支關卡（情境 B，$M）"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, cs["dcf"] / sens["base"]["dcf"] - 1); SE.cell(sr, 8, cs["rt"]); SE.cell(sr, 9, cs.get("gate"))
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "0.00"; SE[f"F{sr}"].number_format = "0.00"; SE[f"I{sr}"].number_format = "#,##0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：相對倍數係數基準即為 1.00（未調整）。營業成本率的案例對目標價為零：營業利益由分部利益率與公司調節決定，營業成本率只是毛利的拆分。調整項比率只影響調整後 EBITDA（Comparable 腿）。線 1 滲透率與平台占比的情境列不另設區間（線模型低／高已作情境 A／C），另以自駕滲透率乘數 avx 涵蓋。WACC 指定值 9% 一案為第五批補充第 4 節要求的對照。")
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線 1 Robotaxi v0.2.1 成品「下游取數」與「輸入」頁；與線模型不一致的自設值標明理由，不靜默改口徑）；末段為整家公司模型的實體 AI 比重說明"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    rec = []
    for y in range(2026, 2033):
        d = LV[f"RT_PEN_{y}"]
        rec.append((f"美國 Robotaxi 趟數滲透率 {y}（低／基準／高）", "1（Robotaxi）", f"{d['lo']:.4f}／{d['base']:.4f}／{d['hi']:.4f}", "%", d["basis"],
                    f"{L1} 下游取數!C{d['row']}、D{d['row']}、E{d['row']}（RT_PEN_{y}）", "Derived", "In pen_fy* → PL Mobility 子列（被分走與自駕平台營收）",
                    "一致（照取）；方向對調：Uber 的情境 A 取線模型低、C 取高"))
    for key, yy in (("R_PLAT_2026", 2026), ("S_PLAT_2030", 2030)):
        d = LV[key]
        rec.append((f"經 Uber／Lyft 平台的 Robotaxi 趟數占比 {yy}（低／基準／高）", "1（Robotaxi）", f"{d['lo']:.2f}／{d['base']:.2f}／{d['hi']:.2f}", "%", "趟數占比",
                    f"{L1} 輸入!D{d['row']}、E{d['row']}、F{d['row']}（{key}）", "Derived", "In plat_fy* → PL 平台占比（2027–2029 線性內插）", "一致（照取）；Uber 情境 A 取高、C 取低"))
    for key, unit, rd in (("M_TAKE", "%", "只作依據：每趟營收比 k_av 的基準推導"), ("M_UBER_SPEND", "%", "未進公式：Uber 在美國的份額在本模型的比例式中相消")):
        d = LV[key]
        rec.append((d["name"], "1（Robotaxi）", f"{d['base']}", unit, "線模型輸入", f"{L1} 輸入!E{d['row']}（{key}）", "Derived", rd, "一致（只作依據）"))
    for key in ("RT_PLAT_REV_2030", "RT_GB_2030"):
        d = LV[key]
        rec.append((d["name"], "1（Robotaxi）", f"{d['lo']:.1f}／{d['base']:.1f}／{d['hi']:.1f}", d["unit"], d["basis"], f"{L1} 下游取數!C{d['row']}–E{d['row']}（{key}）", "Derived", "未進公式（只作對照）",
                    "一致（只作依據）；本模型自駕平台營收另以 Uber 自己的營收基礎推導"))
    rec += [("每趟營收比 k_av（A／B／C 0.9／0.7／0.5）", "1（Robotaxi）", "0.9／0.7／0.5", "x", "自設", "線模型以人類司機抽成 22.44% 類比（成本輸入!T30），未建 Uber 自己的營收比", "Assumed", "PL 自駕平台子列", "自設（線模型無對應）"),
            ("Mobility 美國與加拿大比重 us_sh", "1（Robotaxi）", "0.40–0.60（基準 0.50）", "%", "自設", "線 1 只建美國", "Assumed", "PL 有效曝險", "自設（線模型無對應）"),
            ("海外滲透 ÷ 美國滲透 intl_k", "1（Robotaxi）", "0–0.5（基準 0）", "x", "自設", "線 1 只建美國", "Assumed", "PL 有效曝險", "自設（線模型無對應）")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    m = 3 + len(rec) + 1
    RE.cell(m, 1, "整家公司模型與實體 AI 比重說明（補充工作單第 5 點、第五批補充第 3 節、第六批補充第 2 節）").font = BOLD; m += 1
    RE.cell(m, 1, "自駕平台營收占 FY2026 合併營收（模型推估）"); RE.cell(m, 3, f"=Val!B{r_ai1}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "公司未揭露自駕營收；以線 1 滲透率 × 平台占比 × 每趟營收比推估"); RE[f"C{m}"].number_format = "0.00%"; m += 1
    RE.cell(m, 1, "自駕平台營收占情境 B FY2030 合併營收"); RE.cell(m, 3, f"=Val!B{r_ai3}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "增量方向（平台上的 Waymo、小馬、文遠等）"); RE[f"C{m}"].number_format = "0.00%"; m += 1
    RE.cell(m, 1, "被 Robotaxi 分走的營收占情境 B FY2030 Mobility 未計自駕營收"); RE.cell(m, 3, f"=Val!B{r_ai4}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "減項方向（Robotaxi 業者自營 App 與平台上的人類趟次被取代）"); RE[f"C{m}"].number_format = "0.00%"; m += 1
    RE.cell(m, 1, "自駕命題占估值（加權目標價淨影響）"); RE.cell(m, 3, f"=Val!B{r_ai6}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁（Sens 快照）"); RE.cell(m, 9, "基準 ÷ 自駕滲透設為 0 的整本重算 − 1；負值＝淨不利"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "評等主要由哪部分決定")
    RE.cell(m, 3, '="' + "、".join(f'{SEGN[k].split("（")[0]} "&TEXT(Val!B{r_sh[k]},"0%")&"' for k in PK) + '（占情境 B FY2027 營收）；分部利益率、公司調節比率與折現率"')
    RE.cell(m, 9, "評等由 Mobility 與 Delivery 的營收成長與分部利益率、公司調節比率、折現率與 Comparable 倍數（Lyft、Grab、DoorDash 依業務加權）決定；自駕雙向效果的反解見 Recon 頁")
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("Robotaxi 業者自營 App 繞過平台（Waymo、Tesla）", "是（線 1 滲透率、平台占比、avx）", "命題核心；情境 C 取線模型高滲透、低平台占比", "YipitData 訂單金額份額、Waymo 與 Tesla 自有 App 城市數"),
             ("自駕平台分潤低於人類司機抽成", "是（k_av 0.4–1.0）", "實際分潤未揭露", "合作合約揭露、財報中自駕趟次與營收說明"),
             ("Delivery Hero 收購（扣已持 24.5% 約 112 億美元現金，過渡性貸款約 102 億歐元；預計 2027 下半年交割）", "部分（dh_shk 尾端 Sens，基準 0）", "交割前不併入營收、債務與股數；溢價是否回收未知", "監管核准、融資方式（新債或現金）、交割後利益率"),
             ("Mobility 營收對訂單金額比下降（第三季 25.5%，前年 30.6%）", "部分（g_mob 區間）", "英國改制（付給司機的錢改列營收減項），不影響獲利", "季度 Mobility 營收與訂單金額"),
             ("司機身分認定與各國監管（勞動法、歐盟平台工作指令）", "否", "無法量化；影響成本與利益率", "各州與歐盟法規、法律準備金"),
             ("投資組合價值（Didi、Grab、Aurora、Delivery Hero 等）", "是（inv_k 0.5–1.0、eqi_k 0.7–1.3）", "Grab、Aurora、Delivery Hero、Rivian、文遠以 最新換價日收盤計；Lime、Lucid、Joby 以 2026-09-30 公允價值；非上市以帳面", "持股股價、處分公告"),
             ("有效稅率與遞延所得稅資產（評價備抵釋放後）", "是（tax_w 19%–27%、dta_k 0.3–0.8）", "遞延所得稅資產依比例計入 DCF", "現金支付所得稅、有效稅率"),
             ("折現率與終值（終值占 EV 高）", "是（wacc_adj、wacc_ovr、beta、erp）", "Sens 列 WACC +2pt、WACC 9% 與終值替代法", "美國公債利率、公司債利差")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([K10, Q10, PR3, RMK, PR4, DHN, SAS, INV, LYQ, DASHQ, GRABQ, YCL, YCL1, "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes4_20261109_20261120.csv）", "Uber 13F（期末 2026-09-30）https://businessquant.com/institutions/uber-technologies-inc-1543151/",
                            L1 + "（下游取數、輸入）", "physical_ai/map/profiles/UBER.md（公司檔案；背景，數字未作依據）", "美國 10 年期公債殖利率 5.051%（2026-11-19；Morningstar／道瓊報導）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"Uber（UBER）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-25（10-Q 2026 第三季、第三季財報新聞稿 2026-11-04、10-K FY2025）；成品日 2026-12-25；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.00")&" 美元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：Uber 是全球最大的叫車與外送平台，營收由 Mobility、Delivery、Freight 三個分部組成；Robotaxi 對 Uber 是雙向的：平台上的自駕合作夥伴（Waymo、小馬、文遠、百度等）帶來增量訂單，但自營 App 的 Robotaxi 業者會分走叫車訂單；股價由兩個成熟分部的成長與利益率、以及自駕淨效果決定"
    RD["A4"] = (f'="在 Mobility 未計自駕年增起始 "&TEXT(g_mob_B,"0%")&"、Delivery "&TEXT(g_del_B,"0%")&"、FY2030 Mobility 分部利益率 "&TEXT(m_mob_B,"0%")&"、線 1 基準滲透率與平台占比、每趟營收比 "&TEXT(k_av_B,"0.0")&"、同業（3 家業務加權）EV ÷ 調整後 EBITDA "&TEXT(evm_med,"0.0")&" 倍、WACC "&TEXT(wacc,"0.0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.00")&" 美元（DCF "&TEXT(Val!B{r_dcft},"0.00")&"、Comparable "&TEXT(Val!B{r_cmpt},"0.00")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬美元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 美元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：Mobility 營收年增持續低於訂單金額年增 10 個百分點以上（須先扣除英國改制的影響；第三季加回後約 +12% 對 +18%）；Waymo 或 Tesla 在 Uber 主要城市以自有 App 取得兩成以上訂單份額；自駕合作分潤揭露低於人類司機抽成的一半；Delivery Hero 交割後 Delivery 分部利益率下降；公司調節（G&A、平台研發）占營收持續高於 12%"
    RD["A7"] = (f'="整家公司模型：自駕平台營收（模型推估）占 FY2026 營收 "&TEXT(Val!B{r_ai1},"0.00%")&"、占情境 B FY2030 營收 "&TEXT(Val!B{r_ai3},"0.0%")&"；被 Robotaxi 分走的營收占情境 B FY2030 Mobility 未計自駕營收 "&TEXT(Val!B{r_ai4},"0.0%")&"；自駕命題對加權目標價的淨影響 "&TEXT(Val!B{r_ai6},"+0.0%;-0.0%")&"（自駕滲透設為 0 的整本重算比較）。評等主要由 Mobility 與 Delivery 的成長與利益率、公司調節、折現率與同業倍數決定，自駕是次要但方向偏負的變數。HTML 展示層見 dist/ 同名 .html"')
    RD["A8"] = (f'="命題回覆：問：自駕對 Uber 是增量還是威脅？答：情境 B FY2030 自駕平台營收占合併營收 "&TEXT(Val!B{r_ai3},"0.0%")&"，被分走的營收占 Mobility 未計自駕營收 "&TEXT(Val!B{r_ai4},"0.0%")&"，淨效果係數 "&TEXT(Val!B{r_ai5},"0.000")&"；對加權目標價淨影響 "&TEXT(Val!B{r_ai6},"+0.0%;-0.0%")&"（模型輸出，非獨立證據）。問：現價隱含什麼？答：現價為情境 B FY2027 GAAP EPS 的 "&TEXT(px/PL!G{B_["eps"]},"0.0")&" 倍；Uber 現行 EV ÷ 前瞻調整後 EBITDA 是同業倍數（業務加權）的 "&TEXT(Val!B{r_pe2},"0.00")&" 倍；加權目標價 "&TEXT(Val!B{r_tp},"0.00")&" 美元，其中 DCF 腿在 WACC "&TEXT(wacc,"0.0%")&" 下終值占企業價值 "&TEXT(Val!B{r_tvb},"0%")&"。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(tempfile.gettempdir(), "lo_uber")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 16):
        chunk = srcs[i:i + 16]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_uber"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
             gate=V[f"C{VR['gate']}"].value)
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
        alt = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_dcf"] = alt; d["alt_tp"] = wd * alt + (1 - wd) * d["cmp"]
    return d

def run_cases(ovs):
    """ovs：[(tag, ov)] → {tag: vals}；LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="uber_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
    for tag, ov in ovs:
        p = os.path.join(d, f"c_{tag}.xlsx"); VR, _, DR = build(p, ov); paths.append(p)
    outs = recalc_many(paths, os.path.join(d, "o"))
    res = {tag: read_vals(o, VR, DR if tag == "base" else None) for (tag, _), o in zip(ovs, outs)}
    shutil.rmtree(d, ignore_errors=True); return res

def in_val(k, col):
    for row in ROWS:
        if row[0] == k:
            return row[{"lo": 3, "base": 4, "hi": 5}[col]]
    raise KeyError(k)

def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

DRV = {"gbk_q4g": "第四季訂單金額指引", "ebit_q4g": "第四季調整後 EBITDA 指引", "brg_q4": "第四季調節項（EBITDA − 營業利益）", "g_anc": "第四季實績相對指引", "nonop_q4": "第四季業外",
       "us_sh": "Mobility 美國比重（自駕曝險）", "intl_k": "海外自駕滲透（相對美國）", "k_av_B": "自駕趟次每趟營收比（情境 B）", "avx": "自駕滲透率乘數",
       "g_mob_B": "Mobility 年增起始值（情境 B）", "g_del_B": "Delivery 年增起始值（情境 B）", "g_fr_B": "Freight 年增起始值（情境 B）", "gfade": "成長遞減比例",
       "m_mob_B": "FY2030 Mobility 分部利益率（情境 B）", "m_del_B": "FY2030 Delivery 分部利益率（情境 B）", "m_fr_B": "FY2030 Freight 分部利益率（情境 B）",
       "corp_r": "公司 G&A、平台研發與調節占營收", "madj": "營業利益率額外調整", "cogs_r": "營業成本率（拆分）", "nonop": "業外（FY2027 起）", "tax_w": "有效稅率", "nci_fc": "非控制權益損益",
       "fc_da": "折舊 ÷ 營收", "fc_cx": "資本支出 ÷ 營收", "av_cx": "自駕車隊與場站投資", "fc_wc": "營運資金 ÷ 營收增量", "adj_r": "調整項 ÷ 營收（調整後 EBITDA）", "stub_w": "Stub 期 FCFF 比例",
       "sh_sel": "評價日股數規則（11-09 規則）", "inv_k": "非流動投資計入比例", "eqi_k": "權益法投資計入比例", "dh_shk": "尾端：Delivery Hero 收購溢價",
       "beta": "β", "erp": "股權風險溢酬", "g_cap": "永續成長率上限", "ronic_sp": "RONIC − WACC", "wacc_adj": "WACC 調整",
       "wacc_ovr": "WACC 指定值", "w_dcf": "DCF 權重", "evm_med": "同業倍數（EV ÷ 調整後 EBITDA）", "vat_v": "英國增值稅爭議款", "dta_k": "遞延所得稅資產計入比例", "cmp_w28": "同業倍數取用期間（0＝FY2027、1＝FY2028）", "evm_mix": "同業倍數改用三家中位數"}
FXD = {"evm_med": None, "beta": BETA_B}
CASES = [(r[0], DRV[r[0]]) for r in ROWS if r[0] != "sec" and (r[3] is not None or r[5] is not None)]


def solve_batch(key, lo, hi, targets):
    """格點批次重算（13 點）→ 對每個目標上檔找相鄰兩點線性內插；再以 5 點細格點精修一次。"""
    import numpy as np
    xs = list(np.linspace(lo, hi, 13))
    res = run_cases([(f"g{i}", {key: float(x)}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = list(np.linspace(a, b_, 5)); r2 = run_cases([(f"f{i}", {key: float(x)}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(5)]
        j = next((i for i in range(4) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0), 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def scan_names(path):
    """補充工作單第 3 點：具名儲存格不得長得像儲存格位址，也不得以 R／C 接數字開頭。"""
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names)
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return names, bad


def gate_check(path, VR, PR):
    """補充工作單第 7 點：收支關卡公式結尾不是工作表名接數字，且數值等於 PL 頁 FY2026–FY2030 五格相加。"""
    wf = openpyxl.load_workbook(path); wv = openpyxl.load_workbook(path, data_only=True)
    out = []
    for j, s in enumerate(SC):
        c = "BCD"[j] + str(VR["gate"])
        f = wf["Val"][c].value; v = wv["Val"][c].value
        five = sum(wv["PL"][f"{L}{PR[s]['fcfad']}"].value for L in "FGHIJ")
        ok = (not re.search(r":[A-Za-z]+![A-Z]+\d+\)?$", f)) and (not re.search(r":PL\d+", f)) and re.search(r":\$?J\$?\d+\)$", f) is not None and abs(v - five) < 1e-6
        out.append((s, f, v, five, ok))
    return out


def main(quick=False):
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if v is None: continue
            b_ = in_val(k, "base")
            if not isinstance(b_, (int, float)): b_ = FXD.get(k)
            if b_ is not None and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    AVB = {"avx": 2.0, "us_sh": 0.6, "intl_k": 0.5, "k_av_A": 0.4, "k_av_B": 0.4, "k_av_C": 0.4, "m_mob_A": 0.32, "m_mob_B": 0.27, "m_mob_C": 0.22}
    avk = "avx+us_sh+intl_k+k_av_A+k_av_B+k_av_C+m_mob_A+m_mob_B+m_mob_C"; avt = "滲透加倍、海外算一半、美國比重 60%、每趟營收比 0.4、叫車分部利益率 A／B／C 32%／27%／22%"
    for tag, ov, lab, st, k in (("avbear", AVB, "自駕衝擊偏重", avt, avk),
                                ("avbear_med", dict(AVB, evm_mix=0.0), "自駕衝擊偏重，加上只給三家中位數倍數", avt + "；evm_mix＝0", avk + "+evm_mix"),
                                ("lease_off", {"lease_v": "=lease_fin"}, "營業租賃負債不扣（租金已在營業利益內扣過）", "淨現金橋只扣融資租賃；兩種估值方法同動", "lease_v")):
        jobs.append((tag, ov)); meta.append((tag, lab, st, k))
    if quick: jobs = jobs[:1]; meta = []
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    px0 = base["tp"] / (1 + base["up"])  # 換價後的現價（in_val 是 2026-11-20 錨點）
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_), gate=base["gate"]))
    for c in cases: print(c["key"], c["drv"], round(c["tp"], 2), c["rt"], round(c["gate"]))
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    EVM0 = None
    if not quick:
        wbx = None
        for key, b0, lo_, hi_, note in (("madj", 0.0, -0.08, 0.08, "FY2027 起營業利益率額外調整（三情境同動，其他不變，整本重算）"),
                                        ("avx", 1.0, 0.0, 6.0, "自駕滲透率乘數（FY2027 起，三情境同動；0＝沒有自駕）"),
                                        ("wacc_adj", 0.0, -0.05, 0.08, "WACC 調整（三情境同動；只影響 DCF 腿）"),
                                        ("evm_med", "業務加權", 0.0, 40.0, "同業 EV ÷ 調整後 EBITDA（Comparable；DCF 不受影響）")):
            sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
            for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
                if lab is None: continue
                x = sol.get(tgt)
                revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
                print("反解", key, lab, x)
    avx0 = next((i for i, c in enumerate(cases) if c["key"] == "avx" and c["drv"].endswith("（低）")), None)
    sens = dict(base=base, cases=cases, fp=fingerprint(), avx0_row=(7 + avx0) if avx0 is not None else None)
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="uberf_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    bid = f"{VER}-{fingerprint()}"
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    shutil.copy(out, os.path.join(dist, NAME)); shutil.rmtree(tmp, ignore_errors=True)
    OUT = os.path.join(dist, NAME)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    names, bad = scan_names(OUT)
    print(f"具名儲存格掃描：{len(names)} 個名稱，不合規 {len(bad)} 個", bad); assert not bad, bad
    gc = gate_check(OUT, VR, PR)
    for s, f, v, five, ok in gc: print("收支關卡檢查", s, f, round(v, 3), round(five, 3), "通過" if ok else "不符")
    assert all(g[4] for g in gc), gc
    write_readme(OUT, VR, PR, DR, bid, sens, revs, len(names), gc)
    json.dump(dict(company="uber", ticker="UBER", model_sheet="PL",
                   official_segments=[dict(name=n.split("（")[0], label=f"營收：{n}", period="FY2025", value=c_, unit="$M", source=K10 + "（分部資訊附註）")
                                      for k, n, a, b_, c_, *_ in SEG],
                   sublines=[dict(parent="Mobility", labels=["營收：Mobility 子列｜人類司機與其他（命題模組；扣除被 Robotaxi 分走後）", "營收：Mobility 子列｜經 Uber 平台的自駕趟次（命題模組）"])],
                   check_labels=["檢查：分部合計 − 合併營收", "檢查：Mobility 子列合計 − Mobility"],
                   note="官方報告分部三個（Mobility、Delivery、Freight；10-K 分部資訊附註）；PL 頁三情境各有一組分部列與核對列。Mobility 之下兩個命題子列：人類司機與其他（扣除被 Robotaxi 分走後）、經 Uber 平台的自駕趟次（由線 1 Robotaxi 滲透率與平台占比推導）；歷史期子列未揭露。Q 頁另有歷史與前三季分部實績對帳。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    return OUT


def write_readme(path, VR, PR, DR, bid, sens, revs, n_names, gc):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    f2 = lambda x: f"{x:,.2f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:8]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base'] if isinstance(r['base'], str) else format(r['base'], '.4g')} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.0f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f2(g(chr(66+i)+str(VR['dcfr'])))} | {f2(g(chr(66+i)+str(VR['cu'])))} | {f2(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    rt0 = g(f"B{VR['rt']}")
    flips = [c for c in sens['cases'] if c['rt'] != rt0]
    robust = ("**區間穩健性：不穩健。** 單一輸入取敏感度低／高值、只看單一情境或組合案時，下列 " + str(len(flips)) + " 案的估值評等不同於基準（" + rt0 + "）：" +
              "；".join(f"{c['drv']}（{c['set']}）→ {c['rt']}（{f2(c['tp'])}）" for c in flips) + "。評等只在點值成立的部分應視為判斷題。") if flips else \
             ("**區間穩健性：** 全部 " + str(len(sens['cases'])) + " 個案例的估值評等都與基準（" + rt0 + "）相同。")
    w9 = next(c for c in sens["cases"] if c["key"] == "wacc_ovr")
    mixc = next(c for c in sens["cases"] if c["key"] == "evm_mix")
    lsc = next(c for c in sens["cases"] if c["key"] == "lease_v")
    shc = next(c for c in sens["cases"] if c["key"] == "sh_sel")
    avc = {c["drv"][-3:]: c for c in sens["cases"] if c["key"] == "avx"}
    gneg = [c for c in sens['cases'] if c.get('gate') is not None and c['gate'] < 0]
    gate_txt = ("收支關卡（情境 B）在下列 " + str(len(gneg)) + " 個單一輸入案例轉為負值：" + "；".join(f"{c['drv']}（{c['gate']:,.0f}）" for c in gneg) + "。") if gneg else "全部單一輸入案例的收支關卡（情境 B）都為正。"
    YS = range(2023, 2033)
    D = wb["DCF"]
    B_ = PR["B"]
    gct = "；".join(f"情境 {s} `{f}`＝{v:,.1f}（PL 五格相加 {five:,.1f}）" for s, f, v, five, ok in gc)
    txt = f"""# physical_ai/uber — Uber（UBER）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

紐約證交所上市（美股，非亞太掛牌）；12 月決算（US GAAP）。FY2026＝2026 日曆年（前三季實績＋第四季公司指引推估）。所屬線：線 1 Robotaxi（`physical_ai/lines/robotaxi/`，P5 終端營運：需求聚合平台）。本 README 的數字由 `build_uber.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

## 實體 AI 比重（先讀；整家公司模型）
{RD['A7'].value}

- **兩個方向各自用的假設（第六批補充第 2 節）：**
  - 增量（平台上的自駕合作夥伴訂單）：自駕平台營收＝Mobility 未計自駕基準營收 × 有效曝險（美國比重 {inv('us_sh'):.0%}＋海外 × {inv('intl_k'):.1f}）× 線 1 美國 Robotaxi 趟數滲透率 × 線 1 經 Uber／Lyft 平台占比（2026 {inv('plat_fy26_B'):.0%} → 2030 {inv('plat_fy30_B'):.0%}，情境 B）× 每趟營收比（A／B／C {inv('k_av_A'):.1f}／{inv('k_av_B'):.1f}／{inv('k_av_C'):.1f}，Assumed：分潤未揭露）。
  - 減項（Robotaxi 業者自營或在平台上取代人類趟次）：被分走的營收＝Mobility 未計自駕基準營收 × 有效曝險 × 滲透率。所有自駕趟次都視為取代叫車趟次（線 1 替代口徑，不含誘發需求）；Uber 在美國的份額在比例式中相消。
  - 淨效果係數＝1 − 有效曝險 × 滲透率 ×（1 − 平台占比 × 每趟營收比）。情境 B FY2030：{g(f"B{VR['ai5']}"):.4f}；自駕平台營收占營收 {g(f"B{VR['ai3']}")*100:.2f}%；被分走占 Mobility 未計自駕營收 {g(f"B{VR['ai4']}")*100:.1f}%。
  - 對 Uber 的情境方向：A（樂觀）＝線模型低滲透＋高平台占比，C（保守）＝線模型高滲透＋低平台占比。自駕滲透設為 0 時加權目標價 {f2(avc['（低）']['tp'])}、滲透加倍時 {f2(avc['（高）']['tp'])}（基準 {f2(tp)}）。
- 自駕命題不是承重項：評等主要由 Mobility、Delivery 的成長與利益率、公司調節比率、折現率與同業倍數決定。

## 未完成、未找到與限制（先讀）
- **評價日股數兩條規則差距 2.8%，待專案負責人確認**（DCF 標準規格 3a）：基準暫用第三季稀釋加權平均 2,050.3 百萬股（核對者指示的預設）；11-09 規則（流通 2,041.9＋RSU 65.5＋選擇權庫藏股法）＝2,108.4 百萬股列為對照（Sens `sh_sel` 高案：加權目標價 {f2(shc['tp'])}、{shc['rt']}）。
- **Delivery Hero 收購未併入**：要約每股 41.50 歐元，100% 權益價值 148 億美元（10-Q），扣已持 24.5% 約 112 億美元現金；2026-11-24 要約期滿取得約 87.13%，預計 2027 下半年交割。過渡性貸款承諾 142 億歐元，2026-08-06 簽 40 億歐元定期貸款後剩約 102 億歐元，2026-09-30 未動用。基準視為價值中性（交割前不改營收、債務與股數）；溢價未回收的尾端案 `dh_shk`（−30 億美元）在 Sens。現有 24.5% 持股以市值計：完全稀釋股數（130 億歐元 ÷ 41.50）× 24.5% × {inv('px_date'):%Y-%m-%d} 收盤 {inv('dh_px'):.2f} 歐元 × 歐元兌美元 {(inv('eqi_v')-126)/(inv('dh_pct')*inv('dh_shs')*inv('dh_px')):.4f}＝約 {inv('eqi_v')-126:,.0f}（10-Q 2026-09-30 報價市值約 3,100、帳面 3,372）。
- **未找到**：自駕趟次與營收（公司未揭露）；英國改制的起算日與滿一年的時點；併購占 Delivery 成長的比重；Mobility 分地區營收；FY2023 調整後 EBITDA；權益法投資收到的現金股利（收支關卡未計入）；2026-09-30 融資租賃（查過 10-Q 資產負債表、債務、財務工具附註與流動性段落；沿用 2025 年底 222）；賣方逐年共識 EPS 與營收。
- **同業倍數（3 家，EV ÷ 前瞻調整後 EBITDA；分子 最新換價日收盤市值扣淨現金，分母為各公司第四季 2026 指引中點年化，＝當季年化）**：Lyft {inv('evm_lyft'):.2f}、DoorDash {inv('evm_dash'):.2f}、Grab {inv('evm_grab'):.2f}，依 Uber 兩分部營業利益加權 {inv('evm_med'):.2f}（叫車用 Lyft、Grab 平均，外送用 DoorDash；三家中位數等於只看 Lyft，加權目標價 {f2(mixc['tp'])}、{mixc['rt']}，見 Sens `evm_mix`）。LYFT 報價取自 `closes_`，DASH、GRAB 取自 `closes4`（同一 Yahoo 日線、同一日）。Grab 淨現金用公司自稱的淨現金流動性（Interested-party）；DoorDash 用稀釋加權股數、可轉債帳面。排除：Instacart（DoorDash 收購標的）、Delivery Hero（Uber 要約下）、MercadoLibre（業務不可比）、滴滴（無報價）、Bolt（未上市）。Uber 現行倍數是同業加權倍數的 {g(f"B{VR['pe2']}"):.2f} 倍。相對倍數係數 1.00（未調整）。
- **淨現金橋（第六批補充第 3 節第 1 點）**：現金 9,558 ＋ 短期投資 510（受限現金 2,604 排除）− 債務本金 {inv('debt_v'):,.0f}（2028 可交換債以本金 1,150 計）− 租賃 {inv('lease_v'):,.0f}（營業 2,073＋融資 222）− 非控制 916 − 可贖回非控制 388 − 英國增值稅爭議款 {inv('vat_v'):,.0f} ＋ 非流動投資（市值口徑）{inv('inv_v'):,.0f} × {inv('inv_k'):.1f} ＋ 權益法投資（市值口徑）{inv('eqi_v'):,.0f} × {inv('eqi_k'):.1f}＝{D['B10'].value:,.0f}（$M），每股 {g(f"B{VR['ncps']}"):.2f} 美元。公司沒有長期定存（不適用）。WACC 的負債權重只計有息借款本金與融資租賃（{D['B5'].value:,.0f}），營業租賃不計。
- DCF：WACC {D['B7'].value*100:.2f}%、ke {D['B3'].value*100:.2f}%、永續成長率 {D['B8'].value*100:.2f}%；情境 B 終值占企業價值 {g(f"B{VR['tvb']}")*100:.0f}%。β 兩個來源（資料商 1.31、1.26）Blume 調整後 {inv('beta'):.3f}。**WACC 9% 時**（Sens `wacc_ovr`）：加權目標價 {f2(w9['tp'])} 美元，估值評等 {w9['rt']}。
- {gate_txt}
- rf 5.051%（2026-11-19，核對者提供出處，未重新開啟）；其他美股模型仍用 5.00%。賣方平均目標價 {f2(inv('cons_tp'))}（50 位，2026-11-28 頁面，第三季財報後）只作對照。公司檔案中的外部數字未經本模型查核，不作依據。FY2022 營收與淨利（只用於 FY2023 年增率）本次未重新開啟原文核對。調整項比率（Comparable 用）改為前三季實績、扣除一次性項目（約 4.9%）。
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 0 個。
- **營業租賃**：美國會計準則下租金已在營業利益內扣過，營業租賃負債 2,073 又依 DCF 標準規格 3a 從淨現金扣除，屬偏保守的重複；規格把這一點列為未決，本版照規格。不扣時加權目標價 {f2(lsc['tp'])}、{lsc['rt']}（Sens `lease_v`）。
- **同業股數口徑**：DoorDash、Grab 與 Uber 都含員工股票稀釋；Grab 原用期末流通股 4,037 百萬股，已改為 {inv('grab_ish'):,.1f} 百萬股（不含價外可轉債）。Lyft 第三季虧損，揭露的稀釋股數等於基本股數，未歸屬員工股票沒有查到（查過新聞稿與 10-Q 前段）；若多 5%，加權目標價約多 0.4 美元（粗估），評等不變。
- **保險準備沒有當負債扣**：保險準備短期 4,220＋長期 9,489＝13,709，對應的受限現金 2,604 與受限投資 8,768 合計 11,372（第三季新聞稿資產負債表），差額約 2,337 沒有進淨現金橋；若全額扣除，加權目標價約少 1.2 美元（粗估），評等不變。
- 收支關卡公式檢查（補充工作單第 7 點）：{gct}；Val 頁另有逐格相加的核對列（應為 0）。
- 獨立核對：第一輪（2026-12-07）不通過，四項必修（調整項口徑、同業、持股市值、WACC 負債口徑）已依核對意見修正；12 月 25 日的修正由未參與製作的代理重算並回查來源：重算一致、評等中立；指出的匯率日期、文字日期與分部圖問題已更正。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{robust}

**讀法：** 現價為模型情境 B FY2027 GAAP EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍、每股淨值的 {g(f"B{VR['pb']}"):.2f} 倍。DCF 以 GAAP 營業利益（已扣股票報酬）計 NOPAT、WACC {D['B7'].value*100:.2f}%（rf 5.05%、β {inv('beta'):.2f}）；Comparable 腿用三家同業依業務加權的倍數。**結論主要建立在 Assumed 與 Derived 輸入上**：分部成長率、FY2030 分部利益率、公司調節比率、營運資金比率、同業倍數（3 家，分散大）與 CAPM 折現率；第四季指引是 Interested-party；自駕雙向效果讀線 1（Derived），分潤比 Assumed。

## 估值（評價日 2026-09-30；目標時點 {RD['A2'].value[-10:]}）
| 情境 | DCF（推到目標時點） | Comparable（EV ÷ 調整後 EBITDA） | 情境目標價 | 收支關卡（FY2026–30 FCF 扣股利，$M） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f2(tp)} 美元**（DCF {f2(dcf)}、Comparable {f2(cmp_)}），現價 {inv('px'):.2f}（{inv('px_date'):%Y-%m-%d} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {g(f"C{VR['gate']}"):,.0f}）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC）50%＋Comparable 50%（同業 EV ÷ 前瞻調整後 EBITDA （業務加權）{inv('evm_med'):.2f} 倍 × 各情境目標時點當季年化調整後 EBITDA ＋ 目標時點淨現金與投資）。
- 隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2027 GAAP EPS）{g(f"B{VR['pe']}"):.1f} 倍。

## 營收與標準損益（情境 B，$M；FY2023–25 實績、FY2026 前三季實績＋第四季指引、FY2027 起模型；US GAAP）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
""" + "\n".join(f"| {lab} | {yr('B', k)} |" for k, lab in (("s_hum", "Mobility｜人類司機與其他"), ("s_av", "Mobility｜自駕平台（命題子列）"), ("p_mob", "Mobility"), ("p_del", "Delivery"),
                                                       ("p_fr", "Freight"), ("rev", "營收（合併）"), ("o_seg", "分部營業利益合計"), ("op", "營業利益（GAAP）"))) + f"""
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 歸屬 Uber 淨利 | {yr('B','ni')} |
| EPS（稀釋，美元） | {yr('B','eps','{:,.2f}')} |
| 調整後 EBITDA | {yr('B','ebitda')} |
| FCFF | {yr('B','fcff')} |
| 自由現金流扣股利 | {yr('B','fcfad')} |
| 自駕平台營收占合併營收 | {yr('B','avsh','{:.2%}')} |

- FY2023–FY2025 自駕子列與分部營業利益未揭露（2026 起公司改以分部營業利益衡量；列為「—」）；FY2024、FY2025 淨利含釋放評價備抵的所得稅利益（各約 58 億、43 億美元），淨利年增率不具比較性。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 分部營收（未計自駕）年增起始值 FY2027（A／B／C）：Mobility 15%／12%／7%、Delivery 19%／15%／10%、Freight 18%／12%／5%；到 FY2032 線性遞減為起始值的一半（`gfade` 0.5）。
- FY2030 分部營業利益率（A／B／C）：Mobility 34%／32%／26%、Delivery 23%／21%／16%、Freight 2%／0%／−2%；自 FY2026 實績推估線性收斂，之後持平。公司 G&A、平台研發與調節 9.4% 營收（前三季 2026 實績，扣除一次性項目）。
- 業外 −150、稅率 23%、非控制 30；折舊 1.4%、資本支出 0.7%＋自駕車隊投資每年 500（FY2027–30）、營運資金 −10% × 營收增量（負營運資金模式）。公司不發股利。
- 折現：rf 5.051%（2026-11-19）、β {inv('beta'):.3f}、ERP 5%、kd＝rf＋0.8pt、g＝MIN(3%, rf)、RONIC＝WACC。評價日股數 {inv('sh_v'):,.1f} 百萬股。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 分部成長（g_mob、g_del） | 季度分部營收與訂單金額年增；Mobility 營收對訂單金額比 |
| 分部利益率（m_mob、m_del）與公司調節（corp_r） | 季度分部營業利益；G&A 與研發占營收 |
| 同業倍數（evm_med） | Lyft、DoorDash、Grab 股價與 EBITDA 指引；DoorDash 收購 Instacart 後的倍數 |
| 折現率（beta、wacc_adj） | 股價 β、美國公債利率、Uber 票據殖利率 |
| 自駕雙向效果（k_av、avx、us_sh） | 平台自駕車數（公司稱 2026 年底約 700 台、2027 年 2,000 台以上，Interested-party）、Waymo／Tesla 自有 App 份額、分潤揭露 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 8 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f2(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁（含各案例的情境 B 收支關卡）；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 1 Robotaxi v0.2.1：美國 Robotaxi 趟數滲透率 2026–2032（下游取數 `RT_PEN_<年>`，低／基準／高）→ In `pen_fy*` 的情境 A／B／C（方向對調：A 取低、C 取高）；經 Uber／Lyft 平台占比 2026、2030（輸入頁 `R_PLAT_2026`、`S_PLAT_2030`）→ In `plat_fy26_*`、`plat_fy30_*`（A 取高、C 取低），2027–2029 線性內插。照取，未改口徑。
- 與線模型不一致或線模型沒有的自設值：(1) 每趟營收比 `k_av`（線模型只以人類司機抽成 22.44% 類比）；(2) Mobility 美國比重 `us_sh` 與海外滲透 `intl_k`（線 1 只建美國）；(3) 自駕車隊投資 `av_cx`。
- 只作依據、未進公式：平台抽成 22.44%、Uber 美國消費份額 76%（在比例式中相消）、Uber／Lyft 平台 Robotaxi 抽成收入 2030、Robotaxi 訂單金額 2030。
- 實體 AI 比重（占營收與占估值、評等由哪部分決定）列在「對帳」頁末段。

## 第六批補充第 3 節八項的處理
1. 淨現金照 3a：受限現金 2,604 排除；租賃負債（營業 2,073、融資 222）由 10-Q／10-K 取得；可贖回非控制權益 388 扣除；沒有長期定存（不適用，故無該敏感度案）。
2. 資產負債表與股數用 10-Q 2026 第三季原文（封面流通股已扣庫藏股）。
3. 持股：Grab（535.9 百萬股）、Aurora（157.1 百萬股；13F 2026-09-30）以 closes4 的 最新換價日收盤計市值；Rivian、文遠以收盤檔計；Lime、Lucid、Joby 不在收盤檔，以 2026-09-30 公允價值計；Delivery Hero 24.5%（10-Q）以 closes4 收盤計市值（股數為完全稀釋推估，Derived）；計入比例 `inv_k` 0.5–1.0、`eqi_k` 0.7–1.3 進 Sens；會計分類：Grab、Aurora 等為權益證券（公允價值變動列入損益），Delivery Hero 為權益法。
4. 權益法投資收到的現金股利未找到，收支關卡未計入。
5. 同業 Lyft、DoorDash、Grab 都用調整後 EBITDA（都加回股票報酬；Grab 為 IFRS），不用 Non-GAAP EPS；分母期間都是第四季 2026 指引年化，Uber 用目標時點的當季年化（口徑一致）。
6. 歷史數字 Verified 皆為 10-K／10-Q 原文；由公式推得者（FY2024、FY2025 非控制權益損益、業外）標 Derived 或在出處註明。
7. Sources 頁與本 README 由同一次建置產生，文字中的數字由成品讀出。
8. 三情境終端年 EBIT 皆為正，DCF 頁終值自洽檢查列顯示結果；三情境企業價值排序另有檢查列。

## 檔案
- `build_uber.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`；結尾跑核對。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。
- 核對指令（repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/uber`、`python3 tools/company_html/check_company_html.py physical_ai/uber`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`、`bash physical_ai/check_excel_names.sh`。

## 版本紀錄
- v0.2（2026-12-25）：修正假設與估值口徑。修正紀錄：成長改用公司自己的第三季數字（英國改制加回後）；第四季不再重複認列第三季的一次性費用；前三季調整後 EBITDA 改用實績；同業倍數由三家中位數改為業務加權，並對齊到目標時點；加計遞延所得稅資產、扣除英國增值稅爭議款；Delivery Hero 持股的歐元匯率改與股價同一收盤日、每週一起更新；Grab 股數改含員工股票稀釋；新增自駕衝擊偏重與營業租賃不扣的對照案。各項單獨影響見閱讀頁「這次改了什麼」。
- v0.1（12 月 7 日）：初版；以 11 月 20 日收盤計，估值評等放空。成品移到 `dist/_待刪除/`。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    quick = "--quick" in sys.argv
    OUT = main(quick)
    if quick: sys.exit(0)
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE], ["tools/model_governance/excel_names.py", "--check", OUT]):
        r = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], capture_output=True, text=True, cwd=ROOT)
        print("核對", cmd[0], "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
    HTML = OUT[:-5] + ".html"
    for cmd in ([os.path.join(HERE, "gen_html_json.py"), OUT], [os.path.join(ROOT, "tools/company_html/build_company_html.py"), HERE],
                [os.path.join(ROOT, "tools/company_html/check_company_html.py"), HERE], [os.path.join(ROOT, "tools/company_html/check_layout_v13.py"), HTML, "--xlsx", OUT]):
        r = subprocess.run([sys.executable] + cmd, capture_output=True, text=True, cwd=ROOT)
        print("執行", os.path.basename(cmd[0]), "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
