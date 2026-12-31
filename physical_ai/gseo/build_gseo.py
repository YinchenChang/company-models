# 玉晶光 Genius Electronic Optical（3406.TW）個股模型 v0.1 — AI實體應用 Project（線 6 共用零組件：感知／光學鏡頭；涉及智慧車、機器人與 AR 裝置）
# 用法：python3 physical_ai/gseo/build_gseo.py [--final] → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，並跑核對程式
#   --final：輸入指紋與 sens.json 相同時沿用快照，只重建成品。
# 會計年度＝曆年；IFRS（台灣）。金額：新台幣百萬元（NT$M）；股數：百萬股；EPS、股價：新台幣元。
# 官方應報導部門：單一部門（光學產品）；模型在其下拆四條產品子列：手機鏡頭、AR／VR 與穿戴、光通訊（EBO／NPO／CPO）、機器人與 Robotaxi 鏡頭（命題子列，讀線 6）。
# 結構：README、In、Hist、Q、PL（三情境）、DCF、Val、Recon、Sens、對帳、Risk、Sources。DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
# 本模型適用 docs/plan/高不確定性預估工作原則.md：未揭露或來源分歧的輸入給區間並標 Assumed／Derived。
# 範本：physical_ai/bizlink/（台股；具名儲存格命名與跨頁範圍公式已合規）。跨頁範圍一律寫 SUM(PL!F86:J86)（第四批補充 7）。
import sys, os, re, json, subprocess, shutil, hashlib, tempfile, statistics
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261231"
NAME = f"{DATE}_玉晶光個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
NA = "未取得"
BADNAME = (r"[A-Za-z]{1,3}[0-9]+", r"[RrCc][0-9]")

# ---------------- 出處 ----------------
SAI = "stockanalysis.com 玉晶光損益表（資料商，源自 S&P Global；頁面更新 2026-08-12，TTM 至 2026-06-30）https://stockanalysis.com/quote/tpe/3406/financials/income-statement/"
SAB = "stockanalysis.com 玉晶光資產負債表（季；最新一期 2026-06-30）https://stockanalysis.com/quote/tpe/3406/financials/balance-sheet/?p=quarterly"
SAC = "stockanalysis.com 玉晶光現金流量表（年度；TTM 至 2026-06-30）https://stockanalysis.com/quote/tpe/3406/financials/cash-flow-statement/"
SAO = "stockanalysis.com 玉晶光總覽頁（2026-10-22 報價 1,160、β 1.10、前瞻 P/E 28.35、流通股數 112.74 百萬）https://stockanalysis.com/quote/tpe/3406/"
SA3406 = "stockanalysis.com 玉晶光統計頁（頁面 2026-11-24，價 734；5 年 β 1.04、前瞻 P/E 16.80；經 physical_ai/sunny/build_sunny.py 引用）https://stockanalysis.com/quote/tpe/3406/statistics/"
SA3008 = "stockanalysis.com 大立光統計頁（頁面 2026-11-24，價 3,980；5 年 β 1.16、前瞻 P/E 19.90；經 physical_ai/sunny/build_sunny.py 引用）https://stockanalysis.com/quote/tpe/3008/statistics/"
SAPB = "stockanalysis.com 舜宇 5 年 β 1.22、LG Innotek 2.63（經 physical_ai/sunny/build_sunny.py 引用，頁面 2026-11-24）"
WGM = "玩股網 玉晶光獲利能力頁（資料商；單季毛利率、營業利益率、稅前與稅後淨利率，2024Q4–2026Q3）https://www.wantgoo.com/stock/3406/profitability/profit-margin"
WQ1 = "旺得富理財網 2026-05-14（第 1 季營收 61.41 億元、毛利 20.61 億元、營業利益約 12 億元、稅後淨利 8.91 億元、EPS 7.9 元）https://wantrich.chinatimes.com/news/20260514900276-420101"
UA9 = "優分析 2026-10-23（上半年營收 118.23 億元、毛利率 33.37%、淨利 15.77 億元、EPS 13.99 元；第 3 季營收 78.16 億元；3M 私募股款到位）https://uanalyze.com.tw/articles/5040257662"
UA10 = "優分析 2026-11-06（第 3 季自結稅後淨利 10.92 億元、EPS 9.69 元；前三季淨利 26.69 億元、EPS 23.68 元；10 月營收月減 20.41%：主要客戶部分機種上市時程延後）https://uanalyze.com.tw/articles/1440358563"
TNO = "科技新報 2026-11-06 玉晶光 10 月營收 21.26 億元（月減 20.4%、年減 5.8%；前 10 月 217.63 億元、年增 8.3%；公開資訊觀測站月營收申報）https://finance.technews.tw/2026/11/06/gseo-3406-202610-financial-report/"
UAC = "優分析 2026-10-22（VR 占營收 2025 年約 5–10%、2026 年低於 5%；CPO 等 2026 年占比低於 5%、2027–2028 逐步放量；iPhone 18 Pro 可變光圈鏡頭未供貨）https://uanalyze.com.tw/articles/4632657569"
WFC = "旺得富理財網 2026-11-19 玉晶光法說會（3M 私募 5,534,440 股、每股 869.6 元；EBO 第 4 季至 2027 年第 1 季小量、第 2 季放量；NPO／CPO 元件 2027 年第 3–4 季出貨；前三季資本支出逾 15 億元、全年接近 2025 年約 20 億元、2027 年約倍增）https://wantrich.chinatimes.com/news/20261119900271-420101"
CTE = "工商時報 2026-11-19（玉晶光法說當日「外資翻空、買盤不捧場，重摔跌停」）https://www.ctee.com.tw/news/20261119700921-430201"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
RFT = "Trading Economics 台灣 10 年期公債殖利率 2026-11-04 1.98%（與 physical_ai/hiwin、bizlink 同一取值，跨模型一致；逾期）https://tradingeconomics.com/taiwan/government-bond-yield"
DAM = "Damodaran 國家風險溢酬 2026-01-05 版：台灣 0.78%（與 physical_ai/hiwin 同值）https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html"
SUNR = "physical_ai/sunny/README.md（舜宇模型 v0.2：情境 B FY2027 EPS 4.06 人民幣）"
LGIR = "physical_ai/lg_innotek/README.md（LG Innotek 模型 v0.2：情境 B FY2027 EPS 26,666 韓元）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方）"
OWN = "本專案模型（立場：自建模型，基準情境）"
L6 = "physical_ai/lines/components/dist/20261226_共用零組件單位經濟_v0.3.xlsx"
L1B = "physical_ai/lines/smart_car/dist/20261226_智慧車單位經濟_v0.3.xlsx"
L4 = "physical_ai/lines/humanoid/dist/20261226_人形機器人單位經濟_v0.5.xlsx"


def line_cam():
    """讀線 6「計算」頁 CAM（相機模組：機器人與 Robotaxi）列：低＝89、基準＝157、高＝225；欄 C…I＝2026…2032。下游取數頁未列相機模組。"""
    ws = openpyxl.load_workbook(os.path.join(ROOT, L6), data_only=True)["計算"]
    out = {}
    for side, r in (("C", 89), ("B", 157), ("A", 225)):
        assert ws.cell(r, 1).value == "CAM" and "相機模組" in ws.cell(r, 2).value, (r, ws.cell(r, 2).value)
        out[side] = {2026 + j: (float(ws.cell(r, 3 + j).value), f"{'CDEFGHI'[j]}{r}") for j in range(7)}
    return out


CAM = line_cam()

ROWS = []
def sec(t): ROWS.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""):
    assert not any(re.fullmatch(p, k) if i == 0 else re.match(p, k) for i, p in enumerate(BADNAME)), k
    ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc if (inc or tag != "Interested-party") else CO), __file__))

sec("A. 市場資料與日期")
inp("px", "股價（2026-11-20 收盤）", "元", None, 648.0, None, "Verified", YCL + "：3406.TW 2026-11-20 收盤 648.0",
    "同檔 11-11 995、11-13 987、11-18 800、11-19 720（11-19 法說當日跌停，" + CTE + "）；資料商 2026-10-22 報價 1,160（只作背景）")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("fx", "美元兌新台幣（線 6 美元市場換算）", "元／美元", 31.0, 33.026299, 34.5, "Verified", YCL + "：TWD=X 2026-11-20 33.0263", "預測期固定；只影響機器人鏡頭子列；低／高為 Assumed 區間")

sec("B. FY2026 錨點（前三季實績＋第 4 季模型）")
inp("oct_rev", "2026 年 10 月合併營收", "NT$M", None, 2126.0, None, "Verified", TNO, "另一轉述寫 21.56 億元（" + UA10 + "），與其自寫的月減 20.41% 及前 10 月累計 217.63 億元不合；採 21.26 億元")
inp("q4_adj", "第 4 季營收相對「10 月營收 × 3」的偏離", "%", -0.15, -0.05, 0.10, "Assumed", "基準 −5%：主要客戶部分機種上市延後（" + UA10 + "）；同業大立光稱 11 月出貨低於 10 月（同文）",
    "11、12 月營收未公布（資料截止日）")
inp("gm_q4", "第 4 季毛利率", "%", 0.30, 0.32, 0.34, "Assumed", "第 1–3 季 33.56%／33.16%／33.03%；2025 年第 4 季 34.25%（" + WGM + "）", "基準略低於前三季：第 4 季營收較低、產能利用率下降")
inp("opx_q4", "第 4 季營業費用率", "%", 0.13, 0.145, 0.16, "Assumed", "第 1–3 季 14.0%／16.3%／13.2%（毛利率 − 營業利益率；" + WGM + "；Derived）", "營收下降時費用率上升；光通訊研發與試產費用")
inp("da_est", "FY2026 折舊與攤銷", "NT$M", 3800.0, 4000.0, 4200.0, "Assumed", "FY2025 3,988、截至 2026-06 近四季 4,072（" + SAC + "）", "前三季現金流量表未取得")
inp("cx_est", "FY2026 資本支出", "NT$M", 1800.0, 2000.0, 2300.0, "Interested-party", WFC + "：前三季逾 15 億元，全年接近 2025 年約 20 億元", "資料商 FY2025 資本支出 1,840（" + SAC + "）")
inp("mix_vr", "FY2026 AR／VR 與穿戴占合併營收", "%", 0.03, 0.04, 0.05, "Interested-party", UAC + "：VR 2026 年低於 5%（2025 年約 5–10%）", "區間 3–5%；智慧眼鏡金額未揭露")
inp("oc_26", "FY2026 光通訊（EBO 等）營收", "NT$M", 50.0, 150.0, 400.0, "Assumed", WFC + "：EBO 第 4 季至 2027 年第 1 季小量出貨", "金額未揭露；公司稱 2026 年 CPO 等占比低於 5%（" + UAC + "）")

sec("C. 命題模組一：手機鏡頭（主業；以 FY2026 為基期，年增率路徑）")
FAM = {
    "php_fy27": ("手機鏡頭營收年增 FY2027", "%/年", (-0.08, 0.15),
                 {"A": (0.15, "樂觀：潛望式長焦份額上升、主要客戶延後機種在 2027 年上半年上市補回營收（" + UAC + "；" + UA10 + "）"),
                  "B": (0.06, "基準：前 10 月營收年增 8.3%（" + TNO + "）延續但放緩；延後機種的營收移入 FY2027"),
                  "C": (-0.08, "保守：可變光圈等高規鏡頭由同業供貨（iPhone 18 Pro 未供貨，" + UAC + "）、份額下滑")}),
    "php_fy28": ("手機鏡頭營收年增 FY2028", "%/年", (-0.05, 0.08), {"A": (0.08, "樂觀：可變光圈鏡頭份額回補（分析師稱最快 iPhone 19，" + UAC + "）"), "B": (0.03, "基準"), "C": (-0.05, "保守")}),
    "php_mid": ("手機鏡頭營收年增 FY2029–FY2030", "%/年", (-0.03, 0.05), {"A": (0.05, ""), "B": (0.02, "基準：手機出貨大致持平，規格升級帶動單價"), "C": (-0.03, "")}),
    "php_lt": ("手機鏡頭營收年增 FY2031–FY2032", "%/年", (-0.03, 0.03), {"A": (0.03, ""), "B": (0.01, ""), "C": (-0.03, "")}),
}
for f, (lab, u, rng, d) in FAM.items():
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", u, rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note or "A／C 以 B 上下設定", "區間見情境 A／B／C 三列" if s == "B" else "")
inp("php_adj", "手機鏡頭 FY2027 年增加減（全部情境；Sens 與反解用，基準 0）", "pt", -0.15, 0.0, 0.15, "Assumed", "Sens：±15pt（三情境同向移動）", "反解用：求現價隱含的手機鏡頭成長")

sec("D. 命題模組二：光通訊（3M EBO、NPO／CPO 元件）與 AR／VR")
FAM2 = {
    "oc_fy27": ("光通訊營收 FY2027", "NT$M", (400.0, 5000.0),
                {"A": (5000.0, "樂觀：EBO 依時程於 2027 年第 2 季放量、NPO／CPO 元件第 3–4 季出貨（" + WFC + "；Interested-party），約占營收一成五"),
                 "B": (2000.0, "基準：EBO 放量但下半年才貢獻全季；未取得任何金額指引，2027 年資本支出約倍增（" + WFC + "）是唯一量級線索"),
                 "C": (400.0, "保守：客戶驗證延後，2027 年只有小量")}),
    "oc_fy28": ("光通訊營收年增 FY2028", "%/年", (0.0, 0.8), {"A": (0.8, ""), "B": (0.5, "基準：NPO／CPO 元件全年出貨"), "C": (0.0, "")}),
    "oc_mid": ("光通訊營收年增 FY2029–FY2030", "%/年", (0.0, 0.3), {"A": (0.3, ""), "B": (0.2, ""), "C": (0.0, "")}),
    "oc_lt": ("光通訊營收年增 FY2031–FY2032", "%/年", (0.0, 0.15), {"A": (0.15, ""), "B": (0.1, ""), "C": (0.0, "")}),
    "vr_g27": ("AR／VR 與穿戴營收年增 FY2027–FY2028", "%/年", (-0.2, 0.3),
               {"A": (0.3, "樂觀：智慧眼鏡放量"), "B": (0.1, "基準：VR 逆風、智慧眼鏡小量（" + UAC + "）"), "C": (-0.2, "保守：VR 持續衰退")}),
    "vr_mid": ("AR／VR 與穿戴營收年增 FY2029–FY2032", "%/年", (-0.05, 0.2), {"A": (0.2, ""), "B": (0.08, ""), "C": (-0.05, "")}),
}
for f, (lab, u, rng, d) in FAM2.items():
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", u, rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note or "A／C 以 B 上下設定", "區間見情境 A／B／C 三列" if s == "B" else "")

sec("E. 命題子列：機器人與 Robotaxi 鏡頭（實體 AI）＝線 6 相機模組市場 × 鏡頭占模組價值 × 玉晶光份額 × 匯率")
for y in range(2027, 2033):
    for s, tag in (("A", "高"), ("B", "基準"), ("C", "低")):
        v, cell = CAM[s][y]
        inp(f"cam_fy{y % 100}_{s}", f"情境 {s}：機器人與 Robotaxi 相機模組市場 {y}（線 6；{tag}）", "US$M", None, v, None, "Derived",
            f"{L6} 計算!{cell}（CAM 列；A＝高、B＝基準、C＝低需求情境）", "「下游取數」頁未列相機模組，故讀「計算」頁；照取，不另設區間")
inp("lens_k", "鏡頭占相機模組價值", "%", 0.12, 0.20, 0.30, "Assumed", "未找到公開拆分；手機相機模組 BOM 中鏡頭約一至三成為業界常見說法（未查核，不作依據）", "區間 12–30%")
for s, v, note in (("A", 0.05, "樂觀：打入機器人或 Robotaxi 相機供應鏈（無公開訂單，純假設）"), ("B", 0.02, "基準：公司未揭露車用或機器人鏡頭營收、客戶（" + UAC + "未提及）"), ("C", 0.0, "保守：無營收")):
    inp(f"rshr_{s}", f"情境 {s}：玉晶光在機器人與 Robotaxi 鏡頭的份額", "%", 0.0 if s == "B" else None, v, 0.10 if s == "B" else None, "Assumed", note,
        "線 6 份額頁未列鏡頭廠（" + L6 + " 份額頁）" if s == "B" else "")

sec("F. 損益結構")
for f, lab, rng, d in (("gm_fy27", "FY2027 毛利率", (0.30, 0.35), {"A": (0.35, "樂觀：光通訊毛利較高（公司稱高毛利，" + WFC + "）"), "B": (0.33, "基準：前三季 33.2%、FY2025 31.3%（" + WGM + "；" + SAI + "）"), "C": (0.30, "保守：手機份額下滑、新廠折舊")}),
                       ("gm_lt", "FY2032 毛利率（FY2027 起線性過渡）", (0.28, 0.36), {"A": (0.36, "樂觀"), "B": (0.32, "基準：FY2023–FY2025 34.7%／33.7%／31.3% 的區間中段"), "C": (0.28, "保守：手機鏡頭價格競爭")})):
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", "%", rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note, "區間見情境 A／B／C 三列" if s == "B" else "")
inp("gm_adj", "毛利率加減（全部情境、FY2027 起；Sens 與反解用，基準 0）", "pt", -0.03, 0.0, 0.03, "Assumed", "Sens：±3pt", "")
inp("opx_r", "營業費用率（FY2027 起）", "%", 0.13, 0.14, 0.155, "Derived", "FY2025 13.4%、FY2024 14.3%、FY2023 16.6%（" + SAI + "）；前三季 14.4%（Derived）", "研發約占三分之二；新產品研發")
inp("nonop_x", "業外收支淨額（FY2027 起，每年；利息收入、匯兌與其他）", "NT$M", -300.0, 350.0, 800.0, "Assumed", "稅前 − 營業利益：FY2023 581、FY2024 1,428、FY2025 510（" + SAI + "）；前三季約 −174（匯兌；Derived）",
    "利息收入 FY2025 422；私募後現金增加")
inp("tax_w", "有效稅率（FY2026 第 4 季起）", "%", 0.24, 0.255, 0.28, "Derived", "FY2025 25.7%、FY2024 26.8%、FY2023 31.4%（" + SAI + "）；前三季約 24.4%（Derived）", "主要生產基地在廈門")
inp("payout", "現金股利發放率", "%", None, "=h_dps_25/h_eps_25", None, "Derived", "FY2025 每股 17 元 ÷ EPS 32.84 元（" + SAI + "）", "FY2024 18 ÷ 38.35＝47%；FY2027 起股利＝前一年淨利 × 發放率")

sec("G. 現金流")
inp("cx_27", "FY2027 資本支出", "NT$M", 3000.0, 4000.0, 5000.0, "Interested-party", WFC + "：2027 年約為 2026 年的兩倍，金額待董事會通過後公告", "基準＝FY2026 約 20 億元 × 2；區間 30–50 億元")
inp("fc_cx", "資本支出 ÷ 營收（FY2028–FY2029）", "%", 0.07, 0.10, 0.13, "Assumed", "FY2021–FY2025：21%、30%、19%、6%、7%（" + SAC + "；Derived）", "光通訊擴產期")
inp("fc_cx_lt", "資本支出 ÷ 營收（FY2030–FY2032）", "%", 0.06, 0.09, 0.12, "Assumed", "FY2021–FY2025 平均約 17%，含 2021–2023 擴廠高峰；維持水準取 9%", "")
inp("da_life", "折舊攤銷向資本支出收斂的年數", "年", 4.0, 6.0, 8.0, "Assumed", "FY2025 折舊 3,988 遠高於資本支出 1,840（2021–2023 擴廠的設備折舊）；機器設備耐用年限多為 5–8 年（未查核，不作依據）", "FY2027 起：折舊＝前一年折舊 ＋（當年資本支出 − 前一年折舊）÷ 本值；折舊不隨營收放大，避免高營收情境多加回折舊")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.18, 0.21, 0.30, "Derived", "（應收＋存貨 − 應付）÷ 營收：2025 年底 21.1%、2024 年底 21.9%、2023 年底 29.9%（" + SAB + "）", "")

sec("H. 估值輸入（評價日 2026-12-31；資產負債表為 2026-09-30，另加 10 月到位的私募股款）")
inp("cash_base", "現金與短期金融資產（2026-09-30）", "NT$M", None, "=11541.808+961.132+777.6", None, "Verified", "公司 2026 年第三季合併財務報告（2026-09-30，公開資訊觀測站）：現金及約當現金 11,541.808＋流動金融資產 961.132＋777.600", "v0.1 用 6 月底 15,150 加推算；第 3 季已付股利並還款")
inp("debt_base", "有息借款含租賃（2026-09-30）", "NT$M", None, 4611.534, None, "Verified", "公司 2026 年第三季合併財務報告（2026-09-30，公開資訊觀測站）：銀行借款與租賃負債合計", "DCF 標準規格：只計有息借款與融資租賃")
inp("lt_inv", "長期投資（帳面；非營業資產）", "NT$M", None, 210.957, None, "Verified", "公司 2026 年第三季合併財務報告（2026-09-30，公開資訊觀測站）：透過其他綜合損益按公允價值衡量之金融資產－非流動", "")
inp("mi_bv", "非控制權益（帳面；2026-09-30）", "NT$M", None, -18.22, None, "Verified", "公司 2026 年第三季合併財務報告（2026-09-30，公開資訊觀測站）：−18.220（負值）", "本專案統一口徑：以帳面值扣除（扣除負值＝加回 18.2）")
inp("sh_base", "流通股數（2026-06-30）", "百萬股", None, 112.74, None, "Verified", SAB + "；" + SAO, "")
inp("pp_sh", "3M 私募新股（2026-10 股款到位）", "百萬股", None, 5.53444, None, "Verified", WFC + "：5,534,440 股；" + UA9 + "：持股約 4.68%", "")
inp("pp_px", "3M 私募每股價格", "元", None, 869.6, None, "Verified", WFC + "；" + UA9 + "：總額約 48.13 億元", "")
inp("div_q3", "9-30 之後待付的 2026 年現金股利", "NT$M", None, 0.0, None, "Derived", "2026-09-30 資產負債表已反映當年股利，不再另扣", "v0.1 用 6 月底資產負債表時才需推算")
inp("fcf_q3", "9-30 之前的推算自由現金流", "NT$M", None, 0.0, None, "Derived", "2026-09-30 資產負債表已含第 3 季現金流，不再推算", "v0.1 假設 1,000")
inp("nd_v", "淨負債（2026-09-30，含 10 月私募股款；負值＝淨現金）", "NT$M", None, "=debt_base-cash_base-pp_sh*pp_px+div_q3-fcf_q3", None, "Derived",
    "＝9 月底有息借款含租賃 − 現金與短期金融資產 − 10 月私募所得", "")
inp("debt_w", "WACC 權重用有息借款含租賃", "NT$M", None, "=debt_base", None, "Derived", "9 月底數字；DCF 標準規格只計有息借款與融資租賃", "")
inp("sh_v", "評價日股數", "百萬股", None, "=sh_base+pp_sh", None, "Derived", "＝6 月底流通股數 ＋ 3M 私募新股", "員工認股與限制型股票：FY2025 股票報酬費用未揭露（資料商空白），以 0 計")
inp("stub_frac", "Stub 期（2026-09-30 → 評價日 2026-12-31）占 FY2026 比例", "年", None, "=(DATE(2026,12,31)-DATE(2026,9,30))/365", None, "Derived", "資產負債表日 2026-09-30 到評價日 2026-12-31 的日數 ÷ 365", "Stub FCFF＝FY2026 FCFF × 本值")
inp("rf", "無風險利率（台灣 10 年期公債）", "%", None, 0.0198, None, "Verified", RFT, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "國家風險溢酬（台灣）", "%", None, 0.0078, None, "Verified", DAM, "")
PBETA = [1.16, 1.22, 2.63]
inp("beta", "β（兩來源 Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*1.04+0.33,0.67*MEDIAN(1.16,1.22,2.63)+0.33)", "=E{r}+0.3", "Derived",
    "來源一：" + SA3406 + "：玉晶光 5 年 β 1.04；來源二：同業 3 家 5 年 β（" + SA3008 + "；" + SAPB + "）中位數 1.22", "Blume 0.67β＋0.33；敏感度 ±0.3（Assumed）。資料商總覽頁 2026-10-22 另列 β 1.10（只作對照）")
inp("kd", "稅前負債成本", "%", 0.018, 0.023, 0.035, "Derived", "FY2025 利息費用 122 ÷ 2025-06-30 與 2025-12-31 有息負債平均 5,345＝2.3%（" + SAI + "；" + SAB + "）", "")
inp("g_cap", "永續成長率上限", "%", None, 0.03, None, "Assumed", "DCF 標準規格：3%，且不超過無風險利率 → g＝MIN(g_cap, rf)＋g_adj", "")
inp("g_adj", "永續成長率加減（只用於 Sens）", "pt", -0.01, 0.0, None, "Assumed", "Sens 低：−1pt；高＝上限（與基準同，不另列）", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "DCF 標準規格：WACC 敏感度 ±1 個百分點，基準 0", "")
inp("dps_tgt", "評價日到目標時點之每股股利（FY2026 盈餘，2027 年發放）", "元", None, "=payout*PL!F§EPSB§", None, "Derived", "發放率 × 情境 B FY2026 EPS", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業前瞻 P/E × 目標時點起 12 個月 EPS）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺玉晶光與同業同期的歷史前瞻 P/E）", "本專案統一口徑；第 10 節第 18、47 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("I. 同業前瞻 P/E（倍數為往後 12 個月口徑；舜宇、LG Innotek 用本專案模型情境 B FY2027 EPS 為分母，大立光用資料商 NTM 共識並換算到 2026-11-20）")
PEERS = [("pe_lar", "大立光 3008（手機鏡頭；資料商 NTM）", "19.9*3670/3980", "Derived", SA3008 + "：前瞻 19.90 × 收盤檔 2026-11-20 收盤 3,670 ÷ 頁面價 3,980（分母 EPS 不變）",
          "大立光個股模型另一代理同時建置中，未讀取；用資料商數字", DV),
         ("pe_sun", "舜宇光學 2382.HK（鏡頭與相機模組；分母＝舜宇模型情境 B FY2027 EPS 4.06 人民幣）", "58.5/(4.06*7.8426/6.6665)", "Derived",
          SUNR + "；" + YCL + "（2382.HK 58.5、HKD=X 7.8426、CNY=X 6.6665）", "香港財務報告準則；股權口徑 P/E 不受租賃處理影響", OWN),
         ("pe_lgi", "LG Innotek 011070.KS（相機模組；分母＝LG Innotek 模型情境 B FY2027 EPS 26,666 韓元）", "267500/26666", "Derived",
          LGIR + "；" + YCL + "（011070.KS 267,500）", "K-IFRS；相機模組組裝，毛利率遠低於鏡頭廠（Analogy）", OWN)]
PEV = dict(pe_lar=19.9 * 3670 / 3980, pe_sun=58.5 / (4.06 * 7.8426 / 6.6665), pe_lgi=267500 / 26666)
for k, lab, f, tag, src, note, incv in PEERS:
    inp(k, f"前瞻 P/E：{lab}", "x", None, "=" + f, None, tag, src, note, incv)
inp("pe_med", "同業前瞻 P/E 中位數（3 家；進 Comparable）", "x", "=MIN(pe_lar,pe_sun,pe_lgi)", "=MEDIAN(pe_lar,pe_sun,pe_lgi)", "=MAX(pe_lar,pe_sun,pe_lgi)", "Derived",
    "3 家中位數；少於約 8 家不做迴歸", "低＝3 家最低（LG Innotek）；高＝大立光（純鏡頭、最接近的同業）。口徑混合：兩家為本專案模型 FY2027、大立光為資料商 NTM")
inp("pe_self", "玉晶光現行前瞻 P/E（資料商 NTM，換算至 2026-11-20）", "x", None, "=16.8*px/734", None, "Derived", SA3406 + "：前瞻 16.80 × 2026-11-20 收盤 ÷ 頁面價 734（分母 EPS 不變）", "只作對照，不進模型", DV)
inp("cons_ntm", "資料商 NTM 共識 EPS（隱含：頁面價 ÷ 前瞻 P/E）", "元", None, "=734/16.8", None, "Derived", SA3406 + "；資料商總覽頁 2026-10-22：1,160 ÷ 28.35＝40.9 元（" + SAO + "）", "只作對照，不進模型", DV)

inp("cmp_w27", "同業法年度權重：目標時點起 12 個月落在 FY2027 的比例", "%", None, "=MAX(0,DATE(2027,12,31)-tp_date)/365", None, "Derived", "目標時點到 2027-12-31 的日數 ÷ 365；其餘為 FY2028", "同業倍數是往後 12 個月口徑，目標時點在 12 個月後，要乘那時起往後 12 個月的 EPS（v0.1 乘 FY2027，少算約一年）")

FAMS = list(FAM.items()) + list(FAM2.items())
FAM_LIST = [(f, v[0]) for f, v in FAMS] + [(f"cam_fy{y % 100}", f"機器人與 Robotaxi 相機模組市場 {y}（線 6）") for y in range(2027, 2033)] + \
           [("rshr", "玉晶光在機器人與 Robotaxi 鏡頭的份額"), ("gm_fy27", "FY2027 毛利率"), ("gm_lt", "FY2032 毛利率")]


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref):
        assert not re.fullmatch(BADNAME[0], name) and not re.match(BADNAME[1], name), name
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額新台幣百萬元、股數百萬股、EPS 與股價新台幣元"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未取得」或「未找到」"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源1", "來源2／說明", "來源誘因"])
    r = 4; KR = {}
    pend = {}
    for row in ROWS:
        if row[0] == "sec":
            IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
        k, lab, u, lo, b, hi, tag, s1, s2, inc = row
        if k in ov: b = ov[k]
        IN.cell(r, 1, k); IN.cell(r, 2, lab); IN.cell(r, 3, u)
        for col, v in ((4, lo), (5, b), (6, hi)):
            if v is None: continue
            if isinstance(v, str): v = v.replace("{r}", str(r))
            c = IN.cell(r, col, v)
            if isinstance(v, str) and "§" in v: pend[(r, col)] = v
            if col == 5: c.font = BLUE
            c.number_format = "yyyy-mm-dd" if u == "日期" else ("0.0%" if u in ("%", "%/年", "pt") else "#,##0.00")
        IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2); IN.cell(r, 10, inc)
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    for f, lab in FAM_LIST:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC):
            c = IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
            c.number_format = "#,##0.0" if f.startswith(("cam_", "oc_fy27")) else "0.0%"
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); KR[f + "_scn"] = r; r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}").number_format = "0%"
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 60; IN.column_dimensions["H"].width = 60; IN.column_dimensions["I"].width = 50

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（新台幣百萬元，IFRS；EPS 與每股股利為元）。年度數字取自資料商轉錄的年報；2026 前三季由單季財報與媒體轉述的公司數字組成；公式只引用本頁（定義名稱 h_*）；未取得者標「未取得」"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "2026 前三季", "標記", "來源"])
    HR = [("h_rev", "營收", 21675, 23187, 24989, "=6141+(11823-6141)+7816", "Verified", SAI + "；前三季＝第 1 季 6,141（" + WQ1 + "）＋第 2 季（上半年 11,823 − 第 1 季，" + UA9 + "）＋第 3 季 7,816；轉述的前三季 19,631 與此差 8（進位）"),
          ("h_gp", "毛利", 7516, 7823, 7832, "=2061+(11823-6141)*0.3316+7816*0.3303", "Verified", SAI + "；前三季＝第 1 季 2,061 ＋ 第 2、3 季營收 × 單季毛利率 33.16%、33.03%（" + WGM + "；金額為 Derived）"),
          ("h_opex", "營業費用（＝毛利 − 營業利益）", "=B4-B6", "=C4-C6", "=D4-D6", "=E4-E6", "Derived", SAI + "：資料商營業費用 3,600／3,325／3,352，與毛利 − 營業利益差 0／1／0（進位）"),
          ("h_op", "營業利益", 3916, 4497, 4480, "=6141*0.1955+(11823-6141)*0.1689+7816*0.1979", "Verified", SAI + "；前三季＝單季營收 × 營業利益率 19.55%、16.89%、19.79%（" + WGM + "；Derived；第 1 季轉述約 12 億元）"),
          ("h_pbt", "稅前利益", 4497, 5925, 4990, "=6141*0.2018+(11823-6141)*0.1439+7816*0.1888", "Verified", SAI + "；前三季＝單季營收 × 稅前淨利率 20.18%、14.39%、18.88%（" + WGM + "；Derived）"),
          ("h_tax", "所得稅（含非控制權益差額）", 1413, 1587, 1282, "=E7-E9", "Verified", SAI + "；前三季＝稅前 − 稅後淨利（Derived）"),
          ("h_ni", "稅後淨利（歸屬母公司）", 3073, 4323, 3702, 2669, "Verified", SAI + "；前三季：" + UA10 + "（自結 26.69 億元）"),
          ("h_eps", "基本 EPS（元）", 27.25, 38.35, 32.84, 23.68, "Verified", SAI + "；前三季：" + UA10),
          ("h_sh", "加權平均股數（百萬股；＝淨利 ÷ 基本 EPS）", "=B9/B10", "=C9/C10", "=D9/D10", "=E9/E10", "Derived", "淨利 ÷ 基本 EPS"),
          ("h_da", "折舊與攤銷（現金流量表）", 3768, 4174, 3988, NA, "Verified", SAC),
          ("h_cx", "資本支出", 4083, 1412, 1840, NA, "Verified", SAC + "；前三季逾 15 億元（" + WFC + "；Interested-party）"),
          ("h_divp", "發放現金股利", 1353, 1353, 2029, "=17*112.74", "Verified", SAC + "；2026 年發放＝FY2025 每股 17 元 × 112.74 百萬股（Derived）"),
          ("h_dps", "每股現金股利（元；所屬年度）", 12, 18, 17, NA, "Verified", SAI),
          ("h_ar", "應收帳款（年底）", 5822, 4063, 5786, NA, "Verified", SAB),
          ("h_inv", "存貨（年底）", 1746, 2379, 2115, NA, "Verified", SAB),
          ("h_ap", "應付帳款（年底）", 1077, 1367, 2631, NA, "Verified", SAB)]
    for i, (k, lab, a, b, c, d, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c, d)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
            cc.number_format = "0.00" if k in ("h_eps", "h_sh", "h_dps") else "#,##0"
        H.cell(i, 6, tag); H.cell(i, 7, src)
        for j, sfx in enumerate(("23", "24", "25", "9m")): dn(f"{k}_{sfx}", f"Hist!${'BCDE'[j]}${i}")
    i = 3 + len(HR)
    H.cell(i, 1, "營運資金 ÷ 營收（應收＋存貨 − 應付；Derived）")
    for j, yy in enumerate(("23", "24", "25")):
        H.cell(i, 2 + j, f"=(h_ar_{yy}+h_inv_{yy}-h_ap_{yy})/h_rev_{yy}").number_format = "0.0%"
    H.cell(i + 1, 1, "註：非控制權益損益極小（FY2025 −5.87 百萬元），模型不另列。FY2026 前三季的毛利、營業利益、稅前為單季比率 × 單季營收（資料商比率頁），季報原文未取得")
    H.column_dimensions["A"].width = 46; H.column_dimensions["G"].width = 90

    # ---------------- Q ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 季度損益（新台幣百萬元，IFRS）。公司未揭露產品別季度營收；占比只有法說與媒體轉述的區間"
    hdr(Q, 2, ["項目", "Q4'25", "Q1'26", "Q2'26", "Q3'26", "標記", "來源", "來源誘因"])
    qrows = [("合併營收", "=24989-(11823-(26715-24989))-7816/1.01", 6141, "=11823-6141", 7816, "Derived",
              "Q4'25＝FY2025 − 上半年（上半年 2026 − TTM 增量，" + SAI + "）− 第 3 季（7,816 ÷ 1.01，年增 1%）；Q1：" + WQ1 + "；Q2＝上半年 − Q1（" + UA9 + "）；Q3：" + UA9),
             ("毛利率", 0.3425, 0.3356, 0.3316, 0.3303, "Verified", WGM),
             ("營業利益", "=B3*B6", "=C3*C6", "=D3*D6", "=E3*E6", "Derived", "營收 × 營業利益率"),
             ("營業利益率", 0.2051, 0.1955, 0.1689, 0.1979, "Verified", WGM),
             ("稅後淨利（歸屬母公司）", "=3702-22.41*112.74", 891, "=1577-891", 1092, "Derived", "Q4'25＝FY2025 − 前三季 EPS 22.41 × 股數（Derived）；Q1：" + WQ1 + "；Q2＝上半年 1,577 − Q1；Q3：" + UA10),
             ("基本 EPS（元）", "=32.84-22.41", 7.9, "=13.99-7.9", 9.69, "Derived", "Q4'25＝FY2025 − 前三季 22.41；Q2＝上半年 13.99 − Q1；Q1、Q3：" + WQ1 + "；" + UA10),
             ("AR／VR 占營收（年度區間）", NA, NA, NA, NA, "Interested-party", UAC + "：VR 2025 年約 5–10%、2026 年低於 5%"),
             ("光通訊（CPO 等）占營收（年度）", NA, NA, NA, NA, "Interested-party", UAC + "：2026 年低於 5%")]
    for i, (lab, a, b, c, d, tag, src) in enumerate(qrows, 3):
        Q.cell(i, 1, lab)
        for j, v in enumerate((a, b, c, d)):
            cc = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
            cc.number_format = "0.0%" if "率" in lab else "0.00" if "EPS" in lab else "#,##0"
        Q.cell(i, 6, tag); Q.cell(i, 7, src); Q.cell(i, 8, CO if tag == "Interested-party" else "")
    g0 = 3 + len(qrows) + 1
    Q.cell(g0, 1, "10 月營收 2,126（月減 20.4%、年減 5.8%；前 10 月 21,763、年增 8.3%）：主要客戶部分機種上市延後（" + TNO + "；" + UA10 + "）")
    Q.cell(g0 + 1, 1, "2026-11-19 法說：3M 合作的 EBO 第 4 季至 2027 年第 1 季小量、第 2 季放量；NPO／CPO 元件 2027 年第 3–4 季出貨；2027 年資本支出約倍增（" + WFC + "）；法說當日股價跌停（" + CTE + "）")
    Q.column_dimensions["A"].width = 46; Q.column_dimensions["G"].width = 90

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：單一應報導部門（光學產品）之下四條產品子列 → 標準損益表（IFRS）→ 現金流（新台幣百萬元；FY2023–FY2025 實績、FY2026 前三季實績加第 4 季模型、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = ["php", "vr", "oc", "rbt", "seg", "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "opr", "op", "opm", "fin", "pbt", "tax", "ni", "nim",
            "sh", "eps", "nig", "pai", "da", "cx", "dwc", "fcff", "div", "fcfad", "camm"]
    LAB = ["光學產品：手機鏡頭（子列）", "光學產品：AR／VR 與穿戴（子列）", "光學產品：光通訊 EBO／NPO／CPO（命題子列）", "光學產品：機器人與 Robotaxi 鏡頭（命題子列，實體 AI）",
           "營收：光學產品（單一應報導部門）", "營收（合併）", "檢查：分部合計 − 合併營收（應為 0）", "檢查：子列合計 − 光學產品（應為 0）",
           "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業費用率", "營業利益", "營業利益率", "業外收支淨額", "稅前利益", "所得稅", "稅後淨利（歸屬母公司）", "淨利率",
           "加權平均股數（百萬股）", "EPS（基本，元）", "淨利年增率", "實體 AI 子列（機器人與 Robotaxi 鏡頭）占合併營收", "折舊與攤銷", "資本支出", "營運資金增加",
           "FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）", "發放現金股利", "自由現金流扣稅後業外與股利（收支關卡用）", "參考：機器人與 Robotaxi 相機模組市場（百萬美元；線 6）"]
    assert len(KEYS) == len(LAB)
    PCTK = ("gr", "gm", "opr", "opm", "nim", "nig", "pai")
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1)
            cell = lambda k, c=c, R=R: f"{c}{R[k]}"
            prev = lambda k, p=p, R=R: f"{p}{R[k]}"
            def w(k, f, c=c, R=R): P[f"{c}{R[k]}"] = f
            if y <= 2025:
                yy = str(y)[2:]
                for k in ("php", "vr", "oc", "rbt", "chk2", "pai", "dwc", "fcff", "fcfad", "camm"): w(k, NA)
                w("rev", f"=h_rev_{yy}"); w("seg", f"={cell('rev')}"); w("chk1", f"=ROUND({cell('seg')}-{cell('rev')},6)")
                w("gp", f"=h_gp_{yy}"); w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
                w("opex", f"=h_opex_{yy}"); w("opr", f"={cell('opex')}/{cell('rev')}"); w("op", f"=h_op_{yy}"); w("opm", f"={cell('op')}/{cell('rev')}")
                w("pbt", f"=h_pbt_{yy}"); w("fin", f"={cell('pbt')}-{cell('op')}"); w("tax", f"=h_tax_{yy}"); w("ni", f"=h_ni_{yy}"); w("nim", f"={cell('ni')}/{cell('rev')}")
                w("sh", f"=h_sh_{yy}"); w("eps", f"=h_eps_{yy}"); w("da", f"=h_da_{yy}"); w("cx", f"=h_cx_{yy}"); w("div", f"=h_divp_{yy}")
                w("gr", NA if y == 2023 else f"={cell('rev')}/{prev('rev')}-1"); w("nig", NA if y == 2023 else f"={cell('ni')}/{prev('ni')}-1")
                continue
            if y == 2026:
                q4 = "(3*oct_rev*(1+q4_adj))"
                w("rev", f"=h_rev_9m+{q4}")
                w("vr", f"=mix_vr*{cell('rev')}"); w("oc", "=oc_26"); w("rbt", 0)
                w("php", f"={cell('rev')}-{cell('vr')}-{cell('oc')}-{cell('rbt')}")
                w("gp", f"=h_gp_9m+{q4}*gm_q4"); w("op", f"=h_op_9m+{q4}*(gm_q4-opx_q4)"); w("opex", f"={cell('gp')}-{cell('op')}")
                w("pbt", f"=h_pbt_9m+{q4}*(gm_q4-opx_q4)+nonop_x/4"); w("fin", f"={cell('pbt')}-{cell('op')}")
                w("ni", f"=h_ni_9m+({q4}*(gm_q4-opx_q4)+nonop_x/4)*(1-tax_w)"); w("tax", f"={cell('pbt')}-{cell('ni')}")
                w("sh", "=(3*h_sh_9m+sh_v)/4"); w("da", "=da_est"); w("cx", "=cx_est"); w("div", "=h_divp_9m")
                w("camm", f"={CAM[s][2026][0]}")
            else:
                yy = y % 100
                gp_ = f"php_fy27_{s}" if y == 2027 else f"php_fy28_{s}" if y == 2028 else f"php_mid_{s}" if y <= 2030 else f"php_lt_{s}"
                go_ = f"oc_fy28_{s}" if y == 2028 else f"oc_mid_{s}" if y <= 2030 else f"oc_lt_{s}"
                gv_ = f"vr_g27_{s}" if y <= 2028 else f"vr_mid_{s}"
                w("php", f"={prev('php')}*(1+{gp_}{'+php_adj' if y == 2027 else ''})")
                w("vr", f"={prev('vr')}*(1+{gv_})")
                w("oc", f"=oc_fy27_{s}" if y == 2027 else f"={prev('oc')}*(1+{go_})")
                w("camm", f"=cam_fy{yy}_{s}"); w("rbt", f"={cell('camm')}*lens_k*rshr_{s}*fx")
                w("rev", f"={cell('php')}+{cell('vr')}+{cell('oc')}+{cell('rbt')}")
                w("gp", f"={cell('rev')}*(gm_fy27_{s}+(gm_lt_{s}-gm_fy27_{s})*({y}-2027)/5+gm_adj)"); w("opex", f"=opx_r*{cell('rev')}"); w("op", f"={cell('gp')}-{cell('opex')}")
                w("fin", "=nonop_x"); w("pbt", f"={cell('op')}+{cell('fin')}"); w("tax", f"={cell('pbt')}*tax_w"); w("ni", f"={cell('pbt')}-{cell('tax')}")
                w("sh", "=sh_v")
                w("da", f"={prev('da')}+({cell('cx')}-{prev('da')})/da_life")
                w("cx", "=cx_27" if y == 2027 else f"={'fc_cx' if y <= 2029 else 'fc_cx_lt'}*{cell('rev')}")
                w("div", f"=payout*{prev('ni')}")
            w("seg", f"={cell('php')}+{cell('vr')}+{cell('oc')}+{cell('rbt')}")
            w("chk1", f"=ROUND({cell('seg')}-{cell('rev')},6)")
            w("chk2", f"=ROUND({cell('php')}+{cell('vr')}+{cell('oc')}+{cell('rbt')}-{cell('seg')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
            w("opr", f"={cell('opex')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
            w("eps", f"={cell('ni')}/{cell('sh')}"); w("nig", f"={cell('ni')}/{prev('ni')}-1")
            w("pai", f"={cell('rbt')}/{cell('rev')}")
            w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}+{cell('fin')}*(1-tax_w)-{cell('div')}")
        P.cell(R["php"], 2, "FY2026＝合併營收 − 其他子列；FY2027 起＝前一年 ×(1＋年增)")
        P.cell(R["vr"], 2, "FY2026＝合併營收 × 占比（公司稱 VR 低於 5%）")
        P.cell(R["oc"], 2, "FY2026 小量；FY2027＝情境輸入；之後依年增")
        P.cell(R["rbt"], 2, "線 6 相機模組市場 × 鏡頭占模組價值 × 份額 × 匯率；公司未揭露（FY2026 視為 0）")
        P.cell(R["rev"], 2, "FY2026＝前三季實績＋10 月營收 × 3 ×(1＋偏離)")
        P.cell(R["gp"], 2, "FY2026＝前三季毛利＋第 4 季營收 × 第 4 季毛利率；FY2027 起＝營收 × 毛利率路徑")
        P.cell(R["ni"], 2, "FY2026＝前三季實績＋第 4 季（營業利益＋業外）×(1 − 稅率)")
        P.cell(R["da"], 2, "FY2027 起：前一年折舊 ＋（當年資本支出 − 前一年折舊）÷ 收斂年數")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 稅率)；利息收入不進 FCFF（現金另計）")
        P.cell(R["fcfad"], 2, "＝FCFF ＋ 業外 ×(1 − 稅率) − 股利；不含私募股款")
        for k in KEYS:
            for y in YRS:
                P[f"{COL[y]}{R[k]}"].number_format = "0.0%" if k in PCTK else ("#,##0.00" if k in ("eps", "sh") else "#,##0.0" if k == "camm" else "#,##0")
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 58; P.column_dimensions["B"].width = 34
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "rbt", "oc"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")
    for (r_, col), v in pend.items():
        IN.cell(r_, col, v.replace("§EPSB§", str(PR["B"]["eps"])))

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（新台幣百萬元）"; D["B4"] = "=px*sh_v"
    D["A5"] = "負債 D（有息借款含租賃）"; D["B5"] = "=debt_w"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)＋加減"; D["B8"] = "=MIN(g_cap,rf)+g_adj"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（負值＝淨負債；2026-09-30，含 10 月私募股款）"; D["B10"] = "=-nd_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v)*(rf+beta*(erp+crp))+debt_w*kd*(1-tax_w))/((px*sh_v)+debt_w)+wacc_adj-wacc,9)"
    for rr_ in range(3, 11): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0.0"
    DR = {}; rr = 13
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（營業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}"; D[f"{c}{b+1}"] = f"={c}{b}*(1-tax_w)"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},6)"
            D[f"{c}{b+7}"] = j + 0.5; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
            for q_ in (0, 1, 2, 3, 4, 5, 9): D[f"{c}{b+q_}"].number_format = "#,##0"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金（負值＝淨負債；2026-09-30，含 10 月私募股款）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × Stub 比例）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("＋長期投資（帳面）− 非控制權益（帳面）", "=lt_inv-mi_bv"),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}"),
                 ("每股價值（評價日）", f"=MAX(0,B{t+8})/sh_v"),
                 ("DCF 情境價值推到 12 個月後（×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-dps_tgt"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）", f"=((B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6)+B{t+5}+B{t+6}+B{t+7})/sh_v*(1+ke)^t_tgt-dps_tgt")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
            D.cell(t + i, 2).number_format = "0.0%" if i == 11 else "#,##0.0" if i in (9, 10, 13, 14) else "#,##0"
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF 與 Comparable（同業前瞻 P/E 中位數 × 各情境目標時點起 12 個月 EPS）加權；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）。台股：對外不公開目標價"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後", [f"=dcf_{s}" for s in SC], "DCF 頁")
    r_ntm = vrow("目標時點起 12 個月 EPS（FY2027、FY2028 依日數加權）", [f"=cmp_w27*PL!G{PR[s]['eps']}+(1-cmp_w27)*PL!H{PR[s]['eps']}" for s in SC], "年度權重見 In 頁 cmp_w27")
    r_cu = vrow("Comparable（未調整）：同業前瞻 P/E 中位數 × 目標時點起 12 個月 EPS", [f"=pe_med*{L}{r_ntm}" for L in "BCD"],
                "單一應報導部門，整家公司用同一倍數（產品子列利益未揭露，不做分部加總）")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺本公司與同業同期歷史倍數）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ 其餘 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（元）", f"=E{r_tps}"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權，進加權）", f"=E{r_ca}")
    r_px = one("現價（In 頁股價）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣稅後業外與股利合計（新台幣百萬元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})").number_format = "#,##0"
    V.cell(vr, 6, "不含 2026 年 3M 私募股款（融資，不是營運現金）"); vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-0.5))))),"#,##0"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 2027-12-31，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027 EPS")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027")
    r_pe0 = one("現價 ÷ 情境 B FY2026 EPS", f"=px/PL!F{PR['B']['eps']}", "分母：模型情境 B FY2026（前三季實績加第 4 季模型）")
    r_pe2 = one("玉晶光現行前瞻 P/E（資料商 NTM，換算至 2026-11-20）÷ 同業中位數", "=pe_self/pe_med", "只作對照")
    r_pec = one("現價 ÷ 資料商 NTM 共識 EPS（隱含）", "=px/cons_ntm", "只作對照（Interested-party；第 3 季財報後、法說前的頁面）")
    r_ncs = one("淨現金占市值", "=-nd_v/(px*sh_v)", "淨現金含 10 月私募股款")
    r_pai = one("實體 AI 子列（機器人與 Robotaxi 鏡頭）占 FY2026 合併營收（情境 B）", f"=PL!F{PR['B']['pai']}", "公司未揭露車用或機器人鏡頭營收，FY2026 為 0")
    r_paiv = one("實體 AI 子列占估值比重（以 FY2030 營收占比代；情境 B）", f"=PL!J{PR['B']['pai']}", "產品子列利益未揭露，假設利益率相同")
    r_hum = one("實體 AI 子列占 FY2030 合併營收（情境 B）", f"=PL!J{PR['B']['rbt']}/PL!J{PR['B']['rev']}")
    r_its = one("手機鏡頭占 FY2027 合併營收（情境 B）", f"=PL!G{PR['B']['php']}/PL!G{PR['B']['rev']}", "評等主要由手機鏡頭決定，其次為光通訊")
    r_ocs = one("光通訊占 FY2028 合併營收（情境 B）", f"=PL!H{PR['B']['oc']}/PL!H{PR['B']['rev']}")
    r_tvs = one("終值占企業價值（情境 B）", f"=DCF!B{DR['B']['tvs']}")
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_pai, r_paiv, r_hum, r_its, r_ocs, r_tvs, r_ncs): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_vg): V[f"B{rr_}"].number_format = "#,##0"
    for rr_ in (r_pe, r_pe1, r_pe0, r_pe2, r_pec, r_pd2, r_dist): V[f"B{rr_}"].number_format = "0.00"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3, vg=r_vg,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe0=r_pe0, pe2=r_pe2, pec=r_pec, gj=r_gj, wk=r_wk, hum=r_hum, pai=r_pai, paiv=r_paiv,
              its=r_its, ocs=r_ocs, tvs=r_tvs, px=r_px, ncs=r_ncs)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與資料商共識、公司說法對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "共識或公司", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2027 EPS（元）對資料商 NTM 共識 EPS（隱含）", f"=PL!G{B_['eps']}", "=cons_ntm", "資料商 NTM（約 FY2027）＝頁面價 734 ÷ 前瞻 P/E 16.80（2026-11-24 頁面；Interested-party）；口徑：NTM 對 FY2027，只看方向"),
          ("FY2026 EPS（元）對前三季實績 ＋ 第 4 季", f"=PL!F{B_['eps']}", "=h_eps_9m", "共識 FY2026 EPS 未找到；右欄為前三季實績 23.68 元"),
          ("FY2026 營收（新台幣百萬元）", f"=PL!F{B_['rev']}", 21763, "右欄為前 10 月實績 21,763（科技新報 2026-11-06，轉述公開資訊觀測站月營收申報）；共識營收未找到"),
          ("FY2026 第 4 季隱含營業利益率", f"=(PL!F{B_['op']}-h_op_9m)/(PL!F{B_['rev']}-h_rev_9m)", 0.1979, "對照第 3 季營業利益率 19.79%（資料商比率頁）"),
          ("FY2026 資本支出（新台幣百萬元）", f"=PL!F{B_['cx']}", 2000, "公司稱接近 2025 年約 20 億元（Interested-party）"),
          ("FY2027 資本支出（新台幣百萬元）", f"=PL!G{B_['cx']}", 4000, "公司稱約為 2026 年兩倍（Interested-party；待董事會通過）"),
          ("FY2027 光通訊營收（新台幣百萬元）", f"=PL!G{B_['oc']}", "未找到", "公司未給金額；只有時程（EBO 2027 年第 2 季放量、NPO／CPO 第 3–4 季出貨）"),
          ("機器人與 Robotaxi 鏡頭營收 FY2030（新台幣百萬元）", f"=PL!J{B_['rbt']}", "未找到", "公司未揭露車用或機器人鏡頭營收")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_)
        RC.cell(i, 4, f"=B{i}-C{i}" if not (isinstance(b_, str) and not b_.startswith("=")) else "未找到"); RC.cell(i, 5, n)
        fmt = "0.0%" if "營業利益率" in l else "#,##0" if "百萬元" in l else "0.00"
        for L in "BCD": RC[f"{L}{i}"].number_format = fmt
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置腳本批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"])
        for L in "CD": RC[f"{L}{i}"].number_format = "0.000"
        i += 1
    RC.column_dimensions["A"].width = 60; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（建置腳本以 LibreOffice 批次重算每一案例）；結果為常數快照"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，元）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，元）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.5,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, cs["dcf"] / sens["base"]["dcf"] - 1); SE.cell(sr, 8, cs["rt"])
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0"; SE[f"F{sr}"].number_format = "#,##0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：相對倍數係數基準即為 1.00（未調整），故「相對倍數係數＝1」案例＝基準。沒有區間的鍵不列案例；線 6 相機模組市場不另設區間（線模型低／高已作情境 C／A）。")
    SE.column_dimensions["A"].width = 56; SE.column_dimensions["B"].width = 30

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型成品；與線模型不一致的自設值標明理由，不靜默改口徑），以及實體 AI 子列比重"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    f2 = lambda s, y: f"{CAM[s][y][0]:,.1f}"
    rec = [("機器人與 Robotaxi 相機模組市場 2027–2032（低／基準／高）", "6（共用零組件）",
            f"2027：{f2('C',2027)}／{f2('B',2027)}／{f2('A',2027)}；2030：{f2('C',2030)}／{f2('B',2030)}／{f2('A',2030)}；2032：{f2('C',2032)}／{f2('B',2032)}／{f2('A',2032)}", "百萬美元",
            "機器人與 Robotaxi（不含既有車用相機）；模組口徑", f"{L6} 計算!D89:I89、D157:I157、D225:I225（CAM 列；下游取數頁未列相機模組）", "Derived", "In 頁 cam_fy27…cam_fy32（情境 C／B／A）→ PL 機器人鏡頭子列", "一致（照取）"),
           ("相機模組每台用量與單價", "6", "人形 4 顆、Robotaxi 每車 11 顆；每顆 25 美元（15–40）", "顆、美元／顆", "線 6 輸入頁", f"{L6} 輸入頁 CAM 列", "Assumed（線 6）", "經線 6 市場進子列；本模型不另設", "一致（經線 6）"),
           ("鏡頭占相機模組價值", "—", "20%（12–30%）", "%", "本模型自設", "未找到公開拆分", "Assumed", "In lens_k → PL 機器人鏡頭子列", "線模型沒有此變數（線 6 只到模組層）；自設並給區間"),
           ("玉晶光在機器人與 Robotaxi 鏡頭的份額", "6", "未取得（線 6 份額頁只列 CIS 與模組廠）", "%", "全球", f"{L6} 份額頁「相機（CIS）」列", "—", "In rshr_A／B／C＝5%／2%／0%（Assumed）", "一致（線模型亦未取得）"),
           ("全部輕型車相機市場", "6／1b", "不取（既有需求；線 6 計算頁 CAMV 2026 約 6,750 百萬美元）", "百萬美元", "既有車用相機", f"{L6} 計算!C158；{L1B} 下游取數頁無鏡頭變數", "—", "未進公式", "自設：公司未揭露車用鏡頭營收，不以全車相機市場推導"),
           ("人形出貨量", "4", "未直接取用（已含在線 6 相機模組市場）", "台", "—", L4 + "（下游取數）", "—", "經線 6", "一致（經線 6）"),
           ("實體 AI 子列占營收", "—", "見 Val 頁（FY2026 為 0；情境 B FY2030 不到 0.1%）", "%", "只計機器人與 Robotaxi 鏡頭；AR／VR 與穿戴不計入實體 AI", "Val 頁", "Derived", "Val 頁占比列", "不適用"),
           ("實體 AI 子列占估值", "—", "見 Val 頁（以 FY2030 營收占比代）", "%", "子列利益未揭露", "Val 頁", "Derived", "Val 頁占比列", "不適用"),
           ("評等由哪個子列決定", "—", "手機鏡頭（約九成營收），其次光通訊（命題子列）", "—", "敏感度最大的營收驅動", "Sens 頁", "Derived", "Sens 頁手機鏡頭年增、光通訊營收、毛利率各案", "不適用")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 40; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("主要客戶集中（美系手機客戶）與機種上市時程變動", "部分（第 4 季偏離與手機鏡頭情境）", "客戶別營收未揭露（未找到）；10 月營收因部分機種延後月減兩成", "月營收、新機上市時程"),
             ("高規鏡頭份額（可變光圈、潛望式）在同業間移轉", "是（情境 A／C 的手機鏡頭年增）", "iPhone 18 Pro 可變光圈鏡頭未供貨；潛望式份額上升（媒體與分析師說法）", "新機拆解、月營收年增率"),
             ("光通訊（EBO、NPO／CPO）驗證與放量時程", "是（光通訊情境 400–5,000 百萬元）", "公司只給時程、未給金額；2027 年資本支出倍增是承重假設", "法說時程更新、月營收扣除手機季節性的差額"),
             ("擴產後折舊上升、毛利率下滑", "部分（毛利率情境與折舊收斂）", "2027 年資本支出倍增；新廠稼動未知", "季度毛利率、折舊"),
             ("匯率（美元營收為主、新台幣申報）", "部分（業外區間）", "前三季業外為負（匯兌）；未逐年建匯率", "美元兌新台幣、季度業外"),
             ("10 月到位的私募股款尚未反映在 9-30 資產負債表", "否", "依公司說的股數與價格加回 48.13 億元", "年度財務報告"),
             ("股價波動：2026-11-11 至 11-20 自 995 跌至 648（法說當日跌停）", "否", "跌價原因只有媒體一句「外資翻空、買盤不捧場」，法說內容未見利空數字", "外資買賣超、法說後賣方報告"),
             ("機器人與 Robotaxi 鏡頭無公開客戶", "是（份額情境 0%–5%）", "占營收極小", "公司是否揭露車用、機器人鏡頭營收")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([SAI, SAB, SAC, SAO, SA3406, SA3008, SAPB, WGM, WQ1, UA9, UA10, TNO, UAC, WFC, CTE, YCL, RFT, DAM, SUNR, LGIR,
                            L6 + "（計算頁 CAM 列、輸入、份額）", L1B + "（下游取數；未取用）", L4 + "（下游取數；經線 6）", "physical_ai/map/profiles/3406.md（背景）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"玉晶光 Genius Electronic Optical（3406.TW）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-11-29（第 3 季自結 2026-11-06、10 月營收 2026-11-06、法說 2026-11-19；資產負債表 2026-09-30）；成品日 2026-12-31；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：玉晶光的股價由手機鏡頭（約九成營收）在主要客戶的份額與價格、以及與 3M 合作的光通訊（EBO、NPO／CPO 元件）能否在 2027 年放量決定；機器人與 Robotaxi 鏡頭（實體 AI）尚無營收，不是承重項"
    RD["A4"] = (f'="在手機鏡頭 FY2027 年增（情境 B）"&TEXT(php_fy27_B,"0%")&"、光通訊 FY2027 營收 "&TEXT(oc_fy27_B,"#,##0")&" 百萬元、FY2027 毛利率 "&TEXT(gm_fy27_B,"0.0%")&"、營業費用率 "&TEXT(opx_r,"0.0%")&"、同業前瞻 P/E 中位數 "&TEXT(pe_med,"0.0")&" 倍的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 元（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–FY2030 自由現金流扣業外與股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：月營收年增率連續三個月為負；單季毛利率跌破三成；2027 年第 2 季後光通訊仍未見營收貢獻（公司未揭露時以月營收與法說說明判斷）；2027 年資本支出明顯高於約 40 億元而營收未同步成長；年度財報揭露的淨現金明顯低於本模型推算"
    RD["A7"] = (f'="範圍與多角化：單一應報導部門（光學產品）之下四條產品子列：手機鏡頭、AR／VR 與穿戴、光通訊、機器人與 Robotaxi 鏡頭。實體 AI 子列（機器人與 Robotaxi 鏡頭）占 FY2026 合併營收 "&TEXT(Val!B{r_pai},"0.0%")&"、占估值約 "&TEXT(Val!B{r_paiv},"0.00%")&"（以情境 B FY2030 營收占比代）；手機鏡頭占 FY2027 營收 "&TEXT(Val!B{r_its},"0%")&"，評等主要由它決定，其次是光通訊（FY2028 占 "&TEXT(Val!B{r_ocs},"0.0%")&"）。不讀算力線；光通訊需求以公司說法為唯一依據（Interested-party）"')
    RD["A8"] = (f'="命題回覆：問：手機鏡頭加光通訊能否支持高於現價的價值？答：情境 B 的 FY2027 EPS "&TEXT(PL!G{B_["eps"]},"0.0")&" 元（資料商 NTM 共識隱含 "&TEXT(cons_ntm,"0.0")&" 元），現價是它的 "&TEXT(Val!B{r_pe1},"0.0")&" 倍，同業中位數 "&TEXT(pe_med,"0.0")&" 倍；上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，投資建議 "&Val!B{r_rec}&"。問：實體 AI（機器人與 Robotaxi 鏡頭）有多重要？答：FY2026 為 0，情境 B FY2030 只占合併營收 "&TEXT(Val!B{r_hum},"0.00%")&"，結論不靠實體 AI（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="結論（條件式；台股對外不公開目標價）：在手機鏡頭 FY2027 年增 "&TEXT(php_fy27_B,"0%")&"、光通訊 FY2027 營收 "&TEXT(oc_fy27_B,"#,##0")&" 百萬元、FY2027 毛利率 "&TEXT(gm_fy27_B,"0.0%")&"、同業前瞻本益比中位數 "&TEXT(pe_med,"0.0")&" 倍的基準假設下，上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"（DCF 貢獻 "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、Comparable 貢獻 "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"），估值評等 "&Val!B{r_rt}&"，收支關卡 "&Val!B{r_gj}&"，投資建議 "&Val!B{r_rec}&"；距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點"')
    RD["A10"] = "限制：第 3 季現金流量表、產品別營收金額、客戶別營收、光通訊營收指引、賣方 FY2026／FY2027 EPS 預估皆未取得；前三季毛利與營業利益由單季比率推算；FY2027 起成長率、光通訊營收與毛利率為假設。同業前瞻本益比只有 3 家、口徑混合"
    if sens:
        brt = sens["base"]["rt"]; fl = [c for c in sens["cases"] if c["rt"] != brt]
        RD["A11"] = (f"穩健性：敏感度 {len(sens['cases'])} 案中有 {len(fl)} 案的估值評等與基準（{brt}）不同（" + "、".join(dict.fromkeys(c["rt"] for c in fl)) + "）；"
                     + "只看情境 C 時為" + next(c["rt"] for c in sens["cases"] if c["key"] == "w_C") + "、只看情境 A 時為" + next(c["rt"] for c in sens["cases"] if c["key"] == "w_A")
                     + "。評等只在基準點值附近成立，依高不確定性原則標為「不穩健」") if fl else f"穩健性：敏感度 {len(sens['cases'])} 案的估值評等都與基準（{brt}）相同"
    RD.column_dimensions["A"].width = 160
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_gseo")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 30):
        chunk = srcs[i:i + 30]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_gseo"]); continue
    outs = [os.path.join(outdir, os.path.basename(s)) for s in srcs]
    miss = [o for o in outs if not os.path.exists(o)]
    assert not miss, f"重算失敗：{miss[:3]}"
    return outs

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value)
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
        alt = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_dcf"] = alt; d["alt_tp"] = wd * alt + (1 - wd) * d["cmp"]
    return d

def run_cases(ovs):
    d = tempfile.mkdtemp(prefix="gseo_"); paths = []; VR = DR = None
    for tag, ov in ovs:
        p = os.path.join(d, f"c_{tag}.xlsx"); VR, _, DR = build(p, ov); paths.append(p)
    outs = recalc_many(paths, os.path.join(d, "o"))
    res = {tag: read_vals(o, VR, DR if tag == "base" else None) for (tag, _), o in zip(ovs, outs)}
    shutil.rmtree(d, ignore_errors=True); return res

def in_row(k):
    for row in ROWS:
        if row[0] == k: return row
    raise KeyError(k)

def fingerprint():
    return hashlib.sha1(json.dumps([r for r in ROWS], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"

BETA_B = statistics.median([0.67 * 1.04 + 0.33, 0.67 * statistics.median(PBETA) + 0.33])
FXD = {"pe_med": statistics.median(PEV.values()), "beta": BETA_B}
SIDEV = {("pe_med", "lo"): min(PEV.values()), ("pe_med", "hi"): max(PEV.values()), ("beta", "lo"): BETA_B - 0.3, ("beta", "hi"): BETA_B + 0.3}
PXN = 648.0


def short(lab):
    lab = re.sub(r"^情境 B：", "", lab)
    return re.sub(r"（[^）]*）", "", lab).strip() or lab


def solve_batch(key, lo, hi, targets, n1=9, n2=5):
    import numpy as np
    xs = list(np.linspace(lo, hi, n1))
    res = run_cases([(f"g{i}", {key: float(x)}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = list(np.linspace(a, b_, n2)); r2 = run_cases([(f"f{i}", {key: float(x)}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(n2)]
        j = next(i for i in range(n2 - 1) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = float(x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0))
    return out


def scan_names(path):
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else [d.name for d in wb.defined_names.definedName]
    bad = [n for n in names if re.fullmatch(BADNAME[0], n) or re.match(BADNAME[1], n)]
    return len(names), bad


def scan_formulas(path):
    """補充 7：公式不得出現 `:<工作表>$?數字`（跨頁範圍寫錯）；回傳違規清單。"""
    wb = openpyxl.load_workbook(path); bad = []
    pat = re.compile(r":(PL|DCF|Val|In|Hist|Sens|Recon|Thesis)\$?\d+\b")
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and pat.search(c.value): bad.append((ws.title, c.coordinate, c.value))
    return bad


def finalize(sens, revs):
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="gseof_"); raw = os.path.join(tmp, NAME)
    bid = f"gseo-{VER}-{fingerprint()}"
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    OUT = os.path.join(dist, NAME)
    shutil.copy(out, OUT); shutil.rmtree(tmp, ignore_errors=True)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    nn, bad = scan_names(OUT)
    print(f"具名儲存格掃描：{nn} 個名稱，不合規 {len(bad)} 個 {bad}"); assert not bad
    fb = scan_formulas(OUT); print("跨頁範圍公式掃描：違規", len(fb), fb[:5]); assert not fb
    # 收支關卡＝PL 頁 FY2026–FY2030 五格相加
    wf = openpyxl.load_workbook(OUT); P = wbv["PL"]; V = wbv["Val"]
    for j, s in enumerate(SC):
        f = wf["Val"].cell(VR["gate"], 2 + j).value
        five = sum(P[f"{c}{PR[s]['fcfad']}"].value for c in "FGHIJ")
        print(f"收支關卡 {s}：公式 {f}；值 {V.cell(VR['gate'], 2 + j).value:,.3f}；PL 五格相加 {five:,.3f}")
        assert abs(V.cell(VR["gate"], 2 + j).value - five) < 1e-6 and not re.search(r":(PL|DCF|Val|In|Hist|Sens|Recon|Thesis)\$?\d+\)$", f), f
    json.dump(dict(company="gseo", ticker="3406.TW", model_sheet="PL",
                   official_segments=[dict(name="光學產品", label="營收：光學產品（單一應報導部門）", period="FY2025", value=24989, unit="NT$M",
                                           source="公司年報部門資訊：單一應報導部門（年報原文未逐字核對；營收取自資料商轉錄的 FY2025 合併營收）")],
                   sublines=[{"parent": "光學產品", "labels": ["光學產品：手機鏡頭（子列）", "光學產品：AR／VR 與穿戴（子列）", "光學產品：光通訊 EBO／NPO／CPO（命題子列）",
                                                         "光學產品：機器人與 Robotaxi 鏡頭（命題子列，實體 AI）"]}],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：子列合計 − 光學產品（應為 0）"],
                   note="單一應報導部門（光學產品）；產品子列為本模型拆分：FY2023–FY2025 金額未取得（PL 頁標「未取得」），FY2026 以公司說的 AR／VR 占比與光通訊小量推得，其餘為手機鏡頭。光通訊與機器人鏡頭為命題子列。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    write_readme(OUT, VR, PR, DR, bid, sens, revs, nn)
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE]):
        p = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], cwd=ROOT)
        print("→", cmd[0], "結束碼", p.returncode)


def main():
    sj = os.path.join(HERE, "sens.json")
    if "--final" in sys.argv and os.path.exists(sj):
        sens = json.load(open(sj))
        if sens.get("fp") == fingerprint() and "revs" in sens:
            print("沿用 sens.json 快照（輸入指紋相同）"); finalize(sens, sens["revs"]); return
        print("輸入指紋不同，重跑敏感度")
    jobs = [("base", {})]; meta = []
    for row in ROWS:
        if row[0] == "sec": continue
        k, lab, u, lo, b, hi = row[:6]
        for side, v in (("lo", lo), ("hi", hi)):
            if v is None: continue
            if (k, side) in SIDEV: v = SIDEV[(k, side)]
            b_ = b if isinstance(b, (int, float)) else FXD.get(k)
            if isinstance(v, str): raise ValueError(f"{k} {side} 為公式，需在 SIDEV 指定數值")
            if b_ is not None and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v}))
            meta.append((tag, short(lab) + ("（情境 B）" if k.endswith("_B") else "") + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    print("重算案例數", len(jobs))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] / PXN - 1
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), f"{c['tp']/base['tp']-1:+.1%}", c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("php_adj", 0.0, -0.80, 0.80, "FY2027 手機鏡頭年增加減（三情境同動；基準年增 A／B／C 為 15%／6%／−8%；之後年度在此基礎上成長）"),
                                    ("gm_adj", 0.0, -0.15, 0.15, "毛利率加減（全部情境、FY2027 起每年）"),
                                    ("pe_med", FXD["pe_med"], 2.0, 40.0, "同業前瞻 P/E 中位數（Comparable；DCF 不受影響）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint(), revs=revs)
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    finalize(sens, revs)


def write_readme(path, VR, PR, DR, bid, sens, revs, nn):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]
    g = lambda c: V[c].value
    f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"; p1 = lambda x: f"{x*100:.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:10]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.3f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.0f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f0(g(chr(66+i)+str(VR['dcfr'])))} | {f0(g(chr(66+i)+str(VR['cu'])))} | {f0(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    flips = [c for c in sens["cases"] if c["rt"] != g(f"B{VR['rt']}")]
    fl = "；".join(f"{c['drv']}→{c['rt']}" for c in flips[:12]) or "無"
    YS = range(2023, 2033)
    abc = lambda f, fmt="{:.0%}": "／".join(fmt.format(inv(f + "_" + x)) for x in SC)
    eps27 = {s: P[f"G{PR[s]['eps']}"].value for s in SC}
    txt = f"""# physical_ai/gseo — 玉晶光 Genius Electronic Optical（3406.TW）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

臺灣證券交易所上市（台股）。網站與 HTML 不公開本檔目標價。本 README 的數字由 `build_gseo.py` 從重算後的成品讀出產生，不手寫。
**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：未揭露或來源分歧的輸入給區間並標 Assumed／Derived，結論只在證據邊界內成立。

## 先看：多角化、未完成與限制
- **多角化（補充工作單第 5 點）：** 實體 AI 子列（機器人與 Robotaxi 鏡頭，讀線 6）占 FY2026 合併營收 **{p1(g(f"B{VR['pai']}"))}**（公司未揭露任何車用或機器人鏡頭營收），情境 B FY2030 占 **{g(f"B{VR['hum']}")*100:.2f}%**，占估值約同比例（子列利益未揭露，以營收占比代）。手機鏡頭占 FY2027 營收 {p1(g(f"B{VR['its']}"))}，**評等主要由它決定**；其次是光通訊（3M 合作的 EBO、NPO／CPO 元件；情境 B FY2028 占 {p1(g(f"B{VR['ocs']}"))}）。照建整家模型。
- **本版沒有做的部分：** 沒有出貨量與單價拆分（公司不揭露）；產品子列只有 FY2026 起（歷史金額未取得）；沒有逐季模型；光通訊沒有量價模型（公司只給時程，金額未揭露，以營收區間 400–5,000 百萬元處理）。
- **資產負債表：** 2026-09-30（公司第三季合併財務報告）。淨現金 {f0(-inv('nd_v'))} 百萬元＝現金與短期金融資產 {f0(inv('cash_base'))} − 有息借款含租賃 {f0(inv('debt_base'))} ＋ 10 月到位的 3M 私募股款（{inv('pp_sh'):.2f} 百萬股 × {inv('pp_px'):,.1f} 元）。評價日股數 {inv('sh_v'):.2f} 百萬股。非控制權益以帳面值（{inv('mi_bv'):,.1f}）扣除。
- **未取得：** 前三季毛利、營業利益、稅前仍由資料商單季比率 × 單季營收推得（未改用季報）；第 3 季現金流量表；產品別營收金額；客戶別營收；光通訊營收或毛利指引；賣方 FY2026／FY2027 EPS 預估（只取得資料商前瞻 P/E 隱含的 NTM EPS）；2026-11-19 法說後股價跌停的具體原因（媒體只寫「外資翻空、買盤不捧場」）。
- **來源分歧（照實列）：** 10 月營收 21.26 億元（科技新報）與 21.56 億元（優分析）；後者與其自寫的月減 20.41% 及前 10 月累計不合，採前者。前三季營收 19,631（轉述）與單季加總 19,639 差 8。
- **同業倍數：** 3 家（大立光、舜宇、LG Innotek）。舜宇與 LG Innotek 的分母用本專案模型 README 所列情境 B FY2027 EPS（第四批補充第 4 點）；大立光個股模型由另一代理同時建置、未讀取，用資料商 NTM 並換算到 2026-11-20。**Comparable 取用目標時點起 12 個月 EPS**（FY2027 與 FY2028 依日數加權；v0.1 只乘 FY2027，少算約一年）。相對倍數係數 1.00（缺本公司與同業同期歷史倍數）。
- 現價 648 元為 2026-11-20 收盤；11-11 至 11-20 自 995 元跌到 648 元（11-19 法說當日跌停），同期大立光自 5,325 跌到 3,670。資料商前瞻 P/E 頁面（2026-11-24）已在跌後。
- 尚未由未參與製作的代理獨立核對數字。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

**{RD['A11'].value}。**

## 估值（評價日 2026-12-31；目標時點約 12 個月）
| 情境 | DCF（推到 12 個月後） | Comparable（P/E × 目標時點起 12 個月 EPS） | 情境目標價 | 收支關卡（FY2026–FY2030，百萬元） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 元**（DCF {f0(dcf)}、Comparable {f0(cmp_)}），現價 {f0(inv('px'))}（2026-11-20 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")} → 投資建議 **{g(f"B{VR['rec']}")}**。距最近級距邊界 {g(f"B{VR['dist']}"):.1f} 個百分點。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC；情境 B 終值占企業價值 {p1(g(f"B{VR['tvs']}"))}）50%＋Comparable 50%（同業 3 家前瞻 P/E 中位數 {inv('pe_med'):.2f} 倍 × 各情境目標時點起 12 個月 EPS：FY2027 占 {p1(inv('cmp_w27'))}、其餘 FY2028）。淨現金占市值 {p1(g(f"B{VR['ncs']}"))}。
- 現價 ÷ 情境 B FY2026 EPS {g(f"B{VR['pe0']}"):.1f} 倍、÷ FY2027 EPS {g(f"B{VR['pe1']}"):.1f} 倍；現價 ÷ 資料商 NTM 共識 EPS（隱含 {inv('cons_ntm'):.1f} 元）{g(f"B{VR['pec']}"):.1f} 倍；資料商現行前瞻 P/E（換算）{inv('pe_self'):.1f} 倍＝同業中位數的 {g(f"B{VR['pe2']}"):.2f} 倍。
- 收支關卡＝FY2026–FY2030 自由現金流扣稅後業外與股利，不含私募股款。

## 營收與標準損益（情境 B，新台幣百萬元；FY2023–FY2025 實績、FY2026 前三季實績＋第 4 季模型、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 手機鏡頭 | {yr('B','php')} |
| AR／VR 與穿戴 | {yr('B','vr')} |
| 光通訊（命題子列） | {yr('B','oc')} |
| 機器人與 Robotaxi 鏡頭（命題子列） | {yr('B','rbt')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利率 | {yr('B','gm','{:.1%}')} |
| 營業利益 | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 稅後淨利 | {yr('B','ni')} |
| EPS（元） | {yr('B','eps','{:,.2f}')} |
| 資本支出 | {yr('B','cx')} |
| 自由現金流扣業外與股利 | {yr('B','fcfad')} |

FY2027 EPS：情境 A {eps27['A']:.2f}／B {eps27['B']:.2f}／C {eps27['C']:.2f} 元；資料商 NTM 共識 EPS（隱含）{inv('cons_ntm'):.2f} 元（Interested-party）。

## 主要假設（In 頁；Assumed 皆給區間；以下數字由 In 頁讀出）
- FY2026：前三季實績（淨利 2,669 百萬元、EPS 23.68 元為公司自結）＋第 4 季＝10 月營收 {f0(inv('oct_rev'))} 百萬元 × 3 × (1{inv('q4_adj'):+.0%})、毛利率 {p1(inv('gm_q4'))}、營業費用率 {p1(inv('opx_q4'))}。
- 手機鏡頭年增（A／B／C）：FY2027 {abc('php_fy27')}，FY2028 {abc('php_fy28')}，FY2029–30 {abc('php_mid')}，FY2031–32 {abc('php_lt')}。
- 光通訊 FY2027 營收 {abc('oc_fy27', '{:,.0f}')} 百萬元；FY2028 年增 {abc('oc_fy28')}、FY2029–30 {abc('oc_mid')}、FY2031–32 {abc('oc_lt')}。AR／VR 與穿戴 FY2026 占 {p1(inv('mix_vr'))}，FY2027–28 年增 {abc('vr_g27')}、其後 {abc('vr_mid')}。
- 機器人與 Robotaxi 鏡頭＝線 6 相機模組市場（高／基準／低）× 鏡頭占模組價值 {p1(inv('lens_k'))}（12–30%）× 份額 {abc('rshr')} × 匯率 {inv('fx'):.2f}。
- 毛利率 FY2027 {abc('gm_fy27', '{:.1%}')} → FY2032 {abc('gm_lt', '{:.1%}')}；營業費用率 {p1(inv('opx_r'))}；業外每年 {inv('nonop_x'):,.0f} 百萬元；稅率 {p1(inv('tax_w'))}；股利發放率 {p1(inv('payout'))}。
- 資本支出：FY2026 {f0(inv('cx_est'))}、FY2027 {f0(inv('cx_27'))}（公司稱約倍增）、FY2028–29 營收的 {p1(inv('fc_cx'))}、FY2030–32 {p1(inv('fc_cx_lt'))}；折舊＝前一年折舊 ＋（當年資本支出 − 前一年折舊）÷ {inv('da_life'):.0f} 年。營運資金增加 ÷ 營收增量 {p1(inv('fc_wc'))}。
- 折現：rf {inv('rf'):.2%}（逾期，跨模型一致）、β {inv('beta'):.3f}（玉晶光 1.04 與同業中位數 1.22 兩來源 Blume 調整後中位數）、ERP {inv('erp'):.0%}、CRP {inv('crp'):.2%}、g＝MIN(3%, rf)、RONIC＝WACC；稅前負債成本 {inv('kd'):.1%}；WACC 負債只計有息借款與租賃 {f0(inv('debt_w'))} 百萬元。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 手機鏡頭年增（FY2027、FY2028） | 月營收年增率；主要客戶新機上市時程與鏡頭供應商拆解 |
| 光通訊營收（FY2027 起） | 2027 年第 2 季起月營收是否跳升；法說是否揭露占比 |
| 毛利率與營業費用率 | 季度毛利率；2027 年擴產後的折舊 |
| 資本支出（FY2027 約倍增） | 董事會通過的資本預算公告 |
| 淨現金 | 第 3 季與年度財務報告的資產負債表 |
| 同業 P/E | 大立光模型完成後改用同口徑 FY2027 EPS |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 10 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。評等與基準不同的案例（{len(flips)} 案）：{fl}。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 6（共用零組件）：機器人與 Robotaxi 相機模組市場 2027–2032 低／基準／高（計算頁 CAM 列第 89、157、225 列，D–I 欄；下游取數頁未列相機模組）→ 情境 C／B／A，照取。每台用量與每顆單價為線 6 假設，經線 6 市場進子列。
- 與線模型不一致或線模型沒有的：鏡頭占模組價值（線 6 只到模組層，本模型自設 20%，12–30%）；玉晶光份額（線 6 份額頁未列鏡頭廠，自設 0%／2%／5%）；全車相機市場（線 6 計算頁 CAMV）不取，因公司未揭露車用鏡頭營收。線 4 人形出貨已含在線 6 相機市場，不另取。

## 具名儲存格與公式掃描
- 全部 {nn} 個名稱以正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]` 掃描，不合規 0 個（建置時斷言）。
- 全部公式以正則 `:(PL|DCF|Val|In|Hist|Sens|Recon|Thesis)\\$?\\d+\\b` 掃描，違規 0 個；收支關卡三情境公式寫成 `SUM(PL!F<列>:J<列>)`，值等於 PL 頁 FY2026–FY2030 五格相加（建置時斷言）。

## 檔案
- `build_gseo.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`，結尾跑核對程式。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3；不引用任何目標價儲存格）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- v0.1（2026-11-29）：初版；現價 648（2026-11-20 收盤）；加權目標價 586、上檔 -9.6%、估值評等 中立、投資建議 中立。
- {VER}（2026-12-31）：同業法改乘目標時點起 12 個月 EPS（原乘 FY2027，少算約一年）；資產負債表改用 2026-09-30 季報；舜宇每股盈餘改 4.06 人民幣（舜宇模型 v0.2）；相機模組市場改讀線 6 v0.3。加權目標價 {f0(tp)}（v0.1 為 586）、上檔 {pc(up)}、估值評等 {g(f"B{VR['rt']}")}。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    if "--raw" in sys.argv:
        build(sys.argv[sys.argv.index("--raw") + 1]); sys.exit(0)
    main()
