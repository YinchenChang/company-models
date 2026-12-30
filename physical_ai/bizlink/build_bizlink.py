# 貿聯-KY BizLink（3665.TW）個股模型 v0.3 — AI實體應用 Project（線 6 共用零組件：線束；並讀線 4 人形出貨）
# 用法：python3 physical_ai/bizlink/build_bizlink.py → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，並跑核對程式
# 會計年度＝曆年；IFRS（台灣）。金額：新台幣百萬元（NT$M）；股數：百萬股；EPS、股價：新台幣元。
# 四個事業群（公司法說固定揭露的營收分類）：資訊與數據通訊（含 HPC、2026-09-23 併入的 Interplex Datacom）、工業、電器、汽車。
# 結構：README、In、Hist、Q、PL（三情境）、DCF、Val、Recon、Sens、對帳、Risk、Sources。DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
# 本模型適用 docs/plan/高不確定性預估工作原則.md：未揭露或來源分歧的輸入給區間並標 Assumed／Derived。
import sys, os, re, json, subprocess, shutil, hashlib, tempfile, statistics
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.3"
DATE = "20261230"
NAME = f"{DATE}_貿聯個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
NA = "未取得"

# ---------------- 出處 ----------------
SAI = "stockanalysis.com 貿聯損益表（資料商，源自 S&P Global；讀取 2026-11-29）https://stockanalysis.com/quote/tpe/3665/financials/income-statement/"
SAB = "stockanalysis.com 貿聯資產負債表（季；資料截至 2026-09-30）https://stockanalysis.com/quote/tpe/3665/financials/balance-sheet/?p=quarterly"
SAC = "stockanalysis.com 貿聯現金流量表 https://stockanalysis.com/quote/tpe/3665/financials/cash-flow-statement/"
SAS = "stockanalysis.com 貿聯統計頁（2026-09-23 資料：5 年 β 0.62、流通股數 195.08 百萬、前瞻 P/E 26.33）https://stockanalysis.com/quote/tpe/3665/statistics/"
SAO = "stockanalysis.com 貿聯總覽頁（2026-10-22 報價 1,875、前瞻 P/E 18.44、β 0.59）https://stockanalysis.com/quote/tpe/3665/"
UA3 = "優分析 2026-11-13「貿聯 Q3 純益季增 44%」（轉述公司第 3 季財報）https://uanalyze.com.tw/articles/3430559450"
LTN = "自由時報 2026-11-13「貿聯-KY 第三季每股大賺 21.93 元」https://ec.ltn.com.tw/article/breakingnews/5639620"
UAC = "優分析 2026-11-13 法說會整理（應用別占比、HPC 占比）https://uanalyze.com.tw/articles/4195059515"
SDG = "財報狗 2026-11-13 法說會整理 https://statementdog.com/news/18062"
FUG = "富果 2026-11-13 法說會摘要 https://blog.fugle.tw/post/earnings-call-3665-2026-11-13"
MSN = "科技新報 2026-11-16（轉述美系外資報告：第 3 季營業費用、2026–2028 年 EPS 預估、Interplex 10 月營收）https://finance.technews.tw/2026/11/16/morgan-stanley-lowered-its-target-price-for-tradelink-ky-to-nt2500/"
CTB = "旺得富理財網 2026-11-16（元大投顧、富邦投顧預估）https://wantrich.chinatimes.com/news/20261116900230-420101"
CT8 = "旺得富理財網 2026-08-24（第 2 季財報與投顧預估）https://wantrich.chinatimes.com/news/20260824900244-420101"
CT5 = "旺得富理財網 2026-05-12（第 1 季財報）https://wantrich.chinatimes.com/news/20260512900531-420101"
UA25 = "優分析 2026-03-06（2025 全年財報、股利）https://uanalyze.com.tw/articles/4933948523"
OCT = "科技新報 2026-11-05 貿聯 10 月營收（公開資訊觀測站月營收申報）https://finance.technews.tw/2026/11/05/bhi-bizlink-3665-202610-financial-report/"
IPX = "科技新報 2026-06-10 併購 Interplex Datacom https://finance.technews.tw/2026/06/10/interplex-datacom/"
IPC = "工商時報 2026-06-11 併購 Interplex Datacom https://www.ctee.com.tw/news/20260611700227-430502"
IPD = "優分析 2026-09-23 併購交割 https://uanalyze.com.tw/articles/7276755909"
FIN = "聯合新聞網（中央社）2026-07-03 董事會通過海外可轉債與現金增資發行海外存託憑證 https://udn.com/news/story/7240/9605502"
CT7 = "旺得富理財網 2026-07-09（歐系外資估募資稀釋 6–7%）https://wantrich.chinatimes.com/news/20260709900212-420101"
ECB = "鉅亨網 2025-09-15 公告：海外第六次無擔保可轉債定價 https://news.cnyes.com/news/id/6155642"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
RFT = "Trading Economics 台灣 10 年期公債殖利率 2026-11-04 1.98%（與 physical_ai/hiwin 同一取值，跨模型一致；逾期）https://tradingeconomics.com/taiwan/government-bond-yield"
DAM = "Damodaran 國家風險溢酬 2026-01-05 版：台灣 0.78%（與 physical_ai/hiwin 同值）https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html"
SAP = "stockanalysis.com 各同業統計頁（資料商；讀取 2026-11-29；各頁資料日不同）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方）"
SELL = "賣方研究（有承銷與交易利益），經媒體轉述"
L4 = "physical_ai/lines/humanoid/dist/20261226_人形機器人單位經濟_v0.5.xlsx"
L6 = "physical_ai/lines/components/dist/20261116_共用零組件單位經濟_v0.1.xlsx"
L1B = "physical_ai/lines/smart_car/dist/20261116_智慧車單位經濟_v0.1.xlsx"
L3 = "physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx"


def line_ship():
    """讀線 4 人形「下游取數」頁的全球人形出貨（低／基準／高）：SHIP_2026 … SHIP_2032。回傳 {年: (低, 基準, 高, 列號)}。"""
    ws = openpyxl.load_workbook(os.path.join(ROOT, L4), data_only=True)["下游取數"]
    out = {}
    for r in range(1, ws.max_row + 1):
        m = re.fullmatch(r"SHIP_(20\d\d)", str(ws.cell(r, 1).value or ""))
        if m and 2026 <= int(m.group(1)) <= 2032:
            out[int(m.group(1))] = (float(ws.cell(r, 3).value), float(ws.cell(r, 4).value), float(ws.cell(r, 5).value), r)
    assert len(out) == 7, out
    return out


SHIP = line_ship()

ROWS = []
def sec(t): ROWS.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""):
    assert not re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", k) and not re.match(r"[RrCc][0-9]", k), k
    ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc if (inc or tag != "Interested-party") else CO), __file__))

sec("A. 市場資料與日期")
inp("px", "股價（2026-11-20 收盤）", "元", None, 1300.0, None, "Verified", YCL + "：3665.TW 2026-11-20 收盤 1,300.0", "同檔 11-09 1,420、11-13 1,520、11-19 1,440；資料商 2026-09-24 報價 2,335、10-22 報價 1,875（只作背景）")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("fx", "美元兌新台幣（Interplex、海外可轉債、人形線束換算；每週換價）", "元／美元", 31.0, 33.026299, 34.5, "Verified", YCL + "：TWD=X 2026-11-20 33.026299", "預測期固定；低／高為 Assumed 區間")

sec("B. FY2026 錨點（前三季實績＋第 4 季模型）")
inp("oct_rev", "2026 年 10 月合併營收", "NT$M", None, 11846.0, None, "Verified", OCT + "：118.46 億元（月增 26.9%、年增 80.0%）；前 10 月 838.11 億元", "10 月為 Interplex Datacom 第一個完整併表月（貢獻約 21.5 億元）")
inp("q4_adj", "12 月營收相對 10、11 月平均的偏離", "%", -0.15, 0.0, 0.15, "Assumed", "基準＝10、11 月實績平均（" + OCT + "；11 月見 J 節）", "區間 ±15%")
inp("gm_q4", "第 4 季毛利率", "%", 0.31, 0.325, 0.335, "Assumed", "第 3 季 32.53%（" + UA3 + "）；Interplex 毛利率高於集團平均（" + MSN + "；Interested-party）", "併購價格分攤的攤銷金額未揭露（公司稱會計作業完成後說明）")
inp("opx_q4", "第 4 季營業費用率", "%", 0.115, 0.125, 0.135, "Assumed", "第 3 季營業費用 33.49 億元 ÷ 營收 278.75 億元＝12.0%（" + MSN + "）；自由時報稱 11.75%（" + LTN + "）", "基準略高於第 3 季：含 Interplex 全季費用與攤銷（未揭露）")
inp("da_est", "FY2026 折舊與攤銷", "NT$M", 2800.0, 3000.0, 3300.0, "Assumed", "FY2025 2,554（" + SAC + "；公司年報）；截至 2026-06 近四季 2,714；加 Interplex 一季", "前三季實績 2,284.7（2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）現金流量表），第 4 季為推估")
inp("cx_est", "FY2026 資本支出", "NT$M", 3800.0, 4300.0, 5000.0, "Assumed", "FY2025 3,517、截至 2026-06 近四季 3,775（" + SAC + "）；加 Interplex 一季", "前三季實績 2,861.1（含無形資產 104.3、預付設備款 120.8；2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）現金流量表）；公司未給金額指引（未找到）")
inp("ipx_oct", "Interplex Datacom 2026 年 10 月營收（公司法說一次性揭露）", "US$M", None, 67.0, None, "Interested-party", SDG + "：10 月約 6,700 萬美元，公司稱只揭露這一次；" + MSN + "：占 10 月營收 18%", "併購公告時揭露截至 2026-03-31 一年營收 3.92 億美元（" + IPX + "），10 月年化約為其 2 倍", CO)
inp("ipx_est", "Interplex Datacom FY2026 併入營收（9-23 起：7 天＋第 4 季）", "US$M", None, "=ipx_oct*(3+7/30)", None, "Derived", "＝10 月營收 ×（3 個月＋7÷30）", "假設 11、12 月與 10 月相同")
inp("mix_ind", "FY2026 工業事業群占合併營收", "%", 0.29, 0.31, 0.33, "Derived", "第 3 季占 31%（" + UAC + "；公司簡報取整數）", "全年占比未找到；以第 3 季占比代，區間 ±2pt（Assumed）")
inp("mix_app", "FY2026 電器事業群占合併營收", "%", 0.10, 0.11, 0.12, "Derived", "第 3 季占 12%（" + UAC + "）；第 4 季併入 Interplex 後占比下降", "全年占比未找到；區間 ±1pt（Assumed）")
inp("mix_auto", "FY2026 汽車事業群占合併營收", "%", 0.075, 0.08, 0.09, "Derived", "第 3 季占 8%（歷史新低；" + LTN + "）；由季增率回推第 1、2 季約 9.5%、10.1%（Derived）", "全年占比未找到；資訊與數據通訊＝其餘")

sec("C. 命題模組一：資訊與數據通訊（HPC 電力與資料連接；Interplex Datacom 為子列）")
FAM = {
    "itg_fy27": ("資訊與數據通訊既有業務（不含 Interplex）營收年增 FY2027", "%/年", (0.25, 0.70),
                 {"A": (0.70, "樂觀：前三季 HPC 年增 77%（電力連接 +97%、資料連接 +49%）延續到 FY2027（" + SDG + "）；賣方 FY2027 EPS 預估 132.6–138.6 元需要接近此成長（" + CTB + "；" + MSN + "）"),
                  "B": (0.45, "基準：第 3 季 HPC 季增 30%（" + UAC + "），以第 4 季水準年化即比 FY2026 高約一成多，再加 FY2027 成長；公司 12 月稱 2027 年 HPC 仍高成長、但基期高，難再有今年近倍增的幅度（MoneyDJ 2026-12-21，Interested-party）。10–11 月扣掉 Interplex 後與第 3 季大致持平，是反向證據"),
                  "C": (0.15, "保守：只有第 4 季水準年化的基期效果，雲端業者資本支出放緩或高壓直流（HVDC）導入延後")}),
    "itg_fy28": ("資訊與數據通訊既有業務營收年增 FY2028", "%/年", (0.05, 0.30),
                 {"A": (0.30, "樂觀：HVDC 與光通訊產品放量（賣方 FY2028 EPS 169.5 元，" + MSN + "）"), "B": (0.20, "基準"), "C": (0.0, "保守：循環停滯")}),
    "itg_mid": ("資訊與數據通訊（含 Interplex）營收年增 FY2029–FY2030", "%/年", (0.03, 0.15), {"A": (0.15, ""), "B": (0.10, ""), "C": (0.03, "")}),
    "itg_lt": ("資訊與數據通訊（含 Interplex）營收年增 FY2031–FY2032", "%/年", (0.03, 0.08), {"A": (0.08, ""), "B": (0.06, ""), "C": (0.03, "")}),
    "ipx_rev": ("Interplex Datacom FY2027 營收（FY2028 與既有業務同增率）", "US$M", (600.0, 1000.0),
                {"A": (1000.0, "樂觀：10 月月營收再成長約兩成後全年化"), "B": (804.0, "基準＝10 月 6,700 萬美元 × 12（" + SDG + "）；公司併購時估全年約 124 億元（3.92 億美元，" + IPC + "）已被 10 月實績超過"),
                 "C": (650.0, "保守：10 月含遞延出貨，回到約 5,400 萬美元／月")}),
}
for f, (lab, u, rng, d) in FAM.items():
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", u, rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note or "A／C 以 B 上下設定", "區間見情境 A／B／C 三列" if s == "B" else "")
inp("itg_adj", "資訊與數據通訊既有業務 FY2027 年增加減（全部情境；Sens 與反解用，基準 0）", "pt", -0.20, 0.0, 0.20, "Assumed", "Sens：±20pt（三情境同向移動）", "反解用：求現價隱含的 FY2027 成長")

sec("D. 其他事業群（成長路徑；人形線束為工業之下的命題子列）")
FAM2 = {
    "indg_fy27": ("工業事業群既有業務營收年增 FY2027", "%/年", (0.0, 0.25),
                  {"A": (0.25, "樂觀：第 3 季工業年增 30%、半導體設備年增 70% 延續（" + LTN + "）"), "B": (0.15, "基準：前三季半導體設備 +48%、工廠自動化 +18%、醫療 +7%、能源 +30%（" + FUG + "）"), "C": (0.0, "保守：半導體設備循環回落")}),
    "indg_fy28": ("工業事業群既有業務營收年增 FY2028", "%/年", (0.0, 0.12), {"A": (0.12, ""), "B": (0.08, ""), "C": (0.0, "")}),
    "autg_fy27": ("汽車事業群營收年增 FY2027", "%/年", (-0.03, 0.15),
                  {"A": (0.15, "樂觀：前三季電動車 +21%（" + FUG + "）"), "B": (0.08, "基準：第 3 季汽車年增 11%、季減 5%（" + LTN + "）"), "C": (-0.03, "保守：電動車需求轉弱、客戶集中")}),
    "autg_fy28": ("汽車事業群營收年增 FY2028", "%/年", (0.0, 0.10), {"A": (0.10, ""), "B": (0.06, ""), "C": (0.0, "")}),
    "appg": ("電器事業群營收年增 FY2027–FY2028", "%/年", (-0.08, 0.10),
             {"A": (0.10, "樂觀"), "B": (0.04, "基準：第 3 季年增 66%、季增 21%（" + LTN + "）為連續六季下滑後的回補，不外推"), "C": (-0.08, "保守：消費信心轉弱，回到先前下滑趨勢")}),
    "nitg_mid": ("工業、電器、汽車營收年增 FY2029–FY2030", "%/年", (0.02, 0.08), {"A": (0.08, ""), "B": (0.05, ""), "C": (0.02, "")}),
    "nitg_lt": ("工業、電器、汽車營收年增 FY2031–FY2032", "%/年", (0.02, 0.05), {"A": (0.05, ""), "B": (0.04, ""), "C": (0.02, "")}),
    "hshr": ("貿聯在全球人形機器人線束的份額（命題子列）", "%", (0.0, 0.10),
             {"A": (0.08, "樂觀：打入美系人形機器人供應鏈（無公開訂單，純假設）"), "B": (0.03, "基準：未取得——公司未揭露人形機器人營收、客戶或份額（法說摘要未提及機器人）"), "C": (0.0, "保守：無營收")}),
}
for f, (lab, u, rng, d) in FAM2.items():
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", u, rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note or "A／C 以 B 上下設定", "區間見情境 A／B／C 三列" if s == "B" else "")
for y in range(2027, 2033):
    lo_, b_, hi_, r_ = SHIP[y]
    for s, v, c in (("A", hi_, "E"), ("B", b_, "D"), ("C", lo_, "C")):
        inp(f"hum_fy{y % 100}_{s}", f"情境 {s}：全球人形機器人出貨 {y}（線 4；{'高' if s == 'A' else '基準' if s == 'B' else '低'}）", "台", None, v, None, "Derived",
            f"{L4} 下游取數!{c}{r_}（SHIP_{y}；全球、含小型機）", "線模型情境：A＝高、B＝基準、C＝低；照取，不另設區間")
inp("hval", "人形機器人每台「線束與其他電子」價值（全尺寸；預測期不變）", "US$", 400.0, 800.0, 1500.0, "Assumed", f"{L4} 輸入!E29:G29（低 400／基準 800／高 1,500；線模型標 Assumed；未列入下游取數頁）",
    "含線束以外的其他電子，且全尺寸口徑套用到含小型機的全球出貨，偏高；不隨學習曲線下降（偏高）。線 6 下游取數未列線束")

sec("E. 損益結構")
for f, lab, rng, d in (("gm_fy27", "FY2027 毛利率", (0.295, 0.325), {"A": (0.325, "樂觀：維持第 3 季 32.53%（電力連接占 HPC 65–70%、毛利較高，" + MSN + "）"), "B": (0.315, "基準：FY2025 31.73%、前三季 30.86%、第 3 季 32.53%（" + UA3 + "）"), "C": (0.295, "保守：新舊平台轉換稼動下降（第 1 季毛利率連兩季下滑，" + CT5 + "）、原物料漲價")}),
                       ("gm_lt", "FY2032 毛利率（FY2027 起線性過渡）", (0.27, 0.315), {"A": (0.315, "樂觀"), "B": (0.30, "基準：競爭與產品世代交替使毛利率回到 FY2025–前三季區間下緣"), "C": (0.27, "保守：回到 FY2024 28.2% 以下")})):
    for s in SC:
        v, note = d[s]
        inp(f"{f}_{s}", f"情境 {s}：{lab}", "%", rng[0] if s == "B" else None, v, rng[1] if s == "B" else None, "Assumed", note, "區間見情境 A／B／C 三列" if s == "B" else "")
inp("gm_adj", "毛利率加減（全部情境、FY2027 起；Sens 與反解用，基準 0）", "pt", -0.02, 0.0, 0.02, "Assumed", "Sens：±2pt", "")
inp("opx_r", "營業費用率（FY2027 起）", "%", 0.11, 0.12, 0.135, "Assumed", "第 3 季 12.0%（歷史低點，" + MSN + "）；前三季 13.0%（Derived：毛利率 30.86% − 營業利益率 17.83%）；FY2025 14.2%", "Interplex 攤銷未揭露；高值＝回到前三季水準")
inp("nonop_x", "業外收支淨額（FY2027 起，每年；利息為主）", "NT$M", -1300.0, -700.0, -300.0, "Assumed", "FY2025 −592（含匯兌損失 −400）、FY2024 −248、FY2023 −795（" + SAI + "）", "併購後淨負債上升；兩檔海外可轉債票面利率 0%（2025 年發行者到期殖利率 2%、2026 年發行者到期照面額贖回）")
inp("tax_w", "有效稅率（FY2026 第 4 季起）", "%", 0.22, 0.235, 0.26, "Derived", "FY2025 24.1%、截至 2026-06 近四季 23.1%（" + SAI + "）", "FY2024 30.5%、FY2023 32.9%；2026 前三季 23.3%（2,902.3 ÷ 12,450.7）")
inp("payout", "現金股利發放率", "%", None, "=h_dps_25/h_eps_25", None, "Derived", "FY2025 每股 15 元 ÷ EPS 46.57 元（" + UA25 + "）", "FY2027 起股利＝前一年淨利 × 發放率")

sec("F. 現金流")
inp("fc_da", "折舊與攤銷 ÷ 營收（FY2027 起）", "%", 0.028, 0.033, 0.04, "Derived", "FY2025 2,554 ÷ 71,247＝3.6%；FY2024 4.0%（" + SAC + "）", "營收放大後比率下降；Interplex 無形資產攤銷未揭露")
inp("fc_cx", "資本支出 ÷ 營收（FY2027–FY2029）", "%", 0.035, 0.045, 0.055, "Derived", "FY2025 3,517 ÷ 71,247＝4.9%；FY2024 6.0%；FY2023 5.8%（" + SAC + "）", "擴產期")
inp("fc_cx_lt", "資本支出 ÷ 營收（FY2030–FY2032）", "%", 0.03, 0.038, 0.045, "Assumed", "約為折舊率 ×（1＋5g）", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.19, 0.26, 0.29, "Derived", "（應收＋存貨 − 應付）÷ 營收：2025 年底 26.2%、2024 年底 28.6%（" + SAB + "）", "低＝FY2025 增量比 18.8%（Derived）")
inp("acq_usd", "Interplex Datacom 併購現金對價（2026-09-23 交割）", "US$M", None, 850.0, None, "Verified", IPD + "：現金對價 8.5 億美元；" + IPX, "資金來源：自有現金與花旗承諾融資")
inp("earn_v", "併購或有對價公允價值（2026-09-30；Interplex 1,611.6＋PAS 173.3＋新富生 316.2）", "NT$M", None, "=1611.63+173.333+316.188", None, "Verified", "2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）附註六（三十五）", "已是公司估計的公允價值；前版只用 Interplex 的上限 5,000 萬美元（" + IPX + "）")
inp("earn_k", "或有對價計入淨負債的比例", "x", 0.5, 1.0, None, "Assumed", "帳上公允價值已反映達成機率，基準全額計入", "低＝條件只達成一半")

sec("G. 估值輸入（評價日 2026-12-31；資產負債表為 2026-09-30 實績，已含併購與募資）")
inp("cash_base", "現金與短期投資（2026-09-30）", "NT$M", None, 16513.0, None, "Verified", SAB + "：現金 16,513，無短期投資", "v0.1 用 2026-06-30 加推算")
inp("debt_base", "有息負債含租賃（2026-09-30；可轉債用當期累加本金與面額）", "NT$M", None, "=4080.149+747.642+2834.012+34.05+1749.711+cb_amt+500*31.85", None, "Derived", "2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）：短期借款 4,080.1＋一年內到期 747.6＋長期借款 2,834.0（加回政府補助借款未攤銷利息 34.1）＋租賃 1,749.7；應付公司債改為 2025 年海外可轉債累加本金＋2026 年海外可轉債面額 5 億美元 × 期末匯率 31.85", "帳面應付公司債 21,493.6 含未攤銷折價，不是要還的錢；期末匯率 31.85＝到期贖回本金 26,479.5 ÷ 831.38 百萬美元")
inp("sh_base", "流通股數（2026-09-30）", "百萬股", None, 199.58, None, "Verified", SAB + "：199.58", "已含 2026 年第 3 季發行的海外存託憑證；v0.1 推算 200.33")
inp("cb_amt", "2025 年海外可轉債當前累加本金（3 億美元 × 1.01^(2×373÷365) × 期末匯率 31.85）", "NT$M", None, "=300*1.01^(2*373/365)*31.85", None, "Derived", ECB + "：3 億美元、票面 0%、5 年期、第 3 年可賣回（106.15%）；2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）附註六（十六）：到期贖回價 110.46%（年 2%、半年複利）", "已含在 debt_base；2026 年海外可轉債 5 億美元、轉換價 3,249.07 元、到期贖回 100%（同附註）")
inp("cb_sh", "2025 年海外可轉債全數轉換的新股", "百萬股", None, "=300*30.287/1423.5", None, "Derived", "面額 3 億美元 × 固定匯率 30.287 ÷ 轉換價 1,423.5 元（公告稱稀釋約 3.17%）", "")
inp("cb_conv", "2025 年海外可轉債是否視為轉換（0＝否、1＝是）", "x", None, 0.0, 1.0, "Assumed", "DCF 標準規格 3a：股價達轉換價 3 倍以上才視為轉換；現價低於轉換價 1,423.5 元，基準視為負債；高案＝全數轉換", "2026 年海外可轉債轉換價 3,249.07 元，遠高於現價與目標價，一律視為負債")
inp("nd_v", "淨負債與其他調整（2026-09-30）", "NT$M", None, "=debt_base-cash_base+earn_v*earn_k+pen_v-cb_conv*cb_amt+mi_v-inv_v", None, "Derived",
    "＝第 3 季底有息負債 − 現金 ＋ 或有對價 × 計入比例 ＋ 淨確定福利負債 − 視為轉換的可轉債 ＋ 非控制權益 − 長期投資", "")
inp("debt_w", "WACC 權重用有息負債（2026-09-30）", "NT$M", None, "=debt_base-cb_conv*cb_amt", None, "Derived", "第 3 季底有息負債 − 視為轉換的可轉債", "")
inp("sh_v", "評價日股數（稀釋）", "百萬股", None, "=sh_base+cb_conv*cb_sh+opt_n*MAX(0,1-opt_k/px)", None, "Derived", "＝第 3 季底流通股數 ＋ 視為轉換的可轉債股數 ＋ 員工認股權（庫藏股票法）", "")
inp("stub_frac", "Stub 期（2026-09-30 → 評價日 2026-12-31）占 FY2026 比例", "年", None, "=(DATE(2026,12,31)-DATE(2026,9,30))/365", None, "Derived", "評價日與最近一期資產負債表日的日數差 ÷ 365", "Stub FCFF＝FY2026 FCFF × 本值")
inp("rf", "無風險利率（台灣 10 年期公債）", "%", None, 0.0198, None, "Verified", RFT, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "國家風險溢酬（台灣）", "%", None, 0.0078, None, "Verified", DAM, "")
PBETA = [1.28, 1.14, 1.20, 0.25, 0.53, 1.50]
inp("beta", "β（兩來源 Blume 調整後中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*0.62+0.33,0.67*MEDIAN(1.28,1.14,1.2,0.25,0.53,1.5)+0.33)", "=E{r}+0.3", "Derived",
    SAS + "：貿聯 5 年 β 0.62；" + SAP + "：同業 6 家 5 年 β（Amphenol 1.28、TE 1.14、立訊 1.20、嘉澤 0.25、信邦 0.53、台達電 1.50）中位數 1.17", "Blume 0.67β＋0.33；敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本", "%", 0.025, 0.034, 0.05, "Derived", "FY2025 利息費用 494 ÷ 平均有息負債 14,442＝3.4%（" + SAI + "；" + SAB + "）", "新增併購融資利率未找到")
inp("g_cap", "永續成長率上限", "%", None, 0.03, None, "Assumed", "DCF 標準規格：3%，且不超過無風險利率 → g＝MIN(g_cap, rf)＋g_adj", "")
inp("g_adj", "永續成長率加減（只用於 Sens）", "pt", -0.01, 0.0, None, "Assumed", "Sens 低：−1pt；高＝上限（與基準同，不另列）", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "基準為 0，只供敏感度使用", "")
inp("dps_tgt", "評價日到目標時點之每股股利（FY2026 盈餘，2027 年發放）", "元", None, "=payout*PL!F§EPSB§", None, "Derived", "發放率 × 情境 B FY2026 EPS", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, 1.0, None, "Derived", "2026-12-31 → 2027-12-31", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業前瞻 P/E × FY2028 EPS）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺貿聯對同業 10 年前瞻 P/E 比值歷史）", "第 10 節第 18、47 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("H. 同業前瞻 P/E（資料商統計頁；physical_ai/ 內沒有這些同業的個股模型，分母為資料商彙整的未來 12 個月共識 EPS；股價換到同一收盤日）")
def _live(sym, anchor):
    """最新收盤（建置時由 tools/physical_px/build_with_px.py 提供合併收盤檔）；沒有時用錨點。只用於區間端點與反解表的基準欄。"""
    f = os.environ.get("WEEKLY_PX_FILE")
    if f and os.path.exists(f):
        import csv as _csv
        for r_ in _csv.DictReader(open(f, encoding="utf-8")):
            if r_["symbol"] == sym: return float(r_["close"])
    return anchor

# 同業前瞻 P/E：資料商頁面的前瞻 P/E × 最新收盤 ÷ 頁面收盤（分母 EPS 停在頁面日）。寫在公式裡的收盤是錨點，建置時由 px_inputs.json 換成最新收盤
PEERS = [("pe_aph", "Amphenol APH（連接器、資料中心互連）", "22.60*78.620003/79.33", "Derived", "2026-12-04 頁面 22.60（收盤 79.33 美元）× 最新收盤 ÷ 79.33"),
         ("pe_tel", "TE Connectivity TEL（連接器、車用）", "16.01*214.399994/217.82", "Derived", "2026-11-27 頁面 16.01（收盤 217.82 美元）× 最新收盤 ÷ 217.82"),
         ("pe_lux", "立訊精密 002475.SZ（連接器、線束）", "13.30*45.700001/44.67", "Derived", "2026-10-16 頁面 13.30（報價 44.67 元人民幣）× 最新收盤 ÷ 44.67；分母為第 3 季財報前的共識"),
         ("pe_lotes", "嘉澤 3533.TW（連接器）", "18.27*1770/1640", "Derived", "2026-12-04 頁面 18.27（收盤 1,640 元）× 最新收盤 ÷ 1,640"),
         ("pe_sinbon", "信邦 3023.TW（線束、連接線組；只列不計）", "16.93", "Interested-party", "2026-10-22 頁面 16.93（報價 298 元）；收盤檔沒有這一檔，無法換到同一天，v0.2 起不進中位數"),
         ("pe_delta", "台達電 2308.TW（資料中心電源）", "900/59.9605", "Derived", "最新收盤 ÷ 未來 12 個月共識 EPS 59.96 元（Yahoo Finance 2026-11-17：2026 年 37.67、2027 年 60.46，按時間加權）；v0.1 用 9 月頁面 31.74 倍（報價 1,620 元），之後股價跌約四成")]
_ANC = dict(pe_aph=("APH", 78.620003, 22.60 / 79.33), pe_tel=("TEL", 214.399994, 16.01 / 217.82), pe_lux=("002475.SZ", 45.700001, 13.30 / 44.67), pe_lotes=("3533.TW", 1770.0, 18.27 / 1640), pe_delta=("2308.TW", 900.0, 1 / 59.9605))
PEV = {k: _live(sy, a) * m for k, (sy, a, m) in _ANC.items()}
for k, lab, f, tag, src in PEERS:
    inp(k, f"前瞻 P/E：{lab}", "x", None, "=" + f, None, tag, SAP + "：" + src, "股權口徑 P/E；美股為美國 GAAP 調整後 EPS 共識、台股與陸股為 IFRS／中國準則 EPS 共識，口徑未逐一查核", DV)
inp("pe_med", "同業前瞻 P/E 中位數（5 家；進 Comparable）", "x", "=pe_lux", "=MEDIAN(pe_aph,pe_tel,pe_lux,pe_lotes,pe_delta)", "=pe_aph", "Derived",
    "5 家中位數，股價同一收盤日；少於約 8 家不做迴歸", "低＝立訊；高＝Amphenol（全球連接器龍頭，資料中心比重高）。分母 EPS 停在各家頁面日（10 月 16 日至 12 月 4 日）")
inp("pe_self", "貿聯現行前瞻 P/E（換算至現價）", "x", None, "=18.44*px/1875", None, "Derived", SAO + "：2026-10-22 頁面值 18.44 × 最新收盤 ÷ 當時報價 1,875（分母 EPS 不變；為第 3 季財報前的共識）", "只作對照，不進模型", DV)
inp("cons_e26", "賣方 FY2026 EPS 預估平均（三家）", "元", None, "=AVERAGE(75.18,77.15,76.4)", None, "Interested-party", CTB + "：元大 75.18、富邦 77.15；" + MSN + "：76.4", "只作對照，不進模型", SELL)
inp("cons_e27", "賣方 FY2027 EPS 預估平均（三家）", "元", None, "=AVERAGE(132.56,133.76,138.6)", None, "Interested-party", CTB + "：元大 132.56、富邦 133.76；" + MSN + "：138.6", "只作對照，不進模型；第 3 季財報後（2026-11-16）", SELL)

sec("J. v0.2 補充：11 月營收與第 3 季底資產負債表")
inp("nov_rev", "2026 年 11 月合併營收", "NT$M", None, 11043.0, None, "Verified", "貿聯 2026 年 11 月營收（月減 6.78%、年增 68.88%、1–11 月 948.54 億元；公司 2026-12-04 公告）https://www.aiposthub.com/bizlink-3665-nov-2026-revenue-110-4b-20261208/", "")
inp("mi_v", "非控制權益（2026-09-30 帳面）", "NT$M", None, 187.64, None, "Verified", "同資產負債表頁：187.64", "v0.1 未扣")
inp("inv_v", "長期投資（2026-09-30 帳面）", "NT$M", None, 1399.0, None, "Verified", "同資產負債表頁：1,399", "v0.1 未計入；以帳面計")

sec("K. 第 3 季財務報告補列的評價調整")
inp('pen_v', '淨確定福利負債（非流動；2026-09-30）', 'NT$M', None, 748.637, None, 'Verified', '2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）資產負債表：748.637', 'DCF 標準規格：退休金缺口視為類債務，帳面全額扣除')
inp('opt_n', '流通在外員工認股權（2026-09-30）', '百萬股', None, 1.44, None, 'Verified', '2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）附註六（二十）：1,440 千單位', '2026-11-13 核准的新認股權 1,500 千單位尚未發行，未計')
inp('opt_k', '員工認股權加權平均履約價', '元', None, 589.9, None, 'Verified', '2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）附註六（二十）：589.90 元', '庫藏股票法：稀釋股數＝單位數 ×(1 − 履約價 ÷ 現價)')

FAMS = list(FAM.items()) + list(FAM2.items())
FAM_LIST = [(f, v[0]) for f, v in FAMS] + [(f"hum_fy{y % 100}", f"全球人形機器人出貨 {y}（線 4）") for y in range(2027, 2033)] + [("gm_fy27", "FY2027 毛利率"), ("gm_lt", "FY2032 毛利率")]


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref):
        assert not re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", name) and not re.match(r"[RrCc][0-9]", name), name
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
            c.number_format = "#,##0" if f.startswith(("hum_", "ipx_")) else "0.0%"
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); KR[f + "_scn"] = r; r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}").number_format = "0%"
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 60; IN.column_dimensions["H"].width = 60; IN.column_dimensions["I"].width = 50

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（新台幣百萬元，IFRS；EPS 與每股股利為元）。年度數字取自資料商轉錄的年報，營收、毛利率、營業利益、淨利、EPS 與媒體轉述的公司財報核對一致；公式只引用本頁（定義名稱 h_*）；未取得者標「未取得」"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "2026 前三季", "標記", "來源"])
    HR = [("h_rev", "營收", 51052, 54080, 71247, 72020, "Verified", SAI + "；前三季：" + UA3 + "（720.20 億元）"),
          ("h_gp", "毛利", 12587, 15253, 22605, "=E3*0.3086", "Verified", SAI + "；前三季＝營收 × 毛利率 30.86%（" + UA3 + "；金額為 Derived）"),
          ("h_opex", "營業費用", 8350, 8687, 10147, "=E4-E6", "Verified", SAI + "；前三季＝毛利 − 營業利益（Derived）"),
          ("h_op", "營業利益", 4237, 6566, 12458, 12838, "Verified", SAI + "；前三季：" + UA3 + "（128.38 億元、營業利益率 17.83%）"),
          ("h_pbt", "稅前利益", 3442, 6318, 11866, 12450.73, "Verified", SAI + "；前三季：2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）"),
          ("h_tax", "所得稅", 1132, 1928, 2861, 2902.289, "Verified", SAI + "；前三季：2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）"),
          ("h_ni", "稅後淨利（歸屬母公司）", 2317, 4396, 9005, 9549, "Verified", SAI + "；前三季：" + UA3 + "（95.49 億元）"),
          ("h_eps", "基本 EPS（元）", 14.23, 25.16, 46.57, 48.77, "Verified", SAI + "；" + UA25 + "；前三季：" + UA3),
          ("h_sh", "加權平均股數（百萬股；＝淨利 ÷ 基本 EPS）", "=B9/B10", "=C9/C10", "=D9/D10", "=E9/E10", "Derived", "淨利 ÷ 基本 EPS"),
          ("h_da", "折舊與攤銷（現金流量表）", 2010, 2149, 2554.199, 2284.742, "Verified", SAC + "；FY2025：2025 年度合併財務報告（公開資訊觀測站，114Q4）現金流量表（折舊 2,050.8＋攤銷 503.4）；前三季：2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）現金流量表"),
          ("h_cx", "資本支出", 2942, 3265, 3517, 2861.086, "Verified", SAC + "；前三季：2026 年第 3 季合併財務報告（公開資訊觀測站，115Q3）現金流量表（不動產廠房設備 2,635.954＋無形資產 104.326＋預付設備款 120.806）"),
          ("h_divp", "發放現金股利", 1564, 1470, 2278, "=15*195.08", "Verified", SAC + "；2026 年發放＝FY2025 每股 15 元 × 195.08 百萬股（Derived）"),
          ("h_dps", "每股現金股利（元；所屬年度）", 8.912, 12, 15, NA, "Verified", SAI + "；" + UA25),
          ("h_ar", "應收帳款（年底）", NA, 10473, 14302, NA, "Verified", SAB),
          ("h_inv", "存貨（年底）", NA, 11232, 13824, NA, "Verified", SAB),
          ("h_ap", "應付帳款（年底）", NA, 6239, 9429, NA, "Verified", SAB)]
    for i, (k, lab, a, b, c, d, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c, d)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 6, tag); H.cell(i, 7, src)
        for j, sfx in enumerate(("23", "24", "25", "9m")): dn(f"{k}_{sfx}", f"Hist!${'BCDE'[j]}${i}")
    i = 3 + len(HR)
    H.cell(i, 1, "營運資金 ÷ 營收（應收＋存貨 − 應付；Derived）"); H.cell(i, 3, "=(h_ar_24+h_inv_24-h_ap_24)/h_rev_24"); H.cell(i, 4, "=(h_ar_25+h_inv_25-h_ap_25)/h_rev_25")
    H.cell(i + 1, 1, "檢查：毛利 − 營業費用 − 營業利益（年度；應為 0）")
    for j in range(3): H.cell(i + 1, 2 + j, f"={'BCD'[j]}4-{'BCD'[j]}5-{'BCD'[j]}6")
    H.cell(i + 2, 1, "註：非控制權益損益極小（FY2025 0.13 百萬元），模型不另列。第 3 季營業利益兩種說法：57.20 億元（營業利益率 20.52%；優分析、美系外資）與 57.93 億元（20.78%；自由時報、財報狗），本頁前三季採前者所屬的 128.38 億元")
    H.column_dimensions["A"].width = 46

    # ---------------- Q ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 季度損益與應用別占比（新台幣百萬元，IFRS）。公司法說固定揭露四個事業群（資訊與數據通訊、工業、電器、汽車）的占比與增減率；占比為整數百分比"
    hdr(Q, 2, ["項目", "Q4'25", "Q1'26", "Q2'26", "Q3'26", "標記", "來源", "來源誘因"])
    qrows = [("合併營收", 19779, "=44145-23281", 23281, 27875, "Verified", UA25 + "；" + CT8 + "（上半年 441.45 億元）；" + UA3),
             ("毛利率", 0.3193, NA, 0.3073, 0.3253, "Verified", UA25 + "；" + CT8 + "；" + UA3),
             ("營業利益", 3633, "=12838-4010-5720", 4010, 5720, "Verified", UA25 + "；第 2 季 40.1 億元（法說摘要）；第 3 季 57.20 億元（" + UA3 + "）；第 1 季＝前三季 − 第 2、3 季（Derived）"),
             ("營業利益率", "=B5/B3", "=C5/C3", "=D5/D3", "=E5/E3", "Derived", "營業利益 ÷ 營收"),
             ("稅後淨利（歸屬母公司）", 2740, 2274, 2982, 4293, "Verified", UA25 + "；" + CT5 + "；" + CT8 + "；" + UA3),
             ("基本 EPS（元）", 14.05, 11.66, 15.28, 21.93, "Verified", "同上；第 3 季取自公司 2026 年第 3 季合併財務報告（基本 21.93、稀釋 21.64 元）"),
             ("資訊與數據通訊占營收", NA, NA, NA, 0.48, "Interested-party", UAC + "（公司簡報；四項合計 99%，餘為進位差）"),
             ("其中 HPC 占營收", 0.45, NA, 0.42, 0.46, "Interested-party", UA25 + "（突破 45%）；" + UAC),
             ("工業占營收", NA, NA, NA, 0.31, "Interested-party", UAC),
             ("電器占營收", NA, NA, NA, 0.12, "Interested-party", UAC),
             ("汽車占營收", NA, NA, NA, 0.08, "Interested-party", LTN + "；" + UAC),
             ("檢查：四事業群占比合計 − 1（進位差，應 < 0.02）", NA, NA, NA, "=E9+E11+E12+E13-1", "Derived", "公司簡報占比取整數"),
             ("汽車營收（占比 × 營收；Derived）", NA, NA, NA, "=E13*E3", "Derived", "第 3 季季減 5%、年增 11%（" + LTN + "）"),
             ("HPC 營收年增", 1.99, 1.25, 0.67, 0.61, "Interested-party", UA25 + "；" + CT5 + "；" + CT8 + "；" + UAC),
             ("汽車營收年增", 0.04, 0.16, 0.12, 0.11, "Interested-party", "同上；" + LTN)]
    for i, (lab, a, b, c, d, tag, src) in enumerate(qrows, 3):
        Q.cell(i, 1, lab)
        for j, v in enumerate((a, b, c, d)):
            cc = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
            if isinstance(v, str) or lab.startswith(("合併營收", "營業利益", "稅後淨利", "汽車營收（")) and "率" not in lab: cc.number_format = "#,##0"
            elif lab.startswith("基本 EPS"): cc.number_format = "0.00"
            else: cc.number_format = "0.0%"
            if lab == "營業利益率" or lab.startswith("檢查"): cc.number_format = "0.0%"
        Q.cell(i, 6, tag); Q.cell(i, 7, src); Q.cell(i, 8, CO if tag == "Interested-party" else "")
    g0 = 3 + len(qrows) + 1
    Q.cell(g0, 1, "前三季各業務年增（公司法說）：HPC +77%（電力連接 +97%、資料連接 +49%）、半導體設備 +48%、工廠自動化 +18%、醫療 +7%、能源 +30%、電動車 +21%（" + FUG + "；" + SDG + "）")
    Q.cell(g0 + 1, 1, "Interplex Datacom：2026-06-10 公告以現金 8.5 億美元（另有最高 5,000 萬美元或有對價）收購，2026-09-23 交割併表；第 3 季只併 7 天；10 月營收約 6,700 萬美元（" + SDG + "）")
    Q.column_dimensions["A"].width = 46

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：四個事業群（含 Interplex 與人形線束子列）→ 標準損益表（IFRS）→ 現金流（新台幣百萬元；FY2023–FY2025 實績、FY2026 前三季實績加第 4 季模型、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = ["it_core", "it_ipx", "it", "ind_core", "hum", "ind", "app", "auto", "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "opr", "op", "opm", "fin", "pbt", "tax", "ni", "nim",
            "sh", "eps", "nig", "pai", "da", "cx", "dwc", "fcff", "acq", "div", "fcfad", "hship"]
    LAB = ["資訊與數據通訊：既有業務（HPC 等；子列）", "資訊與數據通訊：Interplex Datacom（併購；子列）", "營收：資訊與數據通訊", "工業：既有業務（半導體設備、工廠自動化、醫療、能源；子列）",
           "工業：人形機器人線束（命題子列，增量）", "營收：工業", "營收：電器", "營收：汽車", "營收（合併）", "檢查：分部合計 − 合併營收（應為 0）", "檢查：子列合計 − 分部（資訊與數據通訊＋工業；應為 0）",
           "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業費用率", "營業利益", "營業利益率", "業外收支淨額", "稅前利益", "所得稅", "稅後淨利（歸屬母公司）", "淨利率",
           "加權平均股數（百萬股）", "EPS（基本，元）", "淨利年增率", "實體 AI 分部（汽車＋人形機器人線束）占合併營收", "折舊與攤銷", "資本支出", "營運資金增加",
           "FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）", "併購現金支出（Interplex Datacom）", "發放現金股利", "自由現金流扣稅後利息、併購與股利（收支關卡用）", "參考：全球人形機器人出貨（台；線 4）"]
    assert len(KEYS) == len(LAB)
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
                for k in ("it_core", "it_ipx", "it", "ind_core", "ind", "app", "auto", "chk1", "chk2", "pai", "dwc", "fcff", "fcfad", "hship"): w(k, NA)
                w("hum", NA); w("acq", NA)
                w("rev", f"=h_rev_{yy}"); w("gp", f"=h_gp_{yy}"); w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
                w("opex", f"=h_opex_{yy}"); w("opr", f"={cell('opex')}/{cell('rev')}"); w("op", f"=h_op_{yy}"); w("opm", f"={cell('op')}/{cell('rev')}")
                w("pbt", f"=h_pbt_{yy}"); w("fin", f"={cell('pbt')}-{cell('op')}"); w("tax", f"=h_tax_{yy}"); w("ni", f"=h_ni_{yy}"); w("nim", f"={cell('ni')}/{cell('rev')}")
                w("sh", f"=h_sh_{yy}"); w("eps", f"=h_eps_{yy}"); w("da", f"=h_da_{yy}"); w("cx", f"=h_cx_{yy}"); w("div", f"=h_divp_{yy}")
                w("gr", NA if y == 2023 else f"={cell('rev')}/{prev('rev')}-1"); w("nig", NA if y == 2023 else f"={cell('ni')}/{prev('ni')}-1")
                continue
            if y == 2026:
                q4 = "(oct_rev+nov_rev+(oct_rev+nov_rev)/2*(1+q4_adj))"
                w("rev", f"=h_rev_9m+{q4}")
                w("it_ipx", "=ipx_est*fx"); w("ind_core", f"=mix_ind*{cell('rev')}"); w("hum", 0); w("app", f"=mix_app*{cell('rev')}"); w("auto", f"=mix_auto*{cell('rev')}")
                w("it_core", f"={cell('rev')}-{cell('ind_core')}-{cell('app')}-{cell('auto')}-{cell('it_ipx')}")
                w("gp", f"=h_gp_9m+{q4}*gm_q4"); w("op", f"=h_op_9m+{q4}*(gm_q4-opx_q4)"); w("opex", f"={cell('gp')}-{cell('op')}")
                w("ni", f"=h_ni_9m+({q4}*(gm_q4-opx_q4)+nonop_x/4)*(1-tax_w)"); w("pbt", f"={cell('ni')}/(1-tax_w)"); w("fin", f"={cell('pbt')}-{cell('op')}"); w("tax", f"={cell('pbt')}-{cell('ni')}")
                w("sh", "=(3*h_sh_9m+sh_v)/4"); w("da", "=da_est"); w("cx", "=cx_est"); w("acq", "=acq_usd*fx"); w("div", "=h_divp_9m")
                w("hship", SHIP[2026][{"A": 2, "B": 1, "C": 0}[s]])
            else:
                yy = y % 100
                gi = f"itg_fy27_{s}" if y == 2027 else f"itg_fy28_{s}" if y == 2028 else f"itg_mid_{s}" if y <= 2030 else f"itg_lt_{s}"
                gn = f"nitg_mid_{s}" if y <= 2030 else f"nitg_lt_{s}"
                w("it_core", f"={prev('it_core')}*(1+{gi}{'+itg_adj' if y == 2027 else ''})")
                w("it_ipx", f"=ipx_rev_{s}*fx" if y == 2027 else f"={prev('it_ipx')}*(1+{gi})")
                w("ind_core", f"={prev('ind_core')}*(1+{'indg_fy27_' + s if y == 2027 else 'indg_fy28_' + s if y == 2028 else gn})")
                w("hship", f"=hum_fy{yy}_{s}"); w("hum", f"={cell('hship')}*hval*hshr_{s}*fx/1000000")
                w("app", f"={prev('app')}*(1+{'appg_' + s if y <= 2028 else gn})")
                w("auto", f"={prev('auto')}*(1+{'autg_fy27_' + s if y == 2027 else 'autg_fy28_' + s if y == 2028 else gn})")
                w("rev", f"={cell('it_core')}+{cell('it_ipx')}+{cell('ind_core')}+{cell('hum')}+{cell('app')}+{cell('auto')}")
                w("gp", f"={cell('rev')}*(gm_fy27_{s}+(gm_lt_{s}-gm_fy27_{s})*({y}-2027)/5+gm_adj)"); w("opex", f"=opx_r*{cell('rev')}"); w("op", f"={cell('gp')}-{cell('opex')}")
                w("fin", "=nonop_x"); w("pbt", f"={cell('op')}+{cell('fin')}"); w("tax", f"={cell('pbt')}*tax_w"); w("ni", f"={cell('pbt')}-{cell('tax')}")
                w("sh", "=sh_v"); w("da", f"=fc_da*{cell('rev')}"); w("cx", f"={'fc_cx' if y <= 2029 else 'fc_cx_lt'}*{cell('rev')}"); w("acq", 0); w("div", f"=payout*{prev('ni')}")
            w("it", f"={cell('it_core')}+{cell('it_ipx')}"); w("ind", f"={cell('ind_core')}+{cell('hum')}")
            w("chk1", f"=ROUND({cell('it')}+{cell('ind')}+{cell('app')}+{cell('auto')}-{cell('rev')},6)")
            w("chk2", f"=ROUND({cell('it_core')}+{cell('it_ipx')}+{cell('ind_core')}+{cell('hum')}-{cell('it')}-{cell('ind')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
            w("opr", f"={cell('opex')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
            w("eps", f"={cell('ni')}/{cell('sh')}"); w("nig", f"={cell('ni')}/{prev('ni')}-1")
            w("pai", f"=({cell('auto')}+{cell('hum')})/{cell('rev')}")
            w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}+{cell('fin')}*(1-tax_w)-{cell('acq')}-{cell('div')}")
        P.cell(R["it_core"], 2, "FY2026＝合併營收 − 其他事業群 − Interplex；FY2027 起＝前一年 ×(1＋年增)")
        P.cell(R["it_ipx"], 2, "FY2026＝10 月營收 ×（3＋7÷30）個月；FY2027＝情境輸入；之後與既有業務同增率")
        P.cell(R["ind_core"], 2, "FY2026＝合併營收 × 占比（第 3 季占比代）；FY2023–FY2025 事業群金額未取得")
        P.cell(R["hum"], 2, "全球人形出貨 × 每台線束價值 × 貿聯份額 × 匯率；公司未揭露人形營收（FY2026 視為 0）；歸屬工業為本模型假設")
        P.cell(R["rev"], 2, "FY2026＝前三季實績＋10 月營收 × 3 ×(1＋偏離)")
        P.cell(R["gp"], 2, "FY2026＝前三季毛利＋第 4 季營收 × 第 4 季毛利率；FY2027 起＝營收 × 毛利率路徑")
        P.cell(R["ni"], 2, "FY2026＝前三季實績＋第 4 季（營業利益＋業外）×(1 − 稅率)；全年稅前、所得稅、業外以淨利與稅率反推（前三季實績見 Hist 頁）")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 稅率)")
        P.cell(R["fcfad"], 2, "＝FCFF ＋ 業外 ×(1 − 稅率) − 併購現金支出 − 股利")
        for k in ("gr", "gm", "opr", "opm", "nim", "nig", "pai"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        for k in KEYS:
            if k in ("gr", "gm", "opr", "opm", "nim", "nig", "pai"): continue
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "#,##0.00" if k in ("eps", "sh") else "#,##0"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 58; P.column_dimensions["B"].width = 34
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad", "hum", "auto"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")
    for (r_, col), v in pend.items():
        IN.cell(r_, col, v.replace("§EPSB§", str(PR["B"]["eps"])))

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（新台幣百萬元）"; D["B4"] = "=px*sh_v"
    D["A5"] = "負債 D（有息負債含租賃）"; D["B5"] = "=debt_w"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)＋加減"; D["B8"] = "=MIN(g_cap,rf)+g_adj"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金（負值＝淨負債；2026-09-30）"; D["B10"] = "=-nd_v"; dn("dcf_nc", "DCF!$B$10")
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
                 ("＋淨現金（負值＝淨負債；2026-09-30）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × Stub 比例）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("− 尚待買回金額（無）", 0),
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
    V["A1"] = "Val — 目標價：DCF 與 Comparable（同業前瞻 P/E 中位數 × 各情境 FY2028 EPS）加權；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）。台股：對外不公開目標價"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後", [f"=dcf_{s}" for s in SC], "DCF 頁")
    r_cu = vrow("Comparable（未調整）：同業前瞻 P/E 中位數 × 情境 FY2028 EPS", [f"=pe_med*PL!H{PR[s]['eps']}" for s in SC],
                "同業倍數＝最新收盤股價 ÷ FY2027 每股盈餘（未來 12 個月）；目標價是 12 個月後的價格，所以乘那時的未來 12 個月，也就是 FY2028；整家公司用同一倍數（事業群利益未揭露，不做分部加總）")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺歷史相對倍數）")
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
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣稅後利息、併購現金支出與股利合計（新台幣百萬元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})").number_format = "#,##0"
    V.cell(vr, 6, "含 FY2026 併購 Interplex Datacom 現金對價（較嚴格的口徑）"); vr += 1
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
    r_pe2 = one("貿聯現行前瞻 P/E（資料商，換算至現價）÷ 同業中位數", "=pe_self/pe_med", "只作對照")
    r_pec = one("現價 ÷ 賣方 FY2027 EPS 預估平均", "=px/cons_e27", "只作對照（Interested-party）")
    r_pai = one("實體 AI 分部（汽車＋人形線束）占 FY2026 合併營收（情境 B）", f"=PL!F{PR['B']['pai']}", "工業之下的工廠自動化未單獨揭露，未計入")
    r_paiv = one("實體 AI 分部占估值比重（以 FY2027 營收占比代；情境 B）", f"=PL!G{PR['B']['pai']}", "事業群利益未揭露，假設各事業群利益率相同；汽車事業群利益率實際可能低於 HPC，故為上限")
    r_hum = one("人形機器人線束占 FY2030 合併營收（情境 B）", f"=PL!J{PR['B']['hum']}/PL!J{PR['B']['rev']}")
    r_its = one("資訊與數據通訊占 FY2027 合併營收（情境 B）", f"=PL!G{PR['B']['it']}/PL!G{PR['B']['rev']}", "評等主要由此事業群決定")
    r_tvs = one("終值占企業價值（情境 B）", f"=DCF!B{DR['B']['tvs']}")
    r_o1 = one("對照（舊年度口徑）：同業前瞻 P/E 中位數 × FY2027 EPS（情境加權）", "=" + "+".join(f"w_{s}*pe_med*MAX(0,PL!G{PR[s]['eps']})" for s in SC), "v0.1 的算法，少算一年；只作對照")
    r_o2 = one("對照（舊年度口徑）：加權目標價的上檔", f"=(w_dcf*B{r_dcft}+(1-w_dcf)*B{r_o1}*rel_k)/px-1", "只作對照"); V[f"B{r_o2}"].number_format = "0.0%"; V[f"B{r_o1}"].number_format = "#,##0.0"
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_pai, r_paiv, r_hum, r_its, r_tvs): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0"
    for rr_ in (r_tp, r_dcft, r_cmpt, r_vg): V[f"B{rr_}"].number_format = "#,##0"
    for rr_ in (r_pe, r_pe1, r_pe0, r_pe2, r_pec, r_pd2, r_dist): V[f"B{rr_}"].number_format = "0.00"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3, vg=r_vg, o1=r_o1, o2=r_o2,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe0=r_pe0, pe2=r_pe2, pec=r_pec, gj=r_gj, wk=r_wk, hum=r_hum, pai=r_pai, paiv=r_paiv, its=r_its, tvs=r_tvs, px=r_px)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與賣方預估、公司說法對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "賣方或公司", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 EPS（元）", f"=PL!F{B_['eps']}", "=cons_e26", "賣方三家平均（元大 75.18、富邦 77.15、美系外資 76.4；Interested-party；第 3 季財報後）"),
          ("FY2027 EPS（元）", f"=PL!G{B_['eps']}", "=cons_e27", "賣方三家平均（132.56、133.76、138.6）；模型基準低於賣方，情境 A 接近賣方"),
          ("FY2027 EPS：情境 A（元）", f"=PL!G{PR['A']['eps']}", "=cons_e27", "情境 A（樂觀）對賣方平均"),
          ("FY2026 營收（新台幣百萬元）", f"=PL!F{B_['rev']}", "未找到", "賣方營收預估未找到；前 10 月實績 83,811"),
          ("FY2027 Interplex Datacom 營收（新台幣百萬元）", f"=PL!G{B_['it_ipx']}", 12400, "公司併購時估全年約 124 億元（工商時報 2026-06-11；Interested-party）；10 月實績年化已高於此"),
          ("FY2026 第 4 季隱含營業利益率", f"=(PL!F{B_['op']}-h_op_9m)/(PL!F{B_['rev']}-h_rev_9m)", 0.2052, "對照第 3 季營業利益率 20.52%（另一說 20.78%）"),
          ("現行前瞻 P/E（資料商換算）對模型現價 ÷ FY2027 EPS", f"=Val!B{r_pe1}", "=pe_self", "資料商分母為第 3 季財報前的未來 12 個月共識；只看方向"),
          ("人形機器人線束營收 FY2030（新台幣百萬元）", f"=PL!J{B_['hum']}", "未找到", "公司未揭露人形機器人營收")]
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
    SE.cell(sr + 1, 1, "說明：相對倍數係數基準即為 1.00（未調整），故「相對倍數係數＝1」案例＝基準。沒有區間的鍵不列案例；線 4 人形出貨的基準列不另設區間（線模型低／高已作情境 C／A）。")
    SE.column_dimensions["A"].width = 56; SE.column_dimensions["B"].width = 30

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型成品「下游取數」頁；與線模型不一致的自設值標明理由，不靜默改口徑），以及實體 AI 分部比重"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    s27, s30, s32 = SHIP[2027], SHIP[2030], SHIP[2032]
    rec = [("全球人形機器人出貨 2027–2032（低／基準／高）", "4（人形）", f"2027：{s27[0]:,.0f}／{s27[1]:,.0f}／{s27[2]:,.0f}；2030：{s30[0]:,.0f}／{s30[1]:,.0f}／{s30[2]:,.0f}；2032：{s32[0]:,.0f}／{s32[1]:,.0f}／{s32[2]:,.0f}", "台／年", "全球、含小型機",
            f"{L4} 下游取數!C{s27[3]}:E{s32[3]}（SHIP_2027…SHIP_2032）", "Derived", "In 頁人形出貨各列（情境 C／B／A）→ PL 人形線束子列", "一致（照取）"),
           ("人形每台「線束與其他電子」價值", "4（人形）", "800（400–1,500）", "美元／台", "全尺寸；含線束以外的其他電子", f"{L4} 輸入!E29:G29；計算!A36（未列入下游取數頁）", "Assumed", "In 頁每台線束價值 → PL 人形線束子列", "一致（照取線模型輸入頁；不在下游取數頁，另註明）。全尺寸口徑套到含小型機的全球出貨，偏高"),
           ("線束在零組件線的市場規模", "6（共用零組件）", "未取得（線 6 下游取數未列線束；不重複合計不含結構件與線束）", "—", "五線歸因", f"{L6} 下游取數頁、說明頁", "—", "未進公式", "線模型沒有此變數；本模型以線 4 出貨 × 每台價值自算"),
           ("線束與結構件占人形 BOM", "6／4", "地圖分組資料寫 3–7%（Analogy）；線 4 計算為線束 1.5%＋結構件約 5.6%", "%", "人形 BOM", "physical_ai/map/data/segments.csv（線束、連接器與結構件）；" + L4 + " 計算頁", "Analogy", "未進公式（說明用）", "兩處口徑不同，線模型自身待對帳；本模型用線 4 的每台金額"),
           ("貿聯人形線束份額", "6", "未取得（公司未揭露人形營收、客戶；線 6 份額頁未列貿聯）", "%", "全球人形", f"{L6} 份額頁", "—", "In 頁人形線束份額為 Assumed 3%（0–10%）", "一致（線模型亦未取得）"),
           ("汽車事業群（電動車線束、充電）", "1b（智慧車）", "不取線 1b 變數", "—", "線 1b 下游取數為自駕電子與線控底盤每車內容、滲透率，沒有線束或整車產量變數", f"{L1B} 下游取數頁", "—", "汽車年增為自設（Assumed；依公司季度年增率）", "自設：線模型沒有可對應的變數（線束內容與自駕等級無直接關係）"),
           ("工業事業群的工廠自動化", "3（工業機器人）", "不取線 3 裝機量（基準 2026→2027 年增 7.2%，只作背景）", "台", "IFR 新裝機口徑", f"{L3} 下游取數頁（全球工業機器人裝機）", "Derived", "未進公式", "自設：工業事業群以半導體設備為主，工廠自動化金額未揭露，無法連到裝機量"),
           ("實體 AI 分部占營收", "—", "見 Val 頁（汽車＋人形線束；FY2026 約一成以下）", "%", "汽車事業群全數計入（含傳統車用，偏高）；工廠自動化未揭露、未計入", "Val 頁", "Derived", "Val 頁占比列", "不適用"),
           ("實體 AI 分部占估值", "—", "見 Val 頁（以 FY2027 營收占比代，為上限）", "%", "事業群利益未揭露", "Val 頁", "Derived", "Val 頁占比列", "不適用"),
           ("評等由哪個分部決定", "—", "資訊與數據通訊（HPC 電力與資料連接、Interplex Datacom）", "—", "占 FY2027 營收約六成；敏感度最大的營收驅動", "Sens 頁", "Derived", "Sens 頁資訊與數據通訊年增、毛利率各案", "不適用")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 40; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("雲端業者 AI 資本支出放緩、資料中心併網延後", "是（情境 C 的資訊與數據通訊年增）", "HPC 占第 3 季營收 46%，是最大驅動", "美系雲端業者資本支出指引、月營收年增率"),
             ("高壓直流供電世代交替時程與客戶認證", "部分（情境 A／C）", "公司稱各客戶導入時間不同；產品轉換期稼動下降會壓毛利率", "客戶平台量產時程、季度毛利率"),
             ("銅纜被光通訊取代（資料連接約占營收 15%）", "部分（毛利率與成長情境）", "公司稱銅與光將並存一段時間；光通訊產品尚在放量初期", "主動式電纜出貨、光通訊子公司月營收"),
             ("Interplex Datacom 整合、併購價格分攤與攤銷", "部分（第 4 季與 FY2027 營業費用率區間）", "價格分攤仍為暫定，攤銷金額未揭露", "第 4 季財報的攤銷與商譽、Interplex 營收"),
             ("2026 年海外可轉債（5 億美元）", "是（全額列負債）", "轉換價 3,249.07 元、到期照面額贖回，遠高於現價", "股價相對轉換價"),
             ("海外可轉債稀釋：2025 年發行轉換價 1,423.5 元，高於現價", "是（視為轉換的 Sens 案）", "未達轉換價 3 倍以前視為負債；目標價高於轉換價，實際可能轉換", "股價相對轉換價、轉換公告"),
             ("客戶集中（美系雲端業者、電動車客戶）", "否", "客戶別營收未揭露（未找到）", "年報主要客戶揭露"),
             ("原物料（銅）漲價與缺料", "部分（情境 C 毛利率）", "公司稱線材價格上漲、缺貨不明顯", "銅價、毛利率"),
             ("匯率（美元營收為主）", "部分（匯率 Sens 只影響 Interplex、人形與美元負債換算）", "既有業務以新台幣申報值外推，未逐年建匯率", "美元兌新台幣"),
             ("人形機器人線束無公開訂單", "是（份額情境 0%–8%）", "占營收極小", "公司法說是否揭露機器人營收")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([SAI, SAB, SAC, SAS, SAO, UA3, LTN, UAC, SDG, FUG, MSN, CTB, CT8, CT5, UA25, OCT, IPX, IPC, IPD, FIN, CT7, ECB, YCL, RFT, DAM, SAP,
                            L4 + "（下游取數、輸入）", L6 + "（下游取數、份額）", L1B + "（下游取數）", L3 + "（下游取數）", "physical_ai/map/profiles/3665.md（背景）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"貿聯-KY BizLink（3665.TW）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-24（第 3 季財報 2026-11-13、11 月營收 2026-12-04）；成品日 2026-12-30；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0")&" 元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：貿聯的股價由資料中心（HPC）電力與資料連接的成長能走多久、併入 Interplex Datacom 後的獲利與負債能否消化決定；汽車線束與人形機器人線束（實體 AI）只占營收約一成以下，不是承重項"
    RD["A4"] = (f'="在資訊與數據通訊既有業務 FY2027 年增（情境 B）"&TEXT(itg_fy27_B,"0%")&"、Interplex Datacom FY2027 營收 "&TEXT(ipx_rev_B,"#,##0")&" 百萬美元、FY2027 毛利率 "&TEXT(gm_fy27_B,"0.0%")&"、營業費用率 "&TEXT(opx_r,"0.0%")&"、同業前瞻 P/E 中位數 "&TEXT(pe_med,"0.0")&" 倍的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0")&" 元（DCF "&TEXT(Val!B{r_dcft},"#,##0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–FY2030 自由現金流扣利息、併購與股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：月營收年增率連續兩個月低於三成；單季毛利率跌破三成；Interplex Datacom 季營收低於一億五千萬美元；美系雲端業者下修資本支出指引；年度財報揭露的淨負債或股數明顯高於第 3 季底"
    RD["A7"] = (f'="範圍與多角化：四個事業群（資訊與數據通訊、工業、電器、汽車）加 Interplex Datacom 與人形機器人線束兩條子列。實體 AI 分部（汽車事業群＋人形線束）占 FY2026 合併營收 "&TEXT(Val!B{r_pai},"0.0%")&"、占估值約 "&TEXT(Val!B{r_paiv},"0.0%")&"（以 FY2027 營收占比代，為上限）；資訊與數據通訊占 FY2027 營收 "&TEXT(Val!B{r_its},"0%")&"，評等主要由它決定。不讀 Siliconomics／Tokenomics／Wattonomics（算力線）；資料中心需求以公司實績與賣方說法為依據"')
    RD["A8"] = (f'="命題回覆：問：資料中心連接的成長與併購能否支持高於現價的價值？答：情境 B 的 FY2027 EPS "&TEXT(PL!G{B_["eps"]},"0.0")&" 元（賣方三家平均 "&TEXT(cons_e27,"0.0")&" 元），現價是它的 "&TEXT(Val!B{r_pe1},"0.0")&" 倍，低於同業中位數 "&TEXT(pe_med,"0.0")&" 倍；上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，投資建議 "&Val!B{r_rec}&"。問：實體 AI（汽車與人形線束）有多重要？答：占 FY2026 營收 "&TEXT(Val!B{r_pai},"0.0%")&"，情境 B FY2030 人形線束只占合併營收 "&TEXT(Val!B{r_hum},"0.00%")&"，結論不靠實體 AI（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="結論（條件式；台股對外不公開目標價）：在資訊與數據通訊既有業務 FY2027 年增 "&TEXT(itg_fy27_B,"0%")&"、FY2027 毛利率 "&TEXT(gm_fy27_B,"0.0%")&"、同業前瞻本益比中位數 "&TEXT(pe_med,"0.0")&" 倍的基準假設下，上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"（DCF 貢獻 "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、Comparable 貢獻 "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"），估值評等 "&Val!B{r_rt}&"，收支關卡 "&Val!B{r_gj}&"，投資建議 "&Val!B{r_rec}&"；距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點"')
    RD["A10"] = "限制：Interplex 攤銷、各事業群年度金額與利益皆未取得；FY2027 起成長率與毛利率為假設。同業股價為同一收盤日，但共識每股盈餘停在各家頁面日"
    if sens:
        brt = sens["base"]["rt"]; fl = [c for c in sens["cases"] if c["rt"] != brt]
        RD["A11"] = (f"穩健性：敏感度 {len(sens['cases'])} 案中有 {len(fl)} 案的估值評等與基準（{brt}）不同（" + "、".join(dict.fromkeys(c["rt"] for c in fl)) + "）；"
                     + "只看情境 C 時為" + next(c["rt"] for c in sens["cases"] if c["key"] == "w_C") + "、只看情境 A 時為" + next(c["rt"] for c in sens["cases"] if c["key"] == "w_A")
                     + "") if fl else f"穩健性：敏感度 {len(sens['cases'])} 案的估值評等都與基準（{brt}）相同"
    RD.column_dimensions["A"].width = 160
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_bizlink")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 30):
        chunk = srcs[i:i + 30]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_bizlink"]); continue
    outs = [os.path.join(outdir, os.path.basename(s)) for s in srcs]
    miss = [o for o in outs if not os.path.exists(o)]
    assert not miss, f"重算失敗：{miss[:3]}"
    return outs

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value, pe=next(r_[4].value for r_ in wb["In"].iter_rows() if r_[0].value == "pe_med"))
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
    d = tempfile.mkdtemp(prefix="bizlink_"); paths = []; VR = DR = None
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

BETA_B = statistics.median([0.67 * 0.62 + 0.33, 0.67 * statistics.median(PBETA) + 0.33])
FXD = {"pe_med": statistics.median(PEV.values()), "beta": BETA_B}
PXN = None
SIDEV = {("pe_med", "lo"): PEV["pe_lux"], ("pe_med", "hi"): PEV["pe_aph"], ("beta", "lo"): BETA_B - 0.3, ("beta", "hi"): BETA_B + 0.3}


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
    bad = [n for n in names if re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", n) or re.match(r"[RrCc][0-9]", n)]
    return len(names), bad


def finalize(sens, revs):
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="bizf_"); raw = os.path.join(tmp, NAME)
    bid = f"{VER}-{fingerprint()}"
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
    json.dump(dict(company="bizlink", ticker="3665.TW", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="2026 年第 3 季（單季；占比 × 合併營收 27,875，Derived）", value=round(v * 27875, 0), unit="NT$M",
                                           source="公司 2026-11-13 法說簡報應用別占比（經優分析、自由時報轉述；占比為整數，四項合計 99%）")
                                      for n, l, v in (("資訊與數據通訊", "營收：資訊與數據通訊", 0.48), ("工業", "營收：工業", 0.31), ("電器", "營收：電器", 0.12), ("汽車", "營收：汽車", 0.08))],
                   sublines=[{"parent": "資訊與數據通訊", "labels": ["資訊與數據通訊：既有業務（HPC 等；子列）", "資訊與數據通訊：Interplex Datacom（併購；子列）"]},
                             {"parent": "工業", "labels": ["工業：既有業務（半導體設備、工廠自動化、醫療、能源；子列）", "工業：人形機器人線束（命題子列，增量）"]}],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：子列合計 − 分部（資訊與數據通訊＋工業；應為 0）"],
                   note="四個事業群為公司法說固定揭露的營收分類（年報應報導部門附註未取得）；FY2023–FY2025 事業群金額未取得，PL 頁歷史欄標「未取得」；FY2026 以第 3 季占比推全年（Derived）。人形機器人線束為命題子列（增量），歸屬工業為本模型假設。"),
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
    up_ = base["alt_tp"] / (base["tp"] / (1 + base["up"])) - 1   # 換價後的現價（v0.1 誤用 2026-11-20 錨點價）
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    for c in cases: print(c["key"], c["drv"], round(c["tp"]), f"{c['tp']/base['tp']-1:+.1%}", c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("itg_adj", 0.0, -1.10, 0.50, "FY2027 資訊與數據通訊既有業務年增加減（三情境同動；基準年增 A／B／C 為 70%／45%／15%；之後年度在此基礎上成長；−1.10 表示情境 C 的年增為 −95%）"),
                                    ("gm_adj", 0.0, -0.12, 0.08, "毛利率加減（全部情境、FY2027 起每年）"),
                                    ("pe_med", base["pe"], 2.0, 40.0, "同業前瞻 P/E 中位數（Comparable；DCF 不受影響）")):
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
    f0 = lambda x: f"{x:,.0f}"; f1 = lambda x: f"{x:,.1f}"; pc = lambda x: f"{x*100:+.1f}%"; p1 = lambda x: f"{x*100:.1f}%"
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
    txt = f"""# physical_ai/bizlink — 貿聯-KY BizLink（3665.TW）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

臺灣證券交易所上市（亞太掛牌，台股）。網站與 HTML 不公開本檔目標價。本 README 的數字由 `build_bizlink.py` 從重算後的成品讀出產生，不手寫。
**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：未揭露或來源分歧的輸入給區間並標 Assumed／Derived，結論只在證據邊界內成立。

## 先看：多角化、未完成與限制
- **多角化（補充工作單第 5 點）：** 實體 AI 分部（汽車事業群＋人形機器人線束命題子列）占 FY2026 合併營收 **{p1(g(f"B{VR['pai']}"))}**、占估值約 **{p1(g(f"B{VR['paiv']}"))}**（以 FY2027 營收占比代；事業群利益未揭露，為上限）；工業事業群內的工廠自動化未單獨揭露，未計入。資訊與數據通訊（HPC 電力與資料連接、Interplex Datacom）占 FY2027 營收 {p1(g(f"B{VR['its']}"))}，**評等主要由它決定**。情境 B 的人形線束 FY2030 只占合併營收 {g(f"B{VR['hum']}")*100:.2f}%。
- **資產負債表：** 用 2026-09-30 實績（現金 {f0(inv('cash_base'))}、有息負債含租賃 {f0(inv('debt_base'))} 百萬元、流通股數 {inv('sh_base'):.2f} 百萬股）。2025 年海外可轉債（轉換價 1,423.5 元）未達標準規格的轉換門檻（股價達轉換價 3 倍），以當前累加本金 {f0(inv('cb_amt'))} 百萬元列負債；2026 年海外可轉債 5 億美元（轉換價 3,249.07 元）以面額列負債。另扣併購或有對價公允價值 {f0(inv('earn_v'))} 與淨確定福利負債 {f0(inv('pen_v'))} 百萬元；評價日股數 {inv('sh_v'):.2f} 百萬股（含員工認股權稀釋）。
- **未取得：** Interplex Datacom 的獲利、併購價格分攤與攤銷；四個事業群的年度金額與利益（只有第 3 季整數占比）；年報應報導部門附註；客戶別營收；公司對資本支出與 2027 年的數字指引；人形機器人營收、客戶或份額。
- **來源分歧已由財報解決：** 媒體與資料商的第 3 季營業利益有 57.20 億元與 57.93 億元、EPS 有 21.83／21.93／22.01 元幾種說法；公司 2026 年第 3 季合併財務報告為營業利益 57.20 億元、基本 EPS 21.93 元、稀釋 21.64 元，模型採財報數字。
- **同業倍數：** 5 家前瞻 P/E，股價換到同一收盤日，分母共識 EPS 停在各家頁面日（2026-10-16～12-04）；信邦沒有同一天的收盤，只列不計。v0.1 的台達電用 9 月的 31.7 倍，換到現在的股價只有 {inv('pe_delta'):.1f} 倍。**Comparable 取用年度：FY2028**：同業倍數＝最新收盤股價 ÷ FY2027 每股盈餘（未來 12 個月）；目標價是 12 個月後的價格，所以乘那時的未來 12 個月，也就是 FY2028。改用 v0.1 的 FY2027 口徑，同業比較為 {f0(g(f"B{VR['o1']}"))} 元、加權上檔 {pc(g(f"B{VR['o2']}"))}。
- 歷史財務取自資料商轉錄（源自 S&P Global），營收、毛利率、營業利益、淨利、EPS 與媒體轉述的公司財報核對一致；2026 年第 3 季資產負債表、稅前、所得稅與現金流量取自公司合併財務報告原文。
- **股價：** 2026-12-18 收 1,335 元、12-22 收 1,265 元、12-23 收 1,145 元（單日跌 9.5%）；原因沒有查到（查過新聞搜尋），這是本模型最大的未解問題。
- v0.2 由沒有參與 v0.1 的代理檢查。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

**{RD['A11'].value}。** 上檔空間距「買進」邊界 {g(f"B{VR['dist']}"):.1f} 個百分點；評等變動最可能來自折現率、同業倍數與資訊與數據通訊成長三項。

## 估值（評價日 2026-12-31；目標時點約 12 個月）
| 情境 | DCF（推到 12 個月後） | Comparable（P/E × FY2028 EPS） | 情境目標價 | 收支關卡（FY2026–FY2030，百萬元） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(tp)} 元**（DCF {f0(dcf)}、Comparable {f0(cmp_)}），現價 {f0(inv('px'))}（{str(inv('px_date'))[:10]} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")} → 投資建議 **{g(f"B{VR['rec']}")}**。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC；情境 B 終值占企業價值 {p1(g(f"B{VR['tvs']}"))}）50%＋Comparable 50%（同業 5 家前瞻 P/E 中位數 {inv('pe_med'):.2f} 倍 × 各情境 FY2028 EPS）。相對倍數係數 1.00（未調整）。
- 現價 ÷ 情境 B FY2026 EPS {g(f"B{VR['pe0']}"):.1f} 倍、÷ FY2027 EPS {g(f"B{VR['pe1']}"):.1f} 倍；現價 ÷ 賣方 FY2027 EPS 平均 {g(f"B{VR['pec']}"):.1f} 倍；資料商現行前瞻 P/E（換算）{inv('pe_self'):.1f} 倍＝同業中位數的 {g(f"B{VR['pe2']}"):.2f} 倍。
- 收支關卡含 FY2026 併購現金對價（較嚴格口徑）。

## 營收與標準損益（情境 B，新台幣百萬元；FY2023–FY2025 實績、FY2026 前三季實績＋第 4 季模型、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 資訊與數據通訊 | {yr('B','it')} |
| 　其中 Interplex Datacom | {yr('B','it_ipx')} |
| 工業 | {yr('B','ind')} |
| 　其中人形機器人線束（命題子列） | {yr('B','hum')} |
| 電器 | {yr('B','app')} |
| 汽車 | {yr('B','auto')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利率 | {yr('B','gm','{:.1%}')} |
| 營業利益 | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 稅後淨利 | {yr('B','ni')} |
| EPS（元） | {yr('B','eps','{:,.1f}')} |
| 實體 AI 分部占營收 | {yr('B','pai','{:.1%}')} |

FY2027 EPS：情境 A {P[f"G{PR['A']['eps']}"].value:.1f}／B {P[f"G{PR['B']['eps']}"].value:.1f}／C {P[f"G{PR['C']['eps']}"].value:.1f} 元；賣方三家平均 {inv('cons_e27'):.1f} 元（Interested-party）。

## 主要假設（In 頁；Assumed 皆給區間；以下數字由 In 頁讀出）
- FY2026：前三季實績（營收 {f0(P[f"F{PR['B']['rev']}"].value - inv('oct_rev') - inv('nov_rev') - (inv('oct_rev') + inv('nov_rev')) / 2 * (1 + inv('q4_adj')))} 百萬元、淨利 9,549 百萬元為原文）＋第 4 季＝10 月 {f0(inv('oct_rev'))}＋11 月 {f0(inv('nov_rev'))} 百萬元實績＋12 月（兩個月平均）、毛利率 {p1(inv('gm_q4'))}、營業費用率 {p1(inv('opx_q4'))}。
- 資訊與數據通訊既有業務年增（A／B／C）：FY2027 {abc('itg_fy27')}，FY2028 {abc('itg_fy28')}，FY2029–30 {abc('itg_mid')}，FY2031–32 {abc('itg_lt')}。Interplex Datacom FY2027 營收 {abc('ipx_rev', '{:,.0f}')} 百萬美元（基準＝10 月 {inv('ipx_oct'):.0f} 百萬美元 × 12）。
- 工業 FY2027 {abc('indg_fy27')}、FY2028 {abc('indg_fy28')}；汽車 FY2027 {abc('autg_fy27')}、FY2028 {abc('autg_fy28')}；電器 FY2027–28 {abc('appg')}；三者 FY2029–30 {abc('nitg_mid')}、FY2031–32 {abc('nitg_lt')}。
- 人形線束（命題子列）＝線 4 全球人形出貨（高／基準／低）× 每台線束與其他電子 {inv('hval'):,.0f} 美元（敏感度 400–1,500）× 貿聯份額 {abc('hshr')} × 匯率 {inv('fx'):.2f}。
- 毛利率 FY2027 {abc('gm_fy27', '{:.1%}')} → FY2032 {abc('gm_lt', '{:.1%}')}；營業費用率 {p1(inv('opx_r'))}；業外每年 {inv('nonop_x'):,.0f} 百萬元；稅率 {p1(inv('tax_w'))}；股利發放率 {p1(inv('payout'))}。
- 折現：rf {inv('rf'):.2%}（逾期，跨模型一致）、β {inv('beta'):.3f}、ERP {inv('erp'):.0%}、CRP {inv('crp'):.2%}、g＝MIN(3%, rf)、RONIC＝WACC；稅前負債成本 {inv('kd'):.1%}。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 資訊與數據通訊年增（FY2027、FY2028） | 月營收年增率、公司法說的 HPC 年增與占比、美系雲端業者資本支出指引 |
| Interplex Datacom 營收 | 公司是否再揭露；月營收扣除既有業務的差額 |
| 毛利率與營業費用率 | 季度毛利率、營業費用率；第 4 季起的攤銷 |
| 淨負債與股數 | 年度財務報告的資產負債表、股本 |
| 同業 P/E | 換算到同一估值日後的同業中位數 |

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
- 線 4（人形）：全球人形出貨 2027–2032 低／基準／高（下游取數 SHIP_2027…SHIP_2032）→ 情境 C／B／A，照取；每台「線束與其他電子」800 美元（400–1,500）取自線模型輸入頁（未列入下游取數頁，另註明）。
- 與線模型不一致或線模型沒有的：線 6 下游取數沒有線束市場規模（不重複合計不含結構件與線束），本模型自算；地圖分組資料寫線束與結構件占人形 BOM 3–7%，線 4 計算為線束 1.5%＋結構件約 5.6%（線模型自身待對帳）；汽車事業群不接線 1b（沒有線束或產量變數，自設年增）；工廠自動化不接線 3 裝機量（金額未揭露）。

## 具名儲存格
全部 {nn} 個名稱以正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]` 掃描，不合規 0 個（建置時斷言）。

## 檔案
- `build_bizlink.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`，結尾跑核對程式。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3；不引用任何目標價儲存格）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- {VER}（2026-12-30）：依外部稽核修正，營運假設未改。2025 年海外可轉債由視為轉換改為以累加本金列負債；併購或有對價改用財報公允價值 2,101（原 5,000 萬美元的一半）；補扣淨確定福利負債 749、補計員工認股權稀釋；可轉債由折價後帳面改為要還的本金；補上前三季稅前、所得稅與現金流量；美元匯率接上每週換價（原停在 11-20）；人形線模型改讀 v0.5（用到的數值相同）。現價 {f0(inv('px'))}（{str(inv('px_date'))[:10]} 收盤）；加權目標價 {f0(tp)}、上檔 {pc(up)}、估值評等 {g(f"B{VR['rt']}")}。同一收盤下前版為 2,085、+81.3%、強力買進。
- v0.2（2026-12-24）：資產負債表改用 2026-09-30 實績（原為推算）；滾入 11 月營收 110.43 億元；同業倍數全部換到同一收盤日（台達電 31.7 → 17.3 倍），中位數 17.3 → 17.3 倍；同業比較改乘 FY2028 每股盈餘，與 DCF 同一時點；可轉債視為轉換；修正「終值替代法」案例誤用舊股價算上檔。現價 1,150（2026-12-24 收盤）；加權目標價 2,085、上檔 +81.3%、估值評等 強力買進。同一收盤下前版為 2,052、+79.2%、強力買進。
- v0.1（2026-11-29）：初版；現價 1,300（2026-11-20 收盤）；加權目標價 2,040、上檔 +56.9%、估值評等 強力買進、投資建議 強力買進。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    if "--raw" in sys.argv:
        build(sys.argv[sys.argv.index("--raw") + 1]); sys.exit(0)
    main()
