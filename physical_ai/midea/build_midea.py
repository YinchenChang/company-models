# 美的集團 Midea Group（000333.SZ）個股模型 v0.1 — AI實體應用 Project（線 3 工業機器人：機器人與自動化＝KUKA；本業為家電、樓宇科技、工業技術）
# 用法：python3 physical_ai/midea/build_midea.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑各項核對
# 會計年度：12 月決算，中國企業會計準則；FY2026＝2026 日曆年。
# 金額：十億元人民幣；股數：百萬股；EPS、股價：元。
# 結構：README、In、Hist、Q（官方分部與子列實績）、PL（三情境：命題模組（機器人與自動化）→ 官方分部與子列 → 標準損益表 → 現金流）、
#       DCF（實體 AI 分部：機器人與自動化 FCFF）、Val（分部加總）、Recon、Sens、對帳、Risk、Sources。
# 估值：第五批補充第 2 節「大型集團：分部估值併回集團」——實體 AI 分部用自己的 DCF，其他分部用 EV/EBIT 倍數，加淨現金與長期投資、扣少數股東權益與控股折價。
# 範本：physical_ai/khi/build_khi.py（同線、多角化）。本模型適用 docs/plan/高不確定性預估工作原則.md。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics
import re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261225"
NAME = f"{DATE}_美的集團個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
AR25 = "美的集團 2025 年年度報告（2026-03-31）https://www.midea.com.cn/content/dam/mideacn-aem/投资者关系/2025年度报告.pdf.coredownload.inline.pdf（巨潮資訊同文 https://static.cninfo.com.cn/finalpage/2026-03-31/1225058109.PDF）"
AR24 = "美的集團 2024 年年度報告（2025-03-29）https://disc.static.szse.cn/disc/disk03/finalpage/2025-03-29/0239dbe8-ee73-4c87-af3f-3e3ec40bcb0b.PDF"
Q326 = "美的集團 2026 年第三季度報告（2026-10-30）https://static.cninfo.com.cn/finalpage/2026-10-30/1225645132.PDF"
NBD = "每日經濟新聞 2026-03-31（2025 年報摘要：分紅 323.6 億元、占歸母淨利 73.6%、新回購 65–130 億元）https://www.nbd.com.cn/articles/2026-03-31/4318601.html"
K36 = "36氪 2026-03-31（2025 年報分業務摘要）https://www.36kr.com/p/3746661172282112"
KUKA24 = "KUKA 新聞稿：2024 財務數字（2025-04；營收約 37 億歐元、EBIT 7,650 萬歐元，2023 年 41 億、1.582 億）https://www.kuka.com/zh-tw/company/press/news/2025/04/kuka-finanzzahlen-2024"
SA_MD = "stockanalysis.com Midea Group 000333 statistics（資料商；報價日 2026-09-24：5 年 β 0.48、前瞻 P/E 12.92、EV/EBIT 11.19、23 位分析師平均目標價 101.73）https://stockanalysis.com/quote/she/000333/statistics"
SA_HR = "stockanalysis.com 海爾智家 600690 statistics（資料商；報價日 2026-09-30：5 年 β 0.45、前瞻 P/E 9.40、EV/EBIT 8.09）https://stockanalysis.com/quote/sha/600690/statistics/"
SA_GR = "stockanalysis.com 格力電器 000651 statistics（資料商；報價日 2026-09-24：5 年 β 0.30、前瞻 P/E 7.51、EV/EBIT 3.65）https://stockanalysis.com/quote/she/000651/statistics/"
GTHT = "26Q3 點評研報（中財網轉載，2026-11-10）https://quote.cfi.cn/ybdata.aspx?id=20261110000053：第三季營收約 −4%、扣非淨利約 −16%，C 端整體下滑、內銷承壓，工業技術下滑、KUKA 內外銷均增長；預測營收 2026／27／28 年 4,672／4,760／5,009 億元（前值 4,860／5,151／5,530）、歸母淨利 463／490／521 億元；2026 年每股股息不低於 4.3 元、股息率 4.8%，計入 130 億元回購註銷為 6.7%"
SA_PEER = "格力電器研報 2026-10-27 至 11-01（https://pdf.dfcfw.com/pdf/H3_AP202611011831295453_1.pdf）可比公司表，2027 年預測本益比：格力 37.18 元 ÷ 4.65 ＝ 8.0、海爾智家 19.56 ÷ 2.44 ＝ 8.0、海信家電 22.54 ÷ 2.18 ＝ 10.3、美的 85.50 ÷ 7.12 ＝ 12.0"
Q3SEG = "兩家券商第三季報點評轉述公司數字（中財網 2026-11-05 https://quote.cfi.cn/ybdata.aspx?id=20261105000602 ；2026-10-31 https://quote.cfi.cn/ybdata.aspx?id=20261031000423）：2026 年前三季樓宇科技 309 億元（+10%）、機器人與自動化 249 億元（+10%）、工業技術 183 億元（−13%）"
EPSC = "第三季報後四家券商 2027 年每股盈餘 6.38（486.6 億元 ÷ 76.3 億股，https://quote.cfi.cn/ybdata.aspx?id=20261106000242）、6.39（https://quote.cfi.cn/ybdata.aspx?id=20261105000602）、6.42（490 億元 ÷ 76.3 億股，https://quote.cfi.cn/ybdata.aspx?id=20261110000053）、6.82 元（https://quote.cfi.cn/ybdata.aspx?id=20261031000423）的中位數"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
S_RF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與本專案三花、匯川等中國模型同一取值，跨模型一致；逾期）"
S_CRP = "Damodaran 國家風險溢酬（2026-01-05）：China CRP 0.91%（與本專案其他中國模型同一取值）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整（立場：中立彙整，但來源為賣方或公司）"
SELL = "賣方分析師（立場：券商研究與交易關係）"
KU = "KUKA（美的全資子公司；立場：自家業績）"
L3 = "physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx"

# ---------------- 線 3 下游取數（以 ID 取數） ----------------
def line_vals():
    wb = openpyxl.load_workbook(os.path.join(ROOT, L3), data_only=True); ws = wb["下游取數"]
    out = {}
    for r in range(1, ws.max_row + 1):
        k = ws.cell(r, 1).value
        if isinstance(k, str) and k.startswith("IR."):
            out[k] = (ws.cell(r, 5).value, r, ws.cell(r, 8).value)
    return out
LV = line_vals()
LSC = {"A": ("hi", "高"), "B": ("base", "基準"), "C": ("lo", "低")}

# ---------------- In 列 ----------------
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

sec("A. FY2026 錨點：2026 年 1–9 月實績（第三季報）＋第四季假設（公司不給全年指引）")
inp("q9_rev", "2026 年 1–9 月營業收入", "十億元", None, 367.365, None, "Verified", Q326 + "：367,364,936 千元（前一年同期 363,056,751）", "")
inp("q9_rev_py", "2025 年 1–9 月營業收入", "十億元", None, 363.057, None, "Verified", Q326 + "：363,056,751 千元", "")
inp("q9_core", "2026 年 1–9 月核心營業利益（營收 − 營業成本 − 稅金及附加 − 銷售 − 管理 − 研發費用）", "十億元", None, "=367.365-273.817-1.687-30.281-11.429-12.513", None, "Derived",
    Q326 + "：營業成本 273,816,572、稅金及附加 1,686,698、銷售 30,281,294、管理 11,428,741、研發 12,512,861 千元", "不含財務費用（1–9 月為費用 4,127,689 千元）、投資收益、公允價值變動與其他收益")
inp("q9_pbt", "2026 年 1–9 月利潤總額", "十億元", None, 50.833, None, "Verified", Q326 + "：50,832,669 千元（前一年同期 45,858,760）", "含公允價值變動收益 10,806,041、投資收益 5,383,186 千元（非經常成分高）")
inp("q9_tax", "2026 年 1–9 月所得稅費用", "十億元", None, 9.334, None, "Verified", Q326 + "：9,334,107 千元", "")
inp("q9_nci", "2026 年 1–9 月少數股東損益", "十億元", None, 0.105, None, "Verified", Q326 + "：105,191 千元", "")
inp("q9_ni", "2026 年 1–9 月歸屬母公司淨利", "十億元", None, 41.393, None, "Verified", Q326 + "：41,393,371 千元（+9.27%）", "只作對照，不進模型")
inp("q9_robo", "2026 年 1–9 月機器人與自動化營收", "十億元", None, 24.9, None, "Verified", Q326 + "：機器人與自動化 249 億元、年增 10%（億元精度）", "只作對照，不進模型")
inp("q4_rev_py", "2025 年第四季營業收入（全年 − 1–9 月）", "十億元", None, "=456.452-363.057", None, "Derived", AR25 + "；" + Q326, "")
inp("q4_g", "2026 年第四季營收年增", "%", -0.06, -0.02, 0.02, "Assumed", "第三季單季約 −4%（" + GTHT + "）；1–9 月 +1.2%；第四季基期較低，取 −2%", "第四季實績預計 2027-03 年報公布")
inp("q4_m", "2026 年第四季核心營業利益率", "%", 0.05, 0.065, 0.08, "Assumed",
    "2025 年第四季隱含約 6%（全年核心營業利益 41.47 − 1–9 月約 35.6；2025 年 1–9 月稅金及附加未取得，以 1.6 估，Derived）；2026 年 1–9 月 10.2%", "第四季為年底費用集中季")
inp("q4_nonop", "2026 年第四季業外（利潤總額 − 核心營業利益）", "十億元", 1.0, 2.5, 4.0, "Assumed", "2026 年 1–9 月業外 13.2（含公允價值變動收益 10.8，非經常）；2025 全年業外 11.6", "")
inp("g_fy26_robo", "FY2026 機器人與自動化營收年增", "%", 0.05, 0.10, 0.13, "Assumed", Q326 + "：1–9 月 +10%（249 億元）", "第四季未知；低／高 ±")
inp("g_fy26_bld", "FY2026 樓宇科技營收年增", "%", 0.07, 0.10, 0.13, "Interested-party", Q3SEG + "；全年沿用前三季年增", "2025 +25.7%（含併購 Arbonia 氣候業務等）、2024 +9.9%（年報）；第四季未公布", SELL)
inp("g_fy26_ind", "FY2026 工業技術營收年增", "%", -0.15, -0.12, -0.08, "Interested-party", Q3SEG + "；第四季基期較低，全年取 −12%", "2025 +10.2%（年報）；第四季未公布", SELL)
inp("g_fy26_inno", "FY2026 其他創新業務營收年增", "%", 0.0, 0.10, 0.20, "Assumed", "2025 +26.9%（" + AR25 + "）", "前三季此項營收未找到（券商點評也沒有列）")
inp("g_fy26_oth", "FY2026「其他」（原材料銷售等）營收年增", "%", -0.05, 0.0, 0.05, "Assumed", "2025 +2.0%、2024 +18.7%（" + AR25 + "）", "智能家居營收＝全年營收錨點 − 其他各分部（殘差，Derived）")
inp("gm_fy26", "FY2026 毛利率", "%", 0.252, 0.256, 0.260, "Assumed", "2026 年 1–9 月 25.5%（(367.365 − 273.817) ÷ 367.365，Derived）；FY2025 26.4%", "只決定毛利與營業費用的拆分，不影響營業利益")
inp("dwc_fy26", "FY2026 營運資金增加", "十億元", 0.0, 8.0, 17.0, "Assumed",
    "1–9 月經營活動現金流 40.2（前一年同期 57.1；" + Q326 + "），淨利增加而現金流減少 16.9，顯示營運資金占用增加", "高案＝1–9 月現金流減少額全數歸營運資金")

sec("B. 命題模組：機器人與自動化（KUKA）營收＝前一年 × 全球工業機器人裝機年增（線 3 下游取數）×（1＋份額與價格年變化）；FY2027 另乘循環偏離")
for y in range(2026, 2033):
    for s in SC:
        code, nm = LSC[s]
        v, row, src = LV[f"IR.inst.global.{y}.{code}"]
        inp(f"inst_fy{str(y)[2:]}_{s}", f"情境 {s}：全球工業機器人裝機（含協作）{y}（線 3；{nm}情境）", "台", None, v, None, "Derived",
            f"{L3} 下游取數!E{row}（ID IR.inst.global.{y}.{code}；線模型來源格 {src}）", "IFR 新裝機口徑、日曆年；只取年增率")
for s, v, lo, hi, note in (("A", 0.02, None, None, "樂觀：KUKA 在中國重負載與汽車產線的地位延續，併入美的供應鏈後成本下降"),
                           ("B", 0.0, -0.03, 0.03, "基準：份額與價格持平；2026 年 1–9 月機器人與自動化 +10%，與線 3 基準 2026 年全球裝機 +8.6% 相近"),
                           ("C", -0.03, None, None, "保守：中國國產品牌占中國裝機 55%（線 3 下游取數 IR.share.china_domestic.2025），價格戰持續")):
    inp(f"shr_{s}", f"情境 {s}：機器人與自動化份額＋價格年變化（FY2027–FY2032 每年）", "%/年", lo, v, hi, "Assumed", note, "線 3 不給個別廠商份額；機器人與自動化含 Swisslog 物流與醫療自動化，未能拆出")
for s, v, lo, hi, note in (("A", 0.05, None, None, "樂觀：JARA 最新季受注年增 +47%、訂單 ÷ 生產 1.24（線 3 追蹤指標）"),
                           ("B", 0.0, -0.08, 0.08, "基準：無偏離"),
                           ("C", -0.08, None, None, "保守：歐美汽車產線投資回落（KUKA 2024 營收 −7.9%，" + KUKA24 + "）")):
    inp(f"rcyc_{s}", f"情境 {s}：FY2027 機器人與自動化相對線 3 裝機年增的循環偏離（只作用於 FY2027）", "%", lo, v, hi, "Assumed", note,
        "自設值，與線模型不一致：線 3 低情境沒有負成長年，本列補上單一公司的循環下行")
inp("robx", "機器人與自動化營收水準乘數（FY2027 起，三情境同動；反解與敏感度用）", "x", 0.7, 1.0, 1.3, "Assumed", "基準 1.00；±30% 檢驗實體 AI 分部對每股價值的影響", "不是預測")
inp("m_fy26_robo", "FY2026 機器人與自動化營業利益率（EBIT）", "%", 0.01, 0.03, 0.05, "Assumed",
    "公司不揭露此分部利益（未找到）；KUKA 集團 EBIT 率 2023 約 3.9%（1.582 億 ÷ 41 億歐元）、2024 約 2.1%（0.765 億 ÷ 37 億歐元）（" + KUKA24 + "；Derived）；美的口徑毛利率 2024 22.0%、2025 21.3%（" + AR25 + "）",
    "KUKA 2025 EBIT 未找到；機器人與自動化營收約等於 KUKA 集團（2025 310 億元 ≈ 39 億歐元）", KU)
for s, v, lo, hi, note in (("A", 0.08, None, None, "樂觀：接近國際機器人同業中段（本專案 Fanuc、安川模型的機器人分部利益率高於此值，見各自 README；類比）"),
                           ("B", 0.05, 0.02, 0.08, "基準：回到 KUKA 2019 年前後的水準以上（未查核，不作依據）；以 KUKA 2023 年 3.9% 加中國成本優勢"),
                           ("C", 0.025, None, None, "保守：維持 KUKA 2024 年 2.1% 附近")):
    inp(f"mtgt_robo_{s}", f"情境 {s}：機器人與自動化 FY2032 營業利益率（FY2026 起點線性收斂）", "%", lo, v, hi, "Assumed", note, "")
inp("robo_da", "機器人與自動化：折舊攤銷 ÷ 營收", "%", 0.02, 0.03, 0.04, "Assumed", "分部折舊未揭露（未找到）；集團 FY2025 2.0%", "")
inp("robo_cx", "機器人與自動化：資本支出 ÷ 營收", "%", 0.02, 0.03, 0.045, "Assumed", "分部資本支出未揭露（未找到）；集團 FY2025 2.4%", "")
inp("robo_wc", "機器人與自動化：營運資金增加 ÷ 營收增量", "%", 0.10, 0.20, 0.30, "Assumed", "系統整合與產線專案的應收與存貨；未揭露（未找到）", "")
inp("rp_robo", "機器人與自動化折現率溢酬（加在集團 WACC 上）", "pt", 0.0, 0.02, 0.04, "Assumed", "集團 β 低（家電現金流穩定），KUKA 屬資本財循環業務，風險高於集團平均", "")

sec("C. 其他分部營收年增（FY2027–FY2032 每年；情境 A／B／C）")
GTXT = {
    "g_home": ("智能家居業務", (0.05, 0.025, 0.0), (0.0, 0.05), "2026 年第三季 C 端下滑、內銷承壓（" + GTHT + "）；基準使 FY2027 合併營收接近下修後的券商預測 476；2024 +9.4%、2025 +11.3%（" + AR25 + "）；FY2026 殘差隱含約 −1%（國內以舊換新補貼退坡）；海外營收 2025 +15.9%（" + NBD + "）"),
    "g_bld": ("樓宇科技", (0.12, 0.08, 0.03), (0.03, 0.12), "2025 +25.7%（含併購）、2024 +9.9%；資料中心冷卻（2026-10 加入 NVIDIA MGX 生態，公司檔案；未查核，不作依據）"),
    "g_ind": ("工業技術", (0.09, 0.06, 0.02), (0.02, 0.09), "2025 +10.2%（壓縮機、馬達、汽車零部件）"),
    "g_inno": ("其他創新業務", (0.15, 0.10, 0.04), (0.04, 0.15), "2025 +26.9%（新能源、醫療等）"),
    "g_oth": ("「其他」（原材料銷售等）", (0.03, 0.02, 0.0), (0.0, 0.03), "2024 +18.7%、2025 +2.0%"),
}
for f, (who, vs, rng, note) in GTXT.items():
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        inp(f"{f}_{s}", f"情境 {s}：{who}營收年增 FY2027–FY2032", "%/年", lo, v, hi, "Assumed", note if s == "B" else "A／C 以 B ± 約 1.5–5pt 設定", "")

sec("D. 損益結構（中國企業會計準則；核心營業利益＝毛利 − 稅金及附加 − 銷售 − 管理 − 研發；業外＝利潤總額 − 核心營業利益）")
for s, v, lo, hi, note in (("A", 0.11, None, None, "樂觀：海外自有品牌與 ToB 組合改善"),
                           ("B", 0.10, 0.09, 0.11, "基準：約持平 FY2026 起點（約 10%）；歷史核心營業利益率 FY2023 9.1%、FY2024 8.8%、FY2025 9.1%、2026 年 1–9 月 10.2%（Derived）"),
                           ("C", 0.085, None, None, "保守：國內家電價格競爭、原材料成本（2025 家電原材料成本 +12.5%）回到 FY2024 水準以下")):
    inp(f"mtgt_core_{s}", f"情境 {s}：機器人以外各分部合計 FY2032 核心營業利益率（FY2026 起點線性收斂）", "%", lo, v, hi, "Assumed", note, "公司只揭露分部利潤（利潤總額口徑），未揭露分部營業利益")
inp("madj", "FY2027 起機器人以外分部核心營業利益率額外調整（三情境同動；反解與敏感度用）", "pt", -0.01, 0.0, 0.01, "Assumed", "基準 0；±1pt", "")
inp("sga_el", "營業費用對營收的彈性", "x", 0.6, 0.8, 1.0, "Assumed", "銷售費用 FY2024 +21.3%、FY2025 +10.7%；研發 +11.3%、+9.6%（" + AR24 + "；" + AR25 + "）", "只決定毛利與費用的拆分，不影響營業利益")
inp("nonop", "業外（FY2027 起；財務收入、利息收入、投資收益、公允價值變動、其他收益、減值等合計）", "十億元", 7.0, 10.0, 13.0, "Assumed",
    "FY2023 6.5、FY2024 10.7、FY2025 11.6（利潤總額 − 核心營業利益，Derived）；FY2025 財務收入 5.9（利息收入 8.4、利息費用 2.2）", "與淨現金重疊：分部加總估值以淨現金計入，不另計業外")
inp("tax_w", "有效稅率（FY2026 第四季起；NOPAT 亦用）", "%", 0.16, 0.175, 0.19, "Assumed", "FY2023 16.2%、FY2024 17.0%、FY2025 16.1%、2026 年 1–9 月 18.4%（Derived）", "")
inp("nci_fc", "少數股東損益（每年）", "十億元", 0.1, 0.4, 0.8, "Assumed", "FY2023 0.03、FY2024 0.22、FY2025 0.57；2026 年 1–9 月 0.11", "")

sec("E. 現金流與股東回饋（集團）")
inp("fc_da", "折舊攤銷 ÷ 營收", "%", 0.018, 0.020, 0.022, "Derived", "FY2024 7.82 ÷ 407.1 ＝ 1.9%、FY2025 9.34 ÷ 456.5 ＝ 2.0%（" + AR25 + "）", "")
inp("fc_cx", "資本支出 ÷ 營收", "%", 0.018, 0.023, 0.030, "Assumed", "購建長期資產支付現金 FY2023 6.31（1.7%）、FY2024 7.84（1.9%）、FY2025 11.14（2.4%）；2026 年 1–9 月 5.05（1.4%）", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量（FY2027 起）", "%", -0.15, 0.0, 0.15, "Assumed", "美的營運資金為負（合約負債 2026-09-30 41.3）；FY2024 存貨增加 15.8、FY2025 減少 2.1（" + AR25 + "）", "基準 0")
inp("pay_r", "配息率（股利 ÷ 歸屬母公司淨利）", "%", 0.60, 0.70, 0.75, "Assumed", "2025 年度每 10 股 43 元，現金分紅 323.6 億元、占歸母淨利 73.6%（" + NBD + "）；2023 年度每 10 股 30 元、208 億元（" + AR24 + "）", "只進收支關卡；買回（2026 年已回購約 133 億元）不計入收支關卡")

sec("F. 估值輸入（評價日 2026-09-30＝最近資產負債表日；目標時點＝股價基準日後 12 個月）")
inp("px", "股價（000333.SZ，2026-11-20 收盤）", "元", None, 94.82, None, "Verified", YCL + "：000333.SZ 2026-11-20 收盤 94.82", "A 股；H 股（0300.HK）同股同權，以 A 股價格計全部股數")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_tot", "總股本（A＋H；2026-09-30）", "百萬股", None, 7629.934, None, "Verified", Q326 + "：股本 7,629,934 千元（每股面值 1 元）", "")
inp("sh_trs", "A 股回購專用帳戶持股（2026-09-30）", "百萬股", None, 187.650463, None, "Verified", Q326 + "：187,650,463 股，持股比例 2.46%", "")
inp("dil_r", "稀釋比例（股權激勵）", "%", None, "=5.80/5.76-1", None, "Derived", AR25 + "：FY2025 基本 EPS 5.80、稀釋 5.76", "")
inp("sh_v", "評價日股數（總股本 − 回購帳戶）×（1＋稀釋比例）", "百萬股", None, "=(sh_tot-sh_trs)*(1+dil_r)", None, "Derived", "DCF 標準規格第 3 節", "")
inp("bv_v", "歸屬母公司股東權益（2026-09-30）", "十億元", None, 223.519, None, "Verified", Q326 + "：223,519,176 千元", "只用於現價 ÷ 每股淨資產對照")
inp("cash_v", "貨幣資金（2026-09-30）", "十億元", None, 110.398, None, "Verified", Q326 + "：110,398,412 千元", "")
inp("tfa_v", "交易性金融資產（2026-09-30）", "十億元", None, 19.469, None, "Verified", Q326 + "：19,468,614 千元", "主要為理財產品（未逐項核對）")
inp("cnca_v", "一年內到期的非流動資產（2026-09-30；主要為定期存款與大額存單）", "十億元", None, 140.256, None, "Verified", Q326 + "：140,255,824 千元", "2025 年報附註：其他非流動資產（固定收益產品與定期存款）總額 209.7，扣一年內到期部分後 56.1（" + AR25 + "）")
inp("onca_v", "其他非流動資產（2026-09-30；主要為定期存款與固定收益產品）", "十億元", None, 56.052, None, "Verified", Q326 + "：56,052,069 千元", "約 1.78 為非金融「其他」項目，仍隨本列計入現金類（量小，未拆；核對意見）；其他流動資產內約 1.43 固定收益產品未計入（保守）；發放貸款和墊款 13.30（財務公司對外放款）未計入：屬財務公司營運資產、非可分配現金")
inp("restr_v", "受限資金（受限貨幣資金 16.658，含央行法定準備金 0.751；受限的其他非流動資產（固定收益產品）23.690）", "十億元", None, "=16.658+23.690", None, "Derived",
    AR25 + "：附註四(26) 所有權或使用權受到限制的資產（2025-12-31）", "第三季報未揭露受限資金，以 2025 年報金額代理（Derived）；依個股 DCF 標準規格第 3a 節自現金類資產扣除")
inp("cash_k", "現金類資產計入比例（扣除營運所需現金）", "x", 0.70, 0.85, 1.0, "Assumed",
    "美的的現金類資產部分由應付與合約負債（營運資金為負）支撐，不全是可分配的超額現金；基準扣一成五", "高案 1.0＝全數計入")
inp("debt_v", "有息負債＋租賃負債（2026-09-30）", "十億元", None, "=45.621+5.217+18.698+6.520+2.058", None, "Verified",
    Q326 + "：短期借款 45,620,855、一年內到期的非流動負債 5,217,491、長期借款 18,697,966、應付債券 6,520,208、租賃負債 2,057,595 千元", "一年內到期的非流動負債含一年內到期的租賃負債與長期借款")
inp("inv_v", "長期投資（長期股權投資＋其他非流動金融資產；帳面值）", "十億元", None, "=4.851+2.494", None, "Verified", Q326 + "：長期股權投資 4,851,407、其他非流動金融資產 2,494,492 千元", "以帳面值計（未取得市值）")
inp("mi_v", "少數股東權益（2026-09-30；帳面值）", "十億元", None, 12.885, None, "Verified", Q326 + "：12,885,327 千元", "")
inp("hold_d", "控股折價（× 分部價值與長期投資合計）", "%", 0.0, 0.05, 0.15, "Assumed", "第五批補充第 2 節：控股折價屬 Assumed 給區間；美的為營運集團而非純控股公司，基準取低值 5%", "")
inp("stub_frac", "Stub 期（2026-09-30 → 2026-12-31）年數", "年", None, "=(DATE(2026,12,31)-DATE(2026,9,30))/365", None, "Derived", "", "只用於折現年數；機器人與自動化 2026 年第四季現金流不計（量小）")
inp("rf", "無風險利率（中國 10 年期國債）", "%", None, 0.0161, None, "Verified", S_RF, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Verified", S_CRP, "")
inp("b_own", "美的 5 年 β（原始）", "x", None, 0.48, None, "Verified", SA_MD, "資料商計算值（第二來源見下一列）")
inp("b_peer", "家電同業 5 年 β 中位數（原始；海爾智家 0.45、格力電器 0.30）", "x", None, "=MEDIAN(0.45,0.30)", None, "Derived", SA_HR + "；" + SA_GR, "")
inp("beta", "β（兩來源 Blume 調整後中位數）", "x", "=E{r}-0.3", "=MAX(b_min,MEDIAN(0.67*b_own+0.33,0.67*b_peer+0.33))", "=E{r}+0.3", "Derived", "＝MAX(b_min, 兩來源 Blume 調整後中位數 0.616)；0.616 會讓集團 WACC 只有約 4.9%，低於公司股息率（約 4.5%）加任何正成長，不合理，因此套用 b_min", "敏感度 ∓0.3（跨模型慣例）；改回 0.616 的結果見 Sens")
inp("kd", "稅前負債成本", "%", None, "=rf+0.005", None, "Assumed", "rf ＋ 0.5pt；FY2025 利息費用 2.21 ÷ 有息負債約 70 ＝ 3.2%（含海外借款），取較低值不影響結論（負債占比低）", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − 折現率（機器人與自動化）", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝折現率（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（基準 0；Sens 用 −1pt／+2pt）", "pt", -0.01, 0.0, 0.02, "Assumed", "檢驗結論對折現率的依賴（影響整家公司 DCF 與實體 AI 分部 DCF）", "")
for s, v, lo, hi, note in (("A", "=(px*sh_v/1000-(cash_k*(cash_v+tfa_v+cnca_v+onca_v-restr_v)-debt_v)-inv_v+mi_v)/INDEX(pl_op_A,4)", None, None, "高：美的自身以現價算的倍數，隨每週換價更新（Derived：（現價 × 股數 − 本模型口徑淨現金 − 長期投資 ＋ 少數股東權益）÷ FY2026 核心營業利益）；資料商口徑 11.19 倍（2026-09-24、82.65 元）未計長天期存款，直接用會重複計算現金（" + SA_MD + "）"),
                           ("B", 8.09, 5.87, 12.6, "中：海爾智家過去四季 EV/EBIT 8.09 倍（2026-09-30；" + SA_HR + "），業務組合（全品類、海外占比高）最接近美的"),
                           ("C", 5.87, None, None, "低：海爾智家 8.09 與格力電器 3.65（2026-09-24；" + SA_GR + "）的中位數；格力以空調為主、現金極多，倍數偏低")):
    inp(f"evm_{s}", f"情境 {s}：機器人以外分部 EV/EBIT 倍數（過去四季口徑，× FY2027 核心營業利益）", "x", lo, v, hi, "Analogy", note,
        "v0.2 以海爾智家、格力電器真實倍數取代前版的 7／9／11 倍假設；同業報價日 2026-09-24 至 09-30（海爾、格力不在收盤檔，不隨每週換價更新；近一個月兩檔股價變動約 +3.5%／−2.9%），情境 A 的自身倍數隨現價更新；過去四季倍數乘目標時點（2027 年 12 月）的過去四季盈餘＝FY2027，期間一致")
inp("evm_adj", "EV/EBIT 倍數調整（三情境同動；反解與敏感度用）", "x", -2.0, 0.0, 2.0, "Assumed", "基準 0；±2 倍", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, "=(tp_date-DATE(2026,9,30))/365", None, "Derived", "2026-09-30 → 目標時點（tp_date）", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺美的對家電同業的同期歷史倍數比值）", "第四批補充與第五批補充第 4 節統一口徑")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 對照（只作對照，不進模型）")
inp("ref_ev_hr", "海爾智家 EV/EBIT（資料商，報價日 2026-09-30）", "x", None, 8.09, None, "Interested-party", SA_HR, "報價日 2026-09-30；v0.2 起作為 evm_B、evm_C 的依據", DV)
inp("ref_ev_gr", "格力電器 EV/EBIT（資料商，報價日 2026-09-24）", "x", None, 3.65, None, "Interested-party", SA_GR, "報價日 2026-09-24；v0.2 起作為 evm_C 的依據", DV)
inp("ref_ev_md", "美的 EV/EBIT（資料商，報價日 2026-09-24，股價 82.65）", "x", None, 11.19, None, "Interested-party", SA_MD, "本公司舊報價；只作對照，不進模型", DV)
inp("ref_pe_md", "美的前瞻 P/E（資料商，報價日 2026-09-24）", "x", None, 12.92, None, "Interested-party", SA_MD, "隱含 NTM EPS 約 6.40 元（82.65 ÷ 12.92，Derived）；只作對照，不進模型", DV)
inp("cons_tp", "賣方平均目標價（23 位；資料商 2026-09-27 頁面，第三季報前）", "元", None, 101.73, None, "Interested-party", SA_MD, "財報前，只作歷史對照；只作對照，不進模型", SELL)

sec("H. 2026-12-25 新增輸入（v0.2：整家公司 DCF 與本益比交叉）")
inp("w_dcf", "整家公司 DCF 權重（Comparable＝1 − 本值）", "%", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設 DCF 50%＋同業倍數 50%；前版只有分部加總一種方法", "")
inp("w_pe", "Comparable 內本益比法權重（分部加總＝1 − 本值）", "%", 0.0, 0.5, 1.0, "Assumed", "兩種同業倍數法各半；敏感度 0／1＝只用其中一種", "")
for s, v, lo, hi, note in (("A", "=px/eps27_c", None, None, "高：美的自身以現價算的 2027 年預測本益比（現價 ÷ eps27_c，隨每週換價更新）"),
                           ("B", 8.02, 7.51, 14.8, "中：格力電器、海爾智家、海信家電三家同日 2027 年預測本益比的中位數（第三季報後；" + SA_PEER + "）"),
                           ("C", 7.51, None, None, "低：格力電器 2026-09-24 前瞻本益比 7.51 倍（" + SA_GR + "）")):
    inp(f"pem_{s}", f"情境 {s}：家電同業前瞻本益比（× FY2028 EPS）", "x", lo, v, hi, "Analogy", note, "前瞻倍數乘目標時點（2027 年 12 月）後 12 個月的 EPS＝FY2028（原則第 26 條）；同業報價日不是股價基準日（海爾、格力、海信家電不在收盤檔）；敏感度高案 14.8 倍＝美的自身 2026-12-23 的倍數")
inp("b_min", "β 下限（合理性約束）", "x", None, 1.0, None, "Derived", "由股東回饋反推：（股息率 4.5% ＋ 長期成長 3% − rf 1.61%）÷（ERP 5% ＋ CRP 0.91%）＝1.0；再加回購註銷（合計回饋率 6.7%）會更高（" + GTHT + "）", "1.0 是假設，不是算出來的事實：反推用的成長 3% 與本模型 DCF 的永續成長 1.61% 不同口徑，股息率也隨現價變動。成長改用 1.61% 時約 0.76，改用總回饋率 6.7% 加 1.61% 時約 1.13，兩者的評等都是中立；區間由 beta 敏感度 ∓0.3 涵蓋")
inp("gtv_alt", "整家公司 DCF 終值改用 FCFF ×（1＋g）（0＝否，1＝是）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節敏感度", "")
inp("eps27_c", "美的 2027 年每股盈餘（第三季報後券商預測中位數）", "元", 6.38, 6.40, 6.82, "Interested-party", EPSC, "只用來算美的自身以現價計的前瞻本益比（情境 A）；券商是利害關係方", SELL)


def nu(t):
    return re.sub(r"https?://[^\s；）)、]+", "（網址見 Sources 頁）", t) if isinstance(t, str) and "未找到" in t else t


FAM = ([(f"inst_fy{str(y)[2:]}", f"全球工業機器人裝機 {y}（線 3；A＝高、B＝基準、C＝低）") for y in range(2026, 2033)] +
       [("shr", "機器人與自動化份額＋價格年變化"), ("rcyc", "FY2027 機器人與自動化循環偏離"), ("mtgt_robo", "機器人與自動化 FY2032 營業利益率")] +
       [(f, f"{who}營收年增 FY2027–FY2032") for f, (who, _v, _r, _n) in GTXT.items()] +
       [("mtgt_core", "機器人以外分部 FY2032 核心營業利益率"), ("evm", "機器人以外分部 EV/EBIT 倍數"), ("pem", "家電同業前瞻本益比")])

SUBS = [("s_bld", "樓宇科技", "bld"), ("s_robo", "機器人與自動化", "robo"), ("s_ind", "工業技術", "ind"), ("s_inno", "其他創新業務", "inno")]


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額十億元人民幣、股數百萬股、EPS 與股價元"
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
            if isinstance(v, str): v = v.replace("{r}", str(r))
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
    H["A1"] = "Hist — 歷史財務（年度；十億元；12 月決算，中國企業會計準則）。公式只引用本頁（定義名稱 h_*）；核心營業利益＝營業收入 − 營業成本 − 稅金及附加 − 銷售 − 管理 − 研發費用；業外＝利潤總額 − 核心營業利益"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    NA = "未找到"
    S3 = AR24 + "（FY2023、FY2024）；" + AR25 + "（FY2025）"
    HR = [("h_rev", "營業收入", 372.037, 407.150, 456.452, "Verified", S3),
          ("h_cogs", "營業成本", 276.409, 299.585, 335.990, "Verified", S3),
          ("h_gp", "毛利", "=B3-B4", "=C3-C4", "=D3-D4", "Derived", "營業收入 − 營業成本"),
          ("h_opex", "營業費用（稅金及附加＋銷售＋管理＋研發）", "=1.817+31.953+13.477+14.583", "=2.120+38.754+14.506+16.233", "=2.217+42.891+16.092+17.788", "Derived",
           "稅金及附加 1,816,502／2,119,625／2,217,289；銷售 31,952,844／38,753,649／42,891,490；管理 13,476,908／14,505,864／16,092,311；研發 14,583,311／16,232,771／17,787,624 千元（" + S3 + "）"),
          ("h_op", "核心營業利益", "=B5-B6", "=C5-C6", "=D5-D6", "Derived", "毛利 − 營業費用"),
          ("h_pbt", "利潤總額", 40.277, 46.690, 53.085, "Verified", S3),
          ("h_nonop", "業外（利潤總額 − 核心營業利益）", "=B8-B7", "=C8-C7", "=D8-D7", "Derived", "財務收入 3.26／3.33／5.90、投資收益 0.46／1.44／1.69 等（" + S3 + "）"),
          ("h_tax", "所得稅費用", 6.532, 7.933, 8.565, "Verified", S3),
          ("h_nci", "少數股東損益", 0.025, 0.220, 0.575, "Verified", S3),
          ("h_ni", "歸屬母公司淨利", 33.720, 38.537, 43.945, "Verified", S3),
          ("h_eps", "基本 EPS（元）", 4.93, 5.44, 5.80, "Verified", S3),
          ("h_da", "折舊和攤銷（現金流量表補充資料）", NA, 7.824, 9.340, "Verified", AR25 + "：7,823,840／9,339,695 千元；FY2023 全口徑未找到（固定資產折舊 3.70＋無形資產攤銷 1.17 只是部分）"),
          ("h_cx", "購建固定資產、無形資產和其他長期資產支付的現金", 6.314, 7.840, 11.142, "Verified", S3),
          ("h_seg_home", "智能家居業務 營收", 246.351, 269.532, 299.927, "Verified", "營業收入構成（分產品）：" + S3),
          ("h_seg_b2b", "商業及工業解決方案 營收", 97.781, 104.496, 122.753, "Verified", "營業收入構成（分產品）：" + S3),
          ("h_s_bld", "子列：樓宇科技（FY2023–24 舊名智能建築科技）", 25.914, 28.470, 35.791, "Verified", S3),
          ("h_s_robo", "子列：機器人與自動化", 31.053, 28.701, 31.011, "Verified", S3),
          ("h_s_ind", "子列：工業技術（2025 年新分類）", NA, 24.702, 27.232, "Verified", AR25 + "（FY2024 為新分類重編值）；FY2023 新分類值未找到（舊分類新能源與工業技術 27.874）"),
          ("h_s_inno", "子列：其他創新業務（2025 年新分類）", NA, 22.624, 28.719, "Verified", AR25 + "（FY2024 為新分類重編值）；FY2023 新分類值未找到（舊分類其他業務 12.940）"),
          ("h_seg_oth", "其他 營收", 27.905, 33.121, 33.772, "Verified", "營業收入構成（分產品）：" + S3),
          ("h_robo_cogs", "機器人與自動化 營業成本", NA, 22.388, 24.404, "Verified", AR25 + "；FY2023 未找到")]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, nu(src))
        dn(k + "_23", f"Hist!$B${i}"); dn(k + "_24", f"Hist!$C${i}"); dn(k + "_25", f"Hist!$D${i}")
    H.column_dimensions["A"].width = 50

    # ---------------- Q（官方分部與子列實績） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 官方營收構成（年報「營業收入構成」分產品：智能家居業務、商業及工業解決方案、其他；商業及工業解決方案之下四條子列）與分部利潤（十億元）"
    hdr(Q, 2, ["項目", "FY2023", "FY2024", "FY2025", "2026 年 1–9 月", "標記", "來源", "來源誘因"])
    QD = [("智能家居業務 營收", 246.351, 269.532, 299.927, "未揭露"), ("商業及工業解決方案 營收", 97.781, 104.496, 122.753, "未揭露"),
          ("子列：樓宇科技", 25.914, 28.470, 35.791, 30.9), ("子列：機器人與自動化", 31.053, 28.701, 31.011, 24.9),
          ("子列：工業技術", "未找到", 24.702, 27.232, 18.3), ("子列：其他創新業務", "未找到", 22.624, 28.719, "未揭露"),
          ("其他 營收", 27.905, 33.121, 33.772, "未揭露"), ("營業收入（合併）", 372.037, 407.150, 456.452, 367.365)]
    for i, row in enumerate(QD, 3):
        Q.cell(i, 1, row[0])
        for j, v in enumerate(row[1:]):
            c = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
        Q.cell(i, 6, "Verified"); Q.cell(i, 7, AR24 + "；" + AR25 + "；" + Q326 + (("；1–9 月欄為 Interested-party：" + Q3SEG) if row[0] in ("子列：樓宇科技", "子列：工業技術") else ""))
    q = 3 + len(QD)
    Q.cell(q, 1, "檢查：分部合計 − 合併營收（應為 0）")
    for c in "BCD": Q[f"{c}{q}"] = f"=ROUND({c}3+{c}4+{c}9-{c}10,2)"
    Q.cell(q, 6, "Derived"); Q.cell(q, 7, "三分部 − 合併；±0.003 為千元捨入"); q += 1
    Q.cell(q, 1, "檢查：商業及工業解決方案子列合計 − 分部（應為 0）")
    for c in "CD": Q[f"{c}{q}"] = f"=ROUND({c}5+{c}6+{c}7+{c}8-{c}4,2)"
    Q.cell(q, 6, "Derived"); Q.cell(q, 7, "FY2023 新分類子列未找到（舊分類：新能源與工業技術 27.874＋其他業務 12.940＋智能建築科技 25.914＋機器人與自動化 31.053＝97.781）"); q += 1
    QO = [("分部利潤：智能家居業務（利潤總額口徑）", "未找到", 28.715, 37.130), ("分部利潤：樓宇科技", "未找到", 5.050, 4.504), ("分部利潤：工業技術", "未找到", 4.641, 5.088),
          ("分部利潤：其他分部及未分配", "未找到", 2.892, 2.604), ("利潤總額（合併）", 40.277, 46.690, 53.085),
          ("機器人與自動化毛利率", "未找到", "=1-22.388/28.701", "=1-24.404/31.011"), ("機器人與自動化占合併營收", "=B6/B10", "=C6/C10", "=D6/D10")]
    for row in QO:
        Q.cell(q, 1, row[0])
        for j, v in enumerate(row[1:]):
            c = Q.cell(q, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
            elif isinstance(v, str) and v.startswith("="): c.number_format = "0.0%"
        if "毛利率" in row[0] or "占合併" in row[0]: Q.cell(q, 6, "Derived"); Q.cell(q, 7, "由年報營收與營業成本相除")
        else: Q.cell(q, 6, "Verified"); Q.cell(q, 7, AR25 + "（分部資訊附註）")
        q += 1
    Q.cell(q, 1, "註：年報分部資訊附註列出的四項分部利潤合計（FY2025 49.33、FY2024 41.30）與利潤總額差 3.76／5.39，機器人與自動化列在「其他分部」或另列，本輪未能確認（未找到機器人與自動化分部利潤）。KUKA 集團 EBIT：2023 1.582 億歐元、2024 0.765 億歐元（KUKA 新聞稿）；2025 未找到。2026 年 1–9 月：機器人與自動化 249 億元（+10%）見第三季報；樓宇科技 309 億元（+10%）、工業技術 183 億元（−13%）取自券商轉述的公司數字；智能家居與其他創新業務未找到。")
    Q.column_dimensions["A"].width = 50

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：命題模組（機器人與自動化＝線 3 全球裝機年增 × 份額與價格）→ 官方分部（智能家居業務、商業及工業解決方案與四條子列、其他）→ 標準損益表（中國企業會計準則；營業利益＝核心營業利益）→ 現金流（十億元；FY2023–FY2025 實績、FY2026＝1–9 月實績＋第四季假設、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = ["seg_home", "s_bld", "s_robo", "s_ind", "s_inno", "seg_b2b", "seg_oth", "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "op", "opm",
            "op_robo", "op_core", "mrg_core", "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig", "da", "cx", "dwc", "fcff", "div", "fcfad", "fcfad_x",
            "instg", "robsh", "robop", "rmrg", "rob_da", "rob_cx", "rob_dwc", "rob_fcff"]
    LAB = ["營收：智能家居業務（官方分部）", "子列：樓宇科技（商業及工業解決方案之下）", "子列：機器人與自動化（商業及工業解決方案之下；命題模組）", "子列：工業技術（商業及工業解決方案之下）",
           "子列：其他創新業務（商業及工業解決方案之下）", "營收：商業及工業解決方案（官方分部）", "營收：其他（官方分部；原材料銷售等）",
           "營收（合併）", "檢查：分部合計 − 合併營收", "檢查：子列合計 − 商業及工業解決方案", "營收年增率", "營業成本", "毛利", "毛利率",
           "營業費用（稅金及附加＋銷售＋管理＋研發）", "營業利益", "營業利益率", "分部營業利益：機器人與自動化（Assumed 利益率）", "分部營業利益：機器人以外各分部合計",
           "機器人以外各分部營業利益率", "業外：財務收入、投資收益、公允價值變動與其他收益等（其他收入淨額）", "稅前利益（利潤總額）", "所得稅", "稅後淨利（含少數股東）", "少數股東損益",
           "稅後淨利（歸屬母公司）", "淨利率", "股數（百萬股）", "EPS（基本，元）", "淨利年增率", "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）",
           "股利", "自由現金流扣股利（收支關卡用）", "參考：自由現金流扣股利＋稅後業外（不進收支關卡）", "參考：全球工業機器人裝機年增（線 3）", "參考：機器人與自動化占合併營收",
           "參考：機器人與自動化占合併營業利益", "參考：機器人與自動化營業利益率", "參考：機器人與自動化折舊攤銷", "參考：機器人與自動化資本支出", "參考：機器人與自動化營運資金增加",
           "參考：機器人與自動化 FCFF（進實體 AI 分部 DCF）"]
    assert len(KEYS) == len(LAB)
    SUBK = ["s_bld", "s_robo", "s_ind", "s_inno"]
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            subsum = "+".join(cell(k) for k in SUBK)
            yy = str(y)[2:]; py = str(y - 1)[2:]
            if y <= 2025:
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("opex", "opex"), ("op", "op"), ("fin", "nonop"), ("pbt", "pbt"), ("tax", "tax"),
                              ("nci", "nci"), ("ni", "ni"), ("eps", "eps"), ("da", "da"), ("cx", "cx"), ("seg_home", "seg_home"), ("seg_b2b", "seg_b2b"),
                              ("s_bld", "s_bld"), ("s_robo", "s_robo"), ("s_ind", "s_ind"), ("s_inno", "s_inno"), ("seg_oth", "seg_oth")):
                    w(k, f"=h_{hk}_{yy}")
                w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}")
                w("cont", f"={cell('pbt')}-{cell('tax')}"); w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", f"={cell('ni')}/{cell('eps')}*1000")
                w("chk1", f"=ROUND({cell('seg_home')}+{cell('seg_b2b')}+{cell('seg_oth')}-{cell('rev')},2)")
                w("chk2", f'=IF(ISNUMBER({cell("s_ind")}),ROUND({subsum}-{cell("seg_b2b")},2),"未找到")')
                w("robsh", f"={cell('s_robo')}/{cell('rev')}")
                if y == 2023:
                    w("gr", "未取得（FY2022 未查）"); w("nig", "未取得（FY2022 未查）")
                else:
                    w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"={cell('ni')}/{prev('ni')}-1")
                if y == 2025:
                    w("rmrg", "=m_fy26_robo")
                continue
            if y == 2026:
                w("s_robo", "=h_s_robo_25*(1+g_fy26_robo)")
                for k, _n, code in SUBS:
                    if code != "robo": w(k, f"=h_{k}_25*(1+g_fy26_{code})")
                w("seg_oth", "=h_seg_oth_25*(1+g_fy26_oth)")
                w("rev", "=q9_rev+q4_rev_py*(1+q4_g)")
                w("seg_home", f"={cell('rev')}-({subsum})-{cell('seg_oth')}")
                w("op", "=q9_core+q4_rev_py*(1+q4_g)*q4_m")
                w("rmrg", "=m_fy26_robo")
                w("op_robo", f"={cell('s_robo')}*{cell('rmrg')}")
                w("op_core", f"={cell('op')}-{cell('op_robo')}")
                w("gp", f"=gm_fy26*{cell('rev')}"); w("opex", f"={cell('gp')}-{cell('op')}")
                w("fin", "=q9_pbt-q9_core+q4_nonop")
                w("nci", "=q9_nci+nci_fc/4")
                w("tax", f"=q9_tax+({cell('pbt')}-q9_pbt)*tax_w")
                w("dwc", "=dwc_fy26")
                w("rob_dwc", f"=robo_wc*({cell('s_robo')}-{prev('s_robo')})")
            else:
                w("instg", f"=inst_fy{yy}_{s}/inst_fy{py}_{s}-1")
                rx = f"*(1+rcyc_{s})*robx" if y == 2027 else ""
                w("s_robo", f"={prev('s_robo')}*(1+{cell('instg')})*(1+shr_{s}){rx}")
                for k, _n, code in SUBS:
                    if code != "robo": w(k, f"={prev(k)}*(1+g_{code}_{s})")
                w("seg_oth", f"={prev('seg_oth')}*(1+g_oth_{s})")
                w("seg_home", f"={prev('seg_home')}*(1+g_home_{s})")
                w("rev", f"={cell('seg_home')}+{cell('seg_b2b')}+{cell('seg_oth')}")
                w("rmrg", f"=m_fy26_robo+(mtgt_robo_{s}-m_fy26_robo)*{y - 2026}/6")
                w("op_robo", f"={cell('s_robo')}*{cell('rmrg')}")
                base = f"$F{R['mrg_core']}"
                w("op_core", f"=({base}+(mtgt_core_{s}-{base})*{y - 2026}/6+madj)*({cell('rev')}-{cell('s_robo')})")
                w("op", f"={cell('op_core')}+{cell('op_robo')}")
                w("opex", f"=$F{R['opex']}*(1+sga_el*({cell('rev')}/$F{R['rev']}-1))"); w("gp", f"={cell('op')}+{cell('opex')}")
                w("fin", "=nonop"); w("tax", f"={cell('pbt')}*tax_w"); w("nci", "=nci_fc")
                w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
                w("rob_dwc", f"=robo_wc*({cell('s_robo')}-{prev('s_robo')})")
            w("seg_b2b", f"={subsum}")
            if y == 2026: w("chk1", f"=ROUND({cell('seg_home')}+{cell('seg_b2b')}+{cell('seg_oth')}-{cell('rev')},6)")
            else: w("chk1", f"=ROUND({cell('seg_home')}+{cell('seg_b2b')}+{cell('seg_oth')}-{cell('rev')},6)")
            w("chk2", f"=ROUND({subsum}-{cell('seg_b2b')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("mrg_core", f"={cell('op_core')}/({cell('rev')}-{cell('s_robo')})")
            w("opm", f"={cell('op')}/{cell('rev')}")
            w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
            w("pbt", f"={cell('op')}+{cell('fin')}")
            w("cont", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('cont')}-{cell('nci')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", "=sh_v"); w("eps", f"={cell('ni')}/{cell('sh')}*1000")
            w("nig", f"={cell('ni')}/{prev('ni')}-1")
            w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("div", f"=pay_r*{cell('ni')}")
            w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("fcfad_x", f"={cell('fcfad')}+{cell('fin')}*(1-tax_w)")
            w("robsh", f"={cell('s_robo')}/{cell('rev')}")
            w("robop", f"={cell('op_robo')}/{cell('op')}")
            w("rob_da", f"=robo_da*{cell('s_robo')}"); w("rob_cx", f"=robo_cx*{cell('s_robo')}")
            w("rob_fcff", f"=MAX(0,{cell('op_robo')})*(1-tax_w)+{cell('rob_da')}-{cell('rob_cx')}-{cell('rob_dwc')}")
        P.cell(R["instg"], 2, "FY2023–FY2026 不用（FY2026 起點取 1–9 月實績年增）")
        P.cell(R["seg_home"], 2, "FY2026＝全年營收錨點 − 其他分部（殘差）；FY2027 起＝前一年 ×(1＋年增)")
        P.cell(R["s_robo"], 2, "命題模組：FY2026＝FY2025 ×(1＋1–9 月年增假設)；FY2027 起＝前一年 × 線 3 裝機年增 ×(1＋份額與價格)，FY2027 另乘循環偏離")
        P.cell(R["rev"], 2, "FY2026＝1–9 月實績 ＋ 2025 年第四季 ×(1＋年增)；FY2027 起＝分部合計")
        P.cell(R["op"], 2, "核心營業利益（不含財務收入、投資收益、公允價值變動與其他收益）；FY2026＝1–9 月實績 ＋ 第四季營收 × 第四季利益率")
        P.cell(R["op_robo"], 2, "公司不揭露；營收 × Assumed 利益率（FY2026 起點線性收斂到 FY2032）")
        P.cell(R["gp"], 2, "FY2026＝毛利率假設 × 營收；FY2027 起＝營業利益 ＋ 營業費用（拆分用）")
        P.cell(R["fin"], 2, "FY2026＝1–9 月業外 ＋ 第四季假設；FY2027 起＝Assumed")
        P.cell(R["tax"], 2, "FY2026＝1–9 月實績 ＋ 第四季稅前 × 有效稅率；FY2027 起＝稅前 × 有效稅率")
        P.cell(R["sh"], 2, "FY2023–25＝淨利 ÷ EPS；FY2026 起＝評價日股數（含稀釋）")
        P.cell(R["fcff"], 2, "NOPAT＝核心營業利益 ×(1 − 有效稅率)；不含財務收入（淨現金另計）")
        P.cell(R["div"], 2, "配息率 × 歸屬母公司淨利；回購不計")
        P.cell(R["fcfad_x"], 2, "只作對照：美的股利有一部分由利息與投資收益支應")
        for k in ("gr", "gm", "opm", "nim", "nig", "instg", "robsh", "robop", "mrg_core", "rmrg"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 60; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")
        dn(f"pl_robo_{s}", f"PL!$C${PR[s]['s_robo']}:$L${PR[s]['s_robo']}")

    # ---------------- DCF（實體 AI 分部：機器人與自動化） ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 實體 AI 分部（機器人與自動化，KUKA）標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），折現率＝集團 WACC＋分部溢酬，評價日 2026-09-30，明確期 FY2027–FY2032（期中慣例），終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (折現率 − g)；企業價值推到目標時點"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（十億元）"; D["B4"] = "=px*sh_v/1000"
    D["A5"] = "負債 D（有息負債＋租賃）"; D["B5"] = "=debt_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "集團 WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "實體 AI 分部折現率＝集團 WACC＋分部溢酬"; D["B9"] = "=wacc+rp_robo"; dn("wacc_robo", "DCF!$B$9")
    D["A10"] = "RONIC"; D["B10"] = "=wacc_robo+ronic_sp"; dn("ronic", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"
    D["B11"] = "=ROUND(((px*sh_v/1000)*(rf+beta*(erp+crp))+debt_v*kd*(1-tax_w))/((px*sh_v/1000)+debt_v)+wacc_adj-wacc,9)"
    for rr_ in range(3, 11): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9, 10) else "#,##0.0"
    DR = {}; rr = 13
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（機器人與自動化營業利益）", "NOPAT", "＋折舊攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op_robo']}"; D[f"{c}{b+1}"] = f"=MAX(0,{c}{b})*(1-tax_w)"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['rob_da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['rob_cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['rob_dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['rob_fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},9)"
            D[f"{c}{b+7}"] = f"=stub_frac+0.5+{j}"; D[f"{c}{b+8}"] = f"=1/(1+wacc_robo)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc_robo-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc_robo)^(stub_frac+6)"),
                 ("企業價值 EV（評價日，十億元）", f"=B{t}+B{t+3}"),
                 ("企業價值推到目標時點（×(1＋折現率)^t）", f"=B{t+4}*(1+wacc_robo)^t_tgt"),
                 ("每股（目標時點，未扣控股折價，元）", f"=B{t+5}/sh_v*1000"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+7}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(折現率 − g) 的企業價值推到目標時點", f"=(B{t}+G{b+5}*(1+g_tv)/(wacc_robo-g_tv)/(1+wacc_robo)^(stub_frac+6))*(1+wacc_robo)^t_tgt")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(evt=t + 5, ev=t + 4, tvs=t + 7, alt=t + 10, chk=b + 6, ps=t + 6)
        dn(f"robo_ev_{s}", f"DCF!$B${t+5}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- GDCF（整家公司 DCF） ----------------
    GD = wb.create_sheet("GDCF")
    GD["A1"] = "GDCF — 整家公司 FCFF 折現（v0.2 新增的交叉方法）：FCFF 取 PL 頁（NOPAT＋折舊 − 資本支出 − 營運資金增加，含機器人），折現率＝集團 WACC，評價日 2026-09-30，明確期 FY2027–FY2032（期中慣例），終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)、RONIC＝WACC＋ronic_sp；加淨現金與長期投資、扣少數股東，推到目標時點並扣期間股利。2026 年第四季現金流不計（保守）"
    GR = {}; rr = 3
    for s in SC:
        R = PR[s]; GD.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(GD, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        for i, l in enumerate(["FCFF（整家公司）", "折現因子", "現值"]): GD.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            GD[f"{c}{b}"] = f"=PL!{pc}{R['fcff']}"; GD[f"{c}{b+1}"] = f"=1/(1+wacc)^(stub_frac+0.5+{j})"; GD[f"{c}{b+2}"] = f"={c}{b}*{c}{b+1}"
        t = b + 3
        nop = f"PL!L{R['op']}*(1-tax_w)"
        for i, (l, f) in enumerate([("明確期現值合計", f"=SUM(B{b+2}:G{b+2})"),
                 ("終值現值", f"=IF(gtv_alt=1,G{b}*(1+g_tv)/(wacc-g_tv),{nop}*(1+g_tv)*(1-g_tv/(wacc+ronic_sp))/(wacc-g_tv))/(1+wacc)^(stub_frac+6)"),
                 ("企業價值 EV（評價日，十億元）", f"=B{t}+B{t+1}"),
                 ("終值占 EV", f"=IF(B{t+2}>0,B{t+1}/B{t+2},0)"),
                 ("＋淨現金與長期投資 − 少數股東權益", "=cash_k*(cash_v+tfa_v+cnca_v+onca_v-restr_v)-debt_v+inv_v-mi_v"),
                 ("股權價值（評價日，十億元）", f"=B{t+2}+B{t+4}"),
                 ("每股（評價日，元）", f"=MAX(0,B{t+5}/sh_v*1000)"),
                 ("評價日至目標時點間股利（FY2026 盈餘 × 配息率，元）", f"=PL!F{R['eps']}*pay_r"),
                 ("推到目標時點的每股價值（×（1＋ke）^t − 期間股利，元）", f"=MAX(0,B{t+6}*(1+ke)^t_tgt-B{t+7})")]):
            GD.cell(t + i, 1, l); GD.cell(t + i, 2, f); GD.cell(t + i, 2).number_format = "0.0%" if i == 3 else "#,##0.00"
        for i in (b, b + 2):
            for c in "BCDEFG": GD[f"{c}{i}"].number_format = "#,##0.0"
        for c in "BCDEFG": GD[f"{c}{b+1}"].number_format = "0.000"
        GR[s] = dict(v=t + 8, ev=t + 2, tvs=t + 3); rr = t + 11
    GD.column_dimensions["A"].width = 60

    # ---------------- Val（分部加總、本益比、整家 DCF） ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 加權目標價＝整家公司 DCF 50%（GDCF 頁）＋ Comparable 50%（分部加總與家電同業本益比各半；v0.2 起）。分部加總（第五批補充第 2 節）：實體 AI 分部（機器人與自動化）DCF ＋ 機器人以外分部 EV/EBIT × FY2027 核心營業利益 ＋ 長期投資（帳面）＋ 淨現金 − 少數股東權益（帳面）− 控股折價；三情境 25／50／25；混用時點：實體 AI 分部 EV 推到目標時點、淨現金與投資為 2026-09-30 帳面、其他分部用 FY2027 EBIT；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note="", wsum=True):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        if wsum: V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    B_ = PR["B"]
    r_robo = vrow("實體 AI 分部（機器人與自動化）DCF 企業價值，推到目標時點（十億元）", [f"=robo_ev_{s}" for s in SC], "DCF 頁；折現率＝集團 WACC＋分部溢酬")
    r_m = vrow("機器人以外分部 EV/EBIT 倍數", [f"=(evm_{s}+evm_adj)*rel_k" for s in SC], "海爾智家、格力電器（2026-09-24 至 09-30 報價）與美的自身（現價）的真實倍數，低／中／高對應情境 C／B／A")
    r_e = vrow("機器人以外分部 FY2027 核心營業利益（十億元）", [f"=PL!G{PR[s]['op_core']}" for s in SC], "取用年度 FY2027（目標時點 2027 年底落在該年度內）")
    r_oth = vrow("機器人以外分部企業價值（十億元）", [f"={L}{r_m}*{L}{r_e}" for L in "BCD"])
    r_inv = vrow("長期投資（帳面值；十億元）", ["=inv_v"] * 3, "長期股權投資＋其他非流動金融資產")
    r_nc = vrow("淨現金（現金類資產 × 計入比例 − 有息負債與租賃；十億元）", ["=cash_k*(cash_v+tfa_v+cnca_v+onca_v-restr_v)-debt_v"] * 3, "2026-09-30；現金類＝貨幣資金＋交易性金融資產＋一年內到期的非流動資產＋其他非流動資產 − 受限資金（2025 年報代理）")
    r_mi = vrow("減：少數股東權益（帳面值；十億元）", ["=-mi_v"] * 3)
    r_hd = vrow("減：控股折價（× 分部價值與長期投資合計；十億元）", [f"=-hold_d*({L}{r_robo}+{L}{r_oth}+{L}{r_inv})" for L in "BCD"], "Assumed；基準 5%（0–15%）")
    r_eq = vrow("股權價值合計（十億元）", [f"={L}{r_robo}+{L}{r_oth}+{L}{r_inv}+{L}{r_nc}+{L}{r_mi}+{L}{r_hd}" for L in "BCD"])
    r_tps = vrow("其中：各情境分部加總每股價值（元）", [f"={L}{r_eq}/sh_v*1000" for L in "BCD"], "Comparable 的一半")
    r_pr = vrow("其中：實體 AI 分部每股（扣控股折價，元）", [f"={L}{r_robo}*(1-hold_d)/sh_v*1000" for L in "BCD"])
    r_po = vrow("其中：機器人以外分部每股（扣控股折價，元）", [f"={L}{r_oth}*(1-hold_d)/sh_v*1000" for L in "BCD"])
    r_pc = vrow("其中：淨現金、長期投資與少數股東每股（元）", [f"=({L}{r_nc}+{L}{r_inv}*(1-hold_d)+{L}{r_mi})/sh_v*1000" for L in "BCD"])
    r_ck = vrow("檢查：每股三項合計 − 每股價值（應為 0）", [f"=ROUND({L}{r_pr}+{L}{r_po}+{L}{r_pc}-{L}{r_tps},9)" for L in "BCD"], "", wsum=False)
    r_gd = vrow("DCF 情境價值（整家公司 FCFF，推到目標時點，元）", [f"=GDCF!B{GR[s]['v']}" for s in SC], "GDCF 頁；折現率＝集團 WACC")
    r_e28 = vrow("FY2028 EPS（模型，元）", [f"=PL!H{PR[s]['eps']}" for s in SC], "目標時點後 12 個月的前瞻 EPS")
    r_pev = vrow("同業本益比法：前瞻本益比 × FY2028 EPS（元）", [f"=MAX(0,{L}{r_e28}*pem_{s}*rel_k)" for L, s in zip("BCD", SC)], "格力、海爾、海信家電中位數（10 月底報價）與美的自身（現價）")
    r_cp = vrow("Comparable 情境目標價（分部加總 ×（1 − w_pe）＋ 本益比法 × w_pe，元）", [f"=(1-w_pe)*{L}{r_tps}+w_pe*{L}{r_pev}" for L in "BCD"])
    r_wt = vrow("各情境目標價（DCF × w ＋ Comparable ×（1 − w），元）", [f"=w_dcf*{L}{r_gd}+(1-w_dcf)*{L}{r_cp}" for L in "BCD"])
    for rr_ in (r_gd, r_e28, r_pev, r_cp, r_wt):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.00"
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcfT = one("DCF 目標價（情境加權；整家公司 FCFF，元）", f"=E{r_gd}")
    r_cmpT = one("Comparable 目標價（情境加權；分部加總與同業本益比各半，元）", f"=E{r_cp}")
    r_sotp = one("其中：分部加總每股價值（情境加權，元；前版唯一方法）", f"=E{r_tps}")
    r_peT = one("其中：同業本益比法（情境加權，元）", f"=E{r_pev}")
    r_tp = one("加權目標價（元；DCF 與 Comparable 加權）", f"=E{r_wt}"); dn("tp", f"Val!$B${r_tp}")
    r_robt = one("實體 AI 分部（機器人與自動化）每股價值（情境加權，元）", f"=E{r_pr}")
    r_otht = one("機器人以外分部（EV/EBIT）每股價值（情境加權，元）", f"=E{r_po}")
    r_cnt = one("淨現金、長期投資與少數股東每股（情境加權，元）", f"=E{r_pc}")
    r_cons = one("市場共識目標價（賣方 23 位平均；資料商 2026-09-27 頁面）", "=cons_tp", "只作對照（Interested-party；第三季報前）")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 FCFF 扣股利合計（集團；十億元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")   # 補充 7：跨頁範圍只在開頭寫工作表名
    V.cell(vr, 6, "PL 頁 FY2026–FY2030 五格相加（F 到 J 欄）")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gchk = one("檢查：收支關卡情境 B − PL 頁 FY2026–FY2030 五格逐格相加（應為 0）",
                 f"=ROUND(C{r_gate}-(" + "+".join(f"PL!{c}{B_['fcfad']}" for c in "FGHIJ") + "),9)", "補充工作單第 7 點的自我檢查")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_gx = one("參考：收支關卡另算（FCFF 扣股利＋稅後業外；情境 B）", f"=SUM(PL!F{B_['fcfad_x']}:J{B_['fcfad_x']})", "不進判定；美的的利息與投資收益不在 FCFF 內")
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0.00"))&"／"&TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-9))))),"#,##0.00")', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_pd1 = one("期間：模型折現（評價日 2026-09-30 → 目標時點，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("集團 WACC／ke／實體 AI 分部折現率／g", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(wacc_robo,"0.00%")&"／"&TEXT(g_tv,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2028 EPS", f"=B{r_tp}/PL!H{B_['eps']}", "分母：模型情境 B FY2028 EPS")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{B_['eps']}", "分母：模型情境 B FY2027")
    r_evx = one("現價隱含機器人以外分部 EV/EBIT（只用分部加總、其他項目照情境 B）", f"=(px*sh_v/1000-C{r_nc}-C{r_inv}*(1-hold_d)-C{r_mi}-C{r_robo}*(1-hold_d))/(1-hold_d)/C{r_e}", "閉式換算（只動倍數、不計 DCF 與本益比法）")
    r_pb = one("現價 ÷ 每股淨資產（2026-09-30）", "=px/(bv_v/sh_v*1000)", "只作對照")
    r_tvb = one("實體 AI 分部 DCF 終值占 EV（情境 B）", f"=DCF!B{DR['B']['tvs']}", "超過 80% 時在報告標示")
    r_rob1 = one("實體 AI 分部（機器人與自動化）占 FY2025 合併營收", f"=PL!E{B_['robsh']}", "實績")
    r_rob1b = one("實體 AI 分部占 FY2026 合併營收（情境 B）", f"=PL!F{B_['robsh']}", "FY2026＝1–9 月實績＋第四季假設")
    r_rob2 = one("實體 AI 分部占估值比重（扣折價後分部價值 ÷ 股權價值合計，情境加權）", f"=E{r_robo}*(1-hold_d)/E{r_eq}")
    r_rob3 = one("實體 AI 分部占營業價值比重（÷ 分部價值合計，情境加權）", f"=E{r_robo}/(E{r_robo}+E{r_oth})")
    r_rob4 = one("實體 AI 分部價值由情境 C 到情境 A 的每股變動（元）", f"=B{r_pr}-D{r_pr}")
    r_rob5 = one("同上，經 Comparable 權重後占加權目標價（不含對整家 DCF 的影響）", f"=B{r_rob4}*(1-w_dcf)*(1-w_pe)/B{r_tp}")
    r_rob6 = one("實體 AI 分部占情境 B FY2027 合併營業利益", f"=PL!G{B_['robop']}")
    for rr_ in [r_up, r_rob1, r_rob1b, r_rob2, r_rob3, r_rob5, r_rob6, r_tvb]: V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_robo, r_e, r_oth, r_inv, r_nc, r_mi, r_hd, r_eq):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.0"
    for rr_ in (r_tps, r_pr, r_po, r_pc):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.00"
    for rr_ in (r_tp, r_robt, r_otht, r_cnt, r_dcfT, r_cmpT, r_sotp, r_peT): V[f"B{rr_}"].number_format = "#,##0.00"
    vr += 1
    V.cell(vr, 1, "分部表（情境 B；第五批補充第 2 節）").font = BOLD; vr += 1
    hdr(V, vr, ["分部或項目", "價值（十億元，情境 B）", "占股權價值合計", "方法", "來源標記", "說明"]); r_th = vr; vr += 1
    seg_rows = [("機器人與自動化（KUKA；實體 AI 分部）", f"=C{r_robo}", "DCF（FCFF；集團 WACC＋分部溢酬）", "Assumed", "營收讀線 3 裝機（Derived）；利益率 Assumed"),
                ("機器人以外分部（智能家居、樓宇科技、工業技術、其他創新、其他）", f"=C{r_oth}", "EV/EBIT × FY2027 核心營業利益", "Analogy", "倍數取海爾智家（2026-09-30）；營業利益 Derived"),
                ("長期投資", f"=C{r_inv}", "帳面值", "Verified", "2026-09-30 帳面"),
                ("淨現金", f"=C{r_nc}", "帳面 × 計入比例 − 有息負債", "Assumed", "帳面 Verified；計入比例 Assumed"),
                ("少數股東權益", f"=C{r_mi}", "帳面值", "Verified", ""),
                ("控股折價", f"=C{r_hd}", "分部與投資合計 × 5%", "Assumed", "區間 0–15%"),
                ("股權價值合計", f"=C{r_eq}", "加總", "Derived", "")]
    r_ts = vr
    for lab, f, m, tg, note in seg_rows:
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 3, f"=B{vr}/$B${r_ts + len(seg_rows) - 1}"); V.cell(vr, 4, m); V.cell(vr, 5, tg); V.cell(vr, 6, note)
        V[f"B{vr}"].number_format = "#,##0.0"; V[f"C{vr}"].number_format = "0.0%"; vr += 1
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, robt=r_robt, otht=r_otht, cnt=r_cnt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, tps=r_tps, robo=r_robo, m=r_m, e=r_e, oth=r_oth,
              inv=r_inv, nc=r_nc, mi=r_mi, hd=r_hd, eq=r_eq, pr=r_pr, po=r_po, pc=r_pc, pd1=r_pd1, pd2=r_pd2, pe=r_pe, pe1=r_pe1, evx=r_evx, gj=r_gj, cons=r_cons, wk=r_wk, gx=r_gx, dcfT=r_dcfT, cmpT=r_cmpT, sotp=r_sotp, peT=r_peT, gd=r_gd, pev=r_pev, cp=r_cp, wt=r_wt, e28=r_e28,
              rob1=r_rob1, rob1b=r_rob1b, rob2=r_rob2, rob3=r_rob3, rob4=r_rob4, rob5=r_rob5, rob6=r_rob6, pb=r_pb, tvb=r_tvb, gchk=r_gchk, th=r_th, ts=r_ts, px=r_px)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與 1–9 月實績、市場共識對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "實績或共識", "差", "說明"])
    rc = [("FY2026 營收 vs 1–9 月實績 ÷ 前一年 1–9 月占全年比例（年化推算）", f"=PL!F{B_['rev']}", "=q9_rev/(q9_rev_py/h_rev_25)", "年化推算＝367.4 ÷ (363.1 ÷ 456.5)；只作量級核對"),
          ("FY2026 機器人與自動化營收 vs 1–9 月實績 ÷ 集團前一年 1–9 月占全年比例", f"=PL!F{B_['s_robo']}", "=q9_robo/(q9_rev_py/h_rev_25)", "前一年 1–9 月機器人營收未取得，改用集團季節性年化（Derived；只作量級核對）"),
          ("FY2026 歸屬母公司淨利 vs 1–9 月實績", f"=PL!F{B_['ni']}", "=q9_ni", "差＝模型第四季淨利（2025 年第四季 6.06）"),
          ("FY2026 EPS（模型 B）vs 資料商隱含 NTM EPS（2026-09）", f"=PL!F{B_['eps']}", "=82.65/ref_pe_md", "資料商前瞻 P/E 12.92、股價 82.65（2026-09-24）；第三季報前，只作歷史對照"),
          ("FY2027 營收（模型 B）vs 券商下修後預測（2026-11-10）", f"=PL!G{B_['rev']}", 476.0, "券商 26Q3 點評研報（2026-11-10，網址見 Sources 頁）；前值 515.1，第三季後下修 8%"),
          ("FY2027 歸屬母公司淨利（模型 B）vs 券商預測（2026-11-10）", f"=PL!G{B_['ni']}", 49.0, "同上；模型較低，因 FY2027 起不延續 2026 年的公允價值變動收益"),
          ("加權目標價 vs 賣方平均目標價", "=tp", "=cons_tp", "賣方 23 位平均（資料商 2026-09-27，第三季報前；只作歷史對照）"),
          ("現價隱含機器人以外分部 EV/EBIT vs 情境 B 倍數", f"=Val!B{r_evx}", "=evm_B", "閉式換算（只用分部加總）；反解見下")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置腳本批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 60; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（建置腳本以 LibreOffice 批次重算每一案例）；結果為常數快照"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，元）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，元）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.005,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "實體 AI 分部每股", "實體 AI 分部每股相對基準", "估值評等", "收支關卡（情境 B，十億元）"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["robo"]); SE.cell(sr, 7, (cs["robo"] / sens["base"]["robo"] - 1) if sens["base"]["robo"] else 0); SE.cell(sr, 8, cs["rt"]); SE.cell(sr, 9, cs.get("gate"))
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0.00"; SE[f"F{sr}"].number_format = "#,##0.00"; SE[f"I{sr}"].number_format = "#,##0.0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：毛利率與營業費用彈性的案例對目標價為零（營業利益另行推導，毛利與費用只是拆分）；業外與少數股東損益經由 EPS 影響本益比法；FY2026 營運資金只影響收支關卡（最右欄）；配息率影響收支關卡與整家 DCF 的期間股利。線 3 裝機的情境 B 列不另設區間（線模型低／高已作情境 C／A）。WACC 9% 一案：集團 WACC 設為 9%（實體 AI 分部折現率＝9%＋分部溢酬）。")
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型成品「下游取數」頁；與線模型不一致的自設值標明理由）；末段為大型集團說明（實體 AI 分部比重）"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    def lv(y, code): return LV[f"IR.inst.global.{y}.{code}"]
    rec = []
    for y in (2026, 2027, 2028, 2029, 2030, 2031, 2032):
        a, b_, c_ = lv(y, "lo"), lv(y, "base"), lv(y, "hi")
        rec.append((f"全球工業機器人裝機（含協作）{y}（低／基準／高）", "3", f"{a[0]/1e4:,.1f} 萬／{b_[0]/1e4:,.1f} 萬／{c_[0]/1e4:,.1f} 萬", "台", "IFR 新裝機口徑、日曆年",
                    f"{L3} 下游取數!E{a[1]}、E{b_[1]}、E{c_[1]}（ID IR.inst.global.{y}.lo／base／hi）", "Derived",
                    f"In inst_fy{str(y)[2:]}_C／_B／_A → PL 機器人與自動化營收（年增率）", "一致（照取；2026 只作 2027 年增的分母）"))
    cn = LV["IR.share.china_domestic.2025"]; cy = LV["IR.cycle.cn_prod.ytd_yoy"]; cc = LV["IR.inst.china.2025.base"]; jb = LV["IR.cycle.jara.b2b.latest"]
    rec += [("中國裝機國產品牌占比 2025", "3", f"{cn[0]:.0%}", "%", "IFR", f"{L3} 下游取數!E{cn[1]}（ID IR.share.china_domestic.2025）", "Verified", "shr_C 說明（未進公式）", "一致（只作情境 C 份額流失的依據）"),
            ("中國工業機器人裝機 2025", "3", f"{cc[0]:,.0f}", "台", "IFR", f"{L3} 下游取數!E{cc[1]}（ID IR.inst.china.2025.base）", "Verified", "未進公式（KUKA 中國收入占比未揭露，未拆中國／海外）", "一致"),
            ("中國工業機器人產量 2026 年 1–9 月年增", "3", f"{cy[0]:+.1%}", "%", "國家統計局產量口徑", f"{L3} 下游取數!E{cy[1]}（ID IR.cycle.cn_prod.ytd_yoy）", "Verified", "未進公式（對照機器人與自動化 1–9 月 +10%）", "一致"),
            ("JARA 最新季訂單 ÷ 生產", "3", f"{jb[0]:.2f}", "倍", "金額", f"{L3} 下游取數!E{jb[1]}（ID IR.cycle.jara.b2b.latest）", "Interested-party", "rcyc_A 說明（未進公式）", "一致"),
            ("機器人與自動化份額＋價格年變化（shr_A／B／C）", "3", "+2%／0%／−3%", "%/年", "自設", "線 3 無個別廠商份額變數", "Assumed", "PL 機器人與自動化營收", "自設（線模型無對應）"),
            ("FY2027 機器人與自動化循環偏離（rcyc_A／B／C）", "3", "+5%／0%／−8%", "%", "自設", "線 3 低情境沒有負成長年", "Assumed", "PL 機器人與自動化 FY2027", "不一致（自設）：單一公司需有循環下行情境"),
            ("FY2026 機器人與自動化營收年增（g_fy26_robo）", "3", "+10%（+5%～+13%）", "%", "公司 1–9 月實績", "第三季報：1–9 月 249 億元、+10%", "Assumed", "PL FY2026 機器人與自動化", "未讀線模型（以公司實績為起點）；線 3 基準 2026 全球裝機 +8.6%，方向一致"),
            ("每台機器人售價、KUKA 出貨台數", "3", "未找到", "台、元", "—", "公司不揭露台數；線 3 輸入頁的本體均價未用", "—", "未進公式", "未使用：機器人營收以金額年增推導，不拆台數 × 單價"),
            ("人形機器人相關變數", "4", "未使用", "—", "—", "—", "—", "無", "未使用：公司未揭露人形機器人營收或出貨（未找到）")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    m = 3 + len(rec) + 1
    RE.cell(m, 1, "大型集團說明（第五批補充第 2、3、5 點）").font = BOLD; m += 1
    divs = [("實體 AI 分部（機器人與自動化）占 FY2025 實績營收", f"=Val!B{r_rob1}", "Derived", "Val 頁", "年報：機器人與自動化 310.1 ÷ 合併 4,564.5 億元", "0.0%"),
            ("實體 AI 分部占 FY2026 營收（情境 B）", f"=Val!B{r_rob1b}", "Derived", "Val 頁", "1–9 月 249 億元 ÷ 3,673.6 億元", "0.0%"),
            ("實體 AI 分部占估值比重（扣折價後分部價值 ÷ 股權價值合計）", f"=Val!B{r_rob2}", "Derived", "Val 頁", "分部利益率為 Assumed（公司不揭露機器人與自動化利潤）", "0.0%"),
            ("實體 AI 分部占營業價值比重（÷ 分部價值合計，不含淨現金）", f"=Val!B{r_rob3}", "Derived", "Val 頁", "", "0.0%"),
            ("實體 AI 分部價值由情境 C 到情境 A 的每股變動（元）", f"=Val!B{r_rob4}", "Derived", "Val 頁", "其他分部與淨現金不變時", "0.00"),
            ("評等主要由哪個分部決定", f'="機器人以外分部（EV/EBIT 倍數 × FY2027 核心營業利益）與淨現金；實體 AI 分部只占估值約 "&TEXT(Val!B{r_rob2},"0.0%")', "Derived", "Val 頁", "評等不反映實體 AI 前景", "")]
    for lab, f, tg, wh, note, fmt in divs:
        RE.cell(m, 1, lab); RE.cell(m, 3, f); RE.cell(m, 7, tg); RE.cell(m, 8, wh); RE.cell(m, 9, note)
        if fmt: RE[f"C{m}"].number_format = fmt
        m += 1
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("國內家電需求與以舊換新補貼退坡（智能家居占營收約三分之二）", "是（g_home、mtgt_core 情境 C）", "情境 C：年增 1%、利益率收斂到 8.5%", "國家統計局家電零售、空調內銷量、公司季營收"),
             ("家電倍數（同業報價停在 9 月下旬至 10 月底）", "是（evm、pem 三情境，evm_adj）", "同業 EV/EBIT 取 9 月下旬、本益比取 10 月底報價，未隨股價更新；美的自身倍數隨現價更新", "海爾智家、格力電器、海信家電同日報價與前瞻盈餘"),
             ("現金類資產的可分配比例（營運資金為負）", "是（cash_k 0.7–1.0）", "淨現金約占股權價值三成以上", "合約負債、應付票據與帳款、定期存款餘額"),
             ("KUKA 歐美汽車產線投資循環與中國價格戰", "是（rcyc、shr、mtgt_robo 情境 C）", "情境 C：FY2027 −8%、份額價格 −3%/年、利益率 2.5%", "KUKA 年度財務、線 3 裝機與 JARA 受注"),
             ("美國關稅與海外工廠（海外營收約四成）", "否", "未逐年建模；缺關稅情境證據", "海外營收年增、美國關稅稅率"),
             ("匯率與財務費用（2026 年 1–9 月財務費用 4.1，前一年同期為收入 6.7）", "部分（nonop 7–13）", "業外只影響本益比法與收支關卡", "季度財務費用、匯兌損益"),
             ("大額併購（Arbonia、東芝電梯中國、Teka 等）", "否", "併購影響已在 FY2025 營收；未來併購無證據", "公司公告"),
             ("人形機器人與具身智能（公司宣布三年研發計畫）", "否", "公司未揭露相關營收（未找到）；不建子列", "產品發表與外銷訂單"),
             ("H 股與 A 股價差", "否", "以 A 股價格計全部股數；H 股價格未在收盤檔（0300.HK 未列）", "0300.HK 收盤")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([AR25, AR24, Q326, NBD, K36, KUKA24, SA_MD, SA_HR, SA_GR, SA_PEER, GTHT, YCL, S_RF, S_CRP, Q3SEG, EPSC,
                            L3 + "（下游取數、追蹤指標）", "physical_ai/map/profiles/000333.md（公司檔案；背景，數字未作依據）",
                            "physical_ai/sanhua/build_sanhua.py（券商 2027E EPS 6.57 元的轉述來源，未查核）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"美的集團 Midea Group（000333.SZ）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-24（最新財報：2026 年第三季報 2026-10-30；2025 年年報 2026-03-31）；成品日 2026-12-25；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.00")&" 元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：美的是以家電為主的集團（智能家居約占營收三分之二，另有樓宇科技、工業技術、其他創新業務），實體 AI 部分是全資子公司 KUKA 所在的機器人與自動化，只占營收約百分之七、利益率低；股價由家電本業的盈餘與倍數、以及大額淨現金決定，KUKA 的價值對每股影響有限"
    RD["A4"] = (f'="在家電等機器人以外分部 EV/EBIT "&TEXT(evm_B,"0.0")&" 倍（情境 B；海爾智家 9 月底倍數）、現金類資產計入 "&TEXT(cash_k,"0%")&"、機器人與自動化 FY2032 利益率 "&TEXT(mtgt_robo_B,"0.0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.00")&" 元（整家公司 DCF "&TEXT(Val!B{r_dcfT},"0.00")&"、分部加總 "&TEXT(Val!B{r_sotp},"0.00")&"、同業本益比 "&TEXT(Val!B{r_peT},"0.00")&"；權重 50%／25%／25%），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 FCFF 扣股利 "&TEXT(Val!C{r_gate},"#,##0.0")&" 十億元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 元。現價隱含機器人以外分部 EV/EBIT "&TEXT(Val!B{r_evx},"0.0")&" 倍（只用分部加總、情境 B 其他項目不變）"'
    RD["A6"] = "失效條件（可觀察）：2027-03 年報 FY2026 核心營業利益率低於 9% 或智能家居營收年增轉負超過 3%；家電同業（海爾智家、格力電器）前瞻本益比明顯偏離 7.5–10 倍；定期存款與理財等現金類資產較 2026-09-30 減少三成以上；機器人與自動化全年營收年增低於 5%"
    RD["A7"] = (f'="大型集團（分部估值併回集團）：實體 AI 分部（機器人與自動化，KUKA）占 FY2025 營收 "&TEXT(Val!B{r_rob1},"0.0%")&"、占估值約 "&TEXT(Val!B{r_rob2},"0.0%")&"（占營業價值 "&TEXT(Val!B{r_rob3},"0.0%")&"）；實體 AI 分部價值由情境 C 到情境 A，每股價值變動 "&TEXT(Val!B{r_rob4},"0.00")&" 元（加權目標價的 "&TEXT(Val!B{r_rob5},"0.0%")&"）。評等主要由家電本業的現金流、折現率與同業倍數，以及淨現金決定，不反映實體 AI 前景。HTML 展示層見 dist/ 同名 .html"')
    RD["A8"] = (f'="命題回覆：問：家電本業與淨現金能否支持高於現價的價值？答：情境 B FY2027 EPS "&TEXT(PL!G{B_["eps"]},"0.00")&" 元，現價為其 "&TEXT(px/PL!G{B_["eps"]},"0.0")&" 倍；現價隱含機器人以外分部 EV/EBIT "&TEXT(Val!B{r_evx},"0.0")&" 倍，高於本模型情境 B 的 "&TEXT(evm_B,"0.0")&" 倍。問：KUKA 有多重要？答：機器人與自動化占估值約 "&TEXT(Val!B{r_rob2},"0.0%")&"，情境 A 與 C 相差每股 "&TEXT(Val!B{r_rob4},"0.00")&" 元（模型輸出，非獨立證據）。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    return "file://" + os.path.join(tempfile.gettempdir(), "lo_midea")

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
                subprocess.run(["pkill", "-f", "lo_midea"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, robo=V[f"B{VR['robt']}"].value, oth=V[f"B{VR['otht']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value,
             gate=V[f"C{VR['gate']}"].value, dcf=V[f"B{VR['dcfT']}"].value, cmp=V[f"B{VR['cmpT']}"].value, sotp=V[f"B{VR['sotp']}"].value, pe=V[f"B{VR['peT']}"].value, wt=[V[f"{c}{VR['wt']}"].value for c in "BCD"], wacc=wb["DCF"]["B7"].value)
    if DR:
        I = wb["In"]; w = {}; hd = None; sh = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "hold_d": hd = row[4]
            if row[0] == "sh_v": sh = row[4]
        # 終值替代法：只替換實體 AI 分部 EV
        alt = sum(w[s] * (wb["DCF"][f"B{DR[s]['alt']}"].value - wb["DCF"][f"B{DR[s]['evt']}"].value) for s in SC)
        d["alt_tp"] = d["tp"] + alt * (1 - hd) / sh * 1000 * 0.25
        d["alt_robo"] = d["robo"] + alt * (1 - hd) / sh * 1000
    return d

def run_cases(ovs):
    d = tempfile.mkdtemp(prefix="midea_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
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

DRV = {"q4_g": "2026 第四季營收年增", "q4_m": "2026 第四季核心營業利益率", "q4_nonop": "2026 第四季業外", "g_fy26_robo": "FY2026 機器人與自動化營收年增",
       "g_fy26_bld": "FY2026 樓宇科技營收年增", "g_fy26_ind": "FY2026 工業技術營收年增", "g_fy26_inno": "FY2026 其他創新業務營收年增", "g_fy26_oth": "FY2026「其他」營收年增",
       "gm_fy26": "FY2026 毛利率", "dwc_fy26": "FY2026 營運資金增加", "shr_B": "機器人份額＋價格年變化（情境 B）", "rcyc_B": "FY2027 機器人循環偏離（情境 B）",
       "robx": "機器人營收水準乘數", "m_fy26_robo": "FY2026 機器人與自動化利益率", "mtgt_robo_B": "機器人與自動化 FY2032 利益率（情境 B）", "robo_da": "機器人折舊 ÷ 營收",
       "robo_cx": "機器人資本支出 ÷ 營收", "robo_wc": "機器人營運資金 ÷ 營收增量", "rp_robo": "機器人折現率溢酬",
       "g_home_B": "智能家居營收年增（情境 B）", "g_bld_B": "樓宇科技營收年增（情境 B）", "g_ind_B": "工業技術營收年增（情境 B）", "g_inno_B": "其他創新業務營收年增（情境 B）",
       "g_oth_B": "「其他」營收年增（情境 B）", "mtgt_core_B": "機器人以外分部 FY2032 利益率（情境 B）", "madj": "機器人以外分部利益率額外調整", "sga_el": "營業費用彈性",
       "nonop": "業外（FY2027 起）", "tax_w": "有效稅率", "nci_fc": "少數股東損益", "fc_da": "折舊 ÷ 營收", "fc_cx": "資本支出 ÷ 營收", "fc_wc": "營運資金 ÷ 營收增量",
       "pay_r": "配息率", "cash_k": "現金類資產計入比例", "hold_d": "控股折價", "erp": "股權風險溢酬", "beta": "β", "g_cap": "永續成長率上限", "ronic_sp": "RONIC − 折現率",
       "wacc_adj": "WACC 調整", "evm_B": "機器人以外分部 EV/EBIT（情境 B）", "evm_adj": "EV/EBIT 倍數調整（三情境同動）",
       "w_dcf": "整家公司 DCF 權重", "w_pe": "Comparable 內本益比法權重", "pem_B": "家電同業前瞻本益比（情境 B）", "eps27_c": "美的 2027 年 EPS 券商預測（情境 A 自身本益比用）", "gtv_alt": "整家公司 DCF 終值替代法"}
BETA_B = max(1.0, statistics.median([0.67 * 0.48 + 0.33, 0.67 * statistics.median([0.45, 0.30]) + 0.33]))
CASES = [(r[0], DRV[r[0]]) for r in ROWS if r[0] != "sec" and (r[3] is not None or r[5] is not None)]


def solve_batch(key, lo, hi, targets):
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
        j = next(i for i in range(4) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def scan_names(path):
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names)
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return names, bad


def gate_check(path, VR, PR):
    wf = openpyxl.load_workbook(path); wv = openpyxl.load_workbook(path, data_only=True)
    out = []
    for j, s in enumerate(SC):
        c = "BCD"[j] + str(VR["gate"])
        f = wf["Val"][c].value; v = wv["Val"][c].value
        five = sum(wv["PL"][f"{L}{PR[s]['fcfad']}"].value for L in "FGHIJ")
        ok = (not re.search(r":[A-Za-z]+![A-Z]+\d+\)?$", f)) and (not re.search(r":PL\d+", f)) and re.search(r":\$?J\$?\d+\)$", f) is not None and abs(v - five) < 1e-6
        out.append((s, f, v, five, ok))
    return out


def main():
    px0 = in_val("px", "base")
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if k == "beta": v = BETA_B + (-0.3 if side == "lo" else 0.3)
            if v is None: continue
            b_ = in_val(k, "base")
            if not isinstance(b_, (int, float)): b_ = BETA_B if k == "beta" else None
            if b_ is not None and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    for tag, drv, st, k, ov in (("b616", "β 改回統計值 0.616（集團 WACC 約 4.9%）", "b_min＝0", "b_min", {"b_min": 0.0}),
                                ("m_sotp", "估值方法權重：只用分部加總（前版方法、新倍數）", "w_dcf＝0、w_pe＝0", "w_dcf w_pe", {"w_dcf": 0.0, "w_pe": 0.0}),
                                ("m_dcf", "只用整家公司 DCF", "w_dcf＝1", "w_dcf", {"w_dcf": 1.0}),
                                ("m_pe", "只用同業本益比", "w_dcf＝0、w_pe＝1", "w_dcf w_pe", {"w_dcf": 0.0, "w_pe": 1.0}),
                                ("evm_old", "EV/EBIT 改回前版假設 11／9／7 倍", "evm_A／B／C＝11／9／7", "evm_A evm_B evm_C", {"evm_A": 11.0, "evm_B": 9.0, "evm_C": 7.0}),
                                ("m_cmp", "只用同業倍數（分部加總與本益比各半，不計整家公司 DCF）", "w_dcf＝0", "w_dcf w_pe", {"w_dcf": 0.0}),
                                ("bear3", "偏空合併案：DCF 權重 30%、β 1.2、現金只計七成", "w_dcf＝0.3、beta＝1.2、cash_k＝0.7", "w_dcf beta cash_k", {"w_dcf": 0.3, "beta": 1.2, "cash_k": 0.7}),
                                ("prem", "同業倍數加三成溢價（基準本益比 10.4、EV/EBIT 10.5）", "pem_B＝10.4、evm_B＝10.5", "pem_B evm_B", {"pem_B": 10.4, "evm_B": 10.5}),
                                ("own_old", "美的自身倍數改回 9 月、10 月報價（10.5／12.0 倍）", "evm_A＝10.5、pem_A＝12.0", "evm_A pem_A", {"evm_A": 10.5, "pem_A": 12.0}),
                                ("gh_old", "成長改回前版（第四季 +2%、智能家居 5%／3.5%／1%、工業技術 +5%）", "q4_g、g_home、g_fy26_ind 前版值", "q4_g g_home_A g_home_B g_home_C g_fy26_ind", {"q4_g": 0.02, "g_home_B": 0.035, "g_home_C": 0.01, "g_fy26_ind": 0.05})):
        jobs.append((tag, ov)); meta.append((tag, drv, st, k))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    w9 = 0.09 - base["wacc"]
    r9 = run_cases([("w9", {"wacc_adj": w9})])["w9"]
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    cases.append(dict(drv="WACC 9%（集團 WACC＝9%；實體 AI 分部折現率＝9%＋分部溢酬）", set=f"wacc_adj＝{w9:.4f}", key="wacc_adj", **r9))
    up_ = base["alt_tp"] / px0 - 1
    cases.append(dict(drv="終值替代法（實體 AI 分部終值＝FCFF(FY2032)×(1＋g)÷(折現率 − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], robo=base["alt_robo"], oth=base["oth"], up=up_, rt=rating(up_), gate=base["gate"], wacc=base["wacc"]))
    for c in cases: print(c["key"], c["drv"], round(c["tp"], 2), c["rt"], round(c["gate"], 1))
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("wacc_adj", 0.0, -0.025, 0.06, "集團折現率的增減（影響整家公司 DCF 與實體 AI 分部；其他不變，整本重算）"),
                                    ("evm_adj", 0.0, -5.0, 25.0, "機器人以外分部 EV/EBIT 倍數比模型多出（三情境一起加，其他不變，整本重算）"),
                                    ("cash_k", 0.85, 0.0, 1.5, "現金類資產計入比例（其他不變）"),
                                    ("madj", 0.0, -0.05, 0.06, "FY2027 起機器人以外分部核心營業利益率額外調整（三情境同動）"),
                                    ("robx", 1.0, 0.05, 15.0, "機器人與自動化營收水準乘數（FY2027 起，三情境同動）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint(), w9=r9)
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    json.dump(revs, open(os.path.join(HERE, "revs.json"), "w"), ensure_ascii=False, indent=1)
    finalize(sens, revs)


def finalize(sens, revs):
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="mideaf_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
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
    json.dump(dict(company="midea", ticker="000333.SZ", model_sheet="Q",
                   official_segments=[dict(name=n, label=f"{n} 營收", period="FY2025 實績", value=v, unit="十億元", source=AR25)
                                      for n, v in (("智能家居業務", 299.927), ("商業及工業解決方案", 122.753), ("其他", 33.772))],
                   sublines=[dict(parent="商業及工業解決方案", labels=["子列：樓宇科技", "子列：機器人與自動化", "子列：工業技術", "子列：其他創新業務"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：商業及工業解決方案子列合計 − 分部（應為 0）"],
                   note="年報「營業收入構成」分產品三項（智能家居業務、商業及工業解決方案、其他）；商業及工業解決方案之下四條子列為 2025 年報新分類（FY2024 重編），機器人與自動化（KUKA）是命題模組。FY2023 新分類的工業技術與其他創新業務未找到（舊分類合計 40.814）。PL 頁三情境另有兩條核對列。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    return OUT


def write_readme(path, VR, PR, DR, bid, sens, revs, n_names, gc):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]; D = wb["DCF"]
    g = lambda c: V[c].value
    f2 = lambda x: f"{x:,.2f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, up = g(f"B{VR['tp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:8]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.1f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {g(chr(66+i)+str(VR['robo'])):,.1f} | {g(chr(66+i)+str(VR['m'])):.1f} | {g(chr(66+i)+str(VR['oth'])):,.1f} | {g(chr(66+i)+str(VR['nc'])):,.1f} | {f2(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.1f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    rt0 = g(f"B{VR['rt']}")
    flips = [c for c in sens['cases'] if c['rt'] != rt0]
    robust = ("**區間穩健性：不穩健。** 單一輸入取敏感度低／高值或只看單一情境時，下列 " + str(len(flips)) + " 案的估值評等不同於基準（" + rt0 + "）：" +
              "；".join(f"{c['drv']}（{c['set']}）→ {c['rt']}（{f2(c['tp'])}）" for c in flips) + "。評等只在點值成立的部分應視為判斷題。") if flips else \
             ("**區間穩健性：穩健。** 全部 " + str(len(sens['cases'])) + " 個單一輸入案例的估值評等都與基準（" + rt0 + "）相同。")
    gneg = [c for c in sens['cases'] if c.get('gate') is not None and c['gate'] < 0]
    gtxt = f"收支關卡（情境 B）在 {len(gneg)} 個案例轉為負值" + ("：" + "；".join(f"{c['drv']}（{c['gate']:,.1f}）" for c in gneg) if gneg else "") + "。"
    w9 = next(c for c in sens['cases'] if c['drv'].startswith("WACC 9%"))
    B_ = PR["B"]
    gct = "；".join(f"情境 {s} `{f}`＝{v:,.1f}（PL 五格相加 {five:,.1f}）" for s, f, v, five, ok in gc)
    seg_tab = "\n".join(f"| {V.cell(r, 1).value} | {V.cell(r, 2).value:,.1f} | {V.cell(r, 3).value*100:.1f}% | {V.cell(r, 4).value} | {V.cell(r, 5).value} |" for r in range(VR['ts'], VR['ts'] + 7))
    gate_v = g(f"C{VR['gate']}")
    txt = f"""# physical_ai/midea — 美的集團 Midea Group（000333.SZ）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

深交所主板（另於港交所以 0300 掛牌；亞太掛牌）；12 月決算（中國企業會計準則）。所屬線：線 3 工業機器人（`physical_ai/lines/industrial_robot/`，讀 v0.1，資料夾內唯一版本）。估值方法：第五批補充第 2 節「大型集團：分部估值併回集團」。本 README 的數字由 `build_midea.py` 從重算後的成品讀出產生，不手寫。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

## 大型集團說明（先讀）
{RD['A7'].value}

- 實體 AI 分部（機器人與自動化，KUKA）占營收：FY2025 實績 {g(f"B{VR['rob1']}")*100:.1f}%（310.1 ÷ 4,564.5 億元）、FY2026 情境 B {g(f"B{VR['rob1b']}")*100:.1f}%。
- 實體 AI 分部占估值：約 {g(f"B{VR['rob2']}")*100:.1f}%（扣控股折價後分部價值 ÷ 股權價值合計）；占營業價值（不含淨現金）{g(f"B{VR['rob3']}")*100:.1f}%。分部利益率為 Assumed（公司不揭露機器人與自動化利潤；KUKA 集團 EBIT 率 2023 約 3.9%、2024 約 2.1%）。
- 實體 AI 分部價值由情境 C 到情境 A，每股價值變動 {g(f"B{VR['rob4']}"):.2f} 元（加權目標價的 {g(f"B{VR['rob5']}")*100:.1f}%）。
- **評等主要由家電本業的現金流、折現率與同業倍數，以及淨現金決定，不反映實體 AI 前景。**

## 沒有做的部分與限制（先讀；證據到哪裡判斷到哪裡）
- **家電同業倍數不是同日報價。** EV/EBIT 取海爾智家 8.09 倍（2026-09-30）與格力電器 3.65 倍（2026-09-24），只有兩家；本益比取第三季報後券商同日比較表（格力 8.0、海爾 8.0、海信家電 10.3 倍 2027 年預測盈餘）。兩者都不在收盤檔，不隨每週換價更新。美的自身倍數（情境 A）用現價計，隨換價更新：本益比 {inv('pem_A'):.1f} 倍、EV/EBIT {inv('evm_A'):.1f} 倍。相對倍數係數 1.00（未調整）；美的自身前瞻本益比遠高於同業中位數，把這個溢價加回，Comparable 會更高。
- **機器人與自動化的利潤未揭露（未找到）**：年報分部資訊附註列出的分部利潤（智能家居、樓宇科技、工業技術、其他分部及未分配）合計與利潤總額差 3.76（FY2025）／5.39（FY2024），本輪未能確認機器人與自動化的分部利潤；KUKA 2025 EBIT 未找到。
- **FY2026 無公司指引**：FY2026＝1–9 月實績＋第四季假設（營收年增、核心利益率、業外）。前三季樓宇科技 309 億元（+10%）、工業技術 183 億元（−13%）取自兩家券商轉述的公司數字；FY2026 智能家居為殘差（Derived）。
- **分部加總混用時點**：實體 AI 分部 EV 推到目標時點、淨現金與長期投資為 2026-09-30 帳面、其他分部用 FY2027 核心營業利益。
- **淨現金是承重項**：現金類資產（貨幣資金 110.4＋交易性金融資產 19.5＋一年內到期的非流動資產 140.3＋其他非流動資產 56.1，十億元）扣受限資金 {inv('restr_v'):.2f}（2025 年報附註四(26) 代理，第三季報未揭露）後，扣有息負債 {inv('debt_v'):.1f}；基準計入 85%（Assumed），因為美的營運資金為負，部分現金由應付與合約負債支撐。淨現金占股權價值合計約 {V.cell(VR['ts']+3, 3).value*100:.0f}%。
- **收支關卡偏緊是口徑造成**：FCFF 只含核心營業利益，不含財務收入與投資收益（FY2025 業外 11.6），而美的配息率約七成；情境 B FY2026–30 FCFF 扣股利 {gate_v:,.1f} 十億元，若加回稅後業外則為 {g(f"B{VR['gx']}"):,.1f}（只作對照，不進判定）。回購不計入。
- **未找到**：機器人與自動化分部利潤、折舊與資本支出；KUKA 2025 年財務數字；KUKA 中國收入占比與出貨台數；2026 年 1–9 月智能家居與其他創新業務營收；FY2023 新分類的工業技術與其他創新業務營收；FY2023 全口徑折舊攤銷；FY2022 營收與淨利（FY2023 年增率未算）；第三季報後的賣方平均目標價。
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 0 個。
- 收支關卡公式檢查（補充工作單第 7 點）：{gct}；Val 頁另有逐格相加的核對列（應為 0）。
- rf（2026-11-05）、CRP 沿用其他中國模型的取值（跨模型一致，逾期）。資料商的同業與本公司倍數、β、賣方平均目標價（101.73，23 位，2026-09-27，第三季報前）報價日與股價基準日不同，只作對照或錨點。公司檔案中的外部數字未經本模型查核，不作依據。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{robust}

**WACC 9% 時的評等（第五批補充第 4 節）：** 加權目標價 {f2(w9['tp'])} 元（相對基準 {pc(w9['tp']/sens['base']['tp']-1)}；上檔空間 {pc(w9['up'])}），估值評等 {w9['rt']}。WACC 影響整家公司 DCF（權重一半）與實體 AI 分部 DCF。

**讀法：** 現價為模型情境 B FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍、每股淨資產的 {g(f"B{VR['pb']}"):.2f} 倍。**結論主要建立在 Assumed 輸入上**：整家公司 DCF 的折現率（β 下限）、家電同業倍數、現金類資產計入比例、控股折價與 FY2032 利益率；歷史財務、第三季資產負債表與股數為 Verified。機器人與自動化（線 3 裝機年增 × 份額與價格）不是承重項。

## 估值（評價日 2026-09-30；目標時點＝股價基準日後 12 個月；加權目標價＝整家公司 DCF 50%＋分部加總 25%＋同業本益比 25%）
下表為分部加總部分：

| 情境 | 實體 AI 分部 DCF（十億元，推到目標時點） | 其他分部 EV/EBIT（倍） | 其他分部企業價值（十億元） | 淨現金（十億元） | 每股價值（元） | 收支關卡（FY2026–30 FCFF 扣股利，十億元） |
|---|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f2(tp)} 元**（整家公司 DCF {f2(g(f"B{VR['dcfT']}"))}、分部加總 {f2(g(f"B{VR['sotp']}"))}、同業本益比 {f2(g(f"B{VR['peT']}"))}；情境 A／B／C {f2(g(f"B{VR['wt']}"))}／{f2(g(f"C{VR['wt']}"))}／{f2(g(f"D{VR['wt']}"))}），現價 {inv('px'):.2f}，上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {gate_v:,.1f}）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 折現：{g(f"B{VR['wk']}")}（集團 WACC／ke／分部折現率／g）；情境 B 終值占分部 EV {g(f"B{VR['tvb']}")*100:.0f}%。
- 隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2028 EPS）{g(f"B{VR['pe']}"):.1f} 倍。

### 分部表（情境 B）
| 分部或項目 | 價值（十億元） | 占股權價值合計 | 方法 | 來源標記 |
|---|---|---|---|---|
{seg_tab}

## 營收與標準損益（情境 B，十億元；FY2023–25 實績、FY2026＝1–9 月實績＋第四季假設、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in range(2023, 2033))} |
|---|{"---|" * 10}
| 智能家居業務 | {yr('B','seg_home')} |
| 樓宇科技 | {yr('B','s_bld')} |
| 機器人與自動化（命題模組） | {yr('B','s_robo')} |
| 工業技術 | {yr('B','s_ind')} |
| 其他創新業務 | {yr('B','s_inno')} |
| 商業及工業解決方案 | {yr('B','seg_b2b')} |
| 其他 | {yr('B','seg_oth')} |
| 營收（合併） | {yr('B','rev')} |
| 毛利 | {yr('B','gp')} |
| 營業利益（核心） | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 歸屬母公司淨利 | {yr('B','ni')} |
| EPS（元） | {yr('B','eps','{:,.2f}')} |
| FCFF | {yr('B','fcff')} |
| FCFF 扣股利 | {yr('B','fcfad')} |
| 機器人與自動化占合併營收 | {yr('B','robsh','{:.1%}')} |

- 核心營業利益＝營收 − 營業成本 − 稅金及附加 − 銷售、管理、研發費用；財務收入、投資收益、公允價值變動、其他收益與減值列為業外。FY2023 的工業技術與其他創新業務（新分類）未找到，列「—」。

## 主要假設（In 頁；Assumed 皆給區間）
- 機器人與自動化（命題模組）：FY2026 +10%（1–9 月實績 +10%）；FY2027 起＝前一年 × 線 3 全球裝機年增（A＝高、B＝基準、C＝低）×（1＋份額與價格 +2%／0%／−3%），FY2027 另乘循環偏離 +5%／0%／−8%。利益率由 FY2026 3%（KUKA 2023 3.9%、2024 2.1%）線性收斂到 FY2032 8%／5%／2.5%。
- 其他分部年增 FY2027–32（A／B／C）：智能家居 5%／2.5%／0%；樓宇科技 12%／8%／3%；工業技術 9%／6%／2%；其他創新業務 15%／10%／4%；其他 3%／2%／0%。機器人以外分部核心營業利益率由 FY2026 起點收斂到 FY2032 11%／10%／8.5%。
- 業外 10、稅率 17.5%、折舊 2.0%、資本支出 2.3%、營運資金 0、配息率 70%。
- 同業本益比 {inv('pem_A'):.1f}／{inv('pem_B'):.2f}／{inv('pem_C'):.2f} 倍 × FY2028 EPS；分部加總：其他分部 EV/EBIT {inv('evm_A'):.1f}／{inv('evm_B'):.2f}／{inv('evm_C'):.2f} 倍 × FY2027 核心營業利益；長期投資帳面 {inv('inv_v'):.1f}；現金類資產 × {inv('cash_k'):.0%} − 有息負債；少數股東權益帳面 {inv('mi_v'):.1f}；控股折價 {inv('hold_d'):.0%}（0–15%）。股數 {inv('sh_v'):,.1f} 百萬股（總股本 − 回購帳戶，含稀釋 {inv('dil_r')*100:.2f}%）。
- 折現（整家公司與實體 AI 分部）：rf 1.61%（逾期）、β {inv('beta'):.3f}（兩來源 Blume 調整後只有 0.616、WACC 約 4.9%，低於股息率加成長，改用下限 1.0）、ERP 5%、CRP 0.91%、分部溢酬 2pt、g＝MIN(3%, rf)、RONIC＝折現率。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 機器人以外分部 EV/EBIT（evm、evm_adj） | 海爾智家、格力電器、海信家電的同日股價與前瞻盈餘（取得後替換為同業中位數） |
| 現金類資產計入比例（cash_k） | 季報貨幣資金、一年內到期的非流動資產、其他非流動資產與合約負債、應付帳款 |
| 機器人以外分部利益率（mtgt_core、madj） | 季報毛利率與銷售費用率；2027-03 年報分部利潤 |
| 智能家居成長（g_home） | 國內家電零售、海外營收年增 |
| 控股折價（hold_d） | 無直接指標（判斷題）；可參考港股 H 股對 A 股折價 |
| 機器人與自動化（shr、rcyc、mtgt_robo） | 季報機器人與自動化營收、KUKA 年度財務、線 3 裝機與 JARA 受注 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 8 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f2(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁（含各案例的情境 B 收支關卡）；各案例估值評等出現「{'、'.join(rts)}」；{gtxt}

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 3：全球工業機器人裝機（含協作）2026–2032 低／基準／高（下游取數 ID `IR.inst.global.<年>.lo／base／hi`）→ In `inst_fy26`–`inst_fy32` 的情境 C／B／A，照取，只用年增率，只作用於機器人與自動化 FY2027 起。
- 與線模型不一致或線模型沒有的自設值：(1) `rcyc`（FY2027 循環偏離 +5%／0%／−8%）——線 3 低情境沒有負成長年；(2) `shr`（份額與價格 +2%／0%／−3%）——線模型無個別廠商份額；(3) FY2026 以公司 1–9 月實績 +10% 為起點，未讀線 3 的 2026 裝機（線 3 基準 +8.6%，方向一致）。
- 只作依據、未進公式：中國國產品牌占比 55%、中國 2025 裝機、中國產量 1–9 月年增、JARA 訂單 ÷ 生產。每台售價與出貨台數未找到，機器人營收不拆台數 × 單價。線 4（人形）未使用：公司未揭露人形機器人營收（未找到）。

## 檔案
- `build_midea.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`；結尾跑核對。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、GDCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{NAME[:-5]}.html`。
- 核對指令（repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/midea`、`python3 tools/company_html/check_company_html.py physical_ai/midea`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`、`python3 tools/model_governance/excel_names.py --check <xlsx>`（`physical_ai/check_excel_names.sh` 的單檔版）。

## 版本紀錄
- {VER}（2026-12-25）：修正版（見下）；現價 {inv('px'):.2f}；加權目標價 {f2(tp)}、上檔 {pc(up)}、估值評等 {g(f"B{VR['rt']}")}、投資建議 {g(f"B{VR['rec']}")}。
- v0.1（2026-12-07）：初版；只有分部加總一種方法、倍數為假設。

## 修正紀錄
- 修正紀錄（12 月 25 日）：(1) 加權目標價由只有分部加總，改為整家公司 DCF 一半、分部加總與同業本益比各四分之一；(2) 家電倍數由假設的 11／9／7 倍，改為真實倍數：樂觀用美的自身（以現價計，隨換價更新）、基準用海爾智家、保守用海爾與格力中位數；(3) 折現率的 β 由 0.616 改為下限 1.0（集團 WACC 由約 4.9% 升到約 7%）；(4) 第三季營收約 −4%，第四季年增由 +2% 改為 −2%，智能家居長期年增由 3.5% 改為 2.5%（保守 0%）；(5) 補上前三季分部實績：工業技術 FY2026 由 +5% 改為 −12%（前三季 −13%），樓宇科技由 +8% 改為 +10%；(6) PL 頁四條子列改標「子列」，避免與母項重複加總。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


def run_checks(OUT):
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


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--quick":
        # 只建一本（不跑 Sens），用於除錯
        d = tempfile.mkdtemp(prefix="mideaq_", dir=os.environ.get("HOME")); p = os.path.join(d, NAME)
        VR, PR, DR = build(p, {}); o = recalc_many([p], os.path.join(d, "o"))[0]
        wbv = openpyxl.load_workbook(o, data_only=True)
        errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
        print("錯誤", errs[:20]); print(read_vals(o, VR, DR)); print(o)
    elif len(sys.argv) > 1 and sys.argv[1] == "--final":
        sens = json.load(open(os.path.join(HERE, "sens.json")))
        revs = json.load(open(os.path.join(HERE, "revs.json"))) if os.path.exists(os.path.join(HERE, "revs.json")) else []
        OUT = finalize(sens, revs); run_checks(OUT)
    else:
        main()
        run_checks(os.path.join(HERE, "dist", NAME))
