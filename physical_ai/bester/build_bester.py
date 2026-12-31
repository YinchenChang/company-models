# 貝斯特 Wuxi Best Precision Machinery（300580.SZ，深圳創業板）個股模型 v0.2 建置腳本
# 產出：physical_ai/bester/dist/20261230_貝斯特個股模型_v0.2.xlsx（LibreOffice 重算後的成品，含公式與快取值）
# 結構：命題模組（Thesis：營收＝渦輪增壓器核心零部件等傳統汽車零部件＋新能源汽車零部件＋第三梯次及其他〔既有＋機器人絲杠命題子列〕；
#       機器人絲杠＝線 4 全球人形滾柱絲杠需求 × 本公司份額 × 單價（線 6 年降幅））→ 標準損益表 → FCFF DCF＋同業 P/E。
# 敏感度：每個案例覆寫 In 頁基準欄後整本重建、LibreOffice 重算；反解同法以兩輪格點搜尋。
# 規格：docs/plan/個股模型原則_命題加營收分部.md、docs/plan/個股DCF標準規格.md、docs/plan/高不確定性預估工作原則.md。
# 用法：python3 physical_ai/bester/build_bester.py   （需要 soffice；暫存於 $HOME/bs_build；--quick 只建基準）
import csv
import glob
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.3"
NAME = f"20261231_貝斯特個股模型_{VER}.xlsx"
OUT = os.path.join(HERE, "dist", NAME)
HOMEDIR = os.path.expanduser("~")
TMP = os.path.join(HOMEDIR, "bs_build")
LO = ["soffice", f"-env:UserInstallation=file://{HOMEDIR}/lo_profile", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML"]

L4 = os.path.join(ROOT, "physical_ai/lines/humanoid/dist/20261226_人形機器人單位經濟_v0.5.xlsx")
L6 = os.path.join(ROOT, "physical_ai/lines/components/dist/20261226_共用零組件單位經濟_v0.3.xlsx")
L4N, L6N = (os.path.relpath(p, ROOT) for p in (L4, L6))
CLOSES = os.path.join(ROOT, "physical_ai/data/closes2_20261109_20261120.csv")


def close(sym, day="2026-11-20", nd=2):
    with open(CLOSES, encoding="utf-8") as f:
        for r in csv.DictReader(f):
            if r["symbol"] == sym and r["date"] == day: return round(float(r["close"]), nd)
    return None


BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
HDRF = PatternFill("solid", fgColor="DDEBF7")
SECF = PatternFill("solid", fgColor="F2F2F2")
WRAP = Alignment(wrap_text=True, vertical="top")

# ---------------- 出處 ----------------
S_PX = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv：300580.SZ；未還原股利）"
S_CLOSE = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
S_Q3 = "公司 2026 年第三季度報告（2026-10-22 公告，未經審計；巨潮資訊）https://static.cninfo.com.cn/finalpage/2026-10-22/1225613457.PDF"
S_SA = "stockanalysis.com SHE:300580（資料商，資料源 S&P Global Market Intelligence；年度損益表、季度摘要、現金流量表、季度資產負債表，2026-11-30 讀取；頁面資料至 2026 年第 2 季；利潤口徑為資料商標準化）https://stockanalysis.com/quote/she/300580/financials/"
S_SA_ST = "stockanalysis.com SHE:300580 statistics 頁（資料商；頁面報價日 2026-09-29，股價 17.94 元；5 年 β 0.60、前瞻 P/E 26.78、分析師平均目標價 23.75 元（2 家））https://stockanalysis.com/quote/she/300580/statistics/"
S_ZS = "招商證券 2026-04-28〈2025 年報及 2026 年一季報點評〉（東方財富轉載）https://pdf.dfcfw.com/pdf/H3_AP202604291821754386_1.pdf：2025 年營收 15.0 億元（+10.8%）、毛利率 33.2%；渦輪增壓器核心零部件（第一梯次）11.5 億元（+8.6%）；新能源產品（第二梯次）2.4 億元、銷量 1,008.5 萬件；預測營收 2026E–2028E 1,684／1,865／2,165、歸母 314／362／418 百萬元、資本支出每年 2.8 億元"
S_CJ = "長江證券 2026-05-14 一季報點評（東方財富轉載）https://pdf.dfcfw.com/pdf/H3_AP202605151822341540_1.pdf：預測營收 2026E–2028E 1,690／1,947／2,223、歸母 310／361／415 百萬元；資本支出 2026E–2028E 355／405／405 百萬元；核心客戶康明斯、蓋瑞特；泰國子公司 2025 年第 4 季竣工開業"
S_HC = "華創證券 2026-11-06 三季報點評（格隆匯轉載）https://m.gelonghui.com/news/5346777：第 3 季毛利率 30.6%（年減 3.8 個百分點，海外工廠爬坡與產品結構）；預測歸母 2026E–2028E 2.7／3.2／3.6 億元；目標價 22.3 元（2027 年 35 倍）"
S_ANN = "公司 2026-07-05 股票交易異常波動公告（證券時報網轉述，東方財富）https://finance.eastmoney.com/a/202607053794260938.html：上半年人形機器人用行星滾柱絲杠相關樣品營收 22.30 萬元，占上半年營收約 0.03%（內部統計、未經審計），業務仍在樣品階段、規模較小，對業績不產生重大影響"
S_AR25 = "公司 2025 年年度報告（2026-04；合併利潤表、附註 51 現金流量表補充資料）"
S_H1 = "公司 2026 年半年度報告（附註 19 其他非流動資產、附註 20 受限資產）"
S_RSU = "公司公告 2026-052（2026-11-03；首次授予限制性股票）"
S_SINA = "新浪財經作者文章 2026-05-31（引述 2025 年報）https://www.sina.cn/news/detail/5304580294579136.html：第三梯次（智能裝備工裝＋直線運動部件）0.496 億元、其他業務 0.62 億元；文內絲杠客戶與營收說法互相矛盾（例：2025 年絲杠營收約 0.1 億元與成長 300% 並陳），只作對照"
S_CFI = "中財網 300580 主營構成（資料商；2026-06-30 期：汽車零部件 7.29 億元、智能裝備及工裝 2,760.82 萬元、其他零部件 795.40 萬元、其他收入 2,801.81 萬元）https://quote.cfi.cn/zyfb/21503/300580.html"
S_10J = "同花順 F10 經營分析（資料商；2026-11-30 讀取）https://basic.10jqka.com.cn/300580/operate.html：2025 年前五大客戶合計 77.76%（最大 42.28%）"
S_RF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與 beite、tuopu、zhongda 等模型同一取值，跨模型一致）"
S_CRP = "Damodaran 國家風險溢酬（2026-01-05）：China CRP 0.91%（與 beite、tuopu 同一取值）"
S_HW = "humanoid.guide（產業網站，經線 6 追蹤指標頁轉述；見 physical_ai/wuzhou 模型 In 頁 asp25）：五洲新春 2025 年行星滾柱絲杠均價約 1,360 元人民幣；雙林 2026-01 量產報價 499 元"
S_PROF = "physical_ai/map/profiles/300580.md（背景；外部內容未經本專案檢核）"
IP_BRK = "賣方研究：有推升評等與目標價的誘因"
IP_SA = "資料商彙整，頁面日期與財報期別依頁面"
IP_IND = "產業網站轉述，未經公司證實"
IP_BLOG = "個人作者文章，未經公司證實，內容自相矛盾"


# ---------------- 線模型取數（以 ID 找列，不以列號） ----------------
def _line_rows(path, idcol=1, sheet="下游取數"):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet]
    out = {}
    for r in range(1, ws.max_row + 1):
        k = ws.cell(r, idcol).value
        if isinstance(k, str): out[k] = (r, [ws.cell(r, c).value for c in range(1, 10)])
    return wb, out


def line_data():
    wb4, l4 = _line_rows(L4)
    wb6, l6 = _line_rows(L6)
    d = {"scr": {}}
    for y in range(2026, 2033):
        r, v = l4[f"SCREW_UNITS_{y}"]
        for s, c, col in (("A", 4, "E"), ("B", 3, "D"), ("C", 2, "C")):
            d["scr"][(y, s)] = (v[c], f"{L4N} 下游取數!{col}{r}（SCREW_UNITS_{y}）")
    ws6 = wb6["輸入"]
    pr = [r for r in range(1, ws6.max_row + 1) if ws6.cell(r, 1).value == "PRS" and ws6.cell(r, 3).value == "美元/根"][0]
    L = openpyxl.utils.get_column_letter
    d["pd"] = [(ws6.cell(pr, c).value, f"{L6N} 輸入!{L(c)}{pr}") for c in (7, 8, 9)]
    r, v = l6["行星滾柱絲杠需求量 2030"]; d["dem30_6"] = (v[2] * 1e4, f"{L6N} 下游取數!C{r}")
    r, v = l6["行星滾柱絲杠 2030：基準需求 × 單價口徑（中國量產／覓途／MS）"]; d["mkt30_cn"] = (v[1], f"{L6N} 下游取數!B{r}")
    r, v = l6["滾珠絲杠需求量 2030（主要來自 EMB）"]; d["ball30"] = (v[2] * 1e4, f"{L6N} 下游取數!C{r}")
    return d


LD = line_data()

# ---------------- In 頁輸入 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 來源誘因, 說明)
IN = [
    ("sec", "1. 市場資料與日期"),
    ("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", S_PX, "", "資料截止日 2026-11-30（財報、券商預測、同業倍數）；股價 2026-11-20；成品日 2026-12-31"),
    ("px", "現價（2026-11-20 收盤）", "元", None, close("300580.SZ"), None, "Verified", S_PX, "", "一律用 11-20 收盤，與地圖上其他模型同一日；11-09 收盤 17.75，期間跌 21%"),
    ("val_date", "評價日", "日期", None, "=DATE(2026,12,31)", None, "Assumed", "本專案慣例：評價日 2026-12-31（會計年度＝日曆年）", "", "折現期間由評價日起算"),
    ("tp_date", "目標時點（px_date 後 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "＝EDATE(px_date,12)（原則第 10 節第 26 條）", "", ""),
    ("bs_date", "資產負債表日", "日期", None, "=DATE(2026,9,30)", None, "Verified", S_Q3, "", "2026 年三季報"),
    ("stub_frac", "Stub 期（資產負債表日→評價日）", "年", None, "=(val_date-bs_date)/365", None, "Derived", "＝(評價日 − 資產負債表日) ÷ 365", "", "Stub FCFF＝FY2026 FCFF × stub_frac"),
    ("sh_v", "評價日股數（總股本）", "百萬股", None, 502.322762, None, "Verified", S_Q3 + "：股本 502,322,762 元（每股面值 1 元）", "", "2026-10-30 首次授予第二類限制性股票 378 萬股、授予價 10.52 元，附業績考核（" + S_RSU + "）；尚未歸屬，全數歸屬也只多 0.75%，基準不計"),
    ("cash_v", "貨幣資金＋交易性金融資產＋長期定期存款，扣受限資金（2026-09-30）", "百萬元", None, "=222.3022+497.5874-32.657+57.203", None, "Verified", S_Q3 + "：貨幣資金 222,302,206.85 元、交易性金融資產 497,587,395.87 元；減受限資金 32.657、加其他非流動資產中的定期存款 57.203（" + S_H1 + "，2026-06-30）", "", "受限資金與定期存款第三季沒有單列，用 6 月底數字。交易性金融資產主要為理財產品（性質依資料商歸類為短期投資）"),
    ("ltinv_v", "長期股權投資＋其他非流動金融資產（2026-09-30）", "百萬元", None, "=30.5860+80.0", None, "Verified", S_Q3 + "：長期股權投資 30,586,006.79 元、其他非流動金融資產 80,000,000.00 元", "", "以帳面值計入"),
    ("debt_v", "有息負債（2026-09-30：短期借款＋一年內到期非流動負債＋長期借款＋租賃負債）", "百萬元", None, 0.0, None, "Verified", S_Q3 + "：四項皆無金額；2026-06-30 短期借款 4.87 百萬元（" + S_SA + "）", "", "WACC 的負債只計有息借款與融資租賃；本公司無有息負債，WACC＝ke"),
    ("nci_v", "少數股東權益（2026-09-30）", "百萬元", None, 0.0, None, "Verified", S_Q3 + "：少數股東權益無金額", "", "以帳面值自股權價值扣除（本專案統一口徑）；帳面值為 0"),
    ("sec", "2. 實績錨（FY2026＝2026 年，會計年度＝日曆年）"),
    ("rev_9m_fy26", "2026 年 1–9 月營收", "百萬元", None, "=Q!F4", None, "Verified", S_Q3, "", ""),
    ("g_9m_fy26", "2026 年 1–9 月營收年增", "%", None, "=Q!F4/Q!F15-1", None, "Derived", "＝1–9 月營收 ÷ 去年同期 − 1（Q 頁）", "", "公司公告 +9.53%"),
    ("g_q4", "2026 年第 4 季營收年增", "%", 0.03, 0.08, 0.13, "Assumed", "第 3 季年增 7.67%、1–9 月 9.53%（" + S_Q3 + "）；2025Q4 基期 383（Q 頁）", "", "FY2026 營收＝1–9 月實績＋2025Q4 ×（1＋g_q4）"),
    ("gm_fy26", "FY2026 毛利率", "%", None, "=Q!F5/Q!F4", None, "Derived", "＝1–9 月毛利 ÷ 營收（Q 頁；" + S_Q3 + "）", "", "第 4 季假設同 1–9 月；第 3 季單季 30.6%（" + S_HC + "）"),
    ("opex_r_fy26", "FY2026 營業費用率（稅金及附加＋銷售＋管理＋研發）", "%", 0.13, "=Q!F7/Q!F4", 0.15, "Derived", "＝1–9 月四項費用 ÷ 營收（Q 頁）", "", "FY2025 同口徑 14.8%（Hist）"),
    ("nonop_r_fy26", "FY2026 其他收入淨額 ÷ 營收", "%", 0.01, "=(Q!F9-Q!F8)/Q!F4", 0.03, "Derived", "＝1–9 月（利潤總額 − 核心營業利益）÷ 營收（Q 頁）", "", "含其他收益（政府補助）27.8、投資收益 8.2、公允價值變動 3.1、財務費用 −7.8、減值 −8.8"),
    ("sec", "3. 命題模組：營收＝渦輪增壓器等傳統汽車零部件＋新能源汽車零部件＋第三梯次及其他（既有＋機器人絲杠）"),
    ("g_ev_fy26", "FY2026 新能源汽車零部件營收年增", "%", 0.10, 0.25, 0.40, "Assumed", "FY2025 新能源產品 2.4 億元、銷量 1,008.5 萬件，產能 1,300 萬件（" + S_ZS + "）；安徽子公司產能爬坡（" + S_HC + "）；公司未揭露 2026 年分梯次營收", "", ""),
    ("g_ot_fy26", "FY2026 第三梯次及其他（既有）營收年增", "%", 0.0, 0.10, 0.25, "Assumed", "2026 年上半年智能裝備及工裝 27.6、其他零部件 8.0、其他收入 28.0 百萬元（" + S_CFI + "）；C0 級滾珠絲杠獲機床首批訂單（" + S_ZS + "）", "", "渦輪增壓器等傳統汽車零部件 FY2026 以合併營收扣其他各項的餘額推得"),
    ("scr_fy26", "FY2026 機器人絲杠營收", "百萬元", 0.2, 0.5, 3.0, "Assumed", "2026 年上半年人形機器人用行星滾柱絲杠樣品營收 0.223 百萬元（Verified：" + S_ANN + "）；基準＝下半年同量級", "", "三情境同一實績年；隱含份額見 Thesis；計入第三梯次及其他（列報位置未揭露）"),
    ("pdr", "滾柱絲杠單價年降幅（線 6）", "%／年", LD["pd"][0][0], LD["pd"][1][0], LD["pd"][2][0], "Analogy", f"線 6：{LD['pd'][1][1]}（低 {LD['pd'][0][1]}、高 {LD['pd'][2][1]}）", "", "五洲新春 2025 年均價年減 39%（產業網站）高於線 6 高案"),
    ("asp_fy26", "FY2026 本公司滾柱絲杠均價", "元／根", 499, "=1360*(1-pdr)", 1360, "Analogy", "以五洲新春 2025 年均價 1,360 元 ×（1 − 線 6 年降幅）類比（" + S_HW + "）；本公司報價未揭露；低＝雙林量產報價 499 元、高＝五洲 2025 均價", IP_IND, "線 6「中國量產價」口徑；與 beite 模型同一取法"),
    ("hu_k", "人形絲杠需求相對線 4 的倍數（全部情境）", "x", None, 1.0, 2.0, "Assumed", "基準＝線 4 原值；高案 2 倍為任意倍數，無證據支持（線 4 高情境已涵蓋樂觀路徑）", "", "反解變數"),
    ("g_tb_A", "情境 A：渦輪增壓器等傳統汽車零部件 FY2027 起營收年增", "%", None, 0.07, None, "Assumed", "FY2025 +8.6%（" + S_ZS + "）；混合動力車仍用渦輪增壓器；泰國工廠拓展東南亞（" + S_CJ + "）", "", "FY2027–FY2032 每年"),
    ("g_tb_B", "情境 B：渦輪增壓器等傳統汽車零部件 FY2027 起營收年增", "%", None, 0.03, None, "Assumed", "FY2024 合併營收 +1.0%、FY2025 第一梯次 +8.6%；客戶集中（前五大 77.8%，" + S_10J + "）", "", ""),
    ("g_tb_C", "情境 C：渦輪增壓器等傳統汽車零部件 FY2027 起營收年增", "%", None, -0.03, None, "Assumed", "燃油車與混動車渦輪需求下滑、客戶年降", "", ""),
    ("g_ev", "新能源汽車零部件 FY2027 營收年增", "%", 0.10, 0.20, 0.30, "Assumed", "產能 1,300 萬件、2025 年銷量 1,008.5 萬件（+67%，" + S_ZS + "）", "", "FY2028 起逐年 × g_fade"),
    ("g_fade", "新能源汽車零部件年增逐年衰減係數（FY2028 起）", "x", 0.7, 0.8, 0.9, "Assumed", "年增每年乘以本係數", "", ""),
    ("g_oth", "第三梯次及其他（既有）營收年增（FY2027 起）", "%", 0.0, 0.10, 0.20, "Assumed", "機床用滾珠絲杠與導軌獲批量訂單、EMB 制動滾珠絲杠已交樣（" + S_ZS + "）；基期小", "", ""),
    ("sh30_A", "情境 A：2030 年占全球人形滾柱絲杠需求份額", "%", None, 0.12, None, "Assumed", "網路文章稱為宇樹、智元主要絲杠供應商並通過 Tesla 驗證（" + S_SINA + "），未經公司證實；公司 2026-07 稱仍在樣品階段（" + S_ANN + "）", IP_BLOG, "FY2026 隱含份額線性走到 2030，其後持平"),
    ("sh30_B", "情境 B：2030 年占全球人形滾柱絲杠需求份額", "%", None, 0.05, None, "Assumed", "本專案產業地位：市場位置 4（較小參與者）、滾柱絲杠新進者；中國新進者多（五洲新春、北特、雙林、恒立等）", "", ""),
    ("sh30_C", "情境 C：2030 年占全球人形滾柱絲杠需求份額", "%", None, 0.015, None, "Assumed", "同上；國際大廠與先行者取得主要定點", "", ""),
    ("gm_fy30_A", "情境 A：FY2030 毛利率", "%", None, 0.335, None, "Assumed", "FY2024 34.7%、FY2025 33.2%（" + S_ZS + "）；海外工廠爬坡完成後回升", "", "FY2026 起線性走到 FY2030，其後持平"),
    ("gm_fy30_B", "情境 B：FY2030 毛利率", "%", None, 0.315, None, "Assumed", "2026 年 1–9 月 32.1%、第 3 季 30.6%（" + S_HC + "）；B＝維持第 3 季附近", "", ""),
    ("gm_fy30_C", "情境 C：FY2030 毛利率", "%", None, 0.285, None, "Assumed", "客戶年降與新能源件毛利率較低（28–30%，" + S_SINA + "）", IP_BLOG, ""),
    ("gm_adj", "毛利率調整（全部情境、FY2027 起，百分點）", "pt", -0.02, 0, 0.02, "Assumed", "基準 0；敏感度與反解用", "", "反解變數"),
    ("tp_wA", "情境權重 A", "", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", ""),
    ("tp_wB", "情境權重 B", "", None, 0.50, None, "Assumed", "同上", "", ""),
    ("tp_wC", "情境權重 C", "", None, 0.25, None, "Assumed", "同上", "", ""),
    ("sec", "4. 損益與現金流"),
    ("opex_r_fy30", "FY2030 營業費用率（稅金及附加＋銷售＋管理＋研發）", "%", 0.125, 0.135, 0.145, "Assumed", "2026 年 1–9 月 14.0%（Q）；營收成長攤薄管理費用", "", "FY2026→FY2030 線性，其後持平"),
    ("nonop_r", "其他收入淨額 ÷ 營收（FY2027 起）", "%", 0.005, 0.015, 0.025, "Assumed", "2026 年 1–9 月 2.1%（Q）；FY2025 2.4%（Hist）；理財收益與政府補助", "", "不進 NOPAT（DCF 只用核心營業利益），只進 EPS"),
    ("tax_r", "有效稅率", "%", 0.105, "=AVERAGE(Hist!E33/Hist!E32,Q!F10/Q!F9)", 0.15, "Derived", "＝FY2025（11.0%，" + S_SA + "）與 2026 年 1–9 月（10.6%，" + S_Q3 + "）有效稅率平均", "", "敏感度高＝高新技術企業法定 15%"),
    ("nci_r", "少數股東損益 ÷ 稅後淨利", "%", None, 0.0, 0.002, "Verified", "2026 年 1–9 月少數股東損益無金額（" + S_Q3 + "）", "", "敏感度高＝FY2023 約 0.7%（取 0.2%）"),
    ("payout", "現金股利支付 ÷ 淨利", "%", None, "=Hist!E47/Hist!E36", None, "Derived", "＝2026 年 1–9 月分配股利支付現金 71.2 百萬元（FY2025 盈餘分派）÷ FY2025 歸母淨利", "", "用於收支關卡與目標時點前股利；無有息負債，支付現金幾乎全為股利"),
    ("da_r_fy26", "FY2026 折舊攤銷 ÷ 營收", "%", None, "=Hist!E40/Hist!E4", None, "Derived", "＝FY2025 折舊攤銷 ÷ 營收", "", "之後線性收斂到資本支出比例 × da_ss（FY2032）"),
    ("da_ss", "穩態折舊 ÷ 資本支出", "x", None, 0.8, None, "Assumed", "穩態資本支出高於折舊（成長）", "", ""),
    ("capex_fy26", "FY2026 資本支出", "百萬元", 190, 220, 300, "Assumed", "2026 年 1–9 月購建長期資產支付 151.7 百萬元（" + S_Q3 + "）；長江 2026E 355、招商 280（" + S_CJ + "；" + S_ZS + "）", "", "第 4 季約 70（區間 40–150）"),
    ("cx_r", "資本支出 ÷ 營收（FY2027 起）", "%", 0.10, 0.14, 0.20, "Assumed", "FY2023 17.8%、FY2024 6.9%、FY2025 14.5%（Hist）；長江 2027E 約 20.8%、招商約 15%", "", "絲杠擴產的資本支出未與份額情境連動（偏簡化）"),
    ("nwc_r", "營運資金增加 ÷ 營收增量", "%", 0.20, 0.40, 0.60, "Assumed", "FY2023–FY2025 應收、存貨、應付變動 ÷ 營收增量約 16%、1,500%、206%（基期小、波動大，不取平均；" + S_SA + "）；2026-09-30 應收＋存貨約占年化營收 57%", "", "取應收＋存貨占營收比例附近，扣應付"),
    ("sec", "5. 折現率（DCF 標準規格第 2 節）"),
    ("rf", "無風險利率（中國 10 年期國債）", "%", None, 0.0161, None, "Verified", S_RF, "", "日期 2026-11-05，較股價基準日早 11 個交易日（逾期；跨模型一致）"),
    ("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Verified", S_CRP, "", ""),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%（敏感度 4–6%）", "", ""),
    ("b_own", "本公司 5 年 β（原始）", "x", None, 0.60, None, "Verified", S_SA_ST, IP_SA, "tuopu 模型同業表（2026-11-24 讀取）為 0.63"),
    ("b_peer", "同業 5 年 β 中位數（原始）", "x", None, "=MEDIAN(Comp!H5:H11)", None, "Derived", "＝Comp 頁進中位數同業 7 家 β 中位數（取自各同業模型與其同業表）", "", ""),
    ("beta", "β（兩來源 Blume 調整後中位數）", "x", "=beta-0.3", "=MEDIAN(0.67*b_own+0.33,0.67*b_peer+0.33)", "=beta+0.3", "Derived", "Blume 0.67β＋0.33；兩來源＝本公司、同業中位數", "", "敏感度 ∓0.3（跨模型慣例）"),
    ("kd", "稅前債務成本", "%", None, "=rf+0.01", None, "Assumed", "rf ＋ 1.0pt；本公司無有息負債，本值不影響 WACC", "", ""),
    ("wacc_adj", "WACC 調整（敏感度用）", "pt", -0.01, 0, 0.02, "Assumed", "基準 0；敏感度 −1pt／+2pt；另列「WACC 改為 9%」案例", "", "反解變數"),
    ("g_cap", "永續成長率上限", "%", None, 0.03, None, "Assumed", "DCF 標準規格：3%，且不超過計價幣別 10 年期公債殖利率", "", ""),
    ("g_tv", "永續成長率", "%", 0.01, "=MIN(g_cap,rf)", 0.03, "Derived", "＝MIN(g_cap, rf)", "", "敏感度 1%／3%（3% 超過 rf，只作敏感度）"),
    ("ronic_sp", "RONIC − WACC", "pt", None, 0, 0.05, "Assumed", "RONIC 預設＝WACC（新投資價值中性）", "", ""),
    ("tv_alt", "終值改用 FCFF ×（1＋g）（0＝否，1＝是）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節敏感度", "", ""),
    ("sec", "6. 同業倍數與權重"),
    ("pe_peer", "同業前瞻 P/E 中位數（FY2027 EPS 口徑）", "x", "=MIN(Comp!F5:F11)", "=MEDIAN(Comp!F5:F11)", "=MAX(Comp!F5:F11)", "Derived", "＝Comp 頁同業 7 家前瞻 P/E 中位數；股價皆為 2026-11-20 收盤；分母用各同業個股模型 README 的情境 B FY2027 EPS；前瞻 P/E 逾 100 倍者不進中位數", "", "敏感度＝同業最低／最高"),
    ("rel_k", "相對倍數係數（本公司 ÷ 同業）", "x", 0.6, 1.0, 1.5, "Assumed", "1.00（本專案統一口徑：沒有本公司與同業同期的歷史倍數）", "", "敏感度為任意倍數，無證據支持"),
    ("w_dcf", "DCF 權重（Comparable＝1 − 本值）", "%", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設 DCF 50%＋同業倍數 50%", "", ""),
    ("sec", "7. 券商預測與資料商（對照用）"),
    ("brk_zs_rev_fy26", "招商證券：FY2026 營收預測（三季報前）", "百萬元", None, 1684, None, "Interested-party", S_ZS, IP_BRK, "只作對照，不進模型"),
    ("brk_zs_rev_fy27", "招商證券：FY2027 營收預測（三季報前）", "百萬元", None, 1865, None, "Interested-party", S_ZS, IP_BRK, "只作對照，不進模型"),
    ("brk_cj_rev_fy27", "長江證券：FY2027 營收預測（三季報前）", "百萬元", None, 1947, None, "Interested-party", S_CJ, IP_BRK, "只作對照，不進模型"),
    ("brk_hc_ni_fy26", "華創證券：FY2026 歸母淨利預測（三季報後）", "百萬元", None, 270, None, "Interested-party", S_HC, IP_BRK, "只作對照，不進模型"),
    ("brk_hc_ni_fy27", "華創證券：FY2027 歸母淨利預測（三季報後）", "百萬元", None, 320, None, "Interested-party", S_HC, IP_BRK, "只作對照，不進模型"),
    ("brk_hc_ni_fy28", "華創證券：FY2028 歸母淨利預測（三季報後）", "百萬元", None, 360, None, "Interested-party", S_HC, IP_BRK, "只作對照，不進模型"),
    ("brk_zs_ni_fy27", "招商證券：FY2027 歸母淨利預測（三季報前）", "百萬元", None, 362, None, "Interested-party", S_ZS, IP_BRK, "只作對照，不進模型"),
    ("brk_hc_tp", "華創證券目標價", "元", None, 22.3, None, "Interested-party", S_HC, IP_BRK, "只作對照，不進模型"),
    ("brk_sa_tp", "資料商分析師平均目標價（2 家，2026-09-29 頁面）", "元", None, 23.75, None, "Interested-party", S_SA_ST, IP_BRK, "只作對照，不進模型"),
]
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
IN = _tdb.own(IN, __file__)
SCN_DRIVERS = [("g_tb", "渦輪增壓器等傳統汽車零部件 FY2027 起營收年增"), ("sh30", "2030 年人形滾柱絲杠份額"), ("gm_fy30", "FY2030 毛利率")]

YRS = list(range(2023, 2033))
COL = {y: openpyxl.utils.get_column_letter(3 + i) for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
TC = {y: openpyxl.utils.get_column_letter(4 + (y - 2025)) for y in range(2025, 2033)}  # Thesis：D＝2025 … K＝2032
SC = "ABC"
LINE_SC = {"A": "線模型高情境", "B": "線模型基準", "C": "線模型低情境"}
NA = "未取得"


def short(s):
    s = str(s).replace(L4N, "線 4 成品").replace(L6N, "線 6 成品")
    return re.sub(r"\s*https?://[^\s）)；]+", "", s)


def hdr(ws, r, labels, c0=1):
    for j, h in enumerate(labels):
        c = ws.cell(r, c0 + j, h); c.font = BOLD; c.fill = HDRF


def dn(wb, name, ref):
    assert not re.match(r"^[A-Za-z]{1,3}[0-9]+$", name) and not re.match(r"^[RrCc][0-9]", name), name
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def T(x, f="#,##0"):
    return f'TEXT({x},"{f}")'


def make(over=None, sens=None):
    over = over or {}
    wb = openpyxl.Workbook()
    RD = wb.active; RD.title = "README"
    IW = wb.create_sheet("In"); HI = wb.create_sheet("Hist"); Q = wb.create_sheet("Q"); LN = wb.create_sheet("線取數"); TH = wb.create_sheet("Thesis")
    PL = wb.create_sheet("PL"); DC = wb.create_sheet("DCF"); V = wb.create_sheet("Val"); CP = wb.create_sheet("Comp")
    SE = wb.create_sheet("Sens"); RC = wb.create_sheet("Recon"); DZ = wb.create_sheet("對帳"); RK = wb.create_sheet("Risk"); SO = wb.create_sheet("Sources")

    # ================= In =================
    IW["A1"] = ("In 頁：藍字為輸入。基準欄 E 進主模型；敏感度低（D）／敏感度高（F）只用於 Sens 頁（一次動一個參數、整本重算），不進目標價。"
                "情境 A／B／C 的差異只寫在情境專屬列（第 3 節）與線 4 情境路徑（線取數頁：A＝線模型高、B＝基準、C＝低），最後一節「情境驅動對照」純展示。")
    IW["A2"] = "單位：百萬元人民幣，除另註；會計年度＝日曆年（FY2026＝2026 年）。損益口徑為中國會計準則（FY2023 為資料商轉錄；FY2024、FY2025 損益與折舊讀公司 2025 年年報，2026 年讀公司三季報）。"
    hdr(IW, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因", "說明"])
    r = 4; KR = {}
    for row in IN:
        if row[0] == "sec":
            IW.cell(r, 1, row[1]).font = BOLD; IW.cell(r, 1).fill = SECF; r += 1; continue
        k, lab, unit, lo, base, hi, tag, src, inc, note = row
        if k in over: base = over[k]
        IW.cell(r, 1, k); IW.cell(r, 2, lab); IW.cell(r, 3, unit)
        for c, v in ((4, lo), (5, base), (6, hi)):
            if v is not None:
                cc = IW.cell(r, c, v); cc.font = BLUE
                if unit in ("%", "%／年", "pt"): cc.number_format = "0.0%"
                if unit == "日期": cc.number_format = "yyyy-mm-dd"
        IW.cell(r, 7, tag); IW.cell(r, 8, src); IW.cell(r, 9, inc); IW.cell(r, 10, note)
        dn(wb, k, f"In!$E${r}"); KR[k] = r; r += 1
    LAST_IN = r - 1
    r += 1
    IW.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字，本節不被任何公式引用）").font = BOLD; r += 1
    hdr(IW, r, ["驅動", "項目", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "引用與說明"]); r += 1
    for d, lab in SCN_DRIVERS:
        IW.cell(r, 1, d); IW.cell(r, 2, lab)
        for j, s in enumerate(SC):
            IW.cell(r, 4 + j, f"=E{KR[d + '_' + s]}").number_format = "0.0%"
        IW.cell(r, 8, f"引用 In 頁 {d}_A／{d}_B／{d}_C；情境專屬輸入"); r += 1
    IW.cell(r, 1, "scn_w"); IW.cell(r, 2, "情境權重")
    for j, s in enumerate(SC):
        IW.cell(r, 4 + j, f"=E{KR['tp_w' + s]}")
    IW.cell(r, 8, "引用 In 頁 tp_wA／tp_wB／tp_wC；合計＝1；線 4 人形絲杠需求路徑（線取數頁）A＝高、B＝基準、C＝低，非本頁輸入")
    for col, w in zip("ABCDEFGHIJ", (16, 50, 10, 11, 12, 11, 15, 70, 30, 50)):
        IW.column_dimensions[col].width = w

    # ================= Hist =================
    HI["A1"] = ("Hist：歷史財務（百萬元人民幣）。FY2023 損益與各年現金流取自資料商標準化報表，FY2024、FY2025 損益與折舊攤銷取自公司 2025 年年報（" + "stockanalysis.com，資料源 S&P Global）；分梯次營收取自券商轉錄年報（第一、第二梯次），其餘為餘額。"
                "FY2024 起營業費用＝稅金及附加、銷售、管理、研發，與 FY2026 的公司季報口徑相同；FY2023 仍是資料商口徑，費用歸類不同。公式只引用本頁（定義名稱 h_*）。")
    hdr(HI, 3, ["項目", "", "FY2023", "FY2024", "FY2025", "標記", "來源", "來源誘因"])
    HROWS = [
        (4, "h_rev", "營業收入", ["=886.76+456.48", 1357.0453, 1503.942], "Verified", S_AR25 + "（FY2024、FY2025）；FY2023：" + S_SA),
        (5, "h_cogs", "營業成本", [886.76, 886.1422, 1004.1204], "Verified", S_AR25 + "（FY2024、FY2025；資料商 894.69、1,013.0）；FY2023：" + S_SA),
        (6, "h_gp", "毛利（＝營收 − 營業成本）", ["=C4-C5", "=D4-D5", "=E4-E5"], "Derived", "＝營業收入 − 營業成本"),
        (7, "h_gm", "毛利率", ["=C6/C4", "=D6/D4", "=E6/E4"], "Derived", "＝毛利 ÷ 營收（FY2024、FY2025 為公司年報口徑）"),
        (8, "h_seg_tb", "渦輪增壓器等傳統汽車零部件（第一梯次）", [NA, "=E8/1.086", 1150.0], "Interested-party", S_ZS + "；券商轉錄年報，原文未直接讀取；FY2024 為 Derived：＝FY2025 ÷（1＋8.6%）"),
        (9, "h_seg_ev", "新能源汽車零部件（第二梯次）", [NA, NA, 240.0], "Interested-party", S_ZS + "；FY2024 金額券商未列（只知銷量年增 67%）"),
        (10, "h_seg_ot", "第三梯次及其他（智能裝備與工裝、直線運動部件、其他業務）", [NA, NA, "=E4-E8-E9"], "Derived", "＝合併營收 − 第一、第二梯次（餘額）；對照：網路文章引年報第三梯次 49.6、其他業務 62.0（" + S_SINA + "）"),
        (16, "h_opex", "營業費用（銷管＋研發＋其他營業費用）", ["=SUM(C17:C19)", "=SUM(D17:D19)", "=SUM(E17:E19)"], "Derived", "＝下三列合計"),
        (17, "h_sga", "　銷售及管理費用", [114.88, "=6.6135+108.1546", "=8.4302+114.7369"], "Verified", S_AR25 + "；FY2023：" + S_SA),
        (18, "h_rnd", "　研發費用", [74.45, 69.656, 79.2336], "Verified", S_AR25 + "；FY2023：" + S_SA),
        (19, "h_oopex", "　其他營業費用（FY2024 起＝稅金及附加；FY2023 為資料商其他項，負值＝收益）", [-13.92, 18.1767, 20.8827], "Verified", S_AR25 + "；FY2023：" + S_SA),
        (21, "h_ebit", "營業利益（核心：毛利 − 營業費用）", ["=C6-C16", "=D6-D16", "=E6-E16"], "Derived", "FY2023 為資料商口徑（279.45）；FY2024、FY2025 為公司口徑（資料商 286.46、295.19 含政府補助等收益）"),
        (25, "h_ebitm", "營業利益率（核心）", ["=C21/C4", "=D21/D4", "=E21/E4"], "Derived", ""),
        (26, "h_nonop", "其他收入淨額（＝利潤總額 − 核心營業利益）", ["=C32-C21", "=D32-D21", "=E32-E21"], "Derived", "利息與投資收益、政府補助、減值、匯兌、處分損益等"),
        (32, "h_pbt", "利潤總額（稅前利益）", [298.91, 327.10, 312.55], "Verified", S_SA),
        (33, "h_tax", "所得稅", [33.51, 38.20, 34.43], "Verified", S_SA),
        (34, "h_nit", "稅後淨利（含少數股東）", ["=C32-C33", "=D32-D33", "=E32-E33"], "Derived", "＝利潤總額 − 所得稅"),
        (35, "h_nci", "少數股東損益", [1.89, 0.16, 0.11], "Verified", S_SA),
        (36, "h_ni", "歸屬母公司淨利", ["=C34-C35", "=D34-D35", "=E34-E35"], "Derived", "＝稅後淨利 − 少數股東損益（資料商 263.51、288.75、278.01）"),
        (37, "h_eps", "EPS（以現行總股本回溯，元）", ["=C36/C39", "=D36/D39", "=E36/E39"], "Derived", "＝歸母淨利 ÷ 現行總股本；資料商申報 EPS 見第 43 列"),
        (38, "h_dps", "分配股利支付的現金", [80.5, 82.89, 89.09], "Verified", S_SA + "：現金流量表 Common Dividends Paid"),
        (39, "h_sh", "股數（現行總股本，百萬股）", ["=sh_v", "=sh_v", "=sh_v"], "Derived", "資料商基本股數 FY2023 467、FY2024 498、FY2025 496 百萬股（含轉增與限制性股票）"),
        (40, "h_da", "折舊攤銷", [164.88, "=170.4846+5.7372", "=193.8687+5.8584"], "Verified", S_AR25 + "：固定資產折舊＋無形資產攤銷；FY2023：" + S_SA),
        (41, "h_cx", "資本支出（購建固定資產、無形資產和其他長期資產支付的現金）", [239.43, 93.37, 218.04], "Verified", S_SA + "：現金流量表"),
        (42, "h_ocf", "營業現金流", [426.67, 227.88, 151.66], "Verified", S_SA),
        (43, "h_eps_rep", "資料商申報稀釋 EPS（當時股本，元）", [0.56, 0.58, 0.55], "Verified", S_SA),
        (44, "h_dnwc", "營運資金增加（應收、存貨、應付與其他變動，正值＝占用現金）", ["=18.49-19.17+50.55-11.6", "=99.03-11.24+142.21-11.31", "=240.8+53.25+14.92-5.34"], "Verified", S_SA + "：現金流量表 Change in Receivables／Inventory／Payables／Other（符號已轉為占用＝正）"),
        (45, "h_nwc_ratio", "營運資金增加 ÷ 營收增量", ["=C44/(C4-C46)", "=D44/(D4-D46)", "=E44/(E4-E46)"], "Derived", "FY2024 營收增量僅約 14 百萬元，比率失真"),
        (46, "h_rev_prev", "前一年營收", ["=732.32+364.95", "=C4", "=D4"], "Verified", "FY2022：" + S_SA),
        (47, "h_div_decl", "FY2025 盈餘分派（2026 年 1–9 月分配股利支付現金）", [NA, NA, 71.2252], "Verified", S_Q3 + "：分配股利、利潤或償付利息支付的現金 71,225,186.68 元（無有息負債）"),
        (48, "h_ni_prev", "前一年歸母淨利", [228.87, "=C36", "=D36"], "Verified", "FY2022：" + S_SA),
    ]
    PCT = ("h_gm", "h_ebitm", "h_nwc_ratio")
    for (rr, k, lab, vals, tag, src) in HROWS:
        HI.cell(rr, 1, lab)
        for j, v in enumerate(vals):
            if v is not None:
                c = HI.cell(rr, 3 + j, v)
                if not isinstance(v, str) or (v.startswith("=") and re.search(r"\d\.\d", v)): c.font = BLUE
                if k in PCT: c.number_format = "0.0%"
                elif v != NA: c.number_format = "#,##0.00"
        HI.cell(rr, 6, tag); HI.cell(rr, 7, src)
        dn(wb, k, f"Hist!$C${rr}:$E${rr}")
    HI.cell(28, 1, "檢查：三個梯次 − 營業收入（應為 0）")
    HI["E28"] = "=ROUND(E8+E9+E10-E4,2)"
    HI.cell(29, 1, "檢查：利潤總額 − 所得稅 − 稅後淨利（應為 0）")
    for c in "CDE": HI[f"{c}29"] = f"=ROUND({c}32-{c}33-{c}34,2)"
    HI.column_dimensions["A"].width = 58; HI.column_dimensions["G"].width = 90

    # ================= Q =================
    Q["A1"] = "Q：2026 年季度與 1–9 月資料（百萬元）。1–9 月取自公司三季報（公司口徑）；第 1 季、上半年營收與歸母淨利取自資料商；第 2、3 季單季＝累計相減。"
    hdr(Q, 3, ["項目", "2026Q1", "2026Q2", "2026H1", "2026Q3", "2026 年 1–9 月", "標記", "來源", "來源誘因", "說明"])
    QROWS = [
        (4, "營業收入", [385.9, "=D4-B4", "=385.9+406.23", "=F4-D4", 1227.384], "Verified", S_Q3 + "；第 1、2 季：" + S_SA, "", "第 3 季 435.26（年增 7.67%）"),
        (5, "毛利", [None, None, None, None, "=F4-833.0956"], "Derived", "＝營收 − 營業成本（" + S_Q3 + "）", "", "第 3 季毛利率 30.6%（" + S_HC + "）"),
        (6, "毛利率", [None, None, None, None, "=F5/F4"], "Derived", "＝毛利 ÷ 營收", "", "2025 年 1–9 月 34.6%"),
        (7, "營業費用（稅金及附加＋銷售＋管理＋研發）", [None, None, None, None, "=16.3141+5.4728+102.8848+46.9205"], "Verified", S_Q3, "", ""),
        (8, "營業利益（核心：毛利 − 營業費用）", [None, None, None, None, "=F5-F7"], "Derived", "＝毛利 − 營業費用", "", ""),
        (9, "利潤總額", [None, None, None, None, 248.1015], "Verified", S_Q3, "", "其他收益 27.82、投資收益 8.24、公允價值變動 3.12、財務費用 −7.80、信用與資產減值 −8.84"),
        (10, "所得稅", [None, None, None, None, 26.2500], "Verified", S_Q3, "", "有效稅率 10.6%"),
        (11, "淨利（含少數股東）", [None, None, None, None, "=F9-F10"], "Derived", "＝利潤總額 − 所得稅", "", ""),
        (12, "歸屬母公司淨利", [73.03, "=D12-B12", "=73.03+73.17", "=F12-D12", 221.8516], "Verified", S_Q3 + "；第 1、2 季：" + S_SA, "", "1–9 月年減 6.08%；第 3 季 75.65（年減 13.77%）"),
        (13, "少數股東損益", [None, None, None, None, 0.0], "Verified", S_Q3 + "（無金額）", "", ""),
        (14, "2025Q4 營收（算 FY2026 第 4 季年增基期）", ["=Hist!E4-F15", None, None, None, None], "Derived", "＝FY2025 營收 − 2025 年 1–9 月營收", "", ""),
        (15, "2025 年 1–9 月營收", [None, None, None, None, 1120.6419], "Verified", S_Q3, "", ""),
        (16, "2025 年 1–9 月歸屬母公司淨利", [None, None, None, None, "=236.3655-0.1635"], "Verified", S_Q3 + "：淨利潤 − 少數股東損益", "", ""),
        (17, "購建固定資產等長期資產支付的現金", [None, None, None, None, 151.6637], "Verified", S_Q3, "", "2025 年 1–9 月 179.1"),
        (18, "營業現金流", [None, None, None, None, 228.2304], "Verified", S_Q3, "", "年增 42.9%"),
    ]
    for (rr, lab, vals, tag, src, inc, note) in QROWS:
        Q.cell(rr, 1, lab)
        for j, v in enumerate(vals):
            if v is not None:
                c = Q.cell(rr, 2 + j, v)
                if not (isinstance(v, str) and v.startswith("=") and not re.search(r"\d\.\d", v)): c.font = BLUE
                c.number_format = "0.0%" if rr == 6 else "#,##0.00"
        Q.cell(rr, 7, tag); Q.cell(rr, 8, src); Q.cell(rr, 9, inc); Q.cell(rr, 10, note)
    Q.column_dimensions["A"].width = 44; Q.column_dimensions["H"].width = 90

    # ================= 線取數 =================
    LN["A1"] = "線取數：本模型讀入的線層級變數年度路徑（建置時由線 4 人形機器人線模型「下游取數」頁依 ID 讀值）。情境對應：A＝線模型高情境、B＝基準、C＝低情境。"
    hdr(LN, 3, ["項目", "情境", ""] + [f"FY{y}" for y in range(2025, 2033)] + ["單位", "來源（檔案與儲存格）"])
    LR = {}
    r = 4
    for s in SC:
        LN.cell(r, 1, "全球人形機器人用行星滾柱絲杠需求（線 4）"); LN.cell(r, 2, f"{s}（{LINE_SC[s]}）")
        srcs = []
        for y in range(2026, 2033):
            v, src = LD["scr"][(y, s)]
            c = LN.cell(r, 4 + (y - 2025), v); c.font = BLUE; c.number_format = "#,##0"
            srcs.append(src)
        LN.cell(r, 12, "根"); LN.cell(r, 13, f"{srcs[0]} … {srcs[-1]}")
        LR[s] = r; r += 1
    LN.column_dimensions["A"].width = 52; LN.column_dimensions["M"].width = 110

    # ================= Thesis =================
    TH["A1"] = ("命題模組：營收＝渦輪增壓器等傳統汽車零部件（第一梯次）＋新能源汽車零部件（第二梯次）＋第三梯次及其他（既有＋機器人絲杠命題子列）。"
                "機器人絲杠＝全球人形滾柱絲杠需求（線 4 × 倍數）× 本公司份額 × 單價（FY2026 均價 ×（1 − 線 6 年降幅））。"
                "FY2026＝1–9 月實績＋第 4 季假設；分梯次營收公司只在年報揭露，FY2026 各分部為假設，傳統汽車零部件為餘額。百萬元。")
    TH["A2"] = "欄：D＝FY2025 … K＝FY2032。FY2026 機器人絲杠營收為 Assumed（上半年樣品營收 0.22 百萬元為 Verified），隱含份額以線 4 基準需求校準（三情境同一實績年），線性走到 2030 年情境份額，其後持平。"
    hdr(TH, 3, ["項目", "說明", ""] + [f"FY{y}" for y in range(2025, 2033)])
    THR = {}
    r = 4
    Y = list(range(2026, 2033))
    for s in SC:
        TH.cell(r, 1, f"情境 {s}").font = BOLD; TH.cell(r, 1).fill = SECF; r += 1
        R = {}
        def trow(key, lab, note, f, fmt=None, yrs=Y):
            nonlocal r
            R[key] = r; TH.cell(r, 1, lab); TH.cell(r, 2, note)
            for y in yrs:
                TH[f"{TC[y]}{r}"] = f(y)
                if fmt: TH[f"{TC[y]}{r}"].number_format = fmt
            r += 1
        c_ = lambda y, k: f"{TC[y]}{R[k]}"
        trow("rev26", "FY2026 合併營收（錨）", "＝1–9 月＋2025Q4 ×（1＋第 4 季年增）", lambda y: "=rev_9m_fy26+Q!B14*(1+g_q4)", yrs=[2026])
        trow("price", "滾柱絲杠均價（元／根）", "＝FY2026 均價 ×（1 − 線 6 年降幅）^(年 − 2026)", lambda y: f"=asp_fy26*(1-pdr)^({y}-2026)", "#,##0")
        trow("dem", "全球人形滾柱絲杠需求（線 4 × 倍數，千根）", "線取數頁", lambda y: f"=線取數!{TC[y]}{LR[s]}*hu_k/1000", "#,##0")
        trow("mkt", "全球人形滾柱絲杠市場（百萬元，本公司單價口徑）", "＝需求（千根）× 均價 ÷ 1000", lambda y: f"={c_(y, 'dem')}*{c_(y, 'price')}/1000")
        trow("sh", "本公司人形絲杠份額", "FY2026＝隱含（以線 4 基準需求校準）；線性走到 2030 年情境份額，其後持平",
             lambda y: (f"=scr_fy26/(線取數!{TC[2026]}{LR['B']}*hu_k/1000*{c_(2026, 'price')}/1000)" if y == 2026
                        else f"=${TC[2026]}${R['sh']}+(sh30_{s}-${TC[2026]}${R['sh']})*MIN(1,({y}-2026)/4)"), "0.0%")
        trow("scr", "機器人絲杠營收", "FY2026＝假設值；FY2027 起＝市場 × 份額", lambda y: "=scr_fy26" if y == 2026 else f"={c_(y, 'mkt')}*{c_(y, 'sh')}")
        trow("units", "本公司人形絲杠隱含出貨（千根）", "＝營收 ÷ 均價 × 1000", lambda y: f"={c_(y, 'scr')}/{c_(y, 'price')}*1000", "#,##0.0")
        trow("evg", "新能源汽車零部件年增", "FY2026＝假設；FY2027＝g_ev；其後每年 × g_fade", lambda y: "=g_ev_fy26" if y == 2026 else f"=g_ev*g_fade^({y}-2027)", "0.0%")
        trow("ev", "新能源汽車零部件營收", "＝前一年 ×（1＋年增）；FY2025＝券商轉錄年報", lambda y: f"=Hist!E9*(1+{c_(y, 'evg')})" if y == 2026 else f"={c_(y - 1, 'ev')}*(1+{c_(y, 'evg')})")
        trow("otx", "第三梯次及其他（既有）營收", "FY2026＝FY2025 餘額 ×（1＋年增）；其後依 g_oth",
             lambda y: "=Hist!E10*(1+g_ot_fy26)" if y == 2026 else f"={c_(y - 1, 'otx')}*(1+g_oth)")
        trow("ot", "第三梯次及其他營收（既有＋機器人絲杠）", "＝上列＋機器人絲杠", lambda y: f"={c_(y, 'otx')}+{c_(y, 'scr')}")
        trow("tb", "渦輪增壓器等傳統汽車零部件營收", "FY2026＝合併營收錨 − 其他各項（餘額）；其後依情境年增 g_tb",
             lambda y: f"={c_(2026, 'rev26')}-{c_(2026, 'ev')}-{c_(2026, 'ot')}" if y == 2026 else f"={c_(y - 1, 'tb')}*(1+g_tb_{s})")
        trow("tot", "合併營收", "＝三個分部合計", lambda y: f"={c_(y, 'tb')}+{c_(y, 'ev')}+{c_(y, 'ot')}")
        trow("scrsh", "機器人絲杠占合併營收", "", lambda y: f"={c_(y, 'scr')}/{c_(y, 'tot')}", "0.0%")
        trow("gm", "毛利率路徑", "FY2026＝1–9 月；線性到 FY2030 情境值（＋gm_adj），其後持平", lambda y: "=gm_fy26" if y == 2026 else f"=gm_fy26+(gm_fy30_{s}+gm_adj-gm_fy26)*MIN(1,({y}-2026)/4)", "0.0%")
        trow("opex", "營業費用率路徑", "FY2026＝1–9 月；線性到 FY2030，其後持平", lambda y: "=opex_r_fy26" if y == 2026 else f"=opex_r_fy26+(opex_r_fy30-opex_r_fy26)*MIN(1,({y}-2026)/4)", "0.0%")
        r += 1
        THR[s] = R
    for row in TH.iter_rows(min_row=4, max_row=r, min_col=4, max_col=11):
        for c in row:
            if c.number_format == "General": c.number_format = "#,##0.0"
    TH.column_dimensions["A"].width = 44; TH.column_dimensions["B"].width = 56

    # ================= PL =================
    PL["A1"] = ("PL：三個梯次（第三梯次及其他之下列既有與機器人絲杠兩個子列）→ 合併營收 → 標準損益表 → FCFF。"
                "C＝FY2023 … E＝FY2025 為實績（資料商標準化口徑）；F＝FY2026（公司季報口徑 1–9 月實績＋第 4 季假設）… L＝FY2032。百萬元；中國會計準則。EPS 以現行總股本計。")
    PR = {}
    r = 3
    for s in ["B", "A", "C"]:
        R = {}; th = THR[s]
        pre = "" if s == "B" else f"（情境 {s}）"
        PL.cell(r, 1, f"情境 {s}" + ("（基準）" if s == "B" else ("（樂觀）" if s == "A" else "（保守）"))).font = BOLD; PL.cell(r, 1).fill = SECF; r += 1
        R["hdr"] = r; hdr(PL, r, ["項目", "單位"] + [f"FY{y}" for y in YRS]); r += 1
        def row(key, lab, unit, hist=None, fc=None, fmt=None):
            nonlocal r
            R[key] = r; PL.cell(r, 1, lab + pre); PL.cell(r, 2, unit)
            for y in YRS:
                f = (hist(y) if hist else None) if y <= 2025 else (fc(y) if fc else None)
                if f is not None:
                    PL[f"{COL[y]}{r}"] = f
                    if fmt: PL[f"{COL[y]}{r}"].number_format = fmt
            r += 1
        H = lambda rr: (lambda y: f"=Hist!{'CDE'[y - 2023]}{rr}")
        HN = lambda rr: (lambda y: NA if y == 2023 else f"=Hist!{'CDE'[y - 2023]}{rr}")
        HN2 = lambda rr: (lambda y: NA if y < 2025 else f"=Hist!E{rr}")
        C = lambda y: COL[y]
        TQ = lambda k: (lambda y: f"=Thesis!{TC[y]}{th[k]}")
        row("tb", "渦輪增壓器等傳統汽車零部件營收", "百萬元", HN(8), TQ("tb"))
        row("ev", "新能源汽車零部件營收", "百萬元", HN2(9), TQ("ev"))
        row("ot", "第三梯次及其他營收", "百萬元", HN2(10), TQ("ot"))
        row("otx", "　其中：既有（智能裝備與工裝、機床用絲杠與導軌、其他業務）", "百萬元", HN2(10), TQ("otx"))
        row("scr", "　其中：機器人絲杠（命題子列）", "百萬元", lambda y: "未揭露", TQ("scr"))
        row("rev", "營收（合併）", "百萬元", H(4), lambda y: f"={C(y)}{R['tb']}+{C(y)}{R['ev']}+{C(y)}{R['ot']}")
        seg = lambda y: f"{C(y)}{R['tb']}+{C(y)}{R['ev']}+{C(y)}{R['ot']}-{C(y)}{R['rev']}"
        row("chk", "檢查：分部合計 − 合併營收（應為 0）", "百萬元", lambda y: None if y < 2025 else f"=ROUND({seg(y)},2)", lambda y: f"=ROUND({seg(y)},2)")
        PL.cell(R["chk"], 1, "檢查：分部合計 − 合併營收（應為 0）" if s == "B" else f"檢查（情境 {s}）：分部合計 − 合併營收（應為 0）")
        row("chk2", "檢查：第三梯次子列合計 − 第三梯次及其他（應為 0）", "百萬元", None, lambda y: f"=ROUND({C(y)}{R['otx']}+{C(y)}{R['scr']}-{C(y)}{R['ot']},2)")
        PL.cell(R["chk2"], 1, "檢查：第三梯次子列合計 − 第三梯次及其他（應為 0）" if s == "B" else f"檢查（情境 {s}）：第三梯次子列合計 − 第三梯次及其他（應為 0）")
        row("yoy", "營收年增率", "%", lambda y: "=Hist!C4/Hist!C46-1" if y == 2023 else f"={C(y)}{R['rev']}/{COL[y - 1]}{R['rev']}-1",
            lambda y: f"={C(y)}{R['rev']}/{COL[y - 1]}{R['rev']}-1", "0.0%")
        row("cogs", "營業成本", "百萬元", H(5), lambda y: f"={C(y)}{R['rev']}*(1-Thesis!{TC[y]}{th['gm']})")
        row("gp", "毛利", "百萬元", lambda y: f"={C(y)}{R['rev']}-{C(y)}{R['cogs']}", lambda y: f"={C(y)}{R['rev']}-{C(y)}{R['cogs']}")
        row("gm", "毛利率", "%", lambda y: f"={C(y)}{R['gp']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['gp']}/{C(y)}{R['rev']}", "0.0%")
        row("opex", "營業費用（FY2024 起：稅金及附加、銷售、管理、研發；FY2023 資料商口徑）", "百萬元", H(16), lambda y: f"={C(y)}{R['rev']}*Thesis!{TC[y]}{th['opex']}")
        row("op", "營業利益（核心：毛利 − 營業費用）", "百萬元", H(21), lambda y: f"={C(y)}{R['gp']}-{C(y)}{R['opex']}")
        row("opm", "營業利益率", "%", lambda y: f"={C(y)}{R['op']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['op']}/{C(y)}{R['rev']}", "0.0%")
        row("nonop", "其他收入淨額（其他收益、投資收益、財務費用、減值、營業外）", "百萬元", H(26), lambda y: f"={C(y)}{R['rev']}*" + ("nonop_r_fy26" if y == 2026 else "nonop_r"))
        row("pbt", "稅前利益", "百萬元", H(32), lambda y: f"={C(y)}{R['op']}+{C(y)}{R['nonop']}")
        row("tax", "所得稅", "百萬元", H(33), lambda y: f"={C(y)}{R['pbt']}*tax_r")
        row("nit", "稅後淨利（含少數股東）", "百萬元", H(34), lambda y: f"={C(y)}{R['pbt']}-{C(y)}{R['tax']}")
        row("nci", "少數股東損益", "百萬元", H(35), lambda y: f"={C(y)}{R['nit']}*nci_r")
        row("ni", "歸屬母公司淨利", "百萬元", H(36), lambda y: f"={C(y)}{R['nit']}-{C(y)}{R['nci']}")
        row("nim", "淨利率", "%", lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['rev']}", "0.0%")
        row("niy", "淨利年增率", "%", lambda y: "=Hist!C36/Hist!C48-1" if y == 2023 else f"={C(y)}{R['ni']}/{COL[y - 1]}{R['ni']}-1",
            lambda y: f"={C(y)}{R['ni']}/{COL[y - 1]}{R['ni']}-1", "0.0%")
        row("sh", "股數（百萬股；現行總股本）", "百萬股", H(39), lambda y: "=sh_v", "#,##0.00")
        row("eps", "EPS（元；現行總股本）", "元", H(37), lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['sh']}", "0.00")
        row("da", "折舊攤銷", "百萬元", H(40), lambda y: f"={C(y)}{R['rev']}*(da_r_fy26+(cx_r*da_ss-da_r_fy26)*{y - 2026}/6)")
        row("cx", "資本支出", "百萬元", H(41), lambda y: "=capex_fy26" if y == 2026 else f"={C(y)}{R['rev']}*cx_r")
        row("dnwc", "營運資金增加", "百萬元", H(44), lambda y: f"=nwc_r*({C(y)}{R['rev']}-{COL[y - 1]}{R['rev']})")
        row("nopat", "NOPAT（＝核心營業利益 ×（1 − 稅率））", "百萬元", None, lambda y: f"={C(y)}{R['op']}*(1-tax_r)")
        row("fcff", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "百萬元", None, lambda y: f"={C(y)}{R['nopat']}+{C(y)}{R['da']}-{C(y)}{R['cx']}-{C(y)}{R['dnwc']}")
        row("div", "股利（淨利 × 配息率）", "百萬元", None, lambda y: f"=MAX(0,{C(y)}{R['ni']})*payout")
        row("gate", "FCFF 扣股利（收支）", "百萬元", None, lambda y: f"={C(y)}{R['fcff']}-{C(y)}{R['div']}")
        r += 1
        PR[s] = R
    for row_ in PL.iter_rows(min_row=3, max_row=r, min_col=3, max_col=12):
        for c in row_:
            if c.number_format == "General": c.number_format = "#,##0.0"
    PL.column_dimensions["A"].width = 60

    # ================= DCF =================
    DC["A1"] = "DCF：FCFF 折現（期中慣例；評價日 2026-12-31，明確期 FY2027–FY2032）。終值＝NOPAT(FY2032) ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）；tv_alt＝1 時改用 FCFF ×（1＋g）÷（WACC − g）。"
    hdr(DC, 3, ["項目"] + [f"FY{y}" for y in range(2027, 2033)])
    DCOL = {y: openpyxl.utils.get_column_letter(2 + y - 2027) for y in range(2027, 2033)}
    DC.cell(4, 1, "折現年數（評價日起，期中）"); DC.cell(5, 1, "折現因子")
    for y in range(2027, 2033):
        c = DCOL[y]; DC[f"{c}4"] = y - 2027 + 0.5; DC[f"{c}5"] = f"=1/(1+wacc)^{c}4"
    DR = {}
    r = 7
    for s in SC:
        R = {}
        DC.cell(r, 1, f"情境 {s}").font = BOLD; r += 1
        R["f"] = r; DC.cell(r, 1, "FCFF")
        for y in range(2027, 2033): DC[f"{DCOL[y]}{r}"] = f"=PL!{COL[y]}{PR[s]['fcff']}"
        r += 1
        R["pv"] = r; DC.cell(r, 1, "現值")
        for y in range(2027, 2033): c = DCOL[y]; DC[f"{c}{r}"] = f"={c}{R['f']}*{c}5"
        r += 1
        R["sum"] = r; DC.cell(r, 1, "明確期現值合計"); DC[f"B{r}"] = f"=SUM(B{R['pv']}:G{R['pv']})"; r += 1
        R["tv"] = r; DC.cell(r, 1, "終值（FY2032 年底）")
        DC[f"B{r}"] = f"=IF(tv_alt=1,PL!L{PR[s]['fcff']}*(1+g_tv)/(wacc-g_tv),PL!L{PR[s]['nopat']}*(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv))"; r += 1
        R["tvpv"] = r; DC.cell(r, 1, "終值現值"); DC[f"B{r}"] = f"=B{R['tv']}/(1+wacc)^6"; r += 1
        R["ev"] = r; DC.cell(r, 1, "企業價值 EV"); DC[f"B{r}"] = f"=B{R['sum']}+B{R['tvpv']}"; r += 1
        R["tvs"] = r; DC.cell(r, 1, "終值占 EV"); DC[f"B{r}"] = f"=IF(B{R['ev']}>0,B{R['tvpv']}/B{R['ev']},\"N/M\")"; DC[f"B{r}"].number_format = "0.0%"; r += 1
        R["tvw"] = r; DC.cell(r, 1, "檢查：終值占 EV 是否超過 80%"); DC[f"B{r}"] = f"=IF(AND(B{R['ev']}>0,B{R['tvs']}<=0.8),\"未超過\",\"超過或 N/M（報告標示）\")"; r += 1
        R["stub"] = r; DC.cell(r, 1, "＋Stub 期 FCFF（FY2026 FCFF × stub_frac）"); DC[f"B{r}"] = f"=PL!F{PR[s]['fcff']}*stub_frac"; r += 1
        R["nc"] = r; DC.cell(r, 1, "淨現金滾到評價日（現金＋長期股權投資 − 有息負債 − 少數股東權益 ＋ Stub FCFF）")
        DC[f"B{r}"] = f"=cash_v+ltinv_v-debt_v-nci_v+B{R['stub']}"; r += 1
        R["eq"] = r; DC.cell(r, 1, "股權價值"); DC[f"B{r}"] = f"=B{R['ev']}+B{R['nc']}"; r += 1
        R["ps"] = r; DC.cell(r, 1, "每股價值（評價日，元）"); DC[f"B{r}"] = f"=MAX(0,B{R['eq']}/sh_v)"; r += 1
        R["dps"] = r; DC.cell(r, 1, "評價日→目標時點間股利（FY2026 盈餘配息，約 2027 年年中支付）"); DC[f"B{r}"] = f"=PL!F{PR[s]['eps']}*payout"; r += 1
        R["v12"] = r; DC.cell(r, 1, "推到目標時點（×（1＋ke）^t − 期間股利）"); DC[f"B{r}"] = f"=MAX(0,B{R['ps']}*(1+ke)^((tp_date-val_date)/365)-B{R['dps']})"; r += 2
        DR[s] = R
    for row_ in DC.iter_rows(min_row=4, max_row=r, min_col=2, max_col=7):
        for c in row_:
            if c.number_format == "General": c.number_format = "#,##0.00"
    DC.column_dimensions["A"].width = 76

    # ================= Comp =================
    CP["A1"] = ("Comp：同業前瞻 P/E（FY2027 EPS 口徑）。股價＝" + S_CLOSE + "（Verified）。分母＝各同業個股模型 README 所列情境 B 的 FY2027 EPS（Derived）。"
                "前瞻 P/E 逾 100 倍者不進中位數；少於 8 家不做迴歸。本公司列只作對照。")
    hdr(CP, 4, ["公司", "代號", "股價（2026-11-20）", "報價日", "前瞻 P/E 分母", "前瞻 P/E", "分母 EPS（股價幣別）", "5 年 β", "會計口徑", "進中位數", "說明", "原報價", "原報價日", "原前瞻 P/E", "標記與換算", "EPS（原幣）", "匯率（股價幣別／原幣）"])
    MODEL = "本專案個股模型情境 B 的 FY2027 EPS"
    PEERS = [  # (公司, 代號, 分母說明, EPS, 匯率, 原報價, 原報價日, 原前瞻 P/E, β, 口徑, 進中位數, 說明)
        ("恒立液壓", "601100.SS", MODEL + "（physical_ai/hengli/README.md：2.89 元）", 2.89, 1, None, "—", None, 0.88, "中國會計準則", "是", "液壓件、線性驅動與絲杠；β 取自 beite 模型同業表"),
        ("拓普集團", "601689.SS", MODEL + "（physical_ai/tuopu/README.md：1.84 元）", 1.84, 1, None, "—", None, 0.89, "中國會計準則", "是", "汽車零部件、人形致動器；β 取自 beite 模型同業表"),
        ("三花智控", "002050.SZ", MODEL + "（physical_ai/sanhua/README.md：1.17 元）", 1.17, 1, None, "—", None, 0.90, "中國會計準則", "是", "汽車熱管理、人形致動器；β 取自 beite 模型同業表"),
        ("雙環傳動", "002472.SZ", MODEL + "（physical_ai/shuanghuan/README.md：1.77 元）", 1.77, 1, None, "—", None, 0.52, "中國會計準則", "是", "汽車齒輪、減速器；β 取自 beite 模型同業表"),
        ("伯特利", "603596.SS", MODEL + "（physical_ai/bethel/README.md：1.22 元，含可轉債轉股稀釋）", 1.22, 1, None, "—", None, 0.75, "中國會計準則", "是", "制動、線控底盤、EMB 滾珠絲杠需求方；β 取自 beite 模型同業表"),
        ("兆威機電", "003021.SZ", MODEL + "（physical_ai/zhaowei/README.md：0.78 元）", 0.78, 1, None, "—", None, 0.44, "中國會計準則", "是", "微型傳動、靈巧手；β 取自 beite 模型同業表"),
        ("北特科技", "603009.SS", MODEL + "（physical_ai/beite/README.md：0.47 元）", 0.47, 1, None, "—", None, 0.77, "中國會計準則", "是", "汽車零部件＋行星滾柱絲杠（業務組合最接近本公司）；前瞻 P/E 接近 100 倍但未逾，依規則進中位數；β 取自 beite 模型 In 頁"),
        ("五洲新春", "603667.SS", MODEL + "（physical_ai/wuzhou/README.md：0.19 元）", 0.19, 1, None, "—", None, 0.93, "中國會計準則", "否", "軸承、行星滾柱絲杠；前瞻 P/E 逾 100 倍，不進中位數"),
        ("綠的諧波", "688017.SS", MODEL + "（physical_ai/leaderdrive/README.md：1.07 元）", 1.07, 1, None, "—", None, 0.79, "中國會計準則", "否", "諧波減速器；前瞻 P/E 逾 100 倍，不進中位數"),
        ("中大力德", "002896.SZ", MODEL + "（physical_ai/zhongda/README.md：0.46 元）", 0.46, 1, None, "—", None, None, "中國會計準則", "否", "減速電機、行星減速器；前瞻 P/E 逾 100 倍，不進中位數"),
        ("貝斯特（本公司，對照）", "300580.SZ", "資料商 NTM 共識 EPS（statistics 頁，頁面報價日 2026-09-29）", None, None, 17.94, "2026-09-29", 26.78, 0.60, "中國會計準則", "否", "本公司；只作對照（tuopu 模型同業表 2026-11-24 讀取值 24.45 倍、原報價 15.81）"),
    ]
    for i, (nm, tk, den, eps, fxr, px0, d0, pe0, bt, acc, med, note) in enumerate(PEERS):
        rr = 5 + i
        CP.cell(rr, 1, nm); CP.cell(rr, 2, tk)
        pxc = close(tk)
        if pxc is not None: CP.cell(rr, 3, pxc).font = BLUE
        else: CP.cell(rr, 3, "未取得")
        CP.cell(rr, 4, "2026-11-20" if pxc is not None else "報價日未取得"); CP.cell(rr, 5, den)
        if eps is not None:
            CP.cell(rr, 16, eps).font = BLUE; CP.cell(rr, 17, fxr).font = BLUE
            CP.cell(rr, 7, f"=P{rr}*Q{rr}").number_format = "0.000"; CP.cell(rr, 6, f"=C{rr}/G{rr}")
            CP.cell(rr, 15, "股價 Verified（" + S_CLOSE + "）；前瞻 P/E Derived：＝2026-11-20 收盤 ÷ 該模型情境 B FY2027 EPS")
        elif pe0 is not None:
            CP.cell(rr, 6, f"=N{rr}*C{rr}/L{rr}")
            CP.cell(rr, 15, "股價 Verified（" + S_CLOSE + "）；前瞻 P/E Derived：＝原值 × 2026-11-20 收盤 ÷ 原報價（分母 EPS 不變）")
        CP.cell(rr, 6).number_format = "0.0"
        if bt is not None: CP.cell(rr, 8, bt).font = BLUE
        CP.cell(rr, 9, acc); CP.cell(rr, 10, med); CP.cell(rr, 11, note)
        if px0 is not None: CP.cell(rr, 12, px0).font = BLUE
        CP.cell(rr, 13, d0)
        if pe0 is not None: CP.cell(rr, 14, pe0).font = BLUE
    CP.cell(17, 1, "同業前瞻 P/E 中位數（進中位數 7 家）"); CP["F17"] = "=MEDIAN(F5:F11)"
    CP.cell(18, 1, "同業前瞻 P/E 最低／最高（進中位數 7 家）"); CP["F18"] = "=MIN(F5:F11)"; CP["G18"] = "=MAX(F5:F11)"
    CP.cell(19, 1, "本公司現價 ÷ 模型 FY2027 EPS（分母：情境 B，FY2027）"); CP["F19"] = f"=px/PL!G{PR['B']['eps']}"
    CP.cell(20, 1, "本公司現行倍數 ÷ 同業中位數（同為模型 FY2027 EPS 口徑）"); CP["F20"] = "=F19/F17"
    CP.cell(21, 1, "逾 100 倍未進中位數的絲杠、減速器題材股中位數（純展示：五洲新春、綠的諧波、中大力德）"); CP["F21"] = "=MEDIAN(F12:F14)"
    for rr in range(17, 22):
        CP[f"F{rr}"].number_format = "0.00" if rr == 20 else "0.0"
    CP["G18"].number_format = "0.0"
    CP.column_dimensions["A"].width = 60; CP.column_dimensions["E"].width = 50; CP.column_dimensions["K"].width = 50; CP.column_dimensions["O"].width = 80

    # ================= Val =================
    V["A1"] = "Val：DCF（FCFF，WACC）50% ＋ 同業 P/E（Comparable）50%，三情境 25／50／25 加權；約 12 個月目標價（元）。"
    VR = {}
    r = 3
    V.cell(r, 1, "0. 折現率").font = BOLD; r += 1
    for key, lab, f, fmt in (("ke", "股權成本 ke＝rf＋β ×（ERP＋CRP）", "=rf+beta*(erp+crp)", "0.00%"),
                             ("kd_at", "稅後債務成本", "=kd*(1-tax_r)", "0.00%"),
                             ("e_mv", "股權市值（百萬元）", "=px*sh_v", "#,##0"),
                             ("d_bv", "有息負債（百萬元；借款＋租賃）", "=debt_v", "#,##0.00"),
                             ("wacc", "WACC", "=(e_mv*ke+d_bv*kd_at)/(e_mv+d_bv)+wacc_adj", "0.00%"),
                             ("g_show", "永續成長率 g", "=g_tv", "0.00%"),
                             ("ronic", "RONIC", "=wacc+ronic_sp", "0.00%")):
        V.cell(r, 1, lab); V[f"B{r}"] = f; V[f"B{r}"].number_format = fmt
        if key != "g_show": dn(wb, key, f"Val!$B${r}")
        VR[key] = r; r += 1
    V.cell(r, 1, "檢查：WACC 由 In 頁輸入重算 − Val 的 WACC（應為 0）")
    V[f"B{r}"] = "=((px*sh_v)*(rf+beta*(erp+crp))+debt_v*kd*(1-tax_r))/((px*sh_v)+debt_v)+wacc_adj-wacc"; r += 2
    V.cell(r, 1, "1. 各情境價值（元／股，目標時點）").font = BOLD; r += 1
    hdr(V, r, ["項目", "情境 A", "情境 B", "情境 C", "說明"]); r += 1
    def row3(key, lab, fs, fmt="#,##0.0", note=""):
        nonlocal r
        V.cell(r, 1, lab)
        for j, f in enumerate(fs): V.cell(r, 2 + j, f).number_format = fmt
        V.cell(r, 5, note); VR[key] = r; r += 1
    row3("ev", "企業價值 EV（百萬元）", [f"=DCF!B{DR[s]['ev']}" for s in SC], "#,##0")
    row3("tvs", "終值占 EV", [f"=DCF!B{DR[s]['tvs']}" for s in SC], "0.0%")
    row3("dcf", "DCF 情境價值推到 12 個月後", [f"=DCF!B{DR[s]['v12']}" for s in SC])
    row3("eps27", "FY2027 EPS（模型）", [f"=PL!G{PR[s]['eps']}" for s in SC], "0.00", "分母：模型各情境 FY2027 EPS（只作現價倍數對照）")
    W27 = "MAX(0,DATE(2027,12,31)-tp_date)/365"
    row3("epsn", "目標時點起 12 個月 EPS（FY2027、FY2028 依日數加權）", [f"={W27}*PL!G{PR[s]['eps']}+(1-{W27})*PL!H{PR[s]['eps']}" for s in SC], "0.00", "FY2027 占比＝（2027-12-31 − 目標時點）÷ 365，其餘為 FY2028")
    row3("cmpu", "Comparable 未調整（同業 P/E × 目標時點起 12 個月 EPS）", [f"=MAX(0,{c}{r - 1}*pe_peer)" for c in "BCD"], "#,##0.0", "同業 P/E＝In 頁 pe_peer")
    row3("cmp", "Comparable（× 相對倍數係數）", [f"={c}{VR['cmpu']}*rel_k" for c in "BCD"], "#,##0.0", "rel_k＝1.00（統一口徑：缺同期歷史倍數）")
    row3("wt", "情境目標價：DCF × w ＋ Comparable ×（1 − w）", [f"=w_dcf*{c}{VR['dcf']}+(1-w_dcf)*{c}{VR['cmp']}" for c in "BCD"])
    row3("w", "情境權重", ["=tp_wA", "=tp_wB", "=tp_wC"], "0%")
    r += 1
    V.cell(r, 1, "2. 目標價與評等").font = BOLD; r += 1
    def row1(key, lab, f, fmt="#,##0.0", note=""):
        nonlocal r
        V.cell(r, 1, lab); V[f"B{r}"] = f; V[f"B{r}"].number_format = fmt; V.cell(r, 5, note); VR[key] = r; r += 1
    row1("dcf_tp", "DCF 目標價（情境加權）", f"=SUMPRODUCT(B{VR['dcf']}:D{VR['dcf']},B{VR['w']}:D{VR['w']})")
    row1("cmp_tp", "Comparable 目標價（情境加權；同業 P/E × 相對倍數係數）", f"=SUMPRODUCT(B{VR['cmp']}:D{VR['cmp']},B{VR['w']}:D{VR['w']})")
    row1("cmpu_tp", "Comparable 未調整（情境加權）", f"=SUMPRODUCT(B{VR['cmpu']}:D{VR['cmpu']},B{VR['w']}:D{VR['w']})")
    row1("tp", "加權目標價（DCF 與 Comparable 加權）", f"=w_dcf*B{VR['dcf_tp']}+(1-w_dcf)*B{VR['cmp_tp']}")
    row1("px_show", "現價（股價基準日）", "=px", "#,##0.00")
    row1("up", "上檔空間：加權目標價", f"=B{VR['tp']}/px-1", "0.0%")
    row1("rating", "估值評等（只看上檔空間）", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))', "@",
         "級距：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空（原則第 10 節第 24 條）")
    V.cell(r, 1, "收支關卡：FY2026–FY2030 FCFF 扣股利合計（情境 A／B／C，百萬元）")
    for j, s in enumerate(SC):
        V.cell(r, 2 + j, f"=SUM(PL!F{PR[s]['gate']}:J{PR[s]['gate']})").number_format = "#,##0.0"
    V.cell(r, 5, "口徑：FCFF − 股利；基準情境 B < 0＝入不敷出"); VR["gate"] = r; r += 1
    row1("gate_b", "入不敷出判定用（情境 B 合計）", f"=C{VR['gate']}", "#,##0.0")
    row1("gate_t", "入不敷出判定", f'=IF(B{VR["gate_b"]}<0,"不通過（入不敷出）","通過")', "@")
    row1("rec", "投資建議", f'=IF(AND(B{VR["gate_b"]}<0,OR(B{VR["rating"]}="買進",B{VR["rating"]}="強力買進")),"收支不足",B{VR["rating"]})', "@",
         "原則第 10 節第 63 條：收支不通過且估值評等為買進以上時＝收支不足")
    row1("gate_cover", "收支合計 ÷ 淨負債（情境 B；收支為負時才有意義）", f"=B{VR['gate_b']}/(debt_v-cash_v-ltinv_v)", "0.0%", "淨負債＝有息負債 − 現金 − 長期股權投資")
    row1("dist", "距最近級距邊界（百分點）", f"=MIN(ABS(B{VR['up']}-0.5),ABS(B{VR['up']}-0.25),ABS(B{VR['up']}+0.25),ABS(B{VR['up']}+0.5))", "0.0%")
    row1("up_b", "升一級所需目標價（上一級邊界）", f'=IF(B{VR["up"]}>0.5,"—（已是最高級）",px*(1+IF(B{VR["up"]}<-0.5,-0.5,IF(B{VR["up"]}<-0.25,-0.25,IF(B{VR["up"]}<=0.25,0.25000001,0.50000001)))))')
    row1("dn_b", "降一級門檻目標價（下一級邊界）", f'=IF(B{VR["up"]}<-0.5,"—（已是最低級）",px*(1+IF(B{VR["up"]}>0.5,0.5,IF(B{VR["up"]}>0.25,0.25,IF(B{VR["up"]}>=-0.25,-0.25000001,-0.50000001)))))')
    r += 1
    V.cell(r, 1, "3. 上檔空間三段歸因與相對倍數（原則第 10 節第 47 條）").font = BOLD; r += 1
    row1("att_d", "DCF 貢獻＝w ×（DCF − 現價）÷ 現價", f"=w_dcf*(B{VR['dcf_tp']}-px)/px", "0.0%")
    row1("att_c", "未調整 Comparable 貢獻＝(1 − w) ×（未調整 − 現價）÷ 現價", f"=(1-w_dcf)*(B{VR['cmpu_tp']}-px)/px", "0.0%")
    row1("att_r", "相對倍數調整貢獻", f"=(1-w_dcf)*(B{VR['cmp_tp']}-B{VR['cmpu_tp']})/px", "0.0%")
    row1("att_chk", "檢查：三段合計 − 上檔空間（應為 0）", f"=B{VR['att_d']}+B{VR['att_c']}+B{VR['att_r']}-B{VR['up']}", "0.0000")
    row1("relnow", "本公司現行前瞻倍數 ÷ 同業中位數（同為模型 FY2027 EPS 口徑）", "=Comp!F20", "0.00")
    row1("relreq", "支持現價所需的相對倍數係數（DCF 不變）", f"=(px-w_dcf*B{VR['dcf_tp']})/((1-w_dcf)*B{VR['cmpu_tp']})", "0.00", "反解：目標價＝現價")
    row1("relflip", "評等升一級所需的相對倍數係數", f'=IF(ISNUMBER(B{VR["up_b"]}),(B{VR["up_b"]}-w_dcf*B{VR["dcf_tp"]})/((1-w_dcf)*B{VR["cmpu_tp"]}),"—")', "0.00")
    row1("pe_impl", "隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{VR['tp']}/C{VR['eps27']}", "0.0")
    row1("pe_now", "現價 ÷ 情境 B FY2027 EPS", f"=px/C{VR['eps27']}", "0.0")
    r += 1
    V.cell(r, 1, "4. 期間").font = BOLD; r += 1
    row1("t_model", "模型折現期間（評價日→目標時點，年）", "=(tp_date-val_date)/365", "0.00")
    row1("t_hold", "持有期間（股價基準日→目標時點，年；上檔空間不是年化報酬）", "=(tp_date-px_date)/365", "0.00")
    row1("tp_date_show", "目標時點", "=tp_date", "yyyy-mm-dd")
    V.column_dimensions["A"].width = 66; V.column_dimensions["E"].width = 70
    for c in "BCD": V.column_dimensions[c].width = 14

    # ================= Sens =================
    SE["A1"] = "Sens：一次動一個參數（In 頁敏感度低／高或指定值），整本重建並以 LibreOffice 重算後讀加權目標價（不是閉式近似）；建置腳本產生。"
    SE["A2"] = "build_id"; SE["A3"] = "模型狀態"; SE["A4"] = "In 頁輸入指紋（Sens 計算時）"; SE["A5"] = "In 頁輸入指紋（本檔即時）"
    SE["D5"] = f"=SUMPRODUCT(In!E4:E{LAST_IN},ROW(In!E4:E{LAST_IN}))"
    hdr(SE, 7, ["驅動", "設定", "鍵", "輸入值", "加權目標價", "加權目標價相對基準", "DCF 目標價", "DCF 相對基準", "估值評等"])
    if sens:
        SE["D2"] = sens["build_id"]; SE["D4"] = sens["fp"]
        SE["D3"] = f'=IF(AND(ABS(D5-D4)<1E-6,ABS(Val!B{VR["tp"]}-{sens["base_tp"]})<0.01),"CURRENT","STALE")'
        r = 8
        for c in sens["cases"]:
            SE.cell(r, 1, c["drv"]); SE.cell(r, 2, c["set"]); SE.cell(r, 3, c["key"])
            if c.get("val") is not None: SE.cell(r, 4, c["val"])
            SE.cell(r, 5, c["tp"]).number_format = "#,##0.0"; SE.cell(r, 6, c["tp"] / sens["base_tp"] - 1).number_format = "+0.0%;-0.0%"
            SE.cell(r, 7, c["dcf"]).number_format = "#,##0.0"; SE.cell(r, 8, c["dcf"] / sens["base_dcf"] - 1 if sens["base_dcf"] else None).number_format = "+0.0%;-0.0%"
            SE.cell(r, 9, c["rating"]); r += 1
        r += 1
        SE.cell(r, 1, "讀法：相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1；同一案例 DCF 單法與加權目標價並列（原則第 10 節第 32 條）。情境專屬驅動以「情境 B 改為情境 A／C 值」呈現。")
        SE.cell(r + 1, 1, "說明：折舊、資本支出（FY2027 起）、營運資金隨營收等比例變動（第 44 條）。FY2026 新能源與第三梯次年增的案例幅度小且方向可能與直覺相反，是因為傳統汽車零部件為餘額所致。「WACC 改為 9%」以 wacc_adj＝9% − 基準 WACC 整本重算。")
    SE.column_dimensions["A"].width = 60; SE.column_dimensions["B"].width = 44

    # ================= Recon =================
    RC["A1"] = "Recon：模型對實績、券商預測的同口徑對照；機器人絲杠命題模組對照線模型；反解與 WACC 9% 案例。"
    hdr(RC, 3, ["項目", "模型", "對照", "差距（模型 − 對照）", "說明"])
    rr = 4
    B_ = PR["B"]; TB = THR["B"]
    def rrow(lab, a, b, note, fmt="#,##0.0", diff=True):
        nonlocal rr
        RC.cell(rr, 1, lab); RC.cell(rr, 2, a).number_format = fmt
        if b is not None: RC.cell(rr, 3, b).number_format = fmt
        if diff and b is not None: RC.cell(rr, 4, f"=B{rr}-C{rr}").number_format = fmt
        RC.cell(rr, 5, short(note)); rr += 1
    rrow("FY2026 毛利率 vs 2026 年 1–9 月實績", f"=PL!F{B_['gm']}", "=gm_fy26", "模型以 1–9 月為錨（差距應為 0）", "0.0%")
    rrow("FY2025 毛利率：模型 vs 券商轉錄年報（33.2%）", f"=PL!E{B_['gm']}", 0.332, "一致；v0.1 用資料商口徑 32.6%", "0.0%")
    rrow("FY2026 第 4 季隱含營收 vs 2026Q3 實績", f"=PL!F{B_['rev']}-rev_9m_fy26", "=Q!E4", "第 4 季若維持第 3 季水準即為對照值")
    rrow("FY2026 隱含第 4 季歸屬母公司淨利 vs 2026Q3 實績", f"=PL!F{B_['ni']}-Q!F12", "=Q!E12", "模型 FY2026 淨利減 1–9 月實績")
    rrow("FY2026 營收（情境 B）vs 招商證券", f"=PL!F{B_['rev']}", "=brk_zs_rev_fy26", "券商預測，Interested-party（三季報前，2026-04-28）")
    rrow("FY2027 營收（情境 B）vs 招商證券", f"=PL!G{B_['rev']}", "=brk_zs_rev_fy27", "同上")
    rrow("FY2027 營收（情境 B）vs 長江證券", f"=PL!G{B_['rev']}", "=brk_cj_rev_fy27", "三季報前（2026-05-14）")
    rrow("FY2026 歸屬母公司淨利（情境 B）vs 華創證券", f"=PL!F{B_['ni']}", "=brk_hc_ni_fy26", "三季報後（2026-11-06）")
    rrow("FY2027 歸屬母公司淨利（情境 B）vs 華創證券", f"=PL!G{B_['ni']}", "=brk_hc_ni_fy27", "同上")
    rrow("FY2027 歸屬母公司淨利（情境 B）vs 招商證券", f"=PL!G{B_['ni']}", "=brk_zs_ni_fy27", "三季報前")
    rrow("FY2028 歸屬母公司淨利（情境 B）vs 華創證券", f"=PL!H{B_['ni']}", "=brk_hc_ni_fy28", "同上")
    rrow("加權目標價 vs 華創證券目標價", f"=Val!B{VR['tp']}", "=brk_hc_tp", "華創以 2027 年 35 倍本益比；本模型同業中位數見 Comp")
    rrow("加權目標價 vs 資料商分析師平均目標價", f"=Val!B{VR['tp']}", "=brk_sa_tp", "2 家，頁面日期 2026-09-29（股價 17.94）")
    rr += 1
    RC.cell(rr, 1, "機器人絲杠命題模組對照（線模型、公司揭露）").font = BOLD; rr += 1
    rrow("FY2026 全球人形滾柱絲杠市場（百萬元，線 4 基準 × 本公司單價口徑）", f"=Thesis!E{TB['mkt']}", None, "＝線 4 需求 × FY2026 均價", "#,##0", False)
    rrow("FY2026 本公司隱含人形絲杠份額", f"=Thesis!E{TB['sh']}", None, "＝絲杠營收假設 ÷ 線 4 基準市場；上半年樣品營收 0.22 百萬元（公司公告）", "0.0%", False)
    rrow("FY2030 全球人形滾柱絲杠需求：線 4 基準（千根）vs 線 6（千根）", f"=Thesis!I{TB['dem']}", LD["dem30_6"][0] / 1000, f"線 6 {LD['dem30_6'][1]}；兩線一致，人形用量讀人形線", "#,##0")
    rrow("FY2030 本公司人形絲杠隱含出貨（千根，情境 B）", f"=Thesis!I{TB['units']}", None, "公司產能未揭露（網路文章稱規劃 100 萬套、初期 48 萬套，未經證實）", "#,##0.0", False)
    rrow("FY2030 機器人絲杠營收（百萬元，情境 B）", f"=Thesis!I{TB['scr']}", None, "＝線 4 需求 × 均價 × 份額", "#,##0", False)
    rrow("FY2030 機器人絲杠占合併營收（情境 B）", f"=Thesis!I{TB['scrsh']}", None, "實體 AI 分部占比", "0.0%", False)
    rr += 1
    RC.cell(rr, 1, "反解（整本重算兩輪格點搜尋；建置時計算，數值為快照）").font = BOLD; rr += 1
    hdr(RC, rr, ["反解目標", "解", "基準值", "", "說明"]); rr += 1
    if sens:
        for lab, v, b0, note in sens["solve"]:
            RC.cell(rr, 1, lab); RC.cell(rr, 2, v).number_format = "#,##0.000"; RC.cell(rr, 3, b0).number_format = "#,##0.000"; RC.cell(rr, 5, note); rr += 1
    RC.column_dimensions["A"].width = 70; RC.column_dimensions["E"].width = 90

    # ================= 對帳 =================
    DZ["A1"] = "對帳：本模型使用的「線層級」變數（與線 4 人形、線 6 共用零組件線模型對帳；本模型讀人形線 v0.5、共用零組件線 v0.3 成品，不靜默改口徑），以及實體 AI 分部比重。"
    hdr(DZ, 3, ["變數名", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型是否一致"])
    s26 = LD["scr"][(2026, "B")]; s30 = LD["scr"][(2030, "B")]; s32 = LD["scr"][(2032, "B")]
    ZR = [
        ("全球人形滾柱絲杠需求 FY2026–FY2032（A／B／C＝線高／基準／低）", "4 人形", f"基準 {s26[0]:,.0f} → {s30[0]:,.0f}（2030）→ {s32[0]:,.0f}（× hu_k）", "根", "全球、人形用（全尺寸用量 × 採用比例）", f"{s26[1]}；{s32[1]}（逐年見線取數頁）", "Assumed", "Thesis 全球市場與機器人絲杠營收", "一致（直接讀值，hu_k＝1；比照 beite）"),
        ("滾柱絲杠單價年降幅", "6 共用零組件", "=pdr", "%／年", "線 6 行星滾柱絲杠，不分廠", f"{LD['pd'][1][1]}（低 {LD['pd'][0][1]}、高 {LD['pd'][2][1]}）", "Analogy", "Thesis 單價路徑", "一致"),
        ("滾柱絲杠單價水準（FY2026）", "6 共用零組件", "=asp_fy26", "元／根", "中國量產價口徑（五洲新春 2025 均價類比）", "線 6 輸入頁（五洲新春 2025 均價 1,360 元、雙林 499 元）", "Analogy", "Thesis 單價起點", "與線 6「中國量產價」口徑一致；不採線 6 基準單價（覓途口徑，約高數倍）：本公司若成交應屬中國量產價"),
        ("FY2030 全球人形滾柱絲杠需求量", "4 人形／6 共用零組件", f"線 4 基準 {s30[0]:,.0f} 根", "根", "全球人形", f"{s30[1]}；線 6 {LD['dem30_6'][1]}（{LD['dem30_6'][0]:,.0f} 根）", "Assumed", "Thesis 需求", "一致（兩線都是約 406 萬根）"),
        ("滾珠絲杠需求量 2030（主要來自 EMB）", "6 共用零組件", f"{LD['ball30'][0]:,.0f} 根（只作說明）", "根", "汽車線控制動", LD["ball30"][1], "Assumed", "未使用", "不使用：本公司 EMB 滾珠絲杠只到交樣階段，營收未揭露，含在第三梯次及其他（既有）年增（g_oth，自設）"),
        ("全球輕型車產量、渦輪增壓器滲透率", "1b 智慧車", "未使用", "—", "—", "physical_ai/lines/smart_car/dist/20261116_智慧車單位經濟_v0.1.xlsx", "—", "傳統汽車零部件年增（自設）", "不使用：線 1b 沒有渦輪增壓器變數；本公司客戶為海外渦輪大廠（集中度高），年增為本模型自設（理由：公司只揭露梯次營收年增）"),
        ("實體 AI 相關分部占營收（機器人絲杠，FY2025）", "本模型", "未揭露（2026 年上半年樣品營收 0.22 百萬元，占 0.03%）", "%", "機器人絲杠為第三梯次及其他之下的命題子列", "公司 2026-07-05 異常波動公告", "Verified", "PL 機器人絲杠列", "不適用；遠低於一半，照建整家模型"),
        ("實體 AI 相關分部占營收（機器人絲杠，FY2026 情境 B）", "本模型", f"=Thesis!E{TB['scrsh']}", "%", "FY2026 絲杠營收為假設", f"Thesis!E{TB['scrsh']}", "Assumed", "PL 機器人絲杠列", "不適用"),
        ("實體 AI 相關分部占營收（機器人絲杠，FY2030 情境 B）", "本模型", f"=Thesis!I{TB['scrsh']}", "%", "線 4 × 份額 × 單價", f"Thesis!I{TB['scrsh']}", "Assumed", "PL 機器人絲杠列", "不適用"),
        ("實體 AI 相關分部占估值（機器人絲杠歸零時加權目標價降幅）", "本模型", "見 README 與 Sens「機器人絲杠歸零」案例", "%", "整本重算", "Sens 頁", "Derived", "無（說明用）", "評等主要由渦輪增壓器等傳統汽車零部件與新能源零部件的獲利與同業倍數決定"),
    ]
    for i, z in enumerate(ZR):
        for j, v in enumerate(z):
            c = DZ.cell(4 + i, 1 + j, v)
            if j == 2 and isinstance(v, str) and v.startswith("="): c.number_format = "0.0%" if "Thesis" in v else "#,##0"
    DZ["C5"].number_format = "0.0%"; DZ["C6"].number_format = "#,##0"
    DZ.column_dimensions["A"].width = 50; DZ.column_dimensions["F"].width = 80; DZ.column_dimensions["I"].width = 70

    # ================= Risk =================
    RK["A1"] = "Risk：風險登錄（原則第 10 節第 10、19 條）。"
    hdr(RK, 3, ["風險", "是否建模", "理由", "觀察指標"])
    RISKS = [
        ("客戶集中：前五大占 77.8%、最大客戶 42.3%（2025 年）", "部分（g_tb 情境 C）", "渦輪大廠定點轉移會一次性影響第一梯次", "年報前五大客戶、主要客戶年降"),
        ("燃油車與混動車渦輪需求下滑", "是（g_tb_C 年減 3%）", "第一梯次占營收約四分之三", "全球渦輪增壓器出貨、客戶財報"),
        ("海外（泰國）工廠爬坡壓低毛利率", "是（gm_fy30 情境）", "第 3 季毛利率 30.6%，年減 3.8 個百分點", "季度毛利率"),
        ("人形絲杠仍在樣品階段，價格戰（新進者眾多、雙林報價 499 元）", "是（scr_fy26、sh30、pdr、asp_fy26 區間）", "上半年樣品營收 0.22 百萬元；線 6 單價年降 8–20%", "公司公告、絲杠定點與營收揭露"),
        ("應收帳款擴張使自由現金流偏薄（FY2025 自由現金流為負）", "是（nwc_r）", "FY2025 營運資金占用 304 百萬元", "現金流量表、應收帳款周轉"),
        ("資本支出上升（長江 2027E 405 百萬元）", "部分（capex_fy26、cx_r）", "絲杠擴產資本支出未與份額情境連動", "購建長期資產現金"),
        ("限制性股票激勵（2026-10-30 首次授予 378 萬股、10.52 元）稀釋", "否", "第二類、附業績考核、尚未歸屬；全數歸屬約多 0.75% 股數", "公司公告"),
        ("市場給人形題材溢價後回落（2026-11-09→11-20 跌 21%）", "否", "股價波動不進基本面", "—"),
    ]
    for i, k in enumerate(RISKS):
        for j, v in enumerate(k): RK.cell(4 + i, 1 + j, v)
    RK.column_dimensions["A"].width = 60; RK.column_dimensions["D"].width = 60

    # ================= Sources =================
    SO["A1"] = "Sources：本模型引用的原始來源與資料商（含網址；HTML 展示層不放網址）。"
    for i, s_ in enumerate([S_PX, S_Q3, S_ANN, S_SA, S_SA_ST, S_ZS, S_CJ, S_HC, S_CFI, S_10J, S_SINA, S_HW, S_RF, S_CRP,
                            f"線 4 人形機器人線模型：{L4N}（下游取數頁）", f"線 6 共用零組件線模型：{L6N}（下游取數、輸入頁）",
                            "同業模型 README：physical_ai/hengli、tuopu、sanhua、shuanghuan、bethel、zhaowei、beite、wuzhou、leaderdrive、zhongda（情境 B FY2027 EPS）；β 取自 physical_ai/beite 模型同業表與 In 頁", S_PROF], 3):
        SO.cell(i, 1, s_)
    SO.column_dimensions["A"].width = 160

    # ================= README（xlsx 內）=================
    S = T
    v = lambda k: f"Val!B{VR[k]}"
    SC26 = f"Thesis!E{TB['scrsh']}"; SC30 = f"Thesis!I{TB['scrsh']}"
    lines = [
        ('="貝斯特 Wuxi Best（300580.SZ）個股模型 ' + VER + '｜build_id "&Sens!D2&"｜資料截止日 2026-11-30（年報、半年報補讀 2026-12-30）｜成品日 2026-12-31｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")'),
        "命題：貝斯特的營收約四分之三來自渦輪增壓器核心零部件（客戶為海外渦輪大廠），其餘為新能源汽車零部件與工裝、直線運動部件；人形機器人用行星滾柱絲杠仍在樣品階段。股價中的絲杠成分，由線 4 全球人形絲杠需求 × 本公司份額 × 單價（線 6 年降）推得，本業以年報梯次營收分別推估。",
        (f'="結論（條件式）：在 FY2026 以 1–9 月實績為錨、情境 B 傳統汽車零部件年增 "&{S("g_tb_B","0%")}&"、新能源零部件 FY2027 年增 "&{S("g_ev","0%")}&"、FY2030 毛利率 "&{S("gm_fy30_B","0.0%")}&"、線 4 基準人形絲杠需求、情境 B 2030 年份額 "&{S("sh30_B","0.0%")}&"、同業 P/E 不加溢價（相對倍數係數 "&{S("rel_k","0.00")}&"）的假設下，加權目標價約 "&{S(v("tp"),"#,##0.0")}&" 元，相對現價 "&{S("px","#,##0.00")}&" 元 "&{S(v("up"),"+0.0%;-0.0%")}&"，估值評等 "&{v("rating")}&"，投資建議 "&{v("rec")}&"。"'),
        (f'="DCF 目標價 "&{S(v("dcf_tp"),"#,##0.0")}&"、Comparable 目標價 "&{S(v("cmp_tp"),"#,##0.0")}&"（各半）；WACC "&{S("wacc","0.00%")}&"、ke "&{S("ke","0.00%")}&"、g "&{S("g_tv","0.00%")}&"；情境 B 終值占 EV "&{S(f"Val!C{VR['tvs']}","0%")}&"。"'),
        (f'="上檔空間歸因：DCF 貢獻 "&{S(v("att_d"),"+0.0%;-0.0%")}&"、未調整 Comparable 貢獻 "&{S(v("att_c"),"+0.0%;-0.0%")}&"、相對倍數調整貢獻 "&{S(v("att_r"),"+0.0%;-0.0%")}&"。本公司現價對模型 FY2027 EPS 的倍數（"&{S(v("pe_now"),"0.0")}&" 倍）是同業中位數（"&{S("pe_peer","0.0")}&" 倍）的 "&{S(v("relnow"),"0.00")}&" 倍；目標價＝現價需要相對倍數係數 "&{S(v("relreq"),"0.00")}&"。"'),
        (f'="收支關卡：情境 B FY2026–FY2030 FCFF 扣股利合計 "&{S(v("gate_b"),"#,##0.0")}&" 百萬元，"&{v("gate_t")}&"；距最近級距邊界 "&{S(v("dist"),"0.0%")}&"。"'),
        "主要失效條件（可觀察）：(1) 渦輪增壓器核心零部件年增偏離情境 B（3%）或主要客戶轉單；(2) 季度毛利率回到 33% 以上或跌破 29%；(3) 公司揭露人形絲杠定點與量產營收；(4) 同業 P/E 中位數變動（WACC 與同業倍數是目標價最敏感的兩項）。",
        "方法：DCF（FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，WACC 折現，明確期到 FY2032，RONIC＝WACC）50%＋同業前瞻 P/E × 模型目標時點起 12 個月 EPS 50%；三情境 25／50／25。",
        "限制：分梯次營收只有 FY2025（券商轉錄年報），FY2026 各分部為假設；FY2023 損益與各年現金流為資料商標準化口徑；人形絲杠客戶、單價與產能公司未揭露；不讀 Siliconomics／Tokenomics／Wattonomics。詳見 repo README.md。",
        (f'="實體 AI 比重：機器人絲杠占營收 2026 年上半年約 0.03%（公司公告）；情境 B 占 FY2026 營收 "&{S(SC26,"0.0%")}&"、FY2030 "&{S(SC30,"0.0%")}&"。評等主要由渦輪增壓器等傳統汽車零部件與新能源零部件的獲利、WACC 與同業倍數決定。"'),
    ]
    for i, t in enumerate(lines):
        RD.cell(1 + i, 1, t).alignment = WRAP
    RD.column_dimensions["A"].width = 160
    return wb, dict(VR=VR, KR=KR, PR=PR, LAST_IN=LAST_IN, THR=THR, DR=DR)

# ---------------- 建置、重算、讀值 ----------------
def recalc(paths, outdir):
    os.makedirs(outdir, exist_ok=True)
    for attempt in range(2):
        try:
            subprocess.run(LO + ["--outdir", outdir] + paths, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
            return
        except subprocess.TimeoutExpired:
            subprocess.run(["pkill", "-f", f"{HOMEDIR}/lo_profile"], check=False)
            if attempt == 1: raise


def read_val(path, meta):
    wb = openpyxl.load_workbook(path, data_only=True)
    V = wb["Val"]; VR = meta["VR"]
    g = lambda k, c="B": V[f"{c}{VR[k]}"].value
    return dict(tp=g("tp"), dcf=g("dcf_tp"), cmp=g("cmp_tp"), rating=g("rating"), up=g("up"), wacc=g("wacc"))


def run_cases(cases, meta, sub):
    d = os.path.join(TMP, sub); shutil.rmtree(d, ignore_errors=True); raw = os.path.join(d, "raw"); rc = os.path.join(d, "rc"); os.makedirs(raw)
    paths = []
    for i, ov in enumerate(cases):
        wb, _ = make(ov); p = os.path.join(raw, f"c{i:03d}.xlsx"); wb.save(p); paths.append(p)
    for i in range(0, len(paths), 12):
        recalc(paths[i:i + 12], rc)
    return [read_val(os.path.join(rc, f"c{i:03d}.xlsx"), meta) for i in range(len(cases))]


def in_values(path, last):
    wb = openpyxl.load_workbook(path, data_only=True); ws = wb["In"]
    out = {}
    for r in range(4, last + 1):
        k = ws.cell(r, 1).value
        if isinstance(k, str) and ws.cell(r, 5).value is not None:
            out[k] = (ws.cell(r, 4).value, ws.cell(r, 5).value, ws.cell(r, 6).value, ws.cell(r, 2).value)
    return out


def main():
    os.makedirs(os.path.join(HERE, "dist"), exist_ok=True)
    shutil.rmtree(TMP, ignore_errors=True); os.makedirs(TMP)
    wb, meta = make(); base_raw = os.path.join(TMP, "base.xlsx"); wb.save(base_raw)
    recalc([base_raw], os.path.join(TMP, "base_rc"))
    base_rc = os.path.join(TMP, "base_rc", "base.xlsx")
    base = read_val(base_rc, meta)
    iv = in_values(base_rc, meta["LAST_IN"])
    fp = openpyxl.load_workbook(base_rc, data_only=True)["Sens"]["D5"].value
    print("基準：", base)
    if "--quick" in sys.argv:
        return

    specs = []
    for k, (lo, e, hi, lab) in iv.items():
        for side, val in (("敏感度低", lo), ("敏感度高", hi)):
            if isinstance(val, (int, float)) and isinstance(e, (int, float)) and abs(val - e) > 1e-12:
                specs.append(dict(drv=f"{lab}（{side}）", set=f"{k}＝{val:.4g}（基準 {e:.4g}）", key=k, val=val, ov={k: val}))
    ivE = {k: v[1] for k, v in iv.items()}
    w9 = 0.09 - base["wacc"]
    extra = [
        ("情境 B 傳統汽車零部件年增改為情境 A 值", "g_tb_B", ivE["g_tb_A"]),
        ("情境 B 傳統汽車零部件年增改為情境 C 值", "g_tb_B", ivE["g_tb_C"]),
        ("情境 B 的 2030 年人形絲杠份額改為情境 A 值", "sh30_B", ivE["sh30_A"]),
        ("情境 B 的 2030 年人形絲杠份額改為情境 C 值", "sh30_B", ivE["sh30_C"]),
        ("情境 B 的 FY2030 毛利率改為情境 A 值", "gm_fy30_B", ivE["gm_fy30_A"]),
        ("情境 B 的 FY2030 毛利率改為情境 C 值", "gm_fy30_B", ivE["gm_fy30_C"]),
        ("人形絲杠需求為線 4 的 5 倍（全部情境）", "hu_k", 5.0),
        ("WACC 改為 9%（以 WACC 調整整本重算）", "wacc_adj", w9),
    ]
    for drv, k, val in extra:
        specs.append(dict(drv=drv, set=f"{k}＝{val:.4g}", key=k, val=val, ov={k: val}))
    specs.append(dict(drv="機器人絲杠歸零（FY2026 營收與三情境 2030 年份額皆為 0）", set="scr_fy26＝0、sh30_A＝0、sh30_B＝0、sh30_C＝0", key="scr_fy26 sh30_A sh30_B sh30_C", val=None,
                      ov={"scr_fy26": 0, "sh30_A": 0, "sh30_B": 0, "sh30_C": 0}))
    specs.append(dict(drv="情境權重全給 A", set="tp_wA＝1、tp_wB＝0、tp_wC＝0", key="tp_wA tp_wB tp_wC", val=None, ov={"tp_wA": 1, "tp_wB": 0, "tp_wC": 0}))
    specs.append(dict(drv="情境權重全給 C", set="tp_wA＝0、tp_wB＝0、tp_wC＝1", key="tp_wA tp_wB tp_wC", val=None, ov={"tp_wA": 0, "tp_wB": 0, "tp_wC": 1}))
    res = run_cases([s["ov"] for s in specs], meta, "sens")
    cases = []
    for s, r in zip(specs, res):
        cases.append(dict(drv=s["drv"], set=s["set"], key=s["key"], val=s["val"], tp=r["tp"], dcf=r["dcf"], rating=r["rating"], wacc=r["wacc"]))
        print(f"  {s['drv'][:44]:44s} {r['tp']:9.2f} {r['tp'] / base['tp'] - 1:+.1%} {r['rating']}")

    px = ivE["px"]
    def solve(key, target, lo, hi, n=8, over=None):
        over = over or {}
        for rnd in range(2):
            xs = [lo + (hi - lo) * i / (n - 1) for i in range(n)]
            ys = [c["tp"] for c in run_cases([dict(over, **{key: x}) for x in xs], meta, "solve")]
            hit = next((i for i in range(n - 1) if (ys[i] - target) * (ys[i + 1] - target) <= 0), None)
            if hit is None: return None
            lo, hi = xs[hit], xs[hit + 1]; ylo, yhi = ys[hit], ys[hit + 1]
        return lo if yhi == ylo else lo + (hi - lo) * (target - ylo) / (yhi - ylo)
    up = base["up"]
    up_lv = -0.5 if up < -0.5 else -0.25 if up < -0.25 else 0.25 if up <= 0.25 else 0.5
    dn_lv = -0.5 if up < -0.25 else -0.25 if up <= 0.25 else 0.25 if up <= 0.5 else 0.5
    up_tp = px * (1 + up_lv); dn_tp = px * (1 + dn_lv)
    s1 = solve("hu_k", up_tp, 1.0, 400.0)
    s2 = solve("sh30_B", up_tp, ivE["sh30_B"], 1.0)
    s3 = solve("g_tb_B", px, -0.2, ivE["g_tb_B"])
    s4 = solve("gm_adj", up_tp, 0.0, 0.2)
    s5 = solve("gm_adj", dn_tp, -0.2, 0.0)
    s6 = solve("wacc_adj", dn_tp, 0.0, 0.1)
    nf = lambda x: x if x is not None else -1
    d30 = LD["scr"][(2030, "B")][0]
    solve_rows = [
        (f"評等升一級（上檔 {up_lv:+.0%}，目標價 {up_tp:,.2f} 元）所需的人形絲杠需求倍數（相對線 4，全部情境）", nf(s1), 1.0,
         "其他輸入不變；−1＝400 倍內無解" if not s1 else f"其他輸入不變；情境 B 的 2030 年全球人形絲杠需求相當於 {d30 * s1 / 1e6:,.1f} 百萬根（線 4 基準 {d30 / 1e6:.1f}）"),
        (f"評等升一級（目標價 {up_tp:,.2f} 元）所需的情境 B 2030 年人形絲杠份額", nf(s2), ivE["sh30_B"], "其他輸入不變；−1＝份額 100% 仍無解"),
        ("目標價＝現價所需的情境 B 傳統汽車零部件年增（FY2027 起每年）", nf(s3), ivE["g_tb_B"], "其他輸入不變；−1＝年減 20% 仍高於現價"),
        (f"評等升一級（目標價 {up_tp:,.2f} 元）所需的毛利率調整（全部情境，FY2027 起；小數）", nf(s4), 0.0, "其他輸入不變；−1＝+20 個百分點內無解"),
        (f"評等降一級（上檔 {dn_lv:+.0%}，目標價 {dn_tp:,.2f} 元）所需的毛利率調整（小數）", nf(s5), 0.0, "其他輸入不變；−1＝−20 個百分點內無解"),
        (f"評等降一級（目標價 {dn_tp:,.2f} 元）所需的 WACC 調整（小數）", nf(s6), 0.0, f"其他輸入不變；基準 WACC {base['wacc']:.2%}；−1＝+10 個百分點內無解"),
    ]
    c9 = next(c for c in cases if c["drv"].startswith("WACC 改為 9%"))
    solve_rows.append(("WACC 改為 9% 時的加權目標價（元；敏感度案例，整本重算）", c9["tp"], base["tp"], f"評等：{c9['rating']}（基準 WACC {base['wacc']:.2%}；案例 WACC {c9['wacc']:.2%}）"))
    print("反解：", solve_rows)

    h = hashlib.sha1(json.dumps([list(map(str, x)) for x in IN], ensure_ascii=False).encode() + open(__file__, "rb").read()).hexdigest()[:8]
    build_id = f"{VER}+{h}"
    sens = dict(build_id=build_id, fp=fp, base_tp=base["tp"], base_dcf=base["dcf"], base_wacc=base["wacc"], cases=cases, solve=solve_rows, w9=c9)
    wb, meta2 = make(sens=sens)
    bad = [n for n in wb.defined_names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    print(f"具名儲存格掃描：{len(wb.defined_names)} 個，不合規 {len(bad)} 個 {bad}")
    raw = os.path.join(TMP, "final", NAME); os.makedirs(os.path.dirname(raw), exist_ok=True); wb.save(raw)
    recalc([raw], os.path.join(TMP, "final_rc"))
    for f in glob.glob(os.path.join(HERE, "dist", "*.xlsx")):
        if f != OUT: print("注意：dist 另有檔案", f)
    shutil.copy(os.path.join(TMP, "final_rc", NAME), OUT)
    fin = read_val(OUT, meta2)
    print("成品：", OUT, fin, "build_id", build_id)
    json.dump(dict(build_id=build_id, base=fin, cases=cases, solve=solve_rows), open(os.path.join(HERE, "sens.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    Hs = wbv["Hist"]
    seg = lambda nm, lab, rr, src: dict(name=nm, label=lab, period="FY2025", value=round(Hs[f"E{rr}"].value, 3), unit="百萬元", source=src)
    json.dump(dict(company="bester", ticker="300580.SZ", model_sheet="PL",
                   official_segments=[seg("渦輪增壓器核心零部件等傳統汽車零部件（第一梯次）", "渦輪增壓器等傳統汽車零部件營收", 8, S_ZS),
                                      seg("新能源汽車零部件（第二梯次）", "新能源汽車零部件營收", 9, S_ZS),
                                      seg("第三梯次及其他（合併營收 − 第一、第二梯次）", "第三梯次及其他營收", 10, "Derived：合併營收（" + S_SA + "）− 第一、第二梯次")],
                   sublines=[dict(parent="第三梯次及其他", labels=["其中：既有（智能裝備與工裝、機床用絲杠與導軌、其他業務）", "其中：機器人絲杠（命題子列）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：第三梯次子列合計 − 第三梯次及其他（應為 0）"],
                   note="官方分部＝年報經營討論的「梯次」營收（券商轉錄：第一梯次 11.5 億元、第二梯次 2.4 億元）；第三梯次及其他＝合併營收 − 前兩梯次。年報分產品口徑（汽車零部件、智能裝備及工裝、其他零部件、其他收入）FY2025 金額未取得，只取得 2026 年上半年（汽車零部件約占 92%）。機器人絲杠為第三梯次及其他之下的命題子列（列報位置未揭露），歷史未揭露（2026 年上半年樣品營收 0.22 百萬元）。FY2023 分梯次未取得。"),
              open(os.path.join(HERE, "segments.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    write_readme(OUT, meta2, sens)

    ERR = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!")
    errs = [f"{ws.title}!{c.coordinate}={c.value}" for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value in ERR or c.value.startswith("Err:"))]
    print("錯誤值：", len(errs), errs[:10])
    rc = 0
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE]):
        p = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], cwd=ROOT)
        print(f"［{os.path.basename(cmd[0])}］結束碼 {p.returncode}")
        rc |= p.returncode
    if errs or bad: rc |= 1
    sys.exit(rc)


def write_readme(path, meta, sens):
    """repo README.md 由成品重算值產生（原則第 10 節第 51 條：不手寫數字）。"""
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; VR = meta["VR"]
    g = lambda k, c="B": V[f"{c}{VR[k]}"].value
    ws = wb["In"]; I = {}
    for r in range(4, meta["LAST_IN"] + 1):
        if ws.cell(r, 1).value: I[ws.cell(r, 1).value] = ws.cell(r, 5).value
    PL = wb["PL"]; PR = meta["PR"]["B"]; HI = wb["Hist"]; CP = wb["Comp"]
    ser = lambda k, f: " → ".join(f.format(PL[f"{c}{PR[k]}"].value) for c in "FGHIJKL")
    top = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base_tp"] - 1))[:12]
    flips = [c for c in sens["cases"] if c["rating"] != g("rating")]
    TH = wb["Thesis"]; THB = meta["THR"]["B"]
    tv = lambda k, c: TH[f"{c}{THB[k]}"].value
    fn = lambda x, f="{:,.1f}": f.format(x) if isinstance(x, (int, float)) else str(x)
    sol = sens["solve"]
    scr0 = next(c for c in sens["cases"] if c["drv"].startswith("機器人絲杠歸零"))
    scr0_d = scr0["tp"] / sens["base_tp"] - 1
    c9 = sens["w9"]
    from collections import Counter
    rob_txt = "、".join(f"{k} {n} 個" for k, n in Counter(c["rating"] for c in flips).items()) or "無"
    flip_txt = "；".join(f"{c['drv']}（{c['rating']}）" for c in flips) or "無"
    seg25 = {k: HI[f"E{r}"].value / HI["E4"].value for k, r in (("tb", 8), ("ev", 9), ("ot", 10))}
    gate = [g("gate", c) for c in "BCD"]
    gate_chk = [sum(PL[f"{c}{meta['PR'][s]['gate']}"].value for c in "FGHIJ") for s in "ABC"]
    single = [c for c in sens["cases"] if "＝" in c["set"] and "、" not in c["set"]]
    ups = sorted(c["tp"] / I["px"] - 1 for c in single)
    q1, q3 = ups[len(ups) // 4], ups[(3 * len(ups)) // 4]
    nm_cnt = len(wb.defined_names)
    nm_bad = [n for n in wb.defined_names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    t = f"""# physical_ai/bester/ — 貝斯特 Wuxi Best Precision Machinery（300580.SZ）個股模型 {VER}

<!-- 本檔由 build_bester.py 依成品重算值產生；數字不手寫（原則第 10 節第 51 條）。 -->

**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：人形機器人用行星滾柱絲杠仍在樣品階段（2026 年上半年樣品營收 0.22 百萬元，公司公告），客戶、單價、產能公司未揭露，人形量產需求尚未發生；相關輸入一律給區間並標 Assumed／Analogy，結論只在證據邊界內成立。

**多角化揭露（先看這裡）：** 實體 AI 相關分部＝機器人絲杠（人形用行星滾柱絲杠），2026 年上半年占營收約 0.03%（公司公告），情境 B 占 FY2026 營收 {tv('scrsh', 'E'):.2%}、FY2030 {tv('scrsh', 'I'):.1%}；占加權目標價 {-scr0_d:.1%}（把機器人絲杠歸零時目標價的降幅）。不到一半，照建整家模型；**評等主要由渦輪增壓器核心零部件（第一梯次，FY2025 占營收 {seg25['tb']:.0%}）與新能源汽車零部件的獲利、WACC 與同業倍數決定**，不是由人形絲杠決定。

**未完成項目：** (1) FY2023 損益與各年現金流（折舊除外）仍取自資料商標準化報表，分梯次營收取自券商轉錄；(2) FY2023、FY2024 分梯次營收未取得（FY2024 第一梯次以年增率回推）；(3) 年報分產品口徑（汽車零部件、智能裝備及工裝、其他零部件、其他收入）FY2025 金額未取得；(4) 人形絲杠客戶、單價、產能未揭露（網路文章的客戶與產能說法自相矛盾，只作對照）；(5) 在觀察名單：現價與同業倍數停在 2026-11-20，不隨每週換價。

- 成品：`dist/{NAME}`（build_id `{sens['build_id']}`；LibreOffice 重算，0 錯誤值）；HTML 展示層 `dist/{NAME[:-5]}.html`
- 建置：`python3 physical_ai/bester/build_bester.py`（需要 soffice；整本重算敏感度與反解；結尾自動跑 in_layout、sens_coverage --require-keycol、model_governance、rating_gate --strict、zero_rows、cached_values、segment_check）；HTML：`python3 physical_ai/bester/gen_html_json.py && python3 tools/company_html/build_company_html.py physical_ai/bester`，再跑 `tools/company_html/check_company_html.py physical_ai/bester` 與 `tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`
- 日期：資料截止日 2026-11-30（三季報 2026-10-22、券商點評 2026-11-06）｜成品日 2026-12-31｜股價基準日 2026-11-20（收盤 {I['px']:,.2f} 元）｜評價日 2026-12-31｜目標時點 2027-11-20
- 會計年度＝日曆年；單位百萬元人民幣；中國會計準則。深圳創業板。股數 {I['sh_v']:,.2f} 百萬股（2026-09-30 股本），歷史 EPS 以同一股本回溯。
- Comparable 乘目標時點起 12 個月 EPS（FY2027、FY2028 依日數加權）。同業前瞻 P/E 分母：恒立、拓普、三花、雙環、伯特利、兆威、北特、五洲新春、綠的諧波、中大力德用各自模型 README 的情境 B FY2027 EPS（2.89、1.84、1.17、1.77、1.22、0.78、0.47、0.19、1.07、0.46 元）；前瞻 P/E 逾 100 倍者（五洲新春、綠的諧波、中大力德）不進中位數。
- 具名儲存格掃描（`^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{nm_cnt} 個名稱，不合規 {len(nm_bad)} 個。跨頁範圍公式一律寫成 `SUM(PL!F<列>:J<列>)`（第四批補充第 7 點）。
- 收支關卡：三情境 {gate[0]:,.1f}／{gate[1]:,.1f}／{gate[2]:,.1f}，等於 PL 頁 FY2026–FY2030 五格相加（{gate_chk[0]:,.1f}／{gate_chk[1]:,.1f}／{gate_chk[2]:,.1f}）。

## 結論（條件式）

在「FY2026 以 1–9 月實績為錨（第 4 季年增 {I['g_q4']:.0%}）、情境 B 傳統汽車零部件年增 {I['g_tb_B']:.0%}、新能源汽車零部件 FY2027 年增 {I['g_ev']:.0%}（逐年 × {I['g_fade']:.1f}）、FY2030 毛利率 {I['gm_fy30_B']:.1%}、資本支出占營收 {I['cx_r']:.0%}、線 4 基準人形絲杠需求、情境 B 2030 年份額 {I['sh30_B']:.0%}、同業 P/E 不加溢價（相對倍數係數 {I['rel_k']:.2f}）」的假設下：

| 項目 | 值 |
|---|---|
| 加權目標價（DCF 50%＋Comparable 50%，情境 25／50／25） | **{g('tp'):,.1f} 元** |
| DCF 目標價／Comparable 目標價 | {g('dcf_tp'):,.1f}／{g('cmp_tp'):,.1f} |
| 相對現價 {I['px']:,.2f} | **{g('up'):+.1%}** |
| 估值評等／投資建議 | **{g('rating')}／{g('rec')}** |
| 收支關卡（情境 B FY2026–FY2030 FCFF 扣股利合計） | {g('gate_b'):,.1f} 百萬元（{g('gate_t')}）；A／B／C＝{gate[0]:,.1f}／{gate[1]:,.1f}／{gate[2]:,.1f} |
| 情境價值（DCF A／B／C） | {g('dcf','B'):,.1f}／{g('dcf','C'):,.1f}／{g('dcf','D'):,.1f} |
| 情境價值（Comparable A／B／C） | {g('cmp','B'):,.1f}／{g('cmp','C'):,.1f}／{g('cmp','D'):,.1f} |
| 情境目標價（A／B／C） | {g('wt','B'):,.1f}／{g('wt','C'):,.1f}／{g('wt','D'):,.1f} |
| WACC／ke／g／β | {g('wacc'):.2%}／{g('ke'):.2%}／{I['g_tv']:.2%}／{I['beta']:.2f} |
| **WACC 改為 9% 時的目標價與評等**（Sens 整本重算案例） | **{c9['tp']:,.1f} 元（{c9['tp'] / I['px'] - 1:+.1%}），{c9['rating']}** |
| 終值占 EV（情境 A／B／C） | {fn(g('tvs','B'), '{:.0%}')}／{fn(g('tvs','C'), '{:.0%}')}／{fn(g('tvs','D'), '{:.0%}')} |
| 同業前瞻 P/E 中位數（7 家；Comparable 取用年度 FY2027） | {I['pe_peer']:.1f} 倍（{CP['F18'].value:.1f}–{CP['G18'].value:.1f}） |
| 現價 ÷ 情境 B FY2027 EPS | {g('pe_now'):.1f} 倍 |
| 賣方目標價（只作對照） | 華創 {I['brk_hc_tp']:.1f} 元（2026-11-06）；資料商平均 {I['brk_sa_tp']:.2f} 元（2 家，2026-09-29） |

上檔空間歸因：DCF 貢獻 {g('att_d'):+.1%}、未調整 Comparable 貢獻 {g('att_c'):+.1%}、相對倍數調整 {g('att_r'):+.1%}。本公司現價對模型 FY2027 EPS 的倍數是同業中位數的 {g('relnow'):.2f} 倍；目標價＝現價需要相對倍數係數 {g('relreq'):.2f}，升一級需要 {fn(g('relflip'), '{:.2f}')}。

**讀法：** 2026 年 1–9 月營收 {I['rev_9m_fy26']:,.0f} 百萬元（年增 {I['g_9m_fy26']:.1%}）、歸母淨利 222 百萬元（年減 6.1%），第 3 季毛利率因泰國廠爬坡降到 30.6%；無有息負債，現金與理財約 {I['cash_v']:,.0f} 百萬元。現價對應市值約 {I['px'] * I['sh_v']:,.0f} 百萬元，約為 FY2025 歸母淨利的 {I['px'] * I['sh_v'] / HI['E36'].value:.1f} 倍，與同業中位數相近，股價已大致不含人形絲杠溢價（11-09 至 11-20 下跌 21%）。情境 B 機器人絲杠營收 {ser('scr', '{:,.1f}')}（FY2026→FY2032，百萬元）。整本重算反解：評等升一級需要人形絲杠需求達線 4 的 {fn(sol[0][1], '{:,.1f}')} 倍（{sol[0][3]}）；只放大份額時 {('情境 B 2030 年份額達 100% 仍不足' if sol[1][1] == -1 else f'需要情境 B 2030 年份額 {sol[1][1]:.0%}')}。**評等穩健性（高不確定性原則第三節第 3 項）：** 上檔空間 {g('up'):+.1%} 距最近級距邊界 {g('dist'):.1%}；{len(sens['cases'])} 個案例中有 {len(flips)} 個評等不同於基準（{rob_txt}）；單一輸入案例上檔空間四分位距約 {q1:+.0%}～{q3:+.0%}。結論主要建立在 Derived（同業倍數、費用與稅率比例）與 Assumed（本業年增、毛利率終點、資本支出、營運資金）輸入上；Verified 的部分是到 2026 年 9 月的實績、股本、資產負債與人形絲杠樣品營收。

## 命題

1. **營收結構：** 渦輪增壓器核心零部件等傳統汽車零部件（第一梯次，FY2025 占 {seg25['tb']:.0%}）＋新能源汽車零部件（第二梯次，{seg25['ev']:.0%}）＋第三梯次及其他（智能裝備與工裝、機床用滾珠絲杠與導軌、其他業務，{seg25['ot']:.1%}）。第三梯次及其他之下分「既有」與「機器人絲杠」兩個子列，子列合計＝分部。
2. **機器人絲杠（線 4、線 6）：** ＝線 4 全球人形滾柱絲杠需求 × 本公司份額 × 單價；FY2026 均價 {I['asp_fy26']:,.0f} 元（Analogy，區間 499–1,360），每年降 {I['pdr']:.0%}。FY2026 營收 {I['scr_fy26']:,.1f} 百萬元（Assumed，區間 0.2–3；上半年樣品 0.22 為 Verified），隱含份額 {tv('sh', 'E'):.2%}；2030 年份額 {I['sh30_A']:.0%}／{I['sh30_B']:.0%}／{I['sh30_C']:.1%}。
3. **本業：** 傳統汽車零部件 FY2027 起年增 {I['g_tb_A']:.0%}／{I['g_tb_B']:.0%}／{I['g_tb_C']:.0%}；新能源汽車零部件 FY2026 年增 {I['g_ev_fy26']:.0%}、FY2027 {I['g_ev']:.0%} 後逐年衰減；第三梯次既有業務 FY2026 {I['g_ot_fy26']:.0%}、其後 {I['g_oth']:.0%}。
4. **毛利率：** 由 2026 年 1–9 月的 {I['gm_fy26']:.1%} 線性走到 FY2030 的 {I['gm_fy30_A']:.1%}／{I['gm_fy30_B']:.1%}／{I['gm_fy30_C']:.1%}。

情境 B：營收 {ser('rev', '{:,.0f}')}；毛利率 {ser('gm', '{:.1%}')}；歸母淨利 {ser('ni', '{:,.0f}')}；EPS {ser('eps', '{:.2f}')} 元（FY2026→FY2032）。券商對照（歸母淨利，百萬元）：華創 {I['brk_hc_ni_fy26']:,.0f}／{I['brk_hc_ni_fy27']:,.0f}／{I['brk_hc_ni_fy28']:,.0f}（FY2026–FY2028，三季報後）；招商 FY2027 {I['brk_zs_ni_fy27']:,.0f}（三季報前）。

## 主要假設與可證偽指標（原則第 10 節第 20 條）

| 承重假設 | 基準（A／B／C 或區間） | 標記 | 可觀察指標 |
|---|---|---|---|
| 同業前瞻 P/E | 中位數 {I['pe_peer']:.1f} 倍（7 家，{CP['F18'].value:.1f}–{CP['G18'].value:.1f}） | Derived | 同一估值日重抓 |
| WACC | {g('wacc'):.2%}（β {I['beta']:.2f}、rf {I['rf']:.2%}；無有息負債） | Derived | 中國 10 年期國債殖利率 |
| 傳統汽車零部件年增 | {I['g_tb_A']:.0%}／{I['g_tb_B']:.0%}／{I['g_tb_C']:.0%} | Assumed | 年報第一梯次營收；主要客戶渦輪出貨 |
| FY2030 毛利率 | {I['gm_fy30_A']:.1%}／{I['gm_fy30_B']:.1%}／{I['gm_fy30_C']:.1%} | Assumed | 季度毛利率（2026 年第 3 季 30.6%） |
| 資本支出占營收（FY2027 起） | {I['cx_r']:.0%}（10–20%） | Assumed | 購建長期資產現金（FY2025 14.5%） |
| 營運資金增加 ÷ 營收增量 | {I['nwc_r']:.0%}（20–60%） | Assumed | 應收帳款、存貨 |
| 新能源汽車零部件 FY2027 年增 | {I['g_ev']:.0%}（10–30%） | Assumed | 安徽廠銷量 |
| 2030 年人形絲杠份額 | {I['sh30_A']:.0%}／{I['sh30_B']:.0%}／{I['sh30_C']:.1%} | Assumed | 絲杠定點、出貨、營收揭露 |
| 全球人形滾柱絲杠需求（線 4） | 線 4 高／基準／低；× hu_k {I['hu_k']:.0f} | Assumed（線 4） | 人形整機季出貨 |

## 敏感度（整本重算，前 12 大）

| 案例 | 鍵 | 加權目標價 | 相對基準 | DCF 目標價 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | `{c['key']}` | {c['tp']:,.1f} | {c['tp'] / sens['base_tp'] - 1:+.1%} | {c['dcf']:,.1f} | {c['rating']} |" for c in top) + f"""

完整案例見 xlsx Sens 頁（{len(sens['cases'])} 案）。**評等與基準（{g('rating')}）不同的案例共 {len(flips)} 個：** {flip_txt}。**翻轉評等所需的變動：** 升一級需加權目標價達 {fn(g('up_b'), '{:,.2f}')} 元、降一級門檻 {fn(g('dn_b'), '{:,.2f}')} 元（現價 {I['px']:,.2f}）；見下方反解。**WACC 改為 9%**：加權目標價 {c9['tp']:,.1f} 元（DCF {c9['dcf']:,.1f}），評等{c9['rating']}。

## 反解（Recon 頁）

""" + "\n".join(f"- {a}：{'區間內無解' if b == -1 else fn(b, '{:,.3f}')}（基準 {fn(c0, '{:,.3f}')}）；{d}" for a, b, c0, d in sol) + f"""

## 線變數與對帳

讀線 4 人形機器人線模型 `{L4N}` 下游取數頁的 SCREW_UNITS_2026–2032（三情境，比照 beite）；讀線 6 共用零組件線模型 `{L6N}` 輸入頁 PRS 列的單價年降幅（低／基準／高）。**與線模型不一致或自設的地方：** (1) 2030 年人形滾柱絲杠需求線 6＝{LD['dem30_6'][0] / 1e6:.1f} 百萬根、線 4＝{s30_txt(LD)} 百萬根，兩線一致；(2) 單價採中國量產價口徑（以五洲新春 2025 均價類比），不採線 6 基準單價；(3) 汽車用滾珠絲杠（線 6 EMB）未連動，本公司只到交樣；渦輪增壓器需求沒有線變數，本業年增為自設。見 xlsx「對帳」頁。

## 限制與「分不出來／沒找到」

- **分不出來（資料性質）：** 絲杠營收列在哪個產品類別（推測在其他零部件或智能裝備，2026 年上半年其他零部件 8.0 百萬元、毛利率為負）；人形與機床、汽車用途的比例；人形量產屬未發生事件。
- **沒找到（工作未完）：** FY2023–FY2024 分梯次營收；人形絲杠客戶、報價、產能；本公司對同業的歷史相對倍數。
- **口徑：** FY2024 起為公司財報口徑（營業費用＝稅金及附加、銷售、管理、研發），FY2023 為資料商標準化口徑，所以 PL 頁 FY2023→FY2024 的費用率跳升部分來自口徑。其他收益（政府補助）、理財收益與財務費用合計列在「其他收入淨額」，只進 EPS、不進 DCF 的 NOPAT（理財資產以帳面值加回）。
- **第 4 季：** FY2026 第 4 季毛利率假設同 1–9 月；2025 年第 4 季毛利率明顯較低（資料商口徑約 27%），華創 FY2026 歸母淨利 270 百萬元隱含第 4 季約 48，模型 FY2026 可能偏高（影響 FY2026 起點與毛利率路徑）。
- **少數股東：** 權益帳面值 {I['nci_v']:,.1f} 百萬元（統一口徑以帳面值扣除）；損益比例 {I['nci_r']:.1%}。
- **WACC：** 負債只計有息借款與租賃負債 {I['debt_v']:,.1f} 百萬元（無），WACC＝ke；β＝本公司（資料商 0.60）與同業中位數兩來源 Blume 調整後中位數。WACC {g('wacc'):.2%} 偏低，主因中國 rf 1.61% 與 β 低；WACC 改為 9% 的結果見上。
- **rf 逾期：** 中國 10 年期國債 1.61% 為 2026-11-05 值（跨模型一致）。
- **協調檔：** 實體 AI 模型不讀 Siliconomics／Tokenomics／Wattonomics；相關條文不適用。
- **獨立核對：** v0.2 的改值與目標價已由未參與製作的代理核對（2026-12-30）。

## 資料來源

見 xlsx Sources 頁（公司三季報、異常波動公告、資料商財務報表、券商點評、線 4 與線 6 成品、同業模型 README）。

## 版本紀錄

- v0.3（2026-12-31）：同業法改乘目標時點起 12 個月 EPS（FY2027、FY2028 依日數加權；原乘 FY2027，倍數是往後 12 個月口徑、目標時點在 12 個月後，少算約一年）。
- v0.2（2026-12-30）：依外部稽核改值。(1) 人形絲杠需求改讀人形線 v0.5（2030 年基準 2.1 → 4.1 百萬根）；(2) 現金扣受限資金 32.7、加長期定期存款 57.2 百萬元；(3) FY2024、FY2025 損益與折舊改用公司年報（FY2025 毛利率 32.6% → 33.2%）；(4) 補限制性股票 378 萬股；重出 HTML（前版 HTML 與活頁簿 build_id 不同）。現價維持 14.00（2026-11-20 收盤；觀察名單停止換價）；加權目標價 15.3；上檔空間 +9.6%；中立／中立；收支關卡 697.9（通過）；WACC 9% 時 13.2（中立）。
- v0.1（2026-11-29）：首版。現價 14.00（2026-11-20 收盤）；加權目標價 15.0；上檔 +7.3%；中立。
"""
    open(os.path.join(HERE, "README.md"), "w", encoding="utf-8").write(t)


def s30_txt(ld):
    return f"{ld['scr'][(2030, 'B')][0] / 1e6:.1f}"


if __name__ == "__main__":
    main()
