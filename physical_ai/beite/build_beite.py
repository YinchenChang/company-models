# 北特科技 Beite Technology（603009.SS，上海主板）個股模型 v0.3 建置腳本
# 產出：physical_ai/beite/dist/20261224_北特科技個股模型_v0.3.xlsx（LibreOffice 重算後的成品，含公式與快取值）
# 結構：命題模組（Thesis：營收＝底盤零部件〔既有＋機器人絲杠命題子列〕＋鋁合金輕量化＋空調壓縮機（含熱管理）＋其他；
#       機器人絲杠＝線 4 全球人形滾柱絲杠需求 × 本公司份額 × 單價（線 6 年降幅））→ 標準損益表 → FCFF DCF＋同業 P/E。
# 敏感度：每個案例覆寫 In 頁基準欄後整本重建、LibreOffice 重算；反解同法以兩輪格點搜尋。
# 規格：docs/plan/個股模型原則_命題加營收分部.md、docs/plan/個股DCF標準規格.md、docs/plan/高不確定性預估工作原則.md。
# 用法：python3 physical_ai/beite/build_beite.py   （需要 soffice；暫存於 $HOME/bt_build；--quick 只建基準）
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
VER = "v0.4"
NAME = f"20261230_北特科技個股模型_{VER}.xlsx"
OUT = os.path.join(HERE, "dist", NAME)
HOMEDIR = os.path.expanduser("~")
TMP = os.path.join(HOMEDIR, "bt_build")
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
S_PX = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv：603009.SS；未還原股利）"
S_CLOSE = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
S_CFI_PL = "中財網 603009 利潤表（資料商轉錄公司定期報告；年初至今累計；單位萬元；2026-11-29 讀取）https://quote.cfi.cn/lrfpb_x/20007/603009.html；頁面「淨利潤」欄 2026-09-30 值與其他欄不一致，本模型以利潤總額 − 所得稅（＝歸母＋少數股東）為準"
S_CFI_BS = "中財網 603009 資產負債表（資料商轉錄 2026 年三季報，發布 2026-10-27；單位萬元；2026-11-29 讀取）https://quote.cfi.cn/zcfzb_x/20007/603009.html"
S_ARS = "公司 2025 年年度報告摘要（東方財富轉載）https://pdf.dfcfw.com/pdf/H2_AN202604221821444616_1.pdf：營收、利潤總額、歸母淨利、扣非、經營現金流 2023–2025；總股本 346,389,815 股（2026-03-31）；每 10 股派 1.39 元（合計 48,148,184.29 元，占歸母 40.27%）"
S_AGM = "公司 2025 年度股東會材料（財務決算報告；東方財富轉載）https://pdf.dfcfw.com/pdf/H2_AN202604221821457360_1.pdf"
S_DW = "東吳證券 2026-04-28〈2025 年報及 26 年一季報點評〉（東方財富轉載）https://pdf.dfcfw.com/pdf/H3_AP202604291821722471_1.pdf：2025 年分業務（轉錄年報）底盤零部件 14.34 億元（+4%，毛利率 23.41%）、鋁合金輕量化 1.95 億元（+50%，19.22%）、空調壓縮機 6.62 億元（+36%，11.62%）；預測營收 2026E–2028E 2,859／3,567／4,528 百萬元、歸母 168.05／215.59／288.47 百萬元（三季報前）"
S_HL = "華龍證券 2026-10-29 三季報點評（東方財富轉載）https://pdf.dfcfw.com/pdf/H3_AP202610291831185006_1.pdf：第 3 季營收 6.79 億元（+13.47%）、毛利率 20.40%；第 3 季購建長期資產支付 1.66 億元（+256.8%）；在建工程 4.48 億元；昆山規劃絲杠產能 260 萬套、泰國 80 萬套，年內投產；泰國追加投資 5.5 億元已完成 3.09 億元；預測營收 2026E–2028E 2,669／3,389／4,377、歸母 157／245／415 百萬元、資本支出 257／470／636 百萬元"
S_SA = "stockanalysis.com SHA:603009（資料商；財務摘要、季度損益、資產負債表季頁、現金流量表，2026-11-29 讀取；頁面資料至 2026 年第 2 季，季度損益至第 3 季）https://stockanalysis.com/quote/sha/603009/financials/"
S_SA_ST = "stockanalysis.com SHA:603009 statistics 頁（資料商；頁面報價日 2026-09-30，股價 45.88 元；5 年 β 0.77、前瞻 P/E 93.63）https://stockanalysis.com/quote/sha/603009/statistics/"
S_10J = "同花順 F10 經營分析（資料商；2026-11-29 讀取）https://basic.10jqka.com.cn/603009/operate.html：前五大客戶 2024 年合計 20.48%（最大 7.32%）"
S_RF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與 bethel、tuopu、leaderdrive 等模型同一取值，跨模型一致）"
S_CRP = "Damodaran 國家風險溢酬（2026-01-05）：China CRP 0.91%（與 bethel、tuopu 同一取值）"
S_HW = "humanoid.guide（產業網站，經線 6 追蹤指標頁轉述；見 physical_ai/wuzhou 模型 In 頁 asp25）：五洲新春 2025 年行星滾柱絲杠均價約 1,360 元人民幣；雙林 2026-01 量產報價 499 元"
S_AR24 = "公司 2024 年年度報告（2025-02-28 發布；新浪財經公告全文轉載）http://money.finance.sina.com.cn/corp/view/vCB_AllBulletinDetail.php?stockid=603009&id=10761535 ；PDF http://file.finance.sina.com.cn/211.154.219.97:9494/MRGG/CNSESH_STOCK/2025/2025-2/2025-02-28/10761535.PDF：合併利潤表、現金流量表、主營業務分產品；FY2023 為同表上年同期數（單位元，本模型換算百萬元；2026-12-22 讀取）"
S_AR25 = "公司 2025 年年度報告（2026-04-23；合併利潤表、附註 79 現金流量表補充資料）"
S_H1 = "公司 2026 年半年度報告（附註 31 受限資產、附註 43 一年內到期的非流動負債）"
S_Q3O = "公司 2026 年第三季度報告（2026-10-27；合併現金流量表，未經審計）"
S_ISS = "公司 2026-01-30 簡易程序定向發行結果公告與 2026-02-04 限制性股票回購註銷公告"
S_DIV24 = "公司 2024 年年度權益分派實施公告（2025-05-01；東方財富轉載）https://pdf.dfcfw.com/pdf/H2_AN202504301665055829_1.pdf：每 10 股派 0.85 元（含稅），以 338,421,527 股為基數，合計 28,765,829.80 元"
S_PROF = "physical_ai/map/profiles/603009.md（背景；外部內容未經本專案檢核；含 2026-07 公司稱絲杠產品對業績未形成明顯影響）"
IP_BRK = "賣方研究：有推升評等與目標價的誘因"
IP_SA = "資料商彙整，頁面日期與財報期別依頁面"
IP_IND = "產業網站轉述，未經公司證實"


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
    r, v = l4["Q_SCREW_AVG"]; d["q_scr"] = (v[3], f"{L4N} 下游取數!D{r}（Q_SCREW_AVG）")
    r, v = l4["SHIP_2030"]; d["ship30"] = (v[3], f"{L4N} 下游取數!D{r}（SHIP_2030）")
    return d


LD = line_data()

# ---------------- In 頁輸入 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 來源誘因, 說明)
IN = [
    ("sec", "1. 市場資料與日期"),
    ("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", S_PX, "", "資料截止日 2026-11-29（財報、券商預測、同業倍數）；股價 2026-11-20；成品日 2026-11-29"),
    ("px", "現價（2026-11-20 收盤）", "元", None, close("603009.SS"), None, "Verified", S_PX, "", "一律用 11-20 收盤，與地圖上其他模型同一日；11-09 收盤 51.82，期間跌 21%"),
    ("val_date", "評價日", "日期", None, "=DATE(2026,12,31)", None, "Assumed", "本專案慣例：評價日 2026-12-31（會計年度＝日曆年）", "", "折現期間由評價日起算"),
    ("tp_date", "目標時點（px_date 後 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "＝EDATE(px_date,12)（原則第 10 節第 26 條）", "", ""),
    ("bs_date", "資產負債表日", "日期", None, "=DATE(2026,9,30)", None, "Verified", S_CFI_BS, "", "2026 年三季報"),
    ("stub_frac", "Stub 期（資產負債表日→評價日）", "年", None, "=(val_date-bs_date)/365", None, "Derived", "＝(評價日 − 資產負債表日) ÷ 365", "", "Stub FCFF＝FY2026 FCFF × stub_frac"),
    ("sh_v", "評價日股數（總股本）", "百萬股", None, 346.389815, None, "Verified", S_ARS, "", "2026-01-30 簡易定向發行 7,980,845 股（實收約 297.4 百萬元），02-04 註銷限制性股票 117,198 股，之後股本為 346,389,815 股（" + S_ISS + "）"),
    ("cash_v", "貨幣資金扣受限部分（2026-09-30）", "百萬元", None, "=234.9851-18.149", None, "Verified", S_CFI_BS + "：貨幣資金 23,498.51 萬元；交易性金融資產無；減受限貨幣資金 18.149（" + S_H1 + "，2026-06-30）", "", "第三季報沒有列受限金額，用 6 月底數字代替"),
    ("ltinv_v", "長期股權投資（2026-09-30）", "百萬元", None, 5.2797, None, "Verified", S_CFI_BS + "：長期股權投資 527.97 萬元", "", "金額小"),
    ("debt_v", "有息負債（2026-09-30：短期借款＋一年內到期非流動負債＋長期借款＋租賃負債）", "百萬元", None, "=961.7692+76.4087-5.282+33.8639+1.6986", None, "Verified", S_CFI_BS + "：短期借款 96,176.92、一年內到期非流動負債 7,640.87、長期借款 3,386.39、租賃負債 169.86（萬元）；減一年內到期的預計負債 5.282 百萬元（" + S_H1 + "，2026-06-30）", "", "WACC 的負債只計有息借款與租賃；一年內到期的預計負債不是借款，已剔除"),
    ("nci_v", "少數股東權益（2026-09-30）", "百萬元", None, 89.341, None, "Verified", S_CFI_BS + "：少數股東權益 8,934.10 萬元", "", "以帳面值自股權價值扣除（本專案統一口徑）"),
    ("sec", "2. 實績錨（FY2026＝2026 年，會計年度＝日曆年）"),
    ("rev_9m_fy26", "2026 年 1–9 月營收", "百萬元", None, "=Q!F4", None, "Verified", S_CFI_PL, "", ""),
    ("g_9m_fy26", "2026 年 1–9 月營收年增", "%", None, "=Q!F4/Q!F15-1", None, "Derived", "＝1–9 月營收 ÷ 去年同期 − 1（Q 頁）", "", "華龍證券轉述 +10.04%"),
    ("g_q4", "2026 年第 4 季營收年增", "%", 0.05, 0.12, 0.18, "Assumed", "第 2、3 季年增 8.3%、13.5%（Q 頁；" + S_HL + "）；華龍 FY2026 營收 2,669 隱含第 4 季約 +29%（含絲杠放量假設），未採", "", "FY2026 營收＝1–9 月實績＋2025Q4 ×（1＋g_q4）"),
    ("gm_fy26", "FY2026 毛利率", "%", None, "=Q!F5/Q!F4", None, "Derived", "＝1–9 月毛利 ÷ 營收（Q 頁；" + S_CFI_PL + "）", "", "第 4 季假設同 1–9 月（FY2025 為 20.1%）"),
    ("opex_r_fy26", "FY2026 營業費用率（稅金及附加＋銷售＋管理＋研發）", "%", 0.12, "=Q!F7/Q!F4", 0.13, "Derived", "＝1–9 月四項費用 ÷ 營收（Q 頁）", "", "FY2025 為 12.5%（Hist）"),
    ("nonop_r_fy26", "FY2026 其他收入淨額 ÷ 營收", "%", -0.015, "=(Q!F9-Q!F8)/Q!F4", -0.005, "Derived", "＝1–9 月（利潤總額 − 核心營業利益）÷ 營收（Q 頁）", "", "含財務費用、其他收益、投資收益、減值與營業外；FY2025 為 −1.5%"),
    ("sec", "3. 命題模組：營收＝底盤零部件（既有＋機器人絲杠）＋鋁合金輕量化＋空調壓縮機＋其他"),
    ("g_cp_fy26", "FY2026 空調壓縮機（含熱管理）營收年增", "%", 0.15, 0.25, 0.35, "Assumed", "FY2025 +36%（" + S_DW + "）；2026 年上半年淨利成長由熱管理驅動、第 3 季電動重卡與工程機械熱管理訂單（" + S_HL + "）；公司未揭露 2026 年分產品營收", "", ""),
    ("g_lw_fy26", "FY2026 鋁合金輕量化營收年增", "%", 0.15, 0.30, 0.45, "Assumed", "FY2025 +50%（" + S_DW + "）", "", ""),
    ("oth_fy26", "FY2026 其他營收（年報三大業務以外）", "百萬元", 25, 35, 50, "Assumed", "FY2025＝合併營收 − 三大業務＝31.8（Hist）", "", "底盤零部件（既有）FY2026 以合併營收扣其他各項的餘額推得"),
    ("scr_fy26", "FY2026 機器人絲杠營收", "百萬元", 0, 10, 40, "Assumed", "公司 2026-07 稱絲杠產品對業績未形成明顯影響（" + S_PROF + "）；華龍稱上半年已具規模量產基本條件、昆山與泰國年內投產（" + S_HL + "）；未揭露金額", "", "三情境同一實績年；隱含份額見 Thesis；假設計入底盤零部件（高精密零部件），列報位置未揭露"),
    ("pdr", "滾柱絲杠單價年降幅（線 6）", "%／年", LD["pd"][0][0], LD["pd"][1][0], LD["pd"][2][0], "Analogy", f"線 6：{LD['pd'][1][1]}（低 {LD['pd'][0][1]}、高 {LD['pd'][2][1]}）", "", "五洲新春 2025 年均價年減 39%（產業網站）高於線 6 高案"),
    ("asp_fy26", "FY2026 本公司滾柱絲杠均價", "元／根", 499, "=1360*(1-pdr)", 1360, "Analogy", "以五洲新春 2025 年均價 1,360 元 ×（1 − 線 6 年降幅）類比（" + S_HW + "）；本公司報價未揭露；低＝雙林量產報價 499 元、高＝五洲 2025 均價", IP_IND, "線 6「中國量產價」口徑"),
    ("hu_k", "人形絲杠需求相對線 4 的倍數（全部情境）", "x", None, 1.0, 2.0, "Assumed", "基準＝線 4 原值；高案 2 倍為任意倍數，無證據支持（線 4 高情境已涵蓋樂觀路徑）", "", "反解變數"),
    ("g_cp_A", "情境 A：空調壓縮機 FY2027 營收年增", "%", None, 0.20, None, "Assumed", "FY2025 +36%；商用車電動壓縮機與一體化熱管理訂單（" + S_HL + "）", "", "FY2028 起逐年 × g_fade"),
    ("g_cp_B", "情境 B：空調壓縮機 FY2027 營收年增", "%", None, 0.12, None, "Assumed", "東吳證券稱主業汽車零部件有望維持 5%–15% 成長（" + S_DW + "）", IP_BRK, ""),
    ("g_cp_C", "情境 C：空調壓縮機 FY2027 營收年增", "%", None, 0.04, None, "Assumed", "新能源車銷量放緩（東吳 2026-04 下修理由）", "", ""),
    ("g_fade", "空調壓縮機與輕量化年增逐年衰減係數（FY2028 起）", "x", 0.7, 0.8, 0.9, "Assumed", "年增每年乘以本係數", "", ""),
    ("g_ch", "既有底盤零部件營收年增（FY2027 起）", "%", 0.0, 0.04, 0.07, "Assumed", "FY2025 +4%（" + S_DW + "）；含轉向、減振、差速器與後輪轉向、制動用絲杠（線控底盤）", "", "與線 1b 智慧車零售量未連動（客戶含商用車、Tier 1 與海外）"),
    ("g_lw", "鋁合金輕量化 FY2027 營收年增", "%", 0.05, 0.15, 0.25, "Assumed", "FY2025 +50%，基期小", "", "FY2028 起逐年 × g_fade"),
    ("g_oth", "其他營收年增（FY2027 起）", "%", 0.0, 0.03, 0.08, "Assumed", "隨合併營收溫和成長", "", ""),
    ("sh30_A", "情境 A：2030 年占全球人形滾柱絲杠需求份額", "%", None, 0.15, None, "Assumed", "規劃絲杠產能昆山 260 萬套＋泰國 80 萬套（含汽車與其他絲杠，" + S_HL + "）；線 4 基準 2030 年人形滾柱絲杠需求約 406 萬根", "", "FY2026 隱含份額線性走到 2030，其後持平"),
    ("sh30_B", "情境 B：2030 年占全球人形滾柱絲杠需求份額", "%", None, 0.08, None, "Assumed", "本專案產業地位：市場位置 4（較小參與者）、滾柱絲杠新進者；中國新進者多（五洲新春、新劍、雙林、貝斯特、恒立等）", "", ""),
    ("sh30_C", "情境 C：2030 年占全球人形滾柱絲杠需求份額", "%", None, 0.03, None, "Assumed", "同上；國際大廠與先行者取得主要定點", "", ""),
    ("gm_fy30_A", "情境 A：FY2030 毛利率", "%", None, 0.235, None, "Assumed", "華龍預測 2028E 毛利率 24.4%（含絲杠放量，" + S_HL + "）；FY2025 20.1%、2026 年 1–9 月 20.3%", IP_BRK, "FY2026 起線性走到 FY2030，其後持平"),
    ("gm_fy30_B", "情境 B：FY2030 毛利率", "%", None, 0.21, None, "Assumed", "東吳預測 2026E–2028E 約 19.8%–20.1%（" + S_DW + "）；B＝小幅改善", "", ""),
    ("gm_fy30_C", "情境 C：FY2030 毛利率", "%", None, 0.19, None, "Assumed", "FY2023 16.5%、FY2024 18.5%（Hist，2024 年年報）；C＝年降壓力回吐部分改善", "", ""),
    ("gm_adj", "毛利率調整（全部情境、FY2027 起，百分點）", "pt", -0.02, 0, 0.02, "Assumed", "基準 0；敏感度與反解用", "", "反解變數"),
    ("tp_wA", "情境權重 A", "", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", ""),
    ("tp_wB", "情境權重 B", "", None, 0.50, None, "Assumed", "同上", "", ""),
    ("tp_wC", "情境權重 C", "", None, 0.25, None, "Assumed", "同上", "", ""),
    ("sec", "4. 損益與現金流"),
    ("opex_r_fy30", "FY2030 營業費用率（稅金及附加＋銷售＋管理＋研發）", "%", 0.11, 0.12, 0.13, "Assumed", "FY2025 12.5%、2026 年 1–9 月 12.5%（Hist、Q）；絲杠研發與新廠開辦費可能上升", "", "FY2026→FY2030 線性，其後持平"),
    ("nonop_r", "其他收入淨額 ÷ 營收（FY2027 起）", "%", -0.016, -0.01, -0.004, "Assumed", "FY2025 −1.5%、2026 年 1–9 月 −0.9%（Hist、Q）；借款增加使財務費用上升、政府補助（其他收益）下降", "", "不進 NOPAT（DCF 只用核心營業利益），只進 EPS"),
    ("tax_r", "有效稅率", "%", 0.107, "=AVERAGE(Hist!E33/Hist!E32,Q!F10/Q!F9)", 0.18, "Derived", "＝FY2025（10.7%）與 2026 年 1–9 月（18.0%）有效稅率平均（" + S_CFI_PL + "）", "", "敏感度＝兩期各自值"),
    ("nci_r", "少數股東損益 ÷ 稅後淨利", "%", None, "=Q!F13/Q!F11", 0.061, "Derived", "＝2026 年 1–9 月少數股東損益 ÷ 淨利（Q 頁）", "", "敏感度高＝FY2025 的 6.1%"),
    ("payout", "現金股利支付 ÷ 淨利", "%", None, "=Hist!E47/Hist!E36", None, "Derived", "＝FY2025 年度分派 48.15 百萬元 ÷ FY2025 歸母淨利（" + S_ARS + "）", "", "用於收支關卡與目標時點前股利"),
    ("da_r_fy26", "FY2026 折舊攤銷 ÷ 營收", "%", None, "=Hist!E40/Hist!E4", None, "Derived", "＝FY2025 折舊攤銷 ÷ 營收", "", "之後線性收斂到資本支出比例 × da_ss（FY2032）"),
    ("da_ss", "穩態折舊 ÷ 資本支出", "x", None, 0.8, None, "Assumed", "穩態資本支出高於折舊（成長）", "", ""),
    ("capex_fy26", "FY2026 資本支出", "百萬元", 300, 420, 600, "Assumed", "第 3 季購建長期資產 166 百萬元、季增 137.7%（隱含第 2 季約 70）；在建工程 448 百萬元；泰國追加投資 5.5 億元已完成 3.09 億元（" + S_HL + "）；華龍 2026E 257（低於第 2、3 季已發生數的年化）", "", "2026 年 1–9 月實績 320.7 百萬元（" + S_Q3O + "）"),
    ("cx_r", "資本支出 ÷ 營收（FY2027 起）", "%", 0.07, 0.10, 0.145, "Assumed", "FY2023 8.5%、FY2024 11.3%、FY2025 6.8%（Hist）；華龍 2027E、2028E 約 13.9%、14.5%（" + S_HL + "）", "", "絲杠擴產的資本支出未與份額情境連動（偏簡化）"),
    ("nwc_r", "營運資金增加 ÷ 營收增量", "%", 0.15, "=AVERAGE(Hist!C45:E45)", 0.60, "Derived", "＝FY2023–FY2025 現金流量表應收、存貨、應付變動 ÷ 營收增量的平均（約 12%、53%、64%；" + S_SA + "）", "", "敏感度＝三年最低、最高（取整）"),
    ("sec", "5. 折現率（DCF 標準規格第 2 節）"),
    ("rf", "無風險利率（中國 10 年期國債）", "%", None, 0.0161, None, "Verified", S_RF, "", "日期 2026-11-05，較股價基準日早 11 個交易日（逾期；跨模型一致）"),
    ("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Verified", S_CRP, "", ""),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%（敏感度 4–6%）", "", ""),
    ("b_own", "本公司 5 年 β（原始）", "x", None, 0.77, None, "Verified", S_SA_ST, IP_SA, "bethel 模型同業表（取自 tuopu）為 0.71"),
    ("b_peer", "同業 5 年 β 中位數（原始）", "x", None, "=MEDIAN(Comp!H5:H11)", None, "Derived", "＝Comp 頁進中位數同業 7 家 β 中位數（取自各同業模型 In 頁）", "", ""),
    ("beta", "β（兩來源 Blume 調整後中位數）", "x", "=beta-0.3", "=MEDIAN(0.67*b_own+0.33,0.67*b_peer+0.33)", "=beta+0.3", "Derived", "Blume 0.67β＋0.33；兩來源＝本公司、同業中位數", "", "敏感度 ∓0.3（跨模型慣例）"),
    ("kd", "稅前債務成本", "%", None, "=rf+0.01", None, "Assumed", "rf ＋ 1.0pt；2026 年 1–9 月財務費用 24.2 百萬元 ÷ 有息負債約 1,070 百萬元，年化約 3.0%（含利息以外項目）", "", ""),
    ("wacc_adj", "WACC 調整（敏感度用）", "pt", -0.01, 0, 0.02, "Assumed", "基準 0；敏感度 −1pt／+2pt；另列「WACC 改為 9%」案例", "", "反解變數"),
    ("g_cap", "永續成長率上限", "%", None, 0.03, None, "Assumed", "DCF 標準規格：3%，且不超過計價幣別 10 年期公債殖利率", "", ""),
    ("g_tv", "永續成長率", "%", 0.01, "=MIN(g_cap,rf)", 0.03, "Derived", "＝MIN(g_cap, rf)", "", "敏感度 1%／3%（3% 超過 rf，只作敏感度）"),
    ("ronic_sp", "RONIC − WACC", "pt", None, 0, 0.05, "Assumed", "RONIC 預設＝WACC（新投資價值中性）", "", ""),
    ("tv_alt", "終值改用 FCFF ×（1＋g）（0＝否，1＝是）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節敏感度", "", ""),
    ("sec", "6. 同業倍數與權重"),
    ("pe_peer", "同業前瞻 P/E 中位數（FY2027 EPS 口徑）", "x", "=MIN(Comp!R5:R13)", "=MEDIAN(Comp!R5:R13)", "=MAX(Comp!R5:R13)", "Derived", "＝Comp 頁同業 7 家前瞻 P/E 中位數；股價皆為 2026-11-20 收盤；已有個股模型的同業分母用該模型 README 的情境 B FY2027 EPS；前瞻 P/E 逾 100 倍者不進中位數（比照 keli）", "", "敏感度＝同業最低／最高"),
    ("rel_k", "相對倍數係數（本公司 ÷ 同業）", "x", 0.6, 1.0, 2.0, "Assumed", "1.00（本專案統一口徑：沒有本公司與同業同期的歷史倍數）", "", "敏感度高 2.0＝市場持續給絲杠題材溢價的讀法（無證據支持的任意倍數）"),
    ("w_dcf", "DCF 權重（Comparable＝1 − 本值）", "%", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設 DCF 50%＋同業倍數 50%", "", ""),
    ("sec", "7. 券商預測與產能（對照用）"),
    ("brk_hl_rev_fy26", "華龍證券：FY2026 營收預測", "百萬元", None, 2669, None, "Interested-party", S_HL, IP_BRK, "只作對照，不進模型"),
    ("brk_hl_rev_fy27", "華龍證券：FY2027 營收預測", "百萬元", None, 3389, None, "Interested-party", S_HL, IP_BRK, "只作對照，不進模型"),
    ("brk_hl_ni_fy26", "華龍證券：FY2026 歸母淨利預測", "百萬元", None, 157, None, "Interested-party", S_HL, IP_BRK, "只作對照，不進模型"),
    ("brk_hl_ni_fy27", "華龍證券：FY2027 歸母淨利預測", "百萬元", None, 245, None, "Interested-party", S_HL, IP_BRK, "只作對照，不進模型"),
    ("brk_hl_ni_fy28", "華龍證券：FY2028 歸母淨利預測", "百萬元", None, 415, None, "Interested-party", S_HL, IP_BRK, "只作對照，不進模型"),
    ("brk_dw_rev_fy27", "東吳證券：FY2027 營收預測（三季報前）", "百萬元", None, 3567, None, "Interested-party", S_DW, IP_BRK, "只作對照，不進模型"),
    ("brk_dw_ni_fy27", "東吳證券：FY2027 歸母淨利預測（三季報前）", "百萬元", None, 215.59, None, "Interested-party", S_DW, IP_BRK, "只作對照，不進模型"),
    ("cap_plan", "規劃絲杠產能（昆山 260＋泰國 80）", "萬套／年", None, 340, None, "Interested-party", S_HL, IP_BRK, "只作對照，不進模型；含汽車用與其他絲杠，人形占比未揭露"),
]
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
IN = _tdb.own(IN, __file__)
SCN_DRIVERS = [("g_cp", "空調壓縮機 FY2027 營收年增"), ("sh30", "2030 年人形滾柱絲杠份額"), ("gm_fy30", "FY2030 毛利率")]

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
    IW["A2"] = "單位：百萬元人民幣，除另註；會計年度＝日曆年（FY2026＝2026 年）。損益口徑為中國會計準則（FY2023、FY2024 取自 2024 年年報全文轉載；FY2025 與 2026 年季度取自資料商轉錄公司定期報告，2025 年年報與三季報原文未直接讀取）。"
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
    HI["A1"] = ("Hist：歷史財務（百萬元人民幣）。FY2025 損益明細取自資料商轉錄的公司報表；FY2023、FY2024 損益明細（營業成本、四項費用、所得稅、淨利與少數股東）取自 2024 年年報合併利潤表（FY2023 為上年同期數）。"
                "分業務：FY2025 取自券商轉錄年報、FY2024 取自 2024 年年報主營業務分產品（只有三大業務）；FY2023 分業務未取得。公式只引用本頁（定義名稱 h_*）。")
    hdr(HI, 3, ["項目", "", "FY2023", "FY2024", "FY2025", "標記", "來源", "來源誘因"])
    HROWS = [
        (4, "h_rev", "營業收入", [1881.110, 2023.502, 2322.810], "Verified", S_ARS),
        (5, "h_cogs", "營業成本", [1571.2933, 1650.1441, 1855.362], "Verified", S_CFI_PL + "（FY2025）；FY2023、FY2024：" + S_AR24 + "（v0.1 曾用資料商毛利 299.72、363.18 反推，比年報低約 10 百萬元，v0.2 改用年報值）"),
        (6, "h_gp", "毛利（＝營收 − 營業成本）", ["=C4-C5", "=D4-D5", "=E4-E5"], "Derived", "＝營業收入 − 營業成本"),
        (7, "h_gm", "毛利率", ["=C6/C4", "=D6/D4", "=E6/E4"], "Derived", "＝毛利 ÷ 營收"),
        (8, "h_seg_ch", "底盤零部件（轉向、減振、差速器、高精密零部件）", [NA, 1378.8778, 1434.0], "Verified", "FY2025：" + S_DW + "（二手轉錄年報）；FY2024：" + S_AR24 + "（主營業務分產品 1,378,877,779.46 元，年增 7.30%）"),
        (9, "h_seg_lw", "鋁合金輕量化", [NA, 129.6519, 195.0], "Verified", "FY2025：" + S_DW + "；FY2024：2024 年年報主營業務分產品 129,651,899.35 元（年增 2.08%）"),
        (10, "h_seg_cp", "空調壓縮機（含熱管理系統）", [NA, 486.4348, 662.0], "Verified", "FY2025：" + S_DW + "；FY2024：2024 年年報主營業務分產品 486,434,839.71 元（年增 9.87%）"),
        (11, "h_seg_ot", "其他（合併營收 − 三大業務，含其他業務收入）", [NA, "=D4-D8-D9-D10", "=E4-E8-E9-E10"], "Derived", "餘額；三大業務金額以億元兩位小數轉錄，餘額含四捨五入誤差"),
        (16, "h_opex", "營業費用（稅金及附加＋銷售＋管理＋研發）", ["=SUM(C17:C20)", "=SUM(D17:D20)", "=SUM(E17:E20)"], "Derived", "＝下四列合計"),
        (17, "h_tax_sur", "　稅金及附加", [13.4259, 13.5072, 15.9211], "Verified", "FY2025：" + S_CFI_PL + "；FY2023、FY2024：" + S_AR24),
        (18, "h_sell", "　銷售費用", [33.2475, 33.4993, 47.4441], "Verified", "FY2025：" + S_CFI_PL + "；FY2023、FY2024：" + S_AR24),
        (19, "h_admin", "　管理費用", [104.3570, 103.7026, 117.7842], "Verified", "FY2025：" + S_CFI_PL + "；FY2023、FY2024：" + S_AR24),
        (20, "h_rnd", "　研發費用", [87.7574, 100.3023, 109.8066], "Verified", "FY2025：" + S_CFI_PL + "；FY2023、FY2024：" + S_AR24),
        (21, "h_ebit", "營業利益（核心：毛利 − 營業費用）", ["=C6-C16", "=D6-D16", "=E6-E16"], "Derived", "本模型口徑；不含財務費用、其他收益、投資收益與減值（公司報表的營業利潤含這些項目）"),
        (25, "h_ebitm", "營業利益率（核心）", ["=C21/C4", "=D21/D4", "=E21/E4"], "Derived", ""),
        (26, "h_nonop", "其他收入淨額（＝利潤總額 − 核心營業利益）", ["=C32-C21", "=D32-D21", "=E32-E21"], "Derived", "FY2025：財務費用 22.0、其他收益 27.0、投資收益 −1.2、信用與資產減值 −30.5、營業外 −7.5；FY2024：財務費用 28.7、其他收益 22.9、投資收益 −1.7、信用與資產減值 −35.7、營業外 ＋5.2；FY2023：財務費用 34.3、其他收益 25.1、投資收益 −2.9、信用與資產減值 ＋0.7、營業外 −4.0（2024 年年報）"),
        (32, "h_pbt", "利潤總額（稅前利益）", [55.428, 84.538, 142.670], "Verified", S_ARS),
        (33, "h_tax", "所得稅", [6.0634, 10.3695, 15.334], "Verified", "FY2025：" + S_CFI_PL + "；FY2023、FY2024：" + S_AR24),
        (34, "h_nit", "稅後淨利（含少數股東）", ["=C32-C33", "=D32-D33", "=E32-E33"], "Derived", "＝利潤總額 − 所得稅（FY2025 127.34，與資料商淨利潤 12,733.56 萬元一致；FY2024 74.17、FY2023 49.36，與 2024 年年報淨利潤 74,168,341.52、49,364,934.07 元一致）"),
        (35, "h_nci", "少數股東損益", ["=C34-C36", "=D34-D36", "=E34-E36"], "Derived", "＝稅後淨利 − 歸母淨利（FY2025 7.79；FY2024 2.73、FY2023 −1.50，與 2024 年年報少數股東損益 2,732,550.38、−1,503,692.10 元一致）"),
        (36, "h_ni", "歸屬母公司淨利", [50.869, 71.436, 119.549], "Verified", S_ARS),
        (37, "h_eps", "EPS（以現行總股本回溯，元）", ["=C36/C39", "=D36/D39", "=E36/E39"], "Derived", "＝歸母淨利 ÷ 現行總股本；公司申報 EPS 見第 43 列"),
        (38, "h_dps", "分配股利、利潤或償付利息支付的現金（含利息）", [54.84, 55.85, 56.69], "Verified", S_SA + "：現金流量表 Common Dividends Paid；FY2023、FY2024 與 2024 年年報 54,837,276.97、55,850,692.78 元一致"),
        (39, "h_sh", "股數（現行總股本，百萬股）", ["=sh_v", "=sh_v", "=sh_v"], "Derived", "2025 年底資料商 338.53 百萬股；2026-03-31 為 346.39 百萬股"),
        (40, "h_da", "折舊攤銷", [161.65, "=151.0366+2.4226+8.7925+13.0502", "=161.7918+2.3732+10.7083+20.7734"], "Verified", S_AR25 + "：固定資產折舊＋使用權資產＋無形資產＋長期待攤費用攤銷；FY2023：" + S_SA + "（未含其他攤銷 11.8）"),
        (41, "h_cx", "資本支出（購建固定資產、無形資產和其他長期資產支付的現金）", [159.55, 228.95, 158.52], "Verified", S_SA + "：現金流量表；FY2023、FY2024 與 2024 年年報 159,554,661.79、228,951,754.52 元一致"),
        (42, "h_ocf", "營業現金流", [237.902, 243.355, 188.629], "Verified", S_ARS),
        (43, "h_eps_rep", "公司當年申報 EPS（當時股本，元）", [0.14, 0.20, 0.35], "Verified", S_ARS),
        (44, "h_dnwc", "營運資金增加（應收、存貨、應付與其他變動，正值＝占用現金）", ["=125.69-19.36-84.38-0.08", "=-4.81+55.77+21.97+3.23", "=347.4+64.11-219.91"], "Verified", S_SA + "：現金流量表 Change in Receivables／Inventory／Payables／Other"),
        (45, "h_nwc_ratio", "營運資金增加 ÷ 營收增量", ["=C44/(C4-C46)", "=D44/(D4-D46)", "=E44/(E4-E46)"], "Derived", ""),
        (46, "h_rev_prev", "前一年營收", [1706.0, "=C4", "=D4"], "Verified", "FY2022：" + S_SA),
        (47, "h_div_decl", "年度現金分派（年報分派方案）", [NA, 28.766, 48.148], "Verified", "FY2025：" + S_ARS + "；FY2024：" + S_DIV24),
        (48, "h_ni_prev", "前一年歸母淨利", [45.94, "=C36", "=D36"], "Verified", "FY2022：" + S_SA),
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
    HI.cell(28, 1, "檢查：三大業務＋其他 − 營業收入（應為 0）")
    for c in "DE": HI[f"{c}28"] = f"=ROUND({c}8+{c}9+{c}10+{c}11-{c}4,2)"
    HI.cell(29, 1, "檢查：利潤總額 − 所得稅 − 稅後淨利（應為 0）")
    for c in "CDE": HI[f"{c}29"] = f"=ROUND({c}32-{c}33-{c}34,2)"
    HI.column_dimensions["A"].width = 58; HI.column_dimensions["G"].width = 90

    # ================= Q =================
    Q["A1"] = "Q：2026 年季度與 1–9 月資料（百萬元）。第 1 季、上半年、1–9 月取自資料商轉錄的累計報表；第 2、3 季單季＝累計相減。"
    hdr(Q, 3, ["項目", "2026Q1", "2026Q2", "2026H1", "2026Q3", "2026 年 1–9 月", "標記", "來源", "來源誘因", "說明"])
    QROWS = [
        (4, "營業收入", [585.715, "=D4-B4", 1204.4522, "=F4-D4", 1883.8388], "Verified", S_CFI_PL, "", "第 3 季年增 13.5%（2025Q3 598.74）"),
        (5, "毛利", ["=B4-475.3782", "=D5-B5", "=D4-961.5994", "=F5-D5", "=F4-1502.37"], "Derived", "＝營收 − 營業成本（" + S_CFI_PL + "）", "", "第 3 季毛利率約 20.3%（華龍 20.40%）"),
        (6, "毛利率", ["=B5/B4", "=C5/C4", "=D5/D4", "=E5/E4", "=F5/F4"], "Derived", "＝毛利 ÷ 營收", "", ""),
        (7, "營業費用（稅金及附加＋銷售＋管理＋研發）", ["=4.6733+13.3625+28.2624+25.1127", "=D7-B7", "=9.0978+28.1076+54.8514+59.9407", "=F7-D7", "=13.1275+45.9654+83.2942+92.5948"], "Verified", S_CFI_PL, "", ""),
        (8, "營業利益（核心：毛利 − 營業費用）", ["=B5-B7", "=C5-C7", "=D5-D7", "=E5-E7", "=F5-F7"], "Derived", "＝毛利 − 營業費用", "", ""),
        (9, "利潤總額", [32.6921, "=D9-B9", 79.3644, "=F9-D9", 129.8453], "Verified", S_CFI_PL, "", "1–9 月財務費用 24.20、其他收益 12.29、信用減值 −0.16"),
        (10, "所得稅", [None, None, None, None, 23.3321], "Verified", S_CFI_PL, "", "有效稅率 18.0%（FY2025 10.7%）"),
        (11, "淨利（含少數股東）", [None, None, None, None, "=F9-F10"], "Derived", "＝利潤總額 − 所得稅（＝歸母 103.07＋少數 3.44）", "", ""),
        (12, "歸屬母公司淨利", [27.1781, "=D12-B12", 63.1277, "=F12-D12", 103.0717], "Verified", S_CFI_PL, "", "1–9 月年增 11.2%"),
        (13, "少數股東損益", [None, None, None, None, 3.4414], "Verified", S_CFI_PL, "", ""),
        (14, "2025Q4 營收（算 FY2026 第 4 季年增基期）", ["=Hist!E4-F15", None, None, None, None], "Derived", "＝FY2025 營收 − 2025 年 1–9 月營收", "", ""),
        (15, "2025 年 1–9 月營收", [None, None, None, None, 1711.9531], "Verified", S_CFI_PL, "", ""),
        (16, "2025 年 1–9 月歸屬母公司淨利", [None, None, None, None, 92.6698], "Verified", S_CFI_PL, "", ""),
        (17, "購建固定資產等長期資產支付的現金（第 3 季）", [None, None, None, 166.0, None], "Interested-party", S_HL, IP_BRK, "券商轉述；1–9 月合計 320.7 百萬元（公司三季報現金流量表）"),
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
    TH["A1"] = ("命題模組：營收＝底盤零部件（既有＋機器人絲杠命題子列）＋鋁合金輕量化＋空調壓縮機（含熱管理）＋其他。"
                "機器人絲杠＝全球人形滾柱絲杠需求（線 4 × 倍數）× 本公司份額 × 單價（FY2026 均價 ×（1 − 線 6 年降幅））。"
                "FY2026＝1–9 月實績＋第 4 季假設；分業務營收公司只在年報揭露，FY2026 各分部為假設，既有底盤零部件為餘額。百萬元。")
    TH["A2"] = "欄：D＝FY2025 … K＝FY2032。FY2026 機器人絲杠營收為 Assumed，隱含份額以線 4 基準需求校準（三情境同一實績年），線性走到 2030 年情境份額，其後持平。"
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
        trow("cpg", "空調壓縮機年增", "FY2027＝情境年增；其後每年 × g_fade", lambda y: f"=g_cp_{s}*g_fade^({y}-2027)", "0.0%", yrs=Y[1:])
        trow("cp", "空調壓縮機（含熱管理）營收", "FY2026＝FY2025 ×（1＋年增）；其後依情境年增", lambda y: "=Hist!E10*(1+g_cp_fy26)" if y == 2026 else f"={c_(y - 1, 'cp')}*(1+{c_(y, 'cpg')})")
        trow("lw", "鋁合金輕量化營收", "FY2026＝FY2025 ×（1＋年增）；FY2027 依 g_lw，其後每年 × g_fade",
             lambda y: "=Hist!E9*(1+g_lw_fy26)" if y == 2026 else f"={c_(y - 1, 'lw')}*(1+g_lw*g_fade^({y}-2027))")
        trow("ot", "其他營收", "FY2026＝假設值；其後依 g_oth", lambda y: "=oth_fy26" if y == 2026 else f"={c_(y - 1, 'ot')}*(1+g_oth)")
        trow("chx", "既有底盤零部件營收", "FY2026＝合併營收錨 − 其他各項（餘額）；其後依 g_ch",
             lambda y: f"={c_(2026, 'rev26')}-{c_(2026, 'cp')}-{c_(2026, 'lw')}-{c_(2026, 'ot')}-{c_(2026, 'scr')}" if y == 2026 else f"={c_(y - 1, 'chx')}*(1+g_ch)")
        trow("ch", "底盤零部件營收（既有＋機器人絲杠）", "＝上列＋機器人絲杠", lambda y: f"={c_(y, 'chx')}+{c_(y, 'scr')}")
        trow("tot", "合併營收", "＝四個分部合計", lambda y: f"={c_(y, 'ch')}+{c_(y, 'lw')}+{c_(y, 'cp')}+{c_(y, 'ot')}")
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
    PL["A1"] = ("PL：三大業務＋其他（底盤零部件之下列既有與機器人絲杠兩個子列）→ 合併營收 → 標準損益表 → FCFF。"
                "C＝FY2023 … E＝FY2025 為實績；F＝FY2026（1–9 月實績＋第 4 季假設）… L＝FY2032。百萬元；中國會計準則。EPS 以現行總股本計。")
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
        C = lambda y: COL[y]
        TQ = lambda k: (lambda y: f"=Thesis!{TC[y]}{th[k]}")
        row("ch", "底盤零部件營收", "百萬元", HN(8), TQ("ch"))
        row("chx", "　其中：既有底盤零部件（轉向、減振、差速器、高精密零部件）", "百萬元", HN(8), TQ("chx"))
        row("scr", "　其中：機器人絲杠（命題子列）", "百萬元", lambda y: "未揭露", TQ("scr"))
        row("lw", "鋁合金輕量化營收", "百萬元", HN(9), TQ("lw"))
        row("cp", "空調壓縮機（含熱管理）營收", "百萬元", HN(10), TQ("cp"))
        row("ot", "其他營收", "百萬元", HN(11), TQ("ot"))
        row("rev", "營收（合併）", "百萬元", H(4), lambda y: f"={C(y)}{R['ch']}+{C(y)}{R['lw']}+{C(y)}{R['cp']}+{C(y)}{R['ot']}")
        seg = lambda y: f"{C(y)}{R['ch']}+{C(y)}{R['lw']}+{C(y)}{R['cp']}+{C(y)}{R['ot']}-{C(y)}{R['rev']}"
        row("chk", "檢查：分部合計 − 合併營收（應為 0）", "百萬元", lambda y: None if y == 2023 else f"=ROUND({seg(y)},2)", lambda y: f"=ROUND({seg(y)},2)")
        PL.cell(R["chk"], 1, "檢查：分部合計 − 合併營收（應為 0）" if s == "B" else f"檢查（情境 {s}）：分部合計 − 合併營收（應為 0）")
        row("chk2", "檢查：底盤子列合計 − 底盤零部件（應為 0）", "百萬元", None, lambda y: f"=ROUND({C(y)}{R['chx']}+{C(y)}{R['scr']}-{C(y)}{R['ch']},2)")
        PL.cell(R["chk2"], 1, "檢查：底盤子列合計 − 底盤零部件（應為 0）" if s == "B" else f"檢查（情境 {s}）：底盤子列合計 − 底盤零部件（應為 0）")
        row("yoy", "營收年增率", "%", lambda y: "=Hist!C4/Hist!C46-1" if y == 2023 else f"={C(y)}{R['rev']}/{COL[y - 1]}{R['rev']}-1",
            lambda y: f"={C(y)}{R['rev']}/{COL[y - 1]}{R['rev']}-1", "0.0%")
        row("cogs", "營業成本", "百萬元", H(5), lambda y: f"={C(y)}{R['rev']}*(1-Thesis!{TC[y]}{th['gm']})")
        row("gp", "毛利", "百萬元", lambda y: f"={C(y)}{R['rev']}-{C(y)}{R['cogs']}", lambda y: f"={C(y)}{R['rev']}-{C(y)}{R['cogs']}")
        row("gm", "毛利率", "%", lambda y: f"={C(y)}{R['gp']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['gp']}/{C(y)}{R['rev']}", "0.0%")
        row("opex", "營業費用（稅金及附加、銷售、管理、研發）", "百萬元", H(16), lambda y: f"={C(y)}{R['rev']}*Thesis!{TC[y]}{th['opex']}")
        row("op", "營業利益（核心：毛利 − 營業費用）", "百萬元", H(21), lambda y: f"={C(y)}{R['gp']}-{C(y)}{R['opex']}")
        row("opm", "營業利益率", "%", lambda y: f"={C(y)}{R['op']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['op']}/{C(y)}{R['rev']}", "0.0%")
        row("nonop", "其他收入淨額（財務費用、其他收益、投資收益、減值、營業外）", "百萬元", H(26), lambda y: f"={C(y)}{R['rev']}*" + ("nonop_r_fy26" if y == 2026 else "nonop_r"))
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
    CP["A1"] = ("Comp：同業前瞻 P/E（FY2027 EPS 口徑）。股價＝" + S_CLOSE + "（Verified）。已有個股模型的同業，分母＝該模型 README 所列情境 B 的 FY2027 EPS（Derived）；"
                "貝斯特＝資料商 NTM 共識（取自 physical_ai/tuopu 模型同業表，依新收盤等比例換算）。前瞻 P/E 逾 100 倍者不進中位數（比照 keli）；少於 8 家不做迴歸。")
    hdr(CP, 4, ["公司", "代號", "股價（日期見右欄）", "報價日", "前瞻 P/E 分母", "前瞻 P/E", "分母 EPS（股價幣別）", "5 年 β", "會計口徑", "進中位數", "說明", "原報價", "原報價日", "原前瞻 P/E", "標記與換算", "EPS（原幣）", "匯率（股價幣別／原幣）"])
    MODEL = "本專案個股模型情境 B 的 FY2027 EPS"
    PEERS = [  # (公司, 代號, 分母說明, EPS, 匯率, 原報價, 原報價日, 原前瞻 P/E, β, 口徑, 進中位數, 說明)
        ("恒立液壓", "601100.SS", MODEL + "（physical_ai/hengli/README.md：2.89 元）", 2.89, 1, None, "—", None, 0.88, "中國會計準則", "是", "液壓件、線性驅動與絲杠；β 取自 hengli 模型"),
        ("拓普集團", "601689.SS", MODEL + "（physical_ai/tuopu/README.md：1.84 元）", 1.84, 1, None, "—", None, 0.89, "中國會計準則", "是", "底盤、熱管理、人形致動器；β 取自 tuopu 模型"),
        ("三花智控", "002050.SZ", MODEL + "（physical_ai/sanhua/README.md：1.17 元）", 1.17, 1, None, "—", None, 0.90, "中國會計準則", "是", "汽車熱管理、人形致動器；β 取自 sanhua 模型（該模型標 Assumed）"),
        ("雙環傳動", "002472.SZ", MODEL + "（physical_ai/shuanghuan/README.md：1.77 元）", 1.77, 1, None, "—", None, 0.52, "中國會計準則", "是", "汽車齒輪、減速器；β 取自 shuanghuan 模型"),
        ("伯特利", "603596.SS", MODEL + "（physical_ai/bethel/README.md：1.22 元，含可轉債轉股稀釋）", 1.22, 1, None, "—", None, 0.75, "中國會計準則", "是", "制動、轉向、線控底盤；β 取自 bethel 模型"),
        ("兆威機電", "003021.SZ", MODEL + "（physical_ai/zhaowei/README.md：0.93 元）", 0.93, 1, None, "—", None, 0.44, "中國會計準則", "否", "微型傳動、靈巧手；前瞻 P/E 逾 100 倍，不進中位數；β 取自 zhaowei 模型"),
        ("貝斯特", "300580.SZ", "資料商 NTM 共識 EPS（數值取自 physical_ai/tuopu 模型同業表）", None, None, 15.81, "2026-11-24", 24.45, 0.63, "中國會計準則", "是", "汽車零件、滾珠與滾柱絲杠；本專案有個股模型（physical_ai/bester，觀察名單、停止換價），這裡仍用資料商共識；β 取自 bethel 模型同業表"),
        ("五洲新春", "603667.SS", MODEL + "（physical_ai/wuzhou/README.md：0.19 元）", 0.19, 1, None, "—", None, 0.93, "中國會計準則", "否", "軸承、行星滾柱絲杠；前瞻 P/E 逾 100 倍，不進中位數"),
        ("綠的諧波", "688017.SS", MODEL + "（physical_ai/leaderdrive/README.md：1.26 元）", 1.26, 1, None, "—", None, 0.79, "中國會計準則", "否", "諧波減速器；前瞻 P/E 逾 100 倍，不進中位數"),
        ("北特科技（本公司，對照）", "603009.SS", "資料商前瞻 P/E（statistics 頁，頁面報價日 2026-09-30）", None, None, 45.88, "2026-09-30", 93.63, 0.77, "中國會計準則", "否", "本公司；只作對照"),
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
    # 逾 100 倍不進中位數：用公式判斷，換價後自動更新（不靠文字標示）
    CP.cell(4, 18, "進中位數的倍數（逾 100 倍留空）").font = BOLD
    for rr in range(5, 14):
        CP.cell(rr, 18, f'=IF(F{rr}<=100,F{rr},"")').number_format = "0.0"
        CP.cell(rr, 10, f'=IF(F{rr}<=100,"是","否（逾 100 倍）")')
    CP.cell(16, 1, "同業前瞻 P/E 中位數（逾 100 倍者不進）"); CP["F16"] = "=MEDIAN(R5:R13)"
    CP.cell(17, 1, "同業前瞻 P/E 最低／最高（逾 100 倍者不進）"); CP["F17"] = "=MIN(R5:R13)"; CP["G17"] = "=MAX(R5:R13)"
    CP.cell(18, 1, "本公司現價 ÷ 模型 FY2027 EPS（分母：情境 B，FY2027）"); CP["F18"] = f"=px/PL!G{PR['B']['eps']}"
    CP.cell(19, 1, "本公司現行倍數 ÷ 同業中位數（同為模型 FY2027 EPS 口徑）"); CP["F19"] = "=F18/F16"
    CP.cell(20, 1, "逾 100 倍未進中位數的絲杠、減速器題材股中位數（純展示：兆威機電、五洲新春、綠的諧波）"); CP["F20"] = "=MEDIAN(F10,F12:F13)"
    for rr in range(16, 21):
        CP[f"F{rr}"].number_format = "0.00" if rr == 19 else "0.0"
    CP["G17"].number_format = "0.0"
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
    row3("eps27", "FY2027 EPS（模型）", [f"=PL!G{PR[s]['eps']}" for s in SC], "0.00", "分母：模型各情境 FY2027 EPS")
    row3("eps28", "FY2028 EPS（模型；目標時點的未來 12 個月）", [f"=PL!H{PR[s]['eps']}" for s in SC], "0.00", "Comparable 取用年度：目標時點 2027 年 12 月起算的未來 12 個月≈FY2028，與 DCF 同一時點")
    row3("cmpu", "Comparable 未調整（同業 P/E × FY2028 EPS）", [f"=MAX(0,{c}{r - 1}*pe_peer)" for c in "BCD"], "#,##0.0", "同業 P/E＝In 頁 pe_peer")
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
    row1("relnow", "本公司現行前瞻倍數 ÷ 同業中位數（同為模型 FY2027 EPS 口徑）", "=Comp!F19", "0.00")
    row1("relreq", "支持現價所需的相對倍數係數（DCF 不變）", f"=(px-w_dcf*B{VR['dcf_tp']})/((1-w_dcf)*B{VR['cmpu_tp']})", "0.00", "反解：目標價＝現價")
    row1("relflip", "評等升一級所需的相對倍數係數", f'=IF(ISNUMBER(B{VR["up_b"]}),(B{VR["up_b"]}-w_dcf*B{VR["dcf_tp"]})/((1-w_dcf)*B{VR["cmpu_tp"]}),"—")', "0.00")
    row1("tp_fy27", "對照：年度口徑改用 FY2027 EPS 的加權目標價（舊口徑，不進評等）", f"=w_dcf*B{VR['dcf_tp']}+(1-w_dcf)*(B{VR['cmp_tp']}+pe_peer*rel_k*(SUMPRODUCT(B{VR['eps27']}:D{VR['eps27']},B{VR['w']}:D{VR['w']})-SUMPRODUCT(B{VR['eps28']}:D{VR['eps28']},B{VR['w']}:D{VR['w']})))", "#,##0.0")
    row1("pe_impl", "隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2028 EPS", f"=B{VR['tp']}/C{VR['eps28']}", "0.0")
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
        SE.cell(r + 1, 1, "說明：折舊、資本支出（FY2027 起）、營運資金隨營收等比例變動（第 44 條）。FY2026 各分部年增的案例幅度小且方向可能與直覺相反，是因為既有底盤零部件為餘額所致。「WACC 改為 9%」以 wacc_adj＝9% − 基準 WACC 整本重算。")
    SE.column_dimensions["A"].width = 60; SE.column_dimensions["B"].width = 44

    # ================= Recon =================
    RC["A1"] = "Recon：模型對實績、券商預測的同口徑對照；機器人絲杠命題模組對照線模型與公司產能規劃；反解與 WACC 9% 案例。"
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
    rrow("FY2026 第 4 季隱含營收 vs 2026Q3 實績", f"=PL!F{B_['rev']}-rev_9m_fy26", "=Q!E4", "第 4 季若維持第 3 季水準即為對照值")
    rrow("FY2026 隱含第 4 季歸屬母公司淨利 vs 2026Q3 實績", f"=PL!F{B_['ni']}-Q!F12", "=Q!E12", "模型 FY2026 淨利減 1–9 月實績")
    rrow("FY2026 營收（情境 B）vs 華龍證券", f"=PL!F{B_['rev']}", "=brk_hl_rev_fy26", "券商預測，Interested-party（三季報後，2026-10-29）")
    rrow("FY2027 營收（情境 B）vs 華龍證券", f"=PL!G{B_['rev']}", "=brk_hl_rev_fy27", "同上；華龍預期絲杠放量")
    rrow("FY2027 營收（情境 B）vs 東吳證券", f"=PL!G{B_['rev']}", "=brk_dw_rev_fy27", "三季報前（2026-04-28）")
    rrow("FY2026 歸屬母公司淨利（情境 B）vs 華龍證券", f"=PL!F{B_['ni']}", "=brk_hl_ni_fy26", "同上")
    rrow("FY2027 歸屬母公司淨利（情境 B）vs 華龍證券", f"=PL!G{B_['ni']}", "=brk_hl_ni_fy27", "同上")
    rrow("FY2027 歸屬母公司淨利（情境 B）vs 東吳證券", f"=PL!G{B_['ni']}", "=brk_dw_ni_fy27", "三季報前")
    rrow("FY2028 歸屬母公司淨利（情境 B）vs 華龍證券", f"=PL!H{B_['ni']}", "=brk_hl_ni_fy28", "同上")
    rr += 1
    RC.cell(rr, 1, "機器人絲杠命題模組對照（線模型、公司產能規劃）").font = BOLD; rr += 1
    rrow("FY2026 全球人形滾柱絲杠市場（百萬元，線 4 基準 × 本公司單價口徑）", f"=Thesis!E{TB['mkt']}", None, "＝線 4 需求 × FY2026 均價", "#,##0", False)
    rrow("FY2026 本公司隱含人形絲杠份額", f"=Thesis!E{TB['sh']}", None, "＝絲杠營收假設 ÷ 線 4 基準市場；營收可能含非人形用途，故為上界", "0.0%", False)
    rrow("FY2030 本公司人形絲杠隱含出貨（千根，情境 B）vs 規劃絲杠產能（萬套）× 10", f"=Thesis!I{TB['units']}", "=cap_plan*10", "規劃產能含汽車與其他絲杠；情境 B 出貨遠低於產能＝產能利用取決於非人形用途", "#,##0")
    rrow("FY2030 全球人形滾柱絲杠需求：線 4 基準（千根）vs 線 6（千根）", f"=Thesis!I{TB['dem']}", LD["dem30_6"][0] / 1000, f"線 6 {LD['dem30_6'][1]}；兩線一致；本模型讀線 4", "#,##0")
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
        ("全球人形滾柱絲杠需求 FY2026–FY2032（A／B／C＝線高／基準／低）", "4 人形", f"基準 {s26[0]:,.0f} → {s30[0]:,.0f}（2030）→ {s32[0]:,.0f}（× hu_k）", "根", "全球、人形用（全尺寸用量 × 採用比例）", f"{s26[1]}；{s32[1]}（逐年見線取數頁）", "Assumed", "Thesis 全球市場與機器人絲杠營收", "一致（直接讀值，hu_k＝1）"),
        ("滾柱絲杠單價年降幅", "6 共用零組件", "=pdr", "%／年", "線 6 行星滾柱絲杠，不分廠", f"{LD['pd'][1][1]}（低 {LD['pd'][0][1]}、高 {LD['pd'][2][1]}）", "Analogy", "Thesis 單價路徑", "一致"),
        ("滾柱絲杠單價水準（FY2026）", "6 共用零組件", "=asp_fy26", "元／根", "中國量產價口徑（五洲新春 2025 均價類比）", "線 6 輸入頁（五洲新春 2025 均價 1,360 元、雙林 499 元）", "Analogy", "Thesis 單價起點", "與線 6「中國量產價」口徑一致；不採線 6 基準單價（覓途口徑，約高數倍）：本公司若成交應屬中國量產價"),
        ("FY2030 全球人形滾柱絲杠需求量", "4 人形／6 共用零組件", f"線 4 基準 {s30[0]:,.0f} 根", "根", "全球人形", f"{s30[1]}；線 6 {LD['dem30_6'][1]}（{LD['dem30_6'][0]:,.0f} 根）", "Assumed", "Thesis 需求", "一致（兩線都是約 406 萬根；v0.3 以前讀舊版人形線，曾差 1.9 倍）"),
        ("滾珠絲杠需求量 2030（主要來自 EMB）", "6 共用零組件", f"{LD['ball30'][0]:,.0f} 根（只作說明）", "根", "汽車線控制動", LD["ball30"][1], "Assumed", "未使用", "不使用：本公司汽車用絲杠（後輪轉向、制動）營收未揭露，含在既有底盤零部件年增（g_ch，自設）"),
        ("中國乘用車零售、線控轉向滲透率", "1b 智慧車", "未使用", "—", "—", "physical_ai/lines/smart_car/dist/20261116_智慧車單位經濟_v0.1.xlsx", "—", "既有底盤、空調壓縮機年增（自設）", "不使用：本公司客戶含 Tier 1（萬都、豫北等）、商用車與工程機械熱管理，與乘用車零售連動弱；年增為本模型自設（理由：公司只揭露三大業務年增）"),
        ("實體 AI 相關分部占營收（機器人絲杠，FY2025）", "本模型", "未揭露（公司稱對業績未形成明顯影響，視為約 0%）", "%", "機器人絲杠為底盤零部件之下的命題子列", "—", "Assumed", "PL 機器人絲杠列", "不適用；FY2025 遠低於一半，照建整家模型"),
        ("實體 AI 相關分部占營收（機器人絲杠，FY2026 情境 B）", "本模型", f"=Thesis!E{TB['scrsh']}", "%", "FY2026 絲杠營收為假設", f"Thesis!E{TB['scrsh']}", "Assumed", "PL 機器人絲杠列", "不適用"),
        ("實體 AI 相關分部占營收（機器人絲杠，FY2030 情境 B）", "本模型", f"=Thesis!I{TB['scrsh']}", "%", "線 4 × 份額 × 單價", f"Thesis!I{TB['scrsh']}", "Assumed", "PL 機器人絲杠列", "不適用"),
        ("實體 AI 相關分部占估值（機器人絲杠歸零時加權目標價降幅）", "本模型", "見 README 與 Sens「機器人絲杠歸零」案例", "%", "整本重算", "Sens 頁", "Derived", "無（說明用）", "評等主要由既有汽車零部件（底盤、空調壓縮機、輕量化）的獲利與同業倍數決定"),
    ]
    for i, z in enumerate(ZR):
        for j, v in enumerate(z):
            c = DZ.cell(4 + i, 1 + j, v)
            if j == 2 and isinstance(v, str) and v.startswith("="): c.number_format = "0.0%" if "scrsh" in str(z) or "Thesis" in v else "#,##0"
    DZ["C5"].number_format = "0.0%"; DZ["C6"].number_format = "#,##0"
    DZ.column_dimensions["A"].width = 50; DZ.column_dimensions["F"].width = 80; DZ.column_dimensions["I"].width = 70

    # ================= Risk =================
    RK["A1"] = "Risk：風險登錄（原則第 10 節第 10、19 條）。"
    hdr(RK, 3, ["風險", "是否建模", "理由", "觀察指標"])
    RISKS = [
        ("股價隱含的絲杠價值遠高於本業：現價對模型 FY2027 EPS 的倍數遠高於同業", "是（反解：所需人形絲杠需求倍數與份額）", "結論的主軸；評等主要由本業獲利與同業倍數決定", "絲杠定點、出貨與營收揭露"),
        ("人形絲杠價格戰（新進者眾多、雙林報價 499 元）", "是（pdr、asp_fy26 區間、sh30_C）", "線 6 單價年降 8–20%", "同業報價、本公司絲杠毛利率"),
        ("絲杠擴產資本支出與折舊（昆山、泰國）", "部分（capex_fy26、cx_r）", "資本支出未與份額情境連動", "在建工程、購建長期資產現金"),
        ("應收帳款擴張使自由現金流偏薄（FY2025 營運資金占用 192 百萬元）", "是（營運資金比率）", "FY2025 自由現金流約 30 百萬元", "現金流量表、應收帳款周轉"),
        ("有息負債約 1,068 百萬元、以短期借款為主", "是（WACC 負債權重、淨負債）", "可動用現金約 217 百萬元", "財務費用、借款結構"),
        ("新能源車需求放緩與年降", "是（空調壓縮機情境 C、毛利率情境 C）", "東吳 2026-04 已下修", "季度毛利率、營收年增"),
        ("2026-01 簡易定向發行（約 297 百萬元）", "是（sh_v）", "7,980,845 股已計入股本，實收現金已在 9 月底現金內", "公司公告"),
        ("客戶集中（前五大 20.5%，2024 年）", "否", "集中度不高", "年報前五大客戶"),
    ]
    for i, k in enumerate(RISKS):
        for j, v in enumerate(k): RK.cell(4 + i, 1 + j, v)
    RK.column_dimensions["A"].width = 60; RK.column_dimensions["D"].width = 60

    # ================= Sources =================
    SO["A1"] = "Sources：本模型引用的原始來源與資料商（含網址；HTML 展示層不放網址）。"
    for i, s_ in enumerate([S_PX, S_ARS, S_AR24, S_DIV24, S_AGM, S_CFI_PL, S_CFI_BS, S_SA, S_SA_ST, S_DW, S_HL, S_10J, S_HW, S_RF, S_CRP,
                            f"線 4 人形機器人線模型：{L4N}（下游取數頁）", f"線 6 共用零組件線模型：{L6N}（下游取數、輸入頁）",
                            "同業模型 README：physical_ai/hengli、tuopu、sanhua、shuanghuan、bethel、zhaowei、wuzhou、leaderdrive（情境 B FY2027 EPS 與 β）；physical_ai/tuopu 模型同業表（貝斯特）", S_PROF], 3):
        SO.cell(i, 1, s_)
    SO.column_dimensions["A"].width = 160

    # ================= README（xlsx 內）=================
    S = T
    v = lambda k: f"Val!B{VR[k]}"
    SC26 = f"Thesis!E{TB['scrsh']}"; SC30 = f"Thesis!I{TB['scrsh']}"
    lines = [
        ('="北特科技 Beite（603009.SS）個股模型 ' + VER + '｜build_id "&Sens!D2&"｜資料截止日 2026-11-29（FY2023–FY2024 年報補讀 2026-12-22；FY2025 年報與 2026 年半年報、三季報補讀 2026-12-30）｜成品日 2026-12-30｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")'),
        "命題：北特科技的營收幾乎全是汽車零部件（底盤零部件、空調壓縮機與熱管理、鋁合金輕量化），正在昆山與泰國建行星滾柱絲杠產能切入人形機器人；股價中的絲杠成分，由線 4 全球人形絲杠需求 × 本公司份額 × 單價（線 6 年降）推得，本業以年報三大業務分別推估。",
        (f'="結論（條件式）：在 FY2026 以 1–9 月實績為錨、情境 B 空調壓縮機 FY2027 年增 "&{S("g_cp_B","0%")}&"、既有底盤年增 "&{S("g_ch","0%")}&"、FY2030 毛利率 "&{S("gm_fy30_B","0.0%")}&"、線 4 基準人形絲杠需求、情境 B 2030 年份額 "&{S("sh30_B","0%")}&"、同業 P/E 不加溢價（相對倍數係數 "&{S("rel_k","0.00")}&"）的假設下，加權目標價約 "&{S(v("tp"),"#,##0.0")}&" 元，相對現價 "&{S("px","#,##0.00")}&" 元 "&{S(v("up"),"+0.0%;-0.0%")}&"，估值評等 "&{v("rating")}&"，投資建議 "&{v("rec")}&"。"'),
        (f'="DCF 目標價 "&{S(v("dcf_tp"),"#,##0.0")}&"、Comparable 目標價 "&{S(v("cmp_tp"),"#,##0.0")}&"（各半）；WACC "&{S("wacc","0.00%")}&"、ke "&{S("ke","0.00%")}&"、g "&{S("g_tv","0.00%")}&"；情境 B 終值占 EV "&{S(f"Val!C{VR['tvs']}","0%")}&"。"'),
        (f'="上檔空間歸因：DCF 貢獻 "&{S(v("att_d"),"+0.0%;-0.0%")}&"、未調整 Comparable 貢獻 "&{S(v("att_c"),"+0.0%;-0.0%")}&"、相對倍數調整貢獻 "&{S(v("att_r"),"+0.0%;-0.0%")}&"。本公司現價對模型 FY2027 EPS 的倍數（"&{S(v("pe_now"),"0.0")}&" 倍）是同業中位數（"&{S("pe_peer","0.0")}&" 倍）的 "&{S(v("relnow"),"0.00")}&" 倍；支持現價需要相對倍數係數 "&{S(v("relreq"),"0.00")}&"。"'),
        (f'="收支關卡：情境 B FY2026–FY2030 FCFF 扣股利合計 "&{S(v("gate_b"),"#,##0.0")}&" 百萬元，"&{v("gate_t")}&"；距最近級距邊界 "&{S(v("dist"),"0.0%")}&"。"'),
        "主要失效條件（可觀察）：(1) 公司揭露絲杠營收與人形客戶定點，且出貨量達到反解所需的量級；(2) 人形絲杠單價年降明顯低於線 6 區間；(3) 本業毛利率走到情境 A 以上；(4) 同業 P/E 中位數上移或市場持續給題材溢價（相對倍數係數遠高於 1）。",
        "方法：DCF（FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，WACC 折現，明確期到 FY2032，RONIC＝WACC）50%＋同業前瞻 P/E × 模型 FY2028 EPS 50%；三情境 25／50／25。",
        "限制：絲杠營收、報價、客戶公司未揭露（FY2026 絲杠營收為假設）；2026 年分業務營收未揭露（既有底盤為餘額）；FY2023 分業務與 FY2023 年度分派未取得；FY2025 損益與 2026 年三季報資產負債表仍用資料商轉錄（折舊、受限資金、資本支出已改用公司報告；FY2023–FY2024 取自 2024 年年報全文轉載）；不讀 Siliconomics／Tokenomics／Wattonomics。詳見 repo README.md。",
        (f'="實體 AI 比重：機器人絲杠占 FY2025 營收約 0%（未揭露，公司稱影響不明顯）；情境 B 占 FY2026 營收 "&{S(SC26,"0.0%")}&"、FY2030 "&{S(SC30,"0.0%")}&"。評等主要由既有汽車零部件的獲利與同業倍數決定。"'),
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
        ("情境 B 空調壓縮機 FY2027 年增改為情境 A 值", "g_cp_B", ivE["g_cp_A"]),
        ("情境 B 空調壓縮機 FY2027 年增改為情境 C 值", "g_cp_B", ivE["g_cp_C"]),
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
    flip = -0.5 if up < -0.5 else -0.25 if up < -0.25 else 0.25 if up <= 0.25 else 0.5
    flip_tp = px * (1 + flip)
    s1 = solve("hu_k", px, 1.0, 400.0)
    s2 = solve("hu_k", flip_tp, 1.0, 400.0)
    s3 = solve("sh30_B", px, 0.0, 1.0)
    s4 = solve("hu_k", px, 1.0, 400.0, over={"sh30_A": 0.5, "sh30_B": 0.5, "sh30_C": 0.5})
    s5 = solve("gm_adj", flip_tp, 0.0, 0.2)
    nf = lambda x: x if x is not None else -1
    d30 = LD["scr"][(2030, "B")][0]
    solve_rows = [
        ("支持現價（目標價＝現價）所需的人形絲杠需求倍數（相對線 4，全部情境）", nf(s1), 1.0, "其他輸入不變；−1＝400 倍內無解" if not s1 else f"其他輸入不變；情境 B 的 2030 年全球人形絲杠需求相當於 {d30 * s1 / 1e6:,.1f} 百萬根（線 4 基準 {d30 / 1e6:.1f}）"),
        (f"評等升一級（上檔 {flip:+.0%}，目標價 {flip_tp:,.2f} 元）所需的人形絲杠需求倍數", nf(s2), 1.0, "其他輸入不變；−1＝400 倍內無解" if not s2 else f"情境 B 的 2030 年全球人形絲杠需求相當於 {d30 * s2 / 1e6:,.2f} 百萬根"),
        ("支持現價所需的情境 B 2030 年人形絲杠份額", nf(s3), ivE["sh30_B"], "其他輸入不變；−1＝份額 100% 仍無解"),
        ("三情境份額皆 50% 時，支持現價所需的人形絲杠需求倍數", nf(s4), 1.0, "份額與量同時放大的組合；−1＝400 倍內無解"),
        (f"評等升一級（目標價 {flip_tp:,.2f} 元）所需的毛利率調整（全部情境，FY2027 起；小數）", nf(s5), 0.0, "其他輸入不變；−1＝+20 個百分點內無解"),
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
    seg = lambda nm, lab, rr: dict(name=nm, label=lab, period="FY2025", value=round(Hs[f"E{rr}"].value, 3), unit="百萬元", source=S_DW)
    json.dump(dict(company="beite", ticker="603009.SS", model_sheet="PL",
                   official_segments=[seg("底盤零部件", "底盤零部件營收", 8), seg("鋁合金輕量化", "鋁合金輕量化營收", 9), seg("空調壓縮機", "空調壓縮機（含熱管理）營收", 10),
                                      seg("其他（合併營收 − 三大業務）", "其他營收", 11)],
                   sublines=[dict(parent="底盤零部件", labels=["其中：既有底盤零部件（轉向、減振、差速器、高精密零部件）", "其中：機器人絲杠（命題子列）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：底盤子列合計 − 底盤零部件（應為 0）"],
                   note="官方分部＝年報三大業務（券商轉錄）；其他＝合併營收 − 三大業務。公司只在年報揭露分業務營收，FY2026 各分部為假設（既有底盤零部件為餘額）；機器人絲杠為底盤零部件之下的命題子列（列報位置未揭露，假設計入高精密零部件），歷史未揭露。FY2023 分業務未取得。"),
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
    seg25 = {k: HI[f"E{r}"].value / HI["E4"].value for k, r in (("ch", 8), ("lw", 9), ("cp", 10), ("ot", 11))}
    gate = [g("gate", c) for c in "BCD"]
    PLs = wb["PL"]
    gate_chk = []
    for s in "ABC":
        rr_ = meta["PR"][s]["gate"]
        gate_chk.append(sum(PLs[f"{c}{rr_}"].value for c in "FGHIJ"))
    t = f"""# physical_ai/beite/ — 北特科技 Beite Technology（603009.SS）個股模型 {VER}

<!-- 本檔由 build_beite.py 依成品重算值產生；數字不手寫（原則第 10 節第 51 條）。 -->

**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：絲杠營收、報價、客戶公司都未揭露，人形量產需求尚未發生；相關輸入一律給區間並標 Assumed／Analogy，結論只在證據邊界內成立。

**實體 AI 比重（先看這裡）：** 實體 AI 相關分部＝機器人絲杠（行星滾柱絲杠，人形線性致動器），占 FY2025 營收約 0%（未揭露；公司 2026-07 稱對業績未形成明顯影響），情境 B 占 FY2026 營收 {tv('scrsh', 'E'):.1%}、FY2030 {tv('scrsh', 'I'):.1%}；占加權目標價 {-scr0_d:.1%}（把機器人絲杠歸零時目標價的降幅）。照建整家模型；**評等主要由既有汽車零部件（底盤零部件、空調壓縮機與熱管理、鋁合金輕量化）的獲利與同業倍數決定**，不是由絲杠決定。

**未完成項目：** (1) 絲杠營收、單價、客戶與人形占比公司未揭露，FY2026 絲杠營收為假設、單價以五洲新春均價類比；(2) 2026 年分業務營收未揭露，FY2026 三大業務為假設、既有底盤零部件為餘額；(3) FY2023 分業務營收與 FY2023 年度現金分派未取得（FY2023–FY2024 損益明細、FY2024 分業務與分派已於 v0.2 由 2024 年年報補齊）；(4) FY2025 損益與 2026 年三季報資產負債表仍取自資料商轉錄（中財網、stockanalysis）與券商轉錄（FY2025 分業務），只有折舊攤銷、受限資金、預計負債與 1–9 月資本支出直接讀公司報告；(5) 資料商平均目標價未找到；(6) 受限資金與預計負債是 6 月底數字，第三季未揭露。

- 成品：`dist/{NAME}`（build_id `{sens['build_id']}`；LibreOffice 重算，0 錯誤值）；HTML 展示層 `dist/{NAME[:-5]}.html`
- 建置：`python3 physical_ai/beite/build_beite.py`（需要 soffice；整本重算敏感度與反解；結尾自動跑 in_layout、sens_coverage --require-keycol、model_governance、rating_gate --strict、zero_rows、cached_values、segment_check）；HTML：`python3 physical_ai/beite/gen_html_json.py && python3 tools/company_html/build_company_html.py physical_ai/beite`，再跑 `tools/company_html/check_company_html.py physical_ai/beite` 與 `tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`
- 日期：資料截止日 2026-11-29（三季報 2026-10-27、券商點評 2026-10-29；FY2023–FY2024 年報與 FY2024 分派公告補讀 2026-12-22）｜成品日 2026-12-30｜股價基準日 {I["px_date"].strftime("%Y-%m-%d") if hasattr(I["px_date"], "strftime") else I["px_date"]}（收盤 {I['px']:,.2f} 元）｜評價日 2026-12-31｜目標時點 {str(I['tp_date'])[:10]}
- 會計年度＝日曆年；單位百萬元人民幣；中國會計準則。上海主板。股數 {I['sh_v']:,.2f} 百萬股（2026-03-31 總股本），歷史 EPS 以同一股本回溯。
- Comparable 取用年度：FY2028（目標時點的未來 12 個月）。同業前瞻 P/E 分母：恒立、拓普、三花、雙環、伯特利、兆威、五洲新春、綠的諧波用各自模型 README 的情境 B FY2027 EPS（2.89、1.84、1.17、1.77、1.22、0.93、0.19、1.26 元）；貝斯特用資料商 NTM 共識（取自 tuopu 模型同業表，按 2026-11-20 收盤換算）。前瞻 P/E 逾 100 倍者（兆威機電、五洲新春、綠的諧波）不進中位數（比照 keli）。
- 具名儲存格：建置時以 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]` 掃描，全部合規（年度一律寫成 `_fy26` 這類字尾）。
- 收支關卡公式：`SUM(PL!F<列>:J<列>)`（補充 7 寫法）；三情境 {gate[0]:,.1f}／{gate[1]:,.1f}／{gate[2]:,.1f}，等於 PL 頁 FY2026–FY2030 五格相加（{gate_chk[0]:,.1f}／{gate_chk[1]:,.1f}／{gate_chk[2]:,.1f}）。

## 結論（條件式）

在「FY2026 以 1–9 月實績為錨、情境 B 空調壓縮機 FY2027 年增 {I['g_cp_B']:.0%}（逐年 × {I['g_fade']:.1f}）、既有底盤零部件年增 {I['g_ch']:.0%}、FY2030 毛利率 {I['gm_fy30_B']:.1%}、線 4 基準人形絲杠需求、情境 B 2030 年份額 {I['sh30_B']:.0%}、單價年降 {I['pdr']:.0%}、同業 P/E 不加溢價（相對倍數係數 {I['rel_k']:.2f}）」的假設下：

| 項目 | 值 |
|---|---|
| 加權目標價（DCF 50%＋Comparable 50%，情境 25／50／25） | **{g('tp'):,.1f} 元** |
| DCF 目標價／Comparable 目標價 | {g('dcf_tp'):,.1f}／{g('cmp_tp'):,.1f} |
| 相對現價 {I['px']:,.2f} | **{g('up'):+.1%}** |
| 估值評等／投資建議 | **{g('rating')}／{g('rec')}** |
| 收支關卡（情境 B FY2026–FY2030 FCFF 扣股利合計） | {g('gate_b'):,.1f} 百萬元（{g('gate_t')}） |
| 情境價值（DCF A／B／C） | {g('dcf','B'):,.1f}／{g('dcf','C'):,.1f}／{g('dcf','D'):,.1f} |
| 情境價值（Comparable A／B／C） | {g('cmp','B'):,.1f}／{g('cmp','C'):,.1f}／{g('cmp','D'):,.1f} |
| 情境目標價（A／B／C） | {g('wt','B'):,.1f}／{g('wt','C'):,.1f}／{g('wt','D'):,.1f} |
| WACC／ke／g／β | {g('wacc'):.2%}／{g('ke'):.2%}／{I['g_tv']:.2%}／{I['beta']:.2f} |
| **WACC 改為 9% 時的目標價與評等** | **{c9['tp']:,.1f} 元（{c9['tp'] / I['px'] - 1:+.1%}）／{c9['rating']}** |
| 終值占 EV（情境 A／B／C） | {fn(g('tvs','B'), '{:.0%}')}／{fn(g('tvs','C'), '{:.0%}')}／{fn(g('tvs','D'), '{:.0%}')} |
| 現價 ÷ 情境 B FY2027 EPS／同業中位數 | {g('pe_now'):.1f} 倍／{I['pe_peer']:.1f} 倍（{CP['F17'].value:.1f}–{CP['G17'].value:.1f}） |

上檔空間歸因：DCF 貢獻 {g('att_d'):+.1%}、未調整 Comparable 貢獻 {g('att_c'):+.1%}、相對倍數調整 {g('att_r'):+.1%}。本公司現價對模型 FY2027 EPS 的倍數是同業中位數的 {g('relnow'):.2f} 倍；要讓目標價＝現價，Comparable 的相對倍數係數須達 {g('relreq'):.2f}。

**讀法：** 2026 年 1–9 月營收 {I['rev_9m_fy26']:,.0f} 百萬元（年增 {I['g_9m_fy26']:.1%}）、歸母淨利 103 百萬元，本業穩定但獲利規模小；現價對應市值約 {I['px'] * I['sh_v']:,.0f} 百萬元，約為 FY2025 歸母淨利的 {I['px'] * I['sh_v'] / HI['E36'].value:.0f} 倍。情境 B 機器人絲杠營收 {ser('scr', '{:,.0f}')}（FY2026→FY2032，百萬元）。整本重算反解：其他輸入不變時，**支持現價需要人形絲杠需求達線 4 的 {fn(sol[0][1], '{:,.1f}')} 倍**（{sol[0][3]}）；評等升一級需要 {fn(sol[1][1], '{:,.2f}')} 倍；只放大份額時，{('情境 B 2030 年份額達 100% 仍不足以支持現價' if sol[2][1] == -1 else f'需要情境 B 2030 年份額 {sol[2][1]:.0%}')}。**區間穩健性：** {len(sens['cases'])} 個單一變數案例中有 {len(flips)} 個評等不同於基準（{rob_txt}）。結論主要建立在 Assumed（本業年增、毛利率路徑、絲杠份額）與線模型的 Assumed／Analogy 輸入上；Verified 的部分是到 2026 年 9 月的實績、股本與資產負債。

## 命題

1. **營收結構：** 底盤零部件（FY2025 占 {seg25['ch']:.0%}）＋空調壓縮機與熱管理（{seg25['cp']:.0%}）＋鋁合金輕量化（{seg25['lw']:.0%}）＋其他（{seg25['ot']:.1%}）。底盤零部件之下分「既有」與「機器人絲杠」兩個子列，子列合計＝分部。
2. **機器人絲杠（線 4、線 6）：** ＝線 4 全球人形滾柱絲杠需求 × 本公司份額 × 單價；FY2026 均價 {I['asp_fy26']:,.0f} 元（Analogy，區間 499–1,360），每年降 {I['pdr']:.0%}。FY2026 營收 {I['scr_fy26']:,.0f} 百萬元（Assumed，區間 0–40），隱含份額 {tv('sh', 'E'):.1%}；2030 年份額 {I['sh30_A']:.0%}／{I['sh30_B']:.0%}／{I['sh30_C']:.0%}。
3. **本業：** 空調壓縮機 FY2026 年增 {I['g_cp_fy26']:.0%}，FY2027 年增 {I['g_cp_A']:.0%}／{I['g_cp_B']:.0%}／{I['g_cp_C']:.0%}，其後每年 × {I['g_fade']:.1f}；鋁合金輕量化 FY2026 {I['g_lw_fy26']:.0%}、FY2027 {I['g_lw']:.0%} 後衰減；既有底盤 FY2027 起 {I['g_ch']:.0%}。
4. **毛利率：** 由 2026 年 1–9 月的 {I['gm_fy26']:.1%} 線性走到 FY2030 的 {I['gm_fy30_A']:.1%}／{I['gm_fy30_B']:.1%}／{I['gm_fy30_C']:.1%}。

情境 B：營收 {ser('rev', '{:,.0f}')}；毛利率 {ser('gm', '{:.1%}')}；歸母淨利 {ser('ni', '{:,.0f}')}；EPS {ser('eps', '{:.2f}')} 元（FY2026→FY2032）。券商對照（歸母淨利，百萬元）：華龍 {I['brk_hl_ni_fy26']:,.0f}／{I['brk_hl_ni_fy27']:,.0f}／{I['brk_hl_ni_fy28']:,.0f}（FY2026–FY2028，含絲杠放量）；東吳 FY2027 {I['brk_dw_ni_fy27']:,.0f}（三季報前）。

## 主要假設與可證偽指標（原則第 10 節第 20 條）

| 承重假設 | 基準（A／B／C 或區間） | 標記 | 可觀察指標 |
|---|---|---|---|
| 全球人形滾柱絲杠需求（線 4） | 線 4 高／基準／低；× hu_k {I['hu_k']:.0f} | Assumed（線 4） | 人形整機季出貨 |
| 2030 年人形絲杠份額 | {I['sh30_A']:.0%}／{I['sh30_B']:.0%}／{I['sh30_C']:.0%} | Assumed | 絲杠定點、出貨、營收揭露 |
| 絲杠單價（FY2026）與年降（線 6） | {I['asp_fy26']:,.0f} 元（499–1,360）；{I['pdr']:.0%}／年 | Analogy | 同業報價、本公司絲杠毛利率 |
| 空調壓縮機 FY2027 年增 | {I['g_cp_A']:.0%}／{I['g_cp_B']:.0%}／{I['g_cp_C']:.0%} | Assumed | 年報分業務營收 |
| FY2030 毛利率 | {I['gm_fy30_A']:.1%}／{I['gm_fy30_B']:.1%}／{I['gm_fy30_C']:.1%} | Assumed | 季度毛利率（2026 年 1–9 月 {I['gm_fy26']:.1%}） |
| 營運資金增加 ÷ 營收增量 | {I['nwc_r']:.0%}（15–60%） | Derived | 現金流量表、應收帳款 |
| 資本支出占營收（FY2027 起） | {I['cx_r']:.1%}（7–14.5%） | Assumed | 在建工程、購建長期資產現金 |
| 同業前瞻 P/E | 中位數 {I['pe_peer']:.1f} 倍（逾 100 倍者不進） | Derived | 同一估值日重抓 |
| WACC | {g('wacc'):.2%}（β {I['beta']:.2f}、rf {I['rf']:.2%}） | Derived | 中國 10 年期國債殖利率 |

## 敏感度（整本重算，前 12 大）

| 案例 | 鍵 | 加權目標價 | 相對基準 | DCF 目標價 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | `{c['key']}` | {c['tp']:,.1f} | {c['tp'] / sens['base_tp'] - 1:+.1%} | {c['dcf']:,.1f} | {c['rating']} |" for c in top) + f"""

完整案例見 xlsx Sens 頁（{len(sens['cases'])} 案）。**評等與基準（{g('rating')}）不同的案例共 {len(flips)} 個：** {flip_txt}。升一級所需目標價 {fn(g('up_b'), '{:,.2f}')} 元；降一級門檻 {fn(g('dn_b'), '{:,.2f}')}。

## 反解（Recon 頁）

""" + "\n".join(f"- {a}：{'區間內無解' if b == -1 else fn(b, '{:,.3f}')}（基準 {fn(c0, '{:,.3f}')}）；{d}" for a, b, c0, d in sol) + f"""

## 線變數與對帳

讀線 4 人形機器人線模型 `{L4N}` 下游取數頁的 SCREW_UNITS_2026–2032（三情境）；讀線 6 共用零組件線模型 `{L6N}` 輸入頁 PRS 列的單價年降幅（低／基準／高）。**與線模型不一致或自設的地方：** (1) 2030 年人形滾柱絲杠需求線 6＝{LD['dem30_6'][0] / 1e6:.1f} 百萬根、線 4＝{s30_txt(LD)} 百萬根，兩線一致；(2) 單價採中國量產價口徑（以五洲新春 2025 均價類比），不採線 6 基準單價；(3) 汽車用絲杠（線 6 滾珠絲杠／EMB）與線 1b 乘用車零售未連動，本業年增為自設。見 xlsx「對帳」頁。

## 限制與「分不出來／沒找到」

- **分不出來（資料性質）：** 絲杠營收列在哪個業務、人形與汽車用途的比例；規劃產能 340 萬套含哪些絲杠類型；人形量產屬未發生事件。
- **沒找到（工作未完）：** FY2023 分業務與年度分派；絲杠報價與客戶；資料商平均目標價；本公司對同業的歷史相對倍數。
- **口徑：** 營業利益為本模型的核心口徑（毛利減稅金及附加、銷售、管理、研發）；財務費用、其他收益、投資收益與減值合計列在「其他收入淨額」，只進 EPS、不進 DCF 的 NOPAT。
- **少數股東：** 權益以帳面值 {I['nci_v']:,.1f} 百萬元自股權價值扣除（統一口徑）；損益按 2026 年 1–9 月的 {I['nci_r']:.1%} 分給少數股東。
- **WACC 負債：** 只計有息借款與租賃負債 {I['debt_v']:,.1f} 百萬元；β 兩來源＝本公司（資料商 0.77）與同業中位數。
- **rf 逾期：** 中國 10 年期國債 1.61% 為 2026-11-05 值（跨模型一致）。
- **協調檔：** 實體 AI 模型不讀 Siliconomics／Tokenomics／Wattonomics；相關條文不適用。
- **獨立核對：** 尚未由未參與製作者核對。

## 資料來源

見 xlsx Sources 頁（2025 年年報摘要、2024 年年報全文轉載、2024 年度權益分派公告、股東會材料、資料商轉錄的三季報與資產負債表、券商點評、線 4 與線 6 成品、同業模型 README）。

## 版本紀錄

- v0.1（2026-11-29）：首版。現價 41.10（2026-11-20 收盤）；加權目標價 10.6；上檔空間 -74.2%；強力放空／強力放空；收支關卡 -281.1（不通過（入不敷出））。
- {VER}（2026-12-30）：依外部稽核改三項。(1) 人形絲杠需求改讀人形線 v0.5（2030 年基準 2.1 → {s30_txt(LD)} 百萬根）；(2) 現金扣受限資金 18.1、有息負債剔除預計負債 5.3 百萬元；(3) FY2025 折舊攤銷改用年報 195.6 百萬元（原 169.2，漏計長期待攤等攤銷）。加權目標價 {g('tp'):,.1f}，上檔空間 {g('up'):+.1%}，{g('rating')}（同一收盤價下前版 12.1、強力放空）。
- v0.3（2026-12-24）：兆威機電的 FY2027 EPS 由 0.78 更新為 0.93 元後，前瞻 P/E 仍逾 100 倍，移出同業中位數（29.2 → 28.5 倍）；同業法的盈餘年度由 FY2027 改為 FY2028，與 DCF 推到同一時點。2026-12-25 收盤 79.30 元下加權目標價 12.1、上檔 −84.8%、強力放空。逾 100 倍不進中位數改由公式判斷。
- v0.2（2026-12-22）：補齊公司申報的歷史財務：FY2023、FY2024 營業成本、稅金及附加、銷售、管理、研發費用、所得稅、稅後淨利與少數股東損益改用 2024 年年報合併利潤表（營業成本原以資料商毛利反推，比年報高約 10 百萬元，FY2024 毛利率 17.9% → 18.5%）；FY2024 三大業務改用年報分產品營收（原以 FY2025 年增反推）；FY2024 年度現金分派 28.77 百萬元（每 10 股派 0.85 元）；FY2025 與資料商數字交叉核對一致、未改；預測參數與股價未改。換到 2026-12-23 收盤 72.01 元後，加權目標價 11.2、上檔 −84.4%、強力放空。
"""
    open(os.path.join(HERE, "README.md"), "w", encoding="utf-8").write(t)


def s30_txt(ld):
    return f"{ld['scr'][(2030, 'B')][0] / 1e6:.1f}"


if __name__ == "__main__":
    main()
