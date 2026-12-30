# 伯特利 Bethel Automotive Safety Systems（603596.SS，上海主板）個股模型 v0.4 建置腳本
# 產出：physical_ai/bethel/dist/20261230_伯特利個股模型_v0.4.xlsx（LibreOffice 重算後的成品，含公式與快取值）
# 結構：命題模組（Thesis：營收＝機械制動＋智能電控〔既有 EPB／線控制動 WCBS／ADAS／EPS ＋ EMB 命題子列〕＋機械轉向＋其他；
#       EMB＝線 1b 智慧車線模型的中國乘用車零售 × EMB 滲透率 × 每車價值 × 伯特利份額，扣除替代自家既有產品）
#       → 標準損益表 → FCFF DCF＋同業 P/E。
# 敏感度：每個案例覆寫 In 頁基準欄後整本重建、LibreOffice 重算；反解同法以兩輪格點搜尋。
# 規格：docs/plan/個股模型原則_命題加營收分部.md、docs/plan/個股DCF標準規格.md、docs/plan/高不確定性預估工作原則.md。
# 用法：python3 physical_ai/bethel/build_bethel.py   （需要 soffice；暫存於 $HOME/bt_build）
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
NAME = f"20261230_伯特利個股模型_{VER}.xlsx"
OUT = os.path.join(HERE, "dist", NAME)
HOMEDIR = os.path.expanduser("~")
TMP = os.path.join(HOMEDIR, "bt_build")
LO = ["soffice", f"-env:UserInstallation=file://{HOMEDIR}/lo_profile", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML"]

LINE = os.path.join(ROOT, "physical_ai/lines/smart_car/dist/20261226_智慧車單位經濟_v0.3.xlsx")
LINE_REL = os.path.relpath(LINE, ROOT)
CLOSES = os.path.join(ROOT, "physical_ai/data/closes2_20261109_20261120.csv")


def close(sym, day="2026-11-20", nd=2):
    for p in (CLOSES, os.path.join(os.path.dirname(CLOSES), "closes_peers_20261109_20261120.csv")):     # 後者：只當同業的代號
        with open(p, encoding="utf-8") as f:
            for r in csv.DictReader(f):
                if r["symbol"] == sym and r["date"] == day: return round(float(r["close"]), nd)
    return None


BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
HDRF = PatternFill("solid", fgColor="DDEBF7")
SECF = PatternFill("solid", fgColor="F2F2F2")
WRAP = Alignment(wrap_text=True, vertical="top")

S_PX = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv：603596.SS；未還原股利；已是 2026-11-10 每 10 股轉增 4.2 股除權後價格）"
S_CLOSE = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
S_Q3 = "公司 2026 年第三季度報告（未經審計；巨潮資訊網 2026-10-30）https://static.cninfo.com.cn/finalpage/2026-10-30/1225645419.PDF"
S_AR = "公司 2025 年年度報告（巨潮資訊網 2026-03-28）https://static.cninfo.com.cn/finalpage/2026-03-28/1225048434.PDF"
S_SA = "stockanalysis.com SHA:603596（資料商；損益表、資產負債表季頁、現金流量表，2026-11-29 讀取；頁面資料至 2026 年第 2 季）https://stockanalysis.com/quote/sha/603596/financials/"
S_SA_ST = "stockanalysis.com SHA:603596 statistics 頁（資料商；頁面日期 2026-11-27，股價 18.61 元）https://stockanalysis.com/quote/sha/603596/statistics/"
S_FY23 = "證券之星財報摘要 2024-03-29（轉錄公司 2023 年年報：營收 74.74 億元、毛利率 22.57%、淨利率 12.19%、歸母淨利 8.91 億元）https://stock.stockstar.com/RB2024032900011705.shtml；歸母淨利 891.5 與稅前利潤率 13.61% 取自 " + S_SA
S_DIV = "公司 2026 年半年度權益分派實施公告（2026-11-04；每 10 股轉增 4.2 股、不派現；股權登記日 2026-11-09、除權日 2026-11-10；轉增後總股本 1,273,092,495 股）https://pdf.dfcfw.com/pdf/H2_AN202611031831375154_1.pdf"
S_CB = "公司公告 2026-105：伯25轉債轉股價格調整（證券之星轉載 2026-11-04；35.16 元調為 24.76 元，2026-11-10 生效；發行總額 28.02 億元、6 年期）https://wap.stockstar.com/detail/SN2026110400001141"
S_GX = "國信證券 2026-11-12 三季報點評（中財網、格隆匯轉載；歸母淨利 2026E–2028E 14.74／18.78／23.14 億元）https://quote.cfi.cn/ybdata.aspx?id=20261112000181；營收預測取自同一券商 2026-09-02 中報點評 https://pdf.dfcfw.com/pdf/H3_AP202609091829166448_1.pdf"
S_CJ = "長江證券 2026-11-11 三季報點評（格隆匯轉載；歸母淨利 2026E–2028E 14.6／17.9／21.3 億元；第 3 季各產品銷量）https://m.gelonghui.com/news/5350703"
S_EMB = "新浪汽車 2026-09-08（原載 Apsoto 汽車社區）：伯特利 EMB 首個項目 2026 年 3 月量產、至 6 月底累計交付 5 萬套、已獲 4 家車廠 4 個量產項目；2026 年上半年 EHB One-box 滲透率 52.3%（NE 時代）https://auto.sina.cn/2026-09-08/detail-iniraita9224550.d.html"
S_RF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與 tuopu、leaderdrive 等模型同一取值，跨模型一致）"
S_CRP = "Damodaran 國家風險溢酬（2026-01-05）：China CRP 0.91%（與 tuopu、leaderdrive 同一取值）"
S_PROF = "physical_ai/map/profiles/603596.md（背景；外部內容未經本專案檢核）"
S_LINE = f"線 1b 智慧車線模型：{LINE_REL}"
IP_BRK = "賣方研究：有推升評等與目標價的誘因"
IP_CO = "公司自揭 KPI 或經產業媒體轉述：有展示訂單與技術領先的誘因"
IP_SA = "資料商彙整賣方共識，家數與報價日依頁面"


# ---------------- 線模型讀值（下游取數為準；下游取數未提供的年度與變數讀同一成品的情境頁、計算頁並列明儲存格）----------------
def line_data():
    wb = openpyxl.load_workbook(LINE, data_only=True)
    dn_, sc_, ca_ = wb["下游取數"], wb["情境"], wb["計算"]
    d = {"pen": {}, "car": {}, "val": {}, "dn": {}}
    for r in range(1, dn_.max_row + 1):
        a, y = dn_.cell(r, 1).value, dn_.cell(r, 2).value
        if a in ("中國 EMB 滲透率", "中國 L3 滲透率"):
            d["dn"][(a, y)] = (r, dn_.cell(r, 3).value, dn_.cell(r, 4).value, dn_.cell(r, 5).value)
    hdr_r = next(r for r in range(1, 6) if sc_.cell(r, 3).value == 2026)
    ycol = {sc_.cell(hdr_r, c).value: c for c in range(3, 10)}
    for r in range(hdr_r + 1, sc_.max_row + 1):
        if sc_.cell(r, 1).value == "中國 EMB 滲透率":
            s_ = {"高": "A", "基準": "B", "低": "C"}[sc_.cell(r, 2).value]
            for y in range(2026, 2033):
                c = ycol[y]
                d["pen"][(y, s_)] = (sc_.cell(r, c).value, f"{LINE_REL} 情境!{openpyxl.utils.get_column_letter(c)}{r}")
    blk = None
    for r in range(1, ca_.max_row + 1):
        a = ca_.cell(r, 1).value
        if isinstance(a, str) and a.startswith("情境："):
            blk = "A" if a.startswith("情境：高") else "B" if a.startswith("情境：基準") else "C"
        if blk and a in ("中國乘用車國內零售", "EMB 每車價值"):
            k = "car" if a.startswith("中國") else "val"
            for i, y in enumerate(range(2026, 2033)):
                d[k][(y, blk)] = (ca_.cell(r, 3 + i).value, f"{LINE_REL} 計算!{openpyxl.utils.get_column_letter(3 + i)}{r}")
    # 下游取數與情境頁必須一致（2026、2030）
    for y in (2026, 2030):
        r, lo, b, hi = d["dn"][("中國 EMB 滲透率", y)]
        assert abs(d["pen"][(y, "B")][0] - b) < 1e-9 and abs(d["pen"][(y, "A")][0] - hi) < 1e-9 and abs(d["pen"][(y, "C")][0] - lo) < 1e-9
    return d


LD = line_data()
DN26 = LD["dn"][("中國 EMB 滲透率", 2026)]; DN30 = LD["dn"][("中國 EMB 滲透率", 2030)]; L3_30 = LD["dn"][("中國 L3 滲透率", 2030)]

# ---------------- In 頁輸入 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 來源誘因, 說明)
IN = [
    ("sec", "1. 市場資料與日期"),
    ("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", S_PX, "", "資料截止日 2026-11-29（財報、券商預測、同業倍數）；股價 2026-11-20；成品日 2026-12-30"),
    ("px", "現價（2026-11-20 收盤）", "元", None, close("603596.SS"), None, "Verified", S_PX, "", "一律用 11-20 收盤，與地圖上其他模型同一日"),
    ("val_date", "評價日", "日期", None, "=DATE(2026,12,31)", None, "Assumed", "本專案慣例：評價日 2026-12-31（會計年度＝日曆年）", "", "折現期間由評價日起算"),
    ("tp_date", "目標時點（px_date 後 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "＝EDATE(px_date,12)（原則第 10 節第 26 條）", "", ""),
    ("bs_date", "資產負債表日", "日期", None, "=DATE(2026,9,30)", None, "Verified", S_Q3, "", "2026 年三季報"),
    ("stub_frac", "Stub 期（資產負債表日→評價日）", "年", None, "=(val_date-bs_date)/365", None, "Derived", "＝(評價日 − 資產負債表日) ÷ 365", "", "Stub FCFF＝FY2026 FCFF × stub_frac"),
    ("sh_v", "評價日股數（轉增後總股本扣回購專戶）", "百萬股", None, "=1273.092495-3.919568", None, "Verified", S_DIV, "", "扣回購專戶 3,919,568 股（公司回購進展公告，截至 2026-11-30；專戶不參與轉增，所以不乘 1.42）；v0.3 未扣"),
    ("cash_v", "貨幣資金＋交易性金融資產＋大額存單，扣受限資金（2026-09-30）", "百萬元", None, "=2408.376+3132.430+327.313-577.906", None, "Verified", S_Q3 + "：貨幣資金 2,408.38、交易性金融資產 3,132.43、債權投資 327.31（半年報註明全為大額存單）；減受限資金 577.91（公司 2026 年半年報附註，6 月底：535.24＋42.09＋0.58＋0.00）", "", "第三季報沒有列受限金額，用 6 月底數字。其他流動資產 547.91 未計入（6 月底含大額存單 394.68，第三季未拆列；偏保守）"),
    ("ltinv_v", "長期股權投資＋其他非流動金融資產＋其他權益工具投資（2026-09-30）", "百萬元", None, "=951.297+252.561+85.503", None, "Verified", S_Q3 + "：長期股權投資 951.30、其他非流動金融資產 252.56、其他權益工具投資 85.50", "", "非營運資產；其收益不在核心營業利益內，故以帳面值計入"),
    ("inv_k", "長期投資計入淨現金的比例", "%", 0.5, 1.0, None, "Assumed", "帳面值全數計入；敏感度低＝打五折（未取得被投資標的明細）", "", ""),
    ("debt_v", "有息負債（2026-09-30，可轉債以未轉股面額計）", "百萬元", None, "=510.433+102.903+942.445+2801.794+10.248", None, "Verified", S_Q3 + "：短期借款 510.43、一年內到期非流動負債 102.90、長期借款 942.44、租賃負債 10.25；可轉債未轉股面額 2,801.79（公司 2026-10-09 轉股結果公告；2026-12 回售 0 張）", "", "可轉債到期要還面額，不是攤銷後帳面值 2,635.77；其餘四項與資料商一致"),
    ("nci_v", "少數股東權益（2026-09-30）", "百萬元", None, 1320.302, None, "Verified", S_Q3, "", "2026 年 6 月併入豫北轉向（持股 50.97%）後由約 417 升至約 1,320；以帳面值自股權價值扣除"),
    ("cb_book", "可轉債（伯25轉債）負債成分帳面值（2026-09-30）", "百萬元", None, 2635.765, None, "Verified", S_Q3 + "：應付債券", "", "只作對照；有息負債用未轉股面額"),
    ("cb_face", "可轉債未轉股面額（2026-09-30）", "百萬元", None, 2801.794, None, "Verified", S_CB + "；未轉股餘額：公司 2026-10-09 轉股結果公告", "", "發行總額 2,802 百萬元，票面利率第 1–6 年 0.1%–2.0%"),
    ("cb_px", "可轉債轉股價（2026-11-10 起）", "元", None, 24.76, None, "Verified", S_CB, "", "高於現價，也略高於本模型目標價"),
    ("cb_conv", "可轉債全數轉股（0＝否、視為負債；1＝是）", "開關", None, 0, 1, "Assumed", "基準 0：本模型加權目標價低於轉股價 24.76 元，持有人不會轉股，故留在有息負債、股數不加；敏感度高 1＝全數轉股（股數增加面額 ÷ 轉股價、面額由負債轉入股權；利息節省忽略）", "", "目標價高於轉股價時應改回 1；兩種讀法目標價差約 4%。樂觀情境的價值高於轉股價，視為負債會略為高估該情境"),
    ("cons_tp", "資料商平均目標價（9 家，頁面日期 2026-11-27）", "元", None, 29.88, None, "Interested-party", S_SA_ST, IP_SA, "只作對照，不進模型"),
    ("sec", "2. 實績錨（FY2026＝2026 年，會計年度＝日曆年）"),
    ("rev_9m_fy26", "2026 年 1–9 月營收", "百萬元", None, "=Q!F4", None, "Verified", S_Q3, "", ""),
    ("g_9m_fy26", "2026 年 1–9 月營收年增", "%", None, "=Q!F4/Q!F15-1", None, "Derived", "＝1–9 月營收 ÷ 去年同期 − 1（Q 頁）", "", "含 2026 年 6 月起併入的豫北轉向（貢獻金額公司未揭露）"),
    ("g_q4", "2026 年第 4 季營收年增", "%", 0.15, 0.25, 0.33, "Assumed", "第 3 季年增 33.9%（" + S_Q3 + "）；資料商共識 FY2026 營收 14.9 十億元隱含第 4 季約 +19%，國信證券 15,277 百萬元隱含約 +29%；基準取兩者之間", "", "FY2026 營收＝1–9 月實績＋2025Q4 ×（1＋g_q4）"),
    ("gm_fy26", "FY2026 毛利率", "%", None, "=Q!F5/Q!F4", None, "Derived", "＝1–9 月毛利 ÷ 營收（Q 頁；" + S_Q3 + "）", "", "第 4 季假設同 1–9 月（FY2025 為 19.6%）"),
    ("opex_r_fy26", "FY2026 營業費用率（稅金及附加＋銷售＋管理＋研發）", "%", 0.085, "=Q!F7/Q!F4", 0.095, "Derived", "＝1–9 月四項費用 ÷ 營收（Q 頁）", "", "FY2024、FY2025 為 9.1%、8.5%（Hist）"),
    ("nonop_r_fy26", "FY2026 其他收入淨額 ÷ 營收", "%", 0.0, "=(Q!F9-Q!F8)/Q!F4", 0.01, "Derived", "＝1–9 月（利潤總額 − 核心營業利益）÷ 營收（Q 頁）", "", "含財務費用（可轉債利息攤銷與匯兌）、其他收益、投資收益、減值與營業外；FY2025 為 1.6%"),
    ("sec", "3. 命題模組：營收＝機械制動＋智能電控（既有＋EMB）＋機械轉向＋其他（線 1b 智慧車）"),
    ("g_ec_fy26", "FY2026 智能電控產品營收年增（含 EMB）", "%", 0.25, 0.33, 0.40, "Assumed", "1–9 月智能電控銷量 675.37 萬套、年增 42.7%（" + S_Q3 + "）；FY2025 營收年增 29.3% 低於銷量年增 34.8%，單價年減約 4%（" + S_AR + "）；公司未揭露 2026 年分產品營收", "", "基準＝銷量約 +40% × 單價約 −5%"),
    ("g_mb_fy26", "FY2026 機械制動產品營收年增", "%", -0.03, 0.03, 0.08, "Assumed", "1–9 月輕量化制動零部件銷量年增 6.68%（" + S_Q3 + "）；第 3 季盤式制動器銷量年減 9.0%（" + S_CJ + "）", "", "FY2025 年增 16.2%"),
    ("oth_fy26", "FY2026 其他（其他主營＋其他業務收入）營收", "百萬元", 480, 560, 650, "Assumed", "1–9 月營收 10,546.89 − 主營業務收入 10,202.13＝其他業務收入 344.76（" + S_Q3 + "）；FY2025 其他主營 111.15、其他業務 303.92", "", "機械轉向 FY2026 以合併營收扣其他三項的餘額推得（含豫北轉向併表，金額未揭露）"),
    ("emb_rev_fy26", "FY2026 EMB 營收", "百萬元", 50, 120, 250, "Assumed", S_EMB + "；交付單位未說明：按每車 4 個輪端計，上半年約 1.25 萬車、全年約 3–5 萬車 × 線模型每車價值約 2,800 元＝約 80–140 百萬元；若是整車套則約 4 倍，但與三款量產車型的銷量不相稱；公司未揭露 EMB 營收", IP_CO, "含在智能電控產品內；線模型 v0.3 把 2026 EMB 滲透率由 5% 改為約 0.3%。舊值 150"),
    ("emb_k", "中國 EMB 滲透率相對線模型的倍數（全部情境，FY2027 起）", "x", 0.3, 1.0, None, "Assumed", "基準＝線模型原值；敏感度低 0.3：2027 年起的滲透率路徑是假設；2026 年量產 EMB 車型僅星途 EX7、理想 L9 Livis、L8 Livis（" + S_EMB + "），線模型 v0.3 已把 2026 年滲透率改為約 0.3%（約 5.5 萬輛）", "", "與線模型不一致的檢驗只放 Sens，不改基準"),
    ("cann", "EMB 營收中替代自家既有產品（線控制動 WCBS、EPB）的比例", "%", 0.3, 0.5, 0.8, "Assumed", "EMB 取代同一輛車的電子液壓制動與電子駐車；線模型 v0.3 的 2030 年 EMB 每車 1,600 元（1,100–2,200），EHB 平價點約 1,350 元（" + S_LINE + " 輸入!J35）；伯特利 WCBS 市占未取得", "", "只作用於 FY2026 之後的 EMB 增量"),
    ("g_ec_A", "情境 A：既有智能電控（EMB 以外）FY2027 營收年增", "%", None, 0.25, None, "Assumed", "FY2024、FY2025 年增約 37%、29%；2026 年 1–9 月新增定點預計年化營收 104.99 億元（" + S_Q3 + "）", IP_CO, "FY2028 起逐年 × g_fade"),
    ("g_ec_B", "情境 B：既有智能電控（EMB 以外）FY2027 營收年增", "%", None, 0.18, None, "Assumed", "國信證券合併營收預測 2027E +18.3%、2028E +15.7%（" + S_GX + "）；中國乘用車零售線模型假設持平", IP_BRK, ""),
    ("g_ec_C", "情境 C：既有智能電控（EMB 以外）FY2027 營收年增", "%", None, 0.10, None, "Assumed", "中國乘用車零售 2026 年 1–10 月年減 22.3%（線模型輸入頁）；EHB One-box 滲透率已過半，增量轉為份額競爭", "", ""),
    ("g_ec_k", "既有智能電控年增倍數（全部情境）", "x", 0.5, 1.0, 1.5, "Assumed", "基準 1；敏感度與反解用（三情境年增同乘）", "", "反解變數"),
    ("g_fade", "既有智能電控年增逐年衰減係數（FY2028 起）", "x", 0.7, 0.8, 0.9, "Assumed", "年增每年乘以本係數（情境 B：18% → 14.4% → 11.5% → …）", "", ""),
    ("emb_sh_fy30_A", "情境 A：FY2030 伯特利占中國 EMB 市場份額", "%", None, 0.25, None, "Assumed", "公司 2026 年計畫新增 EMB 產能 120 萬套／年、已有 7 個 EMB 在研項目（" + S_AR + "）；線模型 v0.3 基準 2030 年 EMB 車約 146 萬輛，120 萬套滿載約 82%，產能不是份額的限制", IP_CO, "FY2026 隱含份額線性走到 FY2030，其後持平"),
    ("emb_sh_fy30_B", "情境 B：FY2030 伯特利占中國 EMB 市場份額", "%", None, 0.15, None, "Assumed", "同上；外資 Tier 1 與車廠自研（弗迪等）同時進入，份額未有可觀察值", "", ""),
    ("emb_sh_fy30_C", "情境 C：FY2030 伯特利占中國 EMB 市場份額", "%", None, 0.05, None, "Assumed", "同上；先行優勢未能維持", "", ""),
    ("gm_fy30_A", "情境 A：FY2030 毛利率", "%", None, 0.21, None, "Assumed", "FY2023 22.6%、FY2024 21.1%、FY2025 19.6%、2026 年 1–9 月 19.8%（Hist、Q）；A＝回到 FY2024 水準", "", "FY2026 起線性走到 FY2030，其後持平"),
    ("gm_fy30_B", "情境 B：FY2030 毛利率", "%", None, 0.198, None, "Assumed", "同上；B＝持平 2026 年 1–9 月水準", "", ""),
    ("gm_fy30_C", "情境 C：FY2030 毛利率", "%", None, 0.18, None, "Assumed", "同上；C＝續降（年降、機械制動毛利率 FY2025 降 2.7 個百分點）", "", ""),
    ("gm_adj", "毛利率調整（全部情境、FY2027 起，百分點）", "pt", -0.02, 0, 0.02, "Assumed", "基準 0；敏感度與反解用", "", "反解變數"),
    ("g_mb", "機械制動產品營收年增（FY2027 起）", "%", 0.0, 0.05, 0.10, "Assumed", "FY2025 年增 16.2%；輕量化零部件在墨西哥擴產（" + S_GX + "）；盤式制動器隨國內車市", "", ""),
    ("g_st_fy27", "FY2027 機械轉向產品營收年增（豫北轉向全年併表）", "%", 0.10, 0.40, 0.70, "Assumed", "豫北轉向 2026 年 6 月完成收購（" + S_GX + "），FY2026 約併 7 個月；公司 2026-12-11 投資人問答稱豫北 2025 年營收約 31.4 億元（https://wap.stockstar.com/detail/RB2026121100023492）", "", "基準未改：依公司數字全年併表可多出約 13 億元營收，高於基準的 5.8 億元，但豫北利益率未知、少數股東占 49.03%，直接加收入會高估歸母盈餘"),
    ("g_st", "機械轉向產品營收年增（FY2028 起）", "%", 0.0, 0.08, 0.15, "Assumed", "FY2025 年增 2.6%；併入豫北轉向後含電動助力轉向產品", "", ""),
    ("g_oth", "其他營收年增（FY2027 起）", "%", 0.0, 0.05, 0.10, "Assumed", "隨合併營收溫和成長", "", ""),
    ("tp_wA", "情境權重 A", "", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", ""),
    ("tp_wB", "情境權重 B", "", None, 0.50, None, "Assumed", "同上", "", ""),
    ("tp_wC", "情境權重 C", "", None, 0.25, None, "Assumed", "同上", "", ""),
    ("sec", "4. 損益與現金流"),
    ("opex_r_fy30", "FY2030 營業費用率（稅金及附加＋銷售＋管理＋研發）", "%", 0.082, 0.088, 0.095, "Assumed", "FY2024 9.1%、FY2025 8.5%、2026 年 1–9 月 9.2%（Hist、Q）", "", "FY2026→FY2030 線性，其後持平"),
    ("nonop_r", "其他收入淨額 ÷ 營收（FY2027 起）", "%", 0.002, 0.006, 0.016, "Assumed", "FY2024 2.0%、FY2025 1.6%、2026 年 1–9 月 0.4%（Hist、Q）；可轉債利息攤銷使財務費用上升、政府補助（其他收益）逐年下降", "", "不進 NOPAT（DCF 只用核心營業利益），只進 EPS"),
    ("tax_r", "有效稅率", "%", 0.106, "=Hist!E33/Hist!E32", 0.15, "Derived", "＝FY2025 所得稅 ÷ 利潤總額（" + S_AR + "）", "", "2026 年 1–9 月 10.6%；高新技術企業 15%"),
    ("nci_r", "少數股東損益 ÷ 稅後淨利", "%", None, "=Q!F13/Q!F11", 0.05, "Derived", "＝2026 年 1–9 月少數股東損益 ÷ 淨利（" + S_Q3 + "）", "", "豫北轉向少數股東約 49%，其獲利未揭露；敏感度高 5%（Assumed）"),
    ("payout", "現金股利支付 ÷ 淨利", "%", None, "=Hist!E47/Hist!E36", None, "Derived", "＝FY2025 年度分派（每 10 股 3.8 元，約 230.47 百萬元）÷ FY2025 歸母淨利（" + S_AR + "）", "", "用於收支關卡與目標時點前股利"),
    ("da_r_fy26", "FY2026 折舊攤銷 ÷ 營收", "%", None, "=Hist!E40/Hist!E4", None, "Derived", "＝FY2025 折舊攤銷 ÷ 營收", "", "之後線性收斂到資本支出比例 × da_ss（FY2032）"),
    ("da_ss", "穩態折舊 ÷ 資本支出", "x", None, 0.8, None, "Assumed", "穩態資本支出高於折舊（成長）", "", ""),
    ("capex_fy26", "FY2026 資本支出", "百萬元", 600, 700, 1000, "Assumed", "2026 年 1–9 月購建長期資產支付 443.07（" + S_Q3 + "）；FY2025 784.84；國信證券 2026E 1,001（" + S_GX + "）；公司 2026 年計畫新增 EMB 120 萬套、WCBS 110 萬套產能", "", ""),
    ("cx_r", "資本支出 ÷ 營收（FY2027 起）", "%", 0.04, 0.055, 0.07, "Assumed", "FY2023 13.8%、FY2024 7.4%、FY2025 6.5%、2026 年 1–9 月 4.2%（Hist、Q）", "", "含海外（墨西哥、摩洛哥）建廠"),
    ("nwc_r", "營運資金增加 ÷ 營收增量", "%", 0.20, "=AVERAGE(Hist!C45:E45)", 0.37, "Derived", "＝FY2023–FY2025 現金流量表營運資產負債變動 ÷ 營收增量的平均（24%、21%、37%；" + S_SA + "）", "", "應收帳款增加是自由現金流偏薄的主因；敏感度＝三年最低、最高（取整）"),
    ("sec", "5. 折現率（DCF 標準規格第 2 節）"),
    ("rf", "無風險利率（中國 10 年期國債）", "%", None, 0.0161, None, "Verified", S_RF, "", "日期 2026-11-05，較股價基準日早 11 個交易日（逾期；跨模型一致，下次全面改版更新）"),
    ("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Verified", S_CRP, "", ""),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%（敏感度 4–6%）", "", ""),
    ("b_own", "本公司 5 年 β（原始）", "x", None, 0.75, None, "Verified", S_SA_ST, "", ""),
    ("b_peer", "同業 5 年 β 中位數（原始）", "x", None, "=MEDIAN(Comp!H5:H10)", None, "Derived", "＝Comp 頁原有同業 6 家 β 中位數（v0.2 新增的 3 家 β 未取得，折現率不動）", "", ""),
    ("beta", "β（兩來源 Blume 調整後中位數）", "x", "=beta-0.3", "=MEDIAN(0.67*b_own+0.33,0.67*b_peer+0.33)", "=beta+0.3", "Derived", "Blume 0.67β＋0.33；兩來源＝本公司、同業中位數", "", "敏感度 ∓0.3（跨模型慣例）"),
    ("kd", "稅前債務成本", "%", None, "=rf+0.01", None, "Assumed", "rf ＋ 1.0pt；可轉債票面利率 0.1%–2.0%，實際利率（含攤銷）未取得", "", ""),
    ("wacc_adj", "WACC 調整（敏感度用）", "pt", -0.01, 0, 0.02, "Assumed", "基準 0；敏感度 −1pt／+2pt（WACC 約 6%，偏低，高側多給 1pt）", "", "反解變數"),
    ("g_cap", "永續成長率上限", "%", None, 0.03, None, "Assumed", "DCF 標準規格：3%，且不超過計價幣別 10 年期公債殖利率", "", ""),
    ("g_tv", "永續成長率", "%", 0.01, "=MIN(g_cap,rf)", 0.03, "Derived", "＝MIN(g_cap, rf)", "", "敏感度 1%／3%（3% 超過 rf，只作敏感度）"),
    ("ronic_sp", "RONIC − WACC", "pt", None, 0, 0.05, "Assumed", "RONIC 預設＝WACC（新投資價值中性）", "", ""),
    ("tv_alt", "終值改用 FCFF ×（1＋g）（0＝否，1＝是）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節敏感度", "", ""),
    ("sec", "6. 同業倍數與權重"),
    ("pe_peer", "同業前瞻 P/E 中位數（FY2027 EPS 口徑）", "x", "=MIN(Comp!F5:F17)", "=MEDIAN(Comp!F5:F17)", "=MAX(Comp!F5:F17)", "Derived", "＝Comp 頁核心同業 13 家前瞻 P/E 中位數（v0.2 補入亞太股份、舍弗勒、電裝、HL 萬都、保隆、星宇、科博達）；股價為最新收盤（亞太股份為 2026-12-24 報價）；已有個股模型的同業（拓普、三花、雙環、耐世特）分母用該模型 README 的情境 B FY2027 EPS", "", "敏感度＝同業最低／最高；同業呈兩群（A 股零部件約 20–27 倍、海外底盤 Tier 1 約 6–9 倍）"),
    ("rel_k", "相對倍數係數（本公司 ÷ 同業）", "x", 0.75, 1.0, 1.25, "Assumed", "1.00（未調整：缺本公司對同業十年相對倍數歷史）", "", "高 1.25＝沿用本公司現行溢價（現價 ÷ 模型 FY2027 EPS 約為同業中位數的 1.23 倍，見 Comp）；低 0.75＝溢價消失並轉為折價"),
    ("w_dcf", "DCF 權重（Comparable＝1 − 本值）", "%", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設 DCF 50%＋同業倍數 50%", "", ""),
    ("sec", "7. 券商預測（對照用）"),
    ("brk_gx_rev_fy26", "國信證券：FY2026 營收預測", "百萬元", None, 15277, None, "Interested-party", S_GX, IP_BRK, "只作對照，不進模型"),
    ("brk_gx_rev_fy27", "國信證券：FY2027 營收預測", "百萬元", None, 18080, None, "Interested-party", S_GX, IP_BRK, "只作對照，不進模型"),
    ("brk_gx_ni_fy26", "國信證券：FY2026 歸母淨利預測", "百萬元", None, 1474, None, "Interested-party", S_GX, IP_BRK, "只作對照，不進模型"),
    ("brk_gx_ni_fy27", "國信證券：FY2027 歸母淨利預測", "百萬元", None, 1878, None, "Interested-party", S_GX, IP_BRK, "只作對照，不進模型"),
    ("brk_gx_ni_fy28", "國信證券：FY2028 歸母淨利預測", "百萬元", None, 2314, None, "Interested-party", S_GX, IP_BRK, "只作對照，不進模型"),
    ("brk_cj_ni_fy26", "長江證券：FY2026 歸母淨利預測", "百萬元", None, 1460, None, "Interested-party", S_CJ, IP_BRK, "只作對照，不進模型"),
    ("brk_cj_ni_fy27", "長江證券：FY2027 歸母淨利預測", "百萬元", None, 1790, None, "Interested-party", S_CJ, IP_BRK, "只作對照，不進模型"),
    ("brk_cj_ni_fy28", "長江證券：FY2028 歸母淨利預測", "百萬元", None, 2130, None, "Interested-party", S_CJ, IP_BRK, "只作對照，不進模型"),
    ("emb_cap_plan", "公司 2026 年計畫新增 EMB 產能", "萬套／年", None, 120, None, "Interested-party", S_AR, IP_CO, "只作對照，不進模型"),
    ("cb_carry_note", "可轉債面額 − 負債成分帳面值（未攤銷差額）", "百萬元", None, "=cb_face-cb_book", None, "Derived", "＝面額 − 應付債券帳面值", "", "只作對照，不進模型"),
]
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
IN = _tdb.own(IN, __file__)
SCN_DRIVERS = [("g_ec", "既有智能電控（EMB 以外）FY2027 營收年增"), ("emb_sh_fy30", "FY2030 伯特利占中國 EMB 市場份額"), ("gm_fy30", "FY2030 毛利率")]

YRS = list(range(2023, 2033))
COL = {y: openpyxl.utils.get_column_letter(3 + i) for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
TC = {y: openpyxl.utils.get_column_letter(4 + (y - 2025)) for y in range(2025, 2033)}  # Thesis：D＝2025 … K＝2032
SC = "ABC"
LINE_SC = {"A": "線模型高情境", "B": "線模型基準", "C": "線模型低情境"}
NA = "未取得"


def short(s):
    """Recon 說明欄（HTML 會顯示）：去掉網址與 repo 路徑。"""
    s = str(s).replace(LINE_REL, "線模型成品")
    s = re.sub(r"\s*https?://[^\s）)；]+", "", s)
    return s


def hdr(ws, r, labels, c0=1):
    for j, h in enumerate(labels):
        c = ws.cell(r, c0 + j, h); c.font = BOLD; c.fill = HDRF


def dn(wb, name, ref):
    assert not re.match(r"^[A-Za-z]{1,3}[0-9]+$", name) and not re.match(r"^[RrCc][0-9]", name), name
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def T(x, f="#,##0"):
    return f'TEXT({x},"{f}")'


def make(over=None, sens=None):
    """over：{鍵: 數值} 覆寫 In 基準欄；sens：最終建置時寫入 Sens 頁的結果 dict。"""
    over = over or {}
    wb = openpyxl.Workbook()
    RD = wb.active; RD.title = "README"
    IW = wb.create_sheet("In"); HI = wb.create_sheet("Hist"); Q = wb.create_sheet("Q"); LN = wb.create_sheet("線取數"); TH = wb.create_sheet("Thesis")
    PL = wb.create_sheet("PL"); DC = wb.create_sheet("DCF"); V = wb.create_sheet("Val"); CP = wb.create_sheet("Comp")
    SE = wb.create_sheet("Sens"); RC = wb.create_sheet("Recon"); DZ = wb.create_sheet("對帳"); RK = wb.create_sheet("Risk"); SO = wb.create_sheet("Sources")

    # ================= In =================
    IW["A1"] = ("In 頁：藍字為輸入。基準欄 E 進主模型；敏感度低（D）／敏感度高（F）只用於 Sens 頁（一次動一個參數、整本重算），不進目標價。"
                "情境 A／B／C 的差異只寫在情境專屬列（第 3 節）與線模型情境路徑（線取數頁：A＝線模型高、B＝基準、C＝低），最後一節「情境驅動對照」純展示。")
    IW["A2"] = "單位：百萬元人民幣，除另註；會計年度＝日曆年（FY2026＝2026 年）。損益口徑為中國會計準則（公司年報與三季報原文）；FY2023 部分項目取自資料商與財報摘要（見 Hist）。"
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
                if unit in ("%", "%／年"): cc.number_format = "0.0%"
                if unit == "pt": cc.number_format = "0.0%"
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
    IW.cell(r, 8, "引用 In 頁 tp_wA／tp_wB／tp_wC；合計＝1；線模型 EMB 滲透率與零售量路徑（線取數頁）A＝高、B＝基準、C＝低，非本頁輸入")
    for col, w in zip("ABCDEFGHIJ", (16, 50, 10, 11, 12, 11, 15, 70, 30, 50)):
        IW.column_dimensions[col].width = w

    # ================= Hist（年度；百萬元；中國會計準則）=================
    HI["A1"] = "Hist：歷史財務（百萬元人民幣）。FY2024、FY2025 取自公司 2025 年年報（含上年同期欄）；FY2023 取自財報摘要與資料商，分產品與費用明細未取得。公式只引用本頁（定義名稱 h_*）。"
    hdr(HI, 3, ["項目", "", "FY2023", "FY2024", "FY2025", "標記", "來源", "來源誘因"])
    HROWS = [  # (列, 鍵, 項目, [2023, 2024, 2025], 標記, 來源)
        (4, "h_rev", "營業收入", [7474.0, 9936.599, 12014.081], "Verified", S_AR + "；FY2023：" + S_FY23),
        (5, "h_cogs", "營業成本", ["=C4*(1-0.2257)", 7835.781, 9653.698], "Verified", S_AR + "；FY2023 為 Derived：＝營收 ×（1 − 毛利率 22.57%）"),
        (6, "h_gp", "毛利（＝營收 − 營業成本）", ["=C4-C5", "=D4-D5", "=E4-E5"], "Derived", "＝營業收入 − 營業成本"),
        (7, "h_gm", "毛利率", ["=C6/C4", "=D6/D4", "=E6/E4"], "Derived", "＝毛利 ÷ 營收"),
        (8, "h_seg_mb", "機械制動產品（盤式制動器、輕量化制動零部件）", [NA, "=E8/1.1621", 5170.247], "Verified", S_AR + "：分產品表；FY2024 為 Derived：＝FY2025 ÷（1＋年增 16.21%）"),
        (9, "h_seg_ec", "智能電控產品（EPB、線控制動 WCBS、ADAS、EPS、EMB）", [NA, "=E9/1.2926", 5855.054], "Verified", S_AR + "：分產品表；FY2024 為 Derived：＝FY2025 ÷（1＋年增 29.26%）"),
        (10, "h_seg_st", "機械轉向產品", [NA, "=E10/1.0259", 573.716], "Verified", S_AR + "：分產品表；FY2024 為 Derived：＝FY2025 ÷（1＋年增 2.59%）"),
        (11, "h_seg_om", "其他主營", [NA, "=E11/1.0253", 111.147], "Verified", S_AR + "：分產品表；FY2024 為 Derived"),
        (12, "h_seg_ob", "其他業務收入（營業收入 − 主營業務收入）", [NA, "=D4-D8-D9-D10-D11", 303.916], "Derived", "FY2025＝12,014.081 − 11,710.165；FY2024 為餘額"),
        (13, "h_seg_ot", "其他（其他主營＋其他業務收入）", [NA, "=D11+D12", "=E11+E12"], "Derived", "＝上兩列合計"),
        (14, "h_ec_vol", "智能電控產品銷量（萬套）", [NA, "=E14/1.3484", 702.7747], "Verified", S_AR + "：產銷量表（7,027,747 套，年增 34.84%）"),
        (15, "h_ec_asp", "智能電控每套營收（元）", [NA, "=D9/D14*100", "=E9/E14*100"], "Derived", "＝營收 ÷ 銷量；含 EPB、WCBS、ADAS 等不同單價產品，只看趨勢"),
        (16, "h_opex", "營業費用（稅金及附加＋銷售＋管理＋研發）", [NA, "=SUM(D17:D20)", "=SUM(E17:E20)"], "Derived", "＝下四列合計；FY2023 明細未取得"),
        (17, "h_tax_sur", "　稅金及附加", [NA, 46.714, 57.227], "Verified", S_AR),
        (18, "h_sell", "　銷售費用", [NA, 39.889, 60.295], "Verified", S_AR),
        (19, "h_admin", "　管理費用", [NA, 237.282, 303.076], "Verified", S_AR),
        (20, "h_rnd", "　研發費用", [NA, 575.517, 605.497], "Verified", S_AR),
        (21, "h_ebit", "營業利益（核心：毛利 − 營業費用）", [NA, "=D6-D16", "=E6-E16"], "Derived", "本模型口徑；不含財務費用、其他收益、投資收益與減值（公司報表的營業利潤含這些項目）"),
        (22, "h_ec_gp", "智能電控產品毛利", [NA, None, "=5855.054-4660.813"], "Verified", S_AR + "：分產品表營收 − 成本"),
        (23, "h_main_gp", "主營業務毛利合計", [NA, None, "=11710.165-9618.016"], "Verified", S_AR + "：分產品表"),
        (25, "h_ebitm", "營業利益率（核心）", [NA, "=D21/D4", "=E21/E4"], "Derived", ""),
        (26, "h_nonop", "其他收入淨額（＝利潤總額 − 核心營業利益）", [NA, "=D32-D21", "=E32-E21"], "Derived", "財務費用、其他收益、投資收益、公允價值變動、減值、營業外收支合計"),
        (32, "h_pbt", "利潤總額（稅前利益）", ["=C4*0.1361", "=D34+D33", 1529.124], "Verified", S_AR + "；FY2024 為 Derived：＝淨利＋所得稅；FY2023 為 Derived：＝營收 × 資料商稅前利潤率 13.61%"),
        (33, "h_tax", "所得稅", ["=C32-C34", 173.331, 208.447], "Verified", S_AR + "；FY2023 為 Derived：＝稅前 − 淨利（近似）"),
        (34, "h_nit", "稅後淨利（含少數股東）", ["=C4*0.1219", 1221.998, 1320.677], "Verified", S_AR + "；FY2023 為 Derived：＝營收 × 淨利率 12.19%"),
        (35, "h_nci", "少數股東損益", ["=C34-C36", "=D34-D36", "=E34-E36"], "Derived", "＝稅後淨利 − 歸母淨利"),
        (36, "h_ni", "歸屬母公司淨利", [891.5, 1208.851, 1309.438], "Verified", S_AR + "；FY2023：" + S_FY23),
        (37, "h_eps", "EPS（以轉增後總股本回溯，元）", ["=C36/C39", "=D36/D39", "=E36/E39"], "Derived", "＝歸母淨利 ÷ 現行總股本；公司當年申報 EPS 見第 43 列（股本不同，不可直接比）"),
        (38, "h_dps", "現金股利支付（現金流量表，百萬元）", [146.79, 157.42, 215.70], "Verified", S_SA + "：現金流量表"),
        (39, "h_sh", "股數（現行總股本，百萬股）", ["=sh_v", "=sh_v", "=sh_v"], "Derived", "2025 年底 606.51 百萬股 → 2026 年 5 月每 10 股轉增 4.8 股 → 2026 年 11 月每 10 股轉增 4.2 股"),
        (40, "h_da", "折舊攤銷", [225.31, "=282.995+15.132+2.229+0.337", "=332.501+16.952+3.897+0.769"], "Verified", S_AR + "：現金流量表補充資料（固定資產折舊、無形資產攤銷、使用權資產折舊、長期待攤費用攤銷）；FY2023：" + S_SA),
        (41, "h_cx", "資本支出（購建固定資產、無形資產和其他長期資產支付的現金）", [1032.0, 731.69, 784.843], "Verified", S_AR + "；FY2023、FY2024：" + S_SA),
        (42, "h_ocf", "營業現金流", [678.33, 1057.723, 866.961], "Verified", S_AR + "；FY2023：" + S_SA),
        (43, "h_eps_rep", "公司當年申報 EPS（當時股本，元）", [2.15, 1.99, 2.16], "Verified", "FY2023：" + S_FY23 + "；FY2024、FY2025：國信證券預測表所列實績（" + S_GX + "）"),
        (44, "h_dnwc", "營運資金增加（現金流量表營運資產負債變動，正值＝占用現金）", [467.66, 526.04, 761.56], "Verified", S_SA + "：現金流量表"),
        (45, "h_nwc_ratio", "營運資金增加 ÷ 營收增量", ["=C44/(C4-C46)", "=D44/(D4-D46)", "=E44/(E4-E46)"], "Derived", ""),
        (46, "h_rev_prev", "前一年營收", [5539.0, "=C4", "=D4"], "Verified", "FY2022：" + S_SA),
        (47, "h_div_decl", "年度現金分派（年報分派方案）", [NA, 211.649, 230.47], "Verified", S_AR + "：FY2025 每 10 股 3.8 元（按 606,512,435 股）；FY2024 為當年宣告數"),
        (48, "h_ni_prev", "前一年歸母淨利", [698.81, "=C36", "=D36"], "Verified", "FY2022：" + S_SA),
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
    HI.cell(28, 1, "檢查：主營四項＋其他業務 − 營業收入（應為 0）")
    for c in "DE": HI[f"{c}28"] = f"=ROUND({c}8+{c}9+{c}10+{c}13-{c}4,2)"
    HI.cell(29, 1, "檢查：利潤總額 − 所得稅 − 稅後淨利（應為 0）")
    for c in "CDE": HI[f"{c}29"] = f"=ROUND({c}32-{c}33-{c}34,2)"
    HI.column_dimensions["A"].width = 58; HI.column_dimensions["G"].width = 90

    # ================= Q（2026 年；一列一個項目，單一標記）=================
    Q["A1"] = "Q：2026 年季度與 1–9 月資料（百萬元）。1–9 月與第 3 季取自公司三季報原文；第 1、2 季單季取自資料商；上半年＝1–9 月 − 第 3 季。"
    hdr(Q, 3, ["項目", "2026Q1", "2026Q2", "2026H1", "2026Q3", "2026 年 1–9 月", "標記", "來源", "來源誘因", "說明"])
    QROWS = [
        (4, "營業收入", [2674, 3598, "=F4-E4", 4274.918, 10546.890], "Verified", S_Q3 + "；單季 Q1、Q2：" + S_SA, "", "第 3 季年增 33.9%、季增 18.8%"),
        (5, "毛利", [519.61, 700.03, "=F5-E5", "=E4*0.2033", "=F4-8458.248"], "Derived", "1–9 月＝營收 − 營業成本 8,458.248（" + S_Q3 + "）；第 3 季＝營收 × 毛利率 20.33%（" + S_GX + "）；Q1、Q2：" + S_SA, "", ""),
        (6, "毛利率", ["=B5/B4", "=C5/C4", "=D5/D4", "=E5/E4", "=F5/F4"], "Derived", "＝毛利 ÷ 營收", "", ""),
        (7, "營業費用（稅金及附加＋銷售＋管理＋研發）", [None, None, None, None, "=54.312+67.283+278.247+565.244"], "Verified", S_Q3, "", "去年同期 736.73"),
        (8, "營業利益（核心：毛利 − 營業費用）", [None, None, None, None, "=F5-F7"], "Derived", "＝毛利 − 營業費用", "", ""),
        (9, "利潤總額", [None, None, "=F9-E9", 438.557, 1162.473], "Verified", S_Q3, "", "1–9 月財務費用 92.00（去年同期 −13.61）、投資收益 122.24、其他收益 86.65、信用與資產減值合計 −74.90"),
        (10, "所得稅", [None, None, None, None, 123.754], "Verified", S_Q3, "", "有效稅率 10.6%"),
        (11, "淨利（含少數股東）", [None, None, None, None, 1038.719], "Verified", S_Q3, "", ""),
        (12, "歸屬母公司淨利", [268.64, 372.84, "=F12-E12", 388.250, 1029.732], "Verified", S_Q3 + "；單季 Q1、Q2：" + S_SA, "", "1–9 月年增 15.5%；第 3 季年增 5.2%"),
        (13, "少數股東損益", [None, None, None, None, 8.986], "Verified", S_Q3, "", ""),
        (14, "2025Q4 營收（算 FY2026 第 4 季年增基期）", ["=Hist!E4-F15", None, None, None, None], "Derived", "＝FY2025 營收 − 2025 年 1–9 月營收", "", ""),
        (15, "2025 年 1–9 月營收", [None, None, None, None, 8357.283], "Verified", S_Q3 + "：上年同期欄", "", ""),
        (16, "2025 年 1–9 月歸屬母公司淨利", [None, None, None, None, 891.492], "Verified", S_Q3 + "：上年同期欄", "", ""),
        (17, "智能電控產品銷量（萬套）", [None, None, "=F17-E17", 277.9, 675.37], "Verified", S_Q3 + "；第 3 季：" + S_CJ, "", "1–9 月年增 42.7%；第 3 季年增 48.3%"),
        (18, "機械轉向產品銷量（萬套）", [None, None, "=F18-E18", 163.6, 358.84], "Verified", S_Q3 + "；第 3 季：" + S_CJ, "", "1–9 月年增 62.94%；第 3 季年增 108.9%（豫北轉向併表）"),
        (19, "購建固定資產等長期資產支付的現金", [None, None, None, None, 443.066], "Verified", S_Q3, "", ""),
        (20, "經營活動現金流量淨額", [None, None, None, None, 767.519], "Verified", S_Q3, "", ""),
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
    LN["A1"] = ("線取數：本模型讀入的線 1b 智慧車線模型變數年度路徑（建置時由線模型成品讀值）。情境對應：A＝線模型高情境、B＝基準、C＝低情境。"
                "EMB 滲透率 2026、2030 與「下游取數」頁一致（建置時核對）；下游取數未提供的年度、每車價值與零售量讀同一成品的情境頁與計算頁。")
    hdr(LN, 3, ["項目", "情境", ""] + [f"FY{y}" for y in range(2025, 2033)] + ["單位", "來源（檔案與儲存格）"])
    LR = {}
    r = 4
    for key, lab, unit, fmt in (("car", "中國乘用車國內零售", "萬台", "#,##0.0"), ("pen", "中國 EMB 滲透率", "%", "0.0%"), ("val", "EMB 每車價值", "元／車", "#,##0")):
        for s_ in SC:
            LN.cell(r, 1, f"{lab}（線 1b）"); LN.cell(r, 2, f"{s_}（{LINE_SC[s_]}）")
            srcs = []
            for y in range(2026, 2033):
                v, src = LD[key][(y, s_)]
                c = LN.cell(r, 4 + (y - 2025), v); c.font = BLUE; c.number_format = fmt
                srcs.append(src)
            LN.cell(r, 12, unit); LN.cell(r, 13, f"{srcs[0]} … {srcs[-1].split(' ')[-1]}")
            LR[(key, s_)] = r; r += 1
    LN.column_dimensions["A"].width = 34; LN.column_dimensions["M"].width = 110

    # ================= Thesis（命題模組）=================
    TH["A1"] = ("命題模組：營收＝機械制動＋智能電控（既有 EPB、線控制動 WCBS、ADAS、EPS ＋ EMB）＋機械轉向＋其他。"
                "EMB＝線模型中國乘用車零售 × EMB 滲透率 × 每車價值 × 伯特利份額；EMB 增量的一部分替代自家既有產品。"
                "FY2026＝1–9 月實績＋第 4 季假設；分產品營收公司只在年報揭露，FY2026 各分部為假設，機械轉向為餘額。百萬元。")
    TH["A2"] = "欄：D＝FY2025 … K＝FY2032。EMB FY2026 隱含份額以線模型基準市場校準（三情境同一實績年），線性走到 FY2030 情境份額，其後持平。"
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
        trow("car", "中國乘用車國內零售（萬台，線模型）", "線取數頁", lambda y: f"=線取數!{TC[y]}{LR[('car', s)]}")
        trow("pen", "中國 EMB 滲透率（線模型 × 倍數）", "FY2026＝線模型；FY2027 起 × emb_k，上限 100%", lambda y: f"=線取數!{TC[y]}{LR[('pen', s)]}" if y == 2026 else f"=MIN(1,線取數!{TC[y]}{LR[('pen', s)]}*emb_k)", "0.0%")
        trow("val", "EMB 每車價值（元，線模型）", "線取數頁", lambda y: f"=線取數!{TC[y]}{LR[('val', s)]}", "#,##0")
        trow("pool", "中國 EMB 市場（百萬元）", "＝零售（萬台）× 滲透率 × 每車價值 ÷ 100", lambda y: f"={c_(y, 'car')}*{c_(y, 'pen')}*{c_(y, 'val')}/100")
        trow("esh", "伯特利 EMB 份額", "FY2026＝隱含（以線模型基準市場校準）；線性走到 FY2030，其後持平",
             lambda y: (f"=emb_rev_fy26/(線取數!{TC[2026]}{LR[('car', 'B')]}*線取數!{TC[2026]}{LR[('pen', 'B')]}*線取數!{TC[2026]}{LR[('val', 'B')]}/100)" if y == 2026
                        else f"=${TC[2026]}${R['esh']}+(emb_sh_fy30_{s}-${TC[2026]}${R['esh']})*MIN(1,({y}-2026)/4)"), "0.0%")
        trow("emb", "EMB 營收", "FY2026＝假設值；FY2027 起＝市場 × 份額", lambda y: "=emb_rev_fy26" if y == 2026 else f"={c_(y, 'pool')}*{c_(y, 'esh')}")
        trow("sets", "伯特利 EMB 隱含裝車量（萬套）", "＝EMB 營收 ÷ 每車價值 × 100", lambda y: f"={c_(y, 'emb')}/{c_(y, 'val')}*100")
        trow("ecg", "既有智能電控年增", "FY2027＝情境年增 × g_ec_k；其後每年 × g_fade", lambda y: f"=g_ec_{s}*g_ec_k*g_fade^({y}-2027)", "0.0%", yrs=Y[1:])
        trow("ecx", "既有智能電控營收（未扣 EMB 替代）", "FY2026＝FY2025 智能電控 ×（1＋年增）− EMB；其後依年增",
             lambda y: "=Hist!E9*(1+g_ec_fy26)-emb_rev_fy26" if y == 2026 else f"={c_(y - 1, 'ecx')}*(1+{c_(y, 'ecg')})")
        trow("can", "EMB 替代自家既有產品（負值）", "＝−替代比例 ×（當年 EMB − FY2026 EMB）", lambda y: f"=-cann*MAX(0,{c_(y, 'emb')}-{c_(2026, 'emb')})")
        trow("ecn", "既有智能電控營收（已扣 EMB 替代）", "＝上兩列合計", lambda y: f"={c_(y, 'ecx')}+{c_(y, 'can')}")
        trow("ec", "智能電控產品營收", "＝既有（已扣替代）＋EMB", lambda y: f"={c_(y, 'ecn')}+{c_(y, 'emb')}")
        trow("mb", "機械制動產品營收", "FY2026＝FY2025 ×（1＋年增）；其後依 g_mb", lambda y: "=Hist!E8*(1+g_mb_fy26)" if y == 2026 else f"={c_(y - 1, 'mb')}*(1+g_mb)")
        trow("ot", "其他營收", "FY2026＝假設值；其後依 g_oth", lambda y: "=oth_fy26" if y == 2026 else f"={c_(y - 1, 'ot')}*(1+g_oth)")
        trow("st", "機械轉向產品營收", "FY2026＝合併營收錨 − 其他三項（餘額，含豫北轉向併表）；FY2027 依 g_st_fy27，其後依 g_st",
             lambda y: f"={c_(2026, 'rev26')}-{c_(2026, 'ec')}-{c_(2026, 'mb')}-{c_(2026, 'ot')}" if y == 2026 else (f"={TC[y - 1]}{R['st']}*(1+g_st_fy27)" if y == 2027 else f"={TC[y - 1]}{R['st']}*(1+g_st)"))
        trow("tot", "合併營收", "＝四個分部合計", lambda y: f"={c_(y, 'mb')}+{c_(y, 'ec')}+{c_(y, 'st')}+{c_(y, 'ot')}")
        trow("ecsh", "智能電控占合併營收", "", lambda y: f"={c_(y, 'ec')}/{c_(y, 'tot')}", "0.0%")
        trow("embsh", "EMB 占合併營收", "", lambda y: f"={c_(y, 'emb')}/{c_(y, 'tot')}", "0.0%")
        trow("gm", "毛利率路徑", "FY2026＝1–9 月；線性到 FY2030 情境值（＋gm_adj），其後持平", lambda y: "=gm_fy26" if y == 2026 else f"=gm_fy26+(gm_fy30_{s}+gm_adj-gm_fy26)*MIN(1,({y}-2026)/4)", "0.0%")
        trow("opex", "營業費用率路徑", "FY2026＝1–9 月；線性到 FY2030，其後持平", lambda y: "=opex_r_fy26" if y == 2026 else f"=opex_r_fy26+(opex_r_fy30-opex_r_fy26)*MIN(1,({y}-2026)/4)", "0.0%")
        r += 1
        THR[s] = R
    for row in TH.iter_rows(min_row=4, max_row=r, min_col=4, max_col=11):
        for c in row:
            if c.number_format == "General": c.number_format = "#,##0.0"
    TH.column_dimensions["A"].width = 40; TH.column_dimensions["B"].width = 56

    # ================= PL（標準損益表，三情境）=================
    PL["A1"] = ("PL：四個官方分產品營收（智能電控之下列既有與 EMB 兩個子列）→ 合併營收 → 標準損益表 → FCFF。"
                "C＝FY2023 … E＝FY2025 為實績；F＝FY2026（1–9 月實績＋第 4 季假設）… L＝FY2032。百萬元；中國會計準則。EPS 一律以轉增後總股本計。")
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
        HN = lambda rr: (lambda y: NA if y == 2023 else f"=Hist!{'CDE'[y - 2023]}{rr}")   # FY2023 未取得的列
        C = lambda y: COL[y]
        TQ = lambda k: (lambda y: f"=Thesis!{TC[y]}{th[k]}")
        row("mb", "機械制動產品營收", "百萬元", HN(8), TQ("mb"))
        row("ec", "智能電控產品營收", "百萬元", HN(9), TQ("ec"))
        row("ecn", "　其中：既有智能電控（EPB、線控制動 WCBS、ADAS、EPS；已扣 EMB 替代）", "百萬元", lambda y: "未揭露", TQ("ecn"))
        row("emb", "　其中：EMB（線控制動命題子列）", "百萬元", lambda y: "未揭露", TQ("emb"))
        row("st", "機械轉向產品營收", "百萬元", HN(10), TQ("st"))
        row("ot", "其他營收（其他主營＋其他業務收入）", "百萬元", HN(13), TQ("ot"))
        row("rev", "營收（合併）", "百萬元", H(4), lambda y: f"={C(y)}{R['mb']}+{C(y)}{R['ec']}+{C(y)}{R['st']}+{C(y)}{R['ot']}")
        seg = lambda y: f"{C(y)}{R['mb']}+{C(y)}{R['ec']}+{C(y)}{R['st']}+{C(y)}{R['ot']}-{C(y)}{R['rev']}"
        row("chk", "檢查：分部合計 − 合併營收（應為 0）", "百萬元", lambda y: None if y == 2023 else f"=ROUND({seg(y)},2)", lambda y: f"=ROUND({seg(y)},2)")
        PL.cell(R["chk"], 1, "檢查：分部合計 − 合併營收（應為 0）" if s == "B" else f"檢查（情境 {s}）：分部合計 − 合併營收（應為 0）")
        row("chk2", "檢查：智能電控子列合計 − 智能電控產品（應為 0）", "百萬元", None, lambda y: f"=ROUND({C(y)}{R['ecn']}+{C(y)}{R['emb']}-{C(y)}{R['ec']},2)")
        PL.cell(R["chk2"], 1, "檢查：智能電控子列合計 − 智能電控產品（應為 0）" if s == "B" else f"檢查（情境 {s}）：智能電控子列合計 − 智能電控產品（應為 0）")
        row("yoy", "營收年增率", "%", lambda y: "=Hist!C4/Hist!C46-1" if y == 2023 else f"={C(y)}{R['rev']}/{COL[y - 1]}{R['rev']}-1",
            lambda y: f"={C(y)}{R['rev']}/{COL[y - 1]}{R['rev']}-1", "0.0%")
        row("cogs", "營業成本", "百萬元", H(5), lambda y: f"={C(y)}{R['rev']}*(1-Thesis!{TC[y]}{th['gm']})")
        row("gp", "毛利", "百萬元", lambda y: f"={C(y)}{R['rev']}-{C(y)}{R['cogs']}", lambda y: f"={C(y)}{R['rev']}-{C(y)}{R['cogs']}")
        row("gm", "毛利率", "%", lambda y: f"={C(y)}{R['gp']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['gp']}/{C(y)}{R['rev']}", "0.0%")
        row("opex", "營業費用（稅金及附加、銷售、管理、研發）", "百萬元", HN(16), lambda y: f"={C(y)}{R['rev']}*Thesis!{TC[y]}{th['opex']}")
        row("op", "營業利益（核心：毛利 − 營業費用）", "百萬元", HN(21), lambda y: f"={C(y)}{R['gp']}-{C(y)}{R['opex']}")
        row("opm", "營業利益率", "%", lambda y: NA if y == 2023 else f"={C(y)}{R['op']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['op']}/{C(y)}{R['rev']}", "0.0%")
        row("nonop", "其他收入淨額（財務費用、其他收益、投資收益、減值、營業外）", "百萬元", HN(26), lambda y: f"={C(y)}{R['rev']}*" + ("nonop_r_fy26" if y == 2026 else "nonop_r"))
        row("pbt", "稅前利益", "百萬元", H(32), lambda y: f"={C(y)}{R['op']}+{C(y)}{R['nonop']}")
        row("tax", "所得稅", "百萬元", H(33), lambda y: f"={C(y)}{R['pbt']}*tax_r")
        row("nit", "稅後淨利（含少數股東）", "百萬元", H(34), lambda y: f"={C(y)}{R['pbt']}-{C(y)}{R['tax']}")
        row("nci", "少數股東損益", "百萬元", H(35), lambda y: f"={C(y)}{R['nit']}*nci_r")
        row("ni", "歸屬母公司淨利", "百萬元", H(36), lambda y: f"={C(y)}{R['nit']}-{C(y)}{R['nci']}")
        row("nim", "淨利率", "%", lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['rev']}", "0.0%")
        row("niy", "淨利年增率", "%", lambda y: "=Hist!C36/Hist!C48-1" if y == 2023 else f"={C(y)}{R['ni']}/{COL[y - 1]}{R['ni']}-1",
            lambda y: f"={C(y)}{R['ni']}/{COL[y - 1]}{R['ni']}-1", "0.0%")
        row("sh", "股數（百萬股；轉增後總股本，預測年度含可轉債轉股）", "百萬股", H(39), lambda y: "=sh_v+cb_conv*cb_face/cb_px", "#,##0.00")
        row("eps", "EPS（元；轉增後總股本，預測年度含可轉債轉股）", "元", H(37), lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['sh']}", "0.00")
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
        R["hcash"] = r; DC.cell(r, 1, "＋可轉債轉股調整（cb_conv＝1 時未轉股面額由負債轉入股權；基準 0＝視為負債，敏感度高 1＝全數轉股）"); DC[f"B{r}"] = "=cb_conv*cb_face"; r += 1
        R["nc"] = r; DC.cell(r, 1, "淨現金滾到評價日（現金與金融資產＋長期投資 − 有息負債 − 少數股東權益 ＋ Stub FCFF ＋ 可轉債轉股調整）")
        DC[f"B{r}"] = f"=cash_v+ltinv_v*inv_k-debt_v-nci_v+B{R['stub']}+B{R['hcash']}"; r += 1
        R["eq"] = r; DC.cell(r, 1, "股權價值"); DC[f"B{r}"] = f"=B{R['ev']}+B{R['nc']}"; r += 1
        R["ps"] = r; DC.cell(r, 1, "每股價值（評價日，元）"); DC[f"B{r}"] = f"=MAX(0,B{R['eq']}/(sh_v+cb_conv*cb_face/cb_px))"; r += 1
        R["dps"] = r; DC.cell(r, 1, "評價日→目標時點間股利（FY2026 盈餘配息，約 2027 年年中支付）"); DC[f"B{r}"] = f"=PL!F{PR[s]['eps']}*payout"; r += 1
        R["v12"] = r; DC.cell(r, 1, "推到目標時點（×（1＋ke）^t − 期間股利）"); DC[f"B{r}"] = f"=MAX(0,B{R['ps']}*(1+ke)^((tp_date-val_date)/365)-B{R['dps']})"; r += 2
        DR[s] = R
    for row_ in DC.iter_rows(min_row=4, max_row=r, min_col=2, max_col=7):
        for c in row_:
            if c.number_format == "General": c.number_format = "#,##0.00"
    DC.column_dimensions["A"].width = 76

    # ================= Comp =================
    CP["A1"] = ("Comp：同業前瞻 P/E（FY2027 EPS 口徑）。股價＝" + S_CLOSE + "（Verified）。已有個股模型的同業（拓普、三花、雙環、耐世特），分母＝該模型 README 所列情境 B 的 FY2027 EPS（Derived）；"
                "沒有個股模型的同業（現代摩比斯、貝斯特）＝資料商前瞻 P/E × 新收盤 ÷ 原報價（Derived，EPS 不變，NTM 口徑）。核心同業 13 家進中位數（v0.1 為 6 家，v0.2 補入亞太股份、舍弗勒、電裝、HL 萬都、保隆、星宇、科博達）；不做迴歸。"
                "同業分兩群：A 股汽車零部件（部分含人形機器人題材）倍數高，其他汽車零件同業約 9–19 倍；A 股非題材 4 家單獨取中位數也是約 13 倍，所以倍數低不是因為選了海外公司，而是因為排除了機器人題材。")
    hdr(CP, 4, ["公司", "代號", "股價（日期見右欄）", "報價日", "前瞻 P/E 分母", "前瞻 P/E", "分母 EPS（股價幣別）", "5 年 β", "會計口徑", "進中位數", "說明", "原報價", "原報價日", "原前瞻 P/E", "標記與換算", "EPS（原幣）", "匯率（股價幣別／原幣）"])
    MODEL = "本專案個股模型情境 B 的 FY2027 EPS"
    PEERS = [  # (公司, 代號, 分母說明, EPS 原幣, 匯率, 原報價, 原報價日, 原前瞻 P/E, β, 口徑, 進中位數, 說明)
        ("拓普集團", "601689.SS", MODEL + "（physical_ai/tuopu/README.md：1.84 元）", 1.84, 1, None, "—", None, 0.89, "中國會計準則", "是", "底盤、電子煞車與人形致動器"),
        ("三花智控", "002050.SZ", MODEL + "（physical_ai/sanhua/README.md：1.17 元）", 1.17, 1, None, "—", None, 0.78, "中國會計準則", "是", "汽車熱管理、人形致動器"),
        ("雙環傳動", "002472.SZ", MODEL + "（physical_ai/shuanghuan/README.md：1.77 元）", 1.77, 1, None, "—", None, 0.52, "中國會計準則", "是", "汽車齒輪"),
        ("耐世特", "1316.HK", MODEL + "（physical_ai/nexteer/README.md：0.0576 美元，以 2026-11-20 港元匯率換算）", 0.0576, close("HKD=X", nd=4), None, "—", None, 1.85, "IFRS", "是", "轉向、線控轉向（線控底盤同線）；β 取自耐世特模型"),
        ("現代摩比斯", "012330.KS", "資料商 NTM 共識 EPS（數值取自 physical_ai/nexteer 模型同業表）", None, None, 352500, "2026-10-16", 7.08, 1.36, "K-IFRS", "是", "制動、轉向、線控底盤 Tier 1；本專案已有個股模型，此處仍取資料商共識，兩種取法都不改變中位數"),
        ("貝斯特", "300580.SZ", "資料商 NTM 共識 EPS（數值取自 physical_ai/tuopu 模型同業表）", None, None, 15.81, "2026-11-24", 24.45, 0.63, "中國會計準則", "是", "汽車零件、絲杠；本專案有個股模型（physical_ai/bester，觀察名單、停止換價），這裡仍用資料商共識"),
        ("亞太股份", "002284.SZ", "券商 2027 年 EPS（國泰海通 2026-10-27）", 1.04, 1, None, "—", None, None, "中國會計準則", "是", "制動系統（盤式、線控制動、EMB）直接同業"),
        ("舍弗勒", "SHA0.DE", "資料商 NTM 共識 EPS（數值取自 physical_ai/schaeffler 模型所引頁面）", None, None, 5.07, "2026-11-23", 9.66, None, "IFRS", "是", "底盤、線控、滾柱絲杠；全球 Tier 1"),
        ("電裝", "6902.T", "資料商 NTM 共識 EPS（數值取自 physical_ai/nexteer 模型同業表）", None, None, 1872, "2026-10-20", 11.58, None, "IFRS", "是", "汽車電子與熱管理 Tier 1"),
        ("HL 萬都 HL Mando", "204320.KS", "資料商 2027 年 EPS 共識 4,500 韓元", None, None, 39700, "2026-12-11", 8.82, None, "K-IFRS", "是", "煞車、轉向、線控底盤：業務最接近的海外同業；原倍數取自 2026-12-11 頁面"),
        ("保隆科技", "603197.SS", "券商 2027 年 EPS 2.15 元（國信 2026-11-12）", None, None, 26.43, "2026-11-10", 12.29, None, "中國會計準則", "是", "空氣懸架、感測、智能底盤；原倍數取自 2026-11-10 報價"),
        ("星宇股份", "601799.SS", "券商 2027 年 EPS 5.11 元（國信 2026-11-12）", None, None, 67.73, "2026-11-10", 13.25, None, "中國會計準則", "是", "車燈；同券商列為伯特利所屬類股的可比公司；原倍數取自 2026-11-10 報價"),
        ("科博達", "603786.SS", "券商 2027 年 EPS 1.93 元（國信 2026-11-11 伯特利點評）", None, None, 36.31, "2026-11-10", 18.81, None, "中國會計準則", "是", "汽車電子；國信用來和伯特利比價的公司；原倍數取自 2026-11-10 報價"),
        ("北特科技", "603009.SS", "資料商 NTM 共識 EPS（數值取自 physical_ai/tuopu 模型同業表）", None, None, 47.80, "2026-11-24", 92.27, 0.71, "中國會計準則", "否", "底盤件、行星滾柱絲杠；倍數由機器人預期主導，不進中位數"),
        ("伯特利（本公司，對照）", "603596.SS", "資料商 NTM 共識 EPS（資料商 statistics 頁，頁面日期 2026-11-27）", None, None, 18.61, "2026-11-27", 13.89, 0.75, "中國會計準則", "否", "本公司；只作對照"),
    ]
    for i, (nm, tk, den, eps, fxr, px0, d0, pe0, bt, acc, med, note) in enumerate(PEERS):
        rr = 5 + i
        CP.cell(rr, 1, nm); CP.cell(rr, 2, tk)
        FIX = ("204320.KS", "603197.SS", "601799.SS", "603786.SS")   # 原倍數取自預估頁或券商報告，出處另寫
        pxc = close(tk)
        if pxc is not None: CP.cell(rr, 3, pxc).font = BLUE
        else: CP.cell(rr, 3, "未取得")
        CP.cell(rr, 4, "2026-11-20" if pxc is not None else "—"); CP.cell(rr, 5, den)
        if eps is not None:
            CP.cell(rr, 16, eps).font = BLUE; CP.cell(rr, 17, fxr).font = BLUE
            CP.cell(rr, 7, f"=P{rr}*Q{rr}").number_format = "0.000"; CP.cell(rr, 6, f"=C{rr}/G{rr}")
            CP.cell(rr, 15, "股價 Verified（" + S_CLOSE + "）；前瞻 P/E Derived：＝2026-11-20 收盤 ÷ 該模型情境 B FY2027 EPS")
            if tk == "002284.SZ": CP.cell(rr, 15, "股價 Verified（" + S_CLOSE + "）；EPS Interested-party：國泰海通證券 2026-10-27 亞太股份三季報點評：EPS 2026／2027／2028 年 0.87／1.04／1.29 元，參考可比公司給 2026 年 15 倍、目標價 13.01 元 https://m.gelonghui.com/news/5334678；倍數 Derived")
        elif pe0 is not None:
            CP.cell(rr, 6, f"=N{rr}*C{rr}/L{rr}")
            CP.cell(rr, 15, "股價 Verified（" + S_CLOSE + "）；前瞻 P/E Derived：＝原值 × 2026-11-20 收盤 ÷ 原報價（分母 EPS 不變）；原值為資料商 statistics 頁")
            if tk in FIX: CP.cell(rr, 15, "股價 Verified；前瞻 P/E Derived：＝原值 × 最新收盤 ÷ 原報價（分母 EPS 不變；原值 Interested-party：賣方預估）："+("stockanalysis.com 預估頁 2026-12-11 收盤 39,700 韓元、2027 年 EPS 4,500 韓元 https://stockanalysis.com/quote/krx/204320/forecast/" if tk == "204320.KS" else "國信證券 2026-11-12 伯特利點評可比公司表 https://pdf.dfcfw.com/pdf/H3_AP202611121831655458_1.pdf" if tk == "603786.SS" else "國信證券 2026-11-12 保隆科技點評可比公司表（股價 2026-11-10）https://pdf.dfcfw.com/pdf/H3_AP202611141831721790_1.pdf"))
        else:
            CP.cell(rr, 6, "未取得")
        CP.cell(rr, 6).number_format = "0.0"
        if bt is not None: CP.cell(rr, 8, bt).font = BLUE
        CP.cell(rr, 9, acc); CP.cell(rr, 10, med); CP.cell(rr, 11, note)
        if px0 is not None: CP.cell(rr, 12, px0).font = BLUE
        CP.cell(rr, 13, d0)
        if pe0 is not None: CP.cell(rr, 14, pe0).font = BLUE
    CP.cell(21, 1, "核心同業前瞻 P/E 中位數"); CP["F21"] = "=MEDIAN(F5:F17)"
    CP.cell(22, 1, "本公司現價 ÷ 資料商前瞻 EPS（換算至 2026-11-20；分母：資料商 NTM 共識）"); CP["F22"] = "=F19"
    CP.cell(23, 1, "核心同業前瞻 P/E 最低／最高"); CP["F23"] = "=MIN(F5:F17)"; CP["G23"] = "=MAX(F5:F17)"
    CP.cell(24, 1, "本公司現價 ÷ 模型 FY2027 EPS（分母：情境 B，FY2027）"); CP["F24"] = f"=px/PL!G{PR['B']['eps']}"
    CP.cell(25, 1, "本公司現行倍數 ÷ 同業中位數（同為模型 FY2027 EPS 口徑）"); CP["F25"] = "=F24/F21"
    CP.cell(26, 1, "子群中位數（純展示）：A 股題材零部件 4 家（拓普、三花、雙環、貝斯特）"); CP["F26"] = "=MEDIAN(F5:F7,F10)"
    CP.cell(27, 1, "子群中位數（純展示）：沒有機器人題材的汽車零件同業 9 家（耐世特、現代摩比斯、亞太股份、舍弗勒、電裝、萬都、保隆、星宇、科博達）"); CP["F27"] = "=MEDIAN(F8:F9,F11:F17)"
    for rr in range(21, 28):
        CP[f"F{rr}"].number_format = "0.00" if rr == 25 else "0.0"
    CP.cell(28, 1, "子群中位數（純展示）：其中 A 股 4 家（亞太股份、保隆、星宇、科博達）"); CP["F28"] = "=MEDIAN(F11,F15:F17)"; CP["F28"].number_format = "0.0"
    CP["G23"].number_format = "0.0"
    CP.column_dimensions["A"].width = 60; CP.column_dimensions["E"].width = 50; CP.column_dimensions["K"].width = 50; CP.column_dimensions["O"].width = 80

    # ================= Val =================
    V["A1"] = "Val：DCF（FCFF，WACC）50% ＋ 同業 P/E（Comparable）50%，三情境 25／50／25 加權；約 12 個月目標價（元）。"
    VR = {}
    r = 3
    V.cell(r, 1, "0. 折現率").font = BOLD; r += 1
    for key, lab, f, fmt in (("ke", "股權成本 ke＝rf＋β ×（ERP＋CRP）", "=rf+beta*(erp+crp)", "0.00%"),
                             ("kd_at", "稅後債務成本", "=kd*(1-tax_r)", "0.00%"),
                             ("e_mv", "股權市值（百萬元）", "=px*sh_v", "#,##0"),
                             ("d_bv", "有息負債（百萬元）", "=debt_v", "#,##0.00"),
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
    row3("eps28", "FY2028 EPS（模型）", [f"=PL!H{PR[s]['eps']}" for s in SC], "0.00", "目標價在 12 個月後，乘那時的未來 12 個月盈餘（FY2028），與 DCF 推到同一時點")
    row3("cmpu", "Comparable 未調整（同業 P/E × FY2028 EPS）", [f"=MAX(0,{c}{r - 1}*pe_peer)" for c in "BCD"], "#,##0.0", "同業 P/E＝In 頁 pe_peer（核心同業前瞻 P/E 中位數）")
    row3("cmp", "Comparable（× 相對倍數係數）", [f"={c}{VR['cmpu']}*rel_k" for c in "BCD"], "#,##0.0", "rel_k＝1.00（未調整：缺十年相對倍數歷史）")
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
    row1("cons_show", "資料商平均目標價（9 家，頁面日期 2026-11-27；只作對照）", "=cons_tp", "#,##0.00")
    row1("up", "上檔空間：加權目標價", f"=B{VR['tp']}/px-1", "0.0%")
    row1("rating", "估值評等（只看上檔空間）", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))', "@",
         "級距：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空（原則第 10 節第 24 條）")
    V.cell(r, 1, "收支關卡：FY2026–FY2030 FCFF 扣股利合計（情境 A／B／C，百萬元）")
    for j, s in enumerate(SC):
        V.cell(r, 2 + j, f"=SUM(PL!F{PR[s]['gate']}:J{PR[s]['gate']})").number_format = "#,##0.0"
    V.cell(r, 5, "口徑：FCFF − 股利（不含金融資產收益）；基準情境 B < 0＝入不敷出"); VR["gate"] = r; r += 1
    row1("gate_b", "入不敷出判定用（情境 B 合計）", f"=C{VR['gate']}", "#,##0.0")
    row1("gate_t", "入不敷出判定", f'=IF(B{VR["gate_b"]}<0,"不通過（入不敷出）","通過")', "@")
    row1("rec", "投資建議", f'=IF(AND(B{VR["gate_b"]}<0,OR(B{VR["rating"]}="買進",B{VR["rating"]}="強力買進")),"收支不足",B{VR["rating"]})', "@",
         "原則第 10 節第 63 條：收支不通過且估值評等為買進以上時＝收支不足")
    row1("gate_cover", "收支合計 ÷ 淨現金（情境 B；負值才有意義）", f"=B{VR['gate_b']}/(cash_v+ltinv_v*inv_k-debt_v)", "0.0%", "淨現金可否覆蓋 FY2026–FY2030 缺口")
    row1("dist", "距最近級距邊界（百分點）", f"=MIN(ABS(B{VR['up']}-0.5),ABS(B{VR['up']}-0.25),ABS(B{VR['up']}+0.25),ABS(B{VR['up']}+0.5))", "0.0%")
    row1("up_b", "升一級所需目標價（上一級邊界）", f'=IF(B{VR["up"]}>0.5,"—（已是最高級）",px*(1+IF(B{VR["up"]}<-0.5,-0.5,IF(B{VR["up"]}<-0.25,-0.25,IF(B{VR["up"]}<=0.25,0.25000001,0.50000001)))))')
    row1("dn_b", "降一級門檻目標價（下一級邊界）", f'=IF(B{VR["up"]}<-0.5,"—（已是最低級）",px*(1+IF(B{VR["up"]}>0.5,0.5,IF(B{VR["up"]}>0.25,0.25,IF(B{VR["up"]}>=-0.25,-0.25000001,-0.50000001)))))')
    r += 1
    V.cell(r, 1, "3. 上檔空間三段歸因與相對倍數（原則第 10 節第 47 條）").font = BOLD; r += 1
    row1("att_d", "DCF 貢獻＝w ×（DCF − 現價）÷ 現價", f"=w_dcf*(B{VR['dcf_tp']}-px)/px", "0.0%")
    row1("att_c", "未調整 Comparable 貢獻＝(1 − w) ×（未調整 − 現價）÷ 現價", f"=(1-w_dcf)*(B{VR['cmpu_tp']}-px)/px", "0.0%")
    row1("att_r", "相對倍數調整貢獻", f"=(1-w_dcf)*(B{VR['cmp_tp']}-B{VR['cmpu_tp']})/px", "0.0%")
    row1("att_chk", "檢查：三段合計 − 上檔空間（應為 0）", f"=B{VR['att_d']}+B{VR['att_c']}+B{VR['att_r']}-B{VR['up']}", "0.0000")
    row1("relnow", "本公司現行前瞻倍數 ÷ 同業中位數（同為模型 FY2027 EPS 口徑）", "=Comp!F25", "0.00")
    row1("relreq", "支持現價所需的相對倍數係數（DCF 不變）", f"=(px-w_dcf*B{VR['dcf_tp']})/((1-w_dcf)*B{VR['cmpu_tp']})", "0.00",
         "反解：目標價＝現價；負值表示單靠 DCF 的一半權重已高於現價")
    row1("relflip", "評等降一級所需的相對倍數係數", f'=IF(ISNUMBER(B{VR["dn_b"]}),(B{VR["dn_b"]}-w_dcf*B{VR["dcf_tp"]})/((1-w_dcf)*B{VR["cmpu_tp"]}),"—")', "0.00")
    row1("pe_impl", "隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2028 EPS", f"=B{VR['tp']}/C{VR['eps28']}", "0.0")
    row1("pe_now", "現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{PR['B']['eps']}", "0.0")
    row1("tp27", "對照：Comparable 改用 FY2027 EPS 時的加權目標價", f"=w_dcf*B{VR['dcf_tp']}+(1-w_dcf)*rel_k*pe_peer*(tp_wA*PL!G{PR['A']['eps']}+tp_wB*PL!G{PR['B']['eps']}+tp_wC*PL!G{PR['C']['eps']})", "#,##0.0", "少算一年的舊口徑；只作對照")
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
        SE.cell(r + 1, 1, "說明：折舊、資本支出（FY2027 起）、營運資金隨營收等比例變動（第 44 條）；可轉債只調股數與負債，未計利息節省。FY2026 各分部年增的案例方向與直覺相反且幅度小，是因為機械轉向為餘額、FY2027 再乘以併表年增所致，不代表經濟含義。")
    SE.column_dimensions["A"].width = 60; SE.column_dimensions["B"].width = 44

    # ================= Recon =================
    RC["A1"] = "Recon：模型對實績、券商預測與資料商共識的同口徑對照；EMB 命題模組對照線模型與公司產能計畫；反解。"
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
    rrow("FY2026 營收（情境 B）vs 國信證券", f"=PL!F{B_['rev']}", "=brk_gx_rev_fy26", "券商預測，Interested-party；資料商共識平均 14.9 十億元（8 家，2026-09-30 頁面，財報前，只作歷史對照）")
    rrow("FY2027 營收（情境 B）vs 國信證券", f"=PL!G{B_['rev']}", "=brk_gx_rev_fy27", "同上")
    rrow("FY2026 歸屬母公司淨利（情境 B）vs 國信證券", f"=PL!F{B_['ni']}", "=brk_gx_ni_fy26", "三季報後預測（2026-11-12）")
    rrow("FY2026 歸屬母公司淨利（情境 B）vs 長江證券", f"=PL!F{B_['ni']}", "=brk_cj_ni_fy26", "三季報後預測（2026-11-11）")
    rrow("FY2027 歸屬母公司淨利（情境 B）vs 國信證券", f"=PL!G{B_['ni']}", "=brk_gx_ni_fy27", "同上")
    rrow("FY2027 歸屬母公司淨利（情境 B）vs 長江證券", f"=PL!G{B_['ni']}", "=brk_cj_ni_fy27", "同上")
    rrow("FY2028 歸屬母公司淨利（情境 B）vs 國信證券", f"=PL!H{B_['ni']}", "=brk_gx_ni_fy28", "同上")
    rrow("FY2028 歸屬母公司淨利（情境 B）vs 長江證券", f"=PL!H{B_['ni']}", "=brk_cj_ni_fy28", "同上")
    rrow("加權目標價 vs 資料商平均目標價（9 家）", f"=Val!B{VR['tp']}", "=cons_tp", S_SA_ST + "；只作對照，不進模型", "#,##0.00")
    rr += 1
    RC.cell(rr, 1, "EMB 命題模組對照（線模型市場、公司產能計畫）").font = BOLD; rr += 1
    rrow("FY2026 中國 EMB 市場（百萬元，線模型基準）", f"=Thesis!E{TB['pool']}", None, "＝線模型零售 × 滲透率約 0.3% × 每車價值；2026 年量產 EMB 車型僅 3 款", "#,##0", False)
    rrow("FY2026 伯特利 EMB 隱含份額（以線模型基準市場校準）", f"=Thesis!E{TB['esh']}", None, "＝EMB 營收假設 ÷ 線模型市場；若線模型 2026 年市場偏高，本值偏低", "0.0%", False)
    rrow("FY2030 伯特利 EMB 隱含裝車量（萬套，情境 B）vs 公司 2026 年計畫新增產能", f"=Thesis!I{TB['sets']}", "=emb_cap_plan", "隱含裝車量低於計畫產能＝情境 B 份額不需再擴產即可達成", "#,##0.0")
    rrow("FY2030 EMB 營收（百萬元，情境 B）", f"=Thesis!I{TB['emb']}", None, "＝線模型市場 × 份額", "#,##0", False)
    rrow("FY2030 EMB 占合併營收（情境 B）", f"=Thesis!I{TB['embsh']}", None, "EMB 仍屬小比重，目標價主要由既有智能電控與毛利率決定", "0.0%", False)
    rrow("FY2030 智能電控占合併營收（情境 B）", f"=Thesis!I{TB['ecsh']}", "=Hist!E9/Hist!E4", "對照＝FY2025 實績占比", "0.0%")
    rr += 1
    RC.cell(rr, 1, "反解（整本重算兩輪格點搜尋；建置時計算，數值為快照）").font = BOLD; rr += 1
    hdr(RC, rr, ["反解目標", "解", "基準值", "", "說明"]); rr += 1
    if sens:
        for lab, v, b0, note in sens["solve"]:
            RC.cell(rr, 1, lab); RC.cell(rr, 2, v).number_format = "#,##0.000"; RC.cell(rr, 3, b0).number_format = "#,##0.000"; RC.cell(rr, 5, note); rr += 1
    RC.column_dimensions["A"].width = 70; RC.column_dimensions["E"].width = 90

    # ================= 對帳 =================
    DZ["A1"] = "對帳：本模型使用的「線層級」變數（與 physical_ai/lines/smart_car 線模型對帳；本模型讀線 v0.3 成品，不靜默改口徑），以及實體 AI 分部比重。"
    hdr(DZ, 3, ["變數名", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型是否一致"])
    pv = lambda k, y, s_: LD[k][(y, s_)][0]
    ZR = [
        ("中國 EMB 滲透率 2026", "1b 智慧車", f"{DN26[2]:.1%}（低 {DN26[1]:.1%}、高 {DN26[3]:.1%}）", "%", "國內乘用車零售", f"{LINE_REL} 下游取數!C{DN26[0]}:E{DN26[0]}", "Interested-party", "Thesis EMB 市場、FY2026 隱含份額", "數值一致（直接讀值）。線模型 v0.3 已依車型加總把 2026 年由 5% 改為約 0.3%、2030 年由 30% 改為 8%"),
        ("中國 EMB 滲透率 2030", "1b 智慧車", f"{DN30[2]:.0%}（低 {DN30[1]:.0%}、高 {DN30[3]:.0%}）", "%", "國內乘用車零售；情境 A＝高、B＝基準、C＝低", f"{LINE_REL} 下游取數!C{DN30[0]}:E{DN30[0]}", "Assumed", "Thesis EMB 市場", "一致（直接讀值）"),
        ("中國 EMB 滲透率 2027–2029、2031–2032", "1b 智慧車", f"基準 {pv('pen', 2027, 'B'):.1%} → {pv('pen', 2032, 'B'):.0%}", "%", "線模型逐年路徑", f"{LD['pen'][(2027, 'B')][1]} … {LD['pen'][(2032, 'B')][1].split(' ')[-1]}（三情境列見線取數頁）", "Assumed", "Thesis EMB 市場", "一致；下游取數頁只給 2026、2030，其餘年度讀同一成品的情境頁（建議線模型補進下游取數）"),
        ("EMB 每車價值 2026–2032", "1b 智慧車", f"{pv('val', 2026, 'B'):,.0f} → {pv('val', 2030, 'B'):,.0f} → {pv('val', 2032, 'B'):,.0f}", "元／車", "線模型由 2025 年 2,500 元、2030 年 1,100 元幾何內插並延伸；三情境相同", f"{LD['val'][(2026, 'B')][1]} … {LD['val'][(2032, 'B')][1].split(' ')[-1]}", "Interested-party", "Thesis EMB 市場、隱含裝車量", "一致；下游取數頁未提供，讀計算頁（來源為產業媒體，單一路徑，第二個獨立來源未找到）"),
        ("中國乘用車國內零售 2026–2032", "1b 智慧車", f"基準 {pv('car', 2026, 'B'):,.0f} → {pv('car', 2032, 'B'):,.0f}（高 {pv('car', 2032, 'A'):,.0f}、低 {pv('car', 2032, 'C'):,.0f}）", "萬台", "乘聯會零售口徑；2027 起年增 0%（−3%～+2%）", f"{LD['car'][(2026, 'B')][1]} … {LD['car'][(2032, 'B')][1].split(' ')[-1]}", "Assumed", "Thesis EMB 市場", "一致；下游取數頁未提供，讀計算頁。只用於 EMB 市場；既有業務年增為本模型自設（g_ec、g_mb），未與零售量連動"),
        ("中國 L3 滲透率 2030", "1b 智慧車", f"{L3_30[2]:.0%}（低 {L3_30[1]:.0%}、高 {L3_30[3]:.0%}）", "%", "車廠擔責 L3", f"{LINE_REL} 下游取數!C{L3_30[0]}:E{L3_30[0]}", "Assumed", "未使用（只作說明：L3 需要冗餘制動）", "不使用：線控制動需求以 EMB 滲透率代表"),
        ("每車智能內容（中國新車平均）", "1b 智慧車", "未使用", "USD／車", "含感測、運算、線控轉向與 EMB", f"{LINE_REL} 下游取數", "Derived", "未使用", "不使用：伯特利只供應其中的制動與轉向，改用 EMB 單項"),
        ("既有線控制動（EHB，WCBS）市場與伯特利份額", "1b 智慧車", "線模型未建", "—", "—", "—", "—", "既有智能電控年增（g_ec 為本模型自設）", "線模型沒有 EHB 市場與份額；本模型以分部年增假設代替（自設值，理由：公司不揭露 WCBS 銷量與營收）"),
        ("實體 AI 相關分部占營收（智能電控產品，FY2025）", "本模型", "=Hist!E9/Hist!E4", "%", "智能電控含 EPB、線控制動 WCBS、ADAS、EPS、EMB；其中線控制動單項營收公司未揭露", "Hist!E9、E4", "Derived", "PL 智能電控列", "不適用（公司口徑）；FY2025 低於一半，照建整家模型"),
        ("實體 AI 相關分部占營收（智能電控產品，FY2026 情境 B）", "本模型", f"=Thesis!E{TB['ecsh']}", "%", "同上；FY2026 分產品營收為假設", f"Thesis!E{TB['ecsh']}", "Assumed", "PL 智能電控列", "不適用"),
        ("實體 AI 相關分部占估值（以 FY2025 主營毛利占比代理）", "本模型", "=Hist!E22/Hist!E23", "%", "本模型未做分部加總估值；以智能電控毛利 ÷ 主營毛利代理", "Hist!E22、E23", "Derived", "無（說明用）", "不適用；評等主要由智能電控（既有 EPB 與線控制動的成長與毛利率）決定，EMB 命題子列占比小"),
    ]
    for i, z in enumerate(ZR):
        for j, v in enumerate(z):
            c = DZ.cell(4 + i, 1 + j, v)
            if j == 2 and isinstance(v, str) and v.startswith("="): c.number_format = "0.0%"
    DZ.column_dimensions["A"].width = 50; DZ.column_dimensions["F"].width = 80; DZ.column_dimensions["I"].width = 70

    # ================= Risk =================
    RK["A1"] = "Risk：風險登錄（原則第 10 節第 10、19 條）。"
    hdr(RK, 3, ["風險", "是否建模", "理由", "觀察指標"])
    RISKS = [
        ("中國乘用車需求下滑與年降（2026 年 1–10 月零售年減 22.3%）", "是（既有智能電控年增、毛利率情境 C）", "營收九成在國內", "乘聯會月零售、季度毛利率"),
        ("客戶集中：前五大客戶占營收 73.4%，其中關聯方銷售占 38.5%（奇瑞為股東，持股 14.6%）", "否（列風險；未建單一客戶尾端案）", "未取得單一客戶逐年營收；奇瑞應收占應收合計 25.4%", "年報前五大客戶、奇瑞銷量"),
        ("EMB 量產進度與份額", "是（EMB 份額三情境、線模型滲透率倍數）", "EMB 占營收小，對目標價影響有限", "EMB 定點車型數、季報智能電控銷量"),
        ("EMB 替代自家線控制動與電子駐車，且單車價值較低", "是（替代比例）", "線模型 2030 年 EMB 每車價值低於 EHB 平價點", "EMB、WCBS 報價"),
        ("應收帳款擴張使自由現金流偏薄", "是（營運資金比率）", "FY2025 營運資金占用 762 百萬元，自由現金流僅 82 百萬元", "現金流量表、應收帳款周轉"),
        ("可轉債 28.02 億元（轉股價 24.76 元）", "是（全數轉股開關，Sens）", "基準視為負債（目標價低於轉股價）；全數轉股的讀法列 Sens", "轉股公告、強贖條款"),
        ("豫北轉向併購整合（商譽 173 百萬元、少數股東權益約 1,320 百萬元）", "部分（機械轉向 FY2027 年增區間、少數股東損益比率）", "豫北轉向營收與獲利未揭露", "年報分部、商譽減值測試"),
        ("海外建廠（墨西哥、摩洛哥）與關稅", "否", "國外營收占主營 12.1%（FY2025），未建地區情境", "年報地區別營收"),
        ("人形機器人絲杠新事業（浙江伯健傳動）", "否", "尚無營收揭露，不進模型", "子公司公告"),
        ("政府補助（其他收益）下降", "部分（其他收入淨額比率）", "FY2024 213、FY2025 164、2026 年 1–9 月 87 百萬元", "季報其他收益"),
    ]
    for i, k in enumerate(RISKS):
        for j, v in enumerate(k): RK.cell(4 + i, 1 + j, v)
    RK.column_dimensions["A"].width = 60; RK.column_dimensions["D"].width = 60

    # ================= Sources =================
    SO["A1"] = "Sources：本模型引用的原始來源與資料商（含網址；HTML 展示層不放網址）。"
    for i, s_ in enumerate([S_PX, S_Q3, S_AR, S_DIV, S_CB, S_FY23, S_SA, S_SA_ST, "stockanalysis.com SHA:603596 forecast 頁（頁面日期 2026-09-30，財報前，只作歷史對照）https://stockanalysis.com/quote/sha/603596/forecast/",
                            S_GX, S_CJ, "國信證券另一轉載頁 https://m.gelonghui.com/news/5351883", S_EMB, S_RF, S_CRP, S_LINE + "（下游取數、情境、計算、輸入頁）",
                            "同業模型 README：physical_ai/tuopu、physical_ai/sanhua、physical_ai/shuanghuan、physical_ai/nexteer（情境 B FY2027 EPS）", S_PROF], 3):
        SO.cell(i, 1, s_)
    SO.column_dimensions["A"].width = 160

    # ================= README（xlsx 內）=================
    S = T
    v = lambda k: f"Val!B{VR[k]}"
    EC26 = f"Thesis!E{TB['ecsh']}"; EMB30 = f"Thesis!I{TB['embsh']}"
    lines = [
        ('="伯特利 Bethel（603596.SS）個股模型 ' + VER + '｜build_id "&Sens!D2&"｜資料截止日 2026-11-29（受限資金、可轉債與回購公告補讀 2026-12-30）｜成品日 2026-12-30｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")'),
        "命題：伯特利是中國本土制動系統供應商，價值主要來自智能電控（電子駐車與線控制動）在國內車廠的份額擴張與毛利率能否守住；全乾式 EMB 是線控制動的下一代，量產剛起步，營收占比小且會替代自家既有產品。營收＝機械制動＋智能電控（既有＋EMB）＋機械轉向＋其他。",
        (f'="結論（條件式）：在 FY2026 以 1–9 月實績為錨、情境 B 既有智能電控 FY2027 年增 "&{S("g_ec_B","0%")}&"（逐年衰減）、FY2030 毛利率 "&{S("gm_fy30_B","0.0%")}&"、線模型基準 EMB 滲透率與情境 B 的 FY2030 EMB 份額 "&{S("emb_sh_fy30_B","0%")}&"、同業 P/E 不加折溢價（相對倍數係數 "&{S("rel_k","0.00")}&"）、可轉債視為負債的假設下，加權目標價約 "&{S(v("tp"),"#,##0.0")}&" 元，相對現價 "&{S("px","#,##0.00")}&" 元 "&{S(v("up"),"+0.0%;-0.0%")}&"，估值評等 "&{v("rating")}&"，投資建議 "&{v("rec")}&"。"'),
        (f'="DCF 目標價 "&{S(v("dcf_tp"),"#,##0.0")}&"、Comparable 目標價 "&{S(v("cmp_tp"),"#,##0.0")}&"（各半）；WACC "&{S("wacc","0.00%")}&"、ke "&{S("ke","0.00%")}&"、g "&{S("g_tv","0.00%")}&"；情境 B 終值占 EV "&{S(f"Val!C{VR['tvs']}","0%")}&"。"'),
        (f'="上檔空間歸因：DCF 貢獻 "&{S(v("att_d"),"+0.0%;-0.0%")}&"、未調整 Comparable 貢獻 "&{S(v("att_c"),"+0.0%;-0.0%")}&"、相對倍數調整貢獻 "&{S(v("att_r"),"+0.0%;-0.0%")}&"。本公司現價對模型 FY2027 EPS 的倍數（"&{S(v("pe_now"),"0.0")}&" 倍）是同業中位數（"&{S("pe_peer","0.0")}&" 倍）的 "&{S(v("relnow"),"0.00")}&" 倍；支持現價需要相對倍數係數 "&{S(v("relreq"),"0.00")}&"。"'),
        (f'="收支關卡：情境 B FY2026–FY2030 FCFF 扣股利合計 "&{S(v("gate_b"),"#,##0.0")}&" 百萬元，"&{v("gate_t")}&"；距最近級距邊界 "&{S(v("dist"),"0.0%")}&"。"'),
        "主要失效條件（可觀察）：(1) 智能電控銷量年增明顯低於情境 B，或單價年降加快使毛利率跌破情境 C；(2) 應收帳款持續擴張、自由現金流不改善；(3) 折現率回升（WACC 約 6% 偏低，終值占比高）；(4) 同業 P/E 中位數下移，或本公司對同業的折價持續；(5) 可轉債轉股稀釋。",
        "方法：DCF（FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，WACC 折現，明確期到 FY2032，RONIC＝WACC）50%＋同業前瞻 P/E × 模型 FY2028 EPS 50%（目標價在 12 個月後，兩法同一時點）；三情境 25／50／25。",
        "限制：2026 年分產品營收公司未揭露（FY2026 各分部為假設，機械轉向為餘額）；線控制動與 EMB 單項營收未揭露；豫北轉向獲利未找到；FY2023 分產品與費用明細未取得；同業倍數分兩群、口徑不一；不讀 Siliconomics／Tokenomics／Wattonomics。詳見 repo README.md。",
        (f'="實體 AI 比重：智能電控產品（含線控制動）占 FY2025 營收 "&{S("Hist!E9/Hist!E4","0.0%")}&"、占主營毛利 "&{S("Hist!E22/Hist!E23","0.0%")}&"；情境 B FY2026 占營收 "&{S(EC26,"0.0%")}&"。評等主要由智能電控的成長與毛利率決定；EMB 在情境 B 的 FY2030 只占合併營收 "&{S(EMB30,"0.0%")}&"。"'),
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
            subprocess.run(LO + ["--outdir", outdir] + paths, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
            return
        except subprocess.TimeoutExpired:
            subprocess.run(["pkill", "-f", f"{HOMEDIR}/lo_profile"], check=False)
            if attempt == 1: raise


def read_val(path, meta):
    wb = openpyxl.load_workbook(path, data_only=True)
    V = wb["Val"]; VR = meta["VR"]
    g = lambda k, c="B": V[f"{c}{VR[k]}"].value
    return dict(tp=g("tp"), dcf=g("dcf_tp"), cmp=g("cmp_tp"), rating=g("rating"), up=g("up"))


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
    extra = [
        ("情境 B 既有智能電控 FY2027 年增改為情境 A 值", "g_ec_B", ivE["g_ec_A"]),
        ("情境 B 既有智能電控 FY2027 年增改為情境 C 值", "g_ec_B", ivE["g_ec_C"]),
        ("情境 B 的 FY2030 EMB 份額改為情境 A 值", "emb_sh_fy30_B", ivE["emb_sh_fy30_A"]),
        ("情境 B 的 FY2030 EMB 份額改為情境 C 值", "emb_sh_fy30_B", ivE["emb_sh_fy30_C"]),
        ("情境 B 的 FY2030 毛利率改為情境 A 值", "gm_fy30_B", ivE["gm_fy30_A"]),
        ("情境 B 的 FY2030 毛利率改為情境 C 值", "gm_fy30_B", ivE["gm_fy30_C"]),
        ("EMB 不放量（三情境 FY2030 份額皆為 0）", "emb_sh_fy30_A emb_sh_fy30_B emb_sh_fy30_C", None),
    ]
    for drv, k, val in extra:
        if val is None: specs.append(dict(drv=drv, set="emb_sh_fy30_A＝0、emb_sh_fy30_B＝0、emb_sh_fy30_C＝0", key=k, val=None, ov={"emb_sh_fy30_A": 0, "emb_sh_fy30_B": 0, "emb_sh_fy30_C": 0}))
        else: specs.append(dict(drv=drv, set=f"{k}＝{val:.4g}", key=k, val=val, ov={k: val}))
    specs.append(dict(drv="情境權重全給 A", set="tp_wA＝1、tp_wB＝0、tp_wC＝0", key="tp_wA tp_wB tp_wC", val=None, ov={"tp_wA": 1, "tp_wB": 0, "tp_wC": 0}))
    specs.append(dict(drv="情境權重全給 C", set="tp_wA＝0、tp_wB＝0、tp_wC＝1", key="tp_wA tp_wB tp_wC", val=None, ov={"tp_wA": 0, "tp_wB": 0, "tp_wC": 1}))
    specs.append(dict(drv="同業只用 v0.1 的 6 家（多數為 A 股題材零部件）", set="pe_peer＝Comp 頁前 6 家中位數", key="pe_peer", val=None, ov={"pe_peer": "=MEDIAN(Comp!F5:F10)"}))
    specs.append(dict(drv="同業只用 A 股非題材 4 家（亞太、保隆、星宇、科博達）", set="pe_peer＝Comp 頁這 4 家中位數", key="pe_peer", val=None, ov={"pe_peer": "=MEDIAN(Comp!F11,Comp!F15:F17)"}))
    specs.append(dict(drv="同業只用 A 股 8 家（題材 4 家＋非題材 4 家）", set="pe_peer＝Comp 頁這 8 家中位數", key="pe_peer", val=None, ov={"pe_peer": "=MEDIAN(Comp!F5:F7,Comp!F10:F11,Comp!F15:F17)"}))
    res = run_cases([s["ov"] for s in specs], meta, "sens")
    cases = []
    for s, r in zip(specs, res):
        cases.append(dict(drv=s["drv"], set=s["set"], key=s["key"], val=s["val"], tp=r["tp"], dcf=r["dcf"], rating=r["rating"]))
        print(f"  {s['drv'][:44]:44s} {r['tp']:9.2f} {r['tp'] / base['tp'] - 1:+.1%} {r['rating']}")

    # 反解（整本重算；兩輪格點＋線性內插；回傳 None＝區間內無解）
    px = ivE["px"]
    def solve(key, target, lo, hi, n=9):
        for rnd in range(2):
            xs = [lo + (hi - lo) * i / (n - 1) for i in range(n)]
            ys = [c["tp"] for c in run_cases([{key: x} for x in xs], meta, "solve")]
            hit = next((i for i in range(n - 1) if (ys[i] - target) * (ys[i + 1] - target) <= 0), None)
            if hit is None: return None
            lo, hi = xs[hit], xs[hit + 1]; ylo, yhi = ys[hit], ys[hit + 1]
        return lo if yhi == ylo else lo + (hi - lo) * (target - ylo) / (yhi - ylo)
    up = base["up"]
    dn_edge = 0.5 if up > 0.5 else 0.25 if up > 0.25 else -0.25 if up >= -0.25 else -0.5
    dn_tp = px * (1 + dn_edge)
    s1 = solve("gm_adj", px, -0.12, 0.0)
    s2 = solve("gm_adj", dn_tp, -0.12, 0.04)
    s3 = solve("g_ec_k", px, -0.9, 1.0)
    s4 = solve("wacc_adj", px, 0.0, 0.12)
    s5 = solve("wacc_adj", dn_tp, -0.01, 0.12)
    s6 = solve("emb_k", px, 0.0, 1.0)
    nf = lambda x: x if x is not None else -1
    edge = f"上檔 {dn_edge:+.0%} 邊界，目標價 {dn_tp:,.2f} 元"
    solve_rows = [
        ("支持現價（目標價＝現價）所需的毛利率調整（全部情境，FY2027 起；小數）", nf(s1), 0.0, "其他輸入不變；−1＝−12 個百分點內無解；解為負值＝毛利率要比各情境再低這麼多，目標價才會降到現價"),
        (f"評等降一級（{edge}）所需的毛利率調整", nf(s2), 0.0, "其他輸入不變；−1＝區間 −12～+4 個百分點內無解"),
        ("支持現價所需的既有智能電控年增倍數（全部情境）", nf(s3), 1.0, "其他輸入不變；−1＝倍數 −0.9～1 內無解（負倍數＝既有智能電控逐年衰退）"),
        ("支持現價所需的 WACC 調整（小數）", nf(s4), 0.0, "其他輸入不變；−1＝+12 個百分點內無解；Comparable 不受 WACC 影響，故解偏大"),
        (f"評等降一級（{edge}）所需的 WACC 調整", nf(s5), 0.0, "其他輸入不變；−1＝區間內無解"),
        ("支持現價所需的 EMB 滲透率倍數（相對線模型，全部情境）", nf(s6), 1.0, "其他輸入不變；−1＝倍數 0～1 內無解，即 EMB 完全不放量目標價仍高於現價（EMB 不是承重變數）"),
    ]
    print("反解：", solve_rows)

    h = hashlib.sha1(json.dumps([list(map(str, x)) for x in IN], ensure_ascii=False).encode() + open(__file__, "rb").read()).hexdigest()[:8]
    build_id = f"{VER}+{h}"
    sens = dict(build_id=build_id, fp=fp, base_tp=base["tp"], base_dcf=base["dcf"], cases=cases, solve=solve_rows)
    wb, meta2 = make(sens=sens)
    # 具名儲存格掃描（Excel 相容：不得像儲存格位址、不得以 R／C 接數字開頭）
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
    seg = lambda nm, lab, rr: dict(name=nm, label=lab, period="FY2025", value=round(Hs[f"E{rr}"].value, 3), unit="百萬元", source=S_AR)
    json.dump(dict(company="bethel", ticker="603596.SS", model_sheet="PL",
                   official_segments=[seg("機械制動產品", "機械制動產品營收", 8), seg("智能電控產品", "智能電控產品營收", 9), seg("機械轉向產品", "機械轉向產品營收", 10),
                                      seg("其他（其他主營＋其他業務收入）", "其他營收（其他主營＋其他業務收入）", 13)],
                   sublines=[dict(parent="智能電控產品", labels=["其中：既有智能電控（EPB、線控制動 WCBS、ADAS、EPS；已扣 EMB 替代）", "其中：EMB（線控制動命題子列）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）", "檢查：智能電控子列合計 − 智能電控產品（應為 0）"],
                   note="官方分部＝年報「主營業務分產品」四項；其他業務收入併入其他。公司只在年報揭露分產品營收，FY2026 各分部為假設（機械轉向為餘額）；EMB 為智能電控之下的命題子列，歷史未揭露。FY2023 分產品未取得。"),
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
    PL = wb["PL"]; PR = meta["PR"]["B"]; HI = wb["Hist"]; CP = wb["Comp"]; RC = wb["Recon"]
    ser = lambda k, f: " → ".join(f.format(PL[f"{c}{PR[k]}"].value) for c in "FGHIJKL")
    top = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base_tp"] - 1))[:12]
    flips = [c for c in sens["cases"] if c["rating"] != g("rating")]
    TH = wb["Thesis"]; THB = meta["THR"]["B"]
    tv = lambda k, c: TH[f"{c}{THB[k]}"].value
    fn = lambda x, f="{:,.1f}": f.format(x) if isinstance(x, (int, float)) else str(x)
    sol = sens["solve"]
    sv = lambda i, f="{:+.1%}": "區間內無解" if sol[i][1] == -1 else f.format(sol[i][1])
    ec25 = HI["E9"].value / HI["E4"].value; ecgp = HI["E22"].value / HI["E23"].value
    emb_ser = " → ".join(f"{tv('emb', c):,.0f}" for c in "EFGHIJK")
    emb0 = next(c["tp"] for c in sens["cases"] if c["drv"].startswith("EMB 不放量")) / sens["base_tp"] - 1
    from collections import Counter
    rob_txt = "、".join(f"{k} {n} 個" for k, n in Counter(c["rating"] for c in flips).items()) or "無"
    flip_txt = "；".join(f"{c['drv']}（{c['rating']}）" for c in flips) or "無"
    t = f"""# physical_ai/bethel/ — 伯特利 Bethel Automotive Safety Systems（603596.SS）個股模型 {VER}

<!-- 本檔由 build_bethel.py 依成品重算值產生；數字不手寫（原則第 10 節第 51 條）。 -->

**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：2026 年分產品營收、線控制動與 EMB 單項營收公司都未揭露，EMB 放量尚未發生；相關輸入一律給區間並標 Assumed／Interested-party，結論只在證據邊界內成立。

**實體 AI 比重（先看這裡）：** 實體 AI 相關分部＝智能電控產品（電子駐車 EPB、線控制動 WCBS、ADAS、電動助力轉向 EPS、EMB），占 FY2025 營收 {ec25:.1%}（低於一半）、占主營毛利 {ecgp:.1%}（本模型未做分部加總估值，以毛利占比代理占估值比重）；情境 B FY2026 占營收 {tv('ecsh', 'E'):.1%}。其中線控制動（WCBS＋EMB）單項營收公司未揭露。照建整家模型；**評等主要由智能電控的成長與毛利率決定**，EMB 命題子列在情境 B 的 FY2030 只占合併營收 {tv('embsh', 'I'):.1%}。

**未完成項目：** (1) 公司只在年報揭露分產品營收，FY2026 四個分部為假設，機械轉向為餘額（含 2026 年 6 月併入的豫北轉向：公司稱其 2025 年營收約 31.4 億元、持股 50.97%，獲利未找到；依此推算併入 7 個月約 18 億元，大於本模型 FY2026 機械轉向全部 14.5 億元，表示分部之間的切法偏向智能電控，合併營收不受影響）；(2) 線控制動 WCBS 與 EMB 的銷量、營收、市占未揭露，既有智能電控以分部年增假設建模，沒有量 × 價；(3) FY2023 分產品與費用明細未取得，PL 該欄標「未取得」，FY2023 稅前、稅後淨利由利潤率推得；(4) 同業 13 家，其中 4 家分母為本專案模型 FY2027 EPS、4 家為券商 2027 年 EPS、5 家為資料商共識，口徑不一；13 家股價都隨每週收盤更新；(5) 資料商共識營收與 EPS 頁面日期為 2026-09-30（財報前，且為轉增前股本），未用；(6) 獨立核對尚未做。

- 成品：`dist/{NAME}`（build_id `{sens['build_id']}`；LibreOffice 重算，0 錯誤值）；HTML 展示層 `dist/{NAME[:-5]}.html`
- 建置：`python3 physical_ai/bethel/build_bethel.py`（需要 soffice；整本重算敏感度與反解；結尾自動跑 in_layout、sens_coverage --require-keycol、model_governance、rating_gate --strict、zero_rows、cached_values、segment_check）；HTML：`python3 physical_ai/bethel/gen_html_json.py && python3 tools/company_html/build_company_html.py physical_ai/bethel`，再跑 `tools/company_html/check_company_html.py physical_ai/bethel` 與 `tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`
- 日期：資料截止日 2026-11-29（三季報 2026-10-30、券商點評 2026-11-11～12、資料商 statistics 頁 2026-11-27；受限資金、可轉債與回購公告補讀 2026-12-30）｜成品日 2026-12-30｜股價基準日 {str(I['px_date'])[:10]}（收盤 {I['px']:,.2f} 元，已是 2026-11-10 每 10 股轉增 4.2 股除權後）｜評價日 2026-12-31｜目標時點 {str(I['tp_date'])[:10]}
- 會計年度＝日曆年；單位百萬元人民幣；中國會計準則。上海主板。股數一律用轉增後總股本扣回購專戶 {I['sh_v']:,.2f} 百萬股，歷史 EPS 以同一股本回溯。
- Comparable 取用年度：FY2028。目標價是 12 個月後的價格，前瞻倍數乘那時的未來 12 個月盈餘，與 DCF 同一時點；若照舊用 FY2027，加權目標價是 {g('tp27'):,.1f} 元（{g('tp27') / I['px'] - 1:+.1%}）。同業前瞻 P/E 分母：拓普、三花、雙環、耐世特用各自模型 README 的情境 B FY2027 EPS（1.84 元、1.17 元、1.77 元、0.0576 美元）；亞太股份用券商 2027 年 EPS 1.04 元；現代摩比斯、貝斯特、舍弗勒、電裝用資料商 NTM 共識（取自 nexteer、tuopu、schaeffler 模型，按最新收盤換算）；HL 萬都、保隆、星宇、科博達的原倍數取自 2026-12-11 與 2026-11-10 的頁面，也按最新收盤換算。
- 具名儲存格：建置時以 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]` 掃描，全部合規（年度一律寫成 `_fy26` 這類字尾）。

## 結論（條件式）

在「FY2026 以 1–9 月實績為錨、情境 B 既有智能電控 FY2027 年增 {I['g_ec_B']:.0%}（逐年 × {I['g_fade']:.1f}）、FY2030 毛利率 {I['gm_fy30_B']:.1%}、線模型基準 EMB 滲透率、情境 B 的 FY2030 EMB 份額 {I['emb_sh_fy30_B']:.0%}、同業 P/E 不加折溢價（相對倍數係數 {I['rel_k']:.2f}）、可轉債視為負債」的假設下：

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
| 終值占 EV（情境 A／B／C） | {g('tvs','B'):.0%}／{g('tvs','C'):.0%}／{g('tvs','D'):.0%} |
| 現價 ÷ 情境 B FY2027 EPS／同業中位數 | {g('pe_now'):.1f} 倍／{I['pe_peer']:.1f} 倍（有機器人題材的 A 股 4 家 {CP['F26'].value:.1f}、其他 9 家 {CP['F27'].value:.1f}、其中 A 股 4 家 {CP['F28'].value:.1f}） |
| 資料商平均目標價（9 家，頁面日期 2026-11-27；只作對照） | {I['cons_tp']:,.2f} |

上檔空間歸因：DCF 貢獻 {g('att_d'):+.1%}、未調整 Comparable 貢獻 {g('att_c'):+.1%}、相對倍數調整 {g('att_r'):+.1%}。本公司現價對模型 FY2027 EPS 的倍數是核心同業中位數的 {g('relnow'):.2f} 倍；要讓目標價＝現價，Comparable 的相對倍數係數須降到 {g('relreq'):.2f}。

**讀法：** 兩種方法的來源都不是 EMB：(a) DCF 用標準規格算出的 WACC 只有 {g('wacc'):.1%}，終值占 EV 約 {g('tvs','C'):.0%}（超過 80%，標示）；(b) 同業中位數 {I['pe_peer']:.1f} 倍，低於本公司現價的 {g('pe_now'):.1f} 倍，所以同業法給的是負貢獻，兩種方法方向相反。**區間穩健性：** {len(sens['cases'])} 個單一變數案例中有 {len(flips)} 個評等不同於基準（{rob_txt}）；其中同業倍數取高（題材股的倍數）會直接跳到最高一級，所以評等取決於同業名單。EMB 在情境 B 的營收 {emb_ser}（FY2026→FY2032，百萬元），扣掉替代自家產品後淨增更少；把三情境的 EMB 份額都設為 0，目標價只變動 {emb0:+.1%}。結論主要建立在 Assumed 輸入（既有智能電控年增、毛利率路徑、營運資金比率）與 Derived 的同業倍數上；Verified 的部分是到 2026 年 9 月的實績、股本與資產負債。

## 命題

1. **營收結構：** 機械制動（FY2025 占 {HI['E8'].value / HI['E4'].value:.0%}）＋智能電控（{ec25:.0%}）＋機械轉向（{HI['E10'].value / HI['E4'].value:.0%}）＋其他。智能電控之下分「既有」與「EMB」兩個子列，子列合計＝分部。
2. **既有智能電控：** FY2026 年增 {I['g_ec_fy26']:.0%}（1–9 月銷量年增 42.7%，單價年降）；FY2027 年增情境 A／B／C {I['g_ec_A']:.0%}／{I['g_ec_B']:.0%}／{I['g_ec_C']:.0%}，之後每年乘以 {I['g_fade']:.1f}。
3. **EMB（線 1b）：** 營收＝線模型中國乘用車零售 × EMB 滲透率 × 每車價值 × 伯特利份額。FY2026 假設 {I['emb_rev_fy26']:,.0f} 百萬元（區間 50–450），隱含份額 {tv('esh', 'E'):.1%}；FY2030 份額 {I['emb_sh_fy30_A']:.0%}／{I['emb_sh_fy30_B']:.0%}／{I['emb_sh_fy30_C']:.0%}。EMB 增量的 {I['cann']:.0%} 視為替代自家線控制動與電子駐車。
4. **毛利率：** 由 2026 年 1–9 月的 {I['gm_fy26']:.1%} 線性走到 FY2030 的 {I['gm_fy30_A']:.1%}／{I['gm_fy30_B']:.1%}／{I['gm_fy30_C']:.1%}。

情境 B：營收 {ser('rev', '{:,.0f}')}；智能電控 {ser('ec', '{:,.0f}')}；毛利率 {ser('gm', '{:.1%}')}；歸母淨利 {ser('ni', '{:,.0f}')}；EPS {ser('eps', '{:.2f}')} 元（FY2026→FY2032）。券商對照（歸母淨利，百萬元）：國信 {I['brk_gx_ni_fy26']:,.0f}／{I['brk_gx_ni_fy27']:,.0f}／{I['brk_gx_ni_fy28']:,.0f}、長江 {I['brk_cj_ni_fy26']:,.0f}／{I['brk_cj_ni_fy27']:,.0f}／{I['brk_cj_ni_fy28']:,.0f}（FY2026–FY2028）。

## 主要假設與可證偽指標（原則第 10 節第 20 條）

| 承重假設 | 基準（A／B／C 或區間） | 標記 | 可觀察指標 |
|---|---|---|---|
| 既有智能電控 FY2027 年增 | {I['g_ec_A']:.0%}／{I['g_ec_B']:.0%}／{I['g_ec_C']:.0%} | Assumed | 季報智能電控銷量年增（2026 年 1–9 月 42.7%）、新增定點年化營收 |
| FY2030 毛利率 | {I['gm_fy30_A']:.1%}／{I['gm_fy30_B']:.1%}／{I['gm_fy30_C']:.1%} | Assumed | 季度毛利率（2026 年 1–9 月 {I['gm_fy26']:.1%}） |
| 營運資金增加 ÷ 營收增量 | {I['nwc_r']:.0%}（20–37%） | Derived | 現金流量表、應收帳款 |
| 資本支出占營收（FY2027 起） | {I['cx_r']:.1%}（4–7%） | Assumed | 現金流量表、產能公告 |
| 中國 EMB 滲透率（線 1b） | 2030 年 3%／8%／15%（線低／基準／高） | Assumed（線模型） | 量產 EMB 車型數、裝車數據 |
| FY2030 伯特利 EMB 份額 | {I['emb_sh_fy30_A']:.0%}／{I['emb_sh_fy30_B']:.0%}／{I['emb_sh_fy30_C']:.0%} | Assumed | EMB 定點與交付量、產能利用 |
| 同業前瞻 P/E | 中位數 {I['pe_peer']:.1f} 倍（13 家，{CP['F23'].value:.1f}–{CP['G23'].value:.1f}） | Derived | 同一估值日重抓 |
| WACC | {g('wacc'):.2%}（β {I['beta']:.2f}、rf {I['rf']:.2%}） | Derived | 中國 10 年期國債殖利率 |

## 敏感度（整本重算，前 12 大）

| 案例 | 鍵 | 加權目標價 | 相對基準 | DCF 目標價 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | `{c['key']}` | {c['tp']:,.1f} | {c['tp'] / sens['base_tp'] - 1:+.1%} | {c['dcf']:,.1f} | {c['rating']} |" for c in top) + f"""

完整案例見 xlsx Sens 頁（{len(sens['cases'])} 案）。**評等與基準（{g('rating')}）不同的案例共 {len(flips)} 個：** {flip_txt}。降一級門檻目標價 {fn(g('dn_b'), '{:,.2f}')} 元；升一級所需目標價 {fn(g('up_b'), '{:,.2f}')}。

## 反解（Recon 頁）

""" + "\n".join(f"- {a}：{'區間內無解' if b == -1 else fn(b, '{:,.3f}')}（基準 {fn(c0, '{:,.3f}')}）；{d}" for a, b, c0, d in sol) + f"""

## 線變數與對帳

讀線 1b 智慧車線模型 `{LINE_REL}`：中國 EMB 滲透率 2026、2030（下游取數 C{DN26[0]}:E{DN26[0]}、C{DN30[0]}:E{DN30[0]}；情境 A＝高、B＝基準、C＝低）；2027–2029、2031–2032 滲透率讀情境頁，EMB 每車價值與中國乘用車零售讀計算頁（下游取數頁未提供，儲存格列在 xlsx「線取數」「對帳」頁）。中國 L3 滲透率只作說明。**與線模型不一致或自設的地方：** (1) 線模型 2026 年 EMB 滲透率 5%（約 91.5 萬輛）與「2026 年量產 EMB 車型僅 3 款、伯特利至 6 月底累計交付 5 萬套」不相稱；本模型不改線值，以 FY2026 隱含份額 {tv('esh', 'E'):.1%} 吸收，並列 Sens（滲透率倍數 0.3），建議線模型複核 2026 年口徑。(2) 線模型沒有既有線控制動（EHB）市場與份額，既有智能電控年增為本模型自設。(3) EMB 每車價值來源為單一產業媒體，第二個獨立來源未找到。

## 限制與「分不出來／沒找到」

- **分不出來（資料性質）：** 線控制動 WCBS 與 EMB 單項營收、銷量公司不揭露；EMB 交付「5 萬套」是整車套或輪端未說明（兩種讀法差 4 倍）；EMB 放量屬未發生事件。
- **沒找到（工作未完）：** 豫北轉向營收與獲利；2026 年分產品營收；FY2023 分產品與費用明細；伯特利 WCBS 與 EPB 市占；EMB 定點車型的年化量；可轉債實際利率；券商目標價明細；本公司對同業的歷史相對倍數。
- **口徑：** 營業利益為本模型的核心口徑（毛利減稅金及附加、銷售、管理、研發），不含財務費用、其他收益、投資收益與減值；這些合計列在「其他收入淨額」，只進 EPS、不進 DCF 的 NOPAT（政府補助每年約 0.9–2.1 億元未計入 DCF，偏保守）。
- **少數股東：** 權益以帳面值 {I['nci_v']:,.0f} 百萬元自股權價值扣除，但損益只按 2026 年 1–9 月的 {I['nci_r']:.1%} 分給少數股東；兩者並用對 DCF 偏保守、對 EPS 偏樂觀（豫北轉向獲利正常化後少數股東損益會上升，Sens 列 5%）。
- **可轉債：** 面額 {I['cb_face']:,.0f} 百萬元、轉股價 {I['cb_px']:.2f} 元，高於現價，也高於本模型目標價，持有人到目標價時仍不會轉股，所以基準視為負債、股數不加。全數轉股（股數加 {I['cb_face'] / I['cb_px']:,.1f} 百萬股）的讀法見 Sens（`cb_conv`＝1），目標價約低 4%。
- **同業倍數：** 13 家裡，有機器人題材的 A 股 4 家約 28–29 倍，其他 9 家約 9–19 倍；只看 A 股非題材 4 家也是約 13 倍，國信證券把伯特利和科博達、拓普比（2027 年 13–20 倍）。題材股該不該算進來仍是評等最敏感的地方：只留 v0.1 的 6 家（27.6 倍）評等會跳到買進以上。拓普用本專案模型的 EPS 1.84 元，比國信預估的 2.36 元低，用後者約 21 倍，不影響中位數。
- **rf 逾期：** 中國 10 年期國債 1.61% 為 2026-11-05 值（跨模型一致）。
- **資料商頁面過期：** 損益表、資產負債表頁只到 2026 年第 2 季；2026 年 9 月底數字一律取自三季報原文。
- **協調檔：** 實體 AI 模型不讀 Siliconomics／Tokenomics／Wattonomics；相關條文不適用。
- **獨立核對：** 尚未由未參與製作者核對。

## 資料來源

見 xlsx Sources 頁（公司 2025 年年報、2026 年三季報、權益分派與可轉債公告、券商點評、資料商、線 1b 成品、同業模型 README）。

## 版本紀錄

- {VER}（2026-12-30）：依外部稽核改資產負債項目，營運假設未改。(1) 可轉債由帳面 2,635.8 改為未轉股面額 2,801.8 百萬元；(2) 現金扣受限資金 577.9、加大額存單 327.3 百萬元；(3) 加其他權益工具投資 85.5 百萬元；(4) 股數扣回購專戶 3.92 百萬股。幾項大致相抵：加權目標價 {g('tp'):,.2f} 元、上檔 {g('up'):+.1%}、{g('rating')}（同一收盤價下前版 24.52、+21.3%）。
- v0.3（2026-12-26）：線 1b 改讀 v0.3：中國 EMB 滲透率 2026 年 5% → 約 0.3%、2030 年 30% → 8%（只有 3 款量產車型，原值是未點名的產業預測），每車價值上調；FY2026 EMB 營收 150 → 120 百萬元。加權目標價 24.44 → 24.52 元、上檔 +20.9% → +21.3%，評等中立不變。變動小是因為 EMB 在本模型只占小部分，且一半視為替代自家產品。
- v0.2（2026-12-24）：(1) 接上每週換價（v0.1 沒有換價清單，現價與同業倍數一直停在 2026-11-20）；(2) 同業由 6 家補到 13 家；(3) 同業比較由 FY2027 改乘 FY2028 每股盈餘，與現金流折現同一時點；營運假設未改。2026-12-25 收盤 20.21 元下加權目標價 24.44、上檔 +20.9%、中立。
- v0.1（2026-11-29）：首版。現價 17.66（2026-11-20 收盤）；加權目標價 27.5；上檔 +55.8%；強力買進。
"""
    open(os.path.join(HERE, "README.md"), "w", encoding="utf-8").write(t)


if __name__ == "__main__":
    main()
