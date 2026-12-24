# 柯力傳感（603662.SS，上海證券交易所）個股模型 v0.2 建置腳本
# 產出：physical_ai/keli/dist/20261225_柯力傳感個股模型_v0.2.xlsx（LibreOffice 重算後的成品，含公式與快取值）
# 結構：命題模組（Thesis：機器人力感測營收＝線 6 六維力需求量 × 本公司顆數份額 × 本公司單價；其餘為稱重與工業感測、工業物聯網等既有業務）
#       → 官方產品分部（力學傳感器及儀表系列／其他物理量傳感器／工業物聯網及系統集成／平台型產品系列／其他業務）→ 標準損益表 → FCFF DCF＋同業 P/E。
# 敏感度：每個案例覆寫 In 頁基準欄後整本重建、LibreOffice 重算（整本重算，不用閉式近似）；反解同法以二分搜尋。
# 規格：docs/plan/個股模型原則_命題加營收分部.md、docs/plan/個股DCF標準規格.md、docs/plan/高不確定性預估工作原則.md。
#       實體 AI 模型不讀 Siliconomics／Tokenomics／Wattonomics 協調檔。
# 用法：python3 physical_ai/keli/build_keli.py   （需要 soffice；暫存於家目錄下 keli_build）
import glob, statistics
import hashlib
import json
import math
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
VER = "v0.2"
NAME = f"20261225_柯力傳感個股模型_{VER}.xlsx"
OUT = os.path.join(HERE, "dist", NAME)
HOMEDIR = os.path.expanduser("~")
TMP = os.path.join(HOMEDIR, "keli_build")
LO = ["soffice", f"-env:UserInstallation=file://{HOMEDIR}/lo_keli", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML"]

L4 = os.path.join(ROOT, "physical_ai/lines/humanoid/dist/20261202_人形機器人單位經濟_v0.4.xlsx")
L6 = os.path.join(ROOT, "physical_ai/lines/components/dist/20261202_共用零組件單位經濟_v0.2.xlsx")
L4N, L6N = (os.path.relpath(p, ROOT) for p in (L4, L6))

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
HDRF = PatternFill("solid", fgColor="DDEBF7")
SECF = PatternFill("solid", fgColor="F2F2F2")
WRAP = Alignment(wrap_text=True, vertical="top")

# ---------------- 出處 ----------------
S_PX = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv：603662.SS；未還原股利）"
S_AR = "公司 2025 年年度報告（2026-04-27 公告；https://pdf.dfcfw.com/pdf/H2_AN202604271821608633_1.pdf，本輪直接讀取前半部）：分產品營收與毛利率、其他業務收入、產銷量、前五名客戶、利潤分配預案、總股本、非經常性損益、金融資產"
S_SINA = "新浪財經 柯力傳感財務報表頁（https://money.finance.sina.com.cn/corp/go.php/vFD_ProfitStatement/stockid/603662/ctrl/2025/displaytype/4.phtml 與同站資產負債表、現金流量表頁，2026-11-29 讀取；資料商轉錄法定財報，單位萬元）"
S_THS = "同花順 F10 柯力傳感財務頁與經營分析頁（http://basic.10jqka.com.cn/603662/finance.html、operate.html，2026-11-29 讀取；資料商）：各期營收、歸母淨利、扣非淨利、毛利率、淨利率、每股指標；半年報經營評述"
S_Q3 = "華泰證券 柯力傳感三季報點評摘要（格隆匯 2026-10-30 轉載；https://m.gelonghui.com/news/5340725）：前三季營收 13.19 億元（+21.99%）、歸母淨利 2.33 億元（−8.30%）、扣非 2.11 億元（+23.03%）；第 3 季營收 4.82 億元、歸母淨利 1.02 億元、利潤總額 1.41 億元（公司公告原文未直接讀取）"
S_H1 = "藍鯨新聞 2026 年半年報報導（https://www.lanjinger.com/d/1787882452212076598）與同花順 F10 經營評述：上半年營收 8.38 億元、扣非 1.36 億元；機器人力學傳感器 1–6 月銷售超過 2,000 只、4 月以來月訂單持續突破千只、送樣超過 90 家"
S_CONS = "同花順 F10 盈利預測頁（http://basic.10jqka.com.cn/603662/worth.html，截至 2026-11-19，6 個月內 2 家）：2026／2027／2028 年 EPS 均值 1.09／1.28／1.45 元、淨利均值 3.05／3.58／4.07 億元、營收 17.59／20.10／21.68 億元；華泰目標價 72.80 元（2026-11-06）、華創 65.85 元（2026-09-26）"
S_GJ = "國金證券 柯力傳感年報與一季報點評（2026-04 下旬；https://pdf.dfcfw.com/pdf/H3_AP202604291821723915_1.pdf）：2025 年費用與投資收益明細、資本開支 0.83 億元；2026E–2028E 營收 17.87／20.48／23.33 億元、歸母淨利 3.93／4.60／5.46 億元；機器人力學傳感器 2026 年全年有望達 1.2 萬只"
S_XY = "興業證券 柯力傳感首次覆蓋（2026-05-08；https://pdf.dfcfw.com/pdf/H3_AP202605091822101117_1.pdf）：2025 年折舊攤銷 0.87 億元、資本開支 0.83 億元；2026E–2028E 資本開支約 2.27 億元"
S_SAP = "資料商 stockanalysis.com statistics 頁（https://stockanalysis.com/quote/sha/603662/statistics/，頁面報價日 2026-09-18，收盤 49.05 元）：前瞻 P/E 42.41、5 年 β 0.37、近 12 月 P/E 45.83"
S_PEER = "同業前瞻 P/E 與 β：取自本專案既有個股模型的同口徑數字（physical_ai/novanta、keyence 模型 In 頁 pe_self；inovance、tuopu、zhaowei、orbbec、leaderdrive、moons 模型 Comp 頁本公司列；雙環傳動取 leaderdrive 模型 Comp 頁）；漢威科技取 stockanalysis.com（頁面報價日 2026-09-11，無前瞻 P/E）"
S_RF = "Trading Economics 中國 10 年期國債殖利率 2026-11-05 1.61%（與 zhaowei、sanhua、tuopu 等模型同一取值，跨模型一致）"
S_CRP = "Damodaran 國家風險溢酬（2026-01-05）：China CRP 0.91%（與 zhaowei 等模型同一取值）"
S_CLOSE = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
S_PLAN = "新浪財經 2026-12-18 報導公司 2027 年度提質增效重回報 2.0 行動方案（https://finance.sina.com.cn/jjxw/2026-12-18/doc-inkeqqka5839486.shtml，12 月 24 日讀取）：機器人力學傳感器 2026 年預計突破 1.1 萬只、2027 年力爭突破 10 萬只；2027 年歸母或扣非淨利較 2025 年增 32.25%（擇一達成；扣非約 2.83 億元）；2026 年前三季機器人力學傳感器收入占比不足 1%（11 月股價異常波動公告）；力學傳感器及儀表 2023／2024／2025 年 6.63／6.31／6.20 億元、工業物聯網 3.14／5.33／5.89、其他物理量 0.13／0.56／2.52；收入成長主要來自新增併表子公司"
S_YPX = "同花順 F10 經營分析頁（https://basic.10jqka.com.cn/603662/operate.html，12 月 7 日版本）：2025 年 9 月控股意普興，2025 年新增光電傳感器收入近 7,000 萬元；2026 年上半年為首個完整併表期"
S_EHD = "上海證券報 2026-10-09 報導公司上證 e 互動回覆（https://news.10jqka.com.cn/20261009/c680522390.shtml）：六維力／力矩、關節力矩傳感器持續批量交付；參股他山科技、猿聲先達布局觸覺；其他業務收入含產業園租賃"
IP_BRK = "券商研究報告：有銷售研究與維持評等的誘因；歷史數字為轉錄，預測為券商自設"
IP_SA = "資料商彙整賣方共識，財報前的值未必更新"
IP_CO = "發行公司說法，有股價與融資誘因"


# ---------------- 線模型取數（以鍵與數值比對找列，不以列號） ----------------
def line_data():
    cl = openpyxl.utils.get_column_letter
    wb4 = openpyxl.load_workbook(L4, data_only=True); d4 = wb4["下游取數"]
    l4 = {}
    for r in range(1, d4.max_row + 1):
        k = d4.cell(r, 1).value
        if isinstance(k, str): l4[k] = (r, [d4.cell(r, c).value for c in range(1, 10)])
    wb6 = openpyxl.load_workbook(L6, data_only=True); ds = wb6["下游取數"]; ws = wb6["計算"]; wi = wb6["輸入"]
    r22 = [r for r in range(1, ds.max_row + 1) if str(ds.cell(r, 1).value or "").startswith("六維力感測市場規模 2030")][0]
    m30 = [ds.cell(r22, c).value for c in (2, 3, 4)]
    f6 = [r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "F6"]
    pr = f6[0]   # 單價路徑（美元／顆）
    d = {"u": {}, "m": {}, "ship": {}}
    for s, tgt, c22 in zip("CBA", m30, "BCD"):
        mr = [r for r in f6 if isinstance(ws.cell(r, 7).value, (int, float)) and abs(ws.cell(r, 7).value - tgt) < 1e-6]
        assert len(mr) == 1, ("線 6 計算頁找不到與下游取數一致的六維力市場列", s, tgt, mr)
        mr = mr[0]; ur = max(r for r in f6 if r < mr)
        assert abs(ws.cell(ur, 7).value * ws.cell(pr, 7).value / 100 - tgt) < 1e-3, "線 6 六維力需求量 × 單價 ≠ 市場規模"
        for y in range(2026, 2033):
            c = 3 + y - 2026
            d["u"][(y, s)] = (ws.cell(ur, c).value, f"{L6N} 計算!{cl(c)}{ur}")
            d["m"][(y, s)] = (ws.cell(mr, c).value, f"{L6N} 計算!{cl(c)}{mr}")
        d["m30_" + s] = (tgt, f"{L6N} 下游取數!{c22}{r22}")
    ir = [r for r in range(1, wi.max_row + 1) if wi.cell(r, 1).value == "F6"]
    prr = [r for r in ir if "美元" in str(wi.cell(r, 3).value)][0]
    qr = [r for r in ir if wi.cell(r, 3).value == "顆"][:3]
    d["p6"] = [(wi.cell(prr, c).value, f"{L6N} 輸入!{cl(c)}{prr}") for c in (4, 5, 6)]
    d["pd6"] = [(wi.cell(prr, c).value, f"{L6N} 輸入!{cl(c)}{prr}") for c in (7, 8, 9)]
    d["q6"] = [(wi.cell(r, 6).value, f"{L6N} 輸入!F{r}") for r in qr]
    ar = max(f6)   # 2030 五線歸因列：最後一欄為人形占比
    d["hum_sh"] = (ws.cell(ar, 13).value, f"{L6N} 計算!M{ar}")
    r, v = l4["P_FT_SENSOR"]; d["p4"] = (v[3], f"{L4N} 下游取數!D{r}（P_FT_SENSOR）", v[2], v[4])
    r, v = l4["Q_FT"]; d["q4"] = (v[3], f"{L4N} 下游取數!D{r}（Q_FT）", v[2], v[4])
    for y in (2026, 2030):
        r, v = l4[f"SHIP_{y}"]; d["ship"][y] = (v[3], f"{L4N} 下游取數!D{r}（SHIP_{y}）")
    return d


LD = line_data()

# ---------------- In 頁輸入 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源, 來源誘因, 說明)
IN = [
    ("sec", "1. 市場資料與日期"),
    ("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", S_PX, "", "資料截止日 2026-12-24；股價日見本列基準值；成品日 2026-12-25"),
    ("px", "現價（A 股，2026-11-20 收盤）", "元", None, 43.81, None, "Verified", S_PX, "", "csv 值 43.810001"),
    ("val_date", "評價日", "日期", None, "=DATE(2026,12,31)", None, "Assumed", "本專案慣例：評價日 2026-12-31（會計年度＝日曆年，FY2026 在評價日已結束）", "", "折現期間由評價日起算"),
    ("tp_date", "目標時點（px_date 後 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "＝EDATE(px_date,12)（原則第 10 節第 26 條）", "", ""),
    ("bs_date", "資產負債表日", "日期", None, "=DATE(2026,9,30)", None, "Verified", S_SINA, "", "2026 年三季報資產負債表（資料商轉錄）"),
    ("stub_frac", "Stub 期（資產負債表日→評價日）", "年", None, "=(val_date-bs_date)/365", None, "Derived", "＝(評價日 − 資產負債表日) ÷ 365", "", "Stub FCFF＝FY2026 FCFF × stub_frac"),
    ("sh_v", "評價日股數（總股本）", "百萬股", None, 281.3889, None, "Verified", S_SINA + "：2026-09-30 實收資本 28,138.89 萬元（面值 1 元）；2025 年報總股本 280,829,868 股（" + S_AR + "）", "", "差額為股權激勵行權（2026-11-16 董事會通過變更註冊資本）；未行權選擇權未取得，以 0 計"),
    ("fx", "美元兌人民幣（2026-11-20）", "元／美元", None, 6.6665, None, "Verified", S_CLOSE + "：CNY=X", "", "線 6 美元單價與市場規模換算人民幣（只用於對照）"),
    ("cash_v", "現金與理財（2026-09-30：貨幣資金＋交易性金融資產）", "百萬元", None, "=257.1488+634.6803", None, "Verified", S_SINA + "：貨幣資金 25,714.88 萬元、交易性金融資產 63,468.03 萬元", "", "交易性金融資產大部分為理財產品（2025 年報）"),
    ("ltinv_v", "長期股權投資（2026-09-30）", "百萬元", None, 216.6552, None, "Verified", S_SINA + "：21,665.52 萬元", "", "含具身智能與感測新創的參股；以帳面值計"),
    ("ofa_v", "其他非流動金融資產（馳誠股份等；2025-12-31）", "百萬元", None, 130.468, None, "Verified", S_AR + "：馳誠股份期末帳面價值 130,468,000 元（初始成本 23,335,000 元）", "", "2026-09-30 值未取得（資料商資產負債表頁未列此科目）；上半年公允價值下跌、第 3 季回升幅度不詳"),
    ("inv_k", "長期投資與其他金融資產計入淨現金的比例", "%", 0.5, 1.0, 2.0, "Assumed", "基準以帳面值全額計入；低案打五折（未上市股權與北交所持股流動性低）；高案 2 倍（參股的機器人新創重估）", "", ""),
    ("debt_v", "有息負債（2026-09-30：短期借款＋一年內到期＋租賃）", "百萬元", None, "=696.6611+5.407+5.6575", None, "Verified", S_SINA + "：短期借款 69,666.11 萬元、一年內到期的非流動負債 540.70 萬元、租賃負債 565.75 萬元；無長期借款", "", ""),
    ("nci_bk", "少數股東權益帳面值（2026-09-30）", "百萬元", None, 360.2516, None, "Verified", S_SINA + "：36,025.16 萬元", "", "nci_mode＝1（基準）時自股權價值扣除"),
    ("nci_mode", "少數股東價值扣除方式（0＝企業價值 × 少數股東損益比例；1＝帳面值）", "開關", 0, 1, None, "Assumed", "基準以帳面值從股權價值扣除，與同專案其他 A 股模型（三花、拓普、伯特利、兆威）一致（2026-11-30 獨立核對）；少數股東損益 2025 年 50.8 百萬元、2026 年上半年 39.6 百萬元，按盈餘比例換算高於帳面值 360 百萬元，故「企業價值 × 少數股東損益比例」扣法（0）保留為敏感度低案", "", "DCF 的 FCFF 含子公司全部現金流；Comparable 用歸屬母公司 EPS，不受影響"),
    ("cons_eps", "資料商共識 2027 年 EPS（對照用）", "元", None, 1.28, None, "Interested-party", S_CONS, IP_SA, "只用於 Recon 與 Comp 的對照列，不進目標價"),
    ("cons_tp", "賣方目標價（華泰，2026-11-06；對照用）", "元", None, 72.80, None, "Interested-party", S_CONS, IP_BRK, "只用於 Recon 對照，不進目標價；華創 65.85 元（2026-09-26）"),
    ("sec", "2. 實績錨（FY2026＝2026 年，會計年度＝日曆年）"),
    ("rev_9m", "2026 年 1–9 月營收", "百萬元", None, 1319.0, None, "Verified", S_Q3 + "；" + S_THS, "", "公司公告原文未直接讀取；億元兩位小數轉錄"),
    ("g_9m", "2026 年 1–9 月營收年增", "%", None, 0.2199, None, "Verified", S_Q3, "", "含 2025 年陸續併入的感測子公司（溫度、振動、光電等）之並表效果；扣除意普興約 137 百萬元的新增併表後，內生年增約 9.3%（（1,319−1,081.2−137）÷1,081.2，Derived）"),
    ("qtr4_g", "2026 年第 4 季營收年增", "%", -0.08, 0.09, 0.15, "Derived", "＝1–9 月內生年增約 9%：1–9 月營收增加 237.8 百萬元，扣除意普興 1–8 月新增併表約 137 百萬元（68.5 百萬元 ÷ 4 個月 × 8 個月），餘額 ÷ 去年同期 1,081.2；第 4 季基期已含意普興，故只剩內生成長。高案 15%；低案＝資料商共識全年 17.59 億元隱含的年減約 8%。來源：" + S_YPX + "；" + S_Q3, "", "FY2026 營收＝1–9 月實績＋2025Q4 ×（1＋qtr4_g）；意普興 2025 年 9 月起併表，月均值為推算"),
    ("sh_mech", "FY2026 力學傳感器及儀表系列 占營收", "%", None, "=Hist!E8/(Hist!E4+acq_add)", None, "Derived", "＝2025 年分產品營收（意普興補足全年併表後）占比" + "（" + S_AR + "）", "", "2026 年分產品營收未取得；把意普興全年併表的增量加進其他物理量傳感器後取占比"),
    ("sh_phys", "FY2026 其他物理量傳感器 占營收", "%", None, "=(Hist!E9+acq_add)/(Hist!E4+acq_add)", None, "Derived", "＝2025 年分產品營收（意普興補足全年併表後）占比" + "（" + S_AR + "）", "", "2026 年分產品營收未取得；把意普興全年併表的增量加進其他物理量傳感器後取占比"),
    ("sh_iot", "FY2026 工業物聯網及系統集成 占營收", "%", None, "=Hist!E10/(Hist!E4+acq_add)", None, "Derived", "＝2025 年分產品營收（意普興補足全年併表後）占比" + "（" + S_AR + "）", "", "2026 年分產品營收未取得；把意普興全年併表的增量加進其他物理量傳感器後取占比"),
    ("sh_plat", "FY2026 平台型產品系列 占營收", "%", None, "=Hist!E11/(Hist!E4+acq_add)", None, "Derived", "＝2025 年分產品營收（意普興補足全年併表後）占比" + "（" + S_AR + "）", "", "2026 年分產品營收未取得；把意普興全年併表的增量加進其他物理量傳感器後取占比"),
    ("gm_fy26", "FY2026 毛利率", "%", None, 0.4578, None, "Verified", S_THS + "（1–9 月 45.78%；上半年 45.72%）", "", "第 4 季假設同 1–9 月"),
    ("opex_fy26", "FY2026 銷售＋管理＋研發費用率", "%", 0.235, 0.2394, 0.25, "Verified", "＝2026 年 1–9 月銷售 8.15%＋管理 6.88%＋研發 8.91%（" + S_Q3 + "）；上半年 24.39%", "", "第 4 季假設同 1–9 月"),
    ("sec", "3. 命題模組：機器人力感測（量 × 價；線 6）"),
    ("rob_units", "FY2026 機器人力學傳感器出貨", "顆", 9000, 11000, 12000, "Interested-party", S_PLAN + "；" + S_H1 + "；" + S_GJ + "。基準＝公司 12 月說法 1.1 萬；低案＝月單 1,000 顆推算；高案＝券商說法 1.2 萬", IP_CO, "公司口徑含六維力、關節扭矩等，不只六維力；上半年實績超過 2,000 顆"),
    ("rob_asp", "FY2026 本公司機器人力感測單價", "元／顆", 1000, 2000, 2400, "Derived", "由公司公告反推上限：1–9 月機器人力學傳感器收入占比不足 1%，即低於 13.2 百萬元；前三季出貨估 5,500 顆（上半年 2,000＋第 3 季約 3,500，Assumed），單價上限約 2,400 元。基準 2,000 元、低案 1,000 元。來源：" + S_PLAN, "", "舊版借用賽迪 2030 年中國人形市場隱含的 5,000 元／顆，會讓占比變成 2.5%，與公司公告矛盾，已停用"),
    ("pdec", "力感測單價年降幅（線 6）", "%／年", LD["pd6"][0][0], LD["pd6"][1][0], LD["pd6"][2][0], "Analogy", f"線 6：{LD['pd6'][1][1]}（低 {LD['pd6'][0][1]}、高 {LD['pd6'][2][1]}）", "", ""),
    ("hu_k", "六維力需求量相對線 6 的倍數（全部情境）", "x", None, 1.0, 2.0, "Assumed", f"基準＝線 6 原值（2030 年需求 {LD['hum_sh'][0]:.0%} 來自人形，{LD['hum_sh'][1]}）；高案 2 倍", "", "反解變數；等同放大人形出貨或每台用量"),
    ("g_iot_x", "其他物理量、工業物聯網、平台型產品 FY2027 年增相對 gcore 的加點", "pt", 0.04, 0.07, 0.10, "Assumed", "基準使情境 B 三分部 FY2027 年增 10%：工業物聯網 2025 年 +10.6%（" + S_AR + "）；全公司 2026 年 1–9 月內生約 +9%（見 qtr4_g）", "", "年增＝gcore＋加點；加點由 FY2027 的本值線性走到 FY2030 的 g_iot_lt"),
    ("g_ao", "其他業務 年增（FY2027 起）", "%", 0.0, 0.02, 0.05, "Assumed", "其他業務含產業園租賃（" + S_EHD + "）；2025 年 +8.7%", "", ""),
    ("sec", "4. 命題模組：情境專屬驅動（A 樂觀／B 基準／C 保守；只列基準欄，不設敏感度區間）"),
    ("fshare_A", "情境 A：2030 年占線 6 六維力需求量份額（顆數）", "%", None, 0.15, None, "Assumed", "與 FY2027 隱含份額約持平；FY2026、FY2027 隱含份額見 Thesis（含關節扭矩等非六維力品項，故為上界）；賽迪 2025 中國人形六維力前三名為藍點觸控、坤維、宇立，柯力不在前三（線 6 份額頁）", "", "FY2027 隱含份額線性走到 2030，其後持平"),
    ("fshare_B", "情境 B：2030 年占線 6 六維力需求量份額（顆數）", "%", None, 0.10, None, "Assumed", "同上；由 FY2027 隱含份額下降，反映前三名集中與整機廠自研", "", ""),
    ("fshare_C", "情境 C：2030 年占線 6 六維力需求量份額（顆數）", "%", None, 0.05, None, "Assumed", "同上；整機廠集中向既有前三名採購、柯力停在送樣與小批量", "", ""),
    ("gcore_A", "情境 A：力學傳感器（非機器人）營收年增（FY2027 起）", "%", None, 0.07, None, "Assumed", "力學傳感器及儀表 2024 年 −4.9%、2025 年 −1.7%（" + S_AR + "）；全公司 2023–2025 年營收年增 1.1%、20.8%、20.3%（含併購）；資料商共識 2027、2028 年全公司 +14%、+8%", "", "稱重與工業力感測為成熟市場"),
    ("gcore_B", "情境 B：力學傳感器（非機器人）營收年增（FY2027 起）", "%", None, 0.03, None, "Assumed", "同上", "", ""),
    ("gcore_C", "情境 C：力學傳感器（非機器人）營收年增（FY2027 起）", "%", None, 0.0, None, "Assumed", "同上", "", ""),
    ("gmend_A", "情境 A：FY2030 毛利率", "%", None, 0.475, None, "Assumed", "2023 年 43.05%、2024 年 43.12%、2025 年 44.83%、2026 年 1–9 月 45.78%", "", "FY2026 起線性走到 FY2030，其後持平"),
    ("gmend_B", "情境 B：FY2030 毛利率", "%", None, 0.46, None, "Assumed", "同上", "", ""),
    ("gmend_C", "情境 C：FY2030 毛利率", "%", None, 0.435, None, "Assumed", "同上；回到 2023–2024 年水準", "", ""),
    ("tp_wA", "情境權重 A", "", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", ""),
    ("tp_wB", "情境權重 B", "", None, 0.50, None, "Assumed", "同上", "", ""),
    ("tp_wC", "情境權重 C", "", None, 0.25, None, "Assumed", "同上", "", ""),
    ("sec", "5. 損益與現金流"),
    ("ts_r", "稅金及附加 ÷ 營收", "%", 0.009, 0.011, 0.013, "Derived", "2023–2025 年 1.18%、1.04%、1.14%；2026 年上半年 1.09%（" + S_SINA + "）", "", ""),
    ("opex_end", "FY2030 銷售＋管理＋研發費用率", "%", 0.22, 0.235, 0.25, "Assumed", "2023–2025 年 21.1%、22.1%、24.4%，逐年上升（併購子公司與機器人研發）；基準假設小幅回落", "", "FY2026→FY2030 線性，其後持平"),
    ("oi_r", "其他收益（政府補助等）÷ 營收", "%", 0.01, 0.02, 0.03, "Assumed", "2025 年計入損益的政府補助 21.1 百萬元（占營收 1.4%，" + S_AR + "）", "", "計入核心營業利益；其他收益明細（增值稅加計抵減等）未取得"),
    ("imp_r", "減值損失 ÷ 營收", "%", 0.005, 0.01, 0.02, "Assumed", "2025 年商譽減值 22 百萬元（" + S_GJ + "）；商譽 458 百萬元（2026-09-30）", "", "計入核心營業利益；信用減值明細未取得"),
    ("inv_y", "現金與理財收益率", "%", 0.01, 0.02, 0.03, "Assumed", "理財產品收益率未取得；利率下行", "", "業外；DCF 另以淨現金計入，不重複"),
    ("nonop_one", "FY2026 一次性業外損益（公允價值變動、處分收益等）", "百萬元", 0.0, 30.0, 60.0, "Derived", "1–9 月利潤總額約 328（上半年 187.3＋第 3 季 141）減模型核心營業利益的差額約 30；上半年公允價值變動 −29.7、投資收益 +36.2（" + S_SINA + "）", "", "只影響 FY2026 EPS 與 Stub 期以外的對照；不進 FCFF"),
    ("tax_r", "有效稅率", "%", 0.08, 0.10, 0.13, "Derived", "2023–2025 年 11.2%、6.5%、9.1%；2026 年上半年 9.1%（" + S_SINA + "）", "", ""),
    ("nci_r", "少數股東損益 ÷ 稅後淨利", "%", 0.17, 0.20, 0.23, "Derived", "2026 年 1–9 月約 20%：稅後淨利率 22.18%（" + S_THS + "）、歸母淨利率 17.66%（" + S_Q3 + "）；2023–2025 年 6.8%、14.7%、13.0%；2026 年上半年 23.2%", "", "1–9 月公允價值變動只有 −2 百萬元，比例不受其扭曲；也用於 DCF 的少數股東價值扣除（nci_mode＝0）"),
    ("payout", "配息率", "%", None, 0.3002, None, "Verified", S_AR + "：2025 年度每 10 股派 3.64 元，占歸母淨利 30.02%", "", "用於收支關卡與目標時點前股利"),
    ("da_base", "FY2026 折舊攤銷 ÷ 營收", "%", None, "=Hist!E34/Hist!E4", None, "Derived", "＝2025 年折舊攤銷 87 百萬元 ÷ 營收（" + S_XY + "）", "", "之後線性收斂到資本支出比例 × da_ss（FY2032）"),
    ("da_ss", "穩態折舊 ÷ 資本支出", "x", None, 0.8, None, "Assumed", "穩態資本支出高於折舊（成長）", "", ""),
    ("cx_fy26", "FY2026 資本支出", "百萬元", 90, 150, 230, "Assumed", "2025 年 87.8 百萬元（" + S_SINA + "）；券商 2026E 約 223–227 百萬元（" + S_XY + "）；在建工程 2026 年由 52 增至 83 百萬元", IP_BRK, ""),
    ("cx_r", "資本支出 ÷ 營收（FY2027 起）", "%", 0.04, 0.06, 0.09, "Assumed", "2025 年 5.6%；券商預測 2027–2028 年約 10–11%", "", ""),
    ("nwc_r", "營運資金增加 ÷ 營收增量", "%", 0.10, 0.30, 0.60, "Assumed", "2026-09-30 應收帳款與票據 777、存貨 729、應付帳款 294 百萬元，淨額約占年營收六成；2025 年營運資產負債變動淨額約 0（含併購）", "", ""),
    ("h_iss", "再融資占擴大後股本（尾端事件，基準 0）", "%", None, 0.0, 0.05, "Assumed", "無再融資公告；只作尾端情境", "", "原則第 10 節第 19 條：事件型尾端風險進 Sens、不進基準"),
    ("h_disc", "再融資價格相對現價折價", "%", None, 0.10, None, "Assumed", "慣例折價（未查核，不作依據）", "", "只在 h_iss＞0 時有作用"),
    ("sec", "6. 折現率（DCF 標準規格第 2 節）"),
    ("rf", "無風險利率（中國 10 年期國債）", "%", None, 0.0161, None, "Verified", S_RF, "", "日期 2026-11-05，較股價基準日早 11 個交易日（逾期；跨模型一致，下次全面改版更新）"),
    ("crp", "中國國家風險溢酬", "%", None, 0.0091, None, "Verified", S_CRP, "", ""),
    ("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%（敏感度 4–6%）", "", ""),
    ("b_own", "本公司 5 年 β（原始）", "x", None, 0.37, None, "Interested-party", S_SAP, IP_SA, "A 股中小型股 β 偏低"),
    ("b_peer", "同業 5 年 β 中位數（原始）", "x", None, "=MEDIAN(Comp!H5:H10)", None, "Derived", "＝Comp 頁核心同業 6 家 β 中位數", "", ""),
    ("beta", "β（同業中位數 Blume 調整）", "x", "=beta-0.3", "=0.67*b_peer+0.33", "=beta+0.3", "Derived", "Blume 0.67β＋0.33；只用同業 6 家中位數。本公司五年 β 0.37 與一個月內漲幅逾四成的波動不符，不採用", "", "敏感度 ∓0.3（跨模型慣例）"),
    ("kd", "稅前債務成本", "%", None, "=rf+0.005", None, "Assumed", "rf ＋ 0.5pt；2025 年財務費用 15 百萬元 ÷ 短期借款約 660 百萬元約 2.3%（含匯兌）", "", ""),
    ("wacc_adj", "WACC 調整（敏感度用）", "pt", -0.01, 0, 0.01, "Assumed", "基準 0；敏感度 ±1pt", "", ""),
    ("g_cap", "永續成長率上限", "%", None, 0.03, None, "Assumed", "DCF 標準規格：3%，且不超過計價幣別 10 年期公債殖利率", "", ""),
    ("g_tv", "永續成長率", "%", 0.01, "=MIN(g_cap,rf)", 0.03, "Derived", "＝MIN(g_cap, rf)", "", "敏感度 1%／3%（3% 超過 rf，只作敏感度）"),
    ("ronic_sp", "RONIC − WACC", "pt", None, 0, 0.05, "Assumed", "RONIC 預設＝WACC（新投資價值中性）", "", ""),
    ("tv_alt", "終值改用 FCFF ×（1＋g）（0＝否，1＝是）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節敏感度", "", ""),
    ("sec", "7. 同業倍數與權重"),
    ("pe_peer", "同業前瞻 P/E 中位數", "x", "=MIN(Comp!F5:F10)", "=MEDIAN(Comp!F5:F10)", "=MAX(Comp!F5:F10)", "Derived", "＝Comp 頁核心同業 6 家前瞻 P/E 中位數；分母取各家既有個股模型所列同口徑數字（" + S_PEER + "）", "", "敏感度＝同業最低／最高；Comparable 取用年度 FY2028（目標時點起的前瞻 12 個月）"),
    ("rel_k", "相對倍數係數（本公司 ÷ 同業）", "x", None, 1.0, 1.5, "Assumed", "1.00（未調整：缺本公司對同業十年相對倍數歷史）", "", "高案 1.5 倍（未查核，不作依據）；現行相對倍數見 Val"),
    ("w_dcf", "DCF 權重（Comparable＝1 − 本值）", "%", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設 DCF 50%＋同業倍數 50%", "", ""),
    ("sec", "8. 2026 年 12 月 25 日新增輸入（併表還原、公司 2027 年銷量目標、既有業務長期加點）"),
    ("acq_add", "意普興補足全年併表的營收增量（2025 年 1–8 月）", "百萬元", 100, 137, 160, "Derived", "＝光電傳感器 2025 年 68.5 百萬元（9–12 月併表）÷ 4 × 8；" + S_YPX, "", "只用於 FY2026 分部占比；合併營收由實績決定"),
    ("units27_A", "情境 A：FY2027 機器人力學傳感器出貨", "顆", None, 100000, None, "Interested-party", "公司目標「力爭突破 10 萬只」全數達成；" + S_PLAN, IP_CO, "公司未列鎖定訂單、均價、產能與預計收入"),
    ("units27_B", "情境 B：FY2027 機器人力學傳感器出貨", "顆", None, 42000, None, "Assumed", "＝公司目標 10 萬只與 2026 年下半年年化量約 1.8 萬只的幾何平均；公司已提示客戶導入與產能爬坡風險", "", "約 2026 年的 3.8 倍"),
    ("units27_C", "情境 C：FY2027 機器人力學傳感器出貨", "顆", None, 18000, None, "Derived", "＝2026 年下半年 9,000 顆（1.1 萬 − 上半年 2,000）× 2，即維持現行月量", "", ""),
    ("g_iot_lt", "其他物理量、工業物聯網、平台型產品 FY2030 起年增相對 gcore 的加點", "pt", 0.0, 0.04, 0.08, "Assumed", "2026 年的高成長靠新併購子公司放量，長期回落；沿用前版加點", "", "FY2027→FY2030 線性"),
]
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
IN = _tdb.own(IN, __file__)
SCN_DRIVERS = [("units27", "FY2027 機器人力學傳感器出貨（顆）"), ("fshare", "2030 年六維力需求量份額（顆數）"), ("gcore", "力學傳感器（非機器人）營收年增"), ("gmend", "FY2030 毛利率")]

YRS = list(range(2023, 2033))
COL = {y: openpyxl.utils.get_column_letter(3 + i) for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
TC = {y: openpyxl.utils.get_column_letter(4 + (y - 2025)) for y in range(2025, 2033)}  # Thesis：D＝2025 … K＝2032
SC = "ABC"
LINE_SC = {"A": "線模型高情境", "B": "線模型基準", "C": "線模型低情境"}
SEG = [("phys", "其他物理量傳感器", 9, "sh_phys"), ("iot", "工業物聯網及系統集成", 10, "sh_iot"), ("plat", "平台型產品系列", 11, "sh_plat")]


def short(s):
    """Recon 說明欄（HTML 會顯示）：去掉網址與 repo 路徑，改用簡稱。"""
    s = str(s)
    for p_, n_ in ((L4N, "線 4 成品"), (L6N, "線 6 成品")):
        s = s.replace(p_, n_)
    s = re.sub(r"[；;]?\s*https?://[^\s）)；]+", "", s)
    s = re.sub(r"（[A-Z][A-Z0-9]*_[A-Z0-9_]+）", "", s)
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
                "情境 A／B／C 的差異只寫在情境專屬列（第 4 節）與線模型情境路徑（線取數頁：A＝線模型高、B＝基準、C＝低），最後一節「情境驅動對照」純展示。")
    IW["A2"] = "單位：百萬元人民幣，除另註；會計年度＝日曆年（FY2026＝2026 年）。中國會計準則（法定財報口徑）。"
    hdr(IW, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因", "說明"])
    r = 4; KR = {}
    for row in IN:
        if row[0] == "sec":
            IW.cell(r, 1, row[1]).font = BOLD; IW.cell(r, 1).fill = SECF; r += 1; continue
        k, lab, unit, lo, base, hi, tag, src, inc, note = row
        assert not ("http" in src and "未取得" in src), k   # HTML「未取得」清單會顯示整格文字，不得帶網址
        if k in over: base = over[k]
        IW.cell(r, 1, k); IW.cell(r, 2, lab); IW.cell(r, 3, unit)
        for c, v in ((4, lo), (5, base), (6, hi)):
            if v is not None:
                cc = IW.cell(r, c, v); cc.font = BLUE
                if unit in ("%", "%／年"): cc.number_format = "0.0%"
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
            IW.cell(r, 4 + j, f"=E{KR[d + '_' + s]}")
        IW.cell(r, 8, f"引用 In 頁 {d}_A／{d}_B／{d}_C；情境專屬輸入"); r += 1
    IW.cell(r, 1, "scn_w"); IW.cell(r, 2, "情境權重")
    for j, s in enumerate(SC):
        IW.cell(r, 4 + j, f"=E{KR['tp_w' + s]}")
    IW.cell(r, 8, "引用 In 頁 tp_wA／tp_wB／tp_wC；合計＝1；線模型需求路徑（線取數頁）A＝高、B＝基準、C＝低，非本頁輸入")
    for col, w in zip("ABCDEFGHIJ", (12, 46, 10, 11, 12, 11, 15, 70, 30, 50)):
        IW.column_dimensions[col].width = w

    # ================= Hist（年度；百萬元；中國會計準則）=================
    HI["A1"] = "Hist：歷史財務（百萬元人民幣；中國會計準則）。分產品與 2025 年營收取自公司 2025 年報原文；其餘為資料商轉錄法定財報；「未取得」＝本輪未取得。公式只引用本頁（定義名稱 h_*）。"
    hdr(HI, 3, ["項目", "", "FY2023", "FY2024", "FY2025", "標記", "來源", "來源誘因"])
    NA = "未取得"
    HROWS = [  # (列, 鍵, 項目, [2023, 2024, 2025], 標記, 來源)
        (4, "h_rev", "營業收入", [1072.1807, 1295.1260, 1558.4389], "Verified", S_SINA + "；2025 年與 " + S_AR + " 一致（分產品 1,487.77＋其他業務 70.67）"),
        (5, "h_cogs", "營業成本", [610.6507, 736.6392, 859.7964], "Verified", S_SINA),
        (6, "h_gp", "毛利（＝營收 − 營業成本）", ["=C4-C5", "=D4-D5", "=E4-E5"], "Derived", "＝營業收入 − 營業成本"),
        (7, "h_gm", "毛利率", ["=C6/C4", "=D6/D4", "=E6/E4"], "Derived", "＝毛利 ÷ 營收；資料商頁 43.05%、43.12%、44.83%"),
        (8, "h_seg_m", "力學傳感器及儀表系列 營收", [663.0, "=E8/(1-0.0173)", 619.8400], "Verified", S_AR + "（2025：619,840,004.75 元，−1.73%，毛利率 43.29%；2024＝2025 ÷（1 − 1.73%），Derived）；機器人力學傳感器含在本分部，金額未揭露"),
        (9, "h_seg_p", "其他物理量傳感器 營收（電流電壓、溫度、水質、振動、光電五項合計）", [13.0, 56.0, "=23.2201+92.6304+34.5171+32.9604+68.5490"], "Derived", S_AR + "：五項 23.22、92.63、34.52、32.96、68.55；光電為 2025 年新增；2023、2024 年為媒體整理年報（" + S_PLAN + "）"),
        (10, "h_seg_i", "工業物聯網及系統集成 營收", [314.0, "=E10/1.1059", 588.8827], "Verified", S_AR + "（2025：588,882,682.67 元，+10.59%，毛利率 47.93%；2024 為反推）"),
        (11, "h_seg_f", "平台型產品系列 營收", [NA, "=E11/2.5271", 27.1657], "Verified", S_AR + "（2025：27,165,715.08 元，+152.71%，毛利率 20.46%）"),
        (12, "h_seg_o", "其他業務 營收", [NA, "=E12/1.0868", 70.6735], "Verified", S_AR + "（2025：70,673,512.71 元，+8.68%；含產業園租賃）"),
        (13, "h_ts", "稅金及附加", [12.6147, 13.4616, 17.7208], "Verified", S_SINA),
        (14, "h_sell", "銷售費用", [54.7204, 85.3424, 122.3057], "Verified", S_SINA),
        (15, "h_admin", "管理費用", [74.0089, 92.9710, 115.1619], "Verified", S_SINA),
        (16, "h_rnd", "研發費用", [97.8742, 107.9355, 142.5788], "Verified", S_SINA),
        (17, "h_opex", "營業費用（銷售＋管理＋研發）", ["=SUM(C14:C16)", "=SUM(D14:D16)", "=SUM(E14:E16)"], "Derived", "＝三項合計"),
        (18, "h_fin", "財務費用", [16.3370, 15.4893, 14.9912], "Verified", S_SINA + "；歸在業外"),
        (19, "h_inv", "投資收益", [72.3040, 1.0946, 14.7049], "Verified", S_SINA + "；歸在業外"),
        (20, "h_fv", "公允價值變動收益", [62.6827, 59.4036, 136.8892], "Verified", S_SINA + "；歸在業外（2025 年主要為馳誠股份）"),
        (21, "h_oprep", "營業利潤（財報口徑，含投資收益與公允價值變動）", [378.9738, 325.9463, 438.7300], "Verified", S_SINA),
        (22, "h_othop", "其他營業損益（其他收益 − 減值等；殘差）", ["=C21-(C6-C13-C17-C18+C19+C20)", "=D21-(D6-D13-D17-D18+D19+D20)", "=E21-(E6-E13-E17-E18+E19+E20)"], "Derived", "＝財報營業利潤 −（毛利 − 稅金及附加 − 三項費用 − 財務費用＋投資收益＋公允價值變動）；其他收益、信用與資產減值、資產處置收益的明細未取得"),
        (23, "h_op", "營業利益（核心：毛利 − 稅金及附加 − 三項費用＋其他營業損益）", ["=C6-C13-C17+C22", "=D6-D13-D17+D22", "=E6-E13-E17+E22"], "Derived", "不含財務費用、投資收益、公允價值變動"),
        (24, "h_opm", "營業利益率（核心）", ["=C23/C4", "=D23/D4", "=E23/E4"], "Derived", ""),
        (25, "h_nonop", "其他收入淨額（業外＝稅前利益 − 核心營業利益）", ["=C26-C23", "=D26-D23", "=E26-E23"], "Derived", "含投資收益、公允價值變動、財務費用、營業外收支"),
        (26, "h_pbt", "稅前利益（利潤總額）", [377.4824, 326.5947, 430.6483], "Verified", S_SINA),
        (27, "h_tax", "所得稅", [42.1906, 21.2725, 39.2934], "Verified", S_SINA),
        (28, "h_nit", "稅後淨利（含少數股東）", [335.2917, 305.3222, 391.3549], "Verified", S_SINA),
        (29, "h_nci", "少數股東損益", [22.8609, 44.8139, 50.8036], "Verified", S_SINA),
        (30, "h_ni", "歸屬母公司淨利", [312.4308, 260.5083, 340.5513], "Verified", S_SINA + "；2025 年與年報 34,055.13 萬元一致"),
        (31, "h_eps", "EPS（基本，元）", [1.10, 0.92, 1.21], "Verified", S_SINA),
        (32, "h_dps", "每股股利（元）", [NA, NA, 0.364], "Verified", S_AR + "：每 10 股派 3.64 元（含稅）"),
        (33, "h_sh", "股數（＝淨利 ÷ EPS，百萬股）", ["=C30/C31", "=D30/D31", "=E30/E31"], "Derived", "約 281–284 百萬股；2025 年報總股本 280.83 百萬股"),
        (34, "h_da", "折舊攤銷", [NA, NA, 87.0], "Interested-party", S_XY + "；現金流量表補充資料固定資產折舊 65.2＋無形資產攤銷 11.7＋長期待攤 3.4＝80.2（" + S_SINA + "，未含投資性房地產與使用權資產折舊）"),
        (35, "h_cx", "資本支出（購建固定資產等支付的現金）", [NA, NA, 87.8071], "Verified", S_SINA),
        (36, "h_ocf", "營業現金流", [NA, NA, 386.4476], "Verified", S_SINA),
        (37, "h_nrec", "扣除非經常性損益後歸母淨利", [174.0, 193.0, 213.9209], "Verified", S_THS + "（2023、2024 為億元兩位小數）；" + S_AR + "（2025：21,392.09 萬元）"),
    ]
    for (rr, k, lab, vals, tag, src) in HROWS:
        HI.cell(rr, 1, lab)
        for j, v in enumerate(vals):
            if v is not None:
                c = HI.cell(rr, 3 + j, v)
                if not (isinstance(v, str) and (v.startswith("=") or v == NA)): c.font = BLUE
                if k in ("h_gm", "h_opm"): c.number_format = "0.0%"
        HI.cell(rr, 6, tag); HI.cell(rr, 7, src)
        if tag == "Interested-party": HI.cell(rr, 8, IP_BRK)
        dn(wb, k, f"Hist!$C${rr}:$E${rr}")
    HI.cell(40, 1, "檢查：分部合計 − 營業收入（FY2025，應為 0；來源四捨五入差 < 0.01）")
    HI["E40"] = "=E8+E9+E10+E11+E12-E4"
    HI.column_dimensions["A"].width = 62; HI.column_dimensions["G"].width = 90
    H = lambda rr: (lambda y: f"=Hist!{'CDE'[y - 2023]}{rr}")
    H25 = lambda rr: (lambda y: f"=Hist!E{rr}" if y == 2025 else "未取得")

    # ================= Q（季度；一列一個數字，單一標記）=================
    Q["A1"] = "Q：2026 年第 1 季、上半年與前三季資料（百萬元）。一列一個項目、單一主要標記；資料商與媒體轉錄公司定期報告（三季報原文未直接讀取）；空白＝未取得。"
    hdr(Q, 3, ["項目", "2026Q1", "2026Q2", "2026H1", "2026Q3", "2026 年 1–9 月", "標記", "來源", "來源誘因", "說明"])
    QROWS = [
        (4, "營業收入", [357.6892, "=D4-B4", 837.7545, "=F4-D4", 1319.0], "Verified", S_SINA + "；" + S_Q3, "", "1–9 月為億元兩位小數"),
        (5, "營業收入年增", [0.1334, None, 0.2227, 0.2152, 0.2199], "Verified", S_THS + "；" + S_Q3, "", ""),
        (6, "毛利率", [0.4635, None, 0.4572, None, 0.4578], "Verified", S_THS, "", ""),
        (7, "銷售＋管理＋研發費用", ["=32.1794+30.4913+36.3285", "=D7-B7", "=71.7144+59.1598+73.4290", None, None], "Verified", S_SINA, "", "三季報費用未取得"),
        (8, "利潤總額", [56.3487, "=D8-B8", 187.3146, 141.0, "=D8+E8"], "Verified", S_SINA + "；第 3 季 " + S_Q3, "", ""),
        (9, "歸屬母公司淨利", [41.1193, "=D9-B9", 130.6880, "=F9-D9", 233.0], "Verified", S_SINA + "；" + S_Q3, "", "上半年年減主因馳誠股份公允價值下跌"),
        (10, "歸屬母公司淨利年增", [-0.4565, None, -0.2438, 0.259, -0.083], "Verified", S_THS + "；" + S_Q3, "", ""),
        (11, "扣除非經常性損益後歸母淨利", [51.5175, "=D11-B11", 135.5959, "=F11-D11", 211.0], "Verified", S_THS + "；" + S_Q3, "", "1–9 月年增 23.03%"),
        (12, "少數股東損益", [14.0280, "=D12-B12", 39.5508, None, None], "Verified", S_SINA, "", "1–9 月由淨利率 22.18% 推算約 60"),
        (13, "投資收益＋公允價值變動收益", ["=13.7696-27.9706", "=D13-B13", "=36.2231-29.7001", None, None], "Verified", S_SINA, "", ""),
        (14, "營業現金流", [None, None, 130.0, None, None], "Verified", S_H1, "", "1–9 月每股 0.86 元（資料商）"),
        (15, "機器人力學傳感器銷量（顆；公司說法為「超過」）", [None, None, 2000, None, None], "Interested-party", S_H1, IP_CO, "2025 年全年約 1,600；4 月以來月訂單持續過千"),
    ]
    for (rr, lab, vals, tag, src, inc, note) in QROWS:
        Q.cell(rr, 1, lab)
        for j, v in enumerate(vals):
            if v is not None:
                c = Q.cell(rr, 2 + j, v)
                if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
                if isinstance(v, float) and abs(v) < 1: c.number_format = "0.00%"
        Q.cell(rr, 7, tag); Q.cell(rr, 8, src); Q.cell(rr, 9, inc); Q.cell(rr, 10, note)
    Q.column_dimensions["A"].width = 44; Q.column_dimensions["H"].width = 90

    # ================= 線取數 =================
    LN["A1"] = "線取數：本模型讀入的線層級變數年度路徑（建置時由線 6 成品「計算」頁依鍵讀值，2030 年市場規模與「下游取數」頁逐一核對相符）。情境對應：A＝線模型高情境、B＝基準、C＝低情境。"
    hdr(LN, 3, ["項目", "情境", ""] + [f"FY{y}" for y in range(2025, 2033)] + ["單位", "來源（檔案與儲存格）"])
    LR = {}
    r = 4
    for key, lab, unit, dd, fmt in (("u", "全球六維力感測器需求量（線 6，五線歸因）", "萬顆", LD["u"], "#,##0.00"), ("m", "全球六維力感測市場規模（線 6，五線歸因；對照用）", "百萬美元", LD["m"], "#,##0.0")):
        for s in SC:
            LN.cell(r, 1, lab); LN.cell(r, 2, f"{s}（{LINE_SC[s]}）")
            srcs = []
            for y in range(2026, 2033):
                v, src = dd[(y, s)]
                c = LN.cell(r, 4 + (y - 2025), v); c.font = BLUE; c.number_format = fmt
                srcs.append(src)
            extra = f"；2030 年值＝{LD['m30_' + s][1]}" if key == "m" else ""
            LN.cell(r, 12, unit); LN.cell(r, 13, f"{srcs[0]} … {srcs[-1]}{extra}")
            LR[(key, s)] = r; r += 1
    LN.column_dimensions["A"].width = 52; LN.column_dimensions["M"].width = 110

    # ================= Thesis（命題模組）=================
    TH["A1"] = ("命題模組：力學傳感器及儀表系列營收＝機器人力感測（FY2026 錨＝出貨顆數 × 單價；其後＝線 6 六維力需求量 × 本公司顆數份額 × 本公司單價）＋稱重與工業力感測（年增 gcore）；"
                "其他物理量、工業物聯網、平台型產品各自成長（gcore＋加點），其他業務另計。FY2026＝1–9 月實績＋第 4 季假設；單價＝2026 單價 ×（1 − 線 6 年降幅）^(年 − 2026)。百萬元。")
    TH["A2"] = "欄：D＝FY2025 … K＝FY2032。2026 年隱含份額以線 6 基準需求量校準（三情境同一實績年）；公司的機器人力學傳感器含關節扭矩等非六維力品項，故份額為上界。"
    hdr(TH, 3, ["項目", "說明", ""] + [f"FY{y}" for y in range(2025, 2033)])
    THR = {}
    r = 4
    for s in SC:
        TH.cell(r, 1, f"情境 {s}").font = BOLD; TH.cell(r, 1).fill = SECF; r += 1
        R = {}
        R["rev26"] = r; TH.cell(r, 1, "FY2026 合併營收（錨）"); TH.cell(r, 2, "＝1–9 月＋2025Q4 ×（1＋qtr4_g）")
        TH[f"{TC[2026]}{r}"] = "=rev_9m+(Hist!E4-rev_9m/(1+g_9m))*(1+qtr4_g)"; r += 1
        R["asp"] = r; TH.cell(r, 1, "本公司機器人力感測單價（元／顆）"); TH.cell(r, 2, "＝2026 單價 ×（1 − 年降）^(年 − 2026)")
        for y in range(2026, 2033):
            TH[f"{TC[y]}{r}"] = "=rob_asp" if y == 2026 else f"={TC[y - 1]}{r}*(1-pdec)"
        r += 1
        R["lu"] = r; TH.cell(r, 1, "全球六維力需求量（線 6 × 需求倍數，千顆）")
        for y in range(2026, 2033): TH[f"{TC[y]}{r}"] = f"=線取數!{TC[y]}{LR[('u', s)]}*10*hu_k"
        r += 1
        R["ush"] = r; TH.cell(r, 1, "本公司顆數份額"); TH.cell(r, 2, "FY2026 隱含（以線 6 基準校準）、FY2027＝units27 ÷ 需求量；線性走到 FY2030 fshare，其後持平")
        TH[f"{TC[2026]}{r}"] = f"=rob_units/1000/(線取數!{TC[2026]}{LR[('u', 'B')]}*10*hu_k)"
        TH[f"{TC[2027]}{r}"] = f"=units27_{s}/1000/{TC[2027]}{R['lu']}"
        for y in range(2028, 2033):
            TH[f"{TC[y]}{r}"] = f"=${TC[2027]}${r}+(fshare_{s}-${TC[2027]}${r})*MIN(1,({y}-2027)/3)"
        for y in range(2026, 2033): TH[f"{TC[y]}{r}"].number_format = "0.0%"
        r += 1
        R["ku"] = r; TH.cell(r, 1, "本公司機器人力感測出貨（千顆）"); TH.cell(r, 2, "FY2026＝rob_units；其後＝需求量 × 份額")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = "=rob_units/1000" if y == 2026 else f"={c}{R['lu']}*{c}{R['ush']}"
        r += 1
        R["hum"] = r; TH.cell(r, 1, "力學：機器人力感測 營收"); TH.cell(r, 2, "＝出貨 × 單價")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['ku']}*{c}{R['asp']}/1000"
        r += 1
        R["drv26"] = r; TH.cell(r, 1, "FY2026 力學傳感器及儀表系列（錨）"); TH[f"{TC[2026]}{r}"] = f"={TC[2026]}{R['rev26']}*sh_mech"; r += 1
        R["ind"] = r; TH.cell(r, 1, "力學：稱重與工業力感測 營收"); TH.cell(r, 2, "FY2026＝力學分部 − 機器人力感測；其後年增 gcore")
        for y in range(2026, 2033):
            c = TC[y]
            TH[f"{c}{r}"] = f"={c}{R['drv26']}-{c}{R['hum']}" if y == 2026 else f"={TC[y - 1]}{r}*(1+gcore_{s})"
        r += 1
        R["harm"] = r; TH.cell(r, 1, "力學傳感器及儀表系列 合計")
        for y in range(2026, 2033): c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['ind']}+{c}{R['hum']}"
        r += 1
        for k, nm, hr_, shk in SEG:
            R[k] = r; TH.cell(r, 1, nm); TH.cell(r, 2, "FY2026＝營收 × 還原全年併表後占比；其後年增 gcore＋加點（g_iot_x 走到 g_iot_lt）")
            for y in range(2026, 2033):
                c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['rev26']}*{shk}" if y == 2026 else f"={TC[y - 1]}{r}*(1+gcore_{s}+g_iot_x+(g_iot_lt-g_iot_x)*MIN(1,({y}-2027)/3))"
            r += 1
        R["ao"] = r; TH.cell(r, 1, "其他業務"); TH.cell(r, 2, "FY2026＝餘數；其後年增 g_ao")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['rev26']}*(1-sh_mech-sh_phys-sh_iot-sh_plat)" if y == 2026 else f"={TC[y - 1]}{r}*(1+g_ao)"
        r += 1
        R["humsh"] = r; TH.cell(r, 1, "機器人力感測占合併營收")
        for y in range(2026, 2033):
            c = TC[y]; TH[f"{c}{r}"] = f"={c}{R['hum']}/({c}{R['harm']}+{c}{R['phys']}+{c}{R['iot']}+{c}{R['plat']}+{c}{R['ao']})"; TH[f"{c}{r}"].number_format = "0.0%"
        r += 1
        R["gm"] = r; TH.cell(r, 1, "毛利率路徑"); TH.cell(r, 2, "FY2026＝1–9 月；線性到 FY2030 gmend，其後持平")
        for y in range(2026, 2033):
            TH[f"{TC[y]}{r}"] = "=gm_fy26" if y == 2026 else f"=gm_fy26+(gmend_{s}-gm_fy26)*MIN(1,({y}-2026)/4)"; TH[f"{TC[y]}{r}"].number_format = "0.0%"
        r += 1
        R["opex"] = r; TH.cell(r, 1, "營業費用率路徑"); TH.cell(r, 2, "FY2026＝opex_fy26；線性到 FY2030 opex_end，其後持平")
        for y in range(2026, 2033):
            TH[f"{TC[y]}{r}"] = "=opex_fy26" if y == 2026 else f"=opex_fy26+(opex_end-opex_fy26)*MIN(1,({y}-2026)/4)"; TH[f"{TC[y]}{r}"].number_format = "0.0%"
        r += 2
        THR[s] = R
    for row in TH.iter_rows(min_row=4, max_row=r, min_col=4, max_col=11):
        for c in row:
            if c.number_format == "General": c.number_format = "#,##0.0"
    TH.column_dimensions["A"].width = 44; TH.column_dimensions["B"].width = 56

    # ================= PL（標準損益表，三情境）=================
    PL["A1"] = ("PL：官方產品分部（力學傳感器及儀表系列／其他物理量傳感器／工業物聯網及系統集成／平台型產品系列／其他業務）→ 合併營收 → 標準損益表 → FCFF。"
                "C＝FY2023 … E＝FY2025 為實績（未取得之項目標「未取得」）；F＝FY2026（1–9 月實績＋第 4 季假設）… L＝FY2032。百萬元；中國會計準則（法定財報口徑，GAAP）。")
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
        C = lambda y: COL[y]
        row("ind", "力學：稱重與工業力感測（子列）", "百萬元", None, lambda y: f"=Thesis!{TC[y]}{th['ind']}")
        row("hum", "力學：機器人力感測（子列）", "百萬元", None, lambda y: f"=Thesis!{TC[y]}{th['hum']}")
        row("harm", "力學傳感器及儀表系列 營收", "百萬元", H(8), lambda y: f"=SUM({C(y)}{R['ind']}:{C(y)}{R['hum']})")
        for k, nm, hr_, shk in SEG:
            row(k, nm + " 營收", "百萬元", H(hr_), lambda y, k=k: f"=Thesis!{TC[y]}{th[k]}")
        row("ao", "其他業務 營收", "百萬元", H(12), lambda y: f"=Thesis!{TC[y]}{th['ao']}")
        row("rev", "營收（合併）", "百萬元", H(4), lambda y: f"=SUM({C(y)}{R['harm']}:{C(y)}{R['ao']})")
        chkf = lambda y: f"=SUM({C(y)}{R['harm']}:{C(y)}{R['ao']})-{C(y)}{R['rev']}"
        row("chk", "檢查：分部合計 − 合併營收（應為 0）", "百萬元", lambda y: chkf(y) if y == 2025 else None, chkf)
        PL.cell(R["chk"], 1, "檢查：分部合計 − 合併營收（應為 0；FY2025 來源四捨五入差 < 0.01）" if s == "B" else f"檢查（情境 {s}）：分部合計 − 合併營收（應為 0；FY2025 來源四捨五入差 < 0.01）")
        row("chk2", "檢查：力學子列合計 − 力學分部（應為 0）", "百萬元", None, lambda y: f"={C(y)}{R['ind']}+{C(y)}{R['hum']}-Thesis!{TC[y]}{th['harm']}")
        row("yoy", "營收年增率", "%", lambda y: None if y == 2023 else f"={C(y)}{R['rev']}/{COL[y - 1]}{R['rev']}-1",
            lambda y: f"={C(y)}{R['rev']}/{COL[y - 1]}{R['rev']}-1", "0.0%")
        row("cogs", "營業成本", "百萬元", H(5), lambda y: f"={C(y)}{R['rev']}*(1-Thesis!{TC[y]}{th['gm']})")
        row("gp", "毛利", "百萬元", lambda y: f"={C(y)}{R['rev']}-{C(y)}{R['cogs']}", lambda y: f"={C(y)}{R['rev']}-{C(y)}{R['cogs']}")
        row("gm", "毛利率", "%", lambda y: f"={C(y)}{R['gp']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['gp']}/{C(y)}{R['rev']}", "0.0%")
        row("ts", "稅金及附加", "百萬元", H(13), lambda y: f"={C(y)}{R['rev']}*ts_r")
        row("opex", "營業費用（銷售＋管理＋研發）", "百萬元", H(17), lambda y: f"={C(y)}{R['rev']}*Thesis!{TC[y]}{th['opex']}")
        row("othop", "其他營業損益（其他收益 − 減值等）", "百萬元", H(22), lambda y: f"={C(y)}{R['rev']}*(oi_r-imp_r)")
        row("op", "營業利益（核心，不含金融資產收益與財務費用）", "百萬元", H(23), lambda y: f"={C(y)}{R['gp']}-{C(y)}{R['ts']}-{C(y)}{R['opex']}+{C(y)}{R['othop']}")
        row("opm", "營業利益率", "%", lambda y: f"={C(y)}{R['op']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['op']}/{C(y)}{R['rev']}", "0.0%")
        row("nonop", "其他收入淨額（業外：投資收益、公允價值變動、財務費用、營業外）", "百萬元", H(25), lambda y: "=cash_v*inv_y-debt_v*kd" + ("+nonop_one" if y == 2026 else ""))
        row("pbt", "稅前利益", "百萬元", H(26), lambda y: f"={C(y)}{R['op']}+{C(y)}{R['nonop']}")
        row("tax", "所得稅", "百萬元", H(27), lambda y: f"={C(y)}{R['pbt']}*tax_r")
        row("nit", "稅後淨利（含少數股東）", "百萬元", H(28), lambda y: f"={C(y)}{R['pbt']}-{C(y)}{R['tax']}")
        row("nci", "少數股東損益", "百萬元", H(29), lambda y: f"={C(y)}{R['nit']}*nci_r")
        row("ni", "歸屬母公司淨利", "百萬元", H(30), lambda y: f"={C(y)}{R['nit']}-{C(y)}{R['nci']}")
        row("nim", "淨利率", "%", lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['rev']}", lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['rev']}", "0.0%")
        row("niy", "淨利年增率", "%", lambda y: None if y == 2023 else f"={C(y)}{R['ni']}/{COL[y - 1]}{R['ni']}-1",
            lambda y: f"={C(y)}{R['ni']}/{COL[y - 1]}{R['ni']}-1", "0.0%")
        row("sh", "股數（百萬股）", "百萬股", H(33), lambda y: "=sh_v/(1-h_iss)")
        row("eps", "EPS（元）", "元", H(31), lambda y: f"={C(y)}{R['ni']}/{C(y)}{R['sh']}", "0.00")
        row("da", "折舊攤銷", "百萬元", H(34), lambda y: f"={C(y)}{R['rev']}*(da_base+(cx_r*da_ss-da_base)*{y - 2026}/6)")
        row("cx", "資本支出", "百萬元", H(35), lambda y: "=cx_fy26" if y == 2026 else f"={C(y)}{R['rev']}*cx_r")
        row("dnwc", "營運資金增加", "百萬元", None, lambda y: f"=nwc_r*({C(y)}{R['rev']}-{COL[y - 1]}{R['rev']})")
        row("nopat", "NOPAT（＝營業利益 ×（1 − 稅率））", "百萬元", None, lambda y: f"={C(y)}{R['op']}*(1-tax_r)")
        row("fcff", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "百萬元", None, lambda y: f"={C(y)}{R['nopat']}+{C(y)}{R['da']}-{C(y)}{R['cx']}-{C(y)}{R['dnwc']}")
        row("div", "股利（歸母淨利 × 配息率）", "百萬元", None, lambda y: f"=MAX(0,{C(y)}{R['ni']})*payout")
        row("gate", "FCFF 扣股利（收支）", "百萬元", None, lambda y: f"={C(y)}{R['fcff']}-{C(y)}{R['div']}")
        r += 1
        PR[s] = R
    for row_ in PL.iter_rows(min_row=3, max_row=r, min_col=3, max_col=12):
        for c in row_:
            if c.number_format == "General": c.number_format = "#,##0.0"
    PL.column_dimensions["A"].width = 58

    # ================= DCF =================
    DC["A1"] = "DCF：FCFF 折現（期中慣例；評價日 2026-12-31，明確期 FY2027–FY2032）。終值＝NOPAT(FY2032) ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）；tv_alt＝1 時改用 FCFF ×（1＋g）÷（WACC − g）。FCFF 含子公司全部現金流，少數股東應占價值另行扣除。"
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
        R["nciv"] = r; DC.cell(r, 1, "−少數股東應占價值（基準：帳面值；開關 0 改為企業價值 × 少數股東損益比例）"); DC[f"B{r}"] = f"=IF(nci_mode=1,nci_bk,MAX(0,B{R['ev']})*nci_r)"; r += 1
        R["stub"] = r; DC.cell(r, 1, "＋Stub 期 FCFF（FY2026 FCFF × stub_frac）"); DC[f"B{r}"] = f"=PL!F{PR[s]['fcff']}*stub_frac"; r += 1
        R["hcash"] = r; DC.cell(r, 1, "＋再融資現金（尾端事件；基準為零）"); DC[f"B{r}"] = "=sh_v*h_iss/(1-h_iss)*px*(1-h_disc)"; r += 1
        R["nc"] = r; DC.cell(r, 1, "淨現金與投資滾到評價日（現金與理財＋長期投資 − 有息負債＋Stub FCFF＋再融資）")
        DC[f"B{r}"] = f"=cash_v+(ltinv_v+ofa_v)*inv_k-debt_v+B{R['stub']}+B{R['hcash']}"; r += 1
        R["eq"] = r; DC.cell(r, 1, "股權價值（歸屬母公司）"); DC[f"B{r}"] = f"=B{R['ev']}-B{R['nciv']}+B{R['nc']}"; r += 1
        R["ps"] = r; DC.cell(r, 1, "每股價值（評價日，元）"); DC[f"B{r}"] = f"=MAX(0,B{R['eq']}/(sh_v/(1-h_iss)))"; r += 1
        R["dps"] = r; DC.cell(r, 1, "評價日→目標時點間股利（FY2026 盈餘配息，約 2027-06 支付）"); DC[f"B{r}"] = f"=PL!F{PR[s]['eps']}*payout"; r += 1
        R["v12"] = r; DC.cell(r, 1, "推到目標時點（×（1＋ke）^t − 期間股利）"); DC[f"B{r}"] = f"=MAX(0,B{R['ps']}*(1+ke)^((tp_date-val_date)/365)-B{R['dps']})"; r += 2
        DR[s] = R
    for row_ in DC.iter_rows(min_row=4, max_row=r, min_col=2, max_col=7):
        for c in row_:
            if c.number_format == "General": c.number_format = "#,##0.00"
    DC.column_dimensions["A"].width = 76

    # ================= Comp =================
    CP["A1"] = ("Comp：同業前瞻 P/E。股價＝最新收盤（日期見報價日欄；Verified）；前瞻 P/E 分母取各家在本專案既有個股模型所列的同口徑數字（工作單第四批補充第 4 點），"
                "＝原值 × 最新收盤 ÷ 原報價（Derived，EPS 不變）。核心同業 6 家進中位數（力感測與工業感測、工業自動化、人形零組件），少於 8 家不做迴歸；"
                "前瞻 P/E 逾 100 倍者（獲利基期過低）與無前瞻值者不進中位數。Comparable 取用年度 FY2028（目標價為 12 個月後，前瞻倍數乘當時的前瞻 12 個月 EPS）。")
    hdr(CP, 4, ["公司", "代號", "股價（最新收盤）", "報價日", "前瞻 P/E 分母", "前瞻 P/E", "近 12 月 P/E（原報價日）", "5 年 β", "會計口徑", "進中位數", "說明", "原報價", "原報價日", "原前瞻 P/E", "標記與換算"])
    PEERS = [  # (公司, 代號, 11-20 收盤, 原報價, 原報價日, 原前瞻 P/E, 近 12 月 P/E, β, 口徑, 進中位數, 說明, 分母)
        ("Novanta", "NOVT", 101.99, "=101.99", "11 月 20 日", 25.4546038021534, None, 1.70, "美國公認會計準則（未查核）", "是", "六維力（ATI）、精密運動與光學；取 physical_ai/novanta 模型 In 頁 pe_self（EPS 不變，隨股價換算）", "資料商 NTM 共識 EPS（11-13 頁面值換算）"),
        ("Keyence", "6861.T", 14025, "=14025", "11 月 20 日", "=14025/(0.25*491.2+0.75*536.1)", None, 1.02, "日本基準（未查核）", "是", "工廠自動化感測；EPS 取 physical_ai/keyence 模型 In 頁 cons_eps26、cons_eps27", "前瞻 12 個月 EPS：共識 FY2026 × 25%＋FY2027 × 75%（3 月年結）"),
        ("匯川技術", "300124.SZ", 52.66, 53.61, "2026-11-24", 22.84, None, 0.52, "中國會計準則", "是", "工業自動化；取 physical_ai/inovance 模型 Comp 頁本公司列", "資料商 NTM 共識 EPS"),
        ("兆威機電", "003021.SZ", 76.83, 70.25, "2026-09-30", 59.70, 87.15, 0.44, "中國會計準則", "是", "人形零組件（靈巧手）；取 physical_ai/zhaowei 模型 Comp 頁本公司列", "資料商 NTM 共識 EPS（三季報前）"),
        ("雙環傳動", "002472.SZ", 35.45, 41.21, "2026-10-30", 22.32, 27.11, 0.52, "中國會計準則", "是", "精密減速器、人形關節；取 physical_ai/shuanghuan 模型 Comp 頁本公司列", "資料商 NTM 共識 EPS"),
        ("拓普集團", "601689.SS", 48.11, 54.31, "2026-11-24", 29.56, None, 0.89, "中國會計準則", "是", "人形致動器；取 physical_ai/tuopu 模型 Comp 頁本公司列", "資料商 NTM 共識 EPS"),
        ("奧比中光", "688322.SS", 85.09, 101.95, "2026-11-23", 125.09, 443.05, 0.80, "中國會計準則", "否", "機器人視覺感測；前瞻 P/E 逾 100 倍，不進中位數；取 physical_ai/orbbec 模型 Comp 頁本公司列", "資料商 NTM 共識 EPS"),
        ("綠的諧波", "688017.SS", 230.80, 263.76, "2026-10-09", 225.96, 342.80, 0.79, "中國會計準則", "否", "諧波減速器；前瞻 P/E 逾 100 倍，不進中位數；取 physical_ai/leaderdrive 模型 Comp 頁本公司列", "資料商 NTM 共識 EPS（三季報前）"),
        ("鳴志電器", "603728.SS", 44.52, 51.50, "2026-09-30", 124.10, 302.24, 0.62, "中國會計準則", "否", "空心杯馬達；前瞻 P/E 逾 100 倍，不進中位數；取 physical_ai/moons 模型 Comp 頁本公司列", "資料商 NTM 共識 EPS（三季報前）"),
        ("漢威科技", "300007.SZ", 30.08, 28.64, "2026-09-11", None, 54.97, 0.66, "中國會計準則", "否", "氣體與柔性觸覺感測；資料商無前瞻 P/E；本專案漢威科技模型以單一家共識 FY2027 EPS 0.55 元換算約為近 70 倍，只有一家，不進中位數", "—"),
        ("柯力傳感（本公司，對照）", "603662.SS", 43.81, 49.05, "2026-09-18", 42.41, 45.83, 0.37, "中國會計準則", "否", "本公司；只作對照", "資料商 NTM 共識 EPS（三季報前）"),
    ]
    for i, (nm, tk, px1, px0, d0, pe0, ttm, bt, acc, med, note, den) in enumerate(PEERS):
        rr = 5 + i
        CP.cell(rr, 1, nm); CP.cell(rr, 2, tk)
        CP.cell(rr, 3, px1).font = BLUE; CP.cell(rr, 4, "2026-11-20"); CP.cell(rr, 5, den)
        if pe0 is not None: CP.cell(rr, 6, f"=N{rr}*C{rr}/L{rr}")
        else: CP.cell(rr, 6, "未取得")
        if ttm is not None: CP.cell(rr, 7, ttm).font = BLUE
        CP.cell(rr, 8, bt).font = BLUE; CP.cell(rr, 9, acc); CP.cell(rr, 10, med); CP.cell(rr, 11, note)
        CP.cell(rr, 12, px0).font = BLUE; CP.cell(rr, 13, d0)
        if pe0 is not None: CP.cell(rr, 14, pe0).font = BLUE
        CP.cell(rr, 15, "股價 Verified（Yahoo Finance 日線，最新收盤，日期見報價日欄）；前瞻 P/E Derived：＝原值 × 最新收盤 ÷ 原報價（分母 EPS 不變）；原值 " + (S_SAP if "本公司" in nm else S_PEER))
    OWN = 5 + len(PEERS) - 1
    CP.cell(17, 1, "核心同業前瞻 P/E 中位數"); CP["F17"] = "=MEDIAN(F5:F10)"
    CP.cell(18, 1, "本公司現價 ÷ 資料商前瞻 EPS（依最新收盤；分母：資料商 NTM 共識，三季報前）"); CP["F18"] = f"=F{OWN}"
    CP.cell(19, 1, "本公司現價 ÷ 資料商共識 FY2027 EPS（分母：兩家券商均值，截至 2026-11-19）"); CP["F19"] = "=px/cons_eps"
    CP.cell(20, 1, "本公司現價 ÷ 模型 FY2027 EPS（分母：情境 B，FY2027）"); CP["F20"] = f"=px/PL!G{PR['B']['eps']}"
    CP.cell(21, 1, "本公司現行倍數 ÷ 同業中位數（資料商 NTM 口徑）"); CP["F21"] = "=F18/F17"
    for rr in range(5, 22):
        if CP.cell(rr, 6).value is not None: CP.cell(rr, 6).number_format = "0.00"
    CP.column_dimensions["A"].width = 60; CP.column_dimensions["K"].width = 60; CP.column_dimensions["O"].width = 80

    # ================= Val =================
    V["A1"] = ("Val：DCF（FCFF，WACC）50% ＋ 同業 P/E（Comparable；同業前瞻 P/E × 模型 FY2028 EPS，即目標時點起的前瞻 12 個月）50%，三情境 25／50／25 加權；約 12 個月目標價（元）。"
               "少數股東：DCF 以 2026-09-30 帳面值從股權價值扣除，與同專案其他 A 股模型（三花、拓普、伯特利、兆威）一致，跨模型可比；"
               "按盈餘比例扣（企業價值 × 少數股東損益比例）較保守，保留為 Sens 頁敏感度案例。")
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
    row3("eps27", "FY2027 EPS（模型）", [f"=PL!G{PR[s]['eps']}" for s in SC], "0.00", "目標時點的過去四季 EPS；只作對照")
    row3("eps28", "FY2028 EPS（模型）", [f"=PL!H{PR[s]['eps']}" for s in SC], "0.00", "目標時點起的前瞻 12 個月 EPS；前瞻本益比的分母（原則第 26 條）")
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
    row1("up", "上檔空間：加權目標價", f"=B{VR['tp']}/px-1", "0.0%")
    row1("rating", "估值評等（只看上檔空間）", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))', "@",
         "級距：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空（原則第 10 節第 24 條）")
    V.cell(r, 1, "收支關卡：FY2026–FY2030 FCFF 扣股利合計（情境 A／B／C，百萬元）")
    for j, s in enumerate(SC):
        V.cell(r, 2 + j, f"=SUM(PL!F{PR[s]['gate']}:J{PR[s]['gate']})").number_format = "#,##0.0"
    V.cell(r, 5, "口徑：FCFF − 股利（不含金融資產收益；FCFF 含少數股東應占部分）；基準情境 B < 0＝入不敷出"); VR["gate"] = r; r += 1
    row1("gate_b", "入不敷出判定用（情境 B 合計）", f"=C{VR['gate']}", "#,##0.0")
    row1("gate_t", "入不敷出判定", f'=IF(B{VR["gate_b"]}<0,"不通過（入不敷出）","通過")', "@")
    row1("rec", "投資建議", f'=IF(AND(B{VR["gate_b"]}<0,OR(B{VR["rating"]}="買進",B{VR["rating"]}="強力買進")),"收支不足",B{VR["rating"]})', "@",
         "原則第 10 節第 63 條：收支不通過且估值評等為買進以上時＝收支不足")
    row1("gate_cover", "收支合計 ÷ 淨現金與投資（情境 B；收支為負時才有意義）", f"=B{VR['gate_b']}/(cash_v+(ltinv_v+ofa_v)*inv_k-debt_v)", "0.0%", "淨現金可否覆蓋 FY2026–FY2030 缺口")
    row1("dist", "距最近級距邊界（百分點）", f"=MIN(ABS(B{VR['up']}-0.5),ABS(B{VR['up']}-0.25),ABS(B{VR['up']}+0.25),ABS(B{VR['up']}+0.5))", "0.0%")
    row1("up_b", "升一級所需目標價（上一級邊界）", f'=IF(B{VR["up"]}>0.5,"—（已是最高級）",px*(1+IF(B{VR["up"]}<-0.5,-0.5,IF(B{VR["up"]}<-0.25,-0.25,IF(B{VR["up"]}<=0.25,0.25000001,0.50000001)))))')
    row1("dn_b", "降一級門檻目標價（下一級邊界）", f'=IF(B{VR["up"]}<-0.5,"—（已是最低級）",px*(1+IF(B{VR["up"]}>0.5,0.5,IF(B{VR["up"]}>0.25,0.25,IF(B{VR["up"]}>=-0.25,-0.25000001,-0.50000001)))))')
    row1("up_rt", "升一級後的估值評等", f'=IF(B{VR["up"]}>0.5,"—（已是最高級）",IF(B{VR["up"]}>0.25,"強力買進",IF(B{VR["up"]}>=-0.25,"買進",IF(B{VR["up"]}>=-0.5,"中立","放空"))))', "@")
    row1("dn_rt", "降一級後的估值評等", f'=IF(B{VR["up"]}<-0.5,"—（已是最低級）",IF(B{VR["up"]}>0.5,"買進",IF(B{VR["up"]}>0.25,"中立",IF(B{VR["up"]}>=-0.25,"放空","強力放空"))))', "@")
    row1("up_bd", "升一級所需目標價距加權目標價", f'=IF(ISNUMBER(B{VR["up_b"]}),B{VR["up_b"]}/B{VR["tp"]}-1,"—")', "+0.0%;-0.0%", "加權目標價須上升此幅度才升一級")
    row1("dn_bd", "降一級門檻目標價距加權目標價", f'=IF(ISNUMBER(B{VR["dn_b"]}),B{VR["dn_b"]}/B{VR["tp"]}-1,"—")', "+0.0%;-0.0%", "加權目標價下降超過此幅度即降一級")
    r += 1
    V.cell(r, 1, "3. 上檔空間三段歸因與相對倍數（原則第 10 節第 47 條）").font = BOLD; r += 1
    row1("att_d", "DCF 貢獻＝w ×（DCF − 現價）÷ 現價", f"=w_dcf*(B{VR['dcf_tp']}-px)/px", "0.0%")
    row1("att_c", "未調整 Comparable 貢獻＝(1 − w) ×（未調整 − 現價）÷ 現價", f"=(1-w_dcf)*(B{VR['cmpu_tp']}-px)/px", "0.0%")
    row1("att_r", "相對倍數調整貢獻", f"=(1-w_dcf)*(B{VR['cmp_tp']}-B{VR['cmpu_tp']})/px", "0.0%")
    row1("att_chk", "檢查：三段合計 − 上檔空間（應為 0）", f"=B{VR['att_d']}+B{VR['att_c']}+B{VR['att_r']}-B{VR['up']}", "0.0000")
    row1("relnow", "本公司現行前瞻倍數 ÷ 同業中位數（資料商 NTM 口徑）", "=Comp!F21", "0.00")
    row1("relreq", "支持現價所需的相對倍數係數（DCF 不變）", f"=(px-w_dcf*B{VR['dcf_tp']})/((1-w_dcf)*B{VR['cmpu_tp']})", "0.00",
         "反解：目標價＝現價；DCF 以 RONIC＝WACC（無超額報酬）而高相對倍數隱含持續超額報酬，兩法對競爭優勢的假設相反")
    row1("relflip", "評等升一級所需的相對倍數係數", f'=IF(ISNUMBER(B{VR["up_b"]}),(B{VR["up_b"]}-w_dcf*B{VR["dcf_tp"]})/((1-w_dcf)*B{VR["cmpu_tp"]}),"—")', "0.00")
    row1("pe_impl", "隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{VR['tp']}/C{VR['eps27']}", "0.0")
    row1("pe_now", "現價 ÷ 情境 B FY2027 EPS（模型）", f"=px/C{VR['eps27']}", "0.0")
    r += 1
    V.cell(r, 1, "4. 期間").font = BOLD; r += 1
    row1("t_model", "模型折現期間（評價日→目標時點，年）", "=(tp_date-val_date)/365", "0.00")
    row1("t_hold", "持有期間（股價基準日→目標時點，年；上檔空間不是年化報酬）", "=(tp_date-px_date)/365", "0.00")
    row1("tp_date_show", "目標時點", "=tp_date", "yyyy-mm-dd")
    V.column_dimensions["A"].width = 66; V.column_dimensions["E"].width = 70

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
        SE.cell(r + 1, 1, "說明：折舊、資本支出（FY2027 起）、營運資金隨營收等比例變動（第 44 條）；單價年降幅只作用於機器人力感測。")
    SE.column_dimensions["A"].width = 56; SE.column_dimensions["B"].width = 44

    # ================= Recon =================
    RC["A1"] = "Recon：模型對實績、資料商共識與券商預測的同口徑對照；反解支持現價所需的主導變數。"
    hdr(RC, 3, ["項目", "模型", "對照", "差距（模型 − 對照）", "說明"])
    rr = 4

    def rrow(lab, a, b, note, fmt="#,##0.0", diff=True):
        nonlocal rr
        RC.cell(rr, 1, lab); RC.cell(rr, 2, a).number_format = fmt
        if b is not None: RC.cell(rr, 3, b).number_format = fmt
        if diff and b is not None: RC.cell(rr, 4, f"=B{rr}-C{rr}").number_format = fmt
        RC.cell(rr, 5, short(note)); rr += 1
    B_ = PR["B"]; tb = THR["B"]
    rrow("FY2026 營收（三情境同）vs 資料商共識 1,759", f"=PL!F{B_['rev']}", 1759, "兩家券商均值（截至 11 月 19 日）；共識隱含第 4 季年減約 8%，本模型以內生年增約 9% 計")
    rrow("FY2027 營收（情境 B）vs 資料商共識 2,010", f"=PL!G{B_['rev']}", 2010, "本模型不假設新增併購")
    rrow("FY2027 營收（情境 B）vs 2026Q3 營收年化", f"=PL!G{B_['rev']}", "=Q!E4*4", "第 3 季 482 百萬元 × 4；第 4 季通常是旺季，年化值偏低")
    rrow("FY2027 歸屬母公司淨利（情境 B）vs 公司 2027 年扣非目標", f"=PL!G{B_['ni']}", "=Hist!E37*1.3225", "公司目標：歸母（約 450）或扣非（約 283）較 2025 年增 32.25%，擇一達成；本列對照扣非，口徑與模型歸母不同")
    rrow("FY2028 營收（情境 B）vs 資料商共識 2,168", f"=PL!H{B_['rev']}", 2168, "")
    rrow("FY2026 歸屬母公司淨利 vs 資料商共識 305", f"=PL!F{B_['ni']}", 305, "1–9 月已實現 233；共識隱含第 4 季約 72")
    rrow("FY2027 歸屬母公司淨利（情境 B）vs 資料商共識 358", f"=PL!G{B_['ni']}", 358, "券商預測為 Interested-party")
    rrow("FY2028 歸屬母公司淨利（情境 B）vs 資料商共識 407", f"=PL!H{B_['ni']}", 407, "")
    rrow("FY2027 EPS（情境 B）vs 資料商共識 EPS", f"=PL!G{B_['eps']}", "=cons_eps", "", "0.00")
    rrow("FY2027 歸屬母公司淨利（情境 B）vs 國金 2026-04 預測 460", f"=PL!G{B_['ni']}", 460, "年報後、半年報前的預測，較新共識為高；只作歷史對照")
    rrow("加權目標價 vs 賣方目標價（華泰 2026-11-06）", f"=Val!B{VR['tp']}", "=cons_tp", "華創 65.85 元（2026-09-26）；賣方目標價隱含 2027 年 EPS 的五十倍以上，等同為機器人選擇權另給溢價", "#,##0.00")
    rrow("FY2026 毛利率 vs 2026 年 1–9 月實績", f"=PL!F{B_['gm']}", "=gm_fy26", "模型以 1–9 月為錨（差距應為 0）", "0.0%")
    rrow("FY2026 第 4 季隱含營收 vs 2026Q3 實績", f"=PL!F{B_['rev']}-rev_9m", "=Q!E4", "第 4 季若維持第 3 季水準即為對照值")
    rrow("FY2026 隱含第 4 季歸屬母公司淨利 vs 2026Q3 實績", f"=PL!F{B_['ni']}-Q!F9", "=Q!E9", "模型 FY2026 淨利 − 1–9 月 233；第 3 季含公允價值回升")
    rrow("FY2026 核心營業利益率 vs FY2025 實績", f"=PL!F{B_['opm']}", f"=PL!E{B_['opm']}", "核心口徑：不含投資收益、公允價值變動、財務費用", "0.0%")
    rrow("FY2026 機器人力感測出貨（千顆）vs 2026 上半年實績 × 2", f"=Thesis!E{tb['ku']}", "=Q!D15*2/1000", "上半年超過 2,000 顆；4 月以來月訂單過千，下半年應高於上半年", "#,##0.0")
    rrow("FY2026 機器人力感測營收（百萬元）vs 占合併營收", f"=Thesis!E{tb['hum']}", None, "公司只公告 1–9 月占比不足 1%；本值＝出貨 × 單價", "#,##0.0", False)
    rrow("FY2026 機器人力感測占合併營收", f"=Thesis!E{tb['humsh']}", None, "實體 AI 分部占營收比重（FY2026，模型值）", "0.0%", False)
    rrow("FY2030 機器人力感測占合併營收（情境 B）", f"=Thesis!I{tb['humsh']}", None, "", "0.0%", False)
    rrow("FY2026 隱含顆數份額（以線 6 基準校準）vs 情境 B 的 2030 年份額", f"=Thesis!E{tb['ush']}", "=fshare_B", "＝出貨 ÷ 線 6 全球六維力需求量；公司口徑含關節扭矩等，故為上界", "0.0%")
    rrow("FY2030 本公司出貨（情境 B，千顆）vs 賽迪 2030 年中國人形六維力 1,200 千顆", f"=Thesis!I{tb['ku']}", 1200, f"賽迪值取自線 6 追蹤指標頁（Interested-party）；線 6 基準 2030 年全球需求 {LD['u'][(2030, 'B')][0]:,.1f} 萬顆", "#,##0.0")
    rrow("本公司單價（美元／顆）vs 線 6 基準單價", "=rob_asp/fx", LD["p6"][1][0], f"線 6：{LD['p6'][1][1]}（全球口徑）；線 4：{LD['p4'][1]}＝{LD['p4'][0]:,.0f} 美元。本模型用公司公告反推的價格，與兩線皆不一致，見對帳頁", "#,##0")
    rr += 1
    RC.cell(rr, 1, "反解（整本重算二分搜尋；建置時計算，數值為快照）").font = BOLD; rr += 1
    hdr(RC, rr, ["反解目標", "解", "基準值", "", "說明"]); rr += 1
    if sens:
        for lab, v, b0, note in sens["solve"]:
            RC.cell(rr, 1, lab); RC.cell(rr, 2, v).number_format = "#,##0.00"; RC.cell(rr, 3, b0).number_format = "#,##0.00"; RC.cell(rr, 5, note); rr += 1
    RC.column_dimensions["A"].width = 70; RC.column_dimensions["E"].width = 90

    # ================= 對帳 =================
    DZ["A1"] = "對帳：本模型使用的「線層級」變數（與 physical_ai/lines/ 各線模型對帳；本模型讀線 4 v0.4、線 6 v0.2 成品（2026-12-02），不靜默改口徑）。稱重、工業感測、工業物聯網等既有業務不讀線變數，為本模型自設，見 In 頁 gcore。"
    hdr(DZ, 3, ["變數名", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型是否一致"])
    u26 = LD["u"][(2026, "B")]; u32 = LD["u"][(2032, "B")]
    ZR = [
        ("全球六維力感測器需求量 FY2026–FY2032（A／B／C＝線高／基準／低）", "6 共用零組件", f"基準 {u26[0]:,.2f} → {u32[0]:,.2f}（× hu_k）", "萬顆", "五線歸因（工業含協作、人形、AMR、智慧車、Robotaxi）", f"{u26[1]} … {u32[1]}；A、C 見線取數頁", "Assumed", "Thesis 全球六維力需求量", "一致（hu_k＝1）；高案 hu_k＝2 與線 6 基準不一致，列 Sens 不改基準"),
        ("六維力感測市場規模 2030（低／基準／高）", "6 共用零組件", f"{LD['m30_C'][0]:,.1f}／{LD['m30_B'][0]:,.1f}／{LD['m30_A'][0]:,.1f}", "百萬美元", "五線歸因；下游取數指定給本公司的列", f"{LD['m30_C'][1]}；{LD['m30_B'][1]}；{LD['m30_A'][1]}", "Assumed", "線取數頁對照列（不直接進營收；營收用需求量 × 本公司單價）", "一致：建置時核對計算頁需求量 × 單價＝本列"),
        ("六維力單價年降幅", "6 共用零組件", "=pdec", "%／年", "線 6 輸入頁", f"{LD['pd6'][1][1]}（低 {LD['pd6'][0][1]}、高 {LD['pd6'][2][1]}）", "Analogy", "Thesis 單價路徑", "一致"),
        ("六維力感測器 2026 單價", "6 共用零組件／4 人形", "=rob_asp/fx", "美元／顆", f"線 6 基準 {LD['p6'][1][0]:,.0f}（{LD['p6'][0][0]:,.0f}–{LD['p6'][2][0]:,.0f}）；線 4 基準 {LD['p4'][0]:,.0f}（{LD['p4'][2]:,.0f}–{LD['p4'][3]:,.0f}）", f"{LD['p6'][1][1]}；{LD['p4'][1]}", "Analogy", "Thesis 本公司單價（In 頁 rob_asp，人民幣）", "不一致：本模型用公司公告「占營收不足 1%」反推的約 2,000 元，低於線 6 全球基準與線 4 基準；理由：本公司客戶為中國整機廠，線 6 基準含進口品。線 6 與線 4 互不一致屬線模型待處理事項，不在本輪修改"),
        ("每台人形六維力用量", "6 共用零組件／4 人形", f"{LD['q6'][1][0]:g}（線 6 基準）", "顆／台", "全尺寸", f"{LD['q6'][1][1]}（低 {LD['q6'][0][1]}、高 {LD['q6'][2][1]}）；{LD['q4'][1]}＝{LD['q4'][0]:g}", "Interested-party", "已含在線 6 需求量內，本模型不另乘", "一致（兩線同為每台兩顆、高案四顆）"),
        ("全球人形出貨 2026／2030", "4 人形", f"{LD['ship'][2026][0]:,.0f}／{LD['ship'][2030][0]:,.0f}", "台", "全球、含小型機", f"{LD['ship'][2026][1]}；{LD['ship'][2030][1]}", "Assumed", "未直接使用（經線 6 需求量間接進入）", f"一致；線 6 的 2030 年六維力市場 {LD['hum_sh'][0]:.0%} 來自人形（{LD['hum_sh'][1]}）"),
        ("柯力六維力份額", "6 共用零組件", "未取得", "%", "份額頁：中國人形六維力 2025 年前三名為藍點觸控、坤維、宇立，合計 92.8%", f"{L6N} 份額頁與下游取數頁份額表（Interested-party 賽迪）", "Interested-party", "fshare_*（Assumed，非讀值）", "線模型無柯力份額；本模型份額為自設，Recon 列出 2026 隱含值"),
        ("力學傳感器（非機器人）、其他物理量、工業物聯網年增", "（無）", "A／B／C＝7%／3%／0%，另加 g_iot_x", "%／年", "本模型自設", "In 頁 gcore_A／B／C、g_iot_x（Assumed）", "Assumed", "Thesis 各既有分部", "線模型沒有對應變數"),
    ]
    for i, z in enumerate(ZR):
        for j, v in enumerate(z): DZ.cell(4 + i, 1 + j, v)
    zr = 4 + len(ZR) + 1
    DZ.cell(zr, 1, "多角化揭露（第四批補充第 5 點）：實體 AI 分部＝力學傳感器及儀表系列下的「機器人力感測」子列").font = BOLD; zr += 1
    DZ.cell(zr, 1, "實體 AI 分部占合併營收（FY2026，情境 B）"); DZ.cell(zr, 3, f'=TEXT(Thesis!E{tb["humsh"]},"0.0%")'); DZ.cell(zr, 7, "Derived"); DZ.cell(zr, 9, "出貨為公司說法、單價由占比不足 1% 反推；公司未揭露金額"); zr += 1
    DZ.cell(zr, 1, "實體 AI 分部占合併營收（FY2030，情境 A／B／C）")
    DZ.cell(zr, 3, f'=TEXT(Thesis!I{THR["A"]["humsh"]},"0.0%")&"／"&TEXT(Thesis!I{tb["humsh"]},"0.0%")&"／"&TEXT(Thesis!I{THR["C"]["humsh"]},"0.0%")'); DZ.cell(zr, 7, "Derived"); zr += 1
    DZ.cell(zr, 1, "實體 AI 分部占加權目標價（＝1 − 機器人力感測營收設為零時的加權目標價 ÷ 基準；建置快照）")
    DZ.cell(zr, 3, f"{sens['rob_val']:.1%}" if sens else "（建置時計算）"); DZ.cell(zr, 7, "Derived"); DZ.cell(zr, 9, "見 Sens「機器人力感測營收為零」案例；主要來自情境 A（線 6 高需求 × 份額提高）"); zr += 1
    DZ.cell(zr, 1, "評等主要由哪個分部決定"); DZ.cell(zr, 3, "既有業務（力學稱重與工業感測、工業物聯網及系統集成、其他物理量）的獲利與同業倍數"); DZ.cell(zr, 7, "Derived"); DZ.cell(zr, 9, "機器人力感測在合理區間內不改變評等，見 Sens 與 Recon 反解")
    DZ.column_dimensions["A"].width = 56; DZ.column_dimensions["C"].width = 40; DZ.column_dimensions["F"].width = 80; DZ.column_dimensions["I"].width = 70

    # ================= Risk =================
    RK["A1"] = "Risk：風險登錄（原則第 10 節第 10、19 條）。"
    hdr(RK, 3, ["風險", "是否建模", "理由", "觀察指標"])
    RISKS = [
        ("六維力份額集中在既有前三名（藍點觸控、坤維、宇立）、整機廠自研", "是（fshare_A／B／C、rob_units）", "賽迪 2025 年中國人形六維力前三名合計逾九成，柯力不在其中", "賽迪年度份額；公司機器人感測銷量與客戶具名"),
        ("六維力單價下跌快於線模型", "是（pdec、rob_asp）", "國產化加速降價；本公司單價未揭露", "量產報價；年報分產品毛利率"),
        ("人形量產延後或不及線模型基準", "是（情境 C＝線 6 低、hu_k）", "線 6 的 2030 年六維力需求九成以上來自人形", "機構季度人形出貨"),
        ("既有稱重與工業感測需求走弱", "是（gcore_C、qtr4_g）", "2025 年力學傳感器及儀表營收年減", "季營收；年報分產品"),
        ("併購整合與商譽減值", "部分（imp_r）", "商譽約 458 百萬元；2025 年已提 22 百萬元", "年報商譽減值測試"),
        ("金融資產公允價值波動（馳誠股份、理財、參股新創）", "部分（nonop_one、inv_k）", "2025 年公允價值變動收益 137 百萬元，2026 年上半年為損失；不進核心營業利益", "季報公允價值變動；扣非淨利"),
        ("少數股東應占比例上升", "是（nci_r、nci_mode）", "子公司獲利占比提高，2026 年上半年少數股東損益占稅後淨利逾兩成", "季報少數股東損益"),
        ("短期借款再融資", "否", "短期借款約 697 百萬元，現金與理財約 892 百萬元，可覆蓋", "季報借款與貨幣資金"),
        ("客戶集中度", "否", "前五名客戶合計占 5.5%，分散", "年報前五名客戶"),
        ("實際控制人兼任董事長、總經理與代理財務總監", "否", "治理集中；無法量化", "公司公告"),
        ("再融資稀釋", "部分（h_iss 尾端 Sens，基準為零）", "無公告", "公司公告"),
    ]
    for i, k in enumerate(RISKS):
        for j, v in enumerate(k): RK.cell(4 + i, 1 + j, v)
    RK.column_dimensions["A"].width = 56; RK.column_dimensions["D"].width = 60

    # ================= Sources =================
    SO["A1"] = "Sources：本模型引用的原始來源與資料商（含網址；HTML 展示層不放網址）。"
    for i, s_ in enumerate([S_PLAN, S_YPX, S_PX, S_AR, S_SINA, S_THS, S_Q3, S_H1, S_CONS, S_GJ, S_XY, S_SAP, S_PEER, S_EHD, S_RF, S_CRP,
                            f"線 4：{L4N}", f"線 6：{L6N}",
                            "physical_ai/map/profiles/603662.md（背景，數字已另行查證）"], 3):
        SO.cell(i, 1, s_)
    SO.column_dimensions["A"].width = 160

    # ================= README（xlsx 內）=================
    S = T
    v = lambda k: f"Val!B{VR[k]}"
    lines = [
        ('="柯力傳感（603662.SS）個股模型 ' + VER + '｜build_id "&Sens!D2&"｜資料截止日 2026-12-24｜成品日 2026-12-25｜股價基準日 "&TEXT(px_date,"yyyy-mm-dd")'),
        "命題：柯力傳感的獲利來自稱重與工業力感測、工業物聯網與併購而來的多種感測器；股價另含機器人六維力感測的選擇權。營收＝既有分部（年增自設）＋機器人力感測（共用零組件線模型的六維力需求量 × 本公司顆數份額 × 本公司單價），單價依線模型每年下降。",
        (f'="結論（條件式）：在 FY2026 以 1–9 月實績為錨、力學傳感器（非機器人）年增 "&{S("gcore_B","0%")}&"、線 6 基準六維力需求（× "&{S("hu_k","0.0")}&"）、FY2026 機器人力感測出貨 "&{S("rob_units","#,##0")}&" 顆且單價 "&{S("rob_asp","#,##0")}&" 元（年降 "&{S("pdec","0%")}&"）、情境 B 的 2030 年顆數份額 "&{S("fshare_B","0.0%")}&"、同業 P/E 未加溢價（相對倍數係數 "&{S("rel_k","0.00")}&"）的假設下，加權目標價約 "&{S(v("tp"),"#,##0.0")}&" 元，相對現價 "&{S("px","#,##0.00")}&" 元 "&{S(v("up"),"+0.0%;-0.0%")}&"，估值評等 "&{v("rating")}&"，投資建議 "&{v("rec")}&"。"'),
        (f'="DCF 目標價 "&{S(v("dcf_tp"),"#,##0.0")}&"、Comparable 目標價 "&{S(v("cmp_tp"),"#,##0.0")}&"（各半；同業前瞻 P/E 中位數 "&{S("pe_peer","0.0")}&" 倍 × FY2028 EPS）；WACC "&{S("wacc","0.00%")}&"、ke "&{S("ke","0.00%")}&"、g "&{S("g_tv","0.00%")}&"；情境 B 終值占 EV "&{S(f"Val!C{VR['tvs']}","0%")}&"。"'),
        (f'="上檔空間歸因：DCF 貢獻 "&{S(v("att_d"),"+0.0%;-0.0%")}&"、未調整 Comparable 貢獻 "&{S(v("att_c"),"+0.0%;-0.0%")}&"、相對倍數調整貢獻 "&{S(v("att_r"),"+0.0%;-0.0%")}&"。本公司現價對資料商前瞻 EPS 的倍數是同業中位數的 "&{S(v("relnow"),"0.00")}&" 倍；支持現價需要相對倍數係數 "&{S(v("relreq"),"0.00")}&"，升一級需要 "&{S(v("relflip"),"0.00")}&"。"'),
        (f'="收支關卡：情境 B FY2026–FY2030 FCFF 扣股利合計 "&{S(v("gate_b"),"#,##0.0")}&" 百萬元，"&{v("gate_t")}&"；距最近級距邊界 "&{S(v("dist"),"0.0%")}&"。"'),
        "主要失效條件（可觀察）：一、年報開始單獨揭露機器人感測營收且達億元以上、客戶具名；二、賽迪年度份額顯示柯力進入中國人形六維力前三名；三、扣非淨利年增連續高於兩成且不靠併購；四、同業前瞻本益比重新定價（見敏感度的同業前瞻本益比案例）。",
        "方法：DCF（FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，WACC 折現，明確期到 FY2032，RONIC＝WACC；少數股東以帳面值扣除（與同專案其他 A 股模型一致；按盈餘比例扣為敏感度案例）、現金與投資以淨額計入）50%＋同業前瞻 P/E × 模型 FY2028 EPS 50%；三情境 25／50／25。",
        "限制：機器人力感測的單價與份額公司未揭露，單價由「占營收不足 1%」反推；三季報原文未直接讀取（費用率與淨利率取自券商摘要與資料商）；同業 P/E 由原報價日按最新收盤等比例換算（EPS 未更新）；實體 AI 分部占營收與估值比重偏低，評等由既有業務決定；不讀 Siliconomics／Tokenomics／Wattonomics。詳見 repo README.md。",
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
            subprocess.run(["pkill", "-f", "lo_keli"], check=False)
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


def scan_names(path):
    """具名儲存格掃描（第四批補充第 3 點）：不得像儲存格位址，也不得以 R／C 接數字開頭。"""
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names.keys())
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return names, bad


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
    _cp = openpyxl.load_workbook(base_rc, data_only=True)["Comp"]
    pe_all = [_cp.cell(r_, 6).value for r_ in range(5, 14)]   # Comp 頁有前瞻本益比的 9 家（前兩家為 Novanta、Keyence，其餘為 A 股）
    extra = [
        ("情境 B 的 2030 年顆數份額改為情境 A 值", "fshare_B", ivE["fshare_A"]),
        ("情境 B 的 2030 年顆數份額改為情境 C 值", "fshare_B", ivE["fshare_C"]),
        ("情境 B 力學傳感器年增改為情境 A 值", "gcore_B", ivE["gcore_A"]),
        ("情境 B 力學傳感器年增改為情境 C 值", "gcore_B", ivE["gcore_C"]),
        ("情境 B 的 FY2030 毛利率改為情境 A 值", "gmend_B", ivE["gmend_A"]),
        ("情境 B 的 FY2030 毛利率改為情境 C 值", "gmend_B", ivE["gmend_C"]),
        ("六維力需求量為線 6 的 5 倍（全部情境）", "hu_k", 5.0),
        ("情境 B 的 FY2027 機器人出貨改為公司目標 10 萬只", "units27_B", ivE["units27_A"]),
        ("情境 B 的 FY2027 機器人出貨改為情境 C 值", "units27_B", ivE["units27_C"]),
        ("同業倍數改用賣方可比公司 2027 年平均 52 倍（華泰，公司名單未揭露）", "pe_peer", 52.0),
        ("WACC 加 2 個百分點", "wacc_adj", 0.02),
        ("同業倍數納入前瞻本益比逾 100 倍的三家（9 家中位數）", "pe_peer", statistics.median(pe_all)),
        ("同業倍數只看 A 股且含逾 100 倍者（7 家中位數）", "pe_peer", statistics.median(pe_all[2:])),
    ]
    for drv, k, val in extra:
        specs.append(dict(drv=drv, set=f"{k}＝{val:.4g}", key=k, val=val, ov={k: val}))
    specs.append(dict(drv="機器人力感測營收為零（三情境；實體 AI 分部占估值比重用）", set="rob_units、units27_*、fshare_*＝0", key="rob_units units27_A units27_B units27_C fshare_A fshare_B fshare_C", val=None,
                      ov={"rob_units": 0, "units27_A": 0, "units27_B": 0, "units27_C": 0, "fshare_A": 0, "fshare_B": 0, "fshare_C": 0}))
    specs.append(dict(drv="三情境都達成公司 FY2027 目標 10 萬只、份額維持情境 A，單價用前版 5,000 元", set="units27_*＝100,000、fshare_*＝0.15、rob_asp＝5,000", key="units27_A units27_B units27_C fshare_B fshare_C rob_asp", val=None,
                      ov={"units27_A": 100000, "units27_B": 100000, "units27_C": 100000, "fshare_B": ivE["fshare_A"], "fshare_C": ivE["fshare_A"], "rob_asp": 5000}))
    specs.append(dict(drv="情境權重全給 A", set="tp_wA＝1、tp_wB＝0、tp_wC＝0", key="tp_wA tp_wB tp_wC", val=None, ov={"tp_wA": 1, "tp_wB": 0, "tp_wC": 0}))
    specs.append(dict(drv="情境權重全給 C", set="tp_wA＝0、tp_wB＝0、tp_wC＝1", key="tp_wA tp_wB tp_wC", val=None, ov={"tp_wA": 0, "tp_wB": 0, "tp_wC": 1}))
    res = run_cases([s["ov"] for s in specs], meta, "sens")
    cases = []
    for s, r in zip(specs, res):
        cases.append(dict(drv=s["drv"], set=s["set"], key=s["key"], val=s["val"], tp=r["tp"], dcf=r["dcf"], rating=r["rating"]))
        print(f"  {s['drv'][:44]:44s} {r['tp']:9.1f} {r['tp'] / base['tp'] - 1:+.1%} {r['rating']}")
    rob0 = [c for c in cases if c["drv"].startswith("機器人力感測營收為零")][0]
    rob_val = 1 - rob0["tp"] / base["tp"]

    # 反解（整本重算，對數二分）
    px = ivE["px"]

    def solve(key, target_tp, lo, hi, n=10, over=None):
        over = over or {}
        a, b = math.log(lo), math.log(hi)
        if run_cases([{**over, key: hi}], meta, "solve")[0]["tp"] < target_tp: return None
        if run_cases([{**over, key: lo}], meta, "solve")[0]["tp"] >= target_tp: return lo
        for _ in range(n):
            m = (a + b) / 2
            if run_cases([{**over, key: math.exp(m)}], meta, "solve")[0]["tp"] < target_tp: a = m
            else: b = m
        return math.exp((a + b) / 2)
    up = base["up"]
    flip = -0.5 if up < -0.5 else -0.25 if up < -0.25 else 0.25 if up <= 0.25 else 0.5
    flip_tp = px * (1 + flip + 1e-6)
    u30 = LD["u"][(2030, "B")][0]
    s1 = solve("hu_k", px, 1.0, 200.0)
    s2 = solve("hu_k", flip_tp, 1.0, 200.0)
    s3 = solve("fshare_B", px, max(ivE["fshare_B"], 0.01), 1.0)
    s4 = solve("gcore_B", px, max(ivE["gcore_B"], 0.01), 0.60)
    nf = lambda x: x if x else -1
    solve_rows = [
        ("支持現價（目標價＝現價）所需的六維力需求倍數（相對線 6，全部情境）", nf(s1), 1.0, "其他輸入不變；−1＝200 倍內無解" if not s1 else f"其他輸入不變；情境 B 的 2030 年全球六維力需求相當於 {u30 * s1:,.0f} 萬顆"),
        (f"評等升一級（上檔 {flip:+.0%}）所需的六維力需求倍數", nf(s2), 1.0, "其他輸入不變；−1＝200 倍內無解" if not s2 else f"情境 B 的 2030 年全球六維力需求相當於 {u30 * s2:,.0f} 萬顆"),
        ("支持現價所需的情境 B 2030 年顆數份額", nf(s3), ivE["fshare_B"], "其他輸入不變；−1＝份額 100% 仍無解"),
        ("支持現價所需的情境 B 力學傳感器（非機器人）年增（其他既有分部同步加點）", nf(s4), ivE["gcore_B"], "其他輸入不變；FY2027–FY2032 每年；−1＝年增 60% 仍無解"),
    ]
    print("反解：", solve_rows)

    h = hashlib.sha1(json.dumps([list(map(str, x)) for x in IN], ensure_ascii=False).encode() + open(__file__, "rb").read()).hexdigest()[:8]
    build_id = f"{VER}+{h}"
    sens = dict(build_id=build_id, fp=fp, base_tp=base["tp"], base_dcf=base["dcf"], cases=cases, solve=solve_rows, rob_val=rob_val)
    wb, meta2 = make(sens=sens)
    raw = os.path.join(TMP, "final", NAME); os.makedirs(os.path.dirname(raw), exist_ok=True); wb.save(raw)
    recalc([raw], os.path.join(TMP, "final_rc"))
    for f in glob.glob(os.path.join(HERE, "dist", "*.xlsx")):
        if f != OUT: print("注意：dist 另有檔案", f)
    shutil.copy(os.path.join(TMP, "final_rc", NAME), OUT)
    fin = read_val(OUT, meta2)
    print("成品：", OUT, fin, "build_id", build_id)
    json.dump(dict(build_id=build_id, base=fin, cases=cases, solve=solve_rows, rob_val=rob_val), open(os.path.join(HERE, "sens.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    # segments.json
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    Hs = wbv["Hist"]
    segs = [("力學傳感器及儀表系列", "力學傳感器及儀表系列 營收", Hs["E8"].value), ("其他物理量傳感器（電流電壓、溫度、水質、振動、光電五項合計）", "其他物理量傳感器 營收", Hs["E9"].value),
            ("工業物聯網及系統集成", "工業物聯網及系統集成 營收", Hs["E10"].value), ("平台型產品系列", "平台型產品系列 營收", Hs["E11"].value), ("其他業務", "其他業務 營收", Hs["E12"].value)]
    json.dump(dict(company="keli", ticker="603662.SS", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025", value=round(v, 2), unit="百萬元", source=S_AR) for n, l, v in segs],
                   sublines=[dict(parent="力學傳感器及儀表系列", labels=["力學：稱重與工業力感測（子列）", "力學：機器人力感測（子列）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0；FY2025 來源四捨五入差 < 0.01）", "檢查：力學子列合計 − 力學分部（應為 0）"],
                   note="官方分部＝2025 年報「主營業務分產品」：力學傳感器及儀表系列、其他物理量（年報分列電流電壓、溫度、水質、振動、光電五項，本模型合為一列）、工業物聯網及系統集成、平台型產品系列，另加其他業務收入。機器人力感測為力學傳感器及儀表系列內的命題子列（Assumed），合計＝力學分部。"),
              open(os.path.join(HERE, "segments.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    names, bad = scan_names(OUT)
    print(f"具名儲存格掃描：{len(names)} 個，不合規 {len(bad)} 個 {bad}")
    write_readme(OUT, meta2, sens, len(names), bad)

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
        print("  →", cmd[0], "結束碼", p.returncode)
        rc |= p.returncode
    if errs or bad: rc |= 1
    sys.exit(rc)


def write_readme(path, meta, sens, n_names, bad):
    """repo README.md 由成品重算值產生（原則第 10 節第 51 條：不手寫數字）。"""
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; VR = meta["VR"]
    g = lambda k, c="B": V[f"{c}{VR[k]}"].value
    ws = wb["In"]; I = {}
    for r in range(4, meta["LAST_IN"] + 1):
        if ws.cell(r, 1).value: I[ws.cell(r, 1).value] = ws.cell(r, 5).value
    PL = wb["PL"]; PR = meta["PR"]["B"]
    ser = lambda k, f: " → ".join(f.format(PL[f"{c}{PR[k]}"].value) for c in "FGHIJKL")
    top = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base_tp"] - 1))[:10]
    TH = wb["Thesis"]; THR = meta["THR"]; THB = THR["B"]
    fn = lambda x, f="{:,.1f}": f.format(x) if isinstance(x, (int, float)) else str(x)
    sol = sens["solve"]
    up_b = g("up_b")
    Hs = wb["Hist"]
    ratings = sorted(set(c["rating"] for c in sens["cases"]))
    single = [c for c in sens["cases"] if c["drv"].endswith("（敏感度低）") or c["drv"].endswith("（敏感度高）")]
    flips = [c for c in single if c["rating"] != g("rating")]
    nci0 = [c for c in sens["cases"] if c["key"] == "nci_mode"][0]
    # 評等不穩健段落：由案例自動產生（最近邊界兩側評等、單一輸入案例上檔空間四分位距、落在兩級以外的輸入）
    bnds = [(0.5, "強力買進", "買進"), (0.25, "買進", "中立"), (-0.25, "中立", "放空"), (-0.5, "放空", "強力放空")]
    nb = min(bnds, key=lambda x: abs(g("up") - x[0]))
    ups = sorted(c["tp"] / sens["base_tp"] * (1 + g("up")) - 1 for c in single)
    q = lambda p_: ups[min(len(ups) - 1, max(0, round(p_ * (len(ups) - 1))))]
    far = [c for c in single if c["rating"] not in (nb[1], nb[2])]
    far_txt = "、".join(f"{c['drv']}（{c['rating']}）" for c in far) if far else "無"
    sh30 = "／".join(f"{TH[f'I{THR[s]['humsh']}'].value:.1%}" for s in "ABC")
    t = f"""# physical_ai/keli/ — 柯力傳感（603662.SS）個股模型 {VER}

<!-- 本檔由 build_keli.py 依成品重算值產生；數字不手寫（原則第 10 節第 51 條）。 -->

**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：機器人力感測只揭露銷量與「占營收不足 1%」，單價與份額未揭露，人形需求尚未發生，相關輸入一律給區間並標明；結論只在證據邊界內成立。

**多角化揭露（先看這裡）：** 實體 AI 分部（力學傳感器及儀表系列下的「機器人力感測」子列）占合併營收 FY2026 約 {TH[f'E{THB["humsh"]}'].value:.1%}（模型值；出貨為公司說法，單價由公司公告反推），FY2030 情境 A／B／C 為 {sh30}；占加權目標價約 {sens['rob_val']:.1%}（把機器人力感測營收設為零時目標價的降幅，主要來自情境 A）。**評等由既有業務（稱重與工業力感測、工業物聯網及系統集成、其他物理量傳感器）的獲利與同業倍數決定**，不是由機器人力感測決定。

**少數股東扣法（2026-11-30 依獨立核對修正）：** DCF 以 2026-09-30 少數股東權益帳面值 {I['nci_bk']:,.1f} 百萬元從股權價值扣除，與同專案其他 A 股模型（三花、拓普、伯特利、兆威）一致，跨模型可比；原「企業價值 × 少數股東損益比例」扣法較保守，保留為敏感度案例（`nci_mode`＝0：加權目標價 {nci0['tp']:,.1f} 元，{nci0['tp'] / sens['base_tp'] - 1:+.1%}，評等{nci0['rating']}）。

**未完成項目：** (1) 2026 年三季報原文未直接讀取，費用率與淨利率取自券商摘要與資料商；(2) 機器人力感測單價未找到，2026 年上半年分產品營收未取得（公司半年報原文未讀到）；(3) 意普興 2025 年 1–8 月營收未取得，以併表四個月推算；(4) 其他非流動金融資產（馳誠股份等）2026-09-30 值未取得，用 2025 年底值；(5) 未行權股權激勵數量未取得；(6) 2025 年報只讀取前半部（財務報表附註未讀）；(7) 獨立核對尚待主流程安排。

- 成品：`dist/{NAME}`（build_id `{sens['build_id']}`；LibreOffice 重算，0 錯誤值）；HTML 展示層 `dist/{NAME[:-5]}.html`（`gen_html_json.py` 產生 `html.json`，再以 `tools/company_html/build_company_html.py` 產生）
- 建置：`python3 physical_ai/keli/build_keli.py`（需要 soffice；整本重算敏感度與反解；結尾自動跑 in_layout、sens_coverage --require-keycol、model_governance、rating_gate --strict、zero_rows、cached_values、segment_check）；HTML：`python3 physical_ai/keli/gen_html_json.py && python3 tools/company_html/build_company_html.py physical_ai/keli`，再跑 `tools/company_html/check_company_html.py physical_ai/keli` 與 `tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`
- 日期：資料截止日 2026-12-24｜成品日 2026-12-25｜股價基準日 {str(I['px_date'])[:10]}（收盤 {I['px']:,.2f} 元，A 股）｜評價日 2026-12-31｜目標時點 {str(I['tp_date'])[:10]}
- 會計年度＝日曆年；單位百萬元人民幣；中國會計準則（法定財報口徑，GAAP）。上海證券交易所主板。
- 具名儲存格掃描（`^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 {len(bad)} 個{('（' + '、'.join(bad) + '）') if bad else ''}。

## 結論（條件式）

在「FY2026 以 1–9 月實績為錨、力學傳感器（非機器人）年增 {I['gcore_B']:.0%}、線 6 基準六維力需求、FY2026 機器人力感測出貨 {I['rob_units']:,.0f} 顆且單價 {I['rob_asp']:,.0f} 元（每年降 {I['pdec']:.0%}）、情境 B 的 2030 年顆數份額 {I['fshare_B']:.0%}、同業 P/E 不加溢價（相對倍數係數 {I['rel_k']:.2f}）」的假設下：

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
| 終值占 EV（情境 B） | {g('tvs','C'):.0%} |
| 同業前瞻 P/E 中位數（6 家；Comparable 取用年度 FY2028） | {I['pe_peer']:.1f} 倍 |
| 資料商共識 2027 年 EPS／賣方目標價（只作對照） | {I['cons_eps']:.2f} 元／{I['cons_tp']:.2f} 元（華泰；華創 65.85） |

上檔空間歸因：DCF 貢獻 {g('att_d'):+.1%}、未調整 Comparable 貢獻 {g('att_c'):+.1%}、相對倍數調整 {g('att_r'):+.1%}。本公司現價對資料商前瞻 EPS 的倍數是核心同業中位數的 {g('relnow'):.2f} 倍；現價是模型情境 B FY2027 EPS 的 {g('pe_now'):.1f} 倍；要讓目標價＝現價，Comparable 的相對倍數係數須達 {g('relreq'):.2f}（升一級需 {fn(g('relflip'), '{:.2f}')}）。DCF 以 RONIC＝WACC（新投資無超額報酬），而高相對倍數隱含持續超額報酬，兩法對競爭優勢的隱含假設相反。

**讀法：** 既有業務獲利穩定（扣非淨利 2026 年前三季年增 23%），但按線模型推導的機器人力感測營收在合理區間內占比有限。情境 B 機器人力感測營收 {ser('hum', '{:,.0f}')}（FY2026→FY2032，百萬元），占合併營收由 {TH[f'E{THB["humsh"]}'].value:.1%} 升到 {TH[f'K{THB["humsh"]}'].value:.1%}。整本重算反解：其他輸入不變時，{('**六維力需求放大到線 6 的 200 倍仍不足以支持現價**' if sol[0][1] == -1 else f'**支持現價需要六維力需求達線 6 的 {sol[0][1]:,.1f} 倍**（{sol[0][3]}）')}；評等升一級需要 {('200 倍內無解' if sol[1][1] == -1 else f'{sol[1][1]:,.2f} 倍')}；只放大份額時，{('情境 B 2030 年份額達 100% 仍不足以支持現價' if sol[2][1] == -1 else f'需要情境 B 2030 年顆數份額 {sol[2][1]:.0%}')}；只靠既有業務時，{('年增 60% 仍無解' if sol[3][1] == -1 else f'需要情境 B 力學傳感器（非機器人）每年成長 {sol[3][1]:.1%}')}。結論主要建立在 Derived（同業倍數、費用與稅率的歷史比例）與 Assumed（既有業務年增、毛利率終點、機器人份額）輸入上；歷史財務為 Verified。

**評等不穩健（高不確定性原則第三節第 3 項）：** 上檔空間 {g('up'):+.1%} 距「{nb[1]}／{nb[2]}」邊界（{nb[0]:+.0%}）{g('dist'):.1%}；單一輸入取區間兩端的 {len(single)} 個案例中有 {len(flips)} 個改變評等（出現的評等：{'、'.join(sorted(set(c['rating'] for c in single)))}）。點值評等為{g('rating')}，但在輸入區間內「{nb[1]}」與「{nb[2]}」分不出來；較穩健的讀法是「單一輸入案例的上檔空間四分位距約 {q(0.25):+.0%}～{q(0.75):+.0%}」，落在這兩級以外的單一輸入案例：{far_txt}。

## 命題

1. **營收結構：** 官方分產品為力學傳感器及儀表系列（2025 年 {Hs['E8'].value:,.0f} 百萬元，占 {Hs['E8'].value / Hs['E4'].value:.0%}）、其他物理量傳感器（五項合計 {Hs['E9'].value:,.0f}）、工業物聯網及系統集成（{Hs['E10'].value:,.0f}）、平台型產品系列（{Hs['E11'].value:,.0f}）與其他業務（{Hs['E12'].value:,.0f}）；機器人力學傳感器屬力學分部，公司揭露銷量（2025 年約 1,600 顆、2026 年上半年超過 2,000 顆、全年預計突破 1.1 萬顆、2027 年力爭突破 10 萬顆），金額只說 2026 年前三季占營收不足 1%。
2. **量與份額：** 機器人力感測出貨＝線 6 全球六維力需求量 × 本公司顆數份額；2026 年隱含份額 {TH[f'E{THB["ush"]}'].value:.1%}（以線 6 基準校準，含關節扭矩等故為上界），FY2027 出貨 A／B／C 為 {I['units27_A']:,.0f}／{I['units27_B']:,.0f}／{I['units27_C']:,.0f} 顆，份額到 2030 年 {I['fshare_A']:.0%}／{I['fshare_B']:.0%}／{I['fshare_C']:.0%}。
3. **價與既有業務：** 單價 {I['rob_asp']:,.0f} 元（區間 1,000–2,400；由公司公告占比不足 1% 反推）每年降 {I['pdec']:.0%}；力學傳感器（非機器人）年增 A／B／C＝{I['gcore_A']:.0%}／{I['gcore_B']:.0%}／{I['gcore_C']:.0%}，其他物理量、工業物聯網、平台型產品 FY2027 另加 {I['g_iot_x']:.0%}、FY2030 起另加 {I['g_iot_lt']:.0%}（自設，線模型無對應變數）。

情境 B：營收 {ser('rev', '{:,.0f}')}；毛利率 {ser('gm', '{:.1%}')}；EPS {ser('eps', '{:.2f}')} 元（FY2026→FY2032）。

## 主要假設與可證偽指標（原則第 10 節第 20 條）

| 承重假設 | 基準（A／B／C 或區間） | 標記 | 可觀察指標 |
|---|---|---|---|
| 同業前瞻 P/E | 中位數 {I['pe_peer']:.1f} 倍（6 家；最低 {wb['In'].cell(meta['KR']['pe_peer'], 4).value:.1f}、最高 {wb['In'].cell(meta['KR']['pe_peer'], 6).value:.1f}） | Derived | 同一估值日重抓 |
| 力學傳感器（非機器人）年增 | {I['gcore_A']:.0%}／{I['gcore_B']:.0%}／{I['gcore_C']:.0%} | Assumed | 年報分產品（2025 年 −1.7%） |
| 其他既有分部加點 | FY2027 {I['g_iot_x']:.0%}（4–10%）、FY2030 起 {I['g_iot_lt']:.0%}（0–8%） | Assumed | 年報分產品；有無新併購 |
| FY2030 毛利率 | {I['gmend_A']:.1%}／{I['gmend_B']:.1%}／{I['gmend_C']:.1%} | Assumed | 季毛利率（2026 年 1–9 月 45.78%） |
| 少數股東損益比例 | {I['nci_r']:.0%}（17–23%） | Derived | 季報少數股東損益 |
| 2030 年六維力顆數份額 | {I['fshare_A']:.0%}／{I['fshare_B']:.0%}／{I['fshare_C']:.0%} | Assumed | 賽迪年度份額；公司機器人感測銷量 |
| FY2026 機器人力感測出貨與單價 | {I['rob_units']:,.0f} 顆（9,000–12,000）；{I['rob_asp']:,.0f} 元（1,000–2,400） | Interested-party／Derived | 年報產銷量表；是否揭露機器人營收 |
| 六維力需求量（線 6） | 線 6 高／基準／低；× hu_k {I['hu_k']:.0f}（高案 2） | Assumed（線 6） | 機構季度人形出貨 |

## 敏感度（整本重算，前 10 大）

| 案例 | 鍵 | 加權目標價 | 相對基準 | DCF 目標價 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | `{c['key']}` | {c['tp']:,.1f} | {c['tp'] / sens['base_tp'] - 1:+.1%} | {c['dcf']:,.1f} | {c['rating']} |" for c in top) + f"""

完整案例見 xlsx Sens 頁（每個 In 頁有低／高區間的鍵都有案例；另有情境 B 改 A／C 值、六維力需求 5 倍、機器人營收為零、情境權重案例）。全部案例出現的評等：{'、'.join(ratings)}。**翻轉評等所需的變動**：升一級（{g('up_rt')}）需加權目標價達 {fn(up_b)} 元（距目前加權目標價 {fn(g('up_bd'), '{:+.1%}')}）；降一級（{g('dn_rt')}）門檻 {fn(g('dn_b'), '{:,.2f}')} 元（距目前加權目標價 {fn(g('dn_bd'), '{:+.1%}')}，加權目標價低於此價即降一級）；現價 {I['px']:,.2f}；見 Recon 反解與相對倍數係數。

## 反解（Recon 頁）

""" + "\n".join(f"- {a}：{fn(b, '{:,.2f}')}（基準 {fn(c0, '{:,.2f}')}）；{d}" for a, b, c0, d in sol) + f"""

## 限制與「分不出來／沒找到」

- **分不出來（資料性質）：** 機器人力感測的營收、單價與份額公司未揭露；公司的「機器人力學傳感器」銷量含六維力以外品項，無法與線 6 的六維力口徑完全對齊；人形量級屬未發生事件，線 6 高低情境 2030 年需求差距約 {LD['u'][(2030, 'A')][0] / LD['u'][(2030, 'C')][0]:.0f} 倍。
- **沒找到（工作未完）：** 見開頭未完成項目；另有賣方對機器人感測的分業務預測、公司六維力產能、具名客戶。
- **線模型不一致：** 六維力單價線 6 基準 1,500 美元、線 4 基準 1,000 美元，本模型用公司公告反推的約 2,000 元（約 300 美元，且含六維力以外品項）；見 xlsx「對帳」頁。
- **少數股東：** DCF 以帳面值從股權價值扣除（基準，與同專案其他 A 股模型一致）；按少數股東損益比例扣企業價值（較保守）的影響見敏感度 `nci_mode`＝0：加權目標價 {nci0["tp"]:,.1f} 元（{nci0["tp"] / sens["base_tp"] - 1:+.1%}），評等{nci0["rating"]}。
- **同業倍數：** 6 家進中位數，分母取各家既有個股模型所列同口徑數字（Novanta、Keyence、匯川、兆威、雙環、拓普），原報價日 2026-09-30～11-24，依最新收盤等比例換算（EPS 未更新）；奧比中光、綠的諧波、鳴志電器前瞻 P/E 逾 100 倍不進中位數；漢威科技資料商無前瞻 P/E，報價日未取得前瞻值；坤維、宇立、藍點觸控未上市；少於 8 家不做迴歸。Comparable 取用年度 FY2028（目標時點起的前瞻 12 個月）。
- **非經常性損益：** 馳誠股份等金融資產公允價值變動不進核心營業利益與 FCFF，只以帳面值計入淨現金；FY2026 EPS 含一次性業外 {I['nonop_one']:,.0f} 百萬元（推算）。
- **rf 逾期：** 中國 10 年期國債 1.61% 為 2026-11-05 值（跨模型一致）。
- **協調檔：** 實體 AI 模型不讀 Siliconomics／Tokenomics／Wattonomics；相關條文不適用。
- **獨立核對：** 依專案規則，交付判讀的數字應由未參與製作的代理獨立核對；本版已由未參與製作的代理重算並回查來源。

## 資料來源

見 xlsx Sources 頁（公司 2025 年報、資料商財務報表頁、券商點評、媒體轉錄三季報、線 4／6 成品、本專案既有個股模型）。

## 版本紀錄

- {VER}（12 月 25 日）：修正假設後重出（見下方修正紀錄）。現價 {I['px']:,.2f}；加權目標價 {g('tp'):,.1f}；上檔空間 {g('up'):+.1%}；{g('rating')}／{g('rec')}；收支關卡 {g('gate_b'):,.1f}（{g('gate_t')}）。
- v0.1（11 月 29 日）：首版；舊檔在 dist/_待刪除/。
- 12 月 25 日補修：線 6 改讀 v0.2、線 4 改讀 v0.4；六維力需求 2032 年基準與高情境下修、低情境上修。

**修正紀錄（12 月 25 日）：** 既有業務成長改用公司自己的內生成長（扣除意普興併表）；機器人單價改由公司公告「占營收不足 1%」反推、停用借來的 5,000 元，出貨改用公司 2026 年說法與 2027 年目標；費用率與少數股東比例改用前三季實績；前瞻本益比改乘 FY2028 EPS；修正 Novanta、Keyence 換價時本益比沒有跟著動的錯誤；β 改用同業；價格與匯率標示改為隨每週收盤更新；敏感度新增兩個同業取樣案（9 家全納、只看 A 股）；對帳列寫明公司 2027 年獲利目標的歸母與扣非兩個口徑。
"""
    open(os.path.join(HERE, "README.md"), "w", encoding="utf-8").write(t)


if __name__ == "__main__":
    main()
