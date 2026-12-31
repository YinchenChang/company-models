# 大銀微系統 Hiwin Mikrosystem（4576.TW）個股模型 v0.1 — AI實體應用 Project（線 6 共用零組件：馬達、驅動與編碼器；主力客群為半導體與電子設備）
# 用法：python3 physical_ai/hiwin_mikro/build_hiwin_mikro.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑各項核對
# 會計年度：12 月決算，IFRS（台灣上市公司法定口徑）。金額：新台幣百萬元（NT$M）；股數：百萬股；EPS、股價：元。
# 結構：README、In、Hist、Q（產品別實績與 FY2026E）、PL（三情境：產品別營收（含機器人關節命題子列）→ 標準損益表 → 現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 多角化：實體 AI 相關（機器人關節元件）公司未揭露營收，模型以命題子列處理；評等由定位系統（半導體設備用）與全公司毛利率決定。
# 本模型適用 docs/plan/高不確定性預估工作原則.md；DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md（評價日 2026-06-30＝最近取得的資產負債表日）。
# 台股：對外不公開目標價；HTML 展示層不引用任何目標價儲存格（gen_html_json.py 以 FORBID 檢查）。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics
import re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261231"
NAME = f"{DATE}_大銀微系統個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
SAI = "stockanalysis.com Hiwin Mikrosystem income statement（資料商 S&P Global Market Intelligence 標準化口徑；最新欄為截至 2026-06-30 的近 12 個月；頁面 2026-11-29 讀取）https://stockanalysis.com/quote/tpe/4576/financials/income-statement/"
SAB = "stockanalysis.com Hiwin Mikrosystem balance sheet（最新欄 2026-06-30；頁面 2026-11-29 讀取）https://stockanalysis.com/quote/tpe/4576/financials/balance-sheet/"
SAC = "stockanalysis.com Hiwin Mikrosystem cash flow statement（頁面 2026-11-29 讀取）https://stockanalysis.com/quote/tpe/4576/financials/cash-flow-statement/"
SAS = "stockanalysis.com Hiwin Mikrosystem statistics（資料商；頁面報價日 2026-10-22，收盤 203.50）https://stockanalysis.com/quote/tpe/4576/statistics/"
MREV = "公司每月營收公告（wantgoo 轉錄；千元；頁面 2026-11-29 讀取）https://www.wantgoo.com/stock/4576/financial-statements/monthly-revenue"
CNY = "鉅亨網〈大銀法說〉Q3 獲利年增 2.6 倍、毛利率衝上 42% 創高（2026-11-11）https://news.cnyes.com/news/id/6658644"
CTE = "工商時報：大銀微系統前三季 EPS 達 4.06 元 創歷史新高（2026-11-11）https://www.ctee.com.tw/news/20261111701635-430501"
FUG = "富果直送：大銀微系統法說會重點內容備忘錄（2026-11-11；由法說錄音以 AI 整理，數字須對照公司文件）https://blog.fugle.tw/post/earnings-call-4576-2026-11-11"
UAN = "優分析：大銀微系統毛利率衝上 42.4%，為何公司估下一季 40% 上下（2026-11-11）https://uanalyze.com.tw/articles/6874359147"
UA9 = "優分析（鉅亨網轉載）：營收創高只是表面，大銀微這波真的不一樣（2026-09-10；含市場平均預期）https://news.cnyes.com/news/id/6603964"
UDN = "經濟日報：大銀微系統 3 月營收 3.21 億元（2026-04-07；法人說法）https://money.udn.com/money/story/5607/9427303"
SFL = "股感 Stockfeel 大銀微系統財務頁（累計毛利率、營業利益率、稅後淨利率；頁面 2026-11-29 讀取）https://www.stockfeel.com.tw/financial/?stock=4576"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
TWRF = "台灣 10 年期公債殖利率 1.98%（2026-11-04；與本專案上銀、達明模型同一取值，跨模型一致；逾期）"
DAMO = "Damodaran 國家風險溢酬（2026-01-05）：台灣 0.78%（與本專案台股模型同值）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整（立場：中立彙整，但來源為賣方或公司）"
SELL = "賣方分析師（立場：券商研究與交易關係）"
OWN = "本專案其他個股模型（立場：內部估計，不是市場共識）"
L6 = "physical_ai/lines/components/dist/20261116_共用零組件單位經濟_v0.1.xlsx"

# ---------------- 線 6 取數（下游取數頁沒有馬達與伺服驅動列，改讀同一成品「計算」頁第 5 節市場規模） ----------------
def line_vals():
    wb = openpyxl.load_workbook(os.path.join(ROOT, L6), data_only=True); ws = wb["計算"]
    out = {}; code = None; yc = {}
    for r in range(1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str) and re.match(r"^\d+(\.\d+)?[\s.]", a):   # 任何節標題都先重設，只有第 5 節市場規模才取數
            code = None
            if a.startswith("5.") and "市場規模" in a:
                code = "lo" if "低情境" in a else "base" if "基準情境" in a else "hi" if "高情境" in a else None
            continue
        if code and a == "鍵":
            yc = {ws.cell(r, c).value: c for c in range(3, 11) if isinstance(ws.cell(r, c).value, int)}
        if code and a in ("FM", "SD"):
            for y, c in yc.items():
                out[(code, a, y)] = (ws.cell(r, c).value, f"{openpyxl.utils.get_column_letter(c)}{r}")
    wd = wb["下游取數"]; ds = {}
    for r in range(1, wd.max_row + 1):
        k = wd.cell(r, 1).value
        if isinstance(k, str): ds[k] = (wd.cell(r, 2).value, wd.cell(r, 3).value, wd.cell(r, 4).value, r)
    return out, ds
LV, LDS = line_vals()
LSC = {"A": ("hi", "高"), "B": ("base", "基準"), "C": ("lo", "低")}

# ---------------- In 列 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源1, 來源2／說明, 來源誘因)
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

sec("A. FY2026 錨點：前三季實績（2026-11-11 董事會通過第三季財報）＋第四季（10 月營收實績＋11、12 月假設）")
inp("rev_9m", "前三季合併營收（2026 年 1–9 月）", "NT$M", None, 3097.628, None, "Verified", MREV + "：1–9 月累計 3,097,628 千元", "第三季財報 30.96–30.97 億元（" + CNY + "；" + CTE + "）")
inp("rev_oct", "2026 年 10 月合併營收", "NT$M", None, 410.282, None, "Verified", MREV + "：410,282 千元（月減 3.96%、年增 68.74%）", "1–10 月累計 3,507,910 千元")
inp("qtr_adj", "11、12 月平均月營收相對 10 月的增減", "%", -0.10, 0.0, 0.08, "Assumed", "基準＝維持 10 月水準；8、9 月各約 427（" + MREV + "）", "高＝回到 8、9 月水準再略增；低＝年底客戶驗收遞延。定位平台交期約 3 個月、能見度 5–6 個月（" + FUG + "）")
inp("rev_3q", "第三季合併營收（2026 年 7–9 月）", "NT$M", None, 1218.0, None, "Verified", CNY + "：12.18 億元（季增 19%、年增 77%）", "月營收合計 1,221.060（" + MREV + "）；差異為月公告與財報口徑")
inp("gm_3q", "第三季毛利率", "%", None, 0.424, None, "Verified", CNY + "：42.4%（季增 5.3、年增 8.7 個百分點）", "工商時報寫 44%（" + CTE + "），與其他三個來源不符，採 42.4%")
inp("op_3q", "第三季營業利益", "NT$M", None, 296.0, None, "Verified", CTE + "：2.96 億元", "營業利益率 24.3%、營業費用率 18.1%（" + UAN + "）")
inp("gm_9m", "前三季毛利率（累計）", "%", None, 0.397, None, "Verified", SFL + "：2026 年 9 月累計 39.7%", "由季資料驗算：第一季 39.01%、上半年 37.97%、第三季 42.4% → 39.7%（Derived 相符）；財報原文未直接讀取")
inp("op_9m", "前三季營業利益", "NT$M", None, 622.0, None, "Verified", CTE + "：6.22 億元", "營業利益率 20.07%（" + SFL + "）")
inp("nim_9m", "前三季稅後淨利率（含非控制權益）", "%", None, 0.1725, None, "Verified", SFL + "：2026 年 9 月累計 17.25%", "乘以前三季營收＝合併稅後淨利約 534；與歸屬母公司 487 的差為非控制權益（Derived）。口徑為本模型判讀：富果備忘錄的第三季 21.1% 是歸屬母公司口徑")
inp("ni_9m", "前三季歸屬母公司淨利", "NT$M", None, 487.0, None, "Verified", CNY + "：4.87 億元（年增 222%）", "第三季 2.57 億元")
inp("eps_9m", "前三季每股盈餘", "元", None, 4.06, None, "Verified", CNY + "：4.06 元；第三季 2.14 元", "去年同期 1.26 元（" + CTE + "）；只作對照，不進模型")
inp("gm_qtr4", "第四季毛利率", "%", 0.38, 0.40, 0.424, "Interested-party", FUG + "：公司稱第四季與 2027 年毛利率約 40% 上下", "低＝上半年水準；高＝第三季水準。優分析評語：42.4% 應視為高檔而非新起點（" + UAN + "）", CO)
inp("opex_qadj", "第四季營業費用相對第三季的增減", "%", -0.05, 0.0, 0.10, "Assumed", "第三季營業費用＝毛利 − 營業利益＝約 220（Derived）", "高＝年終獎金與研發認列增加")
inp("tax_fy26", "FY2026 有效稅率", "%", 0.14, 0.163, 0.20, "Assumed", "截至 2026-06-30 近 12 個月 16.31%、FY2025 13.73%、FY2024 20.71%（" + SAI + "）", "前三季稅前利益與所得稅未取得（未讀財報原文）；本列決定前三季業外與稅的拆分，前三季稅後淨利不受影響")
inp("mix_plat", "FY2026 定位系統占合併營收", "%", 0.57, 0.59, 0.61, "Derived", CTE + "：前三季微米及奈米級定位平台 60%、精密運動元件 40%", "第三季高階 Stage 58%、元件 41%、其他 1%（" + UAN + "）；基準取兩者之間")
inp("mix_oth", "FY2026 其他占合併營收", "%", None, 0.01, None, "Derived", UAN + "：第三季其他產品 1%", "")
inp("da_fy26", "FY2026 折舊攤銷", "NT$M", 175.0, 185.0, 195.0, "Derived", SAC + "：截至 2026-06-30 近 12 個月折舊 180.77＋其他攤銷 4.01", "FY2025 166.16＋4.33")
inp("capex_fy26", "FY2026 資本支出（含無形資產）", "NT$M", 100.0, 130.0, 200.0, "Assumed", SAC + "：截至 2026-06-30 近 12 個月 98.86＋無形資產 7.22", "2026 年兩階段擴產（定位平台產能目標增加逾五成；" + UA9 + "）；全年金額未取得")
inp("divd_fy26", "2026 年發放之每股現金股利（FY2025 盈餘分配）", "元", None, 0.80, None, "Verified", SAI + "：FY2025 每股股利 0.800", "截至 2026-06-30 近 12 個月現金流量表的股利支付仍為 23.96（＝FY2024 的 0.2 元），故 0.8 元於評價日之後發放（Derived）")

sec("B. 微米與奈米級定位系統（定位平台；半導體量測、先進封裝、矽光子檢測設備用）營收年增")
GTXT = {
    "gpln": ("FY2027", "定位系統", (0.35, 0.20, -0.05), (0.05, 0.35), "第三季定位平台營收年增 101%；第三季年化已比 FY2026 全年高約一成；第二階段擴產 2027 年 2 月底至 3 月中完成、4 月起貢獻營收；矽光子檢測平台訂單能見度到 2027 年中（" + FUG + "）"),
    "gplm": ("FY2028", "定位系統", (0.20, 0.10, -0.10), (0.0, 0.20), "無公司指引（未取得）；半導體設備循環：FY2023 合併營收曾年減 32.8%（" + SAI + "）"),
    "gpll": ("FY2029–FY2032", "定位系統", (0.09, 0.06, 0.02), (0.03, 0.09), "公司引用：全球精密運動元件及定位平台市場 2032 年 280 億美元、年複合成長 6.83%（" + CNY + "；出處機構未說明）"),
    "gcpn": ("FY2027", "元件核心", (0.15, 0.08, -0.08), (0.0, 0.15), "第三季元件營收年增 49%；元件訂單能見度約 3 個月；2026-04 起部分產品漲價 5–10%（" + UDN + "）；工具機等傳統需求尚未全面復甦（" + UA9 + "）"),
    "gcpm": ("FY2028", "元件核心", (0.10, 0.05, -0.05), (0.0, 0.10), "無公司指引（未取得）"),
    "gcpl": ("FY2029–FY2032", "元件核心", (0.06, 0.04, 0.01), (0.02, 0.06), "公司長期目標：元件占營收 45–50%（" + FUG + "）；本模型基準未假設占比回升"),
}
for f, (yl, who, vs, rng, note) in GTXT.items():
    for s, v in zip(SC, vs):
        lo, hi = rng if s == "B" else (None, None)
        inp(f"{f}_{s}", f"情境 {s}：{who}營收年增 {yl}", "%/年", lo, v, hi, "Assumed", note if s == "B" else "A／C 依 B 上下設定；C 反映半導體設備循環下行", "", "")
inp("g_oth", "其他營收年增（FY2027 起）", "%/年", -0.05, 0.0, 0.05, "Assumed", "占營收約 1%，內容未取得", "")

sec("C. 命題模組：機器人關節元件（精密運動及控制元件之下的子列）＝線 6 無框力矩馬達＋伺服驅動市場（五線歸因）× 匯率 × 可及比例 × 大銀微份額")
for y in range(2027, 2033):
    for s in SC:
        code, nm = LSC[s]
        fm, sd = LV[(code, "FM", y)], LV[(code, "SD", y)]
        inp(f"jmkt_fy{str(y)[2:]}_{s}", f"情境 {s}：無框力矩馬達＋伺服驅動市場規模 {y}（線 6；{nm}情境）", "US$M", None, f"={fm[0]!r}+{sd[0]!r}", None, "Derived",
            f"{L6} 計算!{fm[1]}（無框力矩馬達）＋計算!{sd[1]}（伺服驅動）", "五線歸因口徑（工業機器人含協作、人形、AMR、車用），不含半導體設備與工具機；該成品「下游取數」頁沒有馬達與伺服驅動列，改讀「計算」頁同一數字")
inp("fx_usd", "美元兌新台幣", "元", None, 33.0263, None, "Verified", YCL + "：TWD=X 2026-11-20 33.0263", "只用於機器人關節命題子列的換算")
inp("acc_k", "可及市場比例（非中國供應鏈）", "%", 0.30, 0.40, 0.50, "Analogy", "類比對象：本專案上銀模型（physical_ai/hiwin）非中國供應鏈比例 40%", "口徑差異：上銀為行星滾柱絲杠，本列為馬達與驅動；中國本土馬達廠成本較低，實際可及比例可能更低")
for s, v, lo, hi, note in (("A", 0.005, None, None, "樂觀：取得機器人關節用無框力矩馬達或驅動器的量產訂單（線 6 市場同時取高情境）"),
                           ("B", 0.0025, 0.0, 0.005, "基準：公司未揭露機器人營收，未見人形或關節訂單證據（未找到）；取接近零的小值，視為選擇權"),
                           ("C", 0.0, None, None, "保守：沒有切入")):
    inp(f"rshare_{s}", f"情境 {s}：大銀微在可及市場的份額（FY2027–FY2032）", "%", lo, v, hi, "Assumed", note, "與線模型無對應變數（線 6 份額頁：無框馬達、伺服驅動主要廠份額未取得，未列大銀微）")

sec("D. 損益結構（IFRS；毛利率在公司層設定，公司不揭露產品別毛利）")
for s, v, lo, hi, note in (("A", 0.42, None, None, "樂觀：維持第三季水準（42.4%），高階 Stage 占比續升"),
                           ("B", 0.40, 0.38, 0.42, "基準：公司稱第四季與 2027 年約 40% 上下，並表示實際仍受產品組合影響（" + FUG + "；" + UAN + "）"),
                           ("C", 0.365, None, None, "保守：回到 FY2025 水準 36.5%（" + SAI + "）；FY2023–24 為 30.8%–31.0%")):
    inp(f"gmr_{s}", f"情境 {s}：毛利率（FY2027 起）", "%", lo, v, hi, "Interested-party" if s == "B" else "Assumed", note, "毛利率歷史：FY2021 34.1%、FY2022 34.6%、FY2023 30.8%、FY2024 31.0%、FY2025 36.5%、2026 前三季 39.7%", CO if s == "B" else "")
inp("opex_el", "營業費用對營收的彈性（費用年增 ÷ 營收年增；FY2027 起）", "x", 0.30, 0.45, 0.70, "Assumed", "FY2025：費用 +2.9%、營收 +20.4%（彈性約 0.14）；FY2026E：費用約 +24%、營收約 +59%（約 0.4；含獎金）（" + SAI + "）",
    "公司指出瓶頸在工程師人力（" + FUG + "），人事費用可能加快")
inp("nonop", "業外收支淨額（FY2027 起每年；FY2026 第四季取四分之一）", "NT$M", -30.0, 10.0, 40.0, "Assumed", "截至 2026-06-30 近 12 個月：利息費用 −22.17、利息與投資收入 +30.18、其他 +11.65、匯兌 −7.18（" + SAI + "）",
    "匯兌損益歷年 −48.84～+77.2，基準不預測匯兌；第三季匯兌利益約 22（" + CTE + "）")
inp("tax_w", "有效稅率（FY2027 起；NOPAT 亦用）", "%", 0.14, 0.17, 0.20, "Assumed", "FY2022 16.71%、FY2023 9.27%、FY2024 20.71%、FY2025 13.73%（" + SAI + "）", "台灣營利事業所得稅率 20%，研發投資抵減使實際稅率較低")
inp("mi_r", "非控制權益占合併稅後淨利", "%", 0.06, 0.0885, 0.12, "Derived", "2026 前三季：（3,097.628 × 17.25% − 487）÷（3,097.628 × 17.25%）＝8.85%", "FY2025 7.2%、FY2024 33.3%、FY2023 87.0%（獲利低時占比高；" + SAI + "）；子公司名稱與持股未取得。用於損益；DCF 權益橋基準以帳面值扣除，占比扣法只在敏感度案例（nci_m＝1）使用")

sec("E. 現金流與股東回饋")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.035, 0.040, 0.050, "Assumed", "FY2026E 約 185 ÷ 4,328 ＝ 4.3%；FY2025 6.3%（" + SAC + "）", "新竹鳳山新廠與無塵室擴充陸續提列")
inp("capex_fy27", "FY2027 資本支出", "NT$M", 120.0, 135.0, 150.0, "Interested-party", FUG + "：公司估 2027 年資本支出 1.2–1.5 億元", "基準取中點", CO)
inp("fc_cx", "資本支出 ÷ 營收（FY2028 起）", "%", 0.025, 0.035, 0.060, "Assumed", "FY2025 3.3%（82.27＋7.41）；FY2024 24.8%（新廠）；FY2023 14.0%（" + SAC + "）", "公司指引 2027 年約為營收的 2.5–3%")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.30, 0.40, 0.50, "Derived", "2026-06-30：（應收 727.37＋存貨 1,290 − 應付 692.56）÷ 近 12 個月營收 3,323 ＝ 39.9%；2025-12-31 40.8%（" + SAB + "）", "")
inp("pay_r", "配息率（當年發放股利 ÷ 前一年度歸屬母公司淨利；FY2027 起）", "%", 0.30, 0.40, 0.60, "Assumed", "FY2025 盈餘 0.8 ÷ 2.01 ＝ 40%；FY2024 0.2 ÷ 0.51 ＝ 39%（" + SAI + "）", "進收支關卡與目標時點前的期間股利；公司股利政策原文未取得")

sec("F. 估值輸入（評價日 2026-06-30＝最近取得的資產負債表日；目標時點 2027-11-20）")
inp("px", "股價（2026-11-20 收盤）", "元", None, 147.5, None, "Verified", YCL + "：4576.TW 2026-11-20 收盤 147.5", "未還原股利。2026-11-12 收盤 213.5（法說後高點），之後六個交易日回落 31%")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_v", "評價日股數（流通在外普通股）", "百萬股", None, 119.8, None, "Verified", SAB + "：119.8 百萬股（股本 1,198）", "資料商稀釋加權平均約 120（員工酬勞影響約 0.1%）；無可轉債與庫藏股資訊（未取得）")
inp("cash_v", "現金及約當現金（2026-06-30）", "NT$M", None, 871.83, None, "Verified", SAB, "2026-09-30 資產負債表未取得")
inp("sti_v", "短期投資（2026-06-30）", "NT$M", None, 347.52, None, "Verified", SAB, "")
inp("debt_v", "有息負債（2026-06-30；短期 100＋一年內到期 115.97＋長期 1,059＋租賃 7.42）", "NT$M", None, "=100+115.97+1059+7.42", None, "Verified", SAB + "：有息負債合計 1,282", "")
inp("lti_v", "長期投資（2026-06-30 帳面）", "NT$M", None, 295.76, None, "Verified", SAB + "：Long-Term Investments 295.76", "內容未取得（FY2023 起與短期投資同時增加，推定為金融資產）")
inp("inv_k", "長期投資計入比例", "x", 0.0, 1.0, None, "Assumed", "基準全額計入帳面；內容未取得", "低案 0＝不計")
inp("eq_bv", "歸屬母公司權益（2026-06-30）", "NT$M", None, 4291.0, None, "Verified", SAB + "：Total Common Equity 4,291", "只作對照，不進模型")
inp("nci_bv", "非控制權益帳面值（2026-06-30）", "NT$M", None, 386.96, None, "Verified", SAB + "：Minority Interest 386.96", "DCF 權益橋基準以帳面值扣除（統一口徑）")
inp("nci_m", "非控制權益扣法（0＝帳面值；1＝占稅後淨利比 ×（EV＋淨現金與投資＋Stub））", "x", None, 0.0, 1.0, "Assumed", "基準 0：以帳面值扣除（獨立核對 2026-11-30 依統一口徑更正）", "高案 1＝原扣法（占比 × 股權前價值），只作敏感度")
inp("stub_frac", "Stub 期（2026-06-30 → 2026-12-31）占 FY2026 FCFF 比例", "年", None, "=(DATE(2026,12,31)-DATE(2026,6,30))/365", None, "Derived", "", "Stub FCFF＝FY2026 FCFF × stub_frac（下半年獲利高於上半年，偏保守）")
inp("rf", "無風險利率（台灣 10 年期公債）", "%", None, 0.0198, None, "Verified", TWRF, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "台灣國家風險溢酬", "%", None, 0.0078, None, "Verified", DAMO, "")
inp("beta", "β（大銀微 5 年 β 與同業中位數，各自 Blume 調整後取中位數）", "x", "=E{r}-0.3", "=MEDIAN(0.67*1.06+0.33,0.67*1.08+0.33)", "=E{r}+0.3", "Derived",
    SAS + "：大銀微 5 年 β 1.06；同業中位數 1.08（Fanuc 0.98、安川 1.24、上銀 1.08；physical_ai/hiwin 成品 Comps 頁，經 physical_ai/techman 模型引述）", "Blume 0.67β＋0.33；敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本", "%", None, "=22.17/1282", None, "Derived", SAI + "：近 12 個月利息費用 22.17 ÷ 有息負債 1,282", "")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "rf 低於上限時高案與基準相同")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（基準 0；Sens 用 −1pt／+2pt）", "pt", -0.01, 0.0, 0.02, "Assumed", "檢驗結論對折現率的依賴", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, "=(tp_date-DATE(2026,6,30))/365", None, "Derived", "2026-06-30 → 2027-11-20", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業前瞻 P/E）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺大銀微對同業的歷史前瞻 P/E 比值）", "第 10 節第 18 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 同業前瞻 P/E（2026-11-20 收盤 ÷ 該同業在本專案個股模型情境 B 的 FY2027 EPS；Comparable 乘目標時點起 12 個月 EPS）")
PEERS = [("pe_hiwin", "上銀 2049（線性傳動；同集團）", 242.5, 12.04, "physical_ai/hiwin 成品 PL 頁情境 B FY2027E EPS 12.04 元（該模型 README 未直接列 EPS；physical_ai/techman/README.md 引述同值）"),
         ("pe_thk", "THK 6481（線性導軌）", 4249.0, 418.0, "physical_ai/thk/README.md 持續營業 EPS FY2027 418 日圓（12 月期）"),
         ("pe_yask", "安川電機 6506（伺服、運動控制）", 3180.0, 193.79, "physical_ai/yaskawa 成品 PL 頁情境 B FY2027E 基本 EPS 193.79 日圓（該模型 README 未列 EPS；physical_ai/techman/README.md 引述同值；2 月期）"),
         ("pe_inov", "匯川技術 300124（伺服、驅動）", 52.66, 2.25, "physical_ai/inovance/README.md 情境 B EPS FY2027 2.25 元人民幣"),
         ("pe_fanuc", "Fanuc 6954（機器人、CNC）", 5047.0, 287.8, "physical_ai/fanuc/README.md「FY2027 情境 B … EPS 287.8」（3 月期）"),
         ("pe_smc", "SMC 6273（氣動元件；半導體設備用）", 55300.0, 3828.0, "physical_ai/smc/README.md EPS FY2027 3,828 日圓（3 月期）"),
         ("pe_keyence", "Keyence 6861（感測與量測）", 14025.0, 547.0, "physical_ai/keyence/README.md EPS（分割後）FY2027 547 日圓（3 月期；收盤為分割調整後）"),
         ("pe_nab", "Nabtesco 6268（精密減速機）", 3105.0, 221.0, "physical_ai/nabtesco/README.md EPS FY2027 221 日圓（12 月期）")]
for k, lab, p, e, src in PEERS:
    inp(k, f"前瞻 P/E：{lab}", "x", None, f"={p}/{e}", None, "Derived", f"2026-11-20 收盤 {p:,.2f}（{YCL}）÷ 模型情境 B EPS {e:,.2f}（{src}）",
        "分母口徑：本專案模型情境 B EPS（同口徑；不是賣方共識）；會計口徑：IFRS 或日本基準、中國會計準則（P/E 為股權口徑）；各家會計年度月份不同", OWN)
PEV = [p / e for _k, _l, p, e, _s in PEERS]
PE_MED = statistics.median(PEV)
inp("pe_med", "同業前瞻 P/E 中位數（8 家；進 Comparable）", "x", round(min(PEV), 2), "=MEDIAN(" + ",".join(k for k, *_ in PEERS) + ")", round(max(PEV), 2), "Derived",
    "8 家中位數。未納入：哈默納科 6324（40 倍）、鳴志 603728（114 倍）、綠的諧波（離群，市場給人形選擇權溢價）；Novanta、Regal Rexnord（其模型以調整後 EPS 為主，口徑不同）；達明 4585（獲利含大額利息收入）",
    "低＝同業最低（THK）；高＝同業最高（Keyence）；8 家，不做迴歸；子群（純展示）見 Val 頁")
inp("cons_pe", "資料商前瞻 P/E（2026-10-22 頁面；第三季財報前）", "x", None, 32.30, None, "Interested-party", SAS + "：Forward P/E 32.30（收盤 203.50）", "只作對照，不進模型；隱含未來 12 個月共識 EPS 約 6.30 元（Derived）；財報前，只作歷史對照", SELL)
inp("cons_tp", "賣方平均目標價（2 位；資料商 2026-10-22 頁面，第三季財報前）", "元", None, 273.0, None, "Interested-party", SAS + "：273.00、共識 Buy（2 位分析師）", "只作對照，不進模型；財報前，只作歷史對照", SELL)
inp("cons_rev26", "市場平均預期 FY2026 營收（2026-09-10 報導）", "NT$M", None, 3986.0, None, "Interested-party", UA9 + "：約 39.86 億元；市場預估全年毛利率 39.82%", "只作對照，不進模型；財報前", SELL)


def nu(t):
    """含「未取得」的說明文字不放網址（HTML 自含，網址見 Sources 頁）。"""
    return re.sub(r"https?://[^\s；）)]+", "（網址見 Sources 頁）", t) if isinstance(t, str) and "未取得" in t else t


FAM = ([("gpln", "定位系統營收年增 FY2027"), ("gplm", "定位系統營收年增 FY2028"), ("gpll", "定位系統營收年增 FY2029–FY2032"),
        ("gcpn", "元件核心營收年增 FY2027"), ("gcpm", "元件核心營收年增 FY2028"), ("gcpl", "元件核心營收年增 FY2029–FY2032")] +
       [(f"jmkt_fy{str(y)[2:]}", f"無框力矩馬達＋伺服驅動市場規模 {y}（線 6；A＝高、B＝基準、C＝低；百萬美元）") for y in range(2027, 2033)] +
       [("rshare", "大銀微在可及市場的份額（機器人關節命題）"), ("gmr", "毛利率（FY2027 起）")])

SEGS = [("plat", "微米與奈米級定位系統"), ("comp", "精密運動及控制元件"), ("oth", "其他")]


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額新台幣百萬元、股數百萬股、EPS 與股價為元"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未取得」"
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
    H["A1"] = "Hist — 歷史財務（年度；新台幣百萬元；12 月決算，IFRS）。公式只引用本頁（定義名稱 h_*）；數字取自資料商轉錄的公司財報（年報原文未直接讀取），營收 FY2024、FY2025 取公司月營收公告累計"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    NA = "未取得"
    HR = [("h_rev", "營收", 2170.0, 2253.713, 2714.379, "Verified", MREV + "（FY2024、FY2025 全年累計）；FY2023 " + SAI + "（百萬元整數）"),
          ("h_gp", "毛利", 668.43, 699.42, 990.95, "Verified", SAI),
          ("h_cogs", "營業成本", "=B3-B4", "=C3-C4", "=D3-D4", "Derived", "營收 − 毛利（資料商營業成本為整數 1,502／1,554／1,723）"),
          ("h_sga", "推銷及管理費用", 362.05, 367.70, 393.92, "Verified", SAI),
          ("h_rd", "研究發展費用", 280.30, 280.53, 272.80, "Verified", SAI),
          ("h_opex", "營業費用", "=B6+B7", "=C6+C7", "=D6+D7", "Derived", "推銷及管理＋研發；資料商合計 642.35／648.22／666.71（FY2025 差 0.01 為捨入）"),
          ("h_op", "營業利益", "=B4-B8", "=C4-C8", "=D4-D8", "Derived", "毛利 − 營業費用；與資料商 26.08／51.20／324.24 相符"),
          ("h_pbt", "稅前利益", 43.29, 114.69, 301.30, "Verified", SAI),
          ("h_nonop", "業外收支淨額（稅前 − 營業利益）", "=B10-B9", "=C10-C9", "=D10-D9", "Derived", "FY2025：利息費用 −15.40、利息與投資收入 +27.15、匯兌 −48.84、其他 +14.15"),
          ("h_tax", "所得稅", 4.01, 23.75, 41.38, "Verified", SAI),
          ("h_cont", "稅後淨利（含非控制權益）", "=B10-B12", "=C10-C12", "=D10-D12", "Derived", "稅前 − 所得稅；資料商 39.28／90.94／259.92"),
          ("h_nci", "非控制權益淨利", 34.18, 30.29, 18.60, "Verified", SAI + "：Minority Interest in Earnings"),
          ("h_ni", "歸屬母公司淨利", 5.10, 60.65, 241.33, "Verified", SAI),
          ("h_eps", "基本 EPS（元）", 0.04, 0.51, 2.01, "Verified", SAI),
          ("h_da", "折舊攤銷", "=173.72+7.77", "=168.97+6.41", "=166.16+4.33", "Verified", SAC + "：折舊攤銷＋其他攤銷"),
          ("h_cx", "資本支出（含無形資產）", "=300.02+2.84", "=550.44+8.66", "=82.27+7.41", "Verified", SAC),
          ("h_div", "現金股利支付", 119.80, 11.98, 23.96, "Verified", SAC + "：Common Dividends Paid"),
          ("h_seg_plat", "微米與奈米級定位系統 營收", NA, NA, NA, "Derived", "年度產品別金額未取得（年報未讀取）。旁證：2025 年精密定位平台營收占比突破五成（" + UDN + "）；股感頁面列元件 54.4%、定位系統 44.6%、其他 1%（年度未標示，不採用）"),
          ("h_seg_comp", "精密運動及控制元件 營收", NA, NA, NA, "Derived", "同上（未取得）"),
          ("h_seg_oth", "其他 營收", NA, NA, NA, "Derived", "同上（未取得）")]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, nu(src))
        dn(k + "_23", f"Hist!$B${i}"); dn(k + "_24", f"Hist!$C${i}"); dn(k + "_25", f"Hist!$D${i}")
    hx = 3 + len(HR) + 1
    H.cell(hx, 1, "FY2022 對照：營收／歸屬母公司淨利（只用於 FY2023 年增率）")
    H.cell(hx, 2, 3228.0).font = BLUE; H.cell(hx, 3, 326.94).font = BLUE; H.cell(hx, 5, "Verified"); H.cell(hx, 6, SAI)
    dn("h_rev_22", f"Hist!$B${hx}"); dn("h_ni_22", f"Hist!$C${hx}")
    H.column_dimensions["A"].width = 44

    # ---------------- PL 列定義（先定義，Q 頁要引用） ----------------
    KEYS = ["anc", "s_plat", "s_core", "s_robo", "seg_comp", "s_oth", "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "opexr", "op", "opm", "fin", "pbt", "tax", "cont", "nci", "ni", "nim",
            "sh", "eps", "nig", "da", "cx", "dwc", "fcff", "div", "fcfad", "jmkt", "robsh", "platsh"]
    LAB = ["FY2026 合併營收錨點（前三季實績＋10 月實績＋11、12 月假設）", "營收：微米與奈米級定位系統（產品別）", "營收：元件核心（精密運動及控制元件子列；工業循環）",
           "營收：機器人關節元件（精密運動及控制元件子列；命題模組）", "營收：精密運動及控制元件（產品別）", "營收：其他（產品別）",
           "營收（合併）", "檢查：產品別合計 − 合併營收", "檢查：子列合計 − 精密運動及控制元件", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用（推銷、管理、研發）", "營業費用率",
           "營業利益", "營業利益率", "業外：業外收支淨額（其他收入淨額）", "稅前利益", "所得稅", "稅後淨利（含非控制權益）", "非控制權益淨利", "稅後淨利（歸屬母公司）", "淨利率",
           "股數（百萬股）", "EPS（基本，元）", "淨利年增率", "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "股利（當年發放）",
           "自由現金流扣股利（收支關卡用）", "參考：線 6 無框力矩馬達＋伺服驅動市場（百萬美元）", "參考：機器人關節元件占合併營收", "參考：定位系統占合併營收"]
    PR = {}; rr = 3
    for s in SC:
        b = rr + 2; PR[s] = {k: b + i for i, k in enumerate(KEYS)}; PR[s]["hdr"] = rr + 1; rr = b + len(LAB) + 2

    # ---------------- Q（產品別：實績與 FY2026E） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 產品別營收（公司年報與法說的產品分類：微米與奈米級定位系統、精密運動及控制元件、其他）：第三季實績、去年同期與 FY2026E（新台幣百萬元）。金額＝公司法說揭露的占比 × 合併營收（Derived）；財報應報導部門資訊原文未取得"
    hdr(Q, 2, ["項目", "3Q25", "3Q26", "FY2026E（模型情境 B）", "標記", "來源", "來源誘因"])
    Q["A3"] = "微米與奈米級定位系統 營收"; Q["B3"] = "=0.51*B8"; Q["C3"] = "=0.58*C8"; Q["D3"] = f"=PL!F{PR['B']['s_plat']}"
    Q["A4"] = "精密運動及控制元件 營收"; Q["B4"] = "=C4/1.49"; Q["C4"] = "=0.41*C8"; Q["D4"] = f"=PL!F{PR['B']['seg_comp']}"
    Q["A5"] = "子列：元件核心（工業循環）"; Q["B5"] = "未揭露"; Q["C5"] = "未揭露"; Q["D5"] = f"=PL!F{PR['B']['s_core']}"
    Q["A6"] = "子列：機器人關節元件（命題）"; Q["B6"] = "未揭露"; Q["C6"] = "未揭露"; Q["D6"] = f"=PL!F{PR['B']['s_robo']}"
    Q["A7"] = "其他 營收"; Q["B7"] = "=B8-B3-B4"; Q["C7"] = "=0.01*C8"; Q["D7"] = f"=PL!F{PR['B']['s_oth']}"
    Q["A8"] = "合併營收"; Q["B8"] = "=229.160+215.558+244.539"; Q["C8"] = "=rev_3q"; Q["D8"] = f"=PL!F{PR['B']['rev']}"
    for c in "BC": Q[f"{c}8"].font = BLUE
    Q["A9"] = "檢查：分部合計 − 合併營收（應為 0）"
    for c in "BCD": Q[f"{c}9"] = f"=ROUND({c}3+{c}4+{c}7-{c}8,3)"
    Q["A10"] = "定位系統占合併營收"
    for c in "BCD": Q[f"{c}10"] = f"={c}3/{c}8"; Q[f"{c}10"].number_format = "0.0%"
    Q["A11"] = "定位系統營收年增（3Q26 對 3Q25）"; Q["C11"] = "=C3/B3-1"; Q["C11"].number_format = "0.0%"
    src_q = {3: "第三季定位系統（高階 Stage）占 58%、年增 101%，去年同期占 51%（" + UAN + "）", 4: "第三季元件占 41%、年增 49%（" + UAN + "）；3Q25＝3Q26 ÷ 1.49",
             5: "公司不揭露機器人應用占元件營收的比重", 6: "公司未揭露；模型自 FY2027 起以命題模組推導，FY2026 設為零", 7: "第三季其他 1%；3Q25 為殘差（三項占比各自四捨五入，殘差可能偏離）",
             8: "3Q25＝2025 年 7–9 月月營收合計（" + MREV + "）；3Q26 取財報 12.18 億元", 9: "由占比推得，核對列恆為零；產品別金額原文未取得", 10: "金額 ÷ 合併營收", 11: "與公司所稱年增 101% 對照（占比四捨五入造成差異）"}
    for i in range(3, 12):
        Q.cell(i, 5, "Derived"); Q.cell(i, 6, nu(src_q[i]))
    Q.column_dimensions["A"].width = 46; Q.column_dimensions["F"].width = 70

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：產品別營收（定位系統、元件核心、機器人關節命題子列、其他）→ 標準損益表（IFRS）→ 現金流（新台幣百萬元；FY2023–FY2025 實績、FY2026＝前三季實績＋第四季假設、FY2027 起模型）"
    for s in SC:
        R = PR[s]; b = R["anc"]
        P.cell(R["hdr"] - 1, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, R["hdr"], ["項目", "說明"] + [f"FY{y}" for y in YRS])
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            segsum = f"{cell('s_plat')}+{cell('seg_comp')}+{cell('s_oth')}"
            yy = str(y)[2:]
            if y <= 2025:
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("opex", "opex"), ("op", "op"), ("fin", "nonop"), ("pbt", "pbt"), ("tax", "tax"), ("cont", "cont"),
                              ("nci", "nci"), ("ni", "ni"), ("eps", "eps"), ("da", "da"), ("cx", "cx"), ("div", "div"), ("s_plat", "seg_plat"), ("seg_comp", "seg_comp"), ("s_oth", "seg_oth")):
                    w(k, f"=h_{hk}_{yy}")
                w("anc", "—"); w("s_core", "未揭露"); w("s_robo", "未揭露"); w("jmkt", "—"); w("robsh", "未揭露")
                w("gm", f"={cell('gp')}/{cell('rev')}"); w("opexr", f"={cell('opex')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}")
                w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", "=sh_v")
                w("chk1", f'=IF(ISNUMBER({cell("s_plat")}),ROUND({segsum}-{cell("rev")},3),"未取得")'); w("chk2", "未取得")
                w("platsh", f'=IF(ISNUMBER({cell("s_plat")}),{cell("s_plat")}/{cell("rev")},"未取得")')
                if y == 2023:
                    w("gr", f"={cell('rev')}/h_rev_22-1"); w("nig", f"={cell('ni')}/h_ni_22-1")
                else:
                    w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M\")")
                    w("dwc", "—"); w("fcff", "—"); w("fcfad", "—")
                if y == 2023:
                    w("dwc", "—"); w("fcff", "—"); w("fcfad", "—")
                continue
            if y == 2026:
                w("anc", "=rev_9m+rev_oct*(1+2*(1+qtr_adj))")
                w("s_plat", f"=mix_plat*{cell('anc')}"); w("s_oth", f"=mix_oth*{cell('anc')}"); w("s_robo", 0)
                w("s_core", f"={cell('anc')}-{cell('s_plat')}-{cell('s_oth')}-{cell('s_robo')}")
                w("gp", f"=gm_9m*rev_9m+gm_qtr4*({cell('rev')}-rev_9m)")
                w("opex", "=(gm_9m*rev_9m-op_9m)+(gm_3q*rev_3q-op_3q)*(1+opex_qadj)")
                w("fin", "=rev_9m*nim_9m/(1-tax_fy26)-op_9m+nonop/4")
                w("tax", f"={cell('pbt')}*tax_fy26")
                w("nci", f"=(rev_9m*nim_9m-ni_9m)+mi_r*({cell('cont')}-rev_9m*nim_9m)")
                w("da", "=da_fy26"); w("cx", "=capex_fy26"); w("div", "=divd_fy26*sh_v")
                w("fcff", f"={cell('op')}*(1-tax_fy26)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
                w("jmkt", "—")
                w("chk1", f"=ROUND({segsum}-{cell('anc')},6)")
            else:
                per = "n" if y == 2027 else "m" if y == 2028 else "l"
                w("anc", "—")
                w("s_plat", f"={prev('s_plat')}*(1+gpl{per}_{s})"); w("s_core", f"={prev('s_core')}*(1+gcp{per}_{s})"); w("s_oth", f"={prev('s_oth')}*(1+g_oth)")
                w("jmkt", f"=jmkt_fy{yy}_{s}")
                w("s_robo", f"={cell('jmkt')}*fx_usd*acc_k*rshare_{s}")
                w("gp", f"=gmr_{s}*{cell('rev')}")
                w("opex", f"={prev('opex')}*(1+opex_el*({cell('rev')}/{prev('rev')}-1))")
                w("fin", "=nonop"); w("tax", f"={cell('pbt')}*tax_w"); w("nci", f"=mi_r*{cell('cont')}")
                w("da", f"=fc_da*{cell('rev')}"); w("cx", "=capex_fy27" if y == 2027 else f"=fc_cx*{cell('rev')}"); w("div", f"=pay_r*{prev('ni')}")
                w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
                w("chk1", f"=ROUND({segsum}-{cell('rev')},6)")
            w("seg_comp", f"={cell('s_core')}+{cell('s_robo')}")
            w("rev", f"={segsum}")
            w("chk2", f"=ROUND({cell('s_core')}+{cell('s_robo')}-{cell('seg_comp')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}"); w("opexr", f"={cell('opex')}/{cell('rev')}")
            w("op", f"={cell('gp')}-{cell('opex')}"); w("opm", f"={cell('op')}/{cell('rev')}")
            w("pbt", f"={cell('op')}+{cell('fin')}"); w("cont", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('cont')}-{cell('nci')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", "=sh_v"); w("eps", f"={cell('ni')}/{cell('sh')}")
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M（前一年為虧損）\")")
            w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("robsh", f"={cell('s_robo')}/{cell('rev')}"); w("platsh", f"={cell('s_plat')}/{cell('rev')}")
        P.cell(R["anc"], 2, "只用於 FY2026：前三季 ＋ 10 月 ×（1 ＋ 2 ×（1 ＋ 11、12 月相對 10 月增減））")
        P.cell(R["s_plat"], 2, "FY2026＝占比 × 錨點；FY2027 起＝前一年 ×（1 ＋ 情境年增）")
        P.cell(R["s_core"], 2, "FY2026＝錨點 − 定位系統 − 其他；FY2027 起＝前一年 ×（1 ＋ 情境年增）")
        P.cell(R["s_robo"], 2, "命題模組：線 6 市場（美元）× 匯率 × 可及比例 × 份額；FY2026 設為零（公司未揭露）")
        P.cell(R["gp"], 2, "FY2026＝前三季實績＋第四季營收 × 第四季毛利率；FY2027 起＝情境毛利率 × 營收")
        P.cell(R["opex"], 2, "FY2026＝前三季實績＋第三季費用 ×（1＋調整）；FY2027 起＝前一年 ×（1＋彈性 × 營收年增）")
        P.cell(R["fin"], 2, "FY2026＝前三季（由稅後淨利率與稅率反推）＋全年假設的四分之一；FY2027 起＝假設值")
        P.cell(R["nci"], 2, "FY2026＝前三季實績（Derived）＋第四季稅後淨利 × 占比；FY2027 起＝占比 × 稅後淨利")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×（1 − 有效稅率）；員工酬勞已在費用內（不加回）")
        P.cell(R["div"], 2, "FY2026＝每股 0.8 元 × 股數；FY2027 起＝配息率 × 前一年歸屬母公司淨利")
        P.cell(R["fcfad"], 2, "FCFF − 當年發放股利（未扣利息與非控制權益分配，金額小）")
        for k in ("gr", "gm", "opexr", "opm", "nim", "nig", "robsh", "platsh"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        for k in ("eps",):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.00"
    P.column_dimensions["A"].width = 56; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")
        dn(f"pl_robo_{s}", f"PL!$C${PR[s]['s_robo']}:$L${PR[s]['s_robo']}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-06-30，明確期 FY2027–FY2032（期中慣例：FY2027 折現約 1.0 年），Stub＝FY2026 FCFF × 評價日到年底的年數；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（新台幣百萬元）"; D["B4"] = "=px*sh_v"
    D["A5"] = "負債 D（有息負債，含租賃）"; D["B5"] = "=debt_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金與投資（2026-06-30）＝現金＋短期投資 − 有息負債 ＋ 長期投資 × 計入比例"; D["B10"] = "=cash_v+sti_v-debt_v+inv_k*lti_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v)*(rf+beta*(erp+crp))+debt_v*kd*(1-tax_w))/((px*sh_v)+debt_v)+wacc_adj-wacc,9)"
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
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},9)"
            D[f"{c}{b+7}"] = f"=stub_frac+0.5+{j}"; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^(stub_frac+6)"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金與投資（2026-06-30）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × 年數比例；2026-07 至 2026-12）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("− 非控制權益（基準＝帳面值；原扣法「占稅後淨利比 ×（EV＋淨現金與投資＋Stub）」只作敏感度案例）", f"=-IF(nci_m=1,mi_r*(B{t+4}+B{t+5}+B{t+6}),nci_bv)"),
                 ("股權價值（歸屬母公司）", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}"),
                 ("每股價值（評價日）", f"=MAX(0,B{t+8})/sh_v"),
                 ("評價日到目標時點的每股股利（2026 年 0.8 元＋2027 年發放）", f"=divd_fy26+PL!G{R['div']}/sh_v"),
                 ("DCF 情境價值推到目標時點（×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-B{t+10}"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+12}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到目標時點）",
                  f"=MAX(0,(B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^(stub_frac+6)+B{t+5}+B{t+6})-IF(nci_m=1,mi_r*(B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^(stub_frac+6)+B{t+5}+B{t+6}),nci_bv))/sh_v*(1+ke)^t_tgt-B{t+10}")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 11, ps=t + 9, ev=t + 4, tvs=t + 12, alt=t + 15, chk=b + 6, eq=t + 8)
        dn(f"dcf_{s}", f"DCF!$B${t+11}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF（預設權重一半）＋ Comparable（同業前瞻 P/E 中位數 × 情境目標時點起 12 個月 EPS，其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）。台股：目標價不對外公開，HTML 展示層不引用本頁的目標價列"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到目標時點", [f"=dcf_{s}" for s in SC], "DCF 頁")
    W27 = "MAX(0,DATE(2027,12,31)-tp_date)/365"
    r_ntm = vrow("目標時點起 12 個月 EPS（FY2027、FY2028 依日數加權）", [f"={W27}*PL!G{PR[s]['eps']}+(1-{W27})*PL!H{PR[s]['eps']}" for s in SC], "FY2027 占比＝（2027-12-31 − 目標時點）÷ 365，其餘為 FY2028")
    r_cu = vrow("Comparable（未調整）：同業前瞻 P/E 中位數 × 目標時點起 12 個月 EPS", [f"=pe_med*{L}{r_ntm}" for L in "BCD"],
                "倍數為往後 12 個月口徑；同業分母＝各模型情境 B FY2027 EPS")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺歷史相對倍數）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ 其餘權重 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（元）", f"=E{r_tps}", "不對外公開（台股）"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權，進加權）", f"=E{r_ca}")
    r_cons = one("市場共識目標價（賣方 2 位平均；資料商 2026-10-22 頁面）", "=cons_tp", "只作對照（Interested-party；第三季財報前）")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（新台幣百萬元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")   # 補充 7：跨頁範圍只寫一次工作表名
    V.cell(vr, 6, "PL 頁各情境 FY2026–FY2030 五格相加"); vr += 1
    r_gchk = vr; V.cell(vr, 1, "檢查：收支關卡 − PL 頁 FY2026–FY2030 五格逐格相加（應為 0）")
    for j, s in enumerate(SC):
        V.cell(vr, 2 + j, f"=ROUND({'BCD'[j]}{r_gate}-(" + "+".join(f"PL!{c}{PR[s]['fcfad']}" for c in "FGHIJ") + "),6)")
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0.0"))&"／"&TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-9))))),"#,##0.0")', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one("期間：模型折現（評價日 2026-06-30 → 目標時點 2027-11-20，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027 EPS")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027")
    r_pe0 = one("現價 ÷ FY2026E EPS（前三季實績＋第四季模型）", f"=px/PL!F{PR['B']['eps']}", "分母：模型 FY2026E")
    r_pe2 = one("現價 ÷ 情境 B FY2027 EPS，相對同業中位數的倍數", f"=B{r_pe1}/pe_med", "同口徑（皆為本專案模型 FY2027 EPS）")
    r_pb = one("現價 ÷ 每股淨值（2026-06-30 歸屬母公司權益 ÷ 股數）", "=px/(eq_bv/sh_v)", "只作對照")
    r_tvb = one("DCF 終值占 EV（情境 B）", f"=DCF!B{DR['B']['tvs']}", "超過 80% 時在報告標示")
    r_ncps = one("每股淨現金與投資（2026-06-30）", "=dcf_nc/sh_v", "現金＋短期投資 − 有息負債＋長期投資")
    r_rob1 = one("實體 AI 相關（機器人關節元件子列）占 FY2026 合併營收", f"=PL!F{PR['B']['robsh']}", "公司未揭露機器人營收；模型 FY2026 設為零")
    r_rob2 = one("實體 AI 相關（機器人關節元件子列）占情境 B FY2030 合併營收", f"=PL!J{PR['B']['robsh']}", "命題模組推導（Assumed 份額）")
    r_rob3 = one("實體 AI 相關占估值比重（＝機器人關節命題歸零時加權目標價的降幅；Sens 快照）", (sens or {}).get("robo_w", 0), "建置時整本重算（三情境份額同時歸零）")
    r_plat = one("定位系統占 FY2026 合併營收", f"=PL!F{PR['B']['platsh']}", "半導體量測、先進封裝與矽光子檢測設備用")
    r_plat2 = one("定位系統占情境 B FY2030 合併營收", f"=PL!J{PR['B']['platsh']}")
    r_g1 = one("同業子群中位數（純展示）：線性與運動控制（上銀、THK、安川、匯川）", "=MEDIAN(pe_hiwin,pe_thk,pe_yask,pe_inov)", "不進目標價")
    r_g2 = one("同業子群中位數（純展示）：FA 元件與量測（Fanuc、SMC、Keyence、Nabtesco）", "=MEDIAN(pe_fanuc,pe_smc,pe_keyence,pe_nab)", "不進目標價")
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_rob1, r_rob2, r_rob3, r_plat, r_plat2, r_tvb): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.0"
    for rr_ in (r_tp, r_dcft, r_cmpt): V[f"B{rr_}"].number_format = "#,##0.0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, gchk=r_gchk, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe0=r_pe0, pe2=r_pe2, gj=r_gj, cons=r_cons, wk=r_wk,
              rob1=r_rob1, rob2=r_rob2, rob3=r_rob3, plat=r_plat, plat2=r_plat2, g1=r_g1, g2=r_g2, pb=r_pb, tvb=r_tvb, ncps=r_ncps, vg=r_vg)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司說法、市場預期對照；反解（整本重算）。公司未提供財測；賣方逐年共識 EPS 未找到"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或市場", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 營收 vs 市場平均預期（2026-09-10 報導，財報前）", f"=PL!F{B_['rev']}", "=cons_rev26", "市場平均預期為 8 月營收公布後、第三季財報前的數字（Interested-party）；1–10 月累計已達 3,507.9"),
          ("FY2026 毛利率 vs 市場預估（同上）", f"=PL!F{B_['gm']}", 0.3982, "市場預估 39.82%（同一報導）"),
          ("第四季毛利率 vs 公司說法（約 40% 上下）", "=gm_qtr4", 0.40, "公司法說口頭（Interested-party）；基準照取"),
          ("FY2027 毛利率 vs 公司說法（約 40% 上下）", f"=PL!G{B_['gm']}", 0.40, "公司法說口頭；情境 A 42%、情境 C 36.5%"),
          ("FY2027 資本支出 vs 公司估計中點（1.2–1.5 億元）", f"=PL!G{B_['cx']}", 135, "公司法說；基準取中點"),
          ("FY2027 EPS（模型 B）vs 資料商隱含未來 12 個月共識 EPS（2026-10-22，財報前）", f"=PL!G{B_['eps']}", "=203.5/cons_pe", "共識為第三季財報前，只作歷史對照；期間口徑不同（未來 12 個月對 FY2027）"),
          ("FY2027 定位系統營收（模型 B）vs 共識", f"=PL!G{B_['s_plat']}", "未找到", "產品別共識未找到"),
          ("FY2027 精密運動及控制元件營收（模型 B）vs 共識", f"=PL!G{B_['seg_comp']}", "未找到", "產品別共識未找到"),
          ("加權目標價 vs 賣方平均目標價（財報前；不對外公開）", "=tp", "=cons_tp", "賣方 2 位平均（資料商 2026-10-22，第三季財報前、股價 203.5 時；只作歷史對照）")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}" if b_ != "未找到" else "未找到"); RC.cell(i, 5, n)
    for i in (4, 5, 6):
        for c in "BCD": RC[f"{c}{i}"].number_format = "0.0%"
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，build_hiwin_mikro.py 批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 60; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（build_hiwin_mikro.py 以 LibreOffice 批次重算每一案例）；結果為常數快照"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，元）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，元）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.005,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, cs["dcf"] / sens["base"]["dcf"] - 1); SE.cell(sr, 8, cs["rt"])
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0.0"; SE[f"F{sr}"].number_format = "#,##0.0"
            sr += 1
    SE.cell(sr + 1, 1, "說明：相對倍數係數基準即為 1.00（未調整）。FY2026 有效稅率只改變前三季業外與稅的拆分與第四季稅額；配息率只進收支關卡與期間股利。線 6 市場的情境 B 列不另設區間（線模型低／高已作情境 C／A）。機器人關節命題歸零＝三情境份額同時設為零。")
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（線 6 共用零組件成品；與線模型不一致的自設值標明理由，不靜默改口徑）；末段為多角化說明（實體 AI 相關比重）"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    rec = []
    for y in (2027, 2030, 2032):
        for comp, nm in (("FM", "無框力矩馬達"), ("SD", "伺服驅動（每軸）")):
            a, b_, c_ = LV[("lo", comp, y)], LV[("base", comp, y)], LV[("hi", comp, y)]
            rec.append((f"{nm}市場規模 {y}（低／基準／高）", "6", f"{a[0]:,.1f}／{b_[0]:,.1f}／{c_[0]:,.1f}", "百萬美元", "五線歸因（不含半導體設備、工具機）",
                        f"{L6} 計算!{a[1]}、{b_[1]}、{c_[1]}", "Derived", f"In jmkt_fy{str(y)[2:]}_C／_B／_A → PL 機器人關節元件子列",
                        "一致（照取；其餘年度同法，見 In 頁）。該成品「下游取數」頁沒有馬達與伺服驅動列，改讀「計算」頁第 5 節同一數字"))
    hc = LDS.get("人形每台零組件內容 2030（基準）"); hs = LDS.get("人形占 2030 不重複合計比重（基準）")
    rec += [("人形每台零組件內容 2030（基準）", "6", f"{hc[1]:,.0f}", "美元/台", "不含運算、電池、結構、組裝", f"{L6} 下游取數!C{hc[3]}", "Derived", "未進公式（背景）", "一致（只作背景）"),
            ("人形占 2030 零組件不重複合計比重（基準）", "6", f"{hs[1]:.0%}", "%", "基準情境", f"{L6} 下游取數!C{hs[3]}", "Derived", "未進公式（背景）", "一致（只作背景）"),
            ("可及市場比例（非中國供應鏈；acc_k）", "6", "30%／40%／50%", "%", "自設", "線 6 無對應變數；類比本專案上銀模型的非中國供應鏈比例 40%", "Analogy", "PL 機器人關節元件子列", "自設（線模型無對應）：線 6 市場為全球口徑，中國本土馬達廠供應的部分大銀微難以取得"),
            ("大銀微在可及市場的份額（rshare_A／B／C）", "6", "0.5%／0.25%／0%", "%", "自設", "線 6 份額頁：無框與空心杯馬達（Maxon、Kollmorgen、鳴志）、伺服驅動（安川、匯川、台達電）份額未取得，未列大銀微", "Assumed", "PL 機器人關節元件子列", "自設（線模型無對應）：公司未揭露機器人營收，未見人形或關節訂單證據；基準取接近零的小值"),
            ("定位系統、元件核心營收（半導體與電子設備、PCB、工具機、自動化用）", "—", "不讀線模型", "—", "—", "線 6 口徑為五線歸因，不含半導體設備與工具機", "—", "PL 定位系統、元件核心列", "不適用：大銀微主力需求不在實體 AI 五線之內，以公司實績與情境年增推導"),
            ("工業機器人線、人形機器人線變數（裝機、出貨、每台用量）", "2a、2b", "未直接使用", "—", "—", "已含在線 6 無框力矩馬達與伺服驅動市場的推導內（線 6 計算頁）", "—", "無", "未直接使用，避免與線 6 重複計算")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    m = 3 + len(rec) + 1
    RE.cell(m, 1, "多角化說明（補充工作單第 5 點）").font = BOLD; m += 1
    RE.cell(m, 1, "實體 AI 相關（機器人關節元件子列）占 FY2026 合併營收"); RE.cell(m, 3, f"=Val!B{r_rob1}"); RE.cell(m, 7, "Assumed"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "公司未揭露機器人應用營收（未取得）；模型 FY2026 設為零，既有機器人應用含在元件核心內"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 相關（機器人關節元件子列）占情境 B FY2030 合併營收"); RE.cell(m, 3, f"=Val!B{r_rob2}"); RE.cell(m, 7, "Assumed"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "命題模組推導；份額為假設"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "實體 AI 相關占估值比重"); RE.cell(m, 3, f"=Val!B{r_rob3}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "機器人關節命題歸零（三情境份額設為零）時加權目標價的降幅；整本重算快照"); RE[f"C{m}"].number_format = "0.0%"; m += 1
    RE.cell(m, 1, "評等主要由哪個分部決定"); RE.cell(m, 3, '="定位系統占 FY2026 合併營收 "&TEXT(Val!B' + str(r_plat) + ',"0%")&"；實體 AI 相關占估值約 "&TEXT(Val!B' + str(r_rob3) + ',"0.0%")')
    RE.cell(m, 9, "評等由定位系統（半導體量測、先進封裝、矽光子檢測設備用）的成長、全公司毛利率、折現率與同業倍數決定，不是由機器人決定")
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("半導體設備循環下行（先進封裝、檢測設備資本支出回落）", "是（情境 C 的定位系統年增）", "情境 C：FY2027 年減 5%、FY2028 年減 10%；FY2023 合併營收曾年減 32.8%", "每月營收（每月 10 日前）、台積電與封測廠資本支出、設備廠訂單"),
             ("毛利率由第三季高點回落（產品組合、工程師人力、料件）", "是（情境毛利率）", "情境 C 回到 FY2025 的 36.5%；公司自稱 40% 上下仍受產品組合影響", "季毛利率、定位系統占營收"),
             ("客戶集中（半導體與矽光子檢測設備廠，未具名）", "否", "客戶名單與占比未取得（年報未讀取）；無法量化", "年報主要銷貨客戶、法說說明"),
             ("新台幣升值的匯兌損失", "部分（業外收支區間）", "FY2025 匯兌損失 48.84；基準不預測匯兌", "美元兌新台幣、季報業外"),
             ("非控制權益比重變動（子公司獲利占比）", "是（非控制權益占稅後淨利 6–12%）", "子公司名稱與持股未取得", "季報非控制權益淨利"),
             ("機器人關節或人形機器人訂單（上檔）", "是（份額情境 A 0.5%、Sens 0–0.5%）", "未見訂單證據，基準取小值", "上銀與大銀微法說、客戶公告"),
             ("第二階段擴產延後（2027 年 2 月底至 3 月中完成）", "否", "延後一季的影響小於情境 B 與 C 的差距", "公司法說、4 月營收"),
             ("上銀持股約 8%、同集團交易條件", "否", "關係人交易金額未取得", "年報關係人交易附註")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([CNY, CTE, FUG, UAN, UA9, UDN, MREV, SFL, SAI, SAB, SAC, SAS, YCL, TWRF, DAMO,
                            L6 + "（計算頁第 5 節市場規模、下游取數、份額）", "physical_ai/map/profiles/4576.md（公司檔案；背景，數字未作依據）",
                            "同業 EPS：physical_ai/hiwin、yaskawa 成品 PL 頁；thk、inovance、fanuc、smc、keyence、nabtesco 各 README.md（情境 B FY2027 EPS）",
                            "未取得：公司年報與季報原文（公開資訊觀測站）、法說簡報原檔、2026-09-30 資產負債表、產品別年度金額、主要客戶、子公司持股"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    Bp = PR["B"]
    RD["A1"] = f"大銀微系統 Hiwin Mikrosystem（4576.TW）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-11-29（第三季財報 2026-11-11、10 月營收；資產負債表至 2026-06-30）；成品日 2026-12-31；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0.0")&" 元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：大銀微系統是直驅馬達、驅動器與奈米級定位平台廠（上銀集團），營收約六成是半導體量測、先進封裝與矽光子檢測設備用的定位平台；股價由這一段的成長能走多久、毛利率能否守在四成決定。機器人關節用馬達與驅動是技術相通的選擇權，公司未揭露相關營收，也未見訂單證據"
    RD["A4"] = (f'="在定位系統 FY2027 年增 "&TEXT(gpln_B,"0%")&"、毛利率 "&TEXT(gmr_B,"0%")&"、同業前瞻 P/E 中位數 "&TEXT(pe_med,"0.0")&" 倍、WACC "&TEXT(wacc,"0.0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0.0")&" 元（DCF "&TEXT(Val!B{r_dcft},"#,##0.0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0.0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–30 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬元）；投資建議 "&Val!B{r_rec}&"（台股：目標價不對外公開）"')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：月營收連續三個月低於 3.5 億元（偏情境 C）；季毛利率回到 37% 以下；定位系統占營收回落到五成以下；公司下修第二階段擴產或 2027 年資本支出。反向（偏情境 A）：公司公告機器人關節或人形機器人量產訂單；季毛利率連兩季高於 42%"
    RD["A7"] = (f'="多角化：實體 AI 相關（機器人關節元件）公司未揭露營收，模型 FY2026 設為 "&TEXT(Val!B{r_rob1},"0.0%")&"、情境 B FY2030 占合併營收 "&TEXT(Val!B{r_rob2},"0.0%")&"、占估值約 "&TEXT(Val!B{r_rob3},"0.0%")&"（命題歸零時加權目標價的降幅）；定位系統占 FY2026 合併營收 "&TEXT(Val!B{r_plat},"0%")&"。評等主要由定位系統（半導體設備用）的成長、全公司毛利率、折現率與同業倍數決定，不是由機器人決定。範圍：全公司三個產品別、兩條元件子列；Comparable 取用年度 FY2027；不讀算力線模型"')
    RD["A8"] = (f'="命題回覆：問：定位平台的成長與四成毛利率能否支持高於現價的評價？答：情境 B 的 FY2026 EPS "&TEXT(PL!F{Bp["eps"]},"0.00")&" 元、FY2027 EPS "&TEXT(PL!G{Bp["eps"]},"0.00")&" 元，現價為 FY2027 EPS 的 "&TEXT(Val!B{r_pe1},"0.0")&" 倍，同業中位數 "&TEXT(pe_med,"0.0")&" 倍；加權上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等"&Val!B{r_rt}&"。問：機器人有多重要？答：機器人關節元件在情境 B FY2030 只占合併營收 "&TEXT(Val!B{r_rob2},"0.0%")&"、占估值約 "&TEXT(Val!B{r_rob3},"0.0%")&"，結論不靠機器人（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="展示層結論（不含目標價）：在定位系統 FY2027 年增 "&TEXT(gpln_B,"0%")&"、毛利率 "&TEXT(gmr_B,"0%")&" 的基準假設下，加權上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等"&Val!B{r_rt}&"，收支關卡"&Val!B{r_gj}&"，投資建議"&Val!B{r_rec}&"；距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點。上檔三段歸因：現金流折現 "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、同業比較 "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_hiwin_mikro")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 12):
        chunk = srcs[i:i + 12]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_hiwin_mikro"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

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
    """ovs：[(tag, ov)] → {tag: vals}；LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="hm_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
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

DRV = {  # 鍵 → 白話驅動名稱（Sens 頁 A 欄；HTML 龍捲風圖標籤）
    "qtr_adj": "十一、十二月營收相對十月", "gm_qtr4": "第四季毛利率", "opex_qadj": "第四季營業費用相對第三季", "tax_fy26": "本年度有效稅率", "mix_plat": "本年度定位系統占營收",
    "da_fy26": "本年度折舊攤銷", "capex_fy26": "本年度資本支出", "gpln_B": "定位系統營收年增：明年（情境 B）", "gplm_B": "定位系統營收年增：後年（情境 B）", "gpll_B": "定位系統營收年增：其後各年（情境 B）",
    "gcpn_B": "元件核心營收年增：明年（情境 B）", "gcpm_B": "元件核心營收年增：後年（情境 B）", "gcpl_B": "元件核心營收年增：其後各年（情境 B）", "g_oth": "其他營收年增",
    "acc_k": "機器人關節可及市場比例", "rshare_B": "機器人關節可及市場份額（情境 B）", "gmr_B": "毛利率（情境 B）", "opex_el": "營業費用彈性", "nonop": "業外收支淨額", "tax_w": "有效稅率",
    "mi_r": "非控制權益占稅後淨利", "nci_m": "非控制權益改以占淨利比 × 股權前價值扣除（原扣法）", "fc_da": "折舊攤銷占營收", "capex_fy27": "明年資本支出", "fc_cx": "資本支出占營收", "fc_wc": "營運資金占營收增量", "pay_r": "配息率", "inv_k": "長期投資計入比例",
    "erp": "股權風險溢酬", "beta": "貝他值", "g_cap": "永續成長率上限", "ronic_sp": "新投資報酬率高於資金成本的幅度", "wacc_adj": "折現率調整", "w_dcf": "現金流折現權重", "pe_med": "同業前瞻本益比中位數"}
BETA_B = statistics.median([0.67 * 1.06 + 0.33, 0.67 * 1.08 + 0.33])
FXD = {"pe_med": PE_MED, "beta": BETA_B}
SKIP = set()   # 低／高只作對照的列沒有 D／F 值，不需另列


def solve_batch(key, lo, hi, targets, px0):
    """格點批次重算（9 點）→ 對每個目標上檔找相鄰兩點，再以 5 點細格點線性內插。"""
    import numpy as np
    xs = list(np.linspace(lo, hi, 9))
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
    """補充工作單第 3 點：具名儲存格不得長得像儲存格位址，也不得以 R／C 接數字開頭。"""
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names)
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return names, bad


def gate_check(path, VR, PR):
    """補充工作單補充 7：收支關卡公式結尾不是工作表名接數字，且數值等於 PL 頁 FY2026–FY2030 五格相加。"""
    wf = openpyxl.load_workbook(path); wv = openpyxl.load_workbook(path, data_only=True)
    out = []
    for j, s in enumerate(SC):
        c = "BCD"[j]; f = wf["Val"][f"{c}{VR['gate']}"].value; v = wv["Val"][f"{c}{VR['gate']}"].value
        five = sum(wv["PL"][f"{x}{PR[s]['fcfad']}"].value for x in "FGHIJ")
        ok = bool(re.fullmatch(r"=SUM\(PL!F(\d+):J\1\)", f.replace("$", ""))) and abs(v - five) < 1e-6
        out.append((s, f, v, five, ok))
    return out


def main():
    px0 = in_val("px", "base")
    jobs = [("base", {})]; meta = []
    for row in ROWS:
        if row[0] == "sec": continue
        k = row[0]
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if k == "beta": v = BETA_B + (-0.3 if side == "lo" else 0.3)
            if v is None: continue
            b_ = in_val(k, "base")
            if not isinstance(b_, (int, float)): b_ = FXD.get(k)
            if b_ is not None and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, DRV[k] + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    jobs.append(("robo0", {"rshare_A": 0.0, "rshare_B": 0.0, "rshare_C": 0.0})); meta.append(("robo0", "機器人關節命題歸零", "三情境份額同時設為零", "rshare_A,rshare_B,rshare_C"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    for c in cases: print(c["key"], c["drv"], round(c["tp"], 1), c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("gmr_B", in_val("gmr_B", "base"), 0.22, 0.62, "情境 B 的 FY2027 起毛利率（其他不變，整本重算；情境 A／C 不動）"),
                                    ("gpln_B", in_val("gpln_B", "base"), -0.90, 2.30, "情境 B 的定位系統 FY2027 營收年增（情境 A／C 不動）"),
                                    ("wacc_adj", 0.0, -0.03, 0.09, "WACC 調整（三情境同動；只影響 DCF 腿）"),
                                    ("pe_med", PE_MED, 0.0, 60.0, "同業前瞻 P/E 中位數（Comparable；DCF 不受影響）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower], px0)
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.2f}～{hi_:+.2f} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    robo_w = 1 - res["robo0"]["tp"] / base["tp"]
    sens = dict(base=base, cases=cases, fp=fingerprint(), robo_w=robo_w)
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="hmf_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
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
    for s, f, v, five, ok in gc: print(f"收支關卡 情境 {s}：公式 {f}；值 {v:.3f}；PL 五格相加 {five:.3f}；{'相符' if ok else '不符'}")
    assert all(x[-1] for x in gc), gc
    write_readme(OUT, VR, PR, DR, bid, sens, revs, len(names), gc)
    U3 = 0.58 * 1218.0
    json.dump(dict(company="大銀微系統 Hiwin Mikrosystem", ticker="4576.TW", model_sheet="Q",
                   official_segments=[dict(name=n, label=l, period="3Q26（2026 年 7–9 月）", value=round(v, 3), unit="NT$M", source="公司第三季法說揭露的占比 × 第三季合併營收 12.18 億元（Derived；" + UAN + "）")
                                      for n, l, v in (("微米與奈米級定位系統", "微米與奈米級定位系統 營收", U3), ("精密運動及控制元件", "精密運動及控制元件 營收", 0.41 * 1218.0), ("其他", "其他 營收", 0.01 * 1218.0))],
                   sublines=[dict(parent="精密運動及控制元件", labels=["子列：元件核心（工業循環）", "子列：機器人關節元件（命題）"])],
                   check_labels=["檢查：分部合計 − 合併營收（應為 0）"],
                   note="產品別三類取自公司年報與法說的產品分類；財報應報導部門資訊原文未取得，年度產品別金額未取得（Hist 頁列未取得）。金額由公司揭露的占比乘合併營收推得。機器人關節元件為命題子列（公司未揭露），PL 頁三情境另有兩條核對列。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    return OUT


def write_readme(path, VR, PR, DR, bid, sens, revs, n_names, gc):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]; D = wb["DCF"]
    g = lambda c: V[c].value
    f1 = lambda x: f"{x:,.1f}"; f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:8]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.0f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f1(g(chr(66+i)+str(VR['dcfr'])))} | {f1(g(chr(66+i)+str(VR['cu'])))} | {f1(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    rt0 = g(f"B{VR['rt']}")
    flips = [c for c in sens['cases'] if c['rt'] != rt0]
    robust = ("**區間穩健性：不穩健。** 單一輸入取敏感度低／高值或只看單一情境時，下列 " + str(len(flips)) + " 案的估值評等不同於基準（" + rt0 + "）：" +
              "；".join(f"{c['drv']}（{c['set']}）→ {c['rt']}（{f1(c['tp'])}）" for c in flips) + "。評等只在點值成立的部分應視為判斷題。") if flips else \
             ("**區間穩健性：** 全部 " + str(len(sens['cases'])) + " 個單一輸入案例的估值評等都與基準（" + rt0 + "）相同。")
    YS = range(2023, 2033)
    peers = "、".join(f"{lab.split('（')[0]} {p/e:.1f}" for _k, lab, p, e, _s in PEERS)
    B = PR["B"]
    pv = lambda c, k, s="B": P[f"{c}{PR[s][k]}"].value
    gate_txt = "；".join(f"情境 {s} `{f}`＝{v:,.1f}（PL 五格相加 {five:,.1f}，{'相符' if ok else '不符'}）" for s, f, v, five, ok in gc)
    txt = f"""# physical_ai/hiwin_mikro — 大銀微系統 Hiwin Mikrosystem（4576.TW）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

> 台股掛牌。網站與 HTML 展示層不公開本檔目標價；本 README 的數字由 `build_hiwin_mikro.py` 從重算後的成品讀出產生，不手寫。12 月決算（IFRS），金額為新台幣百萬元。所屬線：線 6 共用零組件（`physical_ai/lines/components/`；次產業「馬達、驅動與編碼器」）。本模型適用 `docs/plan/高不確定性預估工作原則.md`。

## 多角化（先讀）
{RD['A7'].value}

- 實體 AI 相關占營收：公司未揭露機器人應用營收（未取得）；模型把「機器人關節元件」設為精密運動及控制元件之下的命題子列，FY2026 為 {g(f"B{VR['rob1']}")*100:.1f}%，情境 B FY2030 占合併營收 {g(f"B{VR['rob2']}")*100:.1f}%（份額為 Assumed）。
- 實體 AI 相關占估值：約 {g(f"B{VR['rob3']}")*100:.1f}%（機器人關節命題歸零時加權目標價的降幅；整本重算）。
- 評等主要由定位系統（占 FY2026 合併營收 {g(f"B{VR['plat']}")*100:.0f}%；半導體量測、先進封裝、矽光子檢測設備用）的成長、全公司毛利率、折現率與同業倍數決定。大銀微的主力需求不在線 6「五線歸因」口徑內。

## 未取得與限制（先讀）
- **公司年報、季報與法說簡報原文未讀取**（公開資訊觀測站未取得）：年度財務取自資料商（stockanalysis.com，S&P 口徑），第三季數字取自鉅亨網、工商時報、優分析與富果的法說報導（四個來源互相核對；工商時報的第三季毛利率 44% 與其他三個來源的 42.4% 不符，採 42.4%）。
- **前三季稅前利益、所得稅未取得**：以前三季稅後淨利率 17.25%（資料商）與假設稅率 {inv('tax_fy26')*100:.1f}% 反推，只影響業外與稅的拆分。非控制權益前三季約 {inv('rev_9m')*inv('nim_9m')-inv('ni_9m'):,.0f} 百萬元為 Derived（合併稅後淨利率 × 營收 − 歸屬母公司淨利），子公司名稱與持股未取得。
- **產品別年度金額未取得**：只有第三季占比（定位系統 58%、元件 41%、其他 1%）與前三季約六比四；FY2023–25 產品別列為「未取得」。財報應報導部門資訊原文未取得，分部以年報與法說的產品分類為準。
- **資產負債表只到 2026-06-30**（評價日）；2026-09-30 未取得。Stub 期用 FY2026 FCFF × 半年，下半年獲利高於上半年，偏保守。
- **機器人關節命題沒有獨立證據**：未找到大銀微的人形或機器人關節訂單、客戶或營收；份額（情境 B {inv('rshare_B')*100:.2f}%）與可及比例（{inv('acc_k')*100:.0f}%，類比上銀模型）皆為假設。線 6 成品「下游取數」頁沒有馬達與伺服驅動列，改讀同一成品「計算」頁第 5 節。
- 同業前瞻 P/E 依補充工作單第 4 點：分子 2026-11-20 收盤，分母為各同業在本專案個股模型情境 B 的 FY2027 EPS（同口徑；不是賣方共識；各家會計年度月份不同）。8 家：{peers}。上銀與安川的 EPS 取自其成品 PL 頁（README 未列 EPS）。未納入：哈默納科、鳴志、綠的諧波（離群）、Novanta、Regal Rexnord（調整後 EPS 口徑）、達明。不做迴歸。
- **Comparable 取用年度：FY2027**（預設）。
- rf、CRP 沿用較早取值（跨模型一致，逾期）。賣方平均目標價 {f0(inv('cons_tp'))} 元與前瞻 P/E {inv('cons_pe'):.1f} 倍為 2026-10-22 頁面（第三季財報前、股價 203.5 元時），只作歷史對照；賣方逐年共識 EPS 未找到。
- 股價在股價基準日前六個交易日由 213.5 元跌到 147.5 元（−31%），原因未查核。
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 0 個。
- 收支關卡公式檢查（補充 7）：{gate_txt}。
- 未參與 xlsx 建置的接手者已抽核：FY2026 營收錨點、三情境加權、同業前瞻 P/E 中位數、情境 B Comparable、現價與匯率（對照收盤檔）、上銀 P/E 分子分母，皆相符；尚未做全面獨立核對。display_check.json 未建。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{robust}

**讀法：** 現價是模型 FY2026E EPS（{pv('F','eps'):.2f} 元）的 {g(f"B{VR['pe0']}"):.1f} 倍、情境 B FY2027 EPS（{pv('G','eps'):.2f} 元）的 {g(f"B{VR['pe1']}"):.1f} 倍，為同業中位數（{inv('pe_med'):.1f} 倍）的 {g(f"B{VR['pe2']}"):.2f} 倍；每股淨值的 {g(f"B{VR['pb']}"):.1f} 倍。**結論主要建立在 Assumed 與 Interested-party 輸入上**：FY2027 起的定位系統與元件年增（Assumed）、毛利率 40%（公司法說口頭，Interested-party）、營業費用彈性（Assumed）、同業倍數（本專案模型 EPS 口徑，Derived）。FY2026 前三季為實績。機器人關節命題（線 6 市場 × 份額）不是承重項。

## 估值（評價日 2026-06-30；目標時點 2027-11-20；目標價不對外公開）
| 情境 | DCF（推到目標時點） | Comparable（P/E × 目標時點起 12 個月 EPS） | 情境目標價 | 收支關卡（FY2026–30 FCF 扣股利，NT$M） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f1(tp)} 元**（DCF {f1(dcf)}、Comparable {f1(cmp_)}），現價 {inv('px'):,.1f}（2026-11-20 收盤），上檔 {pc(up)}，估值評等 **{rt0}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {g(f"C{VR['gate']}"):,.0f}）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC）50%＋Comparable 50%（同業 8 家前瞻 P/E 中位數 {inv('pe_med'):.2f} 倍 × 各情境目標時點起 12 個月 EPS）。相對倍數係數 1.00（未調整：缺歷史相對倍數）。子群中位數（純展示）：線性與運動控制 {g(f"B{VR['g1']}"):.1f} 倍、FA 元件與量測 {g(f"B{VR['g2']}"):.1f} 倍。
- 情境 B 終值占企業價值 {g(f"B{VR['tvb']}")*100:.0f}%；隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2027 EPS）{g(f"B{VR['pe']}"):.1f} 倍；每股淨現金與投資 {g(f"B{VR['ncps']}"):.1f} 元。DCF 的非控制權益以帳面值 {inv('nci_bv'):,.0f} 百萬元扣除（統一口徑）；原扣法「占稅後淨利比 × 股權前價值」保留為敏感度案例（`nci_m`）。

## 營收與標準損益（情境 B，NT$M；FY2023–25 實績、FY2026＝前三季實績＋第四季假設、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 微米與奈米級定位系統 | {yr('B','s_plat')} |
| 元件核心 | {yr('B','s_core')} |
| 機器人關節元件（命題） | {yr('B','s_robo')} |
| 精密運動及控制元件 | {yr('B','seg_comp')} |
| 其他 | {yr('B','s_oth')} |
| 營收（合併） | {yr('B','rev')} |
| 營收年增率 | {yr('B','gr','{:+.1%}')} |
| 毛利 | {yr('B','gp')} |
| 毛利率 | {yr('B','gm','{:.1%}')} |
| 營業費用 | {yr('B','opex')} |
| 營業利益 | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 歸屬母公司淨利 | {yr('B','ni')} |
| EPS（元） | {yr('B','eps','{:.2f}')} |
| 自由現金流扣股利 | {yr('B','fcfad')} |

- 情境 A／C 的 FY2027 EPS：{pv('G','eps','A'):.2f}／{pv('G','eps','C'):.2f} 元；FY2030 EPS（A／B／C）：{pv('J','eps','A'):.2f}／{pv('J','eps'):.2f}／{pv('J','eps','C'):.2f} 元。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- FY2026：前三季營收 3,097.6（實績）＋10 月 410.3（實績）＋11、12 月維持 10 月水準（±）；第四季毛利率 40%（公司說法）、營業費用同第三季。
- 定位系統年增（A／B／C）：FY2027 35%／20%／−5%、FY2028 20%／10%／−10%、FY2029–32 每年 9%／6%／2%。元件核心：FY2027 15%／8%／−8%、FY2028 10%／5%／−5%、FY2029–32 每年 6%／4%／1%。
- 機器人關節元件（命題）＝線 6 無框力矩馬達＋伺服驅動市場（A＝高、B＝基準、C＝低情境；美元）× 匯率 33.03 × 可及比例 40% × 份額（0.5%／0.25%／0%）。
- 毛利率（FY2027 起，A／B／C）：42%／40%／36.5%；營業費用彈性 0.45；業外 +10；稅率 17%；非控制權益占稅後淨利 8.85%。
- 折舊 4.0% × 營收、FY2027 資本支出 135（公司估 120–150）、之後 3.5% × 營收；營運資金 40% × 營收增量；配息率 40%。
- 折現：rf 1.98%（逾期）、β {inv('beta'):.3f}、ERP 5%、CRP 0.78%、kd {inv('kd')*100:.2f}%、g＝MIN(3%, rf)、RONIC＝WACC。評價日股數 {inv('sh_v'):.1f} 百萬股。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 定位系統年增（gpln、gplm、gpll） | 每月營收（每月 10 日前）、法說揭露的定位系統占比、訂單能見度（目前 5–6 個月） |
| 毛利率（gmr、gm_qtr4） | 季毛利率（第三季 42.4%；公司稱 40% 上下） |
| 營業費用彈性（opex_el） | 季營業費用率（第三季 18.1%） |
| 同業 P/E（pe_med） | 同業股價與各模型 EPS 改版；賣方共識 EPS（取得後替換） |
| 機器人關節份額（rshare、acc_k） | 公司或客戶公告的機器人關節訂單；上銀與大銀微法說 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 8 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f1(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 6：無框力矩馬達、伺服驅動（每軸）市場規模 2027–2032 低／基準／高（`{L6}` 計算頁第 5 節）→ In `jmkt_fy27`–`jmkt_fy32` 的情境 C／B／A，照取。「下游取數」頁沒有這兩個零組件的列，改讀「計算」頁同一數字（已在對帳頁寫明）。
- 與線模型不一致或線模型沒有的自設值：(1) `acc_k`（可及市場比例 40%，類比上銀模型）；(2) `rshare`（大銀微份額 0.5%／0.25%／0%）——線 6 份額頁未列大銀微。
- 定位系統與元件核心不讀線模型：需求來自半導體設備、PCB、工具機、自動化，不在五線歸因口徑內。線 2a、2b 變數已含在線 6 市場推導內，未重複使用。

## 檔案
- `build_hiwin_mikro.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`；結尾跑核對。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3；不引用任何目標價儲存格）；`dist/{NAME[:-5]}.html`。
- 核對指令（repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/hiwin_mikro`、`python3 tools/company_html/check_company_html.py physical_ai/hiwin_mikro`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`。

## 版本紀錄
- v0.2（2026-12-31）：同業法改乘目標時點起 12 個月 EPS（FY2027、FY2028 依日數加權；原乘 FY2027，倍數是往後 12 個月口徑、目標時點在 12 個月後，少算約一年）。加權目標價由 135.0 改為 {f1(tp)} 元。
- v0.1（2026-11-29）：初版；現價 147.5（2026-11-20 收盤）；加權目標價 135.0、上檔 -8.4%、估值評等 中立、投資建議 中立。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    OUT = main()
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE]):
        r = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], capture_output=True, text=True, cwd=ROOT)
        print("核對", cmd[0], "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
    # HTML 展示層：重產 html.json 與 HTML（xlsx 變動後須一併重建），再跑兩支 HTML 核對
    HTML = OUT[:-5] + ".html"
    for cmd in (["physical_ai/hiwin_mikro/gen_html_json.py", OUT], ["tools/company_html/build_company_html.py", HERE],
                ["tools/company_html/check_company_html.py", HERE], ["tools/company_html/check_layout_v13.py", HTML, "--xlsx", OUT]):
        r = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], capture_output=True, text=True, cwd=ROOT)
        print("HTML", cmd[0], "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
