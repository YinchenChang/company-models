# 盟立自動化 Mirle（2464.TW）個股模型 v0.1 — AI實體應用 Project（線 3 倉儲物流自動化；另有線模型未涵蓋的半導體廠內搬運與面板自動化）
# 用法：python3 physical_ai/mirle/build_mirle.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑核對程式
# 會計年度＝曆年。IFRS（金管會認可）合併。金額：新台幣百萬元；股數：百萬股；EPS、股價：元。
# 結構：README、In、Hist、Q（季度損益、月營收、產品別占比）、PL（三情境：產品別營收→標準損益表→現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 不讀 Siliconomics／Tokenomics／Wattonomics 協調檔。DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
# 本模型適用 docs/plan/高不確定性預估工作原則.md。台股：對外不公開目標價（HTML 不引用任何目標價儲存格）。
import sys, os, re, json, subprocess, shutil, hashlib, tempfile, statistics
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261224"
NAME = f"{DATE}_盟立個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032

# ---------------- 出處 ----------------
MOPS3Q = "公司 115 年第 3 季合併財務報告重大訊息（公開資訊觀測站，董事會通過日 2026-11-09）；經 MoneyDJ／Yahoo 股市轉載 https://tw.stock.yahoo.com/news/盟立前三季合併獲利7-46億元-每股稅後3-57元-083000256.html"
UDN3Q = "聯合新聞網 2026-11-09「盟立財報／前三季 EPS 3.57 元」https://udn.com/news/story/7252/9867348"
WG = "玩股網 盟立損益表（資料商轉錄季報，2026-11-29 查閱）https://www.wantgoo.com/stock/2464/financial-statements/income-statement"
SAI = "stockanalysis.com Mirle 損益表（資料商轉錄，2026-11-29 查閱）https://stockanalysis.com/quote/tpe/2464/financials/income-statement/"
SAQ = "stockanalysis.com Mirle 季度損益（資料商轉錄，2026-11-29 查閱）https://stockanalysis.com/quote/tpe/2464/financials/?p=quarterly"
SAB = "stockanalysis.com Mirle 資產負債表（季，資料商轉錄，2026-11-29 查閱；最新一期 2026-06-30）https://stockanalysis.com/quote/tpe/2464/financials/balance-sheet/?p=quarterly"
SAC = "stockanalysis.com Mirle 現金流量表（資料商轉錄，2026-11-29 查閱；TTM 至 2026-06-30）https://stockanalysis.com/quote/tpe/2464/financials/cash-flow-statement/"
SAS = "stockanalysis.com Mirle statistics（資料商，頁面更新 2026-09-28；價 195.50〔2026-09-24〕、前瞻 P/E 81.12、5 年 β 1.32、賣方 2 位平均目標價 126.50）https://stockanalysis.com/quote/tpe/2464/statistics/"
WIN = "Win 投資 2026-11-12「盟立 2026 年 10 月營收 11.05 億元」（引公司月營收公告；公司概況：資本額 22.74 億元）https://winvest.tw/News/Detail/98354"
DJ1 = "MoneyDJ 2026-11-03《DJ專訪1》盟立全年接單拚破 200 億，明年營運續看增（發言人林芳毅）https://tw.stock.yahoo.com/news/dj專訪1-盟立全年接單拚破200億-明年營運續看增-012500829.html"
DJ2 = "MoneyDJ 2026-11-03《DJ專訪2》盟立機器人出貨增，泰國廠明年 Q2 投產（發言人林芳毅）https://tw.stock.yahoo.com/news/dj專訪2-盟立機器人出貨增-泰國廠明年q2投產-012600904.html"
FUG = "富果「盟立法說會重點內容備忘錄」2025-12-22（第三方整理）https://blog.fugle.tw/post/earnings-call-2464-2025-12-22"
VOC = "vocus 2026-11-12「盟立（2464）：AI 先進封裝帶動自動化設備需求」（個人整理，引 2025 年法說會資料）https://vocus.cc/article/6af403e4fd89780001d6a137"
CB3 = "經濟日報 2026-08-21「盟立三」三年期無擔保可轉債（發行 10 億元、轉換價 202.8 元）https://money.udn.com/money/story/5607/9705936；公司 2026-09-07 公告轉換價調整為 202.3 元"
SPO = "承銷日報 2026-08-17（籌資案生效列表：盟立現金增資面額 8,500 萬、轉換公司債 10 億，115/08/17 生效）https://buttondown.com/twipo-daily/archive/u627f-u92b7-u65e5-u5831-2026-08-17/；公司 2026-10-20 公告現金增資股票上市掛牌日期"
REG = "公司 2026-07-14 公告：變更登記後已發行 216,680,434 股（可轉債轉換 10,299,208 股、註銷限制員工權利新股 50,000 股）https://tw.stock.yahoo.com/news/公告-盟立收回已發行之限制員工權利新股註銷減資暨可轉換公司債轉換普通股變更登記完成-063548890.html"
YCL = "Yahoo Finance 日線 2026-11-20 收盤（physical_ai/data/closes2_20261109_20261120.csv）"
TWRF = "Trading Economics「Taiwan 10Y Bond Yield」2026-11-04 1.98%（與 physical_ai/hiwin、techman 同一取值，跨模型一致；逾期）"
CO = "發行公司（立場：自家業績與前景）"
DV = "資料商彙整賣方共識（立場：中立彙整，但來源為賣方）"
L5 = "physical_ai/lines/warehouse/dist/20261116_倉儲物流單位經濟_v0.1.xlsx"

# 同業前瞻 P/E：2026-11-20 收盤 ÷ 本專案各模型情境 B 的 FY2027 EPS（同口徑；補充工作單第 4 點）
PEERS = [("pe_daifuku", "Daifuku 大福 6383.T（物料搬運系統、半導體無塵室搬運）", "=4129/266.562469868503", 4129 / 266.562469868503,
          "收盤 4,129 日圓 ÷ physical_ai/daifuku 成品（20261124 v0.1）PL 頁情境 B FY2027 EPS 266.56 日圓（README 損益表列 267）"),
         ("pe_kion", "KION KGX.DE（堆高機、供應鏈解決方案 Dematic）", "=29.200001/3.09635", 29.200001 / 3.09635,
          "收盤 29.20 歐元 ÷ physical_ai/kion 成品（20261224 v0.2）PL 頁情境 B FY2027 EPS 3.10 歐元（v0.1 用 3.57，KION 改版後更新）"),
         ("pe_autostore", "AutoStore AUTO.OL（立方格自動倉儲）", "=14.79/0.526922226385583", 14.79 / 0.526922226385583,
          "收盤 14.79 挪威克朗 ÷ physical_ai/autostore 成品（20261124 v0.1）PL 頁情境 B FY2027 EPS 0.527 挪威克朗（README：現價為情境 B FY2027 EPS 的 28.1 倍）"),
         ("pe_fanuc", "Fanuc 6954.T（機器人、工廠自動化）", "=5047/287.83", 5047 / 287.83,
          "收盤 5,047 日圓 ÷ physical_ai/fanuc README：FY2027 情境 B EPS 287.8 日圓（成品值 287.83，取自 physical_ai/techman In 頁同業列）"),
         ("pe_yask", "安川電機 6506.T（伺服、機器人）", "=3180/193.79", 3180 / 193.79,
          "收盤 3,180 日圓 ÷ physical_ai/yaskawa 成品 PL 頁基本 EPS FY2027E 193.79 日圓（取自 physical_ai/techman In 頁同業列）"),
         ("pe_hiwin", "上銀 2049.TW（線性傳動、機器人；台股）", "=242.5/12.04", 242.5 / 12.04,
          "收盤 242.5 元 ÷ physical_ai/hiwin 成品 PL 頁情境 B FY2027E EPS 12.04 元")]
def _live(sym, anchor):
    """最新收盤（建置時由 tools/physical_px/build_with_px.py 提供合併收盤檔）；沒有時用錨點。只用於區間端點與反解表的基準欄。"""
    f = os.environ.get("WEEKLY_PX_FILE")
    if f and os.path.exists(f):
        import csv as _csv
        for r_ in _csv.DictReader(open(f, encoding="utf-8")):
            if r_["symbol"] == sym: return float(r_["close"])
    return anchor

SYM = dict(pe_daifuku="6383.T", pe_kion="KGX.DE", pe_autostore="AUTO.OL", pe_fanuc="6954.T", pe_yask="6506.T", pe_hiwin="2049.TW")
ANC = dict(pe_daifuku=4129, pe_kion=29.200001, pe_autostore=14.79, pe_fanuc=5047, pe_yask=3180, pe_hiwin=242.5)
PEV = [p[3] * _live(SYM[p[0]], ANC[p[0]]) / ANC[p[0]] for p in PEERS]
PE_MED = statistics.median(PEV)
BETA_B = 0.67 * 1.32 + 0.33

# ---------------- In 列 ----------------
# (鍵, 項目, 單位, 低, 基準, 高, 標記, 來源1, 來源2／說明, 來源誘因)
ROWS = []
def sec(t): ROWS.append(("sec", t))
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
def inp(k, lab, u, lo, b, hi, tag, s1, s2="", inc=""): ROWS.append(_tdb.own_row((k, lab, u, lo, b, hi, tag, s1, s2, inc), __file__))

SEG = [("semi", "半導體設備系統（晶圓廠、先進封裝、載板廠的廠內搬運：OHT、Stocker、EFEM）"), ("log", "智慧自動化系統（智慧物流與自動倉儲；線 3）"),
       ("panel", "光電面板自動化系統"), ("oth", "其他自動化產品"), ("dig", "數位科技")]
sec("A. 產品別營收占比（公司 2025 年法說會資料；法定財報的應報導部門資訊本輪未讀到）")
for (k, n), v in zip(SEG, (0.57, 0.16, 0.11, 0.11, 0.05)):
    inp(f"mix25_{k}", f"FY2025 營收占比：{n}", "%", None, v, None, "Interested-party", VOC + "；" + FUG + "（半導體 57%、智慧物流約 16%）",
        "公司法說會口徑（百分比取整）；二手整理，公司簡報原文未直接讀取；半導體占比 2023 年 38%、2024 年 47%", CO)

sec("B. FY2026 錨點：前三季實績（Verified）＋ 10、11 月營收（Verified）＋ 12 月假設（Assumed，給區間）")
inp("ytd_rev", "前三季營收（2026-01-01～09-30）", "百萬元", None, 6822.670, None, "Verified", MOPS3Q + "：營業收入 6,822,670 千元", "年增 36.7%（" + UDN3Q + "）")
inp("ytd_gp", "前三季營業毛利", "百萬元", None, 1457.679, None, "Verified", MOPS3Q + "：1,457,679 千元", "毛利率 21.37%")
inp("ytd_op", "前三季營業利益", "百萬元", None, 336.381, None, "Verified", MOPS3Q + "：336,381 千元", "第 3 季單季 160.342（" + WG + "）")
inp("ytd_pbt", "前三季稅前淨利", "百萬元", None, 785.705, None, "Verified", MOPS3Q + "：785,705 千元", "業外淨額 449.3（其中第 3 季 470.4）；第 3 季業外利益的來源未找到（查過：公告轉載、聯合、鉅亨、MoneyDJ 專訪、資料商），本模型視為一次性")
inp("ytd_ni_all", "前三季本期淨利（含非控制權益）", "百萬元", None, 741.934, None, "Verified", MOPS3Q + "：741,934 千元", "")
inp("ytd_ni", "前三季歸屬母公司淨利", "百萬元", None, 746.015, None, "Verified", MOPS3Q + "：746,015 千元", "")
inp("ytd_eps", "前三季基本 EPS", "元", None, 3.57, None, "Verified", MOPS3Q + "：3.57 元", "第 3 季單季 2.81 元（" + UDN3Q + "）；另有資料商頁面寫 2.91 元，與公告轉載不符，不採用")
inp("oct_rev", "2026 年 10 月營收", "百萬元", None, 1105.0, None, "Verified", WIN + "：11.05 億元（月增 10.71%、年增 96%）；1–10 月累計 79.28 億元", "公司說明：營收增加主係半導體訂單增加")
inp("qtr4_k", "12 月營收 ÷ 10、11 月平均營收", "x", 0.85, 1.0, 1.2, "Assumed", "基準：12 月等於 10、11 月平均（兩個月都是公司公告實績）。" + DJ1 + "：第 4 季營收預期優於第 3 季（27.89 億元），先進封裝設備專案自第 4 季起陸續認列",
       "低值 0.85 對應第 4 季約 32.5 億元；高值 1.2 對應 12 月約 13.7 億元。公司稱第 4 季優於第 3 季（符合）；高值 1.12 對應月營收續增到約 13 億元")
inp("qtr4_rev", "第 4 季營收（推算）", "百萬元", None, "=oct_rev+nov_rev+(oct_rev+nov_rev)/2*qtr4_k", None, "Derived", "＝10 月＋11 月實績＋12 月（10、11 月平均 × qtr4_k）", "")
inp("rev_fy26", "FY2026 營收（前三季實績＋第 4 季推算）", "百萬元", None, "=ytd_rev+qtr4_rev", None, "Derived", "＝ytd_rev＋qtr4_rev", "媒體 2026-09-04 報導「可望重回百億」，公司同日澄清未提供財務預測")
inp("qtr4_gm", "第 4 季毛利率", "%", 0.21, 0.2254, 0.24, "Assumed", "基準＝第 3 季 22.54%（" + UDN3Q + "）；前三季 21.37%、第 2 季 22.17%", "半導體占比提高有利毛利率；專案認列組合會波動")
inp("gm_fy26", "FY2026 毛利率（推算）", "%", None, "=(ytd_gp+qtr4_rev*qtr4_gm)/rev_fy26", None, "Derived", "＝（前三季毛利＋第 4 季營收 × 第 4 季毛利率）÷ FY2026 營收", "")
inp("qtr4_opex", "第 4 季營業費用 ÷ 營收", "%", 0.15, 0.168, 0.185, "Assumed", "基準＝第 3 季 16.8%（毛利 628.718 − 營業利益 160.342 ＝ 468.376 ÷ 營收 2,789.153；" + WG + "，Derived）",
    "第 2 季 16.0%、第 1 季 16.4%；年底獎金提列使第 4 季常偏高")
inp("opex_fy26", "FY2026 營業費用（推算）", "百萬元", None, "=(ytd_gp-ytd_op)+qtr4_rev*qtr4_opex", None, "Derived", "＝前三季營業費用（毛利 − 營業利益）＋第 4 季營收 × qtr4_opex", "")
inp("qtr4_nonop", "第 4 季業外淨額", "百萬元", -60, 0.0, 60, "Assumed", "上半年業外淨額 −21.1（稅前 154.941 − 營業利益 176.039；" + WG + "，Derived）；第 3 季 +470.4 視為一次性", "匯兌損益、金融資產評價波動未建模")
inp("mix26_semi", "FY2026 營收占比：半導體設備系統", "%", 0.60, 0.65, 0.70, "Assumed", DJ1 + "：2026 年上半年占比約六成多，第 3 季可望再提高", "公司未揭露 2026 年各產品別金額；法說會稱 2026 年將超過 60%")
inp("mix26_log", "FY2026 營收占比：智慧自動化系統（智慧物流）", "%", 0.10, 0.13, 0.16, "Assumed", "FY2025 約 16%（" + FUG + "）；2026 年半導體成長較快，占比假設下降",
    "公司未揭露；其餘產品別（面板、其他、數位）按 FY2025 相對比例分配餘額（Derived）")
inp("da_fy26", "FY2026 折舊攤銷", "百萬元", None, "=169.9+4.88", None, "Derived", SAC + "：TTM 折舊 169.9＋其他攤銷 4.88", "FY2025 為 161.25＋5.39")
inp("capex_fy26", "FY2026 資本支出", "百萬元", 40, 60, 150, "Assumed", SAC + "：FY2025 41.0、TTM 38.62；" + FUG + "：現有廠房足以支應 2026 年", "公司未揭露金額")
inp("div_fy26", "FY2026 發放現金股利（0.471 元 × 216.68 百萬股）", "百萬元", None, "=0.471*216.680434", None, "Derived", SAI + "：每股股利 0.471 元；" + REG, "除息後盟立三轉換價 202.8 → 202.3 元")

sec("C. 命題模組：產品別營收驅動（半導體＝先進封裝與載板擴產帶動的接單轉營收；智慧物流＝線 3 AS/RS 市場成長 × 參與度＋海外擴廠；其餘＝一般成長）")
for yy, rr in ((2026, 8), (2028, 9), (2030, 10), (2032, 11)):
    for s, col in (("A", "E"), ("B", "D"), ("C", "C")):
        v = {("A", 2026): 10.9294503319294, ("B", 2026): 10.6943372354646, ("C", 2026): 10.4524071462717,
             ("A", 2028): 13.4289214189686, ("B", 2028): 12.5807865845056, ("C", 2028): 11.7461386987719,
             ("A", 2030): 16.5, ("B", 2030): 14.8, ("C", 2030): 13.2,
             ("A", 2032): 19.60365, ("B", 2032): 16.94452, ("C", 2032): 14.27712}[(s, yy)]
        inp(f"mkt_fy{str(yy)[2:]}_{s}", f"情境 {s}：AS/RS 市場 {yy}（線 3；{'高' if s == 'A' else '基準' if s == 'B' else '低'}）", "十億美元", None, v, None, "Derived",
            f"{L5} 下游取數!{col}{rr}（WH_ASRS_MKT_{yy}；MarketsandMarkets 口徑）", "年間以幾何插值（Derived）；情境 A＝線模型高、B＝基準、C＝低")
inp("part_log", "智慧物流營收成長 ÷ 線 3 AS/RS 市場成長（參與度）", "x", 0.5, 1.0, 1.5, "Assumed",
    "線模型沒有盟立的份額；FY2025 智慧物流因美國關稅政策遞延（" + FUG + "），同期亞太倉儲自動化營收 −8%（Interact，線模型追蹤指標）", "1.0＝與全球市場同速；全球市場口徑含製造與汽車，與盟立（台灣、東南亞、EMS 客戶）對照不完全")
GTXT = {
    "gsemi_fy27": ("半導體設備系統營收年增 FY2027", {
        "A": (1.00, "樂觀：11 月底在手的半導體訂單約 156 億元，八成五在 2027 年認列，加上短單"),
        "B": (0.70, "基準：11 月底在手訂單逾 200 億元、半導體占 78%（12 月法說會整理）＝約 156 億元；能見度到 2028 年第 1 季（" + DJ1 + "），攤在 16 個月約每年 117 億元，等於 FY2026 半導體營收的 1.7 倍（Derived）。全公司營收約為第 4 季年化的 1.1 倍，與公司「2027 年逐季成長」的說法一致。v0.1 用 45%，會低於 10、11 月已經做到的水準。產能（" + FUG + "）是認列速度的限制"),
        "C": (0.40, "保守：客戶廠務進度遞延、驗收延後，全年停在略低於第 4 季年化的水準；v0.1 用 15%，等於假設營收從現在的水準倒退兩成多")}, (0.30, 1.0)),
    "gsemi_fy28": ("半導體設備系統營收年增 FY2028", {
        "A": (0.25, "樂觀：先進封裝與載板擴產延續"),
        "B": (0.12, "基準：在手訂單消化、新增接單趨緩；公司稱 2027 年接單有機會再增（Interested-party）"),
        "C": (-0.15, "保守：半導體資本支出循環下行（以 2023 年營收 −18%、2024 年 −15% 為類比，幅度 Assumed）")}, (-0.10, 0.30)),
    "gsemi_mid": ("半導體設備系統營收年增 FY2029–FY2030", {"A": (0.10, ""), "B": (0.05, "基準：循環中段的一般成長"), "C": (0.0, "")}, (0.0, 0.10)),
    "gsemi_lt": ("半導體設備系統營收年增 FY2031–FY2032", {"A": (0.05, ""), "B": (0.03, "長期：名目成長"), "C": (0.02, "")}, (0.01, 0.05)),
    "glog_x27": ("智慧物流 FY2027 額外年增（EMS 客戶海外擴廠）", {
        "A": (0.50, "樂觀：接近公司期望（" + DJ1 + "：期望 2027 年智慧自動化物流營收占比 15%–20%）"),
        "B": (0.25, "基準：EMS 客戶北美廠訂單 2026 年出貨、東南亞專案 2026 年第 2 季起接單（" + VOC + "）；占比低於公司期望"),
        "C": (0.0, "保守：只隨線 3 市場成長")}, (0.0, 0.60)),
    "gm": ("FY2027 起毛利率", {
        "A": (0.25, "樂觀：半導體占比突破七成、規模效益"),
        "B": (0.235, "基準：高於 2026 年第 3 季 22.54% 約 1 個百分點（半導體占比提高）；FY2021 為 20.7%、FY2022 為 17.4%、FY2025 為 18.6%（" + SAI + "）"),
        "C": (0.215, "保守：回到 2026 年前三季水準（21.37%）")}, (0.215, 0.255)),
}
for f, (lab, d, rng_) in GTXT.items():
    for s in SC:
        v, note = d[s]
        lo, hi = rng_ if s == "B" else (None, None)
        inp(f"{f}_{s}", f"情境 {s}：{lab}", "%" if f == "gm" else "%/年", lo, v, hi, "Assumed", note or "A／C 以 B 加減設定", "區間見情境 A／B／C 三列" if s == "B" else "")
inp("gpanel", "光電面板自動化系統營收年增（FY2027 起）", "%/年", -0.15, -0.05, 0.05, "Assumed", "面板占比由早年主力降到 FY2025 的 11%（" + VOC + "）；面板廠新建投資少", "公司未揭露面板接單")
inp("goth", "其他自動化產品、數位科技營收年增（FY2027 起）", "%/年", 0.0, 0.03, 0.08, "Assumed", "含機器人相關（AI 機器人、機器狗 2026 年起出貨；諧波減速機由轉投資盟英出貨，" + DJ2 + "）、數位孿生等；尚無營收揭露",
    "人形與機器狗的營收、出貨量未找到；不另建命題模組（證據不足）")
inp("log_k", "智慧物流營收倍數（基準 1；低值 0＝把實體 AI 分部營收歸零，用來量測占估值比重）", "x", 0.0, 1.0, None, "Assumed", "敏感度專用開關", "低值案例＝實體 AI（線 3）分部對加權目標價的貢獻")

sec("D. 損益表結構")
inp("opex_el", "營業費用對營收的彈性（費用增幅 ÷ 營收增幅，相對 FY2026）", "x", 0.3, 0.5, 0.8, "Assumed",
    "2026 年前三季：營業費用 1,121.3 對去年同期約 973（＝營收 4,992 × 19.5%，" + FUG + "）＋15% ÷ 營收 +36.7% ＝ 0.41（Derived）", "研發（機器人、先進封裝新機種）與海外據點擴編會推高彈性")
inp("nonop", "業外淨額（FY2027 起，每年）", "百萬元", -60, 0.0, 60, "Assumed", SAI + "：FY2025 利息費用 50.7、利息收入 16.3、其他 38.5、匯兌 −52.8；FY2024 匯兌 +116.8", "匯兌與金融資產評價不預測；轉投資盟英 2027 年可能仍虧損（" + DJ2 + "）")
inp("tax_w", "有效稅率（第 4 季與 FY2027 起）", "%", 0.15, 0.20, 0.22, "Assumed", "台灣營利事業所得稅率 20%；FY2023 25.1%、FY2024 9.3%（" + SAI + "）；2026 年前三季 5.6%（一次性業外利益稅負低，Derived）", "有虧損扣抵與投資抵減時低於 20%")

sec("E. 現金流與股東回饋")
inp("fc_da", "折舊攤銷 ÷ 營收（FY2027 起）", "%", 0.010, 0.015, 0.020, "Assumed", "FY2025 2.5%（166.6 ÷ 6,681）、FY2026 推算約 1.7%；營收放大後比率下降", "")
inp("fc_cx", "資本支出 ÷ 營收（FY2027 起）", "%", 0.005, 0.015, 0.03, "Assumed", "FY2023–FY2025 為 1.3%／0.7%／0.6%（" + SAC + "）；" + DJ2 + "：2027 年資本支出將高於 2026 年，銅鑼二期擴建可能性高（金額未揭露）", "")
inp("fc_wc", "營運資金增加 ÷ 營收增量", "%", 0.15, 0.30, 0.40, "Assumed",
    "2026-06-30：應收 5,633＋存貨 1,349 − 應付 4,189 − 合約負債 239 ＝ 2,554 ÷ TTM 營收 7,350 ＝ 34.7%（" + SAB + "，Derived）", "系統整合專案依驗收收款，應收款高；成長期吃現金（公司 2026 年辦理現金增資與可轉債）")
inp("pay", "配息率（當年股利 ÷ 前一年歸屬母公司淨利）", "%", 0.3, 0.5, 0.7, "Assumed", "FY2024 每股 0.35 元 ÷ EPS 0.52 ＝ 67%；FY2025 虧損仍配 0.471 元（" + SAI + "）", "用於收支關卡與目標時點前的期間股利")

sec("F. 估值輸入（評價日 2026-12-31；資產負債表明細最新一期為 2026-06-30，另加期後籌資事件；2026-09-30 明細未找到）")
inp("px", "股價（2026-11-20 收盤）", "元", None, 117.5, None, "Verified", YCL + "：2464.TW 2026-11-20 收盤 117.5", "未還原股利。2026-09-03 收 222.0、11-09（財報日）收 148.5、11-20 收 117.5；個別原因未查核")
inp("px_date", "股價基準日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同上", "")
inp("tp_date", "目標價時點（股價日 ＋ 12 個月）", "日期", None, "=EDATE(px_date,12)", None, "Derived", "個股模型原則第 10 節第 26 條", "")
inp("sh_out", "已發行股數（資本額 22.93 億元 ÷ 面額 10 元）", "百萬股", None, 229.3, 231.4, "Derived", "Win 投資 2026-12（引公司月營收公告；公司概況：資本額 22.93 億元）https://winvest.tw/News/Detail/100251",
    "核對：2026-07-13 登記 216.68（" + REG + "）＋現金增資 8.5（" + SPO + "）＋盟立二轉換約 4.1 ＝ 229.3（v0.1 用 11 月頁面的 227.4）；高值 231.4＝盟立二 2026-06-30 餘額全數轉換（Assumed）。盟立三（轉換價 202.3 元，約 4.9 百萬股）價外，不計稀釋")
inp("sh_v", "評價日股數", "百萬股", None, "=sh_out", None, "Derived", "＝已發行股數", "限制員工權利新股已含在發行股數；員工認股權未取得")
inp("cash_jun", "現金及約當現金＋交易目的金融資產（2026-06-30）", "百萬元", None, "=1568+22", None, "Derived", SAB + "：現金 1,568、交易目的證券 22", "")
inp("debt_jun", "借款與公司債（2026-06-30，不含租賃）", "百萬元", None, "=1250+486.37+54.96", None, "Derived", SAB + "：短期借款 1,250、一年內到期長期負債 486.37、長期借款 54.96", "一年內到期長期負債推定主要是盟立二（第 1 季 1,304 → 第 2 季 486，減少數與可轉債轉換 10.3 百萬股相符，Derived）")
inp("cb2_jun", "盟立二可轉債餘額（2026-06-30；推定）", "百萬元", None, 486.37, None, "Derived", SAB + "：一年內到期長期負債 486.37", "公司 2026-06 公告行使贖回權，2026-08-07 收回、08-14 還本；餘額可能含其他一年內到期借款（未取得明細）")
inp("cb2_conv", "盟立二期後轉換金額（由股數推算；其餘視為現金贖回）", "百萬元", None, "=(sh_out-216.680434-spo_sh)*79", None, "Derived", "＝（已發行股數 − 2026-07-13 登記股數 − 現金增資股數）× 推定轉換價約 79 元",
    "轉換價由 2026 年第 2 季負債減少 818 ÷ 轉換 10.3 百萬股推得（Derived）；公告轉換價未找到")
inp("spo_sh", "2026 年現金增資股數", "百萬股", None, 8.5, None, "Verified", SPO + "：面額 8,500 萬元", "")
inp("spo_px", "現金增資每股發行價格", "元", 150, 170, 190, "Assumed", "發行價格未找到（公司 2026-08-26 公告，本輪未讀到原文）。生效日前收盤 192（2026-08-14），以折價約一成估", "2026-09-30 歸屬母公司權益 7,918.5 較 06-30 增加 2,213.5，扣第 3 季淨利 610.7、加回股利 102.1 後約 1,705，與現金增資約 1,445＋可轉債轉換相符（Derived 核對）")
inp("cb3_amt", "盟立三可轉債面額（2026-09 發行，三年期無擔保）", "百萬元", None, 1000.0, None, "Verified", CB3, "競拍底標 103 元；溢價未計入現金")
inp("cash_v", "現金（2026-06-30 ＋ 期後籌資事件）", "百萬元", None, "=cash_jun+spo_sh*spo_px+cb3_amt-(cb2_jun-cb2_conv)-div_fy26", None, "Derived",
    "＝06-30 現金＋現金增資＋盟立三 − 盟立二現金贖回 − 現金股利", "2026-09-30 資產負債表明細未找到（只有總資產 17,717、總負債 9,310、歸屬母公司權益 7,918.5）；下半年營運現金流由 Stub 期處理")
inp("debt_v", "借款與公司債（2026-06-30 ＋ 期後籌資事件）", "百萬元", None, "=debt_jun-cb2_jun+cb3_amt", None, "Derived", "＝06-30 借款 − 盟立二 ＋ 盟立三", "下半年借款增減未取得")
inp("lease_v", "租賃負債（2026-06-30）", "百萬元", None, "=27.51+126.6", None, "Derived", SAB + "：一年內 27.51、長期 126.6", "")
inp("inv_v", "長期投資帳面（2026-06-30；採權益法投資與金融資產）", "百萬元", None, 1329.0, None, "Verified", SAB + "：長期投資 1,329（2025 年底 1,027）", "含轉投資盟英、鞍新盟等；2026-09-30 值未找到（第 3 季業外利益若為評價利益，帳面會更高）")
inp("inv_k", "長期投資計入股權價值的比例", "x", 0.5, 1.0, 1.5, "Assumed", "以帳面計；未上市轉投資的公允價值未取得", "")
inp("mi_v", "非控制權益（2026-06-30）", "百萬元", None, 63.86, None, "Verified", SAB + "：63.86", "")
inp("stub_frac", "Stub 期（2026-06-30 → 評價日 2026-12-31）占全年比例", "年", None, 0.5, None, "Derived", "資產負債表起點為 2026-06-30，下半年的自由現金流以 FY2026 FCFF × 0.5 代", "")
inp("rf", "無風險利率（台灣 10 年期公債）", "%", None, 0.0198, None, "Verified", TWRF, "")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節：預設 5%（敏感度 4–6%）", "")
inp("crp", "台灣國家風險溢酬", "%", None, 0.0078, None, "Verified", "Damodaran 國家風險溢酬（2026-01-05）：台灣 0.78%（與 physical_ai/hiwin、techman 同值）", "")
inp("beta", "β（5 年，Blume 調整 0.67β＋0.33）", "x", "=E{r}-0.3", "=0.67*1.32+0.33", "=E{r}+0.3", "Derived", SAS + "：5 年 β 1.32（單一來源）", "敏感度 ±0.3（Assumed）")
inp("kd", "稅前負債成本", "%", None, "=47.94/((2365+1945)/2)", None, "Derived", SAI + "：TTM 利息費用 47.94 ÷ 平均總負債（2025 年底 2,365、2026-06-30 1,945；" + SAB + "）", "盟立三票面利率未取得")
inp("g_cap", "永續成長率上限", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格：3%（敏感度 2–4%），且不超過 rf → g＝MIN(g_cap, rf)", "")
inp("ronic_sp", "RONIC − WACC", "pt", None, 0.0, 0.05, "Assumed", "預設 RONIC＝WACC（新投資價值中性）；高案 +5pt", "")
inp("wacc_adj", "WACC 調整（只用於 Sens ±1pt）", "pt", -0.01, 0.0, 0.01, "Assumed", "", "")
inp("t_tgt", "評價日到目標時點（年）", "年", None, "=(tp_date-DATE(2026,12,31))/365", None, "Derived", "2026-12-31 → 目標價時點", "")
inp("w_dcf", "DCF 權重（其餘為 Comparable：同業前瞻 P/E）", "x", 0.3, 0.5, 0.7, "Assumed", "個股模型原則第 4 節預設各半", "")
inp("rel_k", "相對倍數調整係數", "x", None, 1.0, None, "Assumed", "1.00（未調整：缺盟立對同業的歷史前瞻 P/E 比值；過去兩年獲利接近零，歷史 P/E 無參考性）", "第 10 節第 18、47 條：列為承重輸入")
for s, v in (("A", 0.25), ("B", 0.50), ("C", 0.25)):
    inp(f"w_{s}", f"情境權重 {s}", "x", None, v, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "")

sec("G. 同業前瞻 P/E（最新收盤 ÷ 本專案各模型情境 B 的 FY2027 EPS，同口徑；Comparable 乘 FY2028 EPS）")
for k, lab, f, v, src in PEERS:
    inp(k, f"前瞻 P/E：{lab}", "x", None, f, None, "Derived", src + "；收盤取自 " + YCL, "分母為本專案模型值，不是賣方共識；各模型會計準則不同（J-GAAP／IFRS），只看量級")
inp("pe_med", "同業前瞻 P/E 中位數（6 家；進 Comparable）", "x", min(PEV), "=MEDIAN(" + ",".join(p[0] for p in PEERS) + ")", max(PEV), "Derived",
    "6 家中位數（同一收盤日）。台股半導體自動化與設備同業（迅得、家登、弘塑、萬潤、均豪等）不在收盤檔，報價日未取得，未納入；Symbotic、極智嘉依本專案模型 FY2027 EPS 計算逾 50 倍（獲利剛轉正），視為離群不納入",
    "低＝KION、高＝AutoStore（Derived）；少於約 8 家，不做迴歸，區間寬。未納入的台股設備同業倍數通常高於本組，方向上本組偏保守（未查核，不作依據）")
inp("fwd_vendor", "資料商前瞻 P/E 隱含 EPS（195.50 ÷ 81.12；2026-09-24 報價，第 3 季財報前）", "元", None, "=195.5/81.12", None, "Derived", SAS, "只作對照，不進模型；年度基準未標示", DV)
inp("cons_tp", "賣方平均目標價（2 位；資料商 2026-09-28 頁面，第 3 季財報前）", "元", None, 126.5, None, "Interested-party", SAS, "只作對照，不進模型", DV)

sec("H. 公司說法（只作 Recon 對照，不進公式）")
inp("ord_fy26", "公司說法：2026 全年接單", "百萬元", None, 20000.0, None, "Interested-party", DJ1 + "：有把握突破 200 億元；客戶設備訂單已達 170–180 億元", "只作對照，不進模型", CO)
inp("bklg_fy25", "公司說法：2025 年底在手訂單", "百萬元", None, 6000.0, None, "Interested-party", FUG + "：在手訂單約 60 億元，半導體占 58%", "只作對照，不進模型；法說會日 2025-12-22", CO)
inp("tgt_semi27", "公司說法：2027 年半導體營收占比", "%", None, 0.70, None, "Interested-party", DJ1 + "：2027 年占比有機會突破七成", "只作對照，不進模型", CO)
inp("tgt_log27", "公司說法：2027 年智慧自動化物流營收占比（15%–20% 中值）", "%", None, 0.175, None, "Interested-party", DJ1 + "：期望 2027 年占比達 15%–20%", "只作對照，不進模型", CO)

sec("I. v0.2 補充：11 月營收、在手訂單與第 3 季業外")
inp("nov_rev", "2026 年 11 月營收", "百萬元", None, 1178.0, None, "Verified", "Win 投資「盟立 2026 年 11 月營收 11.78 億元」（引公司月營收公告；月增 6.59%、年增 109.94%、累計 91.05 億元；公司概況：資本額 22.93 億元）https://winvest.tw/News/Detail/100251", "1–11 月 91.05 億元 − 1–10 月 79.28 億元 ＝ 11.77 億元（取整差）")
inp("bklg_nov", "公司說法：2026 年 11 月底在手訂單", "百萬元", None, 20000.0, None, "Interested-party", "盟立 2026 年 12 月法說會整理 https://blog.wistock.ai/investor-conference/2464-investor-conference-2026-q3/：逾 200 億元，半導體設備系統占 78%；接單出貨比 2.5 以上、接近 3", "用來定 FY2027 半導體年增的情境（見 D 節），不直接進公式；另有週刊引分析師稱在手約 60 億元（理財周刊 2026-11-30），與 2025 年底數字相同，應是舊值（推論）；由 2025 年底 60 億＋2026 年接單 200 億 − 營收推得約 159 億元，低於公司說法", CO)
inp("q3_gain", "第 3 季業外淨額（2026-06-30 之後才入帳，加回非營業資產）", "百萬元", None, 470.4, None, "Derived", "第 3 季稅前淨利 630.8 − 營業利益 160.3（公司第 3 季財報與前兩季相減）", "2026-06-30 的現金與長期投資不含這筆，Stub 期自由現金流也不含業外；來源未找到，但第 3 季歸屬母公司權益增加 2,213.5 百萬元與它相符")
inp("gain_k", "第 3 季業外淨額計入淨資產的比例", "x", 0.0, 1.0, None, "Assumed", "第 3 季稅額只有約 20 百萬元，這筆幾乎沒有課稅；全數計入", "低值 0＝若是無法變現的評價利益或已含在其他科目")


def build(path, ov=None, sens=None, rev=None, bid="{BID}", extra=None):
    ov = ov or {}; extra = extra or {}
    wb = openpyxl.Workbook()
    def dn(name, ref): wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額新台幣百萬元、股數百萬股、EPS 與股價為元"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未找到」或「未取得」"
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
        IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2); IN.cell(r, 10, inc)
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    FAM = [("gsemi_fy27", "半導體設備系統營收年增 FY2027"), ("gsemi_fy28", "半導體設備系統營收年增 FY2028"), ("gsemi_mid", "半導體設備系統營收年增 FY2029–FY2030"),
           ("gsemi_lt", "半導體設備系統營收年增 FY2031–FY2032"), ("glog_x27", "智慧物流 FY2027 額外年增"), ("gm", "FY2027 起毛利率"),
           ("mkt_fy26", "AS/RS 市場 2026（線 3）"), ("mkt_fy28", "AS/RS 市場 2028（線 3）"), ("mkt_fy30", "AS/RS 市場 2030（線 3）"), ("mkt_fy32", "AS/RS 市場 2032（線 3）")]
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
    H["A1"] = "Hist — 歷史財務（年度；新台幣百萬元；IFRS 合併）。資料商轉錄年報，公司原文未直接讀取；營收、毛利為取整值。公式只引用本頁（定義名稱 hist_*）"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "標記", "來源"])
    HR = [("rev", "營收", 8813, 7503, 6681, "Verified", SAI),
          ("cogs", "營業成本", "=B3-B5", "=C3-C5", "=D3-D5", "Derived", "營收 − 毛利"),
          ("gp", "營業毛利", 1523, 1377, 1244, "Verified", SAI),
          ("opex", "營業費用", "=B5-B7", "=C5-C7", "=D5-D7", "Derived", "毛利 − 營業利益（推銷管理 951.6／859.0／890.9、研發 504.1／461.6／451.0、其他 72.8／20.4／−9.4；" + SAI + "）"),
          ("op", "營業利益", 6.41, 46.81, -77.13, "Verified", SAI),
          ("pbt", "稅前淨利", 244.03, 121.61, -214.63, "Verified", SAI + "；FY2023 含處分資產利益 281.8"),
          ("tax", "所得稅", 61.27, 11.29, -45.83, "Verified", SAI),
          ("nci", "非控制權益損益", 7.79, 7.31, 3.47, "Verified", SAI),
          ("ni", "歸屬母公司淨利", 174.97, 103.01, -172.26, "Verified", SAI),
          ("sh", "加權平均股數（百萬股）", 196, 197, 205, "Verified", SAI),
          ("eps", "基本 EPS（元）", 0.89, 0.52, -0.84, "Verified", SAI),
          ("da", "折舊攤銷", "=192.19+10.24", "=168.41+8.67", "=161.25+5.39", "Derived", SAC + "：折舊攤銷＋其他攤銷"),
          ("cx", "資本支出", 116.65, 53.87, 41.0, "Verified", SAC),
          ("dps", "每股現金股利（元）", 0.5, 0.35, 0.471, "Verified", SAI),
          ("semi", "半導體占營收", 0.38, 0.47, 0.57, "Interested-party", VOC + "（引公司法說會）")]
    for i, (k, lab, a, b, c, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate((a, b, c)):
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 5, tag); H.cell(i, 6, src)
        dn(f"hist_{k}_fy23", f"Hist!$B${i}"); dn(f"hist_{k}_fy24", f"Hist!$C${i}"); dn(f"hist_{k}_fy25", f"Hist!$D${i}")
    H.column_dimensions["A"].width = 30

    # ---------------- Q（季度損益、月營收、產品別占比） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = "Q — 季度損益（新台幣百萬元；資料商轉錄季報）、2026 年月營收與產品別營收占比（公司法說會口徑）。公司未揭露各產品別的季度金額"
    QH = ["項目", "1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26", "標記", "來源", "來源誘因"]
    hdr(Q, 2, QH)
    qrows = [("營收", (1729, 1636, 1627.461, 1688.648, 1864.911, 2168.606, 2789.153), "Verified", SAQ + "；" + WG),
             ("營業毛利", (305.61, 339.92, 301.380, 297.460, 348.125, 480.836, 628.718), "Verified", SAQ + "；" + WG),
             ("營業利益", (18.54, 0.52, -39.620, -56.847, 41.838, 134.201, 160.342), "Verified", SAQ + "；" + WG + "（3Q25、4Q25 兩來源差 0.1–0.2，取玩股網）"),
             ("稅前淨利", ("未取得", "未取得", -9.383, -54.697, 53.528, 101.413, 630.764), "Verified", WG),
             ("歸屬母公司淨利", (3.58, -123.57, 1.29, -53.56, 49.17, 86.11, "=746.015-49.17-86.11"), "Verified", SAQ + "；3Q26＝前三季 746.015 − 上半年（Derived）"),
             ("基本 EPS（元）", (0.02, -0.60, 0.01, -0.26, 0.24, 0.41, 2.81), "Verified", SAQ + "；3Q26：" + UDN3Q)]
    for i, (lab, vals, tag, src) in enumerate(qrows, 3):
        Q.cell(i, 1, lab)
        for j, v in enumerate(vals):
            c = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
        Q.cell(i, 9, tag); Q.cell(i, 10, src)
    for i, (lab, num, den) in enumerate((("毛利率", 4, 3), ("營業利益率", 5, 3)), 9):
        Q.cell(i, 1, lab)
        for j in range(7):
            L = "BCDEFGH"[j]; Q.cell(i, 2 + j, f"={L}{num}/{L}{den}"); Q[f"{L}{i}"].number_format = "0.0%"
        Q.cell(i, 9, "Derived"); Q.cell(i, 10, "本頁相除")
    Q.cell(11, 1, "業外淨額（稅前淨利 − 營業利益）")
    for j in range(7):
        L = "BCDEFGH"[j]; Q.cell(11, 2 + j, f"={L}6-{L}5" if j >= 2 else "未取得")
    Q.cell(11, 9, "Derived"); Q.cell(11, 10, "本頁相減；3Q26 業外利益來源未找到")
    hdr(Q, 13, ["2026 年月營收", "5 月", "6 月", "7 月", "8 月", "9 月", "10 月", "1–10 月累計", "標記", "來源", "來源誘因"])
    Q.cell(14, 1, "營收（百萬元）")
    for j, v in enumerate((702, 813, 863, 928, 998, 1105, 7928)): Q.cell(14, 2 + j, v).font = BLUE
    Q.cell(14, 9, "Verified"); Q.cell(14, 10, VOC + "（引公司月營收公告）；" + WIN)
    Q.cell(15, 1, "年增率")
    for j, v in enumerate((0.308, 0.430, 0.621, 0.737, 0.780, 0.960, 0.4268)): Q.cell(15, 2 + j, v).font = BLUE; Q.cell(15, 2 + j).number_format = "0.0%"
    Q.cell(15, 9, "Verified"); Q.cell(15, 10, "同上")
    Q.cell(16, 1, "檢查：前三季營收＋10 月營收 − 1–10 月累計（應為 0；億元取整差 < 1）"); Q.cell(16, 2, "=ROUND(ytd_rev+oct_rev-H14,0)"); Q.cell(16, 9, "Derived"); Q.cell(16, 10, "累計 79.28 億元為取整值")
    hdr(Q, 18, ["產品別營收占比（公司法說會口徑）", "FY2023", "FY2024", "FY2025", "FY2026（本模型假設）", "", "", "", "標記", "來源", "來源誘因"])
    mixrows = [("半導體設備系統", "=hist_semi_fy23", "=hist_semi_fy24", "=mix25_semi", "=mix26_semi"), ("智慧自動化系統（智慧物流）", "未取得", "未取得", "=mix25_log", "=mix26_log"),
               ("光電面板自動化系統", "未取得", "未取得", "=mix25_panel", "=(1-mix26_semi-mix26_log)*mix25_panel/(mix25_panel+mix25_oth+mix25_dig)"),
               ("其他自動化產品", "未取得", "未取得", "=mix25_oth", "=(1-mix26_semi-mix26_log)*mix25_oth/(mix25_panel+mix25_oth+mix25_dig)"),
               ("數位科技", "未取得", "未取得", "=mix25_dig", "=(1-mix26_semi-mix26_log)*mix25_dig/(mix25_panel+mix25_oth+mix25_dig)")]
    for i, row in enumerate(mixrows, 19):
        for j, v in enumerate(row):
            Q.cell(i, 1 + j, v)
            if j: Q.cell(i, 1 + j).number_format = "0.0%"
        Q.cell(i, 9, "Interested-party"); Q.cell(i, 10, VOC + "；" + FUG + "（FY2026 欄為本模型假設）"); Q.cell(i, 11, CO)
    Q.cell(24, 1, "檢查：FY2025 占比合計 − 1（應為 0）"); Q.cell(24, 4, "=ROUND(SUM(D19:D23)-1,6)"); Q.cell(24, 5, "=ROUND(SUM(E19:E23)-1,6)"); Q.cell(24, 9, "Derived"); Q.cell(24, 10, "本頁加總")
    Q.cell(25, 1, "註：法定財報的應報導部門資訊本輪未讀到（年報未取得）；本頁產品別占比取自公司法說會資料的二手整理，百分比取整。")
    Q.column_dimensions["A"].width = 46

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = "PL — 三情境：產品別營收（半導體＝接單轉營收；智慧物流＝線 3 市場 × 參與度＋海外擴廠；其餘＝一般成長）→ 標準損益表（IFRS）→ 現金流（新台幣百萬元；FY2023–FY2025 實績、FY2026＝前三季實績＋第 4 季推算、FY2027 起模型）"
    PR = {}
    rr = 3
    KEYS = [f"c_{k}" for k, _ in SEG] + ["mkt", "rev", "chk1", "gr", "cogs", "gp", "gm", "opex", "op", "opm", "fin", "pbt", "tax", "cont", "nci", "ni", "nim", "sh", "eps", "nig",
                                         "da", "cx", "dwc", "fcff", "div", "fcfad", "pai"]
    SEGL = {"semi": "營收：半導體設備系統", "log": "營收：智慧自動化系統（智慧物流；線 3）", "panel": "營收：光電面板自動化系統", "oth": "營收：其他自動化產品", "dig": "營收：數位科技"}
    LAB = ([SEGL[k] for k, _ in SEG] +
           ["參考：AS/RS 市場（十億美元，線 3）", "營收（合併）", "檢查：產品別合計 − 營收（應為 0）", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用",
            "營業利益", "營業利益率", "業外淨額（稅前淨利 − 營業利益）", "稅前淨利", "所得稅", "稅後淨利（含非控制權益）",
            "非控制權益損益", "稅後淨利（歸屬母公司）", "淨利率", "加權平均股數（百萬股）", "EPS（基本，元）", "淨利年增率",
            "折舊攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加）", "現金股利", "自由現金流扣股利（收支關卡用）", "實體 AI 分部（智慧物流）占營收"])
    REST = "(mix25_panel+mix25_oth+mix25_dig)"
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        C1 = R["c_semi"]; C2 = R["c_dig"]
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            NAS = "未取得"
            if y <= 2025:
                yy = f"fy{str(y)[2:]}"
                for k in ("rev", "cogs", "gp", "opex", "op", "pbt", "tax", "nci", "ni", "sh", "eps", "da", "cx"): w(k, f"=hist_{k}_{yy}")
                w("gm", f"={cell('gp')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}"); w("fin", f"={cell('pbt')}-{cell('op')}")
                w("cont", f"={cell('pbt')}-{cell('tax')}"); w("nim", f"={cell('ni')}/{cell('rev')}")
                w("mkt", NAS); w("dwc", NAS); w("fcff", NAS); w("fcfad", NAS); w("div", f"=hist_dps_{yy}*{cell('sh')}")
                if y == 2025:
                    for k, _ in SEG: w(f"c_{k}", f"=hist_rev_fy25*mix25_{k}")
                    w("chk1", f"=ROUND(SUM({c}{C1}:{c}{C2})-{cell('rev')},6)"); w("pai", f"={cell('c_log')}/{cell('rev')}")
                else:
                    w("c_semi", f"=hist_rev_{yy}*hist_semi_{yy}")
                    for k in ("log", "panel", "oth", "dig"): w(f"c_{k}", NAS)
                    w("chk1", NAS); w("pai", NAS)
                if y == 2023:
                    w("gr", "=8813/10769-1"); w("nig", "=174.97/514.72-1")
                else:
                    w("gr", f"={cell('rev')}/{prev('rev')}-1")
                    w("nig", f"={cell('ni')}/{prev('ni')}-1" if y == 2024 else '="由盈轉虧"')
                continue
            if y == 2026:
                w("c_semi", "=rev_fy26*mix26_semi"); w("c_log", "=rev_fy26*mix26_log*log_k")
                for k in ("panel", "oth", "dig"): w(f"c_{k}", f"=rev_fy26*(1-mix26_semi-mix26_log)*mix25_{k}/{REST}")
                w("gp", f"=gm_fy26*{cell('rev')}"); w("opex", "=opex_fy26")
                w("fin", "=(ytd_pbt-ytd_op)+qtr4_nonop")
                w("tax", f"=(ytd_pbt-ytd_ni_all)+tax_w*({cell('pbt')}-ytd_pbt)"); w("nci", "=ytd_ni_all-ytd_ni")
                w("sh", "=(ytd_ni/ytd_eps*3+sh_v)/4")
                w("da", "=da_fy26"); w("cx", "=capex_fy26"); w("div", "=div_fy26")
                w("mkt", f"=mkt_fy26_{s}")
                w("nig", '="由虧轉盈"')
            else:
                fe = "gsemi_fy27" if y == 2027 else "gsemi_fy28" if y == 2028 else "gsemi_mid" if y <= 2030 else "gsemi_lt"
                if y == 2027: mk = f"=mkt_fy26_{s}*(mkt_fy28_{s}/mkt_fy26_{s})^0.5"
                elif y == 2028: mk = f"=mkt_fy28_{s}"
                elif y == 2029: mk = f"=mkt_fy28_{s}*(mkt_fy30_{s}/mkt_fy28_{s})^0.5"
                elif y == 2030: mk = f"=mkt_fy30_{s}"
                elif y == 2031: mk = f"=mkt_fy30_{s}*(mkt_fy32_{s}/mkt_fy30_{s})^0.5"
                else: mk = f"=mkt_fy32_{s}"
                w("mkt", mk)
                w("c_semi", f"={prev('c_semi')}*(1+{fe}_{s})")
                w("c_log", f"={prev('c_log')}*(1+part_log*({cell('mkt')}/{prev('mkt')}-1)" + (f"+glog_x27_{s})" if y == 2027 else ")"))
                w("c_panel", f"={prev('c_panel')}*(1+gpanel)")
                for k in ("oth", "dig"): w(f"c_{k}", f"={prev('c_' + k)}*(1+goth)")
                w("gp", f"=gm_{s}*{cell('rev')}")
                w("opex", f"=$F{R['opex']}*(1+opex_el*({cell('rev')}/$F{R['rev']}-1))")
                w("fin", "=nonop"); w("tax", f"={cell('pbt')}*tax_w"); w("nci", 0); w("sh", "=sh_v")
                w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}")
                w("div", f"=pay*MAX(0,{prev('ni')})")
                w("nig", f"={cell('ni')}/{prev('ni')}-1")
            w("rev", f"=SUM({c}{C1}:{c}{C2})")
            w("chk1", f"=ROUND(SUM({c}{C1}:{c}{C2})-{cell('rev')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("cogs", f"={cell('rev')}-{cell('gp')}"); w("gm", f"={cell('gp')}/{cell('rev')}")
            w("op", f"={cell('gp')}-{cell('opex')}"); w("opm", f"={cell('op')}/{cell('rev')}")
            w("pbt", f"={cell('op')}+{cell('fin')}")
            w("cont", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('cont')}-{cell('nci')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("eps", f"={cell('ni')}/{cell('sh')}")
            w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("fcfad", f"={cell('fcff')}-{cell('div')}")
            w("pai", f"={cell('c_log')}/{cell('rev')}")
        P.cell(R["c_semi"], 2, "FY2026＝FY2026 營收 × 占比；FY2027 起＝前一年 ×(1＋年增)")
        P.cell(R["c_log"], 2, "FY2027 起＝前一年 ×(1＋參與度 × 線 3 市場成長＋FY2027 額外年增)")
        P.cell(R["c_panel"], 2, "FY2027 起＝前一年 ×(1＋面板年增)")
        P.cell(R["rev"], 2, "＝產品別合計")
        P.cell(R["gp"], 2, "FY2027 起＝情境毛利率 × 營收")
        P.cell(R["opex"], 2, "FY2027 起＝FY2026 ×(1＋彈性 × 營收相對 FY2026 增幅)")
        P.cell(R["fin"], 2, "FY2026 含第 3 季一次性業外利益（來源未找到）")
        P.cell(R["tax"], 2, "FY2026＝前三季實績＋稅率 × 第 4 季稅前")
        P.cell(R["sh"], 2, "FY2026＝（前三季加權 × 3＋評價日股數）÷ 4")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 稅率)；股份基礎給付（TTM 23.6）不加回")
        P.cell(R["div"], 2, "FY2027 起＝配息率 × 前一年淨利")
        P.cell(R["dwc"], 2, "＝比率 × 營收增量")
        for k in ("gr", "gm", "opm", "nim", "nig", "pai"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 52; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = "DCF — 標準版 FCFF（NOPAT＋折舊 − 資本支出 − 營運資金增加），WACC 折現，評價日 2026-12-31，明確期 FY2027–FY2032，期中慣例；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)"
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（百萬元）"; D["B4"] = "=px*sh_v"
    D["A5"] = "負債 D（借款與公司債＋租賃）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)"; D["B8"] = "=MIN(g_cap,rf)"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金與非營業資產＝現金 − 借款與公司債 − 租賃 − 非控制權益 ＋ 長期投資 × 計入比例 ＋ 第 3 季業外淨額 × 計入比例"; D["B10"] = "=cash_v-debt_v-lease_v-mi_v+inv_v*inv_k+q3_gain*gain_k"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v)+debt_v+lease_v)+wacc_adj-wacc,9)"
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
            D[f"{c}{b+7}"] = j + 0.5; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^6"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金與非營業資產（2026-06-30 加期後籌資事件）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × Stub 比例）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("− 尚待買回金額（無）", 0),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}"),
                 ("每股價值（評價日）", f"=MAX(0,B{t+8})/sh_v"),
                 ("DCF 情境價值推到 12 個月後（×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-PL!G{R['div']}/sh_v"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到 12 個月後）", f"=MAX(0,(B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^6)+B{t+5}+B{t+6}+B{t+7})/sh_v*(1+ke)^t_tgt-PL!G{R['div']}/sh_v")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF（權重見 In 頁「DCF 權重」）＋ Comparable（同業前瞻 P/E 中位數 × 情境 FY2028 EPS，其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）。台股：對外不公開目標價"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到 12 個月後", [f"=dcf_{s}" for s in SC], "DCF 頁")
    r_cu = vrow("Comparable（未調整）：同業前瞻 P/E 中位數 × 情境 FY2028 EPS", [f"=pe_med*MAX(0,PL!H{PR[s]['eps']})" for s in SC],
                "同業倍數＝12 月 23 日股價 ÷ FY2027 每股盈餘（未來 12 個月）；目標價是 12 個月後的價格，所以乘那時的未來 12 個月，也就是 FY2028（不含 FY2026 的一次性業外利益）")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "rel_k＝1.00（未調整：缺歷史相對倍數）")
    r_tps = vrow("各情境目標價（w_dcf × DCF ＋ (1 − w_dcf) × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（元）", f"=E{r_tps}", "對外不公開（台股）"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權，進加權）", f"=E{r_ca}")
    r_cons = one("市場共識目標價（賣方 2 位平均；資料商 2026-09-28 頁面，第 3 季財報前）", "=cons_tp", "只作對照（Interested-party）")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 自由現金流扣股利合計（百萬元；情境 A／B／C）")
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})")   # 補充 7：跨頁範圍只在開頭寫一次工作表名
    vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0.0"))&"／"&IF(B{r_up}<-0.5,"已在最低級",TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,-0.5)))),"#,##0.0"))', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one("期間：模型折現（評價日 2026-12-31 → 目標價時點，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027 基本 EPS")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027 基本 EPS")
    r_pe2 = one("現價 ÷ 情境 B FY2027 EPS，相對同業中位數的倍數", f"=B{r_pe1}/pe_med", "分子分母同口徑（皆為本專案模型 FY2027 EPS）；相對重估需要的倍數＝本值")
    r_pea = one("現價 ÷ 情境 A FY2027 EPS", f"=px/PL!G{PR['A']['eps']}", "分母：模型情境 A FY2027 基本 EPS")
    r_core = one("FY2026 EPS 扣除第 3 季一次性業外利益後（情境 B；粗估，未調稅）", f"=(PL!F{PR['B']['ni']}-(630.764-160.342))/PL!F{PR['B']['sh']}", "第 3 季業外淨額 470.4（Q 頁）全數視為一次性")
    r_pai = one("實體 AI 分部（智慧物流）占 FY2026 合併營收（情境 B）", f"=PL!F{PR['B']['pai']}")
    r_pai30 = one("實體 AI 分部（智慧物流）占 FY2030 合併營收（情境 B）", f"=PL!J{PR['B']['pai']}")
    r_semi = one("半導體設備系統占 FY2027 合併營收（情境 B）", f"=PL!G{PR['B']['c_semi']}/PL!G{PR['B']['rev']}")
    r_paiv = one("實體 AI 分部占加權目標價（智慧物流營收歸零時加權目標價的降幅；建置時整本重算的快照）", extra.get("pai_val", 0), "Sens 頁 log_k 低值案例")
    r_g1 = one("檢查：收支關卡情境 B 合計 − PL 頁 FY2026–FY2030 五格相加（應為 0）", "=ROUND(C{0}-(PL!F{1}+PL!G{1}+PL!H{1}+PL!I{1}+PL!J{1}),6)".format(r_gate, PR["B"]["fcfad"]))
    r_o1 = one("對照（舊年度口徑）：同業前瞻 P/E 中位數 × FY2027 EPS（情境加權）", "=" + "+".join(f"w_{s}*pe_med*MAX(0,PL!G{PR[s]['eps']})" for s in SC), "v0.1 的算法，少算一年；只作對照")
    r_o2 = one("對照（舊年度口徑）：加權目標價的上檔", f"=(w_dcf*B{r_dcft}+(1-w_dcf)*B{r_o1}*rel_k)/px-1", "只作對照"); V[f"B{r_o2}"].number_format = "0.0%"; V[f"B{r_o1}"].number_format = "#,##0.0"
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_pai, r_pai30, r_semi, r_paiv): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.0"
    for rr_ in (r_tp, r_dcft, r_cmpt): V[f"B{rr_}"].number_format = "#,##0.0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd1=r_pd1, pd2=r_pd2, pe=r_pe, pe1=r_pe1, pe2=r_pe2, pea=r_pea, gj=r_gj, cons=r_cons, wk=r_wk,
              pai=r_pai, pai30=r_pai30, semi=r_semi, paiv=r_paiv, core=r_core, vg=r_vg, o1=r_o1, o2=r_o2)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司說法、資料商共識對照；反解（整本重算）。公司未提供財務預測（2026-09-04 重大訊息澄清）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或共識", "差", "說明"])
    B_ = PR["B"]
    rc = [("FY2026 第 4 季營收 vs 第 3 季實績（公司：第 4 季優於第 3 季）", "=qtr4_rev", "=Q!H3", "公司說法為方向，無金額（Interested-party）"),
          ("FY2026 營收 vs 媒體報導「重回百億」", f"=PL!F{B_['rev']}", "=10000", "公司 2026-09-04 澄清未主動提供財務預測數字；只作量級對照"),
          ("2026 全年接單（公司說法）÷ FY2026 營收（模型）", f"=ord_fy26/PL!F{B_['rev']}", "=1", "接單 ÷ 營收大於 1 表示在手訂單增加"),
          ("2026 年 11 月底在手訂單（公司法說會）vs FY2027 營收（模型）", "=bklg_nov", f"=PL!G{B_['rev']}", "Interested-party；差為正＝在手訂單足以涵蓋模型 FY2027 營收，瓶頸在產能與驗收"),
          ("FY2027 營收 vs 第 4 季年化（模型）", f"=PL!G{B_['rev']}", "=qtr4_rev*4", "10、11 月為實績；v0.1 的 FY2027 營收低於這個水準"),
          ("推估 2026 年底在手訂單（2025 年底＋接單 − 營收）vs FY2027 營收（模型）", f"=bklg_fy25+ord_fy26-PL!F{B_['rev']}", f"=PL!G{B_['rev']}", "左：Derived（兩個公司說法相加減）；差為正＝在手訂單足以涵蓋模型 FY2027 營收"),
          ("FY2027 半導體占營收 vs 公司說法（有機會突破七成）", f"=PL!G{B_['c_semi']}/PL!G{B_['rev']}", "=tgt_semi27", "Interested-party"),
          ("FY2027 智慧物流占營收 vs 公司期望（15%–20% 中值）", f"=PL!G{B_['pai']}", "=tgt_log27", "模型低於公司期望：半導體成長更快，且物流額外年增只取基準值"),
          ("FY2027 EPS（模型 B）vs 資料商前瞻 P/E 隱含 EPS", f"=PL!G{B_['eps']}", "=fwd_vendor", "資料商值為第 3 季財報前（2026-09-24），年度基準未標示；只作對照"),
          ("加權目標價 vs 賣方平均目標價", "=tp", "=cons_tp", "賣方 2 位平均（2026-09-28 頁面，財報前；當時股價 195.5）；只作對照"),
          ("FY2027 營業利益率（模型 B）vs 歷史高點 FY2021", f"=PL!G{B_['opm']}", "=691.94/9861", "FY2021 營業利益 691.94 ÷ 營收 9,861（資料商）；模型高於歷史高點，依賴毛利率與費用彈性假設")]
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，建置程式批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 64; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（建置程式以 LibreOffice 批次重算每一案例）；結果為常數快照"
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
    SE.cell(sr + 1, 1, "說明：相對倍數係數 rel_k 基準即為 1.00（未調整），故「相對倍數係數＝1」案例＝基準。線 3 市場 mkt_fy26／mkt_fy28／mkt_fy30／mkt_fy32 的 B 列不另設區間（線模型低／高已作情境 C／A）。sh_out 高值、log_k 低值、ronic_sp 高值為單邊案例。")
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線 3 倉儲物流自動化線模型成品「下游取數」頁；線模型檔內代號 WH_*）；與線模型不一致的自設值標明理由，不靜默改口徑"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    rec = [("AS/RS 市場 2026（低／基準／高）", "3", "10.45／10.69／10.93", "十億美元", "MarketsandMarkets 口徑（含製造、汽車）", L5 + " 下游取數!C8:E8（WH_ASRS_MKT_2026）", "Derived", "In mkt_fy26_C／mkt_fy26_B／mkt_fy26_A → PL 智慧物流營收成長", "一致（照取）"),
           ("AS/RS 市場 2028（低／基準／高）", "3", "11.75／12.58／13.43", "十億美元", "同上", L5 + " 下游取數!C9:E9（WH_ASRS_MKT_2028）", "Derived", "In mkt_fy28_*", "一致"),
           ("AS/RS 市場 2030（低／基準／高）", "3", "13.2／14.8／16.5", "十億美元", "同上", L5 + " 下游取數!C10:E10（WH_ASRS_MKT_2030）", "Derived", "In mkt_fy30_*", "一致"),
           ("AS/RS 市場 2032（低／基準／高）", "3", "14.28／16.94／19.60", "十億美元", "同上；2031 起為假設成長", L5 + " 下游取數!C11:E11（WH_ASRS_MKT_2032）", "Derived", "In mkt_fy32_*", "一致"),
           ("智慧物流營收成長 ÷ 市場成長（參與度）", "3", "0.5／1.0／1.5（自設）", "x", "盟立智慧自動化系統營收 vs 全球 AS/RS 市場", "本模型 In part_log", "Assumed", "PL 智慧物流列", "自設：線模型沒有盟立份額；線模型為全球口徑且以美國人工為基準，盟立在台灣與東南亞，對照不完全"),
           ("智慧物流 FY2027 額外年增（EMS 客戶海外擴廠）", "3", "0%／25%／50%（情境 C／B／A；自設）", "%", "公司個別訂單因素", "本模型 In glog_x27_A／B／C", "Assumed", "PL 智慧物流列 FY2027", "不一致（自設）：線模型無個別公司訂單變數；依公司說法（期望 2027 年占比 15%–20%）設定且低於公司期望"),
           ("半導體設備系統（晶圓廠、封裝廠、載板廠的廠內搬運）需求", "—", "未納入線 3", "—", "線 3 為倉儲物流單位經濟，不含半導體廠內搬運", "地圖 positions.csv：實體 AI 營收曝險判為「中」", "—", "PL 半導體設備系統列（占 FY2026 營收約 65%）", "不一致（自設）：以公司接單與在手訂單說法建模（半導體營收年增，Assumed），線模型無對應變數；結論主要靠此項"),
           ("AMR 市場、AMR／AS/RS 回本期、每訂單行成本、人形每小時成本", "3", "未使用", "—", "線模型單位經濟（美國、貨到人）", L5 + " 下游取數!C4:E7、C12:E20", "Derived", "未進公式", "未使用：盟立未揭露 AMR／AGV 出貨與單價（產能目標每年 200 台），人形與機器狗無營收揭露"),
           ("亞太倉儲自動化營收 2025 年 −8%（Interact）", "3", "只作依據", "%", "線模型追蹤指標", L5 + " 追蹤指標!D6", "Verified", "未進公式（part_log 區間的依據之一）", "一致（照引）")]
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    n0 = 3 + len(rec) + 1
    RE.cell(n0, 1, "多角化揭露（補充工作單第 5 點）").font = BOLD
    RE.cell(n0 + 1, 1, f'="實體 AI 分部（智慧自動化系統：智慧物流與自動倉儲，線 3）占合併營收：FY2025 約 "&TEXT(mix25_log,"0%")&"（公司法說會口徑）、FY2026 "&TEXT(Val!B{r_pai},"0.0%")&"（本模型假設）、FY2030 情境 B "&TEXT(Val!B{r_pai30},"0.0%")&"；不到一半，照建整家模型。"')
    RE.cell(n0 + 2, 1, f'="實體 AI 分部占估值：把智慧物流營收歸零時，加權目標價下降 "&TEXT(Val!B{r_paiv},"0.0%")&"（整本重算快照；費用不隨之調整，為上界）。"')
    RE.cell(n0 + 3, 1, f'="評等主要由半導體設備系統決定：該分部占 FY2027 合併營收 "&TEXT(Val!B{r_semi},"0.0%")&"（情境 B），其 FY2027 年增、毛利率與同業倍數是敏感度最大的輸入；倉儲物流線 3 的市場變數只影響一成多的營收。"')
    RE.cell(n0 + 4, 1, "人形機器人、機器狗、諧波減速機（轉投資盟英）：公司未揭露營收與出貨量，本模型不建命題模組，只在「其他自動化產品」列以一般成長處理，並在長期投資以帳面計價。")
    RE.column_dimensions["A"].width = 44; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    risks = [("半導體資本支出循環反轉、先進封裝擴產延後", "是（半導體年增情境 C）", "半導體占營收約六成五；專案依客戶廠務進度認列", "月營收年增率、公司接單與在手訂單說法、主要封測與載板廠資本支出"),
             ("接單轉營收速度受產能限制", "部分（半導體 FY2027 年增區間）", "公司 2026 年擴產三到四成，接單卻約為營收兩倍", "季營收、產能與人力擴充、銅鑼二期決策"),
             ("專案毛利率波動（新機種、海外專案）", "是（毛利率情境與區間）", "歷史毛利率 17%–22%", "季毛利率"),
             ("營運資金吃緊、再度籌資", "是（營運資金比率、收支關卡）", "應收款高，成長期自由現金流為負；2026 年已辦現金增資與可轉債", "營運現金流、應收帳款天數、籌資公告"),
             ("第 3 季一次性業外利益不可持續", "是（FY2027 起業外為零）", "來源未找到；Comparable 用 FY2028 EPS，不含該利益", "季報業外明細"),
             ("盟立三可轉債轉換（稀釋）", "否", "轉換價 202.3 元高於現價，視為負債；全數轉換約增 4.9 百萬股（約 2%）", "股價對轉換價、轉換公告"),
             ("轉投資（盟英諧波減速機、鞍新盟機器人、泰國合資）虧損或評價變動", "部分（長期投資計入比例）", "盟英 2027 年可能仍虧損（公司發言人）；帳面 2026-09-30 值未找到", "權益法損益、轉投資公告"),
             ("人形機器人與機器狗業務", "否", "無營收、出貨量與單價揭露；證據不足以建模", "公司法說會、出貨公告"),
             ("匯率（美元、人民幣）", "否", "FY2024 匯兌利益 116.8、FY2025 匯兌損失 52.8；未預測", "季報匯兌損益")]
    for i, row in enumerate(risks, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate([MOPS3Q, UDN3Q, WG, SAI, SAQ, SAB, SAC, SAS, WIN, DJ1, DJ2, FUG, VOC, CB3, SPO, REG,
                            "公司 2026-09-04 重大訊息：澄清媒體報導（未主動提及財務預測數字）https://tw.stock.yahoo.com/news/盟立-澄清媒體報導-015400223.html",
                            "鉅亨網 2026-06-16：盟立二可轉債行使贖回權公告更正 https://news.cnyes.com/news/id/6501669",
                            YCL, TWRF, L5 + "（下游取數、追蹤指標）",
                            "physical_ai/daifuku、kion、autostore、fanuc、yaskawa、hiwin、techman 成品與 README（同業 FY2027 EPS）",
                            "physical_ai/map/profiles/2464.md（公司背景；數字另行查證）"], 1):
        SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"盟立自動化 Mirle（2464.TW）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = '="資料截止日 2026-12-24（第 3 季財報 2026-11-09、11 月營收 2026-12-09、法說會 2026-12-10）；成品日 2026-12-24；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"0.0")&" 元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = "命題：盟立是台灣的廠內搬運與自動倉儲系統整合商，營收約六成五來自半導體廠（先進封裝、載板、晶圓廠）的搬運設備，倉儲物流自動化（線 3）只占一成多；股價由先進封裝擴產帶來的接單能多快轉成營收、營業利益率能拉到多高決定"
    RD["A4"] = (f'="在 FY2027 半導體營收情境 B 年增 "&TEXT(gsemi_fy27_B,"0%")&"、FY2027 起毛利率 "&TEXT(gm_B,"0.0%")&"、同業前瞻 P/E 中位數 "&TEXT(pe_med,"0.0")&" 倍的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"0.0")&" 元（DCF "&TEXT(Val!B{r_dcft},"0.0")&"、Comparable "&TEXT(Val!B{r_cmpt},"0.0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–FY2030 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬元）；投資建議 "&Val!B{r_rec}&"（台股：對外不公開目標價）"')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = "失效條件（可觀察）：月營收年增率連三個月低於三成；季毛利率跌破兩成；公司下修全年接單或在手訂單能見度縮短；再度辦理現金增資"
    RD["A7"] = "範圍：IFRS 合併；不讀 Siliconomics／Tokenomics／Wattonomics（算力線）；自用 AI 讀法等規格條文不適用。法定財報部門資訊與 2026-09-30 資產負債表明細未找到，產品別占比取自法說會資料的二手整理。HTML 展示層見 dist/ 同名 .html（不放目標價）"
    RD["A8"] = (f'="命題回覆：問：接單能否支持現價？答：情境 B 的 FY2027 營收 "&TEXT(PL!G{B_["rev"]},"#,##0")&" 百萬元（年增 "&TEXT(PL!G{B_["gr"]},"0%")&"）、營業利益率 "&TEXT(PL!G{B_["opm"]},"0.0%")&"、EPS "&TEXT(PL!G{B_["eps"]},"0.00")&" 元，現價為其 "&TEXT(Val!B{r_pe1},"0.0")&" 倍，同業中位數 "&TEXT(pe_med,"0.0")&" 倍；即使用情境 A 的 FY2027 EPS，現價仍為其 "&TEXT(Val!B{r_pea},"0.0")&" 倍。上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"（模型輸出，非獨立證據；半導體年增與毛利率為假設）。"')
    RD["A9"] = (f'="多角化揭露：實體 AI 分部（智慧自動化系統，即智慧物流與自動倉儲，線 3）占 FY2026 合併營收 "&TEXT(Val!B{r_pai},"0.0%")&"（本模型假設；FY2025 公司口徑約 "&TEXT(mix25_log,"0%")&"），占加權目標價約 "&TEXT(Val!B{r_paiv},"0.0%")&"（智慧物流營收歸零時的降幅）；評等主要由半導體設備系統決定（占 FY2027 營收 "&TEXT(Val!B{r_semi},"0.0%")&"）。"')
    RD["A10"] = (f'="獲利品質：2026 年前三季 EPS "&TEXT(ytd_eps,"0.00")&" 元，其中第 3 季業外淨額 "&TEXT(Q!H11,"#,##0")&" 百萬元（來源未找到，視為一次性）；扣除後 FY2026 EPS 約 "&TEXT(Val!B{r_core},"0.00")&" 元（情境 B，粗估）。第 3 季營業利益率 "&TEXT(Q!H10,"0.0%")&"。"')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_mirle")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 12):
        chunk = srcs[i:i + 12]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_mirle"]); continue
        else:
            raise RuntimeError("soffice 逾時兩次")
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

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
    d = tempfile.mkdtemp(prefix="ml_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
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

CASES = [  # (鍵, 驅動白話)
    ("qtr4_k", "12 月營收相對 10、11 月平均"), ("qtr4_gm", "第 4 季毛利率"), ("qtr4_opex", "第 4 季營業費用率"), ("qtr4_nonop", "第 4 季業外淨額"),
    ("mix26_semi", "FY2026 半導體營收占比"), ("mix26_log", "FY2026 智慧物流營收占比"), ("capex_fy26", "FY2026 資本支出"),
    ("gsemi_fy27_B", "半導體營收年增 FY2027（情境 B）"), ("gsemi_fy28_B", "半導體營收年增 FY2028（情境 B）"), ("gsemi_mid_B", "半導體營收年增 FY2029–30（情境 B）"),
    ("gsemi_lt_B", "半導體營收年增 FY2031–32（情境 B）"), ("part_log", "智慧物流參與度（相對線 3 市場成長）"), ("glog_x27_B", "智慧物流 FY2027 額外年增（情境 B）"),
    ("gpanel", "面板自動化營收年增"), ("goth", "其他自動化與數位科技營收年增"), ("log_k", "智慧物流營收歸零（實體 AI 分部占估值）"),
    ("gm_B", "FY2027 起毛利率（情境 B）"), ("opex_el", "營業費用彈性"), ("nonop", "業外淨額（FY2027 起）"), ("tax_w", "有效稅率"),
    ("fc_da", "折舊 ÷ 營收"), ("fc_cx", "資本支出 ÷ 營收"), ("fc_wc", "營運資金 ÷ 營收增量"), ("pay", "配息率"),
    ("sh_out", "已發行股數（盟立二全數轉換）"), ("spo_px", "現金增資發行價格"), ("inv_k", "長期投資計入比例"), ("gain_k", "第 3 季業外淨額計入比例"),
    ("beta", "β"), ("erp", "股權風險溢酬"), ("g_cap", "永續成長率上限"), ("ronic_sp", "RONIC − WACC"), ("wacc_adj", "WACC ±1pt"), ("w_dcf", "DCF 權重"), ("pe_med", "同業前瞻 P/E 中位數")]


def solve_batch(key, lo, hi, targets, n1=9, n2=5):
    """格點批次重算 → 對每個目標上檔找相鄰兩點，再以細格點精修一次並線性內插。"""
    xs = [lo + (hi - lo) * i / (n1 - 1) for i in range(n1)]
    res = run_cases([(f"g{i}", {key: x}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = [a + (b_ - a) * i / (n2 - 1) for i in range(n2)]; r2 = run_cases([(f"f{i}", {key: x}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(n2)]
        j = next(i for i in range(n2 - 1) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def scan_names(path):
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names.keys())
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return len(names), bad


def main():
    jobs = [("base", {})]; meta = []
    for k, drv in CASES:
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if k == "beta": v = BETA_B + (-0.3 if side == "lo" else 0.3)
            if v is None: continue
            b_ = in_val(k, "base")
            if isinstance(b_, (int, float)) and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    px0 = base["tp"] / (1 + base["up"])   # 換價後的現價（v0.1 誤用 2026-11-20 錨點價算替代法上檔）
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    for c in cases: print(c["key"], c["drv"], round(c["tp"], 1), c["rt"])
    pai_val = 1 - res["log_k_lo"]["tp"] / base["tp"]
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in (("gsemi_fy27_B", in_val("gsemi_fy27_B", "base"), -0.3, 3.7, "情境 B 的 FY2027 半導體營收年增（其他不變，整本重算；情境 A／C 不動；之後年度在此基礎上成長）"),
                                    ("gm_B", in_val("gm_B", "base"), 0.15, 0.47, "情境 B 的 FY2027 起毛利率（情境 A／C 不動）"),
                                    ("pe_med", base["pe"], 0.0, 80.0, "同業前瞻 P/E 中位數（Comparable；三情境同動，DCF 不受影響）")):
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower])
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None or (tgt != 0.0 and tgt is None): continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:g}～{hi_:g} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    bid = f"mirle-{VER}-{fingerprint()}"
    sens = dict(build_id=bid, base=base, cases=cases, fp=fingerprint(), pai_val=pai_val)
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="mlf_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    VR, PR, DR = build(raw, {}, sens, revs, bid, dict(pai_val=pai_val))
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    OUT = os.path.join(dist, NAME)
    shutil.copy(out, OUT); shutil.rmtree(tmp, ignore_errors=True)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    # 補充 7：收支關卡公式結尾不得是工作表名接數字，且數值＝PL 頁 FY2026–FY2030 五格相加
    wbf = openpyxl.load_workbook(OUT); gate_chk = []
    for j, s in enumerate(SC):
        f = wbf["Val"].cell(VR["gate"], 2 + j).value
        five = sum(wbv["PL"][f"{c}{PR[s]['fcfad']}"].value for c in "FGHIJ"); got = wbv["Val"].cell(VR["gate"], 2 + j).value
        ok = bool(re.search(r"PL!F\d+:J\d+\)$", f)) and abs(five - got) < 1e-6
        gate_chk.append((s, f, got, five, ok)); print("收支關卡公式", s, f, round(got, 3), round(five, 3), "符合" if ok else "不符")
    assert all(g[4] for g in gate_chk)
    nn, bad = scan_names(OUT); print("具名儲存格", nn, "不合規", bad); assert not bad
    json.dump(dict(company="mirle", ticker="2464.TW", model_sheet="PL",
                   official_segments=[dict(name=n, label=l, period="FY2025（營收 × 公司法說會占比）", value=round(6681 * v, 1), unit="百萬元", source=VOC + "；" + FUG)
                                      for n, l, v in (("半導體設備系統", "營收：半導體設備系統", 0.57), ("智慧自動化系統", "營收：智慧自動化系統（智慧物流；線 3）", 0.16),
                                                      ("光電面板自動化系統", "營收：光電面板自動化系統", 0.11), ("其他自動化產品", "營收：其他自動化產品", 0.11), ("數位科技", "營收：數位科技", 0.05))],
                   sublines=[], check_labels=["檢查：產品別合計 − 營收（應為 0）"],
                   note="法定財報的應報導部門資訊本輪未讀到；本檔以公司法說會固定揭露的產品別營收占比（半導體設備系統、智慧自動化系統、光電面板自動化系統、其他自動化產品、數位科技）當營收分部，金額＝FY2025 合併營收 × 占比（Derived，占比取整）。PL 頁有「檢查：產品別合計 − 營收」。"),
              open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    checks = []
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE],
                ["physical_ai/mirle/gen_html_json.py", OUT], ["tools/company_html/build_company_html.py", HERE],
                ["tools/company_html/check_company_html.py", HERE], ["tools/company_html/check_layout_v13.py", OUT[:-5] + ".html", "--xlsx", OUT]):
        p = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], cwd=ROOT, capture_output=True, text=True)
        last = (p.stdout.strip().splitlines() or p.stderr.strip().splitlines() or [""])[-1]
        last = last.replace(ROOT + "/", "")
        if p.returncode and not last: last = (p.stdout + p.stderr).strip()[-300:]
        checks.append((os.path.basename(cmd[0]), p.returncode, last)); print(os.path.basename(cmd[0]), "結束碼", p.returncode, "|", p.stdout.strip()[-600:], p.stderr.strip()[-300:])
    write_readme(OUT, VR, PR, DR, bid, sens, revs, checks, nn, gate_chk)
    if any(c[1] for c in checks): sys.exit(1)


def write_readme(path, VR, PR, DR, bid, sens, revs, checks, nn, gate_chk):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]; Q = wb["Q"]
    g = lambda c: V[c].value
    f1 = lambda x: f"{x:,.1f}"; f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"; p1 = lambda x: f"{x*100:.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:10]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    def yr(s, k, fmt="{:,.0f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f1(g(chr(66+i)+str(VR['dcfr'])))} | {f1(g(chr(66+i)+str(VR['cu'])))} | {f1(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    nflip = sum(1 for c in sens["cases"] if c["rt"] != sens["base"]["rt"])
    YS = range(2023, 2033)
    rows = "\n".join(f"| {P.cell(PR['B']['c_' + k], 1).value} | {yr('B', 'c_' + k)} |" for k, _ in SEG)
    tvs = wb["DCF"][f"B{DR['B']['tvs']}"].value
    chk = "\n".join(f"  - `{n}`：{'通過' if rc == 0 else '未通過（結束碼 ' + str(rc) + '）'}｜{last}" for n, rc, last in checks)
    gt = "；".join(f"情境 {s} {got:,.1f}（五格相加 {five:,.1f}）" for s, f, got, five, ok in gate_chk)
    txt = f"""# physical_ai/mirle — 盟立自動化 Mirle（2464.TW）個股模型 {VER}

<!-- 本檔由 build_mirle.py 依成品重算值產生；數字不手寫。 -->

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

> 亞太掛牌（台股）。網站與 HTML 展示層不公開本檔目標價（含賣方目標價）；本 README 與 xlsx 為內部檔。

**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：2026 年接單尚未轉成營收、公司未提供財務預測、產品別金額未揭露；相關輸入給區間並標 Assumed／Derived，結論只在證據邊界內成立。

**多角化揭露（先看這裡）：** {RD['A9'].value.split('：', 1)[1]} 實體 AI 分部占營收不到一半，仍照建整家模型（補充工作單第 5 點）；人形機器人、機器狗與諧波減速機（轉投資盟英）沒有營收揭露，未建命題模組。

**沒有做與缺口：**
1. **法定財報原文未直接讀取**：年度與季度數字取自資料商轉錄與公告轉載；法定應報導部門資訊、前十大客戶未找到。產品別占比是法說會資料的二手整理（百分比取整），FY2026 各產品別金額為假設。
2. **2026-09-30 資產負債表明細未找到**（只有總資產、總負債、歸屬母公司權益）：淨現金以 2026-06-30 明細加期後籌資事件（現金增資、盟立三、盟立二贖回與轉換、股利）推算，下半年營運現金流以 Stub 期代。
3. **第 3 季業外利益 {Q['H11'].value:,.0f} 百萬元的來源未找到**：視為一次性，不進 FY2027 起的獲利；v0.2 起把這筆加回淨資產（每股約 {inv('q3_gain') * inv('gain_k') / inv('sh_v'):.1f} 元）。
4. **現金增資發行價格未找到**（假設 {inv('spo_px'):.0f} 元，區間 150–190）；盟立二轉換價未找到（由負債與股數變動推得約 79 元）；已發行股數取資料商公司概況的資本額。
5. 台股半導體自動化與設備同業不在收盤檔，報價日未取得，未納入 Comparable；賣方共識 EPS 只有資料商前瞻 P/E 的隱含值（財報前）。
6. 未建季度模型、反向 DCF 頁（以整本重算反解代替）。v0.2 由沒有參與 v0.1 的代理檢查。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{RD['A10'].value}

**讀法：** 現價是模型情境 B 的 FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍，為同業中位數（{inv('pe_med'):.1f} 倍）的 {g(f"B{VR['pe2']}"):.2f} 倍；用情境 A 的 EPS 也有 {g(f"B{VR['pea']}"):.1f} 倍。情境 B 終值占 EV {tvs:.0%}。結論主要建立在 Assumed 的半導體營收年增（FY2027、FY2028）、毛利率、營業費用彈性，以及 Derived 的同業 P/E 上；歷史財務與前三季實績為 Verified（資料商轉錄）。線 3 倉儲物流市場變數（Derived）只影響一成多營收，不是承重項。

**評等穩健性（高不確定性原則第三節第 3 項）：** 單一輸入取區間兩端與只看單一情境的 {len(sens['cases'])} 個案例中，有 {nflip} 個改變評等；全部案例出現的評等：{'、'.join(rts)}。

## 估值（評價日 2026-12-31；目標時點＝股價基準日後 12 個月）
| 情境 | DCF（推到目標時點） | Comparable（P/E × FY2028 EPS） | 情境目標價 | 收支關卡（FY2026–FY2030 FCF 扣股利，百萬元） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f1(tp)} 元**（DCF {f1(dcf)}、Comparable {f1(cmp_)}），現價 {inv('px'):.1f}（{str(inv('px_date'))[:10]} 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")} → 投資建議 **{g(f"B{VR['rec']}")}**。賣方平均目標價 {inv('cons_tp'):.1f}（2 位，2026-09 頁面，財報前），只作對照。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC）50%＋Comparable 50%（同業 6 家前瞻 P/E 中位數 {inv('pe_med'):.2f} 倍 × 各情境 FY2028 EPS）。相對倍數係數 1.00（未調整）。
- **Comparable 取用年度 FY2028（v0.2 起）。** 同業倍數＝12 月 23 日股價 ÷ FY2027 每股盈餘（未來 12 個月）；目標價是 12 個月後的價格，所以乘那時的未來 12 個月，也就是 FY2028。改用 v0.1 的 FY2027 口徑，同業比較為 {f1(g(f"B{VR['o1']}"))} 元、加權上檔 {pc(g(f"B{VR['o2']}"))}。同業倍數口徑：最新收盤 ÷ 本專案各模型情境 B 的 FY2027 EPS（Daifuku {inv('pe_daifuku'):.1f}、KION {inv('pe_kion'):.1f}、AutoStore {inv('pe_autostore'):.1f}、Fanuc {inv('pe_fanuc'):.1f}、安川 {inv('pe_yask'):.1f}、上銀 {inv('pe_hiwin'):.1f}；出處見 In 頁 G 節）。
- 收支關卡三情境公式為 `SUM(PL!F:J)` 單一工作表前綴寫法（補充 7），數值核對：{gt}。情境 B 合計 {g(f"B{VR['vg']}"):,.0f} 百萬元。

## 營收與標準損益（情境 B，新台幣百萬元；FY2023–FY2025 實績、FY2026 前三季實績＋第 4 季推算、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
{rows}
| 營收（合併） | {yr('B','rev')} |
| 毛利率 | {yr('B','gm','{:.1%}')} |
| 營業利益 | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 歸屬母公司淨利 | {yr('B','ni')} |
| EPS（元） | {yr('B','eps','{:.2f}')} |
| FCFF | {yr('B','fcff')} |

- FY2023、FY2024 只有半導體占比（38%、47%），其餘產品別未取得。FY2026 淨利含第 3 季一次性業外利益。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- FY2026：前三季實績＋第 4 季營收＝10 月 {inv('oct_rev'):,.0f}＋11 月 {inv('nov_rev'):,.0f} 百萬元實績＋12 月（兩個月平均 × {inv('qtr4_k'):.2f}，區間 0.85–1.20）、第 4 季毛利率 {p1(inv('qtr4_gm'))}、費用率 {p1(inv('qtr4_opex'))}；半導體占比 {inv('mix26_semi'):.0%}（60–70%）、智慧物流 {inv('mix26_log'):.0%}（10–16%）。
- 半導體營收年增（A／B／C）：FY2027 {inv('gsemi_fy27_A'):.0%}／{inv('gsemi_fy27_B'):.0%}／{inv('gsemi_fy27_C'):.0%}；FY2028 {inv('gsemi_fy28_A'):.0%}／{inv('gsemi_fy28_B'):.0%}／{inv('gsemi_fy28_C'):.0%}；FY2029–30 {inv('gsemi_mid_A'):.0%}／{inv('gsemi_mid_B'):.0%}／{inv('gsemi_mid_C'):.0%}；FY2031–32 {inv('gsemi_lt_A'):.0%}／{inv('gsemi_lt_B'):.0%}／{inv('gsemi_lt_C'):.0%}。依據：公司 12 月法說會稱 11 月底在手訂單逾 200 億元、半導體占 78%，能見度到 2028 年第 1 季；FY2027 情境 B 合併營收是第 4 季年化的 {P[f"G{PR['B']['rev']}"].value / (4 * inv('qtr4_rev')):.2f} 倍（Interested-party，單一來源）；有效獨立路徑 1 條（公司說法），月營收年增（10、11 月 +96%、+110%）為方向佐證。
- 智慧物流：線 3 AS/RS 市場成長（Derived）× 參與度 {inv('part_log'):.1f}（0.5–1.5）＋ FY2027 額外年增 {inv('glog_x27_A'):.0%}／{inv('glog_x27_B'):.0%}／{inv('glog_x27_C'):.0%}（A／B／C）。面板年增 {inv('gpanel'):.0%}、其他 {inv('goth'):.0%}。
- 毛利率 FY2027 起 {p1(inv('gm_A'))}／{p1(inv('gm_B'))}／{p1(inv('gm_C'))}；營業費用彈性 {inv('opex_el'):.1f}；業外 0；稅率 {inv('tax_w'):.0%}。
- 現金流：折舊 {p1(inv('fc_da'))}、資本支出 {p1(inv('fc_cx'))}（占營收）、營運資金 {inv('fc_wc'):.0%} × 營收增量；配息率 {inv('pay'):.0%}。
- 折現：rf 1.98%（逾期）、β {inv('beta'):.3f}（單一來源）、ERP 5%、CRP 0.78%、g＝MIN(3%, rf)、RONIC＝WACC。評價日股數 {inv('sh_v'):.1f} 百萬股；淨現金與非營業資產 {wb['DCF']['B10'].value:,.0f} 百萬元（現金 {inv('cash_v'):,.0f} − 借款與公司債 {inv('debt_v'):,.0f} − 租賃 {inv('lease_v'):,.0f} − 非控制權益 ＋ 長期投資 {inv('inv_v'):,.0f}）。盟立三視為負債，不計稀釋。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| FY2027–28 半導體營收年增（gsemi_fy27、gsemi_fy28） | 月營收年增率；公司接單與在手訂單說法；FY2027 各季營收 |
| FY2027 起毛利率（gm） | 季毛利率（2026 年第 3 季 22.54%） |
| 營業費用彈性（opex_el） | 季營業費用率（2026 年第 3 季 16.8%） |
| 同業 P/E（pe_med） | 同業前瞻 P/E 換算到同一日期後的中位數（目前 6 家） |
| 營運資金比率（fc_wc） | 營運現金流、應收帳款與合約負債 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 敏感度（整本重算；Sens 頁；影響最大的 10 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f1(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁。距最近級距邊界 {g(f"B{VR['dist']}"):.1f} 個百分點；翻轉目標價（升一級／降一級）{g(f"B{VR['bnd']}")} 元。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 3（倉儲物流自動化；線模型檔內代號 WH_*）：AS/RS 市場 2026／2028／2030／2032 低／基準／高（下游取數 C8:E11）→ mkt_fy26～mkt_fy32 的情境 C／B／A，照取。亞太倉儲自動化 2025 年 −8%（追蹤指標 D6）只作依據。
- 自設（與線模型不一致）：參與度 {inv('part_log'):.1f}（線模型無盟立份額）；FY2027 物流額外年增（個別公司訂單）；半導體設備系統占營收約六成五，線 3 未涵蓋，以公司接單說法自設成長（Assumed）。線模型的 AMR 市場、回本期、每訂單行成本、人形每小時成本未使用。

## 限制、「分不出來」與「沒找到」
- **分不出來（資料性質）：** 接單 200 億元中各產品別與認列時點；產能限制下 FY2027 可認列多少（情境 A／C 年增差 55 個百分點）；第 3 季業外利益是否會再發生。
- **沒找到（工作未完）：** 見開頭缺口 1–5；另有員工認股權數量、盟立三票面利率、轉投資（盟英、鞍新盟、泰國合資）的持股與帳面、銅鑼二期投資金額、人形與機器狗出貨量。
- 同業 P/E 只有 6 家且皆非台股設備同業（上銀除外），區間寬（{inv('pe_kion'):.1f}–{inv('pe_autostore'):.1f} 倍）；分母為本專案模型 EPS，非賣方共識。rf、CRP 沿用 2026-11-04／01-05 取值（逾期，跨模型一致）；β 單一來源。
- 公司檔案（`physical_ai/map/profiles/2464.md`）寫第 3 季 EPS 2.91 元；公告轉載與聯合報導為 2.81 元，本模型採 2.81。
- 股價 2026-09-03 收 222.0、11-20 收 117.5；財報日後的急跌原因未查核。

## 驗證
- LibreOffice 重算後錯誤值 0 格；Sens 模型狀態 CURRENT。
- 具名儲存格掃描（`^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{nn} 個名稱，不合規 0 個。
- 核對程式（建置結尾自動執行）：
{chk}
- HTML 由建置結尾依序產生與核對（上列 gen_html_json、build_company_html、check_company_html、check_layout_v13）；單獨重建：`python3 physical_ai/mirle/gen_html_json.py && python3 tools/company_html/build_company_html.py physical_ai/mirle`。
- 九支核對程式手動指令（在 repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/mirle`、`python3 tools/company_html/check_company_html.py physical_ai/mirle`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`。

## 檔案
- `build_mirle.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋核對＋產生本 README、`segments.json`、`sens.json`。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3；不引用任何目標價儲存格）；`dist/{NAME[:-5]}.html`。

## 版本紀錄
- {VER}（2026-12-24）：FY2027 半導體營收年增由 70%／45%／15% 改為 100%／70%／40%（11 月底在手訂單逾 200 億元、半導體占 78%；前版 FY2027 營收低於 10、11 月的年化水準）；滾入 11 月營收 11.78 億元；同業比較改乘 FY2028 每股盈餘，與 DCF 同一時點；KION 同業盈餘更新、股數 229.3 百萬股、第 3 季業外利益加回淨資產；修正「終值替代法」案例誤用舊股價算上檔。現價 {inv('px'):.1f}（{str(inv('px_date'))[:10]} 收盤）；加權目標價 {f1(tp)}、上檔 {pc(up)}、估值評等 {g(f"B{VR['rt']}")}。同一收盤下前版為 85.7、-51.3%、強力放空。
- v0.1（2026-11-29）：初版；現價 117.5（2026-11-20 收盤）；加權目標價 76.2、上檔 -35.2%、估值評等 放空、投資建議 放空。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)


if __name__ == "__main__":
    main()
