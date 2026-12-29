#!/usr/bin/env python3
"""Palo Alto Networks（PANW）個股模型 v0.3：命題（原型 P 按防護範圍計價）＋營收線 → 損益表 → FCFF DCF／同業 P/S。
用法：python3 software_ai/paloalto/build_paloalto.py [--sens-only] [--no-sens]
  1. 建基準檔並以 LibreOffice 重算；2. 逐案整本重算（Sens）；3. 寫成品 dist/<日期>_Palo Alto Networks個股模型_v0.3.xlsx 並重算。
需要：python3＋openpyxl、LibreOffice（soffice）。暫存檔在系統暫存資料夾下的 scratch/paloalto。"""
import copy, datetime, glob, hashlib, json, os, re, shutil, subprocess, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
SCR = os.path.join(__import__("tempfile").gettempdir(), "scratch", "paloalto")  # 外部稽核優化 W3-9（2026-11-23）：寫死的容器路徑改為系統暫存資料夾（換機器也能跑）
VER, VDATE = "0.7", "20261229"
# 市場輸入（現價、rf）一律讀共用資料檔（工作單 G14 第 1 節）；不寫死
import importlib.util
_px_spec = importlib.util.spec_from_file_location("swai_px", os.path.join(ROOT, "software_ai", "data", "tools", "px.py"))
PX = importlib.util.module_from_spec(_px_spec); _px_spec.loader.exec_module(PX)
PXC = PX.close("PANW"); RFU = PX.rf("US")
def _d(s): return datetime.datetime.strptime(s, "%Y-%m-%d")
def _nwd(a, b):  # 與工作表 NETWORKDAYS(a,b)-1 同口徑（只扣週末）
    n = 0; x = a
    while x < b:
        x += datetime.timedelta(days=1); n += 1 if x.weekday() < 5 else 0
    return n
SBC_HI = 0.19   # In 頁股票薪酬占營收敏感度上緣：由 17% 放寬到涵蓋 FY2027 Q1 實績 18.1%（工作單 G14 第 7 節）
VAL_D = datetime.date(2026, 10, 31)   # v0.4：評價日前移到 FY2027 Q1 季底（10-Q 資產負債表）
STUB0 = (datetime.date(2027, 7, 31) - VAL_D).days / 365   # 評價日至 FY2027 年底（年）
TV_N = "=stub0+5"   # 終值折現年數：評價日至最後一個預測年度（FY2032）年底（tools/fcff_dcf.py 慣例；v0.3 評價日 7-31 時＝6.0）
PXD = PXC["date"]
RELJ = json.load(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "out", "paloalto.json"), encoding="utf-8"))
RELG = RELJ["groups"]["all"] if "groups" in RELJ else RELJ
PSJ = json.load(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "out", "peer_ps_%s_paloalto.json" % PX.DATE), encoding="utf-8"))
PSG = PSJ["companies"]["paloalto"]["groups"]["all"]
_rts = importlib.util.spec_from_file_location("rel_target", os.path.join(ROOT, "software_ai", "data", "tools", "rel_target.py")); _RT = importlib.util.module_from_spec(_rts); _rts.loader.exec_module(_RT)
RELG = _RT.get("paloalto", PX.DATE)            # 公司層修正：Zscaler（被收購對象）移出，改用五家直接對手並重算歷史；補新季營收；成長比同為目標日口徑；夾在近 20 季範圍
PSG = {**PSG, "peers": RELG["peer_ps"], "peer_median_ps": RELG["peer_median_ps"], "db_last_quarter": RELG["db_last_quarter"], "n_peers": 5}
OUTNAME = f"{VDATE}_Palo Alto Networks個股模型_v{VER}.xlsx"
TKJ = os.path.join(ROOT, "software_ai", "paloalto", "data", "tokenomics_snapshot_v22.6.json")
TK = json.load(open(TKJ, encoding="utf-8"))
D = datetime.datetime
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); GREY = Font(color="666666")
YELLOW = PatternFill("solid", fgColor="FFF2CC")
YEARS = list(range(2024, 2033)); COLS = {y: CL(3 + i) for i, y in enumerate(YEARS)}   # C..K
HC = {2022: "D", 2023: "E", 2024: "F", 2025: "G", 2026: "H"}                        # Hist 欄
SRC = {  # 出處縮寫
    "K26": "PANW 10-K FY2026（2026-09-10）https://www.sec.gov/Archives/edgar/data/1327567/000132756726000023/panw-20260731.htm",
    "R26Q4": "PANW 8-K 附件 99.1 FY2026 Q4 新聞稿（2026-09-01）https://www.sec.gov/Archives/edgar/data/0001327567/000132756726000019/ex991q426earningsrelease.htm",
    "R25Q4": "PANW FY2025 Q4 新聞稿 https://www.paloaltonetworks.com/company/press/2025/palo-alto-networks-reports-fiscal-fourth-quarter-and-fiscal-year-2025-financial-results",
    "R23Q4": "PANW 8-K 附件 99.1 FY2023 Q4 新聞稿 https://www.sec.gov/Archives/edgar/data/1327567/000132756723000020/ex991q423earningsrelease.htm",
    "R22Q4": "PANW 8-K 附件 99.1 FY2022 Q4 新聞稿 https://www.sec.gov/Archives/edgar/data/1327567/000132756722000020/ex991q422earningsrelease.htm",
    "SAS": "StockAnalysis.com 統計頁 https://stockanalysis.com/stocks/panw/statistics/（2026-11-13 收盤；頁面 2026-11-14 更新；v0.3 未更新，對照用）",
    "SA": "StockAnalysis.com 預測頁（S&P Global）https://stockanalysis.com/stocks/panw/forecast/（2026-10-15）",
    "YF": "Yahoo Finance https://finance.yahoo.com/quote/PANW/key-statistics/（頁面未標日期）",
    "UE": "software_ai/unit_economics/build_unit_economics.py 的 P 原型輸入（Assumed 區間；變數名稱一致）",
    "R27Q1": "PANW 8-K 附件 99.1 FY2027 Q1 財報新聞稿（2026-11-18）https://www.sec.gov/Archives/edgar/data/0001327567/000132756726000030/ex991q127earningsrelease.htm",
    "R27AC": "PANW 8-K 附件 99.2 Applied Compute 新聞稿（2026-11-18）https://www.sec.gov/Archives/edgar/data/0001327567/000132756726000030/ex992pressrelease_november.htm",
    "Q27Q1": "PANW 10-Q（季度截至 2026-10-31；簽署日 2026-11-18；取自公司 IR 檔案）https://investors.paloaltonetworks.com/static-files/6d8f675d-45ea-4c8e-98d5-89138518ae1d",
    "PX1": "software_ai/data/px/closes_" + PX.DATE + ".csv（代號 PANW；" + PXC["source"] + "）",
    "PX2": "software_ai/data/market_params_" + PX.DATE + ".json（rf.US）",
    "SA2": "StockAnalysis.com 預測頁（S&P Global）https://stockanalysis.com/stocks/panw/forecast/（頁面標 2026-11-20 更新）",
}
INC_CO = "公司自訂指標或指引，有對資本市場溝通的動機"
INC_SELL = "賣方預估或目標價，與公司有承銷、研究業務往來"
INC_DATA = "資料商共識取自賣方預估"

# ====================================================================== 輸入清單
# (key, 項目, 單位, 低, 基準, 高, 標記, 來源, 說明, 來源誘因, 格式)
IN = []
def sec(t): IN.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, item, unit, lo, base, hi, tag, src, note="", inc="", fmt="0.00"):
    IN.append(_tdb.own_row((key, item, unit, lo, base, hi, tag, src, note, inc, fmt), __file__, has_src2=False))
PCT, PCT1, N0, N2 = "0.0%", "0.00%", "#,##0", "#,##0.00"

sec("A. 日期、現價、股數與資產負債（評價日＝FY2027 Q1 季底 2026-10-31，最近一期法定資產負債表；v0.3 為 2026-07-31）")
inp("data_date", "資料截止日（本版最晚一筆輸入）", "日期", None, _d(PXD), None, "Derived", "共用資料檔價格日（closes_%s.csv）；研究包 data/facts_paloalto.csv 擷取日 2026-11-24 為最晚的人工擷取" % PX.DATE, "README 首列分列資料截止日、成品日、股價基準日（原則第 10 節第 41 條）", "", "yyyy-mm-dd")
inp("px_date", "股價基準日（現價日；共用資料檔收盤日）", "日期", None, _d(PXD), None, "Verified", SRC["PX1"], "目標時點＝本值加 12 個月（第 26 條）；讀共用資料檔，不寫死（工作單 G14 第 1 節）", "", "yyyy-mm-dd")
inp("val_date", "評價日（FY2027 Q1 季底資產負債表日）", "日期", None, D(VAL_D.year, VAL_D.month, VAL_D.day), None, "Verified", SRC["Q27Q1"] + "；資產負債表", "v0.3 為 FY2026 年底 2026-07-31；v0.4 前移：淨現金改 10-Q 2026-10-31 值，DCF 的 FY2027 只計全年 FCFF 減 Q1 已實現段（q1_fcff），折現自評價日起", "", "yyyy-mm-dd")
inp("stub0", "評價日至 FY2027 年底（年）", "年", None, "=(DATE(2027,7,31)-val_date)/365", None, "Derived", "公式", "FY2027 剩餘期間；FY2027 現金流折 stub0/2 年，其後各年折 stub0＋(年數−1.5)", "", "0.000")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "公式", "折現期間自評價日起、持有期間自現價日起，Val 頁並列", "", "yyyy-mm-dd")
inp("px", "現價（%s 收盤；共用資料檔）" % PXD, "US$", None, PXC["close"], None, "Verified", SRC["PX1"], "Yahoo Finance 日線收盤（未還原股利），非交易所官方收盤價；前一版現價 353.43（2026-11-23，網頁報價頁）", "", N2)
inp("sh_out", "流通股數（2026-11-11，10-Q 封面）", "百萬股", None, 821, None, "Verified", SRC["Q27Q1"] + "；封面", "上一版 818（2026-08-31，10-K 封面）；封面日期晚於評價日 2026-07-31，處理方式同前版", "", N0)
inp("rsu", "未歸屬 RSU（全額計入 DCF 股數）", "百萬股", None, 16, None, "Verified", SRC["Q27Q1"] + "；Note 12（2026-10-31）", "DCF 標準規格第 3 節：RSU 全額；沒收率未揭露；上一版 17（10-K Note 15，2026-07-31）", "", N0)
inp("psu", "未歸屬 PSU（績效型，達標機率無證據）", "百萬股", None, 10, None, "Verified", SRC["Q27Q1"] + "；Note 12（2026-10-31；最大可得股數）", "只作敏感度（psu_in）；上一版 8", "", N0)
inp("psu_in", "PSU 計入比例", "比例", 0, 0, 1, "Assumed", "DCF 標準規格第 3 節（績效型獎酬只作敏感度）", "基準 0，高案全數計入", "", "0.00")
inp("cash_0", "現金、短期與長期投資（2026-10-31）", "US$M", None, "=h_q127_cash+h_q127_sti+h_q127_lti", None, "Derived", SRC["Q27Q1"] + "；資產負債表 2,594＋461＋6,080（v0.3 為 2026-07-31：2,514＋557＋4,835）", "", "", N0)
inp("conv", "可轉換票據本金（2026-10-31，視為債務）", "US$M", None, 1097, None, "Verified", SRC["Q27Q1"] + "；Note 9：CyberArk 2030 可轉債剩餘本金 1,097（帳面為公允價值 1,930）", "DCF 規格第 3a 節：現價未達轉換價 211.24 的 3 倍（633.72），以本金計債務、不加股數。v0.4 以公允價值 1,930 計債務，已更正。未計入的一項：公允價值高於本金 833，加上 capped call 169，淨額約 664（每股約 0.8 美元），方向是本模型略高估", "", N0)
inp("capcall", "Capped call 公允價值計入額（非營業資產）", "US$M", None, 0, 169, "Assumed", SRC["Q27Q1"] + "；Note 3 公允價值 169（2026-10-31）", "Capped call 是轉換價差的避險；可轉債改以本金計債務後價差不再扣除，避險資產也不計入（基準 0），高案計入 169", "", N0)
inp("earnout", "併購或有對價與未付併購款（2026-10-31）", "US$M", 0, 166, None, "Verified", SRC["Q27Q1"] + "；資產負債表附註：或有對價流動 92＋非流動 52；Note 7 未付併購款 22（Embrace Mobile 2、Console Systems 20）", "已發生、尚未支付的併購對價，屬類債務，自股權價值扣除；v0.4 漏列", "", N0)
inp("litacc", "已提列訴訟準備（2026-10-31）", "US$M", 0, 153, None, "Verified", SRC["Q27Q1"] + "；承諾與或有事項附註（2026-07-31 為 151）", "已入帳、待支付，且損益預測不含此項現金流出，自股權價值扣除（全額，未計稅盾）；v0.4 漏列", "", N0)
inp("q1_sbccf", "FY2027 Q1 股票薪酬（現金流量表：equity-based awards）", "US$M", None, "=h_q127_sbccf", None, "Verified", SRC["Q27Q1"] + "；現金流量表", "口徑同模型 FCFF（股票薪酬費用化、不加回）：已實現段自營業現金流扣回", "", N0)
inp("q1_ncfv", "FY2027 Q1 非現金公允價值淨損（可轉債 157 − capped call 利益 16；其他收入內）", "US$M", None, 141, None, "Verified", SRC["Q27Q1"] + "；Note 17 與現金流量表", "這筆損失已在營業現金流加回，計算稅後現金其他收入時要排除；前版漏排除，多算 Q1 已實現現金流約 110", "", N0)
inp("q1_fcff", "FY2027 Q1 已實現 FCFF（模型口徑：營業現金流 − 資本支出 − 股票薪酬 − 稅後現金其他收入）", "US$M", None, "=h_q127_ocf-h_q127_cx-q1_sbccf-(h_q127_oth+q1_ncfv)*(1-tax_dcf)", None, "Derived", SRC["Q27Q1"] + "；現金流量表與損益表", "評價日前已實現、已在 2026-10-31 現金內，DCF 的 FY2027 扣除；Q1 併購現金 624（10-Q）不在模型 FCFF 內，已反映在期末現金", "", N0)
inp("sh_q4", "FY2026 Q4 稀釋股數（期末水準）", "百萬股", None, 832, None, "Interested-party", SRC["R26Q4"] + "；調節表 non-GAAP 稀釋股數", "預測股數起點（年度滾動的起點為 FY2026 年底，不改為 Q1，否則重複計入一季稀釋）；FY2027 Q1 實績 837 見 Recon 1c", INC_CO, N0)

sec("B. 折現率與終值")
inp("rf", "無風險利率（10 年美債）", "%", None, RFU["value"], None, RFU["tag"], RFU["source"] + "；" + SRC["PX2"], "第二來源：" + RFU["second_source"] + "；" + RFU["note"], "", PCT1)
inp("rf_date", "無風險利率基準日", "日期", None, _d(RFU["date"]), None, "Verified", SRC["PX2"], "供逾期天數公式使用", "", "yyyy-mm-dd")
inp("beta", "β（Blume 調整後兩來源中位數）", "x", "=0.67*0.93+0.33", "=MEDIAN(0.67*0.97+0.33,0.67*0.93+0.33)", "=0.67*0.97+0.33", "Derived", SRC["SAS"] + "原始 0.97；" + SRC["YF"] + "原始 0.93", "低／高＝兩來源各自的 Blume 調整值", "", "0.000")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節（預設 5%，區間 4–6%）", "", "", PCT)
inp("kd", "稅前債務成本＝rf＋利差", "%", None, "=rf+0.0059", None, "Derived", "v0.2.2 的 kd 5.69%＝rf 5.10%＋利差 0.59%；v0.3 保持利差 0.59% 隨 rf 移動（原說明「rf＋0.70%」與數值不符，已更正）", "債務只占資本約 0.7%，影響極小", "", PCT1)
inp("g", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格第 3 節（預設 3%，區間 2–4%）", "", "", PCT)
inp("wacc_adj", "WACC 加減（Sens 用）", "%", -0.01, 0, 0.01, "Assumed", "DCF 標準規格第 4 節：WACC ±1pt", "基準 0", "", PCT)
inp("ronic_x", "RONIC 高於 WACC 的幅度", "%", None, 0, 0.05, "Assumed", "DCF 標準規格第 3 節：RONIC 預設＝WACC", "基準 0（新投資價值中性）", "", PCT)
inp("tv_alt", "終值改用 FCFF×(1＋g) 的替代法（0＝NOPAT 法）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節", "", "", "0")
inp("tv_n", "終值折現年數（自評價日起算）", "年", None, TV_N, None, "Derived", "tools/fcff_dcf.py：永續價值視為最後一個預測年度年底的價值（frac0＋n−1）；評價日 2026-07-31 至 FY2032 年底 2032-07-31＝6 個會計年度", "v0.2.2 為 5.5（FY2032 期中）；v0.3 改年底（工作單 G14 第 2 節第 3 點）；Sens 案「終值以最後一年期中折現」＝5.5", "", "0.0")

sec("C. 命題模組（原型 P 按防護範圍計價；變數名稱與 software_ai/unit_economics 一致，v0.2 改讀 unit_economics）")
inp("P_mod", "每受保護單位模組數", "個", 2, 4, 7, "Assumed", SRC["UE"], "PANW 不揭露受保護單位數與模組採用分布；只作比例尺（單位數由 NGS ARR 反推）", "", "0.0")
inp("P_px", "每模組每受保護單位年價", "US$/年", 8, 20, 40, "Assumed", SRC["UE"], "同上，只影響單位數與推論成本占比的尺度，不影響營收", "", N2)
inp("P_rho", "代理身分單價 ÷ AI 前單位單價", "x", 0.02, 0.10, 0.30, "Assumed", SRC["UE"], "代理身分以批量或用量計價，單價遠低於人類端點", "", "0.00")
inp("P_n26", "受保護代理身分數（每 1 個 AI 前單位）FY2026", "個", 0.02, 0.05, 0.15, "Assumed", SRC["UE"] + "；機器身分對人類身分約 82：1（CyberArk 調查，Interested-party）", "只計被納入計價者", "", "0.00")
inp("P_m26", "模組加購（占 AI 前單位營收）FY2026", "%", 0.0, 0.02, 0.05, "Assumed", SRC["UE"], "", "", PCT)
inp("P_e26", "AI 原生競爭造成的價格侵蝕 FY2026", "%", 0.0, 0.01, 0.03, "Assumed", SRC["UE"], "", "", PCT)
inp("P_k26", "AI 資安分析次數（每單位每年）FY2026", "次/年", 1, 4, 10, "Assumed", SRC["UE"], "任務固定為 Tokenomics 任務 3「單代理（工具迴圈）」", "", N0)
inp("P_tier", "分析使用的模型層級（1 Luna／2 Terra／3 Sol／4 Astra）", "序號", 1, 2, 3, "Assumed", SRC["UE"], "大量告警用中低層級", "", "0")
inp("g_px", "模型 API 市場單價年變化｜待 AI供應鏈 登錄", "%/年", -0.50, -0.25, 0.0, "Assumed", SRC["UE"], "Tokenomics 契約無未來單價路徑名稱，依工作單以區間作敏感度", "", PCT)
inp("g_tok", "每任務 token 數年變化", "%/年", 0.0, 0.20, 0.50, "Assumed", SRC["UE"], "代理迴圈加長、思考加深", "", PCT)
inp("ovh", "實際工作負載 token ÷ Tokenomics 參考工作負載", "x", 1.0, 3.0, 8.0, "Analogy", SRC["UE"], "重試、驗證、長上下文；類比證據見 unit_economics README", "", "0.0")
inp("n32_A", "情境 A：受保護代理身分數 FY2032", "個", None, 1.5, None, "Assumed", SRC["UE"] + "（P_n32 區間 0.20–3.00）", "樂觀：代理部署加速、身分安全被當作代理的必要閘門", "", "0.00")
inp("n32_B", "情境 B：受保護代理身分數 FY2032", "個", None, 0.8, None, "Assumed", SRC["UE"] + "（P_n32 基準）", "", "", "0.00")
inp("n32_C", "情境 C：受保護代理身分數 FY2032", "個", None, 0.2, None, "Assumed", SRC["UE"] + "（P_n32 下緣）", "保守：代理身分多由雲端與模型商內建、不另計價", "", "0.00")
inp("m32_A", "情境 A：模組加購 FY2032", "%", None, 0.18, None, "Assumed", SRC["UE"] + "（P_m32 區間 3–25%）", "樂觀：攻擊面擴大帶動平台化加購", "", PCT)
inp("m32_B", "情境 B：模組加購 FY2032", "%", None, 0.10, None, "Assumed", SRC["UE"] + "（P_m32 基準）", "", "", PCT)
inp("m32_C", "情境 C：模組加購 FY2032", "%", None, 0.03, None, "Assumed", SRC["UE"] + "（P_m32 下緣）", "", "", PCT)
inp("e32_A", "情境 A：價格侵蝕 FY2032", "%", None, 0.02, None, "Assumed", SRC["UE"] + "（P_e32 區間 0–15%）", "樂觀：AI 原生新進者未取得價格影響力", "", PCT)
inp("e32_B", "情境 B：價格侵蝕 FY2032", "%", None, 0.05, None, "Assumed", SRC["UE"] + "（P_e32 基準）", "", "", PCT)
inp("e32_C", "情境 C：價格侵蝕 FY2032", "%", None, 0.12, None, "Assumed", SRC["UE"] + "（P_e32 上緣附近）", "保守：模型商與雲端大廠把基礎安全功能內建、拉低單價", "", PCT)
inp("k32_A", "情境 A：AI 資安分析次數 FY2032", "次/年", None, 100, None, "Assumed", SRC["UE"] + "（P_k32 區間 10–150）", "樂觀情境代理活動多，分析次數與推論成本同步較高", "", N0)
inp("k32_B", "情境 B：AI 資安分析次數 FY2032", "次/年", None, 40, None, "Assumed", SRC["UE"] + "（P_k32 基準）", "", "", N0)
inp("k32_C", "情境 C：AI 資安分析次數 FY2032", "次/年", None, 15, None, "Assumed", SRC["UE"] + "（P_k32 下緣）", "", "", N0)

sec("D. 營收線驅動（Product、Subscription and support 之下的 NGS ARR 相關營收與其他）")
inp("gu27", "受保護單位數年增 FY2027", "%", 0.20, 0.24, 0.28, "Assumed", "對齊公司指引，不是獨立推導：取 0.24 使 FY2027 年底 NGS ARR 約 11.5 十億美元，落在公司 2026-11-18 指引 11.475–11.525 內（Q1 實績 9.73、Q2 指引 10.20–10.22）；低＝舊指引約 11.1，高＝比照 Q1 超標幅度", "FY2027 起線性收斂到 FY2032；指引含併購，公司不拆有機。前版 0.13 只等於 FY2026 有機年增，漏掉已併入的 CyberArk 與 Chronosphere，隱含後三季淨新增只有 0.75（Q1 單季 0.63）", "", PCT)
inp("gu32", "受保護單位數年增 FY2032", "%", 0.05, 0.08, 0.11, "Assumed", "同上", "", "", PCT)
inp("ng_ss", "NGS ARR 相關營收列入 Subscription and support 的比例", "%", 0.85, 0.92, 1.00, "Assumed", "NGS ARR 定義含 product 軟體授權（2026 委託書）；列入 Product 的比例未揭露", "餘額在 Product 路徑內", "", PCT)
inp("g_os", "其他 Subscription and support 年增（硬體支援、legacy、專業服務）", "%", -0.10, -0.045, 0.03, "Derived", "Q1 FY2027 其他項（S&S 減 NGS ARR 年平均 × 列入比例）約 685，一年前約 717，年減約 4.5%（兩季都以本模型的列入比例推得，Derived）；低＝加速流失，高＝前版基準", "", "", PCT)
inp("gp27", "Product 營收年增 FY2027", "%", 0.08, 0.16, 0.26, "Assumed", "FY2026 Product +27%（含 CyberArk 部分年度授權）；FY2027 含全年度 CyberArk 授權", "FY2027 起線性收斂到 FY2032", "", PCT)
inp("gp32", "Product 營收年增 FY2032", "%", 0.02, 0.05, 0.08, "Assumed", "硬體更新週期與軟體授權混合；無直接證據", "", "", PCT)
inp("tail_dist", "經銷商流失（FY2028 一次性損失受保護單位比例）", "%", 0.0, 0.0, 0.10, "Assumed", SRC["K26"] + "；Item 1：兩家經銷商占 FY2026 營收 30%", "事件型尾端風險（第 19 條）：基準 0，只作用於 NGS ARR 相關營收", "", PCT)

sec("E. 利潤、現金流與股數（基準＝FY2026 實績為起點；費用率依歷史規模經濟延伸，低案全期持平；第 35 條與 G3 第 1 條）")
inp("nm0", "Non-GAAP 營業利益率（扣 AI 增量後的核心率）", "%", 0.27, "=h_ttm_ngebit/h_ttm_rev", 0.33, "Interested-party", "FY2027 Q1 10-Q 與 8-K（2026-11-18）；近四季非 GAAP 營業利益 3,669 ÷ 營收 12,451 = 29.5%", "公司自訂 non-GAAP；起點由 FY2026 全年 29.2% 改用近四季，與評價日一致。FY2027 指引 29.5% 只在 Recon 對照。低案含記憶體成本壓縮硬體利潤；高案接近管理層 FY2028 現金流目標所暗示的效率", INC_CO, PCT)
inp("nm_up", "Non-GAAP 營業利益率每年改善", "pt/年", 0, 0.003, 0.01, "Derived", "FY2025 28.8% → FY2026 29.2%（+0.4pt）、FY2027 指引 29.5%（+0.3pt）：取最近兩年斜率 0.3pt；高案接近管理層 FY2028 調整後自由現金流率 40% 目標（Interested-party）", "G3 第 1 條：仍在擴張期的公司費用率不凍結在虧損水準；低案＝全期持平（下緣）", INC_CO, PCT)
inp("sbc_pct", "股票薪酬（SBC-related charges）占營收", "%", 0.12, "=h_ttm_sbc/h_ttm_rev", SBC_HI, "Derived", "FY2027 Q1 10-Q 與 8-K（2026-11-18）；近四季股票薪酬 ÷ 近四季營收", "DCF 以 NOPAT 扣股票薪酬、不加回；起點由 FY2026 全年 14.9% 改用近四季，與核心營業利益率同一段期間；敏感度上緣 19%，涵蓋 FY2027 Q1 實績 18.1%", "", PCT)
inp("sbc_dn", "SBC 占營收每年下降", "pt/年", 0, 0.005, 0.012, "Derived", "SBC-related charges ÷ 營收：FY2021 21.8%、FY2022 19.5%、FY2023 16.6%、FY2024 14.5%、FY2025 15.0%、FY2026 14.9%；六年回歸斜率約 −1.3pt、最近兩年約 +0.2pt（含 CyberArk 併購），取兩者平均約 0.5pt；高案＝公司自揭 1.2pt／年", "G3 第 1 條：規模經濟有歷史證據，基準延伸；低案＝全期持平（下緣）", INC_CO, PCT)
inp("amort_run", "收購無形資產年攤銷（年化最近一季）", "US$M", 900, "=4*h_q127_amq", 1300, "Derived", SRC["Q27Q1"] + "；無形資產附註 Q1 FY2027 攤銷 283×4", "預測以最近一季年化為起點：283×4＝1,132（v0.4 用調節表 282×4＝1,128，差 1 為捨入或分類）；受剩餘餘額限制（MIN）；終值年排除", "", N0)
inp("acq27", "併購整合與交易費用 FY2027", "US$M", 100, 250, 400, "Assumed", SRC["K26"] + "；FY2026 295，Embrace、Console 已完成", "", "", N0)
inp("acq28", "併購整合與交易費用 FY2028", "US$M", 0, 100, 200, "Assumed", "同上", "FY2029 起 0", "", N0)
inp("ysd", "現金與投資收益率（占期初餘額）", "%", 0.035, "=(h_oth_26+562)/AVERAGE(h_cashinv_25,h_cashinv_26)", 0.055, "Derived", SRC["R26Q4"] + "；其他收入淨額 −159＋公允價值損失 562＝403，除以平均現金與投資", "公允價值變動不預測", "", PCT)
inp("tax", "有效稅率（GAAP 與 non-GAAP 預測用）", "%", 0.18, 0.22, 0.26, "Derived", SRC["R26Q4"] + "；non-GAAP 稅率由調節表推得 22.0%", "FY2026 GAAP 有效稅率 42.7% 含可轉債公允價值變動，不用", "", PCT)
inp("tax_dcf", "DCF 現金稅率（NOPAT 用）", "%", 0.12, 0.22, 0.25, "Assumed", SRC["K26"] + "；FY2026 已付所得稅 199（約 5% 稅前）", "CyberArk 商譽大部分可抵稅，現金稅率可能長期低於模型稅率；第 40 條：差距大於 3 個百分點故列 Sens", "", PCT)
inp("dep_pct", "折舊（不含無形資產攤銷）占營收", "%", 0.015, "=(h_da_26-h_amort_26)/h_rev_26", 0.025, "Derived", SRC["K26"] + "；折舊與攤銷 855 減攤銷 638", "", "", PCT)
inp("cx_pct", "資本支出占營收（不含總部購地）", "%", 0.025, "=(h_cx_26-91)/h_rev_26", 0.04, "Derived", SRC["R26Q4"] + "；FCF 調節表 440 減總部購地 91", "", "", PCT)
inp("nwc_r", "營運資金淨流入 ÷ 營收增量（含遞延收入）", "比率", 0.15, 0.30, 0.45, "Assumed", "對照：OCF 減淨利、SBC、折舊攤銷所得殘差 ÷ 營收增量，FY2025 0.79、FY2026 0.72（Derived，含遞延稅項雜訊，10-K 現金流量表的營運資產負債變動逐項未拆入本模型）", "基準取低於對照；逐項待補（第 23 條）", "", "0.00")
inp("bb", "年度買回（占用現金，不計入 DCF）", "US$M", 0, 1000, 2000, "Assumed", SRC["K26"] + "；FY2026 買回 1,000，授權剩餘 1,000（至 2026-12-31）", "股數以 ke 推算買回價", "", N0)
inp("dil", "年度淨發行（股票薪酬）占股數", "%", 0.008, 0.018, 0.030, "Assumed", "無直接揭露；不以公司指引股數校準", "", "", PCT)
inp("cogs_sh", "營業成本占總成本（營業成本＋營業費用）", "比例", None, "=h_cogs_26/(h_cogs_26+h_opex_26)", None, "Derived", SRC["R26Q4"] + "；3,403÷(3,403＋7,382)", "只決定營業成本與營業費用的切分，不影響營業利益", "", "0.0000")

sec("F. 目標價規則與同業")
inp("w_dcf", "目標價中 DCF 的權重（其餘＝同業 P/S 的 Comparable）", "%", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節（預設各半）", "", "", PCT)
inp("tp_wA", "情境權重 A", "%", None, 0.25, None, "Assumed", "原則第 8 節（25／50／25）", "", "", PCT)
inp("tp_wB", "情境權重 B", "%", None, 0.50, None, "Assumed", "同上", "", "", PCT)
inp("tp_wC", "情境權重 C", "%", None, 0.25, None, "Assumed", "同上", "", "", PCT)
inp("pe_f", "同業前瞻本益比 Fortinet（FTNT）", "x", None, 33.85, None, "Interested-party", "StockAnalysis.com FTNT 統計頁（2026-11-13 收盤）", "分母為共識 NTM EPS（資料商未標精確期間）；US GAAP；逾期：2026-11-13 與現價日 " + PXD + " 相差 " + str(_nwd(D(2026,11,13), _d(PXD))) + " 個交易日（對照列，不進目標價；v0.3 未更新）", INC_DATA, "0.00")
inp("pe_z", "同業前瞻本益比 Zscaler（ZS）", "x", None, 39.22, None, "Interested-party", "StockAnalysis.com ZS 統計頁（同上）", "US GAAP", INC_DATA, "0.00")
inp("pe_c", "同業前瞻本益比 Check Point（CHKP）", "x", None, 13.70, None, "Interested-party", "StockAnalysis.com CHKP 統計頁（同上）", "US GAAP（以色列公司，申報 US GAAP）", INC_DATA, "0.00")
inp("pe_n", "同業前瞻本益比 Cloudflare（NET）", "x", None, 174.39, None, "Interested-party", "StockAnalysis.com NET 統計頁（同上）", "US GAAP", INC_DATA, "0.00")
inp("pe_p", "PANW 資料商前瞻本益比（展示；同源同日）", "x", None, 77.10, None, "Interested-party", SRC["SAS"], "只用於相對倍數高案與 Recon 展示；逾期（2026-11-13，當日股價 322.24；現價已為 " + "%.2f" % PXC["close"] + "，此值未更新）", INC_DATA, "0.00")
_PSS = "共用庫 software_ai/data/relmult_hist/out/peer_ps_%s_paloalto.json（%%s；市值÷最新 TTM 營收；價格日 %s；" % (PX.DATE, PSJ["as_of"]) + PSJ["source"] + "）"
inp("ps_date", "同業 P/S 價格日", "日期", None, _d(PSJ["as_of"]), None, "Verified", "共用庫 peer_ps_%s_paloalto.json" % PX.DATE, "與現價日相差 %d 個交易日（第 15 條）；讀資料檔，不寫死（工作單 G14 第 1 節）" % _nwd(_d(PSJ["as_of"]), _d(PXD)), "", "yyyy-mm-dd")
inp("ps_f", "同業 P/S Fortinet（FTNT；價格日 " + PSJ["as_of"] + "）", "x", None, PSG["peers"]["FTNT"], None, "Verified", _PSS % "FTNT", "股權口徑；庫內 stale 欄：" + ("、".join(PSG["stale"]) or "無") + "；逾期家數 " + str(PSG["n_stale"]), "", "0.00")
inp("ps_w", "同業 P/S CrowdStrike（CRWD；價格日 " + PSJ["as_of"] + "）", "x", None, PSG["peers"]["CRWD"], None, "Verified", _PSS % "CRWD", "最直接的平台對手；取代 Zscaler（CrowdStrike 的全股票收購對象，股價跟著收購方走）", "", "0.00")
inp("ps_o", "同業 P/S Okta（OKTA；價格日 " + PSJ["as_of"] + "）", "x", None, PSG["peers"]["OKTA"], None, "Verified", _PSS % "OKTA", "身分安全對手（PANW 已併入 CyberArk）；最近四季營收補到 2026 年 10 月季", "", "0.00")
inp("ps_s", "同業 P/S SentinelOne（S；價格日 " + PSJ["as_of"] + "）", "x", None, PSG["peers"]["S"], None, "Verified", _PSS % "S", "端點安全對手", "", "0.00")
inp("ps_c", "同業 P/S Check Point（CHKP；價格日 " + PSJ["as_of"] + "）", "x", None, PSG["peers"]["CHKP"], None, "Verified", _PSS % "CHKP", "同上", "", "0.00")
inp("rel_adj", "相對倍數調整係數（本公司 ÷ 同業中位數的歷史相對倍數；套用於同業 P/S 主腿）", "x", "=rel_lo", "=rel_med", "=rel_hi", "Derived", "software_ai/data/tools/rel_target.py：共用歷史庫 PANW 對五家直接對手重算（不含 Zscaler）；base_source：" + RELG["base_source"] + "；同業 " + "、".join(RELG["peers"]) + "；RelHist 頁逐點", "基準＝PS 與 PSG 兩讀數的幾何平均；低／高＝共用庫 sens.low／sens.high；ps_only、psg_only 另列 Sens 案；列入承重輸入（第 18 條）", "", "0.00")

sec("G. 只作對照的公司指引、目標與共識（不進模型；指引為 Interested-party，只作參照，不作基準值）")
for k, it, u, v, f, inc in [
    ("g_rev_lo", "FY2027 營收指引（低；2026-11-18 新指引）", "US$M", 14520, N0, INC_CO), ("g_rev_hi", "FY2027 營收指引（高；2026-11-18 新指引）", "US$M", 14570, N0, INC_CO),
    ("g_arr_lo", "FY2027 NGS ARR 指引（低；新）", "US$B", 11.475, "0.000", INC_CO), ("g_arr_hi", "FY2027 NGS ARR 指引（高；新）", "US$B", 11.525, "0.000", INC_CO),
    ("g_nm", "FY2027 Non-GAAP 營業利益率指引（新舊相同）", "%", 0.295, PCT, INC_CO), ("g_eps_lo", "FY2027 Non-GAAP 稀釋 EPS 指引（低；新）", "US$", 4.26, N2, INC_CO),
    ("g_eps_hi", "FY2027 Non-GAAP 稀釋 EPS 指引（高；新）", "US$", 4.30, N2, INC_CO), ("g_fcfm", "FY2027 調整後自由現金流率指引（新舊相同）", "%", 0.38, PCT, INC_CO),
    ("g_sh_lo", "FY2027 稀釋股數指引（低；新舊相同）", "百萬股", 844, N0, INC_CO), ("g_sh_hi", "FY2027 稀釋股數指引（高；新舊相同）", "百萬股", 847, N0, INC_CO),
    ("g_rpo_lo", "FY2027 RPO 指引（低；新）", "US$B", 25.3, "0.0", INC_CO), ("g_rpo_hi", "FY2027 RPO 指引（高；新）", "US$B", 25.5, "0.0", INC_CO),
    ("g_q2_rev_lo", "FY2027 Q2 營收指引（低）", "US$M", 3530, N0, INC_CO), ("g_q2_rev_hi", "FY2027 Q2 營收指引（高）", "US$M", 3550, N0, INC_CO),
    ("g_q2_arr_lo", "FY2027 Q2 NGS ARR 指引（低）", "US$B", 10.20, "0.00", INC_CO), ("g_q2_arr_hi", "FY2027 Q2 NGS ARR 指引（高）", "US$B", 10.22, "0.00", INC_CO),
    ("g_q2_eps_lo", "FY2027 Q2 Non-GAAP 稀釋 EPS 指引（低）", "US$", 1.01, N2, INC_CO), ("g_q2_eps_hi", "FY2027 Q2 Non-GAAP 稀釋 EPS 指引（高）", "US$", 1.03, N2, INC_CO)]:
    inp(k, it, u, None, v, None, "Interested-party", SRC["R27Q1"] + "；Financial Outlook（2026-11-18；取代 2026-09-01 指引）", "只作對照，不進模型", inc + "；只作對照，不進模型", f)
for k, it, u, v, f in [
    ("g0_rev_lo", "FY2027 營收指引（低；2026-09-01 舊指引）", "US$M", 14100, N0), ("g0_rev_hi", "FY2027 營收指引（高；舊）", "US$M", 14200, N0),
    ("g0_arr_lo", "FY2027 NGS ARR 指引（低；舊）", "US$B", 11.075, "0.000"), ("g0_arr_hi", "FY2027 NGS ARR 指引（高；舊）", "US$B", 11.175, "0.000"),
    ("g0_eps_lo", "FY2027 Non-GAAP 稀釋 EPS 指引（低；舊）", "US$", 4.16, N2), ("g0_eps_hi", "FY2027 Non-GAAP 稀釋 EPS 指引（高；舊）", "US$", 4.19, N2),
    ("g0_rpo_lo", "FY2027 RPO 指引（低；舊）", "US$B", 25.2, "0.0"), ("g0_rpo_hi", "FY2027 RPO 指引（高；舊）", "US$B", 25.4, "0.0"),
    ("g1_rev_lo", "FY2027 Q1 營收指引（低；2026-09-01）", "US$M", 3300, N0), ("g1_rev_hi", "FY2027 Q1 營收指引（高）", "US$M", 3310, N0),
    ("g1_arr_lo", "FY2027 Q1 NGS ARR 指引（低）", "US$B", 9.54, "0.00"), ("g1_arr_hi", "FY2027 Q1 NGS ARR 指引（高）", "US$B", 9.56, "0.00"),
    ("g1_eps_lo", "FY2027 Q1 Non-GAAP 稀釋 EPS 指引（低）", "US$", 0.96, N2), ("g1_eps_hi", "FY2027 Q1 Non-GAAP 稀釋 EPS 指引（高）", "US$", 0.98, N2)]:
    inp(k, it, u, None, v, None, "Interested-party", SRC["R26Q4"] + "；Financial Outlook（2026-09-01）", "舊指引，只作新舊並列與 Q1 實績對照，不進模型", INC_CO + "；只作對照，不進模型", f)
for k, it, u, v, f, hint in [
    ("t_arr30", "FY2030 NGS ARR 管理層目標", "US$B", 20, N2, "2026-11-18 新聞稿摘要與媒體報導未提是否更新（未找到更新），沿用 2026-09-01 值"),
    ("t_fcf28", "FY2028 調整後自由現金流率管理層目標", "%", 0.40, PCT, "同上（未找到更新）")]:
    inp(k, it, u, None, v, None, "Interested-party", SRC["R26Q4"] + "；CEO、CFO 引言", "只作對照，不進模型；" + hint, INC_CO + "；只作對照，不進模型", f)
inp("acq_rev", "Chronosphere＋CyberArk 併入後貢獻營收（FY2026）", "US$M", None, 930, None, "Verified", SRC["K26"] + "；Note 8", "只作對照，不進模型", "", N0)
inp("ac_val", "擬收購 Applied Compute 對價（全股票；未交割）", "US$M", None, 4500, None, "Verified", SRC["R27AC"] + "；" + SRC["Q27Q1"] + "；Note 19", "簽約 2026-11-18；預計 FY2027 第三季交割，含主管機關核准等條件，可能不成；標的營收與 ARR 未揭露；只作對照，不進模型", "", N0)
inp("cons_rev27", "共識 FY2027 營收", "US$M", None, 14600, None, "Interested-party", SRC["SA2"], "44 家；頁面只給到 14.6 十億（四捨五入）；上一版 14,170（52 家，2026-10-15）；只作對照，不進模型", INC_SELL + "；只作對照，不進模型", N0)
inp("cons_eps27", "共識 FY2027 Non-GAAP EPS", "US$", None, 4.28, None, "Interested-party", SRC["SA2"], "44 家；上一版 4.18；只作對照，不進模型", INC_SELL + "；只作對照，不進模型", N2)
inp("cons_tp", "賣方平均目標價（54 家）", "US$", 190, 409.72, 510, "Interested-party", SRC["SA2"] + "（2026-11-20，S&P Global；中位 425）", "共識目標價的最低、最高只作對照；上一版 398.63（55 家，2026-11-14）", INC_SELL + "；只作對照，不進模型", N2)

# ====================================================================== 歷史（Hist 頁）
# 鍵: (項目, 單位, {年: 值}, 標記, 來源縮寫, 誘因)
HIST = [
 ("prod", "Product 營收", "US$M", {2022: 1363.1, 2023: 1578.4, 2024: 1603.3, 2025: 1801.9, 2026: 2280}, "Verified", "R25Q4", ""),
 ("ss", "Subscription and support 營收", "US$M", {2022: 4138.4, 2023: 5314.3, 2024: 6424.2, 2025: 7419.6, 2026: 9200}, "Verified", "R25Q4", ""),
 ("rev", "合併營收", "US$M", {2022: 5501.5, 2023: 6892.7, 2024: 8027.5, 2025: 9221.5, 2026: 11480}, "Verified", "R25Q4", ""),
 ("sub", "其中 Subscription", "US$M", {2024: 4188, 2025: 4974, 2026: 6239}, "Verified", "K26", ""),
 ("sup", "其中 Support", "US$M", {2024: 2236, 2025: 2445, 2026: 2961}, "Verified", "K26", ""),
 ("cogs", "營業成本", "US$M", {2024: 2059.2, 2025: 2451.6, 2026: 3403}, "Verified", "R26Q4", ""),
 ("opex", "營業費用", "US$M", {2024: 5284.4, 2025: 5527.0, 2026: 7382}, "Verified", "R26Q4", ""),
 ("ebit", "GAAP 營業利益", "US$M", {2022: -188.8, 2023: 387.3, 2024: 683.9, 2025: 1242.9, 2026: 695}, "Verified", "R26Q4", ""),
 ("oth", "其他收入（費用）淨額", "US$M", {2024: 312.7, 2025: 355.8, 2026: -159}, "Verified", "R26Q4", ""),
 ("pti", "稅前利益", "US$M", {2024: 988.3, 2025: 1595.7, 2026: 536}, "Verified", "R26Q4", ""),
 ("tax", "所得稅費用（負值＝利益）", "US$M", {2024: -1589.3, 2025: 461.8, 2026: 229}, "Verified", "R26Q4", ""),
 ("ni", "GAAP 淨利", "US$M", {2022: -267.0, 2023: 439.7, 2024: 2577.6, 2025: 1133.9, 2026: 307}, "Verified", "R26Q4", ""),
 ("eps", "GAAP 稀釋 EPS（2 拆 1 後）", "US$", {2024: 3.64, 2025: 1.60, 2026: 0.40}, "Verified", "R26Q4", ""),
 ("shdil", "GAAP 稀釋加權股數", "百萬股", {2024: 707.9, 2025: 709.3, 2026: 764}, "Verified", "R26Q4", ""),
 ("ngebit", "Non-GAAP 營業利益", "US$M", {2025: 2652, 2026: 3356}, "Interested-party", "R26Q4", INC_CO),
 ("ngni", "Non-GAAP 淨利", "US$M", {2024: 1948.1, 2025: 2344.5, 2026: 2931}, "Interested-party", "R26Q4", INC_CO),
 ("ngeps", "Non-GAAP 稀釋 EPS（2 拆 1 後）", "US$", {2024: 2.84, 2025: 3.34, 2026: 3.84}, "Interested-party", "R26Q4", INC_CO),
 ("sbc", "SBC-related charges（調節項）", "US$M", {2024: 1161.7, 2025: 1386.4, 2026: 1712}, "Interested-party", "R26Q4", INC_CO),
 ("amort", "收購無形資產攤銷", "US$M", {2025: 164, 2026: 638}, "Interested-party", "R26Q4", INC_CO),
 ("amq4", "收購無形資產攤銷 Q4", "US$M", {2026: 281}, "Interested-party", "R26Q4", INC_CO),
 ("acq", "併購相關費用（調節項）", "US$M", {2025: -110, 2026: 295}, "Interested-party", "R26Q4", INC_CO),
 ("lit", "訴訟相關費用（調節項）", "US$M", {2025: -31, 2026: 16}, "Interested-party", "R26Q4", INC_CO),
 ("da", "折舊與攤銷（現金流量表）", "US$M", {2025: 343, 2026: 855}, "Verified", "K26", ""),
 ("cx", "資本支出", "US$M", {2025: 247, 2026: 440}, "Verified", "R26Q4", ""),
 ("ocf", "營業活動現金流", "US$M", {2024: 3258, 2025: 3716, 2026: 4553}, "Verified", "K26", ""),
 ("fcf", "自由現金流（OCF − 資本支出）", "US$M", {2024: 3101, 2025: 3469, 2026: 4113}, "Verified", "R26Q4", ""),
 ("cash", "現金及約當現金（年底）", "US$M", {2025: 2268.6, 2026: 2514}, "Verified", "R26Q4", ""),
 ("sti", "短期投資（年底）", "US$M", {2025: 634.6, 2026: 557}, "Verified", "R26Q4", ""),
 ("lti", "長期投資（年底）", "US$M", {2025: 5555.6, 2026: 4835}, "Verified", "R26Q4", ""),
 ("conv", "長期可轉換票據（公允價值，年底）", "US$M", {2026: 1774}, "Verified", "R26Q4", ""),
 ("intang", "無形資產淨額（年底）", "US$M", {2025: 763, 2026: 7017}, "Verified", "R26Q4", ""),
 ("arr", "NGS ARR（年底）", "US$B", {2025: 5.6, 2026: 9.1}, "Interested-party", "R26Q4", "公司自揭 KPI，無第三方查核；Q3 起含 CyberArk、Chronosphere"),
]
HIST_KEYS = {h[0] for h in HIST}
# Hist 衍生
EXTRA_HIST = [("cashinv", "現金、短期與長期投資（年底）", "US$M", {2025: "=h_cash_25+h_sti_25+h_lti_25", 2026: "=h_cash_26+h_sti_26+h_lti_26"}, "Derived", "公式", "")]
QDATA = {  # 季度（FY2026 Q1–Q4）
 "prod": (434, 514, 594, 738), "ss": (2040, 2080, 2408, 2672), "rev": (2474, 2594, 3002, 3410),
 "ebit": (309, 397, -183, 172), "ngebit": (746, 785, 814, 1011), "arr": (5.9, 6.3, 8.1, 9.1), "arr0": 5.6, "rpo": (15.5, 16.0, 18.4, 21.2),
}
QSRC = ("PANW 各季財報新聞稿：Q1 https://www.paloaltonetworks.com/company/press/2025/palo-alto-networks-reports-fiscal-first-quarter-2026-financial-results；"
        "Q2 https://investors.paloaltonetworks.com/node/20246/pdf；Q3 https://www.paloaltonetworks.com/company/press/2026/palo-alto-networks-reports-fiscal-third-quarter-2026-financial-results；"
        "Q4 " + SRC["R26Q4"])
TKT = ["Luna", "Terra", "Sol", "Astra"]
def tkv(name):
    return TK["items"][name]["values"]

# ====================================================================== 工作表與寫入輔助
def fmt_cell(c, f):
    if f: c.number_format = f
def bname(wb, name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

def build(ov=None, sens=None, fp=None, rec_tp=None, build_id="BUILD"):
    """建一本活頁簿。ov＝覆寫 In 基準值（Sens 整本重算用）；sens＝敏感度結果（成品用）；fp／rec_tp＝記錄的指紋與基準加權目標價。"""
    ov = ov or {}
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    names = ["README", "In", "Q", "Hist", "TK", "PL", "PL_A", "PL_C", "Val", "RevDCF", "Recon", "Sens", "RelHist", "Sources"]
    S = {n: wb.create_sheet(n) for n in names}
    # ---------------- In
    ws = S["In"]
    ws["A1"] = "In — 輸入（藍字；基準欄 E 進主模型；D 敏感度低、F 敏感度高，只用於 Sens 頁，不進目標價）"
    ws["A2"] = "研究包：software_ai/paloalto/data/（research_paloalto.md、facts_paloalto.csv）；每列單一主要標記（Verified／Interested-party／Analogy／Assumed／Derived）；本版未做先驗（工作單 G 節：先驗跳過）。"
    for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "說明", "來源誘因（Interested-party 列；混合來源列寫其他欄位）"]):
        c = ws.cell(3, j + 1, h); c.font = BOLD
    r = 4; INROW = {}
    for it in IN:
        if it[0] == "sec":
            ws.cell(r, 1, it[1]).font = BOLD; r += 1; continue
        k, item, unit, lo, base, hi, tag, src, note, inc, f = it
        INROW[k] = r
        ws.cell(r, 1, k); ws.cell(r, 2, item); ws.cell(r, 3, unit)
        b = ov.get(k, base)
        for col, v in ((4, lo), (5, b), (6, hi)):
            if v is None: continue
            c = ws.cell(r, col, v); c.font = BLUE; fmt_cell(c, f)
        ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, note); ws.cell(r, 10, inc)
        if tag == "Assumed" and k in ("w_dcf", "tp_wA", "tp_wB", "tp_wC"): ws.cell(r, 5).fill = YELLOW
        r += 1
    for k, rr in INROW.items(): bname(wb, k, f"In!$E${rr}")
    # 情境驅動對照
    r += 1; ws.cell(r, 1, "J. 情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    for j, h in enumerate(["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）"]): ws.cell(r, j + 1, h).font = BOLD
    ws.cell(r, 8, "說明").font = BOLD
    r += 1
    for k, item, unit, trip, why in [
        ("n32", "受保護代理身分數 FY2032", "個", ("n32_A", "n32_B", "n32_C"), "引用 In 頁 n32_A／n32_B／n32_C；分化依據：代理身分是否被另行計價（unit_economics P_n32 區間 0.20–3.00），無直接量測，Assumed"),
        ("m32", "模組加購 FY2032", "%", ("m32_A", "m32_B", "m32_C"), "引用 In 頁 m32_A／m32_B／m32_C；分化依據：攻擊面擴大是否帶動平台化加購（P_m32 區間 3–25%）"),
        ("e32", "AI 原生競爭價格侵蝕 FY2032", "%", ("e32_A", "e32_B", "e32_C"), "引用 In 頁 e32_A／e32_B／e32_C；分化依據：基礎安全功能是否被模型商與雲端大廠內建（P_e32 區間 0–15%）"),
        ("k32", "AI 資安分析次數 FY2032", "次/年", ("k32_A", "k32_B", "k32_C"), "引用 In 頁 k32_A／k32_B／k32_C；分化依據：代理活動量（影響推論成本，方向與營收增量同向）"),
        ("scn_w", "情境權重", "%", ("tp_wA", "tp_wB", "tp_wC"), "引用 In 頁 tp_wA／tp_wB／tp_wC；情境名稱依 AI 對資安單位經濟的方向，不暗示機率；單位數成長（gu27、gu32）與 Product 路徑三情境相同：無機制與證據支持分化，寫明不分化")]:
        ws.cell(r, 1, k); ws.cell(r, 2, item); ws.cell(r, 3, unit)
        for j, kk in enumerate(trip): ws.cell(r, 4 + j, f"=E{INROW[kk]}")
        ws.cell(r, 8, why); r += 1
    for col, w in zip("ABCDEFGHIJ", (14, 52, 10, 11, 12, 11, 16, 60, 70, 40)): ws.column_dimensions[col].width = w
    global INLAST
    INLAST = r
    # ---------------- Hist
    wh = S["Hist"]
    wh["A1"] = "Hist — 歷史財務（US$M，會計年度 8 月 1 日至翌年 7 月 31 日）；公式只引用本頁儲存格（定義名稱 h_<鍵>_<年>）"
    for j, h in enumerate(["鍵", "項目", "單位", "FY2022", "FY2023", "FY2024", "FY2025", "FY2026", "標記", "來源", "來源誘因"]): wh.cell(3, j + 1, h).font = BOLD
    r = 4
    for k, item, unit, vals, tag, src, inc in HIST + EXTRA_HIST:
        wh.cell(r, 1, k); wh.cell(r, 2, item); wh.cell(r, 3, unit)
        for y, v in vals.items():
            c = wh[f"{HC[y]}{r}"]; c.value = v; c.font = BLUE if not (isinstance(v, str) and v.startswith("=")) else Font(color="000000")
            c.number_format = "#,##0.0##"
            bname(wb, f"h_{k}_{str(y)[2:]}", f"Hist!${HC[y]}${r}")
        wh.cell(r, 9, tag); wh.cell(r, 10, SRC.get(src, src)); wh.cell(r, 11, inc); r += 1
    wh.cell(r, 1, "arravg"); wh.cell(r, 2, "FY2026 NGS ARR 季平均（各季期初期末平均的四季平均）"); wh.cell(r, 3, "US$B")
    wh[f"H{r}"] = "=AVERAGE(Q!C12:F12)"; bname(wb, "h_arravg_26", f"Hist!$H${r}")
    wh.cell(r, 9, "Derived"); wh.cell(r, 10, "Q 頁 NGS ARR 各季末值"); r += 1
    # ---- FY2027 Q1（截至 2026-10-31）與 TTM：D＝FY2026 Q1，E＝FY2027 Q1，F＝年增，G＝FY2026，H＝TTM＝G−D＋E
    rr = r + 1
    wh.cell(rr, 1, "FY2027 Q1（2026-08-01 至 2026-10-31）與 TTM（至 2026-10-31）：實績來自 8-K 附件 99.1（2026-11-18）與 10-Q；TTM＝FY2026 − FY2026 Q1 ＋ FY2027 Q1（Derived）；定義名稱 h_q126_<鍵>、h_q127_<鍵>、h_ttm_<鍵>").font = BOLD; rr += 1
    for j, h in enumerate(["鍵", "項目", "單位", "FY2026 Q1", "FY2027 Q1", "Q1 年增", "FY2026", "TTM", "標記", "來源", "來源誘因"]): wh.cell(rr, j + 1, h).font = BOLD
    rr += 1
    SQ = SRC["R27Q1"] + "（Q1 與上年同期欄）；同表見 " + SRC["Q27Q1"]
    # (鍵, 項目, 單位, Q1 FY2026, Q1 FY2027, 是否有 FY2026 全年值（流量）, 標記, 誘因)
    QROWS = [
     ("prod", "Product 營收", "US$M", 434, 595, True, "Verified", ""), ("ss", "Subscription and support 營收", "US$M", 2040, 2850, True, "Verified", ""),
     ("rev", "合併營收", "US$M", 2474, 3445, True, "Verified", ""), ("cogs", "營業成本", "US$M", 638, 1103, True, "Verified", ""),
     ("opex", "營業費用", "US$M", 1527, 2246, True, "Verified", ""), ("ebit", "GAAP 營業利益", "US$M", 309, 96, True, "Verified", ""),
     ("oth", "其他收入（費用）淨額", "US$M", 103, -71, True, "Verified", ""), ("pti", "稅前利益", "US$M", 412, 25, True, "Verified", ""),
     ("tax", "所得稅費用（負值＝利益）", "US$M", 78, -457, True, "Verified", "Q1 FY2027 含 369 單次聯邦稅利益（10-Q MD&A）"),
     ("ni", "GAAP 淨利", "US$M", 334, 482, True, "Verified", ""),
     ("ngebit", "Non-GAAP 營業利益", "US$M", 746, 1059, True, "Interested-party", INC_CO), ("ngni", "Non-GAAP 淨利", "US$M", 662, 881, True, "Interested-party", INC_CO),
     ("sbc", "SBC-related charges（調節項）", "US$M", 387, 622, True, "Interested-party", INC_CO), ("amort", "收購無形資產攤銷", "US$M", 39, 282, True, "Interested-party", INC_CO), ("amq", "無形資產攤銷（10-Q 附註）", "US$M", 40, 283, False, "Verified", "10-Q 無形資產附註"),
     ("acq", "併購相關費用（調節項）", "US$M", 5, 55, True, "Interested-party", INC_CO), ("lit", "訴訟相關費用（調節項）", "US$M", 6, 4, True, "Interested-party", INC_CO),
     ("ocf", "營業活動現金流", "US$M", 1771, 1929, True, "Verified", ""), ("cx", "資本支出", "US$M", 84, 87, True, "Verified", ""),
     ("fcf", "自由現金流（OCF − 資本支出）", "US$M", 1687, 1842, True, "Verified", ""),
     ("sbccf", "股票薪酬（現金流量表：equity-based awards）", "US$M", 370, 596, False, "Verified", "10-Q 現金流量表"), ("acqcash", "併購現金支付（淨額）", "US$M", 2, 624, False, "Verified", "10-Q 現金流量表；不在模型 FCFF 內"),
     ("ngeps", "Non-GAAP 稀釋 EPS", "US$", 0.93, 1.05, False, "Interested-party", INC_CO), ("eps", "GAAP 稀釋 EPS", "US$", 0.47, 0.57, False, "Verified", ""),
     ("shdil", "GAAP 稀釋加權股數", "百萬股", 709, 838, False, "Verified", ""), ("ngsh", "Non-GAAP 稀釋股數", "百萬股", 709, 837, False, "Interested-party", INC_CO),
     ("arr", "NGS ARR（期末）", "US$B", 5.9, 9.73, False, "Interested-party", "公司自揭 KPI，含併購；有機成長未拆分"), ("rpo", "RPO（期末）", "US$B", 15.5, 21.0, False, "Verified", "10-Q Note 2"),
     ("cash", "現金及約當現金（期末）", "US$M", None, 2594, False, "Verified", ""), ("sti", "短期投資（期末）", "US$M", None, 461, False, "Verified", ""),
     ("lti", "長期投資（期末）", "US$M", None, 6080, False, "Verified", ""), ("conv", "可轉換票據（公允價值；已重分類為短期）", "US$M", None, 1930, False, "Verified", ""),
     ("capc", "Capped call 公允價值", "US$M", None, 169, False, "Verified", "10-Q Note 3"), ("intang", "無形資產淨額（期末）", "US$M", None, 6869, False, "Verified", ""),
    ]
    for k, item, unit, qp, qc, flow, tag, inc in QROWS:
        wh.cell(rr, 1, k); wh.cell(rr, 2, item); wh.cell(rr, 3, unit)
        if qp is not None:
            c = wh.cell(rr, 4, qp); c.font = BLUE; c.number_format = "#,##0.0##"; bname(wb, f"h_q126_{k}", f"Hist!$D${rr}")
        c = wh.cell(rr, 5, qc); c.font = BLUE; c.number_format = "#,##0.0##"; bname(wb, f"h_q127_{k}", f"Hist!$E${rr}")
        if qp not in (None, 0): wh.cell(rr, 6, f"=E{rr}/D{rr}-1").number_format = "0.0%"
        if flow:
            wh.cell(rr, 7, f"=h_{k}_26").number_format = "#,##0.0##"
            wh.cell(rr, 8, f"=G{rr}-D{rr}+E{rr}").number_format = "#,##0.0##"; bname(wb, f"h_ttm_{k}", f"Hist!$H${rr}")
        wh.cell(rr, 9, tag); wh.cell(rr, 10, SQ); wh.cell(rr, 11, inc); rr += 1
    wh.cell(rr, 1, "ttm_ngm"); wh.cell(rr, 2, "TTM Non-GAAP 營業利益率"); wh.cell(rr, 3, "%"); wh.cell(rr, 8, "=h_ttm_ngebit/h_ttm_rev").number_format = "0.0%"
    wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相除"); rr += 1
    wh.cell(rr, 1, "ttm_sbc"); wh.cell(rr, 2, "TTM SBC-related charges ÷ 營收"); wh.cell(rr, 3, "%"); wh.cell(rr, 8, "=h_ttm_sbc/h_ttm_rev").number_format = "0.0%"
    wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相除"); rr += 1
    wh.cell(rr, 1, "ttm_fcfm"); wh.cell(rr, 2, "TTM 自由現金流率（OCF − 資本支出 ÷ 營收）"); wh.cell(rr, 3, "%"); wh.cell(rr, 8, "=h_ttm_fcf/h_ttm_rev").number_format = "0.0%"
    wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相除"); rr += 1
    wh.cell(rr, 1, "check_ttm"); wh.cell(rr, 2, "檢查：TTM Product＋Subscription and support − TTM 合併營收"); wh.cell(rr, 3, "US$M"); wh.cell(rr, 8, "=h_ttm_prod+h_ttm_ss-h_ttm_rev").number_format = "0.0"
    wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相加減（應為 0）"); rr += 1
    wh.cell(rr, 1, "check_q1"); wh.cell(rr, 2, "檢查：Q1 FY2027 Product＋Subscription and support − 合併營收；GAAP 營業利益 −（營收 − 營業成本 − 營業費用）"); wh.cell(rr, 3, "US$M")
    wh.cell(rr, 5, "=h_q127_prod+h_q127_ss-h_q127_rev").number_format = "0.0"; wh.cell(rr, 6, "=h_q127_rev-h_q127_cogs-h_q127_opex-h_q127_ebit").number_format = "0.0"
    wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相加減（兩格皆應為 0）"); rr += 1
    for col, w in zip("ABCDEFGHIJK", (10, 40, 8, 11, 11, 11, 11, 11, 16, 90, 40)): wh.column_dimensions[col].width = w
    # ---------------- Q（FY2026 四季）
    wq = S["Q"]
    wq["A1"] = "Q — FY2026 四季（Q1＝2025-08 至 2025-10；Q4＝2026-05 至 2026-07）；分部對帳（最近四季）"
    hdrs = ["項目", "單位", "Q1", "Q2", "Q3", "Q4", "四季合計", "FY2026 全年", "合計−全年", "標記", "來源", "來源誘因"]
    for j, h in enumerate(hdrs): wq.cell(3, j + 1, h).font = BOLD
    def qrow(r, label, unit, vals, fy, tag, src, inc="", fmtq="#,##0"):
        wq.cell(r, 1, label); wq.cell(r, 2, unit)
        for j, v in enumerate(vals): c = wq.cell(r, 3 + j, v); c.font = BLUE; c.number_format = fmtq
        wq.cell(r, 7, f"=SUM(C{r}:F{r})").number_format = fmtq
        if fy is not None: wq.cell(r, 8, fy).number_format = fmtq; wq.cell(r, 9, f"=G{r}-H{r}").number_format = "0.0"
        wq.cell(r, 10, tag); wq.cell(r, 11, src); wq.cell(r, 12, inc)
    qrow(4, "Product", "US$M", QDATA["prod"], "=h_prod_26", "Verified", QSRC)
    qrow(5, "Subscription and support", "US$M", QDATA["ss"], "=h_ss_26", "Verified", QSRC)
    qrow(6, "合併營收（公司揭露）", "US$M", QDATA["rev"], "=h_rev_26", "Verified", QSRC)
    wq.cell(7, 1, "檢查：Product＋Subscription and support－合併營收")
    for j in range(4): wq.cell(7, 3 + j, f"={CL(3+j)}4+{CL(3+j)}5-{CL(3+j)}6")
    wq.cell(7, 7, "=G4+G5-G6"); wq.cell(7, 10, "Derived"); wq.cell(7, 11, "同列相減")
    qrow(8, "GAAP 營業利益", "US$M", QDATA["ebit"], "=h_ebit_26", "Verified", QSRC)
    qrow(9, "Non-GAAP 營業利益", "US$M", QDATA["ngebit"], "=h_ngebit_26", "Interested-party", QSRC, INC_CO)
    wq.cell(11, 1, "NGS ARR（期末；Q0＝FY2025 年底）").font = BOLD
    wq.cell(10, 1, "RPO（期末）"); wq.cell(10, 2, "US$B")
    for j, v in enumerate(QDATA["rpo"]): c = wq.cell(10, 3 + j, v); c.font = BLUE
    wq.cell(10, 10, "Interested-party"); wq.cell(10, 11, QSRC); wq.cell(10, 12, INC_CO)
    wq.cell(12, 1, "NGS ARR（期末）"); wq.cell(12, 2, "US$B")
    for j, v in enumerate(QDATA["arr"]): c = wq.cell(12, 3 + j, v); c.font = BLUE
    wq.cell(12, 10, "Interested-party"); wq.cell(12, 11, QSRC); wq.cell(12, 12, "公司自揭 KPI，無第三方查核；Q3 起含 CyberArk（2026-02-11）、Chronosphere（2026-01-29）")
    wq.cell(13, 1, "NGS ARR 期初（Q0＝FY2025 年底）"); wq.cell(13, 2, "US$B"); wq.cell(13, 3, 5.6).font = BLUE
    wq.cell(13, 10, "Interested-party"); wq.cell(13, 11, SRC["R25Q4"]); wq.cell(13, 12, "公司自揭 KPI")
    wq.cell(14, 1, "NGS ARR 各季平均（期初期末平均）"); wq.cell(14, 2, "US$B")
    wq["C14"] = "=AVERAGE(C13,C12)"; wq["D14"] = "=AVERAGE(C12,D12)"; wq["E14"] = "=AVERAGE(D12,E12)"; wq["F14"] = "=AVERAGE(E12,F12)"
    wq.cell(14, 7, "=AVERAGE(C14:F14)"); wq.cell(14, 10, "Derived"); wq.cell(14, 11, "上列相加除以二")
    wq.cell(15, 1, "檢查：四季合計與全年差（Product、Subscription and support、合併營收）")
    wq.cell(15, 3, "=I4"); wq.cell(15, 4, "=I5"); wq.cell(15, 5, "=I6")
    wq.cell(15, 10, "Derived"); wq.cell(15, 11, "上方各列「合計−全年」")
    # 修正：Hist 的 arravg 指向 Q!C14:F14
    wh[f"H{r-1}"] = "=AVERAGE(Q!C14:F14)"
    wq.column_dimensions["A"].width = 52
    # ---------------- TK（Tokenomics 快照）
    wt = S["TK"]
    src = TK["source"]
    wt["A1"] = f"TK — Tokenomics 快照 {src['version']}（commit {src['commit'][:10]}；擷取 {src['extractedAt']}；檔案 {src['file']}；讀自 software_ai/paloalto/data/tokenomics_snapshot_v22.6.json，不自行估 token 價格）"
    wt["A2"] = "推論成本只讀契約名稱 IF_PriceRef_<層級>（市場價）、IF_TaskSucc_<層級>、IF_TaskTok*；全成本 IF_FullCost_<層級>（GB300 基準）只作「模型商自己做這件事的成本下限」對照。"
    for j, h in enumerate(["項目", "契約名稱", "Luna（1）", "Terra（2）", "Sol（3）", "Astra（4）", "單位"]): wt.cell(3, j + 1, h).font = BOLD
    wt.cell(4, 1, "參考請求混合 $/M（市場價）"); wt.cell(4, 2, "IF_PriceRef_<層級>"); wt.cell(4, 7, "US$/百萬 token")
    wt.cell(5, 1, "成功率 p（任務 3）"); wt.cell(5, 2, "IF_TaskSucc_<層級>[3]"); wt.cell(5, 7, "比例")
    wt.cell(6, 1, "全成本 $/M（GB300 基準；對照下限）"); wt.cell(6, 2, "IF_FullCost_<層級>"); wt.cell(6, 7, "US$/百萬 token")
    for j, t in enumerate(TKT):
        wt.cell(4, 3 + j, tkv(f"IF_PriceRef_{t}")); wt.cell(5, 3 + j, tkv(f"IF_TaskSucc_{t}")[2]); wt.cell(6, 3 + j, tkv(f"IF_FullCost_{t}")["GB300 NVL72"]["基準"])
    wt.cell(7, 1, "任務 3 每次嘗試 token 數（新鮮輸入＋快取輸入＋decode）"); wt.cell(7, 2, "IF_TaskTokFresh／Cached／Dec [3]")
    wt.cell(7, 3, tkv("IF_TaskTokFresh")[2] + tkv("IF_TaskTokCached")[2] + tkv("IF_TaskTokDec")[2]); wt.cell(7, 7, "token")
    wt.cell(8, 1, "每成功任務推論成本，市場價（FY2026 參考工作負載，未乘 ovh）"); wt.cell(8, 7, "US$/次")
    wt.cell(9, 1, "每成功任務推論成本，全成本對照（模型商自做的下限）"); wt.cell(9, 7, "US$/次")
    for j in range(4):
        L = CL(3 + j)
        wt[f"{L}8"] = f"=$C$7/1000000*{L}4/{L}5"; wt[f"{L}9"] = f"=$C$7/1000000*{L}6/{L}5"
    wt.cell(10, 1, "市場價 ÷ 全成本");
    for j in range(4): wt[f"{CL(3+j)}10"] = f"={CL(3+j)}8/{CL(3+j)}9"
    wt.cell(11, 1, "取用層級的每成功任務推論成本（市場價）"); wt["C11"] = "=INDEX(C8:F8,P_tier)"; wt.cell(11, 7, "US$/次")
    wt.cell(12, 1, "取用層級的全成本對照"); wt["C12"] = "=INDEX(C9:F9,P_tier)"; wt.cell(12, 7, "US$/次")
    wt.column_dimensions["A"].width = 60; wt.column_dimensions["B"].width = 30
    bname(wb, "tk_cps", "TK!$C$11")
    # ---------------- 情境頁
    RW = {}
    for sh, sc in (("PL", "B"), ("PL_A", "A"), ("PL_C", "C")):
        RW[sh] = scenario(wb, S[sh], sc)
    # ---------------- Val / RevDCF / Recon / Sens / README / Sources
    VR = valuation(wb, S, RW)
    global RW_REV, RW_RC
    RW_REV = revdcf(wb, S["RevDCF"], RW["PL"], VR)
    RW_RC = recon(wb, S["Recon"], RW["PL"], VR)
    sensitivity(wb, S["Sens"], VR, sens, fp, rec_tp, build_id)
    readme(wb, S["README"], RW, VR, build_id, sens)
    relhist(wb, S["RelHist"])
    sources(S["Sources"])
    wb._rw = RW; wb._vr = VR; wb._inrow = INROW
    return wb


# ====================================================================== 情境頁
def scenario(wb, ws, sc):
    """寫一個情境（sc＝A／B／C）的完整損益、現金流、DCF。回傳 {key: 列}。"""
    ws["A1"] = f"{ws.title} — 情境 {sc}（{ {'A':'樂觀','B':'基準','C':'保守'}[sc] }）：命題模組（原型 P）→ 營收線 → 損益表 → 現金流 → DCF（US$M，會計年度 8 月 1 日至翌年 7 月 31 日）"
    ws["A2"] = "FY2024A–FY2026A＝實績（Hist 頁）；FY2027E–FY2032E＝預測。分化只在 AI 相關驅動（代理身分、模組加購、價格侵蝕、分析次數）；單位數成長與 Product 路徑三情境相同。"
    spec = []   # (key, label, unit, hist[C,D,E], fut template, fmt, note, e_override)
    def R(key, label, unit="US$M", h=None, f=None, fmt="#,##0.0", note="", e=None, bold=False):
        spec.append(dict(key=key, label=label, unit=unit, h=h, f=f, fmt=fmt, note=note, e=e, bold=bold))
    def HD(t): spec.append(dict(key=None, label=t, hdr=True))
    HD("年度")
    R("yr", "會計年度（FY，年底 7 月 31 日）", "年", [2024, 2025, 2026], None, "0", e=None)
    spec[-1]["fut"] = "yr"
    R("tt", "距 FY2026 年數", "年", ["=[yr]-2026"] * 3, "=[yr]-2026", "0")
    HD("一、營收分部（官方營收線；單一應報導分部）")
    R("prod", "Product", "US$M", ["=h_prod_24", "=h_prod_25", "=h_prod_26"], "=[prod-1]*(1+gp27+(gp32-gp27)*([yr]-2027)/5)", "#,##0.0", "Product 以成長路徑驅動（Assumed）")
    R("ss", "Subscription and support", "US$M", ["=h_ss_24", "=h_ss_25", "=h_ss_26"], "=[ngrev]+[osup]", "#,##0.0", "預測＝NGS ARR 相關營收＋其他")
    R("sub", "Subscription", "US$M", ["=h_sub_24", "=h_sub_25", "=h_sub_26"], "=[ss]*$E[sub]/$E[ss]", "#,##0.0", "預測期依 FY2026 占比拆分，只作 10-K 子列展示")
    R("sup", "Support", "US$M", ["=h_sup_24", "=h_sup_25", "=h_sup_26"], "=[ss]-[sub]", "#,##0.0")
    R("ngrev", "NGS ARR 相關營收", "US$M", [None, None, "=[arravg]*1000*ng_ss"], "=[arravg]*1000*ng_ss", "#,##0.0", "命題模組驅動：平均 NGS ARR × 列入 S&S 的比例")
    R("osup", "其他 Subscription and support", "US$M", [None, None, "=[ss]-[ngrev]"], "=[osup-1]*(1+g_os)", "#,##0.0", "FY2026 為 S&S 減 NGS ARR 相關營收（Derived）")
    R("rev", "合併營收", "US$M", ["=h_rev_24", "=h_rev_25", "=h_rev_26"], "=[prod]+[ss]", "#,##0.0", bold=True)
    R("chk1", "檢查：Product＋Subscription and support－合併營收", "US$M", ["=[prod]+[ss]-[rev]"] * 3, "=[prod]+[ss]-[rev]", "0.0")
    R("chk2", "檢查：NGS ARR 相關營收＋其他 Subscription and support－Subscription and support", "US$M", [None, None, "=[ngrev]+[osup]-[ss]"], "=[ngrev]+[osup]-[ss]", "0.0")
    R("chk3", "檢查：Subscription＋Support－Subscription and support", "US$M", [None, None, "=[sub]+[sup]-[ss]"], "=[sub]+[sup]-[ss]", "0.0", "FY2024、FY2025 因 10-K 整數與新聞稿小數差 0.2／0.6，不列入檢查")
    HD("二、命題模組 P：按防護範圍計價（NGS ARR ＝ 受保護單位 × 每單位營收）")
    R("nn", "受保護代理身分數（每 1 個 AI 前單位）", "個", [None, None, "=P_n26"], "=P_n26+(n32_%s-P_n26)*[tt]/6" % sc, "0.000")
    R("mm", "模組加購 ÷ R0", "%", [None, None, "=P_m26"], "=P_m26+(m32_%s-P_m26)*[tt]/6" % sc, "0.0%")
    R("ee", "AI 原生競爭價格侵蝕", "%", [None, None, "=P_e26"], "=P_e26+(e32_%s-P_e26)*[tt]/6" % sc, "0.0%")
    R("kk", "AI 資安分析次數（每單位每年）", "次/年", [None, None, "=P_k26"], "=P_k26+(k32_%s-P_k26)*[tt]/6" % sc, "#,##0.0")
    R("R0", "AI 前單位營收 R0（＝1 × 模組數 × 每模組單價）", "US$", [None, None, "=P_mod*P_px"], "=P_mod*P_px", "#,##0.00")
    R("Rper", "每單位營收（R0 × (1 − 侵蝕 ＋ 加購 ＋ 代理身分數 × 代理單價比)）", "US$", [None, None, "=[R0]*(1-[ee]+[mm]+[nn]*P_rho)"], "=[R0]*(1-[ee]+[mm]+[nn]*P_rho)", "#,##0.00")
    R("gu", "受保護單位數年增", "%", None, "=gu27+(gu32-gu27)*([yr]-2027)/5", "0.0%")
    R("U", "受保護單位數（百萬；由 FY2026 NGS ARR 與 Assumed 每單位營收反推）", "百萬", [None, None, "=h_arr_26*1000/[Rper]"], "=[U-1]*(1+[gu])*(1-IF([yr]=2028,tail_dist,0))", "#,##0.0", "絕對值依賴 Assumed 的 R0，只用比例")
    R("ARR", "NGS ARR（期末）", "US$B", [None, "=h_arr_25", "=[U]*[Rper]/1000"], "=[U]*[Rper]/1000", "0.000", "FY2026 與公司揭露 9.1 的恆等式核對見檢查列", bold=True)
    R("arravg", "NGS ARR 年平均（認列營收的基礎）", "US$B", [None, None, "=h_arravg_26"], "=([ARR-1]+[ARR])/2", "0.000", "FY2026 為四季平均（Q 頁）；預測期為期初期末平均")
    R("chk4", "檢查：FY2026 NGS ARR（U × 每單位營收）－公司揭露", "US$B", [None, None, "=[ARR]-h_arr_26"], None, "0.000")
    R("cps", "每次成功分析推論成本（市場價；含工作負載係數與年路徑）", "US$/次", [None, None, "=tk_cps*ovh"], "=tk_cps*ovh*((1+g_px)*(1+g_tok))^[tt]", "0.0000", "只讀 Tokenomics 快照（TK 頁）")
    R("incr_u", "每單位 AI 營收增量（相對 FY2026）", "US$", [None, None, "=0"], "=[R0]*(([nn]-$E[nn])*P_rho+([mm]-$E[mm]))", "#,##0.0000")
    R("eros_u", "每單位定價侵蝕（相對 FY2026）", "US$", [None, None, "=0"], "=[R0]*([ee]-$E[ee])", "#,##0.0000")
    R("dinf_u", "每單位推論成本增量（相對 FY2026）", "US$", [None, None, "=0"], "=[kk]*[cps]-$E[kk]*$E[cps]", "#,##0.0000")
    R("incr", "AI 營收增量（代理身分＋模組加購；相對 FY2026）", "US$M", [None, None, "=0"], "=[U]*[incr_u]", "#,##0.0")
    R("eros", "定價侵蝕（相對 FY2026）", "US$M", [None, None, "=0"], "=[U]*[eros_u]", "#,##0.0")
    R("dinf", "推論成本增量（市場價；相對 FY2026）", "US$M", [None, None, "=0"], "=[U]*[dinf_u]", "#,##0.0")
    R("ainet", "AI 淨效果（增量 − 侵蝕 − 推論成本）", "US$M", [None, None, "=0"], "=[incr]-[eros]-[dinf]", "#,##0.0", bold=True)
    R("infsh", "推論成本增量 ÷ 營業成本", "%", None, None, "0.000%")
    R("infsh2", "推論成本增量（全成本對照，模型商自做的下限）÷ 營業成本", "%", None, None, "0.000%", "以任務成本比例縮放，不另估 token 價格")
    R("be", "損益兩平所需代理身分單價 ÷ AI 前單價（反解）", "x", None, '=IF([nn]-$E[nn]<=0,"",(([eros_u]+[dinf_u])/[R0]-([mm]-$E[mm]))/([nn]-$E[nn]))', "0.000", "淨效果＝0 時的 P_rho；負值＝不需代理身分收入即為正")
    HD("三、損益鏈（Non-GAAP → GAAP）")
    R("nmeff", "核心 Non-GAAP 營業利益率（FY2026 起點＋每年改善）", "%", None, "=nm0+nm_up*[tt]", "0.0%")
    R("ngcost", "Non-GAAP 營業成本與費用（(1 − 核心率) × (營收＋定價侵蝕) ＋ 推論成本增量）", "US$M", None, "=(1-[nmeff])*([rev]+[eros])+[dinf]", "#,##0.0", "價格侵蝕不減成本")
    R("ngebit", "Non-GAAP 營業利益", "US$M", [None, "=h_ngebit_25", "=h_ngebit_26"], "=[rev]-[ngcost]", "#,##0.0", bold=True)
    R("ngm", "Non-GAAP 營業利益率", "%", [None, "=[ngebit]/[rev]", "=[ngebit]/[rev]"], "=[ngebit]/[rev]", "0.0%")
    R("sbcx", "股票薪酬（SBC-related charges）", "US$M", ["=h_sbc_24", "=h_sbc_25", "=h_sbc_26"], "=[rev]*MAX(0,sbc_pct-sbc_dn*[tt])", "#,##0.0")
    R("bal", "收購無形資產餘額（年底）", "US$M", [None, "=h_intang_25", "=h_intang_26"], "=[bal-1]-[amortx]", "#,##0.0")
    R("amortx", "收購無形資產攤銷", "US$M", [None, "=h_amort_25", "=h_amort_26"], "=MIN(amort_run,[bal-1])", "#,##0.0")
    R("acqx", "併購相關費用", "US$M", [None, "=h_acq_25", "=h_acq_26"], "=IF([yr]=2027,acq27,IF([yr]=2028,acq28,0))", "#,##0.0")
    R("litx", "訴訟相關費用", "US$M", [None, "=h_lit_25", "=h_lit_26"], "=0", "#,##0.0")
    R("ebitg", "GAAP EBIT（Non-GAAP 營業利益 − 股票薪酬 − 攤銷 − 併購費用 − 訴訟）", "US$M", ["=h_ebit_24", "=[ngebit]-[sbcx]-[amortx]-[acqx]-[litx]", "=[ngebit]-[sbcx]-[amortx]-[acqx]-[litx]"], "=[ngebit]-[sbcx]-[amortx]-[acqx]-[litx]", "#,##0.0")
    R("chk5", "檢查：GAAP EBIT 調節－公司揭露 GAAP 營業利益", "US$M", [None, "=[ebitg]-h_ebit_25", "=[ebitg]-h_ebit_26"], None, "0.0", "FY2025 差 0.3：調節表整數四捨五入")
    R("othx", "其他收入（淨額）", "US$M", ["=h_oth_24", "=h_oth_25", "=h_oth_26"], "=ysd*[cash-1]", "#,##0.0", "預測＝收益率 × 期初現金與投資；公允價值變動不預測")
    R("ptix", "稅前利益", "US$M", ["=h_pti_24", "=h_pti_25", "=h_pti_26"], "=[ebitg]+[othx]", "#,##0.0")
    R("taxx", "所得稅", "US$M", ["=h_tax_24", "=h_tax_25", "=h_tax_26"], "=tax*[ptix]", "#,##0.0")
    R("nix", "稅後淨利（GAAP）", "US$M", ["=h_ni_24", "=h_ni_25", "=h_ni_26"], "=[ptix]-[taxx]", "#,##0.0", bold=True)
    R("pxb", "買回價（現價以 ke 推算）", "US$", None, "=px*(1+ke)^[tt]", "#,##0.00")
    R("shend", "稀釋股數（期末水準）", "百萬股", [None, None, "=sh_q4"], "=[shend-1]*(1+dil)-bb/[pxb]", "#,##0.0")
    R("shavg", "稀釋加權股數", "百萬股", ["=h_shdil_24", "=h_shdil_25", "=h_shdil_26"], "=([shend-1]+[shend])/2", "#,##0.0")
    R("epsx", "GAAP 稀釋 EPS", "US$", ["=h_eps_24", "=h_eps_25", "=h_eps_26"], "=[nix]/[shavg]", "0.00")
    R("ngni", "Non-GAAP 淨利（(Non-GAAP 營業利益＋其他收入) × (1 − 稅率)）", "US$M", ["=h_ngni_24", "=h_ngni_25", "=h_ngni_26"], "=([ngebit]+[othx])*(1-tax)", "#,##0.0")
    R("ngeps", "Non-GAAP 稀釋 EPS", "US$", ["=h_ngeps_24", "=h_ngeps_25", "=h_ngeps_26"], "=[ngni]/[shavg]", "0.00", bold=True)
    HD("四、現金流（公司 FCF 定義：營業現金流 − 資本支出；SBC 不扣）")
    R("dax", "折舊與攤銷", "US$M", [None, "=h_da_25", "=h_da_26"], "=dep_pct*[rev]+[amortx]", "#,##0.0")
    R("cxx", "資本支出", "US$M", [None, "=h_cx_25", "=h_cx_26"], "=cx_pct*[rev]", "#,##0.0")
    R("nwc", "營運資金淨流入（含遞延收入）", "US$M", None, "=nwc_r*([rev]-[rev-1])", "#,##0.0")
    R("cfo", "營業活動現金流（淨利＋SBC＋折舊攤銷＋營運資金淨流入）", "US$M", ["=h_ocf_24", "=h_ocf_25", "=h_ocf_26"], "=[nix]+[sbcx]+[dax]+[nwc]", "#,##0.0")
    R("fcf", "自由現金流（扣股利前；本公司無股利）", "US$M", ["=h_fcf_24", "=h_fcf_25", "=h_fcf_26"], "=[cfo]-[cxx]", "#,##0.0", bold=True)
    R("fcfm", "自由現金流率", "%", ["=[fcf]/[rev]"] * 3, "=[fcf]/[rev]", "0.0%")
    R("cash", "現金與投資（年底；扣買回）", "US$M", [None, "=h_cashinv_25", "=h_cashinv_26"], "=[cash-1]+[fcf]-bb", "#,##0.0")
    HD("五、FCFF DCF（標準規格：NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；各年現金流期中折現，永續價值以最後預測年度年底折現）")
    R("nopat", "NOPAT（GAAP EBIT × (1 − DCF 現金稅率)；股票薪酬不加回）", "US$M", None, "=[ebitg]*(1-tax_dcf)", "#,##0.0")
    R("ytd", "評價日前已實現 FCFF（FY2027＝Q1 q1_fcff；其餘 0）", "US$M", None, "=IF(AND([tt]=1,val_date>=DATE(2026,10,31)),q1_fcff,0)", "#,##0.0")
    R("fcff", "FCFF（無槓桿自由現金流；FY2027 扣評價日前已實現段）", "US$M", None, "=[nopat]+[dax]-[cxx]+[nwc]-[ytd]", "#,##0.0", bold=True)
    R("dfm", "期中折現因子（FY2027 折 stub0/2 年，其後 stub0＋年數−1.5）", "x", None, "=IF([tt]=1,1/(1+wacc)^(stub0/2),1/(1+wacc)^(stub0+[tt]-1.5))", "0.0000")
    R("pv", "FCFF 現值", "US$M", None, "=[fcff]*[dfm]", "#,##0.0")
    R("fcffs", "FCFF（股票薪酬加回；只作對照；FY2027 扣 Q1 股票薪酬）", "US$M", None, "=[fcff]+[sbcx]-IF(AND([tt]=1,val_date>=DATE(2026,10,31)),q1_sbccf,0)", "#,##0.0")
    R("pvs", "FCFF 現值（股票薪酬加回；只作對照）", "US$M", None, "=[fcffs]*[dfm]", "#,##0.0")
    # 展開列
    rows = {}; r = 4
    for s in spec:
        if s.get("hdr"): r += 1; s["row"] = r; r += 1; continue
        s["row"] = r; rows[s["key"]] = r; r += 1
    scal_start = r + 1
    # 標量（DCF 彙總）放在欄 C
    sc_rows = {}
    scal = [
        ("ebitn", "終端年 EBIT（FY2032 Non-GAAP 營業利益 − 股票薪酬；排除收購無形資產攤銷與整合費用）", "US$M", "=K{ngebit}-K{sbcx}"),
        ("nopat33", "終端年 NOPAT（FY2033＝終端年 EBIT × (1＋g) × (1 − 稅率)）", "US$M", "=C{ebitn}*(1+g)*(1-tax_dcf)"),
        ("ronic", "RONIC（預設＝WACC）", "%", "=wacc+ronic_x"),
        ("tv", "永續價值（FY2032 年底）", "US$M", "=IF(tv_alt=1,K{fcff}*(1+g)/(wacc-g),C{nopat33}*(1-g/C{ronic})/(wacc-g))"),
        ("pvtv", "永續價值現值（FY2032 年底價值，折 tv_n＝stub0＋5 年；v0.3 為 6.0）", "US$M", "=C{tv}/(1+wacc)^tv_n"),
        ("pvx", "明確期 FCFF 現值合計（FY2027–FY2032）", "US$M", "=SUM(F{pv}:K{pv})"),
        ("ev", "企業價值 EV", "US$M", "=C{pvx}+C{pvtv}"),
        ("ncash", "淨現金（現金與投資 − 可轉債本金 − 或有對價 − 訴訟準備＋capped call）", "US$M", "=cash_0-conv-earnout-litacc+capcall"),
        ("eqv", "股權價值", "US$M", "=C{ev}+C{ncash}"),
        ("shv", "評價日股數（流通股＋RSU＋PSU×計入比例）", "百萬股", "=sh_out+rsu+psu*psu_in"),
        ("vps", "每股價值（評價日 2026-10-31）", "US$", "=C{eqv}/C{shv}"),
        ("roll", "推到目標時點的倍數（ke，自評價日起）", "x", "=(1+ke)^((tp_date-val_date)/365)"),
        ("tpdcf", "DCF 目標價（目標時點；負值取 0）", "US$", "=MAX(0,C{vps}*C{roll})"),
        ("ebitns", "終端年 EBIT（股票薪酬加回；對照）", "US$M", "=C{ebitn}+K{sbcx}"),
        ("nopat33s", "終端年 NOPAT（股票薪酬加回；對照）", "US$M", "=C{ebitns}*(1+g)*(1-tax_dcf)"),
        ("tvs", "永續價值（股票薪酬加回；對照）", "US$M", "=IF(tv_alt=1,K{fcffs}*(1+g)/(wacc-g),C{nopat33s}*(1-g/C{ronic})/(wacc-g))"),
        ("evsb", "企業價值 EV（股票薪酬加回；對照）", "US$M", "=SUM(F{pvs}:K{pvs})+C{tvs}/(1+wacc)^tv_n"),
        ("vpss", "每股價值（股票薪酬加回；評價日；對照）", "US$", "=(C{evsb}+C{ncash})/C{shv}"),
        ("tpdcfs", "DCF（股票薪酬加回）目標價（目標時點；對照，不進加權目標價）", "US$", "=MAX(0,C{vpss}*C{roll})"),
        ("tvsh", "永續價值占 EV", "%", '=IF(C{ev}>0,C{pvtv}/C{ev},"N/M")'),
        ("ttmt", "目標時點 TTM 營收（FY2027 ＋ 目標日距 FY2027 年底的比例 × FY2028 增量）", "US$M", "=F{rev}+MIN(1,MAX(0,(tp_date-DATE(2027,7,31))/365))*(G{rev}-F{rev})"),
        ("tpcmp", "Comparable 目標價（同業中位 P/S × 歷史相對倍數 × 目標時點 TTM 營收 ÷ 流通股數）", "US$", "=ps_med*rel_adj*C{ttmt}/sh_out"),
        ("tps", "情境目標價（DCF 與 Comparable 依權重）", "US$", "=w_dcf*C{tpdcf}+(1-w_dcf)*C{tpcmp}"),
        ("gate", "收支關卡：FY2027–FY2031 自由現金流（扣股利）合計", "US$M", "=SUM(F{fcf}:J{fcf})"),
    ]
    r = scal_start; ws.cell(r - 1, 1, "六、DCF 彙總與目標價").font = BOLD
    for k, lab, u, f in scal:
        sc_rows[k] = r; r += 1
    allrows = dict(rows); allrows.update({k: v for k, v in sc_rows.items()})
    pat = re.compile(r"\[([a-z0-9_A-Z]+?)(-1)?\]")
    LK = rows
    def conv(t, col, prevcol):
        def sub(m):
            k, prev = m.group(1), m.group(2)
            return f"{prevcol if prev else col}{LK[k]}"
        t = re.sub(r"\$E\[([A-Za-z0-9_]+)\]", lambda m: f"$E${LK[m.group(1)]}", t)
        return pat.sub(sub, t)
    ws["A3"] = "項目"; ws["B3"] = "單位"
    for y in YEARS: ws[f"{COLS[y]}3"] = f"FY{y}{'A' if y <= 2026 else 'E'}"
    ws["L3"] = "說明"
    for c in "ABCDEFGHIJKL": ws[f"{c}3"].font = BOLD
    for s in spec:
        if s.get("hdr"):
            ws.cell(s["row"], 1, s["label"]).font = BOLD; continue
        r = s["row"]; ws.cell(r, 1, s["label"]); ws.cell(r, 2, s["unit"])
        if s["bold"]: ws.cell(r, 1).font = BOLD
        for i, y in enumerate(YEARS):
            col = COLS[y]; prevcol = CL(2 + i)
            if s["key"] == "yr": v = y
            elif y <= 2026:
                h = s["h"]; v = h[i] if h else None
                if isinstance(v, str): v = conv(v, col, prevcol)
            else:
                v = s["f"]; v = conv(v, col, prevcol) if v else None
            if v is None: continue
            c = ws[f"{col}{r}"]; c.value = v; c.number_format = s["fmt"]
        if s["note"]: ws.cell(r, 12, s["note"])
    # 標量
    for k, lab, u, f in scal:
        r = sc_rows[k]; ws.cell(r, 1, lab); ws.cell(r, 2, u)
        ff = f.format(**{kk: vv for kk, vv in allrows.items()})
        c = ws.cell(r, 3, ff); c.number_format = "#,##0.00" if u in ("US$", "x") else ("0.0%" if u == "%" else "#,##0.0")
    ws.column_dimensions["A"].width = 78; ws.column_dimensions["B"].width = 9; ws.column_dimensions["L"].width = 70
    for y in YEARS: ws.column_dimensions[COLS[y]].width = 11
    # 標準損益表（GAAP；HTML 與規格 D 節用）
    r = max(sc_rows.values()) + 2
    ws.cell(r, 1, "標準損益表（GAAP；US$M，EPS 為 US$）——由上方各列引用").font = BOLD; r += 1
    std = {}
    LK = dict(rows)
    ws.cell(r, 1, "標準損益表年度"); std["hdr"] = r
    for y in YEARS: ws[f"{COLS[y]}{r}"] = f"FY{y}{'A' if y <= 2026 else 'E'}"
    r += 1
    def srow(key, label, f_hist, f_fut=None, fmt="#,##0.0", unit="US$M"):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit); std[key] = r
        for i, y in enumerate(YEARS):
            if y == 2024 or True:
                col = COLS[y]; prevcol = CL(2 + i)
                t = f_hist if (y <= 2026 or f_fut is None) else f_fut
                if t is None: continue
                ws[f"{col}{r}"] = conv(t, col, prevcol) if "[" in t else t
                ws[f"{col}{r}"].number_format = fmt
        LK[key] = r
        r += 1
    srow("rev", "營收", "=[rev]")
    srow("yoy", "營收年增率", "=[rev]/[rev-1]-1", fmt="0.0%", unit="%")
    ws[f"C{std['yoy']}"] = "=C%d/h_rev_23-1" % std["rev"]
    ws[f"C{std['yoy']}"].number_format = "0.0%"
    srow("cogs", "營業成本", None)
    srow("gp", "毛利", None)
    srow("gm", "毛利率", "=[gp]/[rev]", fmt="0.0%", unit="%")
    srow("opex", "營業費用", None)
    srow("oi", "營業利益", "=[ebitg]")
    srow("om", "營業利益率", "=[oi]/[rev]", fmt="0.0%", unit="%")
    srow("oth", "其他收入（淨額）", "=[othx]")
    srow("pti", "稅前利益", "=[ptix]")
    srow("tax", "所得稅", "=[taxx]")
    srow("ni", "稅後淨利", "=[nix]")
    srow("nm", "淨利率", "=[ni]/[rev]", fmt="0.0%", unit="%")
    srow("eps", "EPS（完全稀釋，GAAP）", "=[epsx]", fmt="0.00", unit="US$")
    ws.cell(r, 1, "比率區").font = BOLD; std["ratio"] = r; r += 1
    ws.cell(r, 1, "營收年增率（比率區）"); ws.cell(r, 2, "%"); std["r_yoy"] = r
    ws.cell(r + 1, 1, "毛利率（比率區）"); ws.cell(r + 1, 2, "%"); std["r_gm"] = r + 1
    ws.cell(r + 2, 1, "營業利益率（比率區）"); ws.cell(r + 2, 2, "%"); std["r_om"] = r + 2
    ws.cell(r + 3, 1, "淨利率（比率區）"); ws.cell(r + 3, 2, "%"); std["r_nm"] = r + 3
    ws.cell(r + 4, 1, "淨利年增率"); ws.cell(r + 4, 2, "%"); std["r_niy"] = r + 4
    for i, y in enumerate(YEARS):
        col = COLS[y]; prevcol = CL(2 + i)
        ws[f"{col}{r}"] = f"={col}{std['yoy']}"; ws[f"{col}{r+1}"] = f"={col}{std['gm']}"; ws[f"{col}{r+2}"] = f"={col}{std['om']}"; ws[f"{col}{r+3}"] = f"={col}{std['nm']}"
        if i > 0: ws[f"{col}{r+4}"] = f'=IF({prevcol}{std["ni"]}>0,{col}{std["ni"]}/{prevcol}{std["ni"]}-1,"N/M")'
        for k in range(5): ws[f"{col}{r+k}"].number_format = "0.0%"
    r += 6
    ws.cell(r, 1, "標準損益表說明：GAAP 口徑（財報法定口徑，便於對 10-K）；公司與市場主要使用 non-GAAP（上方「三、損益鏈」與 Non-GAAP EPS 列）。預測期營業成本＝FY2026 營業成本占總成本比 ×（營收 − GAAP EBIT），營業費用為其餘（Assumed 切分，不影響營業利益）。").alignment = Alignment(wrap_text=False)
    std["note"] = r
    # 營業成本／費用預測切分（覆寫 cogs、opex）
    for i, y in enumerate(YEARS):
        col = COLS[y]
        if y <= 2026:
            ws[f"{col}{std['cogs']}"] = f"=h_cogs_{str(y)[2:]}"; ws[f"{col}{std['opex']}"] = f"=h_opex_{str(y)[2:]}"
        else:
            ws[f"{col}{std['cogs']}"] = f"=cogs_sh*({col}{rows['rev']}-{col}{rows['ebitg']})"; ws[f"{col}{std['opex']}"] = f"=({col}{rows['rev']}-{col}{rows['ebitg']})-{col}{std['cogs']}"
        ws[f"{col}{std['gp']}"] = f"={col}{std['rev']}-{col}{std['cogs']}"
        for k in ("cogs", "opex", "gp"): ws[f"{col}{std[k]}"].number_format = "#,##0.0"
    ws.cell(r + 1, 1, "檢查：標準損益表 營業利益 − (毛利 − 營業費用)")
    for i, y in enumerate(YEARS):
        col = COLS[y]; ws[f"{col}{r+1}"] = f"={col}{std['oi']}-({col}{std['gp']}-{col}{std['opex']})"; ws[f"{col}{r+1}"].number_format = "0.0"
    std["chk"] = r + 1
    # cogs 於損益鏈引用（infsh）：[cogs] 指標準損益表營業成本列
    for y in YEARS:
        if y >= 2027:
            col = COLS[y]
            ws[f"{col}{rows['infsh']}"] = f"={col}{rows['dinf']}/{col}{std['cogs']}"
            ws[f"{col}{rows['infsh2']}"] = f"={col}{rows['dinf']}*TK!$C$12/TK!$C$11/{col}{std['cogs']}"
    # 檢查：FY2026 公式一致、恆等式
    ws.cell(std["chk"] + 1, 1, "檢查：營收 ＝ 各項乘積（FY2026 受保護單位 × 每單位營收 ÷ 1000 − 公司揭露 NGS ARR）")
    ws[f"E{std['chk']+1}"] = f"=E{rows['chk4']}"
    allrows.update({"std_" + k: v for k, v in std.items()})
    rows.update({k: v for k, v in sc_rows.items()}); rows.update({"std_" + k: v for k, v in std.items()})
    return rows


# ====================================================================== 估值頁
def tier_f(u):
    return f'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'

def valuation(wb, S, RW):
    ws = S["Val"]; R = RW["PL"]
    ws["A1"] = "Val — 估值：DCF（FCFF）與同業 P/S（Comparable）加權；三情境各算一次再依權重加權"
    rows = {}
    def put(key, label, b=None, c=None, d=None, fmt="#,##0.00", note="", bold=False):
        r = put.r; rows[key] = r; put.r += 1
        ws.cell(r, 1, label).font = BOLD if bold else Font()
        for col, v in zip((2, 3, 4), (b, c, d)):
            if v is not None:
                cc = ws.cell(r, col, v); cc.number_format = fmt
        if note: ws.cell(r, 5, note)
        return r
    put.r = 3
    ws.cell(2, 1, "項目").font = BOLD; ws.cell(2, 2, "值／情境 A").font = BOLD; ws.cell(2, 3, "情境 B").font = BOLD; ws.cell(2, 4, "情境 C").font = BOLD
    # 先放折現率
    put("sec1", "折現率（WACC，CAPM）", bold=True)
    put("rf", "無風險利率", "=rf", fmt="0.00%")
    put("beta", "β（Blume 調整後中位數）", "=beta", fmt="0.000")
    put("erp", "股權風險溢酬", "=erp", fmt="0.00%")
    put("ke", "股權成本 ke＝rf＋β×ERP", "=B{rf}+B{beta}*B{erp}", fmt="0.00%")
    put("kdat", "稅後債務成本", "=kd*(1-tax)", fmt="0.00%")
    put("ew", "股權市值（現價 × 評價日股數）", "=px*(sh_out+rsu)", fmt="#,##0")
    put("dw", "債務（可轉債本金）", "=conv", fmt="#,##0")
    put("wacc", "WACC（含 Sens 加減）", "=B{ew}/(B{ew}+B{dw})*B{ke}+B{dw}/(B{ew}+B{dw})*B{kdat}+wacc_adj", fmt="0.00%", bold=True)
    put("gg", "永續成長率 g", "=g", fmt="0.00%")
    put("ronic", "RONIC（預設＝WACC）", "=B{wacc}+ronic_x", fmt="0.00%")
    # 修正公式佔位
    for k in ("ke", "ew", "dw", "wacc"):
        pass
    def fx(s): return s
    # 目標價摘要
    put("sec2", "目標價與評等（目標時點＝現價日起 12 個月）", bold=True)
    put("px", "現價（%s 收盤）" % PXD, "=px", fmt="#,##0.00")
    put("tp", "加權目標價（DCF 與 Comparable 加權）", "=w_dcf*B{tpdcf}+(1-w_dcf)*B{tpcmp}", bold=True)
    put("tpdcf", "DCF 目標價（三情境加權）", "=tp_wA*PL_A!C%d+tp_wB*PL!C%d+tp_wC*PL_C!C%d" % ((R["tpdcf"],) * 3))
    put("tpcmp", "Comparable 目標價（同業 P/S 法，三情境加權）", "=tp_wA*PL_A!C%d+tp_wB*PL!C%d+tp_wC*PL_C!C%d" % ((R["tpcmp"],) * 3))
    put("cons", "市場共識目標價（賣方 54 家平均，2026-11-20）", "=cons_tp", note="顯示用，只作對照，不進模型")
    put("up", "加權目標價上檔空間", "=B{tp}/B{px}-1", fmt="+0.0%;-0.0%")
    put("upd", "DCF 目標價上檔空間", "=B{tpdcf}/B{px}-1", fmt="+0.0%;-0.0%")
    put("upc", "Comparable 目標價上檔空間", "=B{tpcmp}/B{px}-1", fmt="+0.0%;-0.0%")
    put("tier", "級距（> +50%、> +25%、≥ −25%、≥ −50%）", '=' + tier_f("B{up}").replace("B{up}", "B{up}"))
    put("vrate", "估值評等（只看上檔空間）", '=' + tier_f("B{up}"), bold=True)
    put("gate", "入不敷出判定用（收支關卡：FY2027–FY2031 自由現金流扣股利合計，情境 B）", "=PL!C%d" % R["gate"], fmt="#,##0")
    put("gatev", "收支關卡 A／B／C（FY2027–FY2031 自由現金流扣股利合計，US$M）", "=PL_A!C%d" % R["gate"], "=PL!C%d" % R["gate"], "=PL_C!C%d" % R["gate"], fmt="#,##0")
    put("gtxt", "入不敷出判定", '=IF(B{gate}<0,"不通過","通過")')
    put("rec", "投資建議", '=IF(AND(B{gate}<0,OR(B{vrate}="強力買進",B{vrate}="買進")),"收支不足",B{vrate})', bold=True)
    put("scn", "情境目標價 A／B／C", "=PL_A!C%d" % R["tps"], "=PL!C%d" % R["tps"], "=PL_C!C%d" % R["tps"])
    put("scndcf", "情境 DCF 目標價 A／B／C", "=PL_A!C%d" % R["tpdcf"], "=PL!C%d" % R["tpdcf"], "=PL_C!C%d" % R["tpdcf"])
    put("scncmp", "情境 Comparable 目標價 A／B／C", "=PL_A!C%d" % R["tpcmp"], "=PL!C%d" % R["tpcmp"], "=PL_C!C%d" % R["tpcmp"])
    put("tpsb", "DCF（股票薪酬加回）目標價（三情境加權；只作對照，不進加權目標價）", "=tp_wA*PL_A!C%d+tp_wB*PL!C%d+tp_wC*PL_C!C%d" % ((R["tpdcfs"],) * 3), note="股票薪酬當非現金費用加回，股數未計未來發行，數字偏高")
    put("scnsb", "情境 DCF（股票薪酬加回）目標價 A／B／C", "=PL_A!C%d" % R["tpdcfs"], "=PL!C%d" % R["tpdcfs"], "=PL_C!C%d" % R["tpdcfs"])
    put("vpsb", "情境 DCF（股票薪酬加回）每股價值 A／B／C（評價日）", "=PL_A!C%d" % R["vpss"], "=PL!C%d" % R["vpss"], "=PL_C!C%d" % R["vpss"])
    put("scnw", "情境權重 A／B／C", "=tp_wA", "=tp_wB", "=tp_wC", fmt="0%")
    put("sec3", "DCF 彙總（情境 A／B／C；US$M）", bold=True)
    for k, lab, u in [("pvx", "明確期 FCFF 現值", "#,##0"), ("pvtv", "永續價值現值", "#,##0"), ("ev", "企業價值 EV", "#,##0"), ("ncash", "淨現金", "#,##0"), ("eqv", "股權價值", "#,##0"),
                      ("shv", "評價日股數（百萬）", "#,##0.0"), ("vps", "每股價值（評價日）", "#,##0.00"), ("tpdcf", "DCF 目標價", "#,##0.00"), ("tvsh", "永續價值占 EV", "0.0%")]:
        put("d_" + k, lab, "=PL_A!C%d" % R[k], "=PL!C%d" % R[k], "=PL_C!C%d" % R[k], fmt=u)
    put("sec4", "同業 P/S（Comparable 主腿；與歷史相對倍數同口徑）", bold=True)
    put("psf", "同業 P/S：Fortinet（價格日 " + PSJ["as_of"] + "）", "=ps_f", fmt="0.00")
    put("psw", "同業 P/S：CrowdStrike（價格日 " + PSJ["as_of"] + "）", "=ps_w", fmt="0.00")
    put("pso", "同業 P/S：Okta（價格日 " + PSJ["as_of"] + "）", "=ps_o", fmt="0.00")
    put("pss", "同業 P/S：SentinelOne（價格日 " + PSJ["as_of"] + "）", "=ps_s", fmt="0.00")
    put("psc", "同業 P/S：Check Point（價格日 " + PSJ["as_of"] + "）", "=ps_c", fmt="0.00")
    put("psmed", "同業中位 P/S（5 家；不做迴歸）", "=MEDIAN(B{psf}:B{psc})", fmt="0.00", bold=True)
    put("adj", "歷史相對倍數（geo_base；PS 與 PSG 兩讀數幾何平均）", "=rel_adj", fmt="0.00", note="共用庫 relmult_hist（RelHist 頁；Derived）；主腿用 P/S 是為與 PS／PSG 相對值同口徑，避免重複計入利潤率差")
    put("ttm", "目標時點 TTM 營收（A／B／C；US$M）", "=PL_A!C%d" % R["ttmt"], "=PL!C%d" % R["ttmt"], "=PL_C!C%d" % R["ttmt"], fmt="#,##0")
    put("cmp", "Comparable 目標價（A／B／C）", "=PL_A!C%d" % R["tpcmp"], "=PL!C%d" % R["tpcmp"], "=PL_C!C%d" % R["tpcmp"])
    put("sec4b", "對照：前瞻本益比 Comparable（不進加權目標價；盈餘型倍數與 PS 相對值口徑不同）", bold=True)
    put("pef", "同業前瞻本益比：Fortinet", "=pe_f", fmt="0.00")
    put("pez", "同業前瞻本益比：Zscaler", "=pe_z", fmt="0.00")
    put("pec", "同業前瞻本益比：Check Point", "=pe_c", fmt="0.00")
    put("pen", "同業前瞻本益比：Cloudflare", "=pe_n", fmt="0.00")
    put("pemed", "同業前瞻本益比中位數（4 家；不做迴歸）", "=MEDIAN(B{pef}:B{pen})", fmt="0.00", bold=True)
    put("eps28", "FY2028 Non-GAAP EPS（A／B／C）", "=PL_A!G%d" % R["ngeps"], "=PL!G%d" % R["ngeps"], "=PL_C!G%d" % R["ngeps"])
    put("pxpe", "PANW 資料商前瞻本益比 ÷ 同業中位數（展示；本公司現行相對值）", "=pe_p/B{pemed}", fmt="0.00", note="分子為 StockAnalysis 2026-11-13 前瞻本益比（Interested-party，資料商口徑）；逾期 " + str(_nwd(D(2026,11,13), _d(PXD))) + " 個交易日，且 PANW 股價此後已變動，只作對照")
    put("pe1", "對照：前瞻本益比目標價，相對值 1.00（A／B／C）", "=B{pemed}*B{eps28}", "=B{pemed}*C{eps28}", "=B{pemed}*D{eps28}", note="不進加權目標價")
    put("pe2", "對照：前瞻本益比目標價，本公司現行相對值（A／B／C）", "=B{pemed}*B{pxpe}*B{eps28}", "=B{pemed}*B{pxpe}*C{eps28}", "=B{pemed}*B{pxpe}*D{eps28}", note="不進加權目標價")
    put("pemod", "PANW 現價 ÷ 模型 FY2027 Non-GAAP EPS（情境 B；NTM 近似）", "=px/PL!F%d" % R["ngeps"], fmt="0.00")
    put("sec5", "期間與評等邊界", bold=True)
    put("per_d", "折現期間（評價日 → 目標時點，年）", "=(tp_date-val_date)/365", fmt="0.00")
    put("per_h", "持有期間（現價日 → 目標時點，年）", "=(tp_date-px_date)/365", fmt="0.00")
    put("bdist", "加權上檔空間距最近評等邊界（百分點）", "=MIN(ABS(B{up}-0.5),ABS(B{up}-0.25),ABS(B{up}+0.25),ABS(B{up}+0.5))*100", fmt="0.0")
    put("bflag", "距邊界揭露（不到 5 個百分點才顯示）", '=IF(B{bdist}<5,"加權上檔空間距最近評等邊界只差 "&TEXT(B{bdist},"0.0")&" 個百分點","距最近評等邊界 "&TEXT(B{bdist},"0.0")&" 個百分點（未貼近）")')
    put("attr_d", "上檔空間歸因：DCF 貢獻（w × (DCF − 現價) ÷ 現價）", "=w_dcf*(B{tpdcf}-B{px})/B{px}", fmt="+0.0%;-0.0%")
    put("attr_c1", "上檔空間歸因：Comparable 同業中位倍數貢獻（(1 − w) × (Comparable ÷ 調整係數 − 現價) ÷ 現價）", "=(1-w_dcf)*(B{tpcmp}/rel_adj-B{px})/B{px}", fmt="+0.0%;-0.0%")
    put("attr_c2", "上檔空間歸因：歷史相對倍數調整貢獻（(1 − w) × (Comparable − Comparable ÷ 調整係數) ÷ 現價）", "=(1-w_dcf)*(B{tpcmp}-B{tpcmp}/rel_adj)/B{px}", fmt="+0.0%;-0.0%", note="三段相加＝加權上檔空間")
    # 解析 {key}
    for r in range(3, put.r):
        for col in (2, 3, 4):
            c = ws.cell(r, col)
            if isinstance(c.value, str) and "{" in c.value:
                c.value = re.sub(r"\{(\w+)\}", lambda m: str(rows[m.group(1)]), c.value)
        a = ws.cell(r, 1)
    for k in ("ke", "wacc"): bname(wb, k, f"Val!$B${rows[k]}")
    bname(wb, "pe_med", f"Val!$B${rows['pemed']}"); bname(wb, "ps_med", f"Val!$B${rows['psmed']}")
    bname(wb, "pe_rel_live", f"Val!$B${rows['pxpe']}")
    ws.column_dimensions["A"].width = 78; ws.column_dimensions["E"].width = 70
    for c in "BCD": ws.column_dimensions[c].width = 14
    return rows



# ====================================================================== RelHist
def relhist(wb, ws):
    g = RELG
    ws["A1"] = "RelHist — 歷史相對倍數（共用庫讀值）：本公司 ÷ 同業中位數的 PS 與 PSG 相對值；基準＝兩讀數幾何平均（Derived）"
    ws["A2"] = "來源：software_ai/data/relmult_hist/out/paloalto.json（" + RELJ["generated"] + "）；同業 " + "、".join(g["peers"]) + "；資料為共用庫自 StockAnalysis 季度比率頁取得。本頁數值為庫內讀值的逐點複製，改版時重讀 JSON。"
    ws["A3"] = RELJ["method"] + "。" + RELJ["align"] + "。" + RELJ["ttm_growth_method"]
    ws["A4"] = "套用（G6）：Comparable 主腿為同業 P/S × 本頁相對倍數 × 目標時點 TTM 營收 ÷ 流通股數（與同業 P/S 的市值同口徑），與 PS／PSG 相對值同口徑（相對值已內含利潤率差，不再套到盈餘型倍數）；前瞻本益比 Comparable 只作對照列。"
    for j, h in enumerate(["財季末（對齊日曆季末）", "實際財季末", "PANW 市銷率", "同業中位市銷率", "同業家數", "PS 相對值", "PSG 相對值"]):
        ws.cell(6, 1 + j, h).font = BOLD
    r0 = 7
    for i, (a, b) in enumerate(zip(g["ps_series"], g["psg_series"])):
        r = r0 + i
        ws.cell(r, 1, a["q"]); ws.cell(r, 2, a["actual"])
        for col, v in ((3, a["company"]), (4, a["peer_median"]), (5, a["n_peers"]), (6, a["rel"]), (7, b["rel"])):
            if v is not None:
                c = ws.cell(r, col, v); c.font = BLUE; c.number_format = "0.00"
    r = r0 + len(g["ps_series"]) + 1
    items = [("PS 讀數（歷史中位）", g["ps_reading"], "rel_ps"), ("PSG 讀數（歷史中位 × 目標日成長比）", g["psg_reading"], "rel_psg"),
             ("相對倍數基準 geo_base（兩讀數幾何平均）", g["geo_base"], "rel_med"), ("Sens 低（sens.low）", g["sens"]["low"], "rel_lo"), ("Sens 高（sens.high）", g["sens"]["high"], "rel_hi"),
             ("PS 單獨（ps_only）", g["sens"]["ps_only"], None), ("PSG 單獨（psg_only）", g["sens"]["psg_only"], None),
             ("PS 歷史最低／最高", g["sens"]["ps_low"], None), ("", g["sens"]["ps_high"], None), ("PSG 歷史最低／最高", g["sens"]["psg_low"], None), ("", g["sens"]["psg_high"], None),
             ("兩讀數差異（|PSG ÷ PS − 1|）", g["divergence"], None), ("差異是否超過 30%（1＝是）", 1 if g["divergence_gt_30pct"] else 0, "rel_div"),
             ("成長比（本公司 ÷ 同業中位；兩邊都是目標日往前四季）", g["growth_ratio"]["value"], "rel_gr"), ("本公司目標日往前四季營收年增", g["growth_ratio"]["company_g"], None), ("同業中位目標日往前四季營收年增", g["growth_ratio"]["peer_median_g"], None),
             ("有效點數 PS", g["valid_points"]["ps"], None), ("有效點數 PSG", g["valid_points"]["psg"], None)]
    for lab, v, nm in items:
        ws.cell(r, 1, lab); c = ws.cell(r, 2, v); c.font = BLUE; c.number_format = "0.00"
        if nm: bname(wb, nm, f"RelHist!$B${r}")
        r += 1
    ws.cell(r, 1, "base_source"); ws.cell(r, 2, g["base_source"]); r += 1
    ws.cell(r, 1, "本公司現行前瞻本益比相對值（資料商，Val 頁；對照，不進基準）"); c = ws.cell(r, 2, "=pe_rel_live"); c.number_format = "0.00"
    ws.column_dimensions["A"].width = 70
    for c in "BCDEFG": ws.column_dimensions[c].width = 18


# ====================================================================== RevDCF
def revdcf(wb, ws, R, V):
    ws["A1"] = "RevDCF — 反向 DCF：現價隱含什麼（情境 B；DCF 單法；封閉解，因 EV 對核心 Non-GAAP 營業利益率為線性）"
    ws["A2"] = "只解一個變數：核心 Non-GAAP 營業利益率起點（其後每年改善路徑不動，含終值）；其餘輸入不動。反解值是「DCF 目標價＝現價」的點，不是評等門檻（第 4 條）；加權目標價另含同業本益比，不在此解。"
    rows = {}
    def put(key, label, f, fmt="#,##0.00", note=""):
        r = put.r; rows[key] = r; put.r += 1
        ws.cell(r, 1, label); c = ws.cell(r, 2, f); c.number_format = fmt
        if note: ws.cell(r, 3, note)
    put.r = 4
    P = lambda k: f"PL!C{R[k]}"
    put("px", "現價", "=px")
    put("vv", "現價折回評價日的每股價值（以 ke 折現）", "=px/(1+ke)^((px_date-val_date)/365)")
    put("shv", "評價日股數（百萬）", "=" + P("shv"), "#,##0.0")
    put("evt", "現價隱含企業價值 EV（US$M）", "=B{vv}*B{shv}-" + P("ncash"), "#,##0")
    put("evb", "模型 EV（情境 B）", "=" + P("ev"), "#,##0")
    put("d1", "每 1 個百分點核心率對 EV 的影響（明確期）", "=0.01*(1-tax_dcf)*SUMPRODUCT((PL!F%d:K%d+PL!F%d:K%d),PL!F%d:K%d)" % (R["rev"], R["rev"], R["eros"], R["eros"], R["dfm"], R["dfm"]), "#,##0")
    put("d2", "每 1 個百分點核心率對 EV 的影響（終值）", "=IF(tv_alt=1,0,0.01*(PL!K%d+PL!K%d)*(1+g)*(1-tax_dcf)*(1-g/%s)/(wacc-g)/(1+wacc)^tv_n)" % (R["rev"], R["eros"], P("ronic")), "#,##0")
    put("m0", "模型核心 Non-GAAP 營業利益率", "=nm0", "0.0%")
    put("m1", "現價隱含核心 Non-GAAP 營業利益率起點（改善路徑不動）", "=B{m0}+(B{evt}-B{evb})/(B{d1}+B{d2})*0.01", "0.0%")
    put("pvx", "明確期 FCFF 現值（情境 B；US$M）", "=" + P("pvx"), "#,##0")
    put("tvn", "現價所需終值現值之外的終值（FY2032 年底，US$M）", "=(B{evt}-B{pvx})*(1+wacc)^tv_n", "#,##0")
    put("tvm", "模型終值（FY2032 年底，US$M）", "=" + P("tv"), "#,##0")
    put("qq", "所需終值 × (WACC − g) ÷ 終端年 NOPAT（＜1 才有 RONIC 解）", "=B{tvn}*(wacc-g)/" + P("nopat33"), "0.00")
    put("rq", "現價所需 RONIC（其餘不動；模型取 WACC）", '=IF(B{qq}<1,g/(1-B{qq}),"無解")', "0.0%")
    put("m1x", "隱含 Non-GAAP 營業利益率 − 模型", "=B{m1}-B{m0}", "+0.0%;-0.0%")
    put("evs", "現價隱含 EV ÷ FY2027E 營收（情境 B）", "=B{evt}/PL!F%d" % R["rev"], "0.0")
    put("evs2", "模型 EV ÷ FY2027E 營收", "=B{evb}/PL!F%d" % R["rev"], "0.0")
    put("tvsh", "模型永續價值占 EV", "=" + P("tvsh"), "0.0%")
    put("sbc", "對照：FY2032 SBC 占營收（模型）", "=PL!K%d/PL!K%d" % (R["sbcx"], R["rev"]), "0.0%")
    put("note", "解讀", '=IF(B{m1}>1,"無解：核心 Non-GAAP 營業利益率須達 "&TEXT(B{m1},"0%")&"，超過 100%（營收全部變成利益也不夠）。RONIC＝WACC 時永續成長不增加價值（終值＝NOPAT×(1＋g)÷WACC），"&IF(ISNUMBER(B{rq}),"須 RONIC 達 "&TEXT(B{rq},"0.0%")&"（模型 "&TEXT(wacc,"0.0%")&"）或明確期營收與利益遠高於模型。","任何 RONIC 都不夠，須明確期營收與利益遠高於模型。"),"現價隱含核心 Non-GAAP 營業利益率 "&TEXT(B{m1},"0.0%")&"，"&IF(B{m1}>B{m0},"高於","低於")&"模型的 "&TEXT(B{m0},"0.0%")&"（差 "&TEXT(ABS(B{m1x})*100,"0.0")&" 個百分點）。")')
    for r in range(4, put.r):
        c = ws.cell(r, 2)
        if isinstance(c.value, str) and "{" in c.value: c.value = re.sub(r"\{(\w+)\}", lambda m: str(rows[m.group(1)]), c.value)
    ws.column_dimensions["A"].width = 70; ws.column_dimensions["B"].width = 16
    return rows


# ====================================================================== Recon
def recon(wb, ws, R, V):
    ws["A1"] = "Recon — 對帳：模型（情境 B）與公司指引、市場共識、實績的口徑對照；方向字樣由公式依數值組字（第 31、57 條）"
    r = 3; RC = {}
    def head(t, cols):
        nonlocal r
        ws.cell(r, 1, t).font = BOLD; r += 1
        for j, h in enumerate(cols): ws.cell(r, 1 + j, h).font = BOLD
        r += 1
    def row(key, vals, fmts=None):
        nonlocal r
        RC[key] = r
        for j, v in enumerate(vals):
            if v is None: continue
            c = ws.cell(r, 1 + j, v)
            if fmts and j < len(fmts) and fmts[j]: c.number_format = fmts[j]
        r += 1
    def rng(m, lo, hi, unit_div=1, dec="0.0"):
        return (f'=IF({m}>{hi},"高於指引上緣 "&TEXT(({m}/{hi}-1)*100,"{dec}")&" 個百分點",IF({m}<{lo},"低於指引下緣 "&TEXT((1-{m}/{lo})*100,"{dec}")&" 個百分點","落在指引區間內"))')
    P = lambda k, col="F": f"PL!{col}{R[k]}"
    head("1. 合併層：FY2027 模型（情境 B）對公司指引與共識（指引只作對照，不進基準；X3）", ["項目", "模型（情境 B）", "指引低", "指引高", "共識", "判定（模型對指引）", "說明"])
    row("rev", ["FY2027 營收（US$M）", "=" + P("rev"), "=g_rev_lo", "=g_rev_hi", "=cons_rev27", rng("B{r}", "C{r}", "D{r}", dec="0.00"), "新指引 2026-11-18（舊指引見 1b）；共識 44 家 2026-11-20（財報後）；NGS ARR 已對齊指引，營收高於指引是因為模型用年平均 ARR 認列"], [None, N0, N0, N0, N0])
    row("arr", ["FY2027 年底 NGS ARR（US$B）", "=" + P("ARR"), "=g_arr_lo", "=g_arr_hi", None, rng("B{r}", "C{r}", "D{r}"), "指引含併購；Q1 實績 NGS ARR 已達 9.73（見 1c）；v0.6 起模型對齊指引，不是獨立推導"], [None, "0.000", "0.000", "0.000"])
    row("nm", ["FY2027 Non-GAAP 營業利益率", "=" + P("ngm"), "=g_nm", "=g_nm", None, '=IF(B{r}>D{r},"高於指引 "&TEXT((B{r}-D{r})*100,"0.0")&" 個百分點",IF(B{r}<C{r},"低於指引 "&TEXT((C{r}-B{r})*100,"0.0")&" 個百分點","與指引相同"))', "指引為單點 29.5%；模型基準為近四季實績起點加每年改善，扣 AI 增量成本"], [None, "0.0%", "0.0%", "0.0%"])
    row("eps", ["FY2027 Non-GAAP EPS（US$）", "=" + P("ngeps"), "=g_eps_lo", "=g_eps_hi", "=cons_eps27", rng("B{r}", "C{r}", "D{r}", dec="0.0"), "共識 44 家 2026-11-20；模型股數另依淨發行與買回推算"], [None, "0.00", "0.00", "0.00", "0.00"])
    row("sh", ["FY2027 稀釋加權股數（百萬）", "=" + P("shavg"), "=g_sh_lo", "=g_sh_hi", None, rng("B{r}", "C{r}", "D{r}"), "指引 844–847（新舊相同）"], [None, "#,##0.0", "#,##0", "#,##0"])
    row("fcf", ["FY2027 自由現金流率（模型：營業現金流 − 資本支出；指引為調整後口徑）", "=" + P("fcfm"), "=g_fcfm", "=g_fcfm", None, '=IF(B{r}>D{r},"高於",IF(B{r}<C{r},"低於","等於"))&"指引 "&TEXT(ABS(B{r}-D{r})*100,"0.0")&" 個百分點（口徑不同：指引加回總部購地與併購付款）"', "第 29、33 條：口徑不同，只作參照"], [None, "0.0%", "0.0%", "0.0%"])
    row("arr30", ["FY2030 年底 NGS ARR（US$B）對管理層目標", "=" + P("ARR", "I"), "=t_arr30", "=t_arr30", None, '=IF(B{r}<C{r},"低於目標 "&TEXT((1-B{r}/C{r})*100,"0.0")&"%","高於目標 "&TEXT((B{r}/C{r}-1)*100,"0.0")&"%")', "管理層目標 Interested-party；不校準"], [None, "0.00", "0.00", "0.00"])
    row("req", ["達到管理層目標所需的額外年增（FY2027–FY2030 四年；其餘不動，反解）", '=(C{ra}/B{ra})^(1/4)-1', None, None, None, '="需要 NGS ARR 每年比模型快 "&TEXT(B{r}*100,"0.0")&" 個百分點，才在 FY2030 達 "&TEXT(C{ra},"0")&" 十億美元"', "Derived"], [None, "0.0%"])
    ws.cell(RC["req"], 2).value = ws.cell(RC["req"], 2).value.replace("{ra}", str(RC["arr30"]))
    ws.cell(RC["req"], 6).value = ws.cell(RC["req"], 6).value.replace("{ra}", str(RC["arr30"]))
    row("fcf28", ["FY2028 自由現金流率對管理層目標（調整後口徑）", "=" + P("fcfm", "G"), "=t_fcf28", "=t_fcf28", None, '=IF(B{r}<C{r},"低於目標 "&TEXT((C{r}-B{r})*100,"0.0")&" 個百分點","高於目標 "&TEXT((B{r}-C{r})*100,"0.0")&" 個百分點")', "口徑不同，只作參照"], [None, "0.0%", "0.0%", "0.0%"])
    r += 1
    head("1b. 指引沿革：2026-09-01 舊指引與 2026-11-18 新指引並列（Interested-party，只作參照）", ["項目", "舊指引低", "舊指引高", "新指引低", "新指引高", "中點變動", "模型（情境 B）對新指引"])
    row("o_rev", ["FY2027 營收（US$M）", "=g0_rev_lo", "=g0_rev_hi", "=g_rev_lo", "=g_rev_hi", '="+"&TEXT(((D{r}+E{r})/2-(B{r}+C{r})/2),"#,##0")&"（"&TEXT(((D{r}+E{r})/2)/((B{r}+C{r})/2)-1,"+0.0%")&"）"', '="模型 "&TEXT(B%d,"#,##0")&"："&F%d' % (RC["rev"], RC["rev"])], [None, N0, N0, N0, N0])
    row("o_arr", ["FY2027 年底 NGS ARR（US$B）", "=g0_arr_lo", "=g0_arr_hi", "=g_arr_lo", "=g_arr_hi", '=TEXT(((D{r}+E{r})/2-(B{r}+C{r})/2),"+0.000")&"（"&TEXT(((D{r}+E{r})/2)/((B{r}+C{r})/2)-1,"+0.0%")&"）"', '="模型 "&TEXT(B%d,"0.00")&"："&F%d' % (RC["arr"], RC["arr"])], [None, "0.000", "0.000", "0.000", "0.000"])
    row("o_rpo", ["FY2027 年底 RPO（US$B）", "=g0_rpo_lo", "=g0_rpo_hi", "=g_rpo_lo", "=g_rpo_hi", '=TEXT(((D{r}+E{r})/2-(B{r}+C{r})/2),"+0.00")&"（"&TEXT(((D{r}+E{r})/2)/((B{r}+C{r})/2)-1,"+0.0%")&"）"', "模型不預測 RPO"], [None, "0.0", "0.0", "0.0", "0.0"])
    row("o_nm", ["FY2027 Non-GAAP 營業利益率", "=g_nm", "=g_nm", "=g_nm", "=g_nm", "不變", '="模型 "&TEXT(B%d,"0.0%%")&"："&F%d' % (RC["nm"], RC["nm"])], [None, "0.0%", "0.0%", "0.0%", "0.0%"])
    row("o_eps", ["FY2027 Non-GAAP 稀釋 EPS（US$）", "=g0_eps_lo", "=g0_eps_hi", "=g_eps_lo", "=g_eps_hi", '=TEXT(((D{r}+E{r})/2-(B{r}+C{r})/2),"+0.00")&"（"&TEXT(((D{r}+E{r})/2)/((B{r}+C{r})/2)-1,"+0.0%")&"）"', '="模型 "&TEXT(B%d,"0.00")&"："&F%d' % (RC["eps"], RC["eps"])], [None, "0.00", "0.00", "0.00", "0.00"])
    row("o_sh", ["FY2027 稀釋股數（百萬）", "=g_sh_lo", "=g_sh_hi", "=g_sh_lo", "=g_sh_hi", "不變", '="模型 "&TEXT(B%d,"0.0")&"："&F%d' % (RC["sh"], RC["sh"])], [None, "#,##0", "#,##0", "#,##0", "#,##0"])
    row("o_fcf", ["FY2027 調整後自由現金流率", "=g_fcfm", "=g_fcfm", "=g_fcfm", "=g_fcfm", "不變", "口徑不同，只作參照"], [None, "0.0%", "0.0%", "0.0%", "0.0%"])
    row("o_flow", ["營收指引上調扣除 Q1 營收超出舊 Q1 指引中點後的餘額（US$M；Derived）", None, None, None, None, '=((D%d+E%d)/2-(B%d+C%d)/2)-(h_q127_rev-(g1_rev_lo+g1_rev_hi)/2)' % ((RC["o_rev"],) * 4), '="全年上調 "&TEXT(((D%d+E%d)/2-(B%d+C%d)/2),"#,##0")&"，Q1 實績比舊 Q1 指引中點多 "&TEXT(h_q127_rev-(g1_rev_lo+g1_rev_hi)/2,"#,##0")&"，餘額 "&TEXT(F{r},"#,##0")&" 為管理層對 Q2–Q4 的上調（指引推導，不入模型）"' % ((RC["o_rev"],) * 4)], [None, None, None, None, None, N0])
    r += 1
    head("1b2. Q1 實績對 2026-09-01 的 Q1 指引（Interested-party 指引對 Verified 或公司自揭實績）", ["項目", "指引低", "指引高", "實績", "實績 ÷ 指引高 − 1", None, "說明"])
    row("q_rev", ["Q1 營收（US$M；Verified）", "=g1_rev_lo", "=g1_rev_hi", "=h_q127_rev", "=D{r}/C{r}-1", None, "實績高於指引上緣"], [None, N0, N0, N0, "+0.0%;-0.0%"])
    row("q_arr", ["Q1 年底 NGS ARR（US$B；Interested-party）", "=g1_arr_lo", "=g1_arr_hi", "=h_q127_arr", "=D{r}/C{r}-1", None, "含併購；有機未拆分"], [None, "0.00", "0.00", "0.00", "+0.0%;-0.0%"])
    row("q_eps", ["Q1 Non-GAAP 稀釋 EPS（US$；Interested-party）", "=g1_eps_lo", "=g1_eps_hi", "=h_q127_ngeps", "=D{r}/C{r}-1", None, "公司自訂 non-GAAP"], [None, "0.00", "0.00", "0.00", "+0.0%;-0.0%"])
    r += 1
    head("1c. FY2027 Q1 實績與模型 FY2027 的關係（量測）", ["項目", "Q1 實績", "TTM／上一期", "模型 FY2027（情境 B）", "參照區間", "判讀（公式組字）", "說明"])
    row("c_rev", ["營收（US$M）", "=h_q127_rev", "=h_ttm_rev", "=" + P("rev"), '="Q2 指引 "&TEXT(g_q2_rev_lo,"#,##0")&"–"&TEXT(g_q2_rev_hi,"#,##0")', '="Q1 占模型 FY2027 營收 "&TEXT(B{r}/D{r},"0.0%")&"（FY2026 Q1 占全年 "&TEXT(h_q126_rev/h_rev_26,"0.0%")&"）；模型隱含 Q2–Q4 平均每季 "&TEXT((D{r}-B{r})/3,"#,##0")&"，Q2 指引中點 "&TEXT((g_q2_rev_lo+g_q2_rev_hi)/2,"#,##0")', "Q1 含 CyberArk 全季，FY2026 Q1 不含，占比不可直接比較"], [None, N0, N0, N0])
    row("c_arr", ["年底 NGS ARR（US$B）", "=h_q127_arr", "=h_arr_26", "=" + P("ARR"), '="Q2 指引 "&TEXT(g_q2_arr_lo,"0.00")&"–"&TEXT(g_q2_arr_hi,"0.00")', '="Q1 單季淨新增 "&TEXT(B{r}-C{r},"0.00")&"（含併購）；模型 FY2027 年底值比 Q1 實績多 "&TEXT(D{r}-B{r},"0.00")&"，若 Q2 達指引上緣，隱含 Q3–Q4 合計淨新增 "&TEXT(D{r}-g_q2_arr_hi,"0.00")&"；模型 FY2027 年底值對齊公司指引（Q1 含併購，無法拆有機）"', "Q1 已實現的 ARR 是下限事實；其餘是外推"], [None, "0.00", "0.00", "0.00"])
    row("c_nm", ["Non-GAAP 營業利益率", "=h_q127_ngebit/h_q127_rev", "=h_ttm_ngebit/h_ttm_rev", "=" + P("ngm"), '="指引 "&TEXT(g_nm,"0.0%")', '="Q1 "&TEXT(B{r},"0.0%")&"（FY2026 Q1 "&TEXT(h_q126_ngebit/h_q126_rev,"0.0%")&"、FY2026 全年 "&TEXT(h_ngebit_26/h_rev_26,"0.0%")&"）：Q1 為季節性高點，TTM "&TEXT(C{r},"0.0%")&"，模型 "&TEXT(D{r},"0.0%")', "核心利益率以近四季為起點，不以單季調整"], [None, "0.0%", "0.0%", "0.0%"])
    _q4 = "%.1f%%" % (487 / 3410 * 100)
    row("c_sbc", ["SBC-related charges ÷ 營收", "=h_q127_sbc/h_q127_rev", "=h_ttm_sbc/h_ttm_rev", "=PL!F%d/PL!F%d" % (R["sbcx"], R["rev"]), "Sens 區間 12%–19%（In 頁「股票薪酬占營收」；v0.3 上緣由 17% 放寬）", '=IF(B{r}>0.19,"Q1 高於 Sens 區間上緣 19%",IF(B{r}>0.17,"Q1 高於原區間上緣 17%、在 v0.3 放寬後的區間（上緣 19%）內","Q1 在 Sens 區間內"))&"：Q1 "&TEXT(B{r},"0.0%")&"、上一季 FY2026 Q4 <<Q4>>、FY2026 全年 "&TEXT(h_sbc_26/h_rev_26,"0.0%")&"、TTM "&TEXT(C{r},"0.0%")&"，模型 FY2027 "&TEXT(D{r},"0.0%")&"；分不出是 CyberArk 併入後的階梯上移還是單季波動（FY2026 各季 12%–17%）"'.replace("<<Q4>>", _q4), "不改股票薪酬占營收基準：證據只有一季；已在 README 與回報列為重判觸發點（下一季 SBC 占營收仍高於 17%（原區間上緣）即重判）"], [None, "0.0%", "0.0%", "0.0%"])
    row("c_sh", ["稀釋股數（百萬；non-GAAP）", "=h_q127_ngsh", "=sh_q4", "=" + P("shavg"), '="指引 "&TEXT(g_sh_lo,"0")&"–"&TEXT(g_sh_hi,"0")', '="Q1 "&TEXT(B{r},"0")&" 對 FY2026 Q4 "&TEXT(C{r},"0")&"（+"&TEXT(B{r}-C{r},"0")&"）；模型 FY2027 加權 "&TEXT(D{r},"0.0")&"。年度滾動起點仍為 FY2026 年底，不改為 Q1（否則重複計入一季稀釋）"', "只影響 EPS 對照列，不影響目標價（每股價值用評價日股數）"], [None, "#,##0", "#,##0", "#,##0.0"])
    row("c_am", ["收購無形資產攤銷（US$M）", "=h_q127_amq", "=4*h_q127_amq", "=" + P("amortx"), "—", '="Q1 年化 "&TEXT(C{r},"#,##0")&"；模型 FY2027 "&TEXT(D{r},"#,##0")&"（已改以 Q1 年化為起點，受剩餘餘額限制）"', "輸入：收購無形資產年攤銷，新值 4×283（10-Q），舊值 4×282"], [None, N0, N0, N0])
    row("c_acq", ["併購相關費用（US$M）", "=h_q127_acq", "=4*h_q127_acq", "=" + P("acqx"), "In 頁 FY2027 併購費用區間 100–400", '="Q1 已 "&TEXT(B{r},"0")&"，模型全年 "&TEXT(D{r},"0")&"，隱含 Q2–Q4 平均每季 "&TEXT((D{r}-B{r})/3,"0")&"；擬收購 Applied Compute 的交易與整合費用未入模型"', "不改 FY2027 併購費用（Assumed；Q1 年化 220 在區間內）"], [None, N0, N0, N0])
    row("c_fcf", ["自由現金流（OCF − 資本支出；US$M）", "=h_q127_fcf", "=h_ttm_fcf", "=" + P("fcf"), '="調整後 FCF 率指引 "&TEXT(g_fcfm,"0.0%")', '="Q1 FCF 率 "&TEXT(B{r}/h_q127_rev,"0.0%")&"（季節性高點）、TTM "&TEXT(C{r}/h_ttm_rev,"0.0%")&"，模型 FY2027 "&TEXT(D{r}/<<REV>>,"0.0%")'.replace("<<REV>>", "PL!F%d" % R["rev"]), "FCF 率的口徑與指引不同（見第 1 節）"], [None, N0, N0, N0])
    row("c_nc", ["淨現金（現金與投資 − 可轉債本金；US$M；兩期同口徑，未扣或有對價與訴訟準備）", "=h_q127_cash+h_q127_sti+h_q127_lti-conv", "=h_cash_26+h_sti_26+h_lti_26-conv", "=B{r}-C{r}", "v0.4 評價日改 2026-10-31", '="2026-10-31 淨現金較 2026-07-31 多 "&TEXT(D{r},"#,##0")&"（每股約 "&TEXT(D{r}/(sh_out+rsu),"0.0")&" 美元，約占情境 B DCF 每股價值的 "&TEXT(D{r}/(sh_out+rsu)/<<VPS>>,"0%")&"）；v0.4 評價日改 2026-10-31，DCF 的 FY2027 扣 Q1 已實現 FCFF "&TEXT(q1_fcff,"#,##0")&"（模型口徑），不重複計入；Q1 併購現金 "&TEXT(h_q127_acqcash,"#,##0")&" 已反映在期末現金"', "評價日 v0.4 已前移"], [None, N0, N0, N0])
    ws.cell(RC["c_nc"], 6).value = ws.cell(RC["c_nc"], 6).value.replace("<<VPS>>", "PL!C%d" % R["vps"])
    r += 1
    head("2. 逐分部（單一應報導分部；官方營收線 Product、Subscription and support）", ["項目", "FY2026 模型欄", "公司揭露", "差額", None, "指引／共識", "說明"])
    row("p", ["Product", "=PL!E%d" % R["prod"], "=h_prod_26", "=B{r}-C{r}", None, "未找到（公司不給分部指引）", "歷史＝公司揭露"], [None, N0, N0, "0.0"])
    row("s", ["Subscription and support", "=PL!E%d" % R["ss"], "=h_ss_26", "=B{r}-C{r}", None, "未找到", ""], [None, N0, N0, "0.0"])
    row("t", ["合併營收", "=PL!E%d" % R["rev"], "=h_rev_26", "=B{r}-C{r}", None, "指引見第 1 節", ""], [None, N0, N0, "0.0"])
    row("q", ["最近四季合計 − FY2026 全年（Product／Subscription and support／合併營收）", "=Q!I4", "=Q!I5", "=Q!I6", None, "Q 頁", "四個值皆應為 0"], [None, "0.0", "0.0", "0.0"])
    r += 1
    head("3. 一次性項目與有機成長（FY2026；Derived）", ["項目", "值", None, None, None, "說明", "出處"])
    row("org", ["有機營收（扣除 Chronosphere＋CyberArk 併入後貢獻）US$M", "=h_rev_26-acq_rev", None, None, None, "", "10-K Note 8、8-K"], [None, N0])
    row("orgg", ["有機營收年增率", "=B{o}/h_rev_25-1".replace("{o}", str(RC["org"])), None, None, None, '="合併年增 "&TEXT(h_rev_26/h_rev_25-1,"0.0%")&"，有機年增 "&TEXT(B{r},"0.0%")&"，差 "&TEXT((h_rev_26/h_rev_25-1-B{r})*100,"0.0")&" 個百分點來自併購"', "Derived"], [None, "0.0%"])
    row("bridge", ["GAAP 營業利益調節（Non-GAAP 營業利益 − 股票薪酬 − 攤銷 − 併購費用 − 訴訟）－公司揭露", "=PL!E%d" % R["chk5"], None, None, None, "應為 0", "Non-GAAP 調節表"], [None, "0.0"])
    row("sbcm", ["FY2026 GAAP 營業利益率 vs Non-GAAP 營業利益率", "=h_ebit_26/h_rev_26", "=h_ngebit_26/h_rev_26", None, None, '="差 "&TEXT((C{r}-B{r})*100,"0.0")&" 個百分點，主要為股票薪酬 "&TEXT(h_sbc_26/h_rev_26,"0.0%")&" 與攤銷 "&TEXT(h_amort_26/h_rev_26,"0.0%")&"（占營收）"', ""], [None, "0.0%", "0.0%"])
    r += 1
    head("4. 同業可比性（同一估值日 2026-11-13，與現價日 " + PXD + " 相差 " + str(_nwd(D(2026,11,13), _d(PXD))) + " 個交易日，逾期、只作對照；皆 US GAAP；每組不足 8 家不做迴歸，X8）", ["同業", "前瞻本益比（x）", "EV／營收 TTM（x）", "成長率", "利益率", "會計口徑", "說明"])
    for tk, pe, evs in (("Fortinet（FTNT）", "pe_f", 11.32), ("Zscaler（ZS）", "pe_z", 8.88), ("Check Point（CHKP）", "pe_c", 4.67), ("Cloudflare（NET）", "pe_n", 39.95)):
        row("peer_" + tk[:3], [tk, "=" + pe, evs, "未取得", "未取得", "US GAAP；租賃為營業租賃", "StockAnalysis.com 統計頁 2026-11-13；成長率、利益率未取得同口徑，故不調整"], [None, "0.00", "0.00"])
    row("pemed", ["同業中位數", "=pe_med", "=MEDIAN(C%d:C%d)" % (r - 4, r - 1), None, None, "", "調整係數 1.00（未調整：缺成長與利益率）"], [None, "0.00", "0.00"])
    row("panw", ["PANW（資料商同日）", "=pe_p", 22.88, None, None, "US GAAP", '="PANW 前瞻本益比為同業中位數的 "&TEXT(B{r}/B{m},"0.00")&" 倍；同業中位落在口徑相近的 FTNT 與 ZS 之間"'.replace("{m}", str(RC["pemed"]))], [None, "0.00", "0.00"])
    row("pemod", ["PANW 現價 ÷ 模型 FY2027 Non-GAAP EPS（情境 B）", "=Val!B%d" % V["pemod"], None, None, None, "分母：模型情境 B、FY2027（8 月至 7 月）", "倍數分母標示（第 43 條）"], [None, "0.00"])
    r += 1
    head("5. Tokenomics 讀值（只讀快照，不自行估價）", ["項目", "值", None, None, None, "說明", "出處"])
    row("tkv", ["快照版本", TK["source"]["version"], None, None, None, "commit " + TK["source"]["commit"][:10], "software_ai/paloalto/data/tokenomics_snapshot_v22.6.json"])
    row("tk1", ["取用層級每成功任務推論成本（市場價，US$/次）", "=TK!C11", None, None, None, "", "TK 頁"], [None, "0.0000"])
    row("tk2", ["對照：全成本（模型商自做成本下限，US$/次）", "=TK!C12", None, None, None, "", "TK 頁；只作對照"], [None, "0.0000"])
    row("tk3", ["FY2032 推論成本增量 ÷ 營業成本（情境 B）", "=" + P("infsh", "K"), None, None, None, "", "PL 頁"], [None, "0.000%"])
    r += 1
    head("6. DCF 股票薪酬加回讀數（只作對照，不進加權目標價；G 節規格）", ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明", "出處"])
    row("sb1", ["DCF（股票薪酬費用化，標準）目標價", "=Val!B%d" % V["scndcf"], "=Val!C%d" % V["scndcf"], "=Val!D%d" % V["scndcf"], "=Val!B%d" % V["tpdcf"], "標準規格：股票薪酬費用化、RONIC＝WACC", "Val 頁"], [None, "0.00", "0.00", "0.00", "0.00"])
    row("sb2", ["DCF（股票薪酬加回）每股價值（評價日）", "=Val!B%d" % V["vpsb"], "=Val!C%d" % V["vpsb"], "=Val!D%d" % V["vpsb"], None, "FCFF 與終端 NOPAT 都加回 SBC-related charges", "PL 頁"], [None, "0.00", "0.00", "0.00"])
    row("sb3", ["DCF（股票薪酬加回）目標價", "=Val!B%d" % V["scnsb"], "=Val!C%d" % V["scnsb"], "=Val!D%d" % V["scnsb"], "=Val!B%d" % V["tpsb"], '="加回後 "&TEXT(E{r},"0")&" 美元，為標準 DCF 的 "&TEXT(E{r}/E{rm2},"0.0")&" 倍、現價的 "&TEXT(E{r}/px,"0%")&"；股數未計未來發行，只作對照"', "Val 頁"], [None, "0.00", "0.00", "0.00", "0.00"])
    r += 1
    head("7. 風險登錄（未建模的尾端風險；第 10、19 條）", ["風險", "是否建模", "理由", None, None, "觀察指標", None])
    for a, b, c_, d in [
        ("CyberArk 商譽稅務抵減（商譽 14.8 十億美元，大部分可抵稅）使現金稅率長期低於模型稅率", "Sens（DCF 現金稅率低案）", "金額與攤提年限未取得", "10-K 所得稅附註的遞延稅項與已付所得稅"),
        ("兩家經銷商合計占 FY2026 營收 30%", "Sens（經銷商流失案）", "單一經銷商占比未揭露", "10-K Item 1 經銷商集中度揭露"),
        ("記憶體與儲存成本上升壓縮硬體利潤（硬體約占營收一成）", "只在 nm0 低案", "管理層口述，無量化", "Product 毛利率（FY2026 75.1%；FY2027 Q1 已降至 65.4%，上年同期 79.5%，原因含硬體供應鏈成本與攤銷）"),
        ("併購整合（CyberArk、Chronosphere、Koi、Portkey、Embrace、Console）失敗或續做大型併購", "否", "無可觀察量化", "有機 NGS ARR 成長、併購費用與員工數"),
        ("可轉債（CyberArk 2030，換股價約 211.24）在價內，稀釋股數 4.735 百萬股（10-Q 每股盈餘附註）；10-Q：2026 年第四曆季可轉換（價格條件已達），全數轉換則以現金支付本金約 1,100", "以本金 1,097 視為債務，不計股數（現價未達轉換價 3 倍）", "DCF 規格第 3a 節", "轉換或贖回公告；10-Q 的票據公允價值（1,930）"),
        ("擬收購 Applied Compute：全股票 4,500（約 %.1f 百萬股，約占流通股 %.1f%%；以 " % (4500 / PXC["close"], 4500 / PXC["close"] / 821 * 100) + PXD + " 收盤估），預計 FY2027 第三季交割，含主管機關核准；標的營收與 ARR 未揭露", "否（未交割）", "可能不成；是否含於 FY2027 指引未找到", "交割公告、交割時股價與調整條款、併購後 NGS ARR 與營業利益率口徑變化"),
        ("AI 原生競爭或雲端／模型商內建基礎安全功能，價格侵蝕高於基準", "情境 C", "無直接量測", "NGS ARR 淨新增、模組加購、同業價格公告"),
    ]:
        row("risk", [a, b, c_, None, None, d, None])
    ws.column_dimensions["A"].width = 78
    for c in "BCDE": ws.column_dimensions[c].width = 18
    ws.column_dimensions["F"].width = 60; ws.column_dimensions["G"].width = 60
    # {r} 取代
    for rr in range(3, r):
        for cc in range(1, 8):
            cell = ws.cell(rr, cc)
            if isinstance(cell.value, str) and "{r}" in cell.value: cell.value = cell.value.replace("{r}", str(rr)).replace("{rm2}", str(rr - 2))
    return RC




# ====================================================================== 案例
def val(x, key=None):
    if x is None: return None
    if isinstance(x, (int, float)): return float(x)
    if isinstance(x, str) and x in ("=rel_med", "=rel_lo", "=rel_hi"):
        return {"=rel_med": RELG["geo_base"], "=rel_lo": RELG["sens"]["low"], "=rel_hi": RELG["sens"]["high"]}[x]
    if isinstance(x, str) and x.startswith("="):
        return float(eval(x[1:], {"MEDIAN": lambda *a: sorted(a)[len(a) // 2] if len(a) % 2 else sum(sorted(a)[len(a)//2-1:len(a)//2+1]) / 2}))
    return None

def make_cases():
    """回傳 [(label, key, setting, lo_ov or None, hi_ov or None)]。每個有低／高區間的鍵一案；加兩個群組案。"""
    out = []
    SKIP = {"cons_tp"}
    for it in IN:
        if it[0] == "sec": continue
        k, item, unit, lo, base, hi, *_ = it
        if k in SKIP: continue
        lov, hiv = val(lo, k), val(hi, k)
        bv = None
        try: bv = val(base, k)
        except Exception: bv = None
        if k in ("nm0", "sbc_pct", "amort_run", "ysd", "dep_pct", "cx_pct", "beta"):
            bv = {"nm0": 3669 / 12451, "sbc_pct": 1947 / 12451, "amort_run": 4 * 283, "ysd": None, "dep_pct": (855 - 638) / 11480, "cx_pct": (440 - 91) / 11480, "beta": (0.67 * 0.97 + 0.33 + 0.67 * 0.93 + 0.33) / 2}[k]
        has_lo = lo is not None and lov != bv
        has_hi = hi is not None and hiv != bv
        if not (has_lo or has_hi): continue
        setting = f"{k} 取 {'低' if has_lo else ''}{'、' if has_lo and has_hi else ''}{'高' if has_hi else ''}值"
        if k in ("g_px", "P_tier", "ovh", "g_tok"): setting += "（高案為上界：只動成本一邊，未連動價格與路由）"
        out.append((item, k, setting, {k: lov} if has_lo else None, {k: hiv} if has_hi else None))
    b = {k: [it for it in IN if it[0] == k][0][4] for k in ("n32_B", "m32_B", "e32_B", "k32_B")}
    cs = {}
    for k in ("n32", "m32", "e32", "k32"):
        for L in "AC": cs[f"{k}_{L}"] = b[f"{k}_B"]
    out.append(("三情境 AI 參數同時取情境 B（情境分化歸零）", "scn_collapse", "n32、m32、e32、k32 的情境 A、C 都設成情境 B 的值", cs, None))
    out.append(("最樂觀疊加（費用率改善、折現率下調、終值替代法同時取）", "best_stack", "nm_up 0.01、sbc_dn 0.012、wacc_adj −0.01、tv_alt 1 同時取；只有高案，用來檢驗 DCF 偏低是否為單一輸入造成（G3 第 3 條）", None, {"nm_up": 0.01, "sbc_dn": 0.012, "wacc_adj": -0.01, "tv_alt": 1.0}))
    out.append(("終值以最後一年期中折現（前一版 v0.2.2 慣例；對照）", "tv_n", "tv_n 取 stub0＋4.5＝%.3f（基準 stub0＋5＝FY2032 年底）；只動永續價值的折現年數" % (STUB0 + 4.5), {"tv_n": round(STUB0 + 4.5, 6)}, None))
    out.append(("同業 P/S＝資料庫最近一季中位（對照；即 v0.2 的值）", "ps_db", "五家同業 P/S 都取歷史庫最近一季中位 " + str(PSG["db_last_quarter"]["median"]) + "（季末 " + PSG["db_last_quarter"]["q"] + "）", {k_: PSG["db_last_quarter"]["median"] for k_ in ("ps_f", "ps_w", "ps_o", "ps_s", "ps_c")}, None))
    out.append(("歷史相對倍數：PS 單獨（共用庫 ps_only）", "rel_ps_only", "rel_adj 取 PS 讀數", None, {"rel_adj": RELG["sens"]["ps_only"]}))
    out.append(("歷史相對倍數：成長比兩邊都用今日往前四季", "rel_today", "rel_adj 取 %.2f（成長比 %.2f；基準為目標日口徑 %.2f）" % (RELG["today"]["base"], RELG["today"]["value"], RELG["growth_ratio"]["value"]), {"rel_adj": RELG["today"]["base"]}, None))
    out.append(("歷史相對倍數：停在現況", "rel_now", "rel_adj 取現價日 PANW P/S ÷ 同業中位 %.2f" % RELG["rel_now"], None, {"rel_adj": RELG["rel_now"]}))
    out.append(("歷史相對倍數：PSG 單獨（共用庫 psg_only）", "rel_psg_only", "rel_adj 取 PSG 讀數", None, {"rel_adj": RELG["sens"]["psg_only"]}))
    out.append(("價格與成本聯動（路由到便宜模型）", "cost_link", "P_tier 取 1（最低層級）且 g_px 取低值；低案＝聯動降本，高案＝層級 3 且單價不降", {"P_tier": 1.0, "g_px": -0.5}, {"P_tier": 3.0, "g_px": 0.0}))
    return out


# ====================================================================== Sens
def sensitivity(wb, ws, V, sens, fp, rec_tp, build_id):
    ws["A1"] = "Sens — 敏感度：一次動一個輸入，整本重算（LibreOffice）後記錄目標價；本頁為建置快照（X6），不是活公式"
    ws["A2"] = "讀法：低案、高案＝In 頁敏感度低、敏感度高欄；加權目標價＝DCF 與 Comparable（P/S）依 w 加權。群組案「三情境 AI 參數同時取情境 B」說明情境分化的貢獻。每 MW 持有成本群組不適用：本模型不讀 Tokenomics 每 MW 持有成本。"
    ws["A3"] = "build_id"; ws["D3"] = build_id
    ws["A4"] = "模型狀態"
    ws["A5"] = "輸入指紋（敏感度重算時記錄；In 頁 D 至 F 欄數值合計）"; ws["D5"] = fp
    ws["A6"] = "輸入指紋（即時）"; ws["D6"] = f"=SUM(In!D4:F{INLAST})"
    ws["A7"] = "基準加權目標價（敏感度重算時記錄）"; ws["D7"] = rec_tp
    ws["A8"] = "基準加權目標價（即時）"; ws["D8"] = f"=Val!B{V['tp']}"
    ws["D4"] = '=IF(AND(ISNUMBER(D5),ISNUMBER(D7),ABS(D6-D5)<=0.000001*MAX(1,ABS(D5)),ABS(D8-D7)<0.005),"CURRENT","STALE")'
    ws["A9"] = "WACC 加減、永續成長率、β、股權風險溢酬、資本支出、終值替代法、股票薪酬占營收下降路徑、營運資金比都在下表各有一列；DCF 單法與 Comparable 單法並列。"
    hdr = 11
    for j, h in enumerate(["案例", "設定", "鍵", "低案加權目標價", "高案加權目標價", "低案 DCF 目標價", "高案 DCF 目標價", "低案 Comparable 目標價", "高案 Comparable 目標價"]): ws.cell(hdr, 1 + j, h).font = BOLD
    r = hdr + 1
    cases = make_cases()
    first = r
    for i, (label, key, setting, lo, hi) in enumerate(cases):
        ws.cell(r, 1, label); ws.cell(r, 2, setting); ws.cell(r, 3, key)
        if sens:
            res = sens["cases"][i]
            for j, side in enumerate(("low", "high")):
                v = res.get(side)
                if v:
                    for col, kk in ((4 + j, "tp"), (6 + j, "dcf"), (8 + j, "cmp")):
                        ws.cell(r, col, v[kk]).number_format = "#,##0.00"
        r += 1
    last = r - 1
    r += 1
    ws.cell(r, 1, "加權目標價相對基準（HTML 讀取）：案例目標價 ÷ 基準加權目標價 − 1").font = BOLD
    t0 = r; r += 1
    for j, h in enumerate(["案例", "低案相對基準", "高案相對基準"]): ws.cell(r, 1 + j, h).font = BOLD
    r += 1
    for i in range(len(cases)):
        src = first + i
        ws.cell(r, 1, f"=A{src}")
        ws.cell(r, 2, f'=IF(ISNUMBER(D{src}),D{src}/$D$7-1,"")').number_format = "+0.0%;-0.0%"
        ws.cell(r, 3, f'=IF(ISNUMBER(E{src}),E{src}/$D$7-1,"")').number_format = "+0.0%;-0.0%"
        r += 1
    ws.cell(r + 1, 1, "未涵蓋說明：he_all（IF_HoldEcon 四世代）不適用本模型；cons_tp 低高值只作對照，不進模型。")
    ws.column_dimensions["A"].width = 60; ws.column_dimensions["B"].width = 46
    for c in "DEFGHI": ws.column_dimensions[c].width = 16
    ws._t0 = t0


# ====================================================================== README
def readme(wb, ws, RW, V, build_id, sens):
    R = RW["PL"]; RA = RW["PL_A"]
    ws["A1"] = f"{build_id}｜Palo Alto Networks（PANW）個股模型 v{VER}｜命題（原型 P 按防護範圍計價）＋營收線 → 損益表｜FCFF DCF 與同業 P/S 各半"
    ws["A2"] = '="資料截止日 "&TEXT(data_date,"yyyy-mm-dd")&"；成品日 2026-12-29；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（共用資料檔收盤；與現價日相差超過 2 個交易日者標逾期：無風險利率 "&TEXT(rf_date,"yyyy-mm-dd")&"，相差 "&(NETWORKDAYS(rf_date,px_date)-1)&" 個交易日，"&IF(NETWORKDAYS(rf_date,px_date)-1>2,"逾期","未逾期")&"；同業 P/S "&TEXT(ps_date,"yyyy-mm-dd")&"，相差 "&(NETWORKDAYS(ps_date,px_date)-1)&" 個交易日，"&IF(NETWORKDAYS(ps_date,px_date)-1>2,"逾期","未逾期")&"；共識見各列日期）"'
    rows = {}
    def put(key, f):
        r = put.r; rows[key] = r; put.r += 1
        ws.cell(r, 1, f)
    put.r = 4
    v = lambda k, c="B": f"Val!{c}{V[k]}"
    tx = lambda ref, f: f'TEXT({ref},"{f}")'
    put("hero", '="估值評等"&' + v("vrate") + '&"；投資建議"&' + v("rec") + '&"。加權目標價 "&' + tx(v("tp"), "0") + '&" 美元對現價 "&' + tx(v("px"), "0.00") + '&" 美元（"&TEXT(px_date,"yyyy-mm-dd")&" 收盤）"&' + tx(v("up"), "+0%;-0%") + '&"；DCF "&' + tx(v("tpdcf"), "0") + '&"、Comparable（P/S）"&' + tx(v("tpcmp"), "0") + '&"、賣方共識 "&' + tx("cons_tp", "0") + '&"。條件：核心營業利益率每年小幅改善、股票薪酬占營收逐年下降（歷史規模經濟，Sens 有全期持平案）；"&IF(RevDCF!B{m1}>1,"反向 DCF 無解（所需營業利益率 "&TEXT(RevDCF!B{m1},"0%")&"，超過 100%）","現價隱含核心營業利益率 "&TEXT(RevDCF!B{m1},"0%")&"，模型 "&TEXT(nm0,"0%"))&"。"')
    put("rec", '="上檔空間 "&' + tx(v("up"), "+0%;-0%") + '&"：DCF 貢獻 "&' + tx(v("attr_d"), "+0%;-0%") + '&"、同業中位倍數 "&' + tx(v("attr_c1"), "+0%;-0%") + '&"、歷史相對倍數調整 "&' + tx(v("attr_c2"), "+0%;-0%") + '&"（三段相加）。"&IF(MIN(ABS(' + v("up") + '+0.5),ABS(' + v("up") + '+0.25))<0.05,"離評等界線不到 5 個百分點：上檔 "&' + tx(v("up"), "+0.0%;-0.0%") + '&"，界線是 −50%（強力放空與放空之間），加權目標價跨過 "&TEXT(px*0.5,"0.00")&" 美元評等就換一級，不應當成確定的結論。","")&"DCF（RONIC＝WACC）假設無持續競爭優勢，Comparable 以同業倍數隱含優勢延續，兩法假設相反。失效條件：費用率與同業估值。"')
    put("t1", '="命題：AI 讓資安的受保護範圍從人與端點擴大到代理（非人類身分），NGS ARR ＝ 受保護單位 × 每單位營收，使用者問的是 AI 帶來的營收增量，能否大於定價侵蝕與推論成本。"')
    put("t2", '="營收線：Product 與 Subscription and support（FY2026 10-K 固定揭露的兩條線；FY2027 第 1 季起公司改列三個應報導分部）；命題模組只驅動 Subscription and support 之下的 NGS ARR 相關營收。"')
    put("t3", '="未做先驗（工作單 G 節：先驗跳過）；單位數、每單位年價、模組數公司不揭露，只作比例尺（Assumed）。"')
    put("a1", '="問題一：AI 增量是否大於侵蝕與推論成本？答：情境 B 下 FY2032 AI 淨效果（增量 − 侵蝕 − 推論成本）為 "&TEXT(PL!K' + str(R["ainet"]) + ',"#,##0")&" 百萬美元（情境 A "&TEXT(PL_A!K' + str(R["ainet"]) + ',"#,##0")&"、情境 C "&TEXT(PL_C!K' + str(R["ainet"]) + ',"#,##0")&"）；推論成本增量只占營業成本的 "&TEXT(PL!K' + str(R["infsh"]) + ',"0.00%")&"，量級遠小於增量與侵蝕，因此結果由代理身分數、加購與侵蝕三個 Assumed 決定，不由推論成本決定。"')
    put("a2", '="問題二：現價要求什麼？答：DCF 單法下，"&RevDCF!B{note}&"現價隱含 EV 為 FY2027E 營收的 "&TEXT(RevDCF!B{evs},"0.0")&" 倍。這是模型輸出，不是獨立證據。"')
    put("a3", '="問題三：與管理層目標的差距？答：模型情境 B 的 FY2030 NGS ARR 為 "&TEXT(PL!I' + str(R["ARR"]) + ',"0.0")&" 十億美元，管理層目標 "&TEXT(t_arr30,"0")&" 十億美元；差距需要每年額外 "&TEXT(Recon!B{req}*100,"0.0")&" 個百分點的成長才能彌補（管理層目標為 Interested-party，不校準）。"')
    put("o1", '="1. 評等主要由估值決定：加權目標價 "&' + tx(v("tp"), "0.00") + '&" 美元、上檔空間 "&' + tx(v("up"), "+0.0%;-0.0%") + '&"（收支關卡"&' + v("gtxt") + '&"，FY2027–FY2031 自由現金流合計 "&' + tx(v("gate"), "#,##0") + '&" 百萬美元）；DCF "&' + tx(v("tpdcf"), "0") + '&"、Comparable "&' + tx(v("tpcmp"), "0") + '&" 美元，兩者"&IF(MAX(' + v("tpdcf") + ',' + v("tpcmp") + ')<' + v("px") + ',"都低於","並非都低於")&"現價 "&' + tx(v("px"), "0.00") + '&" 美元。"')
    put("o2", '="2. DCF 偏低的主因是股票薪酬：FY2032 股票薪酬占營收 "&TEXT(RevDCF!B{sbc},"0.0%")&"，標準 FCFF 以 NOPAT 扣股票薪酬、不加回；Sens 有股票薪酬占營收低案與每年下降案。"')
    put("o3", '="3. 營收成長含併購：FY2026 有機年增 "&TEXT(Recon!B{orgg},"0.0%")&"，合併年增 "&TEXT(h_rev_26/h_rev_25-1,"0.0%")&"；模型 FY2027 營收 "&TEXT(PL!F' + str(R["rev"]) + '/1000,"0.0")&" 十億美元，"&Recon!F{rev}&"。"')
    put("o4", '="4. Comparable 主腿改為同業 P/S：中位 "&TEXT(ps_med,"0.00")&" 倍（5 家，不含被收購的 Zscaler；價格日 "&TEXT(ps_date,"yyyy-mm-dd")&"，與現價日相差 "&(NETWORKDAYS(ps_date,px_date)-1)&" 個交易日，"&IF(NETWORKDAYS(ps_date,px_date)-1>2,"逾期","未逾期")&"）× 歷史相對倍數（共用庫：PS 讀數 "&TEXT(rel_ps,"0.00")&"、PSG 讀數 "&TEXT(rel_psg,"0.00")&"，幾何平均 "&TEXT(rel_med,"0.00")&"，Sens "&TEXT(rel_lo,"0.00")&"–"&TEXT(rel_hi,"0.00")&"），與 PS／PSG 相對值同口徑；前瞻本益比 Comparable（中位 "&' + tx(v("pemed"), "0.0") + '&" 倍）只作對照、不進目標價。"&IF(rel_div=1,"兩讀數差異超過 30%，原因：成長比 "&TEXT(rel_gr,"0.00")&"。","")&"DCF（RONIC＝WACC）假設無持續競爭優勢，Comparable 沿用同業級倍數，隱含優勢延續，兩法假設相反，加權值是折衷。"')
    put("o5", '="5. AI 推論成本不是重點：FY2032 推論成本增量只占營業成本 "&TEXT(PL!K' + str(R["infsh"]) + ',"0.00%")&"；全成本對照（模型商自做）占 "&TEXT(PL!K' + str(R["infsh2"]) + ',"0.000%")&"。可證偽指標：Subscription and support 毛利率走勢（FY2026 "&TEXT(0.692,"0.0%")&"）。"')
    put("drv", '="驅動因子：Product＝上年 ×（1＋成長）；Subscription and support＝NGS ARR 相關營收（年平均 NGS ARR × 列入比例）＋其他；NGS ARR＝受保護單位 × 每單位營收（R0 ×（1 − 侵蝕 ＋ 加購 ＋ 代理身分數 × 代理單價比））；三項相加為合併營收。"')
    put("ver", '="v' + VER + '（2026-12-29，Gemini 稽核成立項目）：第 1 季已實現現金流排除非現金公允價值損失 141 百萬美元，未付併購款 22 自股權價值扣除。v0.6（2026-12-24，假設與論述檢查）：FY2027 受保護單位年增 13% → 24%（對齊公司 NGS ARR 指引 11.47–11.53，不是獨立推導）；其他 Subscription and support 年增 +3% → −4.5%（公司 Q1 數據推得）；核心利益率與股票薪酬占營收的起點都改用近四季；同業比較法：Zscaler 移出、改用 CrowdStrike、Fortinet、Okta、SentinelOne、Check Point 五家，每股改除以流通股數，成長比兩邊都用目標日往前四季。v0.5（2026-12-22，Gemini 稽核成立項目）：可轉債改以本金 "&TEXT(conv,"#,##0")&" 計債務（前版用公允價值 1,930，並加回 capped call 169）；扣除併購或有對價 "&TEXT(earnout,"#,##0")&" 與訴訟準備 "&TEXT(litacc,"#,##0")&"；攤銷起點改 10-Q 的 283×4。v0.4（2026-12-19）：評價日由 2026-07-31 前移到 FY2027 Q1 季底 2026-10-31（10-Q）：淨現金改 10-31 值（現金與投資 "&TEXT(cash_0,"#,##0")&"、可轉債公允價值 1,930、capped call 169），DCF 的 FY2027 只計全年 FCFF 減 Q1 已實現 "&TEXT(q1_fcff,"#,##0")&"，折現與終值年數改自 10-31 起算（終值 "&TEXT(tv_n,"0.000")&" 年）；預測輸入不改。v0.3（2026-12-03；工作單 G14）：(1) 市場輸入改讀共用資料檔：現價與 rf 讀共用資料檔（現價日 2026-12-02，來源見 In 頁），同業 P/S 讀價格日同日的共用庫檔，相對倍數讀共用庫（方法 v2，PANW 讀數不變）；(2) 終值折現慣例：量測前一版折 5.5 年（FY2032 期中），評價日至 FY2032 年底為 6.0 年，改折 6.0 年（In 頁終值折現年數；Sens 加「終值以最後一年期中折現」對照案）；(3) Sens 的股票薪酬占營收上緣由 17% 放寬到 19%，涵蓋 FY2027 Q1 實績 18.1%，基準不改；(4) 財報實績：截至 2026-12-02 無新季度實績（FY2027 Q1 已於 v0.2.2 納入）。影響拆解（整本重算；建置時量測）：v0.2.2 加權目標價 133.92（DCF 49.15、Comparable 218.68）→ 終值改年底後 133.37（DCF 48.06、Comparable 不變）→ 換 2026-12-02 現價、rf、同業 P/S 後 175.07（DCF 48.23、Comparable 301.91），評等不變（強力放空）。v0.2.2：納入 FY2027 Q1；v0.2.1：同業 P/S（G7）；v0.2：相對倍數讀共用庫、Comparable 主腿改 P/S（G6）；v0.1 為 2026-11-16 首版。命題原型 P；DCF 標準 FCFF 至 FY2032；同業前瞻本益比 4 家（對照列，2026-11-13，逾期未更新）；Sens 整本重算 "&COUNTA(Sens!C12:C60)&" 個鍵；未做先驗。"')
    put("dx", '="合理性關卡診斷（G3 第 3 條）：DCF 目標價 "&' + tx(v("tpdcf"), "0") + '&" 美元為現價的 "&TEXT(' + v("tpdcf") + '/' + v("px") + ',"0%")&"，評等"&' + v("vrate") + '&"，觸發診斷。結論：經濟判斷，不是建模錯誤。依據：(1) 企業價值為正（情境 B "&TEXT(' + v("d_ev", "C") + ',"#,##0")&" 百萬美元），FY2027 營收與利益率和指引差距都在 10% 內；(2) 費用率已依歷史規模經濟延伸，全期持平只列 Sens 下緣；(3) 費用率改善、折現率下調、終值替代法同時取最樂觀，DCF 目標價仍只有 "&TEXT(IFERROR(INDEX(Sens!G:G,MATCH("best_stack",Sens!C:C,0)),0),"0")&" 美元；(4) 反向 DCF："&RevDCF!B{note}&"現價依賴 FY2032 之後長期高成長與高報酬，終值只給 RONIC＝WACC、永續成長 "&TEXT(g,"0%")&"；(5) Comparable（P/S）也只到 "&' + tx(v("tpcmp"), "0") + '&" 美元。"')
    put("ev", '="FY2027 Q1 事件（2026-11-18）：實績營收 "&TEXT(h_q127_rev,"#,##0")&" 百萬美元（年增 "&TEXT(h_q127_rev/h_q126_rev-1,"0%")&"），NGS ARR "&TEXT(h_q127_arr,"0.00")&" 十億美元（對 Q1 指引上緣 "&TEXT(h_q127_arr/g1_arr_hi-1,"+0.0%")&"）；全年營收指引由 "&TEXT(g0_rev_lo,"#,##0")&"–"&TEXT(g0_rev_hi,"#,##0")&" 上調至 "&TEXT(g_rev_lo,"#,##0")&"–"&TEXT(g_rev_hi,"#,##0")&"；模型 FY2027 營收 "&TEXT(PL!F' + str(R["rev"]) + ',"#,##0")&"，"&Recon!F{rev}&"（FY2027 單位成長對齊公司 NGS ARR 指引，不是獨立推導；模型 FY2027 年底 NGS ARR "&TEXT(PL!F' + str(R["ARR"]) + ',"0.00")&" 對新指引："&Recon!F{arr}&"）。擬收購 Applied Compute：對價 "&TEXT(ac_val,"#,##0")&" 百萬美元全股票，預計 FY2027 第三季交割，未交割，不入模型；若交割以現價約發行 "&TEXT(ac_val/px,"0.0")&" 百萬股（約占流通股 "&TEXT(ac_val/px/sh_out,"0.0%")&"），標的營收與 ARR 未揭露、是否含於指引未找到。"')
    r = put.r + 1
    ws.cell(r, 1, "不適用與未做項目（工作單 G 節）").font = BOLD; r += 1
    for t in ["不適用：Wattonomics 對照與自用算力（Meta 的自用 AI 讀法 2、在役 MW、Wattonomics 上線時程）——理由：PANW 不自建算力，推論成本以向模型商購買的市場價計（Tokenomics 快照，只讀）。",
              "不適用：Tokenomics 每 MW 持有成本（IF_HoldEcon）群組與 he_all 案——理由：本模型不讀每 MW 成本。",
              "不適用：三層協調（Coord 頁、C0、兩讀數）——理由：非 Siliconomics 覆蓋。",
              "不適用：分部加總（SOTP）——理由：三個新分部（Network & AI Security 2,282、Cortex 647、Idira 353 百萬美元）只有一季資料；Comparable 以合併營收與同業中位 P/S。",
              "不適用：收支模組、反向 DCF 之外的融資瀑布——理由：淨現金為正（FY2026 年底現金與投資 7.9 十億美元），不以新債補缺口。",
              "未做：先驗（工作單 G 節 2026-11-16 23:27：先驗跳過）。",
              "與 unit_economics 的差異：本模型的成本不隨價格侵蝕下降（侵蝕不減成本），unit_economics 的 cogsx 隨淨營收；推論成本與 AI 增量取相對 FY2026 的差。",
              '="承重 Assumed 與可證偽指標：(1) 受保護代理身分數與加購（n32、m32）——可證偽：公司揭露非人類身分產品營收或客戶採用；(2) 價格侵蝕（e32）——Subscription and support 毛利率與 NGS ARR 淨新增；(3) 核心 non-GAAP 營業利益率與 SBC 占營收——FY2027 Q1 實績：non-GAAP 營業利益率 "&TEXT(h_q127_ngebit/h_q127_rev,"0.0%%")&"（TTM "&TEXT(h_ttm_ngebit/h_ttm_rev,"0.0%%")&"，模型 FY2027 "&TEXT(PL!F%d,"0.0%%")&"），SBC 占營收 "&TEXT(h_q127_sbc/h_q127_rev,"0.0%%")&"（TTM "&TEXT(h_ttm_sbc/h_ttm_rev,"0.0%%")&"，模型 FY2027 "&TEXT(PL!F%d/PL!F%d,"0.0%%")&"，Sens 區間上緣 19%%，v0.3 由 17%% 放寬以涵蓋 Q1 實績）；重判條件：下一季（FY2027 Q2）SBC 占營收仍高於 17%%（原區間上緣）即重判股票薪酬占營收基準與年降幅。"' % (R["ngm"], R["sbcx"], R["rev"]),
              "公司指標與模型參數的差異：NGS ARR 為公司自訂 KPI（含併購、排除硬體與 legacy），模型以其為 FY2026 錨點並標 Interested-party；調整後自由現金流含加回項目，模型 FCF 為營業現金流減資本支出。",
              '="擬收購 Applied Compute 未入模型：2026-11-18 簽約、全股票 "&TEXT(ac_val,"#,##0")&" 百萬美元、預計 FY2027 第三季交割（含主管機關核准，可能不成）；標的營收與 ARR 未揭露，是否含於 FY2027 指引未找到。若交割：每股價值稀釋（約 "&TEXT(ac_val/px,"0.0")&" 百萬股，占評價日股數約 "&TEXT(ac_val/px/(sh_out+rsu),"0.0%")&"）、淨現金不變、營收與利益率口徑改變；模型不調整，交割後下一版再入。"']:
        ws.cell(r, 1, t); r += 1
    # 解析 {m1} 等
    res = {"note": RW_REV["note"], "m1": RW_REV["m1"], "evs": RW_REV["evs"], "sbc": RW_REV["sbc"], "req": RW_RC["req"], "orgg": RW_RC["orgg"], "rev": RW_RC["rev"], "arr": RW_RC["arr"]}
    for rr in range(1, r + 1):
        c = ws.cell(rr, 1)
        if isinstance(c.value, str) and "{" in c.value: c.value = re.sub(r"\{(\w+)\}", lambda m: str(res[m.group(1)]), c.value)
    # Excel：公式內字串常值不得超過 255 字元（G11-8）；超過者切成 ≤200 字元的片段以 & 連接
    def _chunk(m):
        t = m.group(1)
        return m.group(0) if len(t) <= 200 else '"' + '"&"'.join(t[i:i + 200] for i in range(0, len(t), 200)) + '"'
    for rr in range(1, r + 1):
        c = ws.cell(rr, 1)
        if isinstance(c.value, str) and c.value.startswith("="): c.value = re.sub(r'"([^"]*)"', _chunk, c.value)
    ws.column_dimensions["A"].width = 160
    ws._rows = rows


def sources(ws):
    ws["A1"] = "Sources — 出處清單（逐列紀錄見 data/facts_paloalto.csv）"
    r = 3
    for k, v in SRC.items():
        ws.cell(r, 1, k); ws.cell(r, 2, v); r += 1
    for t in ["WebSearch／WebFetch 擷取日 2026-11-16 與 2026-11-17（RelHist）", "software_ai/paloalto/data/tokenomics_snapshot_v22.6.json（Tokenomics v22.6）", "v0.3（2026-12-03）：財報實績查核：公司新聞稿頁 paloaltonetworks.com/company/press 擷取日 2026-12-03，最新一則 2026-11-23，2026-11-18 的 FY2027 Q1 之後無季度實績公告（FY2027 Q2 於 2027-01-31 結束後公布）", "v0.3：同業 P/S software_ai/data/relmult_hist/out/peer_ps_" + PX.DATE + "_paloalto.json；相對倍數 software_ai/data/relmult_hist/out/paloalto.json（方法 v2，" + RELJ["generated"] + "）"]:
        ws.cell(r, 2, t); r += 1
    ws.column_dimensions["B"].width = 160


# ====================================================================== 重算與主流程
def recalc(paths, outdir):
    os.makedirs(outdir, exist_ok=True)
    prof = os.environ.get("SWAI_LO_PROFILE") or os.path.join(SCR, "lo_profile")  # 多個代理同時建置時由環境變數指定各自的 LibreOffice 設定檔路徑
    for i in range(0, len(paths), 25):
        batch = paths[i:i + 25]
        subprocess.run(["soffice", f"-env:UserInstallation=file://{prof}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", outdir] + batch,
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8"), timeout=900)

def read_out(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    v = wb["Val"]; lab = {str(v.cell(r, 1).value): r for r in range(1, v.max_row + 1) if v.cell(r, 1).value}
    g = lambda s: v.cell(lab[s], 2).value
    out = {"tp": g("加權目標價（DCF 與 Comparable 加權）"), "dcf": g("DCF 目標價（三情境加權）"), "cmp": g("Comparable 目標價（同業 P/S 法，三情境加權）")}
    return out, wb

def input_hash():
    h = hashlib.sha256()
    for it in IN:
        h.update(repr(it).encode("utf-8"))
    h.update(TK["source"]["commit"].encode()); h.update(json.dumps(RELG, sort_keys=True).encode()); h.update(json.dumps(PSG, sort_keys=True).encode())
    return h.hexdigest()[:10]

def main():
    os.makedirs(SCR, exist_ok=True)
    bid = f"v{VER}-{input_hash()}"
    wd = os.path.join(SCR, "run"); shutil.rmtree(wd, ignore_errors=True); os.makedirs(wd)
    base = build(build_id=bid); bp = os.path.join(wd, "base.xlsx"); base.save(bp)
    cases = make_cases()
    paths = [bp]; idx = []
    if "--no-sens" not in sys.argv:
        for i, (label, key, setting, lo, hi) in enumerate(cases):
            for side, ov in (("low", lo), ("high", hi)):
                if ov:
                    p = os.path.join(wd, f"c{i:03d}_{side}.xlsx"); build(ov=ov, build_id=bid).save(p); paths.append(p); idx.append((i, side, p))
    recalc(paths, os.path.join(wd, "out"))
    bout, bwb = read_out(os.path.join(wd, "out", "base.xlsx"))
    ws = bwb["In"]
    fp = bwb["Sens"]["D6"].value
    print("基準：", bout, "fp", fp)
    sens = {"base": bout, "cases": [dict() for _ in cases]}
    for i, side, p in idx:
        o, _ = read_out(os.path.join(wd, "out", os.path.basename(p))); sens["cases"][i][side] = o
    final = build(sens=sens, fp=fp, rec_tp=bout["tp"], build_id=bid)
    fr = os.path.join(wd, OUTNAME); final.save(fr)
    recalc([fr], os.path.join(wd, "fin"))
    os.makedirs(os.path.join(HERE, "dist"), exist_ok=True)
    for old in glob.glob(os.path.join(HERE, "dist", "*.xlsx")): os.remove(old)
    shutil.copy(os.path.join(wd, "fin", OUTNAME), os.path.join(HERE, "dist", OUTNAME))
    json.dump(sens, open(os.path.join(HERE, "data", f"sens_v{VER.replace('.', '')}_{VDATE}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("完成", OUTNAME)

if __name__ == "__main__":
    main()
