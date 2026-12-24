#!/usr/bin/env python3
"""MongoDB 個股模型 v0.3（原型 U：按用量計價（Atlas）＋授權訂閱（Enterprise Advanced）；命題＋營收分部 → 非 GAAP 損益表 → FCFF DCF＋Comparable）。
用法：python3 build_mongodb.py <raw.xlsx> [--sens data/sens_v03_20261224.json] [--rowmap rowmap.json]
所有計算為活公式；輸入在 In 頁（藍字）。LibreOffice 重算後才有快取值。樣板：software_ai/snowflake/（v0.2.3）。
"""
import datetime, hashlib, json, os, shutil, sys
import openpyxl
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))), 'tools'))
import fcff_dcf as FD
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1]
SENS = sys.argv[sys.argv.index("--sens") + 1] if "--sens" in sys.argv else None
ROWMAP = sys.argv[sys.argv.index("--rowmap") + 1] if "--rowmap" in sys.argv else None
VER, VDATE = "0.3", "20261224"
# 市場輸入（現價、rf、同業現價 P/S、相對倍數）一律讀 software_ai/data 的共用檔，建置時讀取、不寫死、不在本資料夾另存副本（工作單 G14 第 1 節）
import importlib.util
_px_s = importlib.util.spec_from_file_location("swai_px", os.path.join(HERE, "..", "data", "tools", "px.py")); PX = importlib.util.module_from_spec(_px_s); _px_s.loader.exec_module(PX)
PXC = PX.close("MDB"); PXRF = PX.rf("US")
PX_DATE = datetime.date.fromisoformat(PXC["date"])
PPN = f"peer_ps_{PX.DATE}_mongodb.json"
PPF = os.path.join(HERE, "../data/relmult_hist/out", PPN)
PPJ = json.load(open(PPF, encoding="utf-8"))
PPS = PPJ["companies"]["mongodb"]; PPG = PPS["groups"]["all"]
RMF = os.path.join(HERE, "../data/relmult_hist/out/mongodb.json")
RMJ = json.load(open(RMF, encoding="utf-8"))
RMG = RMJ["groups"]["all"]
TK = json.load(open(os.path.join(HERE, "data/tokenomics_snapshot_v22.0.json"), encoding="utf-8"))
TKI = TK["items"]
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
wb = openpyxl.Workbook()
SH = {n: wb.active if n == "README" else wb.create_sheet(n) for n in ["README", "In", "Q", "Seg", "PL", "DCF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
SH["README"].title = "README"

D0 = "Verified"; IP = "Interested-party"; AN = "Analogy"; AS = "Assumed"; DE = "Derived"
INP = []


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    if "http" in src: src = src.replace("未找到", "未取得")
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


U = "https://www.sec.gov/Archives/edgar/data/1441816/"
Q2PRU = "https://investors.mongodb.com/news-releases/news-release-details/mongodb-inc-announces-second-quarter-fiscal-2027-financial"
Q1PRU = "https://investors.mongodb.com/news-releases/news-release-details/mongodb-inc-announces-first-quarter-fiscal-2027-financial"
Q2PR = "Q2 FY27 財報新聞稿（8-K 2026-09-01，accession 0001628280-26-059794）" + Q2PRU
Q1PR = "Q1 FY27 財報新聞稿（2026-06）" + Q1PRU
Q3PR = "Q3 FY27 財報新聞稿（8-K 附件 99.1，2026-12-01，accession 0001628280-26-076462）" + U + "000162828026076462/mdb-103126xex991xrelease.htm"
Q3Q = "10-Q Q3 FY27（截至 2026-10-31；2026-12-01 提交，accession 0001628280-26-076464）" + U + "000162828026076464/mdb-20261031.htm"
Q2Q = "10-Q Q2 FY27（截至 2026-07-31；2026-09-01 提交）" + U + "000162828026059830/mdb-20260731.htm"
K26 = "10-K FY2026（" + U + "000162828026016799/mdb-20260131.htm）"
PR4 = "Q4 FY26 財報新聞稿（8-K 2026-03-02）" + U + "000162828026013199/mdb-13126xex991xrelease.htm"
PR24 = "Q4 FY24 財報新聞稿（8-K 2024-03-07）" + U + "000144181624000045/mdb-13124xex991xrelease.htm"
PR23 = "Q4 FY23 財報新聞稿（8-K 2023-03-08）" + U + "000144181623000023/mdb-013123xex991xrelease.htm"
IDAY = "Investor Day 簡報（8-K 2026-09-29）" + U + "000162828026063850/publishablecopy-mongodbi.htm"
BS_DATE = "2026-10-31"   # 資產負債表日（Q3 FY27 10-Q／新聞稿；與 In 頁現金、債務、股數來源同一份）
PXSRC = "software_ai/data/px/closes_" + PX.DATE + ".csv（MDB；" + PXC["source"] + "）"
SAS = "StockAnalysis MDB statistics 頁（頁面日 2026-11-06 快取；非交易所資料）https://stockanalysis.com/stocks/mdb/statistics/"
YHB = "Yahoo Finance MDB 報價頁（5Y Monthly beta 1.75；頁面約 2026-10-29；非交易所資料）https://finance.yahoo.com/quote/MDB/key-statistics/"
TKS = "Tokenomics v22.0（commit 79f6b30；data/tokenomics_snapshot_v22.0.json）"

# ---- 市場與資本結構
add("px_date", "股價基準日（收盤）", "日期", None, PX_DATE, None, D0, "讀 " + PXSRC)
add("px", "現價（" + PXC["date"] + " 收盤）", "US$/股", None, PXC["close"], None, D0, "讀 " + PXSRC + "；收盤價 " + format(PXC["close"], ".2f") + "；Q3 FY27 財報於 2026-12-01 美股收盤後公布，本價在財報之後")
# v0.3：同業法每股也用這個基本股數（P/S 的市值是基本股數市值）；模型的逐年淨增股 sh_g 基準為 0，故目標時點基本股數＝封面股數
add("sh_out", "流通股數（10-Q 封面，2026-11-27）", "M股", None, 80.508954, None, D0, Q3Q + " 封面：80,508,954 股（2026-11-27）；僅一類普通股；上一版 80.556（2026-08-28）；9M FY27 買回 1,048,011 股（累計 325.3M 美元；Q3 326,975 股）")
add("tax", "稅率（非 GAAP 稅與 NOPAT 稅）", "比例", 0.15, 0.20, 0.25, DE, "公司非 GAAP 淨利採「長期預估稅率 20%」（" + Q3PR + " 附註，Interested-party）；非 GAAP 隱含稅率 FY2024–FY2026＝19.5%／19.7%／19.8%（Q 頁，Derived）。公司美國聯邦 NOL 約 2.2B 且全額備抵（10-K FY2026），現金稅短期低於 20%，本模型不另建 NOL 稅盾（偏保守，列入 README 未建模項）")
add("kd_sp", "稅前負債信用利差（相對 rf）", "比例", 0.008, 0.012, 0.02, AS, "公司無借款或可轉債（資產負債表 2026-10-31 無借款列）；僅融資租賃 25.3M；以利差假設，權重近 0")
add("rsu", "在外未歸屬 RSU（沒收率未揭露，全額計入）", "M股", None, 4.387019, None, D0, Q3Q + " Note 股權報酬（2026-10-31）：未歸屬 RSU 4,387,019 股；未歸屬 RSA 23,728 股視為已含於封面流通股（法律上已發行）；FY2026 RSU 沒收 893,347 股（10-K，未揭露沒收率）→ 全額計入並列 Sens 不計案例")
add("psu", "未歸屬 PSU（績效條件；基準不計入，Sens 計入）", "M股", None, 0.0, 0.120628, D0, Q3Q + "：未歸屬 PSU 120,628 股（2026-10-31；10-Q 稱無市場條件獎勵在外）；達標機率無證據 → 依 DCF 規格第 3 節只作敏感度（約 0.14% 股數）；前任執行長 2026-09 離職並沒收全部未歸屬獎勵（10-Q）")
add("opt_n", "在外選擇權（2026-10-31）", "M股", None, 0.039879, None, D0, Q3Q + "：39,879 股，皆已歸屬可行使")
add("opt_k", "選擇權加權平均履約價", "US$/股", None, 11.45, None, D0, Q3Q + "：US$11.45（庫藏股法，價格用現價）")
add("peer_ps", "同業中位 P/S（主腿；現價日市值÷TTM 營收；Val 頁表）", "倍", None, "=Val!$B$@@PSMED@@", None, DE, "讀 software_ai/data/relmult_hist/out/" + PPN + "（價格日 " + PPJ["as_of"] + "；股價 Yahoo Finance 日線收盤、股數與 TTM 營收見 data/px/peer_fundamentals_" + PX.DATE + ".csv，Derived）：五家同業（SNOW、DDOG、NET、DT、ESTC）；逾期者：" + ("、".join(PPG["stale"]) if PPG["stale"] else "無") + "；Sens 對照案＝資料庫最近一季（" + PPG["db_last_quarter"]["q"] + "）中位 " + str(PPG["db_last_quarter"]["median"]))
add("rel_mult", "相對倍數 rel_mult（本公司 P/S 相對同業中位數；共用庫 geo_base：PS 與 PSG 兩讀數幾何平均）", "倍", "=MIN(Val!$B$@@RELLO@@,Val!$B$@@CUOWN@@/Val!$B$@@PSMED@@)", "=Val!$B$@@RELM@@", "=Val!$B$@@RELHI@@", DE, "讀 software_ai/data/relmult_hist/out/mongodb.json（" + RMJ["generated"] + " 產生；" + RMJ["method_version"][:2] + " 方法，歷史序列未加新季）：base_source＝" + RMJ["base_source"] + "；低／高＝sens.low／sens.high（近 20 個財季 PS 與 PSG 相對值的區間）；Comparable 主腿為現價 TTM P/S，與庫內 TTM P/S 相對值同口徑，直接套用")
add("opx_a", "非 GAAP 營業費用：固定部分（US$M；年度營業費用＝固定＋變動×營收；FY2027 只套用於 Q4，固定部分取四分之一）", "US$M", 250, "=Q!$B$@@OPXA@@", 700, DE, "Q 頁迴歸（FY2022–FY2026＋LTM 實績；v0.2 的 LTM 滾入 Q3 FY27＝Q4 FY26–Q3 FY27）：六點全樣本截距，原則 G3 第 1 條。v0.1 修訂：原用最近三點，但 LTM 與 FY2026 重疊，三點實為約兩個獨立觀察、截距偏大；改六點以稀釋重疊，最近三點改列 Sens（opx_v 低案）。六點仍含 FY2022–FY2023 較早期的成本結構，且 LTM 與 FY2026 仍重疊（v0.2 為 Q4 FY26 一季）；「全期持平」（固定 0、變動＝LTM 營業費用率）為 Sens 下緣案例；低／高為 Assumed 區間（最近三點截距在區間內）")
add("opx_v", "非 GAAP 營業費用：變動部分（每增加 1 美元營收增加的營業費用）", "比例", 0.28, "=Q!$B$@@OPXV@@", 0.50, DE, "Q 頁迴歸：六點全樣本斜率（FY2022–LTM；理由見 opx_a）；低案 0.28 較強規模經濟（Assumed；最近三點斜率在區間內）；高案 0.50 較弱的規模經濟（Assumed）")
add("sbc_a", "股票薪酬及相關費用：固定部分（US$M；＝固定＋變動×營收）", "US$M", 150, "=Q!$B$@@SBCA@@", 450, DE, "Q 頁迴歸：最近三點截距（本版未比照 opx 改六點，見 README 未做項；六點全樣本列 Sens）（非 GAAP 調節項：股票薪酬＋雇主薪資稅＋中國 SAR）；「全期持平」（占營收比固定為 LTM）為 Sens 下緣案例")
# v0.3：前任執行長沒收未歸屬獎勵，股票薪酬一次性沖回；加回後才拿來做規模經濟迴歸，否則迴歸把一次性減項當成可持續的規模經濟
add("sbc_oneoff", "最近四季股票薪酬的一次性沖回（加回後才進迴歸）", "US$M", 0.0, 20.3, None, D0, "10-Q Q3 FY27（截至 2026-10-31；2026-12-01 提交，accession 0001628280-26-076464）https://www.sec.gov/Archives/edgar/data/1441816/000162828026076464/mdb-20261031.htm：前任執行長離職沒收未歸屬獎勵，沖回 20.3 百萬美元股票薪酬；敏感度低＝0（不加回，前版做法）")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
# ---- FY2027 錨點（前九個月實績＋Q4 假設）
add("q1a", "Atlas-related 營收 Q1 FY27（實績）", "US$M", None, 512.466, None, D0, Q1PR + "：512,466 千美元")
add("q2a", "Atlas-related 營收 Q2 FY27（實績）", "US$M", None, 565.916, None, D0, Q2PR + "；" + Q2Q + " Note 營收分類：565,916 千美元")
add("q1e", "MongoDB Enterprise Advanced and other 營收 Q1 FY27（實績）", "US$M", None, 153.672, None, D0, Q1PR + "：153,672 千美元")
add("q2e", "MongoDB Enterprise Advanced and other 營收 Q2 FY27（實績）", "US$M", None, 181.231, None, D0, Q2PR + "：181,231 千美元（Q2 FY26：133,385）")
add("q1s", "Services 營收 Q1 FY27（實績）", "US$M", None, 21.478, None, D0, Q1PR + "：21,478 千美元")
add("q2s", "Services 營收 Q2 FY27（實績）", "US$M", None, 24.626, None, D0, Q2PR + "：24,626 千美元")
add("q3a", "Atlas-related 營收 Q3 FY27（實績）", "US$M", None, 605.416, None, D0, Q3PR + "：605,416 千美元（Q3 FY26：470,399；年增 +28.7%，Derived）；9M 合計 1,683,798＝Q1＋Q2＋Q3（核對）")
add("q3e", "MongoDB Enterprise Advanced and other 營收 Q3 FY27（實績）", "US$M", None, 152.286, None, D0, Q3PR + "：152,286 千美元（Q3 FY26：138,668；年增 +9.8%，Derived）；9M 合計 487,189")
add("q3s", "Services 營收 Q3 FY27（實績）", "US$M", None, 24.000, None, D0, Q3PR + "：24,000 千美元；9M 合計 70,104")
add("q4e26", "EA and other 營收 Q4 FY26（實績）", "US$M", None, 170.496, None, D0, PR4 + "：Other subscription 170,496 千美元")
add("q4g", "Atlas-related 營收 Q4 FY27 季增率（自 Q3 FY27 實績起算）", "比例", 0.035, 0.06, 0.085, AS, "近四季季增（Derived，取自季度新聞稿）：Q4 FY26 +6.8%、Q1 FY27 +2.0%、Q2 FY27 +10.4%、Q3 FY27 +7.0%（605.416 對 565.916）；公司 Q4 指引營收 814–819（Interested-party；上一季 Q3 指引 756–761 對實績 781.7，實績高於指引上緣 2.7%）只作 Recon 對照，不進基準；基準 6.0% 為假設，本版未因實績改值")
add("ea_q4g", "EA and other：Q4 FY27 營收年增率（相對 FY2026 Q4）", "比例", -0.05, 0.08, 0.20, AS, "FY2027 Q3 +9.8%（152.3 對 138.7，Derived）、上半年 +24.5%（334.9 對 268.9；含多年期授權於 Q2 一次認列的時點效果，Derived）；EA and other ARR Q2 FY27 年增約 11%（Investor Day，Interested-party，ARR 605M）；公司 FY27 EA 成長指引高端約 11%（Investor Day，只作對照）；基準 8% 介於 ARR 增速與上半年增速之下，為假設")
add("ps_h2r", "Services：下半年營收÷上半年營收（Q4＝下半年合計−Q3 實績）", "倍", 1.0, 1.1, 1.2, AS, "FY2026 下半年 41.2 對上半年 36.6＝1.126（Derived）；Q2 FY27 24.6 較 Q1 21.5 季增 14.7%、Q3 FY27 實績 24.0；基準 1.10 為假設，本版不改值，Q4 為下半年合計減 Q3 實績的差額（約 26.6）")
# ---- 命題模組（原型 U；名稱與 software_ai/unit_economics 一致）
add("g_px", "模型 API 市場單價年變化（同一層級、同一 token 類型）｜待 AI供應鏈 登錄", "比例/年", -0.5, -0.25, 0.0, AS, "Tokenomics 無未來價格路徑，待 AI供應鏈 登錄；與 software_ai/unit_economics 同值（-50%／-25%／0%）；Tokenomics 無嵌入（embedding）／重排序（rerank）任務的價格名稱（待 AI供應鏈 登錄），本模型以「推理聊天」任務市場價作為 AI 功能呼叫成本的上界代理")
add("g_px_rs", "AI 功能轉售的價格路徑（售價隨成本的年變化；基準＝成本路徑，成本加成定價）", "比例/年", -0.5, -0.25, 0.0, AS, "基準與 g_px 同值＝成本加成、售價隨成本聯動；只動 g_px 而不動本列＝成本上升但售價不隨之變動，為「上界」案例（原則第 44 條）；Voyage AI 嵌入模型的 API 單價調整頻率未揭露")
add("g_tok", "每任務 token 數年變化（代理迴圈加長、思考加深）", "比例/年", 0.0, 0.2, 0.5, AS, "與 software_ai/unit_economics 同值（0%／20%／50%）；MongoDB 未揭露 token 量或代理任務量（未找到）")
add("ovh", "實際工作負載 token ÷ Tokenomics 參考工作負載", "倍", 1.0, 3.0, 8.0, AN, "與 software_ai/unit_economics 同值（1／3／8）；MongoDB 實際 AI 功能（Atlas Vector Search、Voyage AI 嵌入與重排序）的 token 數未揭露")
add("U_tier", "AI 功能使用的模型層級（1 Luna／2 Terra／3 Sol／4 Astra）", "序號", 1, 2, 3, AN, "Voyage AI 為 MongoDB 自有嵌入／重排序模型（10-K FY2026：2025-02-17 收購，對價公允價值 160.9M）；Atlas 另整合第三方 LLM 供開發者呼叫，各層級使用比重未揭露；預設中低層級")
add("U_gm0", "AI 前核心消耗的訂閱毛利率（非 GAAP；基期 FY2027）", "比例", 0.77, 0.785, 0.795, AS, "校準到最近四季實績：非 GAAP 訂閱毛利率 FY2024 80.4%、FY2025 78.9%、FY2026 78.1%、LTM（至 Q2 FY27）78.1%、Q2 FY27 78.4%（Derived：非 GAAP 毛利扣服務毛利，服務毛利以 GAAP 服務成本扣 SBC 推得）；本值使 FY2027 含 AI 推論後的訂閱毛利率約 78%；公司未提供毛利率指引（未找到）。v0.2 觀察（不改值）：Q3 FY27 訂閱毛利率約 76.7%（Derived：非 GAAP 毛利 582.951 減服務毛利［服務營收 24.000 減 GAAP 服務成本 25.471 扣 SBC 3.511＝21.960 後 2.040］，除以訂閱營收 757.702；單季，口徑與前列不完全相同），低於本基準 78.5% 的校準讀數；U_gm0 為 Assumed 且僅在其推導以最近實績為起點時才隨實績更新，本版未因單季改值，低案 0.77 涵蓋該讀數（Sens）")
add("gm_dr", "核心訂閱毛利率逐年變化（FY2028 起；基準持平，改善與惡化只放 Sens）", "百分點/年", -0.01, 0.0, 0.005, AS, "基準全期持平於最近四季實績（原則第 35 條）：訂閱毛利率 FY2024→FY2026 由 80.4% 降至 78.1%（Atlas 占營收 66%→73%，Derived），但 LTM 78.1% 與 FY2026 持平、Q2 FY27 78.4%，Atlas 占比 Q1–Q2 FY27 約 73–74% 已趨穩；10-K 稱 Atlas 占比升高毛利率可能下降（Interested-party，風險語句）；低案 −1 點/年為 Atlas 占比續升的敏感度")
add("U_w26", "代理工作負載乘數（占 AI 前 Atlas 用量）— 基期 FY2027（對應 unit_economics 的 2026）", "比例", 0.01, 0.03, 0.06, AS, "Investor Day 稱 AI 原生客戶（2,200+ 家）占 Atlas 營收「低個位數百分比」、其 Atlas 營收年增 165%（簡報，Interested-party）；有至少一個 AI 用例的客戶占 Atlas ARR 約 40%（簡報，口徑為客戶層級，不等於 AI 增量營收）；基準 3% 為假設")
add("U_e26", "工作負載被替代（模型直接讀資料、開放格式或其他資料庫外移）— 基期 FY2027", "比例", 0.0, 0.005, 0.02, AS, "無直接量測；與 unit_economics 同值邏輯")
add("U_j26", "AI 功能呼叫數（每 1 美元 AI 前 Atlas 用量）— 基期 FY2027", "次/$", 0.02, 0.1, 0.4, AS, "任務固定為 Tokenomics 任務 2「推理聊天」；MongoDB 的 AI 功能以嵌入與重排序為主（單次成本遠低於聊天任務），故呼叫數取低於 Snowflake 樣板（0.5）的區間；MongoDB 未揭露呼叫數（未找到）")
add("U_j32", "AI 功能呼叫數 — FY2032", "次/$", 0.2, 1.0, 3.0, AS, "與 unit_economics 同方向（逐年上升）；Voyage AI 客戶數季增 2 倍（Investor Day，Interested-party）只顯示採用方向；無直接量測")
add("g_b28", "AI 前基準消耗年增 FY2028（扣除 AI 工作負載與替代）", "比例", 0.17, 0.22, 0.26, AS, "Atlas 年增連續四季 28.7–29.4%（Q4 FY26／Q1／Q2／Q3 FY27，Derived）；FY2027E 約 28%（含 AI）；公司約 3 年長期目標 Atlas 營收成長 20%+（Investor Day，Interested-party，只作參照不作基準）；基準 22% 為假設（自 FY2027 的 28% 逐步減速）")
add("g_b32", "AI 前基準消耗年增 FY2032", "比例", 0.06, 0.10, 0.14, AS, "線性收斂；無證據，判斷題")
add("g_ea28", "EA and other 年增 FY2028", "比例", 0.0, 0.08, 0.12, AS, "FY2026 +7.3%（Derived：578.1 對 538.7）；EA and other ARR 年增約 11%（Investor Day，Interested-party）；公司舊框架「低至中個位數」、新框架 10%+（簡報，只作參照）；基準 8% 為假設")
add("g_ea32", "EA and other 年增 FY2032", "比例", -0.02, 0.04, 0.08, AS, "授權／本地部署業務隨 Atlas 遷移趨成熟；FY2024→FY2026 +3.2%／+7.3%（Derived）；無證據，判斷題")
add("ps_g", "Services 逐年成長（FY2028 起）", "比例/年", -0.05, 0.10, 0.20, AS, "FY2023–FY2026 年增 54%／14%／12%／24%（Derived）；占營收約 3%，影響小")
add("gm_ps", "Services 非 GAAP 毛利率（服務成本扣 SBC 後）", "比例", -0.50, -0.35, -0.20, DE, "FY2026：服務營收 77.820、GAAP 服務成本 124.527、其中 SBC 17.183 → 非 GAAP 毛利率 −38%；FY2025 −28%、FY2024 −20%（Derived，10-K FY2026 MD&A SBC 表；扣 SBC 但不含雇主薪資稅，近似）。v0.2 觀察（不改值）：9M FY27 同口徑為 +2.0%（服務營收 70.104、GAAP 服務成本 79.762 扣 SBC 11.092＝68.670；Derived，" + Q3PR + "），9M FY26 為 −40%；本欄為 FY2026 年度推導，未以最近實績為起點，本版不改，低／高區間（−50%／−20%）未涵蓋 9M 讀數，影響見 README")
# ---- 費用與現金流
add("yld", "現金與投資的利息收益率（用於非 GAAP 其他收入）", "比例", 0.02, 0.0297, 0.04, DE, "FY2027 前九個月其他收入淨額 80.775 扣金融工具損益 27.583＝53.192，年化（×4/3）70.92 ÷ 期末現金與短期投資 2,384.3＝2.97%（Derived，" + Q3PR + "；上一版 2.9%）；FY2026 利息收入 88.593（10-K，Verified）；現金餘額不隨年度滾動，為簡化")
add("sh_ng", "FY2027 非 GAAP 完全稀釋加權股數（僅用於 EPS 顯示）", "M股", 84.0, 85.6, 88.0, IP, "公司前九個月（9M FY27）非 GAAP 完全稀釋加權股數 85.6M；Q3 為 85.5M（" + Q3PR + "，公司定義）；FY2027 全年以前九個月值延伸", "公司定義之非 GAAP 數字")
add("sh_g", "FY2028 起每年稀釋股數增加（僅 EPS 顯示）", "比例/年", -0.015, 0.0, 0.02, AS, "非 GAAP 完全稀釋股數 FY2024–FY2026＝82.4／84.1／86.7（Verified），Q3 FY27 85.5、Q3 FY26 86.9（庫藏股買回使年減 1.6%，Derived）；買回授權餘額 1,274.7M 美元（10-Q 2026-10-31，授權總額 2.0B）；基準持平為假設")
add("gaap_adj", "GAAP 與非 GAAP 營業利益差異中 SBC 以外的調整占營收（僅參考列）", "比例", 0.004, 0.0075, 0.01, DE, "FY2026：無形資產攤銷 12.121＋重組 4.713＋收購相關 1.934＝18.768，占營收 0.76%（Derived，" + PR4 + "）；僅用於參考列的 GAAP 營業利益近似，不進估值")
# ---- Tokenomics v22.0 快照（只讀，不自行估 token 價格）
TIERS = ["Luna", "Terra", "Sol", "Astra"]
for t in TIERS:
    v = lambda n: TKI[n]["values"]
    add(f"IF_PriceFresh_{t}", f"新鮮輸入 $/M — {t}（OpenAI 有效）", "US$/M token", None, v(f"IF_PriceFresh_{t}"), None, AN, TKS + " IF_PriceFresh_" + t)
    add(f"IF_PriceCached_{t}", f"快取輸入 $/M — {t}", "US$/M token", None, v(f"IF_PriceCached_{t}"), None, AN, TKS + " IF_PriceCached_" + t)
    add(f"IF_PriceOut_{t}", f"可見輸出與思考 $/M — {t}（思考依輸出計費）", "US$/M token", None, v(f"IF_PriceOut_{t}"), None, AN, TKS + " IF_PriceOut_" + t + "（IF_PriceThink 同值）")
    add(f"IF_TaskSucc_{t}", f"任務 2 成功率 — {t}", "比例", None, v(f"IF_TaskSucc_{t}")[1], None, AN, TKS + " IF_TaskSucc_" + t + " 第 2 項")
    add(f"IF_FullCost_{t}", f"全成本 $/M — {t}（VR200 基準；對照用，不進模型）", "US$/M token", None, v(f"IF_FullCost_{t}")["VR200 NVL72"]["基準"], None, AN, TKS + " IF_FullCost_" + t + "（自下而上攤提；參考請求混合口徑，只作量級對照）")
add("IF_TaskTokFresh", "任務 2「推理聊天」新鮮輸入 token", "token", None, TKI["IF_TaskTokFresh"]["values"][1], None, AN, TKS + " IF_TaskTokFresh 第 2 項（用途欄＝情境、相對比較、反轉門檻；信心 B）")
add("IF_TaskTokCached", "任務 2 快取輸入 token", "token", None, TKI["IF_TaskTokCached"]["values"][1], None, AN, TKS + " IF_TaskTokCached 第 2 項")
add("IF_TaskTokDec", "任務 2 decode token（思考＋可見輸出）", "token", None, TKI["IF_TaskTokDec"]["values"][1], None, AN, TKS + " IF_TaskTokDec 第 2 項")
SC = {
 "U_w32": ("代理工作負載乘數 — FY2032", "比例", 0.35, 0.20, 0.08, AS, "unit_economics 同名參數 2032 為 10%／40%／90%（低／基準／高）；MongoDB 以基準 20%、樂觀 35%、保守 8% 分化：AI 工作負載占 Atlas 用量的速度為最大不確定性；現況證據僅有 AI 原生客戶占 Atlas 營收低個位數百分比（Investor Day，Interested-party），無 AI 營收占比揭露（未找到）", ""),
 "U_e32": ("工作負載被替代 — FY2032", "比例", 0.03, 0.07, 0.14, AS, "unit_economics 2032 為 0%／8%／20%；MongoDB 的被替代風險＝代理直接讀取資料、PostgreSQL 等開放替代品、向量資料庫專用品外移；無量測", ""),
 "U_mk": ("AI 功能轉售加成（售價÷推論成本−1）", "比例", 0.5, 0.3, 0.1, AS, "Voyage AI 嵌入／重排序 API 對外按 token 計價，MongoDB 自行承擔推論成本；模型商牌價與 MongoDB 實際成本本版未取，故加成為假設；unit_economics 區間 0%／30%／100%", ""),
 "sbc_v": ("股票薪酬及相關費用：變動部分（每增加 1 美元營收增加的 SBC）", "比例", 0.06, "=Q!$B$@@SBCV@@", 0.15, DE, "基準＝Q 頁最近三點迴歸斜率（FY2025、FY2026、LTM；Derived）；樂觀 6%、保守 15% 為假設（Investor Day：SBC 占營收由 FY2023 的 30% 降至 FY2027 年初至今 20%，Interested-party，只作參照）；全樣本斜率 15.4% 為較弱的規模經濟，另列 Sens", ""),
 "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}
ws = SH["In"]
ws["A1"] = f"MongoDB 個股模型 v{VER} 輸入頁（藍字＝輸入；黑字＝公式）。金額 US$M，會計年度 1 月制（FY2027＝2026-02-01～2027-01-31）。"
ws["A2"] = "基準欄 E 進主模型；D／F（敏感度低／高）只用於 Sens 頁一次動一個參數，不進目標價。情境專屬列（鍵尾 A／B／C）由「情境驅動對照」節並列。本版未做事前驗證。"
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因"], 1):
    c = ws.cell(3, j, h); c.font = BOLD; c.fill = HDR
IR = {}
r = 4
for key, label, unit, lo, base, hi, tag, src, inc in INP:
    IR[key] = r
    ws.cell(r, 1, key); ws.cell(r, 2, label); ws.cell(r, 3, unit)
    for col, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            c = ws.cell(r, col, v); c.font = BLUE
            if isinstance(v, datetime.date): c.number_format = "yyyy-mm-dd"
    ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
    r += 1
# ---- 標準版 DCF 參數（tools/fcff_dcf.py in_rows；定義名稱 key／key_lo／key_hi）
_I = lambda k: f"In!$E${IR[k]}"
PFD = dict(
    date=PXC["date"], ccy="US$", amt="US$M", shu="M股",
    rf=(PXRF["value"], "讀 software_ai/data/market_params_" + PX.DATE + ".json：" + PXRF["source"] + "；日期 " + PXRF["date"] + "；標記 " + PXRF["tag"] + "；" + PXRF["note"], "software_ai/data/market_params_" + PX.DATE + ".json", "無風險利率（10 年美債；" + PXRF["date"] + "）"),
    betas=[("StockAnalysis（5 年）", 1.74, SAS + "（beta 5Y 1.74）；docs/plan/自算產業β_20261105.md 的軟體產業 β 本版未套用"),
           ("Yahoo Finance（5Y Monthly）", 1.75, YHB + "；與 StockAnalysis 同為 5 年月報酬，兩者是否同源未驗證，視為 1–2 條獨立路徑")],
    beta_lohi=(1.2, 1.9, "兩來源 1.74／1.75 幾乎相同、可能同源，區間為 Assumed（Blume 調整後中位約 1.499）"),
    erp=(0.04, 0.05, 0.06, "DCF 標準規格預設 5%（4–6%）"),
    kd=("=rf+" + _I("kd_sp"), "Derived", "rf＋信用利差（kd_sp）", "無借款；權重近 0"),
    tax_w=("=" + _I("tax"), "Derived", "同 In 頁 tax（公司非 GAAP 長期稅率 20%）", "—"),
    debt=(0, "Verified", "Q3 FY27 資產負債表（2026-10-31）沒有借款或可轉債列；2026 年可轉換票據已於 FY2025 贖回與轉換、capped call 於 2026-01 結算（10-K FY2026）", Q3PR),
    lease=(25.330, "Verified", "融資租賃負債：流動 7.518＋非流動 17.812（10-Q Q3 FY27 Note 6，2026-10-31）；營業租賃 25.447（8.594＋16.853）依規格不計入淨債務", Q3Q),
    cash=("=2384.268-164", "Derived", Q3PR + " 資產負債表（2026-10-31）：現金及約當現金 899.845＋短期投資 1,484.423＝2,384.268（Verified）；v0.3 扣除 2026-11-16 交割的 Firebolt 淨付現約 164（總對價扣除取得現金約 85；10-Q Q3 FY27 期後事項，Verified）", "—"),
    inv=(0, "Assumed", "非流通權益投資（FY2026 現金流投資 9.188、FY2025 11.250）帳面值未取得，不計入", "—"),
    mi=(0, "Verified", "10-Q 無非控制權益", Q3Q),
    sh=("=" + _I("sh_out") + "+" + _I("rsu") + "+" + _I("psu") + "+" + _I("opt_n") + "*MAX(0," + "1-" + _I("opt_k") + "/" + _I("px") + ")",
        "Derived", "評價日股數＝流通股 80.509＋未歸屬 RSU（全額）＋PSU（基準 0）＋選擇權庫藏股法（DCF 規格第 3 節）", "RSU 沒收率未揭露（未找到），全額計入；無可轉債、無 ASR"),
    fc_da=(0.004, 0.0058, 0.008, "Derived", "非 GAAP 營業利益已排除被併購無形資產攤銷，故只加回其餘折舊攤銷：FY2026（22.394−12.121＋融資使用權資產攤銷 3.974）÷2,463.8＝0.58%、FY2025（11.751−3.163＋3.974）÷2,006.4＝0.63%（10-K 與 Q4 FY26 新聞稿現金流量表；FY2024 融資使用權資產攤銷未取得）", "—"),
    fc_cx=(0.005, 0.0099, 0.018, "Derived", "資本支出＋融資租賃本金（公司 FCF 口徑）÷營收：FY2024（6.074＋5.483）÷1,683.0＝0.69%、FY2025（29.550＋6.179）÷2,006.4＝1.78%、FY2026（4.960＋7.539）÷2,463.8＝0.51%，三年平均 0.99%（現金流量表）；FY2025 含一次性設施支出", "—"),
    fc_cx_ss=(0.0075, "Assumed", "長期穩態：資本支出占營收略高於折舊（終值要求資本支出 ≥ 折舊×(1+g)；FY2030–FY2032 線性收斂）", "—"),
    fc_wc=(0.0016, "=Q!$F$@@WCRAT@@", 0.45, "Derived", "營運資金增加÷營收增量，正值＝流出（原則第 23 條）：現金流量表營運資產負債變動 FY2023 −74.5、FY2024 −149.0、FY2025 −200.3、FY2026 −0.7（流出為負）；FY2027 前九個月 +5.4（流入）；四年加前九個月合計 −419.1 ÷營收增量 2,062.3＝20.3%（基準，Q 頁；2026-12-24 滾入前九個月，前值 26.7% 只到 FY2026）；低案＝FY2026 單年 0.2%（遞延收入大幅流入 +112.4）；高案 45% 為假設（FY2024 37%、FY2025 62%）；遞延收入與遞延佣金變動大，單年比率不穩", "FY2022 以前未取得"),
)
FDROWS = FD.in_rows(PFD)
for tup in FDROWS:
    if tup[0] == "sec":
        ws.cell(r, 1, tup[1]).font = BOLD; r += 1; continue
    key, label, unit, lo, base, hi, tag, s1, s2 = tup
    IR[key] = r
    ws.cell(r, 1, key); ws.cell(r, 2, label); ws.cell(r, 3, unit)
    for col, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            c = ws.cell(r, col, v); c.font = BLUE
    ws.cell(r, 7, tag); ws.cell(r, 8, s1 + ("" if s2 in ("—", "") else "；" + s2)); ws.cell(r, 9, s2 if tag in ("Interested-party",) else "")
    for nm, colx in ((key, "E"), (key + "_lo", "D"), (key + "_hi", "F")):
        wb.defined_names[nm] = DefinedName(nm, attr_text=f"In!${colx}${r}")
    r += 1
# G12 補區間／豁免（fcff_dcf.in_rows 對 *_ss 與 inv_v 不給區間；此處在 In 頁補寫，不改共用工具）
for _k, _lo, _hi, _t in (("fc_da_ss", 0.004, 0.008, "區間（Assumed）：0.4%–0.8%，與近期 fc_da 區間同；基準＝近期值 0.58%（不收斂）"),
                         ("fc_cx_ss", 0.005, 0.0125, "區間（Assumed）：0.5%–1.25%；低端＝FY2026 單年 0.51%，高端＝FY2025 含一次性設施支出 1.78% 與穩態 0.75% 之間取 1.25%，下限不低於折舊")):
    _r = IR[_k]
    for _col, _v in ((4, _lo), (6, _hi)): wb["In"].cell(_r, _col, _v).font = BLUE
    wb["In"].cell(_r, 8).value = (wb["In"].cell(_r, 8).value or "") + "；" + _t
wb["In"].cell(IR["inv_v"], 8).value = (wb["In"].cell(IR["inv_v"], 8).value or "") + "；豁免區間：帳面值未取得，現金流量表投資流出 FY2026 9.188M（約 0.11 美元/股，不到現價 0.04%），區間對目標價影響低於 0.1 美元，不設區間；inv_k＝0 的 Sens 案例已涵蓋不計入"
SCK = {}
for _s in "ABC": pass
for pre, (label, unit, a, b, c_, tag, src, inc) in SC.items():
    for s, v in zip("ABC", (a, b, c_)):
        k = f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}"
        SCK.setdefault(pre, []).append(k)
        IR[k] = r
        if pre == "tp_w": wb.defined_names[k] = DefinedName(k, attr_text=f"In!$E${r}")
        ws.cell(r, 1, k); ws.cell(r, 2, f"情境 {s}：{label}"); ws.cell(r, 3, unit)
        ws.cell(r, 5, v).font = BLUE
        if pre == "sbc_v" and s != "B":   # 只有 B（Q 頁迴歸斜率）是 Derived；A、C 為假設區間端點
            ws.cell(r, 7, AS); ws.cell(r, 8, f"情境 {s}：{'樂觀 6%' if s == 'A' else '保守 15%'} 為假設（Assumed，非迴歸值；基準 B 為 Q 頁最近三點迴歸斜率 Derived）；Investor Day：SBC 占營收由 FY2023 的 30% 降至 FY2027 年初至今 20%（Interested-party，只作參照）"); ws.cell(r, 9, inc)
        else:
            ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
        r += 1
LAST_PARAM_ROW = max(v for k, v in IR.items() if not k.startswith(("U_w32_", "U_e32_", "U_mk_", "sbc_v_", "tp_w")))
r += 1
ws.cell(r, 1, "J. 情境驅動對照（純展示；A 樂觀／B 基準／C 保守）").font = BOLD
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A", "情境 B", "情境 C", "標記", "說明"], 1):
    ws.cell(r, j, h).font = BOLD
SCN_H = r
r += 1
SCN_ROWS = {}
for pre, key in (("U_w32", "scn_w32"), ("U_e32", "scn_e32"), ("U_mk", "scn_mk"), ("sbc_v", "scn_sbc_v"), ("tp_w", "scn_w")):
    ks = SCK[pre]
    ws.cell(r, 1, key); ws.cell(r, 2, SC[pre][0]); ws.cell(r, 3, SC[pre][1])
    for j, k in zip((4, 5, 6), ks):
        ws.cell(r, j, f"=E{IR[k]}")
    ws.cell(r, 7, "Derived"); ws.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；三情境並排，只引用上方輸入列")
    SCN_ROWS[key] = r
    r += 1


def I(key):
    return f"In!$E${IR[key]}"



# ---------------------------------------------------------------- Q 頁
YEARS = ["FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
YC = {y: "CDEFGHIJK"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2024", "FY2025", "FY2026"]
NF = "未找到"
Q = SH["Q"]
Q["A1"] = "Q 頁：公司法定申報與新聞稿的歷史數字（US$M；EPS 為美元）；FY2024–FY2026 為會計年度（1 月制，FY2026＝2025-02-01～2026-01-31）。每列單一標記；Interested-party 列有來源誘因。"
Q["A2"] = "非 GAAP 口徑為公司定義（排除股票薪酬與相關薪資稅、無形資產攤銷、重組與收購相關費用等）；非 GAAP 淨利採 20% 長期預估稅率；公司未揭露非 GAAP 稅前與稅額，下方「其他收入」與「稅額」為推算（Derived）。FY2024 融資使用權資產攤銷本次未讀到，標「未找到」。"
for j, h in enumerate(["指標", "FY2024", "FY2025", "FY2026", "單位", "來源", "標記", "來源誘因"], 1):
    Q.cell(3, j, h).font = BOLD
QR = {}
SBCSRC = "FY2024：" + PR24 + "（GAAP 到非 GAAP 調節表）；FY2025、FY2026：" + PR4
qdata = [
 ("sub", "Subscription revenue（訂閱營收）", 1627.326, 1943.864, 2385.977, "US$M", K26 + " 損益表與 MD&A", D0, ""),
 ("ps", "Services revenue（服務營收）", 55.685, 62.579, 77.820, "US$M", K26 + " 損益表", D0, ""),
 ("rev", "合併營收（公司揭露）", 1683.011, 2006.443, 2463.797, "US$M", K26 + " 損益表", D0, ""),
 ("atlas", "Atlas-related revenue（Atlas 相關營收；營收分類表）", 1105.351, 1405.184, 1807.866, "US$M", K26 + " Note 營收分類；FY2026／FY2025 亦見 " + PR4, D0, ""),
 ("ea", "Other subscription：MongoDB Enterprise Advanced and other（營收分類表）", 521.975, 538.680, 578.111, "US$M", K26 + " Note 營收分類", D0, ""),
 ("cogs_g", "GAAP 營業成本", 424.485, 535.296, 696.058, "US$M", K26 + " 損益表", D0, ""),
 ("gp_g", "GAAP 毛利", 1258.526, 1471.147, 1767.739, "US$M", K26 + " 損益表", D0, ""),
 ("opx_g", "GAAP 營業費用", 1492.258, 1687.211, 1904.707, "US$M", K26 + " 損益表", D0, ""),
 ("oi_g", "GAAP 營業利益（損失）", -233.732, -216.064, -136.968, "US$M", K26 + " 損益表", D0, ""),
 ("ni_g", "GAAP 淨利（損失）", -176.600, -129.072, -71.151, "US$M", K26 + " 損益表", D0, ""),
 ("eps_g", "GAAP 每股盈餘（US$；基本與稀釋相同）", -2.48, -1.73, -0.88, "US$", K26 + " 損益表", D0, ""),
 ("gp_n", "非 GAAP 毛利", 1297.779, 1516.019, 1833.848, "US$M", SBCSRC, IP, "公司定義之非 GAAP 數字"),
 ("opx_n", "非 GAAP 營業費用（S&M＋R&D＋G&A）", 1027.351, 1216.743, 1377.675, "US$M", SBCSRC + "；三項非 GAAP 費用相加（FY2024 604.044＋298.681＋124.626；FY2025 704.209＋359.502＋153.032；FY2026 782.962＋425.009＋169.704）", IP, "公司定義之非 GAAP 數字"),
 ("oi_n", "非 GAAP 營業利益", 270.428, 299.276, 456.173, "US$M", SBCSRC, IP, "公司定義之非 GAAP 數字"),
 ("ni_n", "非 GAAP 淨利", 274.194, 308.178, 430.810, "US$M", SBCSRC, IP, "公司定義之非 GAAP 數字（含 20% 長期稅率調整）"),
 ("eps_n", "非 GAAP 完全稀釋每股盈餘（US$；fully diluted）", 3.33, 3.66, 4.97, "US$", SBCSRC + "；FY2026 另列「非 GAAP 稀釋」5.29（不含部分稀釋股），本模型取完全稀釋口徑（與 Q2 FY27 指引口徑一致）", IP, "公司定義之非 GAAP 數字"),
 ("sh_n", "非 GAAP 完全稀釋加權股數（M）", 82.4, 84.1, 86.7, "M股", SBCSRC, IP, "公司定義之非 GAAP 數字"),
 ("sbc_cf", "股票薪酬（現金流量表）", 456.907, 493.940, 550.454, "US$M", K26 + " 現金流量表與 MD&A SBC 表", D0, ""),
 ("sbc", "股票薪酬及相關費用（非 GAAP 調節項：含雇主薪資稅與中國 SAR）", 493.588, 512.177, 574.373, "US$M", SBCSRC, IP, "公司定義之非 GAAP 調節項；模型 EBIT＝非 GAAP 營業利益−本列（薪資稅為現金成本，不加回）"),
 ("amort", "無形資產攤銷（非 GAAP 調節項）", 10.572, 3.163, 12.121, "US$M", SBCSRC, IP, "公司定義之非 GAAP 調節項"),
 ("da", "折舊與攤銷（現金流量表）", 18.939, 11.751, 22.394, "US$M", K26 + " 現金流量表；FY2024 取自 " + PR24, D0, ""),
 ("capex", "資本支出（購買不動產設備及其他資產＋融資租賃本金；公司自由現金流口徑）", 11.557, 35.729, 12.499, "US$M", "FY2024 6.074＋5.483；FY2025 29.550＋6.179；FY2026 4.960＋7.539（現金流量表，Derived）", DE, ""),
 ("fcf", "公司口徑自由現金流（營業現金流−資本支出−融資租賃本金）", 109.920, 114.462, 492.649, "US$M", SBCSRC, IP, "公司定義之非 GAAP 數字"),
 ("othn", "其他收入淨額（GAAP；主要為利息收入）", 70.216, 84.465, 81.277, "US$M", K26 + " 損益表；FY2024 取自 " + PR24, D0, ""),
 ("inti", "其中利息收入", 80.238, 95.687, 88.593, "US$M", K26 + " MD&A", D0, ""),
]
rr = 4
for key, lab, a, b, c_, unit, src, tag, inc in qdata:
    QR[key] = rr
    Q.cell(rr, 1, lab)
    for j, v in zip((2, 3, 4), (a, b, c_)):
        Q.cell(rr, j, v).font = BLUE
    Q.cell(rr, 5, unit); Q.cell(rr, 6, src); Q.cell(rr, 7, tag); Q.cell(rr, 8, inc)
    rr += 1
# 推算列
Q.cell(rr, 1, "其他收入（推算＝GAAP 其他收入淨額；假設非 GAAP 不調整此項）"); QR["oth"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['othn']}")
Q.cell(rr, 5, "US$M"); Q.cell(rr, 6, "由上列；公司非 GAAP 淨利另扣金融工具損益等小項，差異不影響推算稅率判讀"); Q.cell(rr, 7, DE); rr += 1
Q.cell(rr, 1, "非 GAAP 稅前（推算＝非 GAAP 營業利益＋其他收入）"); QR["ebt_n"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['oi_n']}+{col}{QR['oth']}")
Q.cell(rr, 5, "US$M"); Q.cell(rr, 6, "由上列相加"); Q.cell(rr, 7, DE); rr += 1
Q.cell(rr, 1, "非 GAAP 稅額（推算＝非 GAAP 稅前−非 GAAP 淨利）"); QR["tax_n"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['ebt_n']}-{col}{QR['ni_n']}")
Q.cell(rr, 5, "US$M"); Q.cell(rr, 6, "由上列相減；隱含稅率見下一列與 In 頁 tax"); Q.cell(rr, 7, DE); rr += 1
Q.cell(rr, 1, "非 GAAP 隱含稅率（稅額÷稅前）"); QR["tax_r"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['tax_n']}/{col}{QR['ebt_n']}")
Q.cell(rr, 5, "比例"); Q.cell(rr, 7, DE); rr += 1
Q.cell(rr, 1, "核對：Subscription＋Services−合併營收（應為 0）"); QR["chk"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['sub']}+{col}{QR['ps']}-{col}{QR['rev']}")
rr += 1
Q.cell(rr, 1, "核對：Atlas＋Other subscription−Subscription（應為 0）"); QR["chk_a"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['atlas']}+{col}{QR['ea']}-{col}{QR['sub']}")
rr += 1
Q.cell(rr, 1, "核對：非 GAAP 毛利−營業費用−營業利益（應為 0）"); QR["chk2"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['gp_n']}-{col}{QR['opx_n']}-{col}{QR['oi_n']}")
rr += 1
Q.cell(rr, 1, "核對：GAAP 營收−營業成本−毛利（應為 0）"); QR["chk3"] = rr
for j, col in zip((2, 3, 4), "BCD"): Q.cell(rr, j, f"={col}{QR['rev']}-{col}{QR['cogs_g']}-{col}{QR['gp_g']}")

# ---- LTM（Q4 FY26–Q3 FY27）＝FY2026＋9M FY27−9M FY26（US$M）
rr += 2
Q.cell(rr, 1, "LTM（Q4 FY26–Q3 FY27）＝FY2026＋9M FY27−9M FY26（US$M；公司新聞稿 Q3 FY27 的九個月欄）").font = BOLD; rr += 1
for j_, h in enumerate(["指標", "FY2026", "9M FY27", "9M FY26", "LTM", "來源", "標記"], 1): Q.cell(rr, j_, h).font = BOLD
rr += 1
LT = {}
for key, lab, v27, v26, fy in (("rev", "合併營收", 2241.091, 1768.725, "rev"), ("gp_n", "非 GAAP 毛利", 1680.894, 1309.145, "gp_n"), ("oi_n", "非 GAAP 營業利益", 470.028, 297.363, "oi_n"), ("sbc", "股票薪酬及相關費用（非 GAAP 調節項）", 420.126, 418.752, "sbc")):
    LT[key] = rr
    Q.cell(rr, 1, lab); Q.cell(rr, 2, f"=D{QR[fy]}"); Q.cell(rr, 3, v27).font = BLUE; Q.cell(rr, 4, v26).font = BLUE; Q.cell(rr, 5, f"=B{rr}+C{rr}-D{rr}")
    Q.cell(rr, 6, Q3PR + "（損益表與 GAAP 到非 GAAP 調節表九個月欄）"); Q.cell(rr, 7, IP if key != "rev" else D0); Q.cell(rr, 8, "公司定義之非 GAAP 數字" if key != "rev" else "")
    rr += 1
LT["sbc_adj"] = rr   # v0.3：LTM 股票薪酬加回一次性沖回，供迴歸使用
Q.cell(rr, 1, "股票薪酬及相關費用（加回前任執行長沒收獎勵的一次性沖回；供迴歸）"); Q.cell(rr, 5, f"=E{LT['sbc']}+In!$E${IR['sbc_oneoff']}"); Q.cell(rr, 6, "上一列＋In 頁 sbc_oneoff"); Q.cell(rr, 7, DE)
rr += 1

# ---- 規模經濟迴歸與營運資金比率（原則 G3 第 1、2 條）
rr += 1
Q.cell(rr, 1, "規模經濟迴歸（FY2022–FY2026 與 LTM 實績；營業費用與 SBC 及相關費用＝固定＋變動×營收；US$M；一期一列）").font = BOLD; rr += 1
RG = rr
for j_, h in enumerate(["期間", "營收", "非 GAAP 毛利", "非 GAAP 營業利益", "非 GAAP 營業費用（＝毛利−營業利益）", "股票薪酬及相關費用（非 GAAP 調節項）", "標記", "來源"], 1): Q.cell(rr, j_, h).font = BOLD
rr += 1
REG = [("FY2022", 873.782, 638.536, 12.512, 288.309, "FY2022：" + PR23 + "（FY2022 欄；非 GAAP 費用三項 359.268＋185.176＋81.580＝626.024）"),
       ("FY2023", 1284.040, 966.028, 61.974, 399.449, "FY2023：" + PR23 + "（FY2023 欄；非 GAAP 費用三項 546.383＋250.179＋107.492＝904.054）"),
       ("FY2024", None, None, None, None, "取自上方 Q 表（FY2024）"), ("FY2025", None, None, None, None, "取自上方 Q 表（FY2025）"), ("FY2026", None, None, None, None, "取自上方 Q 表（FY2026）"),
       ("LTM（Q4 FY26–Q3 FY27）", None, None, None, None, "取自上方 LTM 表")]
QG = {}
for n_, (lab, rv_, pg_, oi_, sb_, src_) in enumerate(REG):
    QG[n_] = rr
    Q.cell(rr, 1, lab)
    if rv_ is not None:
        for j_, v_ in zip((2, 3, 4, 6), (rv_, pg_, oi_, sb_)): Q.cell(rr, j_, v_).font = BLUE
        Q.cell(rr, 5, f"=C{rr}-D{rr}"); Q.cell(rr, 7, IP)
    elif n_ == 5:
        Q.cell(rr, 2, f"=E{LT['rev']}"); Q.cell(rr, 3, f"=E{LT['gp_n']}"); Q.cell(rr, 4, f"=E{LT['oi_n']}"); Q.cell(rr, 5, f"=C{rr}-D{rr}"); Q.cell(rr, 6, f"=E{LT['sbc_adj']}"); Q.cell(rr, 7, DE)
    else:
        col_ = "BCD"[n_ - 2]
        Q.cell(rr, 2, f"={col_}{QR['rev']}"); Q.cell(rr, 5, f"={col_}{QR['opx_n']}"); Q.cell(rr, 6, f"={col_}{QR['sbc']}")
        Q.cell(rr, 3, f"={col_}{QR['gp_n']}"); Q.cell(rr, 4, f"={col_}{QR['oi_n']}"); Q.cell(rr, 7, IP)
    Q.cell(rr, 8, src_)
    rr += 1
r_a, r_b, r_c, r_l = QG[0], QG[2], QG[3], QG[5]
rr += 1
RS = {}
for key, lab, f in (("opxv", "營業費用變動部分（最近三點＝FY2025、FY2026、LTM 的斜率；Sens 案例）", f"=SLOPE(E{r_c}:E{r_l},B{r_c}:B{r_l})"), ("opxa", "營業費用固定部分（最近三點截距；US$M；Sens 案例）", f"=INTERCEPT(E{r_c}:E{r_l},B{r_c}:B{r_l})"),
                    ("opxv6", "營業費用變動部分（六點全樣本斜率；基準）", f"=SLOPE(E{r_a}:E{r_l},B{r_a}:B{r_l})"), ("opxa6", "營業費用固定部分（六點全樣本截距；US$M；基準）", f"=INTERCEPT(E{r_a}:E{r_l},B{r_a}:B{r_l})"),
                    ("opxltm", "營業費用率（LTM；全期持平案用）", f"=E{r_l}/B{r_l}"),
                    ("sbcv", "SBC 及相關費用變動部分（最近三點斜率）", f"=SLOPE(F{r_c}:F{r_l},B{r_c}:B{r_l})"), ("sbca", "SBC 及相關費用固定部分（最近三點截距；US$M）", f"=INTERCEPT(F{r_c}:F{r_l},B{r_c}:B{r_l})"),
                    ("sbcv6", "SBC 及相關費用變動部分（六點全樣本斜率）", f"=SLOPE(F{r_a}:F{r_l},B{r_a}:B{r_l})"), ("sbca6", "SBC 及相關費用固定部分（六點全樣本截距；US$M）", f"=INTERCEPT(F{r_a}:F{r_l},B{r_a}:B{r_l})"),
                    ("sbcltm", "SBC 及相關費用占營收（LTM；全期持平案用）", f"=F{r_l}/B{r_l}")):
    RS[key] = rr; Q.cell(rr, 1, lab); Q.cell(rr, 2, f); Q.cell(rr, 7, DE); Q.cell(rr, 8, "迴歸（SLOPE／INTERCEPT）自上表；固定部分為成本結構的不隨營收項（規模經濟）"); rr += 1
rr += 1
Q.cell(rr, 1, "營運資金（現金流量表營運資產負債變動；現金流入為正，流出為負；原則第 23 條）").font = BOLD; rr += 1
WCR = rr
for j, h in enumerate(["指標", "FY2023", "FY2024", "FY2025", "FY2026", "四年加 9M FY27 合計", "標記", "來源", "9M FY27"], 1): Q.cell(rr, j, h).font = BOLD
rr += 1
Q.cell(rr, 1, "營運資產負債變動合計（現金流入為正；US$M）")
for j, v in zip((2, 3, 4, 5), (-74.470, -148.976, -200.315, -0.747)): Q.cell(rr, j, v).font = BLUE
Q.cell(rr, 9, 5.366).font = BLUE   # 9M FY27：16.284−27.446＋9.058−29.658＋39.615＋42.604−8.109−33.669−3.313（Q3 FY27 新聞稿現金流量表，九項相加）
Q.cell(rr, 6, f"=SUM(B{rr}:E{rr})+I{rr}")
Q.cell(rr, 8, "9M FY27：" + Q3PR + "（現金流量表九項相加）；FY2023、FY2024：" + PR24 + "（Changes in operating assets and liabilities 九項相加）；FY2025、FY2026：" + PR4 + "（同）"); Q.cell(rr, 7, DE); WC1 = rr; rr += 1
Q.cell(rr, 1, "營收增量（US$M）")
Q.cell(rr, 2, f"=B{QG[1]}-B{QG[0]}"); Q.cell(rr, 3, f"=B{QR['rev']}-B{QG[1]}"); Q.cell(rr, 4, f"=C{QR['rev']}-B{QR['rev']}"); Q.cell(rr, 5, f"=D{QR['rev']}-C{QR['rev']}"); Q.cell(rr, 9, f"=C{LT['rev']}-D{LT['rev']}"); Q.cell(rr, 6, f"=SUM(B{rr}:E{rr})+I{rr}"); Q.cell(rr, 7, DE); rr += 1
Q.cell(rr, 1, "營運資金增加÷營收增量（正值＝流出）")
for j, col in zip((2, 3, 4, 5, 6, 9), "BCDEFI"): Q.cell(rr, j, f"=-{col}{WC1}/{col}{WC1+1}")
Q.cell(rr, 7, DE); WCRAT = rr; rr += 1
Q.cell(rr, 1, "其中遞延收入變動（現金流入為正；US$M）")
for j, v in zip((2, 3, 4, 5), (85.759, -82.411, -16.362, 112.366)): Q.cell(rr, j, v).font = BLUE
Q.cell(rr, 8, PR24 + "；" + PR4); Q.cell(rr, 7, D0); rr += 1
Q.cell(rr, 1, "其中遞延佣金變動（現金流入為正；US$M）")
for j, v in zip((2, 3, 4, 5), (-49.077, -41.830, -69.127, -9.791)): Q.cell(rr, j, v).font = BLUE
Q.cell(rr, 8, PR24 + "；" + PR4); Q.cell(rr, 7, D0); rr += 1
Q.cell(rr, 1, "核對：In 頁 fc_wc 基準 − 四年加 9M FY27 合計比率（應為 0；容許四捨五入 0.001）"); Q.cell(rr, 6, f"=ROUND(In!$E${IR['fc_wc']}-F{WCRAT},3)"); WCCK = rr; rr += 1


def QH(key, y):
    return f"Q!${'BCD'[HIST.index(y)]}${QR[key]}"

# ---------------------------------------------------------------- Seg 頁
S = SH["Seg"]
S["A1"] = "命題模組（原型 U：按用量計價（Atlas）＋授權訂閱（EA））：Atlas-related 營收＝核心 Atlas 消耗＋AI 工作負載。AI 工作負載＝基準消耗 B×代理工作負載乘數 w＋AI 功能轉售（呼叫數 j×每次推論成本×(1＋轉售加成 U_mk)）；侵蝕＝B×被替代比例 e；推論成本＝B×j×每次成功呼叫市場價（Tokenomics v22.0 任務 2「推理聊天」，作為嵌入／重排序呼叫成本的上界代理）。AI 淨效果＝AI 營收增量−核心侵蝕−推論成本。EA and other（授權訂閱）與 Services 為獨立營收線，不受 AI 命題變數驅動。"
S["A2"] = "FY2027 為前九個月實績（Q1–Q3）加 Q4 假設，三情境共用營收錨點；情境分化自 FY2028 起（w、e、轉售加成、SBC 占比）。變數名稱與 software_ai/unit_economics 一致；後續版本改讀 unit_economics。基準消耗 B 是「沒有 AI 工作負載與替代時」的 Atlas 消耗路徑，FY2027 由錨點反解。"
S["A4"] = "Tokenomics v22.0 任務 2「推理聊天」每次成功呼叫的成本（US$/次；2026 快照；市場價＝逐類 token×OpenAI 有效單價÷成功率；全成本＝總 token÷成功率×IF_FullCost（VR200 基準），只作量級對照）"
S["A5"] = "層級"; S["B5"] = "市場價（US$/次）"; S["C5"] = "全成本對照（US$/次）"
for i, t in enumerate(TIERS):
    rw = 6 + i
    S.cell(rw, 1, f"{i+1} {t}")
    S.cell(rw, 2, f"=({I('IF_TaskTokFresh')}*{I('IF_PriceFresh_'+t)}+{I('IF_TaskTokCached')}*{I('IF_PriceCached_'+t)}+{I('IF_TaskTokDec')}*{I('IF_PriceOut_'+t)})/1000000/{I('IF_TaskSucc_'+t)}")
    S.cell(rw, 3, f"=({I('IF_TaskTokFresh')}+{I('IF_TaskTokCached')}+{I('IF_TaskTokDec')})/1000000/{I('IF_TaskSucc_'+t)}*{I('IF_FullCost_'+t)}")
S["A10"] = "所選層級（U_tier）"; S["B10"] = f"=INDEX(B6:B9,{I('U_tier')})"; S["C10"] = f"=INDEX(C6:C9,{I('U_tier')})"
S["A12"] = "FY2027 營收錨點（Q1、Q2、Q3 實績；Q4 為假設；公司指引不進基準，只在 Recon 對照）"
for j, h in enumerate(["Q1A", "Q2A", "Q3A", "Q4E", "FY2027E"], 2): S.cell(12, j, h)
S["A13"] = "Atlas-related 營收（US$M）"
S["B13"] = f"={I('q1a')}"; S["C13"] = f"={I('q2a')}"; S["D13"] = f"={I('q3a')}"; S["E13"] = f"=D13*(1+{I('q4g')})"; S["F13"] = "=SUM(B13:E13)"
S["A14"] = "EA and other 營收（US$M；Q4＝FY2026 Q4×(1＋Q4 年增)）"
S["B14"] = f"={I('q1e')}"; S["C14"] = f"={I('q2e')}"; S["D14"] = f"={I('q3e')}"; S["E14"] = f"={I('q4e26')}*(1+{I('ea_q4g')})"; S["F14"] = "=SUM(B14:E14)"
S["A15"] = "Services 營收（US$M；下半年合計＝上半年×比值，Q4＝下半年合計−Q3 實績）"
S["B15"] = f"={I('q1s')}"; S["C15"] = f"={I('q2s')}"; S["D15"] = f"={I('q3s')}"; S["E15"] = f"=(B15+C15)*{I('ps_h2r')}-D15"; S["F15"] = "=SUM(B15:E15)"
S["A16"] = "合併營收（US$M）"
for c_ in "BCDEF": S[f"{c_}16"] = f"={c_}13+{c_}14+{c_}15"
SEGLAB = ["n", "gb", "gea", "B", "w", "e", "j", "pxidx", "cps", "infc", "resale", "wl", "air", "eros", "core", "atlas", "ea", "sub", "ps", "rev", "net", "aish", "inf_full", "gm0n", "cogsx", "pgm", "chk1", "chk2"]
LABS = {"n": "年數（FY2027＝0）", "gb": "基準消耗年增（AI 前）", "gea": "EA and other 年增", "B": "基準消耗 B（AI 前的 Atlas 消耗路徑；US$M）", "w": "代理工作負載乘數 w", "e": "工作負載被替代比例 e", "j": "AI 功能呼叫數 j（次/美元）",
        "pxidx": "路徑指數（ovh×((1+g_px)(1+g_tok))^n）", "cps": "每次成功呼叫推論成本（市場價；US$）", "infc": "推論成本（市場價；US$M）", "resale": "AI 功能轉售營收（推論成本×(1＋U_mk)）",
        "wl": "代理工作負載營收（B×w）", "air": "AI 營收增量（命題子列；工作負載＋轉售）", "eros": "核心侵蝕（B×e）", "core": "核心 Atlas 消耗（命題子列；B−侵蝕）", "atlas": "Atlas-related revenue",
        "ea": "MongoDB Enterprise Advanced and other", "sub": "Subscription revenue（Atlas＋EA and other）",
        "ps": "Services revenue", "rev": "合併營收", "net": "AI 淨效果（AI 營收增量−核心侵蝕−推論成本）", "aish": "AI 營收占 Atlas-related 營收",
        "inf_full": "對照：以全成本計的推論成本（不進模型；量級對照）", "gm0n": "核心訂閱毛利率（U_gm0＋逐年變化）", "cogsx": "訂閱營業成本：核心、工作負載與 EA（不含推論；US$M）", "pgm": "訂閱毛利率（非 GAAP）",
        "chk1": "檢查：核心 Atlas 消耗＋AI 營收增量−Atlas-related 營收", "chk2": "檢查：訂閱營收＋服務營收−合併營收"}
SR = {}
BLK0 = 18
for si, s in enumerate("ABC"):
    r0 = BLK0 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{ {'A':'樂觀：AI 工作負載高、被替代低、轉售加成高','B':'基準','C':'保守：AI 工作負載低、被替代高、轉售加成低'}[s] }）").font = BOLD
    rows = {k: r0 + 2 + i for i, k in enumerate(SEGLAB)}
    SR[s] = rows | {"hdr": r0 + 1}
    for y, c in YC.items():
        S[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); S[f"{c}{r0+1}"].font = BOLD
    S.cell(r0 + 1, 1, "US$M 除另註")
    for k, rw in rows.items(): S.cell(rw, 1, LABS[k])
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        Pv = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            S[R("atlas")] = f"={QH('atlas', y)}"; S[R("ea")] = f"={QH('ea', y)}"; S[R("sub")] = f"={R('atlas')}+{R('ea')}"
            S[R("ps")] = f"={QH('ps', y)}"; S[R("rev")] = f"={QH('rev', y)}"
            S[R("chk2")] = f"={R('sub')}+{R('ps')}-{R('rev')}"
            for k in ("B", "w", "e", "j", "core", "air", "eros", "net"): S[R(k)] = "未找到（AI 營收未單列）" if k in ("air", "core") else None
            continue
        n = YEARS.index(y) - 3
        S[R("n")] = n
        S[R("w")] = f"={I('U_w26')}+({I('U_w32_'+s)}-{I('U_w26')})*{R('n')}/5"
        S[R("e")] = f"={I('U_e26')}+({I('U_e32_'+s)}-{I('U_e26')})*{R('n')}/5"
        S[R("j")] = f"={I('U_j26')}+({I('U_j32')}-{I('U_j26')})*{R('n')}/5"
        S[R("pxidx")] = f"={I('ovh')}*((1+{I('g_px')})*(1+{I('g_tok')}))^{R('n')}"
        S[R("cps")] = f"=$B$10*{R('pxidx')}"
        if y == "FY2027":
            S[R("B")] = f"=$F$13/(1+{R('w')}-{R('e')}+{R('j')}*{R('cps')}*(1+{I('U_mk_'+s)}))"
            S[R("ea")] = "=$F$14"
            S[R("ps")] = "=$F$15"
        else:
            S[R("gb")] = f"={I('g_b28')}+({I('g_b32')}-{I('g_b28')})*({R('n')}-1)/4"
            S[R("gea")] = f"={I('g_ea28')}+({I('g_ea32')}-{I('g_ea28')})*({R('n')}-1)/4"
            S[R("B")] = f"={Pv('B')}*(1+{R('gb')})"
            S[R("ea")] = f"={Pv('ea')}*(1+{R('gea')})"
            S[R("ps")] = f"={Pv('ps')}*(1+{I('ps_g')})"
        S[R("infc")] = f"={R('B')}*{R('j')}*{R('cps')}"
        S[R("resale")] = f"={R('infc')}*(1+{I('U_mk_'+s)})*((1+{I('g_px_rs')})/(1+{I('g_px')}))^{R('n')}"
        S[R("wl")] = f"={R('B')}*{R('w')}"
        S[R("air")] = f"={R('wl')}+{R('resale')}"
        S[R("eros")] = f"={R('B')}*{R('e')}"
        S[R("core")] = f"={R('B')}-{R('eros')}"
        S[R("atlas")] = f"={R('core')}+{R('air')}"
        S[R("sub")] = f"={R('atlas')}+{R('ea')}"
        S[R("rev")] = f"={R('sub')}+{R('ps')}"
        S[R("net")] = f"={R('air')}-{R('eros')}-{R('infc')}"
        S[R("aish")] = f"={R('air')}/{R('atlas')}"
        S[R("inf_full")] = f"={R('B')}*{R('j')}*$C$10*((1+{I('g_tok')})^{R('n')})*{I('ovh')}"
        S[R("gm0n")] = f"={I('U_gm0')}+{I('gm_dr')}*{R('n')}"
        S[R("cogsx")] = f"=({R('B')}*(1+{R('w')}-{R('e')})+{R('ea')})*(1-{R('gm0n')})"
        S[R("pgm")] = f"=1-({R('cogsx')}+{R('infc')})/{R('sub')}"
        S[R("chk1")] = f"={R('core')}+{R('air')}-{R('atlas')}"
        S[R("chk2")] = f"={R('sub')}+{R('ps')}-{R('rev')}"
SEG_END = BLK0 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：推論成本只讀 Tokenomics v22.0 快照（市場價）；未來單價路徑 g_px 待 AI供應鏈 登錄（Assumed 區間）；Tokenomics 無嵌入／重排序任務價格（待 AI供應鏈 登錄）。全成本為「模型商自己做這件事的成本下限」對照，不進損益。EA 毛利率高於 Atlas，但兩者毛利未分開揭露（未找到），本模型以合併訂閱毛利率處理，Atlas 占比變化只在 Sens（gm_dr）。").font = BOLD

# ---------------------------------------------------------------- PL 頁
P = SH["PL"]
P["A1"] = "損益表（非 GAAP 口徑，公司與賣方共識的口徑；單一營運分部）：營收列取公司固定揭露的 Subscription revenue（含 Atlas-related 與 Enterprise Advanced and other）與 Services revenue；命題子列為核心 Atlas 消耗與 AI 工作負載營收。US$M。"
P["A2"] = "非 GAAP 排除股票薪酬與相關薪資稅、無形資產攤銷等。DCF 的 EBIT＝非 GAAP 營業利益−股票薪酬（SBC 不加回；非 GAAP→FCFF 橋接見各情境區塊）。GAAP 營業利益與 EPS 為參考列（本版 GAAP 預測為近似，不進估值）。FY2024A–FY2026A 取自 Q 頁。FY2027E 毛利與營業費用＝前九個月實績（Q 頁 LTM 表 9M FY27 欄）＋Q4 預測（Q4 毛利＝Q4 營收×模型毛利率；Q4 營業費用＝固定部分四分之一＋變動部分×Q4 營收），FY2028E 起為年度公式。"
PLB = ["rev", "cogs", "gp", "opex", "oi", "sbc", "ebit", "da", "capex", "nopat", "dwc", "fcff", "oth", "ebt", "taxx", "ni", "shs", "eps", "gaap_oi", "fcf_co"]
PLL = {"rev": "營收", "cogs": "營業成本（非 GAAP）", "gp": "毛利（非 GAAP）", "opex": "營業費用（非 GAAP）", "oi": "營業利益（非 GAAP）", "sbc": "股票薪酬",
       "ebit": "DCF 的 EBIT（非 GAAP 營業利益−股票薪酬）", "da": "折舊與攤銷", "capex": "資本支出", "nopat": "NOPAT（EBIT×(1−稅率)；取自 DCF 頁）",
       "dwc": "營運資金增加（負值＝流入；取自 DCF 頁）", "fcff": "無槓桿自由現金流 FCFF（取自 DCF 頁）", "oth": "其他收入（利息等；非 GAAP）", "ebt": "稅前（非 GAAP）", "taxx": "所得稅（非 GAAP）",
       "ni": "淨利（非 GAAP）", "shs": "稀釋股數（M；非 GAAP）", "eps": "EPS（非 GAAP 稀釋，美元）", "gaap_oi": "參考：GAAP 營業利益（近似＝非 GAAP 營業利益−SBC−其他調整）", "fcf_co": "參考：公司口徑自由現金流（FCFF＋SBC＋稅後其他收入－虧損期稅盾）"}
PR = {}
BASE0 = 70
for si, s in enumerate("ABC"):
    r0 = BASE0 + si * (len(PLB) + 4)
    P.cell(r0, 1, f"情境 {s} 損益與現金流").font = BOLD
    for y, c in YC.items():
        P[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); P[f"{c}{r0+1}"].font = BOLD
    rows = {k: r0 + 2 + i for i, k in enumerate(PLB)}
    PR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items(): P.cell(rw, 1, f"情境 {s}｜{PLL[k]}")
    sr = SR[s]
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        Pv = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            P[R("rev")] = f"={QH('rev', y)}"; P[R("gp")] = f"={QH('gp_n', y)}"; P[R("cogs")] = f"={R('rev')}-{R('gp')}"
            P[R("opex")] = f"={QH('opx_n', y)}"; P[R("oi")] = f"={QH('oi_n', y)}"; P[R("sbc")] = f"={QH('sbc', y)}"
            P[R("ebit")] = f"={R('oi')}-{R('sbc')}"
            P[R("da")] = f"={QH('da', y)}"; P[R("capex")] = f"={QH('capex', y)}"
            P[R("oth")] = f"={QH('oth', y)}"; P[R("ebt")] = f"={QH('ebt_n', y)}"; P[R("taxx")] = f"={QH('tax_n', y)}"; P[R("ni")] = f"={QH('ni_n', y)}"
            P[R("shs")] = f"={QH('sh_n', y)}"; P[R("eps")] = f"={QH('eps_n', y)}"; P[R("gaap_oi")] = f"={QH('oi_g', y)}"
            continue
        n = YEARS.index(y) - 3
        P[R("rev")] = f"=Seg!{c}{sr['rev']}"
        P[R("cogs")] = f"=Seg!{c}{sr['cogsx']}+Seg!{c}{sr['infc']}+Seg!{c}{sr['ps']}*(1-{I('gm_ps')})"
        P[R("gp")] = f"={R('rev')}-{R('cogs')}"
        P[R("opex")] = f"={I('opx_a')}+{I('opx_v')}*{R('rev')}"
        if y == "FY2027":   # 前九個月實績＋Q4 預測（Q 頁 LTM 表的 9M FY27 欄；Q4 固定部分取年度的四分之一）
            _mcogs = f"(Seg!{c}{sr['cogsx']}+Seg!{c}{sr['infc']}+Seg!{c}{sr['ps']}*(1-{I('gm_ps')}))"
            P[R("gp")] = f"=Q!$C${LT['gp_n']}+({R('rev')}-Q!$C${LT['rev']})*(1-{_mcogs}/{R('rev')})"
            P[R("cogs")] = f"={R('rev')}-{R('gp')}"
            P[R("opex")] = f"=(Q!$C${LT['gp_n']}-Q!$C${LT['oi_n']})+{I('opx_a')}/4+{I('opx_v')}*({R('rev')}-Q!$C${LT['rev']})"
        P[R("oi")] = f"={R('gp')}-{R('opex')}"
        P[R("sbc")] = f"=({I('sbc_a')}+{I('sbc_v_B')}*$F{rows['rev']})+{I('sbc_v_'+s)}*({R('rev')}-$F{rows['rev']})"
        P[R("ebit")] = f"={R('oi')}-{R('sbc')}"
        P[R("da")] = f"={R('rev')}*({I('fc_da')}+({I('fc_da_ss')}-{I('fc_da')})*MAX(0,{n}-2)/3)"
        P[R("capex")] = f"={R('rev')}*({I('fc_cx')}+({I('fc_cx_ss')}-{I('fc_cx')})*MAX(0,{n}-2)/3)"
        P[R("oth")] = f"={I('yld')}*{I('cash_v')}"
        P[R("ebt")] = f"={R('oi')}+{R('oth')}"
        P[R("taxx")] = f"={R('ebt')}*{I('tax')}"
        P[R("ni")] = f"={R('ebt')}-{R('taxx')}"
        P[R("shs")] = f"={I('sh_ng')}" if y == "FY2027" else f"={Pv('shs')}*(1+{I('sh_g')})"
        P[R("eps")] = f"={R('ni')}/{R('shs')}"
        P[R("gaap_oi")] = f"={R('oi')}-{R('sbc')}-{I('gaap_adj')}*{R('rev')}"
        P[R("fcf_co")] = f"={R('fcff')}+{R('sbc')}+{R('oth')}*(1-{I('tax')})+MIN({R('ebit')},0)*tax_w"
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（非 GAAP 稀釋，美元）", "淨利年增率"]
P.cell(4, 1, "標準損益表（非 GAAP；US$M，EPS 為美元；情境 B）：FY2024A–FY2026A 實績、FY2027E–FY2032E 預測").font = BOLD
for y, c in YC.items():
    P[f"{c}5"] = y + ("A" if y in HIST else "E"); P[f"{c}5"].font = BOLD
P.cell(5, 1, "項目")
STR = {nm: 6 + i for i, nm in enumerate(STD)}
for nm, rw in STR.items(): P.cell(rw, 1, nm)
for y, c in YC.items():
    p = chr(ord(c) - 1)
    ref = lambda k: f"{c}{b[k]}"
    P[f"{c}{STR['營收']}"] = f"={ref('rev')}"
    P[f"{c}{STR['營收年增率']}"] = f"={c}{STR['營收']}/{p}{STR['營收']}-1" if y != "FY2024" else f"=Q!B{QR['rev']}/Q!B{QG[1]}-1"
    P[f"{c}{STR['營業成本']}"] = f"={ref('cogs')}"
    P[f"{c}{STR['毛利']}"] = f"={ref('gp')}"
    P[f"{c}{STR['毛利率']}"] = f"={c}{STR['毛利']}/{c}{STR['營收']}"
    P[f"{c}{STR['營業費用']}"] = f"={ref('opex')}"
    P[f"{c}{STR['營業利益']}"] = f"={ref('oi')}"
    P[f"{c}{STR['營業利益率']}"] = f"={c}{STR['營業利益']}/{c}{STR['營收']}"
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"
    P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"
    P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni')}"
    P[f"{c}{STR['淨利率']}"] = f"={c}{STR['稅後淨利']}/{c}{STR['營收']}"
    P[f"{c}{STR['EPS（非 GAAP 稀釋，美元）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f"={c}{STR['稅後淨利']}/{p}{STR['稅後淨利']}-1" if y != "FY2024" else "未找到"
P[f"A{STR['淨利年增率']+1}"] = "非 GAAP 稅前、稅額與其他收入的歷史值為推算（公司未揭露；見 Q 頁）。FY2024 營收年增率分母為 FY2023 營收（Q 頁迴歸表 FY2023 列；Q4 FY23 新聞稿）。GAAP 參考列見下。"
# GAAP 參考列
GR0 = STR["淨利年增率"] + 3
P.cell(GR0 - 1, 1, "參考：GAAP 與股票薪酬（GAAP 預測為近似，不進估值）").font = BOLD
P.cell(GR0, 1, "GAAP 營業利益（損失）"); P.cell(GR0 + 1, 1, "股票薪酬"); P.cell(GR0 + 2, 1, "GAAP 營業利益率"); P.cell(GR0 + 3, 1, "公司口徑自由現金流（FY2027E 起為模型值）"); P.cell(GR0 + 4, 1, "公司口徑自由現金流率")
for y, c in YC.items():
    P[f"{c}{GR0}"] = f"={c}{b['gaap_oi']}"; P[f"{c}{GR0+1}"] = f"={c}{b['sbc']}"; P[f"{c}{GR0+2}"] = f"={c}{GR0}/{c}{STR['營收']}"
    P[f"{c}{GR0+3}"] = f"={QH('fcf', y)}" if y in HIST else f"={c}{b['fcf_co']}"
    P[f"{c}{GR0+4}"] = f"={c}{GR0+3}/{c}{STR['營收']}"
P.cell(GR0 - 2, 1, None)
SEGROW0 = GR0 + 7
P.cell(SEGROW0 - 1, 1, "分部營收（情境 B；單一營運分部下的固定揭露營收線與命題子列）").font = BOLD
SEGP = {"營收合計（單一營運分部）": "rev", "Subscription revenue": "sub", "Atlas-related revenue": "atlas", "MongoDB Enterprise Advanced and other": "ea", "Services revenue": "ps", "核心 Atlas 消耗（命題子列）": "core", "AI 工作負載營收（命題子列）": "air"}
SPR = {}
for i, (lab, k) in enumerate(SEGP.items()):
    rw = SEGROW0 + i; SPR[lab] = rw
    P.cell(rw, 1, lab)
    for y, c in YC.items():
        if y in HIST and k in ("core", "air"): P[f"{c}{rw}"] = "未找到"
        elif y in HIST and k == "rev": P[f"{c}{rw}"] = f"={QH('rev', y)}"
        else: P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
CK = SEGROW0 + len(SEGP) + 2
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
P.cell(CK, 1, "檢查：分部合計 − 合併營收")
P.cell(CK + 1, 1, "檢查：核心 Atlas 消耗＋AI 營收增量 − Atlas-related revenue（三情境）")
P.cell(CK + 2, 1, "檢查：分部合計 − 公司揭露合併營收（歷史年度；實績期）")
P.cell(CK + 3, 1, "檢查：營收 − 營業成本 − 毛利（FY2024A–FY2032E）")
for y, c in YC.items():
    P[f"{c}{CK}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['sub']}+Seg!{c}{SR[s]['ps']}-Seg!{c}{SR[s]['rev']})" for s in "ABC") + ")"
    if y in HIST:
        P[f"{c}{CK+1}"] = 0
        P[f"{c}{CK+2}"] = f"=ABS({c}{SPR['Subscription revenue']}+{c}{SPR['Services revenue']}-{QH('rev', y)})"
    else:
        P[f"{c}{CK+1}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk1']})" for s in "ABC") + ")"
        P[f"{c}{CK+2}"] = 0
    P[f"{c}{CK+3}"] = f"=ABS({c}{STR['營收']}-{c}{STR['營業成本']}-{c}{STR['毛利']})"

# ---------------------------------------------------------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = "DCF（FCFF 標準規格；tools/fcff_dcf.py）：明確期 FY2027E 剩餘期間～FY2032E；永續價值＝NOPAT×(1+g)×(1−g÷RONIC)÷(WACC−g)；期中折現；評價日＝股價基準日。三情境各算一次。EBIT 已扣股票薪酬（SBC 不加回）。"
Dp["A2"] = "non-GAAP→FCFF 橋接：非 GAAP 營業利益−SBC＝EBIT；EBIT 稅後＋折舊攤銷−資本支出−營運資金增加＝FCFF（遞延收入增加為現金流入，fc_wc 為負值）；公司口徑自由現金流（PL 頁）＝FCFF＋SBC＋稅後其他收入。折舊與資本支出取 PL 頁（FY2027–FY2029 為近期比例，FY2030–FY2032 線性收斂到穩態比例 fc_da_ss／fc_cx_ss）。"
DYR = [2027, 2028, 2029, 2030, 2031, 2032]
DPATHS = []
for s in "ABC":
    pr = PR[s]
    DPATHS.append(dict(name=s, label=f"情境 {s}", rev={y: f"PL!{YC['FY'+str(y)]}{pr['rev']}" for y in DYR}, rev0=f"PL!E{pr['rev']}",
                       ebit={y: f"PL!{YC['FY'+str(y)]}{pr['ebit']}" for y in DYR}, tax={y: "tax_w" for y in DYR},
                       da={y: f"PL!{YC['FY'+str(y)]}{pr['da']}" for y in DYR}, cx={y: f"PL!{YC['FY'+str(y)]}{pr['capex']}" for y in DYR}))
FRAC0 = (datetime.date(2027, 1, 31) - PX_DATE).days / 365   # 股價基準日 → 2027-01-31（FY2027 年底）；讀現價日，不寫死
FDR = FD.write_detail(Dp, 4, DPATHS, DYR, FRAC0)
DCOL = FDR["col"]
# FY2027 的營運資金增加＝前九個月實績（Q 頁）＋第四季營收年增量 × fc_wc；整年套比率會把已經實現的流入改寫成流出
for s in "ABC":
    _r27 = FDR["paths"][s]
    Dp[f"{DCOL[2027]}{_r27['dwc']}"] = f"=-Q!$I${WC1}+fc_wc*({DCOL[2027]}{_r27['drev']}-Q!$I${WC1 + 1})"
for s in "ABC":
    pr = PR[s]; D = FDR["paths"][s]
    for y in ("FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"):
        c = YC[y]; dc = DCOL[int(y[2:])]
        P[f"{c}{pr['nopat']}"] = f"=DCF!{dc}{D['nopat']}"; P[f"{c}{pr['dwc']}"] = f"=DCF!{dc}{D['dwc']}"; P[f"{c}{pr['fcff']}"] = f"=DCF!{dc}{D['fcff']}"

# ---------------------------------------------------------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "val_rec", "gate", "gate_use", "gate_res", "rec", "tp_ref", "alt_h", "alt_cur", "alt_lo", "alt_hi", "alt_dil", "sp1", "wh", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "ndebt", "netcash", "sh", "dps", "sp3", "sumh", "pvx", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "ntm", "mult", "eqc", "comp12", "sp5", "scenh", "wa", "wb", "wc", "chk_w", "dec_h", "dec_gap", "dec_sbc", "dec_nc", "dec_rr", "dec_res", "rerate",
         "sp6", "cu_h", "cu1", "cu2", "cu3", "cu4", "cu5", "cu_med", "cu_own", "cu_db", "cu_pe", "rmx"]
for i, k in enumerate(vrows): VR[k] = 1 + i
V.cell(VR["intro"], 1, "估值：DCF（FCFF；EBIT 已扣股票薪酬）與 Comparable（同業現價 P/S 中位×rel_mult×目標時點 TTM 營收）加權；目標價為 12 個月後（評價日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "Comparable 主腿＝同業現價中位 P/S（市值÷TTM 營收，與 rel_mult 的 P/S 相對值同為 TTM 口徑）× rel_mult × 目標時點 TTM 營收 ÷ 基本流通股數；同業與本公司 P/S 皆為股權口徑（市值÷TTM 營收）。")
V.cell(VR["cap"], 1, "結論（情境加權）").font = BOLD
def vrow(k, label, b=None, c=None, d=None, e=None):
    r_ = VR[k]; V.cell(r_, 1, label)
    for col, v in zip("BCDE", (b, c, d, e)):
        if v is not None: V[f"{col}{r_}"] = v
vrow("px", "現價（US$）", f"={I('px')}")
vrow("px_date", "股價基準日", f"={I('px_date')}"); V[f"B{VR['px_date']}"].number_format = "yyyy-mm-dd"
vrow("tp_date", "目標時點（股價基準日＋12 個月）", f"=EDATE({I('px_date')},12)"); V[f"B{VR['tp_date']}"].number_format = "yyyy-mm-dd"
wr = lambda s: I("tp_w" + s)
vrow("dcf_tp", "DCF 目標價（情境加權；US$）", f"={wr('A')}*C{VR['dcf12']}+{wr('B')}*D{VR['dcf12']}+{wr('C')}*E{VR['dcf12']}")
vrow("comp_tp", "Comparable 目標價（情境加權；US$）", f"={wr('A')}*C{VR['comp12']}+{wr('B')}*D{VR['comp12']}+{wr('C')}*E{VR['comp12']}")
vrow("tp", "加權目標價（DCF 與 Comparable 加權；US$）", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
vrow("up", "上檔空間（相對現價）", f"=B{VR['tp']}/B{VR['px']}-1")
vrow("val_rec", "估值評等（只看上檔空間）", f'=IF(B{VR["up"]}>0.5,"強力買進",IF(B{VR["up"]}>0.25,"買進",IF(B{VR["up"]}>=-0.25,"中立",IF(B{VR["up"]}>=-0.5,"放空","強力放空"))))')
gsum = lambda s_: f"Q!$D${QR['fcf']}+SUM(PL!F{PR[s_]['fcf_co']}:I{PR[s_]['fcf_co']})"
vrow("gate", "收支關卡（FY2026–FY2030 公司口徑自由現金流合計，未扣股利因無股利；情境 A／B／C；US$M）", None, f"={gsum('A')}", f"={gsum('B')}", f"={gsum('C')}")
vrow("gate_use", "入不敷出判定用（情境 B 期間合計；US$M）", f"=D{VR['gate']}")
vrow("gate_res", "入不敷出判定", f'=IF(B{VR["gate_use"]}<0,"不通過（入不敷出）","通過")')
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate_use"]}<0,OR(B{VR["val_rec"]}="買進",B{VR["val_rec"]}="強力買進")),"收支不足",B{VR["val_rec"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
# v0.3 並列結果：兩個方法選擇各自會讓評等不同，數值與評等一律由公式算
_rate = lambda c_: f'=IF({c_}>0.5,"強力買進",IF({c_}>0.25,"買進",IF({c_}>=-0.25,"中立",IF({c_}>=-0.5,"放空","強力放空"))))'
def alt_row(k_, lab_, cmp_):
    r_ = VR[k_]; V.cell(r_, 1, lab_)
    V[f"B{r_}"] = f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*({cmp_})"; V[f"C{r_}"] = f"=B{r_}/B{VR['px']}-1"; V[f"D{r_}"] = _rate(f"C{r_}")
V.cell(VR["alt_h"], 1, "並列結果：換一種做法的加權目標價（欄：目標價、上檔空間、評等；不進主結果）").font = BOLD
alt_row("alt_cur", "對照：相對倍數維持現況（自身 P/S ÷ 同業中位），不回到歷史中位", f"B{VR['comp_tp']}/{I('rel_mult')}*B{VR['cu_own']}/B{VR['cu_med']}")
# 五家逐一拿掉一家：各組合用共用程式與同一批歷史資料重算自己的相對倍數（只讀共用庫、不寫檔）
def _loo():
    import statistics
    sp = importlib.util.spec_from_file_location("swai_rmh", os.path.join(HERE, "../data/tools/relmult_hist.py"))
    rm = importlib.util.module_from_spec(sp); sp.loader.exec_module(rm); rm.write_csv = lambda R: None
    base = list(PPG["peers"]); ps = PPG["peers"]
    res = rm.analyse("mongodb_alt", "MDB", {"all": base, **{"x" + k: [q for q in base if q != k] for k in base}})[0]["groups"]
    if abs(res["all"]["geo_base"] - RMG["geo_base"]) > 1e-9: raise SystemExit("共用庫重算的五家係數與 out/mongodb.json 不同")
    f = lambda g, q: (statistics.median([ps[x] for x in q]), min(max(g["geo_base"], g["ps_stats"]["min"]), g["ps_stats"]["max"]))
    loo = sorted(((k,) + f(res["x" + k], [q for q in base if q != k]) for k in base), key=lambda x: x[1] * x[2])
    return loo[0], loo[-1]
_ALO, _AHI = _loo()
_c0 = f"B{VR['comp_tp']}/{I('rel_mult')}/{I('peer_ps')}"
alt_row("alt_lo", f"對照：五家同業拿掉一家，結果最低（拿掉 {_ALO[0]}；中位 {_ALO[1]:.2f} 倍 × {_ALO[2]:.2f}）", f"{_c0}*{_ALO[1]!r}*{_ALO[2]!r}")
alt_row("alt_hi", f"對照：五家同業拿掉一家，結果最高（拿掉 {_AHI[0]}；中位 {_AHI[1]:.2f} 倍 × {_AHI[2]:.2f}）", f"{_c0}*{_AHI[1]!r}*{_AHI[2]!r}")
alt_row("alt_dil", "對照：同業法除以稀釋股數（前版做法）", f"B{VR['comp_tp']}*{I('sh_out')}/B{VR['sh']}")
V.cell(VR["wh"], 1, "折現率（DCF）").font = BOLD
vrow("ke", "股權成本 ke（rf＋β×(ERP＋CRP)；β＝Blume 調整；DCF 摘要區，見下）", "=ke")
vrow("kd", "稅前債務成本（rf＋利差）", "=kd")
vrow("kdat", "稅後債務成本", "=kd_at")
vrow("emkt", "股權市值（US$M；現價×評價股數）", f"={I('px')}*sh_v")
vrow("dmkt", "債務本金＋租賃（US$M）", "=debt_v+lease_v")
vrow("ewt", "股權權重", "=w_e")
vrow("wacc", "WACC", "=wacc")
vrow("ronic", "RONIC（＝WACC＋利差）", "=ronic")
vrow("g", "永續成長率", "=g_tv")
V.cell(VR["ndh"], 1, f"淨現金（{BS_DATE}；US$M）").font = BOLD
vrow("cashx", "現金、約當現金與投資", "=cash_v")
vrow("ndebt", "債務（無）＋融資租賃負債", "=debt_v+lease_v")
vrow("netcash", "淨現金（負值＝淨債務）", "=dcf_nc")
vrow("sh", "評價股數（M；流通股＋RSU＋PSU＋選擇權庫藏股法）", "=sh_v")
vrow("dps", "期間股利（US$/股）", "=dps_tgt")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
vrow("pvx", "明確期 FCFF 現值（US$M）"); vrow("tvpv", "永續價值現值（US$M）"); vrow("ev", "企業價值 EV（US$M）"); vrow("eq", "股權價值（EV＋淨現金；US$M）")
vrow("vps0", "每股價值（評價日；US$）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；US$）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（同業中位 P/S × rel_mult × 目標時點 TTM 營收 ÷ 基本流通股數（市值以基本股數計，分母須同口徑；現金流折現才用稀釋股數）；P/S 為股權口徑，不加淨現金；MongoDB 無非控制權益（10-Q " + BS_DATE + " 資產負債表無此列），故不扣；原則 G6、G7、G8）").font = BOLD
vrow("ntm", "目標時點 TTM 營收（FY2027 與 FY2028 依日數加權；US$M）"); vrow("mult", "套用 P/S（同業現價中位×rel_mult）"); vrow("eqc", "Comparable 股權價值（US$M）"); vrow("comp12", "Comparable 情境目標價（US$；P/S 已是股權口徑，不加淨現金）")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
vrow("wa", "情境權重 A／B／C", None, f"={wr('A')}", f"={wr('B')}", f"={wr('C')}")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$）", None, *(f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['comp12']}" for c in "CDE"))
vrow("wc", "各情境上檔空間", None, *(f"={c}{VR['wb']}/$B${VR['px']}-1" for c in "CDE"))
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ABS({I('tp_wA')}*C{VR['wb']}+{I('tp_wB')}*D{VR['wb']}+{I('tp_wC')}*E{VR['wb']}-B{VR['tp']})")
V.cell(VR["dec_h"], 1, "DCF 與 Comparable 落差分解（情境 B；每股 US$；目標時點）").font = BOLD
sb = PR["B"]
_DB = FDR["paths"]["B"]
_pv_sbc = "+".join(f"PL!{YC['FY'+str(y)]}{sb['sbc']}*DCF!{DCOL[y]}${FDR['frac']}*DCF!{DCOL[y]}{_DB['df']}" for y in DYR)
_tv_sbc = f"PL!K{sb['sbc']}*(1+B{VR['g']})*(1-B{VR['g']}/B{VR['ronic']})/(B{VR['wacc']}-B{VR['g']})/(1+B{VR['wacc']})^{FDR['tvt']}"
vrow("dec_gap", "Comparable 減 DCF（情境 B）", f"=D{VR['comp12']}-D{VR['dcf12']}")
vrow("dec_sbc", "其中：股票薪酬（DCF 扣除、P/S 主腿不扣）＝DCF（股票薪酬加回）目標價 − 標準 DCF 目標價（Recon 第 7 節，情境 B）", None)
vrow("dec_nc", "其中：淨現金（DCF 股權價值含淨現金；P/S 主腿為股權口徑，不加淨現金）＝−淨現金÷股數×(1＋ke)", f"=-B{VR['netcash']}*(1+B{VR['ke']})/B{VR['sh']}")
vrow("dec_rr", "其中：相對倍數重估（rel_mult 由 MDB 現行相對值［自身 P/S÷同業中位］回到歷史中位 rel_mult 所隱含）＝目標時點 TTM 營收×同業中位 P/S×(rel_mult−現行相對值)÷股數", f"=D{VR['ntm']}*B{VR['cu_med']}*({I('rel_mult')}-B{VR['cu_own']}/B{VR['cu_med']})/{I('sh_out')}")
vrow("dec_res", "其餘：DCF 隱含倍數與同業 P/S 水準之差（含成長、利潤率、時點；殘差，Comparable 減 DCF 減上列三項）", f"=B{VR['dec_gap']}-B{VR['dec_sbc']}-B{VR['dec_nc']}-B{VR['dec_rr']}")
vrow("rerate", "MDB P/S 調整到同業現價中位數所隱含的價格（現價×同業中位數÷MDB 自身；US$）", f"=B{VR['px']}*B{VR['cu_med']}/B{VR['cu_own']}")
# ---- 主腿同業現價 P/S（G7）
V.cell(VR["cu_h"], 1, "主腿同業 P/S（現價日 " + PPJ["as_of"] + "：市值÷最新 TTM 營收；五家；欄：P/S、逾期標示）").font = BOLD
for i_, (tk_, v_) in enumerate(PPG["peers"].items()):
    rw = VR[f"cu{i_+1}"]; st_ = [x for x in PPG["stale"] if x.startswith(tk_ + "(")]
    V.cell(rw, 1, tk_); V.cell(rw, 2, v_).font = BLUE; V.cell(rw, 3, ("逾期：" + st_[0]) if st_ else "價格日 " + PPJ["as_of"]); V.cell(rw, 5, "Derived（Yahoo Finance 收盤、data/px/peer_fundamentals_" + PX.DATE + ".csv 股數與 TTM 營收；" + PPN + "）")
vrow("cu_med", "同業中位 P/S（現價；主腿）", f"=MEDIAN(B{VR['cu1']}:B{VR['cu5']})")
vrow("cu_own", "MongoDB 自身 P/S（現價；僅對照）", PPS["own_ps"]); V[f"B{VR['cu_own']}"].font = BLUE
vrow("cu_db", "同業中位 P/S（資料庫最近一季 " + PPG["db_last_quarter"]["q"] + "；Sens 對照案）", PPG["db_last_quarter"]["median"]); V[f"B{VR['cu_db']}"].font = BLUE
vrow("cu_pe", "MongoDB P/S 相對同業中位（現價）", f"=B{VR['cu_own']}/B{VR['cu_med']}-1")
# rel_mult 表與 FD 摘要區在 DCF 檢查之後（見下）
# ---- rel_mult：讀共用庫 JSON（工作單 G5 第 1 條；Derived）
RM0 = VR["rmx"] + 1
V.cell(RM0, 1, "相對倍數 rel_mult：讀 software_ai/data/relmult_hist/out/mongodb.json（五家同業 SNOW、DDOG、NET、DT、ESTC；近 20 個財季 PS 相對值與 PSG 相對值；Derived）").font = BOLD
RMROWS = [("ps", "PS 讀數（相對值 20 季中位）", RMG["ps_reading"]), ("psg", "PSG 讀數（PS÷成長；相對值 16 季中位）", RMG["psg_reading"]),
          ("geo", "geo_base＝兩讀數幾何平均（未夾住）", None), ("psmin", "近 20 季相對 P/S 最低", RMG["ps_stats"]["min"]), ("psmax", "近 20 季相對 P/S 最高", RMG["ps_stats"]["max"]), ("use", "採用值＝geo_base 限制在近 20 季最低到最高之間（＝rel_mult 基準）", None), ("low", "sens.low", RMG["sens"]["low"]), ("high", "sens.high", RMG["sens"]["high"]),
          ("div", "兩讀數差距 divergence（> 30% 時須說明成長比）", RMG["divergence"]), ("gr", "成長比（MDB TTM 營收年增 ÷ 同業中位；" + RMG["growth_ratio"]["basis"] + "）", RMG["growth_ratio"]["value"])]
RMX = {}
for i_, (k_, lab_, v_) in enumerate(RMROWS):
    rw = RM0 + 1 + i_; RMX[k_] = rw
    V.cell(rw, 1, lab_)
    if v_ is not None: V.cell(rw, 2, v_).font = BLUE
V[f"B{RMX['geo']}"] = f"=SQRT(B{RMX['ps']}*B{RMX['psg']})"
V.cell(RMX["geo"], 3, "Derived；與 JSON geo_base 核對差（應為 0）："); V[f"D{RMX['geo']}"] = f"=ROUND(B{RMX['geo']}-{RMG['geo_base']!r},6)"
V.cell(RMX["div"], 3, "未超過 30%" if not RMG["divergence_gt_30pct"] else "超過 30%：兩讀數差距來自成長比（見 README）")
RMR = RM0 + 1 + len(RMROWS)
V[f"B{RMX['use']}"] = f"=MIN(MAX(B{RMX['geo']},B{RMX['psmin']}),B{RMX['psmax']})"   # 規格第 5 節第 3 點
RELM_ROW = RMX["use"]
# ---- FD 摘要區（折現率、DCF 彙總）
FS0 = RMR + 3
FS = FD.write_summary(wb, V, FS0, FDR, ["A", "B", "C"], ["tp_wA", "tp_wB", "tp_wC"], px="px", beta_note="Blume 調整；兩來源中位")
fd_ = lambda k, col: f"=DCF!$C${FDR['paths'][col][k]}"
for s_ in "ABC":   # 原則第 56 條：EV ≤ 0 時終值占比顯示 N/M
    D_ = FDR["paths"][s_]
    Dp[f"C{D_['tvsh']}"] = f'=IF(C{D_["ev"]}<=0,"N/M",C{D_["pvtv"]}/C{D_["ev"]})'
    Dp[f"C{D_['ck_tv']}"] = f'=IF(ISNUMBER(C{D_["tvsh"]}),IF(C{D_["tvsh"]}>0.8,"超過 80%，需在報告標示","未超過"),"N/M（EV 非正）")'
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]; D_ = FDR["paths"][s_]
    V[f"{col}{VR['pvx']}"] = f"=DCF!$C${D_['pvx']}"; V[f"{col}{VR['tvpv']}"] = f"=DCF!$C${D_['pvtv']}"; V[f"{col}{VR['ev']}"] = f"=DCF!$C${D_['ev']}"
    V[f"{col}{VR['eq']}"] = f"={col}{VR['ev']}+$B${VR['netcash']}"; V[f"{col}{VR['vps0']}"] = f"=DCF!$C${D_['val']}"
    V[f"{col}{VR['dcf12']}"] = f"=DCF!$C${D_['v12']}"; V[f"{col}{VR['tvsh']}"] = f"=DCF!$C${D_['tvsh']}"
    V[f"{col}{VR['ntm']}"] = f"=((DATE(2027,1,31)-($B${VR['tp_date']}-365))/365)*PL!F{PR[s_]['rev']}+(1-(DATE(2027,1,31)-($B${VR['tp_date']}-365))/365)*PL!G{PR[s_]['rev']}"
    V[f"{col}{VR['mult']}"] = f"={I('peer_ps')}*{I('rel_mult')}"
    V[f"{col}{VR['eqc']}"] = f"={col}{VR['ntm']}*{col}{VR['mult']}"
    V[f"{col}{VR['comp12']}"] = f"={col}{VR['eqc']}/{I('sh_out')}"   # v0.3：基本股數（規格第 5 節第 1 點）
wb.defined_names["px"] = DefinedName("px", attr_text=f"In!$E${IR['px']}")

for _row in SH['In'].iter_rows():
    for _c in _row:
        if isinstance(_c.value, str) and "@@" in _c.value:
            _c.value = (_c.value.replace("@@PSMED@@", str(VR["cu_med"])).replace("@@RELM@@", str(RELM_ROW)).replace("@@CUOWN@@", str(VR["cu_own"])).replace("@@RELLO@@", str(RMX["low"])).replace("@@RELHI@@", str(RMX["high"])).replace("@@OPXA@@", str(RS["opxa6"])).replace("@@OPXV@@", str(RS["opxv6"]))
                        .replace("@@SBCA@@", str(RS["sbca"])).replace("@@SBCV@@", str(RS["sbcv"])).replace("@@WCRAT@@", str(WCRAT)))

# ---------------------------------------------------------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對 EBIT 率與營收規模都是線性）；隱含 WACC 需整本重算，本版未做（Sens 頁有 WACC 相關案例）。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。EBIT 率是扣除股票薪酬後的口徑。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；US$）"), ("px", "現價（US$）"), ("gap", "現價與 DCF 每股價值之差（股權價值；US$M）"),
           ("k_m", "EBIT 率全期平移 1 個百分點對股權價值的影響（US$M）"), ("d_m", "現價隱含的 EBIT 率平移（百分點）"), ("m_fy32", "情境 B FY2032E EBIT 率（非 GAAP 營業利益率−SBC 占營收）"), ("m_imp", "現價隱含的 FY2032 EBIT 率"),
           ("ev0", "情境 B 企業價值（US$M）"), ("ev_imp", "現價隱含的企業價值（US$M）"), ("scale", "現價隱含的營收規模倍數（相對情境 B；FCFF 與營收同比例）"),
           ("mult_imp", "現價隱含的 EV／目標時點 TTM 營收倍數（情境 B）"), ("mult_peer", "同業現價中位 P/S"), ("ps", "分部加總：不適用（本模型為單一營運分部，Comparable 以同業現價 P/S）")]
for i, (k, lab) in enumerate(rv_rows):
    RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})*Val!B{VR['sh']}"
terms = "+".join(f"PL!{YC['FY'+str(y)]}{b_['rev']}*DCF!{DCOL[y]}${FDR['frac']}*DCF!{DCOL[y]}{FDR['paths']['B']['df']}" for y in DYR)
RD[f"B{RV['k_m']}"] = f"=0.01*(1-tax_w)*(({terms})+PL!K{b_['rev']}*(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^{FDR['tvt']})"
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!K{b_['ebit']}/PL!K{b_['rev']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=B{RV['px']}*Val!B{VR['sh']}-Val!B{VR['netcash']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['mult_imp']}"] = f"=B{RV['ev_imp']}/Val!D{VR['ntm']}"
RD[f"B{RV['mult_peer']}"] = f"=Val!B{VR['cu_med']}"
RD.cell(RV["ps"], 2, "—")


# ---------------------------------------------------------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 公司指引與市場共識（共識與指引為 Interested-party；找不到者寫「未找到」）。口徑不同者不判定差異。"
RCR = {}
G27 = "公司 FY2027 指引（Q3 FY27 新聞稿 2026-12-01）"
OLDG = "；舊指引（Q2 FY27 新聞稿 2026-09-01，2026-09-28 重申）"
STALE = "（財報前讀數，頁面更新 2026-11-06～11-13，已逾期、本版未更新）"
rec_rows = [
 ("h1", "1. 合併層：FY2027（情境 B）", None),
 ("prod27", "合併營收（US$M；指引取低／高，差距用中點 3,057.5）", (f"=PL!F{STR['營收']}", 3055, 3060, 3030, G27 + "：3,055–3,060" + OLDG + "：2,990–3,030；共識 3,030" + STALE + "（StockAnalysis／S&P，Interested-party）。本模型 Q4 為假設（Assumed），Q1–Q3 為實績；公司指引通常保守（Q3 指引 756–761 對實績 781.7，Interested-party）")),
 ("om27", "非 GAAP 營業利益率（指引由營業利益 641.7–645.7 除以營收指引推得 21.0%–21.1%）", (f"=PL!F{STR['營業利益率']}", 0.2101, 0.2110, "未找到", G27 + "：非 GAAP 營業利益 641.7–645.7" + OLDG + "：616.3–636.3（20.6%–21.0%）；本模型 FY2027＝前九個月實績＋Q4 預測（Q4 營業費用由六點全樣本迴歸的固定＋變動拆分推得，Derived），未對指引校準")),
 ("oi27", "非 GAAP 營業利益（US$M）", (f"=PL!F{STR['營業利益']}", 641.7, 645.7, "未找到", G27 + "：641.7–645.7" + OLDG + "：616.3–636.3；9M FY27 實績 470.0（Q 頁）")),
 ("omgap", "FY2027 非 GAAP 營業利益率：本模型相對指引中點的相對差距（%；合理性關卡門檻 10%）", ("", None, None, "未找到", "＝本模型÷指引中點−1（相對差距，單位 %）；絕對值超過 10% 觸發合理性關卡診斷（見 README）")),
 ("omdiff", "FY2027 非 GAAP 營業利益率：本模型減指引中點（個百分點；比率之差）", ("", None, None, "未找到", "＝(本模型−指引中點)×100，單位為個百分點；與上列相對差距不同口徑，兩者並列避免混用")),
 ("oigap", "FY2027 非 GAAP 營業利益金額：本模型相對指引中點（643.7）的相對差距（%）", ("", None, None, "未找到", "＝本模型÷指引中點−1（單位 %）；金額差距大於利益率的相對差距，因本模型營收也高於指引中點")),
 ("h2opx", "Q4 非 GAAP 營業費用（US$M）：本模型＝FY2027 營業費用−前九個月實績；C／D 欄＝指引隱含＝（指引營收中點−前九個月實績營收）×本模型 Q4 毛利率−（指引營業利益−前九個月實績營業利益），C 用營業利益低端 641.7、D 用高端 645.7", (f"=PL!F{STR['營業費用']}-(Q!C{LT['gp_n']}-Q!C{LT['oi_n']})", f"=(AVERAGE(C{{prod27}}:D{{prod27}})-Q!C{LT['rev']})*(PL!F{STR['毛利']}-Q!C{LT['gp_n']})/(PL!F{STR['營收']}-Q!C{LT['rev']})-(641.7-Q!C{LT['oi_n']})", f"=(AVERAGE(C{{prod27}}:D{{prod27}})-Q!C{LT['rev']})*(PL!F{STR['毛利']}-Q!C{LT['gp_n']})/(PL!F{STR['營收']}-Q!C{LT['rev']})-(645.7-Q!C{LT['oi_n']})", "未找到", "指引未揭露毛利，Q4 毛利率取本模型值（Derived），故指引隱含值混合 Interested-party 與 Derived；前九個月實績取 Q 頁 LTM 表 9M FY27 欄（非 GAAP 毛利 1,680.9、營業利益 470.0）；Q3 FY27 實績營業費用 422.0（毛利 583.0−營業利益 161.0）")),
 ("h2opxg", "Q4 非 GAAP 營業費用年增率（對 FY2026 Q4＝FY2026 全年−9M FY26；%）", (f"=B{{h2opx}}/(Q!D{QR['opx_n']}-(Q!D{LT['gp_n']}-Q!D{LT['oi_n']}))-1", f"=C{{h2opx}}/(Q!D{QR['opx_n']}-(Q!D{LT['gp_n']}-Q!D{LT['oi_n']}))-1", f"=D{{h2opx}}/(Q!D{QR['opx_n']}-(Q!D{LT['gp_n']}-Q!D{LT['oi_n']}))-1", "未找到", "FY2026 Q4 非 GAAP 營業費用＝1,377.7−（9M FY26 毛利 1,309.1−營業利益 297.4）＝365.9（Derived）；本模型 Q4 年增與指引隱含年增並列（指引隱含者為 Interested-party 與 Derived 混合）")),
 ("prodgap", "FY2027 合併營收：本模型相對指引中點的差距（百分比；門檻 10%）", ("", None, None, "未找到", "＝本模型÷指引中點−1；本模型 Q4 為假設，Q1–Q3 為實績（公司指引通常保守）")),
 ("gm27", "訂閱非 GAAP 毛利率（Seg 情境 B）", (f"=Seg!F{SR['B']['pgm']}", "未找到", "未找到", "未找到", "公司未提供 FY2027 毛利率指引；本模型為 U_gm0 與 AI 推論成本的結果")),
 ("fcf27", "公司口徑自由現金流率", (f"=PL!F{GR0+4}", "未找到", "未找到", "未找到", "公司只說 FCF 轉換率（占非 GAAP 營業利益）80–100%（Investor Day 2026-09-29）；無數值指引")),
 ("h2", "2. 共識（EPS 為非 GAAP；口徑相同）", None),
 ("eps27", "FY2027 非 GAAP EPS（US$；指引 6.64–6.68）", (f"=PL!F{STR['EPS（非 GAAP 稀釋，美元）']}", 6.64, 6.68, 6.54, "公司指引 6.64–6.68（Q3 FY27 新聞稿）" + OLDG + "：6.39–6.58；賣方共識 6.54" + STALE + "（Interested-party）")),
 ("rev28", "FY2028 營收（US$M）", (f"=PL!G{STR['營收']}", None, None, 3600, "賣方共識約 3.60B" + STALE + "（由 StockAnalysis 年增率反推，Interested-party；推算而非直接讀值）")),
 ("eps28", "FY2028 非 GAAP EPS（US$）", (f"=PL!G{STR['EPS（非 GAAP 稀釋，美元）']}", None, None, 7.85, "賣方共識約 7.85（同上；推算；財報前讀數）")),
 ("tp", "賣方平均目標價與本模型加權目標價（US$）", (f"=Val!B{VR['tp']}", None, None, 453.65, "StockAnalysis 41 家平均 453.65（頁面更新 2026-11-08；財報與 12-02 股價下跌前，已逾期、本版未更新）；另一讀數 449.74（40 家，S&P 經 StockAnalysis，2026-10-13；中位 462.50；區間 272.64–565.00）（Interested-party 共識）")),
 ("q4", "Q4 FY27 合併營收（US$M；Seg 情境 B）", (f"=Seg!E16", 814, 819, "未找到", G27 + "：Q4 營收 814–819；非 GAAP 營業利益 171.7–175.7；Q4 非 GAAP EPS 1.75–1.79。上一季：Q3 指引營收 756–761、營業利益 152–156（Q2 FY27 新聞稿），Q3 實績營收 781.7、非 GAAP 營業利益 161.0")),
]
r = 3
for k, lab, spec in rec_rows:
    RCR[k] = r
    Rc.cell(r, 1, lab)
    if spec is None:
        Rc.cell(r, 1).font = BOLD
        for j, h in enumerate(["本模型", "指引低", "指引高", "共識", "說明"], 2): Rc.cell(r, j, h).font = BOLD
    else:
        for j, v in enumerate(spec, 2):
            if v is not None: Rc.cell(r, j, v)
    r += 1
for _c in "BCD":
    Rc[f"{_c}{RCR['h2opxg']}"] = Rc[f"{_c}{RCR['h2opxg']}"].value.replace("{h2opx}", str(RCR["h2opx"]))
    Rc[f"{_c}{RCR['h2opx']}"] = Rc[f"{_c}{RCR['h2opx']}"].value.replace("{prod27}", str(RCR["prod27"]))
Rc[f"B{RCR['omdiff']}"] = f"=(B{RCR['om27']}-AVERAGE(C{RCR['om27']}:D{RCR['om27']}))*100"; Rc[f"B{RCR['omdiff']}"].number_format = "0.0"
Rc[f"B{RCR['oigap']}"] = f"=B{RCR['oi27']}/AVERAGE(C{RCR['oi27']}:D{RCR['oi27']})-1"
Rc[f"B{RCR['omgap']}"] = f"=B{RCR['om27']}/AVERAGE(C{RCR['om27']}:D{RCR['om27']})-1"; Rc[f"B{RCR['prodgap']}"] = f"=B{RCR['prod27']}/AVERAGE(C{RCR['prod27']}:D{RCR['prod27']})-1"
for _k in ("omgap", "prodgap", "oigap"): Rc[f"B{RCR[_k]}"].number_format = "0.0%"
for _c in "BCD": Rc[f"{_c}{RCR['h2opxg']}"].number_format = "0.0%"; Rc[f"{_c}{RCR['h2opx']}"].number_format = "#,##0.0"
KREQ = os.path.join(HERE, "data/kreq_v03.json")
if os.path.exists(KREQ):
    for n_, kq in enumerate(json.load(open(KREQ, encoding="utf-8"))):
        RCR["kreq" if n_ == 0 else "kreq2"] = r
        Rc.cell(r, 1, "反解（整本重算）：" + kq["label"] + " 為多少時，加權目標價＝現價")
        Rc.cell(r, 2, kq["base"]); Rc.cell(r, 5, kq["req"]); Rc.cell(r, 6, kq["note"])
        r += 1
Rc.cell(r + 1, 1, "3. 同業日期與口徑").font = BOLD
Rc.cell(r + 2, 1, "主腿同業 P/S 讀 software_ai/data/relmult_hist/out/" + PPN + "（現價日 " + PPJ["as_of"] + " 市值÷TTM 營收；五家同業 SNOW、DDOG、NET、DT、ESTC；逾期 " + str(PPG["n_stale"]) + " 家）；前瞻 P/S 本版不使用。")
Rc.cell(r + 3, 1, "4. Q3 FY27 實績（截至 2026-10-31；8-K 2026-12-01）已滾入：Q1–Q3 為實績、Q4 為假設；公司指引新舊並列見各列說明欄；2026-11-16 交割的 Firebolt（淨付現約 164M 美元）為期後事項，v0.3 起自現金扣除；營收貢獻公司未揭露，未計。")
Rc.cell(r + 6, 1, "6. 合理性關卡（工作單 G3 第 4 條）：觸發條件 DCF 目標價低於現價 25% 或高於 4 倍；任一情境企業價值為負；評等為強力放空或強力買進；FY2027 營收或營業利益率與指引差距超過 10%").font = BOLD
RCR["g_dcf"] = r + 7; RCR["g_ev"] = r + 8; RCR["g_rec"] = r + 9; RCR["g_gap"] = r + 10; RCR["g_n"] = r + 11
Rc.cell(r + 7, 1, "DCF 目標價÷現價（觸發：低於 25% 或高於 400%）"); Rc[f"B{r+7}"] = f"=Val!B{VR['dcf_tp']}/Val!B{VR['px']}"; Rc[f"C{r+7}"] = f"=IF(OR(B{r+7}<0.25,B{r+7}>4),1,0)"
Rc.cell(r + 8, 1, "三情境企業價值最小值（US$M；觸發：為負）"); Rc[f"B{r+8}"] = f"=MIN(Val!C{VR['ev']}:E{VR['ev']})"; Rc[f"C{r+8}"] = f"=IF(B{r+8}<0,1,0)"
Rc.cell(r + 9, 1, "估值評等（觸發：強力放空或強力買進）"); Rc[f"B{r+9}"] = f"=Val!B{VR['val_rec']}"; Rc[f"C{r+9}"] = f'=IF(OR(B{r+9}="強力放空",B{r+9}="強力買進"),1,0)'
Rc.cell(r + 10, 1, "FY2027 營收與營業利益率相對指引差距之絕對值較大者（觸發：超過 10%）"); Rc[f"B{r+10}"] = f"=MAX(ABS(B{RCR['prodgap']}),ABS(B{RCR['omgap']}))"; Rc[f"C{r+10}"] = f"=IF(B{r+10}>0.1,1,0)"
Rc.cell(r + 11, 1, "觸發數（0–4；C 欄為各項是否觸發）"); Rc[f"B{r+11}"] = f"=SUM(C{r+7}:C{r+10})"
Rc.cell(r + 5, 1, "5. 未找到：AI 營收占 Atlas 營收的精確值（只稱 AI 原生客戶為 Atlas 營收的低個位數百分比）、AI 專屬毛利率、淨營收留存率、Atlas 與 EA 分開的毛利、第二來源收盤價、FY2022–FY2023 的 Atlas／EA 美元拆分、Tokenomics 嵌入與重排序任務價格、數值型 FCF 指引。")

# ---- 7. DCF（股票薪酬加回）對照讀數（工作單 G5 第 3 條；只作對照，不進加權目標價）
rb = RCR["g_n"] + 2
RCR["sb_h"] = rb
Rc.cell(rb, 1, "7. DCF（股票薪酬加回）對照讀數：EBIT 改為非 GAAP 營業利益（SBC 不扣），其餘同標準 DCF；只作對照，不進加權目標價").font = BOLD
RCR["sb_v0"], RCR["sb_v12"], RCR["sb_w"], RCR["sb_d"] = rb + 1, rb + 2, rb + 3, rb + 4
Rc.cell(rb + 1, 1, "每股價值（評價日；SBC 加回；US$）"); Rc.cell(rb + 2, 1, "DCF 情境目標價（12 個月後；SBC 加回；US$）")
Rc.cell(rb + 3, 1, "DCF 目標價（情境加權；SBC 加回；US$）"); Rc.cell(rb + 4, 1, "相對標準 DCF 目標價的差（US$）")
for si_, s_ in enumerate("ABC"):
    col_ = "BCD"[si_]; pr_ = PR[s_]; Dd = FDR["paths"][s_]
    pv_ = "+".join(f"PL!{YC['FY'+str(y)]}{pr_['sbc']}*DCF!{DCOL[y]}${FDR['frac']}*DCF!{DCOL[y]}{Dd['df']}" for y in DYR)
    tv_ = f"PL!K{pr_['sbc']}*(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv)/(1+wacc)^{FDR['tvt']}"
    Rc[f"{col_}{rb+1}"] = f"=MAX(0,DCF!$C${Dd['val']}+(1-tax_w)*(({pv_})+{tv_})/sh_v)"
    Rc[f"{col_}{rb+2}"] = f"={col_}{rb+1}*(1+ke)^t_tgt-dps_tgt"
Rc[f"B{rb+3}"] = f"={I('tp_wA')}*B{rb+2}+{I('tp_wB')}*C{rb+2}+{I('tp_wC')}*D{rb+2}"
Rc[f"B{rb+4}"] = f"=B{rb+3}-Val!B{VR['dcf_tp']}"
V[f"B{VR['dec_sbc']}"] = f"=Recon!C{rb+2}-D{VR['dcf12']}"
Rc.cell(rb + 1, 6, "每股價值＝標準 DCF 每股價值＋(1−稅率)×(SBC 現值＋SBC 永續價值現值)÷股數；SBC 費用化是標準規格，加回讀數等於假設 SBC 無經濟成本（上界）")
for j_, h_ in enumerate(["情境 A", "情境 B", "情境 C"], 2): Rc.cell(rb, j_, h_).font = BOLD

# ---------------------------------------------------------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。"
Se["A2"] = "白話標籤欄為「驅動」。群組：Tokenomics 每 MW 持有成本（IF_HoldEcon）本模型不適用（軟體公司向模型商購買推論，不持有算力）。"
fp = hashlib.sha256(json.dumps([(k, str(wb["In"].cell(IR[k], 5).value)) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]
BUILD_ID = f"mongodb-v{VER}-{fp}"
sens = json.load(open(SENS, encoding="utf-8")) if SENS else None
Se.cell(3, 1, "build_id"); Se.cell(3, 4, BUILD_ID)
Se.cell(4, 1, "模型狀態"); Se.cell(4, 4, "CURRENT" if (sens and sens.get("fingerprint") == fp) else "STALE")
Se.cell(5, 1, "基準加權目標價（本檔）"); Se.cell(5, 4, f"=Val!B{VR['tp']}")
Se.cell(6, 1, "敏感度重算時的基準加權目標價"); Se.cell(6, 4, sens["base_tp"] if sens else None)
Se.cell(7, 1, "敏感度重算時的輸入指紋"); Se.cell(7, 4, sens["fingerprint"] if sens else None)
hdr_r = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（美元）", "投資建議"], 1):
    Se.cell(hdr_r, j, h).font = BOLD
SE_ROWS = []
if sens:
    rr = hdr_r + 1
    for case in sens["cases"]:
        Se.cell(rr, 1, case["label"]); Se.cell(rr, 2, case["setting"]); Se.cell(rr, 3, case["side"])
        Se.cell(rr, 4, case["tp"]); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, case["key"]); Se.cell(rr, 7, case["dcf"]); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, case["rec"])
        SE_ROWS.append(rr); rr += 1
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）與 scn_*（情境驅動）不列：三情境並列已涵蓋；IF_HoldEcon（Tokenomics 持有成本）不適用。")
SE_END = hdr_r + len(SE_ROWS)


# ---------------------------------------------------------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_PriceFresh／Cached／Out／TaskSucc／FullCost（Luna、Terra、Sol、Astra）、IF_TaskTokFresh／Cached／Dec（data/tokenomics_snapshot_v22.0.json）"),
            ("研究包", "software_ai/mongodb/data/research_mongodb.md、facts_mongodb.csv、segments.json"),
            ("公司申報", "MongoDB 10-K FY2026（截至 2026-01-31）；10-Q Q3 FY27（截至 2026-10-31，2026-12-01 申報）與 Q3 FY27 新聞稿（8-K 附件 99.1，2026-12-01）；10-Q Q2 FY27（2026-09-01 申報）；Q2 FY27、Q1 FY27、Q4 FY26、Q4 FY24、Q4 FY23 新聞稿；Investor Day 8-K（2026-09-29）；Firebolt 8-K（2026-11-17）"),
            ("同業倍數與股價", "software_ai/data/px/closes_" + PX.DATE + ".csv（現價；Yahoo Finance 日線收盤）、software_ai/data/relmult_hist/out/" + PPN + "（同業現價 P/S）、software_ai/data/relmult_hist/out/mongodb.json（rel_mult）；對照用共識取 StockAnalysis forecast 頁（財報前，已逾期）"),
            ("無風險利率", "software_ai/data/market_params_" + PX.DATE + ".json：US " + format(PXRF["value"] * 100, ".2f") + "%（" + PXRF["tag"] + "；日期 " + PXRF["date"] + "）"),
            ("本版事前驗證", "未做（第二批工作單未要求）")]
for i, (a, b2) in enumerate(src_rows, 3):
    So.cell(i, 1, a); So.cell(i, 2, b2)
So.cell(2, 1, "項目"); So.cell(2, 2, "內容")

# ---------------------------------------------------------------- README 頁
Rm = SH["README"]
Rm["A1"] = f"MongoDB 個股模型 v{VER}｜資料截止 2026-12-24（最新已公布季 Q3 FY27，截至 2026-10-31；財報 2026-12-01 收盤後公布）｜成品日 {VDATE}｜股價基準日 {PX_DATE.isoformat()}｜build_id {BUILD_ID}｜本版未做事前驗證"
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
SB = SR["B"]
Rm["A3"] = ('="命題：AI 進入按用量計價的資料庫（Atlas）後，Atlas 營收＝核心 Atlas 消耗＋AI 工作負載；AI 淨效果＝AI 營收增量−核心被替代的侵蝕−推論成本。情境 B 在 FY2032 的 AI 淨效果為 "&TEXT(Seg!K' + str(SB["net"]) + '/1000,"0.0")&" 十億美元（AI 營收 "&TEXT(Seg!K' + str(SB["air"]) + '/1000,"0.0")&" − 核心侵蝕 "&TEXT(Seg!K' + str(SB["eros"]) + '/1000,"0.0")&" − 推論成本 "&TEXT(Seg!K' + str(SB["infc"]) + '/1000,"0.0")&"），AI 營收占 Atlas 營收 "&TEXT(Seg!K' + str(SB["aish"]) + ',"0%")&"。"')
Rm["A4"] = "命題的可證偽指標：Atlas 營收年增（Investor Day 目標 20% 以上）、AI 原生客戶占 Atlas 營收比重、訂閱毛利率是否因 AI 查詢（嵌入、向量檢索）而下降；任何一項偏離基準區間即須重估。"
Rm["A5"] = (f'="投資建議（在 AI 工作負載與被替代落在情境 A 到 C 區間、推論成本取 Tokenomics 市場價的基準假設下）："&{VB("rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元，上檔空間 "&TEXT({VB("up")},"0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 美元，"&TEXT({VB("px_date")},"yyyy-mm-dd")&"）；估值評等 "&{VB("val_rec")}&"；收支關卡（FY2026–FY2030 公司口徑自由現金流合計 "&TEXT({VB("gate_use")},"#,##0")&" 百萬美元）"&{VB("gate_res")}')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 美元；情境 B 兩者相差 "&TEXT({VB("dec_gap")},"0.00")&" 美元，其中股票薪酬約 "&TEXT({VB("dec_sbc")},"0.00")&"、淨現金（DCF 含、P/S 不含）約 "&TEXT({VB("dec_nc")},"0.00")&"、相對倍數重估約 "&TEXT({VB("dec_rr")},"0.00")&"、時點與其他殘差約 "&TEXT({VB("dec_res")},"0.00")&" 美元；同業現價中位 P/S "&TEXT({VB("cu_med")},"0.0")&" 倍，MDB 自身 "&TEXT({VB("cu_own")},"0.0")&" 倍（"&IF({VB("cu_pe")}>0,"高於","低於")&"中位數 "&TEXT(ABS({VB("cu_pe")}),"0%")&"），調整到中位數隱含價格 "&TEXT({VB("rerate")},"0.00")&" 美元。"')
Rm["A7"] = (f'="二、情境 B FY2027 合併營收 "&TEXT(PL!F{SPR["營收合計（單一營運分部）"]}/1000,"0.00")&" 十億美元，"&IF(PL!F{SPR["營收合計（單一營運分部）"]}>AVERAGE(Recon!C{RCR["prod27"]}:D{RCR["prod27"]}),"高於","低於")&"公司指引中點 "&TEXT(AVERAGE(Recon!C{RCR["prod27"]}:D{RCR["prod27"]})/1000,"0.00")&" 十億美元；非 GAAP 營業利益率 "&TEXT(PL!F{STR["營業利益率"]},"0.0%")&"，"&IF(PL!F{STR["營業利益率"]}>AVERAGE(Recon!C{RCR["om27"]}:D{RCR["om27"]}),"高於","低於")&"公司指引中點 "&TEXT(AVERAGE(Recon!C{RCR["om27"]}:D{RCR["om27"]}),"0.0%")&"（FY2027 為前九個月實績加 Q4 預測，Q4 營業費用依六點迴歸的固定＋變動拆分推得，未對指引校準；金額與 Q4 費用年增率的差距見 Recon）。"')
Rm["A8"] = (f'="三、情境 B FY2032 推論成本（市場價）占訂閱營業成本 "&TEXT(Seg!K{SB["infc"]}/(Seg!K{SB["infc"]}+Seg!K{SB["cogsx"]}),"0%")&"，訂閱毛利率由 FY2027 的 "&TEXT(Seg!F{SB["pgm"]},"0.0%")&" 變為 "&TEXT(Seg!K{SB["pgm"]},"0.0%")&"；以全成本計的推論成本僅 "&TEXT(Seg!K{SB["inf_full"]}/1000,"0.0")&" 十億美元（對照用）。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 EBIT 率（扣股票薪酬）"&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"。"')
Rm["A10"] = (f'="五、情境 A／B／C 加權目標價 "&TEXT(Val!C{VR["wb"]},"0.00")&"／"&TEXT(Val!D{VR["wb"]},"0.00")&"／"&TEXT(Val!E{VR["wb"]},"0.00")&" 美元；分化來自 AI 工作負載、被替代、轉售加成與股票薪酬占比。"')
Rm["A11"] = (f'="評等最弱的一環：相對倍數。模型假設 MongoDB 的 P/S 在 12 個月內由現在的 "&TEXT({VB("cu_own")},"0.0")&" 倍回到 "&TEXT({VB("mult","D")},"0.0")&" 倍（同業中位 "&TEXT({VB("cu_med")},"0.0")&" 倍 × 歷史中位相對倍數 "&TEXT({I("rel_mult")},"0.00")&"）。相對倍數若維持現況 "&TEXT({VB("cu_own")}/{VB("cu_med")},"0.00")&"，加權目標價是 "&TEXT({VB("alt_cur")},"0.00")&" 美元（上檔 "&TEXT({VB("alt_cur","C")},"+0.0%;-0.0%")&"）、評等"&{VB("alt_cur","D")}&IF(ABS({VB("alt_cur","C")}+0.25)<0.01,"，剛好在放空界線（−25%）上","")&"；同業中位就是 "&"Datadog 一家，五家各拿掉一家時落在 "&TEXT({VB("alt_lo")},"0")&"–"&TEXT({VB("alt_hi")},"0")&" 美元；同業法若照前版除以稀釋股數，是 "&TEXT({VB("alt_dil")},"0.00")&" 美元、評等"&{VB("alt_dil","D")}&"。"')
Rm["A12"] = "v1.3 展示層"
Rm["A13"] = (f'="MongoDB："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 美元（上檔 "&TEXT({VB("up")},"0.0%")&"）；本版未做事前驗證。"')
Rm["A14"] = "本版要點"
Rm["A15"] = "單一營運分部；營收列取公司固定揭露的 Subscription revenue（Atlas-related 與 Enterprise Advanced and other）與 Services revenue；AI 營收不單列（未找到），核心與 AI 為本模型拆分（Assumed）。"
Rm["A16"] = "損益表為非 GAAP 口徑（公司與賣方共識口徑）；DCF 的 EBIT 扣除股票薪酬，GAAP 營業利益與 EPS 為參考列。"
Rm["A17"] = "推論成本只讀 Tokenomics v22.0 快照，不自行估 token 價格；未來價格路徑待 AI供應鏈 登錄，以 Assumed 區間作敏感度。Tokenomics 無嵌入與重排序任務價格，以任務 2 推理聊天作上界代理。"
Rm["A18"] = "未做事項：事前驗證。不適用：三層基準協調（Coord、C0、兩讀數）：非 Siliconomics 覆蓋；Wattonomics 對照：MongoDB 不自建算力，推論成本為向模型商購買。"
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤（讀 software_ai/data/px/closes_{PX.DATE}.csv；Q3 FY27 財報於 2026-12-01 收盤後公布）；無風險利率 "&TEXT(rf,"0.00%")&"（讀 market_params_{PX.DATE}.json：{PXRF["source"].split("（")[0]}，日期 {PXRF["date"]}，{PXRF["tag"]}）；同業現價 P/S 價格日 {PPJ["as_of"]}（五家，逾期 {PPG["n_stale"]} 家；讀 {PPN}）；賣方共識與目標價為 2026-11 財報前讀數，已逾期、本版未更新。"')
Rm["A22"] = "主要失效條件（可觀察）：Q4 FY27 營收低於指引 814 以下、Atlas 年增跌破 20%、永久 CEO 繼任延宕影響 Investor Day 目標可信度、訂閱毛利率顯著下滑、AI 原生客戶占比停滯。"
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("核心 Atlas 消耗被 AI 代理或替代儲存方案替代", "是", "U_e32 三情境", "Atlas 年增、客戶數、淨營收留存率（未揭露）"), ("AI 嵌入與檢索的推論成本侵蝕訂閱毛利", "是", "Tokenomics 市場價×呼叫數（任務 2 作上界代理）", "訂閱毛利率"),
         ("股票薪酬與稀釋", "是", "DCF 扣 SBC；sbc_v 三情境（變動部分）、sbc_a（固定部分）", "SBC 占營收、稀釋股數"), ("同業倍數與大盤評價", "部分", "Comparable 倍數 rel_mult（共用庫 geo_base）", "同業 P/S 中位"), ("CEO 異動（8-K Item 5.02，accession 0001628280-26-063657，報告日 2026-09-24）：Desai 辭任 2026-09-28 生效（非因與公司分歧）；董事會 09-26 任命 Ittycheria 為臨時總裁兼執行長（09-28 生效），薪酬沿用 2025-10-29 Advisory Agreement；公司同時重申 Q3 與全年指引；永久繼任人選未定；Q3 FY27 10-Q：前任執行長沒收未歸屬獎勵，GAAP G&A 沖回 20.3M 美元股票薪酬（只影響 GAAP；非 GAAP 口徑本就排除 SBC）", "否", "無法量化（繼任人選與策略延續性無證據）；指引已被公司重申，故不改基準，反映在股價與情境區間", "永久執行長公告、Investor Day 目標是否重申、Q3 實績"), ("併購（Firebolt，2026-11-16 交割；10-Q 期後事項：總對價約 164M 美元，已扣所取得現金約 85M）", "部分", "v0.3 起淨付現自現金扣除；被併購營收與費用無揭露、Q4 指引已含（Interested-party），本模型未建模", "Q4 FY27 10-K 的購買價格分攤與併入營收")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "q3a、q3e、q3s（Q3 實績）、q4g、ea_q4g、ps_h2r、U_w26、U_w32_A／B／C、U_e26、U_e32_A／B／C、U_j26、U_j32、U_mk_A／B／C、g_px、g_tok、ovh、U_tier、g_b28、g_b32、g_ea28、g_ea32", "基準消耗、AI 營收、核心侵蝕、推論成本、AI 淨效果", "基準消耗×(1＋w−e)＋轉售營收 → Atlas 營收；加 EA 與服務 → 合併營收；呼叫數×每次成本 → 推論成本"),
      ("PL", "U_gm0、gm_dr、gm_ps、opx_a、opx_v、sbc_a、sbc_v_A／B／C、fc_da、fc_cx、fc_wc、tax、yld", "毛利、非 GAAP 營業利益、EBIT、FCFF、EPS", "營收 − 成本 − 費用 → 非 GAAP 營業利益 → 扣 SBC → NOPAT → FCFF"),
      ("Val", "rf、beta_1、beta_2、erp、kd_sp、g_tv、ronic_sp、w_dcf、rel_mult、rsu、psu、opt_n", "WACC、DCF、Comparable、加權目標價、評等", "FCFF 折現＋同業現價 P/S 中位 × rel_mult × TTM 營收 → 加權"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.3（2026-12-24）：同業法每股改除以基本流通股數；現金扣除 Firebolt 淨付現約 164；股票薪酬迴歸加回前任執行長沒收獎勵的一次性沖回 20.3；相對倍數限制在近 20 季範圍並列現況倍數的結果；同業最新一季營收與股數更新。v0.2（2026-12-03；工作單 G14）：市場輸入改讀 software_ai/data 共用檔（現價與同業 P/S 為 2026-12-02、rf 為 ^TNX 5.08%）、Q3 FY27 實績滾入（營收錨點、LTM 迴歸、資產負債表、股數、Recon 指引新舊並列）、終值折現年數量測（前版已是最後一年年底，未改）；其餘假設不動。v0.1（2026-11-29）首版，依第二批工作單 G11 與樣板 snowflake v0.2.3 建置；未做事前驗證。同版重建（2026-11-30）：依獨立核對必修項修訂（執行長異動 8-K、β 第二來源、sbc_v 標記、營業費用迴歸改六點與 FY2027 上半年實績＋下半年預測、落差分解、Recon 單位）；版號與檔名不變。"
Rm["A40"] = "合理性關卡診斷（工作單 G3 第 4 條；觸發條件與當期判定見 Recon 第 6 節；診斷全文見 README.md）"
Rm["A41"] = (f'="觸發數 "&TEXT(Recon!B{RCR["g_n"]},"0")&"／4：DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&" 美元為現價 "&TEXT(Recon!B{RCR["g_dcf"]},"0%")&"；情境 C 企業價值 "&TEXT(Val!E{VR["ev"]},"#,##0")&" 百萬美元；評等 "&{VB("val_rec")}&"；FY2027 營收與營業利益率相對指引中點差距 "&TEXT(Recon!B{RCR["prodgap"]},"0.0%")&"／"&TEXT(Recon!B{RCR["omgap"]},"0.0%")&"。"')
Rm["A42"] = "診斷全文見 README.md 的「合理性關卡」一節；判定值以 Recon 第 6 節為準。"

for ws_ in wb.worksheets:
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJK": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
wb.defined_names["PL_hdr"] = DefinedName("PL_hdr", attr_text="PL!$C$5:$K$5")
_NM = "A" + "ndy"   # 共用檔內的人名字樣（此處拆字，避免本檔出現人名）
for ws_ in wb.worksheets:   # 共用 tools/fcff_dcf.py 的固定字樣內含人名：寫檔前統一改為專案負責人（只動文字）
    for row_ in ws_.iter_rows():
        for c_ in row_:
            if isinstance(c_.value, str) and _NM in c_.value:
                c_.value = c_.value.replace(_NM, "專案負責人")
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": FDR, "FS": FS, "RM": {"rel_mult": RELM_ROW, "first": RM0 + 1, "last": RMR - 1, **RMX}, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "RS": RS, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS,
          "BUILD_ID": BUILD_ID, "FP": fp, "HDR_R": hdr_r, "GR0": GR0, "LAST_PARAM_ROW": LAST_PARAM_ROW}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)

