#!/usr/bin/env python3
"""Teleperformance（TP）個股模型 v0.1（原型 L：按人力計價的 BPO／客服中心；命題＋官方分部營收 → 損益表 → FCFF DCF＋P/S Comparable）。
用法：python3 build_teleperformance.py <raw.xlsx> [--sens data/sens_v03_20261229.json] [--rowmap rowmap.json] [--rev data/rev_solve_v03.json] [--set key=value ...]
所有計算為活公式；輸入在 In 頁（藍字），寫死的輸入由 data/inputs/in.csv 擁有。LibreOffice 重算後才有快取值。本版未做事前驗證。
樣板：software_ai/accenture/（原型 L）；與樣板的差異見 README.md。
"""
import datetime, hashlib, importlib.util, json, os, sys
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1]
def arg(name): return sys.argv[sys.argv.index(name) + 1] if name in sys.argv else None
SENS, ROWMAP, REVS = arg("--sens"), arg("--rowmap"), arg("--rev")
SETS = {}
for i, a in enumerate(sys.argv):
    if a == "--set":
        k, v = sys.argv[i + 1].split("=", 1); SETS[k] = float(v)
VER, VDATE = "0.3", os.environ.get("VDATE", "20261229")
SLUG, CODE = "teleperformance", "TEP"
# G14：市場輸入一律在建置時讀共用資料檔（不寫死、不留副本）
DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(DATA, "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC, RFC, FXC = PX.close(CODE), PX.rf("FR"), PX.fx("EURUSD")
PXD = datetime.date.fromisoformat(PXC["date"]); RFD = datetime.date.fromisoformat(RFC["date"])
PXF = "closes_%s.csv" % PX.DATE; PPF = "peer_ps_%s_%s.json" % (PX.DATE, SLUG)
PP = json.load(open(os.path.join(DATA, "relmult_hist", "out", PPF), encoding="utf-8"))
PPC = PP["companies"][SLUG]["groups"]["all"]
import csv as _csv
PFF = "peer_fundamentals_%s.csv" % PX.DATE
PF = {r["代號"]: float(r["最新 TTM 營收（百萬）"]) for r in _csv.DictReader(open(os.path.join(DATA, "px", PFF), encoding="utf-8-sig"))}
RM = json.load(open(os.path.join(DATA, "relmult_hist", "out", SLUG + ".json"), encoding="utf-8"))
RM_METHOD = RM["method_version"].split("（")[0]
PXS = PXD.isoformat()
TK = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKI = TK["items"]
TASK = 1   # Tokenomics 任務 2（人類 0.1 小時＝6 分鐘；短互動）：對應一通客服互動


def task_cost(tier):  # 每成功任務推論成本（美元）＝每次嘗試成本 ÷ 成功率
    g = lambda n: TKI[n]["values"]
    f, c, d = (g(k)[TASK] for k in ("IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec"))
    return (f * g(f"IF_PriceFresh_{tier}") + c * g(f"IF_PriceCached_{tier}") + d * g(f"IF_PriceOut_{tier}")) / 1e6 / g(f"IF_TaskSucc_{tier}")[TASK]


CPS = {t: task_cost(t) for t in ("Terra", "Sol", "Astra")}
TLEN = TKI["IF_TaskLen"]["values"][TASK]
TOK = {k: TKI[k]["values"][TASK] for k in ("IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec")}
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
wb = openpyxl.Workbook()
SH = {n: wb.active if n == "README" else wb.create_sheet(n) for n in ["README", "In", "Q", "Seg", "PL", "DCF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
SH["README"].title = "README"

D0 = "Verified"; IP = "Interested-party"; AN = "Analogy"; AS = "Assumed"; DE = "Derived"
H1PR = "TP 2026 上半年財報新聞稿（2026-07-30；AMF 管制資訊 FCBWR168943）"
Q3PR = "TP 2026 第三季營收公告（2026-11-05）"
FY25 = "TP 2025 年報新聞稿（2026-02-26）"
FY24 = "Teleperformance 2024 年報新聞稿（2025-02-27）"
URD = "TP 2025 年度通用註冊文件（URD，2026-03-11 申報 AMF）"
CAPN = "TP 半年報發布公告（2026-07-30；AMF FCBWR168957）股本 149,685,912.50 歐元 ÷ 面額 2.50"
RES = "software_ai/teleperformance/data/research_teleperformance.md、facts_teleperformance.csv"
INP = []

# 2026-12-12：寫死的輸入由 data/inputs/in.csv 擁有（tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    if tag == IP and not inc: raise SystemExit(f"{key}: Interested-party 須填來源誘因")
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


# ---------------- 市場與資本結構
add("px_date", "股價基準日（收盤）", "日期", None, PXD, None, D0, "software_ai/data/px/%s（Yahoo Finance 日線收盤，未還原股利；經 data/tools/px.py 讀取）" % PXF)
add("px", "現價（%s 收盤；Euronext Paris）" % PXS, "EUR/股", None, PXC["close"], None, D0, "software_ai/data/px/%s 代號 TEP（Yahoo Finance TEP.PA 日線收盤；單一來源）" % PXF)
add("fx_eurusd", "匯率 EUR/USD（只用於把 Tokenomics 美元推論成本換成歐元）", "USD/EUR", None, FXC["rate"], None, D0, "software_ai/data/px/%s 代號 FX_EURUSD（%s）" % (PXF, FXC["date"]))
add("bs_date", "資產負債表日（2026 上半年底）", "日期", None, datetime.date(2026, 6, 30), None, D0, H1PR + " 資產負債表")
add("sh_v", "評價股數（2026-11-30 流通股 58.524＋上半年稀釋績效股 0.260）", "M股", 58.5242, 58.7842, 59.874, DE,
    "TP 2026-11-30 每月股數與表決權申報（AMF）：發行 59,874,365 − 庫藏 1,350,165＝58,524,200；TP 2026 上半年半年報（AMF 2026-07-30）附註 3.5：稀釋績效股 260,036；低＝只計流通股；高＝全部已發行股數")
add("sh_ps", "同業比較用股數（基本流通股；已扣庫藏股）", "M股", None, 58.5242, None, D0, "TP 2026-11-30 每月股數與表決權申報（AMF）：58,524,200 股（6 月底 58,133,631；7 月底以庫藏股交付 2023 年績效股）；同業 P/S、本公司現行 P/S 與歷史相對倍數的市值都用基本流通股，反推每股也要除以同一種股數（2026-12-24 改；原本除以稀釋股數 58.38，低估約 0.4%）")
add("cash", "現金及約當現金（2026-06-30）", "EUR M", None, 1027.0, None, D0, H1PR + " 資產負債表（2025-12-31 為 996）")
add("debt", "金融負債（2026-06-30；非流動 3,629＋流動 617；帳面值）", "EUR M", None, 4246.0, None, D0,
    H1PR + " 資產負債表：Other financial liabilities 非流動 3,629、流動 617（2025-12-31：3,182＋1,003）。本金與帳面的差額見 debt_c")
add("debt_c", "未攤銷借款發行成本與折價（帳面值還原為本金）", "EUR M", None, 26.0, None, D0, "TP 2026 上半年半年報（AMF 2026-07-30）附註 7.2：借款本金 4,205＋透支 7＋其他 60 − 26＝帳面 4,246")
add("deriv", "借款相關衍生工具資產（公司淨債務定義會扣除）", "EUR M", None, 7.0, None, D0, "TP 2026 上半年半年報（AMF 2026-07-30）資產負債表")
add("pens", "退職後福利負債（確定給付；2026-06-30）", "EUR M", None, 87.0, None, D0, "TP 2026 上半年半年報（AMF 2026-07-30）附註 3.9 p.12")
add("ai_inv", "AI 公司少數股權投資（Sanas、Ema、Parloa）", "EUR M", 0.0, 25.9, None, D0, "TP 2026 上半年半年報（AMF 2026-07-30）附註 2.2 p.8；低＝不計")
add("lease", "租賃負債（IFRS 16；2026-06-30；非流動 601＋流動 200）", "EUR M", None, 801.0, None, D0,
    H1PR + " 資產負債表（2025-12-31：585＋198＝783）。全額列入債務（DCF 規格 3a）；租賃的使用權資產折舊已在 EBITA 內扣除、租賃利息未扣，故列債務與 FCFF 口徑一致")
add("nci", "非控制權益（2026-06-30）", "EUR M", None, 0.0, None, D0, H1PR + " 資產負債表非控制權益列空白、淨利全數歸屬母公司")
add("dps", "每股股利（最近一次已發放：2025 年度股利，2026 年發放）", "EUR/股", None, 4.50, None, D0, FY25 + " 提議 4.50 歐元／股（2024 年度 4.20）；" + H1PR + " 現金流量表發放股利 262（≈4.50 × 58.2M 股）")
add("rf_date", "無風險利率基準日", "日期", None, RFD, None, D0, "software_ai/data/market_params_%s.json（px.rf(\"FR\")）" % PX.DATE)
add("rf", "無風險利率（法國 10 年期公債）", "比例", 0.035, RFC["value"], 0.055, RFC["tag"], "software_ai/data/market_params_%s.json：%s；第二來源：%s" % (PX.DATE, RFC["source"], RFC["second_source"]), "資料商頁面，非官方收盤，單一來源" if RFC["tag"] == IP else "")
add("beta_raw", "Beta（5 年，單一來源；Blume 調整後再依現行槓桿重新加槓桿）", "—", 0.41, 0.63, 0.82, D0, "StockAnalysis TEP statistics 頁 Beta (5Y) 0.63（2026-11-08 版）；第二來源未找到；低＝同業最低（CNXC、TTEC 0.41）；高 0.82＝使重新加槓桿後的 β 約 1.3（2026-12-19 依獨立核對，專案預設：回歸期間的 β 未反映股價大跌後的槓桿）")
add("de_hist", "β 回歸期間的代表性 D/E（去槓桿用；債務 ÷ 股權市值）", "倍", 0.3, 0.5, 0.7, AS, "5 年 β 回歸期間（2021–2026）股價由高點大跌，D/E 由約 0.2 升到現行約 1.4；取 0.5 為期間代表值（獨立核對 2026-12-19 的建議值；逐年 D/E 未核對）；Hamada：β 無槓桿＝β ÷ (1＋(1−稅率)×D/E)")
add("beta_relev", "β 是否依現行 D/E 重新加槓桿（1＝Hamada 重新加槓桿；0＝只用 Blume 調整，v0.1 建置原法）", "旗標", 0, 1, None, AS, "2026-12-19 依獨立核對，專案預設：股權市值低於債務後，未重新加槓桿的 β 低估股權風險；0＝對照讀數（WACC 約 5.7%）")
add("erp", "股權風險溢酬", "比例", 0.04, 0.05, 0.06, AS, "DCF 標準規格預設 5%（4–6%）")
add("kd_sp", "稅前債務信用利差（相對 rf）", "比例", 0.01, 0.02, 0.03, AS, "2026-05-28 新發公司債票面 4.75%（7 億歐元，2032 年到期）與 5.375%（5 億歐元，2035 年到期），都低於模型的 rf＋2%；2026 上半年支付利息 85（年化 170）÷ 金融負債約 4,200＝約 4.0%（Derived，反映發行時的舊票面，低於現行 rf＋利差）；股價崩跌後信用利差擴大，基準 rf＋2%（2026-12-19 依獨立核對，專案預設；v0.1 建置時為 1%），區間 1%–3%")
add("wacc_adj", "WACC 平移（敏感度 ±1 個百分點；DCF 規格第 4 節）", "比例", -0.01, 0.0, 0.01, AS, "DCF 規格第 4 節：敏感度至少涵蓋 WACC ±1pt；基準 0")
add("tv_alt", "永續價值改用 FCFF×(1+g)÷(WACC−g) 替代法（1＝替代法；0＝規格 NOPAT 法）", "旗標", None, 0, 1, AS, "DCF 規格第 4 節：終值替代法敏感度；基準 0")
add("ext_on", "是否設延伸期 FY2033–FY2037（1＝設；0＝終值直接接 FY2032 年底）", "旗標", 0, 1, None, AS, "G13b 第 1 節同構：FY2032 時 AI 侵蝕仍在進行（情境 C 營收年減），直接接永續價值等於假設侵蝕在 FY2032 停止；延伸期讓侵蝕依同一斜率再走 5 年，再接永續價值")
add("ext_a", "延伸期 AI 自動化與口譯侵蝕是否依 FY2026–FY2032 斜率持續（1＝持續；0＝停在 FY2032）", "旗標", 0, 1, None, AS, "侵蝕型命題：AI 客服代理的滲透沒有理由在 FY2032 停止；持續是假設，停止列 Sens")
add("a_max", "自動化工時占比上限（延伸期）", "比例", None, 0.9, None, AS, "保留少量需要人工的高價值互動；只在延伸期作上限")
add("ext_tomax", "延伸期自動化是否一路走到上限 a_max（1＝FY2037 線性走到 a_max 再接永續；0＝依 FY2026–FY2032 斜率）", "旗標", None, 0, 1, AS, "2026-12-19 依獨立核對，專案預設：情境 B 在 FY2037 自動化占比仍以每年約 3.8 點上升，接永續等於假設侵蝕在 FY2037 停住；本案讓侵蝕在延伸期走完（比原斜率快，偏保守）")
add("ext_cx", "延伸期資本支出是否走到終值隱含再投資水準（1＝是；0＝維持 FY2032 比率）", "旗標", 0, 1, None, AS, "G13b 1.2 第 5 點定稿：FY2037 FCFF＝NOPAT×(1−g÷RONIC)，與永續價值公式一致")
add("g_tv", "永續成長率", "比例", 0.02, 0.03, 0.04, AS, "DCF 標準規格預設 3%（2–4%）；RONIC＝WACC 時 g 不影響永續價值（NOPAT×(1+g)÷WACC）")
add("ronic_sp", "RONIC 減 WACC 的利差", "比例", -0.02, 0.0, 0.02, AS, "DCF 標準規格預設 RONIC＝WACC（新投資價值中性）")
add("tax", "稅率（NOPAT 與損益）", "比例", 0.26, 0.29, 0.34, AS, "2026 上半年有效稅率 29.0%（H1 新聞稿）；FY2025 36.8%（289÷786）、FY2024 39.8%（含不可抵扣項目）；基準取最近一期 29%，區間為敏感度")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
add("cm_adj", "Comparable 倍數調整係數（本公司對同業中位數的歷史相對倍數；rel_mult 基準）", "倍", RM["sens"]["low"], RM["geo_base"], RM["sens"]["high"], DE,
    "software_ai/data/relmult_hist/out/teleperformance.json（產生日 %s；方法 %s）：%s；PS 讀數 %.4f；PSG 讀數無（半年報公司，成長比取不到）；低／高＝sens.low／sens.high（5 年內最低／最高）；同業 CNXC、G、EXLS、TTEC" % (RM["generated"], RM_METHOD, RM["base_source"], RM["ps_reading"]))
add("ps_use_db", "同業 P/S 來源切換（0＝現價日同業 P/S；1＝資料庫最近一季中位；Sens 對照案）", "旗標", None, 0, None, AS, "G7 第 2 條：Sens 對照案，基準 0")
add("ps_med_db", "同業 P/S：資料庫最近一季中位（對照用）", "倍", None, PPC["db_last_quarter"]["median"], None, DE, PPF + " db_last_quarter（季末 %s，%d 家；Derived）" % (PPC["db_last_quarter"]["q"], PPC["db_last_quarter"]["n_peers"]))
add("rel_one", "對照：相對倍數＝1.00（Sens 案）", "倍", None, 1.0, None, AS, "G16 第 3 條第 5 項：相對倍數有疑慮時列「相對倍數＝1.00」讀數")
add("nd_cnxc", "同業淨債務：Concentrix（CNXC；只用於 EV/S 對照列，不進加權）", "USD M", None, 5040.0, None, D0, "StockAnalysis CNXC statistics 頁 Net Cash／Debt −5.04B（總債務 5.28B、現金 0.24B；頁面資料 2026-12-13；最近一季資產負債表；債務口徑依資料商，未逐家核對是否含租賃）")
add("nd_g", "同業淨債務：Genpact（G；只用於 EV/S 對照列，不進加權）", "USD M", None, 902.0, None, D0, "StockAnalysis G statistics 頁 Net Cash −902.03M（總債務 1.40B、現金 0.50B；頁面資料 2026-12-14；債務口徑依資料商）")
add("nd_exls", "同業淨債務：EXL Service（EXLS；只用於 EV/S 對照列，不進加權）", "USD M", None, 285.0, None, D0, "StockAnalysis EXLS statistics 頁 Net Cash −285.10M（總債務 617.78M、現金 332.68M；頁面資料 2026-12-13；債務口徑依資料商）")
add("nd_ttec", "同業淨債務：TTEC（TTEC；只用於 EV/S 對照列，不進加權）", "USD M", None, 809.0, None, D0, "StockAnalysis TTEC statistics 頁 Net Cash／Debt −809.34M（總債務 900.43M、現金 91.09M；頁面資料 2026-12-14；債務口徑依資料商）")
# ---------------- 命題（原型 L：坐席工時 × 每工時價格）
add("hc_y25", "Core Services 期末員工數 FY2025", "千人", None, 468.23, None, IP, URD + "：2025-12-31 Core Services 468,230 人、Specialized Services 17,266 人（合計約 49 萬人）", "公司自揭人數")
add("util", "坐席計費利用率（計費工時占可用工時）", "比例", 0.75, 0.85, 0.92, AS, "公司不揭露；unit_economics L_util 區間；只影響時薪換算，不影響營收（時薪由營收反推）")
add("hrs", "每人年可用工時", "小時/年", 1800, 1900, 2000, AS, "公司不揭露；坐席以全職輪班計（約 48 週 × 40 小時）；只影響時薪與工時換算")
add("hg", "AI 前坐席工時年增（客戶外包量）", "比例/年", 0.0, 0.015, 0.03, AS, "Core LFL：2024 +1.4%（備考）、2025 +2.7%、2026 Q3 除信任與安全（T&S）+2.9%（Verified）；AI 前總成長約 3% 拆成量 1.5%＋價 1.5%（拆分為假設，公司不揭露量價）")
add("rg", "AI 前每工時價格成長（含工資轉嫁）", "比例/年", 0.0, 0.015, 0.03, AS, "同上；離岸工資通膨轉嫁，公司未揭露價格。反向證據：TP 2026 第三季營收公告稱離岸交付加速——交付移往低成本地區會壓低每工時營收，與正的價格成長方向相反；基準維持 1.5%（專案預設 2026-12-19），rg＝0 為敏感度低端")
add("fx26", "FY2026 匯率與範圍對報表營收的影響（只在 FY2026）", "比例", -0.02, -0.012, 0.0, DE, Q3PR + "：9M 2026 報表 −2.7%、LFL −1.5%，差 −1.2 點（含匯率、範圍、惡性通膨）；FY2027 起匯率不建模")
add("a26", "AI 自動化工時占比 FY2026（相對 FY2025 基期；情境共同）", "比例", 0.03, 0.05, 0.07, AS,
    "歸因假設（2026-12-19 依獨立核對由 Derived 改標 Assumed：把 FY2026 LFL 對 AI 前 3% 的缺口全部歸給 AI，公司另提離岸交付與 T&S 合約因素）。由實績反推：AI 前 3.0%（hg＋rg）與 9M 2026 Core LFL −1.2%（" + Q3PR + "）之差約 4 點；其中 T&S（占 Core 9%，URD）下滑約 40%（Derived：Q3 Core LFL −1.0% 對除 T&S +2.9%）貢獻約 3.6 點——內容審核被 AI 自動審核替代是目前唯一看得到的大規模侵蝕")
add("r26", "價格保留率 FY2026（情境共同）", "比例", 0.0, 0.10, 0.25, AS, "結果計價與後台方案占營收逾 15%、中個位數成長（H1 新聞稿，Interested-party）；FY2026 起點取低值")
add("n26", "AI 新服務營收占 AI 前營收 FY2026（情境共同）", "比例", 0.0, 0.005, 0.015, AS, "AI 方案與 AI 資料服務「強勁雙位數成長」（H1 新聞稿，Interested-party），未揭露金額；起點為假設")
add("sg", "Specialized Services AI 前年增", "比例/年", 0.0, 0.02, 0.04, AS, "Specialized LFL：2024 +10.1%（備考）、2025 −9.3%（TLScontact 合約到期）、9M 2026 −3.6%（Verified）；AI 前取 2%")
add("as26", "Specialized AI 侵蝕占比 FY2026（機器口譯替代；情境共同）", "比例", 0.02, 0.05, 0.08, AS, "9M 2026 Specialized LFL −3.6% 對 AI 前 2% 之差約 5.6 點；其中 AI 口譯與簽證合約到期無法拆分（分不出來），全數歸 AI 為偏保守的假設")
add("tlen", "代理任務長度（人類完成時間；一通客服互動）", "小時", None, TLEN, None, D0, "Tokenomics v22.6 IF_TaskLen 第 2 項（0.1 小時＝6 分鐘）；快照 data/tokenomics_snapshot_v22.6.json")
add("cps", "每成功任務推論成本（Sol 層級市場價；Terra 為低、Astra 為高；美元）", "US$/件", CPS["Terra"], CPS["Sol"], CPS["Astra"], AN,
    "Tokenomics v22.6：任務 2 每次嘗試 token（新鮮 %d／快取 %d／decode %d；IF_TaskTok*）× 層級有效牌價（IF_PriceFresh／Cached／Out）÷ 成功率（IF_TaskSucc）；公司未揭露 token 量與 AI 互動量，選哪一層屬類比；語音互動 token 可能更多（上界見 Sens）" % (TOK["IF_TaskTokFresh"], TOK["IF_TaskTokCached"], TOK["IF_TaskTokDec"]))
add("px_dec", "每件推論成本逐年變動（FY2027 起）", "比例/年", -0.25, 0.0, 0.0, AS, "價格路徑待 AI供應鏈 登錄；基準持平（保守）；低端每年降 25%")
add("k_ai", "AI 方案交付成本占保留營收比例（AI 平台授權、整合與監管人力；不含推論）", "比例", 0.3, 0.5, 0.8, AS, "公司未揭露 AI 方案毛利；被自動化工時中保留向客戶收取的部分，需由 TP 付平台與整合成本（第三方 AI 客服平台授權、整合工程與人工監管）；0.5＝保留營收的一半付給 AI 平台與整合、另一半成為 EBITA，也就是保留營收的 EBITA 率 50%，高於 Core（FY2025 約 11.6%）與 Specialized（約 29%）兩個分部（不在兩者之間）；理由是保留營收不再需要坐席人力，但 TP 是轉售第三方 AI 平台的整合商，50% 偏樂觀。這是承重假設，區間 0.3–0.8 保留（0.8＝保留營收 EBITA 率 20%）")
add("cs", "自動化工時省下的交付成本比例（相對交付成本全額）", "比例", 0.65, 0.85, 1.0, AS, "人事費占營收 71%（H1 2026：3,466÷4,883，Derived），坐席是變動成本（年流動率高，人數可隨量調整）。2026 上半年 LFL −1.7% 而經常性 EBITA 率持平 13.6%、全年指引持平約 14.6%（Verified／Interested-party），但這個持平含 Future Forward 效率計畫的節省（年化 150–170 百萬歐元、重組費用 120–140，TP 2026 第三季營收公告；見 eff_sv）：2026 年內節省約 80 時，重現指引約需 0.82，約 150 時約需 0.67，不扣節省約 0.95。實績與 0.67–0.95 都相容，0.85 為中間值（2026-12-19 依獨立核對，專案預設；v0.1 建置時 0.95）；低端 0.65、高端 1.0")
add("cmp_ev", "同業比較是否改用企業價值口徑（0＝P/S 股權口徑，規則預設；1＝EV/S 後扣淨債務，處理槓桿差異）", "旗標", None, 0, 1, AS, "TP 淨債務（含租賃）40 億歐元、高於股權市值；同業 P/S 不分槓桿，規則的 P/S 主腿會高估 TP。只列對照，不改規則")
add("eff_on", "效率計畫節省是否另外加回 Core 成本（1＝加回；0＝不另加：cs 0.85 已由含節省的 2026 實績校準，另加會重複計算）", "旗標", None, 0, None, AS, "2026-12-19 依獨立核對，專案預設：節省另列一個輸入讓讀者看得到，基準不另加；Sens 另列「cs 降到與加回節省相容的值＋加回節省」兩個組合案")
add("eff_sv", "Future Forward 效率計畫年化節省（eff_on＝1 時自 FY2027 起每年減少 Core 成本）", "EUR M", None, 160, None, IP, Q3PR + "：效率計畫年化節省 150–170、重組費用落在 120–140 高端；取中點 160", "公司指引")
add("eff_ph26", "FY2026 年內實現的節省占年化節省比例（eff_on＝1 時用）", "比例", None, 0.5, None, AS, "公司未揭露年內實現時點；重組費用上半年已認列 109，取一半（獨立核對 2026-12-19 的估法）")
add("c0_dr", "Core 成本率（不含推論）逐年變動（FY2027 起）", "百分點/年", -0.003, 0.0, 0.003, AS, "規則：比率無證據時持平於 FY2025 實績（Core EBITA 率 11.55%，不含控股）；公司效率計畫年化節省 150–170（Interested-party）另列 eff_sv（基準不另加，見 cs）")
add("hold", "控股（Holdings）EBITA（每年）", "EUR M", 20, 40, 60, AS, "FY2025 40、FY2024 58、2026 上半年 33（Verified）；持平於 FY2025")
add("d_em", "Core 中 EMEA-APAC 營收占比逐年變動", "百分點/年", -0.005, 0.0, 0.005, AS, "持平於 FY2025（53.85%）；FY2024 52.34%（Derived）")
add("sbc_pct", "股票薪酬占營收（EBITA 不含、營業利益內扣除）", "比例", 0.003, 0.0075, 0.009, DE, "FY2025 77÷10,209＝0.75%；FY2024 91÷10,280＝0.89%；2026 上半年 15÷4,883＝0.31%（Derived）")
add("am26", "收購無形資產攤銷 FY2026", "EUR M", None, 212, None, DE, "2026 上半年 106 × 2（H1 新聞稿；FY2025 218、FY2024 220）")
add("am_dec", "收購無形資產攤銷逐年遞減（FY2027 起）", "比例/年", 0.0, 0.10, 0.20, AS, "攤銷隨 Majorel、ZP 等客戶關係攤完遞減；不影響 EBITA，只影響稅與 EPS")
add("nr26", "FY2026 非經常費用（重組，Future Forward）", "EUR M", 120, 140, 160, IP, Q3PR + "：重組費用落在 120–140 的高端；上半年已認列 109", "公司指引")
add("nr_run", "FY2027 起每年非經常費用（重組與其他）", "EUR M", 0, 40, 100, AS, "FY2023–FY2025 營業利益與 EBITA 之間的其他非經常項目 33／112／16（Derived）；AI 轉型期重組持續的假設")
add("da_pct", "折舊與攤銷（不含使用權資產與收購無形資產）占營收", "比例", 0.022, 0.0263, 0.03, DE, "FY2025 268÷10,209＝2.63%（FY2025 新聞稿；FY2024 2.85%）")
add("capex_pct", "資本支出（淨額）占營收", "比例", 0.018, 0.024, 0.03, DE, "FY2025 246÷10,209＝2.4%；FY2024 2.1%；2026 上半年 1.9%（新聞稿）")
add("wc_k", "營運資金增加占營收增量比例（負值＝流入）", "比例", 0.05, 0.12, 0.20, AS, "BPO 以應收帳款為主（應收約 2.5 個月營收，未逐年核對）；2026 上半年營運資金 −29、2025 上半年 −122（現金流量表，Verified）；營收下降時釋出營運資金")
add("acq_run", "每年併購現金支出（FCFF 內）", "EUR M", 0, 0, 300, AS, "本模型以 LFL 成長推營收、不含併購；2025 上半年併購 459（ZP）、2026 上半年 2（Verified）；公司啟動策略組合檢視（含出售）")
# ---------------- 2026 上半年已實現現金流（資產負債表日之前；DCF 的 FY2026 只計全年 FCFF 減這一段）
add("h1_ocf", "2026 上半年營業活動淨現金流", "EUR M", None, 585.0, None, D0, H1PR + " 現金流量表（2025 上半年 588）")
add("h1_capex", "2026 上半年資本支出（淨額）", "EUR M", None, 94.0, None, D0, H1PR + "（毛額 96）")
add("h1_lease", "2026 上半年租賃付款", "EUR M", None, 163.0, None, D0, H1PR + " 現金流量表（含租賃利息；保守全扣）")
add("h1_int", "2026 上半年支付金融利息", "EUR M", None, 85.0, None, D0, H1PR + " 現金流量表；淨自由現金流 243＝585−94−163−85")
add("h1_acq", "2026 上半年併購（扣除取得現金）", "EUR M", None, 2.0, None, D0, H1PR + " 現金流量表")
add("oth_net", "財務收支淨額（含租賃利息）", "EUR M", -320, -260, -200, AS, "FY2025 −269、FY2024 −213、2026 上半年 −125（新聞稿）")
add("sh26", "FY2026 稀釋加權股數（僅 EPS 顯示）", "M股", 58.0, 58.4, 59.0, AS, "2026 上半年 58.38（Derived）；僅影響 EPS 顯示")
add("bb", "FY2027 起每年股數淨減少（僅 EPS 顯示）", "比例/年", 0.0, 0.01, 0.025, AS, "FY2025 回購 114、FY2024 184（新聞稿）；僅影響 EPS 顯示")
SC = {
 "a32": ("AI 自動化工時占比 FY2032（占 AI 前工時；線性自 a26）", "比例", 0.15, 0.28, 0.50, AS, "三情境分化依據：AI 客服代理替代坐席的速度。實測只有 FY2026 一年約 5 點（主要是 T&S）；照此速度線性延伸到 FY2032 為 0.35。A＝T&S 跑完後放慢、B＝放慢一半、C＝加速（語音代理普及；第三方研調稱 2029 年代理可自主處理多數常見客服問題，Interested-party，只作 C 的參照）", ""),
 "r32": ("價格保留率 FY2032（被自動化工時中仍向客戶收取的比例；線性自 r26）", "比例", 0.40, 0.25, 0.05, AS, "分化依據：計價模式由按工時轉向按成果與按 AI 互動。結果計價與後台逾 15%（Interested-party）；TP.ai 方案已被逾 35% 客戶採用（Q3 公告，Interested-party）", ""),
 "n32": ("AI 新服務營收占 AI 前營收 FY2032（線性自 n26）", "比例", 0.10, 0.06, 0.02, AS, "分化依據：AI 資料服務、AI 訓練資料標註、TP.ai 方案、信任與安全新需求。AI 專案 1,400 個（Q3，Interested-party）但未揭露營收", ""),
 "as32": ("Specialized AI 侵蝕占比 FY2032（線性自 as26）", "比例", 0.12, 0.25, 0.45, AS, "分化依據：LanguageLine 口譯被機器口譯替代的速度（醫療與公部門口譯有法規與責任門檻）；TLScontact 簽證服務不受 AI 影響", ""),
 "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}
for k, v in SETS.items():
    for i, row in enumerate(INP):
        if row[0] == k: INP[i] = row[:4] + (v,) + row[5:]

ws = SH["In"]
ws["A1"] = "Teleperformance（TP）個股模型 輸入頁（藍字＝輸入；黑字＝公式）。金額 EUR M（百萬歐元），會計年度 12 月制（FY2026＝2026-01-01～2026-12-31）；IFRS。"
ws["A2"] = "基準欄 E 進主模型；D／F（敏感度低／高）只用於 Sens 頁一次動一個參數，不進目標價。情境專屬列（鍵尾 _A／_B／_C）由「情境驅動對照」節並列。本版未做事前驗證。"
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
for pre, (label, unit, a, b, c_, tag, src, inc) in SC.items():
    for s, v in zip("ABC", (a, b, c_)):
        k = f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}"
        IR[k] = r
        ws.cell(r, 1, k); ws.cell(r, 2, f"情境 {s}：{label}"); ws.cell(r, 3, unit)
        ws.cell(r, 5, v).font = BLUE; ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
        r += 1
r += 1
ws.cell(r, 1, "J. 情境驅動對照（純展示；A 樂觀／B 基準／C 保守）").font = BOLD
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A", "情境 B", "情境 C", "標記", "說明"], 1): ws.cell(r, j, h).font = BOLD
SCN_H = r; r += 1
SCN_ROWS = {}
for pre, key in (("a32", "scn_a32"), ("r32", "scn_r32"), ("n32", "scn_n32"), ("as32", "scn_as32"), ("tp_w", "scn_w")):
    ks = [f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}" for s in "ABC"]
    ws.cell(r, 1, key); ws.cell(r, 2, SC[pre][0]); ws.cell(r, 3, SC[pre][1])
    for j, k in zip((4, 5, 6), ks): ws.cell(r, j, f"=E{IR[k]}")
    ws.cell(r, 7, "Derived"); ws.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；三情境並排，只引用上方輸入列")
    SCN_ROWS[key] = r; r += 1


def I(key): return f"In!$E${IR[key]}"


# ---------------- Q 頁（公司公告歷史數字）
YEARS = ["FY2023", "FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
YC = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2023", "FY2024", "FY2025"]
FCST = YEARS[3:]
FC, LC = YC["FY2026"], YC["FY2032"]
Q = SH["Q"]
Q["A1"] = "Q 頁：公司公告歷史數字（EUR M；12 月制；IFRS）。每列單一標記。FY2023 為報表值（Majorel 自 2023-11 併入；備考值不用）；FY2024 分部為 FY2025 新聞稿的重編值。"
Q["A2"] = "TP 只出半年報與季度營收公告；年度財報與上半年財報為新聞稿與 URD 數字。EBITA＝經常性 EBITA（非經常項目與股票薪酬前；公司口徑）。"
for j, h in enumerate(["指標", "FY2023", "FY2024", "FY2025", "單位", "來源", "標記", "來源誘因"], 1): Q.cell(3, j, h).font = BOLD
QR = {}
N_ = None
qdata = [
 ("seg_am", "Core Services：Americas 營收", 3933, 4190, 4026, "EUR M", FY24 + "（FY2023）；" + FY25 + "（FY2024 重編、FY2025）", D0, ""),
 ("seg_em", "Core Services：Europe, MEA & Asia-Pacific 營收", 3049, 4601, 4698, "EUR M", "同上", D0, ""),
 ("seg_sp", "Specialized Services 營收", 1363, 1489, 1485, "EUR M", "同上", D0, ""),
 ("rev", "合併營收", 8345, 10280, 10209, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("oi_am", "Core Americas EBITA（經常性）", N_, 518, 498, "EUR M", FY25 + "（FY2023 舊分部口徑，未找到同口徑報表值）", D0, ""),
 ("oi_em", "Core EMEA-APAC EBITA（經常性）", N_, 515, 510, "EUR M", FY25, D0, ""),
 ("oi_hd", "控股（Holdings）EBITA", N_, 58, 40, "EUR M", FY25, D0, ""),
 ("oi_sp", "Specialized Services EBITA（經常性）", N_, 446, 437, "EUR M", FY25, D0, ""),
 ("ebita", "經常性 EBITA（合併）", 1290, 1537, 1485, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("ebitda", "經常性 EBITDA", 1775, 2096, 2006, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("amort", "收購無形資產攤銷", 154, 220, 218, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("imp", "商譽與無形資產減損", 0, 29, 97, "EUR M", FY25 + "（FY2025 為 PSG、Health Advocate）；FY2023 未列，以 0 計", D0, ""),
 ("sbc", "股票薪酬", 105, 91, 77, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("ebit", "營業利益（EBIT）", 998, 1082, 1055, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("fin", "財務收支淨額", -178, -213, -269, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("ebt", "稅前利益", 820, 869, 786, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("tax", "所得稅", 228, 346, 289, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("ni", "歸屬母公司淨利", 592, 523, 497, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("eps", "稀釋 EPS", 10.01, 8.71, 8.40, "EUR/股", FY24 + "、" + FY25, D0, ""),
 ("da", "折舊與攤銷（不含使用權資產與收購無形資產）", 266, 293, 268, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("capex", "資本支出（淨額）", 212, 214, 246, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("lease_p", "租賃付款", 261, 311, 315, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("ocf", "營業活動淨現金流", 1375, 1813, 1614, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("nfcf", "淨自由現金流（公司口徑；FY2025 不含非經常現金支出 31）", 812, 1084, 901, "EUR M", FY24 + "、" + FY25, IP, "公司自訂 KPI"),
 ("ndebt", "淨債務（含租賃負債）", 4558, 3890, 3966, "EUR M", FY24 + "、" + FY25, D0, ""),
 ("hc", "期末員工數（千人）", N_, N_, 485.5, "千人", URD + "：Core 468,230＋Specialized 17,266；FY2023、FY2024 未讀到", IP, "公司自揭人數"),
]
rr = 4
for key, lab, a, b, c_, unit, src, tag, inc in qdata:
    QR[key] = rr
    Q.cell(rr, 1, lab)
    for j, v in zip((2, 3, 4), (a, b, c_)):
        if v is None: Q.cell(rr, j, "未找到")
        else: Q.cell(rr, j, v).font = BLUE
    Q.cell(rr, 5, unit); Q.cell(rr, 6, src); Q.cell(rr, 7, tag); Q.cell(rr, 8, inc)
    rr += 1
QR["oth_nr"] = rr
Q.cell(rr, 1, "其他非經常項目（含重組；EBITA − 攤銷 − 減損 − 股票薪酬 − EBIT；推得）")
for j, col in zip((2, 3, 4), "BCD"):
    Q.cell(rr, j, f"={col}{QR['ebita']}-{col}{QR['amort']}-{col}{QR['imp']}-{col}{QR['sbc']}-{col}{QR['ebit']}")
Q.cell(rr, 5, "EUR M"); Q.cell(rr, 7, DE); rr += 1
CHKQ = []
for lab, f, cols in (("核對：三分部營收合計－合併營收（應為 0）", "{c}%d+{c}%d+{c}%d-{c}%d" % (QR["seg_am"], QR["seg_em"], QR["seg_sp"], QR["rev"]), "BCD"),
                     ("核對：三分部 EBITA＋控股－合併 EBITA（應為 0；FY2024 起）", "{c}%d+{c}%d+{c}%d+{c}%d-{c}%d" % (QR["oi_am"], QR["oi_em"], QR["oi_hd"], QR["oi_sp"], QR["ebita"]), "CD"),
                     ("核對：EBIT＋財務收支－稅前利益（應為 0）", "{c}%d+{c}%d-{c}%d" % (QR["ebit"], QR["fin"], QR["ebt"]), "BCD")):
    Q.cell(rr, 1, lab)
    for col in "BCD":
        Q[f"{col}{rr}"] = ("=" + f.format(c=col)) if col in cols else 0
    CHKQ.append(rr); rr += 1

rr += 1
Q.cell(rr, 1, "2026 上半年實績（2026-01-01～06-30；對照 2025 上半年）與 2026 第三季、前九月營收：EUR M").font = BOLD
rr += 1
for j, h in enumerate(["指標", "前一年同期", "本期", "報表年增", "單位", "來源", "標記", "來源誘因"], 1): Q.cell(rr, j, h).font = BOLD
rr += 1
H1R = {}
h1data = [
 ("h1_rev", "H1 合併營收（LFL −1.7%）", 5116, 4883, H1PR, D0, ""),
 ("h1_am", "H1 Core Americas 營收（LFL −0.4%）", 2082, 1984, H1PR, D0, ""),
 ("h1_em", "H1 Core EMEA-APAC 營收（LFL −2.1%）", 2319, 2236, H1PR, D0, ""),
 ("h1_sp", "H1 Specialized Services 營收（LFL −3.9%）", 715, 663, H1PR, D0, ""),
 ("h1_ebita", "H1 經常性 EBITA（13.6%）", 697, 662, H1PR, D0, ""),
 ("h1_oiam", "H1 Core Americas EBITA", 239, 186, H1PR, D0, ""),
 ("h1_oiem", "H1 Core EMEA-APAC EBITA", 227, 224, H1PR, D0, ""),
 ("h1_oihd", "H1 控股 EBITA", 19, 33, H1PR, D0, ""),
 ("h1_oisp", "H1 Specialized EBITA（33.0%）", 212, 219, H1PR, D0, ""),
 ("h1_ebit", "H1 營業利益（含重組 109）", 530, 430, H1PR, D0, ""),
 ("h1_ni", "H1 歸屬母公司淨利", 249, 216, H1PR, D0, ""),
 ("h1_eps", "H1 稀釋 EPS（EUR）", 4.19, 3.70, H1PR, D0, ""),
 ("h1_nfcf", "H1 淨自由現金流（公司口徑）", 259, 243, H1PR, IP, "公司自訂 KPI"),
 ("q3_rev", "Q3 合併營收（LFL −1.2%；除 T&S +2.0%）", 2507, 2532, Q3PR, D0, ""),
 ("q3_am", "Q3 Core Americas 營收（LFL −0.3%）", 995, 1045, Q3PR, D0, ""),
 ("q3_em", "Q3 Core EMEA-APAC 營收（LFL −1.5%）", 1171, 1149, Q3PR, D0, ""),
 ("q3_sp", "Q3 Specialized Services 營收（LFL −2.9%）", 341, 338, Q3PR, D0, ""),
 ("m9_rev", "前九月合併營收（LFL −1.5%）", 7623, 7415, Q3PR, D0, ""),
 ("m9_core", "前九月 Core Services 營收（LFL −1.2%；Q3 除 T&S +2.9%）", 6567, 6414, Q3PR, D0, ""),
 ("m9_sp", "前九月 Specialized Services 營收（LFL −3.6%）", 1056, 1001, Q3PR, D0, ""),
]
for key, lab, a, b2, src, tag, inc in h1data:
    H1R[key] = rr
    Q.cell(rr, 1, lab); Q.cell(rr, 2, a).font = BLUE; Q.cell(rr, 3, b2).font = BLUE
    Q.cell(rr, 4, f"=C{rr}/B{rr}-1"); Q.cell(rr, 5, "EUR/股" if "EPS" in lab else "EUR M"); Q.cell(rr, 6, src); Q.cell(rr, 7, tag); Q.cell(rr, 8, inc)
    rr += 1
for lab, ks, tot in (("核對：H1 三分部營收合計－合併營收（應為 0）", ("h1_am", "h1_em", "h1_sp"), "h1_rev"),
                     ("核對：H1 三分部 EBITA＋控股－合併 EBITA（應為 0）", ("h1_oiam", "h1_oiem", "h1_oihd", "h1_oisp"), "h1_ebita"),
                     ("核對：Q3 三分部營收合計－合併營收（應為 0）", ("q3_am", "q3_em", "q3_sp"), "q3_rev"),
                     ("核對：前九月兩分部營收合計－合併營收（應為 0）", ("m9_core", "m9_sp"), "m9_rev")):
    Q.cell(rr, 1, lab)
    for col in "BC": Q[f"{col}{rr}"] = "=" + "+".join(f"{col}{H1R[k]}" for k in ks) + f"-{col}{H1R[tot]}"
    CHKQ.append(rr); rr += 1
Q.cell(rr, 1, "AI 揭露（皆 Interested-party）：TP.ai 專案 2025 年逾 500 個 → 2026-06 逾 1,100 個 → 2026-09 約 1,400 個；逾 35% 客戶使用 TP.ai；AI 方案與 AI 資料服務「強勁雙位數成長」、結果計價與後台方案逾營收 15%；AI 營收金額未揭露（查過 H1 新聞稿、Q3 公告、FY2025 新聞稿）。")
Q_AI = rr


def QH(key, y): return f"Q!${'BCD'[HIST.index(y)]}${QR[key]}"


# ---------------- Seg 頁（命題模組；原型 L）
S = SH["Seg"]
S["A1"] = ("命題模組（原型 L：按坐席工時計價）：Core 營收＝AI 前營收 R0（坐席人力 × 利用率 × 可用工時 × 時薪）−（被 AI 客服代理取代的工時 × 時薪 ×（1−價格保留率））＋ AI 新服務營收；"
           "Specialized 營收＝AI 前營收 −（機器口譯替代 ×（1−價格保留率））；推論成本＝被自動化工時 ÷ 每通互動時長 × 每成功互動成本（Tokenomics v22.6 快照，美元換歐元）。AI 淨效果＝新服務增量 − 定價侵蝕 − 推論成本。")
S["A2"] = ("變數沿用 software_ai/unit_economics：L_util、L_hrs、L_rate、a（自動化比例）、r（價格保留率）、n（新服務占比）；FY2025 基期已含既有 AI 影響，a、r、n 皆為相對基期的增量，"
           "FY2026 三情境共用（a26、r26、n26、as26，由 9M 2026 實績反推），FY2027 起以 a32、r32、n32、as32 線性分化。")
SEGLAB = ["t", "hc0", "rate", "r0", "a", "rr", "n", "hauto", "tasks", "cps", "eros", "incr", "inf", "net", "hc_ai", "core", "sh_em", "sh_am",
          "rs0", "as", "eros_s", "seg_am", "seg_em", "seg_sp", "rev", "chk1"]
LABS = {"t": "年序（FY2025＝0）", "hc0": "AI 前 Core 坐席人力（期末，千人）", "rate": "混合計費時薪（FY2025 Core 營收反推；EUR/小時）", "r0": "Core AI 前營收 R0（人力 × 利用率 × 可用工時 × 時薪）",
        "a": "自動化工時占比 a（相對 FY2025 基期）", "rr": "價格保留率 r", "n": "AI 新服務營收占 R0 比例 n", "hauto": "被自動化工時（百萬小時）", "tasks": "AI 處理互動數（百萬通）",
        "cps": "每成功互動推論成本（EUR；Tokenomics 美元 ÷ EUR/USD）",
        "eros": "AI 淨效果之一：定價侵蝕（Core R0 × a ×（1−r）＋ Specialized 侵蝕）", "incr": "AI 淨效果之二：新服務營收增量（R0 × n）", "inf": "AI 淨效果之三：推論成本（Tokenomics 市場價）",
        "net": "AI 淨效果（增量 − 侵蝕 − 推論成本）", "hc_ai": "AI 後所需 Core 坐席人力（千人；人力替代的結果）", "core": "Core Services 營收（R0 − Core 侵蝕 + 增量）",
        "sh_em": "Core 中 EMEA-APAC 占比", "sh_am": "Core 中 Americas 占比（殘差）", "rs0": "Specialized AI 前營收", "as": "Specialized AI 侵蝕占比", "eros_s": "Specialized 定價侵蝕（AI 前 × 侵蝕占比 ×（1−r））",
        "seg_am": "Core Services：Americas", "seg_em": "Core Services：Europe, MEA & Asia-Pacific", "seg_sp": "Specialized Services", "rev": "合併營收",
        "chk1": "檢查：三分部營收合計 − 合併營收"}
SR = {}
for si, s in enumerate("ABC"):
    r0 = 4 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{ {'A':'樂觀：自動化慢、價格保留高、新服務多','B':'基準','C':'保守：自動化快、價格保留低、新服務少'}[s] }）").font = BOLD
    for y, c in YC.items():
        S[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); S[f"{c}{r0+1}"].font = BOLD
    S.cell(r0 + 1, 1, "EUR M 除另註")
    rows = {k: r0 + 2 + i for i, k in enumerate(SEGLAB)}
    SR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items(): S.cell(rw, 1, LABS[k])
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        P = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            S[R("rev")] = f"={QH('rev', y)}"
            for k in ("seg_am", "seg_em", "seg_sp"): S[R(k)] = f"={QH(k, y)}"
            S[R("core")] = f"={R('seg_am')}+{R('seg_em')}"
            S[R("sh_em")] = f"={R('seg_em')}/{R('core')}"; S[R("sh_am")] = f"={R('seg_am')}/{R('core')}"
            S[R("chk1")] = f"={R('seg_am')}+{R('seg_em')}+{R('seg_sp')}-{R('rev')}"
            if y == "FY2025":
                S[R("t")] = 0
                S[R("hc0")] = f"={I('hc_y25')}"
                S[R("rate")] = f"={R('core')}*1000000/({R('hc0')}*1000*{I('util')}*{I('hrs')})"
                S[R("r0")] = f"={R('hc0')}*1000*{I('util')}*{I('hrs')}*{R('rate')}/1000000"
                S[R("rs0")] = f"={R('seg_sp')}"
            continue
        fxf = f"*(1+{I('fx26')})" if y == "FY2026" else ""
        S[R("t")] = f"={P('t')}+1"
        S[R("hc0")] = f"={P('hc0')}*(1+{I('hg')})"
        S[R("rate")] = f"={P('rate')}*(1+{I('rg')}){fxf}"
        S[R("r0")] = f"={R('hc0')}*1000*{I('util')}*{I('hrs')}*{R('rate')}/1000000"
        S[R("a")] = f"={I('a26')}+({I('a32_'+s)}-{I('a26')})*({R('t')}-1)/6"
        S[R("rr")] = f"={I('r26')}+({I('r32_'+s)}-{I('r26')})*({R('t')}-1)/6"
        S[R("n")] = f"={I('n26')}+({I('n32_'+s)}-{I('n26')})*({R('t')}-1)/6"
        S[R("as")] = f"={I('as26')}+({I('as32_'+s)}-{I('as26')})*({R('t')}-1)/6"
        S[R("hauto")] = f"={R('hc0')}*1000*{I('util')}*{I('hrs')}*{R('a')}/1000000"
        S[R("tasks")] = f"={R('hauto')}/{I('tlen')}"
        S[R("cps")] = f"={I('cps')}/{I('fx_eurusd')}*(1+{I('px_dec')})^MAX({R('t')}-1,0)"
        S[R("rs0")] = f"={P('rs0')}*(1+{I('sg')}){fxf}"
        S[R("eros_s")] = f"={R('rs0')}*{R('as')}*(1-{R('rr')})"
        S[R("eros")] = f"={R('r0')}*{R('a')}*(1-{R('rr')})+{R('eros_s')}"
        S[R("incr")] = f"={R('r0')}*{R('n')}"
        S[R("inf")] = f"={R('tasks')}*{R('cps')}"
        S[R("net")] = f"={R('incr')}-{R('eros')}-{R('inf')}"
        S[R("hc_ai")] = f"={R('hc0')}*(1-{R('a')})+{R('incr')}*1000000/({R('rate')}*{I('util')}*{I('hrs')})/1000"
        S[R("core")] = f"={R('r0')}*(1-{R('a')}*(1-{R('rr')}))+{R('incr')}"
        S[R("sh_em")] = f"={P('sh_em')}+{I('d_em')}"; S[R("sh_am")] = f"=1-{R('sh_em')}"
        S[R("seg_am")] = f"={R('core')}*{R('sh_am')}"; S[R("seg_em")] = f"={R('core')}*{R('sh_em')}"
        S[R("seg_sp")] = f"={R('rs0')}-{R('eros_s')}"
        S[R("rev")] = f"={R('core')}+{R('seg_sp')}"
        S[R("chk1")] = f"={R('seg_am')}+{R('seg_em')}+{R('seg_sp')}-{R('rev')}"
SEG_END = 4 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：推論成本取 Tokenomics 市場價（有效牌價）；公司未揭露 token 量與 AI 互動量，每互動 token 取 Tokenomics 任務 2（類比，6 分鐘的短互動），不以聊天基數乘倍數。全成本對照（IF_FullCostDefault）本版未列。").font = BOLD

# ---------------- PL 頁
P = SH["PL"]
P["A1"] = "損益表：官方報告分部三個（Core Services Americas、Core Services Europe, MEA & Asia-Pacific、Specialized Services；公司年報分部），營收與經常性 EBITA 皆為公司口徑（IFRS）。EUR M。"
P["A2"] = ("FY2023A–FY2025A 取自 Q 頁；FY2026E–FY2032E 為情境預測。分部 EBITA：Core＝Core 營收 × FY2025 成本率結構（自動化工時只省 cs 比例的交付成本）、兩區域依 FY2025 區域利益率＋共同平移；"
           "Specialized 同理；另加控股 EBITA。營業利益（EBIT）＝經常性 EBITA − 股票薪酬 − 收購無形資產攤銷 − 非經常費用。")
PLB = ["rev", "core", "spec", "c0", "cost_c", "inf", "ebita_c", "c0s", "cost_s", "ebita_s", "hold", "ebita", "sbc", "amort", "nrec", "ebit", "da", "capex", "nopat", "dwc", "acq",
       "fcff", "oth", "ebt", "taxx", "ni", "nci", "ni_own", "shs", "eps", "gate", "kshift", "oi_am", "oi_em", "oi_sp", "chk_oi"]
PLL = {"rev": "營收", "core": "Core Services 營收", "spec": "Specialized Services 營收", "c0": "Core 成本率（不含推論；占交付基礎）", "cost_c": "Core 營運成本（不含推論；eff_on＝1 時扣效率計畫節省）", "inf": "AI 推論成本",
       "ebita_c": "Core EBITA（不含控股）", "c0s": "Specialized 成本率", "cost_s": "Specialized 營運成本", "ebita_s": "Specialized EBITA", "hold": "控股 EBITA", "ebita": "經常性 EBITA（合併）",
       "sbc": "股票薪酬", "amort": "收購無形資產攤銷", "nrec": "非經常費用（重組等）", "ebit": "營業利益（EBIT）", "da": "折舊與攤銷（不含使用權資產與收購無形資產）", "capex": "資本支出",
       "nopat": "NOPAT（EBIT − MAX(0,EBIT)×稅率；股票薪酬已在費用內，不加回）", "dwc": "營運資金增加", "acq": "併購現金支出",
       "fcff": "無槓桿自由現金流 FCFF（NOPAT＋折舊攤銷＋收購無形資產攤銷−資本支出−營運資金增加−併購）", "oth": "財務收支淨額", "ebt": "稅前利益", "taxx": "所得稅", "ni": "淨利（含非控制權益）", "nci": "非控制權益",
       "ni_own": "歸屬母公司淨利", "shs": "稀釋股數（M）", "eps": "EPS（稀釋，歐元）", "gate": "收支（FCFF＋稅後財務收支−股利）", "kshift": "Core 區域利益率共同平移",
       "oi_am": "Core Americas EBITA", "oi_em": "Core EMEA-APAC EBITA", "oi_sp": "Specialized Services EBITA", "chk_oi": "檢查：分部 EBITA＋控股 − 合併 EBITA"}
PR = {}
BASE0 = 70
CORE25 = f"({QH('seg_am','FY2025')}+{QH('seg_em','FY2025')})"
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
            P[R("rev")] = f"={QH('rev', y)}"; P[R("core")] = f"={QH('seg_am', y)}+{QH('seg_em', y)}"; P[R("spec")] = f"={QH('seg_sp', y)}"
            P[R("ebita")] = f"={QH('ebita', y)}"; P[R("sbc")] = f"={QH('sbc', y)}"; P[R("amort")] = f"={QH('amort', y)}"
            P[R("nrec")] = f"={QH('imp', y)}+Q!{'BCD'[HIST.index(y)]}{QR['oth_nr']}"; P[R("ebit")] = f"={QH('ebit', y)}"
            P[R("da")] = f"={QH('da', y)}"; P[R("capex")] = f"={QH('capex', y)}"
            P[R("oth")] = f"={QH('fin', y)}"; P[R("ebt")] = f"={QH('ebt', y)}"; P[R("taxx")] = f"={QH('tax', y)}"
            P[R("ni")] = f"={QH('ni', y)}"; P[R("nci")] = 0; P[R("ni_own")] = f"={QH('ni', y)}"
            P[R("eps")] = f"={QH('eps', y)}"; P[R("shs")] = f"={R('ni_own')}/{R('eps')}"
            if y != "FY2023":
                P[R("oi_am")] = f"={QH('oi_am', y)}"; P[R("oi_em")] = f"={QH('oi_em', y)}"; P[R("oi_sp")] = f"={QH('oi_sp', y)}"; P[R("hold")] = f"={QH('oi_hd', y)}"
                P[R("ebita_c")] = f"={R('oi_am')}+{R('oi_em')}"; P[R("ebita_s")] = f"={R('oi_sp')}"
                P[R("chk_oi")] = f"={R('oi_am')}+{R('oi_em')}+{R('oi_sp')}+{R('hold')}-{R('ebita')}"
            else:
                for k in ("oi_am", "oi_em", "oi_sp", "hold", "ebita_c", "ebita_s"): P[R(k)] = "未找到"
                P[R("chk_oi")] = 0
            continue
        Sg = lambda k: f"Seg!{c}{sr[k]}"
        P[R("rev")] = f"={Sg('rev')}"; P[R("core")] = f"={Sg('core')}"; P[R("spec")] = f"={Sg('seg_sp')}"
        P[R("c0")] = f"=(1-({QH('oi_am','FY2025')}+{QH('oi_em','FY2025')})/{CORE25})+{I('c0_dr')}*{Sg('t')}"
        effy = f"{I('eff_sv')}*{I('eff_ph26')}" if y == "FY2026" else I('eff_sv')
        P[R("cost_c")] = f"={R('c0')}*({Sg('r0')}*(1-{I('cs')}*{Sg('a')})+{Sg('incr')})+{I('k_ai')}*{Sg('r0')}*{Sg('a')}*{Sg('rr')}-{I('eff_on')}*{effy}"
        P[R("inf")] = f"={Sg('inf')}"
        P[R("ebita_c")] = f"={R('core')}-{R('cost_c')}-{R('inf')}"
        P[R("c0s")] = f"=1-{QH('oi_sp','FY2025')}/{QH('seg_sp','FY2025')}"
        P[R("cost_s")] = f"={R('c0s')}*{Sg('rs0')}*(1-{I('cs')}*{Sg('as')})+{I('k_ai')}*{Sg('rs0')}*{Sg('as')}*{Sg('rr')}"
        P[R("ebita_s")] = f"={R('spec')}-{R('cost_s')}"
        P[R("hold")] = f"={I('hold')}"
        P[R("ebita")] = f"={R('ebita_c')}+{R('ebita_s')}+{R('hold')}"
        P[R("sbc")] = f"={R('rev')}*{I('sbc_pct')}"
        P[R("amort")] = f"={I('am26')}" if y == "FY2026" else f"={Pv('amort')}*(1-{I('am_dec')})"
        P[R("nrec")] = f"={I('nr26')}" if y == "FY2026" else f"={I('nr_run')}"
        P[R("ebit")] = f"={R('ebita')}-{R('sbc')}-{R('amort')}-{R('nrec')}"
        P[R("da")] = f"={R('rev')}*{I('da_pct')}"; P[R("capex")] = f"={R('rev')}*{I('capex_pct')}"
        P[R("nopat")] = f"={R('ebit')}-MAX(0,{R('ebit')})*{I('tax')}"
        P[R("dwc")] = f"={I('wc_k')}*({R('rev')}-{Pv('rev')})"
        P[R("acq")] = f"={I('acq_run')}"
        P[R("fcff")] = f"={R('nopat')}+{R('da')}+{R('amort')}-{R('capex')}-{R('dwc')}-{R('acq')}"
        P[R("oth")] = f"={I('oth_net')}"
        P[R("ebt")] = f"={R('ebit')}+{R('oth')}"; P[R("taxx")] = f"=MAX(0,{R('ebt')})*{I('tax')}"; P[R("ni")] = f"={R('ebt')}-{R('taxx')}"
        P[R("nci")] = 0; P[R("ni_own")] = f"={R('ni')}-{R('nci')}"
        P[R("shs")] = f"={I('sh26')}" if y == "FY2026" else f"={Pv('shs')}*(1-{I('bb')})"
        P[R("eps")] = f"={R('ni_own')}/{R('shs')}"
        P[R("gate")] = f"={R('fcff')}+{R('oth')}*(1-{I('tax')})-{I('dps')}*{R('shs')}"
        P[R("kshift")] = f"=({R('ebita_c')}-(Seg!{c}{sr['seg_am']}*{QH('oi_am','FY2025')}/{QH('seg_am','FY2025')}+Seg!{c}{sr['seg_em']}*{QH('oi_em','FY2025')}/{QH('seg_em','FY2025')}))/{R('core')}"
        for sg in ("am", "em"):
            P[R(f"oi_{sg}")] = f"=Seg!{c}{sr['seg_'+sg]}*({QH('oi_'+sg,'FY2025')}/{QH('seg_'+sg,'FY2025')}+{R('kshift')})"
        P[R("oi_sp")] = f"={R('ebita_s')}"
        P[R("chk_oi")] = f"={R('oi_am')}+{R('oi_em')}+{R('oi_sp')}+{R('hold')}-{R('ebita')}"
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本（未揭露）", "毛利（未揭露）", "毛利率（未揭露）", "營運成本合計（營收 − 經常性 EBITA；Derived）", "經常性 EBITA", "經常性 EBITA 率", "股票薪酬", "收購無形資產攤銷", "非經常費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（稀釋，歐元）", "淨利年增率"]
P.cell(4, 1, "標準損益表（IFRS；EUR M，EPS 為歐元；情境 B）：FY2023A–FY2025A 實績、FY2026E–FY2032E 預測；稅後淨利＝歸屬母公司；其他收入＝財務收支淨額").font = BOLD
for y, c in YC.items():
    P[f"{c}5"] = y + ("A" if y in HIST else "E"); P[f"{c}5"].font = BOLD
P.cell(5, 1, "項目")
STR = {n: 6 + i for i, n in enumerate(STD)}
for n, rw in STR.items(): P.cell(rw, 1, n)
for y, c in YC.items():
    p = chr(ord(c) - 1)
    ref = lambda k: f"{c}{b[k]}"
    P[f"{c}{STR['營收']}"] = f"={ref('rev')}"
    P[f"{c}{STR['營收年增率']}"] = f"={c}{STR['營收']}/{p}{STR['營收']}-1" if y != "FY2023" else "未找到"
    for _n in ("營業成本（未揭露）", "毛利（未揭露）", "毛利率（未揭露）"): P[f"{c}{STR[_n]}"] = "未揭露"
    P[f"{c}{STR['營運成本合計（營收 − 經常性 EBITA；Derived）']}"] = f"={c}{STR['營收']}-{c}{STR['經常性 EBITA']}"
    P[f"{c}{STR['經常性 EBITA']}"] = f"={ref('ebita')}"; P[f"{c}{STR['經常性 EBITA 率']}"] = f"={c}{STR['經常性 EBITA']}/{c}{STR['營收']}"
    P[f"{c}{STR['股票薪酬']}"] = f"={ref('sbc')}"; P[f"{c}{STR['收購無形資產攤銷']}"] = f"={ref('amort')}"; P[f"{c}{STR['非經常費用']}"] = f"={ref('nrec')}"
    P[f"{c}{STR['營業利益']}"] = f"={ref('ebit')}"
    P[f"{c}{STR['營業利益率']}"] = f"={c}{STR['營業利益']}/{c}{STR['營收']}"
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"; P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"; P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni_own')}"; P[f"{c}{STR['淨利率']}"] = f"={c}{STR['稅後淨利']}/{c}{STR['營收']}"
    P[f"{c}{STR['EPS（稀釋，歐元）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f"={c}{STR['稅後淨利']}/{p}{STR['稅後淨利']}-1" if y != "FY2023" else "未找到"
P.cell(STR["淨利年增率"] + 1, 1, "FY2023A–FY2025A 非經常費用＝減損＋其他非經常（Q 頁推得）；FY2023 年增率需 FY2022 同口徑資料，本模型未列（未找到）。FY2023 營收為 Majorel 併入前兩個月的報表值，年增率 FY2024 含併購。TP 依費用性質列報（人事、外部費用、折舊等），不揭露營業成本與毛利；營運成本合計＝營收 − 經常性 EBITA（Derived）。")
SEGP = {"Core Services：Americas": ("seg_am", "rev"), "Core Services：Europe, MEA & Asia-Pacific": ("seg_em", "rev"), "Specialized Services": ("seg_sp", "rev"), "營收合計（三分部）": (None, "rev"),
        "Core Americas EBITA": ("oi_am", "oi"), "Core EMEA-APAC EBITA": ("oi_em", "oi"), "Specialized Services EBITA": ("oi_sp", "oi"), "控股 EBITA": ("hold", "oi"), "EBITA 合計（三分部＋控股）": (None, "oi")}
SROW0 = 28
P.cell(SROW0 - 1, 1, "分部營收與經常性 EBITA（情境 B；官方報告分部）").font = BOLD
SPR = {}
for i, (lab, (k, kind)) in enumerate(SEGP.items()):
    rw = SROW0 + i; SPR[lab] = rw; P.cell(rw, 1, lab)
    for y, c in YC.items():
        if k and kind == "rev": P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
        elif k:
            P[f"{c}{rw}"] = f"={c}{b[k]}" if y != "FY2023" else "未找到"
        elif kind == "rev": P[f"{c}{rw}"] = f"=SUM({c}{rw-3}:{c}{rw-1})"
        else: P[f"{c}{rw}"] = f"=SUM({c}{rw-4}:{c}{rw-1})" if y != "FY2023" else "未找到"
CK = SROW0 + len(SEGP) + 1
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
CHKL = ["檢查：分部營收合計 − 合併營收", "檢查：分部 EBITA 合計 − 合併 EBITA", "檢查：分部營收合計 − 公司揭露合併營收（歷史年度）", "檢查：EBITA − 股票薪酬 − 攤銷 − 非經常 − 營業利益（歷史年度）", "檢查：三情境分部營收合計 − 合併營收"]
for i, l in enumerate(CHKL): P.cell(CK + i, 1, l)
for y, c in YC.items():
    P[f"{c}{CK}"] = f"={c}{SPR['營收合計（三分部）']}-{c}{STR['營收']}"
    P[f"{c}{CK+1}"] = f"={c}{SPR['EBITA 合計（三分部＋控股）']}-{c}{b['ebita']}" if y != "FY2023" else 0
    P[f"{c}{CK+2}"] = f"={c}{SPR['營收合計（三分部）']}-{QH('rev', y)}" if y in HIST else 0
    P[f"{c}{CK+3}"] = f"={c}{STR['經常性 EBITA']}-{c}{STR['股票薪酬']}-{c}{STR['收購無形資產攤銷']}-{c}{STR['非經常費用']}-{c}{STR['營業利益']}" if y in HIST else 0
    P[f"{c}{CK+4}"] = "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk1']})" for s in "ABC") + ")"
CHK_ROWS = (CK, CK + 4)

# ---------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = ("DCF（FCFF 標準規格）：FY2026E～FY2032E；永續價值＝NOPAT(FY2033)×(1−g÷RONIC)÷(WACC−g)；期中折現。現金流自資產負債表日（2026-06-30）起算："
            "FY2026 只計全年 FCFF 減上半年已實現（In 頁 h1_*），折現到股價基準日；三情境各算一次。")
Dp["A2"] = "WACC 由 Val 頁推出（讀 In 頁基準欄）。年度起訖日：FY(y)＝y-01-01～y-12-31。租賃：使用權資產折舊在 EBITA 內扣除、租賃負債全額列債務。"
DR = {}
KEYS = ["start", "end", "fcff", "ytd", "frac", "t", "df", "pv"]
KLAB = ["年度起日", "年度迄日", "FCFF（全年）", "資產負債表日前已實現 FCFF（同口徑：營業現金流−資本支出−租賃付款−利息×稅率−併購；只在資產負債表日落在該年度內時）",
        "計入比例（資產負債表日之後；只用於折現時點與跨年判斷）", "折現時點（年；自股價基準日到期中）", "折現因子", "現值"]
for si, s in enumerate("ABC"):
    r0 = 4 + si * 11
    DR[s] = {k: r0 + 1 + i for i, k in enumerate(KEYS)}
    Dp.cell(r0, 1, f"情境 {s}").font = BOLD
    for y in FCST:
        Dp[f"{YC[y]}{r0}"] = y + "E"
    for k, lab in zip(KEYS, KLAB): Dp.cell(DR[s][k], 1, f"情境 {s}｜{lab}")
    for y in FCST:
        c = YC[y]; yy = int(y[2:])
        Dp[f"{c}{DR[s]['start']}"] = f"=DATE({yy},1,1)"; Dp[f"{c}{DR[s]['end']}"] = f"=DATE({yy},12,31)"
        for k in ("start", "end"): Dp[f"{c}{DR[s][k]}"].number_format = "yyyy-mm-dd"
        Dp[f"{c}{DR[s]['fcff']}"] = f"=PL!{c}{PR[s]['fcff']}"
        st, en = f"{c}{DR[s]['start']}", f"{c}{DR[s]['end']}"
        Dp[f"{c}{DR[s]['frac']}"] = f"=MAX(0,MIN(1,({en}-MAX({st}-1,{I('bs_date')}))/({en}-{st}+1)))"
        Dp[f"{c}{DR[s]['t']}"] = f"=MAX(0,((MAX({st},{I('bs_date')}+1)+{en})/2-{I('px_date')})/365)"
        Dp[f"{c}{DR[s]['ytd']}"] = f"=IF(AND({I('bs_date')}>={st},{I('bs_date')}<{en}),{I('h1_ocf')}-{I('h1_capex')}-{I('h1_lease')}-{I('h1_int')}*{I('tax')}-{I('h1_acq')},0)"
        fr = f"{c}{DR[s]['frac']}"
        Dp[f"{c}{DR[s]['pv']}"] = f"=IF(AND({fr}>0,{fr}<1),{c}{DR[s]['fcff']}-{c}{DR[s]['ytd']},{c}{DR[s]['fcff']}*{fr})*{c}{DR[s]['df']}"
    Dp.cell(DR[s]["pv"] + 1, 1, f"情境 {s}｜永續價值折現時點（年；FY2032 年底）"); Dp[f"{LC}{DR[s]['pv']+1}"] = f"=({LC}{DR[s]['end']}-{I('px_date')})/365"
    Dp.cell(DR[s]["pv"] + 2, 1, f"情境 {s}｜檢查：FCFF 各列加總（NOPAT＋折舊攤銷＋收購無形攤銷−資本支出−營運資金增加−併購）−FCFF（應為 0）")
    for y in FCST:
        c = YC[y]
        Dp[f"{c}{DR[s]['pv']+2}"] = f"={c}{DR[s]['fcff']}-(PL!{c}{PR[s]['nopat']}+PL!{c}{PR[s]['da']}+PL!{c}{PR[s]['amort']}-PL!{c}{PR[s]['capex']}-PL!{c}{PR[s]['dwc']}-PL!{c}{PR[s]['acq']})"
GATE = 4 + 3 * 11 + 1
Dp.cell(GATE, 1, "收支關卡：自由現金流扣股利（FY2027–FY2031 五年合計；EUR M；欄 B／C／D＝情境 A／B／C）")
for col, s in zip("BCD", "ABC"):
    Dp[f"{col}{GATE}"] = f"=SUM(PL!G{PR[s]['gate']}:K{PR[s]['gate']})"
Dp.cell(GATE + 1, 1, "檢查：收支關卡 B − 逐年加總（應為 0）"); Dp[f"B{GATE+1}"] = f"=C{GATE}-(" + "+".join(f"PL!{cc}{PR['B']['gate']}" for cc in "GHIJK") + ")"
TVC = GATE + 3
Dp.cell(TVC, 1, "終值自洽檢查（DCF 規格 v1.1 第 4 節；只標示，不擋建置）").font = BOLD
Dp.cell(TVC + 1, 1, "終端年 EBIT 最小值（三情境；ext_on＝1 時為 FY2037、否則 FY2032；EUR M）"); Dp[f"B{TVC+1}"] = f"=IF({I('ext_on')}=1,B{TVC+6},MIN(" + ",".join(f"PL!{LC}{PR[s]['ebit']}" for s in "ABC") + "))"
Dp.cell(TVC + 2, 1, "三情境企業價值排序與情境好壞一致（A ≥ B ≥ C；1＝一致）")
Dp.cell(TVC + 3, 1, "終值假設是否自洽")
Dp.cell(TVC + 4, 1, "明確期最後一年（FY2032）FCFF ÷ NOPAT（情境 B；只列出；延伸期終點年見下一列）")
Dp[f"B{TVC+4}"] = f"=PL!{LC}{PR['B']['fcff']}/PL!{LC}{PR['B']['nopat']}"

EXK = ["yr", "a", "f", "as_", "fs", "core", "spec", "rev", "g", "ebita", "sbc", "amort", "nrec", "ebit", "nopat", "da", "capr", "capex", "dwc", "fcff", "t", "df", "pv", "sbcpv"]
EXL = {"yr": "年度", "a": "Core 自動化工時占比（延伸；上限 a_max；ext_tomax＝1 時 FY2037 走到 a_max）", "f": "Core 營收因子 1 − a×(1−r32) ＋ n32", "as_": "Specialized 侵蝕占比（延伸）", "fs": "Specialized 營收因子 1 − as×(1−r32)",
       "core": "Core Services 營收", "spec": "Specialized Services 營收", "rev": "營收", "g": "營收年增", "ebita": "經常性 EBITA（EBITA 率持平於 FY2032）", "sbc": "股票薪酬", "amort": "收購無形資產攤銷",
       "nrec": "非經常費用", "ebit": "營業利益（EBIT）", "nopat": "NOPAT", "da": "折舊與攤銷", "capr": "資本支出占營收（由 FY2032 比率走到終值隱含再投資）", "capex": "資本支出", "dwc": "營運資金增加",
       "fcff": "FCFF", "t": "折現時點（年）", "df": "折現因子", "pv": "現值", "sbcpv": "股票薪酬加回對照：稅後加回額現值"}
EXT0 = TVC + 7
EXR = {s: {k: EXT0 + 2 + si * (len(EXK) + 4) + i for i, k in enumerate(EXK)} for si, s in enumerate("ABC")}
EXC = "CDEFG"
RCR_REV, RCR_OM = 4, 5   # Recon 列號（h1=3、g26=4〔營收年增〕、om26=5〔EBITA 率〕；建置後斷言）
# ---------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "valr", "gate", "rec", "tp_ref", "sp1", "wh", "beta_b", "de_now", "beta_l", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "ndebt", "nleas", "nciv", "netcash", "sh", "dps", "sp3", "sumh", "pvx", "pvext", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "ttm_rev", "mult", "ev_c", "comp12", "ref1", "ref2", "ref3",
         "sp8", "g3h", "g3_dcf", "g3_ev", "g3_rate", "g3_rev", "g3_om", "g3_flag", "sp7", "gaph", "gap", "gap_t", "gap_m", "gap_sbc", "gap_lev", "ownh", "own_ev", "own_mult", "own_ratio", "rerate", "sp5", "scenh", "wa", "wb", "wc", "chk_w",
         "sp6", "stale_rf",
         "sp10", "psh", "ps1", "ps2", "ps3", "ps4", "ps_med", "ps_n", "evs_med", "own_evs", "ps_note",
         "sp9", "sbch", "sbc_pv", "sbc_tv", "sbc_ev", "sbc_vps", "sbc_dcf12", "sbc_cmp", "sbc_w", "sbc_note",
         "sp11", "evh", "ev_comp", "ev_tp", "ev_rec"]
for i, k in enumerate(vrows): VR[k] = 1 + i
V.cell(VR["intro"], 1, "估值：DCF（FCFF）與 Comparable（P/S 主腿：同業中位 P/S × rel_mult × 目標時點 TTM 營收 ÷ 基本流通股數）加權；目標價為 12 個月後（股價基準日＋12 個月），歐元。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "P/S 主腿與歷史相對倍數（PS）同口徑；本公司只出半年報，PSG 讀數取不到，rel_mult 只用 PS 讀數（5 年內 10 個半年點）。同業 4 家（CNXC、Genpact、EXL、TTEC），少於 8 家不做迴歸。對照列：相對倍數＝1.00 與本公司現行相對值。")
V.cell(VR["cap"], 1, "結論（情境加權）").font = BOLD


def vrow(k, label, b=None, c=None, d=None, e=None):
    r_ = VR[k]; V.cell(r_, 1, label)
    for col, v in zip("BCDE", (b, c, d, e)):
        if v is not None: V[f"{col}{r_}"] = v


wr = lambda s: I("tp_w" + s)
vrow("px", "現價（EUR）", f"={I('px')}")
vrow("px_date", "股價基準日", f"={I('px_date')}"); V[f"B{VR['px_date']}"].number_format = "yyyy-mm-dd"
vrow("tp_date", "目標時點（股價基準日＋12 個月）", f"=EDATE({I('px_date')},12)"); V[f"B{VR['tp_date']}"].number_format = "yyyy-mm-dd"
vrow("dcf_tp", "DCF 目標價（情境加權；EUR）", f"={wr('A')}*C{VR['dcf12']}+{wr('B')}*D{VR['dcf12']}+{wr('C')}*E{VR['dcf12']}")
vrow("comp_tp", "Comparable 目標價（P/S 主腿；情境加權；EUR）", f"={wr('A')}*C{VR['comp12']}+{wr('B')}*D{VR['comp12']}+{wr('C')}*E{VR['comp12']}")
vrow("tp", "加權目標價（DCF 與 Comparable 加權；EUR）", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
vrow("up", "上檔空間（相對現價）", f"=B{VR['tp']}/B{VR['px']}-1")
tier = lambda u: f'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'
vrow("valr", "估值評等（DCF 與 Comparable 加權，只看上檔空間）", "=" + tier(f"B{VR['up']}"))
vrow("gate", "入不敷出判定用：基準情境 FY2027–FY2031 收支合計（EUR M）", f"=DCF!C{GATE}")
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate"]}<0,OR(B{VR["valr"]}="買進",B{VR["valr"]}="強力買進")),"收支不足",B{VR["valr"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
V.cell(VR["wh"], 1, "折現率（DCF）").font = BOLD
vrow("beta_b", "β（Blume 調整＝0.67×原始＋0.33）", f"=0.67*{I('beta_raw')}+0.33")
vrow("de_now", "現行 D/E（債務 ÷ 股權市值；市值權重）", f"=B{VR['dmkt']}/B{VR['emkt']}")
vrow("beta_l", "β（依現行 D/E 重新加槓桿；Hamada：Blume β ×(1＋(1−稅率)×現行 D/E)÷(1＋(1−稅率)×回歸期 D/E)；beta_relev＝0 時＝Blume β）", f"=B{VR['beta_b']}*IF({I('beta_relev')}=1,(1+(1-{I('tax')})*B{VR['de_now']})/(1+(1-{I('tax')})*{I('de_hist')}),1)")
vrow("ke", "股權成本 ke（rf＋β×ERP；β 為上列重新加槓桿後的值）", f"={I('rf')}+B{VR['beta_l']}*{I('erp')}")
vrow("kd", "稅前債務成本（rf＋利差）", f"={I('rf')}+{I('kd_sp')}")
vrow("kdat", "稅後債務成本", f"=B{VR['kd']}*(1-{I('tax')})")
vrow("emkt", "股權市值（EUR M；評價股數 × 現價）", f"={I('px')}*B{VR['sh']}")
vrow("dmkt", "債務（EUR M；金融負債＋租賃負債）", f"={I('debt')}+{I('lease')}")
vrow("ewt", "股權權重", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})")
vrow("wacc", "WACC（含敏感度平移 wacc_adj，基準 0）", f"=B{VR['ewt']}*B{VR['ke']}+(1-B{VR['ewt']})*B{VR['kdat']}+{I('wacc_adj')}")
vrow("ronic", "RONIC（＝WACC＋利差）", f"=B{VR['wacc']}+{I('ronic_sp')}")
vrow("g", "永續成長率", f"={I('g_tv')}")
V.cell(VR["ndh"], 1, "淨現金（2026-06-30 資產負債表；EUR M；金融負債為帳面值、租賃負債全額）").font = BOLD
vrow("cashx", "現金及約當現金", f"={I('cash')}")
vrow("ndebt", "金融負債本金＋退職後福利負債 − 衍生工具資產 − AI 少數股權投資", f"={I('debt')}+{I('debt_c')}+{I('pens')}-{I('deriv')}-{I('ai_inv')}")
vrow("nleas", "租賃負債（IFRS 16）", f"={I('lease')}")
vrow("nciv", "非控制權益（自股權價值扣除）", f"={I('nci')}")
vrow("netcash", "淨現金減非控制權益（負值＝淨債務）", f"=B{VR['cashx']}-B{VR['ndebt']}-B{VR['nleas']}-B{VR['nciv']}")
vrow("sh", "評價股數（M；2026-11-30 流通股＋稀釋績效股）", f"={I('sh_v')}")
vrow("dps", "期間股利（EUR/股；持有期間）", f"={I('dps')}")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
FCS = [YC[y] for y in FCST]
for si, s in enumerate("ABC"):
    col = "CDE"[si]; pvr = DR[s]["pv"]
    V[f"{col}{VR['pvx']}"] = f"=SUM(DCF!{FC}{pvr}:{LC}{pvr})"
    e = EXR[s]
    tv32 = f"IF({I('tv_alt')}=1,MAX(0,PL!{LC}{PR[s]['fcff']})*(1+$B${VR['g']})/($B${VR['wacc']}-$B${VR['g']}),MAX(0,PL!{LC}{PR[s]['nopat']})*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']}))/(1+$B${VR['wacc']})^DCF!{LC}{pvr+1}"
    tv37 = f"IF({I('tv_alt')}=1,MAX(0,DCF!G{e['fcff']})*(1+$B${VR['g']})/($B${VR['wacc']}-$B${VR['g']}),MAX(0,DCF!G{e['nopat']})*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']}))/(1+$B${VR['wacc']})^((DATE(2037,12,31)-{I('px_date')})/365)"
    V[f"{col}{VR['pvext']}"] = f"={I('ext_on')}*SUM(DCF!C{e['pv']}:G{e['pv']})"
    V[f"{col}{VR['tvpv']}"] = f"=IF({I('ext_on')}=1,{tv37},{tv32})"
    V[f"{col}{VR['ev']}"] = f"={col}{VR['pvx']}+{col}{VR['pvext']}+{col}{VR['tvpv']}"
    V[f"{col}{VR['eq']}"] = f"=MAX(0,{col}{VR['ev']}+$B${VR['netcash']})"
    V[f"{col}{VR['vps0']}"] = f"={col}{VR['eq']}/$B${VR['sh']}"
    V[f"{col}{VR['dcf12']}"] = f"=MAX(0,{col}{VR['vps0']}*(1+$B${VR['ke']})-$B${VR['dps']})"
    V[f"{col}{VR['tvsh']}"] = f"={col}{VR['tvpv']}/{col}{VR['ev']}"
    # Comparable：目標日 TTM（窗口＝[股價基準日, 目標日]）：FY2027 占 w、FY2026 占 1−w
    w = f"MIN(1,MAX(0,($B${VR['tp_date']}-DCF!${FC}${DR[s]['end']})/365))"
    V[f"{col}{VR['ttm_rev']}"] = f"={w}*PL!G{PR[s]['rev']}+(1-{w})*PL!{FC}{PR[s]['rev']}"
    V[f"{col}{VR['mult']}"] = f"=$B${VR['ps_med']}*{I('cm_adj')}"
    V[f"{col}{VR['ev_c']}"] = f"={col}{VR['ttm_rev']}*{col}{VR['mult']}"
    V[f"{col}{VR['comp12']}"] = f"=IF({I('cmp_ev')}=1,{col}{VR['ref3']},{col}{VR['ev_c']}/{I('sh_ps')})"
    V[f"{col}{VR['ref1']}"] = f"=({col}{VR['ttm_rev']}*$B${VR['ps_med']}*{I('rel_one')})/{I('sh_ps')}"
    V[f"{col}{VR['ref2']}"] = f"=({col}{VR['ttm_rev']}*$B${VR['ps_med']}*$B${VR['own_ratio']})/{I('sh_ps')}"
    V[f"{col}{VR['ref3']}"] = f"=({col}{VR['ttm_rev']}*$B${VR['evs_med']}*{I('cm_adj')}+$B${VR['netcash']})/{I('sh_ps')}"
    V[f"{col}{VR['wb']}"] = f"={I('w_dcf')}*{col}{VR['dcf12']}+(1-{I('w_dcf')})*{col}{VR['comp12']}"
    V[f"{col}{VR['wc']}"] = f"={col}{VR['wb']}/$B${VR['px']}-1"
vrow("pvx", "明確期 FCFF 現值（EUR M）"); vrow("pvext", "延伸期 FCFF 現值（FY2033–FY2037；EUR M；ext_on＝0 時為 0）"); vrow("tvpv", "永續價值現值（EUR M；ext_on＝1 時接 FY2037 年底）"); vrow("ev", "企業價值 EV（EUR M）"); vrow("eq", "股權價值（EV〔下限 0〕＋淨現金減非控制權益；EUR M）")
vrow("vps0", "每股價值（評價日；EUR）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；EUR）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（P/S 主腿：同業中位 P/S × rel_mult × 目標日 TTM 營收 ÷ 基本流通股數；股權口徑，不加淨現金、不再扣非控制權益）").font = BOLD
vrow("ttm_rev", "目標日 TTM 營收（EUR M；FY2026 與 FY2027 依目標日窗口加權）"); vrow("mult", "套用 P/S（同業中位 P/S × rel_mult〔cm_adj，PS 讀數〕）")
vrow("ev_c", "Comparable 股權價值（P/S × 目標日 TTM 營收；市值口徑；EUR M）"); vrow("comp12", "Comparable 情境目標價（P/S 主腿；EUR；股權價值÷基本流通股數）")
vrow("ref1", "對照（不進加權）：P/S 主腿，相對倍數＝1.00（EUR）"); vrow("ref2", "對照（不進加權）：P/S 主腿，相對倍數＝本公司現行相對值（EUR）")
vrow("ref3", "對照（不進加權）：EV/S 讀數＝同業中位 EV/S × rel_mult × 目標日 TTM 營收 ＋ 淨現金（處理槓桿差異；EUR）")
V.cell(VR["gaph"], 1, "DCF 與 Comparable 落差分解（情境 B；每股 EUR；公式組成）").font = BOLD
vrow("gap", "落差：DCF 情境 B 目標價 − Comparable 情境 B 目標價", f"=D{VR['dcf12']}-D{VR['comp12']}")
vrow("gap_t", "其中時點：DCF 自評價日滾到 12 個月後（每股價值×ke−股利）", f"=D{VR['dcf12']}-D{VR['vps0']}")
vrow("gap_m", "其中倍數：評價日 DCF 每股價值 − Comparable 目標價（DCF 隱含的 P/S 對同業 P/S × rel_mult）", f"=D{VR['vps0']}-D{VR['comp12']}")
vrow("gap_sbc", "其中股票薪酬：兩法皆以已扣股票薪酬的營業利益為基礎（P/S 主腿不涉股票薪酬）", 0)
vrow("gap_lev", "其中槓桿：DCF 扣淨債務（含租賃）、P/S 主腿為股權口徑不扣（已含在倍數項）", 0)
V.cell(VR["ownh"], 1, "本公司現行倍數 ÷ 同業中位數與隱含重估（原則第 47 條）").font = BOLD
vrow("own_ev", "TP 現行企業價值（現價 × 評價股數 ＋ 金融負債 ＋ 租賃負債 ＋ 非控制權益 − 現金；EUR M）", f"=B{VR['emkt']}+B{VR['dmkt']}+B{VR['nciv']}-B{VR['cashx']}")
vrow("own_mult", "TP 現行 P/S（現價市值 ÷ 最新 TTM 營收；TTM 營收 10,001 百萬歐元，同業現價檔）", f"={I('px')}*{I('sh_ps')}/10001")
vrow("own_ratio", "現行 P/S ÷ 同業中位數（本公司現行相對值）", f"=B{VR['own_mult']}/B{VR['ps_med']}")
vrow("rerate", "若相對倍數由現行值回到 rel_mult 基準的隱含股價變動", f"={I('cm_adj')}/B{VR['own_ratio']}-1")
V[f"B{VR['own_mult']}"].font = BLUE
V.cell(VR["g3h"], 1, "合理性關卡（工作單 G3 第 3 條；發布前必查）").font = BOLD
vrow("g3_dcf", "DCF 目標價 ÷ 現價（小於 0.25 或大於 4 觸發）", f"=B{VR['dcf_tp']}/B{VR['px']}")
vrow("g3_ev", "三情境企業價值最小值（EUR M；負值觸發）", f"=MIN(C{VR['ev']}:E{VR['ev']})")
vrow("g3_rate", "估值評等為強力買進或強力放空（1＝觸發）", f'=IF(OR(B{VR["valr"]}="強力買進",B{VR["valr"]}="強力放空"),1,0)')
vrow("g3_rev", "FY2026 營收年增（情境 B）對公司 LFL 指引中點差距（百分點；超過 10 點觸發；FY2027 尚無指引）", f"=ABS(Recon!B{RCR_REV}-AVERAGE(Recon!C{RCR_REV}:D{RCR_REV}))")
vrow("g3_om", "FY2026 經常性 EBITA 率對指引約 14.6% 差距（相對值，超過 10% 觸發）", f"=ABS(Recon!B{RCR_OM}/AVERAGE(Recon!C{RCR_OM}:D{RCR_OM})-1)")
vrow("g3_flag", "合理性關卡是否觸發（1＝觸發）", f"=IF(OR(B{VR['g3_dcf']}<0.25,B{VR['g3_dcf']}>4,B{VR['g3_ev']}<0,B{VR['g3_rate']}=1,B{VR['g3_rev']}>0.1,B{VR['g3_om']}>0.1),1,0)")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
vrow("wa", "情境權重 A／B／C", None, f"={wr('A')}", f"={wr('B')}", f"={wr('C')}")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；EUR）"); vrow("wc", "各情境上檔空間")
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ABS({wr('A')}*C{VR['wb']}+{wr('B')}*D{VR['wb']}+{wr('C')}*E{VR['wb']}-B{VR['tp']})")
V.cell(VR["stale_rf"], 1, "rf 基準日與現價日相差（交易日；超過 2 個交易日標逾期）")
V[f"B{VR['stale_rf']}"] = f"=NETWORKDAYS(MIN({I('rf_date')},{I('px_date')}),MAX({I('rf_date')},{I('px_date')}))-1"
V[f"C{VR['stale_rf']}"] = f'=IF(B{VR["stale_rf"]}>2,"逾期","未逾期")'
V.cell(VR["psh"], 1, "同業 P/S（G14：software_ai/data/relmult_hist/out/%s；價格日 %s；美元計價同業的 P/S 與幣別無關）" % (PPF, PP["as_of"])).font = BOLD
_STALE = {x.split("(")[0]: x.split("(")[1].rstrip(")") for x in PPC["stale"]}
_NAMES = {"CNXC": "Concentrix（CNXC）", "G": "Genpact（G）", "EXLS": "EXL Service（EXLS）", "TTEC": "TTEC Holdings（TTEC）"}
for i, tk in enumerate(PPC["peers"]):
    rw = VR[f"ps{i+1}"]
    _d = datetime.date.fromisoformat(_STALE.get(tk, PP["as_of"]))
    V.cell(rw, 1, _NAMES[tk]); V.cell(rw, 2, PPC["peers"][tk]).font = BLUE; V.cell(rw, 3, _d).number_format = "yyyy-mm-dd"; V.cell(rw, 4, "%s（價格＝%s 收盤；股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv；US GAAP；Derived）" % (PPF, PXF, PX.DATE))
    V.cell(rw, 5, f'=IF(NETWORKDAYS(MIN(C{rw},{I("px_date")}),MAX(C{rw},{I("px_date")}))-1>2,"逾期","")')
    V.cell(rw, 6, PF[tk]).font = BLUE
    V.cell(rw, 7, f"={I('nd_' + tk.lower())}")
    V.cell(rw, 8, f"=B{rw}+G{rw}/F{rw}")
vrow("ps_med", "同業中位數 P/S（現價日同業 P/S；Sens 對照案可切換為資料庫最近一季中位）", f"=IF({I('ps_use_db')}=1,{I('ps_med_db')},MEDIAN(B{VR['ps1']}:B{VR['ps4']}))")
vrow("ps_n", "家數", f"=COUNT(B{VR['ps1']}:B{VR['ps4']})")
V.cell(VR["ps1"] - 1, 6, "TTM 營收（USD M）").font = BOLD; V.cell(VR["ps1"] - 1, 7, "淨債務（USD M）").font = BOLD; V.cell(VR["ps1"] - 1, 8, "EV/S").font = BOLD
vrow("evs_med", "同業中位數 EV/S（對照；P/S＋淨債務÷TTM 營收；不進加權）", f"=MEDIAN(H{VR['ps1']}:H{VR['ps4']})")
vrow("own_evs", "TP 現行 EV/S（現行企業價值 ÷ 最新 TTM 營收 %s，%s；右欄＝÷ 同業中位 EV/S；對照）" % (format(PF["TEP"], ",.0f"), PFF), f"=B{VR['own_ev']}/{PF['TEP']}", f"=B{VR['own_evs']}/B{VR['evs_med']}")
V.cell(VR["ps_note"], 1, "G14：同業 P/S 取 %s 現價日（市值÷最新 TTM 營收；逾期家數 %d／%d）；資料庫最近一季中位（%.2f，%s，%d 家）列為 Sens 對照案。TP 自身 P/S %.4f（%s）。rel_mult 取 geo_base（方法 %s，只有 PS 讀數，Derived）。" % (PP["as_of"], PPC["n_stale"], PPC["n_listed"], PPC["db_last_quarter"]["median"], PPC["db_last_quarter"]["q"], PPC["db_last_quarter"]["n_peers"], PP["companies"][SLUG]["own_ps"], PPF, RM_METHOD))

V.cell(VR["sbch"], 1, "股票薪酬加回 DCF 對照讀數（G5 第 3 條；只作對照，不進加權目標價；FCFF 與永續價值的營業利潤基礎各加回股票薪酬＝營收 × 股票薪酬占營收）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sbch']}"] = lab
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]; pvr = DR[s_]["pv"]
    terms_ = "+".join(f"PL!{YC[y]}{PR[s_]['rev']}*DCF!{YC[y]}{DR[s_]['frac']}*DCF!{YC[y]}{DR[s_]['df']}" for y in FCST)
    e = EXR[s_]
    V[f"{col}{VR['sbc_pv']}"] = f"={I('sbc_pct')}*(1-{I('tax')})*({terms_})+{I('ext_on')}*SUM(DCF!C{e['sbcpv']}:G{e['sbcpv']})"
    V[f"{col}{VR['sbc_tv']}"] = f"={I('sbc_pct')}*(1-{I('tax')})*IF({I('ext_on')}=1,DCF!G{e['rev']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^((DATE(2037,12,31)-{I('px_date')})/365),PL!{LC}{PR[s_]['rev']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!{LC}{pvr+1})"
    V[f"{col}{VR['sbc_ev']}"] = f"={col}{VR['ev']}+{col}{VR['sbc_pv']}+{col}{VR['sbc_tv']}"
    V[f"{col}{VR['sbc_vps']}"] = f"=MAX(0,{col}{VR['sbc_ev']}+$B${VR['netcash']})/$B${VR['sh']}"
    V[f"{col}{VR['sbc_dcf12']}"] = f"=MAX(0,{col}{VR['sbc_vps']}*(1+$B${VR['ke']})-$B${VR['dps']})"
vrow("sbc_pv", "加回股票薪酬（稅後）：明確期現值（EUR M）"); vrow("sbc_tv", "加回股票薪酬（稅後）：永續價值現值（EUR M）"); vrow("sbc_ev", "企業價值（股票薪酬加回；EUR M）")
vrow("sbc_vps", "每股價值（股票薪酬加回；評價日；EUR）")
vrow("sbc_dcf12", "DCF（股票薪酬加回）情境目標價（EUR；12 個月後）", f"={wr('A')}*C{VR['sbc_dcf12']}+{wr('B')}*D{VR['sbc_dcf12']}+{wr('C')}*E{VR['sbc_dcf12']}")
vrow("sbc_cmp", "對照：DCF（股票薪酬加回；情境加權）相對標準 DCF 目標價的差距", f"=B{VR['sbc_dcf12']}/B{VR['dcf_tp']}-1")
vrow("sbc_w", "對照：若 DCF 改用加回讀數，加權目標價（EUR）與上檔空間", f"={I('w_dcf')}*B{VR['sbc_dcf12']}+(1-{I('w_dcf')})*B{VR['comp_tp']}", f"=B{VR['sbc_w']}/B{VR['px']}-1")
V.cell(VR["sbc_note"], 1, "標準 DCF 把股票薪酬當費用（營業利益已扣）；加回讀數未計入稀釋，因此高估，只作與標準讀數對照；不進加權目標價、不改評等。TP 股票薪酬占營收不到 1%，兩讀數差距小。")

V.cell(VR["evh"], 1, "企業價值口徑對照（同業中位 EV/S 之後扣淨債務；不進加權、不改評等）").font = BOLD
vrow("ev_comp", "同業法目標價：企業價值口徑（情境加權；EUR）與相對現價", f"={wr('A')}*C{VR['ref3']}+{wr('B')}*D{VR['ref3']}+{wr('C')}*E{VR['ref3']}", f"=B{VR['ev_comp']}/B{VR['px']}-1")
vrow("ev_tp", "加權目標價：同業法改企業價值口徑（EUR）與上檔空間", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['ev_comp']}", f"=B{VR['ev_tp']}/B{VR['px']}-1")
vrow("ev_rec", "同上，依上檔空間級距的評等（對照）", "=" + tier(f"C{VR['ev_tp']}"))

for s in "ABC":
    for y in FCST:
        c = YC[y]
        Dp[f"{c}{DR[s]['df']}"] = f"=1/(1+Val!$B${VR['wacc']})^{c}{DR[s]['t']}"
Dp[f"B{TVC+2}"] = f"=IF(AND(Val!C{VR['ev']}>=Val!D{VR['ev']},Val!D{VR['ev']}>=Val!E{VR['ev']}),1,0)"
Dp[f"B{TVC+3}"] = f'=IF(AND(B{TVC+1}>0,B{TVC+2}=1),"自洽","終值假設不自洽：該情境 DCF 不作估值依據")'
Dp.cell(EXT0, 1, "延伸期 FY2033–FY2037（G13b 同構；ext_on＝1 時永續價值接 FY2037 年底）：營收依 AI 前成長 × 侵蝕因子變化（ext_a＝1 時自動化與口譯侵蝕依 FY2026–FY2032 斜率持續、上限 a_max），EBITA 率持平於 FY2032（Assumed），資本支出依 ext_cx 走到終值隱含再投資").font = BOLD
for si, s in enumerate("ABC"):
    e = EXR[s]; sr = SR[s]; pr = PR[s]
    Dp.cell(e["yr"] - 1, 1, f"情境 {s}｜延伸期").font = BOLD
    for k_, lab in EXL.items(): Dp.cell(e[k_], 1, f"情境 {s}｜{lab}")
    for k, c in enumerate(EXC, 1):
        p = chr(ord(c) - 1)
        R = lambda key: f"{c}{e[key]}"
        Pv = (lambda key, src: f"{p}{e[key]}") if k > 1 else (lambda key, src: src)
        Dp[R("yr")] = 2032 + k
        Dp[R("a")] = f"=IF({I('ext_tomax')}=1,Seg!{LC}{sr['a']}+({I('a_max')}-Seg!{LC}{sr['a']})*{k}/5,MIN({I('a_max')},Seg!{LC}{sr['a']}+{I('ext_a')}*({I('a32_'+s)}-{I('a26')})/6*{k}))"
        Dp[R("f")] = f"=1-{R('a')}*(1-Seg!{LC}{sr['rr']})+Seg!{LC}{sr['n']}"
        Dp[R("as_")] = f"=IF({I('ext_tomax')}=1,Seg!{LC}{sr['as']}+({I('a_max')}-Seg!{LC}{sr['as']})*{k}/5,MIN({I('a_max')},Seg!{LC}{sr['as']}+{I('ext_a')}*({I('as32_'+s)}-{I('as26')})/6*{k}))"
        Dp[R("fs")] = f"=1-{R('as_')}*(1-Seg!{LC}{sr['rr']})"
        f0 = Pv("f", f"(1-Seg!{LC}{sr['a']}*(1-Seg!{LC}{sr['rr']})+Seg!{LC}{sr['n']})")
        fs0 = Pv("fs", f"(1-Seg!{LC}{sr['as']}*(1-Seg!{LC}{sr['rr']}))")
        Dp[R("core")] = f"={Pv('core', f'PL!{LC}{pr["core"]}')}*(1+{I('hg')})*(1+{I('rg')})*{R('f')}/{f0}"
        Dp[R("spec")] = f"={Pv('spec', f'PL!{LC}{pr["spec"]}')}*(1+{I('sg')})*{R('fs')}/{fs0}"
        Dp[R("rev")] = f"={R('core')}+{R('spec')}"
        prev_rev = Pv("rev", f"PL!{LC}{pr['rev']}")
        Dp[R("g")] = f"={R('rev')}/{prev_rev}-1"
        Dp[R("ebita")] = f"={R('rev')}*PL!{LC}{pr['ebita']}/PL!{LC}{pr['rev']}"
        Dp[R("sbc")] = f"={R('rev')}*{I('sbc_pct')}"
        Dp[R("amort")] = f"={Pv('amort', f'PL!{LC}{pr["amort"]}')}*(1-{I('am_dec')})"
        Dp[R("nrec")] = f"={I('nr_run')}"
        Dp[R("ebit")] = f"={R('ebita')}-{R('sbc')}-{R('amort')}-{R('nrec')}"
        Dp[R("nopat")] = f"={R('ebit')}-MAX(0,{R('ebit')})*{I('tax')}"
        Dp[R("da")] = f"={R('rev')}*{I('da_pct')}"
        Dp[R("dwc")] = f"={I('wc_k')}*({R('rev')}-{prev_rev})"
        c37 = f"((G{e['da']}+G{e['amort']}-G{e['dwc']}+Val!$B${VR['g']}/Val!$B${VR['ronic']}*MAX(0,G{e['nopat']}))/G{e['rev']})"
        Dp[R("capr")] = f"={I('capex_pct')}+{I('ext_cx')}*({c37}-{I('capex_pct')})*{k}/5"
        Dp[R("capex")] = f"={R('rev')}*{R('capr')}"
        Dp[R("fcff")] = f"={R('nopat')}+{R('da')}+{R('amort')}-{R('capex')}-{R('dwc')}-{I('acq_run')}"
        Dp[R("t")] = f"=DCF!{LC}{DR[s]['t']}+{k}"
        Dp[R("df")] = f"=1/(1+Val!$B${VR['wacc']})^{R('t')}"
        Dp[R("pv")] = f"={R('fcff')}*{R('df')}"
        Dp[R("sbcpv")] = f"={I('sbc_pct')}*(1-{I('tax')})*{R('rev')}*{R('df')}"
Dp.cell(TVC + 5, 1, "延伸期終點年（FY2037）FCFF ÷ NOPAT（情境 B；應等於 1 − g÷RONIC）"); Dp[f"B{TVC+5}"] = f"=G{EXR['B']['fcff']}/G{EXR['B']['nopat']}"; Dp[f"C{TVC+5}"] = f"=1-Val!B{VR['g']}/Val!B{VR['ronic']}"
Dp.cell(TVC + 6, 1, "延伸期終點年（FY2037）EBIT 最小值（三情境；EUR M）"); Dp[f"B{TVC+6}"] = "=MIN(" + ",".join(f"G{EXR[s]['ebit']}" for s in "ABC") + ")"

# ---------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對 EBITA 率平移與營收規模都是線性）；主導變數（AI 自動化工時占比）的整本重算反解在 Recon 第 4 節。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；EUR）"), ("px", "現價（EUR）"), ("gap", "現價與 DCF 每股價值之差（股權價值；EUR M）"),
           ("k_m", "營業利益率全期平移 1 個百分點對股權價值的影響（EUR M）"), ("d_m", "現價隱含的營業利益率平移（百分點）"), ("m_fy32", "情境 B FY2032E 營業利益率"), ("m_imp", "現價隱含的 FY2032 營業利益率"),
           ("ev0", "情境 B 企業價值（EUR M）"), ("ev_imp", "現價隱含的企業價值（EUR M）"), ("scale", "現價隱含的營收規模倍數（相對情境 B）"),
           ("mult_imp", "現價隱含的 EV／目標日 TTM 營收（情境 B）"), ("mult_peer", "同業中位數 P/S（股權口徑，對照）")]
for i, (k, lab) in enumerate(rv_rows): RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})*Val!B{VR['sh']}"
terms = "+".join(f"PL!{YC[y]}{b_['rev']}*DCF!{YC[y]}{DR['B']['frac']}*DCF!{YC[y]}{DR['B']['df']}" for y in FCST)
eb = EXR["B"]
RD[f"B{RV['k_m']}"] = (f"=0.01*(1-{I('tax')})*(({terms})+IF({I('ext_on')}=1,SUMPRODUCT(DCF!C{eb['rev']}:G{eb['rev']},DCF!C{eb['df']}:G{eb['df']})+DCF!G{eb['rev']}*(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^((DATE(2037,12,31)-{I('px_date')})/365),"
                      f"PL!{LC}{b_['rev']}*(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^DCF!{LC}{DR['B']['pv']+1}))")
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!{LC}{STR['營業利益率']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=B{RV['px']}*Val!B{VR['sh']}-Val!B{VR['netcash']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['mult_imp']}"] = f"=B{RV['ev_imp']}/Val!D{VR['ttm_rev']}"
RD[f"B{RV['mult_peer']}"] = f"=Val!B{VR['ps_med']}"

# ---------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 公司指引與市場共識（指引與共識為 Interested-party；找不到者寫「未找到」）。口徑不同者不判定差異；說明欄的數字由公式組字。"
RCR = {}
rec_rows = [
 ("h1", "1. 合併層：FY2026（情境 B）", None),
 ("g26", "營收年增率（本模型為報表；公司指引為 LFL）", (f"=PL!{FC}{STR['營收年增率']}", -0.025, -0.015, "未找到", "")),
 ("om26", "經常性 EBITA 率", (f"=PL!{FC}{STR['經常性 EBITA 率']}", 0.146, 0.146, "未找到", "公司指引「約 14.6%、持平」（Q3 公告，EUR/USD 1.20 假設）；2026 上半年實績 13.6%")),
 ("rev26", "營收（EUR M）", (f"=PL!{FC}{STR['營收']}", None, None, "未找到", "")),
 ("fcf26", "公司口徑淨自由現金流（不含非經常現金支出；EUR M）", (f"=PL!{FC}{b_['fcff']}+PL!{FC}{b_['nrec']}*(1-{I('tax')})+PL!{FC}{b_['oth']}*(1-{I('tax')})", 800, 850, "未找到", "本模型近似＝FCFF＋稅後非經常＋稅後財務收支（使用權資產折舊已在 EBITA 內，近似租賃本金）；指引 800–850（不含非經常現金支出）")),
 ("nr26", "非經常重組費用（EUR M）", (f"=PL!{FC}{b_['nrec']}", 120, 140, "未找到", "指引 120–140、Q3 公告稱落在高端；上半年已認列 109")),
 ("h2", "2. 中期（情境 B）", None),
 ("g28", "FY2028 營收年增率", (f"=PL!H{STR['營收年增率']}", 0.04, 0.06, "未找到", "視同撤回中：2028 目標 LFL +4%～+6% 將於 2027 上半年更新（Q3 公告；2026-02 發布）")),
 ("om28", "FY2028 經常性 EBITA 率", (f"=PL!H{STR['經常性 EBITA 率']}", 0.155, 0.155, "未找到", "視同撤回中：2028 目標約 15.5% 將於 2027 上半年更新")),
 ("cfcf", "FY2026–FY2028 累計公司口徑淨自由現金流（EUR M）", ("=" + "+".join(f"PL!{cc}{b_['fcff']}+PL!{cc}{b_['nrec']}*(1-{I('tax')})+PL!{cc}{b_['oth']}*(1-{I('tax')})" for cc in "FGH"), 3000, 3000, "未找到", "視同撤回中：2028 目標累計約 30 億將於 2027 上半年更新")),
 ("h3", "3. 賣方目標價（Interested-party）", None),
 ("tp1", "賣方平均目標價（EUR）", ("=Val!B%d" % VR["tp"], None, None, "未找到", "平均目標價與家數未找到（本版未取得可核對的賣方彙整頁）")),
]
r = 3
for k, lab, spec in rec_rows:
    RCR[k] = r; Rc.cell(r, 1, lab)
    if spec is None:
        Rc.cell(r, 1).font = BOLD
        for j, h in enumerate(["本模型", "指引低", "指引高", "共識", "說明"], 2): Rc.cell(r, j, h).font = BOLD
    else:
        for j, v in enumerate(spec, 2):
            if v is not None and v != "": Rc.cell(r, j, v)
    r += 1
Rc[f"F{RCR['g26']}"] = (f'="本模型 FY2026 報表營收年增 "&TEXT(B{RCR["g26"]},"0.0%")&"（含匯率與範圍 "&TEXT({I("fx26")},"+0.0%;-0.0%")&"）；換成 LFL 約 "&TEXT((1+B{RCR["g26"]})/(1+{I("fx26")})-1,"0.0%")&"；公司指引 LFL −1.5% 至 −2.5%（2026-11-05 下修，原 0% 至 +2%）；前九月實績 LFL −1.5%。"')
Rc[f"F{RCR['rev26']}"] = (f'="前九月實績 7,415 ＋ 第四季（以 Q3 報表年增推 2025 Q4 的 2,586）≈ "&TEXT(Q!C{H1R["m9_rev"]}+2586*(1+Q!D{H1R["q3_rev"]}),"#,##0")&"；本模型 "&TEXT(B{RCR["rev26"]},"#,##0")&"（差 "&TEXT(B{RCR["rev26"]}/(Q!C{H1R["m9_rev"]}+2586*(1+Q!D{H1R["q3_rev"]}))-1,"+0.0%;-0.0%")&"）。"')
Rc[f"C{RCR['rev26']}"] = f"={QH('rev','FY2025')}*(1-0.025)*(1+{I('fx26')})"; Rc[f"D{RCR['rev26']}"] = f"={QH('rev','FY2025')}*(1-0.015)*(1+{I('fx26')})"
Rc[f"F{RCR['om26']}"] = (f'="本模型 "&TEXT(B{RCR["om26"]},"0.0%")&"，指引約 14.6%；落差 "&TEXT((B{RCR["om26"]}-0.146)*100,"+0.00;-0.00")&" 點：本模型成本率持平於 FY2025、自動化工時只省 "&TEXT({I("cs")},"0%")&" 的交付成本；公司指引含效率計畫節省（年化 150–170，約一半在 2026），本模型不另加（eff_on＝"&{I("eff_on")}&"），cs 由含節省的實績校準。"')
assert RCR["g26"] == RCR_REV and RCR["om26"] == RCR_OM
r += 1
Rc.cell(r, 1, "4. 反解（整本重算）：支持現價所需的主導變數值（原則第 4 條）").font = BOLD
RC_REV = r + 1
revs = json.load(open(REVS, encoding="utf-8")) if REVS else None
Rc.cell(RC_REV, 1, "主導變數（Sens 頁營運參數中對加權目標價影響最大者；AI 命題的自動化占比單獨反解見第 4 列說明）")
Rc.cell(RC_REV + 1, 1, "基準值"); Rc.cell(RC_REV + 2, 1, "支持現價所需值（整本重算割線法；加權目標價＝現價）"); Rc.cell(RC_REV + 3, 1, "說明")
if revs:
    Rc.cell(RC_REV, 2, revs["label"]); Rc.cell(RC_REV + 1, 2, revs["base"]); Rc.cell(RC_REV + 2, 2, revs["solved"])
    Rc.cell(RC_REV + 3, 2, revs["note"] + (revs.get("auto_note") or ""))
else:
    Rc.cell(RC_REV, 2, "未解（尚未跑反解）")
r = RC_REV + 5
Rc.cell(r, 1, "5. 口徑與未找到").font = BOLD
Rc.cell(r + 1, 1, "同業 P/S 取自 %s（現價日 %s；逾期 %d 家）；同業為美國掛牌（US GAAP，營業租賃費用在營業利益內），TP 為 IFRS；P/S 為股權口徑，不受租賃處理影響。未取得 NTM 口徑倍數。" % (PPF, PP["as_of"], PPC["n_stale"]))
Rc.cell(r + 2, 1, "2026 上半年（截至 06-30）實績已滾入：資產負債表日 2026-06-30（現金、金融負債、租賃負債、股數）；DCF 的 FY2026 只計全年 FCFF 減上半年已實現；Q 頁列上半年、第三季與前九月實績。年度預測參數未向指引收斂；FY2026 共用參數由前九月 LFL 實績反推。")
Rc.cell(r + 3, 1, "未找到：β 第二來源、FY2023 同口徑分部 EBITA、FY2023–FY2024 員工數、AI 營收金額、T&S 營收金額（只有占 Core 9%）、賣方平均目標價；詳見 research_teleperformance.md 第 9 節。")
RC_END = r + 3

r = RC_END + 2
Rc.cell(r, 1, "6. 股票薪酬加回 DCF 讀數（G5 第 3 條；只作對照，不進加權目標價）").font = BOLD
RC_SBC = r + 1
Rc.cell(RC_SBC, 1, "DCF 目標價（標準：股票薪酬費用化；情境加權；EUR）"); Rc.cell(RC_SBC, 2, f"=Val!B{VR['dcf_tp']}")
Rc.cell(RC_SBC + 1, 1, "DCF 目標價（股票薪酬加回；情境加權；EUR）"); Rc.cell(RC_SBC + 1, 2, f"=Val!B{VR['sbc_dcf12']}")
Rc.cell(RC_SBC + 2, 1, "每股價值（評價日；情境 B；標準／股票薪酬加回；EUR）"); Rc.cell(RC_SBC + 2, 2, f"=Val!D{VR['vps0']}"); Rc.cell(RC_SBC + 2, 3, f"=Val!D{VR['sbc_vps']}")
Rc.cell(RC_SBC + 3, 1, "說明")
Rc.cell(RC_SBC + 3, 2, f'="股票薪酬加回使 DCF 目標價由 "&TEXT(B{RC_SBC},"0.00")&" 升至 "&TEXT(B{RC_SBC+1},"0.00")&" 歐元（"&TEXT(Val!B{VR["sbc_cmp"]},"+0.0%")&"）；若改用加回讀數，加權目標價為 "&TEXT(Val!B{VR["sbc_w"]},"0.00")&" 歐元（上檔 "&TEXT(Val!C{VR["sbc_w"]},"+0.0%;-0.0%")&"）。只作對照，不進加權目標價。"')
RC_END2 = RC_SBC + 3
# 7. 折現率對照讀數（2026-12-19 依獨立核對，專案預設）：整本重算的 Sens 案，另記 WACC 與現價隱含 FY2032 營業利益率
_sens = json.load(open(SENS, encoding="utf-8")) if SENS else None
r = RC_END2 + 2
Rc.cell(r, 1, "7. 折現率對照讀數（整本重算；「現價隱含 FY2032 營業利益率」對照情境 B 的 FY2032 營業利益率；數值來自 Sens 重算）").font = BOLD
RC_W = r + 1
for j, h in enumerate(["WACC", "隱含利益率", "加權目標價", "投資建議"], 2): Rc.cell(RC_W, j, h).font = BOLD
Rc.cell(RC_W, 1, "讀數")
Rc.cell(RC_W + 1, 1, "基準（β 依現行 D/E 重新加槓桿、信用利差 2%）")
Rc.cell(RC_W + 1, 2, f"=Val!B{VR['wacc']}"); Rc.cell(RC_W + 1, 3, f"=RevDCF!B{RV['m_imp']}"); Rc.cell(RC_W + 1, 4, f"=Val!B{VR['tp']}"); Rc.cell(RC_W + 1, 5, f"=Val!B{VR['rec']}")
rw_ = RC_W + 2
WCASES = [("joint:v01_wacc", None, "v0.1 建置原設定（β 不重新加槓桿、利差 1%）"), ("beta_relev", "低", "β 不重新加槓桿（Blume 0.75）、利差 2%"),
          ("beta_raw", "高", "原始 β 取高端 0.82（重新加槓桿後約 1.3）"), ("kd_sp", "高", "信用利差 3%"), ("wacc_adj", "高", "WACC 再加 1 個百分點")]
for key, side, lab in WCASES:
    cz = next((c for c in (_sens or {}).get("cases", []) if c["key"] == key and (side is None or c["side"] == side)), None)
    Rc.cell(rw_, 1, lab)
    if cz:
        for j, v in zip((2, 3, 4, 5), (cz.get("wacc"), cz.get("m_imp"), cz["tp"], cz["rec"])):
            if v is not None: Rc.cell(rw_, j, v)
    else:
        Rc.cell(rw_, 2, "未解（尚未跑敏感度）")
    rw_ += 1
RC_WEND = rw_ - 1

# ---------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。"
Se["A2"] = ("token 價格高案（cps 高）只動成本一邊，標「上界」；另列價格與自動化量聯動、模型路由（改用便宜模型）的組合案（原則第 44 條）、相對倍數＝1.00 與本公司現行相對值、"
            "終值改用 FCFF×(1+g) 替代法（DCF 規格第 4 節）、AI 侵蝕照 FY2026 速度線性延伸。")
fp = hashlib.sha256(json.dumps([(k, str(wb["In"].cell(IR[k], 5).value)) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]
BUILD_ID = f"{SLUG}-v{VER}-{fp}"
sens = json.load(open(SENS, encoding="utf-8")) if SENS else None
Se.cell(3, 1, "build_id"); Se.cell(3, 4, BUILD_ID)
Se.cell(4, 1, "模型狀態"); Se.cell(4, 4, "CURRENT" if (sens and sens.get("fingerprint") == fp) else "STALE")
Se.cell(5, 1, "基準加權目標價（本檔）"); Se.cell(5, 4, f"=Val!B{VR['tp']}")
Se.cell(6, 1, "敏感度重算時的基準加權目標價"); Se.cell(6, 4, sens["base_tp"] if sens else None)
Se.cell(7, 1, "敏感度重算時的輸入指紋"); Se.cell(7, 4, sens["fingerprint"] if sens else None)
hdr_r = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（歐元）", "投資建議"], 1): Se.cell(hdr_r, j, h).font = BOLD
SE_ROWS = []
if sens:
    rr = hdr_r + 1
    for case in sens["cases"]:
        Se.cell(rr, 1, case["label"]); Se.cell(rr, 2, case["setting"]); Se.cell(rr, 3, case["side"])
        Se.cell(rr, 4, case["tp"]); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, case["key"]); Se.cell(rr, 7, case["dcf"]); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, case["rec"])
        SE_ROWS.append(rr); rr += 1
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）與 scn_*（情境驅動）不列：三情境並列已涵蓋；he_*（Tokenomics 持有成本）不適用：TP 不持有算力。g_tv：RONIC＝WACC 時永續價值＝NOPAT×(1+g)÷WACC，g 只經 (1+g) 影響，鑑別力低。")
SE_END = hdr_r + len(SE_ROWS)

# ---------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"; So.cell(2, 1, "項目"); So.cell(2, 2, "內容")
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_TaskLen、IF_TaskTokFresh／Cached／Dec、IF_PriceFresh／Cached／Out_Terra／Sol／Astra、IF_TaskSucc_Terra／Sol／Astra（data/tokenomics_snapshot_v22.6.json；任務 2）"),
            ("研究包", RES), ("公司公告", "TP 2026 第三季營收公告（2026-11-05）；2026 上半年財報新聞稿（2026-07-30，AMF FCBWR168943）與半年報發布公告（FCBWR168957）；2025 年報新聞稿（2026-02-26）；2025 URD（2026-03-11）；Teleperformance 2024 年報新聞稿（2025-02-27）"),
            ("同業倍數", "同業 P/S：software_ai/data/relmult_hist/out/%s（價格日 %s）；同業 CNXC、G、EXLS、TTEC（companies.d/teleperformance.json）" % (PPF, PP["as_of"])),
            ("歷史相對倍數", "software_ai/data/relmult_hist/out/teleperformance.json（產生日 %s；方法 %s；PS %d 點、PSG %d 點；半年報公司）" % (RM["generated"], RM_METHOD, RM["valid_points"]["ps"], RM["valid_points"]["psg"])),
            ("市場資料", "software_ai/data/px/%s（TEP 收盤 %s、EUR/USD）；software_ai/data/market_params_%s.json（法國 10 年期 rf %s）；Beta：StockAnalysis TEP statistics 頁（2026-11-08 版）" % (PXF, PXS, PX.DATE, RFD.isoformat())),
            ("本版事前驗證", "未做（專案負責人指示本版跳過）")]
for i, (a, b2) in enumerate(src_rows, 3): So.cell(i, 1, a); So.cell(i, 2, b2)

# ---------------- README 頁
Rm = SH["README"]
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
sb = SR["B"]
Rm["A1"] = (f'="Teleperformance（TP）個股模型 v{VER}｜市場輸入截止 {PXS}、財報最新年度 FY2025、最新期 2026 上半年（資產負債表日 "&TEXT({I("bs_date")},"yyyy-mm-dd")&"）與 2026 第三季營收｜成品日 {VDATE}｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜build_id {BUILD_ID}｜本版未做事前驗證"')
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
Rm["A3"] = (f'="命題：AI 客服代理直接替代按工時計價的坐席，TP 的營收＝坐席工時 × 每工時價格會被侵蝕；補回來的是 AI 新服務（AI 資料服務、TP.ai 方案、按成果計價）。本模型以坐席人力 × 利用率 × 可用工時 × 時薪推 AI 前營收，再依自動化比例、價格保留率與新服務占比推 AI 後營收。情境 B 在 FY2032 的 AI 淨效果為 "&TEXT(Seg!{LC}{sb["net"]}/1000,"0.0")&" 十億歐元（新服務 "&TEXT(Seg!{LC}{sb["incr"]}/1000,"0.0")&" − 定價侵蝕 "&TEXT(Seg!{LC}{sb["eros"]}/1000,"0.0")&" − 推論成本 "&TEXT(Seg!{LC}{sb["inf"]}/1000,"0.00")&"），AI 後所需 Core 坐席人力 "&TEXT(Seg!{LC}{sb["hc_ai"]},"0")&" 千人（AI 前 "&TEXT(Seg!{LC}{sb["hc0"]},"0")&" 千人）。"')
Rm["A4"] = "命題的可證偽指標：Core LFL 除 T&S 是否仍為正（2026 Q3 +2.9%）、T&S 跑完後整體 LFL 是否回正、經常性 EBITA 率是否守住約 14.6%、AI 專案數與 TP.ai 採用客戶比例能否轉成揭露的營收；任何一項偏離情境區間即須重估。"
Rm["A5"] = (f'="投資建議（在自動化、價格保留、新服務與口譯侵蝕四項落在情境 A 到 C 區間的基準假設下）："&{VB("rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 歐元，上檔空間 "&TEXT({VB("up")},"+0.0%;-0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 歐元，"&TEXT({VB("px_date")},"yyyy-mm-dd")&"）"')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 歐元；情境 B 落差 "&TEXT({VB("gap")},"+0.00;-0.00")&" 歐元，其中時點 "&TEXT({VB("gap_t")},"+0.00;-0.00")&"、倍數 "&TEXT({VB("gap_m")},"+0.00;-0.00")&"、股票薪酬 0、槓桿 0。"')
Rm["A7"] = (f'="二、情境 B FY2026 營收 "&TEXT(PL!{FC}{STR["營收"]}/1000,"0.00")&" 十億歐元（報表年增 "&TEXT(PL!{FC}{STR["營收年增率"]},"0.0%")&"），對照公司 LFL 指引 −1.5% 至 −2.5%；經常性 EBITA 率 "&TEXT(PL!{FC}{STR["經常性 EBITA 率"]},"0.0%")&"，指引約 14.6%（Recon）；FY2032 營收 "&TEXT(PL!{LC}{STR["營收"]}/1000,"0.00")&" 十億歐元、EBITA 率 "&TEXT(PL!{LC}{STR["經常性 EBITA 率"]},"0.0%")&"。"')
Rm["A8"] = (f'="三、每通 AI 互動推論成本（Tokenomics Sol 層級）"&TEXT(Seg!{FC}{sb["cps"]},"0.000")&" 歐元，FY2032 推論成本只占營收 "&TEXT(Seg!{LC}{sb["inf"]}/Seg!{LC}{sb["rev"]},"0.00%")&"；AI 對 TP 的影響在坐席工時被取代與定價，不在算力成本——AI 互動便宜正是坐席被替代的原因。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 營業利益率 "&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）；反解：主導變數 "&LEFT(Recon!B{RC_REV},FIND("：",Recon!B{RC_REV})-1)&" 要由 "&TEXT(Recon!B{RC_REV+1},"0.00")&" 改為 "&TEXT(Recon!B{RC_REV+2},"0.00")&" 加權目標價才等於現價；只加快自動化（照 FY2026 速度延伸約 "&TEXT({I("a26")}*7,"0%")&"）仍是強力買進，但倍數不回升時基準就只到買進；現行 P/S 為同業中位的 "&TEXT({VB("own_ratio")},"0.00")&" 倍，歷史相對倍數 "&TEXT({I("cm_adj")},"0.00")&"。"')
Rm["A10"] = (f'="五、情境 A／B／C 加權目標價 "&TEXT(Val!C{VR["wb"]},"0.00")&"／"&TEXT(Val!D{VR["wb"]},"0.00")&"／"&TEXT(Val!E{VR["wb"]},"0.00")&" 歐元；分化來自自動化比例、價格保留率、新服務占比與口譯侵蝕（FY2032 AI 淨效果 A／B／C 為 "&TEXT(Seg!{LC}{SR["A"]["net"]}/1000,"0.0")&"／"&TEXT(Seg!{LC}{SR["B"]["net"]}/1000,"0.0")&"／"&TEXT(Seg!{LC}{SR["C"]["net"]}/1000,"0.0")&" 十億歐元）。"')
Rm["A12"] = "v1.3 展示層"
Rm["A13"] = (f'="Teleperformance："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 歐元（上檔 "&TEXT({VB("up")},"+0.0%;-0.0%")&"）；本版未做事前驗證。"')
Rm["A14"] = "本版要點"
Rm["A15"] = "官方報告分部三個（Core Services Americas、Core Services Europe, MEA & Asia-Pacific、Specialized Services；另有控股 EBITA）；分部營收合計與合併值差 0，分部 EBITA＋控股與合併 EBITA 差 0（FY2024 起；FY2023 為舊分部口徑，未找到同口徑 EBITA）。"
Rm["A16"] = "命題模組為原型 L 的 BPO 版：公司不揭露坐席工時、時薪與價量拆分，時薪由 FY2025 Core 營收與期末人數反推（Derived）；FY2026 的自動化比例由前九月 LFL 實績反推（Derived，主要是 T&S 內容審核被 AI 取代），FY2027 起的自動化比例、價格保留率、新服務占比、口譯侵蝕為 Assumed，情境分化依據見 In 頁。"
Rm["A17"] = ("推論成本只讀 Tokenomics v22.6 快照任務 2（6 分鐘短互動，類比）；公司未揭露 token 量與 AI 互動量，不以聊天基數乘倍數。Comparable 主腿為 P/S 口徑：同業中位 P/S（現價日 " + PXS + "，" + PPF + "，逾期 " + str(PPC["n_stale"]) +
             " 家，4 家 BPO 同業）× rel_mult（只有 PS 讀數：半年報公司成長比取不到，Derived）× 目標時點 TTM 營收 ÷ 基本流通股數；歷史相對倍數 5 年內由 1.49 一路降到 0.38–0.51，回到中位數 0.78 本身就是「AI 侵蝕被高估」的假設，並列相對倍數＝1.00 與現行相對值兩讀數。")
Rm["A18"] = "未做事項：股票薪酬加回 DCF 只作對照（Val 與 Recon 並列，不進加權目標價）；事前驗證（專案負責人指示本版跳過）；三層基準協調不適用：非 Siliconomics 覆蓋；算力、Tokenomics 自用讀法、Wattonomics 對照不適用：TP 不自建算力；G13 不適用（股票薪酬占營收不到 1%）。"
Rm["A19"] = (f'="合理性關卡（工作單 G3 第 3 條）："&IF({VB("g3_flag")}=1,"觸發，須診斷：","未觸發；")&"DCF 目標價÷現價 "&TEXT({VB("g3_dcf")},"0.00")&"、EV 最小值 "&TEXT({VB("g3_ev")}/1000,"0.0")&" 十億歐元、FY2026 營收年增對 LFL 指引中點差 "&TEXT({VB("g3_rev")}*100,"0.0")&" 點、EBITA 率相對差 "&TEXT({VB("g3_om")},"0.0%")&"、評等 "&{VB("valr")}&"。診斷見 README.md「合理性關卡」：評等同時依賴 cs（被替代工時的成本彈性，基準 "&TEXT({I("cs")},"0.00")&"）、k_ai（保留營收的 AI 交付成本，基準 "&TEXT({I("k_ai")},"0.00")&"）、WACC（"&TEXT({VB("wacc")},"0.00%")&"，β 依現行槓桿重新加槓桿為 "&TEXT({VB("beta_l")},"0.00")&"）與相對倍數回歸（"&TEXT({I("cm_adj")},"0.00")&"，現行 "&TEXT({VB("own_ratio")},"0.00")&"）四項，另有兩個單項可降為買進：延伸期自動化一路走到上限（ext_tomax）、併購支出高端（acq_run）；FY2032 前的自動化要比三情境各再快約 37 個百分點才會把目標價拉到現價（Recon 第 4 節）。屬經濟判斷；恆等式核對皆為 0。"')
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤；無風險利率 "&TEXT({I("rf_date")},"yyyy-mm-dd")&"（與現價日相差 "&TEXT({VB("stale_rf")},"0")&" 個交易日，"&{VB("stale_rf","C")}&"）；同業 P/S 價格日 {PP["as_of"]}（逾期 {PPC["n_stale"]} 家）；無風險利率取 {RFC["source"].split("（")[0]}（非官方收盤，單一來源）。2026 上半年（2026-07-30 公布）與第三季營收（2026-11-05 公布）已滾入；下一次公告為 2026 年報（2027-02-25）。"')
Rm["A22"] = "主要失效條件（可觀察）：Core LFL 除 T&S 轉負（AI 侵蝕擴散到一般客服量，2026 Q3 為 +2.9%）、經常性 EBITA 率跌破 13%（2026 上半年 13.6%）、Specialized 口譯量持續下滑（9M 2026 LFL −3.6%）、2027 指引 LFL 仍為負、2028 目標大幅下修。"
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("AI 客服代理取代坐席工時（定價侵蝕）", "是", "a32 與 r32 三情境", "Core LFL、除 T&S LFL、員工數"), ("新服務不足以填補", "是", "n32 三情境", "AI 資料服務、TP.ai 方案營收（公司未揭露金額）"),
         ("機器口譯替代 LanguageLine", "是", "as32 三情境", "Specialized LFL"), ("推論成本", "是", "Tokenomics 任務 2 成本，Sens 上界", "EBITA 率"),
         ("槓桿與再融資（淨債務含租賃約 40 億歐元）", "部分", "β 依現行 D/E 重新加槓桿、信用利差 2%（Sens 1%–3%）；WACC 仍以市值權重計（股價跌使股權權重降，有循環偏誤）", "公司債殖利率、評等")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "hc_y25、util、hrs、hg、rg、fx26、a26、a32_A/B/C、r26、r32_A/B/C、n26、n32_A/B/C、sg、as26、as32_A/B/C、tlen、cps、px_dec、d_em", "AI 前營收、定價侵蝕、新服務增量、推論成本、AI 後坐席人力、三分部營收", "人力 × 利用率 × 工時 × 時薪 → R0；自動化與價格保留 → 侵蝕；互動數 × 成本 → 推論"),
      ("PL", "cs、eff_on、eff_sv、eff_ph26、k_ai、c0_dr、hold、sbc_pct、am26、am_dec、nr26、nr_run、da_pct、capex_pct、wc_k、acq_run、tax、oth_net", "分部 EBITA、營業利益、FCFF、淨利、EPS", "營收 − 成本 → EBITA → 營業利益 → NOPAT → FCFF"),
      ("Val", "rf、beta_raw、de_hist、beta_relev、erp、kd_sp、g_tv、ronic_sp、w_dcf、cm_adj、股數與淨債務", "WACC、DCF、P/S Comparable、加權目標價、評等", "FCFF 折現＋同業 P/S × rel_mult × TTM 營收 → 加權"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.3（2026-12-29）Gemini 稽核第 34 批修正：淨債務補退職後福利負債 87、未攤銷發行成本 26，扣衍生工具資產 7 與 AI 少數股權投資 25.9（百萬歐元）；股數改用 2026-11-30 申報的 58.524 百萬股加稀釋績效股；Tokenomics 快照升 v22.6（推論成本高案下降）。v0.2（2026-12-24）：AI 保留營收的利潤率由 50% 降到 30%（對齊公司自己利潤率最高的分部，Specialized 約 29%）；股權價值與每股價值以 0 為下限（股東責任有限，保守情境原為負值）；同業比較加企業價值口徑對照（Val 頁尾列加權結果）；同業比較的股數改用基本流通股 58.13 百萬股、不再扣非控制權益。v0.1（2026-12-19）：首版；樣板 software_ai/accenture/（原型 L）；2026 上半年財報與第三季營收滾入。"
for ws_ in wb.worksheets:
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJKL": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
wb.defined_names["PL_hdr"] = DefinedName("PL_hdr", attr_text="PL!$C$5:$L$5")
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": DR, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "H1R": H1R, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS,
          "EXR": EXR, "EXT0": EXT0, "BUILD_ID": BUILD_ID, "FP": fp, "HDR_R": hdr_r, "GATE": GATE, "TVC": TVC, "RC_REV": RC_REV, "RC_END": RC_END, "RC_SBC": RC_SBC, "RC_END2": RC_END2, "CPS": CPS}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)
