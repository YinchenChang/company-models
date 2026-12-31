# 旺矽（6223.TWO；MPI）個股模型 v0.2（AI 半導體 Project：測試介面；v0.2：標準版 DCF（FCFF＋WACC）＋HTML 新版面 v1.0）
# 用法：python3 mpi/build_mpi.py raw.xlsx ；再以 LibreOffice headless 重算
# 樣板：kyec/build_kyec.py（測試介面／測試服務；加速器顆數 × 每顆測試時間），工作表結構與 Val 頁列標籤同 amkr/、ase/。
# 會計年度＝日曆年，FY(t)＝CY(t)。金額：十億新台幣（NT$B）；EPS：新台幣。口徑：歸屬母公司淨利。
# 行業變數（加速器顆數、情境係數、每顆測試時間係數、非 AI SoC 成長、SEMI 測試設備、設備情境係數、CPO 滲透率）唯讀取自 Siliconomics 快照。
import sys, os
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）
sys.path.insert(0, os.path.join(ROOT, "markets", "scen")); import scen as SCN   # noqa: E402  v0.16：產業情境 A／C 參考值（市場層；B 讀 Siliconomics）
sys.path.insert(0, os.path.join(ROOT, "tools"))
import cycle_position as CP
import valuation_rule as VR
import fcff_dcf as FD   # v0.2：標準版 DCF（無槓桿自由現金流＋WACC）共用模組

VER, DATE = "v0.2.2", "2026-11-05"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
# v0.2.9（Gemini G-A01 第 07 批 A01-mpi-03）：情境 B 顆數係數說明文字改讀 um28_B／um29_B（原寫死 ×0.8／0.85）
UMT = lambda t: '="' + t.replace('"', '""').replace("{28}", '"&TEXT(um28_B,"0.00")&"').replace("{29}", '"&TEXT(um29_B,"0.00")&"') + '"'
KEY = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook()
def hdr(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
SC = ("A", "B", "C")
SILV = f"Siliconomics 快照 {SIL.VERSION}（{SIL.SNAP['source']['file']}）"

# ---------------- Siliconomics：平台別顆數 × 每顆測試時間係數 → 晶圓測試量 ----------------
PLATS = ("bw", "rb", "ru", "hp", "amd", "tpu", "trn", "oth")
NV = ("bw", "rb", "ru", "hp")
UP = {p: SIL.NAMES[f"SIF_UnitsPlat_{p}"] for p in PLATS}          # [None, 2026, 2027, 2028, 2029]
UT = SIL.NAMES["SIF_UnitsPlat_Total"]
UNITS = {26: UT[1], 27: UT[2], 28: UT[3], 29: UT[4]}
TT = {p: SIL.base(f"ts_tt_{p}") for p in PLATS}
EXO = {"amd": 0.3, "tpu": 1.0, "trn": 0.8, "oth": 1.0}              # 旺矽曝險（NVIDIA 另以 ex_nv 輸入）；Assumed
NVTT = {y: sum(UP[p][j] * TT[p] for p in NV) / UT[j] for j, y in enumerate((26, 27, 28, 29), 1)}
ASTT = {y: sum(UP[p][j] * TT[p] * EXO[p] for p in EXO) / UT[j] for j, y in enumerate((26, 27, 28, 29), 1)}
SEMI = SIL.NAMES["SIF_SEMI_Test"]       # 2025–2029
# v0.15：本庫只給基準；SoC 測試機市場三情境改讀 Advantest 成品（個股自訂情境；與泰瑞達同一份），2025 讀本庫基準
import glob as _glob, openpyxl as _opx
_ADV_F = _glob.glob(os.path.join(ROOT, "advantest", "dist", "*.xlsx")); assert len(_ADV_F) == 1, _ADV_F
_adv = {}
for _r in _opx.load_workbook(_ADV_F[0], data_only=True)["PL"].iter_rows(min_row=40):
    if _r[0].value == "SoC 測試機市場 CY" and len(_adv) < 3:
        _adv[SC[len(_adv)]] = [_r[2 + _j].value for _j in range(4)]
assert len(_adv) == 3, _adv
SOC = {s: [SIL.NAMES["SIF_TestSoCMkt_Base"][0]] + _adv[s] for s in SC}
assert all(abs(a - b) < 1e-6 for a, b in zip(SOC["B"], SIL.NAMES["SIF_TestSoCMkt_Base"])), ("SoC 測試機市場（Advantest 情境 B）與 Siliconomics 基準不一致", SOC["B"])

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億新台幣（NT$B）；顆數：百萬顆；比例：%。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = ("標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間（放 Sens），情境專屬列不給區間。SemiAnalysis 未使用。"
            "公司原文＝公開資訊觀測站月營收與季報；法說內容經富果、口袋學堂等摘要；公司指引與說法為 Interested-party；券商與媒體為 Interested-party")
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
FG1 = "https://blog.fugle.tw/post/earnings-call-6223-2026-05-15"
FG4 = "https://blog.fugle.tw/post/earnings-call-6223-2026-03-03"
PK2 = "https://www.pocket.tw/school/articles/6433/"
TN9 = "https://finance.technews.tw/2026/10/08/mpi-6223-202609-financial-report/"
MW = "https://www.moneyweekly.com.tw/_Article?AID=254951"
UDN8 = "https://money.udn.com/money/amp/story/5607/9703462"
BN = "https://www.bnext.com.tw/article/91242/mpi-probe-card-ten-thousand"
FUBON = "https://fubon-ebrokerdj.fbs.com.tw/Z/ZC/ZCX/ZCX_6223.djhtm"
WG = "https://www.wantgoo.com/stock/6223/enterprise-value/price-to-earning-river"

sec(f"A. AI 加速器顆數、情境係數與晶圓測試量（讀 {SILV}；唯讀，不自行重估）")
for y in (26, 27, 28, 29):
    inp(f"units_{y}", f"AI 加速器顆數 20{y}（情境 A（原始顆數））", "百萬顆", None, UNITS[y], None, "Derived",
        "Siliconomics SIF_UnitsPlat_Total（八類加速器合計；原始顆數）" if y == 26 else "同上", "與台積電、日月光、京元電模型同一份" if y == 26 else "同上")
for s in SC:
    for y in (28, 29):
        inp(f"um{y}_{s}", SCN.V[f"um{y}_{s}"]["label"], "x", None, SCN.base(f"um{y}_{s}"), None, "Assumed", (f"Siliconomics um{y}_{s}（基準）" if s == "B" else f"市場層 markets/scen um{y}_{s}（同字母產業情境）"),
            "A＝原始顆數；B＝AI 資本支出消化；C＝明顯下修" if (s == "A" and y == 28) else "同上")
for y in (26, 27, 28, 29):
    inp(f"nvtt_{y}", f"NVIDIA 加速器的測試時間加權顆數 ÷ 總顆數 20{y}", "x", None, round(NVTT[y], 6), None, "Derived",
        "Siliconomics 平台顆數 SIF_UnitsPlat_bw／rb／ru／hp × 每顆測試時間係數 ts_tt_*（Blackwell＝1）" if y == 26 else "同上", "晶圓測試量的代理：測試時間越長、探針卡耗用越多（Analogy：京元電、Advantest 模型同係數）" if y == 26 else "同上")
    inp(f"astt_{y}", f"ASIC 與 AMD 的測試時間 × 旺矽曝險加權顆數 ÷ 總顆數 20{y}", "x", None, round(ASTT[y], 6), None, "Derived",
        "Siliconomics 平台顆數 × ts_tt_*；旺矽曝險 AMD 0.3、TPU 1.0、Trainium 0.8、其他 ASIC 1.0（Assumed，本模型）" if y == 26 else "同上",
        "媒體：旺矽為多數 CSP 委外 AI ASIC 探針卡主要供應商，平均份額逾六成（傳聞；財訊 2026-10-12）" if y == 26 else "同上")
inp("ex_nv", "旺矽對 NVIDIA 加速器的曝險（ASIC＝1）", "x", 0.2, 0.4, 0.7, "Assumed", MW + "：客戶含 Broadcom、Marvell、NVIDIA（媒體）", "NVIDIA 探針卡主力為 FormFactor、Technoprobe（產業常識；量化：未找到）")
inp("g_nonai", "非 AI SoC 市場年增（其他探針卡的行業成長）", "%", *SIL.vals("ts_g_nonai"), "Assumed", f"Siliconomics ts_g_nonai（{SIL.VERSION}）", "其他探針卡＝CPC、手機 AP、網通、車用")
for s in SC:
    for y in (27, 28, 29):
        k = f"cpo_{s}_{y}"
        inp(k, SCN.V[k]["label"], "%", None, SCN.base(k), None, "Assumed", (f"Siliconomics {k}（基準）" if s == "B" else f"市場層 markets/scen {k}（技術替代屬產業情境，同字母）"), "旺矽 CPO 測試設備營收依此滲透率相對 2027 情境 A 縮放" if (s == "A" and y == 27) else "同上")
inp("cpo_A_26", SCN.V["cpo_A_26"]["label"] + "（三情境相同）", "%", None, SCN.base("cpo_A_26"), None, "Assumed", "市場層 markets/scen cpo_A_26（B、C 同值）", "—")
for y, i in ((27, 2), (28, 3), (29, 4)):
    inp(f"semi_{y}", f"SEMI 測試設備 20{y} ÷ 2026（情境 A 設備路徑）", "x", None, round(SEMI[i] / SEMI[1], 6), None, "Derived", "Siliconomics SIF_SEMI_Test（2025–2029）" if y == 27 else "同上", "設備分部的行業成長（SoC、記憶體測試設備合計）" if y == 27 else "同上")
for s in SC:
    for y in (28, 29):
        if s == "A":
            inp(f"eqk{y}_A", f"情境 A：設備水準 20{y} ÷ 2027（SEMI 路徑）", "x", None, round(SEMI[y - 25] / SEMI[2], 6), None, "Derived", "Siliconomics SIF_SEMI_Test 推得", "—")
        else:
            inp(f"eqk{y}_{s}", f"情境 {s}：設備水準 20{y} ÷ 2027", "x", None, SCN.base(f"eq_ck_{s}_{y}"), None, "Assumed", (f"Siliconomics eq_ck_{s}_{y}（基準；設備情境係數，套用於 2027 水準；與 markets/equipment 同口徑）" if s == "B" else f"市場層 markets/scen eq_ck_{s}_{y}（設備情境係數，套用於 2027 水準；與 markets/equipment 同口徑）"), "—")

sec("B. 探針卡分部：AI／HPC 探針卡（VPC、MEMS）＝ AI_26 × 晶圓測試量指數 × 旺矽份額與價格相對值 × 每顆內容成長；其他探針卡依非 AI SoC 成長")
inp("ai_sh25", "AI／HPC 探針卡 ÷ 探針卡營收 FY2025", "%", None, 0.55, None, "Assumed", "公司：VPC 需求主要來自 AI／HPC；VPC 產能 2H25 起滿載（2025-03 法說，富果）", "AI 占比公司未揭露：未找到")
inp("ai_sh26", "AI／HPC 探針卡 ÷ 探針卡營收 FY2026（校準）", "%", 0.45, 0.60, 0.70, "Assumed", MW + "：法人預估 VPC 逾探針卡營收六成、高階探針卡約占營收五成（媒體，2026-10-12）", "FY2026 只影響拆分；AI 與其他的成長差異使 FY2027 起受影響")
for s, a, b, c in (("A", 1.35, 1.38, 1.40), ("B", 1.24, 1.24, 1.24), ("C", 1.00, 0.95, 0.92)):   # v0.3（2026-12-24）：B 對齊公司「2027 年營收至少成長五成」反推；前版 A 1.05／1.08／1.10、B 1.00、C 0.92／0.88／0.85
    for y, v in ((27, a), (28, b), (29, c)):
        inp(f"rel{y}_{s}", f"情境 {s}：旺矽份額與價格相對值 20{y}（2026＝1）", "x", None, v, None, "Assumed",
            "聯合新聞網 2026-11-16 法說會報導（https://udn.com/news/story/7252/9882076）：公司說 2027 年營收至少年增 50%；一家大型雲端客戶的下一代 AI 產品將提高旺矽供應比重；VPC＋MEMS 月產能由 2026 年底約 550 萬針增至 2027 年底至少 850 萬針" if (s == "A" and y == 27) else "同上",
            "B＝讓情境 B 的 2027 年營收年增等於公司說的五成而反推，不是獨立推導；A＝公司說「至少」，取約六成；C＝份額只維持 2026 年水準、之後因同業（Technoprobe、FormFactor）擴產回落。2028–29 年維持 2027 年份額是假設" if (s == "A" and y == 27) else "同上")
inp("g_ct", "每顆加速器探針卡內容年增（針數、晶粒面積）", "%", 0.0, 0.05, 0.10, "Assumed", "晶粒面積與 HBM 堆疊增加 → 每片晶圓針數上升（產業常識；量化：未找到）", "公司：2026 年底 VPC 月產能 200 萬針、MEMS 350 萬針（富果 2026-05）")
inp("d_npc", "其他探針卡相對非 AI SoC 市場的超額成長", "%", 0.0, 0.03, 0.06, "Assumed", "公司：CPC 訂單出貨比大於 1（2025-03 法說）；非 AI ASIC 新客戶 4Q26 小量（經濟日報 2026-08-20）", "—")

sec("C. 設備分部（AST、溫控、光電／CPO 測試）")
inp("k_cpo", "CPO 測試設備營收 FY2027（情境 A 滲透率下）", "NT$B", 0.5, 1.2, 2.0, "Assumed", UDN8 + "：CPO 測試設備為 2027 年設備事業主要成長動能；湖口新廠一期供 CPO 機台量產（媒體轉述法人）", BN + "：每增加 10 億元 CPO 相關營收約增 EPS 4–5 元（券商）")
inp("g_oth", "其他營收年增", "%", None, 0.05, None, "Assumed", "其他約占營收 2%（公司 1Q26）", "—")

sec("D. 毛利率、營業費用與淨利（FY2027 起）")
for s, a, b in (("A", 0.610, 0.610), ("B", 0.600, 0.595), ("C", 0.580, 0.565)):
    inp(f"gm27_{s}", f"情境 {s}：毛利率 FY2027", "%", None, a, None, "Assumed", "高盛估 2025 57.4%、2026 59.1%（財訊 2026-10-12）；公司：2027 年毛利率維持六成以上（聯合新聞網 2026-11-16 法說會報導（https://udn.com/news/story/7252/9882076））；3Q26 實績 61.7%" if s == "A" else "同上",
        "A＝高階 MEMS 比重與價格；C＝擴產折舊與價格競爭" if s == "A" else "同上")
    inp(f"gmL_{s}", f"情境 {s}：毛利率 FY2028–29", "%", None, b, None, "Assumed", "同上", "同上")
inp("gm_adj", "毛利率平移（三情境同時；敏感度用）", "%", -0.02, 0.0, 0.02, "Assumed", "基準 0；只在 Sens 動", "—")
inp("phi", "營業費用成長對營收成長的彈性（FY2027 起）", "x", 0.8, 1.0, 1.15, "Derived", "聯合新聞網 2026-11-16 法說會報導（https://udn.com/news/story/7252/9882076）：公司說 2027 年營業費用率 23% 至 25%；彈性 1.0 使費用率維持 2026 年的約 24%", "前版 0.6（Assumed）使 2027 年費用率降到約 21.6%，低於公司說法。2028–29 年沿用是假設")
inp("ni_oi", "歸屬母公司淨利 ÷ 營業利益（FY2027 起）", "x", 0.80, 0.85, 0.90, "Derived", "1Q26 0.96、2Q26 0.85（公司；業外含匯兌）", "稅率與業外未分別揭露：未找到")
inp("sh_g", "股數年變動", "%", None, 0.0, None, "Assumed", "FY2025 95.0 → 2Q26 98.0 百萬股（淨利 ÷ EPS 推得）", "—")

MOPS_IS = "公開資訊觀測站 t164sb04 綜合損益表（115 年第 3 季合併；https://mops.twse.com.tw/mops/#/web/t164sb04 ；2026-11-15 讀取）"
MOPS_BS = "公開資訊觀測站 t164sb03 資產負債表（115 年第 3 季合併，2026-09-30 欄；https://mops.twse.com.tw/mops/#/web/t164sb03 ；2026-11-15 讀取）"
TN10 = "https://finance.technews.tw/2026/11/09/mpi-6223-202610-financial-report/"
YCB6 = "https://tw.stock.yahoo.com/news/%E6%97%BA%E7%9F%BD%E5%85%AD-6-15%E8%B5%B7%E5%9C%A8%E8%AD%89%E5%88%B8%E5%95%86%E7%87%9F%E6%A5%AD%E8%99%95%E6%89%80%E8%B2%B7%E8%B3%A3-001100937.html"
SA_BS9 = "stockanalysis.com 旺矽資產負債表 Sep '26 欄（https://stockanalysis.com/quote/tpex/6223/financials/balance-sheet/；2026-11-15 讀取；資料商轉載）"
sec("E. FY2026 錨點（1–3Q26 財報實績＋4Q26 假設）")
inp("q3_pcsh", "3Q26 探針卡 ÷ 營收", "%", None, 0.75, None, "Assumed", "1Q26 71.1%、2Q26 74.7%（公司法說）", "3Q26 事業別：未找到（3Q26 法說內容 2026-11-15 搜尋未取得）")
inp("q3_oth", "3Q、4Q26 其他 ÷ 營收", "%", None, 0.02, None, "Derived", "1Q26、2Q26 皆 2.0%（公司）", "—")
inp("q3_gm", "3Q26 毛利率（財報實績）", "%", None, "=Q!E11", None, "Verified", MOPS_IS + "：3Q26 單季營收 5,904,063、毛利 3,641,339 千元（毛利率 61.67%）", "v0.2.5 以前為公司說法 59.4%（" + PK2 + "：3Q26 毛利率回到 1Q26 水準、4Q26 再小升）")
inp("q4_gm", "4Q26 毛利率", "%", None, "=q3_gm", None, "Assumed", "公司 2026-11-16 法說：第四季毛利率與第三季相近（https://udn.com/news/story/7252/9882076）；取 3Q26 實績 61.67%", "v0.2.5 以前 60.0%（以 3Q26 指引 59.4% 小升）")
inp("q4_g", "4Q26 營收季增", "%", 0.10, 0.162, 0.18, "Derived", "公司月營收：11 月 23.13 億、月增 3.64%（FTNN（https://www.ftnn.com.tw/news/603741）），10 月 22.32 億；12 月假設與 11 月相同，全季 68.58 億 ÷ 59.04 億 − 1；高於公司 11 月 16 日法說仍維持的季增 5–10%；前版取指引中點 7.5%；低＝指引上緣、高＝12 月 24.2 億。", "3Q26 實績季增 12.8%，高於指引 0–5%；10 月營收 22.32 億（" + TN10 + "）× 3＝66.96 億，較 3Q26 +13.4%（只列參考，Coord E 節）")
inp("q4_pcsh", "4Q26 探針卡 ÷ 營收", "%", None, 0.75, None, "Assumed", "同 3Q26", "公司：2026 年設備占比與 1Q26 26.9% 差異不大（2H CPO 出貨小）")
inp("q_opx", "4Q26 營業費用季增（v0.2.6 起只用於 4Q）", "%", 0.06, 0.12, 0.18, "Assumed", "營收季增約 16%，費用率約 22%（3Q26 23.1%）；1Q26 1.07 → 2Q26 1.25（+18%）→ 3Q26 1.365（+9.2%；公開資訊觀測站）", "—")
inp("q_nioi", "4Q26 淨利 ÷ 營業利益（v0.2.6 起只用於 4Q）", "x", None, 0.87, None, "Derived", "1H26 2.751 ÷ 3.074＝0.895（公司）；匯兌利益不延續", "3Q26 實績 1.880 ÷ 2.276＝0.826（稅率 20.2%、業外 +0.100；公開資訊觀測站）；前 9 月 0.865")

sec("F. 公司指引、券商預估（只作 Recon 對帳，不作校準）")
inp("cons_eps26", "法人 EPS FY2026", "NT$", None, 64.79, None, "Interested-party", MW + "：法人預估 2026 EPS 64.79、2027 128.95（財訊 2026-10-12）", "口袋學堂 2026-09-08：券商 60.89–70.84（8/17 報告）")
inp("cons_eps27", "法人 EPS FY2027", "NT$", None, 128.95, None, "Interested-party", "同上", "—")
inp("al_eps27", "ALETHEIA EPS FY2027", "NT$", None, 186.5, None, "Interested-party", BN + "：ALETHEIA 2026 至少 78.1、2027 186.5、2028 286.5（數位時代 2026-06-13）", "單一券商")
inp("al_eps28", "ALETHEIA EPS FY2028", "NT$", None, 286.5, None, "Interested-party", "同上", "—")
inp("cons_rev26", "券商營收 FY2026（區間中點）", "NT$B", None, 22.09, None, "Interested-party", PK2 + "：券商 2026 營收 20.38–23.80（8/17 報告）", "—")

sec("G. 價格與市場倍數")
inp("px", "股價（2026-11-04 收盤）", "NT$", None, 4135.0, None, "Verified", "Yahoo Finance 日線收盤 2026-11-04（第三輪修正：全批統一價格日）", "markets/invest_map/data/prices.csv 2026-11-04 同值 4,135（statementdog；cmoney 昨收 4,190 一致）；v0.2.2 為 2026-10-30 收盤 4,610（富邦證券 e 點通）")
inp("pe_ttm", "近 12 月 P/E（玩股網，10-30）", "x", None, 103.64, None, "Interested-party", WG, "—")
inp("fpe", "前瞻 P/E（現價 ÷ 法人 FY2027 EPS）", "x", None, "=px/cons_eps27", None, "Derived", "Bloomberg 前瞻倍數待取（fwd_mult_hist.csv 無 6223）", "—")
inp("cons_feps", "共識前瞻 12 月 EPS（ALETHEIA FY2027、FY2028，年度權重同模型；單一券商）", "NT$", None, "=ntm_w27*al_eps27+(1-ntm_w27)*al_eps28", None, "Derived", "與市場共識目標價同一券商（ALETHEIA）；與本模型 12 個月後前瞻 EPS 同口徑", "賣方共識前瞻 EPS：未找到")
inp("cons_tp", "市場共識目標價（以 ALETHEIA 單一券商代替）", "NT$", None, 10000.0, None, "Interested-party", BN + "：ALETHEIA 目標價 4,000 → 10,000（2026-06-13）", "賣方平均目標價：未找到")

sec("H. 目標價與收斂法參數（黃底；Assumed，Andy 可改）")
TP_KEYS = []
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}（A 順利／B 平平／C 不如預期）", "%", None, w, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%（Val 頁第 0 節列示）")
    TP_KEYS.append(f"tp_w{s}")
inp("tp_g", "PL 延伸期營收年增的收斂目標（情境 B；FY2032；v0.2 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "v0.2 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；本值只決定 FY2030–FY2032 營收收斂路徑（fade_gA／B／C）")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（工作單 2026-10-25 11:53 定 DCF／Comparable 各半）", "—")
inp("fade_gA", "情境 A：FY2032 營收年增收斂目標（tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法", "FY2030 起由 FY2029 年增線性收斂")
inp("fade_gB", "情境 B：FY2032 營收年增收斂目標（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "情境 C：FY2032 營收年增收斂目標（tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("fade_mA", "情境 A：FY2032 淨利率收斂目標（＝情境 A FY2029 淨利率）", "%", None, 0, None, "Derived", "PL 頁情境 A FY2029（公式於建置時連結）", "—")
inp("fade_mB", "情境 B：FY2032 淨利率收斂目標（情境 B FY2029 與其 × 0.8 的中點）", "%", None, 0, None, "Assumed", "十年平均淨利率未找到：工作單規則以 FY2029 × 0.8 代替", "PL 頁情境 B FY2029（公式於建置時連結）")
inp("fade_mC", "情境 C：FY2032 淨利率收斂目標（＝情境 C FY2029 × 0.8）", "%", None, 0, None, "Assumed", "同上（十年平均未找到）", "PL 頁情境 C FY2029（公式於建置時連結）")
TP_KEYS += ["tp_g", "tp_w_dcf", "fade_gA", "fade_gB", "fade_gC", "fade_mA", "fade_mB", "fade_mC"]

URLNAME = {FG1: "2026-05 法說摘要（富果）", FG4: "2026-03 法說摘要（富果）", PK2: "2Q26 財報與法說摘要（口袋學堂 2026-09-08）", TN9: "9 月營收（科技新報 2026-10-08）",
           MW: "財訊 2026-10-12", UDN8: "經濟日報 2026-08-20", BN: "數位時代 2026-06-13（ALETHEIA）", FUBON: "富邦證券 e 點通（6223 日線）", WG: "玩股網本益比河流圖"}
# v0.2：標準版 DCF（無槓桿自由現金流＋WACC；tools/fcff_dcf.py；docs/plan/個股DCF標準規格.md v1.0）。評價日沿用 DCF 基準日 2026-12-31；股價 2026-10-30；資產負債為 2026-06-30（v0.2.2 起；2Q26）
BETA_SRC = "自算產業 β 表（2026-11-05 22:50 計算；Yahoo Finance 含股利調整月收盤價 2021-11～2026-10，60 個月；Andy 2026-11-05 22:55 選定，取代 Damodaran 表）"
DAMO_C = "Damodaran「Country Default Spreads and Risk Premiums」2026-01-05 版（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）"
SA_BS = "stockanalysis.com 旺矽（TPEX:6223）資產負債表，2026-06-30 欄（https://stockanalysis.com/quote/tpex/6223/financials/balance-sheet/；2026-11-05 讀取；資料商轉載合併報表）"
SA_CF = "stockanalysis.com 旺矽現金流量表（https://stockanalysis.com/quote/tpex/6223/financials/cash-flow-statement/；2026-11-05 讀取）"
SA_IS = "stockanalysis.com 旺矽財務摘要（https://stockanalysis.com/quote/tpex/6223/financials/；2026-11-05 讀取）"
NC_BS = "7.783053+(0.035557+1.246529)-(0+0.096142+5+5.050638)-(0.133182+0.361282)-0"
NC_NOTE = "2026-09-30 資產負債表（NT$B；公開資訊觀測站 t164sb03）：現金 7.783＋長期投資 1.282（FVTPL 0.036＋FVOCI 1.247）− 借款（短借 0＋一年內到期長期借款 0.096＋應付公司債面額 5.000＋長期借款 5.051；115 年第三季合併財務報告附註六(十五)、(十六)）− 租賃（0.133＋0.361）− 非控制權益 0"
inp("beta_u", "產業無槓桿 β：自算 半導體測試介面同業中位數，Blume 調整（0.67β＋0.33）", "x", "=beta_u-beta_du", "=0.67*1.407+0.33", "=beta_u+beta_du", "Derived",
    BETA_SRC + "：半導體測試介面同業 5 家（FORM COHU 6223 6515 TPRO.MI），對各自本地大盤（台股對台灣加權指數 ^TWII）迴歸、Hamada 去槓桿、現金修正後中位數 1.407；Blume 調整 0.67 × 1.407＋0.33＝1.273",
    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。低／高（Analogy；第二輪修正起）：β_u ∓ beta_du（0.3）；第二輪修正起改用「半導體測試介面」組（原 半導體測試介面 1.201；industry_beta.md 第二輪修正新增組）")
for _row in FD.in_rows(dict(
        date="2026-12-31（同 DCF 基準日）", ccy="NT$", amt="NT$B", shu="十億股",
        rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取）",
               "FRED DGS10（https://fred.stlouisfed.org/series/DGS10）；與 NVIDIA 模型同值。只用於 Sens「美元口徑折現」（Andy 2026-11-05 23:16：基準維持當地利率＋固定匯率）"),
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=MOPS_BS + "（v0.2.6 起；v0.2.5 以前為 2026-06-30 stockanalysis／富邦 e-Broker）",
                  div=(0, "Verified", "2026-09-30～2026-12-31 無股利發放：FY2025 現金股利每股 22 元已於 2026-08-07 發放（除息 2026-07-09；玩股網除權息表，2026-11-05 讀取；網址見 Sources 頁），已反映在 9 月底現金", "v0.2.5 以前（資產負債表日 6-30）在 stub 期扣 22 × 股數；下一次股利由 dps_tgt 扣；買回無已宣告金額，不扣")),
        rf=(0.0198, "Trading Economics「Taiwan 10Y Bond Yield」：2026-11-04 1.98%（https://tradingeconomics.com/taiwan/government-bond-yield；2026-11-05 讀取）",
            "經濟日報 2026-08-21（https://money.udn.com/money/story/5613/9704659）：Bloomberg 經濟學家預期下半年接近 2%；與台達電模型同值", "無風險利率（台灣 10 年期公債殖利率，2026-11-04）"),
        beta_fixed=("=beta_u_lo*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v))", "=beta_u*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v))", "=beta_u_hi*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v))", "Derived",
                    "自算產業 β：半導體測試介面 同業 5 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對各自本地大盤（台股對台灣加權指數 ^TWII）迴歸，Hamada 去槓桿、現金修正）；以本公司市值 D/E 與稅率重新加槓桿（Hamada：β＝beta_u ×（1＋(1 − tax_w) × D ÷ E），D＝債務＋租賃、E＝現價 × 股數）",
                    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高（Analogy；第二輪修正起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）"),
        crp=(0.0078, "Verified", DAMO_C + "：Taiwan（Moody's Aa3）Country Risk Premium 0.78%", "Andy 2026-11-05 20:45：非美國市場 ERP＝5%＋國家風險溢酬、不設股權成本下限"),
        kd=("=rf+0.01", "Assumed", "台灣 10 年期公債＋1 個百分點（v0.2.9：旺矽 115 年第三季合併財務報告（日正，會計師核閱）附註六(十六) 長期借款利率區間 1.8%～6.3%、附註六(十五) 可轉債主契約有效利率 1.8537%；本值落在區間內，維持）", "負債占資本約 1%，對 WACC 影響可忽略"),
        tax_w=("=((1-1.312/(8.147*0.1942))+0.490471/2.794716+0.665738/3.844268)/3", "Derived",
               "近三年有效稅率平均：FY2024、FY2025＝旺矽 114 年度合併財務報告（日正，會計師查核）合併綜合損益表 所得稅費用 490,471／665,738 千元 ÷ 繼續營業單位稅前淨利 2,794,716／3,844,268 千元（Hist 頁第 6、8 列來源）；FY2023＝" + SA_IS + " 1 − 淨利 1,312 ÷（營收 8,147 × 稅前淨利率 19.42%）（NT$M）",
               "v0.2.10（2026-12-19 Gemini A02-mpi-01）起 FY2024–FY2025 改用財報所得稅費用；v0.2.9 前三年都用 1 − 淨利 ÷ 稅前，含停業單位損益與非控制權益（各約 0.1% 以內）。FY2023 所得稅費用直接數字未取得。NOPAT 各年亦用本稅率（PL 的淨利 ÷ 營業利益 ni_oi 另含業外）"),
        debt=("=0+0.096142+5+5.050638", "Verified", "旺矽 115 年第三季合併財務報告（日正，會計師核閱）資產負債表與附註六(十五)、(十六)：短期借款 0＋一年內到期長期借款 96,142＋應付公司債面額 5,000,000（旺矽六；帳面淨額 4,582,644 為扣除折價 417,356 後，規格 3a 債務用面額）＋長期借款 5,050,638 千元＝10.147 十億元。v0.2.9 起（Gemini G-A01 第 07 批 A01-mpi-01）：原式 0＋4.582644＋5.050638＋0.028718 漏列一年內到期長期借款 96,142、可轉債用帳面，0.028718 為資料商差額（實為可轉債嵌入式衍生負債 29,000，非借款本金）",
              "旺矽六：面額 50 億元、0% 票面、2026-06-15～2031-06-15；轉換價 6,223 元，2026-07-17 除息調整為 6,201.80 元（附註六(十五)；原寫「轉換價格未取得」）；現價遠低於轉換價（深度價外），依規格 3a 列債務面額、不計股數（稀釋 EPS 3Q26 19.02 vs 基本 19.18 含如轉換股數）；分離後主契約有效利率 1.8537%"),
        lease=("=0.133182+0.361282", "Verified", MOPS_BS + "：租賃負債流動 133,182＋非流動 361,282 千元", "2026-06-30：0.145＋0.374（stockanalysis）"),
        cash=(7.783053, "Verified", MOPS_BS + "：現金及約當現金 7,783,053 千元", "2026-06-30：9.880（stockanalysis）；6-30 → 9-30 同時：短期借款 1.35 → 0、長期借款（銀行）約 2.16 → 5.05、8 月發放股利約 2.16、應收 3.00 → 4.03、存貨 6.31 → 8.01"),
        inv=("=0.035557+1.246529", "Verified", MOPS_BS + "：FVTPL－非流動 35,557＋FVOCI－非流動 1,246,529 千元", "2026-06-30：0.912（stockanalysis 長期投資）；帳面計入評價；Sens 測不計"),
        mi=(0, "Verified", MOPS_BS + "：非控制權益 0", "—"),
        dps=("=2.159589/sh_v", "Verified", "旺矽 115 年第三季合併財務報告（日正，會計師核閱）附註六(十八)：115 年 6 月 17 日股東會通過 114 年度（FY2025）盈餘分派股東現金股利 2,159,589 千元（每股 22 元）÷ 評價用股數 sh_v。規格 3a（Andy 2026-12-06 16:11 核可）：最近一次已發放年度現金股利總額 ÷ 評價用股數；v0.2.9 起取代原式（FY2025 發放率 × FY2026 錨點 EPS）",
             SA_IS + "：每股股利 FY2023 7.5、FY2024 16.0、FY2025 22.0 元（113 年度 1,507,698 千元、每股 16 元）"),
        sh=("=0.979813/10", "Verified", MOPS_BS + "：普通股股本 979,813 千元 ÷ 面額 10 元＝97.9813 百萬股（摘要表無庫藏股、預收股本）", "v0.2.5 以前＝Q 頁 FY2026 股數（淨利 ÷ EPS 平均）；不另推未來股數（可轉換公司債轉換稀釋未計）"),
        fc_da=(None, "=(0.46631/8.147+0.47822/10.172+0.66083/13.371)/3", None, "Derived", SA_CF + "：折舊攤銷 FY2023 466.31、FY2024 478.22、FY2025 660.83（NT$M）÷ 營收 8,147／10,172／13,371，近三年平均 5.12%",
               "近 12 月（2026-06）819.26；湖口新廠完工後折舊上升（未另調）"),
        fc_cx=(None, "=(0.31181/8.147+1.229/10.172+3.881/13.371)/3", None, "Derived", SA_CF + "：資本支出 FY2023 311.81、FY2024 1,229、FY2025 3,881（NT$M）÷ 營收＝3.8%、12.1%、29.0%，近三年平均 15.0%（湖口新廠擴產）",
               "近 12 月（2026-06）4,878；Sens 用 fc_cx_d ±1pt"),
        fc_cx_ss=("=fc_da_ss*(1+5*g_tv)", "Assumed", "長期穩態（FY2032）資本支出 ÷ 營收＝折舊 ÷ 營收 ×（1＋5 × g）：設備平均年限約 10 年、以 g 成長時，資本支出 ÷ 折舊約 1＋g × 年限 ÷ 2", "滿足規格「資本支出 ≥ 折舊 ×（1＋g）」；FY2029 起由近期比例線性收斂"),
        fc_wc=(0.35, "=((1.338+2.752-0.56366)/8.147+(2.05+3.477-0.7658)/10.172+(2.411+5.011-1.342)/13.371)/3", 0.50, "Derived",
               SA_BS.replace("，2026-06-30 欄", "") + "：營運資金＝應收帳款＋存貨 − 應付帳款；FY2023 3,526、FY2024 4,761、FY2025 6,080（NT$M）÷ 營收＝43.3%、46.8%、45.5%，平均 45.2%",
               "2026-06-30 7,776（應收 2,995＋存貨 6,312 − 應付 1,531）；Sens 低／高 35%／50%（Assumed）"),
        )):
    rows.append(_row)
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代第一輪的「中位數 × 0.8 再 Blume／中位數未調整」")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 股數 sh_v)", "與 WACC 權重同一口徑；Sens β 案例用")

r = 4; INROW = {}
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): IN.cell(r, j).font = BLUE
    for u_, nm_ in URLNAME.items():
        s1 = s1.replace(u_, nm_); s2 = s2.replace(u_, nm_)
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
    if lo is not None: wb.defined_names[key + "_lo"] = DefinedName(key + "_lo", attr_text=f"In!$D${r}")
    if hi is not None: wb.defined_names[key + "_hi"] = DefinedName(key + "_hi", attr_text=f"In!$F${r}")
    INROW[key] = r; r += 1
for k in TP_KEYS:
    for c in range(1, 10): IN.cell(INROW[k], c).fill = KEY
for col, w in zip("ABCDEFGHI", [12, 58, 10, 9, 11, 9, 18, 70, 70]): IN.column_dimensions[col].width = w
FD.yellow(IN)   # v0.2：標準版 DCF 的判斷參數黃底（Andy 可改）
IN.freeze_panes = "D4"
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- Q：實績與 FY2026 錨點（NT$B） ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績與 FY2026 錨點（十億新台幣；EPS 為新台幣；股數為百萬股）。藍字＝輸入（公司月營收、季報與法說）；黑字＝公式。事業別＝公司法說揭露的探針卡、設備、其他占比 × 營收"
Q["A2"] = "v0.2.6（2026-11-15）：FY2026 錨點＝1–3Q26 財報實績（3Q26 取公開資訊觀測站單季值；2Q26 營收＝前 9 月 − 3Q26 − 1Q26）＋4Q26 假設（營收季增 16.2%＝10、11 月月營收實績、12 月假設持平；毛利率＝3Q26 實績；費用季增 6%；淨利 ÷ 營業利益 0.87）。v0.1：3Q26 只有營收實績、損益依公司說法"
hdr(Q, 3, ["項目", "FY2025A", "1Q26（實績）", "2Q26（實績）", "3Q26（實績）", "4Q26（模型）", "FY2026 錨點", "標記", "來源1（公司）", "來源2／說明"])
S1 = "FY2025、1Q26：公司法說（富果 2026-03、2026-05）；2Q26：口袋學堂 2026-09-08；3Q26：公開資訊觀測站 t164sb04（115 年第 3 季單季）"
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1=S1, s2="—", ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"G{r}"] = ann or f"=SUM(C{r}:F{r})"; Q[f"G{r}"].number_format = fmt
    Q.cell(r, 8, tag); Q.cell(r, 9, s1); Q.cell(r, 10, s2)
qrow(4, "營收", {"B": 13.371181, "C": 3.933, "D": "=15.070517-E4-C4", "E": 5.904063, "F": "=E4*(1+q4_g)"}, tag="Verified／Interested-party（4Q）", s2="FY2025 13.371181（114 年度查核財報；v0.2.9 前為法說摘要 13.377）；1H26 9.166（2Q26＝財報前 9 月 15.070517 − 3Q26 − 1Q26＝5.2335）；3Q26 單季 5.904063（公開資訊觀測站）；前 9 月月營收 15.068（+58.0%）")
qrow(5, "探針卡", {"B": "=B4*0.738", "C": "=C4*0.711", "D": "=D4*0.747", "E": "=E4*q3_pcsh", "F": "=F4*q4_pcsh"}, tag="Derived（占比 × 營收）", s2="占比：FY2025 73.8%（富果；口袋學堂另載 72.2%）、1Q26 71.1%、2Q26 74.7%")
qrow(6, "  AI／HPC 探針卡（VPC、MEMS；命題子列）", {"B": "=B5*ai_sh25", "C": "=C5*ai_sh26", "D": "=D5*ai_sh26", "E": "=E5*ai_sh26", "F": "=F5*ai_sh26"}, tag="Assumed（占比）", s2="AI 占比公司未揭露")
qrow(7, "  其他探針卡（CPC 等）", {c: f"={c}5-{c}6" for c in "BCDEF"}, tag="Derived", s1="—")
qrow(8, "設備", {"B": "=B4*0.246", "C": "=C4*0.269", "D": "=D4*0.233", "E": "=E4*(1-q3_pcsh-q3_oth)", "F": "=F4*(1-q4_pcsh-q3_oth)"}, tag="Derived（占比 × 營收）", s2="占比：FY2025 24.6%、1Q26 26.9%、2Q26 23.3%（含 AST、溫控、光電）")
qrow(9, "其他", {"B": "=B4-B5-B8", "C": "=C4*0.020", "D": "=D4-D5-D8", "E": "=E4*q3_oth", "F": "=F4*q3_oth"}, tag="Derived", s2="FY2025 約 1.6%、1Q26 2.0%")
qrow(10, "毛利", {"B": 7.427809, "C": 2.338, "D": "=D4*0.5837", "E": 3.641339, "F": "=F4*q4_gm"}, tag="Verified", s2="FY2025 7,427,809 千元（旺矽 114 年度合併財務報告（日正，會計師查核）合併綜合損益表；v0.2.9 起，原用高盛毛利率 57.4%）；2Q26 58.37%（公司）")
qrow(11, "毛利率", {c: f"={c}10/{c}4" for c in "BCDEFG"}, fmt="0.00%", ann="", tag="Derived", s1="—")
qrow(12, "營業費用（毛利 − 營業利益）", {"B": "=B10-B13", "C": "=C10-C13", "D": "=D10-D13", "E": "=E10-E13", "F": "=E12*(1+q_opx)"}, tag="Derived", s1="—", s2="FY2025 營業利益 3,774,540 千元（旺矽 114 年度合併財務報告（日正，會計師查核）合併綜合損益表）")
qrow(13, "營業利益", {"B": 3.77454, "C": 1.273, "D": 1.801, "E": 2.276298, "F": "=F10-F12"}, tag="Verified／Derived")
qrow(14, "淨利 ÷ 營業利益", {"C": "=C15/C13", "D": "=D15/D13", "E": "=E15/E13", "F": "=q_nioi", "G": "=G15/G13"}, fmt="0.000", ann="", tag="Derived", s1="—")
qrow(15, "歸屬母公司淨利", {"B": 3.176648, "C": 1.227, "D": 1.524, "E": 1.879608, "F": "=F13*F14"}, tag="Verified", s2="FY2025 3,176,648 千元（114 年度查核財報；v0.2.9 前為富果摘要 3.18）；1H26 2.751")
qrow(16, "股數（百萬股）", {"B": "=B15/B18*1000", "C": "=C15/C18*1000", "D": "=D15/D18*1000", "E": "=E15/E18*1000", "F": "=E16"}, fmt="#,##0.00", ann="=AVERAGE(C16:F16)", tag="Derived", s1="淨利 ÷ 公司揭露 EPS")
qrow(17, "EPS", {c: f"={c}15/{c}16*1000" for c in "BCDEF"}, fmt="0.00", ann="=SUM(C17:F17)", tag="Derived", s1="淨利 ÷ 股數；FY2026＝四季加總")
qrow(18, "  公司揭露 EPS", {"B": 33.49, "C": 12.53, "D": 15.55, "E": 19.18}, fmt="0.00", ann="", tag="Verified", s2="1H26 28.08；4Q25 9.81；3Q26 基本 19.18、稀釋 19.02（前 9 月基本 47.26、稀釋 46.83；公開資訊觀測站）")
Q.cell(20, 1, "FY2026 錨點的檢查（參考；校準未使用券商數字）").font = BOLD
checks = [("FY2026 營收年增", "=G4/B4-1", "0.0%"), ("3Q26 營收季增（指引 0–5%）", "=E4/D4-1", "0.0%"), ("FY2026 探針卡年增", "=G5/B5-1", "0.0%"), ("FY2026 設備年增", "=G8/B8-1", "0.0%"),
          ("FY2026 營收 ÷ 券商區間中點 − 1", "=G4/cons_rev26-1", "0.0%"), ("1H26 EPS 自算 − 公司 28.08（應約 0）", "=C17+D17-28.08", "0.000"),
          ("檢查：1–3Q26 歸屬淨利 自算 − 財報 4.630907（應約 0）", "=C15+D15+E15-4.630907", "0.000"), ("檢查：1–3Q26 營業利益 自算 − 財報 5.351159（應約 0）", "=C13+D13+E13-5.351159", "0.000")]
for i, (lab, f, fm) in enumerate(checks, 21):
    Q.cell(i, 1, lab); Q[f"B{i}"] = f; Q[f"B{i}"].number_format = fm
for nm, rr in (("rev", 4), ("pc", 5), ("ai", 6), ("npc", 7), ("eq", 8), ("oth", 9), ("gp", 10), ("opx", 12), ("oi", 13), ("ni", 15), ("sh", 16), ("eps", 17)):
    defname(f"a25_{nm}", f"Q!$B${rr}"); defname(f"a26_{nm}", f"Q!$G${rr}")
Q.column_dimensions["A"].width = 62
for c in "BCDEFG": Q.column_dimensions[c].width = 14
Q.column_dimensions["H"].width = 26; Q.column_dimensions["I"].width = 60; Q.column_dimensions["J"].width = 60
Q.freeze_panes = "B4"

# ---------------- 引擎：一個情境的完整推導（PL 與 Sens 共用） ----------------
FYS = (2025, 2026, 2027, 2028, 2029); FC = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G", 2030: "H", 2031: "I", 2032: "J"}
FADE = (2030, 2031, 2032); FADEFILL = PatternFill("solid", fgColor="E7E6E6")
BU = (2026, 2027, 2028, 2029); F3 = (2027, 2028, 2029)
DEFP = dict(scn="A", mf="1", exnv="ex_nv", rel="rel{y}_{s}", gct="g_ct", gna="g_nonai", dnpc="d_npc", kcpo="k_cpo", cpo="cpo_{s}_{y}",
            eqk="eqk{y}_{s}", ai26="a26_ai", npc26="a26_npc", gm27="gm27_{s}", gmL="gmL_{s}", gmadj="gm_adj", phi="phi", nioi="ni_oi", fg="fade_g{s}", fm="fade_m{s}")
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and P["mf"] == "1" and s != "A":   # 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 於 CY2027 起加速器顆數 × wta（＝另一側讀數比值）；情境 A 不縮放
        P["mf"] = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
    p = lambda k, y=None: P[k].format(y=(y % 100 if y else ""), s=s)
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"]); r += 1
    def row(key, label, unit, fs, fmt="#,##0.000", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for col, f in fs.items():
            ws[f"{col}{r}"] = f; ws[f"{col}{r}"].number_format = fmt
        ws.cell(r, 11, note); R[key] = r; r += 1
    def sec_(t):
        nonlocal r
        ws.cell(r, 1, t).font = BOLD; r += 1
    um = lambda y: {2026: "", 2027: "", 2028: f"*um28_{s}", 2029: f"*um29_{s}"}[y]
    sec_("A. AI 加速器 → 晶圓測試量 → AI／HPC 探針卡（D 欄＝FY2026 校準年）")
    row("units", "AI 加速器顆數（含情境係數）", "百萬顆", {FC[y]: f"=units_{y % 100}{um(y)}" + ("" if y == 2026 else f"*{P['mf'][y] if isinstance(P['mf'], dict) else P['mf']}") for y in BU}, "0.00")   # v0.13：mf 可為年別 dict（Wattonomics 錨定）
    row("k", "每顆加權係數（測試時間 × 旺矽曝險）", "x", {FC[y]: f"={P['exnv']}*nvtt_{y % 100}+astt_{y % 100}" for y in BU}, "0.000", note="NVIDIA 部分 × ex_nv＋ASIC 與 AMD 部分（Siliconomics 測試時間係數）")
    row("w", "晶圓測試量指數（2026＝1）", "x", {FC[y]: f"={FC[y]}{R['units']}*{FC[y]}{R['k']}/($D{R['units']}*$D{R['k']})" for y in BU}, "0.000")
    row("rel", "旺矽份額與價格相對值（2026＝1）", "x", {"D": "=1", **{FC[y]: f"={p('rel', y)}" for y in F3}}, "0.00")
    row("ct", "每顆探針卡內容指數（2026＝1）", "x", {"D": "=1", **{FC[y]: f"=(1+{P['gct']})^{y - 2026}" for y in F3}}, "0.000")
    sec_("B. 營收分部（十億新台幣）")
    row("ai", "  AI／HPC 探針卡（VPC、MEMS；命題子列）", "NT$B", {"C": "=a25_ai", "D": f"={P['ai26']}", **{FC[y]: f"=$D{r}*{FC[y]}{R['w']}*{FC[y]}{R['rel']}*{FC[y]}{R['ct']}" for y in F3}},
        note="FY2027 起＝FY2026 × 晶圓測試量指數 × 份額與價格相對值 × 內容指數")
    row("npc", "  其他探針卡（CPC 等）", "NT$B", {"C": "=a25_npc", "D": f"={P['npc26']}", **{FC[y]: f"={FC[y - 1]}{r}*(1+{P['gna']}+{P['dnpc']})" for y in F3}}, note="非 AI SoC 市場年增（Siliconomics）＋超額成長")
    row("pc", "探針卡", "NT$B", {FC[y]: f"={FC[y]}{R['ai']}+{FC[y]}{R['npc']}" for y in FYS})
    row("cpoeq", "  CPO 測試設備", "NT$B", {"D": f"={P['kcpo']}*cpo_A_26/cpo_A_27", **{FC[y]: f"={P['kcpo']}*{p('cpo', y)}/cpo_A_27" for y in F3}},
        note="2027 情境 A＝k_cpo；依 Siliconomics 同字母 CPO 滲透率縮放")
    row("beq", "  設備（不含 CPO：AST、溫控、其他光電）", "NT$B", {"C": "=a25_eq", "D": f"=a26_eq-D{r - 1}", "E": f"=D{r}*semi_27",
        **{FC[y]: f"=$E{r}*{p('eqk', y)}" for y in (2028, 2029)}}, note="FY2027＝FY2026 × SEMI 測試設備成長；FY2028–29＝FY2027 × 設備情境係數（Siliconomics）")
    row("eq", "設備", "NT$B", {"C": "=a25_eq", **{FC[y]: f"={FC[y]}{R['cpoeq']}+{FC[y]}{R['beq']}" for y in BU}})
    row("oth", "其他", "NT$B", {"C": "=a25_oth", "D": "=a26_oth", **{FC[y]: f"={FC[y - 1]}{r}*(1+g_oth)" for y in F3}})
    row("rev", "營收", "NT$B", {FC[y]: f"={FC[y]}{R['pc']}+{FC[y]}{R['eq']}+{FC[y]}{R['oth']}" for y in FYS})
    row("g", "營收年增", "%", {FC[y]: f"={FC[y]}{R['rev']}/{FC[y - 1]}{R['rev']}-1" for y in FYS[1:]}, "0.0%")
    row("aish", "AI／HPC 探針卡 ÷ 營收", "%", {FC[y]: f"={FC[y]}{R['ai']}/{FC[y]}{R['rev']}" for y in FYS}, "0.0%")
    row("pcsh", "探針卡 ÷ 營收", "%", {FC[y]: f"={FC[y]}{R['pc']}/{FC[y]}{R['rev']}" for y in FYS}, "0.0%")
    sec_("C. 毛利與損益")
    row("gm", "毛利率", "%", {"C": "=a25_gp/a25_rev", "D": "=a26_gp/a26_rev", "E": f"={p('gm27')}+{P['gmadj']}", **{FC[y]: f"={p('gmL')}+{P['gmadj']}" for y in (2028, 2029)}}, "0.00%")
    row("gp", "毛利", "NT$B", {FC[y]: f"={FC[y]}{R['rev']}*{FC[y]}{R['gm']}" for y in FYS})
    row("opx", "營業費用", "NT$B", {"D": "=a26_opx", **{FC[y]: f"={FC[y - 1]}{r}*(1+{P['phi']}*{FC[y]}{R['g']})" for y in F3}}, note="FY2025 營業利益未找到，自 FY2026 起")
    row("oi", "營業利益", "NT$B", {FC[y]: f"={FC[y]}{R['gp']}-{FC[y]}{R['opx']}" for y in BU})
    row("oim", "營業利益率", "%", {FC[y]: f"={FC[y]}{R['oi']}/{FC[y]}{R['rev']}" for y in BU}, "0.00%")
    row("ni", "歸屬母公司淨利", "NT$B", {"C": "=a25_ni", "D": "=a26_ni", **{FC[y]: f"={FC[y]}{R['oi']}*{P['nioi']}" for y in F3}})
    row("shr", "股數", "百萬股", {"C": "=a25_sh", "D": "=a26_sh", **{FC[y]: f"={FC[y - 1]}{r}*(1+sh_g)" for y in F3}}, "#,##0.00")
    row("eps", "EPS", "NT$", {"C": "=a25_eps", "D": "=a26_eps", **{FC[y]: f"={FC[y]}{R['ni']}/{FC[y]}{R['shr']}*1000" for y in F3}}, "0.00")
    row("epsg", "EPS 年增", "%", {FC[y]: f"={FC[y]}{R['eps']}/{FC[y - 1]}{R['eps']}-1" for y in FYS[1:]}, "0.0%")
    row("nim", "淨利率（歸屬母公司淨利 ÷ 營收）", "%", {FC[y]: f"={FC[y]}{R['ni']}/{FC[y]}{R['rev']}" for y in FYS}, "0.00%")
    for y in FADE:
        c, pc, k = FC[y], FC[y - 1], y - 2029
        ws[f"{c}{R['g']}"] = f"=$G{R['g']}+({p('fg')}-$G{R['g']})*{k}/3"
        ws[f"{c}{R['rev']}"] = f"={pc}{R['rev']}*(1+{c}{R['g']})"
        ws[f"{c}{R['nim']}"] = f"=$G{R['nim']}+({p('fm')}-$G{R['nim']})*{k}/3"
        ws[f"{c}{R['ni']}"] = f"={c}{R['rev']}*{c}{R['nim']}"
        ws[f"{c}{R['shr']}"] = f"={pc}{R['shr']}*(1+sh_g)"
        ws[f"{c}{R['eps']}"] = f"={c}{R['ni']}/{c}{R['shr']}*1000"
        ws[f"{c}{R['epsg']}"] = f"={c}{R['eps']}/{pc}{R['eps']}-1"
        for key, fm in (("g", "0.0%"), ("rev", "#,##0.000"), ("nim", "0.00%"), ("ni", "#,##0.000"), ("shr", "#,##0.00"), ("eps", "0.00"), ("epsg", "0.0%")):
            ws[f"{c}{R[key]}"].number_format = fm; ws[f"{c}{R[key]}"].fill = FADEFILL
    ws.cell(R["rev"], 11, "FY2030 起為收斂法：營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m（FY2032 達到），非驅動因子推導")
    R["end"] = r
    return R

# ---------------- PL ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — 旺矽損益（十億新台幣；EPS 新台幣；歸屬母公司）。FY2025A 實績、FY2026 錨點（1–3Q26 財報實績＋4Q26 假設；三情境相同），FY2027 起為模型。FY(t)＝CY(t)。三情境各一個完整推導區塊（本頁下方），頂端為摘要"
PB = {}; r0 = 70
SCN_T = {"A": "情境 A：顆數基準；份額與價格相對值 1.05／1.08／1.10；毛利率 60.0%／61.0%；CPO 與設備依 Siliconomics 情境 A",
         "B": UMT("情境 B：CY2028 顆數 ×{28}、CY2029 ×{29}；相對值 1.00；毛利率 59.5%；設備 2028 持平"),
         "C": "情境 C：CY2028–29 顆數 ×0.6；相對值 0.92／0.88／0.85；毛利率 58.0%／56.5%；設備 2028 下滑兩成"}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s)
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"])
sr = 4; SUMR = {}
SUMK = (("rev", "營收", "NT$B", "#,##0.00"), ("g", "  營收年增", "%", "0.0%"), ("pc", "  探針卡", "NT$B", "#,##0.00"), ("ai", "    AI／HPC 探針卡", "NT$B", "#,##0.00"),
        ("aish", "    AI／HPC 探針卡 ÷ 營收", "%", "0.0%"), ("eq", "  設備", "NT$B", "#,##0.00"), ("cpoeq", "    CPO 測試設備", "NT$B", "#,##0.00"),
        ("gm", "毛利率", "%", "0.00%"), ("oim", "營業利益率", "%", "0.00%"), ("ni", "歸屬母公司淨利", "NT$B", "#,##0.00"), ("nim", "  淨利率", "%", "0.00%"),
        ("eps", "EPS", "NT$", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%"))
LONGK = ("rev", "g", "ni", "nim", "eps", "epsg")
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in SUMK:
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in FYS + (FADE if key in LONGK else ()):
            if key in ("g", "epsg") and y == 2025: continue
            if key in ("oim",) and y == 2025: continue
            if key == "cpoeq" and y == 2025: continue
            PL[f"{FC[y]}{sr}"] = f"={FC[y]}{PB[s][key]}"; PL[f"{FC[y]}{sr}"].number_format = fmt
            if y in FADE: PL[f"{FC[y]}{sr}"].fill = FADEFILL
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
IN.cell(INROW["fade_mA"], 5, f"=PL!G{SUMR[('A', 'nim')]}")
IN.cell(INROW["fade_mB"], 5, f"=(PL!G{SUMR[('B', 'nim')]}+PL!G{SUMR[('B', 'nim')]}*0.8)/2")
IN.cell(INROW["fade_mC"], 5, f"=PL!G{SUMR[('C', 'nim')]}*0.8")
for k in ("fade_mA", "fade_mB", "fade_mC"): IN.cell(INROW[k], 5).font = Font(color="000000")
PL.cell(sr, 1, "核對（應為 0）：FY2026 模型 − 錨點").font = BOLD; sr += 1
CHK = []
for lab, f in (("  三情境：營收差（NT$B）", "+".join(f"ABS(D{PB[s]['rev']}-a26_rev)" for s in SC)),
               ("  三情境：EPS 差（NT$）", "+".join(f"ABS(D{PB[s]['eps']}-a26_eps)" for s in SC)),
               ("  情境 A：AI＋其他探針卡 − Q 頁探針卡（NT$B）", f"D{PB['A']['ai']}+D{PB['A']['npc']}-a26_pc")):
    PL.cell(sr, 1, lab); PL[f"D{sr}"] = "=" + f; PL[f"D{sr}"].number_format = "0.0000"; CHK.append(sr); sr += 1
assert sr < 70, sr
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 10; PL.column_dimensions["K"].width = 70
for c in "CDEFGHIJ": PL.column_dimensions[c].width = 13
PL.cell(2, 1, "灰底＝FY2030–FY2032 收斂法（上游只到 2029）：營收年增線性收斂到 fade_g、淨利率線性收斂到 fade_m（In 頁 H 節），非驅動因子推導")

# ---------------- Units：AI 加速器 → 晶圓測試量 → AI 探針卡 ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — AI 加速器顆數（Siliconomics）× 每顆測試時間 → 晶圓測試量 → 旺矽 AI／HPC 探針卡（情境 A）。SoC 測試機市場（Advantest 模型情境 A）只作 Recon"
A_ = PB["A"]; cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ur = 4; UR = {}
for key, lab, unit, f, fmt, note in (
        ("units", "AI 加速器顆數（情境 A）", "百萬顆", lambda y: f"=PL!{FC[y]}{A_['units']}", "0.00", "Siliconomics（台積電、日月光、京元電模型同一份）"),
        ("k", "每顆加權係數（測試時間 × 曝險）", "x", lambda y: f"=PL!{FC[y]}{A_['k']}", "0.000", "Siliconomics ts_tt_*；曝險為本模型 Assumed"),
        ("w", "晶圓測試量指數（2026＝1）", "x", lambda y: f"=PL!{FC[y]}{A_['w']}", "0.000", "顆數 × 係數"),
        ("rel", "份額與價格相對值", "x", lambda y: f"=PL!{FC[y]}{A_['rel']}", "0.00", "Assumed（情境 A）"),
        ("ct", "每顆探針卡內容指數", "x", lambda y: f"=PL!{FC[y]}{A_['ct']}", "0.000", "Assumed"),
        ("ai", "旺矽 AI／HPC 探針卡營收", "NT$B", lambda y: f"=PL!{FC[y]}{A_['ai']}", "0.00", "FY2026 × 指數 × 相對值 × 內容"),
        ("pu", "每顆加速器的旺矽 AI 探針卡營收", "NT$／顆", lambda y: f"=PL!{FC[y]}{A_['ai']}/PL!{FC[y]}{A_['units']}*1000", "#,##0", "十億元 ÷ 百萬顆 × 1,000"),
        ("soc", "SoC 測試機市場（Advantest 模型情境 A；Siliconomics 只給基準）", "US$B", lambda y: SOC["A"][y - 2025], "0.00", "Siliconomics 推導值（唯讀）"),
        ("aig", "旺矽 AI 探針卡年增", "%", lambda y: f"={cyc(y)}{{ai}}/{chr(ord(cyc(y)) - 1)}{{ai}}-1" if y > 2026 else None, "0.0%", "對照下列 SoC 測試機市場年增"),
        ("socg", "SoC 測試機市場年增", "%", lambda y: f"={cyc(y)}{{soc}}/{chr(ord(cyc(y)) - 1)}{{soc}}-1" if y > 2026 else SOC["A"][1] / SOC["A"][0] - 1, "0.0%", "測試機（設備）與探針卡（耗材）同受晶圓測試量驅動")):
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    UR[key] = ur
    for y in BU:
        fx_ = f(y)
        if fx_ is None: continue
        if isinstance(fx_, str):
            fx_ = fx_.replace("{ai}", str(UR.get("ai", 0))).replace("{soc}", str(UR.get("soc", 0)))
        UN[f"{cyc(y)}{ur}"] = fx_; UN[f"{cyc(y)}{ur}"].number_format = fmt
        if key in ("soc",) or (key == "socg" and y == 2026): UN[f"{cyc(y)}{ur}"].font = BLUE
    UN.cell(ur, 7, note); ur += 1
ur += 1
UN.cell(ur, 1, "讀法：AI／HPC 探針卡 FY2026 以 AI 占探針卡六成（Assumed）校準，不是公司揭露數字；晶圓測試量用 Siliconomics 的每顆測試時間係數加權，NVIDIA 部分再乘旺矽曝險 ex_nv。份額與價格相對值是 Assumed，只有相對變化影響 FY2027 起的營收。").font = BOLD
UN_NOTE = ur
UN.column_dimensions["A"].width = 52; UN.column_dimensions["B"].width = 12
for c in "CDEF": UN.column_dimensions[c].width = 13
UN.column_dimensions["G"].width = 56

OBS_MPI = [
    "目標價 NT$2,641（DCF 1,995、Comparable 3,288 各半），比現價 4,610（2026-10-30）低 42.7%，級距 −25%～−50%，投資建議放空。Comparable 單獨為 −28.7%。",
    "（v0.1 撰寫，數字為舊股東現金流 DCF；v0.2 以 README 展示層重點為準）上檔空間低於 −25% 的主因是 EPS，不是倍數：本模型 12 個月後前瞻 EPS 108.4 比 ALETHEIA 同口徑 269.8 低 59.8%（FY2027 情境 B 102.3 也比法人 128.95 低 21%），而 ALETHEIA 目標價 10,000 隱含 37.1 倍、只比同業中位數 30.3 倍高 22%；現價 ÷ FY2027 EPS 42.3／45.1／49.9 倍（A／B／C），情境 B 的 FY2028 EPS 只比 FY2027 多 3%（顆數 ×0.8）。",
    "（v0.1 撰寫，敏感度數字為舊 DCF）AI／HPC 探針卡 FY2027 需較 FY2026 成長 85%／77%／63%（A／B／C；晶圓測試量指數 1.68 × 份額與價格相對值 × 內容），已高於公司「2027 產能增幅不低於 2026 約五成」的計畫，產能是上檔的瓶頸；最敏感的是 AI 部署 ±20%（加權目標價 ±12.4%）與每顆內容成長（−7.1%／+7.8%）。下一個檢驗點是 3Q26 財報與法說（約 11 月中）的毛利率是否回到 59.4%，以及 10 月營收（11-10 前）。",
]
# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（新台幣）。結論用「現價 ÷ FY2027、FY2028 EPS（模型）」；目標價＝DCF 與 Comparable 加權（第 0 節）；十年 P/E 規則值（第 3 節，年底落後 P/E）只作參考"
V["A2"] = "循環位置：旺矽以探針卡（耗材）為主、設備約占四分之一，不套設備市場見頂年；比照京元電，以本模型營收最高的會計年度為見頂年（FY(t)＝CY(t)）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
O = 51
V.cell(O, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, O + 1, ["項目", "A", "B", "C", "說明"])
V.cell(O + 2, 1, "現價（2026-11-04 收盤）"); V[f"B{O + 2}"] = "=px"; V[f"B{O + 2}"].number_format = "0.00"
for k, y, lab in ((3, 2026, "現價 ÷ FY2026 EPS（錨點）"), (4, 2027, "現價 ÷ FY2027 EPS（模型）"), (5, 2028, "現價 ÷ FY2028 EPS（模型）"), (6, 2029, "現價 ÷ FY2029 EPS（模型）")):
    V.cell(O + k, 1, lab)
    for j, s in enumerate(SC):
        c = "BCD"[j]; V[f"{c}{O + k}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{O + k}"].number_format = "0.0"
V.cell(O + 7, 1, "未來 12 月 EPS（模型 B）≈ 0.2 × FY2026＋0.8 × FY2027"); V[f"B{O + 7}"] = f"=0.2*PL!D{SUMR[('B', 'eps')]}+0.8*PL!E{SUMR[('B', 'eps')]}"; V[f"B{O + 7}"].number_format = "0.00"
V.cell(O + 8, 1, "  現價 ÷ 未來 12 月 EPS（模型 B）"); V[f"B{O + 8}"] = f"=px/B{O + 7}"; V[f"B{O + 8}"].number_format = "0.0"
V.cell(O + 9, 1, "近 12 月 P/E（玩股網，10-30）"); V[f"B{O + 9}"] = "=pe_ttm"; V[f"B{O + 9}"].number_format = "0.0"
V.cell(O + 10, 1, "前瞻 P/E（現價 ÷ 法人 FY2027 EPS）"); V[f"B{O + 10}"] = "=fpe"; V[f"B{O + 10}"].number_format = "0.0"
V[f"E{O + 3}"] = "FY2026 三情境相同（錨點）"; V[f"E{O + 4}"] = "FY2027 三情境只差份額與價格相對值、毛利率與 CPO 滲透率"
CY0 = O + 12
V.cell(CY0, 1, "2. 循環位置（本模型營收最高年；FY(t)＝CY(t)）").font = BOLD
hdr(V, CY0 + 1, ["情境", "營收最高年（FY2026–FY2029）", "FY2027 判定", "規則倍數（P/E）", "見頂年是否未知", "說明"])
CYR = {}
for i, s in enumerate(SC, CY0 + 2):
    rr = f"PL!D{PB[s]['rev']}:G{PB[s]['rev']}"
    V.cell(i, 1, s); CYR[s] = i
    V.cell(i, 2, f"=INDEX({{2026,2027,2028,2029}},MATCH(MAX({rr}),{rr},0))")
    V.cell(i, 3, '=IF(B{0}=2029,"中段",'.format(i) + CP.excel_rule("2027", f"B{i}") + ")")
    V.cell(i, 4, f'=IF(C{i}="見頂",pe_peak,IF(C{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 5, f'=IF(B{i}=2029,"是：營收到觀測期末仍在增加","否")')
    V.cell(i, 6, "tools/cycle_position.py excel_rule；本模型營收最高年取代設備市場見頂年（比照京元電）" if s == "A" else "同上")
R30 = CY0 + 6
V.cell(R30, 1, "3. 規則值隱含股價（新台幣；約 FY2027 年底，未折現）＝ FY2027 EPS × 規則倍數").font = BOLD
hdr(V, R30 + 1, ["情境", "FY2027 EPS", "（同左）", "規則倍數", "隱含股價", "相對現價", "現價 ÷ FY2027 EPS"])
VAL = {}
for j, s in enumerate(SC):
    i = R30 + 2 + j
    V.cell(i, 1, s)
    V.cell(i, 2, f"=PL!E{SUMR[(s, 'eps')]}").number_format = "0.00"
    V.cell(i, 3, f"=B{i}").number_format = "0.00"
    V.cell(i, 4, f"=D{CYR[s]}").number_format = "0.0"
    V.cell(i, 5, f"=C{i}*D{i}").number_format = "0.00"
    V.cell(i, 6, f"=E{i}/px-1").number_format = "0%"
    V.cell(i, 7, f"=px/C{i}").number_format = "0.0"
    for c in range(1, 8): V.cell(i, c).fill = KEY
    VAL[s] = i
W0 = R30 + 6
V.cell(W0, 1, "4. What must be true：FY2027 年底價 ＝ 現價 ×（1＋報酬）所需的倍數（FY2028 EPS；約 2027 年底的價格看下一年 EPS）").font = BOLD
hdr(V, W0 + 1, ["FY2027 年底價 ÷ 現價", "所需倍數（÷ FY2028 EPS，A）", "所需倍數（÷ FY2028 EPS，B）", "所需倍數（÷ FY2028 EPS，C）", "對照：十年中位數"])
vr = W0 + 2
for x in (1.0, 1.1, 1.21, 1.5, 2.0):
    V.cell(vr, 1, x).font = BLUE; V.cell(vr, 1).number_format = "0.00"
    for j, s in enumerate(SC):
        V.cell(vr, 2 + j, f"=px*A{vr}/PL!F{SUMR[(s, 'eps')]}").number_format = "0.0"
    V.cell(vr, 5, "=pe_mid").number_format = "0.0"
    vr += 1
V.cell(vr, 1, "讀法：1.00＝價格不變、1.21＝一年約 21%。所需倍數低於歷史中位數時，現價相對便宜；倍數是否合理，另看前瞻 P/E 歷史（Bloomberg，Val 第 0.5 節）。本版未做先驗，無 Andy 合理 P/E 對照。")
WMT_NOTE = vr
PE_MT = [None, None, None, None, None, "=116.5/6.38", "=112.5/12.67", "=217.5/13.55", "=926/19.76", "=2250/31.01"]
T10 = vr + 2
V.cell(T10, 1, "5. 十年 P/E（2021–2025 年底；2016–2020 未找到；單一來源，分位排名用；無負值或 >200 需剔除）").font = BOLD
hdr(V, T10 + 1, ["年底", "採用 P/E", "玩股網（12 月收盤 ÷ 近四季 EPS）", "（第二來源：未找到）"])
RB0 = T10 + 16
for i, y in enumerate(range(2016, 2026)):
    rr = T10 + 2 + i
    V.cell(rr, 1, str(y))
    V.cell(rr, 2, f'=IF(ISNUMBER(C{rr}),C{rr},"")').number_format = "0.00"
    V.cell(rr, 3, f'=IF(ISNUMBER(B{RB0 + 5 + i}),B{RB0 + 5 + i},"")').number_format = "0.00"
PE10 = f"$B${T10 + 2}:$B${T10 + 11}"
V.cell(T10 + 12, 1, "年數"); V[f"B{T10 + 12}"] = f"=COUNT({PE10})"
block_end = VR.add_rule_block(V, RB0, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "玩股網（12 月收盤 ÷ 近四季 EPS）", "vals": PE_MT, "tag": "Interested-party（資料商；2021–2025 共 5 年，本模型以頁面 12 月收盤與近四季 EPS 換算；2016–2020 未找到）"}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（B）", "basis": f"=C{VAL['B']}"}]}],
    "0.00", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年底 P/E 依循環位置取分位。旺矽只取得 2021–2025 五年，且 2024–2025 年為 AI 重新評價期（47x、73x），分位偏高；玩股網的近四季 EPS 與公司年度 EPS 口徑不同（2025 31.01 vs 33.49）。")
assert V.cell(RB0 + 5, 1).value == "2016" and V.cell(RB0 + 14, 1).value == "2025"
rule_rows = [rw for rw in range(RB0, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")

YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
V.cell(4, 1, "0. 目標價").font = BOLD
T = {}
def tset(r, key, label, fs, fmt, note=""):
    V.cell(r, 1, label); T[key] = r
    for c, f in zip("BCD", fs):
        if f is None: continue
        V[f"{c}{r}"] = f; V[f"{c}{r}"].number_format = fmt
    if note: V[f"E{r}"] = note
# v0.2：0.1 節改為標準版 DCF（FCFF＋WACC）摘要（tools/fcff_dcf.py），明細在 DCF 頁；原 0.1 節占第 5–24 列，摘要 18 列（第 5–22 列），0.2 節起位置不變
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = ("DCF — 標準版（v0.2）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例；FY2027 起整年）；"
              "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py；規格 docs/plan/個股DCF標準規格.md v1.0")
DCFW["A2"] = ("EBIT：FY2027–FY2029 取 PL 推導區塊「營業利益」；FY2030–FY2032（收斂法只有淨利）由淨利還原：EBIT＝淨利 ÷ ni_oi（淨利 ÷ 營業利益，與 PL 同口徑）。"
              "NOPAT＝EBIT ×（1 − tax_w）；業外收益不進 NOPAT，現金與長期投資另在評價時加入。"
              "折舊攤銷、資本支出（湖口新廠擴產期）、營運資金：近三年實績占營收比例（In 頁 fc_da、fc_cx、fc_wc），FY2029 起資本支出比例線性收斂到 FY2032 穩態 fc_cx_ss。v0.2.2：淨現金由資產負債表日 2026-06-30 滾到評價日（＋各情境 FY2027 FCFF × stub_frac − 已宣告股利；Val 0.1 節）。"
              "Sens 頁每個案例（三情境）另有一組 FCFF 明細（本頁下方），與基準同式。")
FY_X = list(range(2027, 2033))
def dpaths(blocks, pre, tag, nioi="ni_oi"):
    eb = lambda B, y: f"{pre}{FC[y]}{B['oi']}" if y <= 2029 else f"={pre}{FC[y]}{B['ni']}/{nioi}"
    return [dict(name=f"{tag}{s_}", label=(SCN_T[s_] if not tag else f"{tag}｜情境 {s_}"), rev={y: f"{pre}{FC[y]}{blocks[s_]['rev']}" for y in FY_X}, rev0=f"{pre}{FC[2026]}{blocks[s_]['rev']}",
                 ebit={y: eb(blocks[s_], y) for y in FY_X}, tax={y: "tax_w" for y in FY_X}, ebit_note=f"FY2030 起＝淨利 ÷ {nioi}",
                 # 第三輪修正（fixes_round3 第 2、25 項）：stub 期（2026-07-01～12-31）FCFF＝含 stub 期的會計年度 FY2026（日曆年）FCFF × stub_frac（同一區塊），不用 FY2027 全年
                 stub_fcff="Q!$F$13*(1-tax_w)+Q!$F$4*(fc_da-fc_cx-fc_cx_d)") for s_ in SC]   # v0.2.6：資產負債表日 9-30，stub 期只剩 4Q26 → stub FCFF＝4Q26 單季 FCFF（4Q 營業利益稅後＋4Q 營收 ×（折舊率 − 資本支出率）＋4Q 營運資金變動 0；同世芯 v0.2.5、Cerebras v0.1.3）
RD_ = FD.write_detail(DCFW, 4, dpaths(PB, "PL!", ""), FY_X, 1.0, conv_from=2029, title="三情境 FCFF 明細（NT$B；會計年度＝日曆年，FY2027 起整年）", fmt="#,##0.000", stub=True)
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs=NC_BS, nc_note=NC_NOTE) + 1
DCFW.column_dimensions["A"].width = 60; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13
SDCF = FD.write_summary(wb, V, 5, RD_, ["A", "B", "C"], ["tp_wA", "tp_wB", "tp_wC"], fmt="#,##0.00",
                        title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；v0.2；明細見 DCF 頁；B／C／D＝A 順利／B 平平／C 不如預期）", beta_note="自算產業 β 重新加槓桿")
for _k in ("pvx", "pvtv", "ev", "nc"):
    for _c in "BCD": V[f"{_c}{SDCF[_k]}"].number_format = "#,##0.000"
T.update(dcfv=SDCF["dcfv"], dcf12=SDCF["v12"], dcftp=SDCF["dcf"], h1=SDCF["h"])
EPSR = {}
_D12, _DTP = SDCF["v12"], SDCF["dcf"]
V.cell(26, 1, "0.2 Comparable（市場主流同業前瞻 P/E）").font = BOLD
hdr(V, 27, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"])
PEERS = [("FormFactor", "FORM", "=85.24/(97.46/24.42)", "2026-11-04"), ("Advantest", "6857.T", "=34570/(34440/37.69)", "2026-11-04"), ("泰瑞達（Teradyne）", "TER", "=250.99/(315.83/33.14)", "2026-11-04"), ("京元電子（KYEC）", "2449.TW", "=248.5/(298/26.13)", "2026-11-04")]
PEER_SRC = {"FORM": "stockanalysis 統計頁 2026-10-29 收盤 97.46 ÷ Forward PE 24.42", "6857.T": "stockanalysis 統計頁 2026-10-21：價格 34,440 日圓 ÷ Forward PE 37.69",
            "TER": "stockanalysis 統計頁 2026-10-27：價格 315.83 ÷ Forward PE 33.14", "2449.TW": "stockanalysis 統計頁 2026-10-06：價格 298 ÷ Forward PE 26.13"}
for i, (nm, tk, pe, dt) in enumerate(PEERS, 28):
    V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
    V.cell(i, 4, dt); V.cell(i, 5, f"第三輪修正：P/E＝Yahoo Finance 日線收盤 2026-11-04 ÷ 資料商前瞻 EPS（{PEER_SRC[tk]}）"); V.cell(i, 6, "Interested-party")
PEER_LAST = 27 + len(PEERS)
tset(33, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C28:C{PEER_LAST})", None, None], "0.0", "測試介面與測試同業：FormFactor（探針卡）、Advantest、泰瑞達（測試機）、京元電（測試）；Technoprobe、精測不在 Bloomberg 檔，未納入")
tset(34, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=" + "+".join(f"tp_w{s}*(ntm_w27*PL!{FC[2027]}{SUMR[(s, 'eps')]}+ntm_w28*PL!{FC[2028]}{SUMR[(s, 'eps')]}+ntm_w29*PL!{FC[2029]}{SUMR[(s, 'eps')]})" for s in SC), None, None], "0.00",
     '="目標時點 "&TEXT(tgt_date,"yyyy-mm-dd")&"（股價日＋12 個月，自動算）起算的未來 12 個月：FY2027 "&TEXT(ntm_w27,"0.0%")&"、FY2028 "&TEXT(ntm_w28,"0.0%")&"、FY2029 "&TEXT(ntm_w29,"0.0%")')
tset(35, "comptp", "Comparable 目標價", ["=B33*B34", None, None], "0.00", "同業中位數 × 前瞻 EPS")
V.cell(37, 1, "0.3 結論").font = BOLD
hdr(V, 38, ["項目", "數值", "", "", "說明"])
tset(39, "tpw", "目標價（DCF 與 Comparable 加權）", [f"=tp_w_dcf*B{_DTP}+(1-tp_w_dcf)*B35", None, None], "0.00", "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable（相對倍數調整後，Val 第 0.5 節）；tp_w_dcf 見 In 頁")
tset(40, "comp2", "Comparable 目標價（市場主流同業法）", ["=B35", None, None], "0.00")
tset(41, "cons", "市場共識目標價", ["=cons_tp", None, None], "0.00", "賣方平均：未找到；以 ALETHEIA 10,000（2026-06-13，單一券商）代替")
tset(42, "upw", "上檔空間：加權目標價", ["=B39/px-1", None, None], "0.0%", "現價＝In 頁 px（2026-11-04 收盤；Yahoo Finance 日線收盤）")
tset(43, "upc", "上檔空間：Comparable 目標價", ["=B40/px-1", None, None], "0.0%")
tset(44, "geps", "與市場共識目標價的差距：EPS 因素", ["=B34/cons_feps-1", None, None], "0.0%", "本模型 12 個月後前瞻 EPS ÷ ALETHEIA 同口徑前瞻 EPS − 1（In 頁 cons_feps）")
tset(45, "gmul", "與市場共識目標價的差距：倍數因素", ["=(cons_tp/cons_feps)/B33-1", None, None], "0.0%")
V["E45"] = '="共識目標價隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B33,"0.0")&"x"'
tset(46, "band", "價格帶（DCF 不如預期～順利）", [f'=TEXT(D{_D12},"0.00")&"～"&TEXT(B{_D12},"0.00")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
tset(47, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）", [(lambda e: f"=IF(px/{e}>=MAX({PE10}),1,IF(px/{e}<=MIN({PE10}),0,PERCENTRANK({PE10},px/{e})))")(f"PL!{FC[2028]}{SUMR[(s, 'eps')]}") for s in SC], "0%",
     "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 5 節）的分位；只作檢查，不進目標價")
V.cell(48, 1, "目標價方法")
# v0.2.9：長說明改文字公式（每段字串 ≤120 字），情境 B 係數讀 um28_B／um29_B
def _FT48(t):
    out = []
    for k, part in enumerate(t.split("{28}／{29}")):
        if k:
            out.append('TEXT(um28_B,"0.00")&"／"&TEXT(um29_B,"0.00")')
        out += ['"' + part[a:a + 120].replace('"', '""') + '"' for a in range(0, len(part), 120)]
    return "=" + "&".join(out)
V["B48"] = _FT48("DCF（v0.2 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現到 2026 年底（期中慣例），終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g），"
            "g＝MIN(3%, 台灣 10 年期公債殖利率)、RONIC＝WACC；ke＝rf＋β ×（ERP 5%＋台灣國家風險溢酬），β 為自算產業 β（半導體測試介面同業中位數，Blume 調整）依旺矽 D／E 重新加槓桿；"
            "資本支出（湖口新廠擴產）與營運資金（約四成五營收）為近三年實績比例，FY2029 起資本支出收斂到穩態（DCF 頁）。"
            "Comparable：測試介面與測試同業（FormFactor、Advantest、泰瑞達、京元電）前瞻 P/E 中位數；旺矽本身沒有 Bloomberg 前瞻倍數，相對倍數調整係數＝1（不調整）。"
            "情境對應：A＝順利（原始顆數）、B＝平平（顆數 ×{28}／{29}）、C＝不如預期（顆數 ×0.6）；設備分部讀 Siliconomics 設備情境係數")
for r_ in (_DTP, 35, 39):
    V[f"B{r_}"].fill = KEY
V.column_dimensions["A"].width = 58
for c in "BCDEFGH": V.column_dimensions[c].width = 16
GR_ROW, RC_ROW = 49, 50
V.cell(GR_ROW, 1, "上檔空間級距")
V.cell(GR_ROW, 2, '=IF(B42>0.5,"大於 50%",IF(B42>0.25,"25%–50%",IF(B42>=0,"0%–25%",IF(B42>=-0.25,"0%～−25%",IF(B42>=-0.5,"−25%～−50%","小於 −50%")))))').number_format = "@"
V.cell(GR_ROW, 5, "以「上檔空間：加權目標價」分六級（Andy 2026-10-25 14:00）")
V.cell(RC_ROW, 1, "投資建議")
V.cell(RC_ROW, 2, '=IF(B42>0.5,"強力買進",IF(B42>0.25,"買進",IF(B42>=-0.25,"中立",IF(B42>=-0.5,"放空","強力放空"))))').number_format = "@"
V.cell(RC_ROW, 5, "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空")

# ---------------- Sens（每案三情境重算，對加權目標價；鍵欄） ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（三情境同時重算，再依情境權重求 DCF 與 Comparable 目標價）：對 FY2027、FY2028 EPS（情境 B）與加權目標價的影響。每個案例的三情境推導區塊在本頁下方"
SE["A2"] = "註：情境專屬列（份額與價格相對值、毛利率、CPO 滲透率、設備情境係數、顆數係數）不給敏感度區間，差異見情境 B、C。ai_sh26（AI 占探針卡）改的是 FY2026 錨點拆分，案例區塊以 FY2026 探針卡 × 低／高占比重算拆分（錨點合計不變）；Comparable 欄已乘相對倍數調整係數（rm_factor）。"
hdr(SE, 3, ["案例", "鍵", "設定", "FY2027 EPS（B）", "FY2028 EPS（B）", "FY2028 EPS（B）相對基準", "DCF 目標價", "Comparable 目標價", "加權目標價", "加權目標價相對基準"])
CASES = [("AI 部署 ×0.8", "mf", "FY2027 起顆數 ×0.8（三情境）", dict(mf="0.8")), ("AI 部署 ×1.2", "mf", "×1.2", dict(mf="1.2")),
         ("NVIDIA 曝險 0.2", "ex_nv", "基準 0.4（ASIC＝1）", dict(exnv="ex_nv_lo")), ("NVIDIA 曝險 0.7", "ex_nv", "", dict(exnv="ex_nv_hi")),
         ("AI 占探針卡 45%", "ai_sh26", "FY2026 校準；基準 60%", dict(ai26="a26_pc*ai_sh26_lo", npc26="a26_pc*(1-ai_sh26_lo)")), ("AI 占探針卡 70%", "ai_sh26", "", dict(ai26="a26_pc*ai_sh26_hi", npc26="a26_pc*(1-ai_sh26_hi)")),
         ("每顆內容年增 0%", "g_ct", "基準 5%", dict(gct="g_ct_lo")), ("每顆內容年增 10%", "g_ct", "", dict(gct="g_ct_hi")),
         ("非 AI SoC 年增 0%", "g_nonai", "Siliconomics ts_g_nonai 低", dict(gna="g_nonai_lo")), ("非 AI SoC 年增 8%", "g_nonai", "Siliconomics 高", dict(gna="g_nonai_hi")),
         ("其他探針卡超額成長 0%", "d_npc", "基準 3%", dict(dnpc="d_npc_lo")), ("其他探針卡超額成長 6%", "d_npc", "", dict(dnpc="d_npc_hi")),
         ("CPO 測試設備 0.5", "k_cpo", "FY2027 情境 A；基準 1.2", dict(kcpo="k_cpo_lo")), ("CPO 測試設備 2.0", "k_cpo", "", dict(kcpo="k_cpo_hi")),
         ("毛利率 −2pt", "gm_adj", "三情境、FY2027 起", dict(gmadj="gm_adj_lo")), ("毛利率 +2pt", "gm_adj", "", dict(gmadj="gm_adj_hi")),
         ("營業費用彈性 0.8", "phi", "基準 1.0", dict(phi="phi_lo")), ("營業費用彈性 1.15", "phi", "", dict(phi="phi_hi")),
         ("淨利 ÷ 營業利益 0.80", "ni_oi", "基準 0.85", dict(nioi="ni_oi_lo")), ("淨利 ÷ 營業利益 0.90", "ni_oi", "", dict(nioi="ni_oi_hi"))]
BASE_ENG = 120
SB = {}; brow = BASE_ENG
SE.cell(BASE_ENG - 2, 1, "敏感度「逐案推導區塊」（以下每案三個情境各一區塊；不是案例列）").font = BOLD
_dr = RD_["end"] + 1; SRD = {}
DCFW.cell(_dr, 1, "以下為 Sens 頁各案例的三情境 FCFF 明細（與上方基準同式；案例的營收、營業利益與淨利取自 Sens 頁案例區塊）").font = Font(bold=True); _dr += 2
for nm, k, st, ov in CASES:
    SB[nm] = {}
    for s in SC:
        SB[nm][s] = engine(SE, brow, f"案例區塊：{nm}（情境 {s}）", scn=s, **ov)
        brow = SB[nm][s]["end"] + 2
    SRD[nm] = FD.write_detail(DCFW, _dr, dpaths(SB[nm], "Sens!", nm), FY_X, 1.0, conv_from=2029, title=f"Sens 案例：{nm}（三情境 FCFF 明細）", fmt="#,##0.000", stub=True)
    _dr = SRD[nm]["end"] + 1
YC = [FC[y] for y in YRS6]
def put_case(i, name, key, setting, blocks, pre, dref=None):
    SE.cell(i, 1, name); SE.cell(i, 2, key); SE.cell(i, 3, setting)
    SE[f"D{i}"] = f"={pre}E{blocks['B']['eps']}"; SE[f"E{i}"] = f"={pre}F{blocks['B']['eps']}"
    SE[f"F{i}"] = f"=E{i}/E$4-1"
    SE[f"G{i}"] = "=" + "+".join(f"tp_w{s}*{dref(s)}" for s in SC)   # v0.2：標準版 DCF（各情境推到 12 個月後的 DCF 價值）
    feps = "+".join(f"tp_w{s}*(ntm_w27*{pre}E{blocks[s]['eps']}+ntm_w28*{pre}F{blocks[s]['eps']}+ntm_w29*{pre}G{blocks[s]['eps']})" for s in SC)
    SE[f"H{i}"] = f"=Val!$B${T['pmed']}*({feps})*rm_factor"
    SE[f"I{i}"] = f"=tp_w_dcf*G{i}+(1-tp_w_dcf)*H{i}"
    SE[f"J{i}"] = f"=I{i}/I$4-1"
    for c, fm in (("D", "0.00"), ("E", "0.00"), ("F", "0.0%"), ("G", "#,##0.0"), ("H", "#,##0.0"), ("I", "#,##0.0"), ("J", "0.0%")):
        SE[f"{c}{i}"].number_format = fm
_v12 = lambda R_, tag: (lambda s: f"DCF!$C${R_['paths'][tag + s]['v12']}")
put_case(4, "基準", "—", "PL 三情境", PB, "PL!", _v12(RD_, ""))
for n, (nm, k, st, ov) in enumerate(CASES):
    put_case(5 + n, nm, k, st, SB[nm], "", _v12(SRD[nm], nm))
nn = 5 + len(CASES)
put_case(nn, "情境 B 全權重", "—", "只看情境 B（對照）", {"A": PB["B"], "B": PB["B"], "C": PB["B"]}, "PL!", lambda s: f"DCF!$C${RD_['paths']['B']['v12']}")
put_case(nn + 1, "情境 C 全權重", "—", "只看情境 C（對照）", {"A": PB["C"], "B": PB["C"], "C": PB["C"]}, "PL!", lambda s: f"DCF!$C${RD_['paths']['C']['v12']}")
TPS0 = nn + 3   # v0.2：目標價參數（標準版 DCF）另表
_tvs = FD.write_sens(SE, TPS0, RD_, ["A", "B", "C"], ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", fmt="#,##0.0",
                    title="目標價參數敏感度（v0.2 標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）", beta_du="beta_du", usd=True)
TPS_LAST = _tvs[1]
USD_ROW = next(r for r in range(_tvs[0], _tvs[1] + 1) if SE.cell(r, 1).value == "美元口徑折現")   # 第二輪修正：Sens「美元口徑折現」列
SENS_LAST = _tvs[2]
SE.cell(SENS_LAST + 2, 1, "讀法：顆數情境 B、C 的差異從 FY2028 起；FY2027 只差份額與價格相對值、毛利率與 CPO。AI／HPC 探針卡約占營收四成五，晶圓測試量指數（顆數 × 測試時間）與毛利率是 EPS 最敏感的兩項；NVIDIA 曝險越低，Rubin 世代測試時間加長的好處越少。")
SENS_NOTE = SENS_LAST + 2
assert SENS_NOTE < BASE_ENG - 3, SENS_NOTE
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 12; SE.column_dimensions["C"].width = 34
for c in "DEFGHIJ": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 公司指引、券商預估與市場口徑。只作事後對照，不為對上數字而調參數。賣方共識未找到，以法人（財訊 2026-10-12 轉述）與 ALETHEIA（單一券商）對照"
hdr(RC, 3, ["項目", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "對照來源", "說明"])
rr_ = 4
def rec(label, ref, getter, src, note="", fmt="#,##0.00", pt=False, gap=True):
    global rr_
    RC.cell(rr_, 1, label)
    if ref is not None: RC.cell(rr_, 2, ref).number_format = fmt
    for j, s in enumerate(SC):
        cv, cd = 3 + 2 * j, 4 + 2 * j
        RC.cell(rr_, cv, getter(s)).number_format = fmt
        if ref is not None and gap:
            L = chr(64 + cv)
            RC.cell(rr_, cd, f"={L}{rr_}-B{rr_}" if pt else f"={L}{rr_}/B{rr_}-1").number_format = "0.0%"
    RC.cell(rr_, 9, src); RC.cell(rr_, 10, note); rr_ += 1
pl = lambda key, y: (lambda s: f"=PL!{FC[y]}{PB[s][key]}")
RC.cell(rr_, 1, "A. FY2026 錨點 vs 公司指引與券商").font = BOLD; rr_ += 1
rec("3Q26 營收季增 vs 公司指引中點 2.5%（百分點）", 0.025, lambda s: "=Q!E4/Q!D4-1", "2Q26 法說（口袋學堂）：0–5%", "5 月法說曾為 +10–15%", fmt="0.0%", pt=True)
rec("FY2026 營收 vs 券商區間中點", "=cons_rev26", pl("rev", 2026), "券商 20.38–23.80（8/17）", "", fmt="#,##0.00")
rec("FY2026 EPS vs 法人", "=cons_eps26", pl("eps", 2026), "財訊 2026-10-12", "口袋學堂：券商 60.89–70.84")
rec("FY2027 EPS vs 法人", "=cons_eps27", pl("eps", 2027), "財訊 2026-10-12", "")
rec("FY2027 EPS vs ALETHEIA", "=al_eps27", pl("eps", 2027), "數位時代 2026-06-13", "看多券商；差距超過 30% 時 README 說明")
rec("FY2028 EPS vs ALETHEIA", "=al_eps28", pl("eps", 2028), "同上", "")
RC.cell(rr_, 1, "B. 晶圓測試量與 SoC 測試機市場（Siliconomics）").font = BOLD; rr_ += 1
for y in (2027, 2028, 2029):
    soc = SOC
    rec(f"FY{y} AI 探針卡年增 vs SoC 測試機市場年增（同字母情境，百分點）", None, lambda s, y=y: f"=PL!{FC[y]}{PB[s]['ai']}/PL!{FC[y - 1]}{PB[s]['ai']}-1-({SOC[s][y - 2025]}/{SOC[s][y - 2026]}-1)",
        "Advantest 模型 SoC 測試機市場 A／B／C（Siliconomics 只給基準）", "正值＝探針卡成長快於測試機市場", fmt="0.0%", gap=False)
rec("FY2026 每顆加速器的旺矽 AI 探針卡營收（NT$）", None, lambda s: f"=Units!C{UR['pu']}", "—", "對照：京元電每顆 Blackwell 等值測試營收 US$46.9（京元電模型）", fmt="#,##0")
RC.cell(rr_, 1, "C. 產能").font = BOLD; rr_ += 1
rec("FY2027 AI 探針卡 ÷ FY2026（公司：2027 產能增幅不低於 2026 的約五成）", 1.5, lambda s: f"=PL!E{PB[s]['ai']}/PL!D{PB[s]['ai']}", "2026-05 法說（富果）：VPC 月產能 200 萬針、MEMS 350 萬針（2026 年底）", "比值高於 1.5 表示需要比公司計畫更多的產能或漲價", fmt="0.00")
RC.column_dimensions["A"].width = 72
for c in "BCDEFGH": RC.column_dimensions[c].width = 11
RC.column_dimensions["I"].width = 40; RC.column_dimensions["J"].width = 60
RECON_LAST = rr_ - 1

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司月營收與法說為公司原文或摘要；券商、媒體與資料商皆為 Interested-party）"; SO["A1"].font = BOLD
srcs = [("公司（摘要）：2026-05 法說（富果；1Q26 損益、事業別、產能、資本支出、季度指引）", FG1),
        ("公司（摘要）：2026-03 法說（富果；FY2025 營收、EPS、事業別、每股淨值）", FG4),
        ("公司（摘要）：2Q26 財報與法說（口袋學堂 2026-09-08；2Q26 損益、事業別、3Q、4Q26 指引、券商區間）", PK2),
        ("公司：9 月營收（科技新報 2026-10-08；前三季 150.68 億元）", TN9),
        ("媒體：財訊 2026-10-12（客戶、份額傳聞、產能、高盛毛利率、法人 EPS）", MW),
        ("媒體：經濟日報 2026-08-20（CPO 測試設備、Insertion 2／3、2027 展望）", UDN8),
        ("媒體：數位時代 2026-06-13（ALETHEIA 目標價與 EPS、CPO 探針卡市場、擴產倍數）", BN),
        ("價格：富邦證券 e 點通 6223 日線（10-30 收盤 4,610.00；v0.2.2 現價）；v0.2.3 起現價為 Yahoo Finance 日線收盤 2026-11-04（4,135）", FUBON),
        ("資料商：玩股網本益比河流圖（2021–2025 年 12 月收盤與近四季 EPS、近 12 月 P/E）", WG),
        (f"行業層：{SILV}（加速器顆數、情境係數、每顆測試時間係數、非 AI SoC 成長、SEMI 測試設備、設備情境係數、CPO 滲透率、SoC 測試機市場）", "siliconomics/data/" + SIL.FILE),
        ("待補（人工）：3Q26 法說（事業別、4Q 指引）；旺矽六轉換價格；FY2025 營業利益與年報營運部門；AI 營收占比；VPC／MEMS 份額；賣方共識與平均目標價；Bloomberg 前瞻倍數；2016–2020 年底 P/E", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 100; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
OBS = OBS_MPI
lines = [(f"旺矽（6223.TWO；MPI）個股模型 {VER}（AI 半導體 Project：測試介面）　{DATE}", True),
 (f"版本：{VER}（{DATE}：第二輪修正——換用共用模組 tools/fcff_dcf.py v2、β 改半導體測試介面組、資產負債表更新到 2026-06-30 並以 stub 期滾到評價日、新增 Sens 美元口徑折現）；v0.2.1（2026-11-05：β 改自算產業 β）；v0.2（2026-11-05：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數）＋README 展示層與命題回覆、HTML 新版面 v1.0；Comparable、情境權重、DCF 權重與投資建議規則不變）；v0.1（2026-10-31：初版）。探針卡（懸臂 CPC、垂直 VPC、MEMS）約占營收七成五，設備（AST 先進半導體測試、溫控、光電／CPO 測試）約兩成五。樣板 kyec/；行業變數讀 {SILV}。", False),
 ("模型命題：AI 加速器（GPU、ASIC、HBM 相關）用的垂直與 MEMS 探針卡需求＝晶圓測試量（Siliconomics 加速器顆數 × 每顆測試時間係數，NVIDIA 部分再乘旺矽曝險）× 每顆探針卡內容 × 旺矽份額與價格相對值；其他探針卡依 Siliconomics 非 AI SoC 成長；設備分部依 Siliconomics SEMI 測試設備路徑與設備情境係數，另加 CPO 測試設備（Siliconomics 同字母 CPO 滲透率）。", False),
 ("核心問題：AI 探針卡的量（晶圓測試量）與價（MEMS 溢價、份額）能否支撐約 36 倍法人 FY2027 本益比；Technoprobe、FormFactor 擴產後份額與價格是否下滑。", False), ("", False),
 ("會計年度＝日曆年，FY(t)＝CY(t)。預測期 FY2027–FY2029（三年）由驅動因子推導，FY2030–32 為收斂法。金額：十億新台幣；EPS：新台幣。口徑：歸屬母公司淨利。現價 4,135（2026-11-04 收盤；第三輪修正起全批統一價格日）。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("AI／HPC 探針卡：FY2026 ＝ 探針卡 × 60%（Assumed）；之後 × 晶圓測試量指數（顆數 × 測試時間 × 曝險，Siliconomics）× 份額與價格相對值（Assumed，情境專屬）×（1＋每顆內容年增 5%）^年數。其他探針卡：非 AI SoC 年增 4%（Siliconomics）＋超額 3%。", False),
 ("設備：不含 CPO 的設備 FY2027 隨 SEMI 測試設備成長（Siliconomics），FY2028–29 依設備情境係數（A＝SEMI 路徑、B 持平、C 下滑兩成）；CPO 測試設備 FY2027 情境 A 為 12 億元（Assumed），依 Siliconomics 同字母 CPO 滲透率縮放。", False),
 ("毛利率：情境專屬（A 60%／61%、B 59.5%、C 58%／56.5%）；營業費用彈性 0.6；淨利 ÷ 營業利益 0.85；股數持平。", False),
 ("校準：FY2026 ＝ 1–3Q26 財報實績（3Q26 公開資訊觀測站單季值）＋4Q26 營收季增 16.2%（10、11 月月營收實績，12 月假設持平）、毛利率＝3Q26 實績。不用券商數字（只在 Recon 對帳）。", False),
 ("估值：Val 第 0 節目標價＝0.5 × DCF 目標價（v0.2 起為標準版：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，FY2027–32 明確期＋終值，以 WACC 折現；ke＝rf＋β ×（ERP＋國家風險溢酬）、g＝MIN(3%, rf)、RONIC＝WACC，三情境權重 0.3／0.5／0.2，以 ke 推到 12 個月後並扣期間股利；明細見 DCF 頁）＋0.5 × Comparable 目標價（FormFactor、Advantest、泰瑞達、京元電前瞻 P/E 中位數 × 12 個月後前瞻 EPS；旺矽 Bloomberg 前瞻倍數待取，相對倍數係數＝1）。十年 P/E 規則值保留為參考。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("預估期間：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m，FY2032 達到；PL 頁灰底）。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司數字取自月營收與法說摘要；券商、媒體與資料商為 Interested-party。", False),
 ("", False),
 ("已知限制：(1) AI 營收、VPC／MEMS 拆分與份額公司未揭露，AI 占探針卡六成為 Assumed；(2) 3Q26 事業別（探針卡占比）未取得，沿用 75% 假設；(3) FY2025 營業利益未找到；(4) 產能（針數）未建模，情境 A 的成長可能超過公司擴產計畫；(5) CPO 測試設備金額為 Assumed；(6) 賣方共識未找到，以法人與 ALETHEIA 對照；(7) 十年 P/E 只有 2021–2025 五年、單一來源；(8) Bloomberg 前瞻倍數待取。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170
_n0 = RD.max_row
RD.cell(_n0 + 2, 1, f'="投資建議："&Val!B{RC_ROW}&"（依上檔空間固定規則）"').font = BOLD
for _i, _t in enumerate(OBS, 1): RD.cell(_n0 + 2 + _i, 1, f"重點觀察 {_i}：" + _t)
OBS_ROW0 = _n0 + 3

# ---------------- 分部原則第 3 條：核對列 ----------------
sys.path.insert(0, os.path.join(ROOT, "tools", "segment_check"))
from addrow import add_check
CHK_SEG = add_check(Q, seg_rows=[5, 8, 9], total_row=4, cols="BCDEFG", rnd=6, note="分部原則第 3 條：事業別＝探針卡、設備、其他（公司法說揭露占比 × 營收）；分部宣告見 segments.json")
Q.cell(CHK_SEG + 2, 1, "檢查：AI＋其他探針卡 − 探針卡（命題子列合計）").font = BOLD
for c in "BCDEFG":
    Q[f"{c}{CHK_SEG + 2}"] = f"=ROUND({c}6+{c}7-{c}5,6)"; Q[f"{c}{CHK_SEG + 2}"].number_format = "0.000"

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "mpi")
for _row in RD.iter_rows():
    for _c in _row:
        if isinstance(_c.value, str) and _c.value.startswith("2026-10-29：加權目標價中的 Comparable"):
            _c.value = ("相對倍數調整（Val 第 0.5 節）：旺矽本身沒有 Bloomberg 前瞻倍數（tools/data/fwd_mult_hist.csv 無 6223），調整係數自動取 1.0（不調整）；Bloomberg 前瞻倍數待取。"
                        "重點觀察 1 的第一句為公式。")
sys.path.insert(0, os.path.join(ROOT, "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.2", DATE)   # In 頁版面調整的版本標記維持 v0.2（該調整在 v0.2 完成）
# ---------------- v0.13（2026-11-04）：Sens「Wattonomics 錨定」案例（三層校準原則；決策 S37）。In 頁最後三列、Sens 頁最下方小表與案例區塊；既有格不動 ----------------
WTA_NOTE = "Wattonomics 錨定：以情境 B 為底，產業量 CY2027 起 × wta（Siliconomics SIF_WTAnchor_Base＝R4 比值）；FY2026 維持錨點。三層校準原則（Andy 2026-11-04）；個股基準暫不改，2027-01～02 雲端資本支出指引後再決定。"
WTA_MF = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
def wta_in_rows():
    IN = wb["In"]; r = IN.max_row + 2
    IN.cell(r, 1, f"Z. Wattonomics 錨定係數（敏感度用；Siliconomics {SIL.VERSION}）").font = BOLD; r += 1
    def _inp(key, item, unit, lo, base, hi, tag, s1, s2):
        nonlocal r
        for j, v in enumerate((key, item, unit, lo, base, hi, tag, s1, s2), 1):
            if v is not None: IN.cell(r, j, v)
        IN.cell(r, 5).number_format = "0.000"
        wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
        r += 1
    SIL.wta_rows(_inp)
def wta_sens():
    t0 = SE.max_row + 3; brow_ = t0 + 9; WB = {}
    for s in SC:
        WB[s] = engine(SE, brow_, f"案例區塊：Wattonomics 錨定（情境 {s}；FY2027 起顆數 × wta_27／wta_28／wta_29）", scn=s, mf=WTA_MF)
        brow_ = WB[s]["end"] + 2
    SE.cell(t0, 1, "Wattonomics 錨定（三層校準原則）").font = BOLD
    for c in range(1, 11): SE.cell(t0 + 1, c, SE.cell(3, c).value).font = BOLD
    put_case(t0 + 2, "基準（同第 4 列）", "—", "PL 三情境", PB, "PL!", _v12(RD_, ""))
    _wr = FD.write_detail(DCFW, DCFW.max_row + 2, dpaths(WB, "Sens!", "Wattonomics 錨定"), FY_X, 1.0, conv_from=2029, title="Sens 案例：Wattonomics 錨定（三情境 FCFF 明細）", fmt="#,##0.000", stub=True)
    put_case(t0 + 3, "Wattonomics 錨定", "wta_27／wta_28／wta_29", "FY2027 起顆數 × wta（三情境同乘，與「AI 部署 ×0.8」案例同法；EPS 欄為情境 B）", WB, "", _v12(_wr, "Wattonomics 錨定"))
    SE.cell(t0 + 4, 1, "差異%：Wattonomics 錨定 ÷ 基準 − 1")
    for c in "DEGHI":
        SE[f"{c}{t0 + 4}"] = f'=IFERROR({c}{t0 + 3}/{c}{t0 + 2}-1,"")'; SE[f"{c}{t0 + 4}"].number_format = "0.0%"
    SE.cell(t0 + 5, 1, WTA_NOTE)
    SE.cell(t0 + 6, 1, "FY2030–FY2032 沿用本模型收斂法（由 FY2029 收斂），不另乘係數；目標價為三情境皆 × wta 後依情境權重加權（權重不變）。")
    return WB
wta_in_rows(); WTA_R = wta_sens()   # v0.13：放在 In 版面套用之後，確保在 In 頁最後
# ---------------- v0.2（2026-11-05）：展示層（個股 HTML 版面規格 v1.0；docs/plan/個股HTML版面規格.md）——README 頁「展示層」「命題回覆」「本版要點」三段，數字一律以公式取自各頁 ----------------
def _row(ws, label, start=1, exact=False):
    for r_ in range(start, ws.max_row + 1):
        v_ = ws.cell(r_, 1).value
        if isinstance(v_, str) and ((v_.strip() == label.strip()) if exact else v_.strip().startswith(label.strip())): return r_
    raise KeyError((ws.title, label))
_V = lambda lab, c="B": f"Val!{c}{_row(V, lab)}"
TP, DCF, CMP, CMK, PX, UP, REC = (_V(x) for x in ("目標價（DCF 與 Comparable 加權）", "DCF 目標價（情境加權）", "Comparable 目標價（相對倍數調整後）",
                                          "Comparable 目標價（市場主流同業法）", "現價（", "上檔空間：加權目標價", "投資建議"))
PEER, FEPS, EPSF, CONS = _V("同業前瞻 P/E 中位數"), _V("12 個月後的前瞻 EPS"), _V("與市場共識目標價的差距：EPS 因素"), _V("市場共識目標價")
DV = lambda c: f"Val!{c}{_D12}"
_E = lambda s_, y: f"PL!{FC[y]}{SUMR[(s_, 'eps')]}"
_GM = lambda s_, y: f"PL!{FC[y]}{SUMR[(s_, 'gm')]}"
_RC = lambda lab, c: f"Recon!{c}{_row(RC, lab)}"
_SJ = lambda lab: f"Sens!J{_row(SE, lab, 4)}"
T_ = lambda x, f="#,##0": f'TEXT({x},"{f}")'
SG = lambda x: f'TEXT({x},"+0.0%;-0.0%")'
_dir = lambda x: f'IF({x}<0,"低 ","高 ")&TEXT(ABS({x}),"0.0%")'
_wd = "tp_w_dcf"
_dsh = f"{_wd}*({DCF}-{PX})/({TP}-{PX})"
_PB = RD_["paths"]["B"]; _c0, _c1 = RD_["col"][2027], RD_["col"][2032]
_fcffB = f"SUM(DCF!{_c0}{_PB['fcff']}:{_c1}{_PB['fcff']})"; _nopB = f"SUM(DCF!{_c0}{_PB['nopat']}:{_c1}{_PB['nopat']})"
rn = RD.max_row + 2
RD.cell(rn, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.2 新增，原 README 各列保留）").font = BOLD; rn += 1
for t_ in [
    "命題：旺矽的 AI 探針卡量（晶圓測試量）與價（MEMS 溢價、份額）能否支撐現價的高本益比，Technoprobe、FormFactor 擴產後份額與價格會不會下滑；分成三個問題。",
    "命題 1｜AI 探針卡能成長多快：晶圓測試量（加速器顆數 × 每顆測試時間）× 每顆探針卡內容 × 份額與價格，FY2027 能比 FY2026 成長多少，產能跟不跟得上。",
    "命題 2｜獲利與現金流能否跟上：毛利率約六成，但湖口新廠擴產期資本支出高、營運資金占營收四成以上；EPS 與自由現金流能否一起成長。",
    "命題 3｜現價合不合理：把標準版 DCF 與同業倍數法加權後，每股價值與現價相比如何。",
    f'="重點 1｜加權目標價比現價"&{_dir(UP)}&"，投資建議"&{REC}&"：加權目標價約 "&{T_(TP)}&" 元，由標準版 DCF 約 "&{T_(DCF)}&" 元與同業倍數法約 "&{T_(CMP)}&" 元加權（DCF 權重 "&TEXT({_wd},"0%")&"）；現價 "&{T_(PX)}&" 元。旺矽沒有 Bloomberg 前瞻倍數，相對倍數調整係數為 1，進加權的 Comparable 等於市場主流同業法。"',
    f'="重點 2｜大下檔"&IF({_dsh}>0.5,"主因是 DCF","主因是 Comparable")&"：加權上檔 "&{SG(UP)}&" 中，DCF 貢獻 "&TEXT({_wd}*({DCF}/{PX}-1)*100,"+0.0;-0.0")&" 個百分點（占 "&TEXT({_dsh},"0%")&"），Comparable 貢獻 "&TEXT((1-{_wd})*({CMP}/{PX}-1)*100,"+0.0;-0.0")&" 個百分點（占 "&TEXT(1-{_dsh},"0%")&"）。"'
    f'&"DCF 低的原因主要是終值與擴產期現金流，不是折現率：終值假設 RONIC＝WACC、永續成長率 "&TEXT(g_tv,"0.00%")&"（成長不創造超額報酬），情境 B 隱含終值 EV／EBITDA 約 "&TEXT(Val!C{SDCF["mult"]},"0.0")&" 倍；明確期資本支出約 "&TEXT(fc_cx,"0%")&" 營收（擴產期）、營運資金增加約營收增量的 "&TEXT(fc_wc,"0%")&"（近三年實績），壓低 FCFF。股權成本 "&TEXT(ke,"0.0%")&"（β "&TEXT(beta,"0.00")&"）只是次要因素（折現率敏感度見重點 4）。Comparable 低於現價是倍數差：現價 ÷ 本模型 12 個月後前瞻 EPS 為 "&TEXT({PX}/{FEPS},"0.0")&" 倍，同業中位數 "&TEXT({PEER},"0.0")&" 倍（同業為目前的前瞻倍數，本模型 EPS 為 12 個月後起算，時間窗不同）。"',
    f'="重點 3｜AI 探針卡成長快於產能計畫，部署量與每顆內容最敏感：FY2027 AI／HPC 探針卡營收為 FY2026 的 "&TEXT({_RC("FY2027 AI 探針卡 ÷ FY2026", "C")},"0.00")&"／"&TEXT({_RC("FY2027 AI 探針卡 ÷ FY2026", "E")},"0.00")&"／"&TEXT({_RC("FY2027 AI 探針卡 ÷ FY2026", "G")},"0.00")&" 倍（情境 A／B／C），都高於公司 2027 產能增幅約五成的說法。一次只改一個輸入時，「AI 部署 ×0.8」使加權目標價 "&{SG(_SJ("AI 部署 ×0.8"))}&"、「每顆內容年增 0%」"&{SG(_SJ("每顆內容年增 0%"))}&"（敏感度案例，以三情境加權目標價為基準，不是門檻）。"',
    f'="重點 4｜v0.2 起 DCF 改為標準版（無槓桿自由現金流折現），DCF 目標價約 "&{T_(DCF)}&" 元：WACC "&TEXT(wacc,"0.0%")&"（股權成本 "&TEXT(ke,"0.0%")&"＝台灣 10 年期公債 "&TEXT(rf,"0.00%")&" ＋ β "&TEXT(beta,"0.00")&" ×（ERP "&TEXT(erp,"0%")&" ＋ 國家風險溢酬 "&TEXT(crp,"0.00%")&"）；β 為自算產業 β（半導體測試介面同業中位數，Blume 調整）依旺矽負債比重新加槓桿，ERP 與 RONIC＝WACC 為假設），永續成長率 "&TEXT(g_tv,"0.00%")&"。"'
    f'&"情境 B 的終值現值占企業價值 "&TEXT(Val!C{SDCF["tvsh"]},"0%")&"、隱含終值 EV／EBITDA 約 "&TEXT(Val!C{SDCF["mult"]},"0.0")&" 倍。β 低／高（β_u ∓ 0.3）時加權目標價 "&TEXT(Sens!D{_tvs[0] + 1},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 1},"+0.0%;-0.0%")&"，ERP 4%／6% 時 "&TEXT(Sens!D{_tvs[0] + 2},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0] + 2},"+0.0%;-0.0%")&"，WACC ±1pt 時 "&TEXT(Sens!D{_tvs[0]},"+0.0%;-0.0%")&"／"&TEXT(Sens!F{_tvs[0]},"+0.0%;-0.0%")&"（以三情境加權目標價為基準）。"',
    f'="重點 5｜美元口徑折現（敏感度案例，非基準）：基準以台灣 10 年期公債 "&TEXT(rf,"0.00%")&" 折現並假設匯率固定；若改用美國 10 年期公債 "&TEXT(rf_us,"0.00%")&"＋ β ×（ERP＋國家風險溢酬）、g＝MIN("&TEXT(g_cap,"0%")&", "&TEXT(rf_us,"0.00%")&")＝"&TEXT(MIN(g_cap,rf_us),"0.00%")&"，股權成本 "&TEXT(rf_us+beta*(erp+crp),"0.0%")&"，加權目標價 "&TEXT(Sens!C{USD_ROW},"#,##0")&" 元（相對基準 "&TEXT(Sens!D{USD_ROW},"+0.0%;-0.0%")&"）。"',
    f'="重點 6｜終值占比："&IF(MAX(Val!B{SDCF["tvsh"]}:D{SDCF["tvsh"]})>0.8,"終值現值占企業價值超過 80% 的情境："&IF(Val!B{SDCF["tvsh"]}>0.8,"A ","")&IF(Val!C{SDCF["tvsh"]}>0.8,"B ","")&IF(Val!D{SDCF["tvsh"]}>0.8,"C ","")&"（DCF 價值主要來自終值，對 g 與 WACC 較敏感）；","三情境終值現值占企業價值皆未超過 80%；")&"情境 A／B／C 分別為 "&TEXT(Val!B{SDCF["tvsh"]},"0%")&"／"&TEXT(Val!C{SDCF["tvsh"]},"0%")&"／"&TEXT(Val!D{SDCF["tvsh"]},"0%")&"。"']:
    RD.cell(rn, 1, t_); rn += 1
rn += 1
RD.cell(rn, 1, "命題回覆（HTML 用；依本模型計算回答開頭三個命題）").font = BOLD; rn += 1
for t_ in [
    f'="AI 探針卡能成長多快？答：本模型 FY2027 AI／HPC 探針卡營收是 FY2026 的 "&TEXT({_RC("FY2027 AI 探針卡 ÷ FY2026", "C")},"0.00")&"／"&TEXT({_RC("FY2027 AI 探針卡 ÷ FY2026", "E")},"0.00")&"／"&TEXT({_RC("FY2027 AI 探針卡 ÷ FY2026", "G")},"0.00")&" 倍（情境 A／B／C）。主因是晶圓測試量：情境 A 的晶圓測試量指數 CY2027 為 "&TEXT(Units!D{_row(UN, "晶圓測試量指數")},"0.00")&"（Siliconomics 顆數 × 測試時間）；份額與價格相對值、每顆內容年增 "&TEXT(g_ct,"0%")&" 為假設。三情境都高於公司 2027 產能增幅約五成的說法，產能是上檔的限制（本模型未建產能上限）。"',
    f'="獲利與現金流能否跟上？答：EPS 可以、現金流較慢。情境 B 的 EPS 由 FY2026 的 "&{T_(_E("B", 2026), "0.00")}&" 元增至 FY2027 的 "&{T_(_E("B", 2027), "0.00")}&" 元、FY2028 的 "&{T_(_E("B", 2028), "0.00")}&" 元，毛利率約 "&TEXT({_GM("B", 2028)},"0.0%")&"（假設）。但 FY2027–FY2032 的無槓桿自由現金流合計只有 NOPAT 合計的 "&TEXT({_fcffB}/{_nopB},"0%")&"：資本支出約 "&TEXT(fc_cx,"0%")&" 營收（FY2029 起收斂）、營運資金增加約為營收增量的 "&TEXT(fc_wc,"0%")&"（近三年實績）。"',
    f'="現價合不合理？答："&IF({UP}<0,"現價高於本模型的合理價值。","現價低於本模型的合理價值。")&"加權目標價約 "&{T_(TP)}&" 元（標準版 DCF "&{T_(DCF)}&"、同業倍數法 "&{T_(CMP)}&"），比現價 "&{T_(PX)}&" 元"&{_dir(UP)}&"，投資建議"&{REC}&"。DCF 三情境推到 12 個月後約 "&{T_(DV("B"))}&"／"&{T_(DV("C"))}&"／"&{T_(DV("D"))}&" 元（情境 A／B／C）"&IF({DV("B")}<{PX},"，三情境都低於現價","")&"。"'
    f'&"市場目標價只有 ALETHEIA 一家（"&{T_(CONS)}&" 元，單一券商）；本模型 12 個月後前瞻 EPS 比該券商同口徑低 "&TEXT(-{EPSF},"0%")&"，與共識的差距主要來自盈餘。"']:
    RD.cell(rn, 1, t_); rn += 1
rn += 1
RD.cell(rn, 1, "本版要點（HTML 附錄用）").font = BOLD; rn += 1
for t_ in [f'="v0.2.3（2026-11-06）第三輪修正（合併前）：(1) 現價改 2026-11-04 收盤 "&TEXT(px,"#,##0")&" 元（Yahoo Finance；原 2026-10-30 收盤 4,610）；Comparable 同業前瞻 P/E 改為 11-04 收盤 ÷ 資料商前瞻 EPS（中位數 "&TEXT(Val!B33,"0.0")&" 倍，原 30.3 倍）；"&"(2) stub 期 FCFF 改用含 stub 期的會計年度 FY2026 FCFF × stub_frac（情境 B "&TEXT(Val!C{SDCF["stub"]},"#,##0.00")&"；原 FY2027 FCFF × 0.504＝1.33；Sens 各案例同式）；(3) 重點 2 的 DCF 主因改寫為終值（RONIC＝WACC、g、隱含終值倍數）與擴產期資本支出／營運資金，不是折現率；"&"(4) 刪除 v0.1 撰寫的重點觀察 2、3（舊 DCF 數字）；情境名稱統一為 A（順利）／B（平平）／C（不如預期）、級距列名、Sens g 列名、stub 口徑說明。DCF 目標價 1,484 → "&{T_(DCF)}&" 元、加權目標價 2,386 → "&{T_(TP)}&" 元、上檔空間 −48.2% → "&TEXT({UP},"+0.0%;-0.0%")&"、投資建議放空 → "&{REC}&"。"',
           'v0.2.2（2026-11-05）第二輪修正（換用共用模組 tools/fcff_dcf.py v2；Andy 2026-11-05 23:16 定案）：(1) β 改用「半導體測試介面」組（FORM COHU 6223 6515 TPRO.MI 5 家，無槓桿 β 中位數 1.407，Blume 調整 1.273；原 TW 散熱／電源／探針卡 1.201），依旺矽 D／E 重新加槓桿 1.21 → 1.29，WACC 8.9% → 9.3%；Sens β 低／高改 β_u ∓ 0.3；(2) 資產負債表由 2026-03-31 更新到最新已公布一季 2026-06-30（2Q26 發行可轉換公司債約 45.6 億元，現金 44.7 → 98.8 億、借款 27.4 → 81.5 億），淨現金與投資 1.81 → 2.13，以 stub 期滾到評價日 2026-12-31＝＋stub 期 FCFF（各情境 FY2027 FCFF × 0.504 年；情境 B 1.33）− 已宣告股利 2.16（FY2025 股利每股 22 元，2026-08-07 發放）＝1.31（十億新台幣）；(3) 新增 Sens「美元口徑折現」：加權目標價 2,193 元（-8.1%）；(4) 資本支出（湖口新廠擴產期）：模型無逐年資本支出／折舊列，維持近三年實績占營收比例。DCF 目標價 1,564 → 1,484 元、加權目標價 2,426 → 2,386 元、上檔空間 −47.4% → -48.2%、投資建議放空 → 放空。',
           "v0.2.1（2026-11-05）β 改為自算產業 β（Andy 2026-11-05 22:55）：TW 散熱／電源／探針卡同業 6 家無槓桿 β 中位數 1.30，Blume 調整後 1.201，依旺矽 D／E 重新加槓桿為 1.21；WACC 8.9%、DCF 目標價約 1,564 元、加權目標價約 2,426 元、上檔空間 −47.4%、投資建議放空。評價日 2026-12-31；其他模型輸入不變。",
           "v0.2（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；新增 DCF 頁，Val 0.1 節改為折現率與 DCF 彙總，Sens 每個案例的 DCF 改用同式 FCFF 明細，目標價參數另表改為 WACC、β、ERP、g、RONIC、資本支出、營運資金等案例；In 頁新增 M2 節、刪除 tp_r、tp_roe）。README 新增展示層與命題回覆，HTML 改用個股 HTML 版面規格 v1.0。Comparable、情境權重、DCF 權重 50% 與投資建議規則不變。",
           "v0.1（2026-10-31）：初版。"]:
    RD.cell(rn, 1, t_); rn += 1
rn += 1
RD.cell(rn, 1, "HTML 橫幅附註用：進加權的 Comparable 目標價（相對倍數調整後）相對現價的上檔空間（橫幅中間格為只看 Comparable 目標價（市場主流同業法），其上檔空間見 Val 頁）")
RD.cell(rn, 2, f"={CMP}/{PX}-1").number_format = "0.0%"
_so = SO.max_row + 1   # v0.2.2 第二輪修正：資產負債表與 stub 期股利的來源網址
for _t, _u in (("[Verified] 第二輪修正：資產負債表（季）2026.2Q 欄（富邦證券 e-Broker；資料商轉載合併報表）", "https://fubon-ebrokerdj.fbs.com.tw/z/zc/zcp/zcpa/zcpa_6223.djhtm"),
               ("[Verified] 第二輪修正：除權息表（FY2025 現金股利 22 元，除息 2026-07-09、發放 2026-08-07）", "https://www.wantgoo.com/stock/6223/dividend-policy/ex-dividend")):
    SO.cell(_so, 1, _t); SO.cell(_so, 2, _u); _so += 1
# ---------------- 第三輪修正（2026-11-06；合併前）：展示與說明字串（fixes_round3 第 14、16、22、23、24、30 項） ----------------
# 只改說明字串、列名與 README 舊說明；數值變動只來自各公司專屬修正（見呼叫處）。共用模組 tools/fcff_dcf.py v2 不改，說明字串在此覆寫。
def _r3_text(wb, stub_lab, px_old_dates=(), px_new_date="2026-11-04", extra=()):
    """stub_lab：stub FCFF 實際口徑（取代模組預設字樣「第一年 FCFF × stub_frac」）；px_old_dates：README／Val 公式內寫死的舊現價日期（改為 px_new_date）"""
    import re as _re
    subs = list(extra) + [
        ("情境 A（樂觀）", "情境 A（順利）"), ("情境 B（基準）", "情境 B（平平）"), ("情境 C（保守）", "情境 C（不如預期）"), ("情境 C（下檔）", "情境 C（不如預期）"),
        ("隱含價（樂觀）", "隱含價（順利）"), ("隱含價（基準）", "隱含價（平平）"), ("隱含價（保守）", "隱含價（不如預期）"), ("隱含價（下檔）", "隱含價（不如預期）"),
        ("已逐份抓取", "已逐份讀取"), ("未逐份抓取", "未逐份讀取"), ("已抓取", "已讀取"), ("抓取", "讀取"), ("無法開啟", "未取得"), ("取不到", "未取得"),
        ("原樣取自 " + "claude" + "/html-v1-" + "nvidia", "tools/fcff_dcf.py v2"),   # 舊說明字樣（字串拆開，避免本檔含該字樣）
        ("stub FCFF＝第一年 FCFF × stub_frac", "stub FCFF＝" + stub_lab), ("（第一年 FCFF × stub_frac）", "（" + stub_lab + "）"),
        ("stub FCFF＝各路徑第一年 FCFF × 本值（年度比例）", "stub FCFF＝" + stub_lab),
    ]
    n = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str):
                    continue
                w = v
                for a, b in subs:
                    w = _re.sub(a, b, w) if a.startswith("(?") else w.replace(a, b)
                if ws.title in ("README", "Val") and w.startswith("="):
                    for d in px_old_dates:
                        w = w.replace(f"（{d}）", f"（{px_new_date}）")
                # (22) README「重點觀察 1」：刪除 2026-10-29 相對倍數調整前撰寫的舊說明（數字已過時）
                if ws.title == "README" and w.startswith(('="重點觀察 1：', '="1. ')) and '&"以下為 2026-10-29 相對倍數調整前撰寫的說明' in w:
                    w = w[:w.index('&"以下為 2026-10-29 相對倍數調整前撰寫的說明')]
                if ws.title == "README" and "重點觀察 1 的第一句已改為公式；重點觀察 2、3 與其他說明中的目標價與上檔空間數字為調整前撰寫，以 Val 頁為準。" in w:
                    w = w.replace("重點觀察 1 的第一句已改為公式；重點觀察 2、3 與其他說明中的目標價與上檔空間數字為調整前撰寫，以 Val 頁為準。",
                                  "重點觀察 1 的第一句已改為公式；第三輪修正（2026-11-06）刪除重點觀察 1 中調整前撰寫的舊說明；重點觀察 2、3 為當時撰寫的說明，目標價與上檔空間以 Val 頁為準。")
                # (15) 情境驅動對照：收斂法列名改中性（apply_in_layout 取情境 C 列名，會帶「（不如預期）」）
                if ws.title == "In" and c.column == 2 and ws.cell(c.row, 1).value == "scn_fade_g" and "收斂目標" in w:
                    w = "FY2032 營收年增收斂目標（A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt）"
                # (24) 上檔空間級距列名
                if ws.title == "Val" and c.column == 1 and w == "上檔空間級距":
                    w = "上檔空間級距（六級，供分組）"
                    e = ws.cell(c.row, 5)
                    e.value = (str(e.value) + "；" if e.value else "") + "六級只供分組比較；投資建議依下一列的五級固定規則"
                # (16) Sens「g ±1pt」：g 受 rf 上限時列名改「g −1pt／上限 rf」（公式判斷）
                if ws.title == "Sens" and c.column == 1 and w == "永續成長率 g ±1pt":
                    w = '=IF(g_tv_hi<g_tv+0.01-0.000001,"永續成長率 g −1pt／上限 rf","永續成長率 g ±1pt")'
                if w != v:
                    c.value = w; n += 1
    return n
RD["A1"] = RD["A1"].value + "；v0.2.3（2026-11-06）第三輪修正（合併前）：現價與同業報價統一到 2026-11-04 收盤、stub 期 FCFF 改 FY2026 錨點、重點 2 主因措辭、刪除 v0.1 舊重點觀察、展示字串統一"
for _row_ in RD.iter_rows():   # 第三輪修正（fixes_round3 第 22 項）：v0.1 撰寫的重點觀察 2、3（舊股東現金流 DCF 數字）刪除
    for _c_ in _row_:
        if isinstance(_c_.value, str) and _c_.value.startswith(("重點觀察 2：（v0.1 撰寫", "重點觀察 3：（v0.1 撰寫")):
            _c_.value = _c_.value[:7] + "（已刪除）v0.1 撰寫的舊說明，數字為舊股東現金流 DCF，已過時；現行重點見本頁「展示層」重點各列（第三輪修正 2026-11-06）"
_r3_text(wb, "含 stub 期會計年度 FY2026（日曆年）FCFF × stub_frac", px_old_dates=("2026-10-30",))
# ---------------- 工作單 px1105（2026-11-06；Andy 07:28 價格、03:14 情境名稱）：現價與同業報價改 2026-11-05 收盤；情境名稱改回 樂觀／基準／保守 ----------------
# (1) 現價 px、Comparable 同業前瞻 P/E（現行倍數 × 11-05 收盤 ÷ 現行報價日 11-04 收盤；共識前瞻 EPS 不變）、上市關聯企業市值與換算匯率：
#     一律 Yahoo Finance 日線收盤 2026-11-05。不改 rf、共識 EPS、預測用匯率與模型假設。
# (2) 情境名稱「情境 A（順利）／B（平平）／C（不如預期）」改回「情境 A（樂觀）／B（基準）／C（保守）」（取代第三輪修正第 23 項）；
#     README 的版本沿革列（v0. 開頭）與 A1 版本串維持當時原文。
import re as _re4
PX4_OLD = {"LRCX": 221.43, "KLAC": 149.79, "AMAT": 369.4, "ASML": 1496.3, "8035.T": 9663, "6920.T": 39130, "6146.T": 47370, "6857.T": 34570, "6525.T": 6400, "7729.T": 14920, "TER": 250.99, "COHU": 43.98, "FORM": 85.24, "2449.TW": 248.5, "3711.TW": 627, "AMKR": 35.66, "6239.TW": 240.5, "6257.TW": 190.5, "8150.TW": 84.1, "6223.TWO": 4135, "TPRO.MI": 22.62}
PX4_NEW = {"LRCX": 185.2, "KLAC": 129.8, "AMAT": 319.25, "ASML": 1356.65, "8035.T": 8753, "6920.T": 33570, "6146.T": 41450, "6857.T": 29485, "6525.T": 5400, "7729.T": 12635, "TER": 212.74, "COHU": 34.9, "FORM": 71.76, "2449.TW": 228.5, "3711.TW": 572, "AMKR": 30.49, "6239.TW": 220, "6257.TW": 173, "8150.TW": 76, "6223.TWO": 3725, "TPRO.MI": 20.52}
FX4 = {"USDTWD": (32.733, 33.034), "USDEUR": (0.8923, 0.8904)}   # 1 美元兌當地幣：2026-11-04 → 2026-11-05（Yahoo Finance）
SCN4 = (("不如預期", "保守"), ("順利", "樂觀"), ("平平", "基準"))   # 本模型內三詞只作情境名稱使用（逐格核對過）
_n4 = lambda x: f"{x:,}" if isinstance(x, int) or float(x) != int(x) else f"{int(x):,}"


def _px1105(wb, tk, ver, subs=(), static=None, formula_subs=()):
    INw, Vw, RDw = wb["In"], wb["Val"], wb["README"]
    # 現價
    r = next(r for r in range(1, INw.max_row + 1) if INw.cell(r, 1).value == "px")
    old = INw.cell(r, 5).value
    assert abs(old - PX4_OLD[tk]) < 1e-9, (tk, old, PX4_OLD[tk])
    INw.cell(r, 5).value = PX4_NEW[tk]
    INw.cell(r, 2).value = _re4.sub(r"\d{4}-\d{2}-\d{2} 收盤", "2026-11-05 收盤", str(INw.cell(r, 2).value))
    INw.cell(r, 8).value = f"Yahoo Finance 日線收盤 2026-11-05：{_n4(PX4_NEW[tk])}（{tk}）"
    INw.cell(r, 9).value = f"工作單 px1105（2026-11-06）：現價改 2026-11-05 收盤（原 {_n4(old)}，Yahoo Finance 日線收盤 2026-11-04）"
    # Comparable 同業前瞻 P/E
    h = next(r for r in range(1, Vw.max_row + 1) if str(Vw.cell(r, 1).value or "").startswith("0.2 Comparable"))
    e = next(r for r in range(h, Vw.max_row + 1) if str(Vw.cell(r, 1).value or "").startswith("同業前瞻 P/E 中位數"))
    peer_rows, out = set(), []
    for rr in range(h + 2, e):
        t, pe, d = Vw.cell(rr, 2).value, Vw.cell(rr, 3).value, Vw.cell(rr, 4).value
        if not (isinstance(t, str) and d == "2026-11-04"):
            continue
        k = t.split("／")[-1]
        p0, p1 = PX4_OLD[k], PX4_NEW[k]
        if isinstance(pe, (int, float)):
            new = round(pe * p1 / p0, 2)
            note = f"工作單 px1105：換算到 2026-11-05＝現行 {pe}（2026-11-04）× 11-05 收盤 {_n4(p1)} ÷ 11-04 收盤 {_n4(p0)}（共識前瞻 EPS 不變；Yahoo Finance 日線收盤 2026-11-05）"
        else:
            m = _re4.match(r"^=\(2\*([\d.]+)/([\d.]+)\)/", pe)
            if m:   # ADS 換算：本地股價 × 2 ÷ 匯率
                assert abs(float(m.group(1)) - p0) < 1e-9 and abs(float(m.group(2)) - FX4["USDTWD"][0]) < 1e-9, pe
                f0, f1 = FX4["USDTWD"]
                new = f"=(2*{p1:g}/{f1:g})/" + pe[m.end():]
                note = f"工作單 px1105：分子改 {k} 2026-11-05 收盤 {_n4(p1)} × 2 ÷ USD/TWD {f1:g}（原 {_n4(p0)}、{f0:g}；Yahoo Finance 日線收盤 2026-11-05；前瞻 EPS 不變）"
            else:
                m = _re4.match(r"^=([\d.]+)/", pe)
                assert m and abs(float(m.group(1)) - p0) < 1e-9, (pe, p0)
                new = f"={p1:g}/" + pe[m.end():]
                note = f"工作單 px1105：分子改 2026-11-05 收盤 {_n4(p1)}（原 11-04 收盤 {_n4(p0)}；Yahoo Finance 日線收盤 2026-11-05；前瞻 EPS 不變）"
        Vw.cell(rr, 3).value = new
        Vw.cell(rr, 4).value = "2026-11-05"
        Vw.cell(rr, 5).value = str(Vw.cell(rr, 5).value or "") + "；" + note
        peer_rows.add(rr); out.append((k, pe, new))
    assert out, "找不到 2026-11-04 的同業報價"
    # 其他寫死的公式常數（上市關聯企業市值、匯率等）
    for a, b in formula_subs:
        hit = 0
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and a in c.value:
                        c.value = c.value.replace(a, b); hit += 1
        assert hit, a
    # 說明字串：現價日期與各公司專屬字串；情境名稱
    hist = lambda ws, c, v: ws.title == "README" and (c.coordinate == "A1" or _re4.match(r'^(="|=)?v\d+\.', v))
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if (ws.title, c.coordinate) in (static or {}):
                    c.value = static[(ws.title, c.coordinate)]; continue
                if not isinstance(v, str) or hist(ws, c, v):
                    continue
                w = v
                for a, b in subs:
                    w = w.replace(a, b)
                if ws.title in ("Val", "README") and not (ws.title == "Val" and c.row in peer_rows):
                    w = _re4.sub(r"2026-11-04 收盤 [\d,]+", f"2026-11-05 收盤 {_n4(PX4_NEW[tk])}", w)
                    w = w.replace("2026-11-04 收盤", "2026-11-05 收盤")
                for a, b in SCN4:
                    w = w.replace(a, b)
                if w != v:
                    c.value = w
    # 版本
    RDw["A1"] = RDw["A1"].value + f"；{ver}（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守"
    RDw.cell(RDw.max_row + 2, 1, f"{ver}：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守")
    return out
R4_PE = _px1105(wb, "6223.TWO", "v0.2.4", subs=(("現價 4,135（2026-11-04 收盤；第三輪修正起全批統一價格日）", "現價 3,725（2026-11-05 收盤；工作單 px1105 起全批統一價格日）"), ('&"（2026-11-04）"&', '&"（2026-11-05）"&'), ("v0.2.3 起現價為 Yahoo Finance 日線收盤 2026-11-04（4,135）", "v0.2.3 起現價為 Yahoo Finance 日線收盤 2026-11-04（4,135）；v0.2.4 起為 2026-11-05（3,725）")), static={("README", "A46"): 'v0.2.3（2026-11-06）第三輪修正（合併前）：(1) 現價改 2026-11-04 收盤 4,135 元（Yahoo Finance；原 2026-10-30 收盤 4,610）；Comparable 同業前瞻 P/E 改為 11-04 收盤 ÷ 資料商前瞻 EPS（中位數 24.1 倍，原 30.3 倍）；(2) stub 期 FCFF 改用含 stub 期的會計年度 FY2026 FCFF × stub_frac（情境 B 0.29；原 FY2027 FCFF × 0.504＝1.33；Sens 各案例同式）；(3) 重點 2 的 DCF 主因改寫為終值（RONIC＝WACC、g、隱含終值倍數）與擴產期資本支出／營運資金，不是折現率；(4) 刪除 v0.1 撰寫的重點觀察 2、3（舊 DCF 數字）；情境名稱統一為 A（順利）／B（平平）／C（不如預期）、級距列名、Sens g 列名、stub 口徑說明。DCF 目標價 1,484 → 1,473 元、加權目標價 2,386 → 2,040 元、上檔空間 −48.2% → -50.7%、投資建議放空 → 強力放空。'})

# v0.2.5（2026-11-15）：三層協調 C4（規則 v1.4.2；tools/coord/）兩讀數目標價（Coord 頁；快照 mpi/coord_alt.json）＋個股 HTML 版面規格 v1.3＋C0（實績）（mpi/v025_post.py）
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD  # noqa: E402
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR:
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import v025_post as P25  # noqa: E402
    print(P25.apply(wb, SIL, _CR))
    import v026_post as P26  # noqa: E402  v0.2.6：滾入 3Q26 財報、資產負債表日 9-30（版號與本版要點）
    print(P26.apply(wb))

# v0.2.7（2026-11-16）：工作單 px1113——現價與同業報價改 2026-11-13 收盤（mpi/px1113_post.py；只改價格輸入與說明文字）
import px1113_post as P1113  # noqa: E402
_HERE = os.path.dirname(os.path.abspath(__file__))
_N1113 = open(os.path.join(_HERE, "px1113_note.txt"), encoding="utf-8").read().strip() if os.path.exists(os.path.join(_HERE, "px1113_note.txt")) else "v0.2.7（2026-11-16）：現價與同業報價改 2026-11-13 收盤（工作單 px1113）。"
print(P1113.apply(wb, _HERE, dict(ver="v0.2.7", old_ver="v0.2.6", tk="6223.TWO", note=_N1113 + " ",
                                  extra_subs=(("v0.2.4 起為 2026-11-05（3,725）", "v0.2.4 起為 2026-11-05（3,725）；v0.2.7 起為 2026-11-13（%s）" % format(P1113.px("6223.TWO"), ",.10g")),))))
# v0.2.8（2026-11-21）：工作單 px1120——現價與同業報價改 2026-11-20 收盤（mpi/px1120_post.py；只改價格輸入與說明文字）
import px1120_post as P1120  # noqa: E402
_N1120 = open(os.path.join(_HERE, "px1120_readme.txt"), encoding="utf-8").read().strip() if os.path.exists(os.path.join(_HERE, "px1120_readme.txt")) else "v0.2.8（2026-11-21）：現價與同業報價改 2026-11-20 收盤（工作單 px1120）。"
print(P1120.apply(wb, _HERE, dict(ver="v0.2.8", old_ver="v0.2.7", tk="6223.TWO", old_date="2026-11-13", note=_N1120 + " ",
                                  extra_subs=(("v0.2.7 起為 2026-11-13（4,670）", "v0.2.7 起為 2026-11-13（4,670）；v0.2.8 起為 2026-11-20（%s）" % format(P1120.px("6223.TWO"), ",.10g")),))))
# v0.2.9（2026-12-07，Gemini G-A01 第 07 批）：版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev='v0.2.8', ver='v0.2.9', built="2026-12-07", note='依 115 年第三季合併財務報告（核閱）與 114 年度合併財務報告（查核）更正（Gemini G-A01 第 07 批 A01-mpi-01、02、03）——(1) 債務本金 9.662 → 10.147：補列一年內到期長期借款 0.096、旺矽六改面額 5.000（原帳面 4.583），刪去資料商差額 0.029；(2) 12 個月內股利改最近一次已發放年度：114 年度現金股利 2,159,589 千元 ÷ 評價用股數＝22.04 元（原 FY2025 發放率 × FY2026 錨點 EPS＝45.50 元；規格 3a）；(3) FY2025 營收、毛利、營業利益、淨利與 FY2024 毛利、營業利益、EPS 改查核財報（原 FY2025 毛利用券商毛利率 57.4%）；(4) 借款利率、可轉債轉換價（6,201.80 元）改寫財報揭露值，情境 B 顆數係數說明改讀 um28_B／um29_B。以 12 月 4 日收盤計加權目標價 1,793.63 → 1,802.75，強力放空不變', short='債務本金、股利、FY2025 查核實績（Gemini G-A01 第 07 批）'))
print(_vn.apply(wb, prev='v0.2.9', ver='v0.2.10', built="2026-12-19", note='依 Gemini G-A01R2 第 07 批 A02-mpi-01 更正：稅率 tax_w 的 FY2024、FY2025 改用財報所得稅費用 ÷ 稅前淨利（原為 1 − 淨利 ÷ 稅前，含停業單位與非控制權益），17.36% → 17.31%；In 頁說明改正'))
# v0.3（2026-12-24）：2027 年營收、費用率與 4Q26 改對齊公司法說與月營收（見 README.md v0.3）
print(_vn.apply(wb, prev='v0.2.10', ver='v0.3', built="2026-12-24", note='假設改用公司自己的數據：(1) 4Q26 營收季增 7.5% → 16.2%（10、11 月月營收，12 月假設持平）；(2) 份額與價格相對值 2027 年 B 1.00 → 1.24、A 1.05 → 1.35、C 0.92 → 1.00（對齊公司「2027 年營收至少成長五成」反推，非獨立推導）；(3) 營業費用彈性 0.6 → 1.0（對齊公司 2027 年費用率 23–25%）；(4) 2027 年毛利率 B 59.5% → 60%、A 60% → 61%', short='假設改對齊公司月營收與 2027 年法說說法（營收至少 +50%、費用率 23–25%、毛利率六成以上）'))
import os as _o2, sys as _s2; _s2.path.insert(0, _o2.path.join(_o2.path.dirname(_o2.path.dirname(_o2.path.abspath(__file__))), "tools")); import text_fix as _tfx; print(_tfx.apply(wb, _o2.path.dirname(_o2.path.abspath(__file__))))  # 改值後同步說明文字
import sys as _s, os as _o0; _s.path.insert(0, _o0.path.join(_o0.path.dirname(_o0.path.dirname(_o0.path.abspath(__file__))), "tools")); import ntm_weights as _nw; _nw.add(wb)   # 同業法年度權重隨股價日自動算（2026-12-31）
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "mpi")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("MPI_ROWMAP"):
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK, "VAL": VAL, "INROW": INROW, "SENS_LAST": SENS_LAST, "SENS_NOTE": SENS_NOTE,
               "RECON_LAST": RECON_LAST, "RULE_ROWS": rule_rows, "RB0": RB0, "WMT_NOTE": WMT_NOTE, "UN_NOTE": UN_NOTE, "T": T, "T10": T10, "TPS0": TPS0, "PEER_LAST": PEER_LAST,
               "O": O, "CY0": CY0, "R30": R30, "W0": W0, "OBS_ROW0": OBS_ROW0, "CHK_SEG": CHK_SEG, "README_N": len(lines)},
              open(os.environ["MPI_ROWMAP"], "w"), ensure_ascii=False, indent=1)
