# Lam Research（LRCX）收支與估值模型 v0.3.1（AI 半導體 Project 步驟 5：設備與材料）
# 用法：python3 lrcx/build_lrcx.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度 7 月到隔年 6 月（以 6 月最後一個星期日結束）：FY2027＝2026-07～2027-06。金額：十億美元（US$B）；EPS 美元。
# 樣板：advantest/（工作表結構、三情境、Val 列標籤、設備股共用循環規則）。
import sys, os, glob
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
import cycle_position as CP
import fcff_dcf as FD   # v0.3：標準版 DCF（無槓桿自由現金流＋WACC）共用模組
sys.path.insert(0, os.path.join(ROOT, "siliconomics")); import reader as SIL   # v0.3.5：三層協調 C4 另一側讀數建置（SIL.COORD_ALT）在主引擎使用，故提前讀入

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
KEY = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook()
def hdr(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
SC = ("A", "B", "C")

# ---------------- 讀入設備市場模型成品（唯讀；不修改） ----------------
def only(pattern):
    fs = glob.glob(os.path.join(ROOT, pattern))
    assert len(fs) == 1, (pattern, fs)
    return fs[0]
EQ_F = only("markets/equipment/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)
ws_ = openpyxl.load_workbook(EQ_F, data_only=True)["Mkt"]
EQ = {}      # (情境, 分項) -> ([CY2025..CY2029], 來源)
LABS = {"先進邏輯（台積電設備＋其他代工中屬先進者）〔AI〕": "adv", "其他代工與邏輯": "ofl", "DRAM（含 HBM）〔AI〕": "dram", "NAND": "nand", "晶圓前段設備": "wfe"}
cur = None
for r in ws_.iter_rows():
    lab = r[0].value
    if isinstance(lab, str) and lab.startswith("5A."): cur = "A"
    elif isinstance(lab, str) and lab.startswith("5B."): cur = "B"
    elif isinstance(lab, str) and lab.startswith("5C."): cur = "C"
    elif isinstance(lab, str) and lab.startswith("6."): cur = None
    if cur and lab in LABS:
        EQ[(cur, LABS[lab])] = ([r[2 + j].value for j in range(5)], f"{rel(EQ_F)}｜Mkt!C{r[0].row}:G{r[0].row}")
assert len(EQ) == 15 and all(v is not None for k in EQ for v in EQ[k][0]), sorted(EQ)
for k in ("adv", "ofl", "dram", "nand"):   # 2025–2026 三情境相同（設備市場模型 v0.2 起 2027 年也分情境）
    for j in range(2):
        assert abs(EQ[("A", k)][0][j] - EQ[("C", k)][0][j]) < 1e-9
PEAK, PEAK_SRC = CP.peak_years(ROOT)
def _wg(s, y):   # 晶圓前段設備年增文字（讀設備市場成品，不寫死）
    v = EQ[(s, "wfe")][0]; return f"{v[y - 2025] / v[y - 2026] - 1:+.0%}".replace("-", "−")
WGT = {s: f"2027 {_wg(s, 2027)}、2028 {_wg(s, 2028)}、2029 {_wg(s, 2029)}" for s in SC}

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億美元（US$B）；EPS 美元。每個輸入附兩個來源（來源2 找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。公司財報（8-K 新聞稿、10-K、10-Q）取自 SEC EDGAR 原文；法說內容取自逐字稿摘要（Motley Fool、MarketBeat、TIKR）"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)

SEGN = {"fl": "代工與邏輯（先進邏輯＋其他代工與邏輯）", "dram": "DRAM（含 HBM）", "nand": "NAND"}
sec("A. 晶圓前段設備市場（讀 markets/equipment 成品 Mkt 頁 5A／5B／5C；三情境；日曆年 US$B；唯讀，不另估）")
for s in SC:
    for k, nm in (("adv", "先進邏輯〔AI〕"), ("ofl", "其他代工與邏輯"), ("dram", "DRAM（含 HBM）〔AI〕"), ("nand", "NAND"), ("wfe", "晶圓前段設備合計")):
        for j, y in enumerate(range(2025, 2030)):
            inp(f"{k}{s}_{y % 100}", f"{nm} CY{y}（情境 {s}）", "US$B", None, EQ[(s, k)][0][j], None, "Derived", EQ[(s, k)][1] if j == 0 else "同上",
                "markets/equipment：公司資本支出 × 設備占比＋其他廠；2028 起 B、C 乘情境係數（Assumed）" if j == 0 else "")
for s in SC:
    inp(f"pk_{s}", f"情境 {s}：設備市場見頂年度（日曆年；循環位置規則用）", "年", None, PEAK[s], None, "Derived", PEAK_SRC[s],
        "設備股共用規則（tools/cycle_position.py）：FY(t) 早於見頂年＝中段、等於＝見頂、晚於＝谷底" if s == "A" else "同上")

sec("B. 系統營收的情境與份額參數")
inp("h1s", "上半年（1–6 月）占日曆年系統營收與 CSBG 的比例（CY→FY 轉換用）", "%", 0.45, 0.50, 0.55, "Assumed", "無：FY(t)＝CY(t−1) 下半＋CY(t) 上半；基準各半", "CY2026 實績＋指引：上半 8.0、下半 11.8（系統）——成長年下半較高，故區間 45–55%")
inp("drift", "相對 WFE 分項的份額漂移（每年，CY2027 起）", "%/年", -0.02, 0.0, 0.02, "Assumed", "無：基準為 0（CY2026 的份額錨點延續）",
    "公司稱 CY2026 為連續第三年優於 WFE、SAM 占 WFE 比重上升約 4 個百分點（Interested-party）；不放進基準，只在 Sens 列 ±2%")
inp("cn_sh", "中國占系統營收比重（以 FY2026 中國占總營收代用）", "%", 0.26, 0.34, 0.43, "Verified", "Lam FY2026 10-K：中國占營收 34%（FY2025 34%）",
    "季別：FY26 Q1 43%、Q2 35%、Q3 34%、Q4 26%、FY27 Q1 35%（8-K）；低／高＝季別最小／最大。系統營收的中國比重未揭露（Assumed 同總營收）")
inp("cutC", "情境 C：出口管制加嚴，中國系統營收折損（CY2027 起）", "%", 0.20, 0.40, 0.60, "Assumed",
    "Analogy：2022-10 美國出口管制，公司估 2023 年營收影響 US$2.0–2.5B（techwireasia 轉述；當時中國約占營收 30%），約為中國營收的三到四成",
    "美國 S.6088 法案：國會 2026 年 12 月 21 日通過，總統說不簽名但讓它生效，預計 2027 年 1 月 1 日成為法律。條文第 3 條：90 天內列出清單，150 天內（最多再延 90 天）管制上路並要求盟國跟進。關鍵設備（浸潤式 DUV、3B001／3B002 項目、先進矽穿孔沉積與蝕刻、先進混合與熱壓鍵合）對全中國都要許可並推定駁回，只有既有外資廠除外；先進製程與已受限的中國廠，連其他受管制設備也禁止、維修要許可。保守情境 CY2027 起少四成，低 20%、高 60%。CSBG 未套用")
inp("cut_sens", "Sens：中國系統營收折損（情境 A，CY2027 起）", "%", 0.0, 0.20, 0.40, "Assumed", "同 cutAB：基準 20%（舊有管制已反映在 CY2026 錨點）", "低欄＝不折損、高欄＝40%（Sens 用）")
inp("csq2_g", "FY2027 Q2 CSBG 相對 Q1 的變化（拆分指引營收用）", "%", -0.05, 0.0, 0.10, "Assumed", "無：公司只給總營收指引 8.6",
    "結果檢查：CY2026 CSBG 年增＝33%（公司稱逾 30%，Recon）")

sec("C. 客戶支援事業群 CSBG（服務、備件、升級、Reliant 成熟製程設備）")
inp("g_cs27", "CSBG CY2027 年增", "%", 0.10, 0.15, 0.20, "Interested-party", "Lam FQ1-27 法說（2026-10-21）：CY2027 成長逾 15%（Motley Fool 逐字稿）", "第二來源：未找到。低／高 Assumed")
for s, g in (("A", 0.12), ("B", 0.06), ("C", -0.03)):
    inp(f"g_cs_{s}", f"CSBG CY2028–29 年增（{s}）", "%", g - 0.04, g, g + 0.04, "Assumed",
        "無：裝機量（公司稱逾 10 萬腔體）持續增加、記憶體稼動率隨情境；C 含 NAND 升級潮結束（公司稱 2027 年結束）", "—")

sec("D. 毛利率與營業費用（兩點推導：FY2026 實績與 FY2027 上半〔Q1 實績＋Q2 指引〕年化；不寫死利益率）")
inp("rev_h1", "FY2027 上半營收年化（Q1 實績＋Q2 指引）× 2", "US$B", None, "=2*(q1_rev+g_q2rev)", None, "Derived", "Q 頁", "—")
inp("gm_h1", "FY2027 上半毛利率（Q1 實績＋Q2 指引 52.5%）", "%", None, "=(q1_gp+g_q2gm*g_q2rev)/(q1_rev+g_q2rev)", None, "Derived", "Q 頁", "—")
inp("gm_b", "毛利率斜率（每單位 ln 營收）", "pt", None, "=(gm_h1-a26_gp/a26_rev)/(LN(rev_h1)-LN(a26_rev))", None, "Derived",
    "兩點：FY2026（營收 23.2、毛利率 50.5%）、FY2027 上半年化（33.6、52.4%）", "對數形式：規模效益遞減；FY2025→FY2026 的斜率較大（7.8），未採")
inp("gm_a", "毛利率截距", "%", None, "=a26_gp/a26_rev-gm_b*LN(a26_rev)", None, "Derived", "同上", "公司長期目標毛利率 mid-50s（Interested-party）；對照見 Recon")
inp("opx_h1", "FY2027 上半營業費用年化（Q1 實績＋Q2 指引〔毛利率 − 營益率〕× 營收）× 2", "US$B", None, "=2*(q1_opx+(g_q2gm-g_q2om)*g_q2rev)", None, "Derived", "Q 頁", "—")
inp("opex_var", "營業費用變動部分占營收（兩點斜率）", "%", None, "=(opx_h1-a26_opx)/(rev_h1-a26_rev)", None, "Derived", "（上半年化 − FY2026）÷（營收差）", "—")
inp("opex_fix", "營業費用固定部分", "US$B", None, "=a26_opx-opex_var*a26_rev", None, "Derived", "FY2026 營業費用 − 變動 × 營收", "—")
inp("phi", "營業費用中變動部分占比（FY2026；Sens 用）", "%", 0.15, "=opex_var*a26_rev/a26_opx", 0.50, "Derived", "基準＝兩點推導值；低／高 Assumed", "—")

sec("E. 業外、稅率、股數")
inp("oth_inc", "業外收益淨額（每年）", "US$B", 0.0, 0.10, 0.20, "Assumed", "FY2026 0.063、FY2025 0.057、FY27 Q1 0.028（8-K）", "含遞延薪酬資產評價，波動大")
inp("tax", "有效稅率", "%", 0.13, 0.165, 0.19, "Interested-party", "Lam FQ1-27 法說：非 GAAP 稅率 16.5%，12 月季「及之後」預期在此範圍（Motley Fool 逐字稿）",
    "GAAP：FY27 Q1 16.9%（559.1÷3,312.2，8-K）；FY2026 12.1%、FY2025 10.1%（偏低，不當基準）")
inp("sh_27", "FY2027 稀釋股數", "十億股", None, 1.253, None, "Interested-party", "公司 12 月季指引：稀釋股數 1.253B（8-K 2026-10-21）", "FY27 Q1 實績 1.2558B（10-Q）")
inp("bb", "FY2028 起每年股數淨減少（庫藏股）", "%/年", 0.0, 0.015, 0.03, "Assumed", "FY2025→FY2026 稀釋股數 1.2901→1.2611（−2.2%，10-K）", "公司長期目標：自由現金流 85% 回饋股東（Interested-party）")

sec("F. 公司指引（FY2027 Q2＝2026-10～12 月季；2026-10-21 公布）、法說說法、共識與股價")
inp("g_q2rev", "指引營收 FY27 Q2", "US$B", 8.2, 8.6, 9.0, "Interested-party", "Lam 8-K 新聞稿（2026-10-21）：8.60 ± 0.40", "Motley Fool 逐字稿同")
inp("g_q2gm", "指引毛利率 FY27 Q2", "%", 0.515, 0.525, 0.535, "Interested-party", "同上：52.5% ± 1%", "同上")
inp("g_q2om", "指引營業利益率 FY27 Q2", "%", 0.395, 0.405, 0.415, "Interested-party", "同上：40.5% ± 1%", "同上")
inp("g_q2eps", "指引稀釋 EPS FY27 Q2", "US$", 2.18, 2.33, 2.48, "Interested-party", "同上：2.33 ± 0.15", "同上")
inp("co_wfe26", "公司估 CY2026 WFE（mid-$150B）", "US$B", None, 155, None, "Interested-party", "Lam FQ1-27 法說：mid-$150B（年初 mid-$130B）", "GuruFocus／BigGo 法說摘要；公司 WFE 口徑與 SEMI 不同")
inp("co_wfe25", "公司估 CY2025 WFE（約 $110B）", "US$B", None, 110, None, "Interested-party", "Lam FQ2-26 法說（2026-01-28）：約 110（TIKR 摘要）", "第二來源：未找到")
inp("co_wfe27", "公司初步看 CY2027 WFE（逾 $200B）", "US$B", None, 200, None, "Interested-party", "Lam FQ1-27 法說：more than $200B；DRAM 成長最多，其次代工邏輯、NAND", "GuruFocus 法說摘要")
inp("co_sys26", "公司：CY2026 系統營收年增（well over 40%）", "%", None, 0.40, None, "Interested-party", "Lam FQ1-27 法說（含 12 月季指引中點）", "下限值；Recon 用")
inp("co_cs26", "公司：CY2026 CSBG 年增（逾 30%）", "%", None, 0.30, None, "Interested-party", "Lam FQ1-27 法說", "下限值；Recon 用")
inp("cons_eps27", "共識 EPS FY2027（Yahoo）", "US$", None, 9.65, None, "Interested-party", "Yahoo Finance 共識 2026-11-17（docs/workorders/20261117_新增五家_Yahoo基本面快照.md）", "前版 Yahoo 2026-10-23：9.63；stockanalysis 9.48（2026-10-22）")
inp("cons_eps27b", "共識 EPS FY2027（stockanalysis）", "US$", None, 9.48, None, "Interested-party", "stockanalysis forecast（2026-10-22 更新）", "—")
inp("cons_rev27", "共識營收 FY2027（Yahoo）", "US$B", None, 35.39, None, "Interested-party", "Yahoo Finance analysis", "stockanalysis 34.9")
inp("cons_eps28", "共識 EPS FY2028（Yahoo）", "US$", None, 12.24, None, "Interested-party", "Yahoo Finance 共識 2026-11-17（docs/workorders/20261117_新增五家_Yahoo基本面快照.md）", "前版 Yahoo 2026-10-23：12.15（低 10.41／高 15.12）")
inp("cons_rev28", "共識營收 FY2028（Yahoo）", "US$B", None, 42.68, None, "Interested-party", "Yahoo Finance analysis", "第二來源：未找到")
inp("px", "股價（stockanalysis 2026-10-23 收盤）", "US$", None, 230.10, None, "Interested-party", "stockanalysis.com（2026-10-23 16:00 EDT）", "digrin 月資料 2026-10：230.10")
inp("sa_fpe", "遠期 P/E（stockanalysis）", "x", None, 22.39, None, "Interested-party", "stockanalysis.com", "自算見 Val")
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}", "%", None, w, None, "Assumed", "Andy 可改", "三者合計應為 100%（Val 第 0 節檢查）")

# v0.3：標準版 DCF（無槓桿自由現金流＋WACC；tools/fcff_dcf.py）的 In 參數。評價日 v0.3.1 起改為 2026-12-31（原 FY2026 年底 2026-06-28）；股價 2026-10-23；資產負債為 Q1 FY2027（2026-09-27）
UST10 = ("美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取）",
         "FRED DGS10（同一序列，https://fred.stlouisfed.org/series/DGS10）：10-28～10-30 5.05%／4.98%／4.94% 與財政部表一致；與股價同日（2026-10-23）；同 NVIDIA v0.3", "無風險利率（美國 10 年期公債殖利率，2026-10-23）")
DAM_US = ("自算產業 β：US 半導體設備 同業 7 家中位數（AMAT、LRCX、KLAC、TER、FORM、COHU、KLIC；Yahoo Finance 月報酬 2021-11～2026-10，對 S&P 500 ^GSPC 迴歸，Hamada 去槓桿、現金修正）無槓桿 β 1.75；以公司 D/E（市值）與稅率依 Hamada 重新加槓桿：β＝βU ×（1＋(1−t) × D/E）",
          "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）：採用無槓桿 β 1.503。低／高（Analogy；第二輪修正起）：β_u ∓ beta_du（0.3），各自依公司 D/E 與稅率重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）；取代 Damodaran 美國產業表")
CRP_US = (0.0, "Assumed", "美國等成熟市場：0（同 NVIDIA v0.3；Damodaran 2026-01-05 表美國 Aa1、CRP 0.23%，本模型不加）", "非美國市場：Damodaran 最新 Country Risk Premium 表（Andy 2026-11-05 20:45）")
SA = "stockanalysis.com LRCX 財報（US$M，2026-11-05 讀取）"
SAQ = "stockanalysis.com LRCX 季度資產負債表（Q1 FY2027，2026-09-27；US$M；2026-11-05 讀取）https://stockanalysis.com/stocks/lrcx/financials/balance-sheet/?p=quarterly"
RELEV = "*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v))"
for _row in FD.in_rows(dict(
        date="2026-12-31（v0.3.1 起；FY2027 只計評價日後 6 個月；淨現金為 Q1 FY2027 資產負債表 2026-09-27）", amt="US$B", shu="十億股", ccy="US$",
        rf=(0.0500,) + UST10,
        stub=dict(bs_date="2026-09-27", val_date="2026-12-31", bs_src=SAQ + "；Lam 10-Q（Q1 FY2027，最新已公布一季）",
                  div=("=0.33*sh_v", "Verified", "公司新聞稿 2026-08-27（季股利調升 27% 至每股 0.33 美元；登記日 2026-09-23、2026-10-14 發放，落在 2026-09-27～2026-12-31，發放前仍在資產負債表現金內）× 評價用股數 sh_v（https://www.placera.se/pressmeddelanden/lam-research-lam-research-corporation-announces-a-27-increase-in-quarterly-dividend-20260827）",
                       "下一次（2027-01 發放）建置日 2026-11-05 尚未宣告，不扣；買回無已宣告的 stub 期金額，不扣（股數沿用評價用稀釋股數，與 FCFF 一致）")),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived") + DAM_US,
        crp=CRP_US,
        kd=("=rf+0.007", "Assumed", "rf ＋ 0.7 個百分點信用利差（科林研發長期債評等 A 級）", "負債占資本約 1%，對 WACC 影響可忽略"),
        tax_w=("=tax", "Interested-party", "＝In 頁 tax（非 GAAP 稅率 16.5%，公司指引）", "NOPAT 各年也用 tax（與 PL 淨利＝（營業利益＋業外）×（1 − tax）同一稅率）"),
        debt=("=(3.49+3732)/1000", "Verified", SAQ + "：一年內到期債務 3.49＋長期債務 3,732", "Lam 10-Q（Q1 FY2027）"),
        lease=("=387.002/1000", "Verified", "Lam 10-K（FY2026，2026-06-28）租賃附註：Total operating lease liabilities 387.002（流動 90.415＋非流動 296.587，US$M；Q1 FY2027 10-Q 未拆列）", "融資租賃已含在資產負債表「long-term debt and finance lease obligations」兩行（debt_v，10-Q 2026-09-27；10-K 稱融資租賃金額不重大），不另計以免重複；v0.3.7 以前用 stockanalysis 94.34＋305.16＝399.5（含融資租賃約 12.5，與債務重複；Gemini G-A01 第 15 批 A01-lrcx-01）"),
        cash=(7.437, "Verified", SAQ + "：現金及約當現金 7,437（無短期投資列）", "Lam 10-Q（Q1 FY2027）"),
        inv=(0, "Verified", SAQ + "：無長期投資列", "—"),
        mi=(0, "Verified", SAQ + "：無少數股權", "—"),
        t_tgt=("=(EDATE(px_date,12)-DATE(2026,12,31))/365", "目標時點（股價日＋12 個月）− 評價日 2026-12-31；由股價日自動算"),
        dps=("=1.270635/sh_v", "Derived", "最近一次已發放的年度現金股利總額 ÷ 評價用股數（規格 3a）：FY2026（2026-06-28 止）已付股利 1,270.635（US$M；Lam 10-K FY2026 合併現金流量表 Dividends paid）÷ sh_v。v0.3.7 以前用 stockanalysis 1,271 ÷ sh_27（同一口徑，四捨五入；Gemini G-A01 第 15 批 A01-lrcx-02）", "評價日到目標時點之間假設同此水準（Assumed；2026-08 季股利調升 27% 至 0.33，偏低）"),
        sh=("=sh_27", "Interested-party", "＝In 頁 sh_27（公司 12 月季指引稀釋股數 1.253B）", "回購由 FCFF 支應，評價用最近指引稀釋股數，不另推未來股數"),
        fc_da=(None, "=(0.3597/14.905+0.38628/18.436+0.44153/a26_rev)/3", None, "Derived", SA + "：近三年折舊攤銷 ÷ 營收：FY2024 359.7／14,905、FY2025 386.28／18,436、FY2026 441.53／FY2026 營收（Q 頁 a26_rev）", "Lam 10-K 現金流量表"),
        fc_cx=(None, "=(0.39667/14.905+0.75919/18.436+0.96641/a26_rev)/3", None, "Derived", SA + "：近三年資本支出 ÷ 營收：FY2024 396.67、FY2025 759.19、FY2026 966.41（US$M）", "Sens 用 fc_cx_d ±1pt"),
        fc_cx_ss=("=0.96641/a26_rev", "Assumed", "長期穩態＝FY2026 實績（擴產中，約 4% 營收）", "一致性檢查：FY2032 資本支出 ≥ 折舊 ×（1＋g）（DCF 頁）"),
        fc_wc=(0.15, "=((2.519+4.218+0.29819-0.61397-0.51672-1.418)/14.905+(3.378+4.308+0.44027-0.85421-0.61837-2.566)/18.436+(5.34+4.276+0.41574-1.302-0.6955-2.279)/a26_rev)/3", 0.35, "Derived",
               "近三年營運資金 ÷ 營收平均：營運資金＝應收＋存貨＋預付 − 應付 − 應計費用 − 預收款（" + SA + "資產負債表；其他流動負債不計）", "Sens 低／高 15%／35%（Assumed）"),
        )):
    rows.append(_row)
# 第二輪修正（2026-11-05）：β 以 β_u 重新加槓桿寫成公式；β 敏感度＝β_u ± 0.3（tools/fcff_dcf.py v2 write_sens 讀 beta_u、beta_de、beta_du）
inp("beta_u", "產業無槓桿 β（採用）：自算 US 半導體設備 同業中位數 Blume 調整", "x", None, 1.503, None, "Derived", "自算產業 β：US 半導體設備 同業中位數（Yahoo Finance 月報酬 2021-11～2026-10，對本地大盤迴歸，Hamada 去槓桿、現金修正）；見 In 頁 beta 列來源", "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務本金 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 稀釋股數 sh_v)", "與 WACC 權重同一口徑")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代上一版的「中位數 × 0.8 再 Blume／中位數未調整」")
inp("cutAB", "情境 A、B：出口管制加嚴，中國系統營收折損（CY2027 起）", "%", 0.0, 0.20, 0.40, "Assumed",
    "美國 S.6088 法案：國會 2026 年 12 月 21 日通過，總統說不簽名但讓它生效，預計 2027 年 1 月 1 日成為法律。條文第 3 條：90 天內列出清單，150 天內（最多再延 90 天）管制上路並要求盟國跟進。關鍵設備（浸潤式 DUV、3B001／3B002 項目、先進矽穿孔沉積與蝕刻、先進混合與熱壓鍵合）對全中國都要許可並推定駁回，只有既有外資廠除外；先進製程與已受限的中國廠，連其他受管制設備也禁止、維修要許可", "折損兩成是假設（範圍 0～40%）：2022 年管制類比約三到四成，這次 3B001 類先進設備多半早已受限，既有外資廠除外，成熟製程廠仍可買未列名機台，所以取一半。2027 年整年適用略偏保守，因為實際上路約在 5 月底到 8 月底。清單公布後（約 2027 年 4 月）要重定")
inp("px_date", "股價日（每週換價時自動換成最新收盤日）", "日期", None, "=DATE(2026,11,20)", None, "Verified", "同 px", "目標時點＝股價日＋12 個月")
inp("wf28", "目標時點起算未來 12 個月：FY2028 占比", "x", None, "=MIN(1,MAX(0,DATE(2028,6,30)-EDATE(px_date,12))/365)", None, "Derived", "＝目標時點到 FY2028 結束（2028-06-30）的天數 ÷ 365", "同業法的每股盈餘用")
inp("wf30", "目標時點起算未來 12 個月：FY2030 占比", "x", None, "=MAX(0,EDATE(px_date,12)-DATE(2028,6,30))/365", None, "Derived", "＝目標時點超過 FY2028 結束的天數 ÷ 365", "股價日過 2027-06-30 後才大於 0")
inp("wf29", "目標時點起算未來 12 個月：FY2029 占比", "x", None, "=1-wf28-wf30", None, "Derived", "＝1 − 另外兩年", "—")
inp("wn27", "現在起算未來 12 個月：FY2027 占比", "x", None, "=MAX(0,DATE(2027,6,30)-px_date)/365", None, "Derived", "＝股價日到 FY2027 結束（2027-06-30）的天數 ÷ 365", "和共識前瞻每股盈餘同一段期間；其餘為 FY2028；只供對照")

# LRCX_OVERRIDE（v0.3.5 起，敏感度快照用，lrcx/sens_lrcx.py；「鍵=@lo／@hi／*倍數／數值／=公式；…」＝該鍵的基準欄改取 In 頁低／高欄、乘倍數、改數值或改公式；低／高欄是參照本鍵的公式者以基準式代入；正式建置不設）
OVR = dict(kv.split("=", 1) for kv in os.environ.get("LRCX_OVERRIDE", "").split(";") if "=" in kv)
r = 4
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow
    if key in OVR:
        ov = OVR[key]
        if ov.startswith("*"):
            assert isinstance(base, (int, float)), (key, base); _new = base * float(ov[1:])
        elif ov.startswith("="):
            _new = ov
        else:
            _new = {"@lo": lo, "@hi": hi}[ov] if ov.startswith("@") else float(ov)
        assert _new is not None, (key, ov)
        if isinstance(_new, str) and _new.startswith("=") and not ov.startswith("=") and key in _new:
            _new = "=" + _new[1:].replace(key, "(" + base[1:] + ")")
        base = _new
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): IN.cell(r, j).font = BLUE
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
    if lo is not None: wb.defined_names[key + "_lo"] = DefinedName(key + "_lo", attr_text=f"In!$D${r}")
    if hi is not None: wb.defined_names[key + "_hi"] = DefinedName(key + "_hi", attr_text=f"In!$F${r}")
    r += 1
for col, w in zip("ABCDEFGHI", [12, 64, 10, 9, 11, 9, 18, 80, 70]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"
INROW = {}
for rr in range(4, r):
    if IN.cell(rr, 3).value is not None: INROW[IN.cell(rr, 1).value] = rr

def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- Q：實績（FY2025 全年、FY2026 四季與全年、FY2027 Q1、Q2 指引） ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績（十億美元；EPS 美元；GAAP）。會計年度 7–6 月：FY2026＝2025-07～2026-06。藍字＝輸入；黑字＝公式（Derived）。來源：Lam 8-K 新聞稿（Exhibit 99.1）、10-K、10-Q（SEC EDGAR 原文）"
Q["A2"] = "FY2027 第一季（2026-07～09）已於 2026-10-21 公布並納入（G 欄）；H 欄為 12 月季指引（2026-10-21）。下一次財報：FY2027 第二季，預計 2027-01 下旬（公司尚未公告日期）"
hdr(Q, 3, ["項目", "FY2025 全年", "FY26 Q1（7–9月）", "FY26 Q2（10–12月）", "FY26 Q3（1–3月）", "FY26 Q4（4–6月）", "FY27 Q1（7–9月）", "FY27 Q2（指引）", "FY2026 全年", "標記", "來源1（公司）", "來源2／說明"])
QR = {}
def qrow(r, key, label, vals, tag, s1, s2, fmt="#,##0.000"):
    QR[key] = r
    Q.cell(r, 1, label)
    for j, v in zip("BCDEFGHI", vals):
        if v is None: continue
        c = Q[f"{j}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    Q.cell(r, 10, tag); Q.cell(r, 11, s1); Q.cell(r, 12, s2)
K10 = "FY2026 10-K（2026-08-07）"; PR = "各季 8-K 新聞稿（2025-07-30、2025-10-22、2026-01-28、2026-04-22、2026-07-29、2026-10-21）"
qrow(4, "sys", "系統營收（新的先進製程設備）", [11.491280, 3.547565, 3.357493, 3.730582, 4.249848, 5.732907, "=H6-H5", 14.885488], "Verified", PR + "：Systems revenue", K10 + "：FY2026 14,885.5、FY2025 11,491.3（百萬美元）；四季合計＝全年（見檢查列）")
qrow(5, "cs", "客戶支援與其他（CSBG：服務、備件、升級、Reliant 成熟製程設備）", [6.944311, 1.776608, 1.987298, 2.110906, 2.472390, 2.486511, "=G5*(1+csq2_g)", 8.347202], "Verified", PR + "：Customer support-related revenue and other", K10 + "；Q2 指引欄＝Q1 × (1＋csq2_g)（Assumed）")
qrow(6, "rev", "營收", [18.435591, 5.324173, 5.344791, 5.841488, 6.722238, 8.219418, "=g_q2rev", 23.232690], "Verified", PR, K10 + "：23,232.7、18,435.6")
qrow(7, "chk1", "檢查：系統＋CSBG − 營收（應為 0）", [f"={c}4+{c}5-{c}6" for c in "BCDEFGHI"], "—", "—", "—", "0.000")
qrow(8, "gp", "毛利", [8.979059, 2.684879, 2.651162, 2.910527, 3.478740, 4.298853, "=H6*g_q2gm", 11.725308], "Verified", PR, K10)
qrow(9, "gmr", "毛利率", [f"={c}8/{c}6" for c in "BCDEFGHI"], "Derived", "—", "公司：FY2026 50.5%、FY27 Q1 52.3%（GAAP）", "0.0%")
qrow(10, "rd", "研發費用", [2.096387, 0.576446, 0.573305, 0.583200, 0.642922, 0.666398, None, 2.375873], "Verified", PR, K10)
qrow(11, "sga", "銷管費用", [0.981704, 0.279345, 0.267654, 0.280311, 0.322330, 0.348728, None, 1.149640], "Verified", PR, K10)
qrow(12, "opx", "營業費用", ["=B10+B11", "=C10+C11", "=D10+D11", "=E10+E11", "=F10+F11", "=G10+G11", "=H8-H13", "=I10+I11"], "Derived", "—", "Q2 指引欄＝毛利 − 營業利益")
qrow(13, "oi", "營業利益", [5.900968, 1.829088, 1.810203, 2.047016, 2.513488, 3.283727, "=H6*g_q2om", 8.199795], "Verified", PR, K10)
qrow(14, "oim", "營業利益率", [f"={c}13/{c}6" for c in "BCDEFGHI"], "Derived", "—", "公司：FY2026 35.3%、FY27 Q1 40.0%", "0.0%")
qrow(15, "oth", "業外收益淨額", [0.057161, 0.030074, 0.026410, -0.035460, 0.041654, 0.028493, None, 0.062678], "Verified", PR, K10)
qrow(16, "tx", "所得稅", [0.599912, 0.290502, 0.242619, 0.186096, 0.277860, 0.559082, None, 0.997077], "Verified", PR, K10)
qrow(17, "ni", "淨利", [5.358217, 1.568660, 1.593994, 1.825460, 2.277282, 2.753138, "=H18*H19", 7.265396], "Verified", PR, K10 + "；Q2 指引欄＝指引 EPS × 指引股數（Derived）")
qrow(18, "eps", "EPS（稀釋，美元）", [4.15, 1.24, 1.26, 1.45, 1.81, 2.19, "=g_q2eps", 5.76], "Verified", PR, K10 + "；非 GAAP FY2026 5.82（各季 1.26＋1.27＋1.47＋1.82）", "0.00")
qrow(19, "dsh", "稀釋股數（十億股）", [1.290142, 1.269313, 1.261739, 1.257325, 1.256032, 1.255768, "=sh_27", 1.261102], "Verified", PR, K10, "0.0000")
qrow(20, "epsb", "EPS（基本，美元；Val 的十年 P/E 用）", [4.17, 1.24, 1.27, 1.46, 1.82, 2.20, None, 5.79], "Verified", PR, K10, "0.00")
qrow(21, "ck2", "檢查：四季合計 − 全年（系統、CSBG、營收、毛利、營業利益、淨利依序在 B–G 欄）",
     ["=SUM(C4:F4)-I4", "=SUM(C5:F5)-I5", "=SUM(C6:F6)-I6", "=SUM(C8:F8)-I8", "=SUM(C13:F13)-I13", "=SUM(C17:F17)-I17"], "—", "—", "—", "0.000")
Q.cell(23, 1, "地區與客戶別（占比）").font = BOLD
qrow(24, "cn", "中國占營收", [0.34, 0.43, 0.35, 0.34, 0.26, 0.35, None, 0.34], "Verified", PR + "：Region revenue", K10 + "：FY2026、FY2025 皆 34%；管理層稱 12 月季中國占比將「明顯下降」（FQ1-27 法說）", "0%")
qrow(25, "pf", "代工（Foundry）占系統營收", [0.45, 0.60, 0.59, 0.54, 0.44, 0.46, "=G25", 0.54], "Verified", "各季 10-Q 與 FY2026 10-K：設備與升級營收的客戶別占比", "法說稱占「系統營收」，數字與 10-Q 相同；Q2 指引欄沿用 Q1（Assumed）", "0%")
qrow(26, "pl_", "邏輯／IDM 占系統營收", [0.13, 0.06, 0.07, 0.07, 0.10, 0.08, "=G26", 0.07], "Verified", "同上", "同上", "0%")
qrow(27, "pd", "DRAM 占系統營收", [None, 0.16, 0.23, 0.27, 0.23, 0.20, "=G27", None], "Interested-party", "法說逐字稿摘要（TIKR FQ2-26；MarketBeat FQ4-26；Motley Fool FQ1-27）：Q1 16%、Q2 23%、Q3 27%、Q4 23%、FY27 Q1 20%",
     "10-Q 只揭露記憶體合計；DRAM＋NAND＝記憶體（見檢查列）。FY2025 全年 DRAM／NAND 拆分：未找到", "0%")
qrow(28, "pn", "NAND（非揮發性記憶體）占系統營收", [None, 0.18, 0.11, 0.12, 0.23, 0.26, "=G28", None], "Interested-party", "同上：Q1 18%、Q2 11%、Q3 12%、Q4 23%、FY27 Q1 26%", "同上", "0%")
qrow(29, "pm", "記憶體占系統營收（10-Q）", [0.42, 0.34, 0.34, 0.39, 0.46, 0.46, "=G29", 0.39], "Verified", "10-Q／10-K：Memory", "—", "0%")
qrow(30, "ck3", "檢查：代工＋邏輯＋記憶體 − 1；DRAM＋NAND − 記憶體（C–H 欄）", ["=B25+B26+B29-1", "=C27+C28-C29", "=D27+D28-D29", "=E27+E28-E29", "=F27+F28-F29", "=G27+G28-G29", "=H27+H28-H29", "=I25+I26+I29-1"], "—", "—", "B、I 欄為三項合計 − 1", "0.00")
Q.cell(32, 1, "CY2025 對照用：FY2025 下半（2025-01～06）").font = BOLD
hdr(Q, 33, ["項目", "FY25 Q3（1–3月）", "FY25 Q4（4–6月）", "", "", "", "", "", "", "標記", "來源1（公司）", "來源2／說明"])
for i, (nm, a, b) in enumerate((("系統營收", 3.035276, 3.437625), ("CSBG", 1.684899, 1.733768), ("營收", 4.720175, 5.171393)), 34):
    Q.cell(i, 1, nm); Q.cell(i, 2, a).font = BLUE; Q.cell(i, 3, b).font = BLUE
    for c in "BC": Q[f"{c}{i}"].number_format = "#,##0.000"
    Q.cell(i, 10, "Verified"); Q.cell(i, 11, "8-K 2025-04-23、2025-07-30；FY26 Q3 與 Q1 新聞稿的前期比較欄"); Q.cell(i, 12, "—")
for nm, rr in (("sys", 4), ("cs", 5), ("rev", 6), ("gp", 8), ("opx", 12), ("oi", 13), ("ni", 17), ("eps", 18), ("dsh", 19), ("epsb", 20)):
    defname(f"a25_{nm}", f"Q!$B${rr}"); defname(f"a26_{nm}", f"Q!$I${rr}"); defname(f"q1_{nm}", f"Q!$G${rr}")
Q.column_dimensions["A"].width = 62
for c in "BCDEFGHI": Q.column_dimensions[c].width = 14
Q.column_dimensions["J"].width = 18; Q.column_dimensions["K"].width = 80; Q.column_dimensions["L"].width = 80
Q.freeze_panes = "B4"

# ---------------- Units：CY2026 系統營收錨點（客戶別）與對 WFE 分項的比例 ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — 日曆年系統營收依客戶別的錨點：CY2026＝FY26 Q3＋Q4（實績）＋FY27 Q1（實績）＋FY27 Q2（指引）；各季系統營收 × 客戶別占比；再除以設備市場模型的 CY2026 分項，得到份額係數 k"
hdr(UN, 3, ["項目", "單位", "FY26 Q3", "FY26 Q4", "FY27 Q1", "FY27 Q2（指引）", "CY2026", "說明"])
QC = {"FY26 Q3": "E", "FY26 Q4": "F", "FY27 Q1": "G", "FY27 Q2": "H"}
UR = {}
def urow(r, key, lab, unit, fs, total, fmt="0.000", note=""):
    UN.cell(r, 1, lab); UN.cell(r, 2, unit)
    for j, f in enumerate(fs):
        if f is None: continue
        UN.cell(r, 3 + j, f).number_format = fmt
    if total is not None: UN.cell(r, 7, total).number_format = fmt
    UN.cell(r, 8, note); UR[key] = r
urow(4, "sys", "系統營收", "US$B", [f"=Q!{c}4" for c in QC.values()], "=SUM(C4:F4)", note="Q2 指引欄＝指引營收 − CSBG 推估")
urow(5, "fl", "  代工與邏輯", "US$B", [f"=Q!{c}4*(Q!{c}25+Q!{c}26)" for c in QC.values()], "=SUM(C5:F5)")
urow(6, "dram", "  DRAM", "US$B", [f"=Q!{c}4*Q!{c}27" for c in QC.values()], "=SUM(C6:F6)")
urow(7, "nand", "  NAND", "US$B", [f"=Q!{c}4*Q!{c}28" for c in QC.values()], "=SUM(C7:F7)")
urow(8, "chk", "  檢查：三項 − 系統營收（應為 0）", "US$B", ["=C5+C6+C7-C4", "=D5+D6+D7-D4", "=E5+E6+E7-E4", "=F5+F6+F7-F4"], "=G5+G6+G7-G4")
urow(9, "cs", "CSBG", "US$B", [f"=Q!{c}5" for c in QC.values()], "=SUM(C9:F9)")
for k in ("sys", "fl", "dram", "nand", "cs"): defname(f"cy26_{k}", f"Units!$G${UR[k]}")
defname("h2_26_sys", "Units!$E$4:$F$4"); defname("h2_26_cs", "Units!$E$9:$F$9")
UN.cell(11, 1, "CY2025 與 CY2026 年增（對照公司說法）").font = BOLD
UN.cell(12, 1, "CY2025 系統營收（FY25 Q3＋Q4＋FY26 Q1＋Q2）"); UN.cell(12, 2, "US$B"); UN["G12"] = "=Q!B34+Q!C34+Q!C4+Q!D4"
UN.cell(13, 1, "CY2025 CSBG"); UN.cell(13, 2, "US$B"); UN["G13"] = "=Q!B35+Q!C35+Q!C5+Q!D5"
UN.cell(14, 1, "CY2026 系統營收年增"); UN.cell(14, 2, "%"); UN["G14"] = "=G4/G12-1"; UN.cell(14, 8, "公司：well over 40%（含 12 月季指引中點）")
UN.cell(15, 1, "CY2026 CSBG 年增"); UN.cell(15, 2, "%"); UN["G15"] = "=G9/G13-1"; UN.cell(15, 8, "公司：逾 30%")
UN.cell(16, 1, "CY2026 下半系統營收（FY27 Q1＋Q2）"); UN.cell(16, 2, "US$B"); UN["G16"] = "=E4+F4"
UN.cell(17, 1, "CY2026 下半 CSBG"); UN.cell(17, 2, "US$B"); UN["G17"] = "=E9+F9"
for rr, f in ((12, "0.000"), (13, "0.000"), (14, "0.0%"), (15, "0.0%"), (16, "0.000"), (17, "0.000")): UN[f"G{rr}"].number_format = f
defname("cy25_sys", "Units!$G$12"); defname("cy25_cs", "Units!$G$13"); defname("h2s26", "Units!$G$16"); defname("h2c26", "Units!$G$17")
UN.cell(19, 1, "份額係數 k＝CY2026 Lam 系統營收（客戶別）÷ 設備市場模型 CY2026 分項（三情境 CY2026 相同）").font = BOLD
hdr(UN, 20, ["分項", "單位", "Lam CY2026", "WFE 分項 CY2026", "k", "", "", "說明"])
for i, (k, nm, wf) in enumerate((("fl", "代工與邏輯", "advA_26+oflA_26"), ("dram", "DRAM（含 HBM）", "dramA_26"), ("nand", "NAND", "nandA_26")), 21):
    UN.cell(i, 1, nm); UN.cell(i, 2, "US$B"); UN[f"C{i}"] = f"=cy26_{k}"; UN[f"D{i}"] = f"={wf}"; UN[f"E{i}"] = f"=C{i}/D{i}"
    for c in "CD": UN[f"{c}{i}"].number_format = "0.00"
    UN[f"E{i}"].number_format = "0.0%"; defname(f"k_{k}", f"Units!$E${i}")
    UN.cell(i, 8, "Derived：只用公司實績與指引，未用共識；k 是「系統營收 ÷ 模型 WFE 分項」，不是嚴格市占（口徑：系統營收不含升級與 Reliant；WFE 模型為設備市場模型由下而上值）")
UN.cell(24, 1, "合計：Lam 系統營收 ÷ 模型晶圓前段設備"); UN["C24"] = "=cy26_sys"; UN["D24"] = "=wfeA_26"; UN["E24"] = "=C24/D24"; UN["E24"].number_format = "0.0%"
UN.cell(25, 1, "對照：Lam（系統＋CSBG）÷ 公司估 CY2026 WFE"); UN["C25"] = "=cy26_sys+cy26_cs"; UN["D25"] = "=co_wfe26"; UN["E25"] = "=C25/D25"; UN["E25"].number_format = "0.0%"
UN.cell(25, 8, "CSBG 不屬 WFE，僅供量級參考")
UN.column_dimensions["A"].width = 60; UN.column_dimensions["H"].width = 90
for c in "CDEFG": UN.column_dimensions[c].width = 13

# ---------------- 引擎：一個情境的完整推導（PL 與 Sens 共用） ----------------
COL = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G"}   # FY 與 CY 共用欄：D＝CY2026／FY2026 … G＝CY2029／FY2029
DEFP = dict(h1="h1s", drift="drift", cut27=None, cut28=None, cs27="g_cs27", csg=None, F="opex_fix", v="opex_var", tax="tax", bb="bb", oth="oth_inc", scn="A", wf=None)   # v0.13：Wattonomics 錨定案例用；預設不變（wf＝年→AI 分項係數儲存格）
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and P["wf"] is None and s != "A":   # v0.3.5 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 於 CY2027 起設備市場 AI 分項（先進邏輯、DRAM 含 HBM）× wta（＝另一側讀數比值）；情境 A 不縮放
        P["wf"] = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
    if P["cut27"] is None: P["cut27"] = "cutC" if s == "C" else "cutAB"   # 自 CY2027 起（v0.4；七檔設備股同一起始年度）
    if P["cut28"] is None: P["cut28"] = P["cut27"]
    if P["csg"] is None: P["csg"] = f"g_cs_{s}"
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "FY2025", "CY2026／FY2026", "CY2027／FY2027", "CY2028／FY2028", "CY2029／FY2029", "說明"]); r += 1
    ws.cell(r, 1, "A. 日曆年（D＝CY2026 … G＝CY2029）").font = BOLD; r += 1
    def row(key, label, unit, fs, fmt="0.000", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for y, f in fs.items():
            c = ws[f"{COL[y]}{r}"]; c.value = f; c.number_format = fmt
        ws.cell(r, 8, note); R[key] = r; r += 1
    wk = lambda y: (f"*{P['wf'][y]}" if P['wf'] and y in P['wf'] else "")
    wfl = lambda y: f"(adv{s}_{y % 100}{wk(y)}+ofl{s}_{y % 100})"
    W = {"fl": wfl, "dram": lambda y: f"dram{s}_{y % 100}{wk(y)}", "nand": lambda y: f"nand{s}_{y % 100}"}
    for k, nm in (("fl", "代工與邏輯"), ("dram", "DRAM"), ("nand", "NAND")):
        row(f"s_{k}", f"系統營收：{nm}", "US$B", {2026: f"=cy26_{k}", **{y: f"=k_{k}*{W[k](y)}*(1+{P['drift']})^{y - 2026}" for y in (2027, 2028, 2029)}},
            note="CY2026＝錨點（實績＋指引）；之後＝k × 設備市場模型分項 × (1＋份額漂移)^年")
    cut = {2027: P["cut27"], 2028: P["cut28"], 2029: P["cut28"]}
    row("s_cut", "出口管制：中國系統營收折損", "US$B", {y: f"=-cn_sh*{cut[y]}*({COL[y]}{R['s_fl']}+{COL[y]}{R['s_dram']}+{COL[y]}{R['s_nand']})" for y in (2027, 2028, 2029)},
        note="−中國占比 × 折損比例 × 系統營收；情境 C 自 CY2027 起 cutC，情境 A、B 用 cutAB（20%；Sens 另設）")
    row("s_cy", "系統營收 CY", "US$B", {y: f"=SUM({COL[y]}{R['s_fl']}:{COL[y]}{R['s_cut']})" for y in (2026, 2027, 2028, 2029)})
    row("c_cy", "CSBG CY", "US$B", {2026: "=cy26_cs", 2027: f"=D{r}*(1+{P['cs27']})", 2028: f"=E{r}*(1+{P['csg']})", 2029: f"=F{r}*(1+{P['csg']})"},
        note="CY2026＝錨點；CY2027 公司稱逾 15%；之後依情境")
    ws.cell(r, 1, "B. 會計年度（C＝FY2025 … G＝FY2029；FY(t)＝CY(t−1) 下半＋CY(t) 上半）").font = BOLD; r += 1
    def fyc(key):
        cy = R[key]
        return {2027: f"={'h2s26' if key == 's_cy' else 'h2c26'}+{P['h1']}*E{cy}",
                2028: f"=(1-{P['h1']})*E{cy}+{P['h1']}*F{cy}", 2029: f"=(1-{P['h1']})*F{cy}+{P['h1']}*G{cy}"}
    row("sys", "系統營收", "US$B", {2025: "=a25_sys", 2026: "=a26_sys", **fyc("s_cy")}, note="FY2027＝CY2026 下半（FY27 Q1 實績＋Q2 指引）＋ h1 × CY2027")
    row("cs", "CSBG", "US$B", {2025: "=a25_cs", 2026: "=a26_cs", **fyc("c_cy")})
    row("rev", "營收", "US$B", {y: f"={COL[y]}{R['sys']}+{COL[y]}{R['cs']}" for y in COL})
    row("gm", "毛利率", "%", {2025: "=a25_gp/a25_rev", 2026: "=a26_gp/a26_rev", **{y: f"=gm_a+gm_b*LN({COL[y]}{R['rev']})" for y in (2027, 2028, 2029)}}, fmt="0.0%",
        note="截距＋斜率 × ln 營收（兩點推導）")
    row("gp", "毛利", "US$B", {y: f"={COL[y]}{R['rev']}*{COL[y]}{R['gm']}" for y in COL})
    row("opx", "營業費用", "US$B", {2025: "=a25_opx", 2026: "=a26_opx", **{y: f"={P['F']}+{P['v']}*{COL[y]}{R['rev']}" for y in (2027, 2028, 2029)}}, note="固定＋變動 × 營收")
    row("oi", "營業利益", "US$B", {y: f"={COL[y]}{R['gp']}-{COL[y]}{R['opx']}" for y in COL})
    row("oim", "營業利益率", "%", {y: f"={COL[y]}{R['oi']}/{COL[y]}{R['rev']}" for y in COL}, fmt="0.0%")
    row("ni", "淨利", "US$B", {2025: "=a25_ni", 2026: "=a26_ni", **{y: f"=({COL[y]}{R['oi']}+{P['oth']})*(1-{P['tax']})" for y in (2027, 2028, 2029)}})
    row("dsh", "稀釋股數", "十億股", {2025: "=a25_dsh", 2026: "=a26_dsh", 2027: "=sh_27", 2028: f"=E{r}*(1-{P['bb']})", 2029: f"=F{r}*(1-{P['bb']})"}, fmt="0.0000")
    row("eps", "EPS（稀釋）", "US$", {2025: "=a25_eps", 2026: "=a26_eps", **{y: f"={COL[y]}{R['ni']}/{COL[y]}{R['dsh']}" for y in (2027, 2028, 2029)}}, fmt="0.00")
    row("ssh", "系統營收占營收", "%", {y: f"={COL[y]}{R['sys']}/{COL[y]}{R['rev']}" for y in COL}, fmt="0.0%")
    R["end"] = r
    return R

# ---------------- PL：三情境 ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — Lam Research 損益（US$B；FY2025、FY2026 為實績，FY2027 起為模型；FY2027 上半錨定 Q1 實績＋Q2 指引）。三情境各一個完整推導區塊（見下方），本頁頂端為摘要"
PB = {}; r0 = 40
for s in SC:
    PB[s] = engine(PL, r0, {"A": f"情境 A：設備市場 {WGT['A']}（markets/equipment A：2029 見頂）",
                            "B": f"情境 B：設備市場 {WGT['B']}（markets/equipment B）",
                            "C": f"情境 C：設備市場 {WGT['C']}（markets/equipment C）；另加出口管制中國系統營收 −40%（CY2027 起；情境 A、B 為 −20%）"}[s], scn=s)
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026A", "FY2027", "FY2028", "FY2029", "說明"])
sr = 4; SUMR = {}
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in (("rev", "營收", "US$B", "#,##0.00"), ("sys", "  系統營收", "US$B", "#,##0.00"), ("cs", "  CSBG", "US$B", "#,##0.00"),
                                ("gm", "毛利率", "%", "0.0%"), ("oi", "營業利益", "US$B", "#,##0.00"), ("oim", "營業利益率", "%", "0.0%"), ("ni", "淨利", "US$B", "#,##0.00"), ("eps", "EPS（稀釋）", "US$", "0.00")):
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in COL:
            PL[f"{COL[y]}{sr}"] = f"={COL[y]}{PB[s][key]}"; PL[f"{COL[y]}{sr}"].number_format = fmt
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
PL.cell(sr, 1, "核對：FY2025、FY2026 模型＝實績（營收、EPS 差的絕對值合計，應為 0）").font = BOLD; sr += 1
PL[f"C{sr}"] = "=" + "+".join(f"ABS({c}{SUMR[(s, 'rev')]}-{a}_rev)+ABS({c}{SUMR[(s, 'eps')]}-{a}_eps)" for s in SC for c, a in (("C", "a25"), ("D", "a26"))); PL[f"C{sr}"].number_format = "0.0000"
PL.column_dimensions["A"].width = 56; PL.column_dimensions["B"].width = 12; PL.column_dimensions["H"].width = 70
for c in "CDEFG": PL.column_dimensions[c].width = 14

# ---------------- Val：P/E 估值 ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值。跨公司規則：合理倍數＝10 年（2016–2025 年底）P/E 的分位，依循環位置：見頂年 25 分位、中段中位數、谷底 75 分位。循環位置依設備股共用規則（見第 4 節）"
V["A2"] = "P/E 定義（自算）：日曆年底收盤價 ÷ 「當期會計年度」公司公布的基本 EPS（年底所在會計年度，例如 2025-12 對 FY2026＝2025-07～2026-06）。價格與 EPS 皆為 2024-10 的 10 比 1 分割調整後"
# 0. 目標價（列號固定在 4–13）
V.cell(4, 1, "0. 目標價與上檔空間").font = BOLD
hdr(V, 5, ["項目", "數值", "說明"])
VAL_ROW = {"A": None}
# 先保留，第 5 節建好後回填
# 1. EPS
V.cell(16, 1, "1. 公司公布 EPS（會計年度，美元，分割調整後）— 兩個來源").font = BOLD
hdr(V, 17, ["會計年度（6 月結束）", "來源1：10-K 基本 EPS（分割調整）", "來源2：10-K 稀釋 EPS（分割調整）", "基本 ÷ 稀釋 − 1", "原始基本 EPS（分割前）", "標記", "說明"])
EPSD = [("FY2016", 5.75, 5.22, True), ("FY2017", 10.47, 9.24, True), ("FY2018", 14.73, 13.17, True), ("FY2019", 14.37, 13.70, True), ("FY2020", 15.55, 15.10, True),
        ("FY2021", 27.22, 26.90, True), ("FY2022", 32.92, 32.75, True), ("FY2023", 3.33, 3.32, False), ("FY2024", 2.91, 2.90, False), ("FY2025", 4.17, 4.15, False), ("FY2026", 5.79, 5.76, False)]
EP = {}
for i, (fy_, b, d, pre) in enumerate(EPSD, 18):
    V.cell(i, 1, fy_)
    if pre:
        V.cell(i, 5, b).font = BLUE; V.cell(i, 2, f"=E{i}/10"); V.cell(i, 3, d / 10).font = BLUE
        note = "SEC XBRL（各年 10-K）：分割前基本 EPS ÷ 10；稀釋同理"
    else:
        V.cell(i, 2, b).font = BLUE; V.cell(i, 3, d).font = BLUE; V.cell(i, 5, f"=B{i}*10")
        note = "FY2025／FY2026 10-K（分割後重編）；E 欄為 ×10 還原（Derived）"
    V.cell(i, 4, f"=B{i}/C{i}-1")
    for c in "BCE": V[f"{c}{i}"].number_format = "0.000"
    V[f"D{i}"].number_format = "0.0%"
    V.cell(i, 6, "Verified"); V.cell(i, 7, note); EP[fy_] = i
V.cell(29, 1, "全部年度統一用基本 EPS（Basic，比照樣板）。來源2 為同一份 10-K 的稀釋 EPS（非獨立來源，只作口徑對照）；獨立的第二個 EPS 來源：未找到（macrotrends、stockanalysis 頁面未取得年度表）")
V.cell(30, 1, "2. 10 年 P/E（年底）").font = BOLD
hdr(V, 31, ["年底", "收盤價 US$（分割調整，未還原股利）", "當期 FY EPS（基本）", "前期 FY EPS（基本）", "P/E 當期（自算）", "P/E 前期（自算）", "companiesmarketcap P/E", "自算當期 − cmc", "macrotrends 年底價（還原股利）", "標記", "來源／說明"])
PX = {2016: 105.73, 2017: 184.07, 2018: 136.17, 2019: 292.40, 2020: 472.27, 2021: 719.15, 2022: 420.30, 2023: 783.26, 2024: 72.23, 2025: 171.18}
MT = {2016: 9.3223, 2017: 16.4265, 2018: 12.4183, 2019: 27.2375, 2020: 44.7187, 2021: 68.7159, 2022: 40.7327, 2023: 76.8336, 2024: 71.5745, 2025: 171.18}
CMC = {2016: 15.1, 2017: 15.9, 2018: 6.83, 2019: 19.4, 2020: 21.9, 2021: 21.3, 2022: 11.0, 2023: 29.7, 2024: 21.7, 2025: 34.9}
for i, y in enumerate(range(2016, 2026), 32):
    V.cell(i, 1, f"{y}-12")
    if y <= 2023: V.cell(i, 2, f"={PX[y]}/10")
    else: V.cell(i, 2, PX[y]).font = BLUE
    V.cell(i, 3, f"=B{EP[f'FY{y+1}']}"); V.cell(i, 4, f"=B{EP[f'FY{y}']}")
    V.cell(i, 5, f"=B{i}/C{i}"); V.cell(i, 6, f"=B{i}/D{i}")
    V.cell(i, 7, CMC[y]).font = BLUE; V.cell(i, 8, f"=E{i}-G{i}"); V.cell(i, 9, MT[y]).font = BLUE
    for c in "BCDI": V[f"{c}{i}"].number_format = "#,##0.00"
    for c in "EFGH": V[f"{c}{i}"].number_format = "0.0"
    V.cell(i, 10, "Verified／Derived")
    V.cell(i, 11, "收盤價：digrin「Real price」（分割前原價 ÷ 10）" if y <= 2023 else "收盤價：digrin（分割後）")
V.cell(42, 1, "收盤價來源1：digrin 年底原價（2016–2023 為分割前，公式 ÷ 10）；來源2：macrotrends 年底價（分割與股利還原，故早年較低；2025 相同）。companiesmarketcap 為 TTM 口徑，只作對照（差距見 H 欄）。")
V.cell(44, 1, "3. 分位").font = BOLD
hdr(V, 45, ["統計", "P/E 當期（自算）", "P/E 前期（自算）", "cmc P/E（參考）", "用途"])
for i, (nm, p, use) in enumerate((("25 分位", 0.25, "見頂年"), ("中位數", 0.5, "中段"), ("75 分位", 0.75, "谷底")), 46):
    V.cell(i, 1, nm); V.cell(i, 5, use)
    V.cell(i, 2, f"=PERCENTILE(E32:E41,{p})"); V.cell(i, 3, f"=PERCENTILE(F32:F41,{p})"); V.cell(i, 4, f"=PERCENTILE(G32:G41,{p})")
    for c in "BCD": V[f"{c}{i}"].number_format = "0.0"
V.cell(49, 1, "年數"); V["B49"] = "=COUNT(E32:E41)"; V["C49"] = "=COUNT(F32:F41)"; V["D49"] = "=COUNT(G32:G41)"
defname("pe_peak", "Val!$B$46"); defname("pe_mid", "Val!$B$47"); defname("pe_trough", "Val!$B$48")
V.cell(50, 1, "讀法：當期口徑的分母是年底時仍在進行中的會計年度（已過一半），接近遠期 P/E；2018、2022 年底記憶體下行使倍數偏低，2023、2025 年底 AI 預期使倍數偏高。")
V.cell(52, 1, "4. 循環位置（設備股共用規則；見頂年度讀設備市場模型，不在本模型另訂）").font = BOLD
V.cell(53, 1, CP.rule_text(PEAK) + "。Lam 的 FY(t)＝t−1 年 7 月～t 年 6 月，日曆年 t 只占一半；比照樣板以會計年度結束的年份 t 對照（FY2027 對照 2027）")
hdr(V, 54, ["情境", "設備市場見頂年度", "FY2027 對照日曆年", "判定", "倍數", "對照：以 2026 對照（lag 1）的判定", "規則"])
for i, s in enumerate(SC, 55):
    V.cell(i, 1, s); V.cell(i, 2, f"=pk_{s}"); V.cell(i, 3, 2027).font = BLUE
    V.cell(i, 4, "=" + CP.excel_rule(f"C{i}", f"pk_{s}"))
    V.cell(i, 5, f'=IF(D{i}="見頂",pe_peak,IF(D{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 6, "=" + CP.excel_rule_lag(f"C{i}", f"pk_{s}", 1)); V.cell(i, 7, "tools/cycle_position.py")
V.cell(59, 1, "5. 隱含股價（美元）：規則值＝FY2027 EPS × 依循環位置的倍數；其餘倍數僅供參考").font = BOLD
hdr(V, 60, ["情境", "EPS 年度", "EPS", "倍數類型", "倍數", "隱含股價", "相對現價", "備註"])
vr = 61; VAL = {}
for s in SC:
    for y, typ, nm in ((2027, f"E{55 + SC.index(s)}", "rule"), (2027, "pe_peak", "參考：25 分位"), (2027, "pe_mid", "參考：中位數"), (2027, "pe_trough", "參考：75 分位"),
                       (2028, "pe_peak", "參考：25 分位"), (2028, "pe_mid", "參考：中位數"), (2028, "pe_trough", "參考：75 分位")):
        V.cell(vr, 1, s); V.cell(vr, 2, f"FY{y}"); V.cell(vr, 3, f"=PL!{COL[y]}{SUMR[(s, 'eps')]}").number_format = "0.00"
        V.cell(vr, 4, nm if nm != "rule" else f'="規則值："&D{55 + SC.index(s)}'); V.cell(vr, 5, f"={typ}").number_format = "0.0"
        V.cell(vr, 6, f"=C{vr}*E{vr}").number_format = "#,##0.0"; V.cell(vr, 7, f"=F{vr}/px-1").number_format = "0%"
        if nm == "rule":
            for c in range(1, 9): V.cell(vr, c).fill = KEY
            VAL[s] = vr
        vr += 1
V.cell(vr + 1, 1, "6. 目前遠期 P/E").font = BOLD
hdr(V, vr + 2, ["項目", "A", "B", "C", "備註"])
fr = vr + 3; FR = {}
for key, nm, fa, fb, fc, fm, note in (
        ("px", "現價（stockanalysis 2026-10-23 收盤）", "=px", None, None, "#,##0.00", ""),
        ("sa", "遠期 P/E：stockanalysis", "=sa_fpe", None, None, "0.0", "stockanalysis 顯示 22.39x（遠期 EPS 口徑未註明）"),
        ("cons", "遠期 P/E：現價 ÷ 共識 FY2027 EPS（Yahoo 9.65）", "=px/cons_eps27", None, None, "0.0", ""),
        ("p26", "現價 ÷ FY2026 EPS（實績 5.76）", "=px/a26_eps", None, None, "0.0", "已結束的會計年度"),
        ("p27", "現價 ÷ FY2027 EPS（模型）", *[f"=px/PL!E{SUMR[(s, 'eps')]}" for s in SC], "0.0", "A／B／C"),
        ("p28", "現價 ÷ FY2028 EPS（模型）", *[f"=px/PL!F{SUMR[(s, 'eps')]}" for s in SC], "0.0", "A／B／C"),
        ("rel", "現價隱含倍數 ÷ 規則倍數（情境 A）— 以 FY2027 A EPS", None, None, None, "0.00", ">1＝現價高於規則給的倍數")):
    V.cell(fr, 1, nm)
    for j, f in enumerate((fa, fb, fc)):
        if f is not None: V.cell(fr, 2 + j, f).number_format = fm
    V.cell(fr, 5, note); FR[key] = fr; fr += 1
V.cell(FR["rel"], 2, f"=B{FR['p27']}/E55").number_format = "0.00"
# 回填第 0 節
TP = [("目標價（12 個月，情境加權）", f"=tp_wA*B8+tp_wB*B9+tp_wC*B10", "#,##0.0", "＝權重 A × 情境 A 隱含價＋權重 B × 情境 B 隱含價＋權重 C × 情境 C 隱含價"),
      ("上檔空間（目標價 ÷ 現價 − 1）", "=B6/px-1", "0.0%", "現價：stockanalysis 2026-10-23 收盤"),
      ("情境 A 隱含價（樂觀）", f"=F{VAL['A']}", "#,##0.0", f"＝第 5 節規則值（FY2027 EPS × 依循環位置的倍數）"),
      ("情境 B 隱含價（基準）", f"=F{VAL['B']}", "#,##0.0", "同上"),
      ("情境 C 隱含價（下檔）", f"=F{VAL['C']}", "#,##0.0", "同上"),
      ("情境權重 A／B／C", "=tp_wA", "0%", "In 頁 tp_wA／tp_wB／tp_wC（Assumed；Andy 可改）"),
      ("目標價方法", "P/E：模型 FY2027 稀釋 EPS（A／B／C 各自）× 依設備股共用循環規則的 10 年（2016–2025 年底）當期 P/E 分位（A、B 中段＝中位數，C 見頂＝25 分位）；樣本含 2018、2022 記憶體下行年的低倍數與 2023、2025 年底的 AI 高倍數，未調整", None, ""),
      ("檢查：權重合計 − 1（應為 0）", "=tp_wA+tp_wB+tp_wC-1", "0.00", "")]
for i, (lab, f, fm, note) in enumerate(TP, 6):
    V.cell(i, 1, lab); c = V.cell(i, 2, f)
    if fm: c.number_format = fm
    V.cell(i, 3, note)
V["C11"] = "=tp_wB"; V["D11"] = "=tp_wC"; V["C11"].number_format = "0%"; V["D11"].number_format = "0%"; V["E11"] = "In 頁 tp_wA／tp_wB／tp_wC（Assumed；Andy 可改）"
for c in range(1, 4): V.cell(6, c).fill = KEY
V.column_dimensions["A"].width = 52
for c in "BCDEFGHIJ": V.column_dimensions[c].width = 16
V.column_dimensions["K"].width = 60

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A）：對 FY2027、FY2028 營收與 EPS 的影響。每個案例是一個完整的推導區塊（本頁下方，與 PL 同一引擎）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收 US$B", "FY2027 EPS US$", "相對基準", "FY2028 營收 US$B", "FY2028 EPS US$", "相對基準"])
cases = [("份額漂移 −2%／年", "CY2027 起每年相對 WFE 分項 −2%", dict(drift="drift_lo")), ("份額漂移 +2%／年", "每年 +2%", dict(drift="drift_hi")),
         ("出口管制：中國系統營收不折損", "沒有法案影響；基準情境 A 已折損 20%", dict(cut27="cut_sens_lo")), ("出口管制：中國系統營收 −40%（CY2027 起）", "cn_sh 34% × 40%（2022 管制類比上緣）", dict(cut27="cut_sens_hi")),
         ("上半年占比 45%", "FY(t) 中 CY(t) 上半的權重", dict(h1="h1s_lo")), ("上半年占比 55%", "", dict(h1="h1s_hi")),
         ("CSBG CY2027 +10%", "公司稱逾 15%", dict(cs27="g_cs27_lo")), ("CSBG CY2027 +20%", "", dict(cs27="g_cs27_hi")),
         ("CSBG CY2028–29 +8%", "", dict(csg="g_cs_A_lo")), ("CSBG CY2028–29 +16%", "", dict(csg="g_cs_A_hi")),
         ("營業費用變動比例 低（15%）", "FY2026 營業費用中變動部分 15%", dict(F="(1-phi_lo)*a26_opx", v="phi_lo*a26_opx/a26_rev")),
         ("營業費用變動比例 高（50%）", "變動 50%", dict(F="(1-phi_hi)*a26_opx", v="phi_hi*a26_opx/a26_rev")),
         ("稅率 13%", "", dict(tax="tax_lo")), ("稅率 19%", "", dict(tax="tax_hi")),
         ("庫藏股 0%／年", "", dict(bb="bb_lo")), ("庫藏股 3%／年", "", dict(bb="bb_hi")),
         ("業外收益 0", "", dict(oth="oth_inc_lo")), ("業外收益 0.2", "", dict(oth="oth_inc_hi"))]
def put_case(i, name, setting, R, pre=""):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    SE[f"C{i}"] = f"={pre}E{R['rev']}"; SE[f"D{i}"] = f"={pre}E{R['eps']}"; SE[f"F{i}"] = f"={pre}F{R['rev']}"; SE[f"G{i}"] = f"={pre}F{R['eps']}"
    SE[f"E{i}"] = f"=D{i}/D$4-1"; SE[f"H{i}"] = f"=G{i}/G$4-1"
    for c in "CF": SE[f"{c}{i}"].number_format = "#,##0.00"
    for c in "DG": SE[f"{c}{i}"].number_format = "0.00"
    for c in "EH": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"], "PL!")
SB = {}
for n, (nm, setting, ov) in enumerate(cases):
    SB[nm] = engine(SE, 50 + n * 30, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
    put_case(5 + n, nm, setting, SB[nm])
nn = 5 + len(cases)
put_case(nn, "設備市場情境 B", "WFE 分項讀 markets/equipment B；CSBG 成長 B", PB["B"], "PL!")
put_case(nn + 1, "設備市場情境 C", "WFE 分項讀 C；出口管制 −40%（CY2027 起）；CSBG 成長 C", PB["C"], "PL!")
SE.cell(nn + 3, 1, "讀法：FY2027 上半已錨定（Q1 實績＋Q2 指引），只有下半（CY2027 上半）隨輸入變動，所以 FY2027 的敏感度小、FY2028 才明顯；設備市場 B、C 的係數從 CY2028 開始。")
SENS_LAST = nn + 1
SE.column_dimensions["A"].width = 44; SE.column_dimensions["B"].width = 46
for c in "CDEFGH": SE.column_dimensions[c].width = 15

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 公司說法、共識、設備市場模型。只作事後對照，不為對上數字而調整參數。差距 > 10% 的原因見 README"
hdr(RC, 3, ["項目", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "對照來源", "說明"])
rr_ = 4
def rec(label, ref, getter, src, note="", fmt="#,##0.00", pt=False):
    global rr_
    RC.cell(rr_, 1, label); RC.cell(rr_, 2, ref).number_format = fmt
    for j, s in enumerate(SC):
        cv, cd = 3 + 2 * j, 4 + 2 * j
        RC.cell(rr_, cv, getter(s)).number_format = fmt
        L = chr(64 + cv)
        RC.cell(rr_, cd, f"={L}{rr_}-B{rr_}" if pt else f"={L}{rr_}/B{rr_}-1").number_format = "0.0%"
    RC.cell(rr_, 9, src); RC.cell(rr_, 10, note); rr_ += 1
pl = lambda key, y: (lambda s: f"=PL!{COL[y]}{SUMR[(s, key)]}")
RC.cell(rr_, 1, "A. FY2027、FY2028 vs 共識（校準未使用共識）").font = BOLD; rr_ += 1
rec("FY2027 營收", "=cons_rev27", pl("rev", 2027), "Yahoo（29 位）", "stockanalysis 34.9")
rec("FY2027 EPS（Yahoo）", "=cons_eps27", pl("eps", 2027), "Yahoo 2026-11-17（9.65）", "共識多為非 GAAP；Lam 非 GAAP 與 GAAP 差約 0.01／季")
rec("FY2027 EPS（stockanalysis）", "=cons_eps27b", pl("eps", 2027), "stockanalysis（9.48）")
rec("FY2028 營收", "=cons_rev28", pl("rev", 2028), "Yahoo（28 位；區間 36.5–49.2）")
rec("FY2028 EPS", "=cons_eps28", pl("eps", 2028), "Yahoo 2026-11-17（12.24；10-23 時區間 10.41–15.12）")
RC.cell(rr_, 1, "B. 公司說法（法說，Interested-party）").font = BOLD; rr_ += 1
rec("CY2026 系統營收年增（公司：well over 40%）", "=co_sys26", lambda s: "=Units!G14", "FQ1-27 法說", "模型值＝實績＋指引（含 Q2 拆分假設），非獨立檢驗", fmt="0.0%", pt=True)
rec("CY2026 CSBG 年增（公司：逾 30%）", "=co_cs26", lambda s: "=Units!G15", "FQ1-27 法說", "同上；Q2 CSBG＝Q1 持平時", fmt="0.0%", pt=True)
rec("FY2027 毛利率 vs Q2 指引 52.5%", "=g_q2gm", pl("gm", 2027), "8-K 2026-10-21", "公司稱近期維持目前水準；長期 mid-50s", fmt="0.0%", pt=True)
rec("FY2029 毛利率 vs 公司長期目標（mid-50s，取 55%）", "=0.55", pl("gm", 2029), "FQ4-26／FQ1-27 法說", "", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "C. 設備市場（WFE，US$B）").font = BOLD; rr_ += 1
rec("CY2026 晶圓前段（公司 mid-$150B vs 設備市場模型）", "=co_wfe26", lambda s: f"=wfe{s}_26", "FQ1-27 法說", "口徑不同（公司 CY2025 約 110、SEMI 116.9）")
rec("CY2027 晶圓前段（公司 >$200B vs 設備市場模型）", "=co_wfe27", lambda s: f"=wfe{s}_27", "FQ1-27 法說", "下限值")
rec("CY2026／CY2025 晶圓前段成長：公司（155÷110）vs 模型", "=co_wfe26/co_wfe25-1", lambda s: f"=wfe{s}_26/wfe{s}_25-1", "FQ2-26、FQ1-27 法說", "", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "D. 其他資訊（非對帳）").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "FY2027 上半（Q1 實績＋Q2 指引）÷ 模型 FY2027 全年營收（A）"); RC.cell(rr_, 3, f"=(q1_rev+g_q2rev)/PL!E{SUMR[('A', 'rev')]}").number_format = "0.0%"; rr_ += 1
RC.cell(rr_, 1, "FY2027 上半 EPS（Q1 實績＋Q2 指引）÷ 模型 FY2027 EPS（A）"); RC.cell(rr_, 3, f"=(q1_eps+g_q2eps)/PL!E{SUMR[('A', 'eps')]}").number_format = "0.0%"; rr_ += 1
RC.cell(rr_, 1, "Lam 系統營收 ÷ 模型晶圓前段（CY2026）"); RC.cell(rr_, 3, "=Units!E24").number_format = "0.0%"; rr_ += 1
RECON_LAST = rr_ - 1
RC.column_dimensions["A"].width = 58
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 30; RC.column_dimensions["J"].width = 70

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司財報取自 SEC EDGAR 原文；法說取自逐字稿摘要）"; SO["A1"].font = BOLD
E = "https://www.sec.gov/Archives/edgar/data/707549/"
srcs = [("公司：FY27 Q1 8-K 新聞稿（2026-10-21）", E + "000070754926000052/lrcx_exhibitx991xq1x2027.htm"),
 ("公司：FY27 Q1 10-Q（2026-10-22）", E + "000070754926000054/lrcx-20260927.htm"),
 ("公司：FY2026 10-K（2026-08-07）", E + "000070754926000037/lrcx-20260628.htm"),
 ("公司：FY26 Q4 8-K 新聞稿（2026-07-29）", E + "000070754926000033/lrcx_exhibitx991xq4x2026.htm"),
 ("公司：FY26 Q3 8-K 新聞稿（2026-04-22）", E + "000070754926000020/lrcx_exhibitx991xq3x2026.htm"),
 ("公司：FY26 Q2 8-K 新聞稿（2026-01-28）", E + "000070754926000006/lrcx_exhibitx991xq2x2026.htm"),
 ("公司：FY26 Q1 8-K 新聞稿（2025-10-22）", E + "000070754925000082/lrcx_exhibitx991xq1x2026.htm"),
 ("公司：FY25 Q4 8-K 新聞稿（2025-07-30）", E + "000070754925000068/lrcx_exhibitx991xq4x2025.htm"),
 ("公司：10-Q（FY26 Q1、Q2、Q3：客戶別占比）", E + "000070754926000022/lrcx-20260329.htm"),
 ("SEC XBRL：EPS 歷史（基本、稀釋）", "https://data.sec.gov/api/xbrl/companyconcept/CIK0000707549/us-gaap/EarningsPerShareBasic.json"),
 ("Motley Fool：FQ1-27 法說逐字稿（WFE、客戶別、CSBG、稅率）", "https://www.fool.com/earnings/call-transcripts/2026/10/21/lam-research-lrcx-q1-2027-earnings-call-transcript/"),
 ("MarketBeat：FQ4-26 法說重點（6 月季客戶別、WFE low-$150B）", "https://www.marketbeat.com/instant-alerts/lam-research-q4-earnings-call-highlights-2026-07-29/"),
 ("TIKR：FQ2-26 法說重點（12 月季客戶別、CY2025 WFE 約 110）", "https://www.tikr.com/blog/lam-research-stock-after-q2-eps-beats-foundry-surges-and-nand-waits"),
 ("GuruFocus：FQ1-27 法說重點（$200B WFE）", "https://www.gurufocus.com/news/9136007/lam-research-corp-lrcx-q1-2027-earnings-call-highlights-record-revenue-firstever-40-operating-margin-and-a-bullish-200-billion-wfe-outlook"),
 ("techwireasia：2022-10 出口管制影響 US$2.0–2.5B（類比）", "https://techwireasia.com/2022/10/us-chip-ban-on-china-may-cost-lam-research-a-staggering-us2-5bn/"),
 ("stockanalysis：現價、遠期 P/E", "https://stockanalysis.com/stocks/lrcx/"),
 ("stockanalysis：共識（FY2027）", "https://stockanalysis.com/stocks/lrcx/forecast/"),
 ("Yahoo Finance：共識（FY2027、FY2028）", "https://finance.yahoo.com/quote/LRCX/analysis/"),
 ("digrin：年底收盤價（原價與還原價）", "https://www.digrin.com/stocks/detail/LRCX/price"),
 ("macrotrends：年底收盤價（還原股利）", "https://www.macrotrends.net/stocks/charts/LRCX/lam-research/stock-price-history"),
 ("companiesmarketcap：年底 P/E（TTM 口徑）", "https://companiesmarketcap.com/lam-research/pe-ratio/"),
 ("市場層：markets/equipment 成品（本 repo，唯讀）", rel(EQ_F)),
 ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 70; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("Lam Research（LRCX）收支與估值模型 v0.2（AI 半導體 Project 步驟 5：設備與材料）　2026-10-25", True),
 ("模型命題：Lam 的系統營收跟著晶圓前段設備（WFE）的記憶體與代工邏輯支出走，記憶體占系統營收近一半（DRAM 與 NAND 升級）、中國占營收約三分之一。核心問題：WFE 在 2027 年後放緩、或對中國的出口管制加嚴時，FY2027 以後的 EPS 還撐得住現在約 17 倍的遠期本益比（2026-12-23 收盤 ÷ 未來 12 個月共識）嗎？", False), ("", False),
 ("會計年度：7 月到隔年 6 月（FY2027＝2026-07～2027-06）；FY(t)＝CY(t−1) 下半＋CY(t) 上半（上半占比 h1，基準 50%）。FY2026 已結束（實績）；FY2027 第一季（2026-09 季）已於 2026-10-21 公布並納入，12 月季用公司指引。金額十億美元。", False), ("", False),
 ("驅動因子 → 推導量", True),
 ("系統營收（日曆年）＝ k（份額係數）× 設備市場模型的 WFE 分項（代工與邏輯、DRAM、NAND；三情境；markets/equipment）；k 由 CY2026（FY26 Q3–Q4 實績＋FY27 Q1 實績＋Q2 指引）× 客戶別占比校準", False),
 ("CSBG（服務、備件、升級、Reliant）另推：CY2026 錨點 × 年增（CY2027 公司稱逾 15%；之後依情境 Assumed）", False),
 ("毛利率＝截距＋斜率 × ln 營收（FY2026 與 FY2027 上半年化兩點推導）；營業費用＝固定＋變動 × 營收（同兩點）；稅率 16.5%（公司說法）；股數 1.253B 起每年 −1.5%", False),
 (f"情境 A／B／C：WFE 分項讀設備市場模型 A（{WGT['A']}）／B（{WGT['B']}）／C（{WGT['C']}）；三情境都計出口管制法案：中國系統營收 A、B −20%，C −40%（CY2027 起，Assumed；2022 管制類比約三到四成）", False),
 ("Val：P/E 規則——10 年（2016–2025 年底）當期 P/E 分位，見頂年 25 分位、中段中位數、谷底 75 分位；循環位置依設備股共用規則（各情境見頂年度：" + "、".join(f"{s_} {PEAK[s_]}" for s_ in SC) + " → FY2027：" + CP.fy2027_text(PEAK) + "）。第 0 節：情境加權目標價。本版未做先驗，無 Andy 合理 P/E 對照。", False), ("", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。", False),
 ("已知限制：(1) k 只在 CY2026 一點校準，之後份額不變（漂移只在 Sens）；公司稱連續三年優於 WFE，若延續則模型偏低；(2) 客戶別占比為「設備與升級營收」口徑（10-Q），套用於系統營收；DRAM／NAND 拆分來自法說摘要；(3) 中國以總營收占比代用系統營收占比，出口管制折損為 Assumed；(4) 設備市場模型的 WFE 以 SEMI 2025 實績校準，與公司 WFE 口徑不同，只用成長率；(5) CY→FY 以上下半各半轉換，成長年下半較高（h1 區間 45–55%）；(6) CSBG 成長無由下而上（裝機量 × 每腔體支出）推導；(7) NAND 升級潮公司稱 2027 年結束，模型的 NAND 隨設備市場模型 NAND 支出成長，可能高估 CY2028 後的 NAND。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

CFG_V2 = dict(cols=COL, scn={"A": "順利", "B": "平平", "C": "不如預期"}, peers=[('應用材料（Applied Materials）', 'AMAT', 21.39, '2026-10-23', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）'),('科磊（KLA）', 'KLAC', 26.65, '2026-10-23', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）'),('ASML（美國 ADR）', 'ASML', 24.74, '2026-10-23', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）'),('東京威力科創（Tokyo Electron）', '8035.T', 27.09, '2026-10-21', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）')], fwd={2028: "wf28", 2029: "wf29", 2030: "wf30"}, fwd_note='目標時點（股價日＋12 個月）起算的 12 個月；各會計年度占比 wf28／wf29／wf30 由股價日自動算（In 頁；FY2028＝2027-07～2028-06）', a3='目標價（DCF 與 Comparable 加權）：見本頁第 {row} 列起「0. 目標價」（估值 v2 新增，放在既有內容之後以免位移既有列）；原「0. 目標價與上檔空間」改名為「舊法：規則值情境加權（參考）」',
    cur='US$',
    unit_rev='US$B',
    unit_ni='US$B',
    fmt='0.00',
    fmt_rev='#,##0.00',
    band_fmt='0.00',
    roe=('FY2024–FY2026', [0.4571, 0.5824, 0.6507], 'stockanalysis 比率頁（2026-10-25 讀取）：FY2024 45.71%、FY2025 58.24%、FY2026 65.07%', '單一來源；近 12 月 70.12%（同站）'),
    nim=('FY2016–FY2025，GAAP', [(5.89, 0.91405), (8.01, 1.7), (11.08, 2.38), (9.65, 2.19), (10.04, 2.25), (14.63, 3.91), (17.23, 4.61), (17.43, 4.51), (14.91, 3.83), (18.44, 5.36)], 'vcpscanner.com 年度損益（US$B）', '第二來源：FY2025 與 Q 頁實績核對；其餘年度單一來源'),
    cons_tp=(364.03, 'stockanalysis：34 位分析師平均 US$364.03（中位數 352.50；區間 255–500），資料更新 2026-10-22', '第二來源：未找到'),
    cons_feps=('=cons_eps28', '共識前瞻 EPS＝共識 FY2028 EPS（In 頁 cons_eps28，Yahoo 12.24）；本模型前瞻 EPS 為 6／12 FY2028＋6／12 FY2029，約晚半年', 'Derived'),
    peer_note='前段設備同業：應用材料、科磊、ASML、東京威力科創',
    dcf_note='；會計年度 7–6 月，FY2027＝2026-07～2027-06 以 t＝1 折現（略低估）',
    pe10='E32:E41',
    pe10_note='現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（當期口徑自算）的分位；只作檢查，不進目標價',
    px_note='現價＝In 頁 px（2026-10-23 收盤）',
    method='DCF（v0.3 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（股權報酬視為費用），以 WACC 折現到 2026-12-31（期中慣例；FY2027 只計評價日後 6 個月），FY2027–32 明確期（FY2030 起收斂法），終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)、RONIC＝WACC；EV 加淨現金與投資 ÷ 稀釋股數，以 ke 推到 12 個月後並扣除期間股利（DCF 頁、tools/fcff_dcf.py）；β 為自算產業 β（美國半導體設備同業中位數，Blume 調整）重新加槓桿（股權成本與 WACC 見 0.1 節）。Comparable：應用材料、科磊、ASML、東京威力科創前瞻 P/E 中位數 × 12 個月後前瞻 EPS。偏誤：會計年度 7–6 月以 t＝1 折現略低估；記憶體與中國循環風險只在情境 C 反映。',
    readme=['v0.2（2026-10-25）估值 v2：Val 頁新增「0. 目標價」（放在既有內容之後，不位移既有列）＝0.5 × DCF 目標價（股東現金流＝EPS ×（1 − g／ROE），FY2027–32 明確期＋永續，r 10%、g 4%，情境權重 A 0.3／B 0.5／C 0.2）＋0.5 × Comparable 目標價（同業前瞻 P/E 中位數 × 12 個月後前瞻 EPS）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解、歷史分位檢查。原「0. 目標價與上檔空間」改名「舊法：規則值情境加權（參考）」，不再叫目標價。', '預估期間延伸到 FY2032：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（PL 頁底部延伸區塊，灰底）。情境對應：A＝順利、B＝平平、C＝不如預期（原為顆數情境）。本版未做先驗，無 Andy 合理 P/E 對照。三情境在 FY2028 之前完全相同（FY2027 只差顆數係數、而係數從 CY2028 才分歧），DCF 情境仍照算，差異來自 FY2028 之後。'])

# ---------------- 估值 v2（2026-10-25，Andy 11:18／11:20／11:28／11:53）：PL 延伸到 FY2032（收斂法）＋ Val「0. 目標價」（DCF 與 Comparable 加權） ----------------
# 為不位移既有儲存格（FY2026–FY2029 既有 EPS 逐格不變），新內容放在各頁既有內容之後；HTML 估值章第一個區塊讀「0.3 結論」
def valuation_v2(CFG):
    cols = CFG["cols"]; MF = CFG["fmt"]; YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
    FADEFILL = PatternFill("solid", fgColor="E7E6E6")
    # --- In：目標價與收斂法參數（黃底；Assumed，Andy 可改） ---
    r = IN.max_row + 2
    IN.cell(r, 1, "J. 目標價（DCF 與 Comparable 加權）與 FY2030–32 收斂法參數（v2 新增；黃底＝Assumed，Andy 可改）").font = BOLD; r += 1
    def inrow(key, item, unit, base, tag, s1, s2, fmt=None, yellow=False):
        nonlocal r
        IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
        c = IN.cell(r, 5, base)
        if not (isinstance(base, str) and base.startswith("=")): c.font = BLUE
        if fmt: c.number_format = fmt
        if yellow: c.fill = KEY
        IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
        wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
        r += 1
    # v0.3：刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；DCF 折現率見 In 頁 M2 節（tools/fcff_dcf.py）
    inrow("tp_g", "PL 延伸期營收年增的收斂目標（情境 B；FY2032；v0.3 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", 0.04, "Assumed", "Andy 可改（工作單預設 4%）", "情境 A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt（PL 頁延伸區塊）", "0.0%", True)
    inrow("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", 0.5, "Assumed", "Andy 可改（2026-10-25 11:53：DCF／Comparable 各半）", "—", "0%", True)
    if CFG["nim"]:
        inrow("nim10", f"十年平均淨利率（{CFG['nim'][0]}，各年淨利 ÷ 營收的平均）", "%", "=AVERAGE(" + ",".join(f"{n}/{d}" for d, n in CFG["nim"][1]) + ")", "Derived", CFG["nim"][2], CFG["nim"][3], "0.0%")
    else:
        IN.cell(r, 1, "nim10"); IN.cell(r, 2, "十年平均淨利率"); IN.cell(r, 3, "%"); IN.cell(r, 5, "未找到"); IN.cell(r, 7, "Assumed")
        IN.cell(r, 8, CFG["nim_missing"]); IN.cell(r, 9, "依工作單：找不到十年平均時用最後一年（FY2029）淨利率 × 0.8；PL 延伸區塊逐情境計算"); r += 1
    inrow("cons_tp", "市場共識目標價（賣方平均）", CFG["cur"], CFG["cons_tp"][0], "Interested-party", CFG["cons_tp"][1], CFG["cons_tp"][2], MF)
    inrow("cons_feps", "共識前瞻 EPS（差距拆解用）", CFG["cur"], CFG["cons_feps"][0], "Interested-party", CFG["cons_feps"][1], CFG["cons_feps"][2], MF)

    # --- PL：延伸到 FY2032（收斂法） ---
    p0 = PL.max_row + 3
    PL.cell(p0, 1, "延伸到 FY2032（v2 新增）：FY2025–FY2029 引用本頁頂端摘要；灰底 FY2030–FY2032 為收斂法，非驅動因子推導").font = BOLD
    PL.cell(p0 + 1, 1, "收斂法：營收年增由 FY2029 年增線性收斂到 FY2032 的長期成長（A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt）；淨利率由 FY2029 線性收斂（A＝FY2029、B＝FY2029 與十年平均的中點、C＝十年平均" + ("" if CFG["nim"] else "；十年平均未找到，以 FY2029 × 0.8 代替（Assumed）") + "）；股數維持 FY2029（EPS 與淨利同比例）")
    ext_cols = {y: chr(ord("C") + y - 2025) for y in range(2025, 2033)}
    hdr(PL, p0 + 2, ["情境（延伸）", "單位"] + [str(PL[f"{cols[y]}3"].value) for y in range(2025, 2030)] + ["FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"])
    EXT = {}; pr = p0 + 3
    gadd = {"A": "+0.02", "B": "", "C": "-0.02"}
    for s in SC:
        PL.cell(pr, 1, f"情境 {s}（{CFG['scn'][s]}）").font = BOLD; pr += 1
        R = {k: pr + i for i, k in enumerate(("rev", "g", "nim", "ni", "eps"))}
        for k, lab in (("rev", "營收"), ("g", "  營收年增"), ("nim", "  淨利率（淨利 ÷ 營收）"), ("ni", "淨利（收斂法延伸）"), ("eps", "EPS（延伸）")):
            PL.cell(R[k], 1, lab); PL.cell(R[k], 2, {"rev": CFG["unit_rev"], "ni": CFG["unit_ni"], "eps": CFG["cur"]}.get(k, "%"))
        for y in range(2025, 2033):
            c = ext_cols[y]; pc = ext_cols.get(y - 1)
            if y <= 2029:
                PL[f"{c}{R['rev']}"] = f"={cols[y]}{SUMR[(s, 'rev')]}"
                PL[f"{c}{R['ni']}"] = f"={cols[y]}{SUMR[(s, 'ni')]}"
                PL[f"{c}{R['eps']}"] = f"={cols[y]}{SUMR[(s, 'eps')]}"
                PL[f"{c}{R['nim']}"] = f"={c}{R['ni']}/{c}{R['rev']}"
                if y > 2025: PL[f"{c}{R['g']}"] = f"={c}{R['rev']}/{pc}{R['rev']}-1"
            else:
                k = y - 2029
                mT = {"A": f"$G{R['nim']}", "B": f"($G{R['nim']}+{'nim10' if CFG['nim'] else '0.8*$G' + str(R['nim'])})/2", "C": "nim10" if CFG["nim"] else f"0.8*$G{R['nim']}"}[s]
                PL[f"{c}{R['g']}"] = f"=$G{R['g']}+((tp_g{gadd[s]})-$G{R['g']})*{k}/3"
                PL[f"{c}{R['rev']}"] = f"={pc}{R['rev']}*(1+{c}{R['g']})"
                PL[f"{c}{R['nim']}"] = f"=$G{R['nim']}+({mT}-$G{R['nim']})*{k}/3"
                PL[f"{c}{R['ni']}"] = f"={c}{R['rev']}*{c}{R['nim']}"
                PL[f"{c}{R['eps']}"] = f"=$G{R['eps']}*{c}{R['ni']}/$G{R['ni']}"
                for kk in R: PL[f"{c}{R[kk]}"].fill = FADEFILL
            for kk, fm in (("rev", CFG["fmt_rev"]), ("g", "0.0%"), ("nim", "0.0%"), ("ni", CFG["fmt_rev"]), ("eps", MF)):
                if PL[f"{c}{R[kk]}"].value is not None: PL[f"{c}{R[kk]}"].number_format = fm
        PL.cell(R["rev"], 11, "FY2030 起為收斂法，非驅動因子推導")
        EXT[s] = R; pr += 6
    for c in "IJ": PL.column_dimensions[c].width = 14
    PL.column_dimensions["K"].width = 40

    # --- Val：舊法改名（不再叫目標價） ---
    REN = (("0. 目標價與上檔空間", "舊法：規則值情境加權（參考）"), ("目標價（12 個月，情境加權）", "規則值情境加權價（12 個月；參考）"),
           ("上檔空間（目標價 ÷ 現價 − 1）", "相對現價（規則值情境加權價 ÷ 現價 − 1）"), ("目標價方法", "規則值方法"))
    for row in V.iter_rows(min_col=1, max_col=1):
        v = row[0].value
        if isinstance(v, str):
            for a, b in REN:
                if v.startswith(a): row[0].value = b + v[len(a):]; break
    # --- Val：0. 目標價（列標籤依工作單逐字；B／C／D＝A 順利／B 平平／C 不如預期） ---
    t0 = V.max_row + 3
    T = {}
    def tset(rr, key, label, fs, fmt, note=""):
        V.cell(rr, 1, label); T[key] = rr
        for c, f in zip("BCD", fs):
            if f is None: continue
            V[f"{c}{rr}"] = f; V[f"{c}{rr}"].number_format = fmt
        if note: V[f"E{rr}"] = note
    V.cell(t0, 1, "0. 目標價").font = BOLD; T["top"] = t0
    V.cell(t0 + 1, 1, "0.1 DCF（股東權益現金流，FY2027–FY2032 明確期＋FY2032 後永續）").font = BOLD; T["h01"] = t0 + 1
    hdr(V, t0 + 2, ["項目", f"A（{CFG['scn']['A']}）", f"B（{CFG['scn']['B']}）", f"C（{CFG['scn']['C']}）", "說明"]); T["hd1"] = t0 + 2
    V.cell(t0 + 3, 1, "情境 EPS（FY2027–FY2032）"); V[f"E{t0 + 3}"] = "PL 頁延伸區塊；FY2030 起為收斂法"; T["eps_h"] = t0 + 3
    EPSR = {}
    for i, y in enumerate(YRS6):
        tset(t0 + 4 + i, f"eps{y}", f"  FY{y}", [f"=PL!{ext_cols[y]}{EXT[s]['eps']}" for s in SC], MF); EPSR[y] = t0 + 4 + i
    rr = t0 + 10
    V.cell(rr, 1, "股東現金流＝EPS ×（1 − tp_g ÷ tp_roe）"); V[f"E{rr}"] = "模型無折舊與資本支出項目，故不用（淨利＋折舊－資本支出）；設備股資本支出低（輕資產），此式偏誤小"; T["cf_h"] = rr
    tset(rr + 1, "reinv", "  再投資率（tp_g ÷ tp_roe，上限 0.8）", ["=MIN(tp_g/tp_roe,0.8)", None, None], "0.0%", "ROE 為近三年平均（In 頁 tp_roe）")
    RV = rr + 1; CFR = {}
    for i, y in enumerate(YRS6):
        tset(rr + 2 + i, f"cf{y}", f"  FY{y}", [f"={c}{EPSR[y]}*(1-$B${RV})" for c in "BCD"], MF); CFR[y] = rr + 2 + i
    c1, c6 = CFR[2027], CFR[2032]
    tset(rr + 8, "dcfv", "DCF 情境每股價值（折現率 tp_r）", [f"=SUMPRODUCT({c}{c1}:{c}{c6},1/(1+tp_r)^{{1;2;3;4;5;6}})+{c}{c6}*(1+tp_g)/(tp_r-tp_g)/(1+tp_r)^6" for c in "BCD"], MF,
         "Σ 明確期現金流 ÷ (1＋r)^t ＋ 永續價值 ÷ (1＋r)^6；永續價值＝FY2032 現金流 ×(1＋g)÷(r−g)；基準日 2026 年底，t＝1 對 FY2027" + CFG["dcf_note"])
    tset(rr + 9, "dcf12", "  DCF 情境價值推到 12 個月後（×(1＋tp_r)）", [f"={c}{rr + 8}*(1+tp_r)" for c in "BCD"], MF)
    tset(rr + 10, "dcftp", "DCF 目標價（情境加權）", [f"=tp_wA*B{rr + 9}+tp_wB*C{rr + 9}+tp_wC*D{rr + 9}", None, None], MF, "Σ 權重 × 情境價值 ×(1＋r)；權重見 In 頁 tp_wA／tp_wB／tp_wC")
    q = rr + 12
    V.cell(q, 1, "0.2 Comparable（市場主流同業前瞻 P/E）").font = BOLD; T["h02"] = q
    hdr(V, q + 1, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"]); T["phd"] = q + 1
    for i, (nm, tk, pe, dt, src) in enumerate(CFG["peers"], q + 2):
        V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
        V.cell(i, 4, dt); V.cell(i, 5, src); V.cell(i, 6, "Interested-party")
    pl_ = q + 1 + len(CFG["peers"]); T["p1"] = q + 2; T["pl"] = pl_
    q = pl_ + 1
    tset(q, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C{T['p1']}:C{pl_})", None, None], "0.0", CFG["peer_note"])
    fw = CFG["fwd"]
    def feps(c): return "(" + "+".join(f"{w}*{c}{EPSR[y]}" for y, w in fw.items()) + ")"
    tset(q + 1, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=tp_wA*" + feps("B") + "+tp_wB*" + feps("C") + "+tp_wC*" + feps("D"), None, None], MF, CFG["fwd_note"])
    tset(q + 2, "comptp", "Comparable 目標價", [f"=B{q}*B{q + 1}", None, None], MF, "同業中位數 × 上列 EPS")
    q += 4
    V.cell(q, 1, "0.3 結論").font = BOLD; T["h03"] = q
    hdr(V, q + 1, ["項目", "數值", "", "", "說明"]); T["hd3"] = q + 1
    q += 2
    tset(q, "tpw", "目標價（DCF 與 Comparable 加權）", [f"=tp_w_dcf*B{T['dcftp']}+(1-tp_w_dcf)*B{T['comptp']}", None, None], MF, "tp_w_dcf × DCF 目標價＋（1 − tp_w_dcf）× Comparable 目標價；tp_w_dcf 見 In 頁")
    tset(q + 1, "comp2", "Comparable 目標價（市場主流同業法）", [f"=B{T['comptp']}", None, None], MF, "引用 0.2")
    tset(q + 2, "cons", "市場共識目標價", ["=cons_tp", None, None], MF, CFG["cons_tp"][1])
    tset(q + 3, "upw", "上檔空間：加權目標價", [f"=B{q}/px-1", None, None], "0.0%", CFG["px_note"])
    tset(q + 4, "upc", "上檔空間：Comparable 目標價", [f"=B{q + 1}/px-1", None, None], "0.0%")
    tset(q + 5, "geps", "與市場共識目標價的差距：EPS 因素", [f"=B{T['feps']}/cons_feps-1", None, None], "0.0%", "本模型 12 個月後前瞻 EPS ÷ 共識前瞻 EPS − 1；" + CFG["cons_feps"][1])
    tset(q + 6, "gmul", "與市場共識目標價的差距：倍數因素", [f"=(cons_tp/cons_feps)/B{T['pmed']}-1", None, None], "0.0%")
    V[f"E{q + 6}"] = f'="共識目標價 ÷ 共識前瞻 EPS 隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B{T["pmed"]},"0.0")&"x"'
    tset(q + 7, "band", "價格帶（DCF 不如預期～順利）", [f'=TEXT(D{T["dcf12"]},"{CFG["band_fmt"]}")&"～"&TEXT(B{T["dcf12"]},"{CFG["band_fmt"]}")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
    PE = CFG["pe10"]
    tset(q + 8, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）",
         [f"=IF(px/{c}{EPSR[2028]}<MIN({PE}),0,IF(px/{c}{EPSR[2028]}>MAX({PE}),1,PERCENTRANK({PE},px/{c}{EPSR[2028]})))" for c in "BCD"], "0%", CFG["pe10_note"])
    V.cell(q + 9, 1, "目標價方法"); V[f"B{q + 9}"] = CFG["method"]; T["meth"] = q + 9
    for k in ("dcftp", "comptp", "tpw"): V[f"B{T[k]}"].fill = KEY
    if CFG.get("a3"): V["A3"] = CFG["a3"].format(row=t0)

    # --- Sens：目標價參數 ---
    s0 = SE.max_row + 3
    SE.cell(s0, 1, "目標價參數（v2 新增；只改 DCF 參數與權重，PL 收斂法的長期成長不隨 tp_g 變動）").font = BOLD
    hdr(SE, s0 + 1, ["案例", "設定", "DCF 目標價", "Comparable 目標價", "加權目標價", "相對基準"])
    def dcf_formula(c, r_="tp_r", g="tp_g"):
        cf = lambda y: f"Val!{c}{EPSR[y]}*(1-MIN({g}/tp_roe,0.8))"
        pv = "+".join(f"{cf(y)}/(1+{r_})^{t}" for t, y in enumerate(YRS6, 1))
        return f"({pv}+{cf(2032)}*(1+{g})/({r_}-{g})/(1+{r_})^6)"
    cases = [("基準", "r 10%、g 4%、DCF 權重 0.5", {}), ("折現率 +1pt", "r 11%", dict(r_="(tp_r+0.01)")), ("折現率 −1pt", "r 9%", dict(r_="(tp_r-0.01)")),
             ("長期成長 +1pt", "g 5%（永續與再投資率）", dict(g="(tp_g+0.01)")), ("長期成長 −1pt", "g 3%", dict(g="(tp_g-0.01)")),
             ("DCF 權重 0.4", "Comparable 0.6", dict(w="0.4")), ("DCF 權重 0.8", "Comparable 0.2", dict(w="0.8"))]
    for k, (nm, st, kw) in enumerate(cases):
        i = s0 + 2 + k; w = kw.pop("w", "tp_w_dcf")
        SE.cell(i, 1, nm); SE.cell(i, 2, st)
        rr_ = kw.get("r_", "tp_r")
        SE[f"C{i}"] = "=(" + "+".join(f"tp_w{s}*{dcf_formula(c, **kw)}" for s, c in zip(SC, "BCD")) + f")*(1+{rr_})"
        SE[f"D{i}"] = f"=Val!B{T['comptp']}"
        SE[f"E{i}"] = f"={w}*C{i}+(1-{w})*D{i}"
        SE[f"F{i}"] = f"=E{i}/E${s0 + 2}-1"
        for c in "CDE": SE[f"{c}{i}"].number_format = MF
        SE[f"F{i}"].number_format = "0.0%"
    T["sens0"] = s0; T["sens_last"] = s0 + 1 + len(cases)

    # --- README 頁 ---
    rr = RD.max_row + 1
    for t in CFG["readme"]:
        RD.cell(rr, 1, t); rr += 1
    return T, EXT

V2T, V2EXT = valuation_v2(CFG_V2)

# ---------------- v0.3（2026-11-05）：標準版 DCF（無槓桿自由現金流 FCFF＋WACC；tools/fcff_dcf.py）取代股東現金流法 ----------------
# 依據：docs/plan/個股DCF標準規格.md v1.0、工作單「AI半導體 個股 DCF 改為標準版」（Andy 2026-11-05 20:42、20:45、21:21）。
# 做法：Val 0.1 節（原股東現金流）整段改寫為 FD 摘要（列數不變，0.2、0.3 節位置不動）；原 0.1 節的情境 EPS 表移到新 DCF 頁，
#   Comparable 的 12 個月後前瞻 EPS 與歷史倍數檢查改讀 DCF 頁（數值不變）；Sens 頁目標價參數段改為 FD 標準案例。
import re as _re3
def dcf_v03(T, paths, years, frac0, ver, a1, a2, MF, band_fmt, conv_from=None, nc_bs=None, nc_note="", detail_title=None, usd=False):
    DW = wb.create_sheet("DCF")
    DW["A1"] = a1; DW["A2"] = a2
    DW.cell(4, 1, "情境 EPS（FY2027–FY2032；v0.2 起在 Val 0.1 節，" + ver + " 移到本頁；Val 的 12 個月後前瞻 EPS 與歷史倍數檢查讀本表，數值不變）").font = BOLD
    hdr(DW, 5, ["項目", "A", "B", "C", "說明"])
    emap = {}
    for i, y in enumerate((2027, 2028, 2029, 2030, 2031, 2032)):
        rv = T[f"eps{y}"]; r = 6 + i; emap[rv] = r
        DW.cell(r, 1, f"  FY{y}")
        for c in "BCD":
            DW[f"{c}{r}"] = V[f"{c}{rv}"].value; DW[f"{c}{r}"].number_format = MF
    DW.cell(6, 5, "PL 頁延伸區塊；FY2030 起為收斂法")
    rx = _re3.compile(r"(?<![A-Za-z_!$\d])\$?([BCD])\$?(\d+)(?![\d(])")
    for k in ("feps", "pr"):
        for c in "BCD":
            v = V[f"{c}{T[k]}"].value
            if isinstance(v, str):
                V[f"{c}{T[k]}"].value = rx.sub(lambda m: f"DCF!${m.group(1)}${emap[int(m.group(2))]}" if int(m.group(2)) in emap else m.group(0), v)
    R = FD.write_detail(DW, 14, paths, years, frac0, conv_from=conv_from, fmt=MF, stub=True,
                        title=detail_title or "三情境 FCFF 明細（金額單位同 PL 頁；年度一欄；期中慣例）")
    R["end"] = FD.write_checks(DW, R["end"], nc_bs=nc_bs, nc_note=nc_note) + 1
    DW.column_dimensions["A"].width = 60; DW.column_dimensions["B"].width = 40
    for c in "CDEFGH": DW.column_dimensions[c].width = 13
    r1, r2 = T["h01"], T["dcftp"]
    assert str(V.cell(r1, 1).value).startswith("0.1 DCF"), V.cell(r1, 1).value
    _ns = FD.summary_rows(stub=True)   # 第二輪修正：模組 v2 stub 期在「＋淨現金與投資」後多兩列，用原 0.1 節之後的空白列
    for rr in range(r2 + 1, r1 + _ns):
        assert all(V.cell(rr, cc).value is None for cc in range(1, 8)), (rr, V.cell(rr, 1).value)
    assert V.cell(r1 + _ns, 1).value is None, V.cell(r1 + _ns, 1).value
    r2 = max(r2, r1 + _ns - 1)
    for rr in range(r1, r2 + 1):
        for cc in range(1, 8):
            V.cell(rr, cc).value = None; V.cell(rr, cc).fill = PatternFill(); V.cell(rr, cc).font = Font()
    S = FD.write_summary(wb, V, r1, R, list(SC), ["tp_wA", "tp_wB", "tp_wC"], fmt=MF,
                         title=f"0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；{ver}；明細見 DCF 頁）", beta_note="自算產業 β 重新加槓桿")
    V[f"B{T['tpw']}"] = f"=tp_w_dcf*B{S['dcf']}+(1-tp_w_dcf)*B{T['comptp']}"
    V[f"B{T['band']}"] = f'=TEXT(D{S["v12"]},"{band_fmt}")&"～"&TEXT(B{S["v12"]},"{band_fmt}")'
    s0, s1 = T["sens0"], T["sens_last"]
    for rr in range(s0, s0 + 16):
        for cc in range(1, 10):
            if rr > s1: assert SE.cell(rr, cc).value is None, (rr, cc, SE.cell(rr, cc).value)
            SE.cell(rr, cc).value = None; SE.cell(rr, cc).fill = PatternFill(); SE.cell(rr, cc).font = Font()
    ts = FD.write_sens(SE, s0, R, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", fmt=MF,
                       title=f"目標價參數敏感度（{ver} 標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）", beta_du="beta_du", usd=usd)
    SE.column_dimensions["G"].width = 14
    T.update(dcf=S["dcf"], v12=S["v12"], S=S, R=R, ts=ts)
    for k in ("eps_h", "cf_h", "reinv", "dcfv", "dcf12", "dcftp") + tuple(f"eps{y}" for y in range(2027, 2033)) + tuple(f"cf{y}" for y in range(2027, 2033)):
        T.pop(k, None)
    T["dcftp"] = S["dcf"]; T["sens_last"] = ts[1]
    # 第二輪修正：模組 v2 的 In 頁 M2 標題不寫版號（原本此處改寫版號的段落刪除）
    return T
_EXTC = {y: chr(ord("C") + y - 2025) for y in range(2025, 2033)}   # PL 延伸區塊欄（valuation_v2 同式）
FY_X = list(range(2027, 2033))
def _ebit(s_, y):
    return f"PL!{COL[y]}{PB[s_]['oi']}" if y <= 2029 else f"=PL!{_EXTC[y]}{V2EXT[s_]['ni']}/(1-tax)-oth_inc"
# 第三輪修正（2026-11-06）：stub 期 2026-09-27 → 12-31＝FY2027 第二季（公司指引：營收 8.6、營業利益率 40.5%），改用 Q 頁第二季指引欄（優先用模型季度數），
#   不再用 FY2027 全年 FCFF × stub_frac。FCFF＝營業利益 ×（1 − tax）＋營收 ×（fc_da − fc_cx）− fc_wc × FY2027 營收增量 ÷ 4（各情境 DCF 頁營收增量列）
R3_STUB = "Q!$H$13*(1-tax)+Q!$H$6*(fc_da-fc_cx)"
R3_FCFF0, R3_INC0 = 31, 22   # DCF 頁第一條路徑的 FCFF 列、營收增量列（write_detail r0＝14；每路徑 28 列；建好後 assert）
DPATHS = [dict(name=s_, label=f"情境 {s_}（{CFG_V2['scn'][s_]}）", rev={y: f"PL!{_EXTC[y]}{V2EXT[s_]['rev']}" for y in FY_X}, rev0=f"PL!{_EXTC[2026]}{V2EXT[s_]['rev']}",
              ebit={y: _ebit(s_, y) for y in FY_X}, tax={y: "tax" for y in FY_X}, ebit_note="FY2030 起＝淨利 ÷（1 − tax）− oth_inc（PL 延伸區塊只有淨利）",
              stub_fcff=R3_STUB + f"-fc_wc*DCF!$C${R3_INC0 + 28 * _k}/4") for _k, s_ in enumerate(SC)]
V2T = dcf_v03(V2T, DPATHS, FY_X, 0.5, "v0.3",
              "DCF — 標準版（v0.3）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（v0.3.1 起；原 FY2026 年底 2026-06-28；期中慣例）；終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py",
              "EBIT：FY2027–FY2029 取 PL 推導區塊「營業利益」；FY2030–FY2032（PL 延伸區塊只有淨利）由淨利還原：EBIT＝淨利 ÷（1 − tax）− oth_inc（與 PL 淨利＝（營業利益＋業外）×（1 − tax）同式）。稅率：tax（非 GAAP 16.5%）。"
              "業外收益不進 NOPAT，現金另在評價時加入。折舊、資本支出：近三年占營收比例（In 頁 fc_da、fc_cx），FY2028 起資本支出線性收斂到 FY2026 實績 fc_cx_ss；營運資金：近三年平均占營收 × 營收增量。",
              CFG_V2["fmt"], CFG_V2["band_fmt"], nc_bs="7.437-(3.49+3732)/1000-387.002/1000",
              nc_note="Q1 FY2027 資產負債表（US$B）：現金 7.437 − 債務與融資租賃（0.00349＋3.732）− 營業租賃（FY2026 年底 10-K 0.387002）",
              detail_title="三情境 FCFF 明細（US$B；FY2027＝2026-07～2027-06，評價日 2026-12-31 後只計 6 個月）")
for _k, s_ in enumerate(SC):   # 第三輪修正：stub_fcff 引用的列號核對
    assert V2T["R"]["paths"][s_]["fcff"] == R3_FCFF0 + 28 * _k and V2T["R"]["paths"][s_]["drev"] == R3_INC0 + 28 * _k, (s_, V2T["R"]["paths"][s_])
if os.environ.get("V2_ROWS"):
    print("V2", V2T, V2EXT)

# ---------------- v0.2.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（Andy 2026-10-25 14:00／14:17）----------------
# 新列一律放在 Val、README 工作表既有內容之後，不位移既有列；既有數值不變
VER_PREV, VER_NOW = 'v0.2', 'v0.2.1'
OBS = [
 "目標價 US$203（DCF 147、Comparable 259 各半），比現價 230.10（2026-10-23）低 11.8%，級距 0%～−25%；Comparable 單獨為 +12.5%。DCF 比現價低 36.2%，因情境 B、C 的 EPS 在 FY2029 後依收斂法下滑（C 的 FY2032 EPS 5.25 只有 FY2027 9.42 的 56%），不是 ROE（近三年 56.3%）。",
 "與市場的主要差異在 EPS：本模型前瞻 EPS 10.07 比共識 FY2028 EPS 12.15 低 17.1%（期間約晚四個月），情境 A 的 FY2028 EPS 10.68 也比共識低 12.1%；共識目標價 364.03 隱含 30.0 倍，比同業前瞻 P/E 中位數 25.7 倍高 16.6%。",
 "出口管制與設備市場情境最敏感：中國系統營收 −40% 使 FY2028 EPS −11.8%、設備情境 C 使 −18.2%。下一個檢驗點是 FY2027 第二季（12 月季）財報（預計 2027-01 下旬），檢驗 CY2027 上半年的權重（45%～55% 時 FY2027 EPS ±6.6%）。"
]   # 重點觀察（數字取自重算後的 Val／PL／Sens；與 README.md 相同文字）
UPW_ROW = next(r_ for r_ in range(1, V.max_row + 1) if V.cell(r_, 1).value == "上檔空間：加權目標價")
GRADE_ROW = V.max_row + 1; REC_ROW = GRADE_ROW + 1
_u = f"B{UPW_ROW}"
V.cell(GRADE_ROW, 1, "上檔空間級距")
V[f"B{GRADE_ROW}"] = f'=IF({_u}>0.5,"大於 50%",IF({_u}>0.25,"25%–50%",IF({_u}>=0,"0%–25%",IF({_u}>=-0.25,"0%～−25%",IF({_u}>=-0.5,"−25%～−50%","小於 −50%")))))'
V[f"B{GRADE_ROW}"].number_format = "@"
V[f"E{GRADE_ROW}"] = f"以「上檔空間：加權目標價」（第 {UPW_ROW} 列）分六級（Andy 2026-10-25 14:00）"
V.cell(REC_ROW, 1, "投資建議")
V[f"B{REC_ROW}"] = f'=IF({_u}>0.5,"強力買進",IF({_u}>0.25,"買進",IF({_u}>=-0.25,"中立",IF({_u}>=-0.5,"放空","強力放空"))))'
V[f"B{REC_ROW}"].number_format = "@"
V[f"E{REC_ROW}"] = "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空（剛好 +25% 為中立、+50% 為買進、−25% 為中立、−50% 為放空）"
_t = RD["A1"].value
assert VER_PREV in _t and VER_NOW not in _t, _t
RD["A1"] = _t.replace(VER_PREV, VER_NOW, 1)
for r_ in range(2, RD.max_row + 1):
    _v = RD.cell(r_, 1).value
    if isinstance(_v, str) and _v.startswith("版本："):
        RD.cell(r_, 1, "版本：" + VER_NOW + "（2026-10-25：補上檔空間級距、投資建議、重點觀察，數值不變）。前版：" + _v[3:])
        break
rn = RD.max_row + 1
RD.cell(rn, 1, VER_NOW + "：補上檔空間級距、投資建議、重點觀察（數值不變）。Val 頁最後新增「上檔空間級距」「投資建議」兩列（第 " + str(GRADE_ROW) + "、" + str(REC_ROW) + " 列，依「上檔空間：加權目標價」的固定規則）；重點觀察見下方三列。")
RD.cell(rn + 1, 1, f'="投資建議："&Val!B{REC_ROW}&"（依上檔空間固定規則）"')
for k_, o_ in enumerate(OBS, 1):
    RD.cell(rn + 1 + k_, 1, f"重點觀察 {k_}：" + o_)

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402

# ---------------- Wattonomics 錨定（三層校準原則；Siliconomics v0.13，決策 S37）----------------
# In：三列 wta_27／28／29 接在模型輸入最後（apply_in_layout 的「情境驅動對照」展示節接在其後）；Sens：案例區塊放在既有內容最下方，摘要列接在案例清單之後
sys.path.insert(0, os.path.join(ROOT, "siliconomics")); import reader as SIL  # noqa: E402
from openpyxl.workbook.defined_name import DefinedName as _DN  # noqa: E402
from openpyxl.styles import Font as _F  # noqa: E402
def _wta_in(wb):
    ws = wb["In"]; r = ws.max_row + 1
    ws.cell(r, 1, f"Z. Wattonomics 錨定係數（敏感度用；Siliconomics {SIL.VERSION}）").font = _F(bold=True); r += 1
    rows_ = []; SIL.wta_rows(lambda *a: rows_.append(a))
    for a in rows_:
        for j, v in enumerate(a, 1):
            if v is not None: ws.cell(r, j, v)
        ws.cell(r, 5).font = _F(color="0000FF")
        wb.defined_names[a[0]] = _DN(a[0], attr_text=f"In!$E${r}")
        r += 1
_wta_in(wb)
WTA_READ = "讀法：Wattonomics 錨定：以情境 B 為底，產業量 CY2027 起 × wta（Siliconomics SIF_WTAnchor_Base＝R4 比值）；FY2026 維持錨點。三層校準原則（Andy 2026-11-04）；個股基準暫不改，2027-01～02 雲端資本支出指引後再決定。"

def _wta_f(SE, w0, CM, desc):
    SE.cell(w0, 1, "Wattonomics 錨定（三層校準原則）").font = BOLD
    SE.cell(w0 + 1, 1, WTA_READ)
    SE.cell(w0 + 2, 1, desc)
    hdr(SE, w0 + 3, ["日曆年", "單位"] + [f"CY{y}" for y in range(2025, 2030)] + ["", "來源"])
    fr = w0 + 4
    SE.cell(fr, 1, "Wattonomics 錨定係數（In 頁 wta_27／28／29）"); SE.cell(fr, 2, "x")
    for y, f in zip(range(2025, 2030), (1, 1, "=wta_27", "=wta_28", "=wta_29")): SE[f"{CM[y]}{fr}"] = f; SE[f"{CM[y]}{fr}"].number_format = "0.000"
    return fr
WTA_AIWFE = "產業量＝設備市場模型（markets/equipment，情境 B）中標〔AI〕的分項：先進邏輯〔AI〕、DRAM（含 HBM）〔AI〕、先進封裝〔AI〕；CY2027 起 × wta，其他分項不變。注意：設備市場由公司資本支出推得，與部署 GW 只是間接連動（資本支出領先產能），此處依工作單以同年係數近似。"

fr = _wta_f(SE, SE.max_row + 3, COL, WTA_AIWFE + " 本模型：先進邏輯〔AI〕與 DRAM（含 HBM）〔AI〕× wta；其他代工與邏輯、NAND 不變。CSBG、份額、毛利率照情境 B。")
RW = engine(SE, fr + 3, "案例區塊：Wattonomics 錨定（情境 B 為底；設備市場 AI 分項 CY2027 起 × wta）", scn="B", wf={y: f"${COL[y]}${fr}" for y in (2027, 2028, 2029)})
put_case(nn + 2, "Wattonomics 錨定（情境 B 為底）", "設備市場 AI 分項 CY2027 起 × wta；相對欄對情境 B 列", RW)
for a_, b_ in (("E", "D"), ("H", "G")): SE[f"{a_}{nn + 2}"] = f"={b_}{nn + 2}/{b_}{nn}-1"
RMX.apply(wb, "lrcx")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.2.2", "2026-10-31")  # v0.2.2：In 頁版面（個股模型原則第 8 節；數值不變）
# ---------------- v0.2.3（2026-11-05）：只改展示層——README 新增「展示層」「命題回覆」兩段（個股 HTML 版面規格 v1.0；公式帶數字）----------------
# 新列放在 README 既有內容之後，不位移既有列；README 以外的工作表不動
def _rw(ws, text, exact=False, col=1, start=1):
    for r_ in range(start, ws.max_row + 1):
        v_ = ws.cell(r_, col).value
        if isinstance(v_, str) and ((v_.strip() == text) if exact else v_.strip().startswith(text)):
            return r_
    raise KeyError((ws.title, text))
def _F(*parts):   # 文字公式：字串常數每段 ≤ 120 字（Excel 公式內字串常數上限 255 字元）；("=", 運算式) 為公式片段
    out = []
    for p_ in parts:
        if isinstance(p_, tuple):
            out.append(p_[1])
        else:
            s_ = str(p_)
            out += ['"' + s_[i_:i_ + 120].replace('"', '""') + '"' for i_ in range(0, len(s_), 120)]
    return "=" + "&".join(out)
_E = lambda e: ("=", e)
_TX = lambda c, f: _E(f'TEXT({c},"{f}")')
_SG = lambda c: _TX(c, "+0.0%;-0.0%")
_PC = lambda c: _TX(c, "0.0%")
_UP = lambda c: _E(f'IF({c}>=0,"高 ","低 ")&TEXT(ABS({c}),"0.0%")')
_ws_in = wb["In"]
_IN = {_ws_in.cell(r_, 1).value: r_ for r_ in range(4, _ws_in.max_row + 1) if _ws_in.cell(r_, 1).value}
I_ = lambda k: f"In!E{_IN[k]}"
I_lo = lambda k: f"In!D{_IN[k]}"
I_hi = lambda k: f"In!F{_IN[k]}"
_V, _RC, _SE, _RD = wb["Val"], wb["Recon"], wb["Sens"], wb["README"]
vw, vd, vc = _rw(_V, "目標價（DCF 與 Comparable 加權）", exact=True), _rw(_V, "DCF 目標價（情境加權）"), _rw(_V, "Comparable 目標價", exact=True)
vca, vk, vm = _rw(_V, "Comparable 目標價（相對倍數調整後）"), _rw(_V, "相對倍數調整係數"), _rw(_V, "同業前瞻 P/E 中位數")
vup, vuc, vcons, vrec = _rw(_V, "上檔空間：加權目標價"), _rw(_V, "上檔空間：Comparable"), _rw(_V, "市場共識目標價"), _rw(_V, "投資建議", exact=True)
vpx = _rw(_V, "現價（")
vfe = _rw(_V, "12 個月後的前瞻 EPS")
vd12 = _rw(_V, "DCF 情境價值推到 12 個月後")
e0 = _rw(wb["DCF"], "情境 EPS（FY2027") + 1   # v0.3：情境 EPS 表移到 DCF 頁
E27, E28, E29, E32 = e0 + 1, e0 + 2, e0 + 3, e0 + 6
W_ = I_("tp_w_dcf")
# 加權目標價相對現價的差距拆解（補充規則 B）：DCF 貢獻＝w ×（DCF − 現價），Comparable 貢獻＝(1 − w) ×（調整後 Comparable − 現價）
SH_DCF = f"{W_}*(Val!B{vd}-Val!B{vpx})/(Val!B{vw}-Val!B{vpx})"
def _block(lead, props, obs, answers):
    rr = _RD.max_row + 2
    _RD.cell(rr, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；" + VER_HTML + " 新增，上方各列保留）").font = Font(bold=True); rr += 1
    for t_ in [lead] + props + obs:
        _RD.cell(rr, 1, t_); rr += 1
    rr += 1
    _RD.cell(rr, 1, "命題回覆（HTML 用；依本模型計算回答開頭的命題）").font = Font(bold=True); rr += 1
    for t_ in answers:
        _RD.cell(rr, 1, t_); rr += 1
    rr += 1
    _RD.cell(rr, 1, "HTML 橫幅附註用：Comparable 目標價（相對倍數調整後）的上檔空間（＝Val 相對倍數調整後 Comparable 目標價 ÷ 現價 − 1；進加權目標價的是該值，橫幅中間格則放未調整的只看 Comparable 目標價）")
    _RD.cell(rr, 2, f"=Val!B{vca}/Val!B{vpx}-1").number_format = "0.0%"
    _RD["A1"] = str(_RD["A1"].value).replace("v0.2.1", "v0.3", 1) + "；" + VER_HTML + "（2026-11-05）只改展示層（README 展示層與命題回覆、HTML 新版面 v1.0），數值不變；v0.3（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），Comparable、情境權重、DCF 權重 50% 與投資建議規則不變"
    return rr

CT_DCF = f"{W_}*(Val!B{vd}-Val!B{vpx})/Val!B{vpx}"          # DCF 對加權上檔空間的貢獻（占現價）
CT_CMP = f"(1-{W_})*(Val!B{vca}-Val!B{vpx})/Val!B{vpx}"     # 調整後 Comparable 對加權上檔空間的貢獻（占現價）
T2 = lambda c: _TX(c, "0.00")
T1 = lambda c: _TX(c, "0.0")
T0 = lambda c: _TX(c, "#,##0")
VER_HTML = "v0.2.3"
r_e27, r_e28 = _rw(_RC, "FY2027 EPS（Yahoo）"), _rw(_RC, "FY2028 EPS")
s_cn20, s_cn40, s_c, s_h45, s_h55 = _rw(_SE, "出口管制：中國系統營收不折損"), _rw(_SE, "出口管制：中國系統營收 −40%"), _rw(_SE, "設備市場情境 C"), _rw(_SE, "上半年占比 45%"), _rw(_SE, "上半年占比 55%")
s_w8 = _rw(_SE, "DCF 權重 0.3／0.7")
WFC = _SG(f"{I_('wfeC_28')}/{I_('wfeC_27')}-1")
# v0.3：舊版（v0.2.3，股東現金流法 DCF）目標價對照列——常數取自 v0.2.3 重算後 xlsx（lrcx/dist/_待刪除/）Val 頁，只作對照、不進任何計算
_ro = _RD.max_row + 2
_RD.cell(_ro, 1, "v0.2.3 → v0.3 對照：舊法（股東現金流 DCF，折現率 10%）的目標價（常數，取自 v0.2.3 重算後 xlsx 的 Val 頁；只作對照）").font = Font(bold=True)
OLD = {}
for k_, (key_, lab_, v_, f_) in enumerate((("dcf", "v0.2.3 DCF 目標價（舊法：股東現金流）", 143.842880264599, "#,##0.00"),
                                          ("tp", "v0.2.3 目標價（DCF 與 Comparable 加權）", 190.787682307904, "#,##0.00"),
                                          ("up", "v0.2.3 上檔空間：加權目標價", -0.170848838296812, "0.0%"),
                                          ("rec", "v0.2.3 投資建議", "中立", "@")), 1):
    _RD.cell(_ro + k_, 1, lab_); _c = _RD.cell(_ro + k_, 2, v_); _c.font = BLUE; _c.number_format = f_; OLD[key_] = _ro + k_
lead = "命題：科林研發的系統營收跟著晶圓前段設備（WFE）的記憶體與代工邏輯支出走，中國約占營收三分之一；問題是設備支出在 2027 年後放緩、或出口管制加嚴時，FY2027 以後的盈餘撐不撐得住現價。三個問題如下。"
props = [
    "命題 1：設備支出放緩時盈餘還會成長嗎——2028 年設備支出持平或下滑時，FY2028、FY2029 每股盈餘是否仍高於 FY2027。",
    "命題 2：出口管制加嚴會讓盈餘少多少——中國系統營收被砍兩成或四成時，每股盈餘的影響有多大。",
    "命題 3：每股值多少——以 DCF 與同業倍數加權的目標價，相對現價的上檔空間是多少。",
]
obs = [
    _F("重點 1：加權目標價低於現價，投資建議", _E(f"Val!B{vrec}"), "：加權目標價約 ", T2(f"Val!B{vw}"), " 美元，比現價 ", T2(f"Val!B{vpx}"), " ", _UP(f"Val!B{vup}"),
       _E(f'IF(ABS(Val!B{vup})<=0.25,"（在正負 25% 之間為中立）",IF(Val!B{vup}<0,"（−25%～−50% 為放空）","（+25%～+50% 為買進）"))'), "。拆解：DCF（", T2(f"Val!B{vd}"), "，權重 ", _TX(W_, "0%"), "）拉低 ", _PC(f"-{CT_DCF}"), "，相對倍數調整後的 Comparable（", T2(f"Val!B{vca}"),
       "）拉高 ", _PC(CT_CMP), "，所以低於現價全部來自 DCF。"),
    _F("重點 2：FY2027 接近共識，FY2028 三情境都低於共識：FY2027 每股盈餘順利／平平／不如預期 ", T2(f"DCF!B{E27}"), "／", T2(f"DCF!C{E27}"), "／", T2(f"DCF!D{E27}"), " 美元（上半年已由實績與指引錨定，下半年起依設備市場分開），共識 ", T2(f"Recon!B{r_e27}"),
       "；FY2028 順利／平平／不如預期 ", T2(f"Recon!C{r_e28}"), "／", T2(f"Recon!E{r_e28}"), "／", T2(f"Recon!G{r_e28}"), "，比共識 ", T2(f"Recon!B{r_e28}"), " 低 ",
       _PC(f"-Recon!D{r_e28}"), "／", _PC(f"-Recon!F{r_e28}"), "／", _PC(f"-Recon!H{r_e28}"), "（同一年度比較）。市場共識目標價 ", T2(f"Val!B{vcons}"),
       " 除以共識 FY2028 每股盈餘約 ", T1(f"{I_('cons_tp')}/{I_('cons_feps')}"), " 倍（Val 頁差距拆解的口徑，只作粗略對照），高於同業目前的前瞻本益比中位數 ", T1(f"Val!B{vm}"), " 倍。"),
    _F("重點 3：最敏感的是年度切分、中國與設備市場情境（以順利情境為基準，Sens 頁）：CY2027 上半年占比 45%／55% 使 FY2027 每股盈餘 ", _SG(f"Sens!E{s_h45}"), "／", _SG(f"Sens!E{s_h55}"),
       "；中國系統營收折損由兩成加到四成使 FY2028 每股盈餘 ", _SG(f"Sens!H{s_cn40}"), "；改用不如預期情境（晶圓前段設備 2028 年 ", WFC, "，並假設中國系統營收自 CY2027 起少 ", _PC(I_("cutC")),
       "）使 FY2028 每股盈餘 ", _SG(f"Sens!H{s_c}"), "。"),
    _F("重點 4：DCF 改為標準版（無槓桿自由現金流折現）：推到 12 個月後的 DCF 情境價值順利／平平／不如預期為 ", T2(f"Val!B{vd12}"), "／", T2(f"Val!C{vd12}"), "／", T2(f"Val!D{vd12}"),
       "，DCF 目標價 ", T2(f"Val!B{vd}"), "（舊法股東現金流 ", T2(f"README!B{OLD['dcf']}"), "）。WACC ", _TX("wacc", "0.0%"), "（股權成本 ", _TX("ke", "0.0%"), "＝rf ", _TX("rf", "0.00%"),
       " ＋ β ", _TX("beta", "0.00"), " × ", _E('IF(crp>0,"（ERP "&TEXT(erp,"0%")&" ＋ CRP "&TEXT(crp,"0.00%")&"）","ERP "&TEXT(erp,"0%"))'), "；β 為自算產業 β（美國半導體設備同業中位數，Blume 調整）重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設）；",
       "平平與不如預期情境的盈餘在 FY2029 後依收斂法變化（FY2032 每股盈餘 ", T2(f"DCF!C{E32}"), "、", T2(f"DCF!D{E32}"), "；FY2030 起為收斂法、非驅動因子推導，是假設）。終值現值占平平情境企業價值 ",
       _TX(f"Val!C{_rw(_V, '其中：終值現值占 EV')}", "0%"), "、隱含終值 EV／EBITDA ", _TX(f"Val!C{_rw(_V, '隱含終值 EV／EBITDA')}", "0.0"), " 倍。以情境加權目標價為基準，WACC −1pt／＋1pt 時加權目標價 ",
       _SG(f"Sens!D{_rw(_SE, 'WACC ±1pt')}"), "／", _SG(f"Sens!F{_rw(_SE, 'WACC ±1pt')}"), "；「", _E(f"Sens!A{s_w8}"), "」時 ", _SG(f"Sens!D{s_w8}"), "／", _SG(f"Sens!F{s_w8}"), "。"),
]
answers = [
    _F("設備支出放緩時盈餘還會成長嗎？答：平平情境小幅成長、不如預期情境會下滑。FY2027 三情境每股盈餘 ", T2(f"DCF!B{E27}"), "／", T2(f"DCF!C{E27}"), "／", T2(f"DCF!D{E27}"), " 美元（FY2026 實績 ", T2(f"PL!D{_rw(wb['PL'], 'EPS（稀釋）')}"),
       "）。FY2028／FY2029：順利情境 ", T2(f"DCF!B{E28}"), "／", T2(f"DCF!B{E29}"), "，平平情境（設備支出 2028 年持平）", T2(f"DCF!C{E28}"), "／", T2(f"DCF!C{E29}"),
       "，不如預期情境（晶圓前段設備 2028 年 ", WFC, "，並假設中國系統營收少 ", _PC(I_("cutC")), "）", T2(f"DCF!D{E28}"), "／", T2(f"DCF!D{E29}"), "，低於 FY2027。"),
    _F("出口管制加嚴會讓盈餘少多少？答：以順利情境為基準（Sens 頁），中國系統營收自 CY2027 起已因出口管制法案折損兩成；若完全不折損，FY2028 每股盈餘 ", _SG(f"Sens!H{s_cn20}"),
       "、折損四成則 ", _SG(f"Sens!H{s_cn40}"), "（中國占系統營收 ", _PC(I_("cn_sh")), "，以 FY2026 中國占總營收代用）。折損比例是假設；不如預期情境假設自 CY2027 起少 ", _PC(I_("cutC")), "，順利、平平情境各少兩成；法案預計 2027 年 1 月 1 日成為法律。"),
    _F("每股值多少？答：加權目標價約 ", T2(f"Val!B{vw}"), " 美元，比現價 ", T2(f"Val!B{vpx}"), " ", _UP(f"Val!B{vup}"), "，投資建議", _E(f"Val!B{vrec}"),
       "。加權目標價＝DCF ", T2(f"Val!B{vd}"), " 與 Comparable 各占 ", _TX(W_, "0%"), "／", _TX(f"1-{W_}", "0%"), "；進加權的 Comparable 是相對倍數調整後的 ", T2(f"Val!B{vca}"),
       "（同業前瞻本益比中位數 ", T1(f"Val!B{vm}"), " 倍 × 相對倍數調整係數 ", T2(f"Val!B{vk}"), " × 12 個月後前瞻每股盈餘 ", T2(f"Val!B{vfe}"), "，上檔空間 ", _SG(f"Val!B{vca}/Val!B{vpx}-1"),
       "）。只看 Comparable 目標價（市場主流同業法，不做相對倍數調整）為 ", T2(f"Val!B{vc}"), "（上檔空間 ", _SG(f"Val!B{vuc}"), "），頁首橫幅中間格放這個值，用來對照市場主流的目標價。"),
]
# 第二輪修正（2026-11-05）：展示層重點——淨現金滾到評價日（stub）、美元口徑折現（非美國公司）、終值占比 > 80% 標示（公式判斷；Sens 以加權目標價為基準）
def _r2pt(n, usd, ccy_fmt="#,##0.00", amt_fmt="#,##0.0", unit=""):
    _Vw, _Sw = wb["Val"], wb["Sens"]
    def _f(ws, lab, start=1):
        return next(r for r in range(start, ws.max_row + 1) if str(ws.cell(r, 1).value or "").strip().startswith(lab))
    h = _f(_Vw, "0.1 DCF"); nc, st, ncr, tv = (_f(_Vw, l, h) for l in ("＋淨現金與投資", "＋Stub 期 FCFF", "淨現金滾到評價日", "其中：終值現值占 EV"))
    t = lambda c, f: f'TEXT({c},"{f}")'
    s = (f'="重點 {n}：淨現金由資產負債表日 "&bs_date&" 滾到評價日 2026-12-31：資產負債表淨現金與投資 "&{t(f"Val!C{nc}", amt_fmt)}&" ＋ stub 期 FCFF（情境 B 第一年 FCFF × "&TEXT(stub_frac,"0.000")&" 年）"&{t(f"Val!C{st}", amt_fmt)}'
         f'&" − 已宣告股利 "&{t("stub_div", amt_fmt)}&" ＝ "&{t(f"Val!C{ncr}", amt_fmt)}&"{unit}。"')
    if usd:
        u = _f(_Sw, "美元口徑折現")
        s += (f'&"美元口徑折現（Sens 案例：rf 改用美國 10 年期 "&TEXT(rf_us,"0.00%")&"、g＝MIN("&TEXT(g_cap,"0%")&", "&TEXT(rf_us,"0.00%")&")＝"&TEXT(MIN(g_cap,rf_us),"0.0%")&"，CRP、匯率與現金流不變）時，加權目標價 "'
              f'&{t(f"Sens!C{u}", ccy_fmt)}&"，相對基準加權目標價 "&TEXT(Sens!D{u},"+0.0%;-0.0%")&"；基準採當地 10 年期利率 "&TEXT(rf,"0.00%")&"＋固定匯率。"')
    s += (f'&IF(MAX(Val!B{tv}:D{tv})>0.8,"終值現值占 EV 超過 80% 的情境："&IF(Val!B{tv}>0.8,"A "&TEXT(Val!B{tv},"0%")&" ","")&IF(Val!C{tv}>0.8,"B "&TEXT(Val!C{tv},"0%")&" ","")&IF(Val!D{tv}>0.8,"C "&TEXT(Val!D{tv},"0%"),"")&"（DCF 價值大多來自終值，對 WACC 與 g 較敏感）。",'
          f'"三情境終值現值占 EV "&TEXT(Val!B{tv},"0%")&"／"&TEXT(Val!C{tv},"0%")&"／"&TEXT(Val!D{tv},"0%")&"（A／B／C），皆未超過 80%。")')
    return s
obs.append(_r2pt(len(obs) + 1, False, amt_fmt="0.00", unit="（US$B）"))
_block(lead, props, obs, answers)
_RD.cell(_RD.max_row + 2, 1, "v0.3（2026-11-05）：DCF 改為標準版（docs/plan/個股DCF標準規格.md v1.0；tools/fcff_dcf.py）。(1) Val 0.1 節改為 FCFF＋WACC 摘要（折現率、明確期現值、終值現值、EV、淨現金、每股價值、終值占比、隱含終值倍數），列數不變；(2) 新增 DCF 頁：三情境 FCFF 明細與檢查列；原 Val 0.1 節的情境 EPS 表移到 DCF 頁（Comparable 讀此表，數值不變）；"
                "(3) In 頁新增 M2 節（rf 美國 10 年期公債、Damodaran 美國半導體設備產業 β 重新加槓桿、ERP 5%、g＝MIN(3%, rf)、RONIC＝WACC、資本結構、折舊／資本支出／營運資金比例）；刪除 tp_r、tp_roe；(4) Sens 頁目標價參數段改為標準案例。新舊目標價對照見本頁「v0.2.3 → v0.3 對照」列。")
# v0.3.1（2026-11-05）：β 改自算產業 β（US 半導體設備同業中位數、Blume 調整；Andy 2026-11-05 22:55）、評價日改為 2026-12-31，其他模型不變
_RD["A1"] = str(_RD["A1"].value) + "；v0.3.1（2026-11-05）β 改自算產業 β（US 半導體設備同業中位數、Blume 調整；Andy 2026-11-05 22:55）、評價日改為 2026-12-31，其他模型不變"
_RD.cell(_RD.max_row + 2, 1, "v0.3.1（2026-11-05）：(1) β 由 Damodaran 美國產業表改為自算產業 β——US 半導體設備同業 7 家（AMAT、LRCX、KLAC、TER、FORM、COHU、KLIC）Yahoo Finance 月報酬 2021-11～2026-10 對 ^GSPC 迴歸、Hamada 去槓桿、現金修正後的中位數，Blume 調整 0.67β＋0.33，再依本公司 D/E 與稅率重新加槓桿（In 頁 beta）；Sens β 低／高改為中位數 × 0.8 再 Blume／中位數未調整。(2) 評價日由 FY2026 年底（2026-06-28）改為 2026-12-31（全模型統一），FY2027 只計評價日後 6 個月，目標時點 2027-12-31；淨現金沿用 Q1 FY2027 資產負債表（2026-09-27）。其他模型不變")
# 第二輪修正（2026-11-05；工作單 2026-11-05 23:20，Andy 23:16 定案）：共用模組 tools/fcff_dcf.py v2
_RD["A1"] = str(_RD["A1"].value) + "；v0.3.2（2026-11-05）第二輪修正：換用 tools/fcff_dcf.py v2——淨現金由 Q1 FY2027 資產負債表日 2026-09-27 滾到評價日 2026-12-31（stub 期 FCFF − 已宣告股利）、β 敏感度改 β_u ± 0.3 重新加槓桿"
_RD.cell(_RD.max_row + 2, 1, "v0.3.2（2026-11-05）：第二輪修正（工作單 2026-11-05 23:20；Andy 2026-11-05 23:16 定案），換用共用模組 tools/fcff_dcf.py v2。(1) Stub 期：資產負債表日 2026-09-27（Q1 FY2027 10-Q，最新已公布一季）≠ 評價日 2026-12-31，淨現金滾到評價日＝資產負債表淨現金＋各情境 FY2027 FCFF × stub_frac − 已宣告股利（每股 0.33 美元，2026-10-14 發放；2027-01 發放的下一次尚未宣告、買回無已宣告金額，皆不扣）；In 頁新增 bs_date、stub_frac、stub_div，Val 0.1 節多「＋Stub 期 FCFF」「淨現金滾到評價日」兩列（0.2 節以後位置不動）。(2) β：In 頁新增 beta_u（1.503）、beta_de、beta_du（0.3），beta＝beta_u 重新加槓桿；Sens β 低／高改為 β_u ∓ 0.3 各自重新加槓桿。(3) ke 說明格由模組參數提供；In 頁 M2 標題不寫版號。美國公司不加「美元口徑折現」案例（＝基準）。資本支出、折舊：PL 沒有逐年列，維持占營收比例。展示層新增重點 5（stub 淨現金、終值占比是否超過 80%，公式帶數字）。PL、Comparable、情境權重不變。")

# ---------------- 第三輪修正（2026-11-06；合併前）：展示與說明字串（fixes_round3 第 14、16、22、23、24 項）＋各公司專屬修正 ----------------
# 只改說明字串、列名與 README 舊列；數值變動只來自各公司專屬修正（見呼叫處註解）。共用模組 tools/fcff_dcf.py v2 不改，說明字串在此覆寫。
def _r3_fix(wb, ver_new, a1_note, rd_note, stub_note=None, stub_frac_note=None, stub_pt=None, rd_clear=(), rd_set=None):
    RDw, INw, Vw, SEw = wb["README"], wb["In"], wb["Val"], wb["Sens"]
    # (22) README 舊「重點觀察」列（v0.3 前的過時數字）：清空內容（不刪列，其他公式引用 README 列號），首列留一句說明
    cl = [r for r in range(1, RDw.max_row + 1) if isinstance(RDw.cell(r, 1).value, str) and RDw.cell(r, 1).value.startswith(("重點觀察 ", '="重點觀察 '))]
    cl += [r for r in rd_clear if r not in cl]
    for r in sorted(cl):
        RDw.cell(r, 1).value = None
        for c in range(2, 6):
            RDw.cell(r, c).value = None
    if cl:
        RDw.cell(min(cl), 1, f"（{ver_new} 第三輪修正：本處原為 v0.2.1 起的「重點觀察」與相關舊說明，數字為 v0.3 標準版 DCF 之前的舊法、已過時，刪除；現行重點見本頁「展示層」重點各列，數字皆為公式）")
    for r, t in (rd_set or {}).items():
        RDw.cell(r, 1).value = t
    # (23) 情境名稱統一：情境 A（順利）／B（平平）／C（不如預期）（Andy 10-25 命名）；只改文字格，不改公式格
    MAP = (("情境 A（樂觀）", "情境 A（順利）"), ("情境 B（基準）", "情境 B（平平）"), ("情境 C（保守）", "情境 C（不如預期）"), ("情境 C（下檔）", "情境 C（不如預期）"),
           ("情境 A 隱含價（樂觀）", "情境 A 隱含價（順利）"), ("情境 B 隱含價（基準）", "情境 B 隱含價（平平）"), ("情境 C 隱含價（下檔）", "情境 C 隱含價（不如預期）"))
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and not v.startswith("="):
                    w = v
                    for a, b in MAP:
                        w = w.replace(a, b)
                    if w != v:
                        c.value = w
    # (24) 上檔空間級距列名：六級僅供分組，投資建議另依五級規則
    for r in range(1, Vw.max_row + 1):
        if Vw.cell(r, 1).value == "上檔空間級距":
            Vw.cell(r, 1).value = "上檔空間級距（六級，供分組）"
            e = str(Vw.cell(r, 5).value or "")
            Vw.cell(r, 5).value = (e + "；" if e else "") + "六級只供分組比較；投資建議依下一列的五級固定規則"
    # (16) Sens「g ±1pt」：g 受 rf 上限時列名改「g −1pt／上限 rf」（公式判斷）
    for r in range(1, SEw.max_row + 1):
        if SEw.cell(r, 1).value == "永續成長率 g ±1pt":
            SEw.cell(r, 1).value = '=IF(g_tv_hi<g_tv+0.01-0.000001,"永續成長率 g −1pt／上限 rf","永續成長率 g ±1pt")'
    # (14) stub 說明字串依實際口徑（模組預設字樣為「第一年 FCFF × stub_frac」）
    if stub_note:
        h = next(r for r in range(1, Vw.max_row + 1) if str(Vw.cell(r, 1).value or "").startswith("0.1 DCF"))
        r = next(r for r in range(h, Vw.max_row + 1) if str(Vw.cell(r, 1).value or "").startswith("＋Stub 期 FCFF"))
        Vw.cell(r, 5).value = '="資產負債表日 "&bs_date&"；stub_frac "&TEXT(stub_frac,"0.000")&" 年（' + stub_note + '）"'
    if stub_frac_note:
        r = next(r for r in range(1, INw.max_row + 1) if INw.cell(r, 1).value == "stub_frac")
        INw.cell(r, 9).value = stub_frac_note
    if stub_pt:
        old = '（情境 B 第一年 FCFF × "&TEXT(stub_frac,"0.000")&" 年）'
        hit = 0
        for r in range(1, RDw.max_row + 1):
            v = RDw.cell(r, 1).value
            if isinstance(v, str) and old in v:
                RDw.cell(r, 1).value = v.replace(old, stub_pt); hit += 1
        assert hit == 1, hit
    # 版本
    RDw["A1"] = RDw["A1"].value + "；" + a1_note
    RDw.cell(RDw.max_row + 2, 1, rd_note)# 第三輪修正（2026-11-06）：現價統一更新（fixes_round3 第 35 項；主控決定）——本公司現價與 Comparable 同業前瞻 P/E 一律用 2026-11-04 收盤（Yahoo Finance 日線收盤 2026-11-04）。
#   同業前瞻 P/E 換算到 2026-11-04：原 P/E × 11-04 收盤 ÷ 原報價日收盤（前瞻 EPS 共識視為不變；原報價日收盤取自 stockanalysis 歷史股價／statistics 頁）。
R3_PX_NEW = {"ASML.AS": 1337.6, "ASML": 1496.3, "AMAT": 369.4, "LRCX": 221.43, "KLAC": 149.79, "8035.T": 9663, "ASM.AS": 683.6, "6857.T": 34570, "TER": 250.99,
             "6146.T": 47370, "7729.T": 14920, "6920.T": 39130, "6525.T": 6400, "COHU": 43.98, "FORM": 85.24}
R3_PX_OLD = {   # 原報價日 → 收盤（同業 P/E 的價格日期）
    ("AMAT", "2026-10-23"): 377.24, ("LRCX", "2026-10-23"): 230.1, ("KLAC", "2026-10-23"): 145.61, ("ASML", "2026-10-23"): 1571.80,
    ("8035.T", "2026-10-21"): 10160, ("ASM.AS", "2026-10-23"): 699.80, ("6920.T", "2026-10-23"): 38040, ("TER", "2026-10-23"): 308.85,
    ("6857.T", "2026-10-21"): 34440, ("6146.T", "2026-10-23"): 49290, ("6525.T", "2026-10-02"): 10050, ("7729.T", "2026-09-29"): 18405,
    ("COHU", "2026-10-23"): 47.96, ("FORM", "2026-10-23"): 98.51}
def _r3_px(wb, tk, px_label, px_src):
    INw, Vw = wb["In"], wb["Val"]
    r = next(r for r in range(1, INw.max_row + 1) if INw.cell(r, 1).value == "px")
    old_px = INw.cell(r, 5).value
    INw.cell(r, 2).value = re.sub(r"\d{4}-\d{2}-\d{2} 收盤", "2026-11-04 收盤", str(INw.cell(r, 2).value)).replace("stockanalysis ", "")
    INw.cell(r, 5).value = R3_PX_NEW[tk]
    INw.cell(r, 8).value = f"Yahoo Finance 日線收盤 2026-11-04：{R3_PX_NEW[tk]:,}（{tk}）"
    INw.cell(r, 9).value = f"第三輪修正（2026-11-06）：現價統一為 2026-11-04 收盤（原 {old_px:,}，{px_src}）"
    for rr in range(1, Vw.max_row + 1):
        a = Vw.cell(rr, 1).value
        if isinstance(a, str) and a.startswith("現價（") and not str(Vw.cell(rr, 2).value or "").startswith("現價"):
            _old_lab = a
            Vw.cell(rr, 1).value = px_label
    for rr in range(1, Vw.max_row + 1):   # 其他說明格引用的現價列名
        for cc in range(2, 8):
            e = Vw.cell(rr, cc).value
            if isinstance(e, str) and not e.startswith("=") and _old_lab in e:
                Vw.cell(rr, cc).value = e.replace(_old_lab, px_label)
    for rr in range(1, Vw.max_row + 1):   # 說明欄的現價日期
        for cc in range(2, 8):
            e = Vw.cell(rr, cc).value
            if isinstance(e, str) and not e.startswith("=") and ("px" in e or "現價" in e) and re.search(r"\d{4}-\d{2}-\d{2} 收盤", e):
                Vw.cell(rr, cc).value = re.sub(r"(stockanalysis )?\d{4}-\d{2}-\d{2} 收盤", "2026-11-04 收盤", e)
    h = next(r for r in range(1, Vw.max_row + 1) if str(Vw.cell(r, 1).value or "").startswith("0.2 Comparable"))
    out = []
    for rr in range(h + 1, h + 15):
        t, pe, d = Vw.cell(rr, 2).value, Vw.cell(rr, 3).value, Vw.cell(rr, 4).value
        if isinstance(t, str) and isinstance(pe, (int, float)) and isinstance(d, str) and re.match(r"\d{4}-\d{2}-\d{2}$", d):
            p0 = R3_PX_OLD[(t, d)]; p1 = R3_PX_NEW[t]
            Vw.cell(rr, 3).value = round(pe * p1 / p0, 2)
            Vw.cell(rr, 4).value = "2026-11-04"
            Vw.cell(rr, 5).value = (str(Vw.cell(rr, 5).value or "") + f"；第三輪修正：換算到 2026-11-04＝原 {pe}（{d}）× 11-04 收盤 {p1:,} ÷ {d} 收盤 {p0:,}"
                                    f"（前瞻 EPS 視為不變；Yahoo Finance 日線收盤 2026-11-04；原日期收盤 stockanalysis）")
            out.append((t, pe, Vw.cell(rr, 3).value))
    assert out
    return out
import re
R3_PE = _r3_px(wb, "LRCX", "現價（2026-11-04 收盤）", "2026-10-23 收盤，stockanalysis")

_r3_fix(wb, "v0.3.3",
        "v0.3.3（2026-11-06）第三輪修正：stub 期 FCFF 改用 FY2027 第二季指引（不再用 FY2027 全年 × stub_frac）、README 舊重點觀察列刪除、情境名稱統一、列名與 HTML 展示調整、現價統一為 2026-11-04 收盤",
        "v0.3.3（2026-11-06）：第三輪修正（合併前）。(1) Stub 期 FCFF：資產負債表日 2026-09-27 → 評價日 2026-12-31 正好是 FY2027 第二季，改用 Q 頁第二季公司指引（營收 8.6、營業利益率 40.5%）：營業利益 ×（1 − tax）＋營收 ×（fc_da − fc_cx）"
        "− fc_wc × FY2027 營收增量 ÷ 4（優先用模型季度數；原為 FY2027 全年 FCFF × stub_frac）。DCF 頁路徑 stub_fcff；Sens 中視為常數。"
        "(2) README 舊「重點觀察」三列（v0.3 前舊法數字）刪除。(3) 情境名稱統一為 情境 A（順利）／B（平平）／C（不如預期）（In 情境驅動對照表頭、Val 舊法隱含價列）。"
        "(4) Val「上檔空間級距」列名改「上檔空間級距（六級，供分組）」，註明投資建議依五級規則。(5) Sens「永續成長率 g ±1pt」在 g＋1pt 受 rf 上限時列名改「g −1pt／上限 rf」（公式判斷）。"
        "(6) 現價與 Comparable 同業前瞻 P/E 統一為 2026-11-04 收盤（同業 P/E＝原 P/E × 11-04 收盤 ÷ 原報價日收盤）。"
        "(7) HTML：DCF 彙總主表直接顯示「＋Stub 期 FCFF」「淨現金滾到評價日」；折現率主表直接顯示股權成本、稅後債務成本、WACC、永續成長率、RONIC，rf／β／ERP／CRP 與權益占資本摺疊；橫幅標示幣別（美元）。模組 tools/fcff_dcf.py v2 不變。",
        stub_note="FY2027 第二季指引 FCFF",
        stub_frac_note="第三輪修正：stub 期＝FY2027 第二季，stub FCFF＝Q 頁第二季指引 FCFF（不用 FY2027 全年 × 本值）；本值只作期間長度說明",
        stub_pt='（FY2027 第二季指引 FCFF）')
FD.yellow(IN)   # v0.3：M2 節判斷參數黃底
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
R4_PE = _px1105(wb, "LRCX", "v0.3.4")

# ---------------- v0.3.5（2026-11-15）：三層協調 C4 兩讀數（Coord 頁；快照 lrcx/coord_alt.json）、個股 HTML 版面 v1.3、C0（公司實績） ----------------
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD  # noqa: E402
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR:
    COORD.stamp(wb, "v0.3.4", "v0.3.5", "2026-11-15")
    if not os.environ.get("LRCX_OVERRIDE") and not os.environ.get("LRCX_SNAP"):
        # v0.3.5：個股 HTML 版面規格 v1.3、三層協調 C0（含公司實績）與兩讀數（lrcx/v035_post.py；只新增頁與列，既有數值格不變）
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import v035_post  # noqa: E402
        print(v035_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), SIL, _CR, PB, EQ_F))
# ---------------- v0.3.6（2026-11-16）：工作單 px1113——現價與同業報價改 2026-11-13 收盤（lrcx/px1113_post.py；公式與模型假設不變）----------------
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import px1113_post  # noqa: E402
print(px1113_post.apply(wb))
# ---------------- v0.3.7（2026-11-21）：工作單 px1120——現價與同業報價改 2026-11-20 收盤（lrcx/px1120_post.py；接在 px1113 之後；公式與模型假設不變）----------------
import px1120_post  # noqa: E402
print(px1120_post.apply(wb))
# v0.3.8（2026-12-06，Gemini G-A01 第 15 批）：版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev='v0.3.7', ver='v0.3.8', built="2026-12-06", note='更正（Gemini G-A01 第 15 批 A01-lrcx-01、02）——(1) 租賃負債改只計營業租賃 387.002 百萬美元（10-K FY2026）；融資租賃已含在債務兩行，原 399.5 重複計入約 12.5；(2) 12 個月內股利改 10-K FY2026 已付 1,270.635 百萬美元 ÷ 評價用股數（每股 1.01，同一口徑）。以 12 月 4 日收盤 196.50 計加權目標價 145.60 → 145.61，放空不變', short='租賃不重複計融資租賃、股利改 10-K 原值（Gemini G-A01 第 15 批）'))
import os as _o2, sys as _s2; _s2.path.insert(0, _o2.path.join(_o2.path.dirname(_o2.path.dirname(_o2.path.abspath(__file__))), "tools")); import text_fix as _tfx; print(_tfx.apply(wb, _o2.path.dirname(_o2.path.abspath(__file__))))  # 說明文字共用修正（Gemini G-A01R2 第 12–17 批）
# ---------------- v0.4（2026-12-25）：設備市場 v0.2、前瞻期間、同業未來 12 個月 EPS（lrcx/v040_post.py） ----------------
import v040_post  # noqa: E402
print(v040_post.apply(wb))
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "lrcx")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("LRCX_ROWS"):
    print("IN", {k: INROW[k] for k in ("h1s", "drift", "cn_sh", "cutC", "g_cs27", "gm_b", "tax", "bb", "px", "pk_A", "dramA_26", "tp_wA")})
    print("PB", PB["A"], "SUMR", SUMR, "VAL", VAL, "FR", FR, "SENS_LAST", SENS_LAST, "RECON_LAST", RECON_LAST)
