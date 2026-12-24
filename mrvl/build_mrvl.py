# Marvell（MRVL）收支與估值模型 v0.2.2（AI 半導體 Project：運算層，客製 ASIC＋光互連 DSP＋交換器；樣板 avgo/）
# 用法：python3 mrvl/build_mrvl.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度 FY(t)＝t−1 年 2 月～t 年 1 月底（FY2027：2026-02-01～2027-01-30），11/12 落在日曆年 t−1，
# 所以 FY(t) 直接取 CY(t−1)（與 NVIDIA 相同，平移一年；不跨年加權）。金額：十億美元（US$B）；EPS：美元；口徑：公司 non-GAAP（排除股票薪酬、攤銷、重組、併購費用）。
import sys, os, glob
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # 本資料夾的 tp_v2.py
import cycle_position as CP
import tp_v2 as TP
import fcff_dcf as FD   # v0.3：標準版 DCF（無槓桿自由現金流＋WACC）共用模組（tools/fcff_dcf.py，原樣取自 NVIDIA v0.3）
import valuation_rule as VR

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
KEY = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook()
def hdr(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
SC = ("A", "B", "C")
XP = ("trn", "oth", "tpu")                            # Marvell 的 XPU 來自這三個市場層平台
PNAME = {"trn": "AWS Trainium", "oth": "其他 ASIC（MTIA、Maia、Ascend 等）", "tpu": "Google TPU"}

# ---------------- 讀入其他模型的成品（唯讀；不修改它們） ----------------
def only(pattern):
    fs = glob.glob(os.path.join(ROOT, pattern))
    assert len(fs) == 1, (pattern, fs)
    return fs[0]
TSMC_F = only("tsmc/dist/*.xlsx"); NET_F = only("markets/network/dist/*.xlsx"); AVGO_F = only("avgo/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)

ws_ = openpyxl.load_workbook(TSMC_F, data_only=True)["In"]
TS = {}
for r in ws_.iter_rows(min_row=4):
    k = r[0].value
    if k and (k.startswith("um2") or k.startswith("g29_") or k.startswith("u_") or k.startswith("g_")):
        TS[k] = (r[4].value, f"{rel(TSMC_F)}｜In!E{r[0].row}")
for k in XP:
    for y in (26, 27, 28): assert f"u_{k}_{y}" in TS, k
    assert f"g29_{k}" in TS

wav = openpyxl.load_workbook(AVGO_F, data_only=True)["In"]
AV = {}
for r in wav.iter_rows(min_row=4):
    k = r[0].value
    if k and (k.startswith(("core_", "sh_", "gb_", "hbm_")) or k in ("f_hbm", "m_hbm", "pa_trn")):
        AV[k] = ((r[3].value, r[4].value, r[5].value), f"{rel(AVGO_F)}｜In!E{r[0].row}")
for k in ("core_tpu", "core_oth", "f_hbm", "m_hbm", "pa_trn", "gb_tpu_26", "gb_oth_26", "sh_tpu_28", "sh_oth_28", "hbm_A_26", "hbm_C_29"):
    assert k in AV, k

wsn = openpyxl.load_workbook(NET_F, data_only=True)
NET = {}
for r in wsn["Mkt"].iter_rows(min_row=4):
    lab = r[0].value
    if lab in ("  其中可插拔", "  其中 CPO", "scale-out 光模組"):
        NET[lab] = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
for r in wsn["In"].iter_rows(min_row=4):
    if r[0].value == "rep_opt26":
        NET["rep_opt26"] = (r[4].value, f"{rel(NET_F)}｜In!E{r[0].row}")
assert "  其中可插拔" in NET and "rep_opt26" in NET
# 網通 CPO 三情境（markets/network v0.2.3；Andy 2026-10-25 13:13：技術替代屬行業情境，A＝替代快、C＝慢，公司讀同字母）
NETS = {}
for r in openpyxl.load_workbook(NET_F, data_only=True)["Mkt"].iter_rows(min_row=4):
    for s_ in ("A", "B", "C"):
        for k_, l_ in (("mpl", f"  其中可插拔（情境 {s_}）"), ("mcp", f"  其中 CPO（情境 {s_}）")):
            if r[0].value == l_:
                NETS[(k_, s_)] = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
assert len(NETS) == 6 and all(v is not None for k in NETS for v in NETS[k][0]), NETS.keys()
NET["  其中可插拔"] = NETS[("mpl", "A")]   # 情境 A 列（數值＝主表「其中可插拔」）
GBT = {"trn": (110, 144, 200)}   # markets/memory UNITS（與台積電模型同一份；Trainium 每顆 HBM）
sys.path.insert(0, os.path.join(ROOT, "markets", "memory"))
import market as MEM
sys.path.insert(0, os.path.join(ROOT, "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）
for k, nm, u_, gb, tag, src in MEM.UNITS:
    if k in XP:
        GBT[k] = gb
        for i, y in enumerate((26, 27, 28)):
            assert abs(TS[f"u_{k}_{y}"][0] - u_[i]) < 1e-9, (k, y)

PEAK, PEAK_SRC = CP.peak_years(ROOT)

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億美元（US$B）；每顆價格：千美元（US$K）；每模組金額：美元；顆數與模組數：百萬。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。公司原文＝Marvell 8-K 新聞稿（SEC EDGAR、investor.marvell.com）；公司對 FY2027、FY2028 的展望與投資人日目標為 Interested-party，FY2027 全年展望只用來推第四季（錨點），FY2028 起只放 Recon 對帳，不作校準"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
EDG = "https://www.sec.gov/Archives/edgar/data/1835632/"
Q4PR = EDG + "000183563226000006/q426_8kx1312026ex-991.htm"
Q1PR = "https://investor.marvell.com/sec-filings/all-sec-filings/content/0001835632-26-000014/q127_8kx522026ex-991.htm"
Q2PR = "https://investor.marvell.com/news-events/press-releases/detail/1031/marvell-technology-inc-reports-second-quarter-of-fiscal-year-2027-financial-results"
Q3PR26 = "https://investor.marvell.com/news-events/press-releases/detail/999/marvell-technology-inc-reports-third-quarter-of-fiscal-year-2026-financial-results"
CALL2 = "Q2 FY27 法說（2026-08-27）轉述：singjupost 逐字稿、Zacks 摘要（二手）"
CALL4 = "Q4 FY26 法說（2026-03-05）轉述：roic.ai 逐字稿（二手）"
IDAY = "投資人日（2026-10-06）轉述：Futurum、Benzinga、Stocktwits（二手）"
Q3PR = EDG + "000110465926133339/tm2630963d1_ex99-1.htm"
CALL3 = "Q3 FY27 法說（2026-12-01）轉述：singjupost 逐字稿、Futurum 摘要（二手）"

sec("A. 加速器顆數（markets/memory；與台積電、HBM、網通、NVIDIA、Broadcom 模型同一份；情境係數讀台積電模型成品，不另訂）")
for k in XP:
    for i, y in enumerate((26, 27, 28)):
        inp(f"u_{k}_{y}", f"{PNAME[k]} 顆數 CY20{y}", "百萬顆", None, TS[f"u_{k}_{y}"][0], None, "Interested-party" if k == "tpu" else ("Assumed" if k == "trn" else "Derived／Assumed"),
            TS[f"u_{k}_{y}"][1], "markets/memory/market.py UNITS（值相同，建置時檢查）" if i == 0 else "同上")
    inp(f"g29_{k}", f"{PNAME[k]} CY2029 顆數成長", "%", None, TS[f"g29_{k}"][0], None, "Assumed", TS[f"g29_{k}"][1], "markets/memory 無 2029；沿用台積電模型")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：CY2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", TS[f"um28_{s}"][1], SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：CY2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", TS[f"um29_{s}"][1], SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))
for k in XP:
    for i, y in enumerate((26, 27, 28)):
        inp(f"gb_{k}_{y}", f"{PNAME[k]} 每顆 HBM CY20{y}", "GB", None, GBT[k][i], None, "Derived／Assumed", "markets/memory/market.py UNITS", "CY2029 沿用 CY2028" if i == 0 else "同上")

sec("B. ASIC 每顆規格（權威在 Broadcom 模型 Units／In 頁，唯讀；本模型只加 Marvell 份額）與 Marvell 份額")
for k, lab in (("core_tpu", "TPU 每顆核心售價（不含 HBM）"), ("core_oth", "其他 ASIC 每顆核心售價（不含 HBM）")):
    lo, b_, hi = AV[k][0]
    inp(k, lab, "US$K", lo, b_, hi, "Assumed", AV[k][1], "Broadcom 模型的 ASIC 每顆規格（本專案權威，規則第 13 條）；本模型不另訂")
lo, b_, hi = AV["f_hbm"][0]   # v0.5：Broadcom 的 0.6 只放高值
inp("f_hbm", "HBM 由 Marvell 代購並計入營收的比例", "x", 0.0, 0.0 * b_, b_, "Assumed",
    "由 Marvell 自己的說法反推：Q3 FY27 法說稱 FY2028 客製營收倍增以上、毛利率仍 59–60%（二手）。代購 60% 會使 FY2028 客製為 FY2027 的 2.6 倍、毛利率 55.9%；不代購為 2.1 倍、58% 左右，較接近公司說法。同業：世芯的 Trainium 不含 HBM",
    "v0.4.1 以前借用 Broadcom 模型的 60%（" + AV["f_hbm"][1] + "），改放高值；Marvell 是否代購 HBM 公司未揭露：未找到")
lo, b_, hi = AV["m_hbm"][0]
inp("m_hbm", "代購 HBM 的毛利率", "x", lo, b_, hi, "Assumed", AV["m_hbm"][1], "沿用 Broadcom 模型")
inp("pa_trn", "AWS Trainium 每顆（含 HBM，模組層級）", "US$K", None, AV["pa_trn"][0][1], None, "Derived", AV["pa_trn"][1], "Broadcom 模型讀自 NVIDIA 模型 In 頁")
inp("core_trn", "Trainium 每顆核心售價（不含 HBM）＝ 每顆 − CY2026 HBM 金額", "US$K", 4.5, "=pa_trn-gb_trn_26*hbm_A_26/1000", 8.0, "Derived", "pa_trn − 110 GB × CY2026 HBM 單價", "低／高 Assumed；Broadcom 模型無 Trainium 規格")
for k in ("tpu", "oth"):
    for y in (26, 27, 28):
        inp(f"av_{k}_{y}", f"Broadcom 占 {PNAME[k]} 顆數 CY20{y}（對照；份額加總檢查用）", "%", None, AV[f"sh_{k}_{y}"][0][1], None, "Assumed", AV[f"sh_{k}_{y}"][1], "Broadcom 模型；Marvell＋Broadcom 不得超過 100%（建置時檢查）")
# msh_* 份額：Siliconomics In 頁 M7（v0.3 起單一來源；數值與文字由本檔原寫死值逐字搬入）
for k in XP:
    for y in (26, 27, 28):
        _r = SIL.V[f"msh_{k}_{y}"]; lo, b_, hi = _r["lo"], _r["base"], _r["hi"]
        inp(*SIL.row9(f"msh_{k}_{y}"))
        if k != "trn":
            assert AV[f"sh_{k}_{y}"][0][1] + hi <= 1.0 + 1e-9, (k, y)    # Broadcom＋Marvell（高）≤ 100%
inp("pfc", "CY2027 起 XPU 核心售價係數（Sens 用；基準 1）", "x", 0.8, 1.0, 1.2, "Assumed", "無：新世代核心單價變化未揭露", "Sens 用 ±20%")
inp("uk", "Marvell XPU 顆數係數（Sens 用；CY2027 起）", "x", 0.8, 1.0, 1.2, "Assumed", "無", "±20%")

sec("C. 記憶體價格路徑（讀 Broadcom 模型成品，其來源為 skhynix 成品；唯讀；情境別）")
for s in SC:
    for y in (26, 27, 28, 29):
        inp(f"hbm_{s}_{y}", f"HBM 混合單價 CY20{y}（{s}）", "US$/GB", None, AV[f"hbm_{s}_{y}"][0][1], None, "Derived", AV[f"hbm_{s}_{y}"][1], "markets/memory：2026 BofA $14.6/GB；2027 +100%" if (s == "A" and y == 26) else "同上")

sec("D. 光互連：AI 後端可插拔光模組（讀 markets/network 成品；情境 A（原始顆數），B／C 依顆數係數縮放）× 每模組晶片組金額 × Marvell 份額")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"plug_{y}", f"AI 後端可插拔光模組市場 CY20{y}", "US$B", None, NET["  其中可插拔"][0][j], None, "Derived", NET["  其中可插拔"][1], "markets/network：scale-out 光模組扣 CPO；2026 較 LightCounting 26（含 scale-up）高約 16%" if y == 26 else "同上")
inp("rep_opt26", "AI 叢集光學市場 2026（LightCounting；對照）", "US$B", None, NET["rep_opt26"][0], None, "Interested-party", NET["rep_opt26"][1], "—")
for y, (lo, b_, hi) in zip((26, 27, 28, 29), ((550, 650, 750), (650, 800, 950), (700, 850, 1000), (700, 850, 1000))):
    inp(f"asp_{y}", f"光模組平均單價 CY20{y}", "US$", lo, b_, hi, "Assumed", "無：800G 約 $500–600、1.6T 約 $1,000 的組合（市場轉述，二手）；1.6T 占比上升" if y == 26 else "同上", "市場別單價：未找到")
for y, (lo, b_, hi) in zip((26, 27, 28, 29), ((0.0, 0.03, 0.08), (0.02, 0.06, 0.15), (0.04, 0.10, 0.25), (0.06, 0.15, 0.30))):
    inp(f"lpo_{y}", f"不用 DSP 的線性直驅（LPO／LRO）占模組數 CY20{y}", "%", lo, b_, hi, "Assumed", "LightCounting 2026-04：線性直驅 2027–2031 年壓抑 DSP 銷售（未量化，Interested-party）" if y == 26 else "同上", "第二來源：未找到")
for y, (lo, b_, hi) in zip((26, 27, 28, 29), ((100, 125, 160), (123, 154, 197), (131, 163, 209), (131, 163, 209))):
    inp(f"dsp_{y}", f"每模組光晶片組金額（PAM4 DSP＋TIA／驅動器）CY20{y}", "US$", lo, b_, hi, "Assumed", "LightCounting：2025 年 800G PAM4 晶片組出貨近三倍、2026 年 1.6T 晶片組 >$2B（Interested-party）" if y == 26 else "同上", "約為模組單價 15–20%（Assumed）；第二來源：未找到" if y == 26 else "占模組單價比重維持 2026 年基準 19.2%（125 ÷ 650；低 15.4%、高 24.6%）。v0.4.1 以前 135／135／130：模組單價漲 23% 而晶片組只漲 8%，等於假設速率升級時 DSP 占比下降，沒有依據")
for y, (lo, b_, hi) in zip((26, 27, 28, 29), ((0.50, 0.65, 0.75), (0.45, 0.63, 0.72), (0.40, 0.60, 0.70), (0.35, 0.58, 0.70))):
    inp(f"msh_dsp_{y}", f"Marvell 占光晶片組金額 CY20{y}", "%", lo, b_, hi, "Assumed", "PAM4 DSP 主要供應商：Marvell、Broadcom、Credo、MaxLinear；Marvell 份額未揭露" if y == 26 else "同上", "第二來源：未找到（LightCounting 份額為付費資料）")
inp("coh27", "相干 DSP／DCI 與前端光學（非 AI 後端）FY2027", "US$B", 0.6, 0.9, 1.2, "Assumed", "公司：1.6T ZR／ZR+ 相干 DCI 模組（Q2 FY27 法說，二手）；LightCounting：2025 年相干 DSP +16%", "金額未揭露：未找到")
inp("g_coh", "相干 DSP／DCI 年增（FY2028 起）", "%", 0.05, 0.15, 0.25, "Assumed", "無", "—")
inp("of", "Marvell 光互連係數（Sens 用；FY2028 起）", "x", 0.8, 1.0, 1.2, "Assumed", "無", "±20%")

sec("E. 資料中心其他產品線（公司說法；Interested-party）")
inp("cus26", "客製（XPU＋XPU attach）營收 FY2026", "US$B", None, 1.5, None, "Interested-party", CALL4 + "：「從零成長到 FY2026 的 $1.5B」；年增一倍", "第二來源：未找到")
inp("g_cus27", "客製營收年增 FY2027", "%", 0.20, 0.25, 0.35, "Interested-party", "Q4 FY26、Q1 FY27 法說：「超過 20%，偏高」；Q2 FY27：下半年顯著加速（二手）", "共識無拆分：未找到")
inp("att26", "XPU attach（客製 NIC、CXL 等）FY2026", "US$B", 0.15, 0.20, 0.30, "Interested-party", CALL4 + "：「去年約數億美元，今年倍增」", "—")
inp("att27", "XPU attach FY2027（倍增）", "US$B", 0.3, 0.4, 0.5, "Interested-party", "同上", "—")
inp("att28", "XPU attach FY2028", "US$B", 0.6, 1.0, 1.4, "Interested-party", CALL4 + "：「明年大概是十億美元級的業務」；FY2028 超過 10 個 attach 案放量", "—")
inp("g_att", "XPU attach 年增（FY2029 起）", "%", 0.3, 0.5, 0.8, "Assumed", "投資人日：FY2031 客製約 $30B，XPU 與 attach 大致各半（二手）", "—")
inp("sw26", "資料中心交換器（Teralynx）FY2026", "US$B", None, 0.30, None, "Interested-party", CALL4 + "：超過 $300M", "Futurum（Q1 FY27）：FY2026 約 $300M 隱含")
inp("sw27", "資料中心交換器 FY2027", "US$B", 0.6, 0.65, 0.75, "Interested-party", CALL4 + "：超過 $600M；Q2 FY27：今年倍增以上", "Zacks（二手）同")
inp("g_sw28", "交換器年增 FY2028（scale-out 再倍增以上＋scale-up 交換器逾 $1B）", "%", 1.0, 2.5, 3.0, "Interested-party", CALL3 + "：FY2028 scale-out 交換器「再倍增以上」、scale-up 交換器營收「顯著超過 $1B」；FY2027 scale-out 交換器倍增以上", "基準＝(0.65 × 2＋1.0) ÷ 0.65 − 1 ≈ 2.5；低＝只有 scale-out 倍增（scale-up 延後）")
inp("g_sw", "交換器年增 FY2029 起", "%", 0.2, 0.4, 0.6, "Assumed", "UALink、scale-up 交換器開發中", "—")
inp("aec26", "AEC 與 retimer FY2026", "US$B", 0.15, 0.20, 0.25, "Interested-party", CALL4 + "：「大概 $200M 範圍」", "—")
inp("aec27", "AEC 與 retimer FY2027（倍增以上）", "US$B", 0.4, 0.45, 0.55, "Interested-party", "同上：「FY2027 倍增以上」", "—")
inp("g_aec", "AEC 與 retimer 年增 FY2028 起", "%", 0.2, 0.5, 0.8, "Assumed", "無", "—")
inp("sto26", "儲存控制器與其他資料中心 FY2026", "US$B", 0.5, 0.65, 0.8, "Assumed", "無：公司不揭露；Dolphin Research：資料中心含客製、光互連、SSD 控制器（二手）", "第二來源：未找到")
inp("g_sto", "儲存與其他年增", "%", -0.05, 0.05, 0.15, "Assumed", "無", "—")

sec("F. FY2027 錨點（Q1、Q2、Q3 實績＋Q4 指引中點）")
inp("q3_rev", "Q3 FY27 營收實績（～2026-10-31）", "US$B", None, 3.1552, None, "Verified", Q3PR + "：Net revenue 3,155.2 百萬美元（8-K 2026-12-01 EX-99.1）", "指引 $3,150M ± 5%（Q2 FY27 新聞稿）")
inp("q3_cog", "Q3 FY27 通訊與其他年增（實績）", "%", None, "=0.5048/0.5566-1", None, "Verified", Q3PR + "：通訊與其他 504.8 vs 去年同期 556.6 百萬美元（年減 9%）", "指引說法為季減與年減「十幾個百分點低至中段」（Q2 FY27 法說）")
inp("q3_gm", "Q3 FY27 non-GAAP 毛利率（實績）", "%", None, "=1.843/3.1552", None, "Verified", Q3PR + "：non-GAAP 毛利 1,843.0 百萬美元（58.4%）", "指引 57.5%–58.5%")
inp("q3_opx", "Q3 FY27 non-GAAP 營業費用（實績）", "US$B", None, 0.6597, None, "Verified", Q3PR + "：659.7 百萬美元", "指引約 $655M")
inp("q3_oth", "Q3 FY27 non-GAAP 利息與其他淨損（實績）", "US$B", None, 0.0322, None, "Verified", Q3PR + "：32.2 百萬美元", "Q1 0.040、Q2 0.030（公司）")
inp("q3_tx", "Q3 FY27 non-GAAP 稅率（實績）", "%", None, 0.11, None, "Verified", Q3PR + "：附註 (d) non-GAAP 稅率 11.0%", "Q1、Q2 11.0%（公司）")
inp("q3_sh", "Q3 FY27 non-GAAP 稀釋股數（實績）", "十億股", None, 0.9223, None, "Verified", Q3PR + "：922.3 百萬股", "指引 921M")
inp("co_rev27", "公司 FY2027 全年營收（前三季實績＋Q4 指引中點 $3,900M）", "US$B", "=2.4178+2.7393+3.1552+3.9*0.95", "=2.4178+2.7393+3.1552+3.9", "=2.4178+2.7393+3.1552+3.9*1.05", "Interested-party", Q3PR + "：Q4 FY27 營收指引 $3.900B ± 5%", CALL3 + "：Q4 季增約 24%、年增逾 75%")
inp("co_dcg27", "公司 FY2027 資料中心營收年增展望", "%", 0.64, 0.647, 0.655, "Interested-party", CALL3 + "：全年「接近 65%」（原約 60%）；Q4 資料中心季增近 30%、年增逾 100%，通訊與其他季持平", "推導：Q4 資料中心 ≈ 3.900 − 0.505 ＝ 3.395 → 全年 10.05 ＝ FY2026 6.10 × 1.647")
inp("q4_gm", "Q4 FY27 non-GAAP 毛利率指引中點", "%", 0.59, 0.595, 0.60, "Interested-party", Q3PR + "：59.0%–60.0%", "GAAP 55.3%–56.3%")
inp("co_opx27", "公司 FY2027 non-GAAP 營業費用（前三季實績＋Q4 指引約 $760M）", "US$B", None, "=0.5769+0.6108+0.6597+0.76", None, "Interested-party", Q3PR + "：Q4 non-GAAP 營業費用約 $760M", "前三季 576.9＋610.8＋659.7（公司）")
inp("q4_oth", "Q4 FY27 non-GAAP 利息與其他淨損", "US$B", 0.030, 0.037, 0.045, "Interested-party", CALL3 + "：約 $37M", "Q3 0.032（公司）")
inp("q4_tx", "Q4 FY27 non-GAAP 稅率", "%", None, 0.11, None, "Interested-party", Q3PR + "：FY2027 適用 non-GAAP 稅率 11.0%", "—")
inp("q4_sh", "Q4 FY27 稀釋股數指引", "十億股", None, 0.922, None, "Interested-party", Q3PR + "：922M（基本 901M）", "Q4 non-GAAP EPS 指引 $1.47 ± $0.09；Lumentum 全股票併購（2026-11-01 簽約，目標 2027 年底完成）未計入")

sec("G. 營業費用、利息、稅、股數（FY2028 起）、通訊與其他")
inp("phi", "營業費用成長對營收成長的彈性", "x", 0.3, 0.5, 0.7, "Interested-party", CALL2 + "：FY2028 營業費用成長約為營收成長的一半", "FY2027 錨點約 0.27（Q 頁）")
inp("g_opx_min", "營業費用年增下限", "%", 0.0, 0.05, 0.10, "Assumed", "無", "—")
inp("opx_adj", "營業費用額外占營收比（Sens 用；基準 0）", "pt", -0.02, 0.0, 0.02, "Assumed", "無", "Sens 用 ±2 個百分點")
inp("int_f", "non-GAAP 利息與其他淨損（每年）", "US$B", 0.10, 0.15, 0.30, "Derived", "FY2026 0.151、FY2027 錨點約 0.14（Q 頁）；總債務 $4.96B（Q2 FY27 法說，二手）", "高端：產能預付約 $1B 以舉債支應（Assumed）")
inp("tx_f", "non-GAAP 稅率（FY2028 起）", "%", 0.11, 0.13, 0.15, "Interested-party", CALL2 + "：FY2028 約 13%", "FY2026 10%、FY2027 11%（公司）")
inp("sh_g", "稀釋股數年變動", "%", -0.01, 0.005, 0.015, "Derived", "FY2026 0.870 → Q3 FY27 0.921（含 Celestial AI 併購發股，公司）", "低／高 Assumed；買回 Q2 $200M")
inp("g_co28", "通訊與其他年增 FY2028", "%", -0.05, 0.03, 0.08, "Interested-party", "Dolphin Research 轉述公司：FY2028 低個位數（二手）", "第二來源：未找到")
inp("g_co", "通訊與其他年增 FY2029 起", "%", -0.05, 0.03, 0.08, "Assumed", "企業網通、電信、消費、車用／工業；車用乙太網路已於 2025-08 售予 Infineon", "—")
inp("gm_opt", "光互連毛利率", "x", 0.58, 0.63, 0.68, "Assumed", "無：公司不揭露產品別毛利率", "第二來源：未找到")
inp("gm_oth", "交換器、AEC、儲存與其他資料中心毛利率", "x", 0.55, 0.60, 0.65, "Assumed", "無", "—")
inp("gm_att", "XPU attach 毛利率", "x", 0.45, 0.55, 0.65, "Assumed", "無", "—")
inp("gm_co", "通訊與其他毛利率", "x", 0.53, 0.58, 0.63, "Assumed", "無：FY2026 全公司 59.5%（公司）", "—")

sec("H. 公司展望、投資人日與共識（只作 Recon 對帳，不作校準）")
inp("co_rev28", "公司 FY2028 營收展望（Q3 FY27 法說：超過 $22B）", "US$B", None, 22.0, None, "Interested-party", CALL3 + "：超過 $22B、年增逾 80%（投資人日 10 月為約 $20B、8 月 $18B、3 月 $15B）", "https://futurumgroup.com/insights/marvell-q3-fy-2027-optical-demand-lifts-fy28-outlook-past-22b/：同（Futurum）")
inp("co_dc28", "公司 FY2028 資料中心營收（Q3 FY27 法說：年增約 100%）", "US$B", None, 20.1, None, "Interested-party", CALL3 + "：FY2028 資料中心年增約 100%", "推導：FY2027 資料中心約 10.05 × 2 ＝ 20.1（投資人日 10 月約 $18B）")
inp("co_cus29", "公司 FY2029 客製營收目標（下限）", "US$B", None, 12.0, None, "Interested-party", IDAY + "：超過 $12B（原超過 $10B）；為 FY2028 的三倍以上", CALL3 + "：重申「三倍以上、超過 $12B」；FY2028 客製倍增以上；FY2031 客製約 $30B")
inp("co_icg27", "公司 FY2027 scale-out 光互連（interconnect）年增", "%", None, 1.0, None, "Interested-party", CALL3 + "：FY2027 scale-out interconnect 約倍增", "Q1 FY27 法說：超過 70%；Q4 FY26：超過 50%")
inp("co_eps28", "公司 FY2028 non-GAAP EPS（12 月說法：接近 $9）", "US$", None, 9.0, None, "Interested-party", CALL3 + "：FY2028 non-GAAP EPS「接近 $9」", "Q4 FY26 法說（3 月）：「遠高於 $5」；FY2031 獨立目標 EPS 超過 $30（Q3 FY27 新聞稿）")
inp("co_gm31", "公司 FY2031 non-GAAP 毛利率目標（中點）", "%", 0.56, 0.575, 0.59, "Interested-party", IDAY + "：56%–59%", "—")
inp("cons_rev27", "共識 FY2027 營收", "US$B", None, 12.20, None, "Interested-party", "https://stockanalysis.com/stocks/mrvl/forecast/（42 位分析師；2026-12-10 更新）", "v0.3.7 為 12.07（2026-10-07）")
inp("cons_eps27", "共識 FY2027 non-GAAP EPS", "US$", None, 4.34, None, "Interested-party", "同上（2026-12-10 更新）", "v0.3.7 為 4.22")
inp("cons_rev28", "共識 FY2028 營收", "US$B", None, 21.98, None, "Interested-party", "同上（「明年」欄，2026-12-10 更新）", "v0.3.7 為 19.71")
inp("cons_eps28", "共識 FY2028 non-GAAP EPS", "US$", None, 8.66, None, "Interested-party", "同上（2026-12-10 更新）", "v0.3.7 為 7.33")

sec("I. 價格、估值與目標價權重")
inp("px", "股價（2026-11-20 收盤）", "US$", None, 122.28, None, "Verified", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（`closes_20261109_20261120.csv`）", "v0.3.6 為 2026-11-13 收盤 156.76；v0.3.5 為 2026-11-05 收盤 133.55；v0.3.3 為 2026-11-04 收盤 159.8；v0.3.2 為 2026-10-23 收盤 228.51（StockAnalysis）；digrin.com MRVL 價格頁現價 228.51（2026-10-25 頁面，即 10-23 收盤）；Benzinga 報價 227.70（盤後）；10-06 投資人日後 $282，10-09～10-16 跌 17%（Trefis）")
inp("pe_ttm_gaap", "近 12 月 GAAP P/E（2026-10-16）", "x", None, 77.4, None, "Interested-party", "Trefis 2026-10-19", "第二來源：未找到")
inp("eps_q3_26", "Q3 FY26 non-GAAP EPS（v0.4.0 起不進近 12 月；對照用）", "US$", None, 0.76, None, "Verified", Q3PR26, "—")
inp("eps_q4_26", "Q4 FY26 non-GAAP EPS（近 12 月計算用）", "US$", None, 0.80, None, "Verified", Q4PR, "—")
inp("tp_wA", "目標價情境權重 A", "x", None, 0.3, None, "Assumed", "Andy 可改", "權重合計應為 1（Val 頁檢查）")
inp("tp_wB", "目標價情境權重 B", "x", None, 0.5, None, "Assumed", "Andy 可改", "—")
inp("tp_wC", "目標價情境權重 C", "x", None, 0.2, None, "Assumed", "Andy 可改", "—")
for s in SC:
    inp(f"pk_{s}", f"情境 {s}：設備市場見頂年度（日曆年；循環位置規則用）", "年", None, PEAK[s], None, "Derived", PEAK_SRC[s], "共用規則（tools/cycle_position.py）：Marvell 的 FY(t) 對照日曆年 t−1，用 classify_lag（與 NVIDIA 相同）" if s == "A" else "同上")

sec("J. 目標價參數（v0.2 新增：DCF 與 Comparable 加權、FY2030 後收斂法；v0.3 起 DCF 改為標準版，折現率見 M2 節；黃底＝Andy 可改）")
inp("tp_g", "PL 延伸期營收年增的收斂目標（情境 B；FY2032；v0.3 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單 2026-10-25）", "v0.3 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；本值只決定 FY2031–FY2032 營收收斂路徑")
inp("tp_gd", "延伸期 A／C 情境長期成長相對 tp_g 的差（A＋、C−）", "pt", None, 0.02, None, "Assumed", "工作單 2026-10-25：A＝tp_g＋2pt、C＝tp_g−2pt", "—")
inp("tp_w_dcf", "目標價中 DCF 的權重（其餘為 Comparable）", "%", None, 0.5, None, "Assumed", "Andy 可改（Andy 2026-10-25 11:53 定 50／50）", "Sens 頁 0.3／0.7")
inp("nm10_k", "延伸期 C 情境淨利率目標＝FY2030 淨利率 × 本係數（同口徑十年平均未找到）", "x", None, 0.8, None, "Assumed", "工作單：找不到十年平均用最後一年 × 0.8。本模型為 non-GAAP 口徑；同口徑十年淨利率：未找到", "參考：GAAP 十年平均 5.37%（valueinvesting.io FY2017–FY2026：0.92%、21.62%、−6.25%、58.70%、−9.34%、−9.44%、−2.76%、−16.95%、−15.35%、32.58%），含攤銷與一次性處分利益，口徑不同不採")
inp("cons_tp", "市場共識目標價（賣方平均）", "US$", None, 254.33, None, "Interested-party", "stockanalysis.com（42 位分析師平均 254.33，中位數 250、區間 145–370；2026-12-10 更新頁面）；v0.3.7 為 341.44（46 位，2026-10-25）", "賣方有目標價誘因；只作對照，不進目標價")

# v0.3：標準版 DCF（無槓桿自由現金流＋WACC；tools/fcff_dcf.py）。評價日沿用 v0.2 的 2026 年底；股價、rf 為 2026-10-23；資產負債為 10-Q 2026-08-01（Q2 FY27）
Q10 = "Marvell 10-Q（季度結束 2026-10-31，0001835632-26-000034）；SEC XBRL companyfacts（CIK 0001835632；https://data.sec.gov/api/xbrl/companyfacts/CIK0001835632.json；2026-12-18 讀取）"
XB = "SEC XBRL companyfacts（CIK 0001835632；2026-12-18 讀取）"
for _row in FD.in_rows(dict(
        date="2026-12-31（同 v0.2 DCF 基準日）", amt="US$B", shu="十億股",
        rf=(0.0500, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取）",
            "FRED DGS10（同一序列，https://fred.stlouisfed.org/series/DGS10）；與股價同日（2026-10-23）；同 NVIDIA v0.3", "無風險利率（美國 10 年期公債殖利率，2026-10-23）"),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                    "自算產業 β：US 半導體 同業 13 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 S&P 500 迴歸，Hamada 去槓桿、現金修正），以本公司市值 D/E 與稅率重新加槓桿（βL＝βU ×（1＋(1 − tax_w) × D/E））",
                    "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）。Sens 低／高（Analogy；v0.3.2 起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）"),
        kd=("=0.1768*4/3/4.9999", "Derived", Q10 + "：前三季利息費用 176.8（US$M）年化 ÷ 債務本金 4,999.9", "負債占資本約 2.5%，對 WACC 影響小"),
        tax_w=("=tx_f", "Derived", "＝In 頁 tx_f（non-GAAP 稅率 13%，公司 FY2028 說法）", "NOPAT 用 PL 頁各年稅率"),
        debt=(4.9999, "Verified", XB + "：DebtInstrumentCarryingAmount 2026-10-31 為 4,999.9（US$M；帳面長期債務 4,964.7）", "Q3 FY27 新聞稿資產負債表：Long-term debt 4,964.7（" + Q3PR + "）"),
        lease=("=0.0618+0.2698", "Verified", XB + "：Q3 FY27 10-Q（2026-10-31）營業租賃負債 流動 61.8＋非流動 269.8（US$M）", "前一版取 FY2026 10-K（2026-01-31）319.7"),
        cash=(3.922, "Verified", XB + "：CashAndCashEquivalentsAtCarryingValue 2026-10-31 為 3,922.0", "Q3 FY27 新聞稿資產負債表（" + Q3PR + "）"),
        inv=("=0.0292+0.2737", "Verified", Q10 + "：權益投資，皆列於 Other non-current assets（2,337.9）：上市權益投資 29.2（公允價值 Level 1，p.16）＋非上市權益投資 273.7（p.27）＝302.9（US$M）", "v0.4.1 起計入（Gemini G-A01R2 mrvl-01；原為 0）；遠期股票購買合約 148.2（Level 3，列流動資產）不計"),
        mi=(0.0, "Verified", "無少數股權", "—"),
        stub=dict(bs_date="2026-10-31", val_date="2026-12-31", bs_src="Marvell 10-Q（季度結束 2026-10-31，Q3 FY27，最新已公布一季）；" + Q10,
                  div=(0.0, "Derived", "2026-10-31～2026-12-31 之間無已宣告且發放的股利：Q3 股利已於 2026-10-29 發放（資產負債表日前）；2026-12-10 宣告的每股 0.06 美元於 2027-01-28 發放（https://www.sec.gov/Archives/edgar/data/1835632/000162828026078397/a20261210dividendpressrele.htm），在評價日之後",
                       "買回無已宣告金額，不扣（股數沿用 Q3 稀釋股數，與 FCFF 一致）")),
        dps=("=0.06*4", "Derived", "每季股利 0.06 美元（" + XB + "：CommonStockDividendsPerShareDeclared，FY2024 起每季 0.06）；評價日到 2027-12-31 之間假設四次", "—"),
        sh=("=Q!E26", "Verified", "Q3 FY27 non-GAAP 稀釋股數 0.9223 十億股（Q 頁 E26；公司新聞稿）", "回購由 FCFF 支應，不另推未來股數"),
        fc_da=(None, "=(0.1482/5.5077+0.177/5.7673+0.2217/8.1946)/3", None, "Derived",
               "折舊（不含併購無形資產攤銷；EBIT 為 non-GAAP、已排除該攤銷）÷ 營收：FY2024 148.2／5,507.7、FY2025 177.0／5,767.3、FY2026 221.7／8,194.6；三年平均", XB + "：Depreciation、Revenue"),
        fc_cx=(None, "=(0.3363/5.5077+0.2846/5.7673+0.3541/8.1946)/3", None, "Derived",
               "資本支出 ÷ 營收：FY2024 336.3、FY2025 284.6、FY2026 354.1（" + XB + "：PaymentsToAcquirePropertyPlantAndEquipment）；三年平均 5.1%", "FY2027 上半年 282.4 ÷ 5,157.1＝5.5%；Sens 用 fc_cx_d ±1pt"),
        fc_wc=(0.05, "=((1.1216+0.8644+0.1259-0.4113-1.0329-0.2627)/5.5077+(1.0284+1.0297+0.1139-0.6222-0.9726-0.3025)/5.7673+(2.1866+1.388+0.2472-1.0738-1.3371-0.3098)/8.1946)/3", 0.15, "Derived",
               "近三年（FY2024–FY2026 年底）營運資金 ÷ 營收平均：應收＋存貨＋預付及其他流動資產 − 應付 − 應計負債 − 應計員工薪酬（" + XB + "）：7.4%、4.8%、13.4%",
               "2026-08-01：2,218.4＋1,360.6＋407.5 − 797.9 − 1,425.8 − 275.8＝1,487 ÷ Q2 年化營收 10.96B＝13.6%；Sens 低／高 5%／15%（Assumed）"),
        )):
    rows.append(_row)
inp("beta_u", "產業無槓桿 β（採用）：自算 US 半導體 同業中位數 Blume 調整（0.67 × 中位數＋0.33）", "x", None, 1.884, None, "Analogy",
    "自算產業 β：US 半導體 同業 13 家（NVDA AMD AVGO MRVL QCOM INTC MU ARM CRDO ALAB RMBS MTSI GFS）無槓桿 β 中位數（Yahoo Finance 含股利調整月收盤價 2021-11～2026-10 共 60 個月，對 S&P 500 迴歸，Hamada 去槓桿、現金修正）2.32 → Blume 調整 1.884（Andy 2026-11-05 22:55）",
    "Sens 低／高改為 β_u ∓ beta_du（v0.3.2）；取代 Damodaran 美國 Semiconductor 1.50（v0.3）")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代上一版 beta_u 低／高欄（中位數 × 0.8 再 Blume／中位數未調整）")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務本金 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 評價股數 sh_v)", "與 WACC 權重同一口徑")
inp("sbc_rev", "股票薪酬 ÷ 營收（EBIT 扣除；non-GAAP 營業利益排除股票薪酬，標準版 DCF 視為費用）", "%", None, "=(0.6098/5.5077+0.5974/5.7673+0.5908/8.1946)/3", None, "Derived",
    "股票薪酬 ÷ 營收：FY2024 609.8／5,507.7、FY2025 597.4／5,767.3、FY2026 590.8／8,194.6（" + XB + "：ShareBasedCompensation）；三年平均 9.5%",
    "FY2027 上半年 533.8 ÷ 5,157.1＝10.4%（Celestial AI 併購後）；規格第 1 節：股票薪酬不加回（預設）")
sec("O. Marvell 用的自研晶片顆數係數（v0.5 新增；情境 B；其餘平台仍用 um28_B／um29_B）")
_GW = SIL.NAMES["SIF_DeployGW_Base"]   # 2026–2029（GW）
_SA = lambda y: f"(u_trn_{y}+u_oth_{y}+u_tpu_{y})" if y < 29 else "(u_trn_28*(1+g29_trn)+u_oth_28*(1+g29_oth)+u_tpu_28*(1+g29_tpu))"
for _y, _i, _lo in ((28, 2, "=um28_B"), (29, 3, "=um29_B")):
    inp(f"uma{_y}_B", f"情境 B：自研晶片（TPU、Trainium、其他 ASIC）20{_y} 顆數 ÷ 原始顆數", "x", _lo, f"={_GW[_i]!r}/{_GW[1]!r}*{_SA(27)}/{_SA(_y)}", 1.0, "Assumed",
        f"自研晶片占產業部署電力維持 2027 年的比重（假設）：產業部署 GW 2027 年 {_GW[1]:.1f} → 20{_y} 年 {_GW[_i]:.1f}（Siliconomics {SIL.VERSION} SIF_DeployGW_Base，讀入不改）× 2027 年原始顆數 ÷ 20{_y} 年原始顆數",
        "方向依據（公司說法，Interested-party）：Marvell 於 12 月 1 日重申 FY2029 客製營收超過 120 億美元、為 FY2028 的三倍以上（見 co_cus29 列）；自研晶片大客戶 2028 年部署承諾見 Broadcom 模型。低＝全產業同乘的係數（v0.4.1 以前的做法：等於假設自研晶片 2028 年顆數比 2027 年少 22%、電力占比下降）；高＝原始顆數不打折")
inp("opt_x", "Marvell 光互連相對市場層推估的倍數（FY2028 起）", "x", 1.0, 1.18, 1.56, "Assumed",
    "以 Marvell 自己的季度走勢推算：資料中心營收 Q4 FY26 1.651 → Q4 FY27 指引隱含 3.393（十億美元），四季平均季增約 20%；假設 FY2028 季增減半為 10%，全年約 17.3，扣掉客製、交換器、AEC、儲存後光互連約 9.7，是市場層推估的 1.18 倍",
    "低 1.0＝只用市場層（FY2028 光互連低於 Q4 FY27 年化水準）；高 1.56＝對齊公司 FY2028 資料中心年增約 100% 的說法（不是獨立推導）。季增減半是假設")
r = 4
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
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
    if lo is not None: wb.defined_names[key + "_lo"] = DefinedName(key + "_lo", attr_text=f"In!$D${r}")
    if hi is not None: wb.defined_names[key + "_hi"] = DefinedName(key + "_hi", attr_text=f"In!$F${r}")
    r += 1
for col, w in zip("ABCDEFGHI", [12, 58, 10, 9, 11, 9, 18, 70, 70]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- Q：實績與 FY2027 錨點 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績（十億美元；EPS 為美元；股數為十億股）。口徑：公司 non-GAAP（排除股票薪酬、攤銷、重組、併購費用）。藍字＝輸入；黑字＝公式。實績取自 Marvell 8-K 新聞稿（SEC EDGAR、investor.marvell.com）"
Q["A2"] = "FY2027 錨點＝Q1、Q2、Q3 實績＋Q4 指引中點（營收 $3.900B、non-GAAP 毛利率 59.5%、營業費用約 $760M；資料中心依全年年增「接近 65%」推得，通訊與其他為差額）；假設見 In 頁 F 節。資料中心產品線拆分（客製、交換器、AEC、儲存）取公司法說說法，光互連為差額（Derived）"
hdr(Q, 3, ["項目", "FY2026A（～2026-01-31）", "FY27 Q1（～2026-05-02）", "FY27 Q2（～08-01）", "FY27 Q3（～10-31）", "FY27 Q4（指引）", "FY2027 錨點", "標記", "來源1（公司）", "來源2／說明"])
S1 = "FY2026：" + Q4PR + "；Q1 FY27：" + Q1PR + "；Q2 FY27：" + Q2PR + "；Q3 FY27：" + Q3PR
S2 = "交叉：Q3 FY27 稿的九個月合計（營收 8.3123、non-GAAP 營業利益 3.0334、non-GAAP 淨利 2.6084）＝Q1＋Q2＋Q3（下方檢查列）；FY2026 資料中心＝四季加總（Q1 1.4406、Q2 1.4905、Q3 1.5179、Q4 1.6513）"
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", s1=S1, s2=S2, ann=None):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    if ann != "":
        Q[f"G{r}"] = ann or f"=SUM(C{r}:F{r})"; Q[f"G{r}"].number_format = fmt
    Q.cell(r, 8, tag); Q.cell(r, 9, s1); Q.cell(r, 10, s2)
qrow(4, "營收", {"B": 8.1946, "C": 2.4178, "D": 2.7393, "E": "=q3_rev", "F": "=co_rev27-C4-D4-E4"}, tag="Verified／Interested-party（Q4 指引）")
qrow(5, "  資料中心", {"B": "=1.4406+1.4905+1.5179+1.6513", "C": 1.8327, "D": 2.1715, "E": "=E4-E6", "F": "=B5*(1+co_dcg27)-C5-D5-E5"}, tag="Verified／Derived（Q4）", s2="FY2026 四季：Q1 FY27 稿（Q1 FY26 比較欄）、Q3 FY26 稿（Q2、Q3）、Q4 FY26 稿（Q4）")
qrow(6, "  通訊與其他（企業網通、電信、消費、車用／工業）", {"B": "=B4-B5", "C": 0.5851, "D": 0.5678, "E": "=(2.0745-1.5179)*(1+q3_cog)", "F": "=F4-F5"}, tag="Verified／Derived", s2="Q3 FY26 通訊與其他＝營收 2.0745 − 資料中心 1.5179；Q4 FY26 起公司只揭露兩類")
qrow(7, "  資料中心：客製（XPU＋XPU attach）", {"B": "=cus26"}, ann="=cus26*(1+g_cus27)", tag="Interested-party", s1=CALL4, s2="FY2027＝FY2026 × (1＋g_cus27)")
qrow(8, "    其中 XPU attach", {"B": "=att26"}, ann="=att27", tag="Interested-party", s1=CALL4, s2="—")
qrow(9, "    其中 XPU（＝客製 − attach）", {"B": "=B7-B8"}, ann="=G7-G8", tag="Derived", s1="—", s2="—")
qrow(10, "  資料中心：交換器", {"B": "=sw26"}, ann="=sw27", tag="Interested-party", s1=CALL4, s2="—")
qrow(11, "  資料中心：AEC 與 retimer", {"B": "=aec26"}, ann="=aec27", tag="Interested-party", s1=CALL4, s2="—")
qrow(12, "  資料中心：儲存與其他", {"B": "=sto26"}, ann="=sto26*(1+g_sto)", tag="Assumed", s1="—", s2="—")
qrow(13, "  資料中心：光互連（＝資料中心 − 上列；Derived）", {"B": "=B5-B7-B10-B11-B12"}, ann="=G5-G7-G10-G11-G12", tag="Derived", s1="—", s2="含 PAM4 DSP、TIA／驅動器、相干 DSP／DCI、scale-up 光學")
qrow(14, "    光互連年增（對照公司「超過 70%」）", {}, fmt="0.0%", ann="=G13/B13-1", tag="Derived", s1="—", s2="公司 FY2027 說法：超過 70%（Q1 FY27 法說）")
qrow(15, "non-GAAP 毛利", {"B": 4.8718, "C": 1.4238, "D": 1.6140, "E": "=E4*q3_gm", "F": "=F4*q4_gm"}, tag="Verified／Interested-party（Q4）")
qrow(16, "毛利率", {c: f"={c}15/{c}4" for c in "BCDEFG"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="FY2026 59.5%；Q3 實績 58.4%；Q4 指引 59–60%")
qrow(17, "non-GAAP 營業費用", {"B": 1.9808, "C": 0.5769, "D": 0.6108, "E": "=q3_opx", "F": "=co_opx27-C17-D17-E17"}, tag="Verified／Interested-party")
qrow(18, "non-GAAP 營業利益", {c: f"={c}15-{c}17" for c in "BCDEF"}, tag="Derived", s2="公司揭露：FY2026 2.8910、Q1 0.8469、Q2 1.0032")
qrow(19, "營業利益率", {c: f"={c}18/{c}4" for c in "BCDEFG"}, fmt="0.0%", ann="", tag="Derived", s1="—", s2="公司：Q4 FY27 進入 38–40% 目標區間")
qrow(20, "non-GAAP 利息與其他淨損", {"B": 0.1514, "C": 0.0401, "D": 0.0303, "E": "=q3_oth", "F": "=q4_oth"}, tag="Verified／Interested-party")
qrow(21, "稅前利益", {c: f"={c}18-{c}20" for c in "BCDEF"}, tag="Derived")
qrow(22, "non-GAAP 稅率", {"B": 0.10, "C": 0.11, "D": 0.11, "E": "=q3_tx", "F": "=q4_tx"}, fmt="0.0%", ann="=G23/G21", tag="Verified／Interested-party")
qrow(23, "non-GAAP 所得稅", {c: f"={c}21*{c}22" for c in "BCDEF"}, tag="Derived")
qrow(24, "non-GAAP 淨利", {c: f"={c}21-{c}23" for c in "BCDEF"}, tag="Derived")
qrow(25, "  公司揭露 non-GAAP 淨利", {"B": 2.4656, "C": 0.7180, "D": 0.8659, "E": 1.0245}, ann="", tag="Verified")
qrow(26, "non-GAAP 稀釋股數（十億股）", {"B": 0.8697, "C": 0.8933, "D": 0.9212, "E": "=q3_sh", "F": "=q4_sh"}, ann="=AVERAGE(C26:F26)", tag="Verified／Interested-party（Q4 指引）")
qrow(27, "non-GAAP EPS", {c: f"={c}24/{c}26" for c in "BCDEF"}, fmt="0.000", ann="=G24/G26", tag="Derived", s1="淨利 ÷ 稀釋股數", s2="—")
qrow(28, "  公司揭露 non-GAAP EPS", {"B": 2.84, "C": 0.80, "D": 0.94, "E": 1.11}, fmt="0.00", ann="", tag="Verified")
qrow(29, "檢查：淨利 − 公司揭露（應約為 0；四捨五入）", {c: f"={c}24-{c}25" for c in "BCDE"}, fmt="0.000", ann="", tag="—", s1="—", s2="—")
qrow(30, "檢查：Q1＋Q2＋Q3 − 九個月合計（營收、營業利益、淨利；應約為 0）", {"G": "=(C4+D4+E4-8.3123)+(C18+D18+E18-3.0334)+(C24+D24+E24-2.6084)"}, fmt="0.000", ann="", tag="—", s1=Q3PR + "（九個月欄）", s2="—")
Q.cell(32, 1, "FY2027 錨點與共識、公司展望的距離（參考；校準未使用共識）").font = BOLD
Q.cell(33, 1, "FY2027 營收 ÷ 共識 − 1"); Q["B33"] = "=G4/cons_rev27-1"
Q.cell(34, 1, "FY2027 EPS ÷ 共識 − 1"); Q["B34"] = "=G27/cons_eps27-1"
Q.cell(35, 1, "FY2027 資料中心年增"); Q["B35"] = "=G5/B5-1"
Q.cell(36, 1, "FY2027 營收年增"); Q["B36"] = "=G4/B4-1"
Q.cell(37, 1, "FY2027 營業費用年增"); Q["B37"] = "=G17/B17-1"
Q.cell(38, 1, "營業費用彈性（營業費用年增 ÷ 營收年增；FY2027 錨點）"); Q["B38"] = "=B37/B36"
for rr in range(33, 39): Q[f"B{rr}"].number_format = "0.0%" if rr < 38 else "0.00"
for nm, rr in (("rev", 4), ("dc", 5), ("co", 6), ("cus", 7), ("att", 8), ("xpu", 9), ("sw", 10), ("aec", 11), ("sto", 12), ("ic", 13),
               ("gp", 15), ("opx", 17), ("oi", 18), ("oth", 20), ("tax", 23), ("ni", 24), ("sh", 26), ("eps", 27)):
    defname(f"a26_{nm}", f"Q!$B${rr}"); defname(f"a27_{nm}", f"Q!$G${rr}")
Q.column_dimensions["A"].width = 60
for c in "BCDEFG": Q.column_dimensions[c].width = 15
Q.column_dimensions["H"].width = 26; Q.column_dimensions["I"].width = 90; Q.column_dimensions["J"].width = 70
Q.freeze_panes = "B4"

# ---------------- 引擎：一個情境的完整推導（PL 與 Sens 共用） ----------------
FYS = (2026, 2027, 2028, 2029, 2030); FC = {2026: "C", 2027: "D", 2028: "E", 2029: "F", 2030: "G"}
BU = (2027, 2028, 2029, 2030)          # 有由下而上推導的會計年度；FY(t)≈CY(t−1)；FY2027 用來校準
cy = lambda fy: fy - 1
def uexp(k, c, s):
    if c <= 2027: return f"u_{k}_{c % 100}"
    if c == 2028: return f"u_{k}_28*um28_{s}"
    return f"u_{k}_28*(1+g29_{k})*um29_{s}"
umx = lambda c, s: {2026: "1", 2027: "1", 2028: f"um28_{s}", 2029: f"um29_{s}"}[c]
ASB = lambda t, s: t.replace("um28_B", "uma28_B").replace("um29_B", "uma29_B") if s == "B" else t   # v0.5：客製 XPU 與 attach 用自研晶片係數；光模組、交換器、AEC 服務所有平台，仍用產業係數
mk = lambda b, y, s: f"{b}_{y % 100}" if s == "A" else f"{b}{s}_{y % 100}"   # 網通 CPO 三情境：情境 A 讀 A 節，B、C 讀同字母列
DEFP = dict(scn="A", uf="1", sht="0", sho="0", shp="0", pfc="1", fh="f_hbm", mh="m_hbm", of="1", dspf="1", lpoa="0", shd="0",
            a28="att28", gsw28="g_sw28", gco28="g_co28", opxa="0", flat=False, wta=None)
if os.environ.get("MRVL_P"):   # v0.3.5：敏感度整本重算（mrvl/sens_mrvl.py）：三情境主引擎一律套用案例覆寫（正式建置不設此變數）
    import json as _json_sens
    DEFP.update(_json_sens.loads(os.environ["MRVL_P"]))
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and P["wta"] is None and s != "A":   # v0.3.5 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 於 CY2027 起產業量（XPU 顆數、光模組市場、attach、交換器、AEC）× wta（＝另一側讀數比值）；情境 A 不縮放
        P["wta"] = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
    _wx = lambda c: (f"*{P['wta'][c]}" if P["wta"] and c in P["wta"] else "")   # Wattonomics 錨定（Sens 案例；鍵＝日曆年；預設 None＝不乘）
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "FY2026A", "FY2027（錨點）", "FY2028", "FY2029", "FY2030", "說明"]); r += 1
    def row(key, label, unit, fs, fmt="#,##0.00", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for col, f in fs.items():
            ws[f"{col}{r}"] = f; ws[f"{col}{r}"].number_format = fmt
        ws.cell(r, 8, note); R[key] = r; r += 1
    def sec_(t):
        nonlocal r
        ws.cell(r, 1, t).font = BOLD; r += 1
    c_ = lambda y: FC[y]
    yc = lambda y: min(cy(y), 2028) if (P["flat"] and cy(y) == 2029) else cy(y)
    sec_("A. XPU（由下而上；D 欄＝FY2027≈CY2026 校準年，E–G＝FY2028–FY2030≈CY2027–CY2029）")
    for k in XP:
        row("u_" + k, f"{PNAME[k]} 市場顆數（CY）", "百萬顆", {c_(y): "=" + ASB(uexp(k, yc(y), s), s) for y in BU})
    shx = {"trn": P["sht"], "oth": P["sho"], "tpu": P["shp"]}
    for k in XP:
        row("s_" + k, f"Marvell 份額：{PNAME[k]}", "%", {c_(y): (f"=msh_{k}_26" if y == 2027 else f"=MIN(1,MAX(0,msh_{k}_{min(cy(y), 2028) % 100}+{shx[k]}))") for y in BU}, fmt="0.0%")
    for k in XP:
        row("b_" + k, f"Marvell 顆數：{PNAME[k]}", "百萬顆", {c_(y): f"={c_(y)}{R['u_' + k]}*{c_(y)}{R['s_' + k]}" + ("" if y == 2027 else f"*{P['uf']}") + _wx(cy(y)) for y in BU}, fmt="0.000")
    for k in XP:
        row("g_" + k, f"每顆 HBM：{PNAME[k]}", "GB", {c_(y): f"=gb_{k}_{min(cy(y), 2028) % 100}" for y in BU}, fmt="0")
    row("hpx", "HBM 單價", "US$/GB", {c_(y): f"=hbm_{s}_{cy(y) % 100}" for y in BU})
    for k in XP:
        row("c_" + k, f"每顆核心售價：{PNAME[k]}", "US$K", {c_(y): f"=core_{k}" + ("" if y == 2027 else f"*{P['pfc']}") for y in BU})
    for k in XP:
        row("h_" + k, f"每顆 HBM 金額（全部）：{PNAME[k]}", "US$K", {c_(y): f"={c_(y)}{R['g_' + k]}*{c_(y)}{R['hpx']}/1000" for y in BU})
    for k in XP:
        row("a_" + k, f"每顆 Marvell 售價（核心＋代購 HBM）：{PNAME[k]}", "US$K", {c_(y): f"={c_(y)}{R['c_' + k]}+{P['fh']}*{c_(y)}{R['h_' + k]}" for y in BU},
            note="核心售價 ＋ 代購比例 × HBM 金額（未乘 k_x）" if k == "trn" else "")
    row("xraw", "XPU 營收（未校準）", "US$B", {c_(y): "=" + "+".join(f"{c_(y)}{R['b_' + k]}*{c_(y)}{R['a_' + k]}" for k in XP) for y in BU})
    row("kx", "XPU 校準係數 k_x ＝ FY2027 錨點 XPU ÷ 未校準", "x", {"D": f"=a27_xpu/D{r - 1}"}, fmt="0.000", note="Derived：以 FY2027 錨點（公司 FY2026 客製 $1.5B × 年增 − attach）校準；FY2028 起沿用。顆數、份額、核心單價的合併係數")
    row("xpu", "XPU 營收", "US$B", {c_(y): f"={c_(y)}{R['xraw']}*$D${R['kx']}" for y in BU})
    row("xh", "  其中代購 HBM", "US$B", {c_(y): f"=$D${R['kx']}*{P['fh']}*(" + "+".join(f"{c_(y)}{R['b_' + k]}*{c_(y)}{R['h_' + k]}" for k in XP) + ")" for y in BU})
    row("xc", "  其中核心（設計＋邏輯晶片＋封裝）", "US$B", {c_(y): f"={c_(y)}{R['xpu']}-{c_(y)}{R['xh']}" for y in BU})
    row("xu", "Marvell XPU 顆數（未乘 k_x）", "百萬顆", {c_(y): "=" + "+".join(f"{c_(y)}{R['b_' + k]}" for k in XP) for y in BU}, fmt="0.000")
    row("att", "XPU attach（客製 NIC、CXL 等）", "US$B", {"C": "=a26_att", "D": "=a27_att", "E": f"={P['a28']}", "F": f"={P['a28']}*(1+g_att)*{ASB(umx(yc(2029), s), s)}" + _wx(2028), "G": f"={P['a28']}*(1+g_att)^2*{ASB(umx(yc(2030), s), s)}" + _wx(2029)}, note="FY2029 起乘情境顆數係數")
    row("cus", "客製合計（XPU＋attach）", "US$B", {"C": "=a26_cus", **{c_(y): f"={c_(y)}{R['xpu']}+{c_(y)}{R['att']}" for y in BU}})
    sec_("B. 光互連（AI 後端可插拔光模組 × 每模組晶片組 × Marvell 份額 × k_o；另加相干 DSP／DCI）")
    row("plug", "AI 後端可插拔光模組市場（markets/network × 情境係數）", "US$B", {c_(y): f"={mk('plug', yc(y), s)}*{umx(yc(y), s)}" + _wx(cy(y)) for y in BU})
    row("mod", "光模組數量 ＝ 市場 ÷ 平均單價", "百萬個", {c_(y): f"={c_(y)}{R['plug']}*1000/asp_{yc(y) % 100}" for y in BU}, fmt="0.0")
    row("lpo", "不用 DSP 的線性直驅占比", "%", {c_(y): f"=MIN(1,lpo_{yc(y) % 100}" + ("" if y == 2027 else f"+{P['lpoa']}") + ")" for y in BU}, fmt="0.0%")
    row("dsp", "每模組光晶片組金額", "US$", {c_(y): f"=dsp_{yc(y) % 100}" + ("" if y == 2027 else f"*{P['dspf']}") for y in BU}, fmt="0")
    row("cs", "光晶片組市場 ＝ 模組數 ×（1 − 線性直驅）× 每模組金額", "US$B", {c_(y): f"={c_(y)}{R['mod']}*(1-{c_(y)}{R['lpo']})*{c_(y)}{R['dsp']}/1000" for y in BU})
    row("sd", "Marvell 份額：光晶片組", "%", {c_(y): f"=msh_dsp_{yc(y) % 100}" + ("" if y == 2027 else f"+{P['shd']}") for y in BU}, fmt="0.0%")
    row("oraw", "Marvell AI 光晶片組（未校準）", "US$B", {c_(y): f"={c_(y)}{R['cs']}*{c_(y)}{R['sd']}" + ("" if y == 2027 else f"*{P['of']}*opt_x") for y in BU})
    row("coh", "相干 DSP／DCI 與前端光學", "US$B", {"D": "=coh27", **{c_(y): f"={c_(y - 1)}{r}*(1+g_coh)" for y in BU[1:]}})
    row("ko", "光互連校準係數 k_o ＝（錨點光互連 − 相干）÷ 未校準（FY2027）", "x", {"D": f"=(a27_ic-D{r - 1})/D{r - 2}"}, fmt="0.000",
        note="Derived：錨點光互連為資料中心差額；k_o 吸收 scale-up 光學、前端資料中心光學與份額、單價的合併誤差；FY2028 起沿用")
    row("ic", "光互連營收", "US$B", {"C": "=a26_ic", **{c_(y): f"={c_(y)}{R['oraw']}*$D${R['ko']}+{c_(y)}{R['coh']}" for y in BU}})
    sec_("C. 資料中心其他與通訊（FY2029 起 AI 相關產品線乘情境顆數係數）")
    gsw = P["gsw28"]
    row("sw", "交換器", "US$B", {"C": "=a26_sw", "D": "=a27_sw", "E": f"=a27_sw*(1+{gsw})", "F": f"=a27_sw*(1+{gsw})*(1+g_sw)*{umx(yc(2029), s)}" + _wx(2028), "G": f"=a27_sw*(1+{gsw})*(1+g_sw)^2*{umx(yc(2030), s)}" + _wx(2029)})
    row("aec", "AEC 與 retimer", "US$B", {"C": "=a26_aec", "D": "=a27_aec", "E": "=a27_aec*(1+g_aec)", "F": f"=a27_aec*(1+g_aec)^2*{umx(yc(2029), s)}" + _wx(2028), "G": f"=a27_aec*(1+g_aec)^3*{umx(yc(2030), s)}" + _wx(2029)})
    row("sto", "儲存與其他資料中心", "US$B", {"C": "=a26_sto", "D": "=a27_sto", **{c_(y): f"={c_(y - 1)}{r}*(1+g_sto)" for y in BU[1:]}})
    row("dc", "資料中心營收", "US$B", {"C": "=a26_dc", **{c_(y): f"={c_(y)}{R['cus']}+{c_(y)}{R['ic']}+{c_(y)}{R['sw']}+{c_(y)}{R['aec']}+{c_(y)}{R['sto']}" for y in BU}})
    row("co", "通訊與其他", "US$B", {"C": "=a26_co", "D": "=a27_co", "E": f"=D{r}*(1+{P['gco28']})", **{c_(y): f"={c_(y - 1)}{r}*(1+g_co)" for y in BU[2:]}})
    sec_("D. 報告值（FY2026A、FY2027 為實績與錨點；FY2028 起為由下而上）")
    row("rev", "營收", "US$B", {"C": "=a26_rev", "D": "=a27_rev", **{c_(y): f"={c_(y)}{R['dc']}+{c_(y)}{R['co']}" for y in BU[1:]}})
    row("bur", "  由下而上營收（FY2027 應等於錨點）", "US$B", {c_(y): f"={c_(y)}{R['dc']}+{c_(y)}{R['co']}" for y in BU})
    row("g", "營收年增", "%", {c_(y): f"={c_(y)}{R['rev']}/{c_(y - 1)}{R['rev']}-1" for y in FYS[1:]}, fmt="0.0%")
    row("dcsh", "資料中心 ÷ 營收", "%", {c_(y): f"={c_(y)}{R['dc']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("gpo", "毛利：光互連＋其他資料中心＋attach＋通訊＋代購 HBM", "US$B", {c_(y): f"=gm_opt*{c_(y)}{R['ic']}+gm_oth*({c_(y)}{R['sw']}+{c_(y)}{R['aec']}+{c_(y)}{R['sto']})+gm_att*{c_(y)}{R['att']}+gm_co*{c_(y)}{R['co']}+{P['mh']}*{c_(y)}{R['xh']}" for y in BU})
    row("mc", "XPU 核心毛利率 m_core ＝（錨點毛利 − 其他毛利）÷ 核心營收（FY2027）", "x", {"D": f"=(a27_gp-D{r - 1})/D{R['xc']}"}, fmt="0.000", note="Derived：讓 FY2027 毛利率等於錨點；FY2028 起毛利率變化來自營收組合（客製占比上升、代購 HBM）")
    row("gp", "毛利", "US$B", {"C": "=a26_gp", "D": "=a27_gp", **{c_(y): f"={c_(y)}{R['gpo']}+$D${R['mc']}*{c_(y)}{R['xc']}" for y in BU[1:]}})
    row("gm", "毛利率", "%", {c_(y): f"={c_(y)}{R['gp']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("cush", "客製 ÷ 營收", "%", {c_(y): f"={c_(y)}{R['cus']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("opb", "營業費用（基準路徑）", "US$B", {"C": "=a26_opx", "D": "=a27_opx", **{c_(y): f"={c_(y - 1)}{r}*(1+MAX(g_opx_min,phi*{c_(y)}{R['g']}))" for y in BU[1:]}})
    row("opx", "營業費用", "US$B", {"C": f"=C{R['opb']}", "D": f"=D{R['opb']}", **{c_(y): f"={c_(y)}{R['opb']}+{P['opxa']}*{c_(y)}{R['rev']}" for y in BU[1:]}})
    row("oi", "營業利益", "US$B", {c_(y): f"={c_(y)}{R['gp']}-{c_(y)}{R['opx']}" for y in FYS})
    row("oim", "營業利益率", "%", {c_(y): f"={c_(y)}{R['oi']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("int", "利息與其他淨損", "US$B", {"C": "=a26_oth", "D": "=a27_oth", **{c_(y): "=int_f" for y in BU[1:]}})
    row("etr", "有效稅率", "%", {"C": "=a26_tax/(a26_oi-a26_oth)", "D": "=a27_tax/(a27_oi-a27_oth)", **{c_(y): "=tx_f" for y in BU[1:]}}, fmt="0.0%")
    row("ni", "淨利（non-GAAP）", "US$B", {"C": "=a26_ni", "D": "=a27_ni", **{c_(y): f"=({c_(y)}{R['oi']}-{c_(y)}{R['int']})*(1-{c_(y)}{R['etr']})" for y in BU[1:]}})
    row("sh", "稀釋股數", "十億股", {"C": "=a26_sh", "D": "=a27_sh", **{c_(y): f"={c_(y - 1)}{r}*(1+sh_g)" for y in BU[1:]}}, fmt="0.000")
    row("eps", "EPS（non-GAAP）", "US$", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['sh']}" for y in FYS})
    row("epsg", "EPS 年增", "%", {c_(y): f"={c_(y)}{R['eps']}/{c_(y - 1)}{R['eps']}-1" for y in FYS[1:]}, fmt="0.0%")
    R["end"] = r
    return R

# ---------------- PL：三情境 ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — Marvell 損益（US$B；non-GAAP）。FY2026A 實績、FY2027 錨點（Q1、Q2、Q3 實績＋Q4 指引），FY2028 起為由下而上。FY(t)≈CY(t−1)。三情境各一個完整推導區塊（本頁下方），頂端為摘要。FY2027 三情境相同；FY2028（≈CY2027）只差在網通 CPO 情境（A 替代快、C 慢）；顆數係數從 CY2028＝FY2029 開始；HBM 價格 2027 三情境相同"
PB = {}; r0 = 70
SCN_T = {"A": "情境 A：原始顆數（顆數係數 1.0；v0.12 起本庫基準＝情境 B）；網通 CPO 情境 A（替代快）", "B": "情境 B：CY2028（FY2029）產業顆數 ×0.8、CY2029 ×0.85（光模組、交換器用；客製 XPU 另用自研晶片係數，見 In 頁 O 節）；網通 CPO 情境 B", "C": "情境 C：CY2028–29（FY2029–30）顆數 ×0.6；網通 CPO 情境 C（替代慢）"}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s)
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2026A", "FY2027（錨點）", "FY2028", "FY2029", "FY2030", "說明"])
sr = 4; SUMR = {}
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in (("rev", "營收", "US$B", "#,##0.0"), ("g", "  營收年增", "%", "0.0%"), ("dc", "  資料中心", "US$B", "#,##0.0"), ("cus", "    客製（XPU＋attach）", "US$B", "#,##0.0"),
                                ("ic", "    光互連", "US$B", "#,##0.0"), ("co", "  通訊與其他", "US$B", "#,##0.0"),
                                ("gm", "毛利率", "%", "0.0%"), ("oim", "營業利益率", "%", "0.0%"), ("ni", "淨利（non-GAAP）", "US$B", "#,##0.0"),
                                ("eps", "EPS（non-GAAP）", "US$", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%")):
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in FYS:
            if key in ("g", "epsg") and y == 2026: continue
            PL[f"{FC[y]}{sr}"] = f"={FC[y]}{PB[s][key]}"; PL[f"{FC[y]}{sr}"].number_format = fmt
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
PL.cell(sr, 1, "核對（應為 0）：FY2027 由下而上營收 − 錨點；FY2027 由下而上毛利 − 錨點（k_x、k_o、m_core 校準恆等式）").font = BOLD; sr += 1
PL.cell(sr, 1, "  情境 A：營收差（US$B）"); PL[f"D{sr}"] = f"=D{PB['A']['bur']}-a27_rev"; PL[f"D{sr}"].number_format = "0.0000"; CHK_ROW = sr; sr += 1
PL.cell(sr, 1, "  情境 A：毛利差（US$B）"); PL[f"D{sr}"] = f"=D{PB['A']['gpo']}+D{PB['A']['mc']}*D{PB['A']['xc']}-a27_gp"; PL[f"D{sr}"].number_format = "0.0000"
assert sr < 70, sr
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 12; PL.column_dimensions["H"].width = 70
for c in "CDEFG": PL.column_dimensions[c].width = 14

# ---------------- Units：Marvell 的 ASIC 每顆規格、光晶片組、校準值、份額加總 ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — Marvell 的 XPU 與光晶片組規格（情境 A）。ASIC 核心售價、HBM 代購比例取自 Broadcom 模型（本專案權威，唯讀）；顆數：百萬顆（日曆年；與 HBM、台積電、網通、NVIDIA、Broadcom 模型同一份）；每顆價：US$K"
A_ = PB["A"]
CYS = (2026, 2027, 2028, 2029); cyc = lambda y: chr(ord("C") + y - 2026); fyof = lambda c: c + 1
hdr(UN, 3, ["項目", "單位", "CY2026（FY2027）", "CY2027（FY2028）", "CY2028（FY2029）", "CY2029（FY2030）", "說明"])
ur = 4
UN.cell(ur, 1, "1. XPU 每顆規格（情境 A；Marvell 營收口徑＝核心售價＋代購 HBM，乘 k_x）").font = BOLD; ur += 1
SPEC = {}
for k in XP:
    for key, lab, unit, f, fmt, note in (
        ("s", f"Marvell 份額：{PNAME[k]}", "%", lambda y: f"=PL!{FC[fyof(y)]}{A_['s_' + k]}", "0.0%", "In 頁 B 節（Assumed）"),
        ("b", f"Marvell 顆數：{PNAME[k]}", "百萬顆", lambda y: f"=PL!{FC[fyof(y)]}{A_['b_' + k]}", "0.000", "市場層顆數 × 份額"),
        ("h", f"每顆 HBM 金額：{PNAME[k]}", "US$K", lambda y: f"=PL!{FC[fyof(y)]}{A_['h_' + k]}", "0.00", "容量 × HBM 單價（情境 A）"),
        ("p", f"每顆 Marvell 營收（校準後）：{PNAME[k]}", "US$K", lambda y: f"=PL!{FC[fyof(y)]}{A_['a_' + k]}*PL!$D${A_['kx']}", "0.00", "（核心＋代購比例 × HBM）× k_x")):
        UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
        for y in CYS:
            UN[f"{cyc(y)}{ur}"] = f(y); UN[f"{cyc(y)}{ur}"].number_format = fmt
        UN.cell(ur, 7, note); SPEC[(key, k)] = ur; ur += 1
ur += 1
UN.cell(ur, 1, "2. 份額加總檢查（Broadcom 模型份額＋Marvell 份額 ≤ 100%；其餘為 MediaTek、世芯、創意、華為等）").font = BOLD; ur += 1
for k in ("tpu", "oth"):
    UN.cell(ur, 1, f"Broadcom＋Marvell：{PNAME[k]}"); UN.cell(ur, 2, "%")
    for y in CYS:
        UN[f"{cyc(y)}{ur}"] = f"=av_{k}_{min(y, 2028) % 100}+PL!{FC[fyof(y)]}{A_['s_' + k]}"; UN[f"{cyc(y)}{ur}"].number_format = "0.0%"
    UN.cell(ur, 7, "Broadcom 份額讀 avgo 成品 In 頁"); SPEC[("sum", k)] = ur; ur += 1
ur += 1
UN.cell(ur, 1, "3. 光晶片組（情境 A）").font = BOLD; ur += 1
for key, lab, unit, fmt in (("mod", "光模組數量", "百萬個", "0.0"), ("cs", "光晶片組市場", "US$B", "0.00"), ("oraw", "Marvell AI 光晶片組（未校準）", "US$B", "0.00"), ("ic", "Marvell 光互連（校準後，含相干）", "US$B", "0.00")):
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    for y in CYS:
        UN[f"{cyc(y)}{ur}"] = f"=PL!{FC[fyof(y)]}{A_[key]}"; UN[f"{cyc(y)}{ur}"].number_format = fmt
    SPEC[("o", key)] = ur; ur += 1
UN.cell(ur, 1, "Marvell 光互連 ÷ 光晶片組市場"); UN.cell(ur, 2, "%")
for y in CYS:
    UN[f"{cyc(y)}{ur}"] = f"={cyc(y)}{SPEC[('o', 'ic')]}/{cyc(y)}{SPEC[('o', 'cs')]}"; UN[f"{cyc(y)}{ur}"].number_format = "0.0%"
SPEC[("o", "shr")] = ur; ur += 2
UN.cell(ur, 1, "4. 校準值（只用 FY2027 已發生的實績、當季指引與公司全年展望；不用共識、不用 FY2028 起的展望）").font = BOLD; ur += 1
CAL = {}
for key, lab, f, fmt, note in (("kx", "XPU 校準係數 k_x", f"=PL!D{A_['kx']}", "0.000", "FY2027 錨點 XPU ÷ 未校準由下而上；顆數、份額、核心單價的合併係數"),
                               ("ko", "光互連校準係數 k_o", f"=PL!D{A_['ko']}", "0.000", "（錨點光互連 − 相干）÷ 未校準 AI 光晶片組"),
                               ("mc", "XPU 核心毛利率 m_core", f"=PL!D{A_['mc']}", "0.0%", "讓 FY2027 毛利率等於錨點的殘差（Derived）"),
                               ("x27", "FY2027 錨點 XPU", "=a27_xpu", "0.00", "客製 − attach"),
                               ("i27", "FY2027 錨點光互連", "=a27_ic", "0.00", "資料中心差額")):
    UN.cell(ur, 1, lab); UN[f"C{ur}"] = f; UN[f"C{ur}"].number_format = fmt; UN.cell(ur, 7, note); CAL[key] = ur; ur += 1
UN.column_dimensions["A"].width = 64; UN.column_dimensions["B"].width = 12
for c in "CDEF": UN.column_dimensions[c].width = 17
UN.column_dimensions["G"].width = 70

# ---------------- Val：目標價、P/E ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（美元；non-GAAP EPS）。結論用「現價 ÷ FY2028 EPS（模型與共識）」與十年 P/E 規則值。GAAP EPS 多年為負（攤銷、併購），十年倍數改用「會計年度年底股價 ÷ 該年度 non-GAAP EPS」（Derived；與模型 EPS 同口徑）"
V["A2"] = "循環位置：共用規則（tools/cycle_position.py classify_lag，lag＝1：FY(t) 對照日曆年 t−1，與 NVIDIA 相同），見頂年度讀設備市場模型（" + "、".join(f"{s_} {PEAK[s_]}" for s_ in SC) + "）；FY2028 判定 " + "、".join(f"{s_} {CP.classify_lag(2028, PEAK[s_])}" for s_ in SC)
V.cell(4, 1, "舊法：規則值情境加權（參考）").font = BOLD
hdr(V, 5, ["項目", "值", "", "", "說明"])
V.cell(6, 1, "規則值情境加權價（參考，非目標價）")
V.cell(7, 1, "相對現價（參考）")
V.cell(8, 1, "情境 A 隱含價（樂觀）")
V.cell(9, 1, "情境 B 隱含價（基準）")
V.cell(10, 1, "情境 C 隱含價（下檔）")
V.cell(11, 1, "情境權重 A／B／C")
V.cell(12, 1, "舊法說明")
V["B6"] = "=tp_wA*B8+tp_wB*B9+tp_wC*B10"; V["B6"].number_format = "#,##0.0"
V["B7"] = "=B6/px-1"; V["B7"].number_format = "0.0%"
V["B11"] = "=tp_wA"; V["C11"] = "=tp_wB"; V["D11"] = "=tp_wC"
for c in "BCD": V[f"{c}11"].number_format = "0.00"
V["E11"] = "In 頁 tp_wA、tp_wB、tp_wC（Assumed；Andy 可改）"
V["E6"] = "＝ Σ 權重 × 第 3 節規則值隱含價"
V["B12"] = ("P/E 規則值：十年（CY2016–2025 年底＝FY2017–FY2026 會計年度年底）non-GAAP P/E 依 FY2028 循環位置取分位（中段＝中位數、見頂＝25 分位、谷底＝75 分位）"
            " × 各情境 FY2028 non-GAAP EPS（≈CY2027；隱含約 2028-01 的價格，未折現）。歷史倍數含 FY2020–FY2025 低 EPS 期的高倍數（偏高），也含 FY2018–FY2019、FY2023 的低倍數；照算不換倍數。"
            "情境標籤沿用工作單（A 樂觀、B 基準、C 下檔）；本模型 A＝市場層基準顆數，FY2028 三情境 EPS 只差在網通 CPO 情境（約 ±1%），隱含價差異主要來自 C 的循環位置（見頂 25 分位）")
V["B13"] = "=ROUND(tp_wA+tp_wB+tp_wC,6)"; V.cell(13, 1, "  檢查：權重合計（應為 1）")
for rr in range(6, 13):
    for c in range(1, 3): V.cell(rr, c).fill = KEY
V.cell(15, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, 16, ["項目", "A", "B", "C", "說明"])
V.cell(17, 1, "現價（2026-11-20 收盤）"); V["B17"] = "=px"; V["B17"].number_format = "0.00"
V.cell(18, 1, "現價 ÷ FY2026 EPS（實績）")
V.cell(19, 1, "現價 ÷ FY2027 EPS（模型）")
V.cell(20, 1, "現價 ÷ FY2028 EPS（模型）")
V.cell(21, 1, "現價 ÷ FY2029 EPS（模型）")
V.cell(22, 1, "現價 ÷ FY2030 EPS（模型）")
for j, s in enumerate(SC):
    c = "BCD"[j]
    for rr, y in ((18, 2026), (19, 2027), (20, 2028), (21, 2029), (22, 2030)):
        V[f"{c}{rr}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{rr}"].number_format = "0.0"
V.cell(23, 1, "現價 ÷ 共識 FY2027 EPS"); V["B23"] = "=px/cons_eps27"; V["B23"].number_format = "0.0"
V.cell(24, 1, "現價 ÷ 共識 FY2028 EPS"); V["B24"] = "=px/cons_eps28"; V["B24"].number_format = "0.0"
V.cell(25, 1, "近 12 月 non-GAAP P/E（Q4 FY26～Q3 FY27 EPS）"); V["B25"] = "=px/(eps_q4_26+Q!C28+Q!D28+Q!E28)"; V["B25"].number_format = "0.0"
V.cell(26, 1, "近 12 月 GAAP P/E（Trefis，2026-10-16）"); V["B26"] = "=pe_ttm_gaap"; V["B26"].number_format = "0.0"
V["E19"] = "FY2027 為錨點（Q1、Q2 實績＋指引），三情境相同"; V["E20"] = "FY2028 三情境只差在網通 CPO 情境（顆數係數從 CY2028＝FY2029 開始）"
V.cell(28, 1, "2. 循環位置（共用規則 lag 版；FY(t) 對照 CY t−1）").font = BOLD
hdr(V, 29, ["情境", "設備市場見頂年度（CY）", "FY2028 判定", "FY2029 判定", "FY2030 判定", "規則"])
for i, s in enumerate(SC, 30):
    V.cell(i, 1, s); V.cell(i, 2, f"=pk_{s}")
    for j, y in enumerate((2028, 2029, 2030)):
        V.cell(i, 3 + j, "=" + CP.excel_rule_lag(str(y), f"pk_{s}"))
    V.cell(i, 6, "tools/cycle_position.py classify_lag（lag＝1）")
V.cell(34, 1, "3. 規則值隱含股價（美元；約 2028-01，未折現）＝ FY2028 EPS × 依 FY2028 循環位置的規則倍數").font = BOLD
hdr(V, 35, ["情境", "FY2028 EPS", "規則倍數", "隱含股價", "相對現價", "現價 ÷ FY2028 EPS"])
IMP = {}
for j, s in enumerate(SC):
    i = 36 + j
    V.cell(i, 1, s)
    V.cell(i, 2, f"=PL!E{SUMR[(s, 'eps')]}").number_format = "0.00"
    V.cell(i, 3, f'=IF(C{30 + j}="見頂",pe_peak,IF(C{30 + j}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 4, f"=B{i}*C{i}").number_format = "#,##0"
    V.cell(i, 5, f"=D{i}/px-1").number_format = "0%"
    V.cell(i, 6, f"=px/B{i}").number_format = "0.0"
    for c in range(1, 7): V.cell(i, c).fill = KEY
    IMP[s] = i
V["B8"] = f"=D{IMP['A']}"; V["B9"] = f"=D{IMP['B']}"; V["B10"] = f"=D{IMP['C']}"
for rr in (8, 9, 10): V[f"B{rr}"].number_format = "#,##0.0"
V.cell(40, 1, "4. What must be true：2027-10 價格 ＝ 現價 ×（1＋報酬）所需的倍數（÷ FY2028 EPS；約一年後的價格看當時進行中的會計年度）").font = BOLD
hdr(V, 41, ["2027-10 價格 ÷ 現價", "所需倍數（÷ FY2028 EPS，A）", "所需倍數（÷ FY2029 EPS，A）", "所需倍數（÷ FY2029 EPS，C）", "對照：十年 P/E 中位數"])
vr = 42
for x in (1.0, 1.1, 1.21, 1.5, 2.0):
    V.cell(vr, 1, x).font = BLUE; V.cell(vr, 1).number_format = "0.00"
    V.cell(vr, 2, f"=px*A{vr}/PL!E{SUMR[('A', 'eps')]}").number_format = "0.0"
    V.cell(vr, 3, f"=px*A{vr}/PL!F{SUMR[('A', 'eps')]}").number_format = "0.0"
    V.cell(vr, 4, f"=px*A{vr}/PL!F{SUMR[('C', 'eps')]}").number_format = "0.0"
    V.cell(vr, 5, "=pe_mid").number_format = "0.0"
    vr += 1
V.cell(vr, 1, "讀法：1.00＝價格不變、1.21＝一年約 21%。所需倍數低於歷史中位數時，現價相對便宜；FY2029 欄反映 B、C 情境的顆數下修。")
WMT = vr
# 5. 十年倍數計算明細（輸入）
V.cell(50, 1, "5. 十年 P/E 計算明細：會計年度年底股價 ÷ 該年度 non-GAAP 稀釋 EPS（GAAP EPS 多年為負，不適用）").font = BOLD
hdr(V, 51, ["年底（CY）", "會計年度", "non-GAAP EPS", "1 月月底收盤（digrin，未調整）", "1 月 31 日股價（Macrotrends，含息調整）", "GAAP EPS（對照）", "來源"])
HIST = [("2016", "FY2017", 0.66, 14.87, 13.98, 0.04), ("2017", "FY2018", 1.19, 23.33, 22.24, 1.02), ("2018", "FY2019", 1.19, 18.53, 17.89, -0.30),
        ("2019", "FY2020", 0.66, 24.04, 23.45, 2.34), ("2020", "FY2021", 0.92, 51.46, 50.55, -0.41), ("2021", "FY2022", 1.57, 71.40, 70.41, -0.53),
        ("2022", "FY2023", 2.12, 43.15, 42.77, -0.19), ("2023", "FY2024", 1.51, 67.70, 67.42, -1.08), ("2024", "FY2025", 1.57, 112.86, 112.73, -1.02),
        ("2025", "FY2026", 2.84, 78.92, None, 3.07)]
HROW = {}
for i, (yy, fy, e, p1, p2, eg) in enumerate(HIST):
    rw = 52 + i; HROW[yy] = rw
    V.cell(rw, 1, yy); V.cell(rw, 2, fy)
    for col, v in ((3, e), (4, p1), (5, p2), (6, eg)):
        if v is not None:
            V.cell(rw, col, v).font = BLUE; V.cell(rw, col).number_format = "0.00"
    V.cell(rw, 7, "EPS：各年第四季 8-K 新聞稿（SEC EDGAR；FY2017–FY2019 為持續營業部門）" if i == 0 else ("Macrotrends 2026 年資料未找到" if yy == "2025" else ""))
V.cell(62, 1, "來源：EPS＝Marvell 8-K（FY2018 稿含 FY2017；FY2019 稿；FY2020 稿；FY2022 稿含 FY2021；FY2024 稿含 FY2023；FY2025、FY2026 為 Q4 FY26 稿）。股價：digrin.com（月資料，1 月；FY2018 年底實為 2018-02-03、FY2024 為 2024-02-03，取 1 月近似）；Macrotrends 1 月 31 日（含息調整，Interested-party 資料商）").font = Font(italic=True)
vals1 = [f"=D{{r}}/C{HROW[str(y)]}".replace("{{r}}", "{r}") for y in range(2016, 2026)]
vals1 = [f"=D{HROW[str(y)]}/C{HROW[str(y)]}" for y in range(2016, 2026)]
vals2 = [f"=E{HROW[str(y)]}/C{HROW[str(y)]}" if y < 2025 else None for y in range(2016, 2026)]
block_end = VR.add_rule_block(V, 65, [{"id": "P/E", "name": "P/E（non-GAAP）", "sources": [
    {"label": "digrin 1 月收盤 ÷ non-GAAP EPS", "vals": vals1, "tag": "Derived（股價：digrin，Interested-party 資料商；EPS：公司 Verified）"},
    {"label": "Macrotrends 1 月 31 日 ÷ non-GAAP EPS", "vals": vals2, "tag": "Derived（股價含息調整，略低；2025 未找到）"}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2028 EPS（A）", "basis": f"=PL!E{SUMR[('A', 'eps')]}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2028 EPS（A）", "basis": f"=PL!E{SUMR[('A', 'eps')]}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2028 EPS（A）", "basis": f"=PL!E{SUMR[('A', 'eps')]}"}]}],
    "0.00", "規則（Andy 2026-10-13）：合理倍數＝2016–2025 年底 P/E 依循環位置取分位。Marvell 會計年度 1 月底結束，CY(t) 年底對應 FY(t＋1) 年底（約一個月差）；GAAP P/E 多年為負（Macrotrends GAAP：2016 年 349.6x、2017 年 21.6x、2019 年 10.0x，其餘為負），改用 non-GAAP 自算兩序列（股價來源不同）。")
rule_rows = [rw for rw in range(65, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")
V.column_dimensions["A"].width = 58
for c in "BCDEFG": V.column_dimensions[c].width = 18
V.column_dimensions["E"].width = 40; V.column_dimensions["G"].width = 60

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A；k_x、k_o、m_core 在每個案例內依 FY2027 錨點重算，FY2027 恆等於錨點）：對 FY2028、FY2029 的營收、資料中心、毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
hdr(SE, 3, ["案例", "設定", "FY2028 營收", "FY2028 資料中心", "FY2028 毛利率", "FY2028 EPS", "FY2028 EPS 相對基準", "FY2029 營收", "FY2029 資料中心", "FY2029 毛利率", "FY2029 EPS", "FY2029 EPS 相對基準"])
cases = [("XPU 顆數係數 ×0.8", "CY2027 起 Marvell XPU 顆數 ×0.8", dict(uf="uk_lo")), ("XPU 顆數係數 ×1.2", "×1.2", dict(uf="uk_hi")),
         ("其他 ASIC 份額 −3pt", "CY2027 起 Marvell 占其他 ASIC −3 個百分點", dict(sho="(-0.03)")), ("其他 ASIC 份額 +6pt", "+6 個百分點（Maia 放量較快）", dict(sho="0.06")),
         ("Trainium 份額 −5pt", "CY2027 起 −5 個百分點", dict(sht="(-0.05)")), ("TPU 份額 +5pt", "CY2027 起 +5 個百分點（Google 案提前）", dict(shp="0.05")),
         ("核心售價 ×0.8", "CY2027 起 XPU 核心售價 ×0.8", dict(pfc="pfc_lo")), ("核心售價 ×1.2", "×1.2", dict(pfc="pfc_hi")),
         ("HBM 代購比例 低", "代購比例取低值（k_x、m_core 重算）", dict(fh="f_hbm_lo")), ("HBM 代購比例 高", "代購比例取高值", dict(fh="f_hbm_hi")),
         ("光晶片組份額 −10pt", "CY2027 起 Marvell 占光晶片組 −10 個百分點", dict(shd="(-0.10)")), ("光晶片組份額 +5pt", "+5 個百分點", dict(shd="0.05")),
         ("每模組晶片組 ×0.8", "CY2027 起每模組光晶片組金額 ×0.8", dict(dspf="0.8")), ("線性直驅 +10pt", "CY2027 起 LPO 占比 +10 個百分點", dict(lpoa="0.10")),
         ("光互連 ×1.2", "CY2027 起 Marvell AI 光晶片組 ×1.2", dict(of="of_hi")),
         ("XPU attach FY2028 低", "FY2028 $0.6B", dict(a28="att28_lo")), ("XPU attach FY2028 高", "FY2028 $1.4B", dict(a28="att28_hi")),
         ("交換器 FY2028 年增 低", "+40%", dict(gsw28="g_sw28_lo")), ("通訊與其他 FY2028 −5%", "低值", dict(gco28="g_co28_lo")),
         ("營業費用率 +2pt", "營業費用額外 +2% × 營收", dict(opxa="opx_adj_hi"))]
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    for c, key, y, fmt in (("C", "rev", 2028, "#,##0.0"), ("D", "dc", 2028, "#,##0.0"), ("E", "gm", 2028, "0.0%"), ("F", "eps", 2028, "0.00"),
                           ("H", "rev", 2029, "#,##0.0"), ("I", "dc", 2029, "#,##0.0"), ("J", "gm", 2029, "0.0%"), ("K", "eps", 2029, "0.00")):
        SE[f"{c}{i}"] = f"={pre}{FC[y]}{R[key]}"; SE[f"{c}{i}"].number_format = fmt
    SE[f"G{i}"] = f"=F{i}/F$4-1"; SE[f"L{i}"] = f"=K{i}/K$4-1"
    for c in "GL": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"], "PL!")
base_row = 40; SB = {}
for nm, setting, ov in cases:
    SB[nm] = engine(SE, base_row, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
    base_row = SB[nm]["end"] + 2
for n, (nm, setting, ov) in enumerate(cases):
    put_case(5 + n, nm, setting, SB[nm], "")
nn = 5 + len(cases)
put_case(nn, "顆數情境 B", "CY2028 ×0.8、CY2029 ×0.85；記憶體 B 路徑；CPO 情境 B", PB["B"], "PL!")
put_case(nn + 1, "顆數情境 C", "CY2028–29 ×0.6；記憶體 C 路徑；CPO 情境 C", PB["C"], "PL!")
assert nn + 3 < 40
SENS_N = len(cases)
SE.cell(nn + 3, 1, "讀法：FY2028 三情境只差在網通 CPO 情境（A 替代快、C 慢）；顆數情境 B、C 的差異從 FY2029（CY2028）起。k_x、k_o 隨案例重算，所以 HBM 代購比例只改變營收組合與毛利率，不改 FY2027 水準。")
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 56
for c in "CDEFGHIJKL": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 公司展望、投資人日目標、共識。只作事後對照，不為對上數字而調參數。公司 FY2028 起的展望（營收 $22B 以上、資料中心年增約 100%、FY2029 客製 >$12B）為 Interested-party，不用於校準"
hdr(RC, 3, ["項目", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "對照來源", "說明"])
rr_ = 4
def rec(label, ref, getter, src, note="", fmt="#,##0.0", pt=False, gap=True):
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
RC.cell(rr_, 1, "A. 營收 vs 公司展望（Interested-party；FY2028 起校準未使用）").font = BOLD; rr_ += 1
rec("FY2027 營收 vs 公司展望（前三季實績＋Q4 指引）", "=co_rev27", pl("rev", 2027), "公司（Q3 FY27 新聞稿）", "錨點：恆等")
rec("FY2028 營收 vs 公司展望 22", "=co_rev28", pl("rev", 2028), "Q3 FY27 法說（二手）", "公司展望一年內上修六次（$13B → $22B 以上）")
rec("FY2028 資料中心 vs 公司展望（年增約 100%）", "=co_dc28", pl("dc", 2028), "Q3 FY27 法說（二手）", "FY2027 資料中心約 10.05 × 2")
rec("FY2028 客製 vs 「至少倍增」（FY2027 錨點 × 2）", "=2*a27_cus", pl("cus", 2028), "公司（Q2、Q3 FY27 法說）", "")
rec("FY2029 客製 vs 公司展望 >12", "=co_cus29", pl("cus", 2029), "投資人日（二手）", "含 Google 認股權證案的機率加權部分")
rec("FY2028 EPS vs 公司 12 月說法「接近 $9」", "=co_eps28", pl("eps", 2028), "Q3 FY27 法說（二手）", "", fmt="0.00")
RC.cell(rr_, 1, "B. What must be true：要達到 FY2028 營收 $22B，非通訊部分需要是模型資料中心的幾倍").font = BOLD; rr_ += 1
rec("FY2028：所需資料中心倍數（＝(22 − 模型通訊) ÷ 模型資料中心）", None, lambda s: f"=(co_rev28-PL!E{PB[s]['co']})/PL!E{PB[s]['dc']}", "—", "倍數 >1＝公司展望需要比市場層更多的 Marvell 出貨", fmt="0.00")
rec("FY2028：差額（US$B）", None, lambda s: f"=co_rev28-PL!E{PB[s]['rev']}", "—", "若全由客製補上，所需客製 ÷ 模型客製見下一列")
rec("FY2028：所需客製倍數（差額全由客製補）", None, lambda s: f"=(co_rev28-PL!E{PB[s]['rev']}+PL!E{PB[s]['cus']})/PL!E{PB[s]['cus']}", "—", "", fmt="0.00")
RC.cell(rr_, 1, "C. 共識（校準未使用）").font = BOLD; rr_ += 1
rec("FY2027 營收 vs 共識", "=cons_rev27", pl("rev", 2027), "StockAnalysis", "錨點")
rec("FY2027 EPS vs 共識", "=cons_eps27", pl("eps", 2027), "StockAnalysis", "錨點（Q4 依全年展望與 In 頁假設）", fmt="0.00")
rec("FY2028 營收 vs 共識", "=cons_rev28", pl("rev", 2028), "StockAnalysis", "")
rec("FY2028 EPS vs 共識", "=cons_eps28", pl("eps", 2028), "StockAnalysis", "差距主要來自營收（共識已接近公司 $22B）", fmt="0.00")
rec("FY2028 共識隱含毛利率（EPS × 股數 ÷（1−稅）＋利息＋營業費用，÷ 共識營收）", "=(cons_eps28*PL!E" + str(PB['A']['sh']) + "/(1-tx_f)+int_f+PL!E" + str(PB['A']['opx']) + ")/cons_rev28", pl("gm", 2028), "推導（共識無毛利率）", "以模型營業費用估算", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "D. 產品線（FY2027 錨點拆分的一致性）").font = BOLD; rr_ += 1
rec("FY2027 光互連年增 vs 公司「scale-out 約倍增」", "=co_icg27", lambda s: "=Q!G14", "公司（Q3 FY27 法說，二手）", "光互連為資料中心差額；差額含 scale-up 光學、相干 DSP（公司說法只指 scale-out）", fmt="0.0%", pt=True)
rec("FY2027 資料中心年增 vs 公司接近 65%", "=co_dcg27", lambda s: "=Q!B35", "公司（Q3 FY27 法說）", "錨點恆等", fmt="0.0%", pt=True)
rec("CY2026 Marvell 光互連 ÷ 光晶片組市場", None, lambda s: f"=Units!C{SPEC[('o', 'shr')]}", "—", "含相干與 k_o；>100% 表示市場層光模組金額偏低或光互連含 AI 後端以外", fmt="0.0%")
rec("CY2026 光模組：本專案 vs LightCounting 26", "=rep_opt26", lambda s: "=plug_26", "markets/network；LightCounting（含 scale-up）", "")
rec("FY2028 客製 ÷ 資料中心", None, lambda s: f"=PL!E{PB[s]['cus']}/PL!E{PB[s]['dc']}", "—", "投資人日：FY2031 客製約 $30B ÷ 營收約 $80B", fmt="0.0%")
RC.cell(rr_, 1, "E. 校準").font = BOLD; rr_ += 1
rec("k_x（XPU 校準係數）", None, lambda s: f"=PL!D{PB[s]['kx']}", "FY2027 錨點 ÷ 未校準", "接近 1＝市場層顆數 × 份額 × Broadcom 模型單價與公司客製營收一致", fmt="0.000")
rec("k_o（光互連校準係數）", None, lambda s: f"=PL!D{PB[s]['ko']}", "（錨點光互連 − 相干）÷ 未校準", "高於 1：光互連包含 AI 後端可插拔以外的產品，或市場層光學偏低", fmt="0.000")
rec("m_core（XPU 核心毛利率，Derived）", None, lambda s: f"=PL!D{PB[s]['mc']}", "FY2027 毛利殘差", "客製毛利率低於公司平均（公司說法：客製稀釋毛利率；二手）", fmt="0.0%")
rec("FY2028 毛利率 vs FY2027 錨點（百分點）", "=a27_gp/a27_rev", pl("gm", 2028), "錨點", "公司（Q3 FY27 法說）：FY2028 non-GAAP 毛利率 59%–60%，年初在上緣", fmt="0.0%", pt=True)
rec("FY2030 毛利率 vs 公司 FY2031 目標 56–59% 中點", "=co_gm31", pl("gm", 2030), "投資人日（二手）", "模型偏低主要來自代購 HBM（Broadcom 模型的代購比例 0.6）；代購比例低時見 Sens", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "F. 預留").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "R4 產業部署路徑（markets/deploy_path/，尚未建立）：上線後以 Marvell 客製營收 ÷ 部署 GW 對照 Tokenomics 非 NVIDIA 加速器比例"); RC.cell(rr_, 10, "預留列：本版無數值"); rr_ += 1
RC.column_dimensions["A"].width = 80
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 40; RC.column_dimensions["J"].width = 70

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文＝Marvell 8-K 新聞稿，已逐份抓取；法說與投資人日內容只經二手轉述）"; SO["A1"].font = BOLD
srcs = [("公司：Q4 與 FY2026 新聞稿（8-K）", Q4PR), ("公司：Q1 FY27 新聞稿（8-K）", Q1PR), ("公司：Q2 FY27 新聞稿", Q2PR), ("公司：Q3 FY27 新聞稿（含 Q4 指引、九個月合計、Lumentum 交易更新）", Q3PR),
        ("公司：Q3 FY26 新聞稿（舊五類終端市場拆分）", Q3PR26),
        ("公司：歷年第四季新聞稿（non-GAAP EPS：FY2017–FY2025）", EDG + "000183563224000004/q424_8kx232024ex-991.htm；" + EDG + "000183563222000006/q422_8kx1292022ex-991.htm；https://www.sec.gov/Archives/edgar/data/1058057/000105805720000007/q4208k212020ex-991.htm；https://investor.marvell.com/sec-filings/all-sec-filings/content/0001058057-19-000007/q419_8kx222019ex-991.htm；https://investor.marvell.com/sec-filings/all-sec-filings/content/0001058057-18-000003/q418_8kx232018ex-991.htm"),
        ("二手：Q2 FY27 法說逐字稿（FY2027 $12B、FY2028 $18B、資料中心 +60%、客製 FY2028 倍增）", "https://singjupost.com/transcript-marvell-tech-mrvl-q2-fy27-earnings-call-conference/"),
        ("二手：Q3 FY27 法說逐字稿（Q4 指引、FY2027 資料中心接近 +65%、FY2028 營收超過 $22B、EPS 接近 $9、交換器、Lumentum）", "https://singjupost.com/marvell-technology-q3-fy2027-earnings-call-transcript/；https://futurumgroup.com/insights/marvell-q3-fy-2027-optical-demand-lifts-fy28-outlook-past-22b/"),
        ("二手：Q4 FY26 法說逐字稿（客製 $1.5B、交換器、AEC、XPU attach）", "https://www.roic.ai/quote/MRVL/transcripts/2026-year/4-quarter"),
        ("二手：Futurum Q1 FY27 摘要（光互連 >70%）", "https://futurumgroup.com/insights/marvell-q1-fy-2027-raises-full-year-outlook-on-ai-data-center-demand/"),
        ("二手：Zacks Q2 FY27 摘要", "https://www.zacks.com/stock/news/2981826/mrvl-q2-earnings-beat-on-data-center-strength-outlook-raised"),
        ("二手：投資人日（Futurum、Benzinga、Stocktwits）", "https://futurumgroup.com/?p=96506；https://www.benzinga.com/node/62198187；https://stocktwits.com/news-articles/markets/equity/marvell-investor-day-mrvl-stock-rockets-as-firm-lays-out-path-to-up-to-90-b-in-annual-revenue-by-fiscal-2031/cZDtJMyRBlE"),
        ("二手：Dolphin Research（Trainium 3 主供應商為世芯）", "https://longportapp.cn/topics/39096551"),
        ("二手：Motley Fool／Webull（Maia 由 Marvell 設計、Maia 300 多 GW）", "https://www.webull.com/news/15757166587814912"),
        ("二手：LightCounting PAM4 與相干 DSP 摘要（2026-04）", "https://lightcounting.com/newsletter/en/february-2026-pam4-and-coherent-dsps-updated-april-2026-381"),
        ("二手：StockAnalysis 共識與現價（2026-10-23）", "https://stockanalysis.com/stocks/mrvl/forecast/"),
        ("二手：Trefis（近 12 月 P/E、股價回落、下次財報約 2026-11-30）", "https://www.trefis.com/articles/619152/what-just-happened-to-marvell-stock/2026-10-19"),
        ("二手：digrin 月股價；Macrotrends P/E 與股價", "https://www.digrin.com/stocks/detail/MRVL/price；https://www.macrotrends.net/stocks/charts/MRVL/marvell-technology/pe-ratio"),
        ("市場層：markets/memory/market.py（UNITS）；tsmc、markets/network、avgo 成品（本 repo，唯讀）", ""),
        ("待補（人工）：客製各客戶營收；光互連實際金額；光 DSP 份額（LightCounting 付費）；HBM 代購比例；前瞻 P/E 十年歷史", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 80; SO.column_dimensions["B"].width = 140

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("Marvell（MRVL）收支與估值模型 v0.2.2（AI 半導體 Project：運算層，客製 ASIC＋光互連 DSP＋交換器）　2026-10-26", True),
 ("版本：v0.1（初版）。樣板 avgo/；ASIC 每顆規格（核心售價、HBM 代購）讀 Broadcom 模型（本專案權威），本模型只加 Marvell 份額與光晶片組。本版未做先驗。", False),
 ("模型命題：Marvell 的資料中心營收＝客製 XPU（市場層 ASIC 顆數 × Marvell 份額 × 每顆售價）＋光互連（AI 光模組數 × 每模組晶片組金額 × 份額）＋交換器與其他；公司一年內把 FY2028 營收展望從 $13B 上修到 $20B，市場層顆數推得出多少？", False),
 ("核心問題：以市場層顆數與光模組市場往前推，Marvell FY2028 營收與 EPS 離公司 $22B 展望與共識有多遠；差距要靠哪條產品線補上，現價隱含多少。", False), ("", False),
 ("會計年度：FY(t)＝t−1 年 2 月～t 年 1 月底，FY(t) 直接取 CY(t−1)（與 NVIDIA 相同；不跨年加權）。FY2026A 實績；FY2027 錨點；預測 FY2028–FY2030（≈CY2027–29）。口徑：公司 non-GAAP（排除股票薪酬、攤銷、重組）。下次財報：Q3 FY27 約 2026-11-30～12 月初。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("客製 XPU：Trainium、其他 ASIC（Maia 等）、Google TPU 的市場層顆數（markets/memory × 情境係數）× Marvell 份額（Assumed）×（核心售價＋代購比例 × HBM 金額；Broadcom 模型規格）× k_x（FY2027 校準）＋ XPU attach。", False),
 ("光互連：markets/network 的 AI 後端可插拔光模組金額 ÷ 平均單價 ＝ 模組數 ×（1 − 線性直驅）× 每模組晶片組金額 × Marvell 份額 × k_o ＋ 相干 DSP／DCI。交換器、AEC／retimer、儲存：公司說法 × Assumed 成長；通訊與其他：FY2027 錨點 × 低個位數成長。", False),
 ("毛利率：光互連、其他資料中心、attach、通訊、代購 HBM 各用 Assumed 毛利率；XPU 核心毛利率 m_core 為 FY2027 殘差（Derived）。營業費用彈性 0.5（公司說法）、稅率 13%（公司說法）。", False),
 ("校準：FY2027 ＝ Q1、Q2、Q3 實績＋Q4 指引中點（全年約 $12.2B；資料中心年增接近 65%）。不用共識、不用公司 FY2028 起的展望（只在 Recon 對帳）。", False),
 ("估值：目標價＝三情境規則值隱含價的加權（A 0.3、B 0.5、C 0.2；Andy 可改）；規則值＝十年 non-GAAP P/E 依 FY2028 循環位置取分位 × FY2028 EPS。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司原文＝SEC EDGAR 8-K；法說與投資人日內容只經二手轉述（標二手）。", False),
 ("已知限制：(1) k_x、k_o 是顆數、份額、單價的合併係數，無法分開識別；(2) Marvell 各平台份額、光晶片組份額與每模組金額皆為 Assumed；(3) 光互連 FY2027 錨點為資料中心差額，產品線拆分取公司口頭說法；(4) Google 認股權證案的平台未知（暫放 TPU）；(5) FY↔CY 近似；(6) 十年倍數含 FY2020–FY2025 低 EPS 期的高倍數；(7) R4 產業部署路徑未建（Recon 預留列）。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

# ---------------- v0.2：三情境延伸到 FY2032、Val 第 0 節（DCF 與 Comparable 加權）、Sens 目標價參數 ----------------
XH, XR, XC = TP.extend_pl(PL, PB, FC, FYS, 2030, {"rev": "rev", "ni": "ni", "sh": "sh", "eps": "eps"}, "US$",
    "三情境延伸到 FY2032（v0.2；FY2026A–FY2030 引用上方推導區塊，FY2031 起為收斂法，非驅動因子推導；收斂年度為橘底）",
    "上游市場層（markets/*、台積電顆數）只到 CY2029＝FY2030；FY2031 起：營收年增由 FY2030 年增線性收斂到 FY2032 的長期成長（A＝tp_g＋tp_gd、B＝tp_g、C＝tp_g−tp_gd），"
    "淨利率由 FY2030 線性收斂到中段利潤率（A＝FY2030、B＝FY2030 與 C 目標的中點、C＝FY2030 × nm10_k；同口徑十年平均未找到），股數沿用 FY2030 年變動")
_h = next(r for r in range(1, V.max_row + 1) if V.cell(r, 1).value == "P/E（non-GAAP）：十年歷史倍數")
TPL, TPN = TP.add_tp_section(wb, V,
    eps={s: [f"PL!{XC[y]}{XR[(s, 'eps')]}" for y in range(2027, 2033)] for s in SC}, e_mon=1,
    fwd={s: [(f"PL!{XC[2028]}{XR[(s, 'eps')]}", "1/12"), (f"PL!{XC[2029]}{XR[(s, 'eps')]}", "11/12")] for s in SC},
    fwd_note="目標時點 2027 年 12 月下旬（同 DCF）的未來 12 個月＝2028 年 1–12 月；會計年度 FY(t)＝t−1 年 2 月～t 年 1 月 → 1/12 × FY2028＋11/12 × FY2029（前版以 2027-10 底為準，用 3/12、9/12）",
    peers=[("Broadcom", "AVGO", 17.50, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 18.74（2026-10-30 頁面，價格 326.08）→ 前瞻 EPS 17.4；P/E＝v0.3.6 倍數 19.95（2026-11-13 收盤基準；其前為 2026-11-05 基準，v0.3.5）× Yahoo Finance 日線收盤 2026-11-20 304.41 ÷ 2026-11-13 收盤 347.01（共識 EPS 不變；工作單 px1120；closes_20261109_20261120.csv）", "Interested-party（資料商彙整賣方預估）"),
           ("NVIDIA", "NVDA", 10.38, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 16.92（2026-10-30 頁面，價格 204.64）→ 前瞻 EPS 12.09；P/E＝v0.3.6 倍數 13.47（2026-11-13 收盤基準；其前為 2026-11-05 基準，v0.3.5）× Yahoo Finance 日線收盤 2026-11-20 125.53 ÷ 2026-11-13 收盤 162.85（共識 EPS 不變；工作單 px1120；closes_20261109_20261120.csv）", "Interested-party（資料商彙整賣方預估）"),
           ("AMD", "AMD", 37.90, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 45.09（2026-10-30 頁面，價格 504.8）→ 前瞻 EPS 11.2；P/E＝v0.3.6 倍數 47.70（2026-11-13 收盤基準；其前為 2026-11-05 基準，v0.3.5）× Yahoo Finance 日線收盤 2026-11-20 424.39 ÷ 2026-11-13 收盤 534.06（共識 EPS 不變；工作單 px1120；closes_20261109_20261120.csv）", "Interested-party（資料商彙整賣方預估）"),
           ("Astera Labs", "ALAB", 32.11, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 47.95（2026-10-27 頁面，價格 269.24）→ 前瞻 EPS 5.615；P/E＝v0.3.6 倍數 39.50（2026-11-13 收盤基準；其前為 2026-11-05 基準，v0.3.5）× Yahoo Finance 日線收盤 2026-11-20 180.35 ÷ 2026-11-13 收盤 221.83（共識 EPS 不變；工作單 px1120；closes_20261109_20261120.csv）", "Interested-party（資料商彙整賣方預估）"),
           ("Credo", "CRDO", 13.69, "2026-11-20", "stockanalysis.com 統計頁 Forward PE 20.7（2026-10-30 頁面，價格 150.99）→ 前瞻 EPS 7.294；P/E＝v0.3.6 倍數 18.03（2026-11-13 收盤基準；其前為 2026-11-05 基準，v0.3.5）× Yahoo Finance 日線收盤 2026-11-20 99.86 ÷ 2026-11-13 收盤 131.51（共識 EPS 不變；工作單 px1120；closes_20261109_20261120.csv）", "Interested-party（資料商彙整賣方預估）")],
    peer_note="券商常用的客製 ASIC 與 AI 互連同業（Broadcom 為直接競爭者；Astera Labs、Credo 為互連）；不含 A 股（Andy 11:53）。前瞻 P/E 口徑為資料商的未來 12 個月共識 EPS，各家 GAAP／non-GAAP 口徑不一",
    cons_tp="cons_tp", cons_note="stockanalysis.com：42 位分析師平均目標價（2026-12-10 頁面）；Interested-party",
    cons_fwd="cons_eps28", cons_fwd_note="共識 FY2028 non-GAAP EPS（In 頁 cons_eps28；FY2029 共識未找到，故 EPS 因素以 FY2028 同年度比較：B＝情境加權 FY2028 EPS ÷ 共識 − 1）",
    ours=lambda L: f"(tp_wA*PL!{XC[2028]}{XR[('A', 'eps')]}+tp_wB*PL!{XC[2028]}{XR[('B', 'eps')]}+tp_wC*PL!{XC[2028]}{XR[('C', 'eps')]})",
    eps28={s: f"PL!{XC[2028]}{XR[(s, 'eps')]}" for s in SC}, hist=f"B{_h + 2}:B{_h + 11}", fmt="#,##0.00",
    method="DCF（v0.3 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加；EBIT＝non-GAAP 營業利益 − 股票薪酬（股權報酬視為費用；併購無形資產攤銷不計，折舊也不含該攤銷），以 WACC 折現到 2026 年底（期中慣例），"
           "終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)、RONIC＝WACC；EV 加淨現金 ÷ 稀釋股數，以 ke 推到 12 個月後並扣除期間股利（DCF 頁、tools/fcff_dcf.py）；舊法說明：FY2027 只計 2027-01 一個月，FY2032 後永續。"
           "Comparable：Broadcom、NVIDIA、AMD、Astera Labs、Credo 前瞻 P/E 中位數 × 12 個月後前瞻 EPS。偏誤方向：non-GAAP EPS 排除股票薪酬與攤銷（偏高）；C 情境 FY2031 起淨利率收斂到 FY2030 × 0.8（Assumed）；"
           "歷史分位用十年 non-GAAP 落後 P/E（含低 EPS 期高倍數）；β 取自算產業 β（US 半導體同業 13 家無槓桿 β 中位數 Blume 調整 1.884）以本公司市值 D/E 重新加槓桿（Andy 2026-11-05 22:55）；DCF 對 WACC 與股票薪酬口徑敏感（Sens 頁）。")
# ---------------- v0.3：標準版 DCF（FCFF＋WACC）——DCF 明細頁＋Val 0.1 節摘要（取代 v0.2 股東現金流法；tools/fcff_dcf.py） ----------------
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = "DCF — 標準版（v0.3）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py"
DCFW["A2"] = ("EBIT＝non-GAAP 營業利益 − 股票薪酬（sbc_rev × 營收）：FY2027–FY2030 營業利益取 PL 推導區塊；FY2031–FY2032（PL 延伸表只有淨利）由淨利還原：淨利 ÷（1 − tx_f）＋利息與其他淨損 int_f（與 PL 同一稅率、同一口徑）。"
              "併購無形資產攤銷為非現金且已排除於 non-GAAP，故折舊只取不含該攤銷的折舊攤銷（fc_da）。利息與其他收益不進 NOPAT，現金與投資另在評價時加入。資本支出、折舊、營運資金比例見 In 頁 M2 節。")
FY_X = list(range(2027, 2033))
def _ebit(s_, y):
    oi = f"PL!{FC[y]}{PB[s_]['oi']}" if y <= 2030 else f"(PL!{XC[y]}{XR[(s_, 'ni')]}/(1-tx_f)+int_f)"
    return f"={oi}-sbc_rev*PL!{XC[y]}{XR[(s_, 'rev')]}"
def _tax(s_, y):
    return f"PL!{FC[y]}{PB[s_]['etr']}" if y <= 2030 else "tx_f"
DPATHS = [dict(name=s, label=f"情境 {s}（{ {'A': '樂觀', 'B': '基準', 'C': '保守'}[s] }）", rev={y: f"PL!{XC[y]}{XR[(s, 'rev')]}" for y in FY_X}, rev0=f"PL!{XC[2026]}{XR[(s, 'rev')]}",
              ebit={y: _ebit(s, y) for y in FY_X}, tax={y: _tax(s, y) for y in FY_X}, ebit_note="non-GAAP 營業利益 − sbc_rev × 營收；FY2031 起營業利益＝淨利 ÷（1 − tx_f）＋int_f") for s in SC]
RD_ = FD.write_detail(DCFW, 4, DPATHS, FY_X, 1 / 12, title="三情境 FCFF 明細（US$B；FY2027＝2026-02～2027-01，評價日後只計 2027-01）", stub=True)
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs="3.922-4.9647-0.0352-(0.0618+0.2698)+(0.0292+0.2737)",
                             nc_note="2026-10-31 資產負債表（US$B；Q3 FY27 新聞稿與 SEC XBRL）：現金 3.922 − 長期債務帳面 4.9647 − 未攤銷折價與發行成本 0.0352（＝本金 4.9999 − 帳面） − 營業租賃 0.3316（Q3 FY27 10-Q：流動 0.0618＋非流動 0.2698）＋權益投資 0.3029（10-Q：上市 0.0292＋非上市 0.2737，Other non-current assets；v0.4.1）") + 1
DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13
_r1, _r2 = TPL["eps_h"] - 2, TPL["dcf"]            # 舊 0.1 節（標題列～DCF 目標價列）整段改寫；列數不變，0.2、0.3 節位置不動
assert V.cell(_r1, 1).value.startswith("0.1 DCF"), V.cell(_r1, 1).value
for _rr in range(_r1, _r2 + 1):
    for _cc in range(1, 8):
        V.cell(_rr, _cc).value = None; V.cell(_rr, _cc).fill = PatternFill(); V.cell(_rr, _cc).font = Font()
assert _r2 - _r1 + 1 >= FD.summary_rows(stub=True)
SDCF = FD.write_summary(wb, V, _r1, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；明細見 DCF 頁）", beta_note="自算產業 β 重新加槓桿")   # 第二輪修正：模組 v2 beta_note（取代覆寫說明格）
for _k in [k for k in TPL if k.startswith(("eps", "cf")) or k in ("po", "tv", "h1")]:
    del TPL[_k]
TPL.update(dcf=SDCF["dcf"], dcfv=SDCF["v12"], tvsh=SDCF["tvsh"])
V.cell(TPL["tp"], 2).value = f"=tp_w_dcf*B{SDCF['dcf']}+(1-tp_w_dcf)*B{TPL['comp']}"
V.cell(TPL["band"], 2).value = f"=D{SDCF['v12']}"; V.cell(TPL["band"], 3).value = f"=B{SDCF['v12']}"
V.cell(TPL["band"], 5).value = "B＝C 情境 DCF 價值、C＝A 情境 DCF 價值（皆已推到 12 個月後）"
_SENS_TP = SE.max_row + 3   # v0.3：標準版目標價參數表（13 列）放在案例區塊之後（第 nn＋5 列到第 40 列之間放不下）
_tvs = FD.write_sens(SE, _SENS_TP, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${TPL['comp']}", base_ref=f"Val!$B${TPL['tp']}", beta_du="beta_du")   # β＝β_u ∓ beta_du 重新加槓桿
TP.dump_rowmap(TPL, TPN, XH, XR, XC, nn + 5)
TP.yellow_inputs(IN)
FD.yellow(IN, FD.JUDG + ("beta_u",))
RD.cell(len(lines) + 1, 1, "v0.2（2026-10-25）：(1) 目標價改為 DCF 與 Comparable 加權（Val 頁最前面「0. 目標價」：0.1 DCF 股東權益現金流、0.2 Comparable 同業前瞻 P/E、0.3 結論；Val 既有內容整體下移，公式一併改寫）；"
        "v0.1 的「0. 目標價與上檔空間」改名「舊法：規則值情境加權（參考）」保留。(2) PL 頁末新增三情境延伸到 FY2032：FY2031 起為收斂法，非驅動因子推導（上游市場層只到 CY2029＝FY2030）。"
        "(3) 現價維持 2026-10-23 收盤 228.51（補第二來源 digrin）。(4) In 頁 J 節新增目標價參數（黃底，Andy 可改）；Sens 頁新增 tp_r、tp_g、tp_w_dcf 對加權目標價的影響。FY2026–FY2030 既有數字不變。")
RD.cell(len(lines) + 2, 1, "情境對應（v0.2 延伸期）：A＝順利（市場層基準顆數）、B＝平平（CY2028 ×0.8、CY2029 ×0.85）、C＝不如預期（CY2028–29 ×0.6）；網通 CPO 情境同字母（A 替代快、C 慢）；FY2028 三情境只差在 CPO 情境，顆數情境差從 FY2029（CY2028）起。本版未做先驗，無 Andy 合理 P/E 對照。")


# ---------------- v0.2.1：上檔空間級距、投資建議、重點觀察（Andy 2026-10-25 14:00、14:17）；各頁只在現有最後一列之後追加，不位移既有列 ----------------
_up = next(r for r in range(1, V.max_row + 1) if V.cell(r, 1).value == "上檔空間：加權目標價")
GRADE_ROW = V.max_row + 2; REC_ROW = GRADE_ROW + 1
V.cell(GRADE_ROW, 1, "上檔空間級距")
V.cell(GRADE_ROW, 2, f'=IF(B{_up}>0.5,"大於 50%",IF(B{_up}>0.25,"25%–50%",IF(B{_up}>=0,"0%–25%",IF(B{_up}>=-0.25,"0%～−25%",IF(B{_up}>=-0.5,"−25%～−50%","小於 −50%")))))')
V.cell(GRADE_ROW, 5, f"以「上檔空間：加權目標價」（B{_up}）分六級（Andy 2026-10-25 14:00）")
V.cell(REC_ROW, 1, "投資建議")
V.cell(REC_ROW, 2, f'=IF(B{_up}>0.5,"強力買進",IF(B{_up}>0.25,"買進",IF(B{_up}>=-0.25,"中立",IF(B{_up}>=-0.5,"放空","強力放空"))))')
V.cell(REC_ROW, 5, "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空")
OBS = ['目標價 US$127（DCF 115、Comparable 139 各半），比現價 228.51（2026-10-23）低 44.4%，級距 −25%～−50%；Comparable 單獨為 −39.3%。主因是倍數：本模型 FY2028 EPS（情境加權）6.50 比共識 7.33 低 11.3%，但現價隱含 31.2 倍共識 FY2028 EPS、共識目標價 341.44 隱含 46.6 倍，同業（Broadcom、NVIDIA、AMD、Astera Labs、Credo）前瞻 P/E 中位數 20.2 倍（共識隱含倍數高 130.7%）。', '情境分歧主要從 FY2029 起：FY2028 EPS 只因網通 CPO 情境（v0.2.2；A＝替代快 → 可插拔模組少 → 光晶片組少）略有差異，A／B／C 為 6.44／6.52／6.56；FY2029 A／B／C 為 8.38／6.93／5.08，DCF 價格帶 72～143；即使 A 情境 FY2029 EPS 8.38 乘同業中位數 20.2 倍（約 169）也低於現價。', 'FY2028 EPS 最敏感的是光互連：每模組光晶片組金額 ×0.8 時 −11.9%、光晶片組份額 −10pt 時 −9.4%；XPU 方面 TPU 份額 +5pt 可 +8.5%（Sens 頁）。下一個檢驗點是 Q3 FY27 財報（約 2026-11-30～12 月初）的資料中心營收與光互連成長。']   # 重點觀察（與 README.md 相同文字；數字取自重算後的 Val／PL／Sens 頁）
_rr = RD.max_row + 1
RD.cell(_rr, 1, 'v0.2.1（2026-10-25）：補上檔空間級距、投資建議、重點觀察（數值不變）。Val 頁末新增「上檔空間級距」「投資建議」兩列（Andy 2026-10-25 14:00、14:17 固定規則），README 頁末新增投資建議與重點觀察三點；既有儲存格位置與數值不變。')
RD.cell(_rr + 1, 1, f'="投資建議："&Val!B{REC_ROW}&"（依上檔空間固定規則）"').font = Font(bold=True)
for _j, _t in enumerate(OBS, 1): RD.cell(_rr + 1 + _j, 1, f"重點觀察 {_j}：" + _t)
# v0.3：重點觀察 2 的 DCF 價格帶改用公式（下游 tools/target_summary 讀本列文字；DCF 改為標準版）
_o2 = OBS[1].split("DCF 價格帶 72～143")
assert len(_o2) == 2
RD.cell(_rr + 3, 1, '="重點觀察 2：' + _o2[0] + 'DCF 價格帶 "&TEXT(Val!B' + str(TPL["band"]) + ',"0")&"～"&TEXT(Val!C' + str(TPL["band"]) + ',"0")&"（v0.3 標準版 DCF）' + _o2[1] + '"')
if os.environ.get("RATING_ROWMAP"):   # 除錯用：輸出新增列號（供撰寫 html.json）；CI 不設此變數
    print("ROWMAP", GRADE_ROW, REC_ROW, _rr, _rr + 1, _rr + 2)



# ---------------- 分部原則第 3 條（2026-10-28）：核對列與宣告（追加於工作表最後，不位移既有列，數值不變） ----------------
import os as _os2, sys as _sys2
_sys2.path.insert(0, _os2.path.join(_os2.path.dirname(_os2.path.dirname(_os2.path.abspath(__file__))), "tools", "segment_check"))
from addrow import add_check
add_check(Q, seg_rows=[5, 6], total_row=4, cols="BCDEFG", rnd=3, note="分部原則第 3 條（2026-10-28 追加）：終端市場別（單一應報導部門）；分部宣告見 segments.json")
RD.cell(RD.max_row + 1, 1, "v0.2.3（2026-10-28）：分部原則重建（數值不變）。Q 頁最後追加核對列「檢查：分部合計 − 合併營收」；官方分部與子列宣告見 segments.json。")
if isinstance(RD.cell(1, 1).value, str): RD.cell(1, 1).value = RD.cell(1, 1).value.replace("v0.2.2", "v0.2.3")

order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# ---------------- v0.2.2（2026-10-26）：網通 CPO 三情境（同字母）；In 頁在現有最後一列之後新增，不移動既有列 ----------------
_ri = IN.max_row + 2
IN.cell(_ri, 1, "網通 CPO 三情境（v0.2.2；markets/network v0.2.3：A＝替代快、B＝平平、C＝慢；情境 A 為上方 A 節，B、C 為下列，各再乘同字母情境顆數係數）").font = BOLD; _ri += 1
for _kb, _lab, _kind in [('plug', 'AI 後端可插拔光模組市場', 'mpl')]:
    for _s in ("B", "C"):
        for _j, _y in enumerate((26, 27, 28, 29)):
            _k = f"{_kb}{_s}_{_y}"
            IN.cell(_ri, 1, _k); IN.cell(_ri, 2, f"情境 {_s}：{_lab} CY20{_y}"); IN.cell(_ri, 3, "US$B")
            IN.cell(_ri, 5, NETS[(_kind, _s)][0][_j]).font = BLUE
            IN.cell(_ri, 7, "Derived"); IN.cell(_ri, 8, NETS[(_kind, _s)][1])
            IN.cell(_ri, 9, f"網通模型 CPO 情境 {_s}（技術替代屬行業情境，公司讀同字母）" if _y == 26 else "同上")
            wb.defined_names[_k] = DefinedName(_k, attr_text=f"In!$E${_ri}"); _ri += 1
_n1 = RD.max_row
RD.cell(_n1 + 1, 1, 'v0.2.2（2026-10-26）：網通模型 v0.2.3 的 CPO 滲透改三情境（A＝替代快、B＝平平、C＝慢），本模型光互連的可插拔光模組市場 A／B／C 改讀同字母列（In 頁末新增 B、C；情境 A 沿用 plug_，數值改為網通情境 A）。CPO 快 → 可插拔模組數較少 → 光 DSP 營收較少；FY2027（≈CY2026）三情境相同。其他輸入不變。')
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "mrvl")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.2.4", "2026-10-30")  # v0.2.4：In 頁版面（個股模型原則第 8 節；數值不變）

# ---------------- Wattonomics 錨定（決策 S37；Siliconomics v0.13）：In 頁最後三列（wta_27／28／29，數值取 SIL.WTA）＋Sens 頁新案例；既有儲存格不變 ----------------
WTA_NOTE = "Wattonomics 錨定：以情境 B 為底，產業量 CY2027 起 × wta（Siliconomics SIF_WTAnchor_Base＝R4 比值）；FY2026 維持錨點。三層校準原則（Andy 2026-11-04）；個股基準暫不改，2027-01～02 雲端資本支出指引後再決定。"
def _wta_in(wb):
    from openpyxl.styles import Font as _F
    from openpyxl.workbook.defined_name import DefinedName as _DN
    ws = wb["In"]; r = ws.max_row + 2
    ws.cell(r, 1, "Z. Wattonomics 錨定係數（敏感度用；Siliconomics v0.13）").font = _F(bold=True); r += 1
    rows = []; SIL.wta_rows(lambda *a: rows.append(a))
    for a in rows:
        for j, v in enumerate(a, 1):
            if v is not None: ws.cell(r, j, v)
        ws.cell(r, 5).font = _F(color="0000FF")
        wb.defined_names[a[0]] = _DN(a[0], attr_text=f"In!$E${r}"); r += 1
_wta_in(wb)
def _wta_tp(SE, r0, Rw, years, last_up, keys, L, XC, XR, fwd, m10, fmt, unit, mTf=None):
    """Wattonomics 錨定案例的單一路徑目標價（Sens 頁）：延伸到 FY2032 的收斂法與 PL 延伸表情境 B 同式（tp_v2.extend_pl），
    DCF 與 Val 第 0 節同式（折現年數、期內占比取 Val F／G 欄），Comparable＝tp_comp_adj × 本路徑前瞻 EPS ÷ 情境加權前瞻 EPS。
    同時以 PL 延伸表情境 B 列算情境 B 單一路徑目標價供對照。回傳 {鍵: 儲存格}。"""
    from openpyxl.styles import Font as _F
    allys = list(years) + list(range(last_up + 1, 2033)); conv = [y for y in allys if y > last_up]; N = len(conv)
    SE.cell(r0, 1, "Wattonomics 錨定：延伸到 FY2032（收斂法同 PL 延伸表情境 B）與單一路徑目標價").font = _F(bold=True)
    SE.cell(r0 + 1, 1, "項目"); SE.cell(r0 + 1, 2, "單位")
    for y in allys: SE[f"{XC[y]}{r0 + 1}"] = f"FY{y}"
    rr = {k: r0 + 2 + i for i, k in enumerate(("rev", "g", "nm", "ni", "sh", "eps"))}
    for k, lab in (("rev", "營收"), ("g", "  營收年增"), ("nm", "淨利率"), ("ni", "淨利"), ("sh", "稀釋股數"), ("eps", f"EPS（{unit}）")): SE.cell(rr[k], 1, lab)
    lc = XC[last_up]
    M10 = "nm10" if m10 == "nm10" else f"${lc}${rr['nm']}*nm10_k"
    mT = mTf(f"${lc}${rr['nm']}") if mTf else f"(${lc}${rr['nm']}+{M10})/2"
    for y in allys:
        c = XC[y]; p = XC.get(y - 1)
        if y <= last_up:
            for k in ("rev", "ni", "sh", "eps"): SE[f"{c}{rr[k]}"] = f"={c}{Rw[keys[k]]}"
            if p: SE[f"{c}{rr['g']}"] = f"={c}{rr['rev']}/{p}{rr['rev']}-1"
            SE[f"{c}{rr['nm']}"] = f"={c}{rr['ni']}/{c}{rr['rev']}"
        else:
            k_ = y - last_up
            SE[f"{c}{rr['g']}"] = f"=${lc}${rr['g']}+(tp_g-${lc}${rr['g']})*{k_}/{N}"
            SE[f"{c}{rr['rev']}"] = f"={p}{rr['rev']}*(1+{c}{rr['g']})"
            SE[f"{c}{rr['nm']}"] = f"=${lc}${rr['nm']}+({mT}-${lc}${rr['nm']})*{k_}/{N}"
            SE[f"{c}{rr['ni']}"] = f"={c}{rr['rev']}*{c}{rr['nm']}"
            SE[f"{c}{rr['sh']}"] = f"={p}{rr['sh']}*(1+${lc}${rr['sh']}/${XC[last_up - 1]}${rr['sh']}-1)"
            SE[f"{c}{rr['eps']}"] = f"={c}{rr['ni']}/{c}{rr['sh']}"
        for k, f_ in (("rev", "#,##0.0"), ("g", "0.0%"), ("nm", "0.0%"), ("ni", "#,##0.0"), ("sh", "0.000"), ("eps", "#,##0.00")): SE[f"{c}{rr[k]}"].number_format = f_
    # v0.4：DCF 改為標準版（FCFF＋WACC）：本路徑在 DCF 頁另寫一個明細區塊（tools/fcff_dcf.py，與三情境同式）
    _eb = lambda y: (f"=Sens!{XC[y]}{Rw['oi']}" if y <= last_up else f"=(Sens!{XC[y]}{rr['ni']}/(1-tx_f)+int_f)") + f"-sbc_rev*Sens!{XC[y]}{rr['rev']}"
    _P = dict(name="W", label="Wattonomics 錨定（情境 B × wta；Sens 案例，未進基準）", rev={y: f"Sens!{XC[y]}{rr['rev']}" for y in range(2027, 2033)}, rev0=f"Sens!{XC[2026]}{rr['rev']}",
              ebit={y: _eb(y) for y in range(2027, 2033)},
              tax={y: (f"Sens!{XC[y]}{Rw['etr']}" if y <= last_up else "tx_f") for y in range(2027, 2033)}, ebit_note="non-GAAP 營業利益 − sbc_rev × 營收；FY2031 起營業利益＝淨利 ÷（1 − tx_f）＋int_f")
    RW = FD.write_detail(wb["DCF"], RD_["end"] + 1, [_P], list(range(2027, 2033)), 1.0, title="Sens 案例路徑：Wattonomics 錨定（情境 B × wta）FCFF 明細", stub=True)
    v12 = lambda R_, n: f"DCF!$C${R_['paths'][n]['v12']}"
    ew = lambda y: f"{XC[y]}{rr['eps']}"; eb = lambda y: f"PL!{XC[y]}{XR[('B', 'eps')]}"
    h = rr["eps"] + 2
    for j, lab in enumerate(["目標價（單一路徑）", "Wattonomics 錨定", "情境 B（PL 延伸表）", "基準（情境加權，Val 第 0 節）"]): SE.cell(h, 1 + j, lab).font = _F(bold=True)
    T = {"dcf": h + 1, "fwd": h + 2, "comp": h + 3, "tp": h + 4, "chk": h + 5}
    SE.cell(T["dcf"], 1, "DCF 價值推到 12 個月後（標準版 FCFF＋WACC；×（1＋ke）^t_tgt）"); SE.cell(T["dcf"], 2, "=" + v12(RW, "W")); SE.cell(T["dcf"], 3, "=" + v12(RD_, "B")); SE.cell(T["dcf"], 4, f"=Val!B{L['dcf']}")
    SE.cell(T["fwd"], 1, "12 個月後前瞻 EPS（權重同 Val 第 0 節）")
    SE.cell(T["fwd"], 2, "=" + "+".join(f"{w}*{ew(y)}" for y, w in fwd)); SE.cell(T["fwd"], 3, "=" + "+".join(f"{w}*{eb(y)}" for y, w in fwd)); SE.cell(T["fwd"], 4, f"=Val!B{L['fwd']}")
    SE.cell(T["comp"], 1, "Comparable（相對倍數調整後；tp_comp_adj × 本路徑前瞻 EPS ÷ 情境加權前瞻 EPS）")
    for c in "BC": SE[f"{c}{T['comp']}"] = f"=tp_comp_adj*{c}{T['fwd']}/Val!B{L['fwd']}"
    SE[f"D{T['comp']}"] = "=tp_comp_adj"
    SE.cell(T["tp"], 1, "目標價（tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable）")
    for c in "BC": SE[f"{c}{T['tp']}"] = f"=tp_w_dcf*{c}{T['dcf']}+(1-tp_w_dcf)*{c}{T['comp']}"
    SE[f"D{T['tp']}"] = f"=Val!B{L['tp']}"
    for k in ("dcf", "fwd", "comp", "tp"):
        for c in "BCD": SE[f"{c}{T[k]}"].number_format = "#,##0.00" if k == "fwd" else fmt
    SE.cell(T["chk"], 1, "核對：情境 B 欄 DCF − Val 第 0.1 節情境 B 價值推到 12 個月後（應為 0）"); SE.cell(T["chk"], 3, f"=C{T['dcf']}-Val!C{L['dcfv']}").number_format = "0.000000"
    return {"tp_w": f"B{T['tp']}", "tp_b": f"C{T['tp']}", "tp_base": f"D{T['tp']}", "eps": ew, "end": T["chk"]}


def _wta_table(SE, r0, cols, rows):
    """小表：cols＝[(欄名, fmt)]；rows＝[(名稱, [儲存格…])]，第一列＝基準、第二列＝情境 B；每個指標後接「相對基準」「相對情境 B」。"""
    from openpyxl.styles import Font as _F
    from openpyxl.utils import get_column_letter as _gl
    SE.cell(r0, 1, "案例").font = _F(bold=True)
    for j, (nm, fmt) in enumerate(cols):
        for k, t in enumerate((nm, "相對基準", "相對情境 B")): SE.cell(r0, 2 + 3 * j + k, t).font = _F(bold=True)
    for i, (nm, cells) in enumerate(rows):
        r = r0 + 1 + i; SE.cell(r, 1, nm)
        for j, (cell, (cn, fmt)) in enumerate(zip(cells, cols)):
            v, d1, d2 = (_gl(2 + 3 * j + k) for k in range(3))
            SE[f"{v}{r}"] = f"={cell}"; SE[f"{v}{r}"].number_format = fmt
            SE[f"{d1}{r}"] = f"={v}{r}/{v}${r0 + 1}-1"; SE[f"{d2}{r}"] = f"={v}{r}/{v}${r0 + 2}-1"
            SE[f"{d1}{r}"].number_format = SE[f"{d2}{r}"].number_format = "0.0%"
    return r0 + len(rows)
WTA_D = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
_w0 = SE.max_row + 3
SE.cell(_w0, 1, "Wattonomics 錨定（三層校準原則）").font = BOLD
SE.cell(_w0 + 1, 1, WTA_NOTE)
SE.cell(_w0 + 2, 1, '做法：FY(t)≈CY(t−1)，wta 依日曆年套用（FY2028＝wta_27、FY2029＝wta_28、FY2030＝wta_29）；FY2027 為錨點不變。乘 wta 的項目：Marvell XPU 顆數、AI 後端可插拔光模組市場，以及模型中隨情境顆數係數變動的 attach、交換器、AEC（FY2029 起）；相干 DSP、儲存、通訊不乘。FY2031 起沿用 PL 延伸表情境 B 的收斂法。')
_t0 = _w0 + 4
SB_W = engine(SE, _t0 + 6, "案例區塊：Wattonomics 錨定（情境 B × wta）", scn="B", wta=WTA_D)
_W = _wta_tp(SE, SB_W["end"] + 1, SB_W, FYS, 2030, {'rev': 'rev', 'ni': 'ni', 'sh': 'sh', 'eps': 'eps'}, TPL, XC, XR, [(2028, "1/12"), (2029, "11/12")], 'nm10_k', '#,##0.00', 'US$', mTf=None)
_e = lambda s_, y: f"PL!{XC[y]}{XR[(s_, 'eps')]}"
_wta_table(SE, _t0, [("FY2027 EPS", "0.00"), ("FY2028 EPS", "0.00"), ("FY2029 EPS", "0.00"), ("目標價", '#,##0.00')],
           [("基準（Sens 主表基準＝情境 A；目標價＝情境加權）", [_e("A", 2027), _e("A", 2028), _e("A", 2029), _W["tp_base"]]),
            ("情境 B（案例底）", [_e("B", 2027), _e("B", 2028), _e("B", 2029), _W["tp_b"]]),
            ("Wattonomics 錨定（情境 B × wta）", [_W["eps"](2027), _W["eps"](2028), _W["eps"](2029), _W["tp_w"]])])
# ---------------- v0.3（2026-11-05）：README 頁「展示層」「命題回覆」「本版要點」三段（個股 HTML 版面規格 v1.0；公式帶數字）＋標準版 DCF 說明 ----------------
def _fr(ws, prefix, start=1):
    for _r in range(start, ws.max_row + 1):
        _v = ws.cell(_r, 1).value
        if isinstance(_v, str) and _v.strip().startswith(prefix): return _r
    raise KeyError((ws.title, prefix))
_VB = lambda k: f"Val!B{TPL[k]}"
_E = lambda s_, y: f"PL!{XC[y]}{XR[(s_, 'eps')]}"
_T = lambda x, f: f'TEXT({x},"{f}")'
_SG = '"+0.0%;-0.0%"'
_vadj = _fr(V, "相對倍數調整係數"); _vband = TPL["band"]; _vpe28 = _fr(V, "現價 ÷ FY2028 EPS（模型）"); _vpec = _fr(V, "現價 ÷ 共識 FY2028 EPS")
_r_r28 = _fr(RC, "FY2028 營收 vs 公司展望"); _r_d28 = _fr(RC, "FY2028 資料中心 vs 公司展望"); _r_m = _fr(RC, "FY2028：所需資料中心倍數"); _r_gap = _fr(RC, "FY2028：差額")
_r_mc = _fr(RC, "FY2028：所需客製倍數"); _r_e28 = _fr(RC, "FY2028 EPS vs 共識"); _r_c29 = _fr(RC, "FY2029 客製 vs 公司展望")
_s_dsp = _fr(SE, "每模組晶片組 ×0.8"); _s_osh = _fr(SE, "光晶片組份額 −10pt"); _s_lpo = _fr(SE, "線性直驅 +10pt"); _s_o12 = _fr(SE, "光互連 ×1.2"); _s_tpu = _fr(SE, "TPU 份額 +5pt")
_s_wta = _fr(SE, "Wattonomics 錨定（情境 B × wta）", _w0 + 1)
RD.cell(1, 1).value = (RD.cell(1, 1).value.replace("v0.2.3", "v0.3.3", 1) + "；v0.3（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），"
                       "並改用個股 HTML 版面規格 v1.0（README 展示層、命題回覆與本版要點三段）；Comparable、情境權重、DCF 權重 50% 與投資建議規則不變"
                       "；v0.3.1（2026-11-05）β 改自算產業 β（US 半導體同業中位數 Blume 調整 1.884 重新加槓桿；Andy 2026-11-05 22:55），其他輸入不變"
                       "；v0.3.2（2026-11-05）換用共用模組 tools/fcff_dcf.py v2：淨現金由資產負債表日 2026-08-01 滾到評價日 2026-12-31（stub 期 FCFF − 已宣告股利）、β 敏感度改 β_u ± 0.3 重新加槓桿"
                       "；v0.3.3（2026-11-06）第三輪修正：加註 Lumentum 合併協議（本版不做 pro forma）；現價與同業報價統一到 2026-11-04 收盤；展示文字與 HTML")
_r = RD.max_row + 2; _r0 = _r
RD.cell(_r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.3 新增，A3、A4、A19–A22 原文保留給下游）").font = BOLD; _r += 1
RD.cell(_r, 1, "命題：Marvell 的資料中心營收＝客製 XPU（市場層 ASIC 顆數 × Marvell 份額 × 每顆售價）＋光互連（AI 光模組數 × 每模組晶片組金額 × 份額）＋交換器與其他；公司一年內把 FY2028 營收展望從 $13B 上修到 $20B。問題是市場層推得出多少、差距在哪條產品線，以及現價隱含多少，四個問題如下。"); _r += 1
RD.cell(_r, 1, f'="命題 1：以市場層顆數與光模組市場往前推，FY2028 營收能否達到公司展望（約 "&TEXT(co_rev28,"0")&" 十億美元，資料中心約 "&TEXT(co_dc28,"0")&"）。"'); _r += 1
RD.cell(_r, 1, "命題 2：達不到的話，差距要靠哪條產品線（客製 XPU 或光互連）補上、要補多少。"); _r += 1
RD.cell(_r, 1, "命題 3：最大產品線光互連的 EPS 敏感度——光晶片組份額、每模組晶片組金額與線性直驅滲透各影響多少。"); _r += 1
RD.cell(_r, 1, f'="命題 4：股價約為共識 FY2028 EPS 的 "&TEXT(Val!B{_vpec},"0")&" 倍；本模型的 EPS 撐不撐得住現價。"'); _r += 1
RD.cell(_r, 1, f'="重點 1：加權目標價約 "&{_T(_VB("tp"), "0.00")}&" 美元，比現價 "&TEXT(px,"0.00")&" 低 "&TEXT(-{_VB("up")},"0.0%")&"，投資建議「"&Val!B{REC_ROW}&"」。拆到估值來源：加權下檔中 DCF 貢獻 "&TEXT(tp_w_dcf*({_VB("dcf")}-px)/px,{_SG})&"、Comparable（相對倍數調整後 "&TEXT(tp_comp_adj,"0.00")&"）貢獻 "&TEXT((1-tp_w_dcf)*(tp_comp_adj-px)/px,{_SG})&"，DCF 約占 "&TEXT(tp_w_dcf*({_VB("dcf")}-px)/({_VB("tp")}-px),"0%")&"。標準版 DCF "&{_T(_VB("dcf"), "0.00")}&"：EBIT 扣股票薪酬（營收的 "&TEXT(sbc_rev,"0.0%")&"）後以 WACC "&TEXT(wacc,"0.0%")&" 折現（見重點 4）。Comparable 內部，盈餘差小、倍數差大：12 個月後前瞻 EPS（情境加權 "&{_T(_VB("fwd"), "0.00")}&"）比同窗共識低 "&TEXT(-{_VB("geps")},"0.0%")&"，但現價相當於這個 EPS 的 "&TEXT(px/{_VB("fwd")},"0.0")&" 倍，目標倍數只有同業前瞻本益比中位數 "&{_T(_VB("med"), "0.0")}&" 倍 × 相對倍數調整係數 "&TEXT(Val!B{_vadj},"0.00")&"。只看 Comparable（市場主流同業法、未調整）為 "&{_T(_VB("comp"), "0.00")}&"（"&TEXT({_VB("upc")},{_SG})&"）。"'); _r += 1
RD.cell(_r, 1, f'="重點 2：FY2028 三情境只差在網通 CPO 情境（EPS 情境 A（樂觀）／B（基準）／C（保守）為 "&{_T(_E("A", 2028), "0.00")}&"／"&{_T(_E("B", 2028), "0.00")}&"／"&{_T(_E("C", 2028), "0.00")}&"），顆數情境的分歧從 FY2029 開始（"&{_T(_E("A", 2029), "0.00")}&"／"&{_T(_E("B", 2029), "0.00")}&"／"&{_T(_E("C", 2029), "0.00")}&"）。DCF 價格帶（情境 C～A，推到約 12 個月後）"&TEXT(Val!B{_vband},"0.0")&"～"&TEXT(Val!C{_vband},"0.0")&"，"&IF(Val!C{_vband}<px,"三情境都低於現價","情境 C 低於現價")&"。"'); _r += 1
RD.cell(_r, 1, f'="重點 3：單一輸入（Sens 頁一次動一個，以情境 A 為基準）中，FY2028 EPS 對光互連最敏感：每模組光晶片組金額 ×0.8 時 "&TEXT(Sens!G{_s_dsp},{_SG})&"、光晶片組份額少 10 個百分點時 "&TEXT(Sens!G{_s_osh},{_SG})&"（份額與每模組金額為假設）；XPU 方面 TPU 份額多 5 個百分點時 "&TEXT(Sens!G{_s_tpu},{_SG})&"。改用 Wattonomics 錨定的產業量（情境 B × 錨定係數，敏感度案例、未進基準）時，單一路徑目標價 "&TEXT(Sens!K{_s_wta},"0.00")&"（相對加權目標價 "&TEXT(Sens!L{_s_wta},{_SG})&"）。"'); _r += 1
RD.cell(_r, 1, f'="重點 4：v0.3 起 DCF 改為標準版（無槓桿自由現金流折現），DCF 目標價 "&{_T(_VB("dcf"), "0.00")}&"（舊法為 non-GAAP EPS 的股東現金流、折現率 10%；新舊數字對照見版本沿革）。WACC "&TEXT(wacc,"0.0%")&"（股權成本 "&TEXT(ke,"0.0%")&"＝rf "&TEXT(rf,"0.0%")&" ＋ β "&TEXT(beta,"0.00")&" × ERP "&TEXT(erp,"0%")&"；β 為自算產業 β（US 半導體同業中位數 Blume 調整）依本公司市值 D/E 重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設）；EBIT 為 non-GAAP 營業利益扣股票薪酬（營收的 "&TEXT(sbc_rev,"0.0%")&"）。終值現值占情境 B 企業價值 "&TEXT(Val!C{SDCF["tvsh"]},"0%")&"，隱含終值 EV／EBITDA 約 "&TEXT(Val!C{SDCF["mult"]},"0.0")&" 倍。以情境加權目標價為基準：WACC ±1pt 時 "&TEXT(Sens!D{_tvs[0]},{_SG})&"／"&TEXT(Sens!F{_tvs[0]},{_SG})&"，β 低／高 "&TEXT(Sens!D{_tvs[0] + 1},{_SG})&"／"&TEXT(Sens!F{_tvs[0] + 1},{_SG})&"，終值改用 FCFF ×（1＋g） "&TEXT(Sens!F{_tvs[0] + 8},{_SG})&"。"&IF(MAX(Val!B{SDCF["tvsh"]}:D{SDCF["tvsh"]})>0.8,"終值現值占 EV 超過 80% 的情境："&IF(Val!B{SDCF["tvsh"]}>0.8,"A ","")&IF(Val!C{SDCF["tvsh"]}>0.8,"B ","")&IF(Val!D{SDCF["tvsh"]}>0.8,"C ","")&"（DCF 價值高度依賴終值假設，需留意）。","")'); _r += 1
RD.cell(_r, 1, "併購協議（2026-11-02 8-K）：Marvell 與 Lumentum 簽訂合併協議，全股票交易，每股 Lumentum 換 4.5 股 Marvell，發行新股約為現有股數的 33%（稀釋），預計 2028 年上半年完成（待股東與主管機關核准；公司 2026-12-01 Q3 FY27 新聞稿改稱目標 2027 年底前完成，S-4 已於 12-01 申報）。本版模型、DCF 與 Comparable 仍為 Marvell 單獨口徑，未做合併後 pro forma（列為下一版）；股數、EPS、目標價都未反映稀釋與 Lumentum 獲利。"); _r += 1
_r += 1
RD.cell(_r, 1, "命題回覆（HTML 用；依本模型計算回答開頭四個命題）").font = BOLD; _r += 1
RD.cell(_r, 1, f'="FY2028 營收能否達到公司展望？答：三情境都達不到。FY2028 營收情境 A／B／C 為 "&TEXT(Recon!C{_r_r28},"0.0")&"／"&TEXT(Recon!E{_r_r28},"0.0")&"／"&TEXT(Recon!G{_r_r28},"0.0")&"（十億美元），比展望 "&TEXT(Recon!B{_r_r28},"0")&" 低 "&TEXT(-Recon!D{_r_r28},"0.0%")&"／"&TEXT(-Recon!F{_r_r28},"0.0%")&"／"&TEXT(-Recon!H{_r_r28},"0.0%")&"；資料中心情境 A "&TEXT(Recon!C{_r_d28},"0.0")&"，比展望 "&TEXT(Recon!B{_r_d28},"0")&" 低 "&TEXT(-Recon!D{_r_d28},"0.0%")&"。顆數與光模組市場取自市場層，Marvell 份額與每顆／每模組金額為假設；公司展望為 Interested-party、未用於校準。"'); _r += 1
RD.cell(_r, 1, f'="差距要靠哪條產品線補上？答：在其他條件不變下反推，FY2028 資料中心須為模型的 "&TEXT(Recon!C{_r_m},"0.00")&" 倍（情境 A；差額 "&TEXT(Recon!C{_r_gap},"0.00")&" 十億美元）；若全由客製 XPU 補，客製須為模型的 "&TEXT(Recon!C{_r_mc},"0.00")&" 倍。一次動一個輸入的測試中，光互連 ×1.2 使 FY2028 EPS "&TEXT(Sens!G{_s_o12},{_SG})&"、TPU 份額多 5 個百分點使 FY2028 營收到 "&TEXT(Sens!C{_s_tpu},"0.0")&"；這些是測試案例，不是門檻。FY2029 客製營收情境 A "&TEXT(Recon!C{_r_c29},"0.0")&"，情境 B／C 為 "&TEXT(Recon!E{_r_c29},"0.0")&"／"&TEXT(Recon!G{_r_c29},"0.0")&"，對照公司「超過 "&TEXT(co_cus29,"0")&"」。"'); _r += 1
RD.cell(_r, 1, f'="光互連的 EPS 敏感度多大？答：以情境 A 為基準，每模組光晶片組金額 ×0.8 時 FY2028 EPS "&TEXT(Sens!G{_s_dsp},{_SG})&"，光晶片組份額 −10 個百分點時 "&TEXT(Sens!G{_s_osh},{_SG})&"，線性直驅（不用 DSP）滲透 +10 個百分點時 "&TEXT(Sens!G{_s_lpo},{_SG})&"，是本模型單一輸入中最大的幾項；份額、每模組金額與線性直驅比例皆為假設（Assumed）。"'); _r += 1
RD.cell(_r, 1, f'="EPS 撐得住現價嗎？答：本模型撐不住。情境 B FY2028 EPS "&{_T(_E("B", 2028), "0.00")}&" 比共識 "&TEXT(Recon!B{_r_e28},"0.00")&" 低 "&TEXT(-Recon!F{_r_e28},"0.0%")&"；現價約為情境 B FY2028 EPS 的 "&TEXT(Val!C{_vpe28},"0.0")&" 倍（FY2028≈2027-02～2028-01），同業前瞻本益比中位數為 "&{_T(_VB("med"), "0.0")}&" 倍（未來 12 個月口徑，時間窗較早）。加權目標價 "&{_T(_VB("tp"), "0.00")}&"（"&TEXT({_VB("up")},{_SG})&"），DCF 與 Comparable 都低於現價。"'); _r += 1
_r += 1
RD.cell(_r, 1, "本版要點與版本沿革（HTML 附錄用）").font = BOLD; _r += 1
RD.cell(_r, 1, f'="v0.3.3（2026-11-06）：第三輪修正。(1) 加註 Lumentum 合併協議（2026-11-02 8-K；全股票、每股 LITE 換 4.5 股 MRVL、發行約 33% 稀釋、預計 2028 上半年完成）；本版不做合併後 pro forma（列為下一版）。(2) 現價改 2026-11-04 收盤 "&TEXT(px,"0.00")&"（Yahoo Finance；原 2026-10-23 228.51）；Comparable 同業前瞻 P/E 改為 11-04 收盤 ÷ 資料商前瞻 EPS（stockanalysis 統計頁 10-27～10-30 價格 ÷ Forward PE），中位數 "&TEXT(Val!B{_fr(V, "同業前瞻 P/E 中位數")},"0.00")&"。加權目標價 "&TEXT(Val!B{TPL["tp"]},"0.00")&"（上檔 "&TEXT(Val!B{_up},"+0.0%;-0.0%")&"，"&Val!B{REC_ROW}&"）。(3) Stub 期沿用 FY2027（2026-02～2027-01，含 stub 期 2026-08-01～12-31）FCFF × stub_frac；說明改寫實際口徑。(4) 展示文字：情境名稱 A（順利）／B（平平）／C（不如預期）；來源工具字樣改「未取得」；β 來源引用 docs/plan/自算產業β_20261105.md；重點觀察 1 刪除 2026-10-29 調整前舊說明、重點觀察 2 刪除寫死的現價比較；級距列名「六級，供分組」。(5) HTML：DCF 彙總主表顯示「＋Stub 期 FCFF」「淨現金滾到評價日」；情境驅動表年度無千分位、百分比格式化；橫幅標明美元並附併購協議說明。"'); _r += 1
RD.cell(_r, 1, '="v0.3.2（2026-11-05）：換用共用模組 tools/fcff_dcf.py v2（工作單第二輪修正；Andy 2026-11-05 23:16 定案）。(1) Stub 期：資產負債表日 2026-08-01（10-Q，Q2 FY27，最新已公布一季）與評價日 2026-12-31 不同，淨現金滾到評價日＝資產負債表淨現金 "&TEXT(dcf_nc,"0.00")&"＋stub 期 FCFF（各情境 FY2027 FCFF × stub_frac "&TEXT(stub_frac,"0.000")&" 年；情境 B "&TEXT(Val!C' + str(SDCF["stub"]) + ',"0.00")&"）− 已宣告股利 "&TEXT(stub_div,"0.000")&"（每股 0.06 美元，2026-10-29 發放；買回無已宣告金額、不扣）＝"&TEXT(Val!C' + str(SDCF["ncr"]) + ',"0.00")&"（US$B）。DCF 目標價 46.89 → "&TEXT(Val!B' + str(SDCF["dcf"]) + ',"0.00")&"、加權目標價 75.54 → "&TEXT(Val!B' + str(TPL["tp"]) + ',"0.00")&"（上檔 "&TEXT(Val!B' + str(TPL["up"]) + ',"+0.0%;-0.0%")&"，"&Val!B' + str(REC_ROW) + '&"）。(2) β 敏感度：低／高改為 β_u ∓ 0.3 各自重新加槓桿（In 頁 beta_du；beta_u 低／高欄刪除）。(3) ke 說明格改由模組參數 beta_note 提供；In 頁 M2 標題不寫版號。資本支出、折舊：本模型沒有逐年資本支出／折舊列，維持占營收比例。美國公司不加「美元口徑折現」案例（＝基準）。2026-11-02 宣布與 Lumentum 簽訂合併協議（8-K），本版未反映。PL、Comparable、情境權重不變。"'); _r += 1
RD.cell(_r, 1, "v0.3.1（2026-11-05）：β 改自算產業 β（Andy 2026-11-05 22:55，取代 Damodaran 表）：US 半導體同業 13 家（Yahoo Finance 月報酬 2021-11～2026-10，對 S&P 500 迴歸，Hamada 去槓桿、現金修正）無槓桿 β 中位數 2.32，Blume 調整 0.67β＋0.33＝1.884，以本公司市值 D/E 與稅率重新加槓桿；Sens 低／高＝中位數 × 0.8 再 Blume／中位數未調整（同式重新加槓桿）。評價日 2026-12-31 不變；其他輸入不變。"); _r += 1
RD.cell(_r, 1, "v0.3（2026-11-05）：模型改版——DCF 改為標準版（Andy 2026-11-05 20:42、20:45；docs/plan/個股DCF標準規格.md）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加；EBIT＝non-GAAP 營業利益 − 股票薪酬（sbc_rev），折舊不含併購無形資產攤銷；"
        "以 WACC 折現（ke＝rf＋β ×（ERP＋CRP），rf 5.00%、β＝Damodaran 美國半導體產業無槓桿 β（現金修正 1.50）以市值 D/E 重新加槓桿（Hamada；Andy 2026-11-05 21:21）、ERP 5%、CRP 0），終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)、RONIC＝WACC；"
        "EV 加淨現金 ÷ 稀釋股數，以 ke 推到 12 個月後並扣期間股利（每季 0.06 美元 × 4）。新增 DCF 頁（共用模組 tools/fcff_dcf.py），Val 0.1 節改為 WACC 與 DCF 彙總，Sens 目標價參數改為標準版（表移到案例區塊之後）；Wattonomics 錨定路徑同式；"
        "刪除 tp_r、tp_roe，tp_g 只留給 PL 延伸期收斂。另改用個股 HTML 版面規格 v1.0（README 展示層、命題回覆、本版要點；tools/company_html/relayout.py）。PL、Q、Units、Recon、Comparable 不變；上游讀 Broadcom v0.5 成品（In 值不變）。"); _r += 1
for _p in ("v0.2.4", "2026-10-29", "v0.2.3", "v0.2.2", "v0.2.1", "v0.2（"):
    RD.cell(_r, 1, f"=A{_fr(RD, _p)}"); _r += 1
from openpyxl.styles import Alignment as _AL
for _rr2 in range(_r0, _r): RD.cell(_rr2, 1).alignment = _AL(wrap_text=True, vertical="top")
# ---------------- 第三輪修正（2026-11-06）：展示文字統一（情境名稱、來源字樣、舊重點觀察、級距列名、stub 口徑說明）；只改文字，不改數值 ----------------
import re as _re3
def _r3_fix(wb, ver, stub_fy, extra=()):
    """ver：本版版號；stub_fy：stub FCFF 所用會計年度的說明；extra：公司自訂 (regex, 取代) 清單（先套用）"""
    subs = list(extra) + [
        (r"(情境 ?A[^（）\n\"]{0,8})（樂觀）", r"\1（順利）"), (r"(情境 ?B[^（）\n\"]{0,8})（基準）", r"\1（平平）"),
        (r"(情境 ?C[^（）\n\"]{0,8})（(?:保守|下檔|悲觀)）", r"\1（不如預期）"),
        (r"／B（基準）", "／B（平平）"), (r"／C（(?:保守|下檔|悲觀)）", "／C（不如預期）"),
        (r"在?(?:本|建置)環境(?:中)?(?:無法開啟|找不到|取不到)(?:（未找到）)?", "未取得"),
        (r"無法開啟：未找到", "未取得"), (r"px（2026-10-23 收盤）", "px（2026-11-20 收盤）"), (r"無法開啟", "未取得"), (r"取不到", "未取得"), (r"，已抓取", ""), (r"已逐頁抓取", "已逐頁讀取"), (r"已抓取", "已讀取"), (r"抓取", "取得"),
        (r"第一年 FCFF × stub_frac", f"含 stub 期會計年度（{stub_fy}）FCFF × stub_frac"),
        (r"重點觀察 1 的第一句已改為公式；重點觀察 2、3 與其他說明中的目標價與上檔空間數字為調整前撰寫，以 Val 頁為準。",
         f"重點觀察 1 的目標價等數字為公式；調整前撰寫的舊說明已於 {ver} 刪除（第三輪修正）。"),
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
                    w = _re3.sub(a, b, w)
                if w.startswith(("重點觀察 1：", '="重點觀察 1：')) and '&"以下為 2026-10-29 相對倍數調整前撰寫的說明' in w:
                    w = w[:w.index('&"以下為 2026-10-29 相對倍數調整前撰寫的說明')]
                if ws.title == "In" and not w.startswith("=") and "自算產業 β：" in w and "docs/plan/自算產業β_20261105.md" not in w:
                    w = w + "（同業表與方法：docs/plan/自算產業β_20261105.md）"
                if w.startswith("上檔空間級距") and ws.title == "Val" and c.column == 1 and "供分組" not in w:
                    w = "上檔空間級距（六級，供分組）"
                    e = ws.cell(c.row, 5)
                    if isinstance(e.value, str) and "投資建議" not in e.value:
                        e.value = e.value + "；投資建議另依五級固定規則（下一列「投資建議」）"
                if w != v:
                    c.value = w; n += 1
    return n
def _r3_static(wb, prefix, text):
    """README「本版要點」前一版列：公式改為靜態文字（避免顯示本版數字）"""
    ws = wb["README"]
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and v.startswith('="' + prefix):
            ws.cell(r, 1).value = text; return 1
    raise KeyError(prefix)
_r3_fix(wb, "v0.3.3", "FY2027＝2026-02～2027-01", extra=[(r"樣板標籤 A 樂觀／B 基準／C 下檔沿用", "情境名稱 A 順利／B 平平／C 不如預期"), (r"情境標籤沿用工作單（A 樂觀、B 基準、C 下檔）", "情境名稱 A 順利、B 平平、C 不如預期"), (r"與股價同日（2026-10-23）", "rf 沿用 2026-10-23（股價與同業報價已換成 2026-11-20 收盤，rf 不變）"), (r"；即使 A 情境 FY2029 EPS 8\.38 乘同業中位數 20\.2 倍（約 169）也低於現價", ""), (r'"（2026-10-23）"', '"（2026-11-20）"')])
_r3_static(wb, "v0.3.2（2026-11-05）", "v0.3.2（2026-11-05）：換用共用模組 tools/fcff_dcf.py v2（工作單第二輪修正；Andy 2026-11-05 23:16 定案）。(1) Stub 期：資產負債表日 2026-08-01（10-Q，Q2 FY27，最新已公布一季）與評價日 2026-12-31 不同，淨現金滾到評價日＝資產負債表淨現金 -1.39＋stub 期 FCFF（各情境 FY2027 FCFF × stub_frac 0.416 年；情境 B 0.98）− 已宣告股利 0.055（每股 0.06 美元，2026-10-29 發放；買回無已宣告金額、不扣）＝-0.46（US$B）。DCF 目標價 46.89 → 48.04、加權目標價 75.54 → 76.11（上檔 -66.7%，強力放空）。(2) β 敏感度：低／高改為 β_u ∓ 0.3 各自重新加槓桿（In 頁 beta_du；beta_u 低／高欄刪除）。(3) ke 說明格改由模組參數 beta_note 提供；In 頁 M2 標題不寫版號。資本支出、折舊：本模型沒有逐年資本支出／折舊列，維持占營收比例。美國公司不加「美元口徑折現」案例（＝基準）。2026-11-02 宣布與 Lumentum 簽訂合併協議（8-K），本版未反映。PL、Comparable、情境權重不變。")
# ---------------- v0.3.4（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守（本資料夾 px1105_post.py；只改文字） ----------------
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import px1105_post  # noqa: E402
print(px1105_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), "v0.3.4", "v0.3.3", "v0.3.3（2026-11-06）", keep=('B＝平平、C＝慢',)))
# v0.3.5（2026-11-15）：三層協調 C4 兩讀數（tools/coord/；快照 mrvl/coord_alt.json）＋個股 HTML 版面 v1.3 與 C0（實績）（本資料夾 v035_post.py；只新增頁與列，既有數值格不變）
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD  # noqa: E402
_CR = None if os.environ.get("MRVL_SENS") == "1" else COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR:
    COORD.stamp(wb, "v0.3.4", "v0.3.5", "2026-11-15")
    import v035_post  # noqa: E402
    print(v035_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), SIL, _CR))
    import px1113_post  # v0.3.6：現價與同業報價改 2026-11-13 收盤（工作單 px1113）
    if os.environ.get("MRVL_SENS") != "1" and os.environ.get("COORD_RUN") != "1":
        print(px1113_post.apply(wb))
        import px1120_post  # v0.3.7：現價與同業報價改 2026-11-20 收盤（工作單 px1120）
        print(px1120_post.apply(wb))
        import v040_post  # v0.4.0（2026-12-18）：滾入 Q3 FY27 實績與 Q4 指引、FY2028 展望與共識更新（本資料夾 v040_post.py；只改版本說明文字）
        print(v040_post.apply(wb))
# 2026-12-20 文字修正（Gemini S01-867-01）：情境 B 顆數係數改讀 um28_B／um29_B（原寫死 ×0.8／×0.85）；README 下一個檢驗點改為下一季財報；數值不變
def _g867(wb):
    n = 0
    for _ws in wb:
        for _row in _ws.iter_rows():
            for _c in _row:
                v = _c.value
                if not isinstance(v, str) or "×0.8、" not in v or "×0.85" not in v: continue
                if v.startswith("="):
                    nv = v.replace("×0.8、", '×"&TEXT(um28_B,"0.00")&"、').replace("×0.85", '×"&TEXT(um29_B,"0.00")&"')
                else:
                    nv = '="' + v.replace('"', '""').replace("×0.8、", '×"&TEXT(um28_B,"0.00")&"、').replace("×0.85", '×"&TEXT(um29_B,"0.00")&"') + '"'
                if nv != v: _c.value = nv; n += 1
    for _c in wb["README"]["A"]:
        if isinstance(_c.value, str) and '下一個檢驗點是 Q3 FY27 財報（約 2026-11-30～12 月初）的資料中心營收與光互連成長。' in _c.value:
            _c.value = _c.value.replace('下一個檢驗點是 Q3 FY27 財報（約 2026-11-30～12 月初）的資料中心營收與光互連成長。', '下一個檢驗點是 Q4 FY27 財報（依往年節奏約 2027-03 上旬）的資料中心營收與光互連成長。'); n += 1
    return n
print("g867:", _g867(wb))
import os as _o2, sys as _s2; _s2.path.insert(0, _o2.path.join(_o2.path.dirname(_o2.path.dirname(_o2.path.abspath(__file__))), "tools")); import text_fix as _tfx; print(_tfx.apply(wb, _o2.path.dirname(_o2.path.abspath(__file__))))  # 說明文字共用修正（Gemini G-A01R2 第 12–17 批）
import ver_note as _vn; print(_vn.apply(wb, prev="v0.4.0", ver="v0.4.1", built="2026-12-21", note="權益投資 302.9 百萬美元（上市 29.2＋非上市 273.7，Q3 FY27 10-Q）計入評價（原為 0；Gemini G-A01R2 mrvl-01）", short="權益投資 302.9 百萬美元計入評價"))  # v0.4.1
# v0.5（2026-12-24）：光互連、代購 HBM、自研晶片係數與展示文字（見 README.md v0.5）
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__))); import v050_post; print(v050_post.apply(wb))
print(_vn.apply(wb, prev="v0.4.1", ver="v0.5", built="2026-12-24", note="(1) 每模組光晶片組金額 FY2028 起改為模組單價的 19.2%（135 → 154 美元）；(2) FY2028 起光互連乘 1.18（由 Marvell 過去四季資料中心季增約 20% 減半推算，假設）；(3) HBM 代購比例由借用 Broadcom 的 60% 改為 0%（由公司 FY2028 毛利率與客製營收說法反推）；(4) 情境 B 客製 XPU 改用自研晶片顆數係數（2028 年 0.65 → 0.94、2029 年 0.56 → 0.80），產業部署量不變。(5) 同業前瞻本益比改用 12 月的未來 12 個月共識每股盈餘（前版停在 10 月底）；同業法盈餘與 DCF 對齊到 2027 年 12 月起的 12 個月（1/12 × FY2028＋11/12 × FY2029）。折現率、相對倍數係數與情境權重不變", short="光互連改用公司季度走勢、代購 HBM 不再借用 Broadcom、自研晶片係數；同業盈餘更新到 12 月"))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__))); import peer_eps as _pe; _pe.apply(wb)   # 同業前瞻 P/E 改用未來 12 個月共識每股盈餘（data/peer_eps.csv）
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "mrvl")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])

if os.environ.get("MRVL_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    inrow = {}
    for rw in IN.iter_rows(min_row=4):
        if rw[0].value and rw[3].value is None and rw[1].value is None: continue
        if rw[0].value: inrow[rw[0].value] = rw[0].row
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "SPEC": {f"{k[0]}|{k[1]}": v for k, v in SPEC.items()}, "CAL": CAL,
               "CHK": CHK_ROW, "SENSN": SENS_N, "IMP": IMP, "IN": inrow, "RC_END": rr_, "BLOCK_END": block_end, "RULE": rule_rows, "WMT": WMT},
              open(os.environ["MRVL_ROWMAP"], "w"), ensure_ascii=False, indent=1)
