# BESI（BE Semiconductor Industries，BESI.AS）收支與估值模型 v0.1.1（AI 半導體 Project 步驟 5：設備與材料）
# 用法：python3 besi/build_besi.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度＝日曆年（FY2026＝2026-01～12）。金額：百萬歐元（€M）；EPS：歐元。
# 樣板：hanmi/（鍵合設備；HBM 晶粒與混合鍵合比例口徑相同）、advantest/（設備股統一循環規則）
import sys, os, glob, re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, os.path.join(ROOT, "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）
import cycle_position as CP
import fcff_dcf as FD   # 標準版 DCF（無槓桿自由現金流＋WACC）共用模組

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
KEY = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook()
def hdr(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
SC = ("A", "B", "C")
YRS = (2025, 2026, 2027, 2028, 2029)

# ---------------- 讀入其他模型的成品（唯讀；不修改它們） ----------------
def only(pattern):
    fs = glob.glob(os.path.join(ROOT, pattern))
    assert len(fs) == 1, (pattern, fs)
    return fs[0]
SKH_F = only("skhynix/dist/*.xlsx"); DSC_F = only("disco/dist/*.xlsx"); EQ_F = only("markets/equipment/dist/*.xlsx")
TSMC_F = only("tsmc/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)

ws_ = openpyxl.load_workbook(SKH_F, data_only=True)["Mkt"]
SHIP = {}   # HBM 出貨位元（EB），三情境各一列（markets/memory：需求 × SCEN_UNITS 情境顆數係數，與供給取小）
for r in ws_.iter_rows():
    lab = str(r[0].value or "")
    if lab.startswith("出貨＝MIN"):
        SHIP[lab[-2]] = ([r[2 + j].value for j in range(5)], f"{rel(SKH_F)}｜Mkt!C{r[0].row}:G{r[0].row}")
assert sorted(SHIP) == ["A", "B", "C"] and all(v is not None for s in SHIP for v in SHIP[s][0])

def in_keys(f, prefixes):
    out = {}
    for r in openpyxl.load_workbook(f, data_only=True)["In"].iter_rows(min_row=4):
        k = r[0].value
        if isinstance(k, str) and k.startswith(prefixes):
            out[k] = ((r[3].value, r[4].value, r[5].value), f"{rel(f)}｜In!D{r[0].row}:F{r[0].row}")
    return out
DS = in_keys(DSC_F, ("den_", "stk_", "hbp_", "g_tail"))
# v0.7.1：晶粒容量、堆疊層數、混合鍵合占比改讀 Siliconomics M22（與 Disco 模型同一值）
for _k in [k for k in DS if k.startswith(("den_", "stk_", "hbp_"))]:
    DS[_k] = (SIL.vals("hbm_" + _k), f"siliconomics｜SIF_hbm_{_k}")
assert all(f"{p}_{y}" in DS for p in ("den", "stk", "hbp") for y in range(25, 31)) and "g_tail" in DS
TI = in_keys(TSMC_F, ("um28_", "um29_"))
assert all(f"um{y}_{s}" in TI for y in (28, 29) for s in SC)

ws_ = openpyxl.load_workbook(TSMC_F, data_only=True)["CoWoS"]
COW = None
for r in ws_.iter_rows():
    if r[0].value == "需求合計":
        COW = ([r[1 + j].value for j in range(4)], f"{rel(TSMC_F)}｜CoWoS!B{r[0].row}:E{r[0].row}")
assert COW and all(v is not None for v in COW[0])

ws_ = openpyxl.load_workbook(EQ_F, data_only=True)["Mkt"]
EQG = {}; sc_ = None   # 設備總額年增（markets/equipment Mkt 頁，情境 A／B／C）
for r in ws_.iter_rows(min_row=4, max_row=40):
    a = r[0].value
    if isinstance(a, str) and a.startswith("情境 ") and len(a.strip()) == 4:
        sc_ = a.strip()[-1]; continue
    if sc_ and isinstance(a, str) and a.strip() == "年增" and sc_ not in EQG:
        EQG[sc_] = ({y: r[2 + y - 2025].value for y in (2027, 2028, 2029)}, f"{rel(EQ_F)}｜Mkt!E{r[0].row}:G{r[0].row}")
assert sorted(EQG) == list(SC)
PEAK, PEAK_SRC = CP.peak_years(ROOT)   # 設備股共用循環位置規則：各情境見頂年度（markets/equipment）

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：百萬歐元（€M）；HBM 位元：EB；晶粒：百萬顆；CoWoS：千片。每個輸入附兩個來源（來源2 找不到者寫「未找到」）"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間，不當點估計（放情境或 Sens）。SemiAnalysis 未使用。公司（besi.com）只給下一季指引，不揭露混合鍵合營收、產品別營收與機台單價；實績取自公司新聞稿（GlobeNewswire 轉載）與財務資料頁"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)

sec("A. HBM 出貨位元（markets/memory，經 SK 海力士模型成品 Mkt 頁；情境 A／B／C 各一列，讀同字母；唯讀）")
for s in SC:
    for j, y in enumerate(YRS):
        inp(f"hs{s}_{y % 100}", f"HBM 出貨位元 {y}（EB；{s}）", "EB", None, SHIP[s][0][j], None, "Derived", SHIP[s][1],
            "markets/memory：出貨＝MIN(需求 × 情境顆數係數 SCEN_UNITS, 供給)；2028–29 隨情境，2025–27 三情境相同" if j == 0 else "同上")
v, src = DS["g_tail"]
inp("g_tail", "CY2030 需求相對 2029 的年增（市場層只到 2029；只用於 CY2029 的機台購買）", "%", v[0], v[1], v[2], "Assumed", src, "與 Disco、韓美模型的 g_tail 同值（讀 Disco 成品）")
sec("B. 晶粒、堆疊層數與混合鍵合比例（與 Disco、韓美模型同一組假設，讀 Disco 成品；唯讀）")
for y in range(25, 31):
    v, src = DS[f"den_{y}"]
    inp(f"den_{y}", f"DRAM 核心晶粒容量（組合平均）20{y}", "Gb／顆", v[0], v[1], v[2], "Assumed", src, "與韓美同一口徑：每顆核心晶粒鍵合一次；容量愈大，同樣位元的鍵合次數愈少" if y == 25 else "同上")
for y in range(25, 31):
    v, src = DS[f"stk_{y}"]
    inp(f"stk_{y}", f"HBM 平均堆疊層數 20{y}", "層", v[0], v[1], v[2], "Assumed", src, "層數愈高，每顆晶粒的鍵合精度要求與時間愈高（見 beta_stk）" if y == 25 else "同上")
inp("beta_stk", "堆疊層數對每顆晶粒鍵合時間的影響（每多 4 層，鍵合時間 +beta_stk；v0.2 鍵名由 beta 改為 beta_stk，避免與 DCF 的 β 同名）", "x", 0.0, 0.10, 0.25, "Assumed", "與韓美模型同值（Assumed）：層數加權＝1＋beta×(層數 − 2025 層數)÷4", "第二來源：未找到")
for y in range(25, 31):
    v, src = DS[f"hbp_{y}"]
    inp(f"hbp_{y}", f"混合鍵合占 HBM 鍵合產能比例 20{y}（Disco 模型：低／基準／高）", "%", v[0], v[1], v[2], "Assumed", src,
        "與韓美模型同一比例（韓美用 1 − 此比例）。本模型：情境 A 取高值、B 取基準、C 取低值（對 BESI：A 最有利、C 最不利）；公司 Q3-26 法說：記憶體短缺使 HBM 混合鍵合導入延後、現行層數延長（Interested-party）" if y == 25 else "同上")
inp("dlt", "已裝機鍵合產能每年汰換／升級比例（新機需求＝產能增量＋汰換）", "%/年", 0.05, 0.10, 0.15, "Assumed", "與 Disco、韓美模型同值（Assumed）", "公司不揭露裝機量與機齡；精度由 100nm→50nm→25nm 換代（Q3-26 法說）")
sec("C. 邏輯混合鍵合（SoIC 等）：AI 先進封裝晶圓需求（台積電模型成品，基準路徑 × 同字母情境顆數係數；唯讀）")
for j, y in enumerate((2026, 2027, 2028, 2029)):
    inp(f"cow_{y % 100}", f"CoWoS 晶圓需求合計 {y}（基準路徑）", "千片", None, COW[0][j], None, "Derived", COW[1],
        "台積電模型：加速器顆數 ÷ 每片封裝數＋其他用途；本模型以此代表 AI 邏輯先進封裝的規模（Analogy：SoIC 晶圓與 CoWoS 同步）" if j == 0 else "同上")
for s in SC:
    for y in (28, 29):
        v, src = TI[f"um{y}_{s}"]
        inp(f"um{y}_{s}", f"情境 {s}：20{y} 顆數 ÷ 基準（台積電模型情境顆數係數）", "x", None, v[1], None, "Derived", src, "與 markets/memory SCEN_UNITS 同一套；2026–27 無情境差異" if (s, y) == ("A", 28) else "同上")
ATT = {"A": (0.08, 0.11, 0.18, 0.26, 0.34), "B": (0.08, 0.11, 0.15, 0.20, 0.25), "C": (0.08, 0.11, 0.12, 0.14, 0.16)}
for s in SC:
    for j, y in enumerate(range(2026, 2031)):
        b = ATT[s][j]
        inp(f"att{s}_{y % 100}", f"混合鍵合（SoIC 類）占 AI 先進封裝晶圓比例 {y}（{s}）", "%", round(b * (0.7 if j >= 2 else 1), 4), b, round(b * (1.3 if j >= 2 else 1), 4), "Assumed",
            "無直接資料：公司稱邏輯混合鍵合加速（AMD、資料中心與消費性 CPU 新品，Q2-26 新聞稿；美國邏輯客戶 2025 年裝機、明年擴產，Q3-26 法說；邏輯大客戶 6 條整合產線 30 台，Q4-25 新聞稿）" if (s, j) == ("A", 0) else "同上",
            "2026–27 三情境相同（2027 產能的機台多在 2026 下單，視為已知）；2028 起 A 導入最快、C 最慢；低／高＝2028 起 ×0.7／×1.3。比例的水準被校準係數 k 吸收，只有變化才影響營收" if j == 0 else "—")
sec("D. 混合鍵合機台（公司不揭露單價與產能；皆為 Assumed／Interested-party）")
inp("uph", "混合鍵合機有效產出（晶粒／小時）", "顆／時", 600, 1000, 1500, "Assumed", "公司產品頁：Datacon 8800 CHAMEO ultra plus AC 乾循環最高 2,000 CPH（Interested-party）；實際產出低於乾循環", "第二來源：未找到")
inp("util", "機台稼動率（全年小時 × 比例）", "%", 0.6, 0.7, 0.8, "Assumed", "無：後段設備常見 60–80%", "—")
inp("thr", "每台年產能（百萬顆晶粒）＝uph × 8760 × util ÷ 10⁶（Derived）", "百萬顆／台", None, "=uph*8760*util/1000000", None, "Derived", "—", "—")
inp("asp", "混合鍵合機單價（HBM 用；只用於 HBM 段）", "€M／台", 2.0, 2.5, 3.5, "Assumed", "公司不揭露（Q3-26 法說：未給 ASP）；隱含檢查：FY2026 混合鍵合營收 ÷ 單價 vs 累計訂單 150＋（2025 年底）→ 215＋台（Q3-26），見 Recon", "第二來源：未找到")
for s, b in (("A", 0.60), ("B", 0.50), ("C", 0.35)):
    inp(f"shm_{s}", f"BESI 占 HBM 混合鍵合機採購（{s}）", "%", b - 0.10, b, b + 0.10, "Assumed",
        "無份額資料：競爭者韓美（2027 年混合鍵合工廠）、韓華 Semitech、SEMES（三星）、ASMPT；BESI 與應用材料整合方案（Interested-party：公司稱 HBM4E／HBM5 採用混合鍵合）" if s == "A" else "同上",
        "A 最有利、C 最不利（Assumed）")
for s, b in (("A", 1.0), ("B", 0.95), ("C", 0.80)):
    inp(f"shl_{s}", f"BESI 邏輯混合鍵合份額，相對 FY2026（{s}）", "x", b - 0.10, b, min(b + 0.10, 1.1), "Assumed",
        "FY2026 份額已含在校準係數 k；之後 ASMPT、Kulicke & Soffa、韓美、ASML（公司稱非競爭者，Q3-26 法說，Interested-party）可能搶份額" if s == "A" else "同上", "A 守住、C 流失兩成（Assumed）")
sec("E. FY2026 錨點（前三季實績＋第四季公司指引）與混合鍵合營收拆分")
inp("q4g", "第四季營收相對第三季（公司指引 −5%～＋5%）", "%", -0.05, 0.0, 0.05, "Interested-party", "公司 Q3-26 新聞稿（2026-10-22）：第四季營收持平 ±5%（交貨時點，非需求轉弱）", "investing.com 簡報摘要、gurufocus 法說摘要同")
inp("q4gm", "第四季毛利率（公司指引 63–65%）", "%", 0.63, 0.64, 0.65, "Interested-party", "同上", "第三季 65.2%")
inp("q4opx", "第四季營業費用相對第三季（指引 +5%～+10%，含策略檢討顧問費）", "%", 0.05, 0.075, 0.10, "Interested-party", "同上：16 週策略檢討，2027-01 初結論", "—")
inp("q4fin", "第四季財務費用淨額", "€M", 4, 6, 8, "Assumed", "前三季 5.2、6.3、約 6.1（第三季由淨利 ÷（1 − 稅率）回推）", "2031 年到期 4.5% 優先票據 €350M")
inp("rev26", "FY2026 營收錨點（Derived）", "€M", None, "=q1_rev+q2_rev+q3_rev+q3_rev*(1+q4g)", None, "Derived", "前三季實績＋第三季 ×（1＋q4g）", "共識 €1,002M（marketscreener）")
inp("gp26", "FY2026 毛利錨點（Derived）", "€M", None, "=q1_gp+q2_gp+q3_gp+q3_rev*(1+q4g)*q4gm", None, "Derived", "—", "—")
inp("opx26", "FY2026 營業費用錨點（Derived）", "€M", None, "=q1_opx+q2_opx+q3_opx+q3_opx*(1+q4opx)", None, "Derived", "公司說法換算 FY2026 營業費用約 €223M（investing.com 簡報摘要）", "—")
inp("oi26", "FY2026 營業利益錨點（Derived）", "€M", None, "=gp26-opx26", None, "Derived", "—", "—")
inp("ni26", "FY2026 淨利錨點（Derived）", "€M", None, "=q1_ni+q2_ni+q3_ni+(q3_rev*(1+q4g)*q4gm-q3_opx*(1+q4opx)-q4fin)*(1-tax)", None, "Derived", "前三季實績＋第四季（營業利益 − 財務費用）×（1 − 稅率）", "—")
inp("eps26", "FY2026 EPS 錨點（Derived）", "€", None, "=q1_eps+q2_eps+q3_eps+(ni26-q1_ni-q2_ni-q3_ni)/shares", None, "Derived", "前三季 EPS 實績＋第四季淨利 ÷ 股數", "共識 4.33（marketscreener）／4.42（stockanalysis）")
inp("hb25", "FY2025 混合鍵合營收", "€M", 90, 120, 160, "Assumed", "公司不揭露。FT（經 tspasemiconductor 轉引）：2023 年 €36M；Morningstar（2025-02-21）：混合鍵合營收自 2023 年三倍（Interested-party）", "2025 年底累計訂單 150＋台（2024 年底未找到）；只用於 FY2025 拆分顯示")
inp("hb_sh26", "FY2026 混合鍵合營收占營收", "%", 0.18, 0.25, 0.35, "Assumed", "公司：2026 年前三季混合鍵合訂單超過 2025 全年兩倍（Q3-26 法說，Interested-party）；AI 相關占系統訂單約 60%（H1-26）", "FT（舊預測）：2026 年 €476M（約三分之一）；Sens 列低／高")
inp("hbm26", "FY2026 HBM 用混合鍵合營收（量產前）", "€M", None, 0, None, "Assumed", "公司：記憶體短缺使 HBM 混合鍵合導入延後（Q3-26 法說）；試產機台併入邏輯與其他（校準係數 k）", "—")
sec("F. 主流業務（傳統貼合機、封裝、電鍍、TC 鍵合；FY2027 起隨設備市場同字母情境）")
for s in SC:
    for y in (2027, 2028, 2029):
        inp(f"eqg{s}_{y % 100}", f"設備總額年增 {y}（{s}）", "%", None, EQG[s][0][y], None, "Derived", EQG[s][1], "markets/equipment Mkt 頁同字母情境（不自訂行業路徑）" if (s, y) == ("A", 2027) else "同上")
inp("el", "主流業務營收對設備市場年增的彈性", "x", 0.5, 1.0, 1.5, "Assumed", "無：公司稱主流市場（行動、車用、工業）2026 年復甦；車用約占 10%（Q3-26 法說）", "FY2025 主流業務 −7%（設備市場 +）時彈性不穩定，Sens 列 0.5／1.5")
sec("G. 毛利、營業費用、稅、股數")
inp("gm_prem", "混合鍵合相對主流業務的毛利率溢價（組合效果）", "pt", 0.0, 0.08, 0.15, "Assumed", "公司：第三、四季毛利率因產品組合變動（Q2-26、Q3-26 新聞稿）；長期毛利率指引 64–68%（投資人日 2026-06-19，Interested-party）", "FY2027 起毛利率＝FY2026 ＋ 溢價 ×（混合鍵合占比 − FY2026 占比）")
inp("gm_adj_C", "情境 C：FY2028 起毛利率額外調整（價格競爭）", "pt", -0.04, -0.02, 0.0, "Assumed", "無", "—")
inp("phi", "營業費用中變動部分占比", "%", 0.25, 0.40, 0.60, "Assumed", "FY2024 €200M、FY2025 €201M（營收 −3%）、FY2026 約 €223M（營收 +69%）：費用多為固定", "營業費用＝固定（1−phi）× FY2026 ＋ 變動 phi × FY2026 ÷ FY2026 營收 × 營收")
inp("opex_fix", "營業費用固定部分", "€M", None, "=(1-phi)*opx26", None, "Derived", "—", "—")
inp("opex_var", "營業費用變動部分占營收", "%", None, "=phi*opx26/rev26", None, "Derived", "—", "—")
inp("fin", "財務費用淨額（FY2027 起）", "€M", 10, 20, 30, "Assumed", "FY2025 €19.1M；2026 前三季約 €17.6M；€350M 4.5% 票據利息約 €16M，現金與存款 €592M 利息收入抵銷一部分", "—")
inp("tax", "有效稅率", "%", 0.12, 0.135, 0.16, "Verified", "公司：Q2-26 13.1%、Q3-26 13.3%（新聞稿；荷蘭創新盒）", "FY2025 14.5%（22.3 ÷ 153.9）")
inp("shares", "股數（Q3-26 淨利 ÷ EPS，加權平均）", "百萬股", None, "=q3_ni/q3_eps", None, "Derived", "107.2 ÷ 1.33 ≈ 80.6M；Q2-26 基本加權 80.04M、稀釋 80.93M（新聞稿）", "流通股 80.82M（stockanalysis）；可轉債 €175M 已轉換；每年 €100M 回購（2026-10-27 起）本版不建模")
sec("H. 估值、共識與對帳來源")
for s in SC:
    inp(f"pk_{s}", f"情境 {s}：設備市場見頂年度（日曆年；循環位置規則用）", "年", None, PEAK[s], None, "Derived", PEAK_SRC[s], "設備股共用規則（tools/cycle_position.py）：FY(t) 早於見頂年＝中段、等於＝見頂、晚於＝谷底；本公司會計年度＝日曆年" if s == "A" else "同上")
inp("px", "股價（2026-11-04 收盤）", "€", None, 152.0, None, "Verified", "Yahoo Finance 日線收盤 2026-11-04（BESI.AS；第三輪修正統一價格日）", "v0.2.1 為 2026-10-23 收盤 €145.10（stockanalysis）")
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重：情境 {s}", "%", None, w, None, "Assumed", "Andy 可改（AI 半導體 Project 共用設定 0.3／0.5／0.2）", "—")
inp("cons_rev26", "共識營收 FY2026", "€M", None, 1002, None, "Interested-party", "marketscreener 共識（頁面價格日 2026-10-09）", "stockanalysis：21 位分析師平均約 €1.0B（2026-10-23）")
inp("cons_eps26", "共識 EPS FY2026", "€", None, 4.334, None, "Interested-party", "marketscreener 共識（2026-10-09）", "stockanalysis 4.42（21 位，non-GAAP）")
inp("cons_rev27", "共識營收 FY2027", "€M", None, 1345, None, "Interested-party", "marketscreener 共識（2026-10-09，第三季財報前）", "第二來源：未找到")
inp("cons_eps27", "共識 EPS FY2027", "€", None, 6.448, None, "Interested-party", "marketscreener 共識（2026-10-09）", "第二來源：未找到")
inp("cons_rev28", "共識營收 FY2028", "€M", None, 1649, None, "Interested-party", "marketscreener 共識（2026-10-09）", "第二來源：未找到")
inp("cons_eps28", "共識 EPS FY2028", "€", None, 8.483, None, "Interested-party", "marketscreener 共識（2026-10-09）", "第二來源：未找到")
inp("lt_lo", "公司長期營收目標 下緣", "€M", None, 1700, None, "Interested-party", "投資人日 2026-06-19（quartr 摘要）：長期營收 €1.7–2.2B（前次 €1.5–1.9B）、營業利益率 45–55%；目標年度未載明", "2025 年版目標 €1.5–1.9B（Reuters／Yahoo 2025-06-12）")
inp("lt_hi", "公司長期營收目標 上緣", "€M", None, 2200, None, "Interested-party", "同上", "—")
inp("hb_cum25", "混合鍵合累計訂單 2025 年底", "台", None, 150, None, "Verified", "公司 Q4-25 新聞稿：18 家客戶、累計 150＋台", "—")
inp("hb_cum26q3", "混合鍵合累計訂單 2026 年第三季", "台", None, 215, None, "Interested-party", "investing.com Q3-26 簡報摘要：23 家客戶、累計 215＋台", "gurufocus 法說摘要同")

sec("O. 目標時點（由股價日自動算；觀察名單的股價日停在凍結日）")
inp("px_d", "股價日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "錨點日；每週換價由 tools/weekly_px/hook.py 換成最新收盤日", "—")
inp("tgt_d", "目標時點（股價日＋12 個月）", "日期", None, "=EDATE(px_d,12)", None, "Derived", "同業倍數用「現在起算未來 12 個月」的共識；本公司用「目標時點起算未來 12 個月」的每股盈餘", "前版寫死月份，現改由股價日自動算")
inp("ntm_a", "目標時點起算 12 個月，落在 FY2027 的比例", "%", None, "=MAX(0,MIN(1,(DATE(2027,12,31)-tgt_d)/365))", None, "Derived", "（FY2027 會計年度底 − 目標時點）÷ 365", "—")
inp("ntm_c", "目標時點起算 12 個月，落在 FY2029 的比例", "%", None, "=MAX(0,MIN(1,(tgt_d-DATE(2027,12,31))/365))", None, "Derived", "目標時點過了 FY2027 會計年度底才大於 0", "—")
inp("ntm_b", "目標時點起算 12 個月，落在 FY2028 的比例", "%", None, "=1-ntm_a-ntm_c", None, "Derived", "其餘部分", "—")

# BESI_OVERRIDE（v0.2.4 起，敏感度快照用，besi/sens_besi.py；「鍵=@lo／@hi／*倍數／數值；…」＝該鍵的基準欄改取 In 頁低／高欄、乘倍數或改數值；正式建置不設）
OVR = dict(kv.split("=", 1) for kv in os.environ.get("BESI_OVERRIDE", "").split(";") if "=" in kv)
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
        else:
            _new = {"@lo": lo, "@hi": hi}[ov] if ov.startswith("@") else float(ov)
        assert _new is not None, (key, ov)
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
for col, w in zip("ABCDEFGHI", [12, 60, 10, 9, 11, 9, 18, 70, 70]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"

def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- Q：實績 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績（百萬歐元；EPS 為歐元）。會計年度＝日曆年。藍字＝輸入；黑字＝公式（Derived）。季資料取自公司新聞稿（GlobeNewswire 轉載），年資料另以 stockanalysis 核對"
Q["A2"] = "FY2026 第三季（2026-07～09）已於 2026-10-22 公布並納入（J 欄）；第四季與全年預定 2027-02-25 公布（公司財務行事曆）。公布後更新本頁與 In 頁 q4g、q4gm、q4opx"
hdr(Q, 3, ["項目", "FY2024", "25Q1", "25Q2", "25Q3", "25Q4", "FY2025", "26Q1", "26Q2", "26Q3", "標記", "來源1", "來源2／說明"])
QR = {}
def qrow(r, key, label, vals, tag, s1, s2, fmt="#,##0.0"):
    QR[key] = r
    Q.cell(r, 1, label)
    for j, v in zip("BCDEFGHIJ", vals):
        if v is None: continue
        c = Q[f"{j}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    Q.cell(r, 11, tag); Q.cell(r, 12, s1); Q.cell(r, 13, s2)
qrow(4, "rev", "營收", [607.5, 144.1, 148.1, 132.7, 166.4, 591.3, 184.9, 249.9, 283.4], "Verified",
     "公司新聞稿：Q4-25／FY2025（2026-02-19）、Q2-26（2026-07-23）、Q3-26（2026-10-22）", "stockanalysis 年度：FY2024 607.47、FY2025 591.33；investing.com Q3-26 簡報摘要 283.4")
qrow(5, "gp", "毛利", [395.9, 91.7, 93.7, 82.6, 106.2, 374.3, 117.4, 164.1, 184.8], "Verified（26Q3 Derived）",
     "公司新聞稿；26Q3＝營收 283.4 × 毛利率 65.2%（簡報摘要）", "stockanalysis：FY2025 374.27、FY2024 395.94")
qrow(6, "gm", "毛利率", [f"={c}5/{c}4" for c in "BCDEFGHIJ"], "Derived", "—", "公司：FY2025 63.3%、26Q2 65.7%、26Q3 65.2%", "0.0%")
qrow(7, "opx", "營業費用（銷管＋研發，毛利 − 營業利益）", [f"={c}5-{c}8" for c in "BCDEFGHIJ"], "Derived", "—", "公司：26Q2 55.3、26Q3 55.1")
qrow(8, "oi", "營業利益", [195.6, 39.3, 43.5, 34.1, 56.2, 173.1, 63.9, 108.8, 129.7], "Verified", "公司新聞稿", "stockanalysis：FY2025 173.06、FY2024 195.59")
qrow(9, "fin", "財務費用淨額", [7.1, 3.0, 5.7, 5.1, 5.3, 19.1, 5.2, 6.3, "=J8-J10/(1-0.133)"], "Verified（26Q3 Derived）", "公司新聞稿；26Q3＝營業利益 − 淨利 ÷（1 − 13.3%）", "—")
qrow(10, "ni", "淨利", [182.0, 31.5, 32.1, 25.3, 42.8, 131.6, 51.6, 89.0, 107.2], "Verified", "公司新聞稿（FY2024 含 €18.2M 稅務利益）", "stockanalysis：FY2025 131.64、FY2024 181.99")
qrow(11, "eps", "EPS（基本，歐元）", [2.31, 0.40, 0.40, 0.32, 0.54, 1.66, 0.65, 1.11, 1.33], "Verified", "公司新聞稿", "stockanalysis 稀釋 EPS：FY2025 1.66、FY2024 2.30", "0.00")
qrow(12, "ord", "訂單", [586.7, 131.9, 128.0, 174.7, 250.4, 685.0, 269.7, 292.9, 342.6], "Verified", "公司新聞稿", "近 12 月訂單 €1.2B（Q3-26）")
qrow(13, "ck", "檢查：四季合計 − 全年（營收、淨利；B、C 欄）", ["=SUM(C4:F4)-G4", "=SUM(C10:F10)-G10"], "—", "—", "—")
for nm, rr in (("rev", 4), ("gp", 5), ("opx", 7), ("oi", 8), ("ni", 10), ("eps", 11)):
    defname(f"a25_{nm}", f"Q!$G${rr}")
    for q, c in (("q1", "H"), ("q2", "I"), ("q3", "J")):
        defname(f"{q}_{nm}", f"Q!${c}${rr}")
Q.column_dimensions["A"].width = 46
for c in "BCDEFGHIJ": Q.column_dimensions[c].width = 11
Q.column_dimensions["K"].width = 22; Q.column_dimensions["L"].width = 80; Q.column_dimensions["M"].width = 80
Q.freeze_panes = "B4"

# ---------------- 推導引擎（PL 三情境各一個區塊；Sens 每個案例一個區塊） ----------------
COL = {y: chr(ord("C") + y - 2025) for y in range(2025, 2031)}   # C＝2025 … H＝2030
HB = {"A": "hbp_{y}_hi", "B": "hbp_{y}", "C": "hbp_{y}_lo"}
DEFP = dict(scn="A", den="", stk="", beta="beta_stk", dlt="dlt", gt="g_tail", hb=None, att=None, thr="thr", asp="asp", shm=None, shl=None,
            hbsh="hb_sh26", el="el", prem="gm_prem", gmadj=True, F="opex_fix", v="opex_var", fin="fin", tax="tax", rev26="rev26", gp26="gp26", opx26="opx26", ni26="ni26", eps26="eps26",
            hsx=None, cwm=None)   # v0.13：Wattonomics 錨定案例用（hsx＝HBM 位元替換、cwm＝CoWoS 片數乘數）；預設不變

def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and P["hsx"] is None and P["cwm"] is None and s != "A":   # v0.2.4 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 於 CY2027 起 HBM 出貨位元與 CoWoS 晶圓需求 × wta（＝另一側讀數比值）；情境 A 不縮放
        P["hsx"] = {y: (f"hs{s}_{y % 100}*wta_{y % 100}" if y >= 2027 else f"hs{s}_{y % 100}") for y in YRS}
        P["cwm"] = {y: f"wta_{y % 100}" for y in (2027, 2028, 2029)}
        P["kfix"] = True   # 校準係數 k 的分母用未縮放的 CY2027 CoWoS（FY2026 錨點是已發生的實績，另一側讀數只改 CY2027 起的部署，不重新校準 k）
    hb = P["hb"] if P["hb"] is not None else HB[s]
    att = P["att"] or ("att" + s + "_{y}")
    shm = P["shm"] or f"shm_{s}"; shl = P["shl"] or f"shl_{s}"
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "2025", "2026", "2027", "2028", "2029", "2030", "說明"]); r += 1
    def row(key, label, unit, fs, fmt="#,##0.0", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for y, f in fs.items():
            ws[f"{COL[y]}{r}"] = f; ws[f"{COL[y]}{r}"].number_format = fmt
        ws.cell(r, 9, note); R[key] = r; r += 1
    ws.cell(r, 1, "A. HBM 混合鍵合（日曆年；與韓美同一晶粒口徑）").font = BOLD; r += 1
    row("ship", "HBM 出貨位元", "EB", {**{y: (f"={P['hsx'][y]}" if P['hsx'] else f"=hs{s}_{y % 100}") for y in YRS}, 2030: f"=G{r}*(1+{P['gt']})"}, fmt="0.00", note="markets/memory 同字母情境；2030＝2029 ×（1＋g_tail）")
    row("den", "DRAM 晶粒容量", "Gb", {y: f"=den_{y % 100}{P['den']}" for y in range(2025, 2031)}, fmt="0.0")
    row("dies", "核心晶粒數＝位元 × 8000 ÷ 容量", "百萬顆", {y: f"={COL[y]}{R['ship']}*8000/{COL[y]}{R['den']}" for y in range(2025, 2031)}, fmt="#,##0", note="1 EB＝8×10⁹ Gb；每顆核心晶粒鍵合一次")
    row("stk", "平均堆疊層數", "層", {y: f"=stk_{y % 100}{P['stk']}" for y in range(2025, 2031)}, fmt="0.0")
    row("lf", "層數加權（每顆晶粒鍵合時間）", "x", {y: f"=1+{P['beta']}*({COL[y]}{R['stk']}-$C{R['stk']})/4" for y in range(2025, 2031)}, fmt="0.000")
    row("hb", "混合鍵合占比", "%", {y: "=" + hb.format(y=y % 100) for y in range(2025, 2031)}, fmt="0.0%", note={"A": "情境 A：Disco 模型高值", "B": "情境 B：Disco 模型基準值", "C": "情境 C：Disco 模型低值"}[s] if P["hb"] is None else "")
    row("cap", "混合鍵合產能需求（晶粒 × 層數加權 × 混合鍵合占比）", "百萬顆當量", {y: f"={COL[y]}{R['dies']}*{COL[y]}{R['lf']}*{COL[y]}{R['hb']}" for y in range(2025, 2031)}, fmt="#,##0")
    row("tools", "所需機台＝產能需求 ÷ 每台年產能", "台", {y: f"={COL[y]}{R['cap']}/{P['thr']}" for y in range(2025, 2031)}, fmt="#,##0")
    row("newt", "新機需求＝MAX(0, 下一年 − 本年)＋汰換 × 本年", "台", {y: f"=MAX(0,{COL[y+1]}{R['tools']}-{COL[y]}{R['tools']})+{P['dlt']}*{COL[y]}{R['tools']}" for y in YRS}, fmt="#,##0", note="機台在產能需要前一年購入")
    ws.cell(r, 1, "B. 邏輯混合鍵合（SoIC 類；日曆年）").font = BOLD; r += 1
    um = lambda y: "1" if y < 2028 else f"um{y % 100}_{s}"
    row("cow", "AI 先進封裝晶圓需求＝台積電 CoWoS 需求 × 情境顆數係數", "千片", {**{y: f"=cow_{y % 100}*{um(y)}" + (f"*{P['cwm'][y]}" if P['cwm'] and y in P['cwm'] else "") for y in (2026, 2027, 2028, 2029)}, 2030: f"=G{r}*(1+{P['gt']})"}, fmt="#,##0", note="2030＝2029 ×（1＋g_tail）")
    row("att", "混合鍵合占 AI 先進封裝晶圓比例", "%", {y: "=" + att.format(y=y % 100) for y in range(2026, 2031)}, fmt="0.0%")
    row("idx", "混合鍵合邏輯晶圓（需求指數）", "千片當量", {y: f"={COL[y]}{R['cow']}*{COL[y]}{R['att']}" for y in range(2026, 2031)}, fmt="#,##0.0")
    row("newl", "新機需求指數＝MAX(0, 下一年 − 本年)＋汰換 × 本年", "千片當量", {y: f"=MAX(0,{COL[y+1]}{R['idx']}-{COL[y]}{R['idx']})+{P['dlt']}*{COL[y]}{R['idx']}" for y in range(2026, 2030)}, fmt="#,##0.0")
    ws.cell(r, 1, "C. 損益（會計年度；FY2026＝錨點）").font = BOLD; r += 1
    row("hbm", "HBM 混合鍵合營收＝新機 × 單價 × BESI 份額", "€M", {2025: "=0", 2026: "=hbm26", **{y: f"={COL[y]}{R['newt']}*{P['asp']}*{shm}" for y in (2027, 2028, 2029)}}, note="FY2025–26 尚未量產（Assumed 0）")
    row("lgc", "邏輯與其他混合鍵合營收", "€M", {2025: "=hb25", 2026: f"={P['rev26']}*{P['hbsh']}-hbm26", **{y: f"=$D{r + 1}*{COL[y]}{R['newl']}*{shl}" for y in (2027, 2028, 2029)}}, note="FY2026＝錨點營收 × 混合鍵合占比；FY2027 起＝k × 新機需求指數 × 相對份額")
    row("k", "校準係數 k＝FY2026 邏輯混合鍵合營收 ÷ FY2026 新機需求指數", "€M／千片當量", {2026: (f"=D{R['lgc']}/(MAX(0,cow_27*E{R['att']}-D{R['idx']})+{P['dlt']}*D{R['idx']})" if P.get("kfix") else f"=D{R['lgc']}/D{R['newl']}")}, fmt="0.000", note="只用 FY2026（台積電 CoWoS 需求自 2026 起）；不使用共識")
    row("hbr", "混合鍵合營收合計", "€M", {y: f"={COL[y]}{R['hbm']}+{COL[y]}{R['lgc']}" for y in YRS})
    row("main", "主流業務營收（晶粒貼合、封裝、電鍍、TC 鍵合）", "€M", {2025: "=a25_rev-hb25", 2026: f"={P['rev26']}-D{R['hbr']}", **{y: f"={COL[y-1]}{r}*(1+{P['el']}*eqg{s}_{y % 100})" for y in (2027, 2028, 2029)}}, note="FY2027 起＝前一年 ×（1＋彈性 × 設備總額年增，markets/equipment 同字母）")
    row("rev", "營收", "€M", {y: f"={COL[y]}{R['hbr']}+{COL[y]}{R['main']}" for y in YRS})
    row("hsh", "混合鍵合占營收", "%", {y: f"={COL[y]}{R['hbr']}/{COL[y]}{R['rev']}" for y in YRS}, fmt="0.0%")
    adj = {2027: "0", 2028: "gm_adj_C" if (s == "C" and P["gmadj"]) else "0", 2029: "gm_adj_C" if (s == "C" and P["gmadj"]) else "0"}
    row("gm", "毛利率", "%", {2025: "=a25_gp/a25_rev", 2026: f"={P['gp26']}/{P['rev26']}", **{y: f"=$D{r}+{P['prem']}*({COL[y]}{R['hsh']}-$D{R['hsh']})+{adj[y]}" for y in (2027, 2028, 2029)}}, fmt="0.0%", note="FY2026＝錨點；FY2027 起＝FY2026＋溢價 × 混合鍵合占比變化（情境 C 另扣價格競爭）")
    row("gp", "毛利", "€M", {2025: "=a25_gp", 2026: f"={P['gp26']}", **{y: f"={COL[y]}{R['rev']}*{COL[y]}{R['gm']}" for y in (2027, 2028, 2029)}})
    row("opx", "營業費用", "€M", {2025: "=a25_opx", 2026: f"={P['opx26']}", **{y: f"={P['F']}+{P['v']}*{COL[y]}{R['rev']}" for y in (2027, 2028, 2029)}}, note="固定＋變動 × 營收")
    row("oi", "營業利益", "€M", {y: f"={COL[y]}{R['gp']}-{COL[y]}{R['opx']}" for y in YRS})
    row("oim", "營業利益率", "%", {y: f"={COL[y]}{R['oi']}/{COL[y]}{R['rev']}" for y in YRS}, fmt="0.0%")
    row("ni", "淨利", "€M", {2025: "=a25_ni", 2026: f"={P['ni26']}", **{y: f"=({COL[y]}{R['oi']}-{P['fin']})*(1-{P['tax']})" for y in (2027, 2028, 2029)}})
    row("eps", "EPS", "€", {2025: "=a25_eps", 2026: f"={P['eps26']}", **{y: f"={COL[y]}{R['ni']}/shares" for y in (2027, 2028, 2029)}}, fmt="0.00")
    row("units", "混合鍵合營收隱含機台數＝營收 ÷ 單價（對帳用）", "台", {y: f"={COL[y]}{R['hbr']}/{P['asp']}" for y in YRS}, fmt="#,##0")
    R["end"] = r
    return R

# ---------------- PL ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — BESI 損益（€M；FY2025 實績，FY2026 錨點＝前三季實績＋第四季指引，FY2027–FY2029 為模型）。三情境各一個完整推導區塊（見下方），本頁頂端為摘要"
PB = {}; r0 = 40
_um = lambda y, s: f"{TI[f'um{y}_{s}'][0][1]:.2f}"   # v0.2.8：標題的顆數係數改讀上游（原寫死 B ×0.8／0.85、C ×0.6）
TITLES = {"A": "情境 A（順利）：markets/memory、台積電顆數係數、markets/equipment 皆取 A；HBM 混合鍵合取 Disco 高值；邏輯導入快；份額守住",
          "B": f"情境 B（平平）：上游皆取 B（2028 顆數 ×{_um(28, 'B')}、2029 ×{_um(29, 'B')}；設備 2028 見頂）；HBM 混合鍵合取 Disco 基準；份額小降",
          "C": f"情境 C（不如預期）：上游皆取 C（2028 顆數 ×{_um(28, 'C')}、2029 ×{_um(29, 'C')}；設備 2027 見頂、2028 年下滑）；HBM 混合鍵合取 Disco 低值；邏輯導入慢、份額流失、毛利率下調"}
for s in SC:
    PB[s] = engine(PL, r0, TITLES[s], scn=s); r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "說明"])
sr = 4; SUMR = {}
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in (("rev", "營收", "€M", "#,##0.0"), ("hbr", "  混合鍵合", "€M", "#,##0.0"), ("main", "  主流業務", "€M", "#,##0.0"),
                                ("gm", "毛利率", "%", "0.0%"), ("oi", "營業利益", "€M", "#,##0.0"), ("oim", "營業利益率", "%", "0.0%"), ("ni", "淨利", "€M", "#,##0.0"), ("eps", "EPS", "€", "0.00")):
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in YRS:
            PL[f"{COL[y]}{sr}"] = f"={COL[y]}{PB[s][key]}"; PL[f"{COL[y]}{sr}"].number_format = fmt
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
PL.cell(sr, 1, "核對：FY2026 三情境相同（營收、EPS 差額合計，應為 0）").font = BOLD
PL[f"C{sr}"] = f"=ABS(D{SUMR[('A','rev')]}-D{SUMR[('B','rev')]})+ABS(D{SUMR[('A','rev')]}-D{SUMR[('C','rev')]})+ABS(D{SUMR[('A','eps')]}-D{SUMR[('C','eps')]})"
PL.column_dimensions["A"].width = 56; PL.column_dimensions["B"].width = 14; PL.column_dimensions["I"].width = 50
for c in "CDEFGH": PL.column_dimensions[c].width = 12
PL["H3"] = "說明"; PL["H3"].font = BOLD; PL["H3"].fill = HDR
PL["H5"] = "FY2026 為錨點（前三季實績＋第四季指引），三情境相同；情境差異從 FY2027 起"

# ---------------- Units ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — HBM 晶粒 → 混合鍵合產能 → 機台；AI 先進封裝晶圓 → 邏輯混合鍵合需求指數（日曆年；三情境，引用 PL 區塊）"
hdr(UN, 3, ["項目", "單位", "2025", "2026", "2027", "2028", "2029", "2030", "說明"])
ur = 4; UR = {}
for s in SC:
    UN.cell(ur, 1, f"情境 {s}").font = BOLD; ur += 1
    for key, lab, unit, fmt, y0, y1 in (("ship", "HBM 出貨位元", "EB", "0.00", 2025, 2031), ("dies", "核心晶粒數", "百萬顆", "#,##0", 2025, 2031),
                                        ("hb", "混合鍵合占比（HBM）", "%", "0.0%", 2025, 2031), ("tools", "HBM 混合鍵合所需機台", "台", "#,##0", 2025, 2031),
                                        ("newt", "HBM 混合鍵合新機需求", "台", "#,##0", 2025, 2030), ("cow", "AI 先進封裝晶圓需求", "千片", "#,##0", 2026, 2031),
                                        ("idx", "混合鍵合邏輯晶圓（需求指數）", "千片當量", "#,##0.0", 2026, 2031), ("newl", "邏輯新機需求指數", "千片當量", "#,##0.0", 2026, 2030),
                                        ("units", "混合鍵合營收隱含機台數", "台", "#,##0", 2025, 2030)):
        UN.cell(ur, 1, "  " + lab); UN.cell(ur, 2, unit)
        for y in range(y0, y1):
            UN[f"{COL[y]}{ur}"] = f"=PL!{COL[y]}{PB[s][key]}"; UN[f"{COL[y]}{ur}"].number_format = fmt
        UR[(s, key)] = ur; ur += 1
    ur += 1
UN.cell(ur, 9, "對照：混合鍵合累計訂單 2025 年底 150＋台、2026 年第三季 215＋台（公司）")
UN.column_dimensions["A"].width = 52; UN.column_dimensions["I"].width = 60

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值。跨公司規則：合理倍數＝10 年（2016–2025 年底）P/E 的分位，依循環位置：見頂年 25 分位、中段中位數、谷底 75 分位。循環位置依設備股共用規則（第 4 節）。本版未做先驗，無 Andy 合理 P/E 對照"
V["A2"] = "P/E 定義：日曆年底收盤價 ÷ 當年 EPS（本公司會計年度＝日曆年）。兩個來源各自取分位再平均（tools/valuation_rule.py 的多來源慣例）"
V.cell(4, 1, "0. 目標價與上檔空間").font = BOLD
hdr(V, 5, ["項目", "數值", "", "", "說明"])
VAL = {}
V.cell(6, 1, "目標價（12 個月，情境加權）"); V.cell(7, 1, "上檔空間（目標價 ÷ 現價 − 1）")
V.cell(8, 1, "情境 A 隱含價（順利）"); V.cell(9, 1, "情境 B 隱含價（平平）"); V.cell(10, 1, "情境 C 隱含價（不如預期）")
V.cell(11, 1, "情境權重 A／B／C")
for j, s in enumerate(SC): V.cell(11, 2 + j, f"=tp_w{s}").number_format = "0%"
V.cell(11, 5, "In 頁 tp_wA／tp_wB／tp_wC（Assumed，Andy 可改）")
V.cell(12, 1, "目標價方法")
V.cell(12, 2, "P/E：各情境 FY2027 EPS（模型）× 依循環位置的十年（2016–2025 年底）P/E 分位（設備股共用規則：A、B 中段＝中位數，C 見頂＝25 分位），再以 0.3／0.5／0.2 加權。偏誤：2016–2022 年（混合鍵合前）倍數 8–27 倍，2023–25 年 54–80 倍（盈餘下滑、混合鍵合溢價），分位受兩段樣本拉扯")

V.cell(14, 1, "1. 十年 P/E（年底）— 兩個來源").font = BOLD
hdr(V, 15, ["年底", "來源1：macrotrends（BESIY）", "來源2：stockanalysis（年底市值 ÷ 淨利）", "兩者差距", "標記", "來源2 出處"])
MT = {2016: 12.14, 2017: 12.33, 2018: 8.01, 2019: 27.37, 2020: 26.94, 2021: 18.62, 2022: 18.21, 2023: 60.96, 2024: 53.84, 2025: None}
S2 = {2016: (None, "未找到（stockanalysis 只到 FY2021）"), 2017: (None, "未找到"), 2018: (None, "未找到"), 2019: (None, "未找到"), 2020: (None, "未找到"),
      2021: (20.63, "stockanalysis 比率頁"), 2022: (18.73, "stockanalysis"), 2023: (59.45, "stockanalysis"), 2024: (57.95, "stockanalysis"), 2025: (80.10, "stockanalysis（來源1 2025 年底未找到）")}
for i, y in enumerate(range(2016, 2026), 16):
    V.cell(i, 1, f"{y}-12")
    if MT[y] is not None: V.cell(i, 2, MT[y]).font = BLUE
    if S2[y][0] is not None: V.cell(i, 3, S2[y][0]).font = BLUE
    V.cell(i, 4, f'=IF(OR(B{i}="",C{i}=""),"",B{i}-C{i})')
    for c in "BCD": V[f"{c}{i}"].number_format = "0.0"
    V.cell(i, 5, "Interested-party（資料商）"); V.cell(i, 6, S2[y][1])
V.cell(26, 1, "說明：macrotrends 以美國 ADR（BESIY）年底股價 ÷ 近 12 月 EPS（美元）；2025 年底值未找到（頁面最近一筆為 2025-06-17 的 60.7）。stockanalysis 以年底市值 ÷ 淨利（歐元），只有 2021–2025。兩源各自取分位再平均")
V.cell(28, 1, "2. 分位").font = BOLD
hdr(V, 29, ["統計", "採用（兩來源平均）", "來源1", "來源2", "用途"])
for i, (nm, p, use) in enumerate((("25 分位", 0.25, "見頂年"), ("中位數", 0.5, "中段"), ("75 分位", 0.75, "谷底")), 30):
    V.cell(i, 1, nm); V.cell(i, 5, use)
    V.cell(i, 3, f"=PERCENTILE(B16:B25,{p})"); V.cell(i, 4, f"=PERCENTILE(C16:C25,{p})"); V.cell(i, 2, f"=ROUND(AVERAGE(C{i},D{i}),2)")
    for c in "BCD": V[f"{c}{i}"].number_format = "0.0"
V.cell(33, 1, "年數"); V["C33"] = "=COUNT(B16:B25)"; V["D33"] = "=COUNT(C16:C25)"
defname("pe_peak", "Val!$B$30"); defname("pe_mid", "Val!$B$31"); defname("pe_trough", "Val!$B$32")

V.cell(35, 1, "4. 循環位置（設備股共用規則；見頂年度讀設備市場模型，不在本模型另訂）").font = BOLD
V.cell(36, 1, CP.rule_text(PEAK) + "。本公司會計年度＝日曆年，FY(t) 直接對照日曆年 t")
hdr(V, 37, ["情境", "設備市場見頂年度", "FY2027 對照日曆年", "判定", "倍數", "規則"])
for i, s in enumerate(SC, 38):
    V.cell(i, 1, s); V.cell(i, 2, f"=pk_{s}"); V.cell(i, 3, 2027).font = BLUE
    V.cell(i, 4, "=" + CP.excel_rule(f"C{i}", f"pk_{s}"))
    V.cell(i, 5, f'=IF(D{i}="見頂",pe_peak,IF(D{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 6, "tools/cycle_position.py")
V.cell(42, 1, "5. 隱含股價（歐元）：規則值＝FY2027 EPS × 依循環位置的倍數；其餘倍數僅供參考").font = BOLD
hdr(V, 43, ["情境", "EPS 年度", "EPS", "倍數類型", "倍數", "隱含股價", "相對現價", "備註"])
vr = 44
for s in SC:
    for y, typ, nm in ((2027, f"E{38 + SC.index(s)}", "rule"), (2027, "pe_peak", "參考：25 分位"), (2027, "pe_mid", "參考：中位數"), (2027, "pe_trough", "參考：75 分位"),
                       (2028, "pe_peak", "參考：25 分位"), (2028, "pe_mid", "參考：中位數"), (2028, "pe_trough", "參考：75 分位")):
        V.cell(vr, 1, s); V.cell(vr, 2, f"FY{y}"); V.cell(vr, 3, f"=PL!{COL[y]}{SUMR[(s,'eps')]}").number_format = "0.00"
        V.cell(vr, 4, nm if nm != "rule" else f'="規則值："&D{38 + SC.index(s)}'); V.cell(vr, 5, f"={typ}").number_format = "0.0"
        V.cell(vr, 6, f"=C{vr}*E{vr}").number_format = "#,##0.0"; V.cell(vr, 7, f"=F{vr}/px-1").number_format = "0%"
        if nm == "rule":
            for c in range(1, 9): V.cell(vr, c).fill = KEY
            VAL[s] = vr
        vr += 1
for i, s in zip((8, 9, 10), SC):
    V.cell(i, 2, f"=F{VAL[s]}").number_format = "#,##0.0"; V.cell(i, 5, f"Val!F{VAL[s]}：FY2027 EPS × 規則倍數")
V.cell(6, 2, "=tp_wA*B8+tp_wB*B9+tp_wC*B10").number_format = "#,##0.0"; V.cell(6, 5, "權重 × 三情境隱含價")
V.cell(7, 2, "=B6/px-1").number_format = "0.0%"; V.cell(7, 5, "現價見第 6 節")
for c in range(1, 6): V.cell(6, c).fill = KEY
V.cell(vr + 1, 1, "6. 目前倍數").font = BOLD
hdr(V, vr + 2, ["項目", "A", "B", "C", "備註"])
fr = vr + 3
V.cell(fr, 1, "現價（2026-11-04 收盤）"); V.cell(fr, 2, "=px").number_format = "#,##0.00"; PXROW = fr; fr += 1
for y in (2026, 2027, 2028):
    V.cell(fr, 1, f"現價 ÷ FY{y} EPS（模型）")
    for j, s in enumerate(SC): V.cell(fr, 2 + j, f"=px/PL!{COL[y]}{SUMR[(s,'eps')]}").number_format = "0.0"
    fr += 1
V.cell(fr, 1, "近 12 月 P/E（stockanalysis，2026-10-23）"); V.cell(fr, 2, 39.84).font = BLUE; V.cell(fr, 5, "近 12 月 EPS 3.64（同站）"); fr += 1
V.cell(fr, 1, "現價 ÷ 共識 FY2027 EPS（marketscreener 6.448）"); V.cell(fr, 2, "=px/cons_eps27").number_format = "0.0"; fr += 1
V.cell(fr, 1, "現價隱含倍數 ÷ 規則倍數（情境 A，FY2027）"); V.cell(fr, 2, f"=B{fr-4}/E38").number_format = "0.00"; V.cell(fr, 5, ">1＝現價高於規則給的倍數")
V.column_dimensions["A"].width = 50
for c in "BCDEFG": V.column_dimensions[c].width = 16
V.column_dimensions["F"].width = 60

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A）：對 FY2027、FY2028 營收與 EPS 的影響。每個案例是一個完整的推導區塊（本頁下方，與 PL 同一引擎；校準係數 k 在各區塊內重算）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收 €M", "FY2027 EPS €", "相對基準", "FY2028 營收 €M", "FY2028 EPS €", "相對基準"])
cases = [("HBM 混合鍵合 Disco 基準", "2028 5%、2029 15%、2030 25%", dict(hb="hbp_{y}")), ("HBM 混合鍵合 Disco 低值", "2028 0、2029 5%、2030 10%", dict(hb="hbp_{y}_lo")),
         ("邏輯導入 低（×0.7）", "2028 起各年比例 × 0.7", dict(att="attA_{y}_lo")), ("邏輯導入 高（×1.3）", "", dict(att="attA_{y}_hi")),
         ("邏輯導入 取情境 B 路徑", "", dict(att="attB_{y}")),
         ("FY2026 混合鍵合占比 18%", "k 較低、主流業務基期較高", dict(hbsh="hb_sh26_lo")), ("FY2026 混合鍵合占比 35%", "k 較高、主流業務基期較低", dict(hbsh="hb_sh26_hi")),
         ("機台有效產出 600／時", "機台數較多", dict(thr="(uph_lo*8760*util/1000000)")), ("機台有效產出 1,500／時", "", dict(thr="(uph_hi*8760*util/1000000)")),
         ("HBM 機台單價 €2.0M", "", dict(asp="asp_lo")), ("HBM 機台單價 €3.5M", "", dict(asp="asp_hi")),
         ("BESI HBM 份額 −10pt", "50%", dict(shm="shm_A_lo")), ("BESI HBM 份額 +10pt", "70%", dict(shm="shm_A_hi")),
         ("邏輯相對份額 0.9", "", dict(shl="shl_A_lo")),
         ("晶粒容量 低", "各年取低值（晶粒較多）", dict(den="_lo")), ("晶粒容量 高", "各年取高值（晶粒較少）", dict(den="_hi")),
         ("汰換比例 5%", "", dict(dlt="dlt_lo")), ("汰換比例 15%", "", dict(dlt="dlt_hi")),
         ("主流業務彈性 0.5", "", dict(el="el_lo")), ("主流業務彈性 1.5", "", dict(el="el_hi")),
         ("混合鍵合毛利溢價 0", "", dict(prem="gm_prem_lo")), ("混合鍵合毛利溢價 15pt", "", dict(prem="gm_prem_hi")),
         ("營業費用變動比例 25%", "", dict(F="(1-phi_lo)*opx26", v="phi_lo*opx26/rev26")), ("營業費用變動比例 60%", "", dict(F="(1-phi_hi)*opx26", v="phi_hi*opx26/rev26")),
         ("第四季營收 −5%", "錨點較低 → k、主流基期較低", dict(rev26="(q1_rev+q2_rev+q3_rev+q3_rev*(1+q4g_lo))")), ("第四季營收 +5%", "", dict(rev26="(q1_rev+q2_rev+q3_rev+q3_rev*(1+q4g_hi))")),
         ("稅率 16%", "", dict(tax="tax_hi"))]
def put_case(i, name, setting, R, pre=""):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    SE[f"C{i}"] = f"={pre}E{R['rev']}"; SE[f"D{i}"] = f"={pre}E{R['eps']}"; SE[f"F{i}"] = f"={pre}F{R['rev']}"; SE[f"G{i}"] = f"={pre}F{R['eps']}"
    SE[f"E{i}"] = f"=D{i}/D$4-1"; SE[f"H{i}"] = f"=G{i}/G$4-1"
    for c in "CF": SE[f"{c}{i}"].number_format = "#,##0"
    for c in "DG": SE[f"{c}{i}"].number_format = "0.00"
    for c in "EH": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"], "PL!")
SB = {}
for n, (nm, setting, ov) in enumerate(cases):
    SB[nm] = engine(SE, 60 + n * 45, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
    put_case(5 + n, nm, setting, SB[nm])
nn = 5 + len(cases)
put_case(nn, "情境 B", "上游皆取 B；HBM 混合鍵合基準；邏輯導入、份額取 B", PB["B"], "PL!")
put_case(nn + 1, "情境 C", "上游皆取 C；HBM 混合鍵合低值；邏輯導入慢、份額流失、毛利率下調", PB["C"], "PL!")
SENS_LAST = nn + 1
SE.cell(nn + 3, 1, "讀法：機台比產能早一年買，FY2027 的營收看 CY2027→2028 的需求增量。邏輯段的校準係數 k 由 FY2026 營收推得，導入比例的水準被 k 吸收，只有比例的變化（斜率）影響之後各年；FY2026 混合鍵合占比同時改變 k 與主流業務基期，兩者方向相反。")
SE.column_dimensions["A"].width = 40; SE.column_dimensions["B"].width = 40
for c in "CDEFGH": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 共識、公司長期目標、累計訂單。只作事後對照，不為對上數字而調整參數。差距 > 10% 的原因見 README"
hdr(RC, 3, ["項目", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "對照來源", "說明"])
rr_ = 4
def rec(label, ref, getter, src, note="", fmt="#,##0", pt=False):
    global rr_
    RC.cell(rr_, 1, label); RC.cell(rr_, 2, ref).number_format = fmt
    for j, s in enumerate(SC):
        cv, cd = 3 + 2 * j, 4 + 2 * j
        RC.cell(rr_, cv, getter(s)).number_format = fmt
        L = chr(64 + cv)
        RC.cell(rr_, cd, f"={L}{rr_}-B{rr_}" if pt else f"={L}{rr_}/B{rr_}-1").number_format = "0.0%"
    RC.cell(rr_, 9, src); RC.cell(rr_, 10, note); rr_ += 1
pl = lambda key, y=2026: (lambda s: f"=PL!{COL[y]}{SUMR[(s, key)]}")
RC.cell(rr_, 1, "A. FY2026 vs 共識（校準未使用）").font = BOLD; rr_ += 1
rec("營收", "=cons_rev26", pl("rev"), "marketscreener 共識（2026-10-09）", "錨點＝前三季實績＋第四季指引中點")
rec("EPS（歐元）", "=cons_eps26", pl("eps"), "marketscreener 共識（2026-10-09）", "stockanalysis 4.42", fmt="0.00")
RC.cell(rr_, 1, "B. FY2027–FY2028 vs 共識（第三季財報前的共識）").font = BOLD; rr_ += 1
rec("FY2027 營收", "=cons_rev27", pl("rev", 2027), "marketscreener")
rec("FY2027 EPS（歐元）", "=cons_eps27", pl("eps", 2027), "marketscreener", "", fmt="0.00")
rec("FY2028 營收", "=cons_rev28", pl("rev", 2028), "marketscreener")
rec("FY2028 EPS（歐元）", "=cons_eps28", pl("eps", 2028), "marketscreener", "", fmt="0.00")
RC.cell(rr_, 1, "C. 公司長期目標與累計訂單").font = BOLD; rr_ += 1
rec("FY2029 營收 vs 長期目標下緣 €1.7B", "=lt_lo", pl("rev", 2029), "投資人日 2026-06-19（目標年度未載明）", "Interested-party")
rec("FY2029 營收 vs 長期目標上緣 €2.2B", "=lt_hi", pl("rev", 2029), "同上")
rec("FY2026 混合鍵合隱含機台數 vs 2026 年前三季新增訂單（215 − 150）", "=hb_cum26q3-hb_cum25", lambda s: f"=PL!D{PB[s]['units']}", "公司：累計 150＋→ 215＋台", "口徑：營收（出貨）vs 訂單；邏輯機台單價可能與 HBM 不同")
RC.column_dimensions["A"].width = 60
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 60

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司新聞稿經 GlobeNewswire／stocktitan 轉載；法說與簡報取自摘要頁，原文待人工複核）"; SO["A1"].font = BOLD
srcs = [("公司：Q3-26 與前九月實績（2026-10-22；investing.com 簡報摘要）", "https://www.investing.com/news/company-news/besi-q3-2026-slides-revenue-doubles-net-margin-hits-38-93CH-4966911"),
 ("gurufocus：Q3-26 法說重點（混合鍵合 23 家客戶、215＋台、策略檢討、回購 €100M）", "https://www.gurufocus.com/news/9137691/be-semiconductor-industries-nv-besiy-q3-2026-earnings-call-highlights-revenue-more-than-doubles-as-hybrid-bonding-momentum-builds"),
 ("公司：Q2-26 與上半年實績（2026-07-23；stocktitan 轉載全文）", "https://www.stocktitan.net/news/BESIY/be-semiconductor-industries-n-v-announces-q2-26-and-h1-26-v0syj60xvlwf.html"),
 ("公司：Q2-26 新聞稿（besi.com）", "https://www.besi.com/investor-relations/press-releases/details/be-semiconductor-industries-nv-announces-q2-26-and-h1-26-results/"),
 ("公司：Q4-25 與 2025 全年實績（2026-02-19；stocktitan 轉載全文）", "https://www.stocktitan.net/news/BESIY/be-semiconductor-industries-n-v-announces-q4-25-and-full-year-2025-1hedov9aoxsi.html"),
 ("公司：財務行事曆（2027-02-25 公布 2026 全年）", "https://www.besi.com/investor-relations/financial-calendar/"),
 ("quartr：投資人日 2026 摘要（長期營收 €1.7–2.2B、營業利益率 45–55%）", "https://quartr.com/events/be-semiconductor-industries-n-v-besi-investor-day-2026_3eFihPox"),
 ("公司產品頁：Datacon 8800 CHAMEO ultra plus AC（2,000 CPH 乾循環、100nm）", "https://www.besi.com/products-technology/product-details/product/datacon-8800-chameo-ultra-plus-ac/"),
 ("tspasemiconductor：混合鍵合營收（FT 引 2023 年 €36M）", "https://tspasemiconductor.substack.com/p/hybrid-bonding-at-scale-besis-vision"),
 ("Morningstar：混合鍵合營收自 2023 年三倍（2025-02-21）", "https://morningstar.co.uk/uk/news/261234/be-semiconductor-guidance-disappoints;-long-term-outlook-strong.aspx"),
 ("stockanalysis：股價、統計、共識目標價、歷史收盤", "https://stockanalysis.com/quote/ams/BESI/forecast/"),
 ("stockanalysis：年度損益、年底 P/E（2021–2025）、ROE", "https://stockanalysis.com/quote/ams/BESI/financials/ratios/"),
 ("marketscreener：共識營收、淨利、EPS（2026–2028）", "https://in.marketscreener.com/quote/stock/BE-SEMICONDUCTOR-INDUSTRI-6318/finances/"),
 ("macrotrends：年底 P/E（2016–2024，ADR）、淨利率（2016–2025）", "https://www.macrotrends.net/stocks/charts/BESIY/be-semiconductor-industries/pe-ratio"),
 ("stockanalysis：同業前瞻 P/E（ASM International、ASMPT、Kulicke & Soffa、Disco、韓美）", "https://stockanalysis.com/quote/ams/ASM/statistics/"),
 ("市場層與上游成品：skhynix／disco／tsmc／markets/equipment 的 dist（本 repo）", ""),
 ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 80; SO.column_dimensions["B"].width = 120

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("BESI（BE Semiconductor Industries，BESI.AS）收支與估值模型 v0.1.1（AI 半導體 Project 步驟 5：設備與材料）　2026-10-25", True),
 ("v0.1（2026-10-25）：首版。樣板 hanmi/（鍵合設備，HBM 晶粒與混合鍵合比例口徑相同）與 advantest/（設備股統一循環規則）。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("模型命題：BESI 的盈餘由混合鍵合機的新機需求決定——邏輯（SoIC 類）由 AI 先進封裝晶圓 × 混合鍵合導入比例推得，HBM 由 HBM 晶粒 × 混合鍵合占比（與韓美同一口徑）÷ 機台產能推得；傳統貼合機等主流業務隨設備市場循環。股價取決於 2027 年 CoWoS 增速放緩後，邏輯導入比例與 HBM4E／HBM5 混合鍵合能否接棒，以及 BESI 能否守住份額。", False), ("", False),
 ("會計年度＝日曆年。金額以百萬歐元（€M）為主；EPS 為歐元。FY2026 為錨點：前三季實績（184.9＋249.9＋283.4）＋第四季公司指引（營收持平 ±5%、毛利率 63–65%、費用 +5～10%）；第三季已於 2026-10-22 公布並納入。", False), ("", False),
 ("驅動因子 → 推導量", True),
 ("HBM：HBM 出貨位元（markets/memory 同字母情境）÷ 晶粒容量 → 核心晶粒數 × 層數加權 × 混合鍵合占比（Disco 模型，韓美用 1 − 此比例）→ 混合鍵合產能 ÷ 每台年產能 → 所需機台；新機＝下一年增量＋汰換；× 單價 × BESI 份額", False),
 ("邏輯：台積電 CoWoS 需求（基準）× 情境顆數係數（同字母）× 混合鍵合導入比例 → 需求指數；新機需求指數 × 校準係數 k（FY2026 混合鍵合營收）× 相對份額 → 邏輯混合鍵合營收；主流業務＝前一年 ×（1＋彈性 × markets/equipment 同字母設備總額年增）", False),
 ("毛利率：FY2026 錨點，之後加上混合鍵合占比變化 × 毛利溢價（C 扣價格競爭）；營業費用＝固定＋變動 × 營收；淨利＝（營業利益 − 財務費用）×（1 − 稅率）", False),
 ("情境 A／B／C＝順利／平平／不如預期：上游全部讀同字母（markets/memory HBM 位元、台積電情境顆數係數 2028 ×" + "／".join(_um(28, s_) for s_ in SC) + "、2029 ×" + "／".join(_um(29, s_) for s_ in SC) + "、markets/equipment 設備總額）；公司特有變數 A 最有利、C 最不利（HBM 混合鍵合 Disco 高／基準／低、邏輯導入快／中／慢、份額、C 另扣毛利率）。Val：十年 P/E 分位，循環位置依設備股共用規則（見頂年 " + "、".join(f"{s_} {PEAK[s_]}" for s_ in SC) + " → FY2027：" + CP.fy2027_text(PEAK) + "）；舊法規則值三情境 0.3／0.5／0.2 加權", False), ("", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司不揭露混合鍵合營收、產品別營收、機台單價與產能，相關輸入皆為 Assumed。", False),
 ("已知限制：(1) 混合鍵合營收、HBM／邏輯拆分、機台單價與產出皆未揭露（Assumed），FY2026 混合鍵合占比 25% 決定 k 與主流基期；(2) 邏輯導入比例無資料，水準被 k 吸收，只有斜率有作用；(3) 以台積電 CoWoS 需求代表 AI 邏輯先進封裝規模（Analogy），未含英特爾、消費性 CPU、共同封裝光學；(4) HBM 混合鍵合比例與晶粒、層數沿用 Disco 模型 Assumed，與韓美同進同退（方向相反）；(5) 機台假設比產能早一年購入；(6) 十年 P/E 2016–2020 只有一個來源、2025 只有一個來源；(7) 每年 €100M 回購與策略檢討（可能與應用材料合作）未建模。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

NIM = [0.1735, 0.2930, 0.2597, 0.2281, 0.3044, 0.3766, 0.3320, 0.3051, 0.2979, 0.2227]
CFG_V2 = dict(cols=COL, scn={"A": "順利", "B": "平平", "C": "不如預期"},
    # v0.2.2（第三輪修正）：同業前瞻 P/E 換算到 2026-11-04 收盤＝原 P/E × 11-04 收盤 ÷ 原報價日收盤（共識 EPS 不變）
    peers=[('ASM International', 'ASM.AS', '=25.77*683.6/699.8', '2026-11-04', 'stockanalysis.com statistics：Forward PE 25.77（2026-10-23，收盤 699.8）× Yahoo Finance 日線收盤 2026-11-04 683.6 ÷ 699.8'),
           ('ASMPT', '0522.HK', 30.26, '2026-09-23', 'stockanalysis.com statistics：Forward PE（2026-09-23）；2026-09-23 收盤未取得，未換算到 2026-11-04，沿用原值'),
           ('Kulicke & Soffa', 'KLIC', '=12.61*68.44/73.71', '2026-11-04', 'stockanalysis.com statistics：Forward PE 12.61（2026-10-23，收盤 73.71）× Yahoo Finance 日線收盤 2026-11-04 68.44 ÷ 73.71'),
           ('Disco', '6146.T', '=26.01*47370/49290', '2026-11-04', 'stockanalysis.com statistics：Forward PE 26.01（2026-10-23，收盤 49,290）× Yahoo Finance 日線收盤 2026-11-04 47,370 ÷ 49,290'),
           ('韓美半導體 Hanmi', '042700.KS', '=67.9*186100/272000', '2026-11-04', 'stockanalysis.com statistics：Forward PE 67.90（2026-10-02，股價 272,000；韓美模型 cons_eps26 說明）× Yahoo Finance 日線收盤 2026-11-04 186,100 ÷ 272,000（v0.2.1 為 2026-08-07 的 44.63）')],
    fwd={2027: "ntm_a", 2028: "ntm_b", 2029: "ntm_c"}, fwd_note='目標時點（股價日＋12 個月）起算的未來 12 個月；FY2027／FY2028／FY2029 的權重 ntm_a／ntm_b／ntm_c 由股價日自動算（In 頁「目標時點」；會計年度＝日曆年）',
    a3='目標價（DCF 與 Comparable 加權）：見本頁第 {row} 列起「0. 目標價」（放在既有內容之後）；原「0. 目標價與上檔空間」改名為「舊法：規則值情境加權（參考）」',
    cur='€', unit_rev='€M', unit_ni='€M', fmt='#,##0.00', fmt_rev='#,##0.0', band_fmt='#,##0.0',
    roe=('FY2023–FY2025', [0.3373, 0.3945, 0.2869], 'stockanalysis 比率頁（2026-10-25 讀取）：FY2023 33.73%、FY2024 39.45%、FY2025 28.69%', '單一來源；近 12 月 56.8%（同站，2026-10-23）'),
    nim=('2016–2025', NIM, 'macrotrends 淨利率（近 12 月，年底）：2016 17.35%、2017 29.30%、2018 25.97%、2019 22.81%、2020 30.44%、2021 37.66%、2022 33.20%、2023 30.51%、2024 29.79%、2025 22.27%', '2021–2025 與 stockanalysis 淨利 ÷ 營收相符（例：FY2025 131.64 ÷ 591.33＝22.3%）'),
    cons_tp=(270.57, 'stockanalysis（S&P Global）：23 位分析師平均 €270.57（中位數 255；區間 159–400），2026-10-23 頁面', 'marketscreener 共識目標價：未找到；高盛 2026-10-23 由 325 降至 277（marketscreener 新聞標題）'),
    cons_feps=("=ntm_a*cons_eps27+(1-ntm_a)*cons_eps28", '共識前瞻 EPS＝ntm_a × 共識 FY2027 6.448＋其餘 × 共識 FY2028 8.483（marketscreener 2026-10-09，與本模型前瞻 EPS 同口徑）', 'Derived'),
    peer_note='後段與鍵合設備同業：ASM International（前段沉積，券商常與 BESI 並列）、ASMPT（TC／混合鍵合）、Kulicke & Soffa、Disco、韓美（TC 鍵合）；不含 A 股；韓華 Semitech、SEMES 未上市',
    dcf_note='；任一情境 DCF < 0 時取 0（股東有限責任），仍照 tp_w_dcf 加權',
    pe10='B16:B25',
    pe10_note='現價 ÷ 各情境 FY2028 EPS 在 2016–2024 年底 P/E（第 1 節來源1 macrotrends；2025 未找到）的分位；只作檢查，不進目標價',
    px_note='現價＝In 頁 px（2026-11-04 收盤）',
    method='DCF：股東現金流＝EPS ×（1 − g／ROE）（模型無折舊與資本支出項目；設備股輕資產），r 10%、g 4%、ROE 為近三年平均，FY2027–32 明確期（FY2030 起收斂法）＋永續，負值取 0。Comparable：ASM International、ASMPT、Kulicke & Soffa、Disco、韓美前瞻 P/E 中位數 × 12 個月後前瞻 EPS。偏誤：混合鍵合營收與單價未揭露（Assumed）；FY2027 受 CoWoS 增速放緩壓低，DCF 對導入比例斜率敏感；ASMPT、韓美的倍數日期較舊。',
    readme=['估值 v2（2026-10-25）：Val 頁「0. 目標價」＝0.5 × DCF 目標價（股東現金流＝EPS ×（1 − g／ROE），FY2027–32 明確期＋永續，r 10%、g 4%，情境權重 A 0.3／B 0.5／C 0.2；負值取 0）＋0.5 × Comparable 目標價（同業前瞻 P/E 中位數 × 12 個月後前瞻 EPS）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解、歷史分位檢查。「舊法：規則值情境加權（參考）」不是目標價。',
            '預估期間延伸到 FY2032：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（PL 頁底部延伸區塊，灰底）。情境對應：A＝順利、B＝平平、C＝不如預期。本版未做先驗，無 Andy 合理 P/E 對照。'],
    nim_missing='')
# v0.2.2（第三輪修正第 2 點）：stub 期（2026-09-30 → 12-31）FCFF＝第四季（Q4-26，In 頁公司指引 q4g、q4gm、q4opx），三情境相同；v0.2.1 誤用 FY2027 FCFF × stub_frac
CFG_V2.update(stub_fcff="stub_fcff4q", stub_note='="資產負債表日 "&bs_date&"；stub 期 FCFF＝Q4-26 季度數（公司指引；DCF 頁下方；三情境相同）"',
    stub_rows=("Stub 期 FCFF：Q4-26（百萬歐元；2026-09-30 → 12-31 恰為一季；公司指引；三情境相同）", (
        ("營收 Q4-26（第三季 ×（1＋q4g））", "=q3_rev*(1+q4g)", "In 頁 q4g（公司指引持平 ±5%）"),
        ("營業利益 Q4-26（營收 × q4gm − 第三季營業費用 ×（1＋q4opx））", "=C{r1}*q4gm-q3_opx*(1+q4opx)", "In 頁 q4gm、q4opx"),
        ("NOPAT＝營業利益 ×（1 − tax）", "=C{r2}*(1-tax)", "In 頁 tax"),
        ("＋折舊攤銷（營收 × fc_da）", "=C{r1}*fc_da", "同明細比例"),
        ("− 資本支出（營收 × fc_cx）", "=C{r1}*fc_cx", "同明細比例"),
        ("− 營運資金增加（fc_wc × 年化營收增量 4 ×（Q4 − Q3））", "=fc_wc*4*(C{r1}-q3_rev)", "年化季營收變動"),
        ("Q4-26 FCFF（＝stub 期 FCFF）", "=C{r3}+C{r4}-C{r5}-C{r6}", "進淨現金滾到評價日"))))

# v0.2（2026-11-05）：標準版 DCF（FCFF＋WACC）參數（tools/fcff_dcf.in_rows；docs/plan/個股DCF標準規格.md）。資產負債 2026-06-30（stockanalysis 轉載公司半年報）
_SABS = "stockanalysis.com BESI 季度資產負債表（https://stockanalysis.com/quote/ams/BESI/financials/balance-sheet/?p=quarterly；2026-06-30 欄；2026-11-05 讀取）"
_SACF = "stockanalysis.com BESI 年度現金流量表（https://stockanalysis.com/quote/ams/BESI/financials/cash-flow-statement/；2026-11-05 讀取）"
_SAQ3 = "stockanalysis.com BESI 季度資產負債表（https://stockanalysis.com/quote/ams/BESI/financials/balance-sheet/?p=quarterly；2026-09-30 欄；2026-11-05 讀取）"
_Q3N = "BESI Q3-26 財報（2026-10-22；allinvestview.com 法說摘要 https://www.allinvestview.com/earnings/BESI.AS/q3-2026/）"
STUB = dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=_SAQ3 + "；" + _Q3N,
            div=(0, "Verified", "年度股利於股東會後（2026-05）發放，在資產負債表日之前；評價日前無其他已宣告股利", "未扣買回：公司 Q3-26 將買回計畫擴大為自 2026-10-27 起一年 1 億歐元，屬計畫上限、非已宣告的期間金額"))
_REV3 = "營收 FY2023 579.0、FY2024 607.6、FY2025 591.3（€M；公司年報）"
CFG_V2.update(
    dcf_P=dict(
        date="2026-12-31（同舊版 DCF 基準日）", ccy="€", amt="€M", shu="百萬股",
        rf=(0.0336, "Trading Economics「Netherlands 10Y Bond Yield」：2026-11-05 3.36%（https://tradingeconomics.com/netherlands/government-bond-yield；2026-11-05 讀取）",
            "計價幣別歐元；股價日 2026-11-04（第三輪修正）", "無風險利率（荷蘭 10 年期公債殖利率，2026-11-05）"),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                    "自算產業 β：EU 半導體設備 同業 3 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 荷蘭 AEX ^AEX 迴歸，Hamada 去槓桿、現金修正）；Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；以本公司市值 D/E 與稅率重新加槓桿（Hamada：βL＝βU ×（1＋(1 − tax_w) × D/E）；Andy 2026-11-05 21:21）",
                    "Sens 低／高（Analogy；第二輪修正起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）；個股迴歸 β 未取得"),
        rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；與 NVIDIA 模型同一來源）",
               "工作單第二輪修正（Andy 2026-11-05 23:16）：只用於 Sens「美元口徑折現」（rf＝美國 10 年期＋CRP 照基準、g＝MIN(3%, rf_us)）；基準維持當地利率＋固定匯率"),
        stub=STUB,
        crp=(0.0, "Interested-party", "Damodaran Country Default Spreads and Risk Premiums（2026-01-05 更新）：Netherlands Moody's Aaa、國家風險溢酬 0.00%（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）", "—"),
        kd=(0.045, "Verified", "€350M 4.5% 票據票面利率（In 頁 fin 說明）", "債務占資本約 3%"),
        tax_w=("=tax", "Derived", "＝In 頁 tax（有效稅率 13.5%；荷蘭創新盒）", "NOPAT 用同一稅率"),
        debt=(350.0, "Verified", "BESI 4.5% Senior Notes 2031 本金 €350M（BESI 2024-07 定價公告 https://www.besi.com/events/events-shows/details/be-semiconductor-industries-nv-announces-pricing-of-eur350-million-bond-offering/ ；2029 可轉債已於 2Q26 全數轉股）；規格 3a 債務用本金", "帳面 345.298（Q3-26 新聞稿長期負債；" + _Q3N + "）；v0.2.6 以前用帳面 345.29（Gemini G-A01 第 17 批 A01-besi-03）"),
        lease=(10.04, "Derived", _SAQ3 + "：Total Debt 355.33 − 債務 345.29＝10.04（€M；非流動租賃 10.03，流動欄空白）", "2026-06-30 為 12.93"),
        cash=(591.89, "Verified", _SAQ3 + "：現金及約當現金 371.89＋短期存款 220（€M）", "2026-06-30 為 509.09"),
        inv=(0, "Verified", _SAQ3 + "：長期投資未列", "—"),
        mi=(0, "Verified", _SAQ3 + "：非控制權益未列", "—"),
        dps=("=125.368/sh_v", "Derived", "最近一次已發放的年度現金股利總額 ÷ 評價用股數（規格 3a）：FY2025 股利每股 €1.58（2026-04-23 股東會通過、2026-05-04 起付），BESI Q3-2026 新聞稿現金流量表 2026 年前三季已付股利 €125.368M；v0.2.6 以前用 2025 年付出的 FY2024 股利 172.81（Gemini G-A01 第 17 批 A01-besi-01）", "評價日到 2027-12-31 之間假設一次、金額相同（Assumed）"),
        sh=("=shares", "Derived", "＝In 頁 shares（Q3-26 淨利 ÷ EPS）", "—"),
        fc_da=(None, "=AVERAGE(25.732/578.862,28.601/607.473,33.723/591.331)", None, "Derived", "BESI 年度財報新聞稿現金流量表（Q4-24、Q4-25）：折舊攤銷 FY2023 25.732、FY2024 28.601、FY2025 33.723（€M；FY2025 科目含減損）÷ 營收 578.862／607.473／591.331；含資本化開發支出的攤銷（IFRS IAS 38）。v0.2.6 以前用 StockAnalysis 只含不動產廠房設備的 11.79／13.37／14.53（Gemini G-A01 第 17 批 A01-besi-02）", "設備股輕資產"),
        fc_cx=(None, "=AVERAGE((6.899+21.121)/578.862,(12.039+19.437)/607.473,(15.795+25.994)/591.331)", None, "Derived", "BESI 年度財報新聞稿現金流量表（Q4-24、Q4-25）：不動產廠房設備資本支出 FY2023 6.899、FY2024 12.039、FY2025 15.795＋資本化開發支出 21.121、19.437、25.994（€M）÷ 營收；FY2025 另購投資性不動產 5.164 未計。v0.2.6 以前只含不動產廠房設備（StockAnalysis 6.59／11.95／15.46；Gemini G-A01 第 17 批 A01-besi-02）", "Sens 用 fc_cx_d ±1pt"),
        fc_cx_ss=("=MAX(fc_da_ss*(1+g_tv),(fc_cx+fc_da_ss*(1+g_tv))/2)", "Assumed", "FY2029 起線性收斂，FY2032 達到：近期比例與維持水準（折舊 ×（1＋g））的中點，下限為維持水準", "Andy 可改"),
        fc_wc=(0.20, "=AVERAGE((143.71+92.51-46.89)/579,(183.8+103.29-52.63)/607.6,(180.56+104.07-56.52)/591.3)", 0.45, "Derived",
               "近三年年底營運資金 ÷ 營收平均：營運資金＝應收帳款＋存貨 − 應付帳款（stockanalysis 年度資產負債表；FY2023 143.71＋92.51 − 46.89、FY2024 183.80＋103.29 − 52.63、FY2025 180.56＋104.07 − 56.52，€M）；" + _REV3,
               "比例 32.7%、38.6%、38.6%；Sens 低／高 20%／45%（Assumed）")),
    dcf_extra=[("beta_u", "產業無槓桿 β（自算 EU 半導體設備，Blume 調整後；採用值）", "x", None, "=0.67*beta_u_med+0.33", None, "Derived",
                "自算產業 β：EU 半導體設備 同業 3 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 荷蘭 AEX ^AEX 迴歸，Hamada 去槓桿、現金修正）；＝0.67 × 中位數 beta_u_med ＋ 0.33", "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；用現金修正值：淨現金另計，β 只對營業資產"),
               ("beta_u_med", "產業無槓桿 β 中位數（自算 EU 半導體設備，Blume 調整前）", "x", None, 2.23, None, "Derived",
                "自算產業 β：EU 半導體設備 同業 3 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 荷蘭 AEX ^AEX 迴歸，Hamada 去槓桿、現金修正）", "只用於計算 beta_u；第二輪修正起 β 敏感度改 β_u ± beta_du（原為中位數 × 0.8 再 Blume／中位數未調整）"),
               ("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代原低＝中位數 × 0.8 再 Blume、高＝中位數未調整"),
               ("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務本金 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 股數 sh_v)", "與 WACC 權重同一口徑")],
    dcf_ncbs=("371.89+220-350-10.04", "2026-09-30 資產負債表（€M）：現金 371.89＋短期存款 220 − 票據本金 350（帳面 345.30）− 租賃 10.04"),
    dcf_a2=("EBIT：FY2027–FY2029 取 PL 頁摘要「營業利益」；FY2030–FY2032（延伸區塊只有淨利）＝淨利 ÷（1 − tax）＋ fin（PL 推導：淨利＝（營業利益 − 財務費用）×（1 − 稅率））。"
            "折舊、資本支出、營運資金：FY2023–25 占營收平均（模型本身無折舊與資本支出推導），資本支出 FY2029 起收斂。財務費用不進 NOPAT，淨現金另在評價時加入（資產負債表日 2026-09-30，以 stub 期滾到評價日）。"),
    ebit_x="{ni}/(1-tax)+fin", nopat_tax="tax")
CFG_V2["method"] = ("DCF（標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現到 2026 年底（期中慣例），終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, 荷蘭 10 年期公債殖利率)、RONIC＝WACC；"
                    "ke＝rf＋β × ERP 5%，β 為 自算 EU 半導體設備產業無槓桿 β 依市值 D/E 重新加槓桿；EV 加淨現金 ÷ 股數，以 ke 推到 12 個月後並扣期間股利（DCF 頁、tools/fcff_dcf.py）；折舊、資本支出、營運資金取 FY2023–25 占營收平均。"
                    + CFG_V2["method"][CFG_V2["method"].index("Comparable："):])

# ---------------- 估值 v2：PL 延伸到 FY2032（收斂法）＋ Val「0. 目標價」（DCF 與 Comparable 加權） ----------------
def valuation_v2(CFG):
    cols = CFG["cols"]; MF = CFG["fmt"]; YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
    FADEFILL = PatternFill("solid", fgColor="E7E6E6")
    r = IN.max_row + 2
    IN.cell(r, 1, "J. 目標價（DCF 與 Comparable 加權）與 FY2030–32 收斂法參數（黃底＝Assumed，Andy 可改）").font = BOLD; r += 1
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
    inrow("tp_g", "收斂法 FY2032 營收年增的基準（PL 延伸區塊；標準版 DCF 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", 0.04, "Assumed", "Andy 可改（工作單預設 4%）", "情境 A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt（PL 頁延伸區塊）；刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）", "0.0%", True)
    inrow("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", 0.5, "Assumed", "Andy 可改（2026-10-25 11:53：DCF／Comparable 各半）", "—", "0%", True)
    inrow("nim10", f"十年平均淨利率（{CFG['nim'][0]}，各年淨利 ÷ 營收的平均）", "%", "=AVERAGE(" + ",".join(str(x) for x in CFG["nim"][1]) + ")", "Derived", CFG["nim"][2], CFG["nim"][3], "0.0%")
    inrow("cons_tp", "市場共識目標價（賣方平均）", CFG["cur"], CFG["cons_tp"][0], "Interested-party", CFG["cons_tp"][1], CFG["cons_tp"][2], MF)
    inrow("cons_feps", "共識前瞻 EPS（差距拆解用）", CFG["cur"], CFG["cons_feps"][0], "Interested-party", CFG["cons_feps"][1], CFG["cons_feps"][2], MF)

    # --- In：標準版 DCF 參數（tools/fcff_dcf.in_rows；低／高欄寫成「鍵_lo」「鍵_hi」） ---
    for srow in FD.in_rows(CFG["dcf_P"]) + CFG["dcf_extra"]:
        if srow[0] == "sec":
            r += 1; IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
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
    FD.yellow(IN, FD.JUDG + ("beta_u",))
    p0 = PL.max_row + 3
    PL.cell(p0, 1, "延伸到 FY2032：FY2025–FY2029 引用本頁頂端摘要；灰底 FY2030–FY2032 為收斂法，非驅動因子推導").font = BOLD
    PL.cell(p0 + 1, 1, "收斂法：營收年增由 FY2029 年增線性收斂到 FY2032 的長期成長（A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt）；淨利率由 FY2029 線性收斂（A＝FY2029、B＝FY2029 與十年平均的中點、C＝十年平均 nim10）；股數維持 FY2029（EPS 與淨利同比例）")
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
                mT = {"A": f"$G{R['nim']}", "B": f"($G{R['nim']}+nim10)/2", "C": "nim10"}[s]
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

    REN = (("0. 目標價與上檔空間", "舊法：規則值情境加權（參考）"), ("目標價（12 個月，情境加權）", "規則值情境加權價（12 個月；參考）"),
           ("上檔空間（目標價 ÷ 現價 − 1）", "相對現價（規則值情境加權價 ÷ 現價 − 1）"), ("目標價方法", "規則值方法"))
    for row in V.iter_rows(min_col=1, max_col=1):
        v = row[0].value
        if isinstance(v, str):
            for a, b in REN:
                if v.startswith(a): row[0].value = b + v[len(a):]; break
    t0 = V.max_row + 3
    T = {}
    def tset(rr, key, label, fs, fmt, note=""):
        V.cell(rr, 1, label); T[key] = rr
        for c, f in zip("BCD", fs):
            if f is None: continue
            V[f"{c}{rr}"] = f; V[f"{c}{rr}"].number_format = fmt
        if note: V[f"E{rr}"] = note
    V.cell(t0, 1, "0. 目標價").font = BOLD; T["top"] = t0
    # 0.1 DCF：標準版（FCFF＋WACC；tools/fcff_dcf.py）。明細在 DCF 頁；本節列數與舊版相同（0.2 節以後位置不動）
    DCFW = wb.create_sheet("DCF")
    DCFW["A1"] = ("DCF — 標準版：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；"
                  "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py；金額單位同 PL 頁（" + CFG["unit_rev"] + "）")
    DCFW["A2"] = CFG["dcf_a2"]
    FYX = list(YRS6)
    DP = []
    for s_ in SC:
        ebit = {y: (f"PL!{cols[y]}{SUMR[(s_, 'oi')]}" if y <= 2029 else "=" + CFG["ebit_x"].format(ni=f"PL!{ext_cols[y]}{EXT[s_]['ni']}")) for y in FYX}
        DP.append(dict(name=s_, label=f"情境 {s_}（{CFG['scn'][s_]}）", rev={y: f"PL!{ext_cols[y]}{EXT[s_]['rev']}" for y in FYX}, rev0=f"PL!{ext_cols[2026]}{EXT[s_]['rev']}",
                       ebit=ebit, tax={y: CFG["nopat_tax"] for y in FYX}, ebit_note="FY2030 起由淨利還原", **({"stub_fcff": CFG["stub_fcff"]} if CFG.get("stub_fcff") else {})))
    RD_ = FD.write_detail(DCFW, 4, DP, FYX, 1.0, conv_from=2029, title="三情境 FCFF 明細（會計年度＝日曆年；評價日 2026-12-31）", fmt=CFG["fmt_rev"], stub=True)
    RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs=CFG["dcf_ncbs"][0], nc_note=CFG["dcf_ncbs"][1]) + 1
    if CFG.get("stub_rows"):   # 第三輪修正第 2 點：自訂 stub 期 FCFF（季度數或含 stub 期會計年度；三情境相同）
        _q0 = RD_["end"]; DCFW.cell(_q0, 1, CFG["stub_rows"][0]).font = BOLD
        for _i, (_a, _f, _n) in enumerate(CFG["stub_rows"][1], 1):
            DCFW.cell(_q0 + _i, 1, _a); DCFW.cell(_q0 + _i, 2, _n); DCFW.cell(_q0 + _i, 3, _f.format(**{f"r{k}": _q0 + k for k in range(1, 8)})).number_format = CFG["fmt_rev"]
        wb.defined_names[CFG["stub_fcff"]] = DefinedName(CFG["stub_fcff"], attr_text=f"DCF!$C${_q0 + len(CFG['stub_rows'][1])}")
        RD_["end"] = _q0 + len(CFG["stub_rows"][1]) + 2
    DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 34
    for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 12
    SDCF = FD.write_summary(wb, V, t0 + 1, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], fmt=MF, title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；明細見 DCF 頁）", beta_note="自算產業 β 重新加槓桿")
    for _j, _h in enumerate(["項目", f"A（{CFG['scn']['A']}）", f"B（{CFG['scn']['B']}）", f"C（{CFG['scn']['C']}）", "說明"], 1): V.cell(SDCF["h"], _j, _h)
    T.update(h01=t0 + 1, hd1=SDCF["h"], dcfv=SDCF["dcfv"], dcf12=SDCF["v12"], dcftp=SDCF["dcf"], sdcf=SDCF)
    if CFG.get("stub_note"): V.cell(SDCF["stub"], 5, CFG["stub_note"])
    T["RD_"] = RD_
    EPSR = {y: None for y in YRS6}
    _PE = lambda c, y: f"PL!{ext_cols[y]}{EXT[dict(zip('BCD', SC))[c]]['eps']}"
    rr = t0 + 10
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
    def feps(c): return "(" + "+".join(f"{w}*{_PE(c, y)}" for y, w in fw.items()) + ")"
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
         [f"=IF(px/{_PE(c, 2028)}<MIN({PE}),0,IF(px/{_PE(c, 2028)}>MAX({PE}),1,PERCENTRANK({PE},px/{_PE(c, 2028)})))" for c in "BCD"], "0%", CFG["pe10_note"])
    V.cell(q + 9, 1, "目標價方法"); V[f"B{q + 9}"] = CFG["method"]; T["meth"] = q + 9
    for k in ("dcftp", "comptp", "tpw"): V[f"B{T[k]}"].fill = KEY
    if CFG.get("a3"): V["A3"] = CFG["a3"].format(row=t0)

    s0 = SE.max_row + 3
    _tvs = FD.write_sens(SE, s0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", fmt=MF,
                         title="目標價參數敏感度（標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）", beta_du="beta_du", usd=True)
    T["sens0"] = s0; T["sens_last"] = _tvs[1]; T["tvs"] = _tvs
    rr = RD.max_row + 1
    for t in CFG["readme"]:
        RD.cell(rr, 1, t); rr += 1
    return T, EXT

V2T, V2EXT = valuation_v2(CFG_V2)

# ---------------- v0.1.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（Andy 2026-10-25 14:00、14:17）；新增列放在各頁現有最後一列之後，既有儲存格不變 ----------------
_U = f"B{V2T['upw']}"
_G = V.max_row + 2
V.cell(_G, 1, "上檔空間級距（六級，供分組）")
V[f"B{_G}"] = f'=IF({_U}>0.5,"大於 50%",IF({_U}>0.25,"25%–50%",IF({_U}>=0,"0%–25%",IF({_U}>=-0.25,"0%～−25%",IF({_U}>=-0.5,"−25%～−50%","小於 −50%")))))'
V[f"B{_G}"].number_format = "@"; V[f"E{_G}"] = "以「上檔空間：加權目標價」分六級（Andy 2026-10-25 14:00）"
V.cell(_G + 1, 1, "投資建議")
V[f"B{_G + 1}"] = f'=IF({_U}>0.5,"強力買進",IF({_U}>0.25,"買進",IF({_U}>=-0.25,"中立",IF({_U}>=-0.5,"放空","強力放空"))))'
V[f"B{_G + 1}"].number_format = "@"
V[f"E{_G + 1}"] = "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空"
OBS = ["目標價 €133.69（DCF 97.68、Comparable 169.71 各半），比現價 152.00（2026-11-04）低 7.9%，級距 0%～−25%；Comparable 單獨為 +17.0%。",
       "本模型 12 個月後前瞻 EPS 6.52 比共識前瞻 EPS 8.14 低 19.9%；共識目標價 270.57 隱含 33.2 倍，同業中位數 26.0 倍（倍數因素 +27.7%）。",
       "最敏感的是邏輯（SoIC 類）混合鍵合導入速度：導入比例 ×0.7／×1.3 使 FY2027 EPS −22.0%／+22.0%，改走情境 B 路徑 −12.2%；HBM 混合鍵合取 Disco 低值 −7.2%。下一個檢驗事件是 Q4-26 財報（約 2027-02 下旬）的混合鍵合訂單（Q3-26 訂單 €342.6M）。"]   # 重點觀察（與 besi/README.md 相同文字）
_R = RD.max_row + 1
RD.cell(_R, 1, "v0.1.1（2026-10-25）：補上檔空間級距、投資建議、重點觀察（數值不變）。Val 頁最後新增「上檔空間級距」「投資建議」兩列（依「上檔空間：加權目標價」固定規則）；README 頁最後新增投資建議與重點觀察三點。")
RD.cell(_R + 1, 1, f'="投資建議："&Val!B{_G + 1}&"（依上檔空間固定規則）"')
for _i, _t in enumerate(OBS, 1): RD.cell(_R + 1 + _i, 1, f"重點觀察 {_i}：{_t}")
if os.environ.get("G1_ROWS"): print("G1ROWS", "besi", "grade", _G, "rec", _G + 1, "readme_obs", _R + 2, _R + 4)

if os.environ.get("V2_ROWS"):
    print("V2", V2T, V2EXT)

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

def _wta_hbm(SE, w0, CM, desc, pa=False):
    # pa＝True：另列情境 A 路徑 × 係數的 CY2028 出貨位元（模型 CY2027 購機讀情境 A 的 CY2028 共同前提時用），回傳其列號 ha
    _wm = openpyxl.load_workbook(SKH_F, data_only=True)["Mkt"]
    want = ["需求 × 出貨係數（B）", "供給（三情境相同）"] + (["需求 × 出貨係數（A）"] if pa else [])
    _HB = {}
    for _r in _wm.iter_rows():
        _l = str(_r[0].value or "")
        if _l in want and _l not in _HB: _HB[_l] = ([_r[2 + j].value for j in range(5)], _r[0].row)
    assert len(_HB) == len(want), _HB
    SE.cell(w0, 1, "Wattonomics 錨定（三層校準原則）").font = BOLD
    SE.cell(w0 + 1, 1, WTA_READ)
    SE.cell(w0 + 2, 1, desc)
    hdr(SE, w0 + 3, ["日曆年", "單位"] + [f"CY{y}" for y in range(2025, 2030)] + ["", "來源"])
    fr = w0 + 4
    SE.cell(fr, 1, "Wattonomics 錨定係數（In 頁 wta_27／28／29）"); SE.cell(fr, 2, "x")
    for y, f in zip(range(2025, 2030), (1, 1, "=wta_27", "=wta_28", "=wta_29")): SE[f"{CM[y]}{fr}"] = f; SE[f"{CM[y]}{fr}"].number_format = "0.000"
    names = {"需求 × 出貨係數（B）": "HBM 需求 × 出貨係數（情境 B）", "供給（三情境相同）": "HBM 供給（三情境相同）", "需求 × 出貨係數（A）": "HBM 需求 × 出貨係數（情境 A；CY2027 購機共同前提用）"}
    for i, lab in enumerate(want, 1):
        vals, srow = _HB[lab]; SE.cell(fr + i, 1, names[lab]); SE.cell(fr + i, 2, "EB"); SE.cell(fr + i, 9, f"{rel(SKH_F)}｜Mkt!C{srow}:G{srow}（唯讀抄錄）")
        for j, y in enumerate(range(2025, 2030)):
            if vals[j] is not None: c_ = SE[f"{CM[y]}{fr + i}"]; c_.value = float(vals[j]); c_.font = BLUE; c_.number_format = "0.00"
    hr = fr + len(want) + 1
    SE.cell(hr, 1, "HBM 出貨位元（錨定）＝MIN(需求 × 係數, 供給)；CY2025–26＝情境 B"); SE.cell(hr, 2, "EB")
    for y in range(2025, 2030):
        SE[f"{CM[y]}{hr}"] = f"=hsB_{y % 100}" if y < 2027 else f"=MIN({CM[y]}{fr + 1}*{CM[y]}{fr},{CM[y]}{fr + 2})"; SE[f"{CM[y]}{hr}"].number_format = "0.00"
    ha = None
    if pa:
        ha = hr + 1
        SE.cell(ha, 1, "HBM 出貨位元（情境 A 路徑 × 係數）＝MIN(需求 A × 係數, 供給)：CY2027 購機看的 CY2028 共同前提，同樣乘係數"); SE.cell(ha, 2, "EB")
        SE[f"{CM[2028]}{ha}"] = f"=MIN({CM[2028]}{fr + 3}*{CM[2028]}{fr},{CM[2028]}{fr + 2})"; SE[f"{CM[2028]}{ha}"].number_format = "0.00"
    return fr, hr, ha, (ha or hr) + 3

fr, hr, _ha, nr = _wta_hbm(SE, SE.max_row + 3, COL, "產業量＝HBM 需求位元（加速器顆數 × 每顆 GB × 情境 B 顆數係數；skhynix Mkt 頁）與台積電 CoWoS 晶圓需求：CY2027 起 × wta；HBM 出貨＝MIN(需求 × wta, 供給)（同記憶體模型）；"
    "CoWoS × wta。2030 依 g_tail 由 2029 外推。主流業務（隨設備總額年增）、混合鍵合占比、份額、毛利率照情境 B。")
RW = engine(SE, nr, "案例區塊：Wattonomics 錨定（情境 B 為底；HBM 位元與 CoWoS 晶圓 CY2027 起 × wta）", scn="B",
            hsx={y: f"${COL[y]}${hr}" for y in YRS}, cwm={y: f"${COL[y]}${fr}" for y in (2027, 2028, 2029)})
put_case(nn + 2, "Wattonomics 錨定（情境 B 為底）", "HBM 位元、CoWoS 晶圓 CY2027 起 × wta；相對欄對情境 B 列", RW)
for a_, b_ in (("E", "D"), ("H", "G")): SE[f"{a_}{nn + 2}"] = f"={b_}{nn + 2}/{b_}{nn}-1"
RMX.apply(wb, "besi")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.1.2", "2026-10-31", split=True, split_skip=[])
import re as _re
for _r in range(4, IN.max_row + 1):   # v0.2.2（第三輪修正第 15、23 點）：表頭統一順利／平平／不如預期；收斂法列名中性
    if str(IN.cell(_r, 1).value or "").startswith("情境驅動對照"):
        for _j, _h in zip((4, 5, 6), ("情境 A（順利）", "情境 B（平平）", "情境 C（不如預期）")): IN.cell(_r + 1, _j).value = _h
    if str(IN.cell(_r, 1).value or "").startswith("scn_fade"): IN.cell(_r, 2).value = _re.sub(r"（[^）]*）$", "", str(IN.cell(_r, 2).value))
  # v0.1.2：In 頁版面；v0.1.3（2026-10-31）：第 3 點情境專屬列拆分（數值不變）

# ---------------- v0.2（2026-11-05）：DCF 標準版＋README 展示層與命題回覆（個股 HTML 版面規格 v1.0） ----------------
def XF(*parts):
    out = []
    for p_ in parts:
        if isinstance(p_, tuple): out.append(p_[0]); continue
        t_ = p_.replace('"', '""')
        out += [f'"{t_[i:i + 200]}"' for i in range(0, len(t_), 200)]
    return "=" + "&".join(out)
_SP = '"+0.0%;-0.0%"'
_B = lambda k, c="B": f"Val!{c}{V2T[k]}"
_SD = V2T["sdcf"]
_E = lambda s_, y: f"PL!{COL[y]}{SUMR[(s_, 'eps')]}"
_T = lambda x, f="0.0": (f'TEXT({x},"{f}")',)
_3 = lambda f: [z for s_ in SC for z in (((f(s_),),) if s_ == "A" else ("／", (f(s_),)))]
_rec = f"Val!B{_G + 1}"
_srow = lambda lab: next(r_ for r_ in range(1, SE.max_row + 1) if str(SE.cell(r_, 1).value or "").startswith(lab))
_TV = V2T["tvs"]; _TS = lambda k, side: f"Sens!{'D' if side == 'lo' else 'F'}{_TV[0] + k}"   # 目標價參數表：0 WACC、1 β、2 ERP、3 g、4 RONIC、5 資本支出、6 營運資金、7 權益投資、8 終值替代法、9 美元口徑折現（第二輪修正）、10 DCF 權重
RD["A1"] = str(RD["A1"].value) + "；v0.2（2026-11-05）模型改版：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），README 新增展示層與命題回覆、HTML 改用新版面 v1.0；Comparable、情境權重、DCF 權重 50% 與投資建議規則不變"
RD.cell(RD.max_row + 2, 1, XF("v0.2（2026-11-05）：模型改版——DCF 改為標準版（Andy 2026-11-05 20:42、20:45；docs/plan/個股DCF標準規格.md）：FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加，以 WACC 折現，終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）；ke＝rf＋β ×（ERP＋CRP），rf ",
    _T("rf", "0.00%"), "（荷蘭 10 年期公債）、β 1.87（自算 EU 半導體設備產業無槓桿 β 1.82（Blume 調整）依市值 D/E 重新加槓桿）、ERP 5%、CRP ", _T("crp", "0.00%"), "，g＝MIN(3%, rf)＝", _T("g_tv", "0.0%"),
    "。模型本身無折舊與資本支出推導，DCF 用 FY2023–25 占營收平均（折舊 ", _T("fc_da", "0.0%"), "、資本支出 ", _T("fc_cx", "0.0%"), "、營運資金 ", _T("fc_wc", "0.0%"), "）。新增 DCF 頁；Sens 目標價參數改為 WACC、β、ERP、g、RONIC、資本支出、營運資金、權益投資、終值替代法與 DCF 權重；刪除 tp_r、tp_roe；In 頁堆疊層數參數鍵名由 beta 改為 beta_stk（避免與 DCF 的 β 同名，數值不變）。"
    "README 新增「展示層」「命題回覆」兩段，HTML 改用個股 HTML 版面規格 v1.0。新舊對照（v0.1.3 → v0.2；v0.2 當時數值，本版見下一列 v0.2.1）：DCF 目標價 96.68 → 65.12，加權目標價 158.35 → 142.57"
    "，上檔空間 +9.1% → −1.7%，投資建議 中立 → 中立。DCF 差異拆解（建置時以 DCF 頁明細依序替換計算，歐元／股）：現金流口徑改 FCFF（仍 r 10%、g 4%）+14.1；折現率改 WACC 12.5%、g 改 3.0% −34.6；終值改價值驅動式（RONIC＝WACC）−8.9；扣期間股利 −2.1。FCFF 每股合計（FY2027–32 未折現）A 56.8／B 35.3／C 21.5，舊股東現金流 54.1／31.6／17.4。PL、Comparable 不變。"))
RD.cell(RD.max_row + 1, 1, "v0.2.1（2026-11-05）：第二輪修正（工作單 2026-11-05 23:20；Andy 23:16 定案）。(1) 共用模組 tools/fcff_dcf.py v2。(2) 資產負債表更新到 2026-09-30（Q3-26）：現金與短期存款 591.89、債務 345.29、租賃 10.04（€M）；淨現金滾到評價日＝淨現金與投資 236.6＋stub 期 FCFF（當時用 FY2027 FCFF × 0.252 年；情境 B 94.8；v0.2.2 改 Q4-26）＝331.4。"
    "(3) β 不變（EU 半導體設備 1.824 重新加槓桿 1.87）；β 敏感度改 β_u ∓ 0.3。(4) Sens 新增「美元口徑折現」。新舊對照（v0.2 → v0.2.1，當時數值）：WACC 12.46% → 12.46%，DCF 目標價 65.12 → 67.69，加權目標價 142.57 → 143.85，上檔空間 −1.7% → −0.9%，投資建議 中立 → 中立。")
RD.cell(RD.max_row + 1, 1, XF("v0.2.2（2026-11-06）：第三輪修正（合併前）。(1) Stub 期 FCFF 改用 Q4-26 季度數（公司指引：營收持平、毛利率 64%、營業費用 +7.5%；DCF 頁下方）＝", _T("stub_fcff4q", "0.0"), " 百萬歐元，三情境相同（v0.2.1 誤用 FY2027 FCFF × stub_frac，情境 B 94.8）。"
    "(2) 現價與同業報價統一 2026-11-04 收盤：現價 145.10 → ", _T("px", "0.00"), " 歐元；同業 P/E 依收盤比例換算（ASM、K&S、Disco；韓美改用 10-02 報價換算；ASMPT 9-23 收盤未取得沿用），中位數 26.0 → ", (f'TEXT({_B("pmed")},"0.0")',), "。(3) HTML 橫幅附註幣別改「歐元」；情境驅動表依節標題定位。"
    "上游：tsmc v0.5.2（PR #356）成品。新舊對照（v0.2.1 → v0.2.2）：DCF 目標價 67.69 → ", (f'TEXT({_B("dcftp")},"0.00")',), "，加權目標價 143.85 → ", (f'TEXT({_B("tpw")},"0.00")',), "，上檔空間 −0.9% → ", (f'TEXT({_B("upw")},{_SP})',), "，投資建議 中立 → ", (_rec,), "。"))

_HB = lambda s_, y: f"PL!{COL[y]}{SUMR[(s_, 'hbr')]}"
_RV = lambda s_, y: f"PL!{COL[y]}{SUMR[(s_, 'rev')]}"
RD.cell(_R + 4, 1, XF("重點觀察 3：最敏感的是邏輯（SoIC 類）混合鍵合導入速度：導入比例 ×0.7／×1.3 使 FY2027 EPS ", (f'TEXT(Sens!E{_srow("邏輯導入 低")},{_SP})',), "／", (f'TEXT(Sens!E{_srow("邏輯導入 高")},{_SP})',),
    "，改走情境 B 路徑 ", (f'TEXT(Sens!E{_srow("邏輯導入 取情境 B")},{_SP})',), "；HBM 混合鍵合取 Disco 低值 ", (f'TEXT(Sens!E{_srow("HBM 混合鍵合 Disco 低值")},{_SP})',), "（情境 A 為基準）。下一個檢驗事件是 Q4-26 財報（約 2027-02 下旬）的混合鍵合訂單（Q3-26 訂單 €342.6M）。"))
RD.cell(_R + 3, 1, XF("重點觀察 2：本模型 12 個月後前瞻 EPS ", (f'TEXT({_B("feps")},"0.00")',), " 比共識前瞻 EPS ", _T("cons_feps", "0.00"), " 低 ", (f'TEXT(-{_B("geps")},"0.0%")',), "；共識目標價 ", _T("cons_tp", "0.00"), " 隱含 ",
    (f'TEXT(cons_tp/cons_feps,"0.0")',), " 倍，同業中位數 ", (f'TEXT({_B("pmed")},"0.0")',), " 倍（倍數因素 ", (f'TEXT({_B("gmul")},{_SP})',), "）。標準版 DCF 情境價值（推到 12 個月後）", *_3(lambda s_: f'TEXT(Val!{dict(zip(SC, "BCD"))[s_]}{V2T["dcf12"]},"0.0")'), "。"))
r = RD.max_row + 2
RD.cell(r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.2 起；上方各列原文保留給下游）").font = Font(bold=True); r += 1
RD.cell(r, 1, "命題：BESI 的盈餘由混合鍵合機的新機需求決定——邏輯（SoIC 類）看 AI 先進封裝晶圓 × 混合鍵合導入比例，HBM 看 HBM 晶粒 × 混合鍵合占比 ÷ 機台產能；傳統貼合機等主流業務隨設備市場循環。以下三個問題依序回答。"); r += 1
RD.cell(r, 1, "命題 1：混合鍵合能長多大。混合鍵合營收占 BESI 營收由 FY2026 升到 FY2027–FY2029 的多少。"); r += 1
RD.cell(r, 1, "命題 2：2027 年 CoWoS 增速放緩後誰接棒。邏輯導入比例與 HBM4E／HBM5 改用混合鍵合，哪一個對 EPS 影響大。"); r += 1
RD.cell(r, 1, "命題 3：每股值多少。用 DCF 與同業倍數（含 BESI 相對同業的長期倍數比）算出的目標價，和現價相比是高是低。"); r += 1
RD.cell(r, 1, XF("重點 1：合理價值", (f'IF({_B("upw")}>=0,"高於","低於")',), "現價，投資建議", (_rec,), "。加權目標價約 ", (f'TEXT({_B("tpw")},"0.0")',), " 歐元，比現價 ", _T("px", "0.0"), " 歐元", (f'IF({_B("upw")}>=0,"高 ","低 ")&TEXT(ABS({_B("upw")}),"0.0%")',),
    "。兩種算法方向相反：標準版 DCF 約 ", (f'TEXT({_B("dcftp")},"0.0")',), " 歐元（貢獻 ", (f'TEXT(tp_w_dcf*({_B("dcftp")}-px)/px,{_SP})',), "），Comparable（相對倍數調整後約 ", _T("tp_comp_adj", "0.0"), " 歐元）貢獻 ", (f'TEXT((1-tp_w_dcf)*(tp_comp_adj-px)/px,{_SP})',),
    "。DCF 低是因為 WACC ", _T("wacc", "0.0%"), "（β ", _T("beta", "0.00"), " 為 自算 EU 半導體設備產業 β，假設）與情境 B、C 的 EPS 明顯低於情境 A。")); r += 1
RD.cell(r, 1, XF("重點 2：混合鍵合占營收上升，但情境分歧大。混合鍵合營收占營收 FY2026 約 ", (f'TEXT({_HB("B", 2026)}/{_RV("B", 2026)},"0%")',), "，FY2028 三情境 ", *_3(lambda s_: f'TEXT({_HB(s_, 2028)}/{_RV(s_, 2028)},"0%")'),
    "；FY2028 EPS ", *_3(lambda s_: f'TEXT({_E(s_, 2028)},"0.00")'), " 歐元。混合鍵合營收公司不揭露，FY2026 占比 25% 為假設。")); r += 1
RD.cell(r, 1, XF("重點 3：最敏感的是邏輯（SoIC 類）導入速度。導入比例 ×0.7／×1.3 使 FY2027 EPS ", (f'TEXT(Sens!E{_srow("邏輯導入 低")},{_SP})',), "／", (f'TEXT(Sens!E{_srow("邏輯導入 高")},{_SP})',),
    "；HBM 混合鍵合取 Disco 低值 ", (f'TEXT(Sens!E{_srow("HBM 混合鍵合 Disco 低值")},{_SP})',), "（情境 A 為基準的 EPS 敏感度；導入比例為假設）。")); r += 1
RD.cell(r, 1, XF("重點 4：v0.2 起 DCF 改為標準版（無槓桿自由現金流折現），DCF 目標價由舊法 96.7 歐元降為 ", (f'TEXT({_B("dcftp")},"0.0")',), " 歐元（新舊對照見 README 頁 v0.2 版本說明）。主因是折現率：WACC ", _T("wacc", "0.0%"),
    "（股權成本 ", _T("ke", "0.0%"), "＝rf ", _T("rf", "0.00%"), " ＋ β ", _T("beta", "0.00"), " × ERP 5%；β 為 自算 EU 半導體設備產業 β 依市值 D/E 重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設），高於舊法 10%。終值現值占情境 B 企業價值 ",
    (f'TEXT(Val!C{_SD["tvsh"]},"0%")',), "、隱含終值 EV／EBITDA ", (f'TEXT(Val!C{_SD["mult"]},"0.0")',), " 倍。DCF 參數案例（以加權目標價為基準）：β 低／高 ", (f'TEXT({_TS(1, "lo")},{_SP})',), "／", (f'TEXT({_TS(1, "hi")},{_SP})',),
    "、WACC −1pt／＋1pt ", (f'TEXT({_TS(0, "lo")},{_SP})',), "／", (f'TEXT({_TS(0, "hi")},{_SP})',), "、DCF 權重 0.3／0.7 ", (f'TEXT({_TS(10, "lo")},{_SP})',), "／", (f'TEXT({_TS(10, "hi")},{_SP})',), "（β 低／高＝β_u ∓ 0.3 重新加槓桿，測試案例）。")); r += 1
_tv = _SD["tvsh"]
RD.cell(r, 1, XF("重點 5：美元口徑折現（Sens 案例，不是基準）：無風險利率改美國 10 年期 ", _T("rf_us", "0.00%"), "（基準荷蘭 ", _T("rf", "0.00%"), "）＋β ×（ERP＋CRP），股權成本 ", ('TEXT(rf_us+beta*(erp+crp),"0.0%")',),
    "、永續成長率＝MIN(3%, 美國 10 年期)＝", ('TEXT(MIN(g_cap,rf_us),"0.0%")',), "，現金流與匯率不變；加權目標價 ", (f'TEXT(Sens!C{_TV[0] + 9},"0.0")',), " 歐元（相對基準 ", (f'TEXT({_TS(9, "lo")},{_SP})',), "）。",
    (f'IF(OR(Val!B{_tv}>0.8,Val!C{_tv}>0.8,Val!D{_tv}>0.8),"終值現值占企業價值超過 80% 的情境："&IF(Val!B{_tv}>0.8,"A "&TEXT(Val!B{_tv},"0%")&" ","")&IF(Val!C{_tv}>0.8,"B "&TEXT(Val!C{_tv},"0%")&" ","")&IF(Val!D{_tv}>0.8,"C "&TEXT(Val!D{_tv},"0%"),"")&"（DCF 價值大部分來自終值）。","三情境終值現值占企業價值都未超過 80%（A／B／C "&TEXT(Val!B{_tv},"0%")&"／"&TEXT(Val!C{_tv},"0%")&"／"&TEXT(Val!D{_tv},"0%")&"）。")',))); r += 1
r += 1
RD.cell(r, 1, "命題回覆（HTML 用；依本模型計算逐一回答上面三個命題）").font = Font(bold=True); r += 1
RD.cell(r, 1, XF("混合鍵合能長多大？答：情境差很大。混合鍵合營收 FY2029 三情境 ", *_3(lambda s_: f'TEXT({_HB(s_, 2029)},"#,##0")'), " 百萬歐元，占營收 ", *_3(lambda s_: f'TEXT({_HB(s_, 2029)}/{_RV(s_, 2029)},"0%")'),
    "（情境 A／B／C）；FY2026 混合鍵合占比為假設（公司不揭露），水準由校準係數吸收。")); r += 1
RD.cell(r, 1, XF("誰接棒？答：邏輯導入的影響大於 HBM。邏輯導入比例 ×0.7／×1.3 使 FY2027 EPS ", (f'TEXT(Sens!E{_srow("邏輯導入 低")},{_SP})',), "／", (f'TEXT(Sens!E{_srow("邏輯導入 高")},{_SP})',),
    "，HBM 混合鍵合改取 Disco 低值只有 ", (f'TEXT(Sens!E{_srow("HBM 混合鍵合 Disco 低值")},{_SP})',), "（情境 A 為基準）；情境 B、C 的 FY2028 EPS 比情境 A 低 ", (f'TEXT(1-{_E("B", 2028)}/{_E("A", 2028)},"0%")',), "／", (f'TEXT(1-{_E("C", 2028)}/{_E("A", 2028)},"0%")',), "。")); r += 1
RD.cell(r, 1, XF("每股值多少？答：加權目標價約 ", (f'TEXT({_B("tpw")},"0.0")',), " 歐元（DCF ", (f'TEXT({_B("dcftp")},"0.0")',), "、Comparable 相對倍數調整後 ", _T("tp_comp_adj", "0.0"), "，權重各半），比現價 ", _T("px", "0.0"), " ",
    (f'IF({_B("upw")}>=0,"高 ","低 ")&TEXT(ABS({_B("upw")}),"0.0%")',), "，投資建議", (_rec,), "；只看 Comparable（市場主流同業法）為 ", (f'TEXT({_B("comptp")},"0.0")',), "（", (f'TEXT({_B("upc")},{_SP})',), "），市場共識目標價 ", _T("cons_tp", "0.0"), "。")); r += 1
r += 1
RD.cell(r, 1, "展示層輔助：Comparable 目標價（相對倍數調整後）的上檔空間（HTML 估值表用；加權目標價使用的 Comparable 即此值）")
RD.cell(r, 2, "=tp_comp_adj/px-1").number_format = "0.0%"
# ---------------- vv0.2.3（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守 ----------------
# 工作單 px1105（Andy 2026-11-06 07:28 價格、03:14 情境名稱）：只改報價與說明文字；rf、共識 EPS、預測用匯率、模型假設不改。
# 同業前瞻 P/E＝現行倍數 × 11-05 收盤 ÷ 現行報價日收盤（共識 EPS 不變）；來源 Yahoo Finance 日線收盤 2026-11-05（/home/claude/px/prices_20261105.json）。
def _px1105(wb, ver, tk, px5, px4, peer5, peer_old):
    import re as _re
    INw, Vw, RDw = wb["In"], wb["Val"], wb["README"]
    _hist = lambda v: isinstance(v, str) and (v.startswith("v0.") or v.startswith('="v0.'))
    # (1) 現價 px（bb_px 若有，公式連動 px）
    r = next(r for r in range(1, INw.max_row + 1) if INw.cell(r, 1).value == "px")
    old = INw.cell(r, 5).value
    assert abs(old - px4) < 1e-9, (old, px4)
    INw.cell(r, 5).value = px5
    INw.cell(r, 2).value = str(INw.cell(r, 2).value).replace("2026-11-04 收盤", "2026-11-05 收盤")
    INw.cell(r, 8).value = f"Yahoo Finance 日線收盤 2026-11-05：{px5:,}（{tk}）"
    INw.cell(r, 9).value = f"{ver}（2026-11-06）：現價改 2026-11-05 收盤（原 2026-11-04 收盤 {px4:,}）"
    skip = {(INw.title, r, 8), (INw.title, r, 9)}
    # (2) Comparable 同業前瞻 P/E
    h = next(r for r in range(1, Vw.max_row + 1) if str(Vw.cell(r, 1).value or "").startswith("0.2 Comparable"))
    out = []
    for rr in range(h + 1, h + 16):
        t, pe, d = Vw.cell(rr, 2).value, Vw.cell(rr, 3).value, Vw.cell(rr, 4).value
        if not (isinstance(t, str) and isinstance(d, str) and _re.match(r"\d{4}-\d{2}-\d{2}$", d)):
            continue
        p5 = peer5[t]; e = str(Vw.cell(rr, 5).value or "")
        if isinstance(pe, (int, float)) and d == "2026-11-04":
            p0 = peer_old[(t, d)]
            Vw.cell(rr, 3).value = round(pe * p5 / p0, 2)
            Vw.cell(rr, 5).value = e + f"；{ver}：換算到 2026-11-05＝{pe}（2026-11-04）× 11-05 收盤 {p5:,} ÷ 11-04 收盤 {p0:,}（Yahoo Finance 日線收盤 2026-11-05；共識 EPS 不變）"
        elif isinstance(pe, (int, float)):   # 報價日早於 11-04：現行倍數 × 11-05 收盤 ÷ 原報價日收盤
            p0, p0src = peer_old[(t, d)]
            Vw.cell(rr, 3).value = f"={pe}*{p5}/{p0}"
            Vw.cell(rr, 5).value = (_re.sub(r"；\d{4}-\d{2}-\d{2} 收盤未取得.*$", "", e) + f"；{ver}：換算到 2026-11-05＝{pe}（{d}）× Yahoo Finance 日線收盤 2026-11-05 {p5:,} ÷ {d} 收盤 {p0:,}（{p0src}；共識 EPS 不變）")
        elif isinstance(pe, str) and _re.match(r"^=[\d.]+\*[\d.]+/[\d.]+$", pe) and d == "2026-11-04":   # =原倍數*11-04 收盤/原報價日收盤
            a, b, c = _re.match(r"^=([\d.]+)\*([\d.]+)/([\d.]+)$", pe).groups()
            assert abs(float(b) - peer_old[(t, d)]) < 1e-9, (t, b)
            Vw.cell(rr, 3).value = f"={a}*{p5}/{c}"
            Vw.cell(rr, 5).value = _re.sub(r"日線收盤 2026-11-04 [\d,.]+ ÷", f"日線收盤 2026-11-05 {p5:,} ÷", e)
            assert Vw.cell(rr, 5).value != e, e
        elif isinstance(pe, str) and _re.match(r"^=[\d.]+/\([\d.]+/[\d.]+\)$", pe) and d == "2026-11-04":   # =11-04 收盤/(取得日價格/Forward PE)
            b, c = _re.match(r"^=([\d.]+)/(\([\d.]+/[\d.]+\))$", pe).groups()
            assert abs(float(b) - peer_old[(t, d)]) < 1e-9, (t, b)
            Vw.cell(rr, 3).value = f"={p5}/{c}"
            Vw.cell(rr, 5).value = e.replace("2026-11-04 收盤（Yahoo Finance 日線收盤）", "2026-11-05 收盤（Yahoo Finance 日線收盤）", 1) + f"；{ver}：分子改 2026-11-05 收盤 {p5:,}"
        else:
            raise ValueError((t, pe, d))
        Vw.cell(rr, 4).value = "2026-11-05"
        for cc in (3, 4, 5): skip.add((Vw.title, rr, cc))
        out.append(t)
    assert out
    # (3) 其他說明文字的現價日期（版本沿革列與 README A1 不改）
    PX_RE = [("2026-11-04 收盤", "2026-11-05 收盤"), ("日線收盤 2026-11-04", "日線收盤 2026-11-05"), ("股價日 2026-11-04", "股價日 2026-11-05")]
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str) or (ws.title, c.row, c.column) in skip or _hist(v) or (ws.title == "README" and c.coordinate == "A1"):
                    continue
                w = v
                for a, b in PX_RE: w = w.replace(a, b)
                if "現價" in w and "px" in w: w = w.replace("（2026-11-04）", "（2026-11-05）")
                # (4) 情境名稱改回 情境 A（樂觀）／B（基準）／C（保守）（Andy 2026-11-06 03:14，取代第 23 點）；本模型「順利／平平／不如預期」皆為情境名稱
                w = w.replace("隱含價（下檔）", "隱含價（保守）").replace("順利", "樂觀").replace("平平", "基準").replace("不如預期", "保守")
                if w != v: c.value = w
    # (5) 版本
    RDw["A1"] = RDw["A1"].value + f"；{ver}（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守"
    RDw.cell(RDw.max_row + 2, 1, f"{ver}：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守")
    return out

_PX1105 = _px1105(wb, 'v0.2.3', 'BESI.AS', 140.9, 152,
    {'ASM.AS': 635.8, '0522.HK': 101, 'KLIC': 59.83, '6146.T': 41450, '042700.KS': 169100},
    {('ASM.AS', '2026-11-04'): 683.6, ('0522.HK', '2026-09-23'): (171, '2026-09-23 收盤 HK$171.00 取自 TOWA 模型 Val 同業列（stockanalysis 取得日價格）'), ('KLIC', '2026-11-04'): 68.44, ('6146.T', '2026-11-04'): 47370, ('042700.KS', '2026-11-04'): 186100})
# ---------------- v0.2.4（2026-11-15）：三層協調 C4 兩讀數（Coord 頁；快照 besi/coord_alt.json）、個股 HTML 版面 v1.3、C0（公司實績） ----------------
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD  # noqa: E402
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR:
    COORD.stamp(wb, "v0.2.3", "v0.2.4", "2026-11-15")
    if not os.environ.get("BESI_OVERRIDE") and not os.environ.get("BESI_SNAP"):
        # v0.2.4：個股 HTML 版面規格 v1.3、三層協調 C0（含公司實績）與兩讀數（besi/v024_post.py；只新增頁與列，既有數值格不變）
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import v024_post  # noqa: E402
        print(v024_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), SIL, _CR, PB, SUMR, EQ_F))
# v0.2.5（2026-11-16）：工作單 px1113——現價與同業報價改 2026-11-13 收盤（besi/px1113_post.py；只改價格輸入與說明文字）
import px1113_post as P1113  # noqa: E402
_HERE = os.path.dirname(os.path.abspath(__file__))
_N1113 = open(os.path.join(_HERE, "px1113_note.txt"), encoding="utf-8").read().strip() if os.path.exists(os.path.join(_HERE, "px1113_note.txt")) else "v0.2.5（2026-11-16）：現價與同業報價改 2026-11-13 收盤（工作單 px1113）。"
print(P1113.apply(wb, _HERE, dict(ver="v0.2.5", old_ver="v0.2.4", tk="BESI.AS", note=_N1113 + " ")))
# v0.2.6（2026-11-21）：工作單 px1120——現價與同業報價再改 2026-11-20 收盤（besi/px1120_post.py；接在 px1113 之後，只改價格輸入與說明文字）
import px1120_post as P1120  # noqa: E402
_N1120 = open(os.path.join(_HERE, "px1120_readme_note.txt"), encoding="utf-8").read().strip() if os.path.exists(os.path.join(_HERE, "px1120_readme_note.txt")) else "v0.2.6（2026-11-21）：現價與同業報價改 2026-11-20 收盤（工作單 px1120）。"
print(P1120.apply(wb, _HERE, dict(ver="v0.2.6", old_ver="v0.2.5", tk="BESI.AS", note=_N1120 + " ")))
# v0.2.7（2026-12-06，Gemini G-A01 第 17 批）：版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev='v0.2.6', ver='v0.2.7', built="2026-12-06", note='更正（Gemini G-A01 第 17 批 A01-besi-01、02、03）——(1) 12 個月內股利改 FY2025 股利（2026 年已付 125.368 百萬歐元，每股 1.58；原用 FY2024 的 172.81）；(2) 長期折舊與資本支出率改含資本化開發支出及其攤銷（年度財報現金流量表）；(3) 債務改票據本金 350（原帳面 345.29）。以 12 月 3 日收盤 146.65 計加權目標價 144.49 → 144.36，中立不變', short='股利、折舊與資本支出率、債務本金更正（Gemini G-A01 第 17 批）'))
# v0.2.8（2026-12-25）：上游成品更新後重建；股價與同業報價停在觀察名單凍結日
print(_vn.apply(wb, prev='v0.2.7', ver='v0.2.8', built="2026-12-25", note='上游成品更新後重建（SK 海力士、台積電與設備市場模型；設備市場採 SEMI 12 月預測），本模型的營運假設不變；同業法的目標時點改由股價日＋12 個月自動算；情境標題的顆數係數改讀上游。股價與同業報價停在觀察名單的凍結日（12 月 17 日）', short='上游成品更新後重建，假設不變'))
if not os.environ.get("COORD_RUN"):   # A1 歷史段落：前兩次改版時版號被一併往上改，改回當時的 v0.2.6
    import re; wb["README"]["A1"].value = re.sub(r"v0\.2\.[78](?=（2026-11-21）)", "v0.2.6", wb["README"]["A1"].value)
for _r in range(4, wb["In"].max_row + 1):   # 目標時點與權重的顯示格式
    if wb["In"].cell(_r, 1).value in ("px_d", "tgt_d"): wb["In"].cell(_r, 5).number_format = "yyyy-mm-dd"
    elif wb["In"].cell(_r, 1).value in ("ntm_a", "ntm_b", "ntm_c", "cn_sh", "cn_cutC", "cn_cutAB"): wb["In"].cell(_r, 5).number_format = "0.0%"
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "besi")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
print("PB", {s: PB[s] for s in SC}); print("SUMR", SUMR); print("VAL", VAL, "PXROW", PXROW, "fwd rows to", fr, "SENS_LAST", SENS_LAST, "Recon last", rr_)
print("UR", UR)
