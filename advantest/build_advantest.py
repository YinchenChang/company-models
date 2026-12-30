# Advantest（6857.T）收支與估值模型 v0.7.1（AI 半導體 Project 步驟 5：設備與材料——第一家公司）
# 用法：python3 advantest/build_advantest.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度 4 月到隔年 3 月：FY2026＝2026-04～2027-03。金額：日圓十億（¥B）為主，另列美元（US$B）。
import sys, os, glob
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "markets", "memory"))
import market as MEM
sys.path.insert(0, os.path.join(ROOT, "tools"))
sys.path.insert(0, os.path.join(ROOT, "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）
import cycle_position as CP
import fcff_dcf as FD   # v0.7：標準版 DCF（無槓桿自由現金流＋WACC）共用模組

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
# v0.7.8（Gemini G-A01 第 08 批 OBS-B08-01）：情境 B 顆數係數說明文字改讀 um28_B／um29_B（原寫死 ×0.8／0.85）
UMT = lambda t: '="' + t.replace('"', '""').replace("{28}", '"&TEXT(um28_B,"0.00")&"').replace("{29}", '"&TEXT(um29_B,"0.00")&"').replace("{28C}", '"&TEXT(um28_C,"0.00")&"').replace("{29C}", '"&TEXT(um29_C,"0.00")&"') + '"'   # v0.8：{28C}／{29C}＝情境 C 係數
KEY = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook()
def hdr(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
SC = ("A", "B", "C")

# ---------------- 讀入其他模型的成品（唯讀；不修改它們） ----------------
def only(pattern):
    fs = glob.glob(os.path.join(ROOT, pattern))
    assert len(fs) == 1, (pattern, fs)
    return fs[0]
TSMC_F = only("tsmc/dist/*.xlsx"); SKH_F = only("skhynix/dist/*.xlsx"); EQ_F = only("markets/equipment/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)

ws_ = openpyxl.load_workbook(TSMC_F, data_only=True)["In"]
TS = {}   # 台積電模型 In 頁：情境顆數係數與 2029 成長
for r in ws_.iter_rows(min_row=4):
    k = r[0].value
    if k and (k.startswith("um2") or k.startswith("g29_") or k.startswith("u_")):
        TS[k] = (r[4].value, f"{rel(TSMC_F)}｜In!E{r[0].row}")
# 與 markets/memory 的 UNITS 必須一致（同一份）
for k, nm, u, gb, tag, src in MEM.UNITS:
    for i, y in enumerate((26, 27, 28)):
        assert abs(TS[f"u_{k}_{y}"][0] - u[i]) < 1e-9, (k, y)

ws_ = openpyxl.load_workbook(SKH_F, data_only=True)["Mkt"]
SHIP = {}   # HBM 出貨位元（EB），三情境各一列（markets/memory v0.4 起隨情境顆數係數變動）
for r in ws_.iter_rows():
    lab = str(r[0].value or "")
    if lab.startswith("出貨＝MIN"):
        sc_ = lab[-2]
        SHIP[sc_] = ([r[2 + j].value for j in range(5)], f"{rel(SKH_F)}｜Mkt!C{r[0].row}:G{r[0].row}")
assert sorted(SHIP) == ["A", "B", "C"] and all(v is not None for sc_ in SHIP for v in SHIP[sc_][0])

ws_ = openpyxl.load_workbook(EQ_F, data_only=True)["Mkt"]
DRAM = {}; TEST = None; _n = 0
for r in ws_.iter_rows():
    lab = r[0].value
    if lab == "DRAM（含 HBM）〔AI〕":
        s = SC[_n]; _n += 1
        DRAM[s] = ([r[2 + j].value for j in range(5)], f"{rel(EQ_F)}｜Mkt!C{r[0].row}:G{r[0].row}")
    if lab == "測試設備":
        TEST = ([r[2 + j].value for j in range(5)], f"{rel(EQ_F)}｜Mkt!C{r[0].row}:G{r[0].row}")
# 記憶體測試機「不隨 HBM」那一半的驅動：情境 A、B 改讀顆數調整前的 DRAM 設備（記憶體設備合計 × DRAM 占比），避免 HBM 的顆數折減在 HBM 位元與 DRAM 設備支出各扣一次。
# 情境 C 的上游已避開重複（記憶體下行 dn_mem 之外不再扣 HBM），照讀原列。
_mk = {str(r[0].value): [r[2 + j].value for j in range(5)] for r in ws_.iter_rows() if isinstance(r[0].value, str)}
_dsh = next(v for k, v in _mk.items() if k.startswith("DRAM ÷（DRAM＋NAND）：分配用"))
for s in ("A", "B"):
    _tot = next(v for k, v in _mk.items() if k.startswith(f"記憶體設備合計（{s}；顆數調整前"))
    DRAM[s] = ([v if j < 2 else _tot[j] * _dsh[j] for j, v in enumerate(DRAM[s][0])], f"{rel(EQ_F)}｜Mkt「記憶體設備合計（{s}；顆數調整前）」× DRAM 占比（2027–2029）")
assert _n == 3 and TEST
PEAK, PEAK_SRC = CP.peak_years(ROOT)   # 設備股共用循環位置規則：各情境見頂年度（markets/equipment）

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億日圓（¥B）、十億美元（US$B）；顆數：百萬顆。每個輸入附兩個來源（來源2 找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。公司原文（advantest.com）在建置環境無法開啟，數字取自搜尋引擎對公司文件的摘錄，並與第二來源交叉；原文待人工複核"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t))
def inp(*a):   # v0.7 起，測試市場的行業輸入（Siliconomics M21：鍵加前綴 ts_）改讀本庫快照
    rows.append((a[0], *SIL.row9("ts_" + a[0])[1:]) if ("ts_" + a[0]) in SIL.V else a)

CO = "公司"
sec("A. 加速器顆數（markets/memory 與 HBM、台積電模型同一份；情境係數讀台積電模型成品，不另訂）")
for k, nm, u, gb, tag, src in MEM.UNITS:
    for i, y in enumerate((26, 27, 28)):
        inp(f"u_{k}_{y}", f"{nm} 顆數 20{y}", "百萬顆", None, u[i], None, tag, "markets/memory/market.py UNITS：" + src if i == 0 else "同上", f"台積電模型 {TS[f'u_{k}_{y}'][1]}（值相同，建置時檢查）" if i == 0 else "同上")
    inp(f"g29_{k}", f"{nm} 2029 顆數成長", "%", None, TS[f"g29_{k}"][0], None, "Assumed", TS[f"g29_{k}"][1], "markets/memory 無 2029；沿用台積電模型")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", TS[f"um28_{s}"][1], SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", TS[f"um29_{s}"][1], SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))
inp("cy30g", "2030 年（日曆年）顆數與記憶體測試機相對 2029 的變化（只用於 FY2029 的 1／4）", "%", -0.10, 0.0, 0.10, "Assumed", "無：市場層只到 2029", "FY2029＝3/4×CY2029＋1/4×CY2030，需要 CY2030；基準持平")

sec("B. SoC 測試機市場（日曆年）與校準：AI 市場＝加權顆數 × 每加權顆測試支出；另加非 AI SoC")
inp("mk_soc25", "SoC 測試機市場 CY2025", "US$B", None, 6.9, None, "Interested-party", "Advantest（測試機廠，有誇大市場傾向）：CY2025 約 6.9（FY2025 簡報；經二手轉述，搜尋摘錄）", "第二來源：未找到")
inp("mk_mem25", "記憶體測試機市場 CY2025", "US$B", None, 2.1, None, "Interested-party", "同上：約 2.1", "第二來源：未找到")
inp("mk_soc26", "SoC 測試機市場 CY2026（公司上修後）", "US$B", 10.5, 11.0, 11.5, "Interested-party", "Advantest FY2026 Q1 決算說明（2026-07-29，公司原文 JE_BIZ_260729_note）：CY2026 SoC 測試機市場上修至 105–115 億美元", "4/27 簡報為 87–95 億（原寫 4/27 為誤植）；SoC＋記憶體合計 130–145 億（同日原文）。2026-10-28 來源複核")
inp("mk_mem26", "記憶體測試機市場 CY2026", "US$B", 2.5, 2.75, 3.0, "Interested-party", "Advantest：2.5–3.0（公司原文未開啟，二手摘錄）", "合計 13.0–14.5 的二手說法間接支持；第二來源：未找到")
inp("nonai26", "非 AI SoC 測試機市場 CY2026（手機、車用、PC、工業等）", "US$B", 3.7, 4.3, 4.9, "Analogy", "AI 需求出現前的 SoC 測試機市場：Teradyne 4Q22 法說（marketbeat 逐字稿）CY2022 約 4.6、較 2021 −6%（2021 約 4.9，Derived）；Teradyne 2Q23 法說 CY2023 3.7–4.1（https://www.marketbeat.com/earnings/transcripts/86996 、/94281）。低＝CY2023 下緣 3.7，高＝CY2021 推得 4.9，基準＝兩者中點 4.3", "第二來源：Advantest FY2023 4Q Investor Note 列 SoC 測試機市場 4.3／4.0／3.3（年份標籤未能從摘錄確認，僅作數量級佐證）。搜尋過：Teradyne 4Q20／4Q22／2Q23 法說、Advantest 各季 Note 與 Investors Guide、Technavio／ResearchAndMarkets（只有增量或不一致的估計，未採）。與現在的差異：(1) 2021–22 已含早期 AI／運算（Teradyne 稱運算部分歷來僅 US$0.5–0.6B，2020）；(2) 2023 後手機大幅走弱（2020 年手機測試市場約 1.7）、車用 ADAS 與工業走強；(3) Teradyne 與 Advantest 對 TAM 的定義不同（兩家 CY2024 分別約 4.0–4.2 與 4.1，相近）；(4) 基準假設 2026 非 AI 回到 2021–23 區間的中點")
inp("g_nonai", "非 AI SoC 市場年增", "%", 0.0, 0.04, 0.08, "Assumed", "無", "—")
inp("eff_par", "平行測試效率提升（每年降低每加權顆所需測試支出）", "%/年", 0.05, 0.0, 0.10, "Assumed", "無：基準為 0，不納入基準（納入等於用 SEMI 預測校準）；只在 Sens 列 5%／10%", "低欄＝5%、高欄＝10%（Sens 用）；公司未揭露平行度提升")
inp("asp_m", "高階 SoC 測試機平均單價", "US$M／台", 1.0, 1.5, 2.5, "Assumed", "無：公司不揭露台數與單價", "只影響「每百萬顆機台數」的顯示（k＝每顆支出 ÷ 單價），不影響營收與 EPS")
for k, nm, tt, lo, hi, src in (
    ("bw", "NVIDIA Blackwell", 1.0, 0.9, 1.1, "基準世代（定義為 1.0）"),
    ("rb", "NVIDIA Rubin", 1.3, 1.1, 1.6, "晶粒數、HBM4 堆疊數、介面速度上升；Assumed"),
    ("ru", "NVIDIA Rubin Ultra", 1.7, 1.3, 2.2, "4 顆光罩尺寸晶粒＋16 疊 HBM4E（台積電模型 PP 表）；Assumed"),
    ("hp", "NVIDIA Hopper", 0.6, 0.5, 0.8, "單晶粒、HBM3E；上一世代"),
    ("amd", "AMD Instinct", 1.1, 0.9, 1.4, "MI455X 12 疊 HBM4；Assumed"),
    ("tpu", "Google TPU", 1.0, 0.8, 1.3, "TPU 7→8；Assumed"),
    ("trn", "AWS Trainium", 0.8, 0.6, 1.1, "較 Blackwell 簡單；Assumed"),
    ("oth", "其他 ASIC", 0.7, 0.5, 1.0, "中小型 ASIC；Assumed")):
    inp(f"tt_{k}", f"每顆測試時間係數（Blackwell＝1.0）：{nm}", "x", lo, tt, hi, "Assumed", "無實證：公司稱每顆測試時間隨複雜度與世代上升，未給倍數；" + src, "第二來源：未找到。校準在 2026 年進行，所以係數只決定世代間的相對權重")
sec("C. 市占")
inp("sh_soc", "Advantest SoC 測試機市占（CY2026：三季實績＋第四季指引推估 ÷ 匯率 ÷ CY2026 市場；FY 口徑沿用）", "%", "=sh_soc-0.05", "=(Q!E4+q1_soc+q2_soc+(g_soc-q1_soc-q2_soc)/2)/(fx*mk_soc26)", "=sh_soc+0.05", "Derived", "Q 頁 2026-01～09 三季 SoC 實績（237.2＋259.6＋353.3）＋10～12 月以 FY2026 下半年 SoC 指引（1,375.0 − 上半年 612.9）的一半估；÷ 匯率 ÷ Siliconomics CY2026 SoC 市場（v0.9：11.5）", "v0.6 前為公司自估 CY2025 66%（FY2025 簡報，二手轉述；改列 sh_soc25 只作對照）。泰瑞達 3Q26 法說：運算市場擴大、對手在運算強，稀釋其整體份額（同方向）。低／高＝±5 個百分點（Assumed）")
inp("shC_28", "情境 C：FY2028 市占（v0.8 起＝基準市占）", "%", 0.61, "=sh_soc", "=sh_soc", "Assumed", "與 Teradyne 模型 v0.5 對齊：該模型的保守情境不再接收 Advantest 讓出的份額，兩家合計在三個情境都約 98%（見 Recon）；前版 61% 沒有接收方", "低＝前版 61%（2 年內回到 CY2024 的 56% 的路徑）")
inp("shC_29", "情境 C：FY2029 市占（v0.8 起＝基準市占）", "%", 0.56, "=sh_soc", "=sh_soc", "Assumed", "同上", "低＝前版 56%（CY2024 市占，Advantest 簡報）")
inp("sh_mem", "Advantest 記憶體測試機市占（FY2025 實績 ÷ FY2025 市場，Derived）", "%", "=sh_mem-0.05", "=a25_mem/(fmk_mem25*fx)", "=sh_mem+0.05", "Derived", "FY2025 實績（Q 頁）÷（3/4×CY2025＋1/4×CY2026 市場）÷ 匯率", "公司稱 CY2025 記憶體市占略低於前一年（二手轉述）；±5 個百分點為 Assumed")
inp("w_hbm", "記憶體測試機需求中隨 HBM 位元成長的比重（其餘隨 DRAM 設備支出）", "%", 0.3, 0.5, 0.7, "Assumed", "無：公司稱 HBM 測試機為記憶體成長主力", "第二來源：未找到")
sec("D. 記憶體（讀 markets/memory 與 markets/equipment 成品；唯讀）")
for s in SC:
    for j, y in enumerate((25, 26, 27, 28, 29)):
        inp(f"hs{s}_{y}", f"HBM 出貨位元 20{y}（EB；{s}）", "EB", None, SHIP[s][0][j], None, "Derived", SHIP[s][1], "markets/memory Mkt：出貨＝MIN(需求 × 情境顆數係數, 供給)；2028–29 隨情境，2026–27 三情境相同")
for s in SC:
    for j, y in enumerate((25, 26, 27, 28, 29)):
        inp(f"dr{s}_{y}", f"DRAM 設備支出（含 HBM）20{y}（{s}）", "US$B", None, DRAM[s][0][j], None, "Derived", DRAM[s][1], "markets/equipment Mkt（以公司資本支出 × 設備占比推得）；情境 A、B 取加速器顆數調整前的值：HBM 的折減已在 HBM 位元那一半算過，不再扣第二次")
inp("semi_test26", "SEMI 測試設備 2026", "US$B", None, TEST[0][1], None, "Interested-party", TEST[1], "SEMI 2026 年 12 月年終預測；SEMI 為設備商協會（傾向樂觀）")
inp("semi_test27", "SEMI 測試設備 2027", "US$B", None, TEST[0][2], None, "Derived", TEST[1], "2026 年 12 月新聞稿的 2027 年增率換算")
inp("semi_test28", "SEMI 測試設備 2028", "US$B", None, TEST[0][3], None, "Interested-party", TEST[1], "同上")
sec("E. 其他系統與服務（前一年 × 成長率）")
inp("g_oth_26", "其他系統 FY2026 成長（公司 10 月指引 ÷ FY2025 − 1）", "%", 0.10, "=g_oth/a25_oth-1", 0.45, "Derived", "公司 FY2026 指引其他系統 110.5 ÷ FY2025 80.5（v0.4.1 為 Q1 年化）", "低／高 Assumed；Q1 年化僅一季")
inp("g_svc_26", "服務與其他 FY2026 成長（公司 10 月指引 ÷ FY2025 − 1）", "%", 0.10, "=g_svcg/a25_svc-1", 0.40, "Derived", "公司 FY2026 指引服務與其他 148.5 ÷ FY2025 109.2（v0.4.1 為 Q1 年化）", "低／高 Assumed")
for s, o, v in (("A", 0.15, 0.12), ("B", 0.10, 0.10), ("C", 0.00, 0.06)):
    inp(f"g_oth_{s}", f"其他系統 FY2027–29 年成長（{s}）", "%", o - 0.05, o, o + 0.05, "Assumed", "無：FY2025 其他系統無前年可比（公司僅揭露合計）", "—")
    inp(f"g_svc_{s}", f"服務與其他 FY2027–29 年成長（{s}）", "%", v - 0.04, v, v + 0.04, "Assumed", "FY2025 +12.7%（公司：裝機量成長）", "—")
sec("F. 毛利與營業費用（兩點推導：FY2025 實績與 FY2026 指引；不寫死利益率）")
inp("gm_g", "FY2026 指引毛利率（約 68%）", "%", 0.675, 0.68, 0.685, "Interested-party", "Advantest FY2026 Q2 決算說明（2026-10-28，JE_BIZ_261028_note）：全年毛利率約 68%（7 月版 66–67%）", "低／高 Assumed（±0.5 個百分點）")
inp("gm_a", "毛利率截距（＝FY2025 毛利率 − 斜率 × FY2025 SoC 占比）", "%", None, "=a25_gp/a25_rev-gm_b*a25_soc/a25_rev", None, "Derived", "兩點：FY2025（64.3%，SoC 占 68.0%）、FY2026 指引（10 月版毛利率約 68%，SoC 占 73.8%）", "毛利率隨 SoC 占比上升（公司：產品組合改善）；只有兩點，等同線性外推")
inp("gm_b", "毛利率斜率（每增加 1 個百分點 SoC 占比的毛利率變化）", "x", None, "=(gm_g-a25_gp/a25_rev)/(g_soc/g_rev-a25_soc/a25_rev)", None, "Derived", "同上", "—")
inp("gm_adj_C28", "情境 C：FY2028 毛利率額外調整（價格競爭）", "pt", -0.04, -0.01, 0.0, "Assumed", "無", "產能閒置與價格壓力（市占不變）")
inp("gm_adj_C29", "情境 C：FY2029 毛利率額外調整", "pt", -0.06, -0.02, 0.0, "Assumed", "無", "—")
inp("opex25", "營業費用 FY2025（毛利 − 營業利益）", "¥B", None, "=a25_gp-a25_oi", None, "Derived", "Q 頁", "—")
inp("opex_g", "營業費用 FY2026 指引（指引毛利率 × 指引營收 − 指引營業利益）", "¥B", None, "=gm_g*g_rev-g_oi", None, "Derived", "指引", "公司：R&D 全年預測 110.0（較 4 月 +10.0）")
inp("opex_var", "營業費用變動部分占營收（兩點斜率）", "%", None, "=(opex_g-opex25)/(g_rev-a25_rev)", None, "Derived", "（FY2026 指引營業費用 − FY2025）÷（營收差）", "—")
inp("opex_fix", "營業費用固定部分", "¥B", None, "=opex25-opex_var*a25_rev", None, "Derived", "FY2025 營業費用 − 變動部分 × FY2025 營收", "—")
inp("phi", "營業費用中變動部分占比（FY2025；Sens 用）", "%", 0.35, "=opex_var*a25_rev/opex25", 0.75, "Derived", "基準＝兩點推導值；低／高 Assumed", "—")
sec("G. 淨利、股數、匯率")
inp("nioi", "淨利 ÷ 營業利益", "x", 0.72, "=a25_ni/a25_oi", "=g_ni/g_oi", "Derived", "基準＝FY2025 實績 0.752；高＝FY2026 指引隱含 0.780（含戰略投資評價益，屬一次性，不當基準，只在 Sens 列示；處理方式同台積電模型的一次性利益）；低 Assumed（稅率正常化）", "FY2025 Q4 含選擇權評價益約 ¥17.3B")
inp("shares", "股數（指引淨利 ÷ 指引 EPS）", "百萬股", None, "=g_ni/g_eps*1000", None, "Derived", "741.5B÷1,027.08＝約 721.9M（10 月指引；10-29 起買回上限 280B／11 百萬股未計）", "FY2025 加權平均約 728.6M（淨利 375.4B÷515.15）")
inp("fx", "匯率", "¥/US$", 140, 150, 160, "Interested-party", "公司 FY2026 假設：第二季起 ¥150（Q1 FY26 法說；公司原文未開啟）", "第二來源：未找到。FY2025 實績不換匯；只用於把美元市場換成日圓營收")
sec("H. 公司指引（FY2026；2026-10-28 再上修）與對帳來源")
inp("g_rev", "指引營收 FY2026", "¥B", None, 1863.0, None, "Interested-party", "Advantest FY2026 Q2 決算短信（2026-10-28，E_FR_FY2026_2Q.pdf）", "7 月版 1,714.0、4 月版 1,420.0")
inp("g_oi", "指引營業利益 FY2026", "¥B", None, 967.0, None, "Interested-party", "同上", "7 月版 846.0、4 月版 627.5")
inp("g_ni", "指引淨利 FY2026（歸屬母公司）", "¥B", None, 741.5, None, "Interested-party", "同上", "7 月版 660.0、4 月版 465.5")
inp("g_soc", "指引 SoC 測試機 FY2026", "¥B", None, 1375.0, None, "Interested-party", "公司 Q2 FY26 簡報（JE_BIZ_261028_slide）", "7 月版 1,243.5、4 月版 999.5")
inp("g_mem", "指引記憶體測試機 FY2026", "¥B", None, 229.0, None, "Interested-party", "公司 Q2 FY26 簡報（JE_BIZ_261028_slide）", "7 月版 227.0、4 月版 201.0")
inp("g_eps", "指引 EPS FY2026（基本）", "¥", None, 1027.08, None, "Interested-party", "公司 FY2026 Q2 決算短信（2026-10-28）", "7 月版 911.64（來源複核建議值）")
inp("cons_rev26", "共識營收 FY2026", "¥B", None, 1760.0, None, "Interested-party", "stockanalysis.com 2026-10-07：¥1.76T", "第二來源：未找到")
inp("cons_oi26", "共識營業利益 FY2026", "¥B", None, 886.4, None, "Interested-party", "stockanalysis.com 2026-10-07", "第二來源：未找到")
for s in SC:
    inp(f"pk_{s}", f"情境 {s}：設備市場見頂年度（日曆年；循環位置規則用）", "年", None, PEAK[s], None, "Derived", PEAK_SRC[s], "設備股共用規則（tools/cycle_position.py）：FY(t) 早於見頂年＝中段、等於＝見頂、晚於＝谷底；設備市場模型 v0.1.2 的情境係數為 Assumed" if s == "A" else "同上")
inp("px", "股價（2026-10-23 收盤）", "¥", None, 32340, None, "Verified", "Yahoo!ファイナンス 時系列（2026-10-23 終值 32,340）", "株探 日足（同值）；markets/invest_map/data/prices.csv 兩來源核對")
inp("sa_fpe", "遠期 P/E（stockanalysis，2026-10-21 價格 ¥34,440；財報前舊值，只作對照）", "x", None, 37.7, None, "Interested-party", "stockanalysis.com", "公司 10 月 28 日上修前；v0.8 起不進計算。自算：股價 ÷ 指引 EPS，見 Val")
# v0.2.3：目標價情境權重（放在 In 頁最後，不位移既有列）
sec("I. 目標價情境權重（Val 頁「0. 目標價與上檔空間」用；Andy 可改）")
for s_, w_ in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s_}", f"目標價情境權重 {s_}", "%", None, w_, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%（Val 頁第 0 節列示）")

# v0.7：標準版 DCF（無槓桿自由現金流＋WACC；tools/fcff_dcf.py）的 In 參數。評價日 2026-12-31（FY2026 只計 2027-01～03）；股價 2026-10-23；資產負債為 2026-06-30（stockanalysis 最近一季）
JGB10 = ("日本財務省 國債金利情報（jgbcme.csv）10 年：2026-11-02 2.817%（https://www.mof.go.jp/english/policy/jgbs/reference/interest_rate/jgbcme.csv；2026-11-05 讀取）",
         "FRED IRLTLT01JPM156N（OECD 月均）：2026-09 3.050%（https://fred.stlouisfed.org/series/IRLTLT01JPM156N）；股價日 2026-10-23 的當日值未取得，用評價日附近最近可得值", "無風險利率（日圓：日本 10 年期國債殖利率，2026-11-02）")
DAM_GL = ("自算產業 β：JP 半導體設備 同業 8 家中位數（8035、6857、6146、6920、7735、6525、7729、6315；Yahoo Finance 月報酬 2021-11～2026-10，對 日經 225 ^N225 迴歸，Hamada 去槓桿、現金修正）無槓桿 β 1.91；以公司 D/E（市值）與稅率依 Hamada 重新加槓桿：β＝βU ×（1＋(1−t) × D/E）",
          "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）：採用無槓桿 β 1.610。低／高（Analogy；第二輪修正起）：β_u ∓ beta_du（0.3），各自依公司 D/E 與稅率重新加槓桿（工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）；取代 Damodaran 全球產業表")
CRP_JP = (0.0091, "Verified", "Damodaran 國家風險溢酬（2026-01-05）：日本 A1、CRP 0.91%（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html）", "2026-07 更新版（ctrypremJuly26.xlsx）建置環境讀不到；Andy 2026-11-05 20:45：非美國加 CRP、不設股權成本下限")
SAJ = "stockanalysis.com TYO:6857 財報（百萬日圓；網站 FY 標籤比本模型晚一年：網站 FY2026＝本模型 FY2025，2026-03 期；2026-11-05 讀取）"
SAQJ = "stockanalysis.com TYO:6857 季度資產負債表（2026-06-30；百萬日圓；2026-11-05 讀取）https://stockanalysis.com/quote/tyo/6857/financials/balance-sheet/?p=quarterly"
FR2Q = "Advantest FY2026 第 2 四半期決算短信（IFRS，2026-10-28；要約連結財政狀態計算書 2026-09-30，百萬日圓；2026-11-05 讀取）https://www.advantest.com/en/news/2026/mpd9kn0000000gii-att/E_FR_FY2026_2Q.pdf"   # 第二輪修正：資產負債表更新到 2026-09-30
RELEV = "*(1+(1-tax_w)*(debt_v+lease_v)/(px*sh_v))"
for _row in FD.in_rows(dict(
        date="2026-12-31（FY2026 只計 2027-01～03）", amt="¥B", shu="十億股", ccy="¥",
        rf=(0.02817,) + JGB10,
        rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取）",
               "FRED DGS10（https://fred.stlouisfed.org/series/DGS10）；工作單第二輪修正（Andy 2026-11-05 23:16）：Sens「美元口徑折現」案例 rf＝美國 10 年期 5.00%（CRP 照基準）、g＝MIN(3%, 5.00%)"),
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=FR2Q + "（最新已公布一季）",
                  div=("=49*sh_v", "Verified", FR2Q + "：中間配當每股 49 日圓（基準日 2026-09-30），配當支付開始予定日 2026-12-01（落在 2026-09-30～2026-12-31）；× 評價用股數 sh_v（十億股，結果為 ¥B）",
                       "上半期買回自己株式 105,872 百萬日圓已在 2026-09-30 資產負債表內；之後無已宣告的 stub 期買回金額，不扣（股數沿用 shares，與 FCFF 一致）")),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived") + DAM_GL,
        crp=CRP_JP,
        kd=("=rf+0.005", "Assumed", "rf ＋ 0.5 個百分點信用利差", "負債占資本不到 1%，對 WACC 影響可忽略"),
        tax_w=("=(0.2033+0.2830+0.2735)/3", "Derived", SAJ + "：近三年有效稅率（稅前淨利由稅前利益率推得，近似）2024-03 期 20.3%、2025-03 期 28.3%、2026-03 期 27.4%", "NOPAT 各年也用本稅率（PL 淨利＝營業利益 × nioi，含業外與稅）"),
        debt=(100.0, "Verified", FR2Q + "：社債（非流動）帳面 89,486、無借款列；可轉換公司債依 DCF 規格 §3a 以面額計：p.6「¥100.0 billion from issuance of convertible bonds」、p.13 發行收入 100,000（v0.7.9；2026-12-19 Gemini A02-advantest-01）", "v0.7.8 前用帳面 89.486（負債成分，面額扣權益成分與發行成本後）；2026-06-30 帳面 88,930（" + SAQJ + "，第一版來源）"),
        lease=("=(4.82+12.94)", "Verified", FR2Q + "：租賃負債 流動 4,820＋非流動 12,940", "—"),
        cash=(401.785, "Verified", FR2Q + "：現金及約當現金 401,785", "無短期投資列"),
        inv=(432.586, "Verified", FR2Q + "：投資有價證券 432,586（2026-03-31 為 67,927；戰略投資等權益證券，公允價值）", "帳面價值計入；Sens 測不計；其他金融資產 4,150 未計入"),
        mi=(0, "Verified", FR2Q + "：無非控制權益（權益合計＝歸屬母公司權益 1,145,135）", "—"),
        dps=("=42.859/(shares/1000)", "Derived", "v0.7.8 同版修正（規格 3a：最近一次已發放年度現金股利總額 ÷ 評價用股數）：公司 FY2025 決算短信（IFRS，英文版，2026-04；Advantest_FY2025_Tanshin_EN.pdf）p.1「2. Dividends」FY2025：Second quarter end 29.00＋Year end 30.00＝Annual total 59.00 日圓，Total dividend paid (annual) 42,859 百萬日圓 ÷ 股數 shares（約每股 59 日圓）；" + FR2Q.split("；")[0] + "）p.1 同列 FY2025 29.00／30.00／59.00", "原 35,754＝現金流量表 2026-03 期實付股利（含 FY2024 期末 20＋FY2025 中間 29，跨兩年度，規格 3a 不用）；FY2026 中間 49 已宣告但年度未完；評價日到目標時點之間假設同此水準（Assumed）"),
        sh=("=shares/1000", "Derived", "＝In 頁 shares（指引淨利 ÷ 指引 EPS，約 721.9 百萬股）÷ 1000（十億股）", "回購由 FCFF 支應，不另推未來股數"),
        fc_da=(None, "=(26.104/486.507+26.027/779.707+24.33/a25_rev)/3", None, "Derived", SAJ + "：近三年折舊攤銷 ÷ 營收：2024-03 期 26,104／486,507、2025-03 期 26,027／779,707、2026-03 期 24,330／FY2025 營收（Q 頁 a25_rev）", "公司決算短信（第二來源：未逐年核對）"),
        fc_da_ss=("=24.33/a25_rev", "Assumed", "長期穩態＝FY2025（2026-03 期）實績 2.2%（營收規模擴大後折舊占比下降）", "—"),
        fc_cx=(None, "=((19.592+0.951)/486.507+(17.414+2.017)/779.707+(33.012+3.018)/a25_rev)/3", None, "Derived", SAJ + "：近三年資本支出（有形＋無形）÷ 營收：4.2%、2.5%、3.2%", "Sens 用 fc_cx_d ±1pt"),
        fc_cx_ss=("=(33.012+3.018)/a25_rev", "Assumed", "長期穩態＝FY2025 實績 3.2%", "一致性檢查：FY2032 資本支出 ≥ 折舊 ×（1＋g）（DCF 頁）"),
        fc_wc=(0.15, "=((113.031+209.707+14.471-70.875-28.855-28.798)/779.707+(228.731+231.718+35.992-94.322-37.77-40.143)/a25_rev)/2", 0.40, "Derived",
               "近兩年營運資金 ÷ 營收平均：營運資金＝應收＋存貨＋預付與其他 − 應付 − 應計費用 − 預收款；2025-03 期 26.8%、2026-03 期 28.7%（" + SAJ + "；2024-03 期應計費用與預收款未列，不納入）", "Sens 低／高 15%／40%（Assumed）"),
        )):
    rows.append(_row)
# 第二輪修正（2026-11-05）：β 以 β_u 重新加槓桿寫成公式；β 敏感度＝β_u ± 0.3（tools/fcff_dcf.py v2 write_sens 讀 beta_u、beta_de、beta_du）
inp("beta_u", "產業無槓桿 β（採用）：自算 JP 半導體設備 同業中位數 Blume 調整", "x", None, 1.610, None, "Derived", "自算產業 β：JP 半導體設備 同業中位數（Yahoo Finance 月報酬 2021-11～2026-10，對本地大盤迴歸，Hamada 去槓桿、現金修正）；見 In 頁 beta 列來源", "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務本金 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 稀釋股數 sh_v)", "與 WACC 權重同一口徑")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代上一版的「中位數 × 0.8 再 Blume／中位數未調整」")

# v0.8（2026-12-25）：份額合計核對與 SoC 營收敏感度（放在清單最後，不位移既有列）
sec("N. v0.8 新增：份額合計核對與 SoC 營收敏感度")
inp('ter_sh', 'Teradyne SoC 測試機市占（三情境相同；只作份額合計核對）', '%', None, 0.267026, None, 'Derived', 'Teradyne 模型：FY2026 錨點 SoC 營收 ÷ 同一份 CY2026 SoC 市場（v0.4.7 與 v0.5 相同；v0.5 起保守情境不再接收 Advantest 讓出的份額）', '不進計算；直接讀 Teradyne 成品會互相引用，所以寫成值，Teradyne 改版時要一起改')
inp('soc27_x', '敏感度：FY2027 SoC 營收乘數（三情境）', 'x', 0.941, 1.0, 1.176, 'Assumed', '基準 1＝模型推導（情境 B 約 1,620 十億日圓，比公司下半年指引年化 1,524 高約 6%）；低＝1,524（下半年速度持平）；高＝1,905（比下半年速度高 25%）', '公司預計 1 月第三季法說給 CY2027 市場規模，屆時改用公司數字')
inp('soc28_x', '敏感度：FY2028～FY2029 SoC 營收乘數（三情境）', 'x', 0.9, 1.0, 1.25, 'Assumed', '基準 1＝模型推導；與上一列一起動＝整段調整', '')

sec("O. 目標時點（由股價日自動算）")
inp("px_d", "股價日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "錨點日；每週換價由 tools/weekly_px/hook.py 換成最新收盤日", "—")
inp("tgt_d", "目標時點（股價日＋12 個月）", "日期", None, "=EDATE(px_d,12)", None, "Derived", "同業倍數用「現在起算未來 12 個月」的共識；本公司用「目標時點起算未來 12 個月」的每股盈餘", "前版寫死月份，現改由股價日自動算")
inp("ntm_a", "目標時點起算 12 個月，落在 FY2027 的比例", "%", None, "=MAX(0,MIN(1,(DATE(2028,3,31)-tgt_d)/365))", None, "Derived", "（FY2027 會計年度底 − 目標時點）÷ 365", "—")
inp("ntm_c", "目標時點起算 12 個月，落在 FY2029 的比例", "%", None, "=MAX(0,MIN(1,(tgt_d-DATE(2028,3,31))/365))", None, "Derived", "目標時點過了 FY2027 會計年度底才大於 0", "—")
inp("ntm_b", "目標時點起算 12 個月，落在 FY2028 的比例", "%", None, "=1-ntm_a-ntm_c", None, "Derived", "其餘部分", "—")
sec("P. 中國營收與出口管制法案（只放進保守情境）")
inp("cn_sh", "中國占營收比重", "%", 0.15, 0.189, 0.25, "Interested-party", "公司 2026 年 10 月 28 日第二季簡報的地區別營收（出貨地）：中國 FY2026 第一季 69.4、第二季 90.1 十億日圓，合計 159.5 ÷ 845.2 ＝ 18.9%；數字經 https://2slides.com/gallery/advantest-q2-fy2026-earnings-presentation 轉述", "含外商在中國的工廠；公司原簡報沒有直接打開")
inp("cn_cutC", "情境 C（保守）：中國營收折損（FY2028 起）", "%", 0.2, 0.4, 0.6, "Assumed", "美國 S.6088 法案（國會 2026 年 12 月 21 日通過、總統說不簽名但讓它生效，預計 2027 年 1 月 1 日成為法律；150 天內管制上路，最多再延 90 天）點名的關鍵設備沒有測試機；但先進製程與已受限的中國廠會被禁止取得所有受管制品項，且日本要跟進，所以保守情境仍假設折損四成（假設）", "類比：2022 年 10 月管制，科林研發估 2023 年影響 20～25 億美元，約為中國營收的三到四成。設 0＝不計入")
inp("cn_cutAB", "情境 A、B（樂觀、基準）：中國營收折損（FY2028 起）", "%", 0.0, 0.0, 0.4, "Assumed", "條文沒有點名測試機，不計入；高＝三個情境都執行（只作對照）", "—")
inp("cons_e27", "市場共識 FY2027 每股盈餘（只作對照）", "¥", None, 1382.2, None, "Interested-party", "Yahoo Finance，2026 年 11 月 17 日（第二季財報後）；docs/workorders/20261117 快照", "FY2027＝到 2028 年 3 月；目標時點起算的 12 個月有約四分之三落在 FY2028，FY2028 共識沒有找到")

# ADV_OVERRIDE（敏感度快照用，advantest/sens_advantest.py；「鍵=@lo／@hi／數值；…」＝該鍵的基準欄改取 In 頁低／高欄或指定數值；低／高欄是參照本鍵的公式者（例：市占 ± 5 個百分點）以基準式代入；正式建置不設）
OVR = dict(kv.split("=", 1) for kv in os.environ.get("ADV_OVERRIDE", "").split(";") if "=" in kv)
r = 4
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow
    if key in OVR:
        ov = OVR[key]
        _new = {"@lo": lo, "@hi": hi}[ov] if ov.startswith("@") else float(ov)
        assert _new is not None, (key, ov)
        if isinstance(_new, str) and _new.startswith("=") and key in _new:   # 例："=sh_soc-0.05"：把本鍵換成基準式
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
IN_LAST = r
for col, w in zip("ABCDEFGHI", [12, 58, 10, 9, 11, 9, 18, 70, 70]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"

def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- Q：實績（FY2025 四季、FY2026 第一季） ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績（十億日圓；EPS 為日圓）。會計年度 4–3 月：FY2025＝2025-04～2026-03。藍字＝輸入；黑字＝公式（Derived）。公司原文（決算短信、Q 別簡報）在建置環境無法開啟，數字取自搜尋引擎對公司文件的摘錄，並與第二來源交叉"
Q["A2"] = "v0.5（2026-10-31）：H 欄滾入 FY2026 第二季（2026-07～09，2026-10-28 公布：公司 Q2 簡報與 Investor Note），In 頁指引改為 2026-10-28 再上修版"
hdr(Q, 3, ["項目", "FY25 Q1（4–6月）", "FY25 Q2（7–9月）", "FY25 Q3（10–12月）", "FY25 Q4（1–3月）", "FY2025 全年", "FY26 Q1（4–6月）", "FY26 Q2（7–9月）", "標記", "來源1（公司）", "來源2／說明"])
QR = {}
def qrow(r, key, label, vals, tag, s1, s2, fmt="#,##0.0"):
    QR[key] = r
    Q.cell(r, 1, label)
    for j, v in zip("BCDEFG", vals):
        if v is None: continue
        c = Q[f"{j}{r}"]; c.value = v; c.number_format = fmt
        if not (isinstance(v, str) and v.startswith("=")): c.font = BLUE
    Q.cell(r, 9, tag); Q.cell(r, 10, s1); Q.cell(r, 11, s2)
N1 = "Advantest 各季 Investor Note（advantest.com/document/en/investors/ir-library/result/）"
qrow(4, "soc", "SoC 測試機", [191.3, 173.7, 165.2, 237.2, 767.4, 259.6], "Verified", N1 + "：Q1 191.3（Q2 −17.6 → 173.7；Q4 +72.1 → 237.2）；Q3 以 Q4 反推 165.1–165.2", "Investing.com 各季簡報報導（Q3 165.2、Q4 237.2、FY 767.4）；四季合計＝767.4（見檢查列）")
qrow(5, "mem", "記憶體測試機", [33.5, 43.9, 57.3, 36.8, 171.5, 48.0], "Verified", N1 + "：Q1 33.5、Q2 43.9、Q4 36.8（較 Q3 −20.6）", "Investing.com：Q3 57.3、FY 171.5、FY26 Q1 48.0；四季合計＝171.5")
qrow(6, "oth", "其他系統", [15.8, None, 22.6, None, 80.5, 26.0], "Q1 Derived／其餘 Verified", "Q1：測試系統事業 240.6 − SoC − 記憶體（公司 FY2025 Q1 短信：測試系統 240.6）；FY26 Q1：測試系統 333.6 − SoC − 記憶體", "Investing.com：Q3 22.6、FY 80.5；Q2、Q4 單季未找到（見下一列合計）")
qrow(7, "svc", "服務、支援與其他", [23.2, None, 28.7, None, 109.2, 33.9], "Derived／Verified", "FY2025：公司事業別表「Services and Others」109.2（+12.7%）；單季＝營收 − 測試系統", "MarketScreener（公司 FY2025 決算）：109.2 vs 96.9；Q2、Q4 單季未找到")
qrow(8, "othsvc", "其他系統＋服務與其他（Q2、Q4 單季未找到分項，列合計）", ["=B6+B7", "=C9-C4-C5", "=D6+D7", "=E9-E4-E5", "=F6+F7", "=G6+G7"], "Derived", "營收 − SoC − 記憶體", "—")
qrow(9, "rev", "營收", [263.8, 262.9, 273.8, 328.1, 1128.6, 367.5], "Verified", "公司決算：FY2025 1,128.6（+44.7%）；上半 526.7、前三季 800.5；FY26 Q1 367.5（+39.3%）", "Investing.com／kabutan；Q1 FY26 3,675 億日圓")
qrow(10, "chk1", "檢查：SoC＋記憶體＋其他＋服務 − 營收（應為 0）", [f"={c}4+{c}5+{c}8-{c}9" for c in "BCDEFG"], "—", "—", "—", "0.0")
qrow(11, "gmr", "毛利率", [0.651, None, 0.620, 0.674, 0.643, 0.695], "Verified／Interested-party", "公司簡報：FY26 Q1 69.5%（前年同期 65.1%）；Q4 67.4%；Q2 僅稱「高於 60%」", "Investing.com：Q3 62.0%、FY2025 64.3%（FY2024 57.1%）", "0.0%")
qrow(12, "gp", "毛利", ["=B9*B11", "=F12-B12-D12-E12", "=D9*D11", "=E9*E11", "=F9*F11", "=G9*G11"], "Derived", "營收 × 毛利率；Q2＝全年 − 其他三季（殘差，與公司「高於 60%」一致）", "Investing.com：Q3 毛利 169.7")
qrow(13, "oi", "營業利益", ["=232.4-C13", 108.4, 113.6, 153.1, 499.1, 190.0], "Q1 Derived／其餘 Verified", "公司：上半營業利益 232.4、前三季 346.0、FY 499.1（+118.8%）、Q4 營益率 46.7%；FY26 Q1 190.0（+53.3%）", "Investing.com／kabutan；Q2 108.4 為單一二手（Desk Research Design）")
qrow(14, "oim", "營業利益率", [f"={c}13/{c}9" for c in "BCDEFG"], "Derived", "—", "公司：FY2025 44.2%、Q4 46.7%、FY26 Q1 51.7%", "0.0%")
qrow(15, "opx", "營業費用（毛利 − 營業利益）", [f"={c}12-{c}13" for c in "BCDEFG"], "Derived", "—", "—")
qrow(16, "ni", "淨利（歸屬母公司）", ["=169.8-C16", 79.6, 78.7, 126.9, 375.4, 174.8], "Q1 Derived／其餘 Verified", "公司：上半 169.8、FY 375.4（+132.9%）；FY26 Q1 174.8（+93.8%，含戰略投資評價益）", "Investing.com；Q2 79.6 單一二手")
qrow(17, "eps", "EPS（基本，日圓）", [123.14, "=232.19-B17", "=F17-232.19-E17", 174.06, 515.15, 241.27], "Verified／Derived", "公司決算短信：Q1 123.14、上半 232.19、FY 515.15、Q4 174.06、FY26 Q1 241.27", "松井證券決算一覽（FY 515.15、Q4 174.06）；Q2、Q3 為差額（Derived）")
qrow(18, "ck2", "檢查：四季合計 − 全年（SoC、記憶體、營收、營業利益、淨利、EPS 依序在 B–G 欄）", [f"=SUM(B4:E4)-F4", f"=SUM(B5:E5)-F5", f"=SUM(B9:E9)-F9", f"=SUM(B13:E13)-F13", f"=SUM(B16:E16)-F16", f"=SUM(B17:E17)-F17"], "—", "—", "—", "0.00")
Q2V = {4: 353.3, 5: 53.4, 6: 29.9, 7: 41.1, 9: 477.7, 11: 0.711, 13: 266.8, 16: 193.3}
for _r, _v in Q2V.items():
    Q[f"H{_r}"] = _v; Q[f"H{_r}"].font = BLUE; Q[f"H{_r}"].number_format = "0.0%" if _r == 11 else "#,##0.0"
for _r, _f in ((8, "=H6+H7"), (10, "=H4+H5+H8-H9"), (12, "=H9*H11"), (14, "=H13/H9"), (15, "=H12-H13")):
    Q[f"H{_r}"] = _f; Q[f"H{_r}"].number_format = "0.0%" if _r == 14 else "#,##0.0"
Q["L4"] = "FY26 Q2（H 欄）：公司 Q2 FY26 簡報（JE_BIZ_261028_slide）與 Investor Note：SoC 353.3、記憶體 53.4、其他系統 29.9、服務與其他 41.1、營收 477.7、毛利率 71.1%、營業利益 266.8、淨利 193.3 [Interested-party／Verified]"
for nm, rr in (("soc", 4), ("mem", 5), ("oth", 6), ("svc", 7), ("rev", 9), ("gp", 12), ("oi", 13), ("ni", 16), ("eps", 17)):
    defname(f"a25_{nm}", f"Q!$F${rr}")
for nm, rr in (("soc", 4), ("mem", 5), ("oth", 6), ("svc", 7), ("rev", 9), ("oi", 13), ("ni", 16), ("eps", 17)):
    defname(f"q1_{nm}", f"Q!$G${rr}")
for nm, rr in (("soc", 4), ("mem", 5), ("oth", 6), ("svc", 7), ("rev", 9), ("oi", 13), ("ni", 16)):
    defname(f"q2_{nm}", f"Q!$H${rr}")
Q.cell(21, 1, "FY2026 公司指引（2026-10-28 再上修；7 月版供對照）").font = BOLD
hdr(Q, 22, ["項目", "7 月版", "10 月版（再上修）", "上修幅度", "FY2025 實績", "10 月版年增", "", "", "標記", "來源1（公司）", "來源2／說明"])
G = [("營收", 1714.0, "=g_rev", "=a25_rev"), ("SoC 測試機", 1243.5, "=g_soc", "=a25_soc"), ("記憶體測試機", 227.0, "=g_mem", "=a25_mem"),
     ("其他系統＋服務與其他（營收 − SoC − 記憶體，Derived）", "=B23-B24-B25", "=C23-C24-C25", "=a25_oth+a25_svc"), ("營業利益", 846.0, "=g_oi", "=a25_oi"),
     ("淨利", 660.0, "=g_ni", "=a25_ni"), ("EPS（基本，日圓）", None, "=g_eps", "=a25_eps")]
for i, (nm, a, b, c_) in enumerate(G, 23):
    Q.cell(i, 1, nm)
    if a is not None:
        Q.cell(i, 2, a).number_format = "#,##0.0"
        if not isinstance(a, str): Q.cell(i, 2).font = BLUE
        Q.cell(i, 4, f"=C{i}/B{i}-1").number_format = "0.0%"
    Q.cell(i, 3, b).number_format = "#,##0.0"; Q.cell(i, 5, c_).number_format = "#,##0.0"; Q.cell(i, 6, f"=C{i}/E{i}-1").number_format = "0.0%"
    Q.cell(i, 9, "Interested-party"); Q.cell(i, 10, "7 月版：Q1 FY26 決算短信（2026-07-29）；10 月版：Q2 FY26 決算短信與簡報（2026-10-28）"); Q.cell(i, 11, "kabutan、gyokaidigest、Investing.com；7 月 EPS 公司 911.64、kabutan 913.83")
Q.cell(30, 1, "營業利益率（指引）"); Q.cell(30, 2, "=B27/B23").number_format = "0.0%"; Q.cell(30, 3, "=C27/C23").number_format = "0.0%"; Q.cell(30, 5, "=a25_oi/a25_rev").number_format = "0.0%"
Q.cell(30, 11, "公司：10 月版 51.9%（7 月版 49.4%；FY2025 44.2%）")
Q.cell(32, 1, "FY2025 四項合計與營收差約 ¥44B 的查明").font = BOLD
Q.cell(33, 1, "SoC＋記憶體＋其他系統＋服務（65.0，二手說法）"); Q.cell(33, 2, "=a25_soc+a25_mem+a25_oth+65").number_format = "#,##0.0"
Q.cell(34, 1, "營收 − 上列"); Q.cell(34, 2, "=a25_rev-B33").number_format = "#,##0.0"
Q.cell(35, 1, "「服務、支援與其他」全年（公司事業別表）− 65.0"); Q.cell(35, 2, "=a25_svc-65").number_format = "#,##0.0"
Q.cell(36, 1, "SoC＋記憶體＋其他系統＋「服務、支援與其他」109.2 − 營收（應為 0）"); Q.cell(36, 2, "=a25_soc+a25_mem+a25_oth+a25_svc-a25_rev").number_format = "0.0"
Q.cell(37, 1, "結論：差額 44.2 ＝ 109.2 − 65.0。65.0 是「服務／支援」的子項（二手說法），公司事業別表的第四項是「服務、支援與其他」109.2（含耗材等其他收入）；四項改用 109.2 後與營收完全相符（差 0）。65.0 未在公司原文核到。")
Q.column_dimensions["A"].width = 58
for c in "BCDEFGH": Q.column_dimensions[c].width = 14
Q.column_dimensions["I"].width = 22; Q.column_dimensions["J"].width = 90; Q.column_dimensions["K"].width = 70
Q.freeze_panes = "B4"

# ---------------- Units：加速器顆數（三情境）、測試時間加權、AI 每顆支出的校準 ----------------
PLAT = [k for k, *_ in MEM.UNITS]; PNAME = {k: nm for k, nm, *_ in MEM.UNITS}
CYS = (2026, 2027, 2028, 2029, 2030)
cyc = lambda y: chr(ord("C") + y - 2026)          # Units／引擎的日曆年欄：C＝2026 … G＝2030
def u(k, y, s):
    if y <= 2027: return f"u_{k}_{y % 100}"
    if y == 2028: return f"u_{k}_28*um28_{s}"
    return f"u_{k}_28*(1+g29_{k})*um29_{s}"

UN = wb.create_sheet("Units")
UN["A1"] = "Units — 加速器顆數（百萬顆；日曆年；與 HBM、台積電模型同一份）× 每顆測試時間係數 → 加權顆數；2026 年用公司 CY2026 市場規模校準每加權顆的測試支出"
hdr(UN, 3, ["項目", "單位"] + [f"CY{y}" for y in CYS] + ["說明"])
UR = {}; ur = 4
for s in SC:
    UN.cell(ur, 1, f"情境 {s}：加速器顆數").font = BOLD; ur += 1
    first = ur
    for k in PLAT:
        UN.cell(ur, 1, f"  {PNAME[k]}"); UN.cell(ur, 2, "百萬顆")
        for y in CYS[:4]: UN[f"{cyc(y)}{ur}"] = "=" + u(k, y, s); UN[f"{cyc(y)}{ur}"].number_format = "0.00"
        UN[f"G{ur}"] = f"=F{ur}*(1+cy30g)"; UN[f"G{ur}"].number_format = "0.00"
        UR[(s, k)] = ur; ur += 1
    UN.cell(ur, 1, "  合計").font = BOLD; UN.cell(ur, 2, "百萬顆")
    for y in CYS: UN[f"{cyc(y)}{ur}"] = f"=SUM({cyc(y)}{first}:{cyc(y)}{ur-1})"; UN[f"{cyc(y)}{ur}"].number_format = "0.00"
    UN.cell(ur, 8, "2026＝15.2、2027＝23.7、2028＝26.5（A）；與 markets/memory 的 UNITS 相同" if s == "A" else "2028–29 乘以情境係數 um28／um29（台積電模型）")
    UR[(s, "tot")] = ur; ur += 2
UN.cell(ur, 1, "測試時間加權顆數（Σ 顆數 × tt）").font = BOLD; ur += 1
for s in SC:
    UN.cell(ur, 1, f"  情境 {s}"); UN.cell(ur, 2, "百萬顆（Blackwell 等值）")
    for y in CYS:
        UN[f"{cyc(y)}{ur}"] = "=" + "+".join(f"{cyc(y)}{UR[(s, k)]}*tt_{k}" for k in PLAT); UN[f"{cyc(y)}{ur}"].number_format = "0.00"
    UR[(s, "wu")] = ur; ur += 1
ur += 1
UN.cell(ur, 1, "校準（只用公司 CY2026 市場規模，不用共識）").font = BOLD; ur += 1
cal = [("CY2026 SoC 測試機市場（公司）", "US$B", "=mk_soc26", "0.00", "Interested-party"),
       ("− 非 AI SoC（Analogy：AI 前的 SoC 測試機市場）", "US$B", "=nonai26", "0.00", "Analogy，3.7–4.9；見 In 頁"),
       ("＝ AI SoC 測試機市場 CY2026", "US$B", "=C{a}-C{b}", "0.00", "Derived"),
       ("÷ CY2026 加權顆數（情境 A＝B＝C，2026 年無情境係數）", "百萬顆", f"=C{UR[('A','wu')]}", "0.00", ""),
       ("＝ 每加權顆測試支出", "US$／顆", "=C{c}/C{d}*1000", "0", "Derived：每顆 Blackwell 等值的測試機支出"),
       ("÷ 測試機單價（Assumed）＝ 每百萬顆所需機台數 k", "台／百萬顆", "=C{e}/asp_m", "0", "Derived（單價為 Assumed 1.0–2.5 US$M；k 與單價只有乘積可識別）")]
cr0 = ur
refs = {}
for i, (lab, unit, f, fmt, note) in enumerate(cal):
    refs["abcdef"[i]] = cr0 + i
for i, (lab, unit, f, fmt, note) in enumerate(cal):
    UN.cell(cr0 + i, 1, lab); UN.cell(cr0 + i, 2, unit)
    UN[f"C{cr0+i}"] = f.format(**refs) if "{" in f else f; UN[f"C{cr0+i}"].number_format = fmt; UN.cell(cr0 + i, 8, note)
defname("cw_unit", f"Units!$C${refs['e']}"); defname("k_mach", f"Units!$C${refs['f']}")
ur = cr0 + len(cal) + 1
UN.cell(ur, 1, "FY2025 市場（3/4×CY2025＋1/4×CY2026；用於 FY2025 隱含市占與記憶體市占）").font = BOLD; ur += 1
UN.cell(ur, 1, "SoC 測試機"); UN.cell(ur, 2, "US$B"); UN[f"B{ur}"] = "=0.75*mk_soc25+0.25*mk_soc26"; UN[f"B{ur}"].number_format = "0.00"; defname("fmk_soc25", f"Units!$B${ur}"); ur += 1
UN.cell(ur, 1, "記憶體測試機"); UN.cell(ur, 2, "US$B"); UN[f"B{ur}"] = "=0.75*mk_mem25+0.25*mk_mem26"; UN[f"B{ur}"].number_format = "0.00"; defname("fmk_mem25", f"Units!$B${ur}"); ur += 2
UN.cell(ur, 1, "測試時間係數（Assumed；Blackwell＝1.0）").font = BOLD; ur += 1
hdr(UN, ur, ["平台", "", "低", "基準", "高"]); ur += 1
for k in PLAT:
    UN.cell(ur, 1, PNAME[k]); UN[f"C{ur}"] = f"=tt_{k}_lo"; UN[f"D{ur}"] = f"=tt_{k}"; UN[f"E{ur}"] = f"=tt_{k}_hi"; ur += 1
UN.column_dimensions["A"].width = 56; UN.column_dimensions["B"].width = 22; UN.column_dimensions["H"].width = 70
UN.cell(ur + 1, 1, "核對（PL 引擎的加權顆數 − 本頁，應為 0）在 PL 頁底部。")
UNITS_CHECK_ROW = ur + 2

# ---------------- 引擎：一個情境的完整推導（PL 與 Sens 共用，確保一致） ----------------
FYC = {y: chr(ord("C") + y - 2025) for y in range(2025, 2030)}   # FY2025＝C … FY2029＝G
DEFP = dict(fx="fx", eff="0", sh="sh_soc", shC28="shC_28", shC29="shC_29", shm="sh_mem", tt="", mk26="mk_soc26", nonai="nonai26",
            w="w_hbm", F="opex_fix", v="opex_var", nioi="nioi", mkm26="mk_mem26", scn="A", wm=None)
def engine(ws, r0, title, P0=None, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and P["wm"] is None and s != "A":   # 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 於 CY2027 起加權顆數 × wta（＝另一側讀數比值）；情境 A 不縮放
        P["wm"] = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "CY2026／FY2025", "CY2027／FY2026", "CY2028／FY2027", "CY2029／FY2028", "CY2030／FY2029", "說明"]); r += 1
    ws.cell(r, 1, "A. 日曆年（C＝CY2026 … G＝CY2030）").font = BOLD; r += 1
    def row(key, label, unit, fs, fmt="0.00", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for col, f in fs.items():
            ws[f"{col}{r}"] = f; ws[f"{col}{r}"].number_format = fmt
        ws.cell(r, 8, note); R[key] = r; r += 1
    wm = P["wm"]; wmf = lambda y: f"*{wm[y]}" if wm and 2027 <= y <= 2029 else ""   # v0.13：wm＝Wattonomics 錨定年別乘數（CY；預設 None＝公式不變）
    _wu = lambda y: "+".join(f"{u(k, y, s)}*tt_{k}{P['tt']}" for k in PLAT)
    row("wu", "測試時間加權顆數", "百萬顆", {**{cyc(y): (f"=({_wu(y)}){wmf(y)}" if wm else "=" + _wu(y)) for y in CYS[:4]}, "G": f"=F{r}*(1+cy30g)"}, note="Σ 顆數 × tt；CY2030＝CY2029×(1+cy30g)")
    row("cw", "每加權顆測試支出（以 CY2026 校準）", "US$B／百萬顆", {"C": f"=({P['mk26']}-{P['nonai']})/C{R['wu']}"}, fmt="0.0000", note="（公司 CY2026 SoC 市場 − 非 AI）÷ 加權顆數")
    row("ai", "AI SoC 測試機市場", "US$B", {cyc(y): f"=$C${R['cw']}*{cyc(y)}{R['wu']}*(1-{P['eff']})^{y-2026}" for y in CYS})
    row("nai", "非 AI SoC 測試機市場", "US$B", {cyc(y): f"={P['nonai']}*(1+g_nonai)^{y-2026}" for y in CYS})
    row("soc", "SoC 測試機市場 CY", "US$B", {cyc(y): f"={cyc(y)}{R['ai']}+{cyc(y)}{R['nai']}" for y in CYS}, note="CY2026 ＝ 公司規模（校準）")
    dr = lambda y: f"dr{s}_{y % 100}"
    row("mem", "記憶體測試機市場 CY", "US$B", {**{cyc(y): f"={P['mkm26']}*({P['w']}*hs{s}_{y%100}/hs{s}_26+(1-{P['w']})*{dr(y)}/{dr(2026)})" for y in CYS[:4]}, "G": f"=F{r}*(1+cy30g)"}, note="CY2026 錨定公司規模；之後＝w×HBM 出貨位元指數＋(1−w)×DRAM 設備支出指數")
    s27 = f"({cyc(2027)}{R['soc']}-{cyc(2027)}{R['ai']}*(1-1/{wm[2027]}))" if wm else f"{cyc(2027)}{R['soc']}"   # v0.13：FY2026 錨點用未乘係數的 CY2027
    c28 = f"(ai28_A{'*' + wm[2028] if wm else ''}+nai28_A)"   # v0.8：FY2027 最後一季（2028-01～03）的共同前提＝情境 A 的 CY2028 市場
    ws.cell(r, 1, "B. 會計年度（C＝FY2025 … G＝FY2029；FY(t)＝3/4×CY(t)＋1/4×CY(t+1)）").font = BOLD; r += 1
    fy = lambda y: FYC[y]
    _cn = lambda y: "" if y < 2028 else f"*(1-cn_sh*cn_cut{'C' if s == 'C' else 'AB'})"   # 出口管制法案：中國營收折損（FY2028 起；其他系統與服務是逐年累乘，只在 FY2028 扣一次）
    row("fsoc", "SoC 測試機市場 FY", "US$B", {"C": f"=fmk_soc25", **{fy(y): f"=0.75*{cyc(y)}{R['soc']}+0.25*" + (s27 if y == 2026 else c28 if (y == 2027 and s != "A") else f"{cyc(y+1)}{R['soc']}") for y in range(2026, 2030)}}, note="" if s == "A" else "v0.8：FY2027 的 1/4×CY2028（2028 年 1–3 月）讀情境 A（具名 ai28_A、nai28_A）：這一季的採購在 2027 年就決定，三情境看同一前提（與 Disco 同一做法）；情境係數從 FY2028 起生效")
    row("fmem", "記憶體測試機市場 FY", "US$B", {"C": f"=fmk_mem25", **{fy(y): f"=0.75*{cyc(y)}{R['mem']}+0.25*{cyc(y+1)}{R['mem']}" for y in range(2026, 2030)}})
    shf = {2026: P["sh"], 2027: P["sh"], 2028: P["shC28"] if s == "C" else P["sh"], 2029: P["shC29"] if s == "C" else P["sh"]}
    row("sh", "Advantest SoC 市占", "%", {"C": f"=a25_soc/(C{R['fsoc']}*{P['fx']})", **{fy(y): f"={shf[y]}" for y in range(2026, 2030)}}, fmt="0.0%", note="FY2025＝實績隱含（對照公司自估 CY2025 66%）；FY2026 起＝sh_soc（CY2026 推得）")
    row("rsoc", "SoC 測試機營收", "¥B", {"C": "=a25_soc", fy(2026): f"={cyc(2026)}{R['soc']}*{fy(2026)}{R['sh']}*{P['fx']}-Q!E4+0.25*{s27}*{fy(2027)}{R['sh']}*{P['fx']}", **{fy(y): f"={fy(y)}{R['fsoc']}*{fy(y)}{R['sh']}*{P['fx']}*{'soc27_x' if y == 2027 else 'soc28_x'}{_cn(y)}" for y in range(2027, 2030)}}, fmt="#,##0.0", note="市場 × 市占 × 匯率；FY2026＝CY2026 SoC 營收 − 2026-01～03 實績（Q!E4）＋1/4×CY2027（CY2026 逐季上升，不用 3/4 平均）")
    row("rmem", "記憶體測試機營收", "¥B", {"C": "=a25_mem", **{fy(y): f"={fy(y)}{R['fmem']}*{P['shm']}*{P['fx']}{_cn(y)}" for y in range(2026, 2030)}}, fmt="#,##0.0")
    g_o = {2026: "g_oth_26", **{y: f"g_oth_{s}" for y in (2027, 2028, 2029)}}; g_s = {2026: "g_svc_26", **{y: f"g_svc_{s}" for y in (2027, 2028, 2029)}}
    row("roth", "其他系統營收", "¥B", {"C": "=a25_oth", **{fy(y): f"={fy(y-1)}{r}*(1+{g_o[y]}){_cn(y) if y == 2028 else ''}" for y in range(2026, 2030)}}, fmt="#,##0.0")
    row("rsvc", "服務、支援與其他營收", "¥B", {"C": "=a25_svc", **{fy(y): f"={fy(y-1)}{r}*(1+{g_s[y]}){_cn(y) if y == 2028 else ''}" for y in range(2026, 2030)}}, fmt="#,##0.0")
    row("rts", "測試系統事業營收（SoC＋記憶體＋其他系統）", "¥B", {fy(y): f"={fy(y)}{R['rsoc']}+{fy(y)}{R['rmem']}+{fy(y)}{R['roth']}" for y in range(2025, 2030)}, fmt="#,##0.0", note="官方分部 テストシステム（FY2025 起兩分部）")
    row("rev", "營收", "¥B", {fy(y): f"={fy(y)}{R['rts']}+{fy(y)}{R['rsvc']}" for y in range(2025, 2030)}, fmt="#,##0.0")
    row("chk", "檢查：分部合計 − 合併營收（FY2025 實績）", "¥B", {"C": f"=C{R['rts']}+C{R['rsvc']}-a25_rev"}, fmt="0.0")
    row("ssh", "SoC 占營收", "%", {fy(y): f"={fy(y)}{R['rsoc']}/{fy(y)}{R['rev']}" for y in range(2025, 2030)}, fmt="0.0%")
    adj = {2026: "0", 2027: "0", 2028: "gm_adj_C28" if s == "C" else "0", 2029: "gm_adj_C29" if s == "C" else "0"}
    row("gm", "毛利率", "%", {"C": "=a25_gp/a25_rev", **{fy(y): f"=gm_a+gm_b*{fy(y)}{R['ssh']}+{adj[y]}" for y in range(2026, 2030)}}, fmt="0.0%", note="截距＋斜率×SoC 占比（兩點推導）")
    row("gp", "毛利", "¥B", {fy(y): f"={fy(y)}{R['rev']}*{fy(y)}{R['gm']}" for y in range(2025, 2030)}, fmt="#,##0.0")
    row("opx", "營業費用", "¥B", {"C": "=opex25", **{fy(y): f"={P['F']}+{P['v']}*{fy(y)}{R['rev']}" for y in range(2026, 2030)}}, fmt="#,##0.0", note="固定＋變動×營收")
    row("oi", "營業利益", "¥B", {fy(y): f"={fy(y)}{R['gp']}-{fy(y)}{R['opx']}" for y in range(2025, 2030)}, fmt="#,##0.0")
    row("oim", "營業利益率", "%", {fy(y): f"={fy(y)}{R['oi']}/{fy(y)}{R['rev']}" for y in range(2025, 2030)}, fmt="0.0%")
    row("ni", "淨利", "¥B", {"C": "=a25_ni", **{fy(y): f"={fy(y)}{R['oi']}*{P['nioi']}" for y in range(2026, 2030)}}, fmt="#,##0.0")
    row("eps", "EPS", "¥", {"C": "=a25_eps", **{fy(y): f"={fy(y)}{R['ni']}*1000/shares" for y in range(2026, 2030)}}, fmt="#,##0.0")
    row("usd", "營收（美元）", "US$B", {fy(y): f"={fy(y)}{R['rev']}/{P['fx']}" for y in range(2025, 2030)}, fmt="0.0", note="FY2025 以基準匯率換算（顯示用）")
    R["end"] = r
    return R

# ---------------- PL：三情境 ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — Advantest 損益（¥B；FY2025 為實績，FY2026–FY2029 為模型）。三情境各一個完整推導區塊（見下方），本頁頂端為摘要"
PB = {}; r0 = 40
for s in SC:
    PB[s] = engine(PL, r0, {"A": "情境 A：基準（顆數續增）", "B": UMT("情境 B：2028 顆數 ×{28}、2029 ×{29}"), "C": UMT("情境 C：2028 顆數 ×{28C}、2029 ×{29C}；價格壓力（市占不變，與 Teradyne 模型合計一致）")}[s], scn=s)
    if s == "A": defname("ai28_A", f"PL!$E${PB['A']['ai']}"); defname("nai28_A", f"PL!$E${PB['A']['nai']}")   # v0.8：FY2027 共同前提
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026", "FY2027", "FY2028", "FY2029", "說明"])
sr = 4; SUMR = {}
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in (("rev", "營收", "¥B", "#,##0"), ("usd", "營收", "US$B", "0.0"), ("rsoc", "  SoC 測試機", "¥B", "#,##0"), ("rmem", "  記憶體測試機", "¥B", "#,##0"),
                                ("gm", "毛利率", "%", "0.0%"), ("oi", "營業利益", "¥B", "#,##0"), ("oim", "營業利益率", "%", "0.0%"), ("ni", "淨利", "¥B", "#,##0"), ("eps", "EPS", "¥", "#,##0.0")):
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in range(2025, 2030):
            PL[f"{FYC[y]}{sr}"] = f"={FYC[y]}{PB[s][key]}"; PL[f"{FYC[y]}{sr}"].number_format = fmt
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
PL.cell(sr, 1, "核對：PL 引擎加權顆數 − Units（應為 0）").font = BOLD; sr += 1
for s in SC:
    PL.cell(sr, 1, f"  情境 {s}")
    PL[f"C{sr}"] = "=" + "+".join(f"ABS({cyc(y)}{PB[s]['wu']}-Units!{cyc(y)}{UR[(s,'wu')]})" for y in CYS); PL[f"C{sr}"].number_format = "0.0000"; sr += 1
PL.column_dimensions["A"].width = 50; PL.column_dimensions["B"].width = 18; PL.column_dimensions["H"].width = 60
for c in "CDEFG": PL.column_dimensions[c].width = 13

# ---------------- Val：P/E 估值 ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值。跨公司規則：合理倍數＝10 年（2016–2025 年底）P/E 的分位，依循環位置：見頂年 25 分位、中段中位數、谷底 75 分位。循環位置依設備股共用規則（見第 4 節；v0.2 以前三情境皆把 FY2027 歸為見頂年）"
V["A2"] = "P/E 定義（自算）：日曆年底收盤價 ÷ 「當期會計年度」公司公布的基本 EPS（年底所在會計年度，例如 2025-12 對 FY2025＝2026-03 期）；另列「前期」（上一個已結束會計年度）。所有價格與 EPS 為 2023-10 的 4 比 1 分割調整後"
V.cell(4, 1, "1. 公司公布 EPS（會計年度，日圓，分割調整後）— 兩個來源").font = BOLD
hdr(V, 5, ["會計年度（3 月結束）", "來源1：irbank（分割調整後；2025-03 改用公司決算書）", "來源2：公司原始 EPS（分割前）", "來源2 ÷ 4", "兩者差距", "標記", "說明"])
EPSD = [("2016-03", 9.59, 38.35, "公司 74th 年報：基本 38.35"), ("2017-03", 20.27, 81.07, "公司 FY2017 決算附註：基本 81.07（摘要表另列 148.11，口徑不同，未採）"),
        ("2018-03", 25.49, 101.94, "公司 FY2018 決算附註：101.94（摘要表 256.28，未採）"), ("2019-03", 75.59, 302.35, "公司 FY2019 決算附註：302.35"),
        ("2020-03", 67.53, 270.12, "公司 FY2020 決算：270.12"), ("2021-03", 88.47, 353.87, "公司 FY2020 決算 353.87；株探 353.9"),
        ("2022-03", 112.39, 449.6, "株探 449.6（公司值未直接取得）"), ("2023-03", 174.35, 697.4, "株探 697.4（公司值未直接取得）"),
        ("2024-03", 84.45, 337.8, "公司 FY2024 決算：84.45（分割後）；右欄為 84.45×4 的還原（Derived，非獨立來源）"),
        ("2025-03", 218.67, 874.68, "公司 FY2024 決算短信（E_FR_FY2024_FN.pdf）p. 1 連結（IFRS）：基本 218.67、希薄化後 218.01（FY2025 決算短信同值；irbank／松井證券同值）；右欄為 ×4 還原。v0.7.8 起更正（Gemini G-A01 第 08 批 A01-advantest-02）：原 226.24 是 p. 2 參考欄的個別（非連結、日本基準）EPS"),
        ("2026-03", 515.15, 2060.6, "公司 FY2025 決算 515.15（Q 頁）；右欄為 ×4 還原")]
EP = {}
for i, (fy_, a, raw, note) in enumerate(EPSD, 6):
    V.cell(i, 1, fy_)
    V.cell(i, 2, a).font = BLUE; V.cell(i, 3, raw).font = BLUE
    V.cell(i, 4, f"=C{i}/4"); V.cell(i, 5, f"=B{i}/D{i}-1")
    for c in "BD": V[f"{c}{i}"].number_format = "0.00"
    V[f"E{i}"].number_format = "0.0%"
    V.cell(i, 6, "Verified" if i < 11 else "Verified（單一來源＋還原）"); V.cell(i, 7, note); EP[fy_] = i
V.cell(17, 1, "全部年度統一用基本 EPS（Basic）。公司決算書均區分基本與稀釋；2016–2020 年 3 月期取自公司決算附註的基本 EPS，2021-03 與 2024-03 以後取自公司決算的基本 EPS，2022-03、2023-03 為株探值（未直接取得公司值）").font = BOLD
V.cell(18, 1, "2. 10 年 P/E（年底）").font = BOLD
hdr(V, 19, ["年底", "收盤價 ¥（分割調整）", "當期 FY EPS", "前期 FY EPS", "P/E 當期（自算）", "P/E 前期（自算）", "companiesmarketcap P/E", "自算當期 − cmc", "自算前期 − cmc", "標記", "來源／說明"])
PX = {2016: None, 2017: 522.8, 2018: 561.0, 2019: 1540.0, 2020: 1932.5, 2021: 2725.0, 2022: 2120.0, 2023: 4797.0, 2024: 9198.0, 2025: 19635.0}
CMC = {2016: 23.9, 2017: 22.8, 2018: 19.6, 2019: 8.10, 2020: 15.1, 2021: 26.2, 2022: 21.1, 2023: 16.8, 2024: 76.3, 2025: None}
for i, y in enumerate(range(2016, 2026), 20):
    V.cell(i, 1, f"{y}-12")
    if PX[y] is not None: V.cell(i, 2, PX[y]).font = BLUE
    V.cell(i, 3, f"=B{EP[f'{y+1}-03']}"); V.cell(i, 4, f"=B{EP[f'{y}-03']}")
    V.cell(i, 5, f'=IF(B{i}="","",B{i}/C{i})'); V.cell(i, 6, f'=IF(B{i}="","",B{i}/D{i})')
    if CMC[y] is not None: V.cell(i, 7, CMC[y]).font = BLUE
    V.cell(i, 8, f'=IF(OR(B{i}="",G{i}=""),"",E{i}-G{i})'); V.cell(i, 9, f'=IF(OR(B{i}="",G{i}=""),"",F{i}-G{i})')
    for c in "BCD": V[f"{c}{i}"].number_format = "#,##0.00"
    for c in "EFGHI": V[f"{c}{i}"].number_format = "0.0"
    V.cell(i, 10, "Verified／Derived")
    V.cell(i, 11, {2016: "收盤價未找到（檢索缺口，不是不存在）：不納入分位；補入的敏感度見下", 2023: "當期 EPS 84.45 偏低（FY2023 淨利 62.3B，Q 頁外）→ P/E 56.8 為極端值", 2025: "companiesmarketcap 2025 年底值未取得（搜尋摘錄缺列）；Yahoo Finance 2025-12-31 TTM P/E 55.18 可作參考"}.get(y, "收盤價：日經新聞 過去 10 年股價推移（年底收盤）"))
V.cell(31, 1, "收盤價來源1：日經新聞 過去10年株價（nikkei.com/nkd/company/history/yprice/?scode=6857）；來源2：未找到（Yahoo Japan、kabutan 歷史頁未開啟）。EPS 來源1：irbank；來源2：公司決算（見上表）。companiesmarketcap（美元計價 TTM 口徑，與日圓自算不可直接比較）僅作對照，差距見 H、I 欄。")
V.cell(33, 1, "3. 分位（只含有價格的年度）").font = BOLD
hdr(V, 34, ["統計", "P/E 當期（自算）", "P/E 前期（自算）", "cmc P/E（參考）", "用途"])
for i, (nm, p, use) in enumerate((("25 分位", 0.25, "見頂年"), ("中位數", 0.5, "中段"), ("75 分位", 0.75, "谷底")), 35):
    V.cell(i, 1, nm); V.cell(i, 5, use)
    V.cell(i, 2, f"=PERCENTILE(E20:E29,{p})"); V.cell(i, 3, f"=PERCENTILE(F20:F29,{p})"); V.cell(i, 4, f"=PERCENTILE(G20:G29,{p})")
    for c in "BCD": V[f"{c}{i}"].number_format = "0.0"
V.cell(38, 1, "年數"); V["B38"] = "=COUNT(E20:E29)"; V["C38"] = "=COUNT(F20:F29)"; V["D38"] = "=COUNT(G20:G29)"
defname("pe_peak", "Val!$B$35"); defname("pe_mid", "Val!$B$36"); defname("pe_trough", "Val!$B$37")
V.cell(40, 1, "敏感度：補入 2016 年（價格未找到）。以假設的 2016 P/E 重算 25 分位（當期口徑）").font = BOLD
hdr(V, 41, ["2016 P/E 假設", "25 分位", "中位數", "75 分位"])
for i, x in enumerate((10, 20, 30), 42):
    V.cell(i, 1, x).font = BLUE
V.cell(46, 1, "輔助：10 個值（2016 以假設取代）").font = BOLD
for j, x in enumerate((10, 20, 30)):
    col = "BCD"[j]
    V.cell(47, 2 + j, f"=A{42+j}")
    for k in range(10):
        rr = 48 + k
        V[f"{col}{rr}"] = f'=IF(E{20+k}="",{col}$47,E{20+k})'; V[f"{col}{rr}"].number_format = "0.0"
    V[f"B{42+j}"] = f"=PERCENTILE({col}48:{col}57,0.25)"; V[f"C{42+j}"] = f"=PERCENTILE({col}48:{col}57,0.5)"; V[f"D{42+j}"] = f"=PERCENTILE({col}48:{col}57,0.75)"
    for c in "BCD": V[f"{c}{42+j}"].number_format = "0.0"

V.cell(59, 1, "4. 循環位置（設備股共用規則；見頂年度讀設備市場模型，不在本模型另訂）").font = BOLD
V.cell(60, 1, CP.rule_text(PEAK))
hdr(V, 61, ["情境", "設備市場見頂年度", "FY2027 對照日曆年", "判定", "倍數", "v0.2 判定（對照）", "v0.2 倍數", "規則"])
for i, s in enumerate(SC, 62):
    V.cell(i, 1, s); V.cell(i, 2, f"=pk_{s}"); V.cell(i, 3, 2027).font = BLUE
    V.cell(i, 4, "=" + CP.excel_rule(f"C{i}", f"pk_{s}"))
    V.cell(i, 5, f'=IF(D{i}="見頂",pe_peak,IF(D{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 6, "見頂"); V.cell(i, 7, "=pe_peak").number_format = "0.0"; V.cell(i, 8, "tools/cycle_position.py")
V.cell(66, 1, "5. 隱含股價（日圓）：規則值＝FY2027 EPS × 依循環位置的倍數；其餘倍數僅供參考").font = BOLD
hdr(V, 67, ["情境", "EPS 年度", "EPS", "倍數類型", "倍數", "隱含股價", "相對現價", "備註"])
vr = 68; VAL = {}
for s in SC:
    for y, typ, nm in ((2027, f"E{62 + SC.index(s)}", "rule"), (2027, "pe_peak", "參考：25 分位（v0.2 規則值）"), (2027, "pe_mid", "參考：中位數"), (2027, "pe_trough", "參考：75 分位"),
                       (2028, "pe_peak", "參考：25 分位"), (2028, "pe_mid", "參考：中位數"), (2028, "pe_trough", "參考：75 分位")):
        V.cell(vr, 1, s); V.cell(vr, 2, f"FY{y}"); V.cell(vr, 3, f"=PL!{FYC[y]}{SUMR[(s,'eps')]}").number_format = "#,##0"
        V.cell(vr, 4, nm if nm != "rule" else f'="規則值："&D{62 + SC.index(s)}'); V.cell(vr, 5, f"={typ}").number_format = "0.0"
        V.cell(vr, 6, f"=C{vr}*E{vr}").number_format = "#,##0"; V.cell(vr, 7, f"=F{vr}/px-1").number_format = "0%"
        if nm == "rule":
            for c in range(1, 9): V.cell(vr, c).fill = KEY
            VAL[s] = vr
        vr += 1
V.cell(vr + 1, 1, "6. 目前遠期 P/E").font = BOLD
hdr(V, vr + 2, ["項目", "數值", "備註"])
fr = vr + 3
for nm, f, fm, note in (("現價（2026-10-23 收盤）", "=px", "#,##0", "Yahoo!ファイナンス、株探"),
                        ("遠期 P/E：stockanalysis", "=sa_fpe", "0.0", "stockanalysis 顯示 37.7x"),
                        ("=\"遠期 P/E：現價 ÷ 公司指引 EPS（\"&TEXT(g_eps,\"#,##0.00\")&\"）\"", "=px/g_eps", "0.0", "自算：現價 ÷ 公司指引 EPS"),
                        ("  兩者差距", f"=B{fr+2}-B{fr+1}", "0.0", "stockanalysis 遠期 P/E 為 2026-10-21 價格 ¥34,440 所計，與現價日期不同；其遠期 EPS 為共識，非公司指引"),
                        ("現價 ÷ 模型 FY2026 EPS（A）", f"=px/PL!{FYC[2026]}{SUMR[('A','eps')]}", "0.0", ""),
                        ("現價 ÷ 模型 FY2027 EPS（A／B／C）", f"=px/PL!{FYC[2027]}{SUMR[('A','eps')]}", "0.0", "B、C 見右"),
                        ("現價隱含倍數 ÷ 規則倍數（情境 A）— 以 FY2027 A EPS", f"=B{fr+5}/E62", "0.00", ">1＝現價高於規則給的倍數")):
    V.cell(fr, 1, nm); V.cell(fr, 2, f).number_format = fm; V.cell(fr, 3, note); fr += 1
V.cell(fr - 2, 3, f"=px/PL!{FYC[2027]}{SUMR[('B','eps')]}").number_format = "0.0"; V.cell(fr - 2, 4, f"=px/PL!{FYC[2027]}{SUMR[('C','eps')]}").number_format = "0.0"
# 0. 目標價與上檔空間（v0.2.3；Andy 2026-10-25 要求；列標籤依工作單逐字）。放在 Val 既有內容之後，不位移既有列；HTML 估值章第一個區塊讀這裡
tp0 = fr + 1
V.cell(tp0, 1, "0. 目標價與上檔空間").font = BOLD
hdr(V, tp0 + 1, ["項目", "數值", "", "", "說明"])
V.cell(tp0 + 2, 1, "目標價（12 個月，情境加權）"); V.cell(tp0 + 2, 2, f"=tp_wA*B{tp0 + 4}+tp_wB*B{tp0 + 5}+tp_wC*B{tp0 + 6}").number_format = "#,##0"
V.cell(tp0 + 2, 5, "權重 × 各情境隱含價（第 5 節規則值）")
V.cell(tp0 + 3, 1, "上檔空間（目標價 ÷ 現價 − 1）"); V.cell(tp0 + 3, 2, f"=B{tp0 + 2}/px-1").number_format = "0.0%"; V.cell(tp0 + 3, 5, "現價＝In 頁 px（2026-10-23 收盤）")
for k_, (s_, lab) in enumerate((("A", "情境 A 隱含價（樂觀）"), ("B", "情境 B 隱含價（基準）"), ("C", "情境 C 隱含價（下檔）"))):
    rr_ = tp0 + 4 + k_
    V.cell(rr_, 1, lab); V.cell(rr_, 2, f"=F{VAL[s_]}").number_format = "#,##0"
    V.cell(rr_, 5, f'="FY2027 EPS × "&D{VAL[s_]}&" "&TEXT(E{VAL[s_]},"0.0")&"x（第 5 節 F{VAL[s_]}）"')
V.cell(tp0 + 7, 1, "情境權重 A／B／C")
for j_, s_ in enumerate("ABC"): V.cell(tp0 + 7, 2 + j_, f"=tp_w{s_}").number_format = "0%"
V.cell(tp0 + 7, 5, f'="合計 "&TEXT(B{tp0 + 7}+C{tp0 + 7}+D{tp0 + 7},"0%")&"；In 頁 tp_wA／tp_wB／tp_wC（Assumed，Andy 可改）"')
V.cell(tp0 + 8, 1, "目標價方法")
V.cell(tp0 + 8, 2, "P/E：各情境 FY2027 EPS × 十年（2016–2025 年底）P/E 依循環位置取分位（設備股共用規則：A、B 中段＝中位數，C 見頂＝25 分位；2016 年底價格未找到，實為 9 年）。"
                 "十年倍數多數來自 AI 前（2017–2022 年 7–24x），偏誤方向為低估；但 2023 年 EPS 低谷使該年 56.8x 偏高、拉高 75 分位（不影響中位數與 25 分位）。隱含價約為 FY2027 年底（2028-03）的價格、未折現")
V.column_dimensions["A"].width = 46
for c in "BCDEFGHIJ": V.column_dimensions[c].width = 16
V.column_dimensions["G"].width = 22; V.column_dimensions["K"].width = 80

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A）：對 FY2027、FY2028 營收與 EPS 的影響。每個案例是一個完整的推導區塊（本頁下方，與 PL 同一引擎）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收 ¥B", "FY2027 EPS ¥", "相對基準", "FY2028 營收 ¥B", "FY2028 EPS ¥", "相對基準"])
cases = [("市占 −5 個百分點", "SoC 市占 sh_soc − 5pt", dict(sh="sh_soc_lo")), ("市占 +5 個百分點", "SoC 市占 sh_soc ＋ 5pt", dict(sh="sh_soc_hi")),
         ("平行測試效率每年 −5%（Assumed）", "每加權顆測試支出每年 −5%（2027 起）", dict(eff="eff_par_lo")), ("平行測試效率每年 −10%（Assumed）", "每年 −10%", dict(eff="eff_par_hi")),
         ("每顆測試時間係數 低", "各平台 tt 取低值", dict(tt="_lo")), ("每顆測試時間係數 高", "各平台 tt 取高值", dict(tt="_hi")),
         ("營業費用變動比例 低（35%）", "FY2025 營業費用中變動部分 35%（固定 65%）", dict(F="(1-phi_lo)*opex25", v="phi_lo*opex25/a25_rev")),
         ("營業費用變動比例 高（75%）", "變動 75%（固定 25%）", dict(F="(1-phi_hi)*opex25", v="phi_hi*opex25/a25_rev")),
         ("CY2026 SoC 市場 低（10.5）", "校準錨 10.5", dict(mk26="mk_soc26_lo")), ("CY2026 SoC 市場 高（11.5）", "校準錨 11.5", dict(mk26="mk_soc26_hi")),
         ("非 AI SoC 低（3.7）", "AI 占比較高 → 每顆支出較高", dict(nonai="nonai26_lo")), ("非 AI SoC 高（4.9）", "AI 占比較低 → 每顆支出較低", dict(nonai="nonai26_hi")),
         ("記憶體市占 −5pt", "", dict(shm="sh_mem_lo")), ("記憶體市占 +5pt", "", dict(shm="sh_mem_hi")),
         ("記憶體 HBM 比重 低（30%）", "", dict(w="w_hbm_lo")), ("記憶體 HBM 比重 高（70%）", "", dict(w="w_hbm_hi")),
         ("匯率 ¥140", "", dict(fx="fx_lo")), ("匯率 ¥160", "", dict(fx="fx_hi")),
         ("淨利÷營業利益 低（0.72）", "", dict(nioi="nioi_lo")), ("淨利÷營業利益 0.780（指引隱含）", "含戰略投資評價益（一次性），不當基準", dict(nioi="nioi_hi"))]
SE.cell(4, 1, "基準（情境 A）"); SE.cell(4, 2, "PL 區塊 A")
def put_case(i, name, setting, R):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    SE[f"C{i}"] = f"=PL!{FYC[2027]}{R['rev']}" if R is PB["A"] or R is PB["B"] or R is PB["C"] else f"={FYC[2027]}{R['rev']}"
    pre = "PL!" if (R is PB["A"] or R is PB["B"] or R is PB["C"]) else ""
    SE[f"C{i}"] = f"={pre}{FYC[2027]}{R['rev']}"; SE[f"D{i}"] = f"={pre}{FYC[2027]}{R['eps']}"; SE[f"F{i}"] = f"={pre}{FYC[2028]}{R['rev']}"; SE[f"G{i}"] = f"={pre}{FYC[2028]}{R['eps']}"
    SE[f"E{i}"] = f"=D{i}/D$4-1"; SE[f"H{i}"] = f"=G{i}/G$4-1"
    for c in "CF": SE[f"{c}{i}"].number_format = "#,##0"
    for c in "DG": SE[f"{c}{i}"].number_format = "#,##0.0"
    for c in "EH": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"])
SB = {}
base_row = 50
for n, (nm, setting, ov) in enumerate(cases):
    r0_ = base_row + n * 32
    SB[nm] = engine(SE, r0_, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
for n, (nm, setting, ov) in enumerate(cases):
    put_case(5 + n, nm, setting, SB[nm])
nn = 5 + len(cases)
put_case(nn, "顆數情境 B", UMT("2028 ×{28}、2029 ×{29}；記憶體 B 路徑；服務／其他系統成長 B"), PB["B"])
put_case(nn + 1, "顆數情境 C", UMT("2028 ×{28C}、2029 ×{29C}；毛利率下調（市占不變）"), PB["C"])
SE.cell(nn + 3, 1, "讀法：FY2027 以上各案例的差異主要來自 CY2027 市場（FY2027＝3/4×CY2027＋1/4×CY2028）；顆數情境 B、C 的 2028 係數只影響 FY2027 的 1／4，所以對 FY2027 影響小、對 FY2028 才明顯。")
SE.column_dimensions["A"].width = 40; SE.column_dimensions["B"].width = 46
for c in "CDEFGH": SE.column_dimensions[c].width = 15

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 公司指引、共識、公司公布的市場規模、SEMI。只作事後對照，不為對上數字而調整參數。差距 > 10% 的原因見 README"
hdr(RC, 3, ["項目", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "對照來源", "說明"])
rr_ = 4
def rec(label, ref, getter, src, note="", fmt="#,##0.0", pt=False):
    global rr_
    RC.cell(rr_, 1, label); RC.cell(rr_, 2, ref).number_format = fmt
    for j, s in enumerate(SC):
        cv, cd = 3 + 2 * j, 4 + 2 * j
        RC.cell(rr_, cv, getter(s)).number_format = fmt
        L, M = chr(64 + cv), "B"
        RC.cell(rr_, cd, f"={L}{rr_}-{M}{rr_}" if pt else f"={L}{rr_}/{M}{rr_}-1").number_format = "0.0%"
    RC.cell(rr_, 9, src); RC.cell(rr_, 10, note); rr_ += 1
pl = lambda key, y=2026: (lambda s: f"=PL!{FYC[y]}{SUMR[(s, key)]}")
RC.cell(rr_, 1, "A. FY2026 vs 公司指引（2026-10-28 指引；校準時未使用指引）").font = BOLD; rr_ += 1
rec("營收", "=g_rev", pl("rev"), "公司 Q2 FY26 決算短信（2026-10-28）")
rec("SoC 測試機", "=g_soc", pl("rsoc"), "同上")
rec("記憶體測試機", "=g_mem", pl("rmem"), "同上（公司原文未開啟）")
rec("營業利益", "=g_oi", pl("oi"), "同上")
rec("營業利益率（差距以百分點計）", "=g_oi/g_rev", pl("oim"), "同上（51.9%）", fmt="0.0%", pt=True)
rec("淨利", "=g_ni", pl("ni"), "同上")
rec("EPS（日圓）", "=g_eps", pl("eps"), "=\"同上（\"&TEXT(g_eps,\"#,##0.00\")&\"）\"")
RC.cell(rr_, 1, "B. FY2026 vs 共識（stockanalysis 2026-10-07）").font = BOLD; rr_ += 1
rec("營收", "=cons_rev26", pl("rev"), "stockanalysis（¥1.76T）")
rec("營業利益", "=cons_oi26", pl("oi"), "stockanalysis（¥886.4B）")
RC.cell(rr_, 1, "C. 市場規模與市占").font = BOLD; rr_ += 1
cy = lambda key, y: (lambda s: f"=PL!{cyc(y)}{PB[s][key]}")
rec("SoC 測試機市場 CY2026（US$B）", "=mk_soc26", cy("soc", 2026), "公司 10 月 28 日：約 115 億美元", "校準恆等式：模型 CY2026 以公司數字為錨，差距必為 0，不是獨立檢驗", fmt="0.00")
rec("記憶體測試機市場 CY2026（US$B）", "=mk_mem26", cy("mem", 2026), "公司：2.5–3.0（中點）", "同上，錨定", fmt="0.00")
rec("Advantest FY2025 隱含 SoC 市占（FY2025 實績 ÷ 市場）", "=sh_soc25", lambda s: f"=PL!C{PB[s]['sh']}", "公司自估 CY2025 66%", "獨立檢驗：實績與公司市場規模推得的 FY 口徑市占，對照公司自估的 CY 口徑", fmt="0.0%", pt=True)
for _y in (2026, 2028, 2029):
    rec(f"兩家 SoC 測試機市占合計 FY{_y}（Advantest＋Teradyne；應在三情境相同、不超過 100%）", "=sh_soc+ter_sh", (lambda yy: (lambda s: f"=PL!{FYC[yy]}{PB[s]['sh']}+ter_sh"))(_y), "In 頁 ter_sh（Teradyne 模型）", "v0.8：保守情境市占不再下滑，與 Teradyne v0.5 對齊；其餘約 2% 為其他廠", fmt="0.0%", pt=True)
RC.cell(rr_, 1, "D. 測試設備合計（SoC＋記憶體測試機）vs SEMI 測試設備（markets/equipment 的 Mkt 頁，SEMI 2026 年 12 月版）").font = BOLD; rr_ += 1
for y, nm in ((2026, "semi_test26"), (2027, "semi_test27"), (2028, "semi_test28")):
    rec(f"CY{y}：SoC＋記憶體測試機市場（US$B）", f"={nm}", (lambda yy: (lambda s: f"=PL!{cyc(yy)}{PB[s]['soc']}+PL!{cyc(yy)}{PB[s]['mem']}"))(y),
        "SEMI 2026 年 12 月（equipment 成品）", "SEMI 測試設備含探針台、分選機與其他 ATE，口徑較寬；2027 為 SEMI 年增率換算" if y == 2026 else "", fmt="0.00")
RC.cell(rr_, 1, "E. 其他資訊（非對帳）").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "FY26 Q1 實績營收 ÷ 模型 FY2026 全年（A）"); RC.cell(rr_, 3, f"=q1_rev/PL!{FYC[2026]}{SUMR[('A','rev')]}").number_format = "0.0%"; RC.cell(rr_, 10, "AI 需求逐季上升，Q1 低於 25% 屬正常"); rr_ += 1
RC.cell(rr_, 1, "FY26 Q1 SoC×4 ÷ 模型 FY2026 SoC（A）"); RC.cell(rr_, 3, f"=q1_soc*4/PL!{FYC[2026]}{SUMR[('A','rsoc')]}").number_format = "0.0%"; rr_ += 1
RC.column_dimensions["A"].width = 56
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 38; RC.column_dimensions["J"].width = 80

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文頁面在建置環境無法開啟；數字取自搜尋引擎對這些文件的摘錄，並與第二來源交叉；原文待人工複核）"; SO["A1"].font = BOLD
srcs = [("公司：FY2025 決算（英文，2026-04-27）", "https://www.advantest.com/en/news/2026/a81o6o0000000hgw-att/E_FR_FY2025_FN.pdf"),
 ("公司：FY2025 決算短信（日文）", "https://www.advantest.com/ja/news/2026/a81o6o0000000heh-att/J_FR_FY2025_FN.pdf"),
 ("公司：FY2025 Q4 Investor Note（2026-04-27）", "https://www.advantest.com/document/en/investors/ir-library/result/JE_BIZ_260427_note.pdf"),
 ("公司：FY2025 Q3 Investor Note（2026-01-28）", "https://www.advantest.com/document/en/investors/ir-library/result/JE_BIZ_260128_note.pdf"),
 ("公司：FY2025 Q2 Investor Note（2025-10-28）", "https://www.advantest.com/document/en/investors/ir-library/result/E_BIZ_251028_note.pdf"),
 ("公司：FY2025 Q1 Investor Note（2025-07-29）", "https://www.advantest.com/document/en/investors/ir-library/result/E_BIZ_250729_note.pdf"),
 ("公司：FY2026 Q1 Investor Note（2026-07-29）", "https://www.advantest.com/document/en/investors/ir-library/result/JE_BIZ_260729_note.pdf"),
 ("公司：FY2026 Q2 決算短信（英文，2026-10-28）", "https://www.advantest.com/en/news/2026/mpd9kn0000000gii-att/E_FR_FY2026_2Q.pdf"),
 ("公司：FY2026 Q2 簡報與 Investor Note（2026-10-28）", "https://www.advantest.com/document/ja/investors/ir-library/result/JE_BIZ_261028_slide.pdf"),
 ("公司：FY2026 Q1 決算短信（日文，2026-07-29）", "https://www.advantest.com/ja/news/2026/qnpuno0000000cnr-att/J_FR_FY2026_1Q.pdf"),
 ("公司：FY2025 Q2 決算短信（日文）", "https://www.advantest.com/ja/news/2025/g2l53r0000000oc1-att/J_FR_FY2025_2Q.pdf"),
 ("公司：IR 行事曆（FY2026 Q2 預定 2026-10-28 15:30 JST）", "https://www.advantest.com/en/investors/ir-calendar/"),
 ("Investing.com：FY25 簡報摘要（營收分項、毛利率 64.3%）", "https://www.investing.com/news/company-news/advantest-fy25-slides-record-margins-as-ai-testing-demand-surges-93CH-4639589"),
 ("Investing.com：Q3 FY25 簡報摘要", "https://www.investing.com/news/company-news/advantest-q3-fy25-slides-record-sales-drive-guidance-upgrade-on-ai-demand-93CH-4470612"),
 ("Investing.com：Q1 FY26 簡報摘要（SoC 259.6、記憶體 48.0、指引）", "https://www.investing.com/news/company-news/advantest-q1-fy26-slides-record-profit-raised-forecast-on-ai-demand-93CH-4821153"),
 ("Investing.com：Q1 FY26 法說逐字稿（毛利率 66–67%、R&D 110.0）", "https://www.investing.com/news/transcripts/earnings-call-transcript-advantest-lifts-fy2026-outlook-after-record-q1-93CH-4820868"),
 ("MarketScreener：公司 FY2025 決算（Services and Others 109.2）", "https://www.marketscreener.com/news/advantest-financial-results-e-fr-fy2025-fn-ce7f59dcdc8df223"),
 ("kabutan：FY2026 指引上修", "https://kabutan.jp/news/?b=k202607290036"),
 ("gyokaidigest：FY2026 Q1 分析", "https://www.gyokaidigest.com/companies/advantest/report/2027-Q1"),
 ("松井證券：決算情報（EPS 515.15）", "https://finance.matsui.co.jp/stock/6857/settlement/index"),
 ("irbank：EPS 推移（來源1）", "https://irbank.net/E01950/valuation"),
 ("日經新聞：過去 10 年株價推移（年底收盤）", "https://www.nikkei.com/nkd/company/history/yprice/?scode=6857"),
 ("companiesmarketcap：P/E（年底，2016–2024）", "https://companiesmarketcap.com/advantest/pe-ratio/"),
 ("Yahoo Finance：key statistics（2025-12-31 TTM P/E 55.18）", "https://finance.yahoo.com/quote/6857.T/key-statistics/"),
 ("stockanalysis：Advantest（現價、遠期 P/E）", "https://stockanalysis.com/quote/tyo/6857/"),
 ("公司：FY2017–FY2020 決算（EPS 第二來源）", "https://www.advantest.com/document/en/investors/ir-library/result/E_FR_FY2020_FN.pdf"),
 ("X（jukan05）：SoC 市占 56%→66%（二手轉述）", "https://x.com/jukan05/status/2048660802736140321"),
 ("市場層：markets/memory/market.py（UNITS）；tsmc／skhynix／equipment 成品（本 repo）", ""),
 ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 70; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("Advantest（6857.T）收支與估值模型 v0.3.1（AI 半導體 Project 步驟 5：設備與材料）　2026-10-25", True),
 ("v0.2.2（2026-10-23）：引用的上游成品檔名更新（SK 海力士 v0.4.1、美光 v0.3.1、三星 v0.2.1、台積電 v0.2.1 升版）；所有數值不變。", False),
 ("模型命題：Advantest 的盈餘由 AI 加速器的 SoC 測試需求決定。每顆晶片的測試時間隨複雜度上升，Advantest 握有約三分之二的市占。股價取決於加速器顆數的成長在 FY2027 之後放緩時，測試機的投資會不會跟著回落。", False), ("", False),
 ("會計年度：4 月到隔年 3 月（FY2026＝2026-04～2027-03）。金額以日圓（¥B）為主，另列美元；匯率基準 ¥150（公司第二季起的假設）放 In 頁。FY2026 第二季預定 2026-10-28 公布，建置日（2026-10-22）尚未公布，故不納入。", False), ("", False),
 ("驅動因子 → 推導量", True),
 ("SoC 測試機市場（日曆年）＝加速器顆數（markets/memory）× 每顆測試時間係數 × 每加權顆測試支出（以公司 CY2026 市場規模校準）＋非 AI SoC；日曆年轉會計年度：3/4、1/4 加權 → × Advantest 市占（v0.6 起＝CY2026 三季實績＋第四季指引推得，約 71%）× 匯率 → SoC 營收", False),
 ("記憶體測試機：公司 CY2026 市場規模為錨 × [w × HBM 出貨位元指數（markets/memory）＋(1−w) × DRAM 設備支出指數（markets/equipment）] × 市占（FY2025 實績推得）", False),
 ("其他系統、服務與其他：前一年 × 成長率（Assumed）。毛利率＝截距＋斜率 × SoC 占比（FY2025 與 FY2026 指引兩點推導）；營業費用＝固定＋變動 × 營收（兩點推導）；不寫死利益率", False),
 (UMT("情境 A／B／C：顆數係數讀台積電模型成品（2028 ×1.0／{28}／{28C}，2029 ×1.0／{29}／{29C}）；情境 C 另加價格壓力（毛利率 −1／−2 個百分點），市占不變（v0.8 起；前版假設讓 10–15 個百分點給 Teradyne，但 Teradyne 模型的保守情境沒有接收）"), False),
 ("Val：P/E 規則——10 年（2016–2025 年底）P/E 分位，見頂年 25 分位、中段中位數、谷底 75 分位；循環位置依設備股共用規則（各情境見頂年度讀設備市場模型：" + "、".join(f"{s_} {PEAK[s_]}" for s_ in SC) + " → FY2027：" + CP.fy2027_text(PEAK) + "）。Recon：對公司指引、共識、公司市場規模、SEMI。Sens：市占、測試時間係數、顆數情境、營業費用變動比例等", False), ("", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司原文（advantest.com）在建置環境無法開啟，數字取自搜尋引擎摘錄，原文待人工複核。", False),
 ("已知限制：(1) 每加權顆測試支出由「公司 CY2026 市場規模 − 非 AI 市場」校準，市場規模為測試機廠自估（Interested-party），非 AI 以 AI 前（CY2021–23）Teradyne 公布的 SoC 測試機市場為參照（Analogy，3.7–4.9）；平行測試效率提升不在基準，只在 Sens 列示；(2) 每顆測試時間係數無實證，只決定世代間相對權重；(3) HBM 出貨位元自 markets/memory v0.4 起隨情境顆數係數變動（2028–29）；供給三情境相同、單價假設未重估，B、C 的 HBM 位元與單價同時下修；記憶體測試機的情境差異來自 HBM 出貨位元與 DRAM 設備支出兩條線；(4) 無測試機效率（平行測試）提升的建模，可能高估 CY2027 之後市場；(5) CY2030 無市場層資料，持平假設；(6) 10 年 P/E 缺 2016 年底收盤價。", False),
 ("v0.2.3（2026-10-25）：Val 頁新增「0. 目標價與上檔空間」（放在 Val 既有內容之後，不位移既有列）：目標價＝In 頁權重 tp_wA／tp_wB／tp_wC（預設 A 0.3／B 0.5／C 0.2，Assumed，Andy 可改）× 三情境規則值隱含價；引用的上游成品檔名更新（SK 海力士 v0.4.2）；其餘數值不變。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

CFG_V2 = dict(cols=FYC, scn={"A": "順利", "B": "平平", "C": "不如預期"}, peers=[('泰瑞達（Teradyne）', 'TER', 32.52, '2026-10-23', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）'),('東京威力科創（Tokyo Electron）', '8035.T', 27.09, '2026-10-21', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）'),('Lasertec', '6920.T', 34.02, '2026-10-23', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）'),('Disco', '6146.T', 26.01, '2026-10-23', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）'),('科磊（KLA）', 'KLAC', 26.65, '2026-10-23', 'stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左）')], fwd={2027: "ntm_a", 2028: "ntm_b", 2029: "ntm_c"}, fwd_note='目標時點（股價日＋12 個月）起算的未來 12 個月；FY2027／FY2028／FY2029 的權重 ntm_a／ntm_b／ntm_c 由股價日自動算（In 頁「目標時點」；會計年度 3 月底結束）', a3='目標價（DCF 與 Comparable 加權）：見本頁第 {row} 列起「0. 目標價」（估值 v2 新增，放在既有內容之後以免位移既有列）；原「0. 目標價與上檔空間」改名為「舊法：規則值情境加權（參考）」',
    cur='¥',
    unit_rev='¥B',
    unit_ni='¥B',
    fmt='#,##0',
    fmt_rev='#,##0',
    band_fmt='#,##0',
    roe=('2024-03～2026-03 期', [0.1557, 0.3438, 0.5765], 'stockanalysis 比率頁（2026-10-25 讀取）：2024-03 期 15.57%、2025-03 期 34.38%、2026-03 期 57.65%', '單一來源；近 12 月 56.89%（同站）'),
    nim=('FY2016–FY2025＝2017-03～2026-03 期', [(155916, 14201), (207223, 18103), (282456, 56993), (275894, 53532), (312789, 69787), (416901, 87301), (560191, 130400), (486507, 62290), (779707, 161177), (1128610, 375353)], 'finboard.jp 損益計算書（百萬日圓；營收、純益；2026-10-25 讀取）', '第二來源：the-shashi.com 營收逐年相同（純益未列）；2026-03 期與 Q 頁實績一致'),
    cons_tp=(42686, 'stockanalysis：21 位分析師平均 ¥42,686（中位數 42,900；區間 23,000–55,000），資料更新 2026-10-07', '第二來源：未找到；早於 2026-10-28 第二季財報'),
    cons_feps=(1289.194, '共識未來 12 個月 EPS 1,289＝0.2685 × FY2026 共識 1,035.8 ＋ 0.7315 × FY2027 共識 1,382.2（Yahoo Finance，2026 年 11 月 17 日，第二季財報後；docs/workorders/20261117 快照）；比本模型的 12 個月後前瞻 EPS 早一年', '前版用 10 月 21 日 stockanalysis 隱含值 913（公司 10 月 28 日上修前）'),
    peer_note='測試與日本半導體設備同業：泰瑞達（直接對手）、東京威力科創、Lasertec、Disco、KLA',
    dcf_note='；會計年度 4–3 月，FY2027＝2027-04～2028-03 仍以 t＝1 折現（略高估）',
    pe10='E20:E29',
    pe10_note='現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 2 節當期口徑，2016 缺價格）的分位；只作檢查，不進目標價',
    px_note='現價＝In 頁 px（2026-10-23 收盤）',
    method='DCF（v0.7 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（股權報酬視為費用），以 WACC 折現到 2026-12-31（期中慣例；FY2026 只計 2027-01～03），FY2026–32 明確期（FY2030 起收斂法），終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)、RONIC＝WACC；EV 加淨現金與投資 ÷ 股數，以 ke 推到 12 個月後並扣除期間股利（DCF 頁、tools/fcff_dcf.py）；β 為自算產業 β（日本半導體設備同業中位數，Blume 調整）重新加槓桿、ke 含日本國家風險溢酬（股權成本與 WACC 見 0.1 節）。Comparable：泰瑞達、東京威力科創、Lasertec、Disco、KLA 前瞻 P/E 中位數 × 12 個月後前瞻 EPS。偏誤：FY2028 起情境 B、C 的顆數係數只是 Assumed；十年平均淨利率（約一成九）遠低於 AI 期間，情境 C 收斂偏保守；同業前瞻 P/E 為 AI 熱度下的倍數，偏高估。',
    readme=['v0.3（2026-10-25）估值 v2：Val 頁新增「0. 目標價」（放在既有內容之後，不位移既有列）＝0.5 × DCF 目標價（股東現金流＝EPS ×（1 − g／ROE），FY2027–32 明確期＋永續，r 10%、g 4%，情境權重 A 0.3／B 0.5／C 0.2）＋0.5 × Comparable 目標價（同業前瞻 P/E 中位數 × 12 個月後前瞻 EPS）；另列 Comparable 單獨目標價、市場共識目標價與差距拆解、歷史分位檢查。原「0. 目標價與上檔空間」改名「舊法：規則值情境加權（參考）」，不再叫目標價。', '預估期間延伸到 FY2032：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（PL 頁底部延伸區塊，灰底）。情境對應：A＝順利、B＝平平、C＝不如預期（原為顆數情境）。本版未做先驗，無 Andy 合理 P/E 對照。現價更新為 2026-10-23 收盤 ¥32,340（Yahoo!ファイナンス、株探；markets/invest_map/data/prices.csv）。'])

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
    # v0.7：刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；DCF 折現率見 In 頁 M2 節（tools/fcff_dcf.py）
    inrow("tp_g", "PL 延伸期營收年增的收斂目標（情境 B；FY2032；v0.7 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", 0.04, "Assumed", "Andy 可改（工作單預設 4%）", "情境 A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt（PL 頁延伸區塊）", "0.0%", True)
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

# ---------------- v0.7（2026-11-05）：標準版 DCF（無槓桿自由現金流 FCFF＋WACC；tools/fcff_dcf.py）取代股東現金流法 ----------------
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
FY_X = list(range(2026, 2033))
def _ebit(s_, y):
    return f"PL!{FYC[y]}{PB[s_]['oi']}" if y <= 2029 else f"=PL!{_EXTC[y]}{V2EXT[s_]['ni']}/nioi"
DPATHS = [dict(name=s_, label=f"情境 {s_}（{CFG_V2['scn'][s_]}）", rev={y: f"PL!{_EXTC[y]}{V2EXT[s_]['rev']}" for y in FY_X}, rev0=f"PL!{_EXTC[2025]}{V2EXT[s_]['rev']}",
              ebit={y: _ebit(s_, y) for y in FY_X}, tax={y: "tax_w" for y in FY_X}, ebit_note="FY2030 起＝淨利 ÷ nioi（PL 延伸區塊只有淨利）") for s_ in SC]
V2T = dcf_v03(V2T, DPATHS, FY_X, 0.25, "v0.7",
              "DCF — 標準版（v0.7）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例；FY2026＝2026-04～2027-03，只計評價日後的 2027-01～03）；終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py",
              "EBIT：FY2026–FY2029 取 PL 推導區塊「營業利益」；FY2030–FY2032（PL 延伸區塊只有淨利）由淨利還原：EBIT＝淨利 ÷ nioi（與 FY2026–29 淨利＝營業利益 × nioi 同一比例）。稅率：近三年有效稅率平均 tax_w。"
              "業外收益不進 NOPAT，現金與投資另在評價時加入。折舊、資本支出：近三年占營收比例，FY2027 起線性收斂到 FY2025 實績（fc_da_ss、fc_cx_ss）；營運資金：近兩年平均占營收 × 營收增量。",
              CFG_V2["fmt"], CFG_V2["band_fmt"], nc_bs="401.785+432.586-100-(4.82+12.94)",
              nc_note="2026-09-30 資產負債表（¥B；第 2 四半期決算短信）：現金 401.785＋投資有價證券 432.586 − 可轉換公司債面額 100.0（帳面 89.486；v0.7.9 起依 DCF 規格 §3a 以面額計）− 租賃（4.82＋12.94）",
              detail_title="三情境 FCFF 明細（¥B；FY2026＝2026-04～2027-03，評價日後只計 2027-01～03）", usd=True)
if os.environ.get("V2_ROWS"):
    print("V2", V2T, V2EXT)


# ---------------- v0.3.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（Andy 2026-10-25 14:00、14:17）；新增列放在各頁現有最後一列之後，既有儲存格不變 ----------------
# 自由現金流（算力收支 2026-10-25 請求；地圖依列標籤讀取）：In 頁最後新增 da_rev、cx_rev；PL 頁最後新增一列（三情境 × FY2026–FY2032）
from openpyxl.utils import get_column_letter
_ir = IN.max_row + 1
for _k, _nm, _v, _src in (("da_rev", "折舊 ÷ 營收（自由現金流列用）", "=24.330/a25_rev", "FY2025（2026-03 期）實績：減価償却費 24,330 百萬日圓 ÷ 營收 1,128.6 十億日圓＝2.2%（stockanalysis 現金流量表；finboard 為 25,612，口徑差約 5%，採 stockanalysis）"),
                          ("cx_rev", "資本支出 ÷ 營收（自由現金流列用）", "=33.012/a25_rev", "FY2025 實績：設備投資（有形固定資產取得）33,012 百萬日圓 ÷ 營收＝2.9%（stockanalysis、finboard 一致）")):
    IN.cell(_ir, 1, _k); IN.cell(_ir, 2, _nm); IN.cell(_ir, 3, "%"); IN.cell(_ir, 5, _v).number_format = "0.0%"
    IN.cell(_ir, 7, "Assumed"); IN.cell(_ir, 8, _src); IN.cell(_ir, 9, "錨＝最近完整年度 FY2025 實績 [Verified]；FY2026 起各年比率不變 [Assumed]")
    defname(_k, f"In!$E${_ir}"); _ir += 1
_fh = PL.max_row + 2
_FC = {}; _ci = 2
for _s in SC:
    for _y in range(2026, 2033):
        _FC[(_s, _y)] = get_column_letter(_ci); _ci += 1
PL.cell(_fh, 1, "項目")
for (_s, _y), _c in _FC.items(): PL[f"{_c}{_fh}"] = f"FY{_y} {_s}" + ("（收斂）" if _y >= 2030 else "")
hdr(PL, _fh, [PL.cell(_fh, _j).value for _j in range(1, _ci)])
PL.cell(_fh + 1, 1, "自由現金流（淨利＋折舊 − 資本支出；不含營運資金變動）")
for (_s, _y), _c in _FC.items():
    _e = chr(ord("C") + _y - 2025); _R2 = V2EXT[_s]
    PL[f"{_c}{_fh + 1}"] = f"=PL!{_e}{_R2['ni']}+PL!{_e}{_R2['rev']}*(da_rev-cx_rev)"; PL[f"{_c}{_fh + 1}"].number_format = "#,##0.0"
PL.cell(_fh + 2, 1, "註：上一列＝淨利 ＋ 營收 ×（折舊 ÷ 營收 − 資本支出 ÷ 營收），淨利與營收取本頁「延伸到 FY2032」區塊（FY2030 起為收斂法）；比率見 In 頁 da_rev、cx_rev（FY2025 實績）。¥B。")
_sr = SO.max_row + 1
for _a, _b in [["[Verified] 自由現金流列：Advantest FY2025（2026-03 期）折舊攤銷 24,330、資本支出 33,012（百萬日圓；stockanalysis）", "https://stockanalysis.com/quote/tyo/6857/financials/cash-flow-statement/"], ["[Verified] 第二來源：finboard 現金流量（折舊 25,612、資本支出 33,012）", "https://finboard.net/companies/JP:6857/cash-flow"], ["[Assumed] 折舊 ÷ 營收、資本支出 ÷ 營收 FY2026 起各年維持 FY2025 實績比率", "本模型假設"]]:
    SO.cell(_sr, 1, _a); SO.cell(_sr, 2, _b); _sr += 1
_U = f"B{V2T['upw']}"
_G = V.max_row + 2
V.cell(_G, 1, "上檔空間級距")
V[f"B{_G}"] = f'=IF({_U}>0.5,"大於 50%",IF({_U}>0.25,"25%–50%",IF({_U}>=0,"0%–25%",IF({_U}>=-0.25,"0%～−25%",IF({_U}>=-0.5,"−25%～−50%","小於 −50%")))))'
V[f"B{_G}"].number_format = "@"; V[f"E{_G}"] = "以「上檔空間：加權目標價」分六級（Andy 2026-10-25 14:00）"
V.cell(_G + 1, 1, "投資建議")
V[f"B{_G + 1}"] = f'=IF({_U}>0.5,"強力買進",IF({_U}>0.25,"買進",IF({_U}>=-0.25,"中立",IF({_U}>=-0.5,"放空","強力放空"))))'
V[f"B{_G + 1}"].number_format = "@"
V[f"E{_G + 1}"] = "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空"
OBS = ["目標價 ¥27,769（DCF 19,091、Comparable 相對倍數調整後 36,447 各半），比現價 32,340（2026-10-23）低 14.1%，級距 0%～−25%，投資建議維持中立。v0.6 依 Advantest 與泰瑞達 SoC 測試機合併對帳修正兩個過時輸入（市場 11.0 → 11.5 億美元×10、市占 66% → 71.4%）與 FY2026 的日曆季對應，加權目標價 24,507 → 27,769（+13.3%）。主因仍是 DCF：r 10%、g 4% 下 DCF 為現價 0.59 倍；Comparable 單獨 +12.7%。",
       "FY2026 模型 SoC 1,428、營收 1,917、EPS 1,049 日圓，比公司 10 月指引（1,375、1,863、1,027.08）高 3.9%／2.9%／2.1%（v0.5 為 −12.9%／−9.4%／−15.3%）。差距 177 拆解：市場規模 +37、市占 +69、日曆季對應 +71（2026-01～03 實績 237 低於全年平均，舊的 3/4 加權高估了它）；2027-01～03 一季模型 381 與指引隱含 381 相同，CY2027 推導未被否證。兩家合計：Advantest CY2026 SoC 約 82 億美元＋泰瑞達約 31 億美元＝113 億美元，占 115 億市場 98.1%。",
       "待查：(1) 非 AI SoC 市場 4.3（泰瑞達 3Q26 稱車用工業 +90%、行動 +60%，可能偏高；若為 5.0，CY2027 市場 16.2 → 15.8）；(2) 市占 71.4% 延用到 FY2027 的前提，泰瑞達稱第一家雲端廠下一波量產在 2027 年中、第二家 2027 下半年（情境 C 已含 FY2028 61%、FY2029 56%）。下一個檢驗事件是 FY2026 第三季財報（2027-01 下旬）與泰瑞達 4Q26 法說（ATE 市場模型更新）。"]   # 重點觀察（與 advantest/README.md 相同文字）
_R = RD.max_row + 1
RD.cell(_R, 1, "v0.3.1（2026-10-25）：補上檔空間級距、投資建議、重點觀察（數值不變）。Val 頁最後新增「上檔空間級距」「投資建議」兩列（依「上檔空間：加權目標價」固定規則）；README 頁最後新增投資建議與重點觀察三點。另依算力收支 2026-10-25 請求，PL 頁最後新增「自由現金流（淨利＋折舊 − 資本支出；不含營運資金變動）」一列（三情境、所有模型年度；折舊、資本支出＝營收 × FY2025 實績比率 2.2%、2.9%），In 頁最後新增 「折舊 ÷ 營收」（da_rev）與「資本支出 ÷ 營收」（cx_rev）兩列；既有列不移動、既有數值不變。")
RD.cell(_R + 1, 1, f'="投資建議："&Val!B{_G + 1}&"（依上檔空間固定規則）"')
for _i, _t in enumerate(OBS, 1): RD.cell(_R + 1 + _i, 1, f"重點觀察 {_i}：{_t}")
RD.cell(RD.max_row + 2, 1, "v0.6（2026-10-31）：與泰瑞達合併對帳 SoC 測試機（Andy 2026-10-31：維持市場×市占推導，查出差距原因；模型或 Siliconomics 有誤即修正）。(1) Siliconomics v0.9：CY2026 SoC 測試機市場 11.0 → 11.5（US$B）；(2) sh_soc 改為 CY2026 三季實績＋第四季指引推得（71.4%；舊的公司自估 CY2025 66% 改列 sh_soc25 對照）；(3) FY2026 SoC 營收＝CY2026 營收 − 2026-01～03 實績＋1/4×CY2027（原 3/4×CY2026＋1/4×CY2027）。FY2026 SoC 1,198 → 1,428、EPS 870 → 1,049；加權目標價 24,507 → 27,769（+13.3%），投資建議維持中立。")
RD.cell(RD.max_row + 2, 1, "v0.5（2026-10-31）：滾入 FY2026 第二季（2026-10-28：營收 477.7、SoC 353.3、記憶體 53.4、營業利益 266.8、淨利 193.3，Q 頁 H 欄）與 10 月再上修指引（營收 1,863.0、營業利益 967.0、淨利 741.5、EPS 1,027.08、SoC 1,375.0、記憶體 229.0、其他系統 110.5、服務與其他 148.5、毛利率約 68%）；其他系統與服務的 FY2026 成長改用指引（原 Q1 年化）。加權目標價 23,855 → 24,507（+2.7%），投資建議放空 → 中立。")
if os.environ.get("G1_ROWS"): print("G1ROWS", "advantest", "grade", _G, "rec", _G + 1, "readme_obs", _R + 2, _R + 4)

wb.move_sheet("In", offset=0)
order = ["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
wb._sheets = [wb[n] for n in order]
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "advantest")
# v0.5（2026-10-31）：FY2026 10 月指引的其他系統、服務與其他（加在 In 頁最後，不位移既有列）
_r = IN.max_row + 2
IN.cell(_r, 1, "v0.5 追加：FY2026 公司 10 月指引分項").font = BOLD
for _k, _nm, _v, _s2 in (("g_oth", "指引其他系統 FY2026", 110.5, "7 月版 104.5"), ("g_svcg", "指引服務與其他 FY2026", 148.5, "7 月版 139.0")):
    _r += 1
    IN.cell(_r, 1, _k); IN.cell(_r, 2, _nm); IN.cell(_r, 3, "¥B"); IN.cell(_r, 5, _v).font = BLUE
    IN.cell(_r, 7, "Interested-party"); IN.cell(_r, 8, "公司 Q2 FY26 簡報（JE_BIZ_261028_slide，2026-10-28）"); IN.cell(_r, 9, _s2)
    wb.defined_names[_k] = DefinedName(_k, attr_text=f"In!$E${_r}")
# v0.6（2026-10-31）：舊的市占基準（公司自估 CY2025 66%）改列對照用，不進推導
_r += 2
IN.cell(_r, 1, "v0.6 追加：舊市占基準（只作 Recon 對照）").font = BOLD
_r += 1
IN.cell(_r, 1, "sh_soc25"); IN.cell(_r, 2, "Advantest SoC 測試機市占 CY2025（公司自估；v0.5 前的 sh_soc 基準）"); IN.cell(_r, 3, "%"); IN.cell(_r, 5, 0.66).font = BLUE; IN.cell(_r, 5).number_format = "0.0%"
IN.cell(_r, 7, "Interested-party"); IN.cell(_r, 8, "Advantest FY2025 簡報：CY2024 56%→CY2025 66%（二手轉述，X：jukan05）"); IN.cell(_r, 9, "第二來源：未找到")
wb.defined_names["sh_soc25"] = DefinedName("sh_soc25", attr_text=f"In!$E${_r}")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.4.1", "2026-10-31", base_map={"shC_28": "sh_soc", "shC_29": "sh_soc"})  # v0.4.1：In 頁版面（個股模型原則第 8 節；數值不變）
# ---------------- v0.13（2026-11-04）：Sens「Wattonomics 錨定」案例（三層校準原則；決策 S37）。In 頁最後三列、Sens 頁最下方小表與案例區塊；既有格不動 ----------------
WTA_NOTE = "Wattonomics 錨定：以情境 B 為底，產業量 CY2027 起 × wta（Siliconomics SIF_WTAnchor_Base＝R4 比值）；FY2026 維持錨點。三層校準原則（Andy 2026-11-04）；個股基準暫不改，2027-01～02 雲端資本支出指引後再決定。"
WTA_MF = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}
def wta_in_rows():
    r = IN.max_row + 2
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
    t0 = SE.max_row + 3; b0 = t0 + 11
    RW = engine(SE, b0, "案例區塊：Wattonomics 錨定（情境 B；CY2027 起加權顆數 × wta_27／wta_28／wta_29）", scn="B", wm=WTA_MF)
    SE.cell(t0, 1, "Wattonomics 錨定（三層校準原則）").font = BOLD
    for c in range(1, 8 + 1): SE.cell(t0 + 1, c, SE.cell(3, c).value).font = BOLD
    put_case(t0 + 2, "基準（情境 A；同第 4 列）", "PL 區塊 A", PB["A"])
    put_case(t0 + 3, "顆數情境 B（本案例的底）", UMT("2028 ×{28}、2029 ×{29}；記憶體 B 路徑；服務／其他系統成長 B"), PB["B"])
    put_case(t0 + 4, "Wattonomics 錨定", "情境 B；CY2027 起加速器加權顆數 × wta_27／wta_28／wta_29，FY 依 3/4×CY(t)＋1/4×CY(t+1)", RW)
    SE.cell(t0 + 5, 1, "差異%：Wattonomics 錨定 ÷ 基準 − 1"); SE.cell(t0 + 6, 1, "差異%：Wattonomics 錨定 ÷ 情境 B − 1")
    for c in "CDFG":
        for rr, rb in ((t0 + 5, t0 + 2), (t0 + 6, t0 + 3)):
            SE[f"{c}{rr}"] = f"=IFERROR({c}{t0 + 4}/{c}{rb}-1,\"\")"; SE[f"{c}{rr}"].number_format = "0.0%"
    SE.cell(t0 + 7, 1, WTA_NOTE)
    SE.cell(t0 + 8, 1, "FY(t)＝3/4×CY(t)＋1/4×CY(t+1)（模型既有換算）；FY2026 內含的 1/4×CY2027 用未乘係數值（錨點不動）；CY2030＝CY2029 ×（1＋cy30g），即沿用 wta_29。記憶體測試機市場（HBM 出貨位元＝MIN（需求, 供給），供給受限）不乘。")
    SE.cell(t0 + 9, 1, "目標價：本模型 Sens 目標價參數表只動 DCF 參數，不逐案例重算 DCF，本案例不列目標價。")
    return RW
wta_in_rows(); WTA_R = wta_sens()   # v0.13：放在 In 版面套用之後，確保在 In 頁最後
OLDV = (("dcf", "v0.6 DCF 目標價（舊法：股東現金流）", 19126.7871181006, "#,##0"), ("tp", "v0.6 目標價（DCF 與 Comparable 加權）", 27810.1126584221, "#,##0"),
        ("up", "v0.6 上檔空間：加權目標價", -0.140070727939949, "0.0%"), ("rec", "v0.6 投資建議", "中立", "@"))
A1_FROM = "v0.3.1"
# ---------------- v0.7（2026-11-05）：README 新增「展示層」「命題回覆」兩段（個股 HTML 版面規格 v1.0；公式帶數字）----------------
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
e0 = _rw(wb["DCF"], "情境 EPS（FY2027") + 1   # 情境 EPS 表在 DCF 頁
E27, E28, E29, E32 = e0 + 1, e0 + 2, e0 + 3, e0 + 6
W_ = I_("tp_w_dcf")
# 加權目標價相對現價的差距拆解（補充規則 B）：DCF 貢獻＝w ×（DCF − 現價），Comparable 貢獻＝(1 − w) ×（調整後 Comparable − 現價）
SH_DCF = f"{W_}*(Val!B{vd}-Val!B{vpx})/(Val!B{vw}-Val!B{vpx})"
T2 = lambda c: _TX(c, "#,##0")
T0 = lambda c: _TX(c, "#,##0")
CT_DCF = f"{W_}*(Val!B{vd}-Val!B{vpx})/Val!B{vpx}"; CT_CMP = f"(1-{W_})*(Val!B{vca}-Val!B{vpx})/Val!B{vpx}"
r_eps = _rw(_RC, "EPS（日圓）")
s_c, s_b, s_shm, s_shp, s_par5, s_par10, s_fx140, s_fx160 = (_rw(_SE, "顆數情境 C"), _rw(_SE, "顆數情境 B"), _rw(_SE, "市占 −5 個百分點"), _rw(_SE, "市占 +5 個百分點"),
    _rw(_SE, "平行測試效率每年 −5%"), _rw(_SE, "平行測試效率每年 −10%"), _rw(_SE, "匯率 ¥140"), _rw(_SE, "匯率 ¥160"))
s_w8 = _rw(_SE, "DCF 權重 0.3／0.7"); s_wacc = _rw(_SE, "WACC ±1pt"); s_beta = _rw(_SE, "β 低／高")
v_tv, v_mx = _rw(_V, "其中：終值現值占 EV"), _rw(_V, "隱含終值 EV／EBITDA")
# v0.6 → v0.7 對照：舊法（股東現金流 DCF）目標價——常數取自 v0.6 重算後 xlsx（advantest/dist/_待刪除/）Val 頁，只作對照、不進任何計算
_ro = _RD.max_row + 2
_RD.cell(_ro, 1, "v0.6 → v0.7 對照：舊法（股東現金流 DCF，折現率 10%）的目標價（常數，取自 v0.6 重算後 xlsx 的 Val 頁；只作對照）").font = Font(bold=True)
OLD = {}
for k_, (key_, lab_, v_, f_) in enumerate(OLDV, 1):
    _RD.cell(_ro + k_, 1, lab_); _c = _RD.cell(_ro + k_, 2, v_); _c.font = BLUE; _c.number_format = f_; OLD[key_] = _ro + k_
lead = _F("命題：Advantest 的盈餘由 AI 加速器的 SoC 測試需求決定——每顆晶片的測試時間隨複雜度上升，Advantest 在 SoC 測試機的市占約 ", _TX("sh_soc", "0%"),
          "（CY2026 實績推得）；問題是加速器顆數的成長在 FY2027 之後放緩時，盈餘撐不撐得住現價。三個問題如下。")
props = [
    _F("命題 1：加速器顆數放緩時盈餘還會成長嗎——2028 年顆數情境下修（平平 ×", _TX("um28_B", "0.00"), "、不如預期 ×", _TX("um28_C", "0.00"), "）時，FY2028、FY2029 每股盈餘是否仍高於 FY2027。"),
    "命題 2：市占與測試效率的風險有多大——SoC 市占少 5 個百分點、或平行測試讓每顆晶片的測試支出逐年下降時，每股盈餘少多少。",
    "命題 3：每股值多少——以 DCF 與同業倍數加權的目標價，相對現價的上檔空間是多少。",
]
obs = [
    _F("重點 1：加權目標價低於現價，投資建議", _E(f"Val!B{vrec}"), "：加權目標價約 ", T0(f"Val!B{vw}"), " 日圓，比現價 ", T0(f"Val!B{vpx}"), " ", _UP(f"Val!B{vup}"),
       _E(f'IF(ABS(Val!B{vup})<=0.25,"（在正負 25% 之間為中立）",IF(Val!B{vup}<0,"（−25%～−50% 為放空）","（+25%～+50% 為買進）"))'),
       "。拆解：DCF（", T0(f"Val!B{vd}"), "，權重 ", _TX(W_, "0%"), "）拉低 ", _PC(f"-{CT_DCF}"), "，相對倍數調整後的 Comparable（", T0(f"Val!B{vca}"), "）",
       _E(f'IF({CT_CMP}>=0,"拉高 ","拉低 ")&TEXT(ABS({CT_CMP}),"0.0%")'), "，所以下檔", _E(f'IF({CT_CMP}>=0,"全部來自 DCF","主要來自 DCF")'), "：",
       _E(f'IF(MAX(Val!B{vd12}:D{vd12})<Val!B{vpx},"三個情境的 DCF 價值（推到 12 個月後）都低於現價","DCF 價值（推到 12 個月後）只有部分情境高於現價")'),
       "（順利／平平／不如預期 ", T0(f"Val!B{vd12}"), "／", T0(f"Val!C{vd12}"), "／", T0(f"Val!D{vd12}"), "）；舊法（股東現金流、折現率 10%）的 DCF 目標價 ",
       T0(f"README!B{OLD['dcf']}"), " 也遠低於現價，標準版股權成本 ", _TX("ke", "0.0%"), " 再把 DCF 目標價壓到 ", T0(f"Val!B{vd}"), "（見重點 4）。"),   # 第三輪修正：重點 1 措辭（舊法 DCF 也遠低於現價，下檔不是 ke 造成）
    _F("重點 2：顆數情境決定 FY2028：FY2027 三情境每股盈餘順利／平平／不如預期 ", T2(f"DCF!B{E27}"), "／", T2(f"DCF!C{E27}"), "／", T2(f"DCF!D{E27}"),
       " 日圓，FY2028 拉開到 ", T2(f"DCF!B{E28}"), "／", T2(f"DCF!C{E28}"), "／", T2(f"DCF!D{E28}"), "（不如預期情境另假設毛利率下調；市占三情境相同）。FY2026 模型每股盈餘 ",
       T2(f"Recon!C{r_eps}"), " 比公司 10 月指引 ", T2(f"Recon!B{r_eps}"), " ", _UP(f"Recon!D{r_eps}"), "。"),
    _F("重點 3：單一輸入中最敏感的是測試效率、市占與匯率（以順利情境為基準，Sens 頁）：平行測試效率每年 −10%（假設）使 FY2028 每股盈餘 ", _SG(f"Sens!H{s_par10}"),
       "；SoC 市占 −5 個百分點使 ", _SG(f"Sens!H{s_shm}"), "；匯率 ¥140／¥160 使 ", _SG(f"Sens!H{s_fx140}"), "／", _SG(f"Sens!H{s_fx160}"), "；改用不如預期顆數情境使 ", _SG(f"Sens!H{s_c}"), "。"),
    _F("重點 4：DCF 改為標準版（無槓桿自由現金流折現）：推到 12 個月後的 DCF 情境價值順利／平平／不如預期為 ", T0(f"Val!B{vd12}"), "／", T0(f"Val!C{vd12}"), "／", T0(f"Val!D{vd12}"),
       "，DCF 目標價 ", T0(f"Val!B{vd}"), "（舊法股東現金流 ", T0(f"README!B{OLD['dcf']}"), "）。WACC ", _TX("wacc", "0.0%"), "（股權成本 ", _TX("ke", "0.0%"), "＝rf ", _TX("rf", "0.00%"),
       " ＋ β ", _TX("beta", "0.00"), " ×（ERP ", _TX("erp", "0%"), " ＋ 日本國家風險溢酬 ", _TX("crp", "0.00%"), "）；β 為自算產業 β（日本半導體設備同業中位數，Blume 調整）重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設），永續成長率 ",
       _TX("g_tv", "0.00%"), "（＝日圓 10 年期國債殖利率，低於 3% 上限）。終值現值占平平情境企業價值 ", _TX(f"Val!C{v_tv}", "0%"), "、隱含終值 EV／EBITDA ", _TX(f"Val!C{v_mx}", "0.0"),
       " 倍。以情境加權目標價為基準，β 改為 ", _TX("beta_lo", "0.00"), "（敏感度低案例）時加權目標價 ", _SG(f"Sens!D{s_beta}"), "、WACC −1pt／＋1pt 時 ", _SG(f"Sens!D{s_wacc}"), "／", _SG(f"Sens!F{s_wacc}"),
       "；「", _E(f"Sens!A{s_w8}"), "」時 ", _SG(f"Sens!D{s_w8}"), "／", _SG(f"Sens!F{s_w8}"), "。"),
]
answers = [
    _F("加速器顆數放緩時盈餘還會成長嗎？答：只有順利情境會；平平與不如預期情境 FY2028 起都低於 FY2027。FY2027／FY2028／FY2029 每股盈餘：順利 ", T2(f"DCF!B{E27}"), "／", T2(f"DCF!B{E28}"), "／", T2(f"DCF!B{E29}"),
       "，平平（2028 年顆數 ×", _TX("um28_B", "0.00"), "）", T2(f"DCF!C{E27}"), "／", T2(f"DCF!C{E28}"), "／", T2(f"DCF!C{E29}"), "，不如預期（×", _TX("um28_C", "0.00"), "、另含毛利率下調）", T2(f"DCF!D{E27}"), "／", T2(f"DCF!D{E28}"), "／", T2(f"DCF!D{E29}"),
       "；不如預期情境 FY2028 比 FY2027 ", _SG(f"DCF!D{E28}/DCF!D{E27}-1"), "。情境顆數係數讀台積電模型成品，是假設。"),
    _F("市占與測試效率的風險有多大？答：以順利情境為基準（Sens 頁），SoC 市占 −5 個百分點使 FY2027／FY2028 每股盈餘 ", _SG(f"Sens!E{s_shm}"), "／", _SG(f"Sens!H{s_shm}"),
       "；平行測試讓每加權顆測試支出每年 −5%／−10%（假設，不在基準）使 FY2028 每股盈餘 ", _SG(f"Sens!H{s_par5}"), "／", _SG(f"Sens!H{s_par10}"), "。基準市占 ", _TX("sh_soc", "0.0%"),
       " 由 CY2026 三季實績＋第四季指引推得；三情境市占相同，與泰瑞達合計約 ", _TX("sh_soc+ter_sh", "0%"), "（兩個模型對齊）。"),
    _F("每股值多少？答：加權目標價約 ", T0(f"Val!B{vw}"), " 日圓，比現價 ", T0(f"Val!B{vpx}"), " ", _UP(f"Val!B{vup}"), "，投資建議", _E(f"Val!B{vrec}"),
       "。加權目標價＝DCF ", T0(f"Val!B{vd}"), " 與 Comparable 各占 ", _TX(W_, "0%"), "／", _TX(f"1-{W_}", "0%"), "；進加權的 Comparable 是相對倍數調整後的 ", T0(f"Val!B{vca}"),
       "（同業前瞻本益比中位數 ", _TX(f"Val!B{vm}", "0.0"), " 倍 × 相對倍數調整係數 ", _TX(f"Val!B{vk}", "0.00"), " × 12 個月後前瞻每股盈餘 ", T0(f"Val!B{vfe}"), "，上檔空間 ", _SG(f"Val!B{vca}/Val!B{vpx}-1"),
       "）。只看 Comparable 目標價（市場主流同業法，不做相對倍數調整）為 ", T0(f"Val!B{vc}"), "（上檔空間 ", _SG(f"Val!B{vuc}"), "），頁首橫幅中間格放這個值，用來對照市場主流的目標價。市場共識目標價 ",
       T0(f"Val!B{vcons}"), "。"),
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
obs.append(_r2pt(len(obs) + 1, True, ccy_fmt="#,##0", amt_fmt="#,##0.0", unit="（¥B）"))
rr = _RD.max_row + 2
_RD.cell(rr, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.7 新增，上方各列保留）").font = Font(bold=True); rr += 1
for t_ in [lead] + props + obs:
    _RD.cell(rr, 1, t_); rr += 1
rr += 1
_RD.cell(rr, 1, "命題回覆（HTML 用；依本模型計算回答開頭的命題）").font = Font(bold=True); rr += 1
for t_ in answers:
    _RD.cell(rr, 1, t_); rr += 1
rr += 1
_RD.cell(rr, 1, "HTML 橫幅附註用：Comparable 目標價（相對倍數調整後）的上檔空間（＝Val 相對倍數調整後 Comparable 目標價 ÷ 現價 − 1；進加權目標價的是該值，橫幅中間格則放未調整的只看 Comparable 目標價）")
_RD.cell(rr, 2, f"=Val!B{vca}/Val!B{vpx}-1").number_format = "0.0%"
_RD["A1"] = (str(_RD["A1"].value).replace(A1_FROM, "v0.7", 1) + "；v0.7（2026-11-05）：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數）＋HTML 新版面 v1.0（README 展示層與命題回覆）；"
             "Comparable、情境權重、DCF 權重 50% 與投資建議規則不變")
_RD.cell(_RD.max_row + 2, 1, "v0.7（2026-11-05）：(1) DCF 改為標準版（docs/plan/個股DCF標準規格.md v1.0；tools/fcff_dcf.py）：Val 0.1 節改為 FCFF＋WACC 摘要（列數不變）；新增 DCF 頁（三情境 FCFF 明細與檢查列；原 Val 0.1 節的情境 EPS 表移入，Comparable 讀此表，數值不變）；"
         "In 頁新增 M2 節（rf 日本 10 年期國債、Damodaran 全球半導體設備產業 β 重新加槓桿、ERP 5%＋日本 CRP、g＝MIN(3%, rf)、RONIC＝WACC、資本結構、折舊／資本支出／營運資金比例）；刪除 tp_r、tp_roe；Sens 頁目標價參數段改為標準案例。"
         "(2) HTML 新版面 v1.0：README 新增「展示層」「命題回覆」兩段（公式帶數字）。新舊目標價對照見本頁「v0.6 → v0.7 對照」列。")
# v0.7.1（2026-11-05）：β 改自算產業 β（JP 半導體設備同業中位數、Blume 調整；Andy 2026-11-05 22:55），其他模型不變
_RD["A1"] = str(_RD["A1"].value) + "；v0.7.1（2026-11-05）β 改自算產業 β（JP 半導體設備同業中位數、Blume 調整；Andy 2026-11-05 22:55），其他模型不變"
_RD.cell(_RD.max_row + 2, 1, "v0.7.1（2026-11-05）：β 由 Damodaran 全球產業表改為自算產業 β——JP 半導體設備同業 8 家（8035、6857、6146、6920、7735、6525、7729、6315）Yahoo Finance 月報酬 2021-11～2026-10 對 ^N225 迴歸、Hamada 去槓桿、現金修正後的中位數，Blume 調整 0.67β＋0.33，再依本公司 D/E 與稅率重新加槓桿（In 頁 beta）；Sens β 低／高改為中位數 × 0.8 再 Blume／中位數未調整。評價日 2026-12-31 不變，其他模型不變")
# 第二輪修正（2026-11-05；工作單 2026-11-05 23:20，Andy 23:16 定案）：共用模組 tools/fcff_dcf.py v2
_RD["A1"] = str(_RD["A1"].value) + "；v0.7.2（2026-11-05）第二輪修正：換用 tools/fcff_dcf.py v2——資產負債表更新到 2026-09-30（第 2 四半期決算短信），淨現金滾到評價日 2026-12-31（stub 期 FCFF − 已宣告中間配當）、β 敏感度改 β_u ± 0.3 重新加槓桿、Sens 新增「美元口徑折現」"
_RD.cell(_RD.max_row + 2, 1, "v0.7.2（2026-11-05）：第二輪修正（工作單 2026-11-05 23:20；Andy 2026-11-05 23:16 定案），換用共用模組 tools/fcff_dcf.py v2。(1) 資產負債表由 2026-06-30（stockanalysis）更新到 2026-09-30（公司第 2 四半期決算短信，2026-10-28；現金、投資有價證券、社債、租賃）；Stub 期：資產負債表日 2026-09-30 ≠ 評價日 2026-12-31，淨現金滾到評價日＝資產負債表淨現金與投資＋各情境 FY2026 FCFF × stub_frac − 已宣告中間配當（每股 49 日圓，2026-12-01 支付予定；之後無已宣告買回金額，不扣）；In 頁新增 bs_date、stub_frac、stub_div，Val 0.1 節多「＋Stub 期 FCFF」「淨現金滾到評價日」兩列（0.2 節以後位置不動）。(2) β：In 頁新增 beta_u（1.610）、beta_de、beta_du（0.3），beta＝beta_u 重新加槓桿；Sens β 低／高改為 β_u ∓ 0.3 各自重新加槓桿。(3) Sens 新增「美元口徑折現」：rf＝美國 10 年期 5.00%（In 頁 rf_us）、CRP 照基準、g＝MIN(3%, 5.00%)，其他不變；基準仍為當地利率＋固定匯率。(4) ke 說明格由模組參數提供；In 頁 M2 標題不寫版號。資本支出、折舊：PL 只有固定比率的自由現金流列（da_rev、cx_rev），沒有逐年擴產排程，維持占營收比例。展示層新增重點 5（stub 淨現金、美元口徑結果、終值占比是否超過 80%，公式帶數字）。PL、Comparable、情境權重不變。")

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
R3_PE = _r3_px(wb, "6857.T", "現價（2026-11-04 收盤）", "2026-10-23 收盤，Yahoo!ファイナンス")

_r3_fix(wb, "v0.7.3",
        "v0.7.3（2026-11-06）第三輪修正：重點 1 措辭更正、README 舊重點觀察列刪除、情境名稱統一、列名與 HTML 展示調整、現價統一為 2026-11-04 收盤",
        "v0.7.3（2026-11-06）：第三輪修正（合併前）。(1) 展示層重點 1：原寫「下檔全部來自 DCF：標準版股權成本 12.4% 遠高於舊法的 10%」，但舊法（折現率 10%）的 DCF 目標價也遠低於現價，下檔不是 ke 造成；"
        "改寫為三個情境的 DCF 價值都低於現價、ke 由 10% 改 12.4% 再把 DCF 目標價由舊法值壓低（公式帶數字）。(2) HTML 情境驅動表只取「情境驅動對照」節，不再混入其後的 Wattonomics 錨定節（原本出現全「—」的分隔列）。"
        "(3) Stub 期：資產負債表日 2026-09-30 → 評價日 2026-12-31 在 FY2026（2026-04～2027-03）內，DCF 第一年即 FY2026，維持「含 stub 期的會計年度 FY2026 FCFF × stub_frac」，說明字串改寫實際口徑。"
        "(4) README 舊「重點觀察」列（v0.3 前舊法數字）刪除。(5) 情境名稱統一為 情境 A（順利）／B（平平）／C（不如預期）。(6) Val「上檔空間級距」列名改「上檔空間級距（六級，供分組）」，註明投資建議依五級規則。"
        "(7) Sens「永續成長率 g ±1pt」在 g＋1pt 受 rf 上限時列名改「g −1pt／上限 rf」（公式判斷）。(8) 現價與 Comparable 同業前瞻 P/E 統一為 2026-11-04 收盤（同業 P/E＝原 P/E × 11-04 收盤 ÷ 原報價日收盤）。"
        "(9) HTML：DCF 彙總主表直接顯示「＋Stub 期 FCFF」「淨現金滾到評價日」；折現率主表直接顯示股權成本、稅後債務成本、WACC、永續成長率、RONIC，rf／β／ERP／CRP 與權益占資本摺疊；橫幅標示幣別（日圓）。模組 tools/fcff_dcf.py v2 不變。",
        stub_note="含 stub 期的會計年度 FY2026 FCFF × stub_frac",
        stub_frac_note="stub FCFF＝含 stub 期的會計年度（FY2026，2026-04～2027-03；DCF 第一年）FCFF × 本值（年度比例）",
        stub_pt='（含 stub 期的會計年度 FY2026 FCFF × "&TEXT(stub_frac,"0.000")&" 年）')
FD.yellow(IN)   # v0.7：M2 節判斷參數黃底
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
R4_PE = _px1105(wb, "6857.T", "v0.7.4")

# 三層協調 C4（規則 v1.4；tools/coord/）：對帳中年份並列兩讀數目標價（Coord 頁；快照 advantest/coord_alt.json）
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD  # noqa: E402
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR:
    COORD.stamp(wb, "v0.7", "v0.7.5", "2026-11-15")
    if not os.environ.get("ADV_OVERRIDE") and not os.environ.get("ADV_SNAP"):
        # v0.7.5（2026-11-15）：個股 HTML 版面規格 v1.3、三層協調 C0（含公司實績）與兩讀數（advantest/v075_post.py；只新增頁與列，既有數值格不變）
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import v075_post  # noqa: E402
        print(v075_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), SIL, _CR, PB))
# ---------------- v0.7.6（2026-11-16）：工作單 px1113——現價與同業報價改 2026-11-13 收盤（advantest/px1113_post.py；公式與模型假設不變）----------------
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import px1113_post  # noqa: E402
print(px1113_post.apply(wb))
# ---------------- v0.7.7（2026-11-21）：工作單 px1120——現價與同業報價改 2026-11-20 收盤（advantest/px1120_post.py；公式與模型假設不變）----------------
import px1120_post  # noqa: E402
print(px1120_post.apply(wb))
# v0.7.8（2026-12-07，Gemini G-A01 第 08 批）：版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev='v0.7.7', ver='v0.7.8', built="2026-12-07", note='更正（Gemini G-A01 第 08 批 A01-advantest-02、OBS-B08-01、SUG-B08-01）——(1) Val 頁 FY2024（2025-03 期）EPS 226.24 → 218.67：原值為 FY2024 決算短信 p. 2 參考欄的個別（日本基準）EPS，改連結 IFRS 基本 EPS（p. 1），Hist 頁 FY2024 核對差 −7.57 歸零；影響十年 P/E 表 2024 年底 P/E 與分位，不影響目標價；(2) 情境 B 顆數係數說明文字改讀 um28_B／um29_B（原寫死 ×0.8／0.85）；(3) 遠期 P/E 標籤的指引 EPS 改讀 g_eps（原寫死 7 月版 911.64）；同版修正（2026-12-07 獨立核對，規格 3a）：期間股利 dps_tgt 由現金流量表 2026-03 期實付 35,754 百萬日圓（跨兩年度）÷ 股數（約 50 日圓）改為 FY2025 年度股利總額 42,859 百萬日圓（每股 29＋30＝59 日圓；FY2025 決算短信 p.1）÷ 股數（約 59 日圓）。同版修正後以 12 月 4 日收盤計加權目標價 21,300.27 → 21,295.35，中立不變', short='FY2024 EPS 改連結口徑、情境 B 係數文字（Gemini G-A01 第 08 批）'))
print(_vn.apply(wb, prev='v0.7.8', ver='v0.7.9', built="2026-12-19", note='依 Gemini G-A01R2 第 07 批 A02-advantest-01 更正：債務 debt_v 由社債帳面 89.486 改為可轉換公司債面額 100.0（十億日圓；DCF 規格 §3a 可轉債以面額計）；另 README 兩讀數評等文字改依 Coord 頁判斷相同或不同（A02-advantest-02）'))
# ---------------- v0.8（2026-12-25）：算力線個股檢查修正——同業前瞻本益比改用共用表「未來 12 個月共識 EPS」（錨點＝2026-11-20 收盤 ÷ EPS；每週換價照 px_inputs.json 滾動）----------------
V08_NOTE = '算力線個股檢查修正。(1) 上游換成設備市場 v0.2 與 2029 年保守顆數係數 0.512；(2) 五家同業中四家改用財報後的未來 12 個月共識 EPS（原用 2026 年度或上修前的值），中位數 23.8 → 21.9 倍，由 Disco 決定、科磊幾乎同值；Lasertec 查不到財報後共識、沿用舊值並註明（最高值，不影響中位數）；(3) FY2027 最後一季的 SoC 市場改讀情境 A 的共同前提（2028 年 1～3 月的機台在 2027 年就決定），基準 FY2027 SoC 營收約 1,494 → 1,620 十億日圓，比公司下半年指引年化 1,524 高約 6%；(4) 保守情境市占不再下滑（原 FY2028 61%、FY2029 56%），與 Teradyne 模型對齊，兩家合計三情境都約 98%；(5) 共識前瞻 EPS 913 → 1,289；(6) 新增 SoC 營收乘數敏感度、份額合計核對，改掉過期來源字樣；(7) 記憶體測試機「不隨 HBM」那一半在樂觀、基準改讀顆數調整前的 DRAM 設備支出，不再重複扣一次 HBM 折減；(8) 保守情境 FY2028 起計入美國出口管制法案：中國營收（占 18.9%）折損 40%（20–60%，Assumed；法案待總統簽署，適用機台與寬限期沒有查證到條文），樂觀與基準不計入；(9) 同業法的目標時點由股價日＋12 個月自動算。以 12 月 23 日收盤計加權目標價 20,386 → 19,637，中立 → 放空；離中立界線不到 4%，兩個評等都站得住'
V08_PEERS = {'TER': (204.779999, 12.1493, 'stockanalysis，2026 年 11 月 24 日，第三季財報後；本年度與下年度按剩餘月數加權'), '8035.T': (8309.0, 479.474, 'Yahoo Finance，2026 年 11 月 17 日，財報後；本年度與下年度按剩餘月數加權'), '6146.T': (41350.0, 2064.3403, 'Yahoo Finance，2026 年 11 月 17 日，財報後；本年度與下年度按剩餘月數加權'), 'KLAC': (126.870003, 6.4013, 'stockanalysis，2026 年 11 月 9 日，第三季財報後；本年度與下年度按剩餘月數加權')}   # 代號 -> (11-20 收盤, 未來 12 個月 EPS, 出處)
V08_STALE = {'6920.T': 'EPS 約 1,118 日圓（stockanalysis，2026 年 10 月 23 日，早於 10 月 30 日財報）；沒查到財報後共識'}   # 查不到財報後共識，維持舊 EPS
def _v08_peers(wb):
    V_ = wb["Val"]; h = next(r for r in range(1, V_.max_row + 1) if str(V_.cell(r, 1).value or "").startswith("0.2 Comparable")); n = 0
    for r in range(h + 2, h + 16):
        t = V_.cell(r, 2).value
        if str(V_.cell(r, 1).value or "").startswith("同業前瞻 P/E 中位數"): break
        if t in V08_PEERS:
            c, e, s = V08_PEERS[t]; V_.cell(r, 3).value = round(c / e, 6); V_.cell(r, 5).value = f"收盤 ÷ 未來 12 個月共識 EPS {e:,.2f}（{s}）"; V_.cell(r, 6).value = "Interested-party（共識）"; n += 1
        elif t in V08_STALE:
            V_.cell(r, 5).value = "財報前舊值：" + V08_STALE[t]; n += 1
    assert n == len(V08_PEERS) + len(V08_STALE), n
    return f"v0.8：同業 EPS 換共用表 {len(V08_PEERS)} 家，沿用舊值 {len(V08_STALE)} 家"
print(_v08_peers(wb))
print(_vn.apply(wb, prev='v0.7.9', ver='v0.8', built='2026-12-25', note=V08_NOTE, short='同業倍數換財報後共識；FY2027 SoC 依公司下半年速度修正；保守情境市占與 Teradyne 模型對齊'))
for _r in range(4, wb["In"].max_row + 1):   # 目標時點與權重的顯示格式
    if wb["In"].cell(_r, 1).value in ("px_d", "tgt_d"): wb["In"].cell(_r, 5).number_format = "yyyy-mm-dd"
    elif wb["In"].cell(_r, 1).value in ("ntm_a", "ntm_b", "ntm_c", "cn_sh", "cn_cutC", "cn_cutAB"): wb["In"].cell(_r, 5).number_format = "0.0%"
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "advantest")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
