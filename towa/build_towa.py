# TOWA（6315.T）收支與估值模型 v0.1（AI 半導體 Project 步驟 5：設備與材料——日本後段設備，封膠）
# 用法：python3 towa/build_towa.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度 4 月到隔年 3 月：FY2025＝2025-04～2026-03（公司「2026年3月期」）。金額：十億日圓（¥B）。
# 結構比照 disco/build_disco.py：README、In、Q、Hist、PL、Val、Recon、Sens、Sources。
# 情境與行業一致（Andy 2026-10-25 13:13）：A／B／C 讀同字母的上游情境（HBM 位元：skhynix Mkt；CoWoS：tsmc 顆數係數＝markets/memory SCEN_UNITS；
# 設備支出：markets/equipment Mkt 頁 A／B／C）；公司特有變數（份額流失、增量利潤率調整）A 最有利、C 最不利。
import sys, os, glob, json
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "markets", "memory"))
import market as MEM
sys.path.insert(0, os.path.join(ROOT, "tools"))
import cycle_position as CP
import fcff_dcf as FD   # v0.3（2026-11-05）：標準版 DCF（無槓桿自由現金流 FCFF＋WACC）共用模組（docs/plan/個股DCF標準規格.md）

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
# v0.3.9（Gemini G-A01 第 08 批 OBS-B08-01）：情境 B 顆數係數說明文字改讀 um28_B／um29_B
UMT = lambda t, s="B": '="' + t.replace('"', '""').replace("{28}", f'"&TEXT(um28_{s},"0.00")&"').replace("{29}", f'"&TEXT(um29_{s},"0.00")&"') + '"'
KEY = PatternFill("solid", fgColor="FFF2CC"); FADE = PatternFill("solid", fgColor="E7E6E6")
wb = openpyxl.Workbook()
def hdr(ws, row, labels):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
SC = ("A", "B", "C")
SCN = {"A": "順利", "B": "平平", "C": "不如預期"}
def defname(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

# ---------------- 讀入其他模型的成品（唯讀；不修改它們） ----------------
def only(pattern):
    fs = glob.glob(os.path.join(ROOT, pattern))
    assert len(fs) == 1, (pattern, fs)
    return fs[0]
TSMC_F = only("tsmc/dist/*.xlsx"); SKH_F = only("skhynix/dist/*.xlsx"); EQ_F = only("markets/equipment/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)

ws_ = openpyxl.load_workbook(SKH_F, data_only=True)["Mkt"]
SHIP = {}
for r in ws_.iter_rows():
    lab = str(r[0].value or "")
    if lab.startswith("出貨＝MIN"):
        SHIP[lab[-2]] = ([r[2 + j].value for j in range(5)], f"{rel(SKH_F)}｜Mkt!C{r[0].row}:G{r[0].row}")
assert sorted(SHIP) == ["A", "B", "C"] and all(v is not None for s_ in SHIP for v in SHIP[s_][0])

wbt = openpyxl.load_workbook(TSMC_F, data_only=True)
COW = None
for r in wbt["CoWoS"].iter_rows():
    if r[0].value == "需求合計":
        COW = ([r[1 + j].value for j in range(4)], f"{rel(TSMC_F)}｜CoWoS!B{r[0].row}:E{r[0].row}")
assert COW and all(v is not None for v in COW[0])
UMSRC = {}
for r in wbt["In"].iter_rows(min_row=4):   # 台積電情境顆數係數必須等於 markets/memory 的 SCEN_UNITS（單一來源）
    k = r[0].value
    if k and k[:4] in ("um28", "um29"):
        assert abs(r[4].value - MEM.SCEN_UNITS[k[-1]][0 if k[:4] == "um28" else 1]) < 1e-12, k
        UMSRC[k] = f"{rel(TSMC_F)}｜In!E{r[0].row}"
assert len(UMSRC) == 6

ws_ = openpyxl.load_workbook(EQ_F, data_only=True)["Mkt"]
PKG = None; EQT = {}; EQAI = {}; sc_ = None
for r in ws_.iter_rows(min_row=4, max_row=40):
    a = r[0].value
    if isinstance(a, str) and a.startswith("情境 ") and len(a.strip()) == 4:
        sc_ = a.strip()[-1]; continue
    if sc_ and a == "設備總額" and sc_ not in EQT:
        EQT[sc_] = ([r[2 + j].value for j in range(5)], f"{rel(EQ_F)}｜Mkt!C{r[0].row}:G{r[0].row}")
    if sc_ and isinstance(a, str) and a.strip() == "AI 相關設備" and sc_ not in EQAI:
        EQAI[sc_] = ([r[2 + j].value for j in range(5)], f"{rel(EQ_F)}｜Mkt!C{r[0].row}:G{r[0].row}")
for r in ws_.iter_rows():
    if r[0].value == "SEMI 組裝與封裝設備":
        PKG = ([r[2 + j].value for j in range(5)], f"{rel(EQ_F)}｜Mkt!C{r[0].row}:G{r[0].row}")
assert PKG and sorted(EQT) == list(SC) and sorted(EQAI) == list(SC)
PEAK, PEAK_SRC = CP.peak_years(ROOT)
sys.path.insert(0, os.path.join(ROOT, "siliconomics")); import reader as SIL   # v0.3.5：三層協調 C4 另一側讀數建置（SIL.COORD_ALT）在主引擎使用，故提前讀入

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。金額：十億日圓（¥B）；HBM 位元：EB；CoWoS：千片；設備市場：十億美元。每個輸入附標記與來源；找不到者寫「未找到」，公司未揭露者寫「公司不揭露」"
IN["A2"] = "標記：Verified（公司文件、交易所資料）／Interested-party（寫明是誰、立場）／Analogy（寫明對照與差異）／Assumed（一律給低／高區間）／Derived（寫明換算）。SemiAnalysis 未使用。公司原文（JPX 決算短信 iXBRL、towajapan.co.jp 說明資料 PDF）以網頁擷取工具讀取；圖表數字擷取錯位處未採用，待人工複核"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
FR26 = "公司 2026年3月期 決算短信（2026-04-22 登錄，JPX iXBRL 081220260422508001）"
FR27Q1 = "公司 2027年3月期 第1四半期 決算短信（2026-08-06，JPX iXBRL 081220260702586673）"
PR26 = "公司 2026年3月期 決算說明資料（2026-05，2025FY_end_presentation.pdf）"
PR26H1 = "公司 2026年3月期 第2四半期 決算說明會資料（2025-11-07）"
MATSUI = "松井證券 決算情報（finance.matsui.co.jp/stock/6315/settlement）"
# v0.3.6（2026-11-15）：滾入 FY2026 第二季（上半）決算。主來源＝公司決算短信 PDF 原文（主 session 以內建瀏覽器自文字層解析；p.1 通期予想、p.4–5 中間連結貸借対照表、p.6 損益計算書）；資料商值降為交叉核對
FR27Q2 = "公司 2027年3月期 第2四半期（中間期）決算短信（2026-11-06；https://www.towajapan.co.jp/jp/wp-content/uploads/sites/2/2026/11/2026FY_secondquarter_annual.pdf）"
TQ2BS = FR27Q2 + " p.4–5 中間連結貸借対照表（千円）"
TQ2PL = FR27Q2 + " p.6 中間連結損益計算書（千円）"
TQ2FC = FR27Q2 + " p.1 通期業績予想（2026-11-06 修正；p.1 無文字層，畫面目視核對）"
MDJ = "MoneyDJ（科技新報轉載 2026-11-09，finance.technews.tw/2026/11/09/towa-raises-financial-forecast/；引公司第二季說明資料）"
EDB = "edinetdb（edinetdb.jp/company/E01708/earnings/FY2027-Q2，2026-11-06 決算短信摘要）"
V036_NOTE = ("v0.3.6（2026-11-15）：滾入 FY2026 第二季（上半，2026-04～09）決算（2026-11-06 公布；主來源＝公司決算短信 PDF 原文 p.1／p.4–6，edinetdb、松井證券、MoneyDJ 轉載值交叉核對一致）。輸入：上半實績 營收 33.718、營業利益 5.688、淨利 3.833 十億日圓、EPS 51.08；全年指引上修 營收 64.0 → 71.0、營業利益 10.24 → 13.15、淨利 7.0 → 9.0、EPS 93.30 → 119.95；受注 第一季 21.81、上半 54.78（創新高）；期末股利預想 ¥24 → ¥30。FY2026 錨點改為上半實績＋下半指引（下半＝全年指引 − 上半；g_anc 只作用於下半）；近 12 月 EPS 改為 FY25 Q3–Q4＋FY26 上半（87.65）。資產負債表日 06-30 → 09-30（決算短信 p.4–5）：現金及び預金 32.148、借入金 19.06（短借 14.0＋1年內長借 1.78＋長借 3.28）、投資 13.962（投資その他の資產「その他」，含投資有価証券、未別掲）、租賃 1.192（未單列，以リース資産純額代理）；淨現金與投資 22.4 → 25.9。公式架構不變。結果（v0.3.5 → v0.3.6）：加權目標價 1,166 → 1,437 日圓，上檔空間 −37.9% → −23.4%，評等 放空 → 中立；DCF 1,221 → 1,455（情境 A／B／C 1,424／1,152／1,088 → 1,724／1,374／1,252）；Comparable（相對倍數調整後）1,111 → 1,420、未調整 1,549 → 1,979；12 個月後前瞻 EPS 86.7 → 110.8。另一側讀數 1,145（放空）→ 1,416（−24.6%，中立），兩讀數評等相同。")

sec("A. FY2025 實績（2025-04～2026-03）與事業別營收（校準錨）")
inp("a25_rev", "營收 FY2025", "¥B", None, 54.365, None, "Verified", FR26 + "：54,365 百萬日圓（+1.7%）", MATSUI + "：54,365")
inp("a25_gp", "毛利 FY2025", "¥B", None, 18.372, None, "Verified", "kabutore 財務分析（轉載公司損益表）：売上総利益 18,371,561 千日圓（毛利率 33.8%）", "edinetdb（2026-10-24 讀取）：毛利率 33.8%。決算短信摘要頁未列毛利")
inp("a25_oi", "營業利益 FY2025", "¥B", None, 6.917, None, "Verified", FR26 + "：6,917（−22.1%；營益率 12.7%）", MATSUI + "：6,917")
inp("a25_ni", "淨利（歸屬母公司）FY2025", "¥B", None, 4.593, None, "Verified", FR26 + "：4,593（−43.4%）", MATSUI + "：4,593")
inp("a25_eps", "基本 EPS FY2025", "¥", None, 61.22, None, "Verified", FR26 + "：61.22", MATSUI + "：61.22")
inp("seg_semi", "半導體事業營收 FY2025", "¥B", None, 40.39, None, "Verified", PR26 + "：403.9 億日圓（+2.2%）", "tousaiblog（2026-05-12）：403.9")
inp("seg_mold", "　其中：封膠設備與模具（モールディング装置・金型）", "¥B", None, 36.46, None, "Verified", PR26 + "：364.6 億日圓（擷取文字；版面待複核）", "第二來源：未找到。設備與模具未分開揭露（公司不揭露）")
inp("seg_osemi", "　其中：其他半導體（切割 singulation 等）", "¥B", None, "=seg_semi-seg_mold", None, "Derived", "403.9 − 364.6 ＝ 39.3", "公司：記憶體投資使切割設備大增（tousaiblog 摘要，無金額）")
inp("seg_new", "新事業營收 FY2025（含 TSS：售後、翻新、二手機、零件）", "¥B", None, 9.47, None, "Verified", PR26 + "：94.7 億日圓（+0.6%）", "tousaiblog：94.7")
inp("seg_med", "醫療器材事業營收 FY2025（BANDIC，精密塑膠成形品）", "¥B", None, 2.48, None, "Verified", PR26 + "：24.8 億日圓（+9.9%）", "tousaiblog：24.8")
inp("seg_las", "雷射事業營收 FY2025", "¥B", None, 2.00, None, "Verified", PR26 + "：20.0 億日圓（−11.0%）", "tousaiblog：20.0")
inp("seg_adj", "事業合計與營收的差額（取整與調整）", "¥B", None, "=a25_rev-seg_semi-seg_new-seg_med-seg_las", None, "Derived", "營收 − 四事業合計", "FY2025 以後設為 0")
inp("ord_25", "受注高 FY2025", "¥B", None, 59.56, None, "Verified", PR26 + "：595.6 億日圓（+25.6%，史上第二高）", "tousaiblog：595.6")
inp("bl_25", "受注殘高 2026-03 末", "¥B", None, 30.14, None, "Verified", PR26 + "：301.4 億日圓", "2025-09 末 267.4（" + PR26H1 + "）")
inp("sh", "TOWA 封膠設備全球市占（2024 年，TechInsights）", "%", 0.60, 0.648, 0.70, "Interested-party", PR26H1 + " 第 14 頁、" + PR26 + "：TechInsights 數據，世界市占 No.1；圓餅最大塊 64.8%（標籤 A–D 未明示哪塊是公司）", "本專案候選表：市占約 2/3（markets/invest_map universe，非獨立來源）。只透過「市占流失」進入模型；FY2025 水準已含在校準中")

sec("B. AI 錨點（校準用；公司不揭露 AI 或 HBM 金額）")
inp("ai_25", "FY2025 AI 相關封膠設備與模具營收（HBM＋CoWoS 等 2.5D／晶圓級）", "¥B", 7.0, 10.0, 13.0, "Assumed", "公司不揭露。推估：說明資料圓餅「移轉成形 59%／壓縮成形 41%」（標籤對應未確認）× 封膠 36.5 ≈ 壓縮成形 15.0；AI（HBM、AI 加速器、先進封裝）約占壓縮成形三分之二 → 約 10.0（約占營收 18%）", "第二來源：未找到。公司說法（Interested-party）：壓縮成形占比上升改善組合；AI／資料中心帶動第二季後的接單。低／高 ±30%")
inp("w_hbm", "AI 相關中 HBM 比重 FY2025（其餘為 CoWoS 等 2.5D／晶圓級封膠）", "%", 0.35, 0.50, 0.65, "Assumed", PR26H1 + "：HBM 封膠設備（含同業）累計約 30 台，數年內需再增 30–45 台；已取得 HBM4 客戶認證", "比重未找到；取一半。HBM 與 CoWoS 的成長形狀不同，Sens 列 35%／65%")

sec("C. HBM 封膠需求（skhynix 成品 Mkt 頁，情境 A／B／C 各一列；唯讀）")
for s in SC:
    for j, y in enumerate((25, 26, 27, 28, 29)):
        inp(f"hs{s}_{y}", f"HBM 出貨位元 20{y}（EB；{s}）", "EB", None, SHIP[s][0][j], None, "Derived", SHIP[s][1], "markets/memory：出貨＝MIN(需求 × 情境顆數係數, 供給)；2028–29 隨同字母情境" if j == 0 else "同上")
for y, (lo, b, hi) in zip((25, 26, 27, 28, 29), ((22, 24, 24), (24, 24, 26), (24, 26, 28), (24, 28, 32), (26, 30, 32))):
    inp(f"den_{y}", f"DRAM 核心晶粒容量（組合平均）20{y}", "Gb／顆", lo, b, hi, "Assumed", "沿用 disco/ 的假設（JEDEC HBM4：24Gb 或 32Gb 晶粒，TrendForce 2025-04-28）", "組合比例未找到" if y == 25 else "同上")
for y, (lo, b, hi) in zip((25, 26, 27, 28, 29), ((8, 10, 12), (10, 12, 12), (12, 12.5, 14), (12, 14, 16), (12, 15, 16))):
    inp(f"stk_{y}", f"HBM 平均堆疊層數 20{y}", "層", lo, b, hi, "Assumed", "沿用 disco/ 的假設（JEDEC HBM4：4／8／12／16 層）", "封膠以「堆疊」為單位：每個 HBM 堆疊封一次；層數愈高、同位元的堆疊數愈少" if y == 25 else "同上")
inp("dlt", "已裝機封膠產能每年汰換／升級比例（新機需求＝下一年產能增量＋汰換）", "%/年", 0.05, 0.10, 0.15, "Assumed", "公司：高性能化的汰換需求（" + PR26H1 + "，無數字）", "與校準係數一起只能識別乘積的形狀；Sens 列 5%／15%")
inp("g_tail", "CY2030–31 HBM 堆疊數與 CoWoS 片數年增（上游只到 2029；三情境同值）", "%", 0.0, 0.10, 0.20, "Assumed", "無：上游只到 2029；設備比產能早一年買，FY2029 需要 CY2030–31", "三情境同值，不自訂行業路徑")

sec("D. CoWoS 等 2.5D 封膠需求：台積電模型 CoWoS 需求（唯讀）")
inp("cw_25", "CoWoS 需求 CY2025", "千片", 600, 670, 700, "Interested-party", "36Kr／半導體產業縱橫（2025-12-04）：2025 全球 CoWoS 需求約 67 萬片（disco/ 同值）", "TrendForce 月產能 2024 年底 3.5–4 萬、2025 年底 7.5–8 萬（Derived 年均約 66 萬）")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"cw_{y}", f"CoWoS 需求 CY20{y}（台積電模型，情境 A 顆數）", "千片", None, COW[0][j], None, "Derived", COW[1], "B、C 的 2028–29 乘以同字母情境顆數係數（下列 um）" if j == 0 else "同上")
for s in SC:
    for n, y in enumerate((28, 29)):
        inp(f"um{y}_{s}", f"情境 {s}：20{y} 顆數 ÷ 基準（CoWoS 片數同比例）", "x", None, MEM.SCEN_UNITS[s][n], None, "Derived", UMSRC[f"um{y}_{s}"], "markets/memory SCEN_UNITS（單一來源；建置時檢查與台積電 In 頁相同）" if (s == "A" and y == 28) else "同上")

sec("E. 非 AI 後段需求：SEMI 組裝與封裝設備 × 同字母情境的非 AI 設備比例（markets/equipment，唯讀）")
for j, y in enumerate((25, 26, 27, 28, 29)):
    inp(f"pk_{y}", f"SEMI 組裝與封裝設備 CY20{y}（情境 A 路徑）", "US$B", None, PKG[0][j], None, "Derived", PKG[1], "markets/equipment（SEMI 預測；2027 幾何內插）" if j == 0 else "同上")
for s in SC:
    for j, y in enumerate((25, 26, 27, 28, 29)):
        inp(f"eqt{s}_{y}", f"設備總額 CY20{y}（情境 {s}）", "US$B", None, EQT[s][0][j], None, "Derived", EQT[s][1], "markets/equipment Mkt 頁「設備總額」" if j == 0 else "同上")
    for j, y in enumerate((25, 26, 27, 28, 29)):
        inp(f"eqa{s}_{y}", f"AI 相關設備 CY20{y}（情境 {s}）", "US$B", None, EQAI[s][0][j], None, "Derived", EQAI[s][1], "非 AI 設備＝設備總額 − AI 相關設備；情境 s 的封裝設備＝SEMI 封裝 ×（非 AI 設備 s ÷ 非 AI 設備 A）" if j == 0 else "同上")
inp("g_pk_tail", "CY2030 非 AI 封裝設備與設備總額年增（上游只到 2029；三情境同值）", "%", 0.0, 0.05, 0.10, "Assumed", "無：上游只到 2029", "三情境同值")

sec("F. 其他事業（Analogy：公司自己的歷史與計畫）")
inp("g_tss", "新事業（TSS 售後等）年增", "%", 0.0, 0.03, 0.06, "Analogy", "FY2025 +0.6%、公司 FY2026 計畫 +3.1%（" + PR26 + "）", "售後隨裝機量，但含二手機與翻新（波動大）")
inp("g_med", "醫療器材事業年增", "%", 0.0, 0.03, 0.06, "Analogy", "FY2025 +9.9%、公司 FY2026 計畫 +2.5%", "與半導體循環無關")

sec("G. 公司特有變數（隨情境；方向：A 最有利、C 最不利）")
for s, (lo, b, hi) in zip(SC, ((0.0, 0.0, 0.03), (0.0, 0.03, 0.06), (0.04, 0.08, 0.12))):
    inp(f"shl_{s}", f"情境 {s}：FY2029 AI 封膠市占流失（相對 2025，線性；pt）", "pt", lo, b, hi, "Assumed", "競爭：ASMPT、Yamada（Apic Yamada）、韓國與中國本土廠的壓縮成形機；公司稱 HBM 客戶基礎擴大（Interested-party）" if s == "A" else ("B：小幅流失" if s == "B" else "C：HBM／CoWoS 降速時價格競爭加劇"), "只作用在 AI 封膠（校準已含 FY2025 水準）")
for s, (lo, b, hi) in zip(SC, ((0.01, 0.03, 0.05), (-0.02, 0.0, 0.02), (-0.08, -0.05, -0.02))):
    inp(f"ima_{s}", f"情境 {s}：增量營益率調整（相對 Hist 迴歸斜率；pt）", "pt", lo, b, hi, "Assumed", "A：壓縮成形占比上升、首台成本不再（公司說法）" if s == "A" else ("B：迴歸斜率" if s == "B" else "C：低毛利案件與首台成本延續（FY2025 營益率 12.7% 的原因）"), "增量營益率＝營業利益變動 ÷ 營收變動")

sec("H. 利潤率（由 Hist 頁 FY2016–FY2025 推得，不寫死）")
inp("im", "增量營益率（營業利益 ＝ 截距 ＋ 斜率 × 營收 的斜率）", "x", "=SLOPE(Hist!E6:E15,Hist!B6:B15)-0.05", "=SLOPE(Hist!E6:E15,Hist!B6:B15)", "=SLOPE(Hist!E6:E15,Hist!B6:B15)+0.05", "Derived", "Hist 頁 10 年（FY2016–FY2025）最小平方法；低／高 ±5pt（Assumed）", "FY2027 起：營業利益＝FY2026 錨點營業利益＋（斜率＋情境調整）×（營收 − FY2026 營收）")
inp("nioi", "淨利 ÷ 營業利益（FY2027 起）", "x", 0.65, "=g26_ni/g26_oi", 0.72, "Derived", "基準＝公司 FY2026 指引 7,000 ÷ 10,240 ＝ 0.684", "FY2025 0.664（4,593 ÷ 6,917）；FY2024 0.915（含特別利益）；低 0.65、高 0.72（Assumed）")
inp("shares", "加權平均股數", "百萬股", None, 75.029892, None, "Verified", FR27Q1 + "：第一季期中平均 75,029,892 股（不含 J-ESOP 信託持股）", "FY2025 平均 75,020,506（" + FR26 + "）")

sec("I. FY2026 實績、公司指引與對帳參考")
inp("q1_rev", "FY2026 第一季營收（2026-04～06）", "¥B", None, 16.183, None, "Verified", FR27Q1 + "：16,183（+100.3%）", MATSUI + "：16,183")
inp("q1_oi", "FY2026 第一季營業利益", "¥B", None, 2.212, None, "Verified", FR27Q1 + "：2,212（前年同期 −581）", MATSUI)
inp("q1_ni", "FY2026 第一季淨利", "¥B", None, 1.657, None, "Verified", FR27Q1 + "：1,657", MATSUI)
inp("q1_eps", "FY2026 第一季 EPS", "¥", None, 22.09, None, "Verified", FR27Q1 + "：22.09", MATSUI)
inp("h1_rev", "FY2026 上半營收實績（2026-04～09）", "¥B", None, 33.718, None, "Verified", TQ2PL + "：売上高 33,717,759（前年同期 23,449,896）", "交叉核對：" + MATSUI + " 33,717（單季 17,534）；" + EDB + " 同值")
inp("h1_oi", "FY2026 上半營業利益實績", "¥B", None, 5.688, None, "Verified", TQ2PL + "：営業利益 5,687,535（前年同期 2,493,577；売上総利益 11,988,788、販管費 6,301,253）", "交叉核對：" + MATSUI + " 5,687（單季 3,475）；株式新聞 Traders 2026-11-09 56.9 億")
inp("h1_ni", "FY2026 上半淨利實績（歸屬母公司）", "¥B", None, 3.833, None, "Verified", TQ2PL + "：親会社株主に帰属する中間純利益 3,832,934（経常利益 5,280,472）", "交叉核對：" + MATSUI + " 3,832（單季 2,175）")
inp("h1_eps", "FY2026 上半 EPS 實績", "¥", None, 51.08, None, "Verified", FR27Q2 + " p.1 摘要：1株当たり中間純利益 51.08", "交叉核對：" + MATSUI + " 51.08（單季 28.99）；" + EDB)
inp("h1g_rev", "公司原指引：FY2026 上半營收（2026-05 公布；已被實績取代）", "¥B", None, 32.0, None, "Interested-party", FR27Q1 + "：32,000（未修正）", FR26 + " 同值；上半實績 33.717 超出 5.4%")
inp("h1g_oi", "公司原指引：FY2026 上半營業利益（已被實績取代）", "¥B", None, 5.12, None, "Interested-party", FR27Q1 + "：5,120", "同上；上半實績 5.687 超出 11.1%")
inp("g26_rev", "公司指引：FY2026 營收（2026-11-06 上修）", "¥B", None, 71.0, None, "Interested-party", TQ2FC + "：売上高 71,000 百萬円（修正前 64,000）", "交叉核對：" + MDJ + " 640 → 710 億；" + EDB)
inp("g26_oi", "公司指引：FY2026 營業利益（2026-11-06 上修）", "¥B", None, 13.15, None, "Interested-party", TQ2FC + "：営業利益 13,150（修正前 10,240；營益率 18.5%）", "交叉核對：" + MDJ + " 102.4 → 131.5 億；Traders 同值")
inp("g26_ni", "公司指引：FY2026 淨利（2026-11-06 上修）", "¥B", None, 9.0, None, "Interested-party", TQ2FC + "：当期純利益 9,000（修正前 7,000）；経常利益 12,750（修正前 10,240）", "交叉核對：" + MDJ + " 70 → 90 億；松井證券新聞 2026-11-06 経常 102 → 127 億")
inp("g26_eps", "公司指引：FY2026 EPS（2026-11-06 上修）", "¥", None, 119.95, None, "Interested-party", TQ2FC + "：1株当たり当期純利益 119.95 円（修正前 93.30）", "交叉核對：" + EDB + " 119.95")
inp("g26o_rev", "公司原指引：FY2026 營收（2026-05 公布、08-06 未修正；已被 11-06 上修取代）", "¥B", None, 64.0, None, "Interested-party", FR27Q1 + "：64,000", PR26 + "：640.0 億日圓")
inp("g26o_oi", "公司原指引：FY2026 營業利益（已被 11-06 上修取代）", "¥B", None, 10.24, None, "Interested-party", FR27Q1 + "：10,240（營益率 16.0%）；淨利 7,000、EPS 93.30", PR26)
inp("h2g_rev", "公司指引隱含：FY2026 下半營收（＝全年指引 − 上半實績）", "¥B", None, "=g26_rev-h1_rev", None, "Derived", "71.0 − 33.718 ＝ 37.282", "公司未單獨公布下半指引")
inp("h2g_oi", "公司指引隱含：FY2026 下半營業利益", "¥B", None, "=g26_oi-h1_oi", None, "Derived", "13.15 − 5.688 ＝ 7.462（下半營益率 20.0%）", "")
inp("h2g_ni", "公司指引隱含：FY2026 下半淨利", "¥B", None, "=g26_ni-h1_ni", None, "Derived", "9.0 − 3.833 ＝ 5.167", "")
inp("ord_26q1", "受注高 FY2026 第一季（2026-04～06）", "¥B", None, 21.81, None, "Verified", MDJ + "：4–6 月 218.1 億日圓", "上半 547.8 − 第二季 329.7 ＝ 218.1（一致）")
inp("ord_26h1", "受注高 FY2026 上半（2026-04～09）", "¥B", None, 54.78, None, "Verified", MDJ + "：上半 547.8 億日圓（+118.8%，創新高）；第二季 329.7（+125.8%，單季新高）", "與 FY2025 上半 250.3 的年增率交叉核對一致；公司說明資料原文未讀到")
inp("g26_semi", "公司計畫：FY2026 半導體事業營收", "¥B", None, 48.43, None, "Interested-party", PR26 + "：484.3（+19.9%）", "醫療 25.5、新事業 97.7、雷射 32.5（+61.9%）")
inp("g26_las", "公司計畫：FY2026 雷射事業營收", "¥B", None, 3.25, None, "Interested-party", PR26 + "：32.5", "")
inp("g_anc", "FY2026 錨點：下半公司指引的調整（v0.3.6 起只作用於下半；上半為實績）", "%", -0.05, 0.0, 0.08, "Assumed", "基準＝公司下半指引（全年 2026-11-06 上修後 − 上半實績）；上半營收、營業利益已超出原上半指引 5.4%、11.1%", "高 +8%、低 −5%：區間沿用 v0.3.5（原作用於全年）；低案參考 FY2025 第三季記憶體投資延後下修的前例")
inp("cons_rev26", "共識營收 FY2026（2027年3月期）", "¥B", 65.3, 69.3, 74.3, "Interested-party", "stockanalysis.com（S&P Global，6 位分析師，2026-09-17 更新）：平均 69.3、區間 65.3–74.3", "第二來源：未找到")
inp("cons_oi26", "共識營業利益 FY2026", "¥B", None, 12.25, None, "Interested-party", "stockanalysis.com（同上）：12.25", "")
inp("cons_ni26", "共識淨利 FY2026", "¥B", None, 8.70, None, "Interested-party", "stockanalysis.com（同上）：8.70 → EPS 約 116（÷ 75.03 百萬股，Derived）", "共識 EPS：stockanalysis 未顯示（付費）")
for s in SC:
    inp(f"pk_{s}", f"情境 {s}：設備市場見頂年度（日曆年；循環位置規則用）", "年", None, PEAK[s], None, "Derived", PEAK_SRC[s], "設備股共用規則（tools/cycle_position.py）" if s == "A" else "同上")
inp("px", "股價（2026-11-04 收盤）", "¥", None, 2097, None, "Verified", "Yahoo Finance 日線收盤 2026-11-04（第三輪修正統一價格日）", "v0.3.2 為 2026-10-23 收盤 1,968（株探 日足）")
inp("sa_fpe", "遠期 P/E（stockanalysis，2026-09-25）", "x", None, 17.54, None, "Interested-party", "stockanalysis.com statistics（股價 2,193）", "")
inp("sa_ttm", "TTM P/E（stockanalysis，2026-09-25）", "x", None, 24.07, None, "Interested-party", "stockanalysis.com（TTM EPS 90.36）", "")
sec("J. 目標價情境權重（Val 頁「0. 目標價」用；Andy 可改）")
for s_, w_ in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s_}", f"目標價情境權重 {s_}", "%", None, w_, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%")
# v0.4.0（2026-12-25）：在手訂單、接單與公司對次年營收的說法入模（推導在 Ord 頁）
GNET = "GNC（global-net.co.jp/archives/14226）轉述公司第二季資料"
CALL = "公司 2026-11-06 第二季法說會（gloom.sh/stocks/6315:jpx/transcripts/q2-2027 逐字稿；第三方整理，非公司發布）"
sec("K. 次年營收：在手訂單、接單與公司說法（v0.4.0；推導在 Ord 頁）")
inp("bl_26h1", "受注殘高（在手訂單）2026-09 末", "¥B", None, 51.83, None, "Verified", GNET + "：518 億 3,000 萬日圓", "滾算核對：期初 30.14＋上半接單 54.78 − 上半營收 33.72＝51.2；法說會逐字稿同為 518.3 億")
inp("ord_yoy25", "受注高 FY2025 年增率（反推 FY2024 接單用）", "%", None, 0.256, None, "Verified", PR26 + "：595.6 億日圓（+25.6%）", "")
inp("rev27_A", "情境 A：FY2027 營收（樂觀＝最近 12 個月接單；基準＝公司說法；保守＝在手訂單推算）", "¥B", "=g26_rev*1.2", "=ord_25-Q!B8-Q!C8+ord_26h1", 100.0, "Derived", "FY2025 接單 59.56 − FY2025 上半 25.04＋FY2026 上半 54.78", "低＝社長說的「多兩成」；高＝" + CALL + "：需求再增加時次年可到 1,000 億日圓，也是目前估計的產能上限")
inp("rev27_B", "情境 B：FY2027 營收（樂觀＝最近 12 個月接單；基準＝公司說法；保守＝在手訂單推算）", "¥B", "=g26_rev*1.1", 80.0, "=g26_rev*1.2", "Interested-party", CALL + "：依目前接單速度，次年營收約 800 億日圓，比本期多兩成、保守看多一成", "公司說法，不是正式指引；Ord 頁用在手訂單另算一次，結果相近")
inp("ord_h2C", "FY2026 下半接單：保守情境（合計）", "¥B", 22.5, 30.0, 45.0, "Assumed", "＝公司年初計畫的每季 150 億日圓（tousaiblog 引公司說明資料：每季 150–170 億）× 2；比上半 54.78 少 45%", "社長稱接單沒有停下的跡象；中國占第二季接單 35%，可能有提前拉貨，所以保守情境讓接單退回年初計畫")
inp("rev27_C", "情境 C：FY2027 營收（樂觀＝最近 12 個月接單；基準＝公司說法；保守＝在手訂單推算）", "¥B", "=g26_rev", "=(bl_26h1-h2g_rev+ord_h2C)*conv_min", "=g26_rev*1.1", "Derived", "Ord 頁 A、B 節：FY2027 期初在手訂單 × 過去三年最低的「營收 ÷ 期初在手訂單」", "低＝與 FY2026 持平")
inp("carry_A", "情境 A：FY2028–29 延續比例（FY2027 高於產能推導的幅度，之後保留多少）", "x", 0.0, 1.0, 1.0, "Assumed", "同基準", "")
inp("carry_B", "情境 B：FY2028–29 延續比例（FY2027 高於產能推導的幅度，之後保留多少）", "x", 0.0, 1.0, 1.0, "Assumed", "無法判定，取高端。現有證據只能說明「完全不保留」太低（FY2028 會年減約 13%，超過過去十年最大跌幅 11%），不能證明會全部保留；營收跳升後守住新水準只有一次樣本，公司的 1,000 億日圓是長期目標、不是 FY2028 預測", "0＝只改 FY2027、FY2028 回到只用產能增量推導的水準")
inp("carry_C", "情境 C：FY2028–29 延續比例（FY2027 高於產能推導的幅度，之後保留多少）", "x", 0.0, 0.5, 1.0, "Assumed", "一半延續（不含中國折損時，FY2028 營收年減約一成五，略差於過去十年最大單年跌幅 11%）", "")
sec("L. 同業未來 12 個月每股盈餘（v0.4.0；同業前瞻本益比＝最新收盤 ÷ 本值）")
inp("peps_6146", "Disco 未來 12 個月 EPS", "¥", None, 2064.3403, None, "Interested-party", "Yahoo Finance 共識 2026-11-17：FY2026 1,730.7、FY2027 2,186.8，依 98 天／267 天加權", "前版 1,895（2026-10-23，財報前）")
inp("peps_7729", "東京精密 未來 12 個月 EPS", "¥", 757.75, 841.95, 1010.34, "Interested-party", "stockanalysis 2026-09-29（18,405 ÷ 21.86），早於 11-04 財報；財報後的共識沒有找到", "公司 11-04 把 FY2026 每股盈餘指引由 758.83 上修到 788.38（+3.9%）。低／高＝−10%／+20%（Assumed）；本值決定同業中位數，見 Sens")
inp("peps_0522", "ASMPT 未來 12 個月 EPS", "HK$", None, 6.0269, None, "Interested-party", "stockanalysis 共識 2026-11-09（17 家）：2026 年 4.55、2027 年 6.06", "")
inp("peps_BESI", "BESI 未來 12 個月 EPS", "€", None, 6.5131, None, "Interested-party", "stockanalysis 共識 2026-10-23（21 家）：2026 年 4.42、2027 年 6.56", "")
inp("peps_KLIC", "Kulicke & Soffa 未來 12 個月 EPS", "US$", None, 6.5312, None, "Interested-party", "MarketScreener 共識（2026-12-13）加 non-GAAP 調整差額，9.3 個月 FY2027＋2.7 個月 FY2028（Derived）", "FY2028 樣本少")

sec("O. 目標時點（由股價日自動算）")
inp("px_d", "股價日", "日期", None, "=DATE(2026,11,20)", None, "Verified", "錨點日；每週換價由 tools/weekly_px/hook.py 換成最新收盤日", "—")
inp("tgt_d", "目標時點（股價日＋12 個月）", "日期", None, "=EDATE(px_d,12)", None, "Derived", "同業倍數用「現在起算未來 12 個月」的共識；本公司用「目標時點起算未來 12 個月」的每股盈餘", "前版寫死月份，現改由股價日自動算")
inp("ntm_a", "目標時點起算 12 個月，落在 FY2027 的比例", "%", None, "=MAX(0,MIN(1,(DATE(2028,3,31)-tgt_d)/365))", None, "Derived", "（FY2027 會計年度底 − 目標時點）÷ 365", "—")
inp("ntm_c", "目標時點起算 12 個月，落在 FY2029 的比例", "%", None, "=MAX(0,MIN(1,(tgt_d-DATE(2028,3,31))/365))", None, "Derived", "目標時點過了 FY2027 會計年度底才大於 0", "—")
inp("ntm_b", "目標時點起算 12 個月，落在 FY2028 的比例", "%", None, "=1-ntm_a-ntm_c", None, "Derived", "其餘部分", "—")
sec("P. 中國營收與出口管制法案（只放進保守情境）")
inp("cn_sh", "中國占營收比重", "%", 0.34, 0.409, 0.454, "Interested-party", "公司有價證券報告書地域別營收（經 https://the-shashi.com/tse/6315/financials/region/ 整理）：FY2025（2026年3月期）中國 22.227 十億日圓，占 40.9%", "FY2024 35.9%、FY2023 34.0%；高＝FY2021 的 45.4%。公司 FY2026 第二季接單中國約占 35%")
inp("cn_cutC", "情境 C（保守）：中國營收折損（FY2028 起）", "%", 0.2, 0.4, 0.6, "Assumed", "美國 S.6088 法案（國會 2026 年 12 月 21 日通過、總統說不簽名但讓它生效，預計 2027 年 1 月 1 日成為法律；150 天內管制上路，最多再延 90 天）點名的關鍵設備沒有封膠機；但先進製程與已受限的中國廠會被禁止取得所有受管制品項，且日本要跟進，所以保守情境仍假設折損四成（假設）", "類比：2022 年 10 月管制，科林研發估 2023 年影響 20～25 億美元，約為中國營收的三到四成。設 0＝不計入")
inp("cn_cutAB", "情境 A、B（樂觀、基準）：中國營收折損（FY2028 起）", "%", 0.0, 0.0, 0.4, "Assumed", "條文沒有點名封膠機，不計入；高＝三個情境都執行（只作對照）", "—")

IN_ROW = {}
# TOWA_OVERRIDE（v0.3.5 起，敏感度快照用，towa/sens_towa.py；「鍵=@lo／@hi／*倍數／數值；…」＝該鍵的基準欄改取 In 頁低／高欄、乘倍數或改數值；正式建置不設）
OVR = dict(kv.split("=", 1) for kv in os.environ.get("TOWA_OVERRIDE", "").split(";") if "=" in kv)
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
    if key.startswith("tp_w"): IN.cell(r, 5).fill = KEY
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    defname(key, f"In!$E${r}"); IN_ROW[key] = r
    if lo is not None: defname(key + "_lo", f"In!$D${r}")
    if hi is not None: defname(key + "_hi", f"In!$F${r}")
    r += 1
# J 節續：估值 v2 參數（黃底）
def inrow(key, item, unit, base, tag, s1, s2, fmt=None, yellow=False):
    global r
    if key in OVR: base = float(OVR[key])   # v0.3.5：敏感度快照（情境權重案例）
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    c = IN.cell(r, 5, base)
    if not (isinstance(base, str) and base.startswith("=")): c.font = BLUE
    if fmt: c.number_format = fmt
    if yellow: c.fill = KEY
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    defname(key, f"In!$E${r}"); IN_ROW[key] = r; r += 1
inrow("tp_g", "收斂法 FY2032 營收年增的基準（v0.3 起不再用於 DCF；DCF 永續成長率見 M2 節 g_tv）", "%", 0.04, "Assumed", "Andy 可改（工作單預設 4%）", "情境 A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt（PL 頁延伸區塊）", "0.0%", True)
inrow("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", 0.5, "Assumed", "Andy 可改（2026-10-25 11:53：DCF／Comparable 各半）", "—", "0%", True)
inrow("nim10", "十年平均淨利率（FY2016–FY2025，各年淨利 ÷ 營收的平均）", "%", "=AVERAGE(Hist!H6:H15)", "Derived", "Hist 頁（公司決算短信、四半期報告書、the-shashi 轉載有價證券報告書）", "收斂法 B、C 情境的淨利率目標", "0.0%")
inrow("cons_tp", "市場共識目標價（賣方平均）", "¥", 2933, "Interested-party", "investing.com 共識頁（2026-12-24 讀取）：平均約 2,933、區間 2,500–3,800", "前版 3,300（stockanalysis，2026-09-17）。較早：SBI 4,150（9-17）、岡三 2,600（8-28）、Morgan Stanley 3,200（6-11）、Jefferies 4,000（5-12）；早於 10 月股價下跌", "#,##0")
inrow("cons_feps", "共識前瞻 EPS（差距拆解用）", "¥", "=cons_ni26*1000/shares", "Interested-party", "共識前瞻 EPS＝stockanalysis FY2026（2027-03 期）共識淨利 8.70 ÷ 股數（約 ¥116）；比本模型 12 個月後前瞻 EPS 早約一年半，EPS 因素因此偏大", "第二來源：未找到", "#,##0")
# ---------------- v0.3（2026-11-05）：標準版 DCF（無槓桿自由現金流 FCFF＋WACC；tools/fcff_dcf.py；docs/plan/個股DCF標準規格.md v1.0） ----------------
# 評價日＝2026-12-31（v0.3.1 起統一評價日；原 2026-06-30）；FY2026 只計評價日後一季（frac0＝0.25）；淨現金與投資沿用最近資產負債表 2026-06-30（1Q FY26）；目標時點＝評價日後 12 個月。v0.2 刪除 tp_r、tp_roe（舊股東現金流法參數）。
SA_BS = "stockanalysis 資產負債表（百萬日圓；https://stockanalysis.com/quote/tyo/6315/financials/balance-sheet/；2026-11-05 讀取；該站年度以結束年標示，其 FY2026＝本模型 FY2025）"
SA_CF = "stockanalysis 現金流量表（百萬日圓；https://stockanalysis.com/quote/tyo/6315/financials/cash-flow-statement/；2026-11-05 讀取）"
SA_IS = "stockanalysis 損益表（百萬日圓；https://stockanalysis.com/quote/tyo/6315/financials/；2026-11-05 讀取）"
BETA_SRC = "自算產業 β：JP 半導體設備 同業 8 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 日經 225 ^N225 迴歸，Hamada 去槓桿、現金修正）"
r += 1
IN.cell(r, 1, "M2. 折現率與無槓桿自由現金流（v0.3 標準版 DCF；tools/fcff_dcf.py；評價日 2026-12-31；黃底＝Andy 可改）").font = BOLD; r += 1
_US10 = ("美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取）",
         "FRED DGS10 同序列；v0.3.2 現價日（2026-10-23）值，第三輪修正未改；只用於 Sens「美元口徑折現」（工作單第二輪修正，Andy 2026-11-05 23:16）")
_m2 = list(FD.in_rows(dict(
        date="2026-12-31（統一評價日；FY2026 只計評價日後一季；資產負債表日 2026-09-30〔v0.3.6 起；v0.3.2–v0.3.5 為 06-30〕的淨現金與投資以 stub 期滾到評價日）", amt="¥B", shu="十億股", ccy="¥",
        rf_us=(0.05, _US10[0], _US10[1]),
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=TQ2BS + "（v0.3.6 起；v0.3.2–v0.3.5 為 2026-06-30 stockanalysis）",
                  div=(0, "Verified", "2026-09-30 → 2026-12-31 無已宣告股利（公司年度股利期末一括，無中間配當；FY2026 期末股利預想 ¥30 屬預想、於 2027-05 決議；dps_tgt 用最近已發放年度 FY2025 ¥20）；無已宣告買回", "只扣已宣告者")),
        rf=(0.02817, "財務省 國債金利情報（https://www.mof.go.jp/english/policy/jgbs/reference/interest_rate/jgbcme.csv）：2026-11-02 10 年期 2.817%（本月檔最早一日；2026-11-04 為 2.855%）",
            "Trading Economics 2026-11-05 為 2.76%（https://tradingeconomics.com/japan/government-bond-yield）；10 月逐日值未取得，取 v0.3.2 現價日（10-23）之後最近可得值；第三輪修正現價改 2026-11-04（同日 2.855%），rf 未改（不在該輪範圍）；同 Kioxia、味之素", "無風險利率（日本 10 年期公債殖利率，2026-11-02）"),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                    BETA_SRC + "；Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；以本公司市值 D/E 與稅率重新加槓桿（Hamada：βL＝βU ×（1＋(1 − tax_w) × D/E）；Andy 2026-11-05 21:21）",
                    "Sens 低／高（Analogy；v0.3.2 起）：β_u ∓ beta_du（0.3），各自同式重新加槓桿（tools/fcff_dcf.py v2 write_sens）；個股迴歸 β 未取得"),
        crp=(0.0091, "Verified", "Damodaran Country Default Spreads and Risk Premiums（2026-01-05 更新；https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）：Japan（A1）國家風險溢酬 0.91%",
             "Andy 2026-11-05 20:45：非美國市場 ERP＝5%＋CRP，不設股權成本下限"),
        kd=("=rf+0.01", "Assumed", "日本 10 年期公債＋信用利差 1.0pt（借款利率未逐筆查）", "負債占資本約 12%"),
        tax_w=("=AVERAGE(1-6.444/(50.471*0.1806),1-8.121/(53.479*0.2096),1-4.593/(54.365*0.1289))", "Derived",
               SA_IS + "：近三年（本模型 FY2023–FY2025）1 −（淨利 ÷ 稅前利益），稅前利益＝營收 × 稅前利益率 18.06%／20.96%／12.89%；約 29.3%／27.5%／34.5%", "NOPAT 各年同用本值；淨利（PL）用 nioi，不受本值影響"),
        debt=("=14+1.78+3.28", "Verified", TQ2BS + "：短期借入金 14,000,000＋1年内返済予定の長期借入金 1,780,000＋長期借入金 3,280,000＝19,060,000", "2026-03-31 借入金合計 17,620,000；v0.3.5 為 06-30 stockanalysis Total Debt 20.59 − 租賃 0.352＝20.238"),
        lease=("=0.199432+0.352501", "Verified", "TOWA 2026 年 3 月期決算短信（連結）p.9 連結貸借対照表 2026-03-31：リース債務 流動 199,432＋固定 352,501＝551,933 千円（中間短信未單列リース債務，取最近一次單列的負債帳面值；v0.3.10；2026-12-19 Gemini A02-towa-02）", "v0.3.9 前以 " + TQ2BS + " 資產側リース資産（純額）1,192,422 代理；v0.3.5 與初版沿用 stockanalysis 2026-03-31 Long-Term Leases 0.352（Assumed）；改用資產側純額約每股低 ¥11"),
        cash=(32.148, "Verified", TQ2BS + "：現金及び預金 32,148,312", "2026-03-31：28,431,711；v0.3.5 為 06-30 stockanalysis 29.725"),
        inv=(7.554505, "Verified", "TOWA 2026 年 3 月期決算短信（連結）p.8 連結貸借対照表 2026-03-31：投資有価証券 7,554,505 千円（最近一次單列的帳面值；v0.3.10；2026-12-19 Gemini A02-towa-01）", "v0.3.9 設 0（當時 3 月期決算短信原文未取得）；原值 13.962＝2026-09-30「その他」13,961,711 千円全額（組成不明）；中間短信本文：上半投資有価証券增加 3,858 百萬円、その他有価証券評価差額金 4,948,622 → 7,594,251 千円，故 2026-09-30 帳面應高於本值（本值偏保守）。Sens 原有「不計」案仍為 0"),
        mi=(0.0, "Verified", SA_BS + "：未報少數股權", "—"),
        sh=("=shares/1000", "Derived", "＝In 頁 shares（第一季期中平均 75.03 百萬股，不含 J-ESOP 信託持股）÷ 1000", "與 EPS 同一股數口徑"),
        dps=("=20*75.028019/shares", "Derived", "v0.3.9 同版修正（規格 3a：最近一次已發放年度現金股利總額 ÷ 評價用股數）：" + FR27Q2 + " p.1「2.配当の状況」2026年3月期 期末 20.00 円、年間合計 20.00 円（2026-06 支付；無中間配當）× p.2 2026年3月期 期末流通股數（發行 75,157,367 − 自己株式 129,348＝75,028,019 股）＝約 1,500.6 百萬円 ÷ shares（約每股 20 円）", "原 30 円＝公司 2027 年 3 月期期末配當予想（2026-11-06 由 24 円上修；屬預想，規格 3a 不用）；評價日到目標時點之間假設同此水準（Assumed）"),
        t_tgt=(1.0, "目標價為評價日後 12 個月（2027-12-31）"),
        fc_da=(None, "=(2.686/50.471+2.822/53.479+3.27/54.365)/3", None, "Derived",
               SA_CF + "：近三年（本模型 FY2023–FY2025）折舊攤銷 ÷ 營收平均＝5.3%／5.3%／6.0%（D&A 2,686／2,822／3,270；營收 50,471／53,479／54,365）", "各年同一比例（不收斂）"),
        fc_cx=(None, "=(1.667/50.471+5.044/53.479+4.068/54.365)/3", None, "Derived",
               SA_CF + "：近三年資本支出 ÷ 營收平均＝3.3%／9.4%／7.5%（1,667／5,044／4,068）", "公司 FY2026 計畫約 55 億日圓（約營收 9%）；FY2027 起線性收斂到穩態"),
        fc_cx_ss=("=MAX(fc_cx,fc_da_ss*(1+g_tv))", "Derived", "＝MAX(近三年平均, 穩態折舊 ×（1＋g）)：穩態資本支出不得低於折舊 ×（1＋g）", "—"),
        fc_wc=(0.35, "=((15.478+15.851+1.552-3.87-1.084)/50.471+(11.755+15.847+1.712-2.58-1.285)/53.479+(16.348+19.79+2.598-5.457-1.473)/54.365)/3", 0.65, "Derived",
               SA_BS + "：近三年營運資金 ÷ 營收平均＝55.3%／47.6%／58.5%；營運資金＝應收＋存貨＋其他流動資產 − 應付 − 應計費用（不含其他流動負債）",
               "設備業營運資金重；Sens 低／高 35%／65%（Assumed）"),
        )))
_m2 = [x for x in _m2 if x[0] != "sec"]
_m2 += [("beta_u", "產業無槓桿 β（自算 JP 半導體設備，Blume 調整後；採用值）", "x", None, "=0.67*beta_u_med+0.33", None, "Derived",
         BETA_SRC + "；＝0.67 × 中位數 beta_u_med ＋ 0.33", "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；用現金修正值：淨現金與投資另計，β 只對營業資產"),
        ("beta_u_med", "產業無槓桿 β 中位數（自算 JP 半導體設備，Blume 調整前；只作來源對照）", "x", None, 1.91, None, "Derived", BETA_SRC, "v0.3.2 起不再用於 β 低／高案例"),
        ("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代 v0.3.1 的中位數 × 0.8 再 Blume／中位數未調整"),
        ("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 股數 sh_v)", "與 WACC 權重同一口徑")]
for key, item, unit, lo, base, hi, tag, s1, s2 in _m2:
    IN.cell(r, 1, key); IN.cell(r, 2, item); IN.cell(r, 3, unit)
    for j, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            IN.cell(r, j, v)
            if not (isinstance(v, str) and v.startswith("=")): IN.cell(r, j).font = BLUE
    IN.cell(r, 7, tag); IN.cell(r, 8, s1); IN.cell(r, 9, s2)
    defname(key, f"In!$E${r}"); IN_ROW[key] = r
    if lo is not None: defname(key + "_lo", f"In!$D${r}")
    if hi is not None: defname(key + "_hi", f"In!$F${r}")
    r += 1
FD.yellow(IN)
for col, w in zip("ABCDEFGHI", [12, 58, 10, 9, 11, 9, 18, 80, 80]): IN.column_dimensions[col].width = w
IN.freeze_panes = "D4"

# ---------------- Hist：FY2016–FY2025 年度實績 ----------------
H = wb.create_sheet("Hist")
H["A1"] = "Hist — 年度實績（十億日圓；EPS 為日圓）。來源：公司決算短信（JPX）、四半期報告書（EDINET）、松井證券（FY2021 起）、the-shashi（轉載有價證券報告書）。用途：增量營益率迴歸、十年平均淨利率、10 年 P/E 的 EPS"
H["A2"] = "股票分割：2024-10-01 一股分三股（基準日 2024-09-30；tipranks 轉載公司公告；Yahoo Finance 分割紀錄 2024-09-27）。FY2023（2024年3月期）以前公司公布的 EPS 除以 3；FY2021–FY2023 的松井、kabutan 數字已調整"
hdr(H, 5, ["會計年度", "營收", "毛利", "銷管費", "營業利益", "淨利", "EPS（公司公布）", "淨利率", "分割係數", "EPS（分割調整後）", "營業利益率", "來源1", "來源2"])
HIST = [("FY2016（2017-03）", 27.632, None, 3.831, 3.867, 154.64, 3, "決算短信 2018-05-10（前期欄）", "the-shashi：38.3／38.7"),
        ("FY2017（2018-03）", 31.010, None, 3.682, 3.026, 121.02, 3, "決算短信 2018-05-10（JPX 140120180422416748）", "決算短信 2019-05（前期欄）同值"),
        ("FY2018（2019-03）", 28.272, 6.986, 0.937, 0.877, 35.09, 3, "決算短信 2019-05（JPX 140120190511422405）", "決算短信 2020-05-07（前期欄，毛利 6,986）"),
        ("FY2019（2020-03）", 25.255, 6.588, 0.812, 0.368, 14.75, 3, "決算短信 2020-05-07（JPX 140120200507404921）", "the-shashi：8.1／3.7"),
        ("FY2020（2021-03）", 29.707, None, 3.62, 2.663, 106.49, 3, "四半期報告書 第44期第3四半期（EDINET S100NDD0，前期通期欄：營收 29,707、淨利 2,663、EPS 106.49）", "營業利益：the-shashi 36.2 億（單一來源；營收以外未見第二來源）"),
        ("FY2021（2022-03）", 50.666, None, 11.505, 8.129, 108.36, 1, MATSUI + "（分割調整後）", "the-shashi：115／81.3"),
        ("FY2022（2023-03）", 53.822, None, 10.037, 7.346, 97.90, 1, MATSUI, "kabutan：同值"),
        ("FY2023（2024-03）", 50.471, None, 8.661, 6.444, 85.90, 1, MATSUI, "kabutan：同值"),
        ("FY2024（2025-03）", 53.479, None, 8.880, 8.121, 108.28, 1, FR26 + "（前期欄）", MATSUI),
        ("FY2025（2026-03）", 54.365, 18.372, 6.917, 4.593, 61.22, 1, FR26, MATSUI)]
for i, (fy, rv, gp, oi, ni, eps, f, s1, s2) in enumerate(HIST, 6):
    H.cell(i, 1, fy)
    for j, v in ((2, rv), (3, gp), (5, oi), (6, ni), (7, eps)):
        if v is None: continue
        H.cell(i, j, v).font = BLUE; H.cell(i, j).number_format = "#,##0.000" if j < 7 else "#,##0.00"
    if gp is not None: H.cell(i, 4, f"=C{i}-E{i}").number_format = "#,##0.000"
    H.cell(i, 8, f"=F{i}/B{i}").number_format = "0.0%"
    H.cell(i, 9, f).font = BLUE; H.cell(i, 10, f"=G{i}/I{i}").number_format = "#,##0.00"
    H.cell(i, 11, f"=E{i}/B{i}").number_format = "0.0%"
    H.cell(i, 12, s1); H.cell(i, 13, s2)
H.cell(17, 1, "檢查：FY2025 列 − In 頁 a25_*（應為 0）"); H["B17"] = "=ABS(B15-a25_rev)+ABS(C15-a25_gp)+ABS(E15-a25_oi)+ABS(F15-a25_ni)+ABS(G15-a25_eps)"; H["B17"].number_format = "0.000"
H.cell(19, 1, "迴歸與統計").font = BOLD
for i, (lab, f, fm) in enumerate((("營業利益 ＝ 截距 ＋ 斜率 × 營收：斜率（增量營益率）", "=SLOPE(E6:E15,B6:B15)", "0.000"), ("截距 ¥B", "=INTERCEPT(E6:E15,B6:B15)", "0.00"), ("R²", "=RSQ(E6:E15,B6:B15)", "0.000"),
                                  ("FY2025 營業利益：迴歸值 − 實績（¥B）", "=INTERCEPT(E6:E15,B6:B15)+SLOPE(E6:E15,B6:B15)*B15-E15", "0.00"),
                                  ("十年平均淨利率", "=AVERAGE(H6:H15)", "0.0%"), ("十年平均營業利益率", "=AVERAGE(K6:K15)", "0.0%"),
                                  ("FY2021–FY2025 平均營業利益率（AI 前後的高營收期）", "=AVERAGE(K11:K15)", "0.0%"),
                                  ("毛利率 FY2018／FY2019／FY2025（其餘年度未找到）", "=C8/B8", "0.0%")), 20):
    H.cell(i, 1, lab); H.cell(i, 2, f).number_format = fm
H["C27"] = "=C9/B9"; H["D27"] = "=C15/B15"
for c in "CD": H[f"{c}27"].number_format = "0.0%"
H.column_dimensions["A"].width = 50
for c in "BCDEFGHIJK": H.column_dimensions[c].width = 12
H.column_dimensions["L"].width = 70; H.column_dimensions["M"].width = 50

# ---------------- Q：季度實績與指引 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 季度實績（十億日圓；EPS 為日圓）。會計年度 4–3 月。來源1：松井證券季度表（百萬日圓）；來源2：公司決算短信與說明資料"
hdr(Q, 3, ["項目", "FY25 Q1", "FY25 Q2", "FY25 Q3", "FY25 Q4", "FY2025", "FY26 Q1", "FY26 上半（實績）", "FY2026（公司指引，11-06 上修）", "標記", "來源1", "來源2／說明"])
QD = [("營收", [8.080, 15.369, 13.481, 17.435, None, 16.183, "=h1_rev", "=g26_rev"], "松井：8,080／15,369／13,481／17,435；FY26 Q1 16,183、上半 33,717", "FY2025 上半 234.4 億（說明資料 2025-11-07）＝8.08＋15.37；FY26 原上半指引 320 億（In 頁 h1g_rev）"),
      ("營業利益", [-0.581, 3.074, 1.192, 3.232, None, 2.212, "=h1_oi", "=g26_oi"], "松井：−581／3,074／1,192／3,232；2,212；上半 5,687", "FY2025 上半 24.9 億；FY26 原上半指引 51.2 億"),
      ("淨利", [-0.528, 2.377, 0.778, 1.966, None, 1.657, "=h1_ni", "=g26_ni"], "松井：−528／2,377／778／1,966；1,657；上半 3,832", "FY26 原上半指引 3,500"),
      ("EPS（基本）", [-7.05, 31.70, 10.37, 26.20, None, 22.09, "=h1_eps", "=g26_eps"], "松井；上半 51.08", "FY26 原上半指引 46.65；全年指引 93.30 → 119.95"),
      ("受注高", [10.43, 14.61, None, None, None, "=ord_26q1", "=ord_26h1", None], "說明資料 2025-11-07：上半 250.3、第二季 146.1（第一季＝差額 104.3，Derived）；FY26：MoneyDJ 轉載公司說明資料 第一季 218.1、上半 547.8", "FY2025 全年 595.6 → 下半 345.3（Derived）；FY2026 原計畫每季 150–170")]
for i, (lab, vals, s1, s2) in enumerate(QD, 4):
    Q.cell(i, 1, lab)
    for col, v in zip("BCDEFGHI", vals):
        if v is None: continue
        c = Q[f"{col}{i}"]; c.value = v; c.number_format = "#,##0.00" if lab == "EPS（基本）" else "#,##0.000"
        if not isinstance(v, str): c.font = BLUE
    Q.cell(i, 10, "Verified／Interested-party（指引）"); Q.cell(i, 11, s1); Q.cell(i, 12, s2)
for rr in (4, 5, 6, 7):
    Q[f"F{rr}"] = f"=SUM(B{rr}:E{rr})"; Q[f"F{rr}"].number_format = Q[f"C{rr}"].number_format
Q["F8"] = "=ord_25"; Q["F8"].number_format = "#,##0.000"
Q.cell(9, 1, "營業利益率"); [Q.cell(9, j, f"={c}5/{c}4").__setattr__("number_format", "0.0%") for j, c in zip(range(2, 10), "BCDEFGHI")]
Q.cell(10, 1, "檢查：FY2025 四季合計 − 年度（營收、營業利益、淨利；應約為 0）")
Q["B10"] = "=F4-a25_rev"; Q["C10"] = "=F5-a25_oi"; Q["D10"] = "=F6-a25_ni"
for c in "BCD": Q[f"{c}10"].number_format = "0.000"
Q.cell(11, 1, "FY2026 上半實績占全年指引（營收／營業利益）"); Q["B11"] = "=H4/I4"; Q["C11"] = "=H5/I5"
for c in "BC": Q[f"{c}11"].number_format = "0.0%"
Q.cell(12, 1, "FY2026 第二季單季（＝上半 − 第一季；營收／營業利益／淨利／EPS／受注高）")
for c_, rr_q in zip("BCDEF", (4, 5, 6, 7, 8)):
    Q[f"{c_}12"] = f"=H{rr_q}-G{rr_q}"; Q[f"{c_}12"].number_format = "#,##0.00" if rr_q == 7 else "#,##0.000"
Q.cell(13, 1, "第二季（2026-07～09）決算短信 2026-11-06 公布（v0.3.6 滾入）：上半營收 33.7、營業利益 5.69 十億日圓，超出原上半指引；全年指引上修為營收 71.0、營業利益 13.15、淨利 9.0（EPS 119.95）。FY2026 錨點改為上半實績＋下半指引。FY2025 第一季虧損、第三季因記憶體量產投資延後而下修（公司第三季說明資料）")
Q.column_dimensions["A"].width = 52
for c in "BCDEFGHI": Q.column_dimensions[c].width = 13
Q.column_dimensions["J"].width = 20; Q.column_dimensions["K"].width = 60; Q.column_dimensions["L"].width = 60

# ---------------- 引擎：一個情境的完整推導（PL 與 Sens 共用） ----------------
CYC = {y: chr(ord("C") + y - 2025) for y in range(2025, 2032)}   # C＝CY2025 … I＝CY2031
FYC = {y: chr(ord("C") + y - 2025) for y in range(2025, 2030)}   # C＝FY2025 … G＝FY2029
DEFP = dict(dlt="dlt", tail="g_tail", den="", stk="", cw25="cw_25", ai="ai_25", w="w_hbm", pkt="g_pk_tail",
            gtss="g_tss", gmed="g_med", im="im", nioi="nioi", ganc="g_anc", carry="1", shl=None, ima=None, scn="A",
            hsx=None, cwm=None, noalt=False, sup=None)   # v0.13：Wattonomics 錨定案例用（hsx＝HBM 位元替換、cwm＝CoWoS 片數乘數）；預設不變
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    if SIL.COORD_ALT and not P["noalt"] and P["hsx"] is None and P["cwm"] is None and s != "A":   # v0.3.5 三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 於 CY2027 起 HBM 出貨位元與 CoWoS 片數 × wta（＝另一側讀數比值）；情境 A 不縮放
        P["hsx"] = {y: (f"hs{s}_{y % 100}*wta_{y % 100}" if y >= 2027 else f"hs{s}_{y % 100}") for y in range(2025, 2030)}
        P["cwm"] = {y: f"wta_{y % 100}" for y in (2027, 2028, 2029)}
        P["kfix"] = True   # 不重算校準係數：FY2025 是實績，另一側讀數不重新校準。v0.3.5 修正：FY2025 已實現期間讀未縮放的 CY2026 新機需求（xh0／xl0），校準係數 kH、kL 與現行建置同一情境相同、FY2025 營收＝實績（tools/coord/README.md 兩讀數規格；同 Disco v0.3.5）
    shl = P["shl"] or f"shl_{s}"; ima = P["ima"] or f"ima_{s}"
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "CY2025／FY2025", "CY2026／FY2026", "CY2027／FY2027", "CY2028／FY2028", "CY2029／FY2029", "CY2030", "CY2031", "說明"]); r += 1
    def row(key, label, unit, fs, fmt="0.00", note=""):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit)
        for col, f in fs.items():
            ws[f"{col}{r}"] = f; ws[f"{col}{r}"].number_format = fmt
        ws.cell(r, 10, note); R[key] = r; r += 1
    Y5 = range(2025, 2030)
    ws.cell(r, 1, "A. 日曆年（C＝CY2025 … I＝CY2031）").font = BOLD; r += 1
    row("bits", "HBM 出貨位元（同字母情境）", "EB", {CYC[y]: (f"={P['hsx'][y]}" if P['hsx'] else f"=hs{s}_{y % 100}") for y in Y5}, note="skhynix 成品 Mkt 頁")
    row("den", "DRAM 晶粒容量", "Gb", {CYC[y]: f"=den_{y % 100}{P['den']}" for y in Y5})
    row("stk", "平均堆疊層數", "層", {CYC[y]: f"=stk_{y % 100}{P['stk']}" for y in Y5})
    row("st", "HBM 堆疊數（每個堆疊封膠一次）", "十億個", {**{CYC[y]: f"={CYC[y]}{R['bits']}*8/({CYC[y]}{R['den']}*{CYC[y]}{R['stk']})" for y in Y5},
                                                    "H": f"=G{r}*(1+{P['tail']})", "I": f"=H{r}*(1+{P['tail']})"}, fmt="0.0000", note="EB × 8 ÷（晶粒容量 × 層數）；CY2030–31 以 g_tail 外推")
    row("xh", "HBM 封膠新機需求（下一年堆疊增量＋汰換）", "十億個", {CYC[y]: f"=MAX(0,{CYC[y+1]}{R['st']}-{CYC[y]}{R['st']})+{P['dlt']}*{CYC[y]}{R['st']}" for y in range(2025, 2031)}, fmt="0.0000", note="設備比產能早一年買")
    um = {2028: f"*um28_{s}", 2029: f"*um29_{s}"}
    row("vl", "CoWoS 片數需求（同字母情境顆數係數）", "千片", {"C": f"={P['cw25']}", **{CYC[y]: f"=cw_{y % 100}{um.get(y, '')}" + (f"*{P['cwm'][y]}" if P['cwm'] and y in P['cwm'] else "") for y in range(2026, 2030)},
                                                 "H": f"=G{r}*(1+{P['tail']})", "I": f"=H{r}*(1+{P['tail']})"}, fmt="#,##0", note="台積電成品；2028–29 × 情境係數")
    row("xl", "2.5D 封膠新機需求（下一年片數增量＋汰換）", "千片", {CYC[y]: f"=MAX(0,{CYC[y+1]}{R['vl']}-{CYC[y]}{R['vl']})+{P['dlt']}*{CYC[y]}{R['vl']}" for y in range(2025, 2031)}, fmt="#,##0")
    row("pk", "非 AI 封裝設備指數（SEMI 封裝 × 非 AI 設備 s ÷ 非 AI 設備 A）", "US$B", {**{CYC[y]: f"=pk_{y % 100}*(eqt{s}_{y % 100}-eqa{s}_{y % 100})/(eqtA_{y % 100}-eqaA_{y % 100})" for y in Y5},
                                                                      "H": f"=G{r}*(1+{P['pkt']})"}, fmt="0.00", note="markets/equipment；CY2030 以 g_pk_tail 外推")
    row("eqt", "設備總額（同字母情境）", "US$B", {**{CYC[y]: f"=eqt{s}_{y % 100}" for y in Y5}, "H": f"=G{r}*(1+{P['pkt']})"}, fmt="0.0", note="切割與雷射用")
    if P.get("kfix"):   # v0.3.5 修正：另一側讀數的已實現期間不縮放——FY2025 的 1/4 CY2026 新機需求讀「未縮放」的 CY2027 堆疊數與片數（＝縮放後 ÷ wta_27；兩者與 HBM 位元、片數成正比），使 FY2025 營收＝實績（檢查列與現行相同）
        row("xh0", "HBM 封膠新機需求 CY2026（未縮放；另一側讀數 FY2025 已實現期間用）", "十億個", {"D": f"=MAX(0,E{R['st']}/wta_27-D{R['st']})+{P['dlt']}*D{R['st']}"}, fmt="0.0000", note="CY2027 堆疊數 ÷ wta_27 還原未縮放值；FY2025 是實績，不受另一側縮放影響")
        row("xl0", "2.5D 封膠新機需求 CY2026（未縮放；同上）", "千片", {"D": f"=MAX(0,E{R['vl']}/wta_27-D{R['vl']})+{P['dlt']}*D{R['vl']}"}, fmt="#,##0")
    ws.cell(r, 1, "B. 校準（只用 FY2025 AI 錨點；FY(t)＝3/4×CY(t)＋1/4×CY(t+1)）").font = BOLD; r += 1
    _fw = lambda key, y: f"(0.75*{CYC[y]}{R[key]}+0.25*{CYC[y+1]}{R[key]})"
    fw = lambda key, y: (f"(0.75*C{R[key]}+0.25*D{R[key + '0']})" if (P.get("kfix") and y == 2025 and key in ("xh", "xl")) else _fw(key, y))
    # 另一側讀數（kfix）：fw(…, 2025) 讀未縮放值，校準係數因此與現行建置同一情境完全相同（不因縮放重算）
    row("kh", "HBM：每單位新機需求的封膠營收 kH", "¥B／十億個", {"C": f"={P['ai']}*{P['w']}/{fw('xh', 2025)}"}, fmt="0.0", note="＝AI 錨點 × HBM 比重 ÷ FY2025 新機需求")
    row("kl", "2.5D：每千片新機需求的封膠營收 kL", "¥B／千片", {"C": f"={P['ai']}*(1-{P['w']})/{fw('xl', 2025)}"}, fmt="0.00000")
    ws.cell(r, 1, "C. 會計年度驅動推導（C＝FY2025 … G＝FY2029）").font = BOLD; r += 1
    FY1 = range(2026, 2030)
    row("shf", "AI 封膠市占係數（相對 2025）", "x", {FYC[y]: f"=1-{shl}/sh*{(y - 2025) / 4}" for y in Y5}, fmt="0.000", note="公司特有：A 最有利、C 最不利")
    row("ehd", "HBM 封膠（驅動推導）", "¥B", {FYC[y]: f"=$C${R['kh']}*{fw('xh', y)}*{FYC[y]}{R['shf']}" for y in Y5}, fmt="#,##0.00")
    row("eld", "CoWoS 等 2.5D 封膠（驅動推導）", "¥B", {FYC[y]: f"=$C${R['kl']}*{fw('xl', y)}*{FYC[y]}{R['shf']}" for y in Y5}, fmt="#,##0.00")
    row("mnd", "非 AI 封膠設備與模具（驅動推導）", "¥B", {FYC[y]: f"=(seg_mold-{P['ai']})*{fw('pk', y)}/{fw('pk', 2025)}" for y in Y5}, fmt="#,##0.00", note="FY2025 基期＝封膠 − AI 錨點")
    row("osd", "其他半導體：切割等（驅動推導）", "¥B", {FYC[y]: f"=seg_osemi*{fw('eqt', y)}/{fw('eqt', 2025)}" for y in Y5}, fmt="#,##0.00", note="隨設備總額")
    row("tsd", "新事業：TSS 售後等（驅動推導）", "¥B", {"C": "=seg_new", **{FYC[y]: f"={FYC[y-1]}{r}*(1+{P['gtss']})" for y in FY1}}, fmt="#,##0.00")
    row("mdd", "醫療器材（驅動推導）", "¥B", {"C": "=seg_med", **{FYC[y]: f"={FYC[y-1]}{r}*(1+{P['gmed']})" for y in FY1}}, fmt="#,##0.00")
    row("lsd", "雷射（驅動推導）", "¥B", {FYC[y]: f"=seg_las*{fw('eqt', y)}/{fw('eqt', 2025)}" for y in Y5}, fmt="#,##0.00", note="隨設備總額")
    row("revd", "營收（驅動推導，無錨點）", "¥B", {FYC[y]: f"={FYC[y]}{R['ehd']}+{FYC[y]}{R['eld']}+{FYC[y]}{R['mnd']}+{FYC[y]}{R['osd']}+{FYC[y]}{R['tsd']}+{FYC[y]}{R['mdd']}+{FYC[y]}{R['lsd']}" + ("+seg_adj" if y == 2025 else "") for y in Y5}, fmt="#,##0.00")
    ws.cell(r, 1, "D. FY2026 錨點（v0.3.6 起：上半實績＋下半公司指引 ×（1＋g_anc）；三情境相同）").font = BOLD; r += 1
    row("arev", "FY2026 錨點營收（上半實績＋下半指引）", "¥B", {"D": f"=h1_rev+h2g_rev*(1+{P['ganc']})"}, fmt="#,##0.00")
    row("aoi", "FY2026 錨點營業利益（上半實績＋下半指引）", "¥B", {"D": f"=h1_oi+h2g_oi*(1+{P['ganc']})"}, fmt="#,##0.00")
    row("ani", "FY2026 錨點淨利（上半實績＋下半指引）", "¥B", {"D": f"=h1_ni+h2g_ni*(1+{P['ganc']})"}, fmt="#,##0.00")
    row("sc", "錨點 ÷ 驅動推導（FY2026）", "x", {"D": f"=D{R['arev']}/D{R['revd']}"}, fmt="0.000", note="FY2026 各組成同比例縮放成錨點")
    sc_ref = f"D{R['sc']}" if s == "A" else "sc_A"
    row("cf", "非 AI 各項的基期調整（FY2027 起；用情境 A 的 sc）", "x", {"D": f"=1+{P['carry']}*({sc_ref}-1)"}, fmt="0.000", note="AI 兩項 FY2027 起回到驅動推導；B、C 的 sc 差額來自 AI 驅動較低，不算非 AI")
    ws.cell(r, 1, "E. 損益（FY2025 實績；FY2026 錨點；FY2027 對齊公司說法與在手訂單；FY2028 起產能推導＋延續的補足）").font = BOLD; r += 1
    mult = lambda y, ai: ("1" if y == 2025 else (f"$D${R['sc']}" if y == 2026 else ("1" if ai else f"$D${R['cf']}")))
    _cn = lambda y: "" if y < 2028 else f"*(1-cn_sh*cn_cut{'C' if s == 'C' else 'AB'})"   # 出口管制法案：中國營收折損（FY2028 起）；「訂單補足」按各項合計的比例算，會一起縮
    for k, lab, ai in (("eh", "HBM 封膠", True), ("el", "CoWoS 等 2.5D 封膠", True), ("mn", "非 AI 封膠設備與模具", False), ("os", "其他半導體（切割等）", False),
                       ("ts", "新事業（TSS 等）", False), ("md", "醫療器材", False), ("ls", "雷射", False)):
        row(k, lab, "¥B", {FYC[y]: f"={FYC[y]}{R[k + 'd']}*{mult(y, ai)}{_cn(y)}" for y in Y5}, fmt="#,##0.00")
    row("eai", "AI 封膠合計", "¥B", {FYC[y]: f"={FYC[y]}{R['eh']}+{FYC[y]}{R['el']}" for y in Y5}, fmt="#,##0.00")
    row("semi", "半導體製造裝置事業營收（AI 封膠＋非 AI 封膠＋其他半導體）", "¥B", {FYC[y]: f"={FYC[y]}{R['eai']}+{FYC[y]}{R['mn']}+{FYC[y]}{R['os']}" + (f"+{FYC[y]}{r + 9}" if y >= 2027 else "") for y in Y5}, fmt="#,##0.00", note="官方分部 半導体製造装置事業；FY2027 起含「訂單補足」（本區塊最後一列）")
    row("rev", "營收", "¥B", {FYC[y]: f"={FYC[y]}{R['semi']}+{FYC[y]}{R['ts']}+{FYC[y]}{R['md']}+{FYC[y]}{R['ls']}" + ("+seg_adj" if y == 2025 else "") for y in Y5}, fmt="#,##0.00", note="FY2026＝錨點營收")
    row("segchk", "檢查：分部合計 − 合併營收（FY2025 實績；差額為公司數字四捨五入）", "¥B", {"C": f"=C{R['semi']}+C{R['ts']}+C{R['md']}+C{R['ls']}-a25_rev"}, fmt="0.000")
    row("aish", "AI 封膠占營收", "%", {FYC[y]: f"={FYC[y]}{R['eai']}/{FYC[y]}{R['rev']}" for y in Y5}, fmt="0.0%")
    row("oi", "營業利益", "¥B", {"C": "=a25_oi", "D": f"=D{R['aoi']}", **{FYC[y]: f"=$D{r}+({P['im']}+{ima})*({FYC[y]}{R['rev']}-$D{R['rev']})" for y in range(2027, 2030)}}, fmt="#,##0.00",
        note="FY2027 起＝FY2026 營業利益＋增量營益率 ×（營收 − FY2026 營收）")
    row("oim", "營業利益率（結果）", "%", {FYC[y]: f"={FYC[y]}{R['oi']}/{FYC[y]}{R['rev']}" for y in Y5}, fmt="0.0%")
    row("ni", "淨利", "¥B", {"C": "=a25_ni", "D": f"=D{R['ani']}", **{FYC[y]: f"={FYC[y]}{R['oi']}*{P['nioi']}" for y in range(2027, 2030)}}, fmt="#,##0.00")
    row("eps", "EPS", "¥", {"C": "=a25_eps", **{FYC[y]: f"={FYC[y]}{R['ni']}*1000/shares" for y in FY1}}, fmt="#,##0.0")
    row("chk", "檢查：FY2025 營收、營業利益 − 實績；FY2026 營收 − 錨點（應為 0）", "¥B", {"C": f"=ABS(C{R['rev']}-a25_rev)+ABS(C{R['oi']}-a25_oi)+ABS(D{R['rev']}-D{R['arev']})"}, fmt="0.000")
    # v0.4.0：訂單補足＝公司對 FY2027 營收的說法（與在手訂單推算）高於產能增量推導的部分；FY2028–29 依延續比例保留（比例在 Ord 頁）。公司沒有揭露產品別，不拆 AI／非 AI
    assert r == R["semi"] + 9, (r, R["semi"])
    _sum = lambda y: "(" + "+".join(f"{FYC[y]}{R[k]}" for k in ("eai", "mn", "os", "ts", "md", "ls")) + ")"
    row("sup", "訂單補足（公司訂單與次年說法高於產能推導的部分；不拆產品）", "¥B", {FYC[y]: f"=ordk{s}_{y % 100}*{_sum(y)}" for y in range(2027, 2030)}, fmt="#,##0.00", note="＝Ord 頁補足比例 × 上列各項合計；計入半導體製造裝置事業")
    R["end"] = r - 1   # 區塊長度不變（用掉原本的空白列）
    return R

# ---------------- PL：三情境 ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — TOWA 損益（¥B；FY2025 實績；FY2026 錨定公司全年指引；FY2027–FY2029 驅動推導；FY2030–FY2032 收斂法見底部）。頂端為摘要，下方為三情境各一個完整推導區塊"
TITLES = {"A": "情境 A（順利）：上游 A（HBM 位元 A、顆數係數 A、設備市場 A）；AI 封膠市占不流失；增量營益率 +3pt；次年營收取最近 12 個月接單",
          "B": UMT("情境 B（平平）：上游 B（2028 顆數 ×{28}、2029 ×{29}；設備市場 B " + str(PEAK["B"]) + " 見頂）；市占流失 3pt；增量營益率＝迴歸；次年營收取公司說法"),   # v0.3.9：係數改讀 um28_B／um29_B（原寫死 ×0.8／0.85）
          "C": UMT("情境 C（不如預期）：上游 C（2028 顆數 ×{28}、2029 ×{29}；設備市場 C " + str(PEAK["C"]) + " 見頂）；市占流失 8pt；增量營益率 −5pt；次年營收由在手訂單推算", "C")}
PB = {}; r0 = 60
for s in SC:
    PB[s] = engine(PL, r0, TITLES[s], scn=s)
    r0 = PB[s]["end"] + 2
    if s == "A": defname("sc_A", f"PL!$D${PB['A']['sc']}"); defname("kh_A", f"PL!$C${PB['A']['kh']}"); defname("kl_A", f"PL!$C${PB['A']['kl']}")
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026", "FY2027", "FY2028", "FY2029", "說明"])
sr = 4; SUMR = {}
for s in SC:
    PL.cell(sr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD; sr += 1
    for key, lab, unit, fmt in (("rev", "營收", "¥B", "#,##0.0"), ("semi", "  半導體製造裝置事業", "¥B", "#,##0.0"), ("eai", "    AI 封膠（HBM＋2.5D）", "¥B", "#,##0.0"), ("mn", "    非 AI 封膠設備與模具", "¥B", "#,##0.0"),
                                ("os", "    其他半導體（切割等）", "¥B", "#,##0.0"), ("ts", "  新事業（TSS 等）", "¥B", "#,##0.0"), ("md", "  醫療器材", "¥B", "#,##0.0"), ("ls", "  雷射", "¥B", "#,##0.0"),
                                ("aish", "AI 封膠占營收", "%", "0.0%"), ("oi", "營業利益", "¥B", "#,##0.0"), ("oim", "營業利益率", "%", "0.0%"),
                                ("ni", "淨利", "¥B", "#,##0.00"), ("eps", "EPS", "¥", "#,##0.0"), ("revd", "對照：營收（只用驅動，無錨點）", "¥B", "#,##0.0")):
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in range(2025, 2030):
            PL[f"{FYC[y]}{sr}"] = f"={FYC[y]}{PB[s][key]}"; PL[f"{FYC[y]}{sr}"].number_format = fmt
        SUMR[(s, key)] = sr; sr += 1
    PL.cell(sr, 1, "    訂單補足（不拆產品）"); PL.cell(sr, 2, "¥B")   # v0.4.0：寫在原本的空白列
    for y in range(2027, 2030):
        PL[f"{FYC[y]}{sr}"] = f"={FYC[y]}{PB[s]['sup']}"; PL[f"{FYC[y]}{sr}"].number_format = "#,##0.0"
    SUMR[(s, "sup")] = sr; sr += 1
PL.cell(sr, 1, "核對：三情境 FY2025 − 實績、FY2026 − 錨點（應為 0）"); PL[f"C{sr}"] = "=" + "+".join(f"C{PB[s]['chk']}" for s in SC); PL[f"C{sr}"].number_format = "0.000"
PL_CHK = sr
assert sr < 58

# ---------------- Ord（v0.4.0）：FY2027 營收對齊公司說法與在手訂單；FY2028–29 的銜接 ----------------
OD = wb.create_sheet("Ord")
OD["A1"] = "Ord — 在手訂單與次年營收（v0.4.0；十億日圓）。FY2027 三情境營收取公司說法或在手訂單推算；高於產能增量推導的部分列為「訂單補足」，FY2028–29 依延續比例保留"; OD["A1"].font = BOLD
hdr(OD, 3, ["A. 營收 ÷ 期初在手訂單（過去怎麼轉成營收）", "FY2024", "FY2025", "FY2026（公司指引）", "說明"])
for i_, (lab_, fs_, fm_, nt_) in enumerate((
        ("全年接單", ["=ord_25/(1+ord_yoy25)", "=ord_25", None], "#,##0.0", "FY2024 由 FY2025 接單與年增率倒推"),
        ("期末在手訂單", ["=C5-C4+C6", "=bl_25", None], "#,##0.0", "FY2024 期末＝FY2025 期末 − FY2025 接單＋FY2025 營收（未計匯率）"),
        ("營收", ["=Hist!B14", "=Hist!B15", "=g26_rev"], "#,##0.0", "實績；FY2026 為公司指引"),
        ("期初在手訂單", ["=B5-B4+B6", "=B5", "=bl_25"], "#,##0.0", ""),
        ("營收 ÷ 期初在手訂單", ["=B6/B7", "=C6/C7", "=D6/D7"], "0.00", "三年最低值用在保守情境")), 4):
    OD.cell(i_, 1, lab_); OD.cell(i_, 5, nt_)
    for c_, f_ in zip("BCD", fs_):
        if f_: OD[f"{c_}{i_}"] = f_; OD[f"{c_}{i_}"].number_format = fm_
OD["A9"] = "三年最低"; OD["B9"] = "=MIN(B8:D8)"; OD["B9"].number_format = "0.00"; defname("conv_min", "Ord!$B$9")
OD["A11"] = "B. FY2027 營收：三種算法"; OD["A11"].font = BOLD
for i_, (lab_, f_, fm_, nt_) in enumerate((
        ("FY2026 期末在手訂單（下半接單退回年初計畫）", "=bl_26h1-h2g_rev+ord_h2C", "#,##0.0", "9 月底在手 − 下半指引營收＋下半接單"),
        ("① 公司說法（基準情境採用）", "=rev27_B", "#,##0.0", "社長：依目前接單速度約 800 億日圓"),
        ("② 在手訂單 × 過去最低轉換率（保守情境採用）", "=B12*conv_min", "#,##0.0", "下半接單比上半少 45%"),
        ("③ 最近 12 個月接單（樂觀情境採用）", "=rev27_A", "#,##0.0", "＝FY2025 下半＋FY2026 上半接單；目前需求的速度"),
        ("最近一季營收 × 4（對照）", "=(h1_rev-q1_rev)*4", "#,##0.0", ""),
        ("產能增量推導的 FY2027 營收（基準情境，補足前）", f"=PL!E{PB['B']['rev']}-PL!E{PB['B']['sup']}", "#,##0.0", "只用這條推導，FY2027 會低於 FY2026，和訂單矛盾"),
        ("要維持產能推導的水準，下半接單只能有（合計）", "=B17/conv_min-bl_26h1+h2g_rev", "#,##0.0", "上半實際接單 54.8")), 12):
    OD.cell(i_, 1, lab_); OD.cell(i_, 2, f_).number_format = fm_; OD.cell(i_, 5, nt_)
OD["A20"] = "C. FY2028 以後銜接的依據"; OD["A20"].font = BOLD
for i_, (lab_, f_, fm_, nt_) in enumerate((
        ("過去十年單年營收最大跌幅", "=MIN(D21:L21)", "0.0%", "FY2019；右側為 FY2017–FY2025 各年年增率"),
        ("營收跳升後四年的平均 ÷ 跳升年（FY2022–25 ÷ FY2021）", "=AVERAGE(Hist!B12:B15)/Hist!B11", "0.00", "FY2021 營收跳升 71%，之後四年（含接單下滑的 2023 年）都守住新水準"),
        ("只改 FY2027 時，FY2028 營收年增（基準情境）", f"=(PL!F{PB['B']['rev']}-PL!F{PB['B']['sup']})/PL!E{PB['B']['rev']}-1", "0.0%", "比過去十年任何一年都差，所以不當基準，列為低案"),
        ("本版基準：FY2028 營收年增", f"=PL!F{PB['B']['rev']}/PL!E{PB['B']['rev']}-1", "0.0%", "形狀取自產能推導（HBM、CoWoS、設備市場），水準取自 FY2027"),
        ("公司長期目標：2032 年 3 月期營收 1,000 億日圓，由 FY2027 算起的年成長", "=(100/rev27_B)^(1/4)-1", "0.0%", "公司說法，只作對照；法說會稱產能可到約 1,000 億日圓")), 21):
    OD.cell(i_, 1, lab_); OD.cell(i_, 2, f_).number_format = fm_; OD.cell(i_, 5 if i_ != 21 else 13, nt_)
for j_, r_ in enumerate(range(7, 16)): OD.cell(21, 4 + j_, f"=Hist!B{r_}/Hist!B{r_ - 1}-1").number_format = "0.0%"
hdr(OD, 28, ["D. 補足比例（訂單補足 ÷ 產能推導營收）", "FY2027", "FY2028", "FY2029", "說明"])
if SIL.COORD_ALT:   # 另一側讀數：補足比例用未縮放的推導計算（FY2027 的公司說法不因上游讀數不同而改），區塊放本頁下方
    PBK = {s_: engine(OD, 60 + 60 * n_, f"補足比例用：情境 {s_} 未縮放推導", scn=s_, noalt=True) for n_, s_ in enumerate(SC)}; _ob_ = "Ord!"
else:
    PBK, _ob_ = PB, "PL!"
for i_, s_ in enumerate(SC, 29):
    OD.cell(i_, 1, f"情境 {s_}（{SCN[s_]}）")
    _dr = "+".join(f"{_ob_}E{PBK[s_][k]}" for k in ("eai", "mn", "os", "ts", "md", "ls"))
    OD[f"B{i_}"] = f"=rev27_{s_}/({_dr})-1"
    OD[f"C{i_}"] = f"=B{i_}*carry_{s_}"; OD[f"D{i_}"] = f"=C{i_}"
    OD[f"E{i_}"] = "FY2027＝目標營收 ÷ 推導營收 − 1；FY2028–29＝前者 × 延續比例"
    for c_, y_ in zip("BCD", (27, 28, 29)):
        OD[f"{c_}{i_}"].number_format = "0.0%"; defname(f"ordk{s_}_{y_}", f"Ord!${c_}${i_}")
OD.column_dimensions["A"].width = 62
for c_ in "BCD": OD.column_dimensions[c_].width = 14
OD.column_dimensions["E"].width = 60
PL.column_dimensions["A"].width = 50; PL.column_dimensions["B"].width = 14; PL.column_dimensions["J"].width = 50
for c in "CDEFGHI": PL.column_dimensions[c].width = 13

# --- PL：延伸到 FY2032（收斂法） ---
p0 = PL.max_row + 2   # v0.4.0：情境 C 區塊末列加「訂單補足」後，延伸區塊位置不變
PL.cell(p0, 1, "延伸到 FY2032：FY2025–FY2029 引用本頁頂端摘要；灰底 FY2030–FY2032 為收斂法，非驅動因子推導").font = BOLD
PL.cell(p0 + 1, 1, "收斂法：營收年增由 FY2029 年增線性收斂到 FY2032 的長期成長（A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt）；淨利率由 FY2029 線性收斂（A＝FY2029、B＝FY2029 與十年平均的中點、C＝十年平均 nim10）；股數維持 FY2029（EPS 與淨利同比例）")
EXTC = {y: chr(ord("C") + y - 2025) for y in range(2025, 2033)}
hdr(PL, p0 + 2, ["情境（延伸）", "單位", "FY2025A", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030（收斂）", "FY2031（收斂）", "FY2032（收斂）", "說明"])
EXT = {}; pr = p0 + 3; gadd = {"A": "+0.02", "B": "", "C": "-0.02"}
for s in SC:
    PL.cell(pr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD; pr += 1
    R = {k: pr + i for i, k in enumerate(("rev", "g", "nim", "ni", "eps"))}
    for k, lab in (("rev", "營收"), ("g", "  營收年增"), ("nim", "  淨利率（淨利 ÷ 營收）"), ("ni", "淨利（收斂法延伸）"), ("eps", "EPS（延伸）")):
        PL.cell(R[k], 1, lab); PL.cell(R[k], 2, {"rev": "¥B", "ni": "¥B", "eps": "¥"}.get(k, "%"))
    for y in range(2025, 2033):
        c = EXTC[y]; pc = EXTC.get(y - 1)
        if y <= 2029:
            PL[f"{c}{R['rev']}"] = f"={FYC[y]}{SUMR[(s, 'rev')]}"; PL[f"{c}{R['ni']}"] = f"={FYC[y]}{SUMR[(s, 'ni')]}"
            PL[f"{c}{R['eps']}"] = f"={FYC[y]}{SUMR[(s, 'eps')]}"; PL[f"{c}{R['nim']}"] = f"={c}{R['ni']}/{c}{R['rev']}"
            if y > 2025: PL[f"{c}{R['g']}"] = f"={c}{R['rev']}/{pc}{R['rev']}-1"
        else:
            k = y - 2029
            mT = {"A": f"$G{R['nim']}", "B": f"($G{R['nim']}+nim10)/2", "C": "nim10"}[s]
            PL[f"{c}{R['g']}"] = f"=$G{R['g']}+((tp_g{gadd[s]})-$G{R['g']})*{k}/3"
            PL[f"{c}{R['rev']}"] = f"={pc}{R['rev']}*(1+{c}{R['g']})"
            PL[f"{c}{R['nim']}"] = f"=$G{R['nim']}+({mT}-$G{R['nim']})*{k}/3"
            PL[f"{c}{R['ni']}"] = f"={c}{R['rev']}*{c}{R['nim']}"
            PL[f"{c}{R['eps']}"] = f"=$G{R['eps']}*{c}{R['ni']}/$G{R['ni']}"
            for kk in R: PL[f"{c}{R[kk]}"].fill = FADE
        for kk, fm in (("rev", "#,##0.0"), ("g", "0.0%"), ("nim", "0.0%"), ("ni", "#,##0.00"), ("eps", "#,##0.0")):
            if PL[f"{c}{R[kk]}"].value is not None: PL[f"{c}{R[kk]}"].number_format = fm
    PL.cell(R["rev"], 11, "FY2030 起為收斂法，非驅動因子推導")
    EXT[s] = R; pr += 6
PL.column_dimensions["K"].width = 40

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — 估值。第 0 節為目標價（DCF 與 Comparable 加權）；第 1–6 節為十年 P/E、循環位置規則值（設備股共用規則：見頂年 25 分位、中段中位數、谷底 75 分位）與目前倍數"
V["A2"] = "P/E 定義（自算）：日曆年底收盤價 ÷ 「當期會計年度」公司公布的基本 EPS（例：2025-12 對 FY2025＝2026年3月期）。價格與 EPS 皆以 2024-10-01 一股分三股調整"
MF = "#,##0"; YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
# 第 1–6 節先寫在第 60 列起（第 0 節要引用 P/E 範圍），第 0 節放最前面（第 4 列起）
b1 = 60
V.cell(b1, 1, "1. 10 年 P/E（年底）").font = BOLD
hdr(V, b1 + 1, ["年底", "收盤價（分割調整後）", "來源2：株探 年足終值", "兩者差距", "當期 FY EPS（調整後）", "P/E 當期", "P/E（去掉 2019；敏感度用）", "", "標記", "說明"])
PX = {2016: (549.00, 548), 2017: (730.00, 729), 2018: (194.33, 194), 2019: (394.00, 393), 2020: (700.33, 700), 2021: (1081.67, 1081),
      2022: (563.33, 563), 2023: (2376.67, 2376), 2024: (1546.00, 1546), 2025: (2150.00, 2150)}
p1 = b1 + 2
for i, y in enumerate(range(2016, 2026), p1):
    a, k = PX[y]
    V.cell(i, 1, f"{y}-12"); V.cell(i, 2, a).font = BLUE; V.cell(i, 3, k).font = BLUE; V.cell(i, 4, f"=B{i}/C{i}-1")
    V.cell(i, 5, f"=Hist!J{i - p1 + 6}"); V.cell(i, 6, f"=B{i}/E{i}")
    for c, fm in (("B", "#,##0.00"), ("C", "#,##0"), ("D", "0.00%"), ("E", "#,##0.00"), ("F", "0.0")): V[f"{c}{i}"].number_format = fm
    V.cell(i, 9, "Verified")
    if y != 2019:   # v0.3.9（A01-towa-01）：G 欄＝去掉 2019 年（極端值）的 P/E，供敏感度分位（取代聯集運算子）
        V.cell(i, 7, f"=F{i}").number_format = "0.0"
    V.cell(i, 10, "來源1：Yahoo Finance 月線 12 月 Close（已依 2024 年分割調整）；來源2：株探 年足（取整）；EPS：Hist 頁" if y == 2016 else ("FY2019 EPS 僅 4.92（淨利 3.7 億），P/E 80 倍為極端值" if y == 2019 else ""))
PE = f"F{p1}:F{p1 + 9}"
q = p1 + 11
V.cell(q, 1, "兩個價格來源可能共用同一資料商（不完全獨立）；10 年都有價格，無缺年。"); q += 2
V.cell(q, 1, "2. 分位（10 年）").font = BOLD; hdr(V, q + 1, ["統計", "P/E 當期", "用途"])
for i, (nm, p, use) in enumerate((("25 分位", 0.25, "見頂年"), ("中位數", 0.5, "中段"), ("75 分位", 0.75, "谷底")), q + 2):
    V.cell(i, 1, nm); V.cell(i, 2, f"=PERCENTILE({PE},{p})").number_format = "0.0"; V.cell(i, 3, use)
defname("pe_peak", f"Val!$B${q + 2}"); defname("pe_mid", f"Val!$B${q + 3}"); defname("pe_trough", f"Val!$B${q + 4}")
PCT_ROWS = (q + 1, q + 4)
V.cell(q + 5, 1, "年數"); V[f"B{q + 5}"] = f"=COUNT({PE})"
V.cell(q + 6, 1, "敏感度：去掉 2019 年（極端值）時 25／50／75 分位")
for j, p in enumerate((0.25, 0.5, 0.75)):
    V.cell(q + 6, 2 + j, f"=PERCENTILE(G{p1}:G{p1 + 9},{p})").number_format = "0.0"   # v0.3.9（A01-towa-01）：原聯集 (F..:F..,F..:F..) 經 LibreOffice 存成波浪號，Excel 無法開檔；改讀 G 欄輔助欄
q += 8
V.cell(q, 1, "3. FY2027 的循環位置（設備股共用規則；見頂年度讀設備市場模型，不在本模型另訂）").font = BOLD
V.cell(q + 1, 1, CP.rule_text(PEAK)); CYCR = q + 1
hdr(V, q + 2, ["情境", "設備市場見頂年度", "FY2027 對照日曆年", "判定", "倍數"]); CYH = q + 2
POS = {}
for i, s in enumerate(SC, q + 3):
    V.cell(i, 1, s); V.cell(i, 2, f"=pk_{s}"); V.cell(i, 3, 2027).font = BLUE
    V.cell(i, 4, "=" + CP.excel_rule(f"C{i}", f"pk_{s}"))
    V.cell(i, 5, f'=IF(D{i}="見頂",pe_peak,IF(D{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"; POS[s] = i
q += 7
V.cell(q, 1, "4. 隱含股價（FY2027 EPS × 依判定的倍數；其餘倍數僅供參考）").font = BOLD
hdr(V, q + 1, ["情境", "EPS 年度", "EPS", "倍數類型", "倍數", "隱含股價", "相對現價", "備註"]); VH = q + 1
vr = q + 2; VAL = {}; V4 = vr
for s in SC:
    for y, f, nm in ((2027, f"E{POS[s]}", None), (2027, "pe_peak", "參考：25 分位"), (2027, "pe_mid", "參考：中位數"), (2027, "pe_trough", "參考：75 分位"), (2028, "pe_mid", "參考：FY2028 × 中位數")):
        V.cell(vr, 1, s); V.cell(vr, 2, f"FY{y}"); V.cell(vr, 3, f"=PL!{FYC[y]}{SUMR[(s, 'eps')]}").number_format = "#,##0.0"
        V.cell(vr, 4, nm if nm else f"=\"規則值：\"&D{POS[s]}"); V.cell(vr, 5, f"={f}").number_format = "0.0"
        V.cell(vr, 6, f"=C{vr}*E{vr}").number_format = "#,##0"; V.cell(vr, 7, f"=F{vr}/px-1").number_format = "0%"
        if nm is None:
            for c in range(1, 9): V.cell(vr, c).fill = KEY
            VAL[s] = vr
        vr += 1
V4E = vr - 1
q = vr + 1
V.cell(q, 1, "5. 目前倍數（僅供參考）").font = BOLD; hdr(V, q + 1, ["項目", "A／數值", "B", "C", "備註"]); CMH = q + 1
fr = q + 2; CUR = {}
for key, nm, fs, fm, note in (("px", "現價（2026-11-04 收盤）", ["=px"], "#,##0", "Yahoo Finance 日線收盤 2026-11-04"),
                        ("pe25", "P/E：現價 ÷ FY2025 EPS 61.22", ["=px/a25_eps"], "0.0", "上一個會計年度（營益率 12.7% 的低點年）"),
                        ("pettm", "P/E：現價 ÷ 近 12 月 EPS（FY25 Q3–Q4＋FY26 上半）", ["=px/(Q!D7+Q!E7+Q!H7)"], "0.0", "近 12 月 EPS ＝ 10.37＋26.20＋51.08 ＝ 87.65（Derived；v0.3.6 滾入第二季；v0.3.5 為至第一季 90.36）"),
                        ("peg", "P/E：現價 ÷ 公司 FY2026 指引 EPS", ["=px/g26_eps"], "0.0", "命題中的指引本益比（指引 EPS 2026-11-06 上修 93.30 → 119.95）"),
                        ("sa", "遠期 P/E：stockanalysis（共識，2026-09-25）", ["=sa_fpe"], "0.0", "參考，不用於估值；當時股價 2,193"),
                        ("pe27", "現價 ÷ FY2027 EPS（模型）", [f"=px/PL!{FYC[2027]}{SUMR[(s, 'eps')]}" for s in SC], "0.0", "A／B／C"),
                        ("pe28", "現價 ÷ FY2028 EPS（模型）", [f"=px/PL!{FYC[2028]}{SUMR[(s, 'eps')]}" for s in SC], "0.0", "A／B／C")):
    V.cell(fr, 1, nm)
    for j, f in enumerate(fs): V.cell(fr, 2 + j, f).number_format = fm
    V.cell(fr, 5, note); CUR[key] = fr; fr += 1
q = fr + 1
V.cell(q, 1, "6. 舊法：規則值情境加權（參考，不是目標價）").font = BOLD; OLD = q
hdr(V, q + 1, ["項目", "數值", "", "", "說明"])
V.cell(q + 2, 1, "規則值情境加權價（12 個月；參考）"); V.cell(q + 2, 2, f"=tp_wA*F{VAL['A']}+tp_wB*F{VAL['B']}+tp_wC*F{VAL['C']}").number_format = MF
V.cell(q + 2, 5, "權重 × 各情境規則值（第 4 節）")
V.cell(q + 3, 1, "相對現價（規則值情境加權價 ÷ 現價 − 1）"); V.cell(q + 3, 2, f"=B{q + 2}/px-1").number_format = "0.0%"
V.cell(q + 4, 1, "規則值方法"); V.cell(q + 4, 2, "各情境 FY2027 EPS × 十年（2016–2025 年底）P/E 依循環位置取分位（設備股共用規則）。十年倍數多數來自 AI 前（營收 250–310 億日圓、營益率 3–14%），2019 年 80 倍為極端值；隱含價約為 FY2027 年底（2028-03）的價格、未折現")
OLDE = q + 4

# --- 第 0 節：目標價（第 4 列起） ---
T = {}
def tset(rr, key, label, fs, fmt, note=""):
    V.cell(rr, 1, label); T[key] = rr
    for c, f in zip("BCD", fs):
        if f is None: continue
        V[f"{c}{rr}"] = f; V[f"{c}{rr}"].number_format = fmt
    if note: V[f"E{rr}"] = note
t0 = 4
V.cell(t0, 1, "0. 目標價").font = BOLD; T["top"] = t0
# v0.3（2026-11-05）：0.1 改為標準版 DCF（無槓桿自由現金流 FCFF＋WACC；tools/fcff_dcf.py；明細在 DCF 頁）。摘要 18 列寫在舊 0.1 節位置（第 5–22 列），0.2 節以後列號不變。
EPSR, CFR = {}, {}
EPSPL = lambda s_, y: f"PL!{EXTC[y]}{EXT[s_]['eps']}"
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = ("DCF — 標準版（v0.3）：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例；FY2026 只計評價日後一季）；"
              "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py；規格 docs/plan/個股DCF標準規格.md")
DCFW["A2"] = ("EBIT：FY2026–FY2029 取 PL 推導區塊「營業利益」；FY2030–FY2032（PL 延伸表只有淨利）由淨利還原：EBIT＝淨利 ÷ nioi（與 PL「淨利＝營業利益 × nioi」同一口徑）。稅率各年同用 tax_w（近三年平均有效稅率）。"
              "模型無折舊與資本支出項目：折舊、資本支出用近三年實績占營收比例（資本支出 FY2027 起線性收斂到穩態）；營運資金：近三年平均占營收 × 營收增量。")
FY_X = list(range(2026, 2033))
_eb = lambda s_, y: f"PL!{FYC[y]}{PB[s_]['oi']}" if y <= 2029 else f"=PL!{EXTC[y]}{EXT[s_]['ni']}/nioi"
DPATHS = [dict(name=s_, label=f"情境 {s_}（{SCN[s_]}）", rev={y: f"PL!{EXTC[y]}{EXT[s_]['rev']}" for y in FY_X}, rev0=f"PL!{EXTC[2025]}{EXT[s_]['rev']}",
               ebit={y: _eb(s_, y) for y in FY_X}, tax={y: "tax_w" for y in FY_X}, ebit_note="FY2030 起＝淨利 ÷ nioi") for s_ in SC]
RDCF = FD.write_detail(DCFW, 4, DPATHS, FY_X, 0.25, title="三情境 FCFF 明細（¥B；FY2026＝2026-04～2027-03，評價日 2026-12-31 後只計一季）", stub=True)   # v0.3.2：stub 期淨現金滾到評價日（模型無資本支出／折舊列，維持占營收比例）
RDCF["end"] = FD.write_checks(DCFW, RDCF["end"], nc_bs="32.148+7.554505-19.06-(0.199432+0.352501)",
                              nc_note="2026-09-30 資產負債表（¥B；公司第 2 四半期決算短信 p.4–5；v0.3.6 起，以 stub 期滾到評價日 2026-12-31）：現金及び預金 32.148＋投資有価証券 7.554505（2026 年 3 月期決算短信 p.8，2026-03-31，最近一次單列；v0.3.10 起）− 借入金 19.06 − リース債務（0.199432＋0.352501；同短信 p.9，2026-03-31；v0.3.10 起，原以リース資産純額 1.192 代理）") + 1
DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGHI": DCFW.column_dimensions[_c].width = 13
assert FD.summary_rows(stub=True) <= 20   # 摘要寫在第 5–24 列，0.2 節第 26 列不動
SDCF = FD.write_summary(wb, V, t0 + 1, RDCF, list(SC), ["tp_wA", "tp_wB", "tp_wC"], fmt=MF, beta_note="自算產業 β 重新加槓桿",
                        title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；v0.3.2；FY2026 評價日後一季至 FY2032 明確期＋永續；明細見 DCF 頁）")
T.update(h01=t0 + 1, hd1=SDCF["h"], dcfv=SDCF["dcfv"], dcf12=SDCF["v12"], dcftp=SDCF["dcf"], tvsh=SDCF["tvsh"], mult=SDCF["mult"])
rr = t0 + 10
q = rr + 12
V.cell(q, 1, "0.2 Comparable（市場主流同業前瞻 P/E）").font = BOLD; T["h02"] = q
hdr(V, q + 1, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"]); T["phd"] = q + 1
SAS = "stockanalysis.com statistics：Forward PE（分析師共識；價格日期如左；本 repo hanmi／disco 同值）"
SAS = "2026-11-04 收盤（Yahoo Finance 日線收盤）÷ stockanalysis.com 前瞻 EPS（＝取得日價格 ÷ Forward PE；第三輪修正第 26、35 項）"
PEERS = [("Disco", "6146.T", "=47370/(49290/26.01)", "2026-11-04", SAS + "：取得日 10-23 ¥49,290"), ("東京精密（Accretech）", "7729.T", "=14920/(18405/21.86)", "2026-11-04", SAS + "：取得日 09-29 ¥18,405"),
         ("ASMPT（封膠與鍵合競爭者）", "0522.HK", "=112.6/(171/30.26)", "2026-11-04", SAS + "：取得日 09-23 HK$171.00"), ("BE Semiconductor（BESI）", "BESI.AS", "=152/(147.25/24.30)", "2026-11-04", SAS + "：取得日 10-26 €147.25"),
         ("Kulicke & Soffa", "KLIC", "=68.44/(73.71/12.61)", "2026-11-04", SAS + "：取得日 10-23 $73.71")]
for i, (nm, tk, pe, dt, src) in enumerate(PEERS, q + 2):
    V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
    V.cell(i, 4, dt); V.cell(i, 5, src); V.cell(i, 6, "Interested-party")
T["p1"] = q + 2; T["pl"] = q + 1 + len(PEERS)
q = T["pl"] + 1
tset(q, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C{T['p1']}:C{T['pl']})", None, None], "0.0", "後段設備同業：日本 Disco、東京精密；封裝設備 ASMPT（封膠直接競爭者）、BESI、Kulicke & Soffa。同業名單不含中國 A 股")
fwd = {2027: "ntm_a", 2028: "ntm_b", 2029: "ntm_c"}
feps = lambda s_: "(" + "+".join(f"{w}*{EPSPL(s_, y)}" for y, w in fwd.items()) + ")"   # v0.3：情境 EPS 改直接讀 PL 延伸表
tset(q + 1, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=tp_wA*" + feps("A") + "+tp_wB*" + feps("B") + "+tp_wC*" + feps("C"), None, None], "#,##0.0",
     "目標時點（股價日＋12 個月）起算的未來 12 個月；FY2027／FY2028／FY2029 的權重 ntm_a／ntm_b／ntm_c 由股價日自動算（In 頁「目標時點」；會計年度 3 月底結束）")
tset(q + 2, "comptp", "Comparable 目標價", [f"=B{q}*B{q + 1}", None, None], MF, "同業中位數 × 上列 EPS")
q += 4
V.cell(q, 1, "0.3 結論").font = BOLD; T["h03"] = q
hdr(V, q + 1, ["項目", "數值", "", "", "說明"]); T["hd3"] = q + 1
q += 2
tset(q, "tpw", "目標價（DCF 與 Comparable 加權）", [f"=tp_w_dcf*B{T['dcftp']}+(1-tp_w_dcf)*B{T['comptp']}", None, None], MF, "tp_w_dcf × DCF 目標價＋（1 − tp_w_dcf）× Comparable 目標價；tp_w_dcf 見 In 頁")
tset(q + 1, "comp2", "Comparable 目標價（市場主流同業法）", [f"=B{T['comptp']}", None, None], MF, "引用 0.2")
tset(q + 2, "cons", "市場共識目標價", ["=cons_tp", None, None], MF, "investing.com 共識頁（2026-12-24 讀取）：平均約 2,933、區間 2,500–3,800")
tset(q + 3, "upw", "上檔空間：加權目標價", [f"=B{q}/px-1", None, None], "0.0%", "現價＝In 頁 px（2026-11-04 收盤）")
tset(q + 4, "upc", "上檔空間：Comparable 目標價", [f"=B{q + 1}/px-1", None, None], "0.0%")
tset(q + 5, "geps", "與市場共識目標價的差距：EPS 因素", [f"=B{T['feps']}/cons_feps-1", None, None], "0.0%", "本模型 12 個月後前瞻 EPS ÷ 共識前瞻 EPS − 1；共識前瞻 EPS＝FY2026 共識淨利 8.70 ÷ 股數，早約一年半")
tset(q + 6, "gmul", "與市場共識目標價的差距：倍數因素", [f"=(cons_tp/cons_feps)/B{T['pmed']}-1", None, None], "0.0%")
V[f"E{q + 6}"] = f'="共識目標價 ÷ 共識前瞻 EPS 隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B{T["pmed"]},"0.0")&"x"'
tset(q + 7, "band", "價格帶（DCF 不如預期～順利）", [f'=TEXT(D{T["dcf12"]},"#,##0")&"～"&TEXT(B{T["dcf12"]},"#,##0")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
tset(q + 8, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）",
     [f"=IF(px/{EPSPL(s_, 2028)}<MIN({PE}),0,IF(px/{EPSPL(s_, 2028)}>MAX({PE}),1,PERCENTRANK({PE},px/{EPSPL(s_, 2028)})))" for s_ in SC], "0%",
     "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 1 節當期口徑）的分位；只作檢查，不進目標價")
V.cell(q + 9, 1, "目標價方法"); T["meth"] = q + 9
V[f"B{q + 9}"] = ("DCF（v0.3 標準版）：無槓桿自由現金流 FCFF＝NOPAT（營業利益 ×（1 − 近三年有效稅率））＋折舊 − 資本支出 − 營運資金增加（折舊、資本支出、營運資金用近三年實績占營收比例），以 WACC 折到 2026-12-31（期中慣例；FY2026 只計評價日後一季；淨現金取 2026-09-30 資產負債表以 stub 期滾到評價日），"
                  "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, 日本 10 年期公債殖利率)、RONIC＝WACC；β＝自算 JP 半導體設備產業無槓桿 β（Blume 調整）重新加槓桿，ERP 5%＋日本 CRP（DCF 頁、tools/fcff_dcf.py）。"
                  "Comparable：Disco、東京精密、ASMPT、BESI、Kulicke & Soffa 前瞻 P/E 中位數 × 12 個月後前瞻 EPS。偏誤：設備業營運資金占營收約五成，營收成長期 FCFF 偏低；"
                  "同業中 Disco、ASMPT、BESI 的利潤率與 AI 曝險高於 TOWA（偏高估 Comparable）；十年倍數多來自 AI 前的小型股時期。")
for k in ("dcftp", "comptp", "tpw"): V[f"B{T[k]}"].fill = KEY
assert q + 9 < b1 - 1, (q + 9, b1)
V.column_dimensions["A"].width = 52
for c in "BCDEFGHI": V.column_dimensions[c].width = 15
V.column_dimensions["E"].width = 60; V.column_dimensions["J"].width = 70

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A）：對 FY2027、FY2028 營收與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方，與 PL 同一引擎；校準會跟著重算）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收 ¥B", "FY2027 EPS ¥", "相對基準", "FY2028 營收 ¥B", "FY2028 EPS ¥", "相對基準", "FY2027 AI 占營收", "FY2026 EPS ¥", "相對基準"])
cases = [("AI 錨點 7.0（−30%）", "ai_25 低", dict(ai="ai_25_lo")), ("AI 錨點 13.0（+30%）", "ai_25 高", dict(ai="ai_25_hi")),
         ("HBM 比重 35%", "w_hbm 低", dict(w="w_hbm_lo")), ("HBM 比重 65%", "w_hbm 高", dict(w="w_hbm_hi")),
         ("汰換／升級比例 5%", "dlt 低", dict(dlt="dlt_lo")), ("汰換／升級比例 15%", "dlt 高", dict(dlt="dlt_hi")),
         ("晶粒容量 低", "den 低欄", dict(den="_lo")), ("晶粒容量 高", "den 高欄", dict(den="_hi")),
         ("堆疊層數 低（同位元更多堆疊）", "stk 低欄", dict(stk="_lo")), ("堆疊層數 高", "stk 高欄", dict(stk="_hi")),
         ("CY2030–31 需求年增 0%", "g_tail 低", dict(tail="g_tail_lo")), ("CY2030–31 需求年增 20%", "g_tail 高", dict(tail="g_tail_hi")),
         ("CoWoS 2025 600 千片", "cw_25 低", dict(cw25="cw_25_lo")),
         ("CY2030 封裝設備年增 0%", "g_pk_tail 低", dict(pkt="g_pk_tail_lo")), ("CY2030 封裝設備年增 10%", "g_pk_tail 高", dict(pkt="g_pk_tail_hi")),
         ("新事業年增 0%", "g_tss 低", dict(gtss="g_tss_lo")), ("新事業年增 6%", "g_tss 高", dict(gtss="g_tss_hi")),
         ("AI 封膠市占流失 8pt（C 的值）", "shl_C", dict(shl="shl_C")), ("AI 封膠市占流失 12pt", "shl_C 高", dict(shl="shl_C_hi")),
         ("增量營益率 −5pt", "im 低", dict(im="im_lo")), ("增量營益率 +5pt", "im 高", dict(im="im_hi")),
         ("增量營益率調整取 C 的 −5pt", "ima_C", dict(ima="ima_C")),
         ("淨利÷營業利益 0.65", "nioi 低", dict(nioi="nioi_lo")), ("淨利÷營業利益 0.72", "nioi 高", dict(nioi="nioi_hi")),
         ("FY2026 錨點 −5%（下半指引）", "g_anc 低", dict(ganc="g_anc_lo")), ("FY2026 錨點 +8%（下半指引）", "g_anc 高", dict(ganc="g_anc_hi")),
         ("錨點差額不延續到 FY2027", "非 AI 基期回到驅動推導", dict(carry="0"))]
def put_case(i, name, setting, R, pre=""):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    SE[f"C{i}"] = f"={pre}{FYC[2027]}{R['rev']}"; SE[f"D{i}"] = f"={pre}{FYC[2027]}{R['eps']}"; SE[f"F{i}"] = f"={pre}{FYC[2028]}{R['rev']}"; SE[f"G{i}"] = f"={pre}{FYC[2028]}{R['eps']}"
    SE[f"E{i}"] = f"=D{i}/D$4-1"; SE[f"H{i}"] = f"=G{i}/G$4-1"; SE[f"I{i}"] = f"={pre}{FYC[2027]}{R['aish']}"
    SE[f"J{i}"] = f"={pre}{FYC[2026]}{R['eps']}"; SE[f"K{i}"] = f"=J{i}/J$4-1"
    for c in "CF": SE[f"{c}{i}"].number_format = "#,##0.0"
    for c in "DGJ": SE[f"{c}{i}"].number_format = "#,##0.0"
    for c in "EHIK": SE[f"{c}{i}"].number_format = "0.0%"
put_case(4, "基準（情境 A）", "PL 區塊 A", PB["A"], "PL!")
base_row = 70
for n, (nm, setting, ov) in enumerate(cases):
    Rn = engine(SE, base_row + n * 60, f"案例區塊：{nm}（情境 A）", scn="A", **ov)
    put_case(5 + n, nm, setting, Rn)
nn = 5 + len(cases)
put_case(nn, "情境 B", "上游 B；市占流失 3pt；增量營益率＝迴歸", PB["B"], "PL!")
put_case(nn + 1, "情境 C", "上游 C；市占流失 8pt；增量營益率 −5pt", PB["C"], "PL!")
SENS_LAST = nn + 1
SE.cell(nn + 3, 1, "讀法：校準在 FY2025 進行，所以改變 AI 錨點、HBM 比重、汰換比例等參數時，FY2025 仍等於實績，只改變之後的路徑形狀；FY2026 錨定上半實績＋下半公司指引，只受 g_anc（作用於下半）影響。")
assert nn + 3 < base_row
# 目標價參數
s0 = SE.max_row + 3
# v0.3：目標價參數敏感度改為標準版 DCF 的標準案例（tools/fcff_dcf.py；每格為閉式公式，與 DCF 頁明細同式）；舊 tp_r／tp_g 案例刪除
_TS = FD.write_sens(SE, s0, RDCF, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${T['comptp']}", base_ref=f"Val!$B${T['tpw']}", fmt=MF,
                    title="目標價參數敏感度（v0.3 標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）；基準＝三情境加權（Val 頁第 0.3 節）",
                    beta_du="beta_du", usd=True)
T["sens0"] = s0; T["sens_last"] = _TS[1]
SE.column_dimensions["A"].width = 40; SE.column_dimensions["B"].width = 40
for c in "CDEFGHIJK": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — FY2026 錨定上半實績＋下半公司指引（＝2026-11-06 上修後全年指引；A 節為恆等式）；A2 節列只用驅動推導的結果；B 節共識只作參考，未用於校準或錨點。差距＝模型 ÷ 對照 − 1"
hdr(RC, 3, ["項目", "對照值", "模型 A", "差距 A", "模型 B", "差距 B", "模型 C", "差距 C", "對照來源", "說明"])
rr_ = 4
def rec(label, ref, getter, src, note="", fmt="#,##0.00", pt=False):
    global rr_
    RC.cell(rr_, 1, label); RC.cell(rr_, 2, ref).number_format = fmt
    for j, s in enumerate(SC):
        cv, cd = 3 + 2 * j, 4 + 2 * j
        RC.cell(rr_, cv, getter(s)).number_format = fmt
        L_ = chr(64 + cv)
        RC.cell(rr_, cd, f"={L_}{rr_}-B{rr_}" if pt else f"={L_}{rr_}/B{rr_}-1").number_format = "0.0%"
    RC.cell(rr_, 9, src); RC.cell(rr_, 10, note); rr_ += 1
pl = lambda key, y=2026: (lambda s: f"=PL!{FYC[y]}{SUMR[(s, key)]}")
pa = lambda key: (lambda s: f"=PL!D{PB[s][key]}")
RC.cell(rr_, 1, "A. FY2026 錨點（公司指引）：差距為 0 是恆等式，不是獨立檢驗").font = BOLD; rr_ += 1
rec("FY2026 營收 vs 公司指引", "=g26_rev", pl("rev"), "決算短信 2026-11-06（上修後 710 億）", "g_anc＝0；錨點＝上半實績＋下半指引＝全年指引")
rec("FY2026 營業利益 vs 公司指引", "=g26_oi", pl("oi"), "同上（131.5 億）")
rec("FY2026 EPS vs 公司指引", "=g26_eps", pl("eps"), "同上（119.95）", "股數差異造成的小差", fmt="#,##0.0")
rec("FY2026 營收 vs 上半實績 × 2", "=h1_rev*2", pl("rev"), "上半 33.7（實績）", "上半占全年指引 47.5%；下半指引 37.3 高於上半（受注上半 547.8 億，創新高）")
rec("FY2026 營業利益率 vs 上半（百分點）", "=h1_oi/h1_rev", pl("oim"), "上半 16.9%", "指引隱含下半營益率約 20.0%", fmt="0.0%", pt=True)
rec("FY2026 半導體＋雷射營收 vs 公司事業計畫（484.3＋32.5）", "=g26_semi+g26_las", lambda s: f"=PL!D{PB[s]['eai']}+PL!D{PB[s]['mn']}+PL!D{PB[s]['os']}+PL!D{PB[s]['ls']}", "決算說明資料 2026-05（11-06 上修後的事業別計畫未取得）", "事業組成經錨點同比例縮放（sc），組成比例來自驅動推導；計畫為上修前，差距含全年上修 +10.9%")
RC.cell(rr_, 1, "A2. 只用驅動推導時的 FY2026（對照；說明錨點改變了多少）").font = BOLD; rr_ += 1
rec("驅動推導營收 vs 錨點營收", "=PL!D" + str(PB["A"]["arev"]), pa("revd"), "PL 區塊 C、D 節", "負＝驅動推導低於公司指引")
rec("驅動推導 雷射 vs 公司計畫 32.5", "=g26_las", pa("lsd"), "公司計畫 +61.9%（雷射新機）", "本模型雷射隨設備總額，低估公司計畫")
RC.cell(rr_, 1, "B. FY2026 vs 共識（參考）").font = BOLD; rr_ += 1
rec("營收 vs 共識（stockanalysis 2026-09-17，6 位）", "=cons_rev26", pl("rev"), "stockanalysis（69.3；區間 65.3–74.3）", "共識為 2026-09-17、早於 11-06 上修；上修後公司指引 71.0 已高於共識 2.5%（共識本輪未更新）")
rec("營業利益 vs 共識", "=cons_oi26", pl("oi"), "stockanalysis（12.25）")
rec("淨利 vs 共識", "=cons_ni26", pl("ni"), "stockanalysis（8.70）")
rec("EPS vs 共識（淨利 ÷ 股數）", "=cons_feps", pl("eps"), "Derived（約 116）", "v0.3.6：本模型 FY2026 採上半實績＋下半指引（上修後），高於上修前共識約 3%；未超過 30%", fmt="#,##0.0")
RC.cell(rr_, 1, "C. 結構檢查").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "FY2025 AI 封膠占營收（校準結果；命題的「約兩成」）"); RC.cell(rr_, 3, f"=PL!C{SUMR[('A', 'aish')]}").number_format = "0.0%"; rr_ += 1
RC.cell(rr_, 1, "FY2027 AI 封膠占營收（A／B／C）")
for j, s in enumerate(SC): RC.cell(rr_, 3 + 2 * j, f"=PL!E{SUMR[(s, 'aish')]}").number_format = "0.0%"
rr_ += 1
RC.cell(rr_, 1, "FY2025 受注高 ÷ 營收（book-to-bill）"); RC.cell(rr_, 3, "=ord_25/a25_rev").number_format = "0.00"; RC.cell(rr_, 10, "1.10：接單領先營收，支持 FY2026 指引"); rr_ += 1
RC.cell(rr_, 1, "FY2026 錨點營收 ÷（期初受注殘高＋上半實際接單＋下半原計畫接單下限 2 × 150 億）"); RC.cell(rr_, 3, f"=PL!D{SUMR[('A', 'rev')]}/(bl_25+ord_26h1+2*15)").number_format = "0.00"; RC.cell(rr_, 10, "營收不超過可出貨量（＜1 表示指引可由殘高與接單支撐）；v0.3.6 起上半改用實際接單 547.8 億（v0.3.5 為 4 × 150 億計畫）；下半仍假設每季 150 億（原計畫下限），第二季實績 32.97 十億日圓遠高於此（只作檢查用，未改分母）"); rr_ += 1
RC_LAST = rr_ - 1
RC.column_dimensions["A"].width = 62
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 70

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文以網頁擷取工具讀取；說明資料圖表擷取錯位處未採用；版面與頁碼待人工複核）"; SO["A1"].font = BOLD
srcs = [("公司：2026年3月期 決算短信（JPX iXBRL，2026-04-22 登錄）", "https://www2.jpx.co.jp/disc/63150/081220260422508001_tse-acedjpsm-63150-20260422508001-ixbrl.htm"),
 ("公司：2027年3月期 第1四半期 決算短信（2026-08-06）", "https://www2.jpx.co.jp/disc/63150/081220260702586673_tse-qcedjpsm-63150-20260702586673-ixbrl.htm"),
 ("公司：2027年3月期 第2四半期（中間期）決算短信（2026-11-06；p.1 通期予想、p.4–5 貸借対照表、p.6 損益）", "https://www.towajapan.co.jp/jp/wp-content/uploads/sites/2/2026/11/2026FY_secondquarter_annual.pdf"),
 ("公司：2026年3月期 決算說明資料（2026-05）", "https://www.towajapan.co.jp/jp/wp-content/uploads/sites/2/2026/05/2025FY_end_presentation.pdf"),
 ("公司：2026年3月期 第2四半期 決算說明會資料（2025-11-07；HBM 台數、TechInsights 市占）", "https://www.towajapan.co.jp/jp/wp-content/uploads/sites/2/2025/11/2026_secondquarter_presentation.pdf"),
 ("公司：2026年3月期 第3四半期 決算說明資料（記憶體量產投資延後）", "https://www.towajapan.co.jp/jp/wp-content/uploads/sites/2/2026/02/2026_thirdquarter_presentation.pdf"),
 ("公司：歷年決算短信（2018-05-10、2019-05、2020-05-07）", "https://www2.jpx.co.jp/disc/63150/140120200507404921.pdf"),
 ("EDINET：四半期報告書 第44期第3四半期（FY2020 通期數字）", "https://disclosure2dl.edinet-fsa.go.jp/searchdocument/pdf/S100NDD0.pdf"),
 ("松井證券：決算情報（年度、季度）", "https://finance.matsui.co.jp/stock/6315/settlement/index"),
 ("kabutan：業績（分割調整 EPS）、日足、年足", "https://s.kabutan.jp/stocks/6315/historical_prices/daily/"),
 ("kabutore：現在株價、財務分析（毛利）", "https://www.kabutore.biz/genzaikabuka/6315.html"),
 ("the-shashi：配當與 EPS、營業利益歷史、股票分割", "https://the-shashi.com/tse/6315/financials/profit/"),
 ("tipranks：股票分割公告（三分割，2024-10-01）", "https://www.tipranks.com/news/company-announcements/towa-corporation-announces-stock-split-and-dividend-revision"),
 ("tousaiblog：FY2025 決算摘要（2026-05-12）", "https://www.tousaiblog.org/?p=3389"),
 ("edinetdb：說明資料彙整、FY2027 Q1", "https://edinetdb.jp/company/E01708/presentations/"),
 ("Yahoo Finance：月線歷史價格（分割調整）", "https://finance.yahoo.com/quote/6315.T/history/"),
 ("stockanalysis：共識、目標價、統計、比率", "https://stockanalysis.com/quote/tyo/6315/forecast/"),
 ("kabuyoho：進度率", "https://kabuyoho.jp/sp/report?bcode=6315"),
 ("36Kr／半導體產業縱橫：CoWoS 2025 67 萬片（2025-12-04）", "https://eu.36kr.com/en/p/3580962946874242"),
 ("市場層與其他模型：skhynix、tsmc、markets/equipment 成品；markets/memory/market.py（本 repo）", ""),
 ("無法開啟：irbank（權限逾時）、limo.media、kabutan 股價頁（桌面版）；kabuyoho 分析師頁（速率限制）", ""),
 ("公司第二季法說會逐字稿（2026-11-06；第三方整理）：次年營收約 800 億日圓、交期超過一年、HBM 設備量 1.5–2 倍", "https://gloom.sh/stocks/6315:jpx/transcripts/q2-2027"),
 ("GNC：上半接單 547.9 億、9 月底在手訂單 518.3 億日圓、分地區接單", "https://global-net.co.jp/archives/14226"),
 ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 80; SO.column_dimensions["B"].width = 130

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
PROP = ("TOWA 握有封膠設備約 2/3 市占，但營收只有約兩成來自 AI（HBM 與 CoWoS 封膠），FY2025 營益率僅 12.7%；"
        "問題是在手訂單把 FY2027 營收推到約 800 億日圓之後，營收能不能留在新水準並繼續成長，撐住約 22 倍的指引本益比？")
lines = [("TOWA（6315.T）收支與估值模型 v0.1.1（AI 半導體 Project 步驟 5：設備與材料）　2026-10-25", True),
 ("模型命題：" + PROP, False),
 ("註：21 倍＝現價 ¥1,968（2026-10-23）÷ 公司 FY2026 指引 EPS ¥93.30；÷ FY2025 EPS ¥61.22 為 32.1 倍（Val 第 5 節）。", False), ("", False),
 ("驅動因子 → 推導量（因果方向：左邊決定右邊）", True),
 ("PL 區塊｜HBM 出貨位元（skhynix 成品，同字母情境）÷（晶粒容量 × 層數）→ HBM 堆疊數 → 下一年增量＋汰換 → 新機需求 × kH（以 FY2025 AI 錨點校準）→ HBM 封膠營收", False),
 ("PL 區塊｜CoWoS 片數（台積電成品；B、C × 同字母顆數係數）→ 下一年增量＋汰換 → 新機需求 × kL → 2.5D 封膠營收", False),
 ("PL 區塊｜SEMI 組裝與封裝設備 ×（情境 s 非 AI 設備 ÷ 情境 A 非 AI 設備）（markets/equipment）→ 非 AI 封膠設備與模具；設備總額 → 切割與雷射；新事業、醫療以自身歷史年增", False),
 ("PL（D 節）｜FY2026 錨點＝上半實績（營收 337.2、營業利益 56.9、淨利 38.3 億）＋下半公司指引（＝2026-11-06 上修後全年 710／131.5／90 億 − 上半）×（1＋g_anc）；各組成同比例縮放，FY2027 起 AI 兩項回到驅動推導、非 AI 以錨定水準（情境 A 的 sc）為基期。Ord 頁與「訂單補足」列｜FY2027 營收對齊公司說法（基準 80 十億日圓）、最近 12 個月接單（樂觀）、在手訂單 × 過去最低轉換率（保守）；高於產能推導的部分列為訂單補足，FY2028–29 依延續比例保留（v0.4.0）", False),
 ("PL（E 節）｜營業利益＝FY2026 錨點＋（Hist 迴歸增量營益率＋情境調整）×（營收 − FY2026 營收）；淨利＝營業利益 × 0.684（公司指引比例）", False),
 ("Val｜第 0 節目標價（DCF 與 Comparable 各半；v0.3 起 DCF 為標準版：無槓桿自由現金流 FCFF＋WACC，明細在 DCF 頁）；第 1–6 節十年 P/E、循環位置（設備股共用規則：見頂年度 " + "、".join(f"{s_} {PEAK[s_]}" for s_ in SC) + " → FY2027：" + CP.fy2027_text(PEAK) + "）、規則值與目前倍數", False), ("", False),
 ("會計年度：4 月到隔年 3 月（FY2025＝2025-04～2026-03，公司「2026年3月期」）。日曆年轉會計年度：FY(t)＝3/4 × CY(t)＋1/4 × CY(t+1)。金額為日圓，未建匯率。", False),
 ("情境：A＝順利、B＝平平、C＝不如預期，各讀同字母的上游情境（HBM 位元、顆數係數、設備市場）；公司特有變數（AI 封膠市占流失、增量營益率調整）A 最有利、C 最不利。FY2030 起為收斂法，非驅動因子推導。", False),
 ("可識別性：AI 錨點（FY2025 ¥10.0B）為 Assumed（公司不揭露），kH、kL 各由一點校準，只識別乘積；HBM 比重、汰換比例、晶粒容量與層數只改變路徑形狀。", False),
 ("已知限制：見 towa/README.md「待辦與限制」。本版未做先驗，無 Andy 合理 P/E 對照。", False),
 ("待複核：說明資料圓餅（移轉 59%／壓縮 41%、地區別）擷取錯位，未採用為點估計；市占 64.8% 的圓餅標籤未明示公司；FY2020 營業利益單一來源。", False)]
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 180


# ---------------- v0.1.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（Andy 2026-10-25 14:00、14:17）；新增列放在各頁現有最後一列之後，既有儲存格不變 ----------------
_U = f"B{T['upw']}"
_G = V.max_row + 2
V.cell(_G, 1, "上檔空間級距")
V[f"B{_G}"] = f'=IF({_U}>0.5,"大於 50%",IF({_U}>0.25,"25%–50%",IF({_U}>=0,"0%–25%",IF({_U}>=-0.25,"0%～−25%",IF({_U}>=-0.5,"−25%～−50%","小於 −50%")))))'
V[f"B{_G}"].number_format = "@"; V[f"E{_G}"] = "以「上檔空間：加權目標價」分六級（Andy 2026-10-25 14:00）"
V.cell(_G + 1, 1, "投資建議")
V[f"B{_G + 1}"] = f'=IF({_U}>0.5,"強力買進",IF({_U}>0.25,"買進",IF({_U}>=-0.25,"中立",IF({_U}>=-0.5,"放空","強力放空"))))'
V[f"B{_G + 1}"].number_format = "@"
V[f"E{_G + 1}"] = "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空"
OBS = ["目標價 ¥1,726（DCF 1,015、Comparable 2,436 各半），比現價 1,968（2026-11-04）低 12.3%，級距 0%～−25%；Comparable 單獨為 +23.8%。（v0.1.1 舊法 DCF 的說明已不適用：v0.3 起 DCF 改為標準版，見 Val 第 0.1 節與展示層。）",
       "本模型 12 個月後前瞻 EPS 94.4 比共識前瞻 EPS 116.0 低 18.6%；共識目標價 3,300 隱含 28.5 倍，同業中位數 25.8 倍（倍數因素 +10.2%）。情境 B、C 的 FY2027 EPS 比 A 低 12.5%、22.6%（AI 封膠市占流失 3pt／8pt 與上游下修）。",
       "FY2027 EPS 對堆疊層數（低值 → +8.9%）、淨利 ÷ 營業利益（0.65／0.72 → −4.9%／+5.3%）與 FY2026 錨點（−5%／+8% → −3.5%／+5.7%）最敏感。下一個檢驗事件是第二季財報（預計 2026-11 上旬，日期未確認），FY2026 錨點將改為上半年實績加下半年指引。（v0.1.1 原文；v0.3.6 已滾入第二季，見下方重點觀察 3 公式列）"]   # 重點觀察（與 towa/README.md 相同文字）
_R = RD.max_row + 1
RD.cell(_R, 1, "v0.1.1（2026-10-25）：補上檔空間級距、投資建議、重點觀察（數值不變）。Val 頁最後新增「上檔空間級距」「投資建議」兩列（依「上檔空間：加權目標價」固定規則）；README 頁最後新增投資建議與重點觀察三點。")
RD.cell(_R + 1, 1, f'="投資建議："&Val!B{_G + 1}&"（依上檔空間固定規則）"')
for _i, _t in enumerate(OBS, 1): RD.cell(_R + 1 + _i, 1, f"重點觀察 {_i}：{_t}")
if os.environ.get("G1_ROWS"): print("G1ROWS", "towa", "grade", _G, "rec", _G + 1, "readme_obs", _R + 2, _R + 4)

order = ["README", "In", "Q", "Hist", "Ord", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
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

fr, hr, _ha, nr = _wta_hbm(SE, SE.max_row + 3, CYC, "產業量＝HBM 需求位元（加速器顆數 × 每顆 GB × 情境 B 顆數係數；skhynix Mkt 頁）與 CoWoS 片數：CY2027 起 × wta；HBM 出貨＝MIN(需求 × wta, 供給)（同記憶體模型）；CoWoS 片數 × wta。"
    "CY2030–31 依 g_tail 由 CY2029 外推。非 AI 封膠（SEMI 封裝）、切割與雷射（設備總額）、市占、錨點照情境 B。")
RW = engine(SE, nr, "案例區塊：Wattonomics 錨定（情境 B 為底；HBM 位元與 CoWoS 片數 CY2027 起 × wta）", scn="B",
            hsx={y: f"${CYC[y]}${hr}" for y in range(2025, 2030)}, cwm={y: f"${CYC[y]}${fr}" for y in (2027, 2028, 2029)})
put_case(nn + 2, "Wattonomics 錨定（情境 B 為底）", "HBM 位元、CoWoS 片數 CY2027 起 × wta；相對欄對情境 B 列", RW)
for a_, b_ in (("E", "D"), ("H", "G"), ("K", "J")): SE[f"{a_}{nn + 2}"] = f"={b_}{nn + 2}/{b_}{nn}-1"
RMX.apply(wb, "towa")
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.2.1", "2026-10-30")  # v0.2.1：In 頁版面（個股模型原則第 8 節；數值不變）
for _r in range(4, wb["In"].max_row + 1):   # v0.3.3（第三輪修正第 15 項）：情境驅動對照的收斂法列名改中性（共用工具取情境 C 的列名）
    if wb["In"].cell(_r, 1).value == "scn_fade_g": wb["In"].cell(_r, 2, "FY2032 營收年增收斂目標（tp_g ± 2pt）")
# ---------------- v0.3（2026-11-05）：HTML 新版面 v1.0（個股 HTML 版面規格 v1.0）＋標準版 DCF 的展示層 ----------------
# README 頁最後新增「展示層」「命題回覆」兩段（HTML 讀；數字一律由公式帶出）；原 README 各列保留不動。文字中的 {鍵|格式} 轉成 TEXT(儲存格,"格式")。
import re as _re  # noqa: E402
def _srow(prefix):
    for r_ in range(4, SE.max_row + 1):
        if str(SE.cell(r_, 1).value or "").startswith(prefix):
            return r_
    raise KeyError(prefix)
def _vrow(prefix):
    for r_ in range(1, V.max_row + 1):
        if str(V.cell(r_, 1).value or "").strip().startswith(prefix):
            return r_
    raise KeyError(prefix)
_s = {k: _srow(p) for k, p in (("glo", "FY2026 錨點 −5%"), ("ghi", "FY2026 錨點 +"), ("stk", "堆疊層數 低"), ("nlo", "淨利÷營業利益 0.65"), ("nhi", "淨利÷營業利益 0.72"), ("shl", "AI 封膠市占流失 12pt"), ("alo", "AI 錨點 7.0"), ("ahi", "AI 錨點 13.0"))}
_P = lambda s_, k, y: f"PL!{FYC[y]}{SUMR[(s_, k)]}"
REF = {"tpw": f"Val!B{T['tpw']}", "dcftp": f"Val!B{T['dcftp']}", "comp": f"Val!B{T['comptp']}", "compadj": "tp_comp_adj", "px": "px", "upw": f"Val!B{T['upw']}",
       "upc": f"Val!B{T['upc']}", "rec": f"Val!B{_G + 1}", "grade": f"Val!B{_G}", "wdcf": "tp_w_dcf", "pmed": f"Val!B{T['pmed']}", "feps": f"Val!B{T['feps']}",
       "cons": f"Val!B{T['cons']}", "geps": f"Val!B{T['geps']}", "rmf": "rm_factor", "pmadj": f"(Val!B{T['pmed']}*rm_factor)", "pxpe": f"(px/Val!B{T['feps']})",
       "dcfup": f"(Val!B{T['dcftp']}/px-1)", "upcadj": "(tp_comp_adj/px-1)", "peg": f"Val!B{_vrow('P/E：現價 ÷ 公司 FY2026 指引')}", "g26eps": "g26_eps",
       "wacc": "wacc", "ke": "ke", "beta": "beta", "betau": "beta_u", "rfv": "rf", "erp": "erp", "crp": "crp", "gtv": "g_tv", "fcwc": "fc_wc", "multB": f"Val!C{T['mult']}"}
for s_, c in zip(SC, "BCD"):
    REF[f"dcf{s_}"] = f"Val!{c}{T['dcf12']}"; REF[f"tvsh{s_}"] = f"Val!{c}{T['tvsh']}"; REF[f"dcfpx{s_}"] = f"(Val!{c}{T['dcf12']}/px)"
    for y in (2025, 2026, 2027, 2028, 2029):
        for k in ("rev", "aish", "oim", "eps", "eai"):
            REF[f"{k}{s_}{y % 100}"] = _P(s_, k, y)
for k, r_ in _s.items():
    REF[f"l_{k}"] = f"Sens!A{r_}"; REF[f"e_{k}"] = f"Sens!E{r_}"
_t0 = _TS[0]
REF.update(s_wlo=f"Sens!D{_t0}", s_whi=f"Sens!F{_t0}", s_blo=f"Sens!D{_t0 + 1}", s_bhi=f"Sens!F{_t0 + 1}", s_wclo=f"Sens!D{_t0 + 6}", s_wchi=f"Sens!F{_t0 + 6}",
           dcfnc="dcf_nc", stubB=f"Val!C{SDCF['stub']}", ncrB=f"Val!C{SDCF['ncr']}", rfus="rf_us")
_usd = next(r_ for r_ in range(_TS[0], _TS[1] + 1) if SE.cell(r_, 1).value == "美元口徑折現")   # v0.3.2：Sens 美元口徑列
REF.update(usd=f"Sens!C{_usd}", usdp=f"Sens!D{_usd}")
_tv = [f"Val!{c}{T['tvsh']}" for c in "BCD"]   # v0.3.2：終值占 EV 超過 80% 的情境（規格第 4 節；展示層標示）
REF["tvflag"] = ('IF(MAX(' + ",".join(_tv) + ')>0.8,"終值占 EV 超過 80% 的情境："&' + '&'.join(f'IF({t_}>0.8,"{s_} "&TEXT({t_},"0%")&" ","")' for s_, t_ in zip("ABC", _tv))
                 + '&"（DCF 價值多半來自終值，對 g、RONIC 與收斂期假設敏感）。","")')
_dc, _cc = f"(tp_w_dcf*({REF['dcftp']}-px))", f"((1-tp_w_dcf)*(tp_comp_adj-px))"
REF["dcfsh"], REF["compsh"] = f"({_dc}/({_dc}+{_cc}))", f"({_cc}/({_dc}+{_cc}))"
REF["src"] = f'IF({REF["dcfsh"]}>=0.6,"差距主要來自 DCF",IF({REF["dcfsh"]}<=0.4,"差距主要來自 Comparable","差距由 DCF 與 Comparable 約各半貢獻"))'
REF["mulg"] = f"({REF['pmadj']}/{REF['pxpe']}-1)"
REF["mdir"] = f'IF({REF["mulg"]}>=0,"高","低")'
# v0.3.3（第三輪修正：同一時間窗；相對倍數調整係數的影響）
REF["ntm"] = "(" + "+".join(f"tp_w{s_}*(ntm_a*{REF[f'eps{s_}26']}+ntm_b*{REF[f'eps{s_}27']}+ntm_c*{REF[f'eps{s_}28']})" for s_ in SC) + ")"
REF["pxntm"] = f"(px/{REF['ntm']})"; REF["epsg"] = f"({REF['feps']}/{REF['ntm']}-1)"; REF["mulg2"] = f"({REF['pmadj']}/{REF['pxntm']}-1)"
REF["cdrv2"] = f'IF(ABS(LN(1+{REF["mulg2"]}))>ABS(LN(1+{REF["epsg"]})),"倍數差大於 EPS 成長","EPS 成長大於倍數差")'
REF["tpwun"] = f"(tp_w_dcf*{REF['dcftp']}+(1-tp_w_dcf)*{REF['comp']})"; REF["upwun"] = f"({REF['tpwun']}/px-1)"
_u = REF["upwun"]
REF["recun"] = f'IF({_u}>0.5,"強力買進",IF({_u}>0.25,"買進",IF({_u}>=-0.25,"中立",IF({_u}>=-0.5,"放空","強力放空"))))'
REF["rmline"] = (f'IF({REF["rec"]}<>{REF["recun"]},"投資建議「"&{REF["rec"]}&"」完全取決於相對倍數調整係數 "&TEXT(rm_factor,"0.00")&"：未調整時 Comparable ¥"&TEXT({REF["comp"]},"#,##0")&"、加權目標價 ¥"&TEXT({REF["tpwun"]},"#,##0")&"（"&TEXT({REF["upwun"]},"+0.0%;−0.0%")&"），投資建議為「"&{REF["recun"]}&"」。",'
                 f'"相對倍數調整係數 "&TEXT(rm_factor,"0.00")&" 不改變投資建議：未調整時加權目標價 ¥"&TEXT({REF["tpwun"]},"#,##0")&"（"&TEXT({REF["upwun"]},"+0.0%;−0.0%")&"）。")')
REF["cfeps"] = "cons_feps"; REF["cpe"] = "(cons_tp/cons_feps)"; REF["gmul"] = f"Val!B{T['geps'] + 1}"
for s_ in "BC":
    REF[f"eps{s_}A27"] = f"({REF[f'eps{s_}27']}/{REF['epsA27']}-1)"
REF["updesc"] = f'IF({REF["upw"]}>0.25,"遠高於",IF({REF["upw"]}>=0,"略高於",IF({REF["upw"]}>=-0.25,"低於","遠低於")))'
REF["verdict"] = f'IF({REF["upw"]}>0.25,"現價低於估值、有明顯上檔",IF({REF["upw"]}>=0,"現價大致合理",IF({REF["upw"]}>=-0.25,"現價高於估值","現價明顯高於估值")))'
_np = "(" + "+".join(f"({REF[f'dcfpx{s_}']}>1)" for s_ in SC) + ")"
REF["dcfwho"] = f'IF({_np}=3,"三種情境的 DCF 價值都高於現價",IF({_np}=0,"三種情境的 DCF 價值都低於現價","DCF 價值有的情境高於、有的低於現價"))'
REF["aidir"] = f'IF({REF["aishA27"]}>{REF["aishA26"]},"上升","下降")'
REF["om16"] = f'IF(MIN({REF["oimA27"]},{REF["oimB27"]},{REF["oimC27"]})>=0.16,"三種情境都回到 16% 以上",IF(MAX({REF["oimA27"]},{REF["oimB27"]},{REF["oimC27"]})>=0.16,"只有部分情境回到 16% 以上","三種情境都未回到 16%"))'
_SP = "+0.0%;−0.0%"

def _fx(t):
    def lit(x):
        x = x.replace('"', '""')
        return [f'"{x[i:i + 200]}"' for i in range(0, len(x), 200)]
    parts, pos = [], 0
    for m in _re.finditer(r"\{([A-Za-z0-9_]+)(?:\|([^}]*))?\}", t):
        parts += lit(t[pos:m.start()])
        e = REF[m.group(1)]
        parts.append(e if m.group(2) is None else f'TEXT({e},"{m.group(2).replace("SP", _SP)}")')
        pos = m.end()
    parts += lit(t[pos:])
    parts = [x for x in parts if x != '""']
    return t if len(parts) == 1 and parts[0].startswith('"') else "=" + "&".join(parts)

PRES = [
 "命題：TOWA 握有封膠設備約三分之二市占，但營收只有約兩成來自 AI（HBM 與 CoWoS 封膠）；在手訂單已把 FY2027 營收推到約 800 億日圓，股價取決於營收能否留在這個水準並繼續成長，撐住約 22 倍的指引本益比。三個問題如下。",
 "命題 1：訂單能撐多久：在手訂單把 FY2027 營收推到約 800 億日圓後，HBM 與 CoWoS 的產能增量還能帶來多少 AI 封膠營收。",
 "命題 2：營益率能否回到 16% 以上：營收成長後，FY2027 營業利益率在三種情境下是多少。",
 "命題 3：現價合不合理：以標準版 DCF（自由現金流折現）與後段設備同業倍數估出的每股價值，和現價相比是高還是低。",
 "重點 1：合理價值{updesc}現價，{src}。加權目標價約 ¥{tpw|#,##0}（DCF ¥{dcftp|#,##0} 占 {wdcf|0%}、Comparable〔相對倍數調整後〕¥{compadj|#,##0} 占其餘），比現價 ¥{px|#,##0} {upw|SP}，投資建議{rec}（級距 {grade}）。把加權目標價與現價的差距拆成兩個來源（各自權重 ×（目標價 − 現價））：DCF 占 {dcfsh|0%}、Comparable 占 {compsh|0%}。{rmline}Comparable ¥{compadj|#,##0} 比現價 {upcadj|SP}，同一時間窗拆成兩個因素相乘：12 個月後前瞻 EPS ¥{feps|#,##0.0} 比目前未來 12 月 EPS ¥{ntm|#,##0.0} {epsg|SP}，同業倍數（相對倍數調整係數 {rmf|0.00} 後 {pmadj|0.0} 倍）比現價 ÷ 目前未來 12 月 EPS（{pxntm|0.0} 倍）{mulg2|SP}，{cdrv2}；本模型前瞻 EPS 比共識 {geps|SP}。DCF 比現價 {dcfup|SP}：{dcfwho}。",
 "重點 2：營收的大部分仍是非 AI 設備與其他事業。情境 A 的 AI 封膠營收 FY2026 ¥{eaiA26|#,##0.0}B、FY2027 ¥{eaiA27|#,##0.0}B，占營收由 {aishA26|0%} {aidir}為 {aishA27|0%}（只含用 HBM 與 CoWoS 產能增量推得的部分；公司訂單高出推導的金額另列「訂單補足」，不拆 AI 與非 AI）；FY2027 營業利益率情境 A／B／C 為 {oimA27|0.0%}／{oimB27|0.0%}／{oimC27|0.0%}（{om16}）。AI 錨點（FY2025 ¥10.0B）為假設，公司不揭露。",
 "重點 3：FY2027 EPS 對 AI 錨點與淨利 ÷ 營業利益比例敏感（情境 A；敏感度測試，不是門檻）：「{l_alo}」「{l_ahi}」為 {e_alo|SP}／{e_ahi|SP}，「{l_nlo}」「{l_nhi}」為 {e_nlo|SP}／{e_nhi|SP}，「{l_stk}」為 {e_stk|SP}，「{l_shl}」為 {e_shl|SP}。",
 "重點 4：v0.3 起 DCF 改為標準版（無槓桿自由現金流折現）：DCF 目標價 ¥{dcftp|#,##0}，三種情境推到 12 個月後為 A ¥{dcfA|#,##0}、B ¥{dcfB|#,##0}、C ¥{dcfC|#,##0}（{dcfwho}）。折現率 WACC {wacc|0.0%}：股權成本 {ke|0.0%}＝rf {rfv|0.00%}（日本 10 年期公債）＋ β {beta|0.00} ×（ERP {erp|0%} ＋ 日本國家風險溢酬 {crp|0.00%}）；β 為自算 JP 半導體設備產業無槓桿 β {betau|0.000}（同業中位數 Blume 調整）依負債比重新加槓桿，ERP 5% 與 RONIC＝WACC 為假設；永續成長率 g＝{gtv|0.00%}。設備業營運資金重（近三年平均占營收 {fcwc|0%}），營收成長期的自由現金流被營運資金吃掉一部分；情境 B 的終值現值占企業價值 {tvshB|0%}、隱含終值 EV／EBITDA 約 {multB|0.0} 倍。以三情境加權目標價為基準，WACC −1pt／＋1pt 使加權目標價變動 {s_wlo|SP}／{s_whi|SP}，β 低／高案例（β_u ∓ 0.3 各自重新加槓桿）為 {s_blo|SP}／{s_bhi|SP}，營運資金比例低／高為 {s_wclo|SP}／{s_wchi|SP}（敏感度測試，不是門檻）。"
 "淨現金與投資以 2026-09-30 資產負債表 ¥{dcfnc|#,##0.0}B 加 stub 期 FCFF（FY2026 FCFF × stub_frac；情境 B ¥{stubB|#,##0.0}B）滾到評價日為 ¥{ncrB|#,##0.0}B。"
 "美元口徑折現（Sens 案例：rf 改用美國 10 年期 {rfus|0.00%}、CRP 照基準、g＝MIN(3%, {rfus|0.00%})，現金流與匯率不變）下加權目標價 ¥{usd|#,##0}，相對基準 {usdp|SP}；基準仍採日本利率＋固定匯率。{tvflag}"]
ANS = [
 "訂單能撐多久？答：基準情境營收 FY2027 ¥{revB27|#,##0.0}B、FY2028 ¥{revB28|#,##0.0}B，水準取自公司說法，之後成長只剩中個位數。情境 A，只用產能增量推導的 AI 封膠（HBM＋2.5D）營收由 FY2025 ¥{eaiA25|#,##0.0}B 到 FY2027 ¥{eaiA27|#,##0.0}B、FY2028 ¥{eaiA28|#,##0.0}B，占營收 {aishA25|0%} → {aishA27|0%} → {aishA28|0%}；情境 B、C 的 FY2028 為 ¥{eaiB28|#,##0.0}B、¥{eaiC28|#,##0.0}B（上游 HBM 位元、顆數係數依情境，AI 封膠市占流失 3pt／8pt 為假設）。",
 "營益率能否回到 16% 以上？答：依本模型 FY2027 營業利益率情境 A／B／C 為 {oimA27|0.0%}／{oimB27|0.0%}／{oimC27|0.0%}，{om16}；FY2028 為 {oimA28|0.0%}／{oimB28|0.0%}／{oimC28|0.0%}。增量營益率來自 Hist 迴歸加情境調整（A ＋3pt、C −5pt，為假設）。",
 "現價合不合理？答：依本模型{verdict}。現價 ¥{px|#,##0} 為公司 FY2026 指引 EPS ¥{g26eps|#,##0.0} 的 {peg|0.0} 倍。標準版 DCF 目標價 ¥{dcftp|#,##0}（{dcfup|SP}），{dcfwho}；Comparable（後段設備同業倍數，相對倍數調整後）¥{compadj|#,##0}（{upcadj|SP}）。加權目標價 ¥{tpw|#,##0}，比現價 {upw|SP}，投資建議{rec}；市場共識目標價 ¥{cons|#,##0}。"]
RD["A1"] = RD["A1"].value + "；v0.3（2026-11-05）：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數）＋HTML 新版面 v1.0（README 新增展示層與命題回覆）；Comparable、情境權重、DCF 權重 50% 與投資建議規則不變；v0.3.1（2026-11-05）：β 改自算產業 β（JP 半導體設備，Blume 調整），評價日統一為 2026-12-31；v0.3.2（2026-11-05）：第二輪修正（6-30 淨現金以 stub 期滾到評價日、β 敏感度 ±0.3、Sens 美元口徑折現）；v0.3.3（2026-11-06）：第三輪修正（現價與同業報價統一 2026-11-04、相對倍數調整係數影響明示、README 同一時間窗與公式、版本沿革固定文字）"
_r = RD.max_row + 2
RD.cell(_r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.3 新增，上方原列保留給下游）").font = BOLD; _r += 1
for t_ in PRES:
    RD.cell(_r, 1, _fx(t_)); _r += 1
_r += 1
RD.cell(_r, 1, "命題回覆（HTML 用；依本模型計算逐一回答上方三個命題）").font = BOLD; _r += 1
for t_ in ANS:
    RD.cell(_r, 1, _fx(t_)); _r += 1
_r += 1
RD.cell(_r, 1, "v0.3（2026-11-05）：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；tools/fcff_dcf.py；docs/plan/個股DCF標準規格.md v1.0）。新增 DCF 頁（三情境 FCFF 明細與檢查列；評價日 2026-06-30，FY2026 只計評價日後三季）；Val 0.1 節改為折現率與 DCF 彙總（0.2 節以後列號不變）；Sens 目標價參數改為標準案例；In 頁新增 M2 節（日本 rf、Damodaran Global 半導體設備無槓桿 β 重新加槓桿、ERP＋日本 CRP、資本結構、折舊／資本支出／營運資金比例），刪除 tp_r、tp_roe。HTML 改用個股 HTML 版面規格 v1.0。PL、Q、Hist、Recon 頁與 v0.2.1 相同。"); _r += 1
# v0.3.3（第三輪修正第 37 項）：版本沿革列改為當版成品的固定文字（原為活公式，會顯示現值）
RD.cell(_r, 1, 'v0.3.1（2026-11-05）：β 改自算產業 β（Andy 2026-11-05 22:55）：JP 半導體設備同業 8 家無槓桿 β 中位數 1.91（Yahoo Finance 月報酬 2021-11～2026-10 對日經 225 迴歸，Hamada 去槓桿、現金修正），Blume 調整後 1.610，依市值 D/E 重新加槓桿為 1.77，取代 Damodaran Global 半導體設備表；β 低／高案例改為中位數 × 0.8 再 Blume／中位數未調整。評價日由 2026-06-30 統一為 2026-12-31（FY2026 只計評價日後一季；目標時點 2027-12-31；淨現金與投資沿用 2026-06-30 資產負債表）。新舊對照（v0.3 → v0.3.1）：β 2.33 → 1.77，WACC 14.9% → 12.0%，DCF 目標價 1,016 → 1,209，加權目標價 1,343 → 1,440，上檔空間 −31.8% → −26.8%，投資建議 放空 → 放空。其他模型內容不變。'); _r += 1
RD.cell(_r, 1, 'v0.3.2（2026-11-05）：工作單第二輪修正（Andy 2026-11-05 23:16 定案；共用模組 tools/fcff_dcf.py v2）。β 組別不變（JP 半導體設備 1.610，重新加槓桿 1.77）；β 敏感度改 β_u ∓ 0.3 重新加槓桿。淨現金與投資：資產負債表日 2026-06-30（最新已公布一季）¥22.4B，以 stub 期滾到評價日 2026-12-31＝＋stub 期 FCFF（FY2026 FCFF × stub_frac；情境 B ¥0.6B）− 已宣告股利／買回 0＝¥23.0B（v0.3.1 直接沿用 6-30 值，未計 7–12 月現金流）。模型沒有逐年資本支出／折舊列，維持近三年占營收比例。Sens 新增「美元口徑折現」：加權目標價 ¥1,390（−3.8%）。新舊對照（v0.3.1 → v0.3.2）：β 1.77 → 1.77，WACC 12.0% → 12.0%，DCF 目標價 1,209 → 1,218，加權目標價 1,440 → 1,444，上檔空間 −26.8% → −26.6%，投資建議 放空 → 放空。'); _r += 1
RD.cell(_r, 1, 'v0.3.3（2026-11-06）：第三輪（合併前）修正（共用模組 tools/fcff_dcf.py v2 不變）。(1) 現價改 2026-11-04 收盤 ¥2,097（Yahoo Finance 日線收盤；v0.3.2 為 10-23 的 ¥1,968）。(2) 同業報價統一 11-04 收盤（第 26 項）：同業前瞻 P/E＝11-04 收盤 ÷ 前瞻 EPS（stockanalysis 取得日價格 ÷ Forward PE；原報價日 09-23～10-23 不一），中位數 25.8 → 19.9（ASMPT 30.3 → 19.9、東京精密 21.9 → 17.7 等）。(3) README 展示層重點 1 明示相對倍數調整係數 0.72 對投資建議的影響（公式判定：本版未調整時加權目標價 ¥1,506、−28.2%，同為放空；v0.3.2 時未調整為 −9.9% 中立，放空完全取決於係數），並改同一時間窗（現價 ÷ 目前未來 12 月 EPS 對比同業倍數）；README 上方重點觀察 2、3 與 A3 註的寫死數字改公式；版本沿革列改固定文字；情境驅動對照收斂法列名中性化。(4) HTML：DCF 明細只有比例列用 %；DCF 彙總金額列取一位小數（含 stub 期 FCFF）、主表顯示「＋Stub 期 FCFF」；情境驅動表年度不加千分位、% 與 pt 列顯示百分比。新舊對照（v0.3.2 → v0.3.3）：DCF 目標價 1,218 → 1,216，Comparable（相對倍數調整後）1,670 → 1,289，加權目標價 1,444 → 1,252，上檔空間 −26.6% → −40.3%，投資建議 放空 → 放空。'); _r += 1
# v0.3.3（第三輪修正第 40 項）：README 上方重點觀察 2、3 與 A3 註的寫死數字改公式
_ob = lambda k: next(r_ for r_ in range(1, 30) if str(RD.cell(r_, 1).value or "").startswith(k))
RD.cell(_ob("重點觀察 2："), 1, _fx("重點觀察 2：本模型 12 個月後前瞻 EPS {feps|#,##0.0} 比共識前瞻 EPS {cfeps|#,##0.0} {geps|SP}；共識目標價 {cons|#,##0} 隱含 {cpe|0.0} 倍，同業中位數 {pmed|0.0} 倍（倍數因素 {gmul|SP}）。情境 B、C 的 FY2027 EPS 比 A {epsBA27|SP}、{epsCA27|SP}（次年營收 80、77 對 89 十億日圓，加上增量營益率不同）。"))
RD.cell(_ob("重點觀察 3："), 1, _fx("重點觀察 3：FY2027 EPS 對「{l_stk}」（{e_stk|SP}）、淨利 ÷ 營業利益（「{l_nlo}」「{l_nhi}」→ {e_nlo|SP}／{e_nhi|SP}）與 FY2026 錨點（「{l_glo}」「{l_ghi}」→ {e_glo|SP}／{e_ghi|SP}）最敏感（敏感度測試，不是門檻）。v0.3.6 已滾入第二季（2026-11-06）：FY2026 錨點改為上半年實績加下半年指引（全年指引上修為營收 71.0、營業利益 13.15 十億日圓）；下一個檢驗事件是第三季財報與受注能否延續。"))
RD.cell(_ob("註："), 1, _fx("註：指引本益比 {peg|0.0} 倍＝現價 ¥{px|#,##0}（2026-11-04）÷ 公司 FY2026 指引 EPS ¥{g26eps|#,##0.00}；÷ FY2025 EPS 見 Val 第 5 節。"))
RD.cell(_r, 1, "HTML 橫幅輔助值（只引用 Val 頁；不進任何計算）").font = BOLD; _r += 1
RD.cell(_r, 1, "上檔空間：Comparable 目標價（相對倍數調整後）"); RD.cell(_r, 2, "=tp_comp_adj/px-1").number_format = "0.0%"; _r += 1

# ---------------- vv0.3.4（2026-11-06）：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守 ----------------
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

_PX1105 = _px1105(wb, 'v0.3.4', '6315.T', 1877, 2097,
    {'6146.T': 41450, '7729.T': 12635, '0522.HK': 101, 'BESI.AS': 140.9, 'KLIC': 59.83},
    {('6146.T', '2026-11-04'): 47370, ('7729.T', '2026-11-04'): 14920, ('0522.HK', '2026-11-04'): 112.6, ('BESI.AS', '2026-11-04'): 152, ('KLIC', '2026-11-04'): 68.44})
# ---------------- v0.3.5（2026-11-15）：三層協調 C4 兩讀數（Coord 頁；快照 towa/coord_alt.json）、個股 HTML 版面 v1.3、C0（公司實績） ----------------
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD  # noqa: E402
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR:
    COORD.stamp(wb, "v0.3.4", "v0.3.5", "2026-11-15")
    if not os.environ.get("TOWA_OVERRIDE") and not os.environ.get("TOWA_SNAP"):
        # v0.3.5：個股 HTML 版面規格 v1.3、三層協調 C0（含公司實績）與兩讀數（towa/v035_post.py；只新增頁與列，既有數值格不變）
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import v035_post  # noqa: E402
        print(v035_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), SIL, _CR, PB, EQ_F))
# ---------------- v0.3.6（2026-11-15）：滾入 FY2026 第二季（上半）決算（2026-11-06） ----------------
# 只替換輸入與錨點：In 頁新增上半實績、上修後全年指引、下半指引（Derived）、受注；FY2026 錨點＝上半實績＋下半指引 ×（1＋g_anc）；股利預想 ¥24 → ¥30；
# 資產負債表日改 2026-09-30（公司決算短信 p.4–5）。公式架構不改。版本說明列為固定文字（v0.3.3 第 37 項慣例）。
_RD6 = wb["README"]
_a1 = _RD6["A1"].value; _h = _a1.split("；", 1)[0]
_RD6["A1"].value = (_h.replace("v0.3.5", "v0.3.6", 1) + _a1[len(_h):] if "v0.3.5" in _h else _a1) + "；v0.3.6（2026-11-15）：滾入 FY2026 第二季（上半）決算——FY2026 錨點改為上半實績＋下半指引（全年指引 2026-11-06 上修）"
# 命題中的「約 22 倍的指引本益比」為 v0.3.4 以前寫死的數字（指引 EPS 93.30 時）；v0.3.6 指引上修後改由公式帶出（Val 指引本益比列）
for _r6 in range(1, 40):
    _v6 = _RD6.cell(_r6, 1).value
    if isinstance(_v6, str) and not _v6.startswith("=") and "撐住約 22 倍的指引本益比" in _v6:
        _RD6.cell(_r6, 1).value = _fx(_v6.replace("撐住約 22 倍的指引本益比", "撐住約 {peg|0.0} 倍的指引本益比"))
if not os.environ.get("TOWA_OVERRIDE") and not os.environ.get("TOWA_SNAP") and _CR:
    _RD6.cell(_RD6.max_row + 1, 1, V036_NOTE)
# v0.3.7（2026-11-16）：工作單 px1113——現價與同業報價改 2026-11-13 收盤（towa/px1113_post.py；只改價格輸入與說明文字）
import px1113_post as P1113  # noqa: E402
_HERE = os.path.dirname(os.path.abspath(__file__))
_N1113 = open(os.path.join(_HERE, "px1113_note.txt"), encoding="utf-8").read().strip() if os.path.exists(os.path.join(_HERE, "px1113_note.txt")) else "v0.3.7（2026-11-16）：現價與同業報價改 2026-11-13 收盤（工作單 px1113）。"
print(P1113.apply(wb, _HERE, dict(ver="v0.3.7", old_ver="v0.3.6", tk="6315.T", note=_N1113 + " ",
                                  sweep=(("2026-11-05 收盤", "2026-11-13 收盤"), ("日線收盤 2026-11-05", "日線收盤 2026-11-13")))))
# v0.3.8（2026-11-21）：工作單 px1120——現價與同業報價改 2026-11-20 收盤（towa/px1120_post.py；沿用 px1113 做法，只改價格輸入與說明文字）
import px1120_post as P1120  # noqa: E402
_N1120 = open(os.path.join(_HERE, "px1120_readme_note.txt"), encoding="utf-8").read().strip()
print(P1120.apply(wb, _HERE, dict(ver="v0.3.8", old_ver="v0.3.7", tk="6315.T", old_date="2026-11-13", note=_N1120 + " ",
                                  sweep=(("2026-11-13 收盤", "2026-11-20 收盤"), ("日線收盤 2026-11-13", "日線收盤 2026-11-20")))))
# v0.3.9（2026-12-07，Gemini G-A01 第 08 批）：版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev='v0.3.8', ver='v0.3.9', built="2026-12-07", note='更正（Gemini G-A01 第 08 批 A01-towa-01、OBS-B08-01、SUG-B08-02）——(1) Val 頁去掉 2019 年的 P/E 分位改讀 G 欄輔助欄，不再用聯集運算子（LibreOffice 存檔時改寫成波浪號，Microsoft Excel 無法開檔），數值不變；(2) PL 頁情境 B 標題的顆數係數改讀 um28_B／um29_B（原寫死 ×0.8／0.85）；(3) Sources 頁刪去過時的「第二季決算短信本輪未取得」。目標價與評等不變；同版修正（2026-12-07 獨立核對必修，規格 3a）：非營業投資 inv_v 13.962 → 0（原為「投資その他の資産・その他」全額、組成不明；3 月期決算短信未取得、中間短信未別掲投資有価証券）；期間股利 dps_tgt 30 円（FY2026 預想）→ 最近已發放年度 2026年3月期 20 円 × 75,028,019 股 ÷ 股數（約 20 円）。同版修正後以 12 月 4 日收盤計加權目標價 1,372.99 → 1,272.79，放空不變（本句之前「目標價與評等不變」指第 08 批更正本身）', short='Excel 開檔修正、情境 B 係數文字（Gemini G-A01 第 08 批）'))
print(_vn.apply(wb, prev='v0.3.9', ver='v0.3.10', built="2026-12-19", note='依 Gemini G-A01R2 第 08 批 A02-towa-01、02、03 更正：非營業投資 inv_v 由 0 改為 2026 年 3 月期決算短信的投資有価証券 7.554505（十億日圓），租賃 lease_v 由資產側リース資産 1.192 改為負債側リース債務 0.551933；受注高兩列標記改為 Verified'))
# v0.4.0（2026-12-25，個股檢查修正）：同業前瞻本益比＝收盤 ÷ In 頁 L 節的未來 12 個月 EPS（同一家同業在各模型用同一值）
def _peers04(wb):
    Vw = wb["Val"]; n_ = 0
    for r_ in range(1, Vw.max_row + 1):
        t_, f_ = Vw.cell(r_, 2).value, Vw.cell(r_, 3).value
        k_ = {"6146.T": "peps_6146", "7729.T": "peps_7729", "0522.HK": "peps_0522", "BESI.AS": "peps_BESI", "KLIC": "peps_KLIC"}.get(t_)
        m_ = _re.match(r"^=([\d.]+)/\(", str(f_)) if k_ else None
        if m_:
            Vw.cell(r_, 3).value = f"={m_.group(1)}/{k_}"
            Vw.cell(r_, 5).value = f"{Vw.cell(r_, 4).value} 收盤 {m_.group(1)}（Yahoo Finance）÷ 未來 12 個月每股盈餘（In 頁 {k_}）" + ("；這家的共識早於 11 月 4 日財報，且正好是中位數" if t_ == "7729.T" else ""); n_ += 1
    assert n_ == 5, n_
_peers04(wb)
print(_vn.apply(wb, prev='v0.3.10', ver='v0.4.0', built="2026-12-25", note=open(os.path.join(_HERE, "v040_note.txt"), encoding="utf-8").read().strip(), short="在手訂單與公司對次年營收的說法入模、同業每股盈餘更新"))
for _r in range(4, wb["In"].max_row + 1):   # 目標時點與權重的顯示格式
    if wb["In"].cell(_r, 1).value in ("px_d", "tgt_d"): wb["In"].cell(_r, 5).number_format = "yyyy-mm-dd"
    elif wb["In"].cell(_r, 1).value in ("ntm_a", "ntm_b", "ntm_c", "cn_sh", "cn_cutC", "cn_cutAB"): wb["In"].cell(_r, 5).number_format = "0.0%"
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "towa")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("TOWA_ROWS"):
    json.dump(dict(IN=IN_ROW, SUMR={f"{a}|{b}": v for (a, b), v in SUMR.items()}, PB=PB, EXT=EXT, T=T, EPSR=EPSR, PL_CHK=PL_CHK,
                   PCT=PCT_ROWS, POS=POS, VAL=VAL, V4=(VH, V4E), CUR=CUR, CMH=CMH, OLD=(OLD, OLDE), CYC=(CYCR, CYH), P1=p1, SENS_LAST=SENS_LAST, RC_LAST=RC_LAST),
              open(os.environ["TOWA_ROWS"], "w"), ensure_ascii=False)
