# 中際旭創（300308.SZ／3308.HK）收支與估值模型 v0.2.2（AI 半導體 Project：網通次產業內複製——光模組）
# 用法：python3 innolight/build_innolight.py raw.xlsx ；再以 LibreOffice headless 重算
# 會計年度＝日曆年，FY(t)＝CY(t)，不做平移。金額：十億人民幣（RMB B）；市場：十億美元（US$B，讀 markets/network）；EPS：人民幣。
# 口徑：中國會計準則；淨利＝歸屬母公司股東淨利。公司不給營收或獲利指引；FY2026 錨點＝1H26 實績＋2H26 假設（Q3 季報 10-31 前公布後更新）。
import sys, os, glob
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools"))
import cycle_position as CP
import fcff_dcf as FD   # v0.4：標準版 DCF（無槓桿自由現金流＋WACC）共用模組
import valuation_rule as VR
sys.path.insert(0, os.path.join(ROOT, "siliconomics"))
import reader as SIL   # Siliconomics 快照（行業變數單一來源）

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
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
NET_F = only("markets/network/dist/*.xlsx"); TSMC_F = only("tsmc/dist/*.xlsx")
rel = lambda f: os.path.relpath(f, ROOT)
NETR = {}
for r in openpyxl.load_workbook(NET_F, data_only=True)["Mkt"].iter_rows(min_row=4):
    lab = r[0].value
    if lab in ("  其中 CPO", "  其中可插拔", "AI IT 資本支出（加速器 × 每顆 IT capex）", "scale-out 光模組"):
        NETR[lab.strip()] = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
assert len(NETR) == 4 and all(v is not None for k in NETR for v in NETR[k][0]), NETR.keys()
# 網通 CPO 三情境（markets/network v0.2.3；Andy 2026-10-25 13:13：技術替代屬行業情境，A＝替代快、C＝慢，公司讀同字母）
NETS = {}
for r in openpyxl.load_workbook(NET_F, data_only=True)["Mkt"].iter_rows(min_row=4):
    for s_ in ("A", "B", "C"):
        for k_, l_ in (("mpl", f"  其中可插拔（情境 {s_}）"), ("mcp", f"  其中 CPO（情境 {s_}）")):
            if r[0].value == l_:
                NETS[(k_, s_)] = ([r[2 + j].value for j in range(4)], f"{rel(NET_F)}｜Mkt!C{r[0].row}:F{r[0].row}")
assert len(NETS) == 6 and all(v is not None for k in NETS for v in NETS[k][0]), NETS.keys()
NETR["其中可插拔"] = NETS[("mpl", "A")]; NETR["其中 CPO"] = NETS[("mcp", "A")]   # 情境 A 列（數值＝主表「其中可插拔」「其中 CPO」）
TS = {}
for r in openpyxl.load_workbook(TSMC_F, data_only=True)["In"].iter_rows(min_row=4):
    k = r[0].value
    if k and str(k).startswith("um"):
        TS[k] = (r[4].value, f"{rel(TSMC_F)}｜In!E{r[0].row}")
assert all(f"um{y}_{s}" in TS for y in (28, 29) for s in SC), TS.keys()

# ---------------- In ----------------
IN = wb.active; IN.title = "In"
IN["A1"] = "In — 輸入（藍字；基準欄 E，低 D、高 F）。公司金額：十億人民幣（RMB B）；市場：十億美元（US$B）；比例：%。每個輸入附兩個來源（找不到者寫「未找到」）；公司原文算一個"
IN["A2"] = "標記：Verified／Interested-party／Analogy／Assumed／Derived；Analogy、Assumed 給低／高區間。SemiAnalysis 未使用。公司原文＝深交所定期報告與公告（經財經媒體轉載）；公司不給營收指引；客戶名稱、800G／1.6T 份額只有次級來源"
hdr(IN, 3, ["鍵", "項目", "單位", "低", "基準", "高", "標記", "來源1", "來源2／說明"])
rows = []; sec = lambda t: rows.append(("sec", t)); inp = lambda *a: rows.append(a)
H1 = "https://finance.sina.com.cn/stock/hkstock/ggscyd/2026-08-21/doc-iniparan1339641.shtml"
H1M = "https://news.10jqka.com.cn/field/20260822/679192522.shtml"
FY25 = "https://finance.eastmoney.com/a/202603313690297170.html"
K36 = "https://eu.36kr.com/en/p/3917474184195719"
HCT = "https://hellochinatech.com/p/zhongji-innolight-optical-transceiver"
CONS = "https://basic.10jqka.com.cn/300308/worth.html"
LC = "https://lightcounting.com/newsletter/en/may-2026-optical-vendor-landscape-376"
AJ = "https://pdf.dfcfw.com/pdf/H3_AP202610121830372080_1.pdf"

sec("A. AI 光模組市場（讀 markets/network 成品；情境 A（原始顆數），B／C 依顆數係數縮放）")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"mpl_{y}", f"AI 可插拔光模組市場 20{y}", "US$B", None, NETR["其中可插拔"][0][j], None, "Derived", NETR["其中可插拔"][1],
        "加速器顆數 × 每顆光學內容（scale-out 為主；2029 含 scale-up 光學）− CPO" if y == 26 else "同上")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"mcp_{y}", f"AI CPO 光學市場 20{y}", "US$B", None, NETR["其中 CPO"][0][j], None, "Derived", NETR["其中 CPO"][1], "共同封裝光學；網通模型的 CPO 滲透路徑" if y == 26 else "同上")
for j, y in enumerate((26, 27, 28, 29)):
    inp(f"itc_{y}", f"AI IT 資本支出 20{y}", "US$B", None, NETR["AI IT 資本支出（加速器 × 每顆 IT capex）"][0][j], None, "Derived", NETR["AI IT 資本支出（加速器 × 每顆 IT capex）"][1], "Recon 用：中際旭創 AI 營收 ÷ AI IT 資本支出" if y == 26 else "同上")
for s in SC:
    inp(f"um28_{s}", f"情境 {s}（個股自訂）：2028 顆數 ÷ 原始顆數", "x", None, TS[f"um28_{s}"][0], None, "Assumed", TS[f"um28_{s}"][1], SIL.scen_note(s, 28, TS[f"um28_{s}"][0]))
    inp(f"um29_{s}", f"情境 {s}（個股自訂）：2029 顆數 ÷ 原始顆數", "x", None, TS[f"um29_{s}"][0], None, "Assumed", TS[f"um29_{s}"][1], SIL.scen_note(s, 29, TS[f"um29_{s}"][0]))

sec("B. 中際旭創份額與單價（本專案為權威：網通內容與廠商份額，規則第 13 條）")
inp("rel_27", "可插拔份額 2027 ÷ 2026（相對值）", "x", 0.85, 0.95, 1.05, "Assumed", "LightCounting 2025 排名：中際旭創第一（US$5.3B，+61%）、新易盛第二（US$3.5B，+189%，首次超過 Coherent）（Interested-party）", HCT + "：800G 約 35–40%、1.6T 約 50–70%（次級來源）")
inp("rel_28", "可插拔份額 2028 ÷ 2026", "x", 0.70, 0.90, 1.05, "Assumed", "同上；新易盛、Coherent 搶 1.6T 份額", "美國 FCC 26-50（2026-07）光模組目前只列為揭露元件；1260H 清單（2026-06）（鉅亨轉引花旗）")
inp("rel_29", "可插拔份額 2029 ÷ 2026", "x", 0.60, 0.85, 1.05, "Assumed", "同上", "—")
inp("usC_27", "美國限制：保守情境的可插拔份額係數 2027（再乘份額相對值；1＝沒有限制）", "x", 0.85, 0.95, 1.0, "Assumed", "美國 FCC 2026 年擬限制中國光模組：https://certifiedstrategic.com/insights/us-chinese-optical-transceiver-ban-australia-ai-data-centres（11 月中轉述路透：限制中國新型號光模組的方案仍在推進、未定案；門檻可能只管 3.2T 或涵蓋所有新型號，泰國產能是否豁免未定）；SCMP 2026-09-11 https://www.scmp.com/tech/big-tech/article/3367219/chinese-optical-transceiver-makers-dodge-us-ban-now-fcc-updates-rules（FCC 9 月定案的設備授權規則沒有點名光模組）；花旗情境 https://hao.cnyes.com/post/262773", "三年依序 0.95／0.61／0.59：乘上份額相對值後約 0.90／0.55／0.50；沒有實證，低＝涵蓋所有新型號且泰國產能不豁免、高＝只管 3.2T 等新一代產品。海外營收占 90.6%（FY2025，公司）")
inp("usC_28", "美國限制：保守情境的可插拔份額係數 2028（再乘份額相對值；1＝沒有限制）", "x", 0.45, 0.61, 0.85, "Assumed", "同上", "—")
inp("usC_29", "美國限制：保守情境的可插拔份額係數 2029（再乘份額相對值；1＝沒有限制）", "x", 0.4, 0.59, 0.85, "Assumed", "同上", "—")
inp("cpo_27", *SIL.row9("cposh_innolight_27")[1:])
inp("cpo_28", *SIL.row9("cposh_innolight_28")[1:])
inp("cpo_29", *SIL.row9("cposh_innolight_29")[1:])
inp("pxr_27", "單價係數 2027（相對網通模型每顆內容；基準 1）", "x", 0.90, 1.0, 1.05, "Assumed", "網通模型每顆光學內容已含世代單價；本係數只在 Sens 動（降價快於模型）", "公司 10-23：價格體系健康、競爭有序（Interested-party）")
inp("pxr_28", "單價係數 2028", "x", 0.80, 1.0, 1.05, "Assumed", "同上", "—")
inp("pxr_29", "單價係數 2029", "x", 0.72, 1.0, 1.05, "Assumed", "同上", "—")
inp("fx", "人民幣兌美元（RMB／USD）", "RMB", *SIL.vals("fx_rmb"), "Verified", FY25 + "：人民幣兌美元每變動 4%，稅前利潤約變動 6.45 億元（公司）", "Siliconomics SIF_fx_rmb（中國經濟網 2026-10-16 中間價 6.7220；v0.8.2 前 7.1）；海外營收占 90.6%（FY2025，公司）")

sec("C. 其他營收（國內、電信、100G 以下、元件；網通模型未涵蓋）")
inp("oth_s", "其他營收 ÷ 總營收（FY2025、FY2026）", "%", 0.05, 0.08, 0.12, "Assumed", FY25 + "：國內營收 36.03 億元（9.4%），含國內 AI 的 400G／800G", "光模組以外產品占 1.0%（搜狐轉載公司資料）")
inp("g_oth", "其他營收年增（FY2027 起）", "%", 0.0, 0.10, 0.20, "Assumed", "國內營收 FY2025 +14.5%（公司）", "—")

sec("D. 毛利率")
inp("gm_h2", "4Q26 毛利率（3Q26 已為實績，46.6%）", "%", 0.45, 0.465, 0.48, "Assumed", H1M + "：1H26 光模組毛利率 46.59%（+6.63pt）", HCT + "：1Q26 46%（歷史新高）→ 2Q26 約 47%（推導）")
inp("gm_27", "毛利率 2027", "%", 0.43, 0.47, 0.49, "Assumed", "1.6T、矽光占比上升（上推）vs 降價（下壓）", AJ + "：光學元件與雷射約占成本 25–35%、DSP 等電子 20–28%（Singularity Research，次級來源）")
inp("gm_28", "毛利率 2028", "%", 0.40, 0.46, 0.48, "Assumed", "同上；FY2024 光模組 34.65%、FY2025 42.61%（公司）", "—")
inp("gm_29", "毛利率 2029", "%", 0.36, 0.45, 0.47, "Assumed", "同上", "—")

sec("E. FY2026 錨點（1H26 實績＋2H26 假設）")
inp("h1_rev", "1H26 營收", "RMB B", None, 41.778, None, "Verified", H1 + "：417.78 億元（+182.49%）", H1M + "：同值；光模組 413.55 億元")
inp("h1_gm", "1H26 全公司毛利率（前三季毛利 − 第三季毛利，÷ 上半年營收）", "%", None, 0.4625, None, "Derived", "公司前三季毛利 322.66 億元（毛利率 46.39%）、第三季毛利率 46.61%（21 世紀經濟報導 2026-12-24，https://www.21jingji.com/article/20261224/herald/dbc5d0475d2069c33868b3e46bb91134.html；公司數字，媒體轉載）：（322.66 − 277.69 × 46.61%）÷ 417.78", "v0.4.8 前以光模組毛利率 46.59% 代用全公司；全年毛利合計不變，只改上半年與第三季的分配")
inp("h1_ni", "1H26 歸母淨利", "RMB B", None, 13.651, None, "Verified", H1 + "：136.51 億元（+241.70%）", H1M + "：同值")
inp("h1_eps", "1H26 基本 EPS", "RMB", None, 12.31, None, "Verified", H1 + "：12.31 元", "—")
inp("q1_rev", "1Q26 營收", "RMB B", None, 19.496, None, "Verified", "https://www.ithome.com/0/940/030.htm：公司一季報 194.96 億元（+192%）", "1H26 417.78 − 2Q26 222.82＝194.96")
inp("q_g", "4Q26 營收季增（3Q26 已為實績）", "%", "=(h1_rev-q1_rev)/q1_rev-1", "=(q3_rev/q1_rev)^0.5-1", "=q3_rev/(h1_rev-q1_rev)-1", "Assumed", "最近兩季的平均季增（兩檔同一規則）：2026 年第一到第三季 194.96 → 222.82 → 277.69 億元（公司季報），兩季複合平均", "低＝第二季季增、高＝第三季季增。前版 15%（低 5%、高 25%）；共識 FY2026 營收隱含約 +31%（只供對照）")
inp("tx", "有效稅率", "%", 0.12, 0.15, 0.18, "Assumed", "高新技術企業 15%；海外子公司（泰國等）不同：未找到", "—")
inp("attr", "歸母淨利 ÷ 淨利（含少數股權）", "x", 0.90, 0.932, 0.97, "Derived", "東方財富轉載 FY2025 年報（網址見 Sources）：歸母 107.97 ÷ 淨利 115.8 億元", "1H26 少數股權：未找到")
inp("sh_post", "2026-09-30 流通股數（股本扣庫存股）", "十億股", None, "=1.177910-0.0056531", None, "Verified", "公司 2026 年第三季度報告（公告編號 2026-101）：股本 1,177,909,641 股 − 庫存股 565.31 萬股（待註銷）", "與 DCF 評價用股數 sh_v 同口徑（v0.5 起）；前版以總市值 ÷ 股價推得 1.1779，沒有扣庫存股")
inp("q_sh_h1", "1H26 加權股數", "十億股", None, "=h1_ni/h1_eps", None, "Derived", "歸母淨利 ÷ 基本 EPS", "—")

sec("F. FY2025 實績")
inp("a25_rev_in", "FY2025 營收", "RMB B", None, 38.24, None, "Verified", K36 + "：382.4 億元（+60.25%）", FY25 + "：同值")
inp("a25_gm_in", "FY2025 毛利率（光模組代用）", "%", None, 0.4261, None, "Verified", "東方財富轉載 FY2025 年報（網址見 Sources）：光模組 42.61%（+7.96pt）", "全公司毛利率：未找到")
inp("a25_ni_in", "FY2025 歸母淨利", "RMB B", None, 10.797, None, "Verified", K36 + "：107.97 億元（+108.78%）", FY25 + "：同值")
inp("a25_sh_in", "FY2025 股數（近似）", "十億股", None, "=q_sh_h1", None, "Derived", "FY2025 年報 EPS：未找到；以 1H26 加權股數近似", "—")

sec("G. 營業費用、股數（FY2027 起）")
inp("phi", "營業費用（含減值與其他）成長對營收成長的彈性", "x", 0.40, "=Q!B26", 0.80, "Derived", "FY2026 錨點營業費用年增 ÷ 營收年增（Q 頁）", "FY2025 銷售＋管理＋研發＋財務費用 27.86 億元、銷售費用率 0.59%（公司）")
inp("opx_adj", "營業費用額外占營收比（Sens 用；基準 0）", "pt", -0.01, 0.0, 0.02, "Assumed", "無", "Sens 用 +2 個百分點")
inp("sh_g", "股數年變動", "%", -0.01, 0.0, 0.01, "Assumed", "H 股發行後無已知增發；有回購（9 月 806.93–944.68 元成交）", "—")
inp("mf", "AI 市場係數（Sens 用；FY2027 起）", "x", 0.8, 1.0, 1.2, "Assumed", "網通模型 2027 年可插拔光模組 +84%", "±20%")

sec("H. 共識、市場資料（只作 Recon 對帳，不作校準）")
for y, rv, ni, eps in ((26, 105.909, 33.988, 29.15), (27, 205.406, 68.818, 58.95), (28, 290.057, 99.866, 85.61)):
    inp(f"cons_rev{y}", f"共識 FY20{y} 營收", "RMB B", None, rv, None, "Interested-party", CONS + "（15 家，2026-12-24；前版為 2026-10-23）", "區間見同頁")
    inp(f"cons_ni{y}", f"共識 FY20{y} 歸母淨利", "RMB B", None, ni, None, "Interested-party", CONS + "（26 家，2026-12-24；前版為 2026-10-23）", "—")
    inp(f"cons_eps{y}", f"共識 FY20{y} EPS", "RMB", None, eps, None, "Interested-party", CONS + "（26 家，2026-12-24；前版為 2026-10-23）", "—")
inp("gs_ni27", "高盛 FY2027 歸母淨利（單一券商）", "RMB B", None, 86.9, None, "Interested-party", "https://www.21jingji.com/article/20261023/c6f736ac52a4cda8658a9afc828059c5.html：高盛（9 月）2026、2027 約 404、869 億元，目標價 2,645 元", "H 股聯席保薦人之一（利害關係）")
inp("lc_dc26", "LightCounting 2026 全球數通光模組市場", "US$B", None, 22.8, None, "Interested-party", AJ + "：約 228 億美元（引 LightCounting）", "網通模型 2026 可插拔 AI 光學較高（見 A 節）")
inp("sh800", "800G 份額（次級來源，中點）", "%", 0.35, 0.375, 0.40, "Interested-party", HCT + "：35–40%", "Photon Cap：中際旭創＋新易盛約占 NVIDIA 800G 60%")
inp("sh16", "1.6T 份額（次級來源，中點）", "%", 0.50, 0.60, 0.70, "Interested-party", HCT + "：50–70%", K36 + "：1.6T 全球份額 50% 以上（未經證實的公開資訊）")
inp("pe_fair_andy", "Andy 先驗：合理 P/E", "x", None, 30, None, "Assumed", "先驗_Andy_中際旭創_20261024 Q8b（Drive；不在本 repo）", "只作對照")

sec("I. 價格與估值")
inp("px", "股價（2026-11-20 收盤，A 股）", "RMB", None, 393.2, None, "Interested-party", "工作單 px1120；Yahoo Finance 日線收盤 2026-11-20（300308.SZ；`closes_20261109_20261120.csv`；本公司、同業統一同日）", "v0.4.6 為 2026-11-13 收盤 466.20；v0.4.5 為 2026-11-05 收盤 493.33；原 v0.4.3：533.38（2026-11-04 收盤）；v0.4.2：553.00（2026-10-30）")
inp("px_hi", "52 週高點", "RMB", None, 1416.88, None, "Interested-party", "https://www.google.com/finance/quote/300308:SHE?hl=zh：52 週區間 337.00–1,416.88", "—")
sec("J. 目標價情境權重（v0.1.1 新增；Val 頁第 0 節用）")
for s, w in (("A", 0.3), ("B", 0.5), ("C", 0.2)):
    inp(f"tp_w{s}", f"目標價情境權重 {s}", "%", None, w, None, "Assumed", "Andy 可改（工作單 2026-10-25 預設 A 0.3／B 0.5／C 0.2）", "三者合計應為 100%（Val 頁第 0 節列示）")

sec("K. 目標價（DCF＋Comparable）與收斂法參數（v0.2 新增；黃底，Assumed，Andy 可改）")
inp("tp_g", "收斂法情境 B 的 FY2032 營收年增（v0.4 起不再用於 DCF，DCF 永續成長率見 M2 節 g_tv）", "%", None, 0.04, None, "Assumed", "Andy 可改（工作單預設 4%）", "v0.4 刪除 tp_r、tp_roe（舊股東現金流法 DCF 參數）；本值只決定 FY2030–FY2032 收斂路徑（fade_g）")
inp("tp_w_dcf", "目標價中 DCF 的權重；其餘為 Comparable", "%", None, 0.5, None, "Assumed", "Andy 可改（工作單 2026-10-25 11:53 定 DCF／Comparable 各半）", "—")
inp("fade_gA", "收斂法：情境 A 於 FY2032 的營收年增（＝tp_g＋2pt）", "%", None, "=tp_g+0.02", None, "Assumed", "工作單 2026-10-25 11:20 收斂法；FY2030 起由 FY2029 年增線性收斂", "FY2030 起為收斂法，非驅動因子推導")
inp("fade_gB", "收斂法：情境 B 於 FY2032 的營收年增（＝tp_g）", "%", None, "=tp_g", None, "Assumed", "同上", "—")
inp("fade_gC", "收斂法：情境 C 於 FY2032 的營收年增（＝tp_g−2pt）", "%", None, "=tp_g-0.02", None, "Assumed", "同上", "—")
inp("fade_mA", "收斂法：情境 A 的中段淨利率（＝情境 A FY2029 淨利率）", "%", None, None, None, "Derived", "PL 頁情境 A FY2029（公式於建置時連結）", "—")
inp("fade_mB", "收斂法：情境 B 的中段淨利率（＝FY2029 與十年平均的中點；十年平均以 FY2029 × 0.8 代替）", "%", None, None, None, "Assumed", "十年平均淨利率（2016–2025，與本模型同口徑）：未找到，依工作單以 FY2029 × 0.8 代替；本列＝（FY2029＋FY2029 × 0.8）÷ 2", "Andy 可改")
inp("fade_mC", "收斂法：情境 C 的中段淨利率（＝十年平均；以情境 C FY2029 × 0.8 代替）", "%", None, None, None, "Assumed", "十年平均淨利率：未找到，依工作單以情境 C FY2029 淨利率 × 0.8 代替", "Andy 可改")
inp("cons_tp", "市場共識目標價（賣方平均）", 'RMB', None, 1321, None, "Interested-party", 'stockanalysis（S&P Global 彙整）預測頁：14 位分析師平均 1,321、中位數 1,400、區間 430–1,800（2026-10-25 擷取）', '同站統計頁 1,392.11（17 位）；兩頁家數不同，取預測頁；多數目標價訂於 10 月股價下跌前')
inp("cons_feps", '共識 12 個月後前瞻 EPS（目標時點起算未來 12 個月；權重同 Val 第 36 列）', 'RMB', None, '=fe_w*CHOOSE(MIN(YEAR(fe_t)-2026,2),cons_eps27,cons_eps28)+(1-fe_w)*cons_eps28', None, "Derived", 'In 頁同花順共識 FY2027、FY2028 EPS（與本模型前瞻 EPS 同期間）', "共識只放 Recon 與本列，不作校準")
# v0.4：標準版 DCF（無槓桿自由現金流＋WACC；tools/fcff_dcf.py）。評價日沿用 v0.2 的 2026 年底；股價 2026-10-30、rf 2026-11-05；資產負債為 2026-06-30（合併）＋ 7 月 H 股募資
Q3_SRC = "中際旭創 2026 年第三季度報告（公告編號 2026-101，2026-10-30；巨潮資訊 https://static.cninfo.com.cn/finalpage/2026-10-30/1225643953.PDF）；新浪財經資產負債表（2026-09-30 欄；https://vip.stock.finance.sina.com.cn/corp/go.php/vFD_BalanceSheet/stockid/300308/ctrl/part/displaytype/4.phtml）"
SAQ = "stockanalysis.com 300308（SHE）財報頁（資料商整理公司中國會計準則合併財報；2026-11-05 讀取）"
for _row in FD.in_rows(dict(
        date="2026-12-31（同 v0.2 DCF 基準日）", ccy="RMB", amt="RMB B", shu="十億股",
        rf=(0.0161, "Trading Economics 中國 10 年期國債殖利率：2026-11-05 1.61%（1.6080；https://tradingeconomics.com/china/government-bond-yield；2026-11-05 讀取）",
            "同頁：11-02 約 1.60%、10-19～20 約 1.66%（價格日 10-30 約 1.6%）", "無風險利率（人民幣 10 年期國債殖利率，2026-11-05）"),
        rf_us=(0.05, "美國財政部每日殖利率曲線 10 Yr：2026-10-23 5.00%（https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；2026-11-05 讀取）", "FRED DGS10（https://fred.stlouisfed.org/series/DGS10）：10-28～10-30 5.05%／4.98%／4.94%；只用於 Sens「美元口徑折現」（Andy 2026-11-05 23:16 定案）"),
        beta_fixed=("=(beta_u-beta_du)*(1+(1-tax_w)*beta_de)", "=beta_u*(1+(1-tax_w)*beta_de)", "=(beta_u+beta_du)*(1+(1-tax_w)*beta_de)", "Derived",
                    "自算產業 β：CN 光通訊 同業 6 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 上證綜指 000001.SS 迴歸，Hamada 去槓桿、現金修正）；Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；以本公司市值 D/E 與稅率重新加槓桿（Hamada：βL＝βU ×（1＋(1 − tax_w) × D/E）；Andy 2026-11-05 21:21）",
                    "低／高＝β_u ∓ beta_du（0.3），各自同式重新加槓桿（Analogy；工作單第二輪修正，Andy 2026-11-05 23:16 定案；tools/fcff_dcf.py v2 write_sens）；個股迴歸 β 未取得"),
        erp=(0.04, 0.05, 0.06, "工作單 2026-11-05 預設 5%（成熟市場）；中國另加 CRP"),
        crp=(0.0091, "Interested-party", "Damodaran Country Risk Premium（2026-01-05 更新）：China Moody's A1、違約利差 0.60%、CRP 0.91%、總 ERP 5.14%（https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html；2026-11-05 讀取）",
             "2026-07 更新檔（ctrypremJuly26.xlsx）在建置環境無法讀取；Andy 2026-11-05 20:45：非美國 ERP＝5%＋CRP、不設股權成本下限"),
        kd=("=rf+0.01", "Assumed", "公司借款利率未逐筆揭露；kd＝rf＋1pt", "負債（借款＋租賃）占資本約 0.3%，對 WACC 影響很小"),
        tax_w=("=tx", "Assumed", "＝In 頁 tx（高新技術企業 15%）", "NOPAT 亦用 tx"),
        debt=("=0.336179+0.870493+0.485934+5.063001", "Verified", "中際旭創 2026 年第三季度報告（公告編號 2026-101，2026-10-30；巨潮資訊 https://static.cninfo.com.cn/finalpage/2026-10-30/1225643953.PDF）：2026-09-30 短期借款 336.18＋一年內到期的非流動負債 870.49＋長期借款 485.93＋長期應付款 5,063.00（RMB M；p.4 變動原因「子公司增資事項涉及的回購義務增加」，類債，規格第 3 節）", "長期應付款 2025 年底 900.19；回購義務以類債全額扣除（v0.4.8 起；Gemini G-A01 第 10 批 A01-innolight-02）——不扣時 debt_v＝1.692606（待 Andy）；增資現金已在貨幣資金內，少數股東權益 4,951.08 另列，未重複；一年內到期的非流動負債含一年內到期租賃（未拆分），全數列為債務"),
        lease=(0.163561, "Verified", "中際旭創 2026 年第三季度報告（公告編號 2026-101，2026-10-30；巨潮資訊 https://static.cninfo.com.cn/finalpage/2026-10-30/1225643953.PDF）：2026-09-30 租賃負債 163.56（RMB M；非流動）", "流動部分含在上列一年內到期的非流動負債"),
        cash=("=53.489467+2.279642", "Verified", "中際旭創 2026 年第三季度報告（公告編號 2026-101，2026-10-30；巨潮資訊 https://static.cninfo.com.cn/finalpage/2026-10-30/1225643953.PDF）：2026-09-30 現金流量表期末現金及現金等價物 53,489.47＋交易性金融資產 2,279.64（RMB M；p.7 為以公允價值計量的股權投資）", "規格 3a 排除受限資金：貨幣資金 53,532.49 − 現金等價物 53,489.47＝43.03 不計（v0.4.8 起）；已含 2026-07 H 股募資"),
        inv=("=3.004265+1.083882", "Verified", "中際旭創 2026 年第三季度報告（公告編號 2026-101，2026-10-30；巨潮資訊 https://static.cninfo.com.cn/finalpage/2026-10-30/1225643953.PDF）：2026-09-30 長期股權投資 3,004.27＋其他非流動金融資產 1,083.88（RMB M；p.3：對不具重大影響之相關產業戰略性股權投資，非上市）", "規格 3a 非上市權益投資以帳面計入（v0.4.8 起補其他非流動金融資產；Gemini A01-innolight-02）；Sens 測不計"),
        mi=(4.951079, "Verified", "中際旭創 2026 年第三季度報告（公告編號 2026-101，2026-10-30；巨潮資訊 https://static.cninfo.com.cn/finalpage/2026-10-30/1225643953.PDF）：2026-09-30 少數股東權益 4,951.08（RMB M；帳面）", "市值口徑：子公司未上市，用帳面"),
        stub=dict(bs_date="2026-09-30", val_date="2026-12-31", bs_src=Q3_SRC,
                  div=(1.033, "Derived", "中際旭創 2026 年第三季度報告（公告編號 2026-101，2026-10-30；巨潮資訊 https://static.cninfo.com.cn/finalpage/2026-10-30/1225643953.PDF）：2026-09-30 應付股利約 1,033（RMB M）——已宣告未付，於 stub 期付出", "第四季無其他已宣告股利；買回已反映在 9-30 現金與庫存股（股數已扣庫存股）")),
        dps=("=1.0*1.111118334/sh_v", "Verified", "最近一次已發放的年度現金股利（規格 3a）：中際旭創 2025 年度報告摘要（公告編號 2026-019）利潤分配預案：以 1,111,118,334 股為基數每 10 股派 10 元＝1,111.1 RMB M ÷ 評價用股數", "≈ 每股 0.95 元；v0.4.8 前為 1.40 × FY2026 ÷ FY2025 淨利（發放率推估，規格 3a 不採用）；資料商列 FY2025 每股 1.40 可能含 2025 年中期股利，原文（2025 年中報）Drive 找不到，未計；2026 年中期每股 1.20 元已宣告（9-30 應付股利 1,033 已列 stub 期）"),
        sh=("=1.177910-0.0056531", "Verified", "中際旭創 2026 年第三季度報告（公告編號 2026-101，2026-10-30；巨潮資訊 https://static.cninfo.com.cn/finalpage/2026-10-30/1225643953.PDF）：2026-09-30 股本 1,177,909,641 股 − 庫存股 565.31 萬股（3Q 決議註銷；11.78 → 11.72 億股）", "買回金額（庫存股 49.99 億元）已從 9-30 現金扣除，股數同口徑扣除；v0.4.2 前＝sh_post"),
        fc_da=(None, "=(478.93/10718+653.23/23862+819.47/38240)/3", None, "Interested-party",
               SAQ + "：折舊攤銷 ÷ 營收，FY2023 478.9 ÷ 10,718＝4.47%、FY2024 653.2 ÷ 23,862＝2.74%、FY2025 819.5 ÷ 38,240＝2.14%，平均", "—"),
        fc_cx=(None, "=(1704/10718+2866/23862+2760/38240)/3", None, "Interested-party",
               SAQ + "：資本支出 ÷ 營收，FY2023 1,704 ÷ 10,718＝15.9%、FY2024 2,866 ÷ 23,862＝12.0%、FY2025 2,760 ÷ 38,240＝7.22%，平均", "Sens 用 fc_cx_d ±1pt"),
        fc_cx_ss=("=2760/38240", "Assumed", "長期穩態：最近一年（FY2025）7.22%（營收三年成長 3.6 倍，三年平均高估往後比例；FY2028 起線性收斂）", "≥ 折舊 ×（1＋g）（DCF 頁一致性檢查）"),
        fc_wc=(0.25, "=((2977+4295+304.48-2163-306.25-2.61-442.45)/10718+(4958+7051+610.41-3508-333.31-10-402.17)/23862+(6561+12681+845.4-7800-475.96-26.33-1021)/38240)/3", 0.45, "Interested-party",
               SAQ + "：營運資金＝應收＋存貨＋其他流動資產 − 應付 − 應計費用 − 預收 − 其他流動負債；÷ 營收 FY2023 43.5%、FY2024 35.1%、FY2025 28.1%，平均",
               "Sens 低／高 25%／45%（Assumed）"),
        )):
    rows.append(_row)
inp("fc_nonop", "非營業損益 ÷ 營收（損失為負；DCF 的 EBIT＝稅前利益 − 本值 × 營收）", "%", -0.010, "=-(0.44+0.254)/a26_rev", 0.0, "Derived",
    "2026 年前三季非營業淨損失 ÷ FY2026 營收：公允價值變動損失約 4.4 億元＋H 股募資匯兌與利息淨損失約 2.54 億元（雷遞 2026-10-29 轉述公司三季報，見 q3_ni）",
    "v0.5 更正正負號：FY2027 起的稅前利益由 FY2026 費用率推出，內含上述損失，所以 DCF 要加回；前版扣的是 FY2025 的淨收益（+0.55%）。前三季投資收益未取得；低＝損失占比維持前三季的 −1.0%，高＝0")
inp("beta_u", "產業無槓桿 β（自算 CN 光通訊，Blume 調整後；採用值）", "x", None, "=0.67*beta_u_med+0.33", None, "Derived",
    "自算產業 β：CN 光通訊 同業 6 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 上證綜指 000001.SS 迴歸，Hamada 去槓桿、現金修正）；＝0.67 × 中位數 beta_u_med ＋ 0.33", "Blume 調整 0.67β＋0.33（Andy 2026-11-05 22:55）；用現金修正值：淨現金另計，β 只對營業資產")
inp("beta_u_med", "產業無槓桿 β 中位數（自算 CN 光通訊，Blume 調整前；β 低／高案例用）", "x", None, 2.69, None, "Derived",
    "自算產業 β：CN 光通訊 同業 6 家中位數（Yahoo Finance 月報酬 2021-11～2026-10，對 上證綜指 000001.SS 迴歸，Hamada 去槓桿、現金修正）", "β_u＝0.67 × 本值＋0.33；β 低／高案例改用 β_u ∓ beta_du（v0.4.2 起）")
inp("beta_du", "β 敏感度幅度（低／高＝β_u ∓ 本值，各自重新加槓桿）", "x", None, 0.3, None, "Assumed", "工作單第二輪修正（Andy 2026-11-05 23:16 定案）：β 敏感度改為 β_u ± 0.3", "取代原規則（Blume 前中位數 × 0.8 再 Blume／中位數未調整）")
inp("beta_de", "市值負債權益比 D/E（重新加槓桿用）", "x", None, "=(debt_v+lease_v)/(px*sh_v)", None, "Derived", "＝(債務本金 debt_v ＋ 租賃 lease_v) ÷ (股價 px × 股數 sh_v)", "與 WACC 權重同一口徑")
inp("usA_27", "美國限制：情境 A 的可插拔份額係數 2027（1＝沒有納入限制）", "x", 0.95, 1.0, None, "Assumed", "FCC 限制沒有定案，樂觀情境不納入", "低＝與保守情境相同（usC_27）")
inp("usA_28", "美國限制：情境 A 的可插拔份額係數 2028（1＝沒有納入限制）", "x", 0.61, 1.0, None, "Assumed", "FCC 限制沒有定案，樂觀情境不納入", "低＝與保守情境相同（usC_28）")
inp("usA_29", "美國限制：情境 A 的可插拔份額係數 2029（1＝沒有納入限制）", "x", 0.59, 1.0, None, "Assumed", "FCC 限制沒有定案，樂觀情境不納入", "低＝與保守情境相同（usC_29）")
inp("usB_27", "美國限制：情境 B 的可插拔份額係數 2027（1＝沒有納入限制）", "x", 0.95, 1.0, None, "Assumed", "FCC 限制沒有定案，基準情境不納入", "低＝與保守情境相同（usC_27）")
inp("usB_28", "美國限制：情境 B 的可插拔份額係數 2028（1＝沒有納入限制）", "x", 0.61, 1.0, None, "Assumed", "FCC 限制沒有定案，基準情境不納入", "低＝與保守情境相同（usC_28）")
inp("usB_29", "美國限制：情境 B 的可插拔份額係數 2029（1＝沒有納入限制）", "x", 0.59, 1.0, None, "Assumed", "FCC 限制沒有定案，基準情境不納入", "低＝與保守情境相同（usC_29）")

r = 4
# CO_OVERRIDE（敏感度整本重算用，innolight/sens_innolight.py；「鍵=@lo;鍵=@hi;P.參數=值;…」，@lo／@hi＝In 頁低／高欄；P. 開頭改主引擎參數；正式建置不設）
OVR = dict(kv.split("=", 1) for kv in os.environ.get("CO_OVERRIDE", "").split(";") if "=" in kv)
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__))), "tools", "textdb")); import textdb_inputs as _tdb
rows = _tdb.own(rows, __file__)   # 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
for srow in rows:
    if srow[0] == "sec":
        IN.cell(r, 1, srow[1]).font = BOLD; r += 1; continue
    key, item, unit, lo, base, hi, tag, s1, s2 = srow
    if key in OVR:
        base = {"@lo": lo, "@hi": hi}[OVR[key]] if OVR[key].startswith("@") else float(OVR[key])
        assert base is not None, (key, OVR[key])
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

# ---------------- Q：實績與 FY2026 錨點 ----------------
Q = wb.create_sheet("Q")
Q["A1"] = "Q — 實績與 FY2026 錨點（十億人民幣；EPS 為人民幣；股數為十億股）。藍字＝輸入；黑字＝公式。口徑：歸母淨利；毛利率以光模組（占營收 99%）代用"
Q["A2"] = "FY2026 錨點＝1H26 實績＋2H26（3Q 為季報實績、4Q 營收依季增假設；毛利率 gm_h2；營業費用率同 1H26）。營業費用、減值與其他為殘差：毛利 − 歸母淨利 ÷［（1 − 稅率）× 歸母比例］。v0.3 起 3Q 為 2026-10-29 公布的季報實績（Q 頁 D 欄），4Q 依季增假設"
hdr(Q, 3, ["項目", "FY2025A", "1H26（實績）", "3Q26（實績）", "4Q26（假設）", "2H26 合計", "FY2026 錨點", "標記", "說明"])
def qrow(r, label, vals, fmt="#,##0.000", tag="Verified", note=""):
    Q.cell(r, 1, label)
    for col, v in vals.items():
        c = Q[f"{col}{r}"]; c.value = v; c.number_format = fmt
    Q.cell(r, 8, tag); Q.cell(r, 9, note)
qrow(4, "營收", {"B": "=a25_rev_in", "C": "=h1_rev", "D": "=q3_rev", "E": "=D4*(1+q_g)", "F": "=D4+E4", "G": "=C4+F4"}, tag="Verified／Assumed（4Q）", note="3Q26＝季報實績（v0.3）；4Q＝3Q ×（1＋季增）。原：2Q26＝1H26 − 1Q26；3Q＝2Q ×（1＋季增）")
qrow(5, "毛利", {"B": "=B4*a25_gm_in", "C": "=C4*h1_gm", "D": "=q3_gp", "E": "=E4*gm_h2", "F": "=D5+E5", "G": "=C5+F5"}, tag="Derived")
qrow(6, "毛利率", {c: f"={c}5/{c}4" for c in "BCDEFG"}, fmt="0.0%", tag="Derived")
qrow(7, "稅後歸母係數 ＝（1 − 稅率）× 歸母比例", {c: "=(1-tx)*attr" for c in "BCDE"}, fmt="0.000", tag="Assumed／Derived")
qrow(8, "營業費用、減值與其他（淨）", {"B": "=B5-B10/B7", "C": "=C5-C10/C7", "D": "=D5-D10/D7", "E": "=E4*C9", "F": "=D8+E8", "G": "=C8+F8"}, tag="Derived（殘差）", note="FY2025 殘差 ÷ 營收約 7%，與公司四項費用合計 27.86 億元（7.3%）相近")
qrow(9, "營業費用率", {c: f"={c}8/{c}4" for c in "BCDEFG"}, fmt="0.0%", tag="Derived")
qrow(10, "歸母淨利", {"B": "=a25_ni_in", "C": "=h1_ni", "D": "=q3_ni", "E": "=(E5-E8)*E7", "F": "=D10+E10", "G": "=C10+F10"}, tag="Verified／Derived（3Q、4Q）")
qrow(11, "淨利率", {c: f"={c}10/{c}4" for c in "BCDEFG"}, fmt="0.0%", tag="Derived")
qrow(12, "股數（十億股）", {"B": "=a25_sh_in", "C": "=q_sh_h1", "D": "=sh_post", "E": "=sh_post", "G": "=(C12*2+D12+E12)/4"}, tag="Derived", note="FY2026＝1H 加權 × ½ ＋ H 股發行後 × ½（近似）")
qrow(13, "EPS", {"B": "=B10/B12", "C": "=C10/C12", "D": "=D10/D12", "E": "=E10/E12", "G": "=G10/G12"}, fmt="0.00", tag="Derived", note="1H26 公司揭露 12.31")
qrow(14, "其他營收（國內、電信等；＝營收 × oth_s）", {"B": "=B4*oth_s", "G": "=G4*oth_s"}, tag="Assumed")
qrow(15, "AI 營收（＝營收 − 其他）", {"B": "=B4-B14", "G": "=G4-G14"}, tag="Derived")
qrow(16, "AI 營收（US$B ＝ ÷ fx）", {"B": "=B15/fx", "G": "=G15/fx"}, tag="Derived")
Q.cell(21, 1, "FY2026 錨點與共識的距離（參考；校準未使用共識）").font = BOLD
Q.cell(22, 1, "FY2026 營收 ÷ 共識 − 1"); Q["B22"] = "=G4/cons_rev26-1"
Q.cell(23, 1, "FY2026 歸母淨利 ÷ 共識 − 1"); Q["B23"] = "=G10/cons_ni26-1"
Q.cell(24, 1, "FY2026 營收年增"); Q["B24"] = "=G4/B4-1"
Q.cell(25, 1, "FY2026 營業費用年增"); Q["B25"] = "=G8/B8-1"
Q.cell(26, 1, "營業費用彈性（營業費用年增 ÷ 營收年增；In 頁 phi 的依據）"); Q["B26"] = "=B25/B24"
Q.cell(27, 1, "1H26 EPS（模型）vs 公司揭露 12.31"); Q["B27"] = "=C13/h1_eps-1"
for rr in range(22, 28): Q[f"B{rr}"].number_format = "0.0%" if rr != 26 else "0.00"
for nm, rr in (("rev", 4), ("gp", 5), ("opx", 8), ("ni", 10), ("sh", 12), ("eps", 13), ("oth", 14), ("ai", 15), ("aiu", 16)):
    defname(f"a25_{nm}", f"Q!$B${rr}"); defname(f"a26_{nm}", f"Q!$G${rr}")
Q.column_dimensions["A"].width = 52
for c in "BCDEFG": Q.column_dimensions[c].width = 15
Q.column_dimensions["H"].width = 26; Q.column_dimensions["I"].width = 80
Q.freeze_panes = "B4"

# ---------------- 引擎 ----------------
FYS = (2025, 2026, 2027, 2028, 2029); FC = {2025: "C", 2026: "D", 2027: "E", 2028: "F", 2029: "G"}
BU = (2026, 2027, 2028, 2029)
umx = lambda y, s: {2026: "1", 2027: "1", 2028: f"um28_{s}", 2029: f"um29_{s}"}[y]
mk = lambda b, y, s: f"{b}_{y % 100}" if s == "A" else f"{b}{s}_{y % 100}"   # 網通 CPO 三情境：情境 A 讀 A 節，B、C 讀同字母列
_mfy = lambda m, y: m[y] if isinstance(m, dict) else m   # Siliconomics v0.13：mf 可為年別 dict（Sens「Wattonomics 錨定」案例）；預設字串不變
DEFP = dict(scn="A", us=None, rel="rel", cpo="cpo", pxr="pxr", gm="gm", mf="1", fx="fx", gn="g_oth", opxa="0")
for _k, _p in (("mf", "mf"), ("opx_adj", "opxa")):   # 主引擎的 mf、opxa 預設為常數（只在 Sens 案例動）：敏感度快照時改讀 In 頁低／高欄（正式建置不進此分支）
    if _k in OVR: DEFP[_p] = _k + OVR[_k].replace("@", "_")
for _k, _v in OVR.items():   # P.<參數>＝主引擎參數直接改名（例：P.us=C 美國限制案例）
    if _k.startswith("P."): DEFP[_k[2:]] = _v
WTA_ALT = {2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}   # v0.4.5：三層協調 C4 另一側讀數建置（tools/coord/alt_run.py）：情境 B、C 的可插拔與 CPO 光學市場 CY2027 起 × wta（＝另一側讀數比值；情境 A 不縮放）
def engine(ws, r0, title, **over):
    P = dict(DEFP); P.update(over); s = P["scn"]
    ws.cell(r0, 1, title).font = BOLD
    R = {}; r = r0 + 1
    hdr(ws, r, ["項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "說明"]); r += 1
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
    F = BU[1:]
    sec_("A. AI 營收（D 欄＝FY2026 校準年；E–G＝FY2027–FY2029）")
    row("mpl", "AI 可插拔光模組市場 × 情境顆數係數", "US$B", {c_(y): f"={mk('mpl', y, s)}*{umx(y, s)}" + ("" if y == 2026 else f"*{_mfy(P['mf'], y)}") for y in BU})
    row("mcp", "AI CPO 光學市場 × 情境顆數係數", "US$B", {c_(y): f"={mk('mcp', y, s)}*{umx(y, s)}" + ("" if y == 2026 or not isinstance(P['mf'], dict) else f"*{P['mf'][y]}") for y in BU})
    row("fxr", "人民幣兌美元", "RMB", {c_(y): ("=fx" if y == 2026 else f"={P['fx']}") for y in BU}, fmt="0.00",
        note="FY2026 校準用基準匯率；Sens 只動 FY2027 起")
    row("sh0", "中際旭創可插拔有效份額（FY2026 校準）＝ AI 營收（美元）÷ 可插拔市場", "%", {"D": f"=a26_aiu/D{R['mpl']}"}, fmt="0.0%",
        note="Derived：FY2026 CPO 營收視為 0；FY2027 起乘相對值")
    row("rel", "份額相對值（÷ FY2026；已乘美國限制係數）", "x", {"D": "=1", **{c_(y): f"={P['rel']}_{y % 100}*us{P['us'] or s}_{y % 100}" for y in F}}, fmt="0.00",
        note="＝In 頁 rel_× × 同情境的美國限制係數（usA_、usB_＝1；usC_ 只進保守情境）")
    row("sh", "可插拔有效份額", "%", {c_(y): f"=$D${R['sh0']}*{c_(y)}{R['rel']}" for y in BU}, fmt="0.0%")
    row("pxr", "單價係數（相對網通模型）", "x", {"D": "=1", **{c_(y): f"={P['pxr']}_{y % 100}" for y in F}}, fmt="0.00")
    row("cps", "中際旭創占 CPO 光學金額", "%", {"D": "=0", **{c_(y): f"={P['cpo']}_{y % 100}" for y in F}}, fmt="0.0%")
    row("aiu", "AI 營收（美元）", "US$B", {"D": "=a26_aiu", **{c_(y): f"={c_(y)}{R['mpl']}*{c_(y)}{R['sh']}*{c_(y)}{R['pxr']}+{c_(y)}{R['mcp']}*{c_(y)}{R['cps']}" for y in F}})
    row("ai", "AI 營收", "RMB B", {"C": "=a25_ai", **{c_(y): f"={c_(y)}{R['aiu']}*{c_(y)}{R['fxr']}" for y in BU}})
    sec_("B. 其他營收與合計")
    row("oth", "其他營收（國內、電信等）", "RMB B", {"C": "=a25_oth", "D": "=a26_oth", **{c_(y): f"={c_(y - 1)}{r}*(1+{P['gn']})" for y in F}})
    row("rev", "營收", "RMB B", {"C": "=a25_rev", **{c_(y): f"={c_(y)}{R['ai']}+{c_(y)}{R['oth']}" for y in BU}})
    row("g", "營收年增", "%", {c_(y): f"={c_(y)}{R['rev']}/{c_(y - 1)}{R['rev']}-1" for y in FYS[1:]}, fmt="0.0%")
    row("aish", "AI ÷ 營收", "%", {c_(y): f"={c_(y)}{R['ai']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    sec_("C. 損益")
    row("gm", "毛利率", "%", {"C": "=a25_gp/a25_rev", "D": "=a26_gp/a26_rev", **{c_(y): f"={P['gm']}_{y % 100}" for y in F}}, fmt="0.0%",
        note="FY2027 起為輸入路徑（1.6T 與矽光上推 vs 降價下壓）")
    row("gp", "毛利", "RMB B", {c_(y): f"={c_(y)}{R['rev']}*{c_(y)}{R['gm']}" for y in FYS})
    row("opb", "營業費用、減值與其他（基準路徑）", "RMB B", {"C": "=a25_opx", "D": "=a26_opx", **{c_(y): f"={c_(y - 1)}{r}*(1+MAX(0,phi*{c_(y)}{R['g']}))" for y in F}})
    row("opx", "營業費用、減值與其他", "RMB B", {"C": f"=C{R['opb']}", "D": f"=D{R['opb']}", **{c_(y): f"={c_(y)}{R['opb']}+{P['opxa']}*{c_(y)}{R['rev']}" for y in F}})
    row("pre", "稅前利益（＝毛利 − 營業費用等）", "RMB B", {c_(y): f"={c_(y)}{R['gp']}-{c_(y)}{R['opx']}" for y in FYS})
    row("prem", "稅前利益率", "%", {c_(y): f"={c_(y)}{R['pre']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("ni", "歸母淨利", "RMB B", {"C": "=a25_ni", "D": "=a26_ni", **{c_(y): f"={c_(y)}{R['pre']}*(1-tx)*attr" for y in F}})
    row("nim", "淨利率", "%", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['rev']}" for y in FYS}, fmt="0.0%")
    row("sh_", "股數", "十億股", {"C": "=a25_sh", "D": "=a26_sh", "E": "=sh_post*(1+sh_g)", **{c_(y): f"={c_(y - 1)}{r}*(1+sh_g)" for y in (2028, 2029)}}, fmt="0.000")
    row("eps", "EPS", "RMB", {c_(y): f"={c_(y)}{R['ni']}/{c_(y)}{R['sh_']}" for y in FYS})
    row("epsg", "EPS 年增", "%", {c_(y): f"={c_(y)}{R['eps']}/{c_(y - 1)}{R['eps']}-1" for y in FYS[1:]}, fmt="0.0%")
    R["end"] = r
    return R

# ---------------- PL ----------------
PL = wb.create_sheet("PL")
PL["A1"] = "PL — 中際旭創損益（RMB B）。FY2025A 實績、FY2026 錨點（1H26 實績＋2H26 假設），FY2027 起為模型。FY(t)＝CY(t)。三情境各一個完整推導區塊（本頁下方），頂端為摘要。FY2026 三情境相同；FY2027 起三情境讀不同的網通 CPO 情境（A 替代快、C 慢），顆數係數從 CY2028 開始"
PB = {}; r0 = 60
SCN_T = {"A": "情境 A：原始顆數（顆數係數 1.0；v0.12 起本庫基準＝情境 B）；網通 CPO 情境 A（替代快）", "B": '="情境 B：CY2028 顆數 ×"&TEXT(um28_B,"0.00")&"、CY2029 ×"&TEXT(um29_B,"0.00")&"；網通 CPO 情境 B"', "C": '="情境 C：CY2028 顆數 ×"&TEXT(um28_C,"0.00")&"、CY2029 ×"&TEXT(um29_C,"0.00")&"；網通 CPO 情境 C（替代慢）"&"；美國限制：可插拔份額再乘 "&TEXT(usC_27,"0.00")&"／"&TEXT(usC_28,"0.00")&"／"&TEXT(usC_29,"0.00")'}
for s in SC:
    PB[s] = engine(PL, r0, SCN_T[s], scn=s, **({"mf": WTA_ALT} if SIL.COORD_ALT and s != "A" else {}))
    r0 = PB[s]["end"] + 2
hdr(PL, 3, ["情境／項目", "單位", "FY2025A", "FY2026（錨點）", "FY2027", "FY2028", "FY2029", "說明"])
sr = 4; SUMR = {}
for s in SC:
    PL.cell(sr, 1, f"情境 {s}").font = BOLD; sr += 1
    for key, lab, unit, fmt in (("rev", "營收", "RMB B", "#,##0.0"), ("g", "  營收年增", "%", "0.0%"), ("ai", "  AI 營收", "RMB B", "#,##0.0"), ("oth", "  其他營收", "RMB B", "#,##0.0"),
                                ("aish", "  AI ÷ 營收", "%", "0.0%"), ("gm", "毛利率", "%", "0.0%"), ("nim", "淨利率", "%", "0.0%"), ("ni", "歸母淨利", "RMB B", "#,##0.0"),
                                ("eps", "EPS", "RMB", "0.00"), ("epsg", "  EPS 年增", "%", "0.0%")):
        PL.cell(sr, 1, lab); PL.cell(sr, 2, unit)
        for y in FYS:
            if key in ("g", "epsg") and y == 2025: continue
            PL[f"{FC[y]}{sr}"] = f"={FC[y]}{PB[s][key]}"; PL[f"{FC[y]}{sr}"].number_format = fmt
        SUMR[(s, key)] = sr; sr += 1
    sr += 1
PL.cell(sr, 1, "核對（應為 0）：FY2026 模型營收、AI 營收、歸母淨利 − 錨點（校準恆等式）").font = BOLD; sr += 1
PL.cell(sr, 1, "  情境 A：營收差（RMB B）"); PL[f"D{sr}"] = f"=D{PB['A']['rev']}-a26_rev"; PL[f"D{sr}"].number_format = "0.0000"; CHK_ROW = sr; sr += 1
PL.cell(sr, 1, "  情境 A：AI 營收差（RMB B）"); PL[f"D{sr}"] = f"=D{PB['A']['ai']}-a26_ai"; PL[f"D{sr}"].number_format = "0.0000"; sr += 1
PL.cell(sr, 1, "  情境 A：稅前利益 ×（1 − 稅率）× 歸母比例 − 歸母淨利錨點"); PL[f"D{sr}"] = f"=D{PB['A']['pre']}*(1-tx)*attr-a26_ni"; PL[f"D{sr}"].number_format = "0.0000"
assert sr < 60, sr
PL.column_dimensions["A"].width = 62; PL.column_dimensions["B"].width = 12; PL.column_dimensions["H"].width = 70
for c in "CDEFG": PL.column_dimensions[c].width = 14

# ---------------- Units：市場與份額（權威） ----------------
UN = wb.create_sheet("Units")
UN["A1"] = "Units — 中際旭創在 AI 光模組的份額（本專案權威，規則第 13 條）。市場取自 markets/network（加速器顆數 × 每顆光學內容；美元）"
A_ = PB["A"]
cyc = lambda y: chr(ord("C") + y - 2026)
hdr(UN, 3, ["項目", "單位", "CY2026", "CY2027", "CY2028", "CY2029", "說明"])
ur = 4; UR = {}
for key, lab, unit, f, fmt, note in (
        ("mpl", "AI 可插拔光模組市場（情境 A）", "US$B", lambda y: f"=PL!{FC[y]}{A_['mpl']}", "#,##0.0", "markets/network Mkt 頁"),
        ("mcp", "AI CPO 光學市場（情境 A）", "US$B", lambda y: f"=PL!{FC[y]}{A_['mcp']}", "#,##0.0", "同上"),
        ("cpos", "CPO ÷（可插拔＋CPO）", "%", lambda y: f"=PL!{FC[y]}{A_['mcp']}/(PL!{FC[y]}{A_['mpl']}+PL!{FC[y]}{A_['mcp']})", "0.0%", "網通模型的 CPO 滲透率"),
        ("sh", "中際旭創可插拔有效份額", "%", lambda y: f"=PL!{FC[y]}{A_['sh']}", "0.0%", "FY2026 以 1H26 實績＋2H26 假設校準"),
        ("aiu", "中際旭創 AI 營收（情境 A；美元）", "US$B", lambda y: f"=PL!{FC[y]}{A_['aiu']}", "#,##0.00", ""),
        ("oth", "其他廠商（新易盛、Coherent 等）＝ 可插拔＋CPO − 中際旭創", "US$B", lambda y: f"=PL!{FC[y]}{A_['mpl']}+PL!{FC[y]}{A_['mcp']}-PL!{FC[y]}{A_['aiu']}", "#,##0.0", ""),
        ("itr", "中際旭創 AI 營收 ÷ AI IT 資本支出", "%", lambda y: f"=PL!{FC[y]}{A_['aiu']}/itc_{y % 100}", "0.00%", "markets/network 的 AI IT 資本支出（加速器 × 每顆 IT capex）")):
    UN.cell(ur, 1, lab); UN.cell(ur, 2, unit)
    for y in BU:
        UN[f"{cyc(y)}{ur}"] = f(y); UN[f"{cyc(y)}{ur}"].number_format = fmt
    UN.cell(ur, 7, note); UR[key] = ur; ur += 1
ur += 1
UN.cell(ur, 1, "讀法：FY2026 有效份額落在次級來源 800G 約 35–40%、1.6T 約 50–70% 之間；份額相對值與 CPO 份額是 Assumed，是最需要每季檢查的輸入。").font = BOLD
UN.column_dimensions["A"].width = 64; UN.column_dimensions["B"].width = 10
for c in "CDEF": UN.column_dimensions[c].width = 14
UN.column_dimensions["G"].width = 60

# ---------------- Val ----------------
V = wb.create_sheet("Val")
V["A1"] = "Val — P/E 估值（人民幣；A 股）。目標價＝DCF 與 Comparable 加權（第 0 節）；結論另列「現價 ÷ FY2027、FY2028 EPS（模型）」、市場隱含 EPS 與十年 P/E 規則值（參考）。十年 P/E 只用 2018–2025（2017 年併購旭創完成前為中際裝備，不可比）"
V["A2"] = "循環位置：中際旭創不是設備股，不套設備市場見頂年；以本模型營收最高的會計年度為見頂年（比照 Arista；FY(t)＝CY(t)，不平移）。營收到 FY2029 仍在增加時，見頂年未知，判為中段"
V.cell(4, 1, "1. 價格與市場隱含倍數").font = BOLD
hdr(V, 5, ["項目", "A", "B", "C", "說明"])
V.cell(6, 1, "現價（2026-11-20 收盤）"); V["B6"] = "=px"; V["B6"].number_format = "0.00"
V.cell(7, 1, "現價 ÷ FY2026 EPS（錨點）"); V.cell(8, 1, "現價 ÷ FY2027 EPS（模型）"); V.cell(9, 1, "現價 ÷ FY2028 EPS（模型）"); V.cell(10, 1, "現價 ÷ FY2029 EPS（模型）")
for j, s in enumerate(SC):
    c = "BCD"[j]
    for rr, y in ((7, 2026), (8, 2027), (9, 2028), (10, 2029)):
        V[f"{c}{rr}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{rr}"].number_format = "0.0"
V.cell(11, 1, "現價 ÷ 共識未來 12 月 EPS（8/365 × FY2026＋357/365 × FY2027）"); V["B11"] = "=px/(cons_eps26*8/365+cons_eps27*357/365)"; V["B11"].number_format = "0.0"
V.cell(12, 1, "現價 ÷ 52 週高點 − 1"); V["B12"] = "=px/px_hi-1"; V["B12"].number_format = "0%"
V.cell(13, 1, "現價 ÷ 近 12 月 EPS（2H25＋1H26；推導）"); V["B13"] = "=px/((a25_ni-h1_ni/3.417+h1_ni)/sh_post)"; V["B13"].number_format = "0.0"
V["E8"] = "FY2027 三情境只差在網通 CPO 情境（顆數係數從 CY2028 開始）"; V["E13"] = "1H25 歸母淨利＝1H26 ÷（1＋241.7%）"
V.cell(15, 1, "2. 循環位置（本模型營收最高年；FY(t)＝CY(t)）").font = BOLD
hdr(V, 16, ["情境", "營收最高年（FY2026–FY2029）", "FY2027 判定", "規則倍數（P/E）", "見頂年是否未知", "說明"])
for i, s in enumerate(SC, 17):
    rr = f"PL!D{PB[s]['rev']}:G{PB[s]['rev']}"
    V.cell(i, 1, s)
    V.cell(i, 2, f"=INDEX({{2026,2027,2028,2029}},MATCH(MAX({rr}),{rr},0))")
    V.cell(i, 3, '=IF(B{0}=2029,"中段",'.format(i) + CP.excel_rule("2027", f"B{i}") + ")")
    V.cell(i, 4, f'=IF(C{i}="見頂",pe_peak,IF(C{i}="谷底",pe_trough,pe_mid))').number_format = "0.0"
    V.cell(i, 5, f'=IF(B{i}=2029,"是：營收到觀測期末仍在增加","否")')
    V.cell(i, 6, "tools/cycle_position.py excel_rule；營收最高年取代設備市場見頂年" if s == "A" else "同上")
V.cell(21, 1, "3. 規則值隱含股價（人民幣；約 FY2027 年底，未折現）＝ FY2027 EPS × 規則倍數").font = BOLD
hdr(V, 22, ["情境", "FY2027 EPS", "規則倍數", "隱含股價", "相對現價", "現價 ÷ FY2027 EPS"])
VAL = {}
for j, s in enumerate(SC):
    i = 23 + j
    V.cell(i, 1, s)
    V.cell(i, 2, f"=PL!E{SUMR[(s, 'eps')]}").number_format = "0.00"
    V.cell(i, 3, f"=D{17 + j}").number_format = "0.0"
    V.cell(i, 4, f"=B{i}*C{i}").number_format = "#,##0"
    V.cell(i, 5, f"=D{i}/px-1").number_format = "0%"
    V.cell(i, 6, f"=px/B{i}").number_format = "0.0"
    for c in range(1, 7): V.cell(i, c).fill = KEY
    VAL[s] = i
V.cell(26, 1, "4. 核心問題：市場隱含的 FY2028 EPS（＝現價 ÷ 假設倍數；約 2027 年底的價格看下一年 EPS）與模型的距離").font = BOLD
hdr(V, 27, ["假設倍數（÷ FY2028 EPS）", "市場隱含 FY2028 EPS", "模型 FY2028 EPS（A）", "隱含 ÷ 模型 A − 1", "模型 FY2028 EPS（C）", "隱含 ÷ 模型 C − 1"])
vr = 28; IMPL = {}
for m in (10, 15, 20, "=pe_peak", "=pe_fair_andy"):
    V.cell(vr, 1, m).number_format = "0.0"
    if not isinstance(m, str): V.cell(vr, 1).font = BLUE
    V.cell(vr, 2, f"=px/A{vr}").number_format = "0.00"
    V.cell(vr, 3, f"=PL!F{SUMR[('A', 'eps')]}").number_format = "0.00"
    V.cell(vr, 4, f"=B{vr}/C{vr}-1").number_format = "0%"
    V.cell(vr, 5, f"=PL!F{SUMR[('C', 'eps')]}").number_format = "0.00"
    V.cell(vr, 6, f"=B{vr}/E{vr}-1").number_format = "0%"
    IMPL[m] = vr; vr += 1
V.cell(vr, 1, "讀法：第四列＝十年 P/E 25 分位（見頂倍數）、第五列＝Andy 合理 P/E。若市場對 FY2028 用見頂倍數，現價隱含的 FY2028 EPS 遠低於模型——要成立，需要份額、單價或 CPO 替代其中至少一項大幅不利（見 Sens）。")
vr += 2
V.cell(vr, 1, "5. 對照：以 Andy 合理 P/E 30x 計算的隱含價（只作對照，非規則值）").font = BOLD; vr += 1
hdr(V, vr, ["情境", "FY2027 EPS", "× 30x", "相對現價", "FY2028 EPS", "× 30x", "相對現價"]); vr += 1
IMP = {}
for s in SC:
    V.cell(vr, 1, s)
    V.cell(vr, 2, f"=PL!E{SUMR[(s, 'eps')]}").number_format = "0.00"; V.cell(vr, 3, f"=B{vr}*pe_fair_andy").number_format = "#,##0"; V.cell(vr, 4, f"=C{vr}/px-1").number_format = "0%"
    V.cell(vr, 5, f"=PL!F{SUMR[(s, 'eps')]}").number_format = "0.00"; V.cell(vr, 6, f"=E{vr}*pe_fair_andy").number_format = "#,##0"; V.cell(vr, 7, f"=F{vr}/px-1").number_format = "0%"
    IMP[s] = vr; vr += 1
assert vr < 50, vr
PE_CMC = [None, None, 29.0, 98.4, 56.4, 49.5, 24.4, 56.0, 27.7, 64.5]   # companiesmarketcap 年底 P/E；2016–2017 為中際裝備（併購前），不用
block_end = VR.add_rule_block(V, 50, [{"id": "P/E", "name": "P/E", "sources": [
    {"label": "companiesmarketcap（年底 P/E）", "vals": PE_CMC, "tag": "Interested-party（資料商；2018–2025 共 8 年；2016–2017 為併購前的中際裝備，不用）"}],
    "cases": [
        {"case": "見頂", "pos": "25 分位", "q": 25, "basis_label": "FY2027 EPS（A）", "basis": f"=B{VAL['A']}"},
        {"case": "中段", "pos": "中位數", "q": 50, "basis_label": "FY2027 EPS（A）", "basis": f"=B{VAL['A']}"},
        {"case": "谷底", "pos": "75 分位", "q": 75, "basis_label": "FY2027 EPS（A）", "basis": f"=B{VAL['A']}"}]}],
    "#,##0.00", "規則（Andy 2026-10-13）：合理倍數＝年底 P/E 依循環位置取分位。只有一個來源、8 年（第二來源：未找到）。歷史倍數為落後 P/E，且 2019、2025 年為高成長期（98x、65x），規則值可能高估成長放緩後的倍數；前瞻 P/E 歷史待 Bloomberg（取數單已含 300308）。")
rule_rows = [rw for rw in range(50, block_end) if str(V.cell(rw, 1).value or "").startswith("規則值：")]
assert len(rule_rows) == 3, rule_rows
for nm, rw in zip(("pe_peak", "pe_mid", "pe_trough"), rule_rows):
    defname(nm, f"Val!$C${rw}")
V.column_dimensions["A"].width = 58
for c in "BCDEFGH": V.column_dimensions[c].width = 18

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = "Sens — 一次動一個輸入（情境 A；有效份額在每個案例內依 FY2026 錨點重算，FY2026 恆等於錨點）：對 FY2027、FY2028 的營收、AI 營收、毛利率與 EPS 的影響。每個案例是一個完整推導區塊（本頁下方）"
hdr(SE, 3, ["案例", "設定", "FY2027 營收", "FY2027 AI 營收", "FY2027 毛利率", "FY2027 EPS", "FY2027 EPS 相對基準", "FY2028 營收", "FY2028 AI 營收", "FY2028 毛利率", "FY2028 EPS", "FY2028 EPS 相對基準"])
cases = [("份額流失（低）", "份額相對值 2027 0.85、2028 0.70、2029 0.60（新易盛、Coherent 搶 1.6T）", dict(rel="RLO")),
         ("份額持平（高）", "份額相對值 1.05", dict(rel="RHI")),
         ("美國限制", "可插拔份額再乘 0.95／0.61／0.59（2027／28／29；限制套到情境 A）", dict(us="C")),
         ("降價快於模型", "單價係數 2027 0.90、2028 0.80、2029 0.72", dict(pxr="PXLO")),
         ("毛利率 低（價格戰）", "毛利率 2027 43%、2028 40%、2029 36%", dict(gm="GMLO")), ("毛利率 高", "毛利率 2027 49%、2028 48%、2029 47%", dict(gm="GMHI")),
         ("CPO 份額 0", "中際旭創不參與 CPO 光學", dict(cpo="CPLO")), ("CPO 份額 高", "2027 30%、2028 35%、2029 40%", dict(cpo="CPHI")),
         ("AI 市場 ×0.8", "FY2027 起可插拔光模組市場 ×0.8", dict(mf="mf_lo")), ("AI 市場 ×1.2", "×1.2", dict(mf="mf_hi")),
         ("人民幣升值（6.5）", "FY2027 起 RMB／USD 6.5", dict(fx="fx_lo")), ("人民幣貶值（7.0）", "FY2027 起 7.0", dict(fx="fx_hi")),
         ("營業費用率 +2pt", "營業費用額外 +2% × 營收", dict(opxa="opx_adj_hi"))]
for nm, base, suf in (("RLO", "rel", "_lo"), ("RHI", "rel", "_hi"), ("PXLO", "pxr", "_lo"), ("GMLO", "gm", "_lo"), ("GMHI", "gm", "_hi"), ("CPLO", "cpo", "_lo"), ("CPHI", "cpo", "_hi")):
    for y in (27, 28, 29):
        wb.defined_names[f"{nm}_{y}"] = DefinedName(f"{nm}_{y}", attr_text=wb.defined_names[f"{base}_{y}{suf}"].attr_text)
def put_case(i, name, setting, R, pre):
    SE.cell(i, 1, name); SE.cell(i, 2, setting)
    for c, key, y, fmt in (("C", "rev", 2027, "#,##0.0"), ("D", "ai", 2027, "#,##0.0"), ("E", "gm", 2027, "0.0%"), ("F", "eps", 2027, "0.00"),
                           ("H", "rev", 2028, "#,##0.0"), ("I", "ai", 2028, "#,##0.0"), ("J", "gm", 2028, "0.0%"), ("K", "eps", 2028, "0.00")):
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
put_case(nn, "顆數情境 B", '="CY2028 ×"&TEXT(um28_B,"0.00")&"、CY2029 ×"&TEXT(um29_B,"0.00")&"；CPO 情境 B"', PB["B"], "PL!")
put_case(nn + 1, "顆數情境 C", f"CY2028 ×{TS['um28_C'][0]:.2f}、CY2029 ×{TS['um29_C'][0]:.2f}；CPO 情境 C", PB["C"], "PL!")
assert nn + 3 < 40
SENS_N = len(cases)
SE.cell(nn + 3, 1, "讀法：FY2027 三情境只差在網通 CPO 情境（A 替代快、C 慢）；顆數差異從 FY2028 起。「美國限制」「份額流失」「降價」「毛利率」四案例對應市場隱含衰退的三條路徑（份額、單價、CPO 替代）；CPO 份額案例顯示 CPO 金額在 2029 年前仍小。")
SE.column_dimensions["A"].width = 30; SE.column_dimensions["B"].width = 56
for c in "CDEFGHIJKL": SE.column_dimensions[c].width = 14

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 本模型 vs 共識、券商、研調份額。只作事後對照，不為對上數字而調參數。共識區間很寬（FY2027 EPS 35.4–75.7），差距需併看區間"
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
RC.cell(rr_, 1, "A. 共識與券商（校準未使用）").font = BOLD; rr_ += 1
rec("FY2026 營收 vs 共識", "=cons_rev26", pl("rev", 2026), "同花順（15 家）", "錨點＝1H26 實績＋2H26 季增假設")
rec("FY2026 歸母淨利 vs 共識", "=cons_ni26", pl("ni", 2026), "同花順（26 家）", "")
rec("FY2027 營收 vs 共識", "=cons_rev27", pl("rev", 2027), "同花順（15 家；156.8–266.4）", "")
rec("FY2027 歸母淨利 vs 共識", "=cons_ni27", pl("ni", 2027), "同花順（26 家；58.5–81.8）", "")
rec("FY2027 歸母淨利 vs 高盛", "=gs_ni27", pl("ni", 2027), "21 經濟網轉引高盛（9 月）", "高盛為 H 股聯席保薦人")
rec("FY2027 EPS vs 共識", "=cons_eps27", pl("eps", 2027), "同花順（26 家；49.63–69.44）", "")
rec("FY2028 營收 vs 共識", "=cons_rev28", pl("rev", 2028), "同花順", "")
rec("FY2028 EPS vs 共識", "=cons_eps28", pl("eps", 2028), "同花順（25 家；66.11–121.79）", "")
RC.cell(rr_, 1, "B. 份額與市場（先驗比對的機制檢查）").font = BOLD; rr_ += 1
rec("FY2026 可插拔有效份額 vs 800G 份額（次級來源中點）", "=sh800", lambda s: f"=PL!D{PB[s]['sh0']}", "Hello China Tech", "有效份額含 1.6T（份額較高）與國內以外的全部 AI 光學", fmt="0.0%", pt=True)
rec("FY2026 可插拔有效份額 vs 1.6T 份額（次級來源中點）", "=sh16", lambda s: f"=PL!D{PB[s]['sh0']}", "Hello China Tech", "", fmt="0.0%", pt=True)
rec("FY2026 AI 營收（美元）vs LightCounting 2026 數通光模組市場", "=lc_dc26", pl("aiu", 2026), "LightCounting（愛建證券轉引）", "比值＝隱含份額；LightCounting 預測可能偏保守", fmt="#,##0.0")
rec("FY2027 中際旭創 AI 營收 ÷ AI IT 資本支出", None, lambda s: f"=PL!E{PB[s]['aiu']}/itc_27", "markets/network", "每 1 美元 AI IT 資本支出分到的光模組營收", fmt="0.00%")
rec("FY2028 可插拔有效份額", None, pl("sh", 2028), "—", "", fmt="0.0%")
RC.cell(rr_, 1, "C. 校準").font = BOLD; rr_ += 1
rec("1H26 EPS（模型）vs 公司揭露 12.31", "=h1_eps", lambda s: "=Q!C13", "公司", "股數以淨利 ÷ EPS 推導，恆等", fmt="0.00")
rec("FY2026 營業費用率（Derived）", None, lambda s: "=Q!G9", "Q 頁殘差", "", fmt="0.0%")
RC.cell(rr_, 1, "D. 預留").font = BOLD; rr_ += 1
RC.cell(rr_, 1, "R4 產業部署路徑（markets/deploy_path/，尚未建立）：上線後以中際旭創 AI 營收 ÷ 部署 GW 計算每 GW 營收"); RC.cell(rr_, 10, "預留列：本版無數值"); rr_ += 1
RC.cell(rr_, 1, "3Q26 季報（2026-10-29 公布）：v0.3 已以實績取代 Q 頁 3Q（Q 頁 D 欄）"); RC.cell(rr_, 10, "見 In 頁最後 q3_*"); rr_ += 1
RC.column_dimensions["A"].width = 70
for c in "BCDEFGH": RC.column_dimensions[c].width = 12
RC.column_dimensions["I"].width = 36; RC.column_dimensions["J"].width = 60

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司原文＝深交所定期報告與公告，經財經媒體轉載；原文 PDF 待人工複核）"; SO["A1"].font = BOLD
srcs = [("公司（轉載）：1H26 實績（新浪財經）", H1),
        ("公司（轉載）：1H26 光模組毛利率 46.59%、海外營收（同花順）", H1M),
        ("公司（轉載）：FY2025 光模組毛利率 42.61%、研發與財務費用、匯率敏感度（東方財富）", FY25),
        ("二手：FY2025 實績、客戶集中度（前五大 76%、最大 24%）、1.6T 占比、H 股發行（36氪／鳳凰週刊）", K36),
        ("二手：客戶名稱、800G／1.6T 份額、1Q26 營收與毛利率、1260H（Hello China Tech；付費牆，只讀到預覽）", HCT),
        ("公司（轉載）：10-23 經營公告（訂單到 2027、NPO／XPO 送樣）", "https://news.china.com/socialgd/10000169/20261023/49813907.html"),
        ("共識：同花順 F10 盈利預測（2026-12-24）", CONS),
        ("研調：LightCounting 2025 廠商排名", LC),
        ("券商：愛建證券 10-12 通信行業報告（成本結構、LightCounting 市場規模）", AJ),
        ("券商：花旗對 FCC 26-50 的解讀（鉅亨）", "https://hao.cnyes.com/post/262773"),
        ("價格：etnet（10-23 收盤）、21 經濟網（10-22 收盤、高盛預測）、Google 財經（52 週區間）", "https://www.etnet.com.hk/www/sc/ashares/quote.php?code=300308"),
        ("資料商：companiesmarketcap 年底 P/E", "https://companiesmarketcap.com/zhongji-innolight/pe-ratio/"),
        ("市場層：markets/network、tsmc 成品（本 repo，唯讀）", ""),
        ("待補（人工）：全公司毛利率；客戶名稱原始出處；800G／1.6T 份額第一手來源；1H26 少數股權；前瞻 P/E 歷史（Bloomberg）；P/E 第二來源", "未找到"),
        ("SemiAnalysis", "未使用")]
for i, (a, b) in enumerate(srcs, 2): SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 90; SO.column_dimensions["B"].width = 140

# ---------------- README ----------------
RD = wb.create_sheet("README", 0)
lines = [("中際旭創（300308.SZ／3308.HK）收支與估值模型 v0.2.2（AI 半導體 Project：網通次產業內複製——光模組）　2026-10-26", True),
 ("版本：v0.2.1（2026-10-25：補上檔空間級距、投資建議、重點觀察，數值不變）；v0.2（2026-10-25：三情境延伸到 FY2032、目標價＝DCF 與 Comparable 加權；v0.1 初版、v0.1.1 加規則值情境加權）。中際旭創在 AI 光模組的份額在本模型 Units 頁建立，為本專案權威資料（規則第 13 條）。", False),
 ("模型命題：中際旭創的 AI 營收＝AI 可插拔光模組市場（本專案網通模型）× 中際旭創份額 × 單價係數＋CPO 光學 × 中際旭創 CPO 份額；其他營收（國內、電信）另依成長率推。股價約是未來 12 個月共識 EPS 的 6–7 倍，市場定價像是 2027 年就是獲利高點；本模型的基準情境也算出 2027 年見頂，所以現金流價值只在現價附近，上檔要靠本益比回升（Assumed）。", False),
 ("核心問題：以 15 倍看 FY2028，現價隱含的 EPS 低於模型的樂觀與基準情境、高於保守情境——要成立，份額（新易盛、美國限制）、單價（每 Gb 降價）、CPO 替代三條路徑各要不利到什麼程度？", False), ("", False),
 ("會計年度＝日曆年，FY(t)＝CY(t)，不平移。預測期 FY2027–FY2029 由驅動因子推導；FY2030–FY2032 為收斂法。口徑：中國會計準則；淨利＝歸母淨利；EPS 以 H 股發行後股數。", False), ("", False),
 ("驅動因子 → 推導量（全部唯讀上游，不修改）", True),
 ("AI 營收：markets/network 的 AI 可插拔光模組市場 × 情境顆數係數 × 中際旭創有效份額（FY2026 以 1H26 實績＋2H26 假設校準）× 份額相對值（Assumed）× 單價係數（基準 1）＋ CPO 光學市場 × CPO 份額（Assumed）；乘匯率換成人民幣。", False),
 ("其他營收：FY2026 營收 × 8%（Assumed）× 成長率。毛利率：FY2027 起為輸入路徑（Assumed）。營業費用、減值與其他：彈性 phi（Derived）。稅率 15%、歸母比例 0.932（Derived）。", False),
 ("校準：FY2026 ＝ 1H26 實績（營收 41.78、毛利率 46.25%、歸母淨利 13.65）＋ 3Q26 實績 ＋ 4Q26（季增 q_g＝最近兩季平均季增、毛利率 gm_h2，Assumed；數值見 In 頁）。公司不給指引；不用共識（只在 Recon 對帳）。", False),
 ("估值：目標價（Val 第 0 節）＝0.5 × DCF（v0.4 起標準版：無槓桿自由現金流 FCFF 以 WACC 折現到 2026 年底，FY2027–32 明確期＋永續，情境權重 0.3／0.5／0.2；WACC、永續成長率與明細見 Val 第 0.1 節與 DCF 頁）＋0.5 × Comparable（A 股光通訊同業前瞻 P/E 中位數 × 12 個月後前瞻 EPS）。另列：現價 ÷ FY2027、FY2028 EPS；市場隱含 FY2028 EPS（Val 第 4 節）；十年 P/E 規則值（2018–2025，一個資料商來源）× FY2027 EPS；循環位置以本模型營收最高年判定。", False),
 ("標記：Verified、Interested-party、Analogy、Assumed、Derived。SemiAnalysis 未使用。公司原文經財經媒體轉載；客戶名稱與 800G／1.6T 份額只有次級來源。", False),
 ("", False),
 ("已知限制：(1) 份額相對值、CPO 份額、毛利率路徑皆為 Assumed，是 FY2028 EPS 最敏感的輸入（Sens）；(2) FY2026 錨點的 4Q26 為假設（3Q26 季報 2026-10-29 公布，v0.3 起以實績納入）；(3) 網通模型 2027 年可插拔光模組 +84%，未設雷射、DSP 供給上限（Sens 用市場 ×0.8）；(4) 十年 P/E 只有一個來源、8 年，含高成長期溢價；(5) 毛利率以光模組代用（占營收 99%）；(6) R4 產業部署路徑未建（Recon 預留列）。", False)]
lines.append(("v0.2（2026-10-25）：Val 頁最前面新增「0. 目標價」（0.1 DCF、0.2 Comparable、0.3 結論），既有內容整體下移；原「0. 目標價與上檔空間」改名「舊法：規則值情境加權（參考）」保留。PL 三情境延伸到 FY2032（FY2030 起為收斂法，非驅動因子推導；灰底），說明欄移到 K 欄。In 頁新增 K 節（tp_r、tp_g、tp_roe、tp_w_dcf、收斂法參數、共識目標價）。Sens 加目標價參數列。FY2026–FY2029 既有數字不變。", False))
lines.append(("v0.1.1（2026-10-25）：Val 頁新增「0. 目標價與上檔空間」（放在 Val 既有內容之後，不位移既有儲存格）與 In 頁目標價情境權重 tp_wA／tp_wB／tp_wC（0.3／0.5／0.2，Assumed）。各情境隱含價＝第 3 節規則值；其餘儲存格不變。", False))
for i, (t, b) in enumerate(lines, 1): RD.cell(i, 1, t).font = Font(bold=b)
RD.column_dimensions["A"].width = 170

# ---------------- 舊法：規則值情境加權（v0.1.1 新增時稱「0. 目標價與上檔空間」；v0.2 改名保留，只作參考） ----------------
# 為不位移既有儲存格（與舊版 dist 逐格相同），本節放在 Val 既有內容之後；HTML 估值章第一個區塊即為本節
def add_target_price(V, imp, note, fmt, method, px_note):
    t0 = V.max_row + 2
    V.cell(t0, 1, "舊法：規則值情境加權（參考）").font = BOLD
    hdr(V, t0 + 1, ["項目", "數值", "", "", "說明"])
    V.cell(t0 + 2, 1, "規則值情境加權價（參考，非目標價）"); V[f"B{t0 + 2}"] = f"=tp_wA*B{t0 + 4}+tp_wB*B{t0 + 5}+tp_wC*B{t0 + 6}"; V[f"B{t0 + 2}"].number_format = fmt
    V[f"E{t0 + 2}"] = "權重 × 各情境隱含價"
    V.cell(t0 + 3, 1, "規則值情境加權價 ÷ 現價 − 1（參考）"); V[f"B{t0 + 3}"] = f"=B{t0 + 2}/px-1"; V[f"B{t0 + 3}"].number_format = "0.0%"; V[f"E{t0 + 3}"] = px_note
    for i, (s, lab) in enumerate((("A", "情境 A 隱含價（樂觀）"), ("B", "情境 B 隱含價（基準）"), ("C", "情境 C 隱含價（下檔）"))):
        rr = t0 + 4 + i
        V.cell(rr, 1, lab); V[f"B{rr}"] = imp[s]; V[f"B{rr}"].number_format = fmt; V[f"E{rr}"] = note[s]
    rr = t0 + 7
    V.cell(rr, 1, "情境權重 A／B／C"); V[f"B{rr}"] = "=tp_wA"; V[f"C{rr}"] = "=tp_wB"; V[f"D{rr}"] = "=tp_wC"
    for c in "BCD": V[f"{c}{rr}"].number_format = "0%"
    V[f"E{rr}"] = f'="合計 "&TEXT(B{rr}+C{rr}+D{rr},"0%")&"；In 頁 tp_wA／tp_wB／tp_wC（Assumed，Andy 可改）"'
    V.cell(t0 + 8, 1, "舊法說明"); V[f"B{t0 + 8}"] = method
    return t0
TP0 = add_target_price(V, {s: f"=D{VAL[s]}" for s in SC},
    {s: f'="第 3 節規則值：FY2027 EPS × "&TEXT(C{VAL[s]},"0.0")&"x（"&C{17 + SC.index(s)}&"）"' for s in SC}, "#,##0",
    "P/E：各情境 FY2027 EPS × 十年（2016–2025 年底）P/E 依循環位置取分位（以本模型營收最高年判定：A、B 中段＝中位數，C 見頂＝25 分位）；倍數只有 companiesmarketcap 一個來源、8 年（2018–2025）。"
    "十年倍數多為 AI 前、公司規模較小時期的高倍數（2019 年約 98x），偏誤方向為高估；FY2027 三情境 EPS 只差在網通 CPO 情境，A、B 隱含價相近、C 另差在倍數；隱含價約為 FY2027 年底的價格、未折現，當作 12 個月目標價時偏高。",
    "現價＝In 頁 px（2026-11-20 收盤，A 股）")


# ================= v0.2（2026-10-25）：FY2030–FY2032 收斂法；目標價＝DCF 與 Comparable 加權 =================
# 工作單：Andy 2026-10-25 11:18／11:20（三情境延伸到 FY2032、收斂法）、11:28（目標價＝DCF＋Comparable）、11:53（tp_w_dcf 0.5；A 股與其他市場同業分開）
# 本節在其他工作表都建好之後執行：(1) PL 說明欄由 H 移到 K，H–J 放 FY2030–32 收斂年度；(2) Val 既有內容整體下移，最前面放「0. 目標價」；(3) Sens 加目標價參數列
import re as _re
from copy import copy as _copy
FADE = (2030, 2031, 2032); FADEFILL = PatternFill("solid", fgColor="E7E6E6")
FCX = dict(FC); FCX.update({2030: "H", 2031: "I", 2032: "J"})
YRS6 = (2027, 2028, 2029, 2030, 2031, 2032)
INR = {IN.cell(i, 1).value: i for i in range(4, IN.max_row + 1) if IN.cell(i, 1).value}
for _k, _i in INR.items():
    if str(_k).startswith(("tp_", "fade_")) or _k in ("cons_tp", "cons_feps"):
        for _j in range(1, 10): IN.cell(_i, _j).fill = KEY

def _move_notes(ws):
    """說明欄（第 8 欄，H）移到第 11 欄（K），讓出 H–J；表頭列補上收斂年度。"""
    for r in range(1, ws.max_row + 1):
        c = ws.cell(r, 8)
        if c.value is None: continue
        assert not (isinstance(c.value, str) and c.value.startswith("=")), (ws.title, r, c.value)
        k = ws.cell(r, 11); k.value = c.value; k.font = _copy(c.font); k.fill = _copy(c.fill)
        c.value = None; c.font = Font(); c.fill = PatternFill()
        if str(ws.cell(r, 1).value or "") in ("項目", "情境／項目"):
            for j, y in zip((8, 9, 10), FADE):
                h = ws.cell(r, j, f"FY{y}（收斂）"); h.font = BOLD; h.fill = HDR
    ws.column_dimensions["K"].width = ws.column_dimensions["H"].width or 70
    for col in "HIJ": ws.column_dimensions[col].width = 14

def _fade(ws, R, s, eps_f):
    """FY2030–32：營收年增由 FY2029 線性收斂到 fade_g、淨利率收斂到 fade_m（FY2032 達到）；非驅動因子推導。"""
    for y in FADE:
        c, pc, k = FCX[y], FCX[y - 1], y - 2029
        fs = {"g": f"=$G{R['g']}+(fade_g{s}-$G{R['g']})*{k}/3", "rev": f"={pc}{R['rev']}*(1+{c}{R['g']})",
              "nim": f"=$G{R['nim']}+(fade_m{s}-$G{R['nim']})*{k}/3", "ni": f"={c}{R['rev']}*{c}{R['nim']}",
              "sh_": f"={pc}{R['sh_']}*(1+sh_g)", "eps": "=" + eps_f(c, R), "epsg": f"={c}{R['eps']}/{pc}{R['eps']}-1"}
        for key, f in fs.items():
            ws[f"{c}{R[key]}"] = f; ws[f"{c}{R[key]}"].number_format = ws[f"G{R[key]}"].number_format; ws[f"{c}{R[key]}"].fill = FADEFILL

def _shift_rows(wb, sheet, start, n):
    """把 sheet 第 start 列起的內容整體下移 n 列，並同步改寫所有公式與定義名稱中指向這些列的參照（等同插入列）。"""
    ws = wb[sheet]
    cell_ = r"\$?[A-Z]{1,3}\$?\d+"
    pat = _re.compile(r"(?<![A-Za-z0-9_.!$:])((?:'[^']+'|[A-Za-z_][A-Za-z0-9_]*)!)?(" + cell_ + r")(?::(" + cell_ + r"))?(?![A-Za-z0-9_(!])")
    one = _re.compile(r"(\$?[A-Z]{1,3}\$?)(\d+)")
    def fix(f, own):
        parts = f.split('"')
        for i in range(0, len(parts), 2):
            def rep(m):
                pre = m.group(1)
                tgt = (pre is None and own) or (pre is not None and pre.strip("'!") == sheet)
                def sh(x):
                    a, rr = one.fullmatch(x).groups()
                    rr = int(rr)
                    return f"{a}{rr + n if (tgt and rr >= start) else rr}"
                return (pre or "") + sh(m.group(2)) + (":" + sh(m.group(3)) if m.group(3) else "")
            parts[i] = pat.sub(rep, parts[i])
        return '"'.join(parts)
    for w in wb.worksheets:
        for row in w.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    c.value = fix(c.value, w.title == sheet)
    for nm in list(wb.defined_names.keys()):
        d = wb.defined_names[nm]
        if sheet + "!" in d.attr_text: d.attr_text = fix(d.attr_text, False)
    cells = [(c.row, c.column) for row in ws.iter_rows(min_row=start) for c in row if c.value is not None or c.has_style]
    for r, col in sorted(cells, reverse=True):
        src = ws.cell(r, col); dst = ws.cell(r + n, col)
        dst.value = src.value; dst._style = _copy(src._style); dst.number_format = src.number_format
        src.value = None; src._style = _copy(ws.cell(1, 30)._style)

def _tp_section(V, eps_ref, fwd, fwd_note, peers, peer_note, cons_note, method, pe_rng, fmt, cons_feps_note):
    """Val 第 0 節（第 4–48 列）：0.1 DCF、0.2 Comparable、0.3 結論。列標籤依工作單逐字；B／C／D＝情境 A 順利／B 平平／C 不如預期。"""
    T = {}
    def tset(r, key, label, fs, nf, note=""):
        V.cell(r, 1, label); T[key] = r
        for c, f in zip("BCD", fs):
            if f is None: continue
            V[f"{c}{r}"] = f; V[f"{c}{r}"].number_format = nf
        if note: V[f"E{r}"] = note
    V.cell(4, 1, "0. 目標價").font = BOLD
    V.cell(5, 1, "0.1 DCF（股東權益現金流，FY2027–FY2032 明確期＋FY2032 後永續）").font = BOLD
    hdr(V, 6, ["項目", "A（順利）", "B（平平）", "C（不如預期）", "說明"])
    V.cell(7, 1, "情境 EPS（FY2027–FY2032）"); V["E7"] = "PL 頁各情境；FY2030 起為收斂法（PL 頁灰底）"
    for i, y in enumerate(YRS6):
        tset(8 + i, f"eps{y}", f"  FY{y}", [f"={eps_ref(s, y)}" for s in SC], "0.00")
    V.cell(14, 1, "股東現金流＝EPS ×（1 − tp_g ÷ tp_roe）")
    tset(15, "reinv", "  再投資率（tp_g ÷ tp_roe，上限 0.8）", ["=IF(tp_roe<=tp_g,0.8,MIN(tp_g/tp_roe,0.8))", None, None], "0.0%", "ROE＝In 頁 tp_roe；tp_roe ≤ tp_g 時取上限 0.8")
    for i, y in enumerate(YRS6):
        tset(16 + i, f"cf{y}", f"  FY{y}", [f"={c}{8 + i}*(1-$B$15)" for c in "BCD"], "0.00")
    tset(22, "dcfv", "DCF 情境每股價值（折現率 tp_r）", [f"=SUMPRODUCT({c}16:{c}21,1/(1+tp_r)^{{1;2;3;4;5;6}})+{c}21*(1+tp_g)/(tp_r-tp_g)/(1+tp_r)^6" for c in "BCD"], fmt,
         "Σ 明確期現金流 ÷ (1＋r)^t ＋ 永續價值 ÷ (1＋r)^6；永續價值＝FY2032 現金流 ×(1＋g)÷(r−g)；基準日 2026 年底，t＝1 對 FY2027")
    tset(23, "dcf12", "  DCF 情境價值推到 12 個月後（×(1＋tp_r)）", [f"={c}22*(1+tp_r)" for c in "BCD"], fmt)
    tset(24, "dcftp", "DCF 目標價（情境加權）", ["=tp_wA*B23+tp_wB*C23+tp_wC*D23", None, None], fmt, "Σ 權重 × 情境價值 ×(1＋r)；權重見 In 頁")
    V.cell(26, 1, "0.2 Comparable（市場主流同業前瞻 P/E）").font = BOLD
    hdr(V, 27, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"])
    assert 3 <= len(peers) <= 5, peers
    for i, (nm, tk, pe, dt, src) in enumerate(peers, 28):
        V.cell(i, 1, nm); V.cell(i, 2, tk); c = V.cell(i, 3, pe); c.font = BLUE; c.number_format = "0.0"
        V.cell(i, 4, dt); V.cell(i, 5, src); V.cell(i, 6, "Interested-party")
    tset(33, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C28:C{27 + len(peers)})", None, None], "0.0", peer_note)
    tset(34, "feps", "12 個月後的前瞻 EPS（情境加權）",
         ["=" + "+".join(f"tp_w{s}*(" + "+".join(f"{w}*{c}{8 + YRS6.index(y)}" for y, w in fwd) + ")" for s, c in zip(SC, "BCD")), None, None], "0.00", fwd_note)
    tset(35, "comptp", "Comparable 目標價", ["=B33*B34", None, None], fmt, "同業中位數 × 前瞻 EPS")
    V.cell(37, 1, "0.3 結論").font = BOLD
    hdr(V, 38, ["項目", "數值", "", "", "說明"])
    tset(39, "tpw", "目標價（DCF 與 Comparable 加權）", ["=tp_w_dcf*B24+(1-tp_w_dcf)*B35", None, None], fmt, "tp_w_dcf × DCF＋（1 − tp_w_dcf）× Comparable；tp_w_dcf 見 In 頁")
    tset(40, "comp2", "Comparable 目標價（市場主流同業法）", ["=B35", None, None], fmt)
    tset(41, "cons", "市場共識目標價", ["=cons_tp", None, None], fmt, cons_note)
    tset(42, "upw", "上檔空間：加權目標價", ["=B39/px-1", None, None], "0.0%", "現價＝In 頁 px")
    tset(43, "upc", "上檔空間：Comparable 目標價", ["=B40/px-1", None, None], "0.0%")
    tset(44, "geps", "與市場共識目標價的差距：EPS 因素", ["=B34/cons_feps-1", None, None], "0.0%", cons_feps_note)
    tset(45, "gmul", "與市場共識目標價的差距：倍數因素", ["=(cons_tp/cons_feps)/B33-1", None, None], "0.0%")
    V["E45"] = '="共識目標價隱含 "&TEXT(cons_tp/cons_feps,"0.0")&"x，同業中位數 "&TEXT(B33,"0.0")&"x"'
    tset(46, "band", "價格帶（DCF 不如預期～順利）", [f'=TEXT(D23,"{fmt}")&"～"&TEXT(B23,"{fmt}")', None, None], "@", "C 情境價值～A 情境價值（推到 12 個月後）")
    tset(47, "pr", "歷史倍數檢查：現價隱含 P/E 的十年分位（A／B／C）",
         [f"=IF(px/{c}9>MAX({pe_rng}),1,IF(px/{c}9<MIN({pe_rng}),0,PERCENTRANK({pe_rng},px/{c}9)))" for c in "BCD"], "0%",
         "現價 ÷ 各情境 FY2028 EPS 在 2016–2025 年底 P/E（第 6 節採用來源）的分位；高於十年最大值＝100%；只作檢查，不進目標價")
    V.cell(48, 1, "目標價方法"); V["B48"] = method
    for r_ in (24, 35, 39):
        V[f"B{r_}"].fill = KEY
    return T

def _fade_all(eps_f, nim10):
    """PL：三情境推導區塊與頂端摘要延伸到 FY2032；In 頁 fade_m 連到 PL 頁 FY2029 淨利率。nim10＝十年平均淨利率的名稱；None＝未找到，依工作單用 FY2029 × 0.8。"""
    _move_notes(PL)
    for s in SC:
        _fade(PL, PB[s], s, eps_f)
        for key in ("rev", "g", "nim", "ni", "eps", "epsg"):
            if (s, key) not in SUMR: continue
            for y in FADE:
                cc = PL[f"{FCX[y]}{SUMR[(s, key)]}"]; cc.value = f"={FCX[y]}{PB[s][key]}"
                cc.number_format = PL[f"G{SUMR[(s, key)]}"].number_format; cc.fill = FADEFILL
    nimr = {s: f"PL!$G${PB[s]['nim']}" for s in SC}
    IN.cell(INR["fade_mA"], 5, f"={nimr['A']}")
    IN.cell(INR["fade_mB"], 5, f"=({nimr['B']}+{nim10})/2" if nim10 else f"=({nimr['B']}+{nimr['B']}*0.8)/2")
    IN.cell(INR["fade_mC"], 5, f"={nim10}" if nim10 else f"={nimr['C']}*0.8")
    PL["A2"] = ("灰底＝FY2030–FY2032 收斂法，非驅動因子推導（上游市場層只到 2029）：營收年增由 FY2029 線性收斂到 fade_g（A＝tp_g＋2pt、B＝tp_g、C＝tp_g−2pt），"
                "淨利率由 FY2029 線性收斂到 fade_m（In 頁 K 節），FY2032 達到；股數依 sh_g")

def _rule_pe_range(V):
    """第 6 節十年倍數表（2016–2025 列）中採用來源的欄位範圍（PERCENTRANK 用）。"""
    yr = [r for r in range(1, V.max_row + 1) if V.cell(r, 1).value in [str(y) for y in range(2016, 2026)]]
    yr = [r for r in yr if r > 50][:10]
    assert len(yr) == 10 and yr[-1] - yr[0] == 9, yr
    return f"$B${yr[0]}:$B${yr[-1]}"

_fade_all(lambda c, R: f"{c}{R['ni']}/{c}{R['sh_']}", None)
_shift_rows(wb, "Val", 4, 47)
TPT = _tp_section(V, lambda s_, y: f"PL!{FCX[y]}{SUMR[(s_, 'eps')]}", [(2027, "2/12"), (2028, "10/12")],
    "目標時點起算未來 12 個月的 EPS（幾乎就是 FY2028；起算日與權重見第 36 列；會計年度＝日曆年）",
    [("新易盛（Eoptolink）", "300502.SZ", "=165.0/((8*13.74+357*26.19)/365)", "2026-11-20", "前瞻 P/E＝收盤（日期見左欄）÷ 未來 12 個月共識 EPS（8 天 FY2026＋357 天 FY2027，自 2026-12-23 起算）；同花順 17 家均值 13.74／26.19（2026-12-24 頁面；FY2027 區間 16.29–30.88）；前版用頁面倍數 12.52 倍（2026-10-23）換價"),
     ("天孚通信（TFC）", "300394.SZ", "=102.18/((8*3.26+357*7.19)/365)", "2026-11-20", "前瞻 P/E＝收盤（日期見左欄）÷ 未來 12 個月共識 EPS（8 天 FY2026＋357 天 FY2027，自 2026-12-23 起算）；S&P Global 共識 8 家 3.26／7.19（stockanalysis 預測頁，2026-12-18 擷取，三季報後）；同花順 22 家均值 3.12／5.30（2026-12-24 頁面）會得到高約 35% 的倍數，但中位數不變；前版用 2026-09-30 頁面倍數 46.53 倍換價，是以 2026 年 EPS 為底"),
     ("光迅科技（Accelink）", "002281.SZ", "=79.92/((8*2.19+357*4.8)/365)", "2026-11-20", "前瞻 P/E＝收盤（日期見左欄）÷ 未來 12 個月共識 EPS（8 天 FY2026＋357 天 FY2027，自 2026-12-23 起算）；同花順 11 家均值 2.19／4.80（2026-12-24 頁面；FY2027 區間 3.50–8.11）；三季報後的研報東吳 2026-10-25 為 2.17／4.80；前版用 2026-08-18 頁面倍數 77.09 倍換價，是以 2026 年 EPS 為底"),
     ("華工科技（HGTECH；對照，不納入）", "000988.SZ", "=58.5/((8*2.23+357*3.03)/365)", "2026-11-20", "前瞻 P/E＝收盤（日期見左欄）÷ 未來 12 個月共識 EPS（8 天 FY2026＋357 天 FY2027，自 2026-12-23 起算）；同花順 9 家均值 2.23／3.03（2026-12-23 頁面；FY2027 區間 2.87–3.24，多數為三季報後）；前版用 2026-09-30 頁面倍數 41.46 倍換價，是以 2026 年 EPS 為底"),
     ("劍橋科技（CIG；對照，不納入）", "603083.SS", "=94.03/((8*4.76+357*13.67)/365)", "2026-11-20", "前瞻 P/E＝收盤（日期見左欄）÷ 未來 12 個月共識 EPS（8 天 FY2026＋357 天 FY2027，自 2026-12-23 起算）；同花順 4 家均值 4.76／13.67（2026-12-15 頁面；FY2027 區間 7.88–28.26，家數少、受單一高值拉高，看得到的研報都在三季報前）；用最低值 7.88 也仍低於同業中位數，不影響結果；前版用 2026-10-23 頁面倍數 31.74 倍換價")],
    "A 股光通訊同業（中際旭創是 A 股公司，同業只用 A 股；工作單 Andy 11:53）",
    "stockanalysis 預測頁：14 位平均 1,321、中位數 1,400（2026-10-25 擷取）；多數訂於 10 月股價下跌前",
    ("DCF（v0.4 標準版）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（EBIT＝稅前利益，中國會計準則，股份支付已列費用），以 WACC 折現到 2026 年底（期中慣例），終值＝NOPAT(FY2033) ×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, 人民幣 10 年期國債)、RONIC＝WACC；ke＝rf＋β ×（ERP 5%＋中國 CRP）；EV 加淨現金（含 H 股募資）減少數股權 ÷ 股數，以 ke 推到 12 個月後並扣除期間股利（DCF 頁、tools/fcff_dcf.py）。"
     "Comparable：A 股光通訊同業（新易盛、天孚通信、光迅科技；華工科技、劍橋科技只供對照）前瞻 P/E 中位數；倍數一律是最新收盤 ÷ 未來 12 個月共識 EPS；同業規模都比較小，光模組大廠新易盛的倍數遠低於中位數，所以要乘十年相對倍數係數（0.5 節）。情境對應：顆數情境 A＝順利、B＝平平、C＝不如預期；FY2027 三情境 EPS 只差在網通 CPO 情境（A＝CPO 替代快），顆數差異從 CY2028 起。"),
    _rule_pe_range(V), "#,##0.00",
    "本模型前瞻 EPS ÷ 共識前瞻 EPS − 1；共識前瞻 EPS＝In 頁 cons_feps（同花順 FY2027、FY2028 共識，與本模型同期間加權）")
# ---------------- v0.4：標準版 DCF（FCFF＋WACC）——DCF 明細頁＋Val 0.1 節摘要（取代 v0.2 股東現金流法；tools/fcff_dcf.py） ----------------
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = "DCF — 標準版（v0.4）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例）；終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py"
DCFW["A2"] = ("EBIT：FY2027–FY2029 取 PL 推導區塊「稅前利益（＝毛利 − 營業費用、減值與其他）」，再扣除非營業損益 fc_nonop × 營收（損失為負、等於加回；v0.5 起取 2026 年前三季實際損失，因為 FY2027 起的稅前利益由 FY2026 費用推出、內含這筆損失）；FY2030–FY2032（收斂法只有歸母淨利）由淨利還原：稅前利益＝歸母淨利 ÷（（1 − tx）× attr）。"
              "稅率＝tx（15%）。少數股權在評價時以帳面扣除。折舊、資本支出、營運資金：近三年（FY2023–FY2025）占營收平均；資本支出 FY2028 起收斂到最近一年（In 頁 M2 節）。資產負債為 2026-09-30（第三季報），淨現金以 stub 期（4Q26 FCFF：Q 頁 4Q26 假設；v0.4.3 起，原用 FY2027 全年 × stub_frac − 已宣告未付股利）滾到評價日。")
FY_X = list(range(2027, 2033))
def _rev(s_, y):
    return f"PL!{FCX[y]}{PB[s_]['rev']}"
def _ebit(s_, y):   # 第三輪修正 29：扣除非營業損益（fc_nonop × 營收）
    return (f"=PL!{FCX[y]}{PB[s_]['pre']}" if y <= 2029 else f"=PL!{FCX[y]}{PB[s_]['ni']}/((1-tx)*attr)") + f"-fc_nonop*{_rev(s_, y)}"
# v0.5：4Q26 費用率取自沒有匯兌與公允價值損失的季度，不再調整非營業損益
# 第三輪修正 2、25：stub 期（2026-10-01～12-31）＝4Q26：Q 頁 4Q26（E 欄）稅前利益（毛利 − 營業費用等）− 非營業損益 → NOPAT＋營收 ×（fc_da − fc_cx）− fc_wc × FY2026 營收增量 × stub_frac
STUB_Q4 = "((Q!$E$5-Q!$E$8)*(1-tx)+Q!$E$4*(fc_da-fc_cx-fc_cx_d)-fc_wc*(Q!$G$4-Q!$B$4)*stub_frac)"
DPATHS = [dict(name=s, label=f"情境 {s}（{ {'A': '順利', 'B': '平平', 'C': '不如預期'}[s] }）", rev={y: _rev(s, y) for y in FY_X}, rev0=_rev(s, 2026),
              ebit={y: _ebit(s, y) for y in FY_X}, tax={y: "tx" for y in FY_X}, ebit_note="稅前利益 − fc_nonop × 營收（扣除投資收益、公允價值變動與財務費用）；FY2030 起稅前利益＝歸母淨利 ÷（（1 − tx）× attr）", stub_fcff=STUB_Q4) for s in SC]
RD_ = FD.write_detail(DCFW, 4, DPATHS, FY_X, 1.0, title="三情境 FCFF 明細（RMB B；FY(t)＝CY(t)；評價日 2026-12-31，FY2027 全年在評價日後）", stub=True)
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs="53.489467+2.279642+3.004265+1.083882-(0.336179+0.870493+0.485934+5.063001)-0.163561-4.951079",
                             nc_note="2026-09-30 資產負債表（RMB B；第三季報）：現金及現金等價物 53.489（貨幣資金 53.532 扣受限 0.043）＋交易性金融資產 2.280＋長期股權投資 3.004＋其他非流動金融資產 1.084 − 借款（短期 0.336＋一年內到期 0.870＋長期 0.486）− 長期應付款（回購義務）5.063 − 租賃 0.164 − 少數股東權益 4.951") + 1
DCFW.column_dimensions["A"].width = 58; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13
_r1, _r2 = 5, 5 + FD.summary_rows(stub=True) - 1   # 舊 0.1 節（第 5–22 列）＋原空白第 23–24 列整段改寫（v0.4.2 stub 多兩列）；0.2、0.3 節位置不動
assert all(V.cell(_rr, _cc).value is None for _rr in range(TPT["dcftp"] + 1, _r2 + 1) for _cc in range(1, 8))
assert V.cell(_r1, 1).value.startswith("0.1 DCF"), V.cell(_r1, 1).value
for _rr in range(_r1, _r2 + 1):
    for _cc in range(1, 8):
        V.cell(_rr, _cc).value = None; V.cell(_rr, _cc).fill = PatternFill(); V.cell(_rr, _cc).font = Font()
assert _r2 - _r1 + 1 >= FD.summary_rows(stub=True)
SDCF = FD.write_summary(wb, V, _r1, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；明細見 DCF 頁）", beta_note="自算 CN 光通訊產業 β 依 D/E 重新加槓桿")   # v0.4.2：模組 v2 beta_note
for _k in [k for k in TPT if k.startswith(("eps", "cf")) or k in ("reinv", "dcfv")]:
    del TPT[_k]
TPT.update(dcftp=SDCF["dcf"], dcf12=SDCF["v12"])
V[f"B{TPT['dcftp']}"].fill = KEY
# Comparable 前瞻 EPS 與歷史分位檢查原本讀 0.1 節的 EPS 列（第 8–13 列，已改寫）；改為直接讀 PL 頁（同一儲存格來源，數值不變）
_epl = lambda s_, y: f"PL!{FCX[y]}{SUMR[(s_, 'eps')]}"
# v0.5 第二輪：前瞻 EPS 一律由目標時點（股價日＋12 個月）起算未來 12 個月，天數由股價日自動算（換價時只換第 36 列的股價日）
FWD_EPS = lambda s_: (lambda r_: f"(fe_w*INDEX(PL!$E${r_}:$J${r_},YEAR(fe_t)-2026)+(1-fe_w)*INDEX(PL!$E${r_}:$J${r_},YEAR(fe_t)-2025))")(SUMR[(s_, 'eps')])
assert FCX[2027] == "E" and FCX[2032] == "J" and all(V.cell(36, c_).value is None for c_ in range(1, 9))
V["A36"] = "  前瞻 EPS 的起算日與權重（目標時點＝股價日＋12 個月；自動算）"
V["B36"] = "=(DATE(YEAR(D36),12,31)-D36)/365"; V["B36"].number_format = "0.0%"
V["C36"] = "=DATE(2026,11,20)"; V["D36"] = "=EDATE(C36,12)"
for _a in ("C36", "D36"): V[_a].number_format = "yyyy-mm-dd"
V["E36"] = '="股價日（C 欄）＋12 個月＝目標時點（D 欄）；之後 12 個月有 "&TEXT(B36,"0.0%")&" 落在 FY"&YEAR(D36)&"、其餘落在 FY"&(YEAR(D36)+1)'
for _n, _r in (("fe_w", "Val!$B$36"), ("fe_t", "Val!$D$36")): wb.defined_names[_n] = DefinedName(_n, attr_text=_r)
V.cell(TPT["feps"], 2).value = "=" + "+".join(f"tp_w{s_}*{FWD_EPS(s_)}" for s_ in SC)
_pe_rng = _rule_pe_range(V)
for _c, s_ in zip("BCD", SC):
    V[f"{_c}{TPT['pr']}"] = f"=IF(px/{_epl(s_, 2028)}>MAX({_pe_rng}),1,IF(px/{_epl(s_, 2028)}<MIN({_pe_rng}),0,PERCENTRANK({_pe_rng},px/{_epl(s_, 2028)})))"
V.cell(TPT["tpw"], 2).value = f"=tp_w_dcf*B{SDCF['dcf']}+(1-tp_w_dcf)*B{TPT['comptp']}"
V.cell(TPT["band"], 2).value = f'=TEXT(D{SDCF["v12"]},"#,##0.00")&"～"&TEXT(B{SDCF["v12"]},"#,##0.00")'
_last = max(r for r in range(1, 40) if any(SE.cell(r, j).value is not None for j in range(1, 13)))
TPS0 = _last + 2 if _last + 2 + 12 < 40 else _last + 1
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref=f"Val!$B${TPT['comptp']}", base_ref=f"Val!$B${TPT['tpw']}", beta_du="beta_du", usd=True,
                     title="目標價參數敏感度（標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）")
assert _tvs[2] - 1 < 40, _tvs   # 檢查列（_tvs[2] − 1）須在第 40 列（案例推導區塊起點）之前
TPS_LAST = _tvs[1]
FD.yellow(IN, FD.JUDG + ("beta_u_med", "beta_du"))

# ---------------- v0.2.1（2026-10-25）：上檔空間級距、投資建議、重點觀察（Andy 14:00、14:17；既有數值與儲存格位置不變） ----------------
_UPW = [r_ for r_ in range(1, 60) if V.cell(r_, 1).value == "上檔空間：加權目標價"]
assert _UPW == [42], _UPW
GR_ROW, RC_ROW = 49, 50   # 0.3 結論後的空白預留列（不移動其他列）
for _r in (GR_ROW, RC_ROW):
    assert all(V.cell(_r, _c).value is None for _c in range(1, V.max_column + 1)), _r
V.cell(GR_ROW, 1, "上檔空間級距")
V.cell(GR_ROW, 2, '=IF(B42>0.5,"大於 50%",IF(B42>0.25,"25%–50%",IF(B42>=0,"0%–25%",IF(B42>=-0.25,"0%～−25%",IF(B42>=-0.5,"−25%～−50%","小於 −50%")))))').number_format = "@"
V.cell(GR_ROW, 5, "以「上檔空間：加權目標價」分六級（Andy 2026-10-25 14:00）")
V.cell(RC_ROW, 1, "投資建議")
V.cell(RC_ROW, 2, '=IF(B42>0.5,"強力買進",IF(B42>0.25,"買進",IF(B42>=-0.25,"中立",IF(B42>=-0.5,"放空","強力放空"))))').number_format = "@"
V.cell(RC_ROW, 5, "依上檔空間固定規則（Andy 2026-10-25 14:17）：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空")
# 自由現金流（算力收支 2026-10-25 請求；地圖抽數依列標籤讀取）：In 頁、PL 頁、Sources 頁皆在現有最後一列之後新增，不移動既有列
_ri = IN.max_row + 1
for _k, _lab, _f, _s1 in (("fcf_da", "折舊 ÷ 營收（自由現金流用；各年營收 × 比率）", "=819.47/38240", "FY2025 年報：折舊與攤銷 819.47 百萬元（stockanalysis 轉載現金流量表）÷ 營收 38,240 百萬元（Verified）"),
                         ("fcf_capex", "資本支出 ÷ 營收（自由現金流用；各年營收 × 比率）", "=2759.99/38240", "FY2025 年報：購建固定資產、無形資產和其他長期資產支付的現金 2,759.99 百萬元（中財網；stockanalysis 2,760）÷ 營收 38,240 百萬元（Verified）")):
    IN.cell(_ri, 1, _k); IN.cell(_ri, 2, _lab); IN.cell(_ri, 3, "%"); IN.cell(_ri, 5, _f).number_format = "0.00%"
    IN.cell(_ri, 7, "Assumed"); IN.cell(_ri, 8, _s1); IN.cell(_ri, 9, "FY2026 起沿用最近一個完整年度（FY2025）年報比率（Assumed）；只用於 PL 頁自由現金流列，不進 EPS 與目標價")
    defname(_k, f"In!$E${_ri}"); _ri += 1
_fr = PL.max_row + 2
PL.cell(_fr, 1, "自由現金流（v0.2.1；算力收支 2026-10-25 請求）：歸母淨利＋折舊 − 資本支出；折舊、資本支出＝各年營收 × In 頁 fcf_da、fcf_capex（FY2025 年報比率）；不含營運資金變動、不進 EPS 與目標價").font = BOLD
_yrs = sorted(FCX)
hdr(PL, _fr + 1, ["項目", "單位"] + [f"FY{y}" + ("A" if y == 2025 else "") for y in _yrs] + ["說明"])
for _i, s in enumerate(SC):
    _rr = _fr + 2 + _i
    PL.cell(_rr, 1, f"自由現金流（淨利＋折舊 − 資本支出；不含營運資金變動）：情境 {s}"); PL.cell(_rr, 2, "RMB B")
    for y in _yrs:
        PL[f"{FCX[y]}{_rr}"] = f"={FCX[y]}{SUMR[(s, 'ni')]}+{FCX[y]}{SUMR[(s, 'rev')]}*(fcf_da-fcf_capex)"; PL[f"{FCX[y]}{_rr}"].number_format = "#,##0.00"
    PL.cell(_rr, 3 + len(_yrs), "FY2025A 為實績營收 × 年報比率；FY2030 起營收、淨利為收斂法" if _i == 0 else None)
SO.cell(SO.max_row + 1, 1, "[Verified] 公司 FY2025 年報現金流量表（資料商轉載）：折舊與攤銷 819.47、購建長期資產現金 2,759.99（百萬元）；營收 382.4 億元——自由現金流比率錨點"); SO.cell(SO.max_row, 2, "https://quote.cfi.cn/xjll/14097/300308.html（現金流量表 2025 年報：購建固定資產、無形資產和其他長期資產支付的現金 275,999.47 萬元）；https://stockanalysis.com/quote/she/300308/financials/cash-flow-statement/（FY2025 折舊與攤銷 819.47 百萬元、資本支出 2,760 百萬元）；https://stock.10jqka.com.cn/20260331/c675646713.shtml（2025 年營收 382.4 億元）")
SO.cell(SO.max_row + 1, 1, "[Assumed] 自由現金流：FY2026 起折舊 ÷ 營收、資本支出 ÷ 營收沿用 FY2025 比率（In 頁 fcf_da、fcf_capex）；不含營運資金變動"); SO.cell(SO.max_row, 2, "本模型假設")
OBS = ["目標價 ¥1,256（DCF 838、Comparable 相對倍數調整後 1,674 各半），比現價 553.00（2026-10-30）高 127.2%，級距 大於 50%，投資建議維持強力買進。v0.3 滾入 3Q26：營收 277.69 億（季增 24.6%，高於原假設 15%）、歸母淨利 85.87 億（含股權公允價值損失約 4.4 億與 H 股募資匯兌淨損約 2.5 億）；加權目標價 1,225 → 1,256（+2.5%）。上檔空間擴大主要來自股價：10-23 的 612.63 跌到 10-30 的 553.00（−9.7%）。", "FY2026 EPS 27.84 → 28.55（+2.6%）、FY2027 EPS（A）46.53 → 47.94（+3.0%）；FY2026 營收 1,014.8 億與共識 1,014.7 億幾乎相同。份額與美國限制仍是最敏感的變數（Sens 頁）；情境 C FY2028 EPS 30.10，比情境 A 的 49.52 低 39.2%，DCF 價格帶 512～1,034。", "4Q26 假設：營收季增 15%、毛利率 46.5%（3Q 推得約 46.1%，1H26 光模組 46.59%）。下一個檢驗點是 FY2026 年報（2027 年 3–4 月）與 4Q26 營收；公司稱 1.6T 與 800G 出貨持續擴張、NPO 2027 年首批交付。"]   # 重點觀察（與 README.md 相同文字）
_n0 = RD.max_row
RD.cell(_n0 + 1, 1, "v0.2.1（2026-10-25）：補上檔空間級距、投資建議、重點觀察（Val 頁 0.3 結論加「上檔空間級距」「投資建議」兩列、README 頁加重點觀察三點；數值不變，既有儲存格位置不變）。另在 PL 頁末新增「自由現金流（淨利＋折舊 − 資本支出；不含營運資金變動）」三情境列（FY2025A–FY2032；歸母淨利口徑；算力收支 2026-10-25 請求），In 頁末新增 fcf_da、fcf_capex（FY2025 年報比率 2.14%、7.22%）。")
RD.cell(_n0 + 2, 1, f'="投資建議："&Val!B{RC_ROW}&"（依上檔空間固定規則）"').font = BOLD
for _i, _t in enumerate(OBS, 1): RD.cell(_n0 + 2 + _i, 1, f"重點觀察 {_i}：" + _t)

order =["README", "In", "Q", "Units", "PL", "Val", "DCF", "Recon", "Sens", "Sources"]
# ---------------- v0.2.3（2026-10-28）：分部原則重建（Q 頁第 30 列起追加；不位移既有列，數值不變） ----------------
Q.cell(30, 1, "官方報告產品別（FY2025 年報；分部原則第 3 條）").font = BOLD
for _r, _lab, _v, _tag, _note in (
        (31, "光通信收發模組營收（含 AI 與國內、電信）", "37.457", "Verified", "華爾街見聞 2026-03（公司 FY2025 年報產品構成）：光通信收發模組 374.57 億元、占 97.95%"),
        (32, "其他產品營收（差額）", "=B4-B31", "Derived", "合併營收 − 光通信收發模組"),
        (33, "檢查：分部合計 − 合併營收", "=ROUND(B31+B32-B4,6)", "Derived", "應為 0；PL 的 AI 營收屬光通信收發模組，推估年以 AI／其他拆分")):
    _v2 = float(_v) if not _v.startswith("=") else _v
    Q.cell(_r, 1, _lab); Q[f"B{_r}"] = _v2; Q[f"B{_r}"].number_format = "#,##0.000"
    if not isinstance(_v2, str): Q[f"B{_r}"].font = BLUE
    Q.cell(_r, 8, _tag); Q.cell(_r, 9, _note)
RD.cell(RD.max_row + 1, 1, "v0.2.3（2026-10-28）：分部原則重建（數值不變）。Q 頁第 30 列起追加 FY2025 年報產品別：光通信收發模組（約 97.95%）、其他（差額）與核對列「分部合計 − 合併營收」；AI 營收屬光通信收發模組，推估年仍以 AI／其他拆分。")
RD.cell(1, 1).value = RD.cell(1, 1).value.replace("v0.2.2", "v0.2.3")
wb._sheets = [wb[n] for n in order]
# ---------------- v0.2.2（2026-10-26）：網通 CPO 三情境（同字母）；In 頁在現有最後一列之後新增，不移動既有列 ----------------
_ri = IN.max_row + 2
IN.cell(_ri, 1, "網通 CPO 三情境（v0.2.2；markets/network v0.2.3：A＝替代快、B＝平平、C＝慢；情境 A 為上方 A 節，B、C 為下列，各再乘同字母情境顆數係數）").font = BOLD; _ri += 1
for _kb, _lab, _kind in [('mpl', 'AI 可插拔光模組市場', 'mpl'), ('mcp', 'AI CPO 光學市場', 'mcp')]:
    for _s in ("B", "C"):
        for _j, _y in enumerate((26, 27, 28, 29)):
            _k = f"{_kb}{_s}_{_y}"
            IN.cell(_ri, 1, _k); IN.cell(_ri, 2, f"情境 {_s}：{_lab} CY20{_y}"); IN.cell(_ri, 3, "US$B")
            IN.cell(_ri, 5, NETS[(_kind, _s)][0][_j]).font = BLUE
            IN.cell(_ri, 7, "Derived"); IN.cell(_ri, 8, NETS[(_kind, _s)][1])
            IN.cell(_ri, 9, f"網通模型 CPO 情境 {_s}（技術替代屬行業情境，公司讀同字母）" if _y == 26 else "同上")
            wb.defined_names[_k] = DefinedName(_k, attr_text=f"In!$E${_ri}"); _ri += 1
_n1 = RD.max_row
RD.cell(_n1 + 1, 1, 'v0.2.2（2026-10-26）：網通模型 v0.2.3 的 CPO 滲透改三情境（A＝替代快、B＝平平、C＝慢），本模型 A／B／C 改讀同字母的可插拔與 CPO 市場（In 頁末新增 B、C 兩組；情境 A 沿用 A 節 mpl_／mcp_，數值改為網通情境 A）。CPO 快對中際旭創是減分（可插拔市場較小、CPO 份額只部分抵銷），所以 A 情境 EPS 降幅最大；FY2027 起三情境不再相同。其他輸入不變。')
# 相對倍數調整（Andy 2026-10-27「照建議做」；tools/relative_multiple.py，2026-10-29 接入）
import os, sys  # noqa: E401
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import relative_multiple as RMX  # noqa: E402
RMX.apply(wb, "innolight")
# v0.5 第二輪：同業只留「光通訊占營收一半以上」的三家（跨檔取捨規則）。華工 48.6%（1H26，光互聯；其餘是雷射與感測器）、劍橋 34.7%（2025 年高速光模組；其餘是電信寬頻、無線）改為對照，不進中位數與十年係數
_x = [r_ for r_ in range(130, V.max_row + 1) if V.cell(r_, 2).value in ("000988.SZ", "603083.SS") and V.cell(r_, 3).value == "同業"]
assert len(_x) == 2 and [V.cell(r_, 2).value for r_ in range(28, 33)][3:] == ["000988.SZ", "603083.SS"]
for r_ in _x: V.cell(r_, 3, "對照"); V.cell(r_, 16).value = None
V["B33"] = "=MEDIAN(C28:C30)"
for r_, t_ in ((31, "2026 年上半年光互聯只占營收 48.6%、年增 1.6%，其餘是雷射設備與感測器（https://m.laoyaoba.com/n/1109011）"), (32, "2025 年高速光模組占營收 34.7%，其餘是電信寬頻與無線（https://stock.stockstar.com/RB2026082600020509.shtml）")):
    V.cell(r_, 7, "不納入中位數：" + t_)
V["E33"] = "A 股光通訊同業，只納入光通訊占營收一半以上的三家（第 28–30 列）；第 31–32 列只供對照，納入與否的結果見 0.9 節"
Q3ROWS = [["q3_rev", "3Q26 營收", 27.769, "Verified", "公司 3Q26 報告（IT之家、上海證券報 2026-10-29 轉載）：277.69 億元（+171.83%）", "前三季 695.47 億元"], ["q3_gp", "3Q26 毛利（前三季毛利 − 1H26 毛利）", "=32.266-h1_rev*h1_gm", "Derived", "IT之家轉載：前三季毛利 322.66 億元、毛利率 46.39%", "與公司第三季毛利率 46.61% 相符（v0.5 起；前版以光模組毛利率代用上半年，倒推成 46.1%）"], ["q3_ni", "3Q26 歸母淨利", 8.587, "Verified", "公司 3Q26 報告：85.87 億元（+173.74%）；扣非 90.18 億元", "含上市公司股權公允價值變動損失約 4.4 億元、H 股募資匯兌與利息淨損失約 2.54 億元（前三季；雷遞 2026-10-29）"], ["q3_eps", "3Q26 基本 EPS", 7.4, "Verified", "公司 3Q26 報告：7.40 元；前三季 19.78 元", "只作核對（Q 頁 D13 由淨利 ÷ 股數推得）"]]
V03_NOTE = "v0.3（2026-11-02）：滾入 3Q26 實績（營收 277.69 億、歸母淨利 85.87 億、毛利率約 46.1%；Q 頁 D 欄改讀 In 頁最後新增的 q3_*），4Q26 營收＝3Q ×（1＋季增 15%）、毛利率 46.5%；股價改 2026-10-30 收盤 553.00（Andy 11-01：上檔空間用最新收盤）。"
# ---------------- v0.3（2026-11-02）：3Q26 實績（In 頁最後追加；Q 頁 D 欄改讀） ----------------
_ri = IN.max_row + 2
IN.cell(_ri, 1, "v0.3：3Q26 季報實績（2026-10-29 公布；Q 頁 D 欄）").font = BOLD; _ri += 1
for _k, _lab, _v, _tag, _src, _src2 in Q3ROWS:
    IN.cell(_ri, 1, _k); IN.cell(_ri, 2, _lab); IN.cell(_ri, 3, "RMB" if _k == "q3_eps" else "RMB B")
    IN.cell(_ri, 5, _v).font = BLUE; IN.cell(_ri, 7, _tag); IN.cell(_ri, 8, _src); IN.cell(_ri, 10, _src2)
    wb.defined_names[_k] = DefinedName(_k, attr_text=f"In!$E${_ri}"); _ri += 1
RD.cell(RD.max_row + 1, 1, V03_NOTE)
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tools", "in_layout")); import apply_in_layout  # noqa: E402
apply_in_layout.apply(wb, "v0.3", "2026-11-02")  # v0.2.4：In 頁版面（個股模型原則第 8 節；數值不變）
# ---------------- Siliconomics v0.13（2026-11-04；決策 S37）：Sens「Wattonomics 錨定」案例 ----------------
# In 頁最後追加 Z 節（wta_27／28／29，數值取 SIL.WTA）；Sens 頁既有內容最下方另起小表與案例區塊。既有儲存格不位移、數值不變。
WTA_NOTE = "Wattonomics 錨定：以情境 B 為底，產業量 CY2027 起 × wta（Siliconomics SIF_WTAnchor_Base＝R4 比值）；FY2026 維持錨點。三層校準原則（Andy 2026-11-04）；個股基準暫不改，2027-01～02 雲端資本支出指引後再決定。"
def _wta_in():
    r = IN.max_row + 2
    IN.cell(r, 1, f"Z. Wattonomics 錨定係數（敏感度用；Siliconomics {SIL.VERSION}）").font = BOLD; r += 1
    def w(k, lab, unit, lo, b, hi, tag, s1, s2):
        nonlocal r
        for j, v in enumerate((k, lab, unit, lo, b, hi, tag, s1, s2), 1):
            if v is not None: IN.cell(r, j, v)
        IN.cell(r, 5).font = BLUE; IN.cell(r, 5).number_format = "0.000"
        wb.defined_names[k] = DefinedName(k, attr_text=f"In!$E${r}"); r += 1
    SIL.wta_rows(w)
def _wta_sens(mf, setting, how):
    r0 = SE.max_row + 3
    SE.cell(r0, 1, "Wattonomics 錨定（三層校準原則）").font = BOLD
    SE.cell(r0 + 1, 1, WTA_NOTE)
    SE.cell(r0 + 2, 1, how)
    ncol = max(j for j in range(1, 30) if SE.cell(3, j).value is not None)
    H = [SE.cell(3, j).value for j in range(1, ncol + 1)]
    hdr(SE, r0 + 3, H)
    base_b = "情境 B" in str(SE.cell(4, 1).value)
    rb, rB = r0 + 4, r0 + 5
    rw = rB + (0 if base_b else 1)
    rd = rw + 1
    WR = engine(SE, rd + 4, "案例區塊：Wattonomics 錨定（情境 B × wta）", scn="B", mf=mf)
    SE.cell(rb, 1, "基準（主表第 4 列）"); SE.cell(rb, 2, SE.cell(4, 1).value)
    for j in range(3, ncol + 1):
        L = SE.cell(4, j).column_letter
        SE[f"{L}{rb}"] = f"={L}4"; SE[f"{L}{rb}"].number_format = SE[f"{L}4"].number_format
    if not base_b:
        put_case(rB, "情境 B（PL 區塊 B）", "Siliconomics 基準係數（未乘 wta）", PB["B"], "PL!")
    put_case(rw, "Wattonomics 錨定", setting, WR, "")
    for k, (rr, lab) in enumerate(((rb, "錨定 − 基準（主表第 4 列）"), (rB, "錨定 − 情境 B")) if not base_b else ((rb, "錨定 − 基準（主表第 4 列）＝情境 B"),)):
        ri = rd + k
        SE.cell(ri, 1, lab); SE.cell(ri, 2, "差異%（毛利率、營益率等百分比欄為百分點差）")
        for j in range(3, ncol + 1):
            if "相對基準" in str(H[j - 1]): continue
            L = SE.cell(4, j).column_letter
            pct = "%" in SE[f"{L}4"].number_format
            SE[f"{L}{ri}"] = f"={L}{rw}-{L}{rr}" if pct else f"={L}{rw}/{L}{rr}-1"
            SE[f"{L}{ri}"].number_format = "0.0%"
    return dict(r0=r0, base=rb, case=rw, diff=rd, block=WR)
_wta_in()
WTA_SENS = _wta_sens({2027: "wta_27", 2028: "wta_28", 2029: "wta_29"}, '情境 B；可插拔與 CPO 光學市場（加速器顆數 × 每顆光學內容）CY2027 起 × wta_27／28／29', '做法：引擎的 AI 市場係數 mf 改為年別 dict（wta_27／28／29），同時乘在可插拔與 CPO 兩個市場列；FY2026 不乘。FY2030 以後無延伸表（Sens 引擎只到 FY2029）。目標價：Sens 目標價表只有 DCF 參數案例，本案例不重算目標價。')
# ---------------- v0.4（2026-11-05）：展示層——README 頁「展示層」「命題回覆」「本版要點」三段（個股 HTML 版面規格 v1.0；公式帶數字，原列保留） ----------------
RD["A1"] = "中際旭創（300308.SZ／3308.HK）收支與估值模型 v0.4.4（AI 半導體 Project：網通次產業內複製——光模組）　2026-11-06；v0.4.4：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守；v0.4.3：第三輪修正（現價與同業報價統一 2026-11-04、stub 期改 4Q26、EBIT 扣除非營業損益、README 舊重點觀察刪除、情境名稱統一）；v0.4.2：換用共用模組 tools/fcff_dcf.py v2（資產負債表更新到 2026-09-30 並以 stub 期滾到評價日、β 敏感度 β_u ± 0.3、新增 Sens「美元口徑折現」）；v0.4.1：β 改用自算產業 β（CN 光通訊；Andy 2026-11-05 22:55），其他不變；v0.4：DCF 改為標準版（無槓桿自由現金流 FCFF＋WACC；DCF 頁、Val 0.1 節、Sens 目標價參數），HTML 改用個股 HTML 版面規格 v1.0（README 新增展示層、命題回覆）；Comparable、情境權重、DCF 權重 50% 與投資建議規則不變"
def _lr(ws, prefix, col=1):
    """A 欄（或指定欄）以 prefix 開頭的第一列。"""
    return next(r for r in range(1, ws.max_row + 1) if str(ws.cell(r, col).value or "").startswith(prefix))
_ik = lambda k: next(r for r in range(1, IN.max_row + 1) if IN.cell(r, 1).value == k)
_V = {k: _lr(V, p) for k, p in (("tp", "目標價（DCF 與 Comparable 加權）"), ("dcf", "DCF 目標價（情境加權）"), ("comp", "Comparable 目標價"),
                                ("compadj", "Comparable 目標價（相對倍數調整後）"), ("up", "上檔空間：加權目標價"), ("upc", "上檔空間：Comparable"),
                                ("rec", "投資建議"), ("px", "現價（"), ("med", "同業前瞻 P/E 中位數"), ("fwd", "12 個月後的前瞻 EPS（情境加權）"),
                                ("epsgap", "與市場共識目標價的差距：EPS 因素"), ("coef", "相對倍數調整係數"), ("curpe", "現價 ÷ 共識未來 12 月 EPS"),
                                ("hi", "現價 ÷ 52 週高點"), ("q4", "4. 核心問題"), ("pe28", "現價 ÷ FY2028 EPS（模型）"),
                                ("tvsh", "  其中：終值現值占 EV"), ("mult", "  隱含終值 EV／EBITDA"))}
assert V.cell(_V["comp"], 1).value == "Comparable 目標價"
_v = lambda k, c="B": f"Val!{c}{_V[k]}"
_q = lambda i, c: f"Val!{c}{_V['q4'] + 1 + i}"   # 第 4 節：i＝1 起為假設倍數各列
_S = {k: _lr(SE, p) for k, p in (("sh", "份額流失（低）"), ("shh", "份額持平（高）"), ("us", "美國限制"), ("px", "降價快於模型"), ("gm", "毛利率 低"),
                                ("mkt", "AI 市場 ×0.8"), ("scB", "顆數情境 B"), ("scC", "顆數情境 C"), ("wdcf", "DCF 權重 0.3／0.7"), ("swacc", "WACC ±1pt"), ("sbeta", "β 低／高"), ("usd", "美元口徑折現"))}
_s = lambda k, c: f"Sens!{c}{_S[k]}"
_pl = lambda s_, k, y: f"PL!{FCX[y]}{SUMR[(s_, k)]}"
_u_sh = _lr(UN, "中際旭創可插拔有效份額")
_P = lambda x: f'TEXT({x},"+0.0%;-0.0%")'
_N = lambda x, f="#,##0.00": f'TEXT({x},"{f}")'
_in = lambda c, k, f="0.00": _N(f"In!{c}{_ik(k)}", f)
_upa = f"({_v('tp')}-px)"
_sh = lambda num: _N(f"({num})/{_upa}", "0%")
_r = RD.max_row + 2
RD.cell(_r, 1, "展示層：命題摘要、命題分項與白話重點（HTML 用；v0.4 新增，A3、A4、重點觀察原列保留）").font = BOLD; _r += 1
RD.cell(_r, 1, "命題：中際旭創的 AI 營收＝AI 可插拔光模組市場 × 中際旭創份額 × 單價，再加 CPO 光學。這條推導算出的現金流價值只在現價附近，基準情境的每股盈餘也在 2027 年見頂；上檔來自另一件事：假設前瞻本益比會從目前的低檔回升（同業中位數 × 十年相對係數），這是 Assumed。三個問題如下。"); _r += 1
RD.cell(_r, 1, "命題 1｜份額撐不撐得住：新易盛、Coherent 搶 1.6T 份額，或美國限制擴及光模組時，FY2028 EPS 會少多少。"); _r += 1
RD.cell(_r, 1, "命題 2｜單價與毛利率：光模組降價快於模型、價格戰壓低毛利率時，FY2028 EPS 會少多少。"); _r += 1
RD.cell(_r, 1, f'="命題 3｜現價隱含什麼：股價比 52 週高點低 "&{_N(f"-{_v('hi')}", "0%")}&"、約 "&{_N(_v("curpe"), "0.0")}&" 倍共識未來 12 月 EPS；市場隱含的 FY2028 EPS 要多低才說得通、每股值多少。"'); _r += 1
RD.cell(_r, 1, f'="重點 1｜合理價值"&IF({_v("up")}<0,"低於","高於")&"現價，投資建議"&{_v("rec")}&"：加權目標價每股約 "&{_N(_v("tp"))}&" 元（標準版 DCF "&{_N(_v("dcf"))}&"、Comparable 經相對倍數調整後 "&{_N(_v("compadj"))}&"，各占一半），相對現價 "&{_N(_v("px"))}&" 為 "&{_P(_v("up"))}&"。只看同業倍數、不做相對倍數調整的 Comparable 目標價是 "&{_N(_v("comp"))}&"（"&{_P(_v("upc"))}&"），這個數不進加權目標價。"'); _r += 1
RD.cell(_r, 1, f'="重點 2｜上檔主要來自 "&IF((1-tp_w_dcf)*({_v('compadj')}-px)>tp_w_dcf*({_v('dcf')}-px),"Comparable","標準版 DCF")&"：加權目標價比現價"&IF({_upa}<0,"低 ","高 ")&{_N(f"ABS({_upa})")}&" 元，其中 Comparable 貢獻 "&{_sh(f"(1-tp_w_dcf)*({_v('compadj')}-px)")}&"、標準版 DCF 貢獻 "&{_sh(f"tp_w_dcf*({_v('dcf')}-px)")}&"（DCF 每股 "&{_N(_v("dcf"))}&" 元，相對現價 "&{_P(_v("dcf") + "/px-1")}&"；WACC "&{_N("wacc", "0.0%")}&"＝rf "&{_N("rf", "0.00%")}&" ＋ β "&{_N("beta", "0.00")}&" ×（ERP "&{_N("erp", "0%")}&" ＋ 中國 CRP "&{_N("crp", "0.00%")}&"），β 取自算 CN 光通訊產業 β（同業中位數 Blume 調整後依 D/E 重新加槓桿），ERP 與 RONIC＝WACC 為假設；永續成長率受人民幣 rf 限制為 "&{_N("g_tv", "0.00%")}&"，終值現值占情境 B 企業價值 "&{_N(_v("tvsh", "C"), "0%")}&"）。Comparable 內部用同一時間窗拆：倍數差——A 股光通訊同業前瞻 P/E 中位數 "&{_N(_v("med"), "0.0")}&" 倍，是中際旭創目前前瞻 P/E "&{_N(_v("curpe"), "0.0")}&" 倍（現價 ÷ 共識未來 12 月 EPS，同窗）的 "&{_N(_v("med") + "/" + _v("curpe"), "0.0")}&" 倍；盈餘差——本模型 12 個月後的前瞻 EPS "&{_N(_v("fwd"))}&" 比共識同期"&IF({_v('epsgap')}<0,"低 ","高 ")&{_N(f"ABS({_v('epsgap')})", "0%")}&"，相對倍數調整係數 "&{_N(_v("coef"))}&IF({_v("coef")}<1,"（小於 1，向下）","（不小於 1）")&"。"&IF(MAX({_v("tvsh")},{_v("tvsh", "C")},{_v("tvsh", "D")})>0.8,"注意：終值現值占企業價值超過 80% 的情境——A "&{_N(_v("tvsh"), "0%")}&"、B "&{_N(_v("tvsh", "C"), "0%")}&"、C "&{_N(_v("tvsh", "D"), "0%")}&"。","三情境終值現值占企業價值 "&{_N(_v("tvsh"), "0%")}&"／"&{_N(_v("tvsh", "C"), "0%")}&"／"&{_N(_v("tvsh", "D"), "0%")}&"，皆未超過 80%。")'); _r += 1
RD.cell(_r, 1, f'="重點 3｜EPS 最敏感的是份額與加速器顆數：以情境 A 為基準一次改一個輸入，FY2028 EPS 在美國限制案例變動 "&{_P(_s("us", "L"))}&"、份額流失 "&{_P(_s("sh", "L"))}&"、降價快於模型 "&{_P(_s("px", "L"))}&"、AI 市場 ×0.8 "&{_P(_s("mkt", "L"))}&"；顆數情境 C 為 "&{_P(_s("scC", "L"))}&"。目標價參數（以情境加權目標價為基準，一次動一個）：DCF 權重 0.3／0.7 時加權目標價 "&{_N(_s("wdcf", "C"))}&"／"&{_N(_s("wdcf", "E"))}&"；WACC ±1pt "&{_P(_s("swacc", "D"))}&"／"&{_P(_s("swacc", "F"))}&"、β 低／高 "&{_P(_s("sbeta", "D"))}&"／"&{_P(_s("sbeta", "F"))}&"。美元口徑折現（rf 改美國 10 年期 "&{_N("rf_us", "0.00%")}&"＋β ×（ERP＋CRP）、g＝MIN("&{_N("g_cap", "0%")}&", "&{_N("rf_us", "0.00%")}&")＝"&{_N("MIN(g_cap,rf_us)", "0.00%")}&"，其他不變；基準為人民幣利率 "&{_N("rf", "0.00%")}&"＋固定匯率）時加權目標價 "&{_N(_s("usd", "C"))}&"（"&{_P(_s("usd", "D"))}&"）。"'); _r += 1
_r += 1
RD.cell(_r, 1, "命題回覆（HTML 用；依本模型計算回答開頭三個命題）").font = BOLD; _r += 1
RD.cell(_r, 1, f'="份額撐不撐得住？答：影響大，且基準已含份額下滑（假設）。基準份額相對值（相對 CY2026）為 "&{_in("E", "rel_27")}&"／"&{_in("E", "rel_28")}&"／"&{_in("E", "rel_29")}&"（CY2027／28／29，Assumed），情境 A 的可插拔有效份額由 CY2026 的 "&{_N(f"Units!C{_u_sh}", "0.0%")}&" 降到 CY2028 的 "&{_N(f"Units!E{_u_sh}", "0.0%")}&"。以情境 A 為基準，份額相對值降為 "&{_in("D", "rel_27")}&"／"&{_in("D", "rel_28")}&"／"&{_in("D", "rel_29")}&" 的測試案例 FY2028 EPS 變動 "&{_P(_s("sh", "L"))}&"；美國限制案例（份額再乘 "&{_in("E", "usC_27")}&"／"&{_in("E", "usC_28")}&"／"&{_in("E", "usC_29")}&"，Assumed）變動 "&{_P(_s("us", "L"))}&"；份額持平（"&{_in("F", "rel_27")}&"）時 "&{_P(_s("shh", "L"))}&"。這些是測試案例，不是門檻。"'); _r += 1
RD.cell(_r, 1, f'="單價與毛利率的影響多大？答：兩者相近。單價係數降為 "&{_in("D", "pxr_27")}&"／"&{_in("D", "pxr_28")}&"／"&{_in("D", "pxr_29")}&"（基準 1，Assumed）時 FY2028 EPS 變動 "&{_P(_s("px", "L"))}&"；毛利率由基準 "&{_in("E", "gm_27", "0%")}&"／"&{_in("E", "gm_28", "0%")}&"／"&{_in("E", "gm_29", "0%")}&"（Assumed）降到 "&{_in("D", "gm_27", "0%")}&"／"&{_in("D", "gm_28", "0%")}&"／"&{_in("D", "gm_29", "0%")}&" 時變動 "&{_P(_s("gm", "L"))}&"（皆以情境 A 為基準）。"'); _r += 1
RD.cell(_r, 1, f'="現價隱含什麼、每股值多少？答：現價是本模型 FY2028 EPS 的 "&{_N(_v("pe28"), "0.0")}&"／"&{_N(_v("pe28", "C"), "0.0")}&"／"&{_N(_v("pe28", "D"), "0.0")}&" 倍（情境 A／B／C）。若市場給 "&{_N(_q(2, "A"), "0")}&" 倍，隱含 FY2028 EPS "&{_N(_q(2, "B"))}&"，比情境 A 的 "&{_N(_q(2, "C"))}&" 低 "&{_N(f"-{_q(2, 'D')}", "0%")}&"、比情境 C 的 "&{_N(_q(2, "E"))}&" 高 "&{_N(_q(2, "F"), "0%")}&"；用十年 P/E 25 分位（見頂倍數 "&{_N(_q(4, "A"), "0.0")}&" 倍）評價，現價只需要 FY2028 EPS "&{_N(_q(4, "B"))}&"。依本模型每股約 "&{_N(_v("tp"))}&" 元（加權目標價；標準版 DCF "&{_N(_v("dcf"))}&"、Comparable 經相對倍數調整後 "&{_N(_v("compadj"))}&" 各半），相對現價 "&{_P(_v("up"))}&"，投資建議"&{_v("rec")}&"；只看 DCF 則相對現價 "&{_P(_v("dcf") + "/px-1")}&"。"'); _r += 1
_r += 1
RD.cell(_r, 1, "本版要點與版本沿革（HTML 附錄用）").font = BOLD; _r += 1
RD.cell(_r, 1, "v0.4.4：現價與同業報價改 2026-11-05 收盤；情境名稱改回樂觀／基準／保守"); _r += 1   # px1105（2026-11-06）
RD.cell(_r, 1, f'="v0.4.3（2026-11-06）：第三輪修正（合併前）。(1) 現價與 Comparable 同業報價統一為 2026-11-04 收盤（Yahoo Finance 日線收盤）：現價 553.00（10-30）→ "&TEXT(px,"0.00")&"；原同業報價日期不一（天孚 09-30、光迅 08-18、華工 08-07），改為同業前瞻 P/E＝頁面前瞻 P/E × 11-04 收盤 ÷ 頁面價格（共識 EPS 不變），中位數 45.08 → "&TEXT({_v("med")},"0.00")&"，Comparable（相對倍數調整後）1,674.46 → "&TEXT({_v("compadj")},"#,##0.00")&"。(2) Stub 期 FCFF 改用 4Q26（Q 頁 4Q26 假設）＝"&TEXT(Val!C{SDCF["stub"]},"0.00")&"（原 FY2027 全年 × stub_frac 5.34）。(3) DCF 的 EBIT＝稅前利益 − 非營業損益（投資收益＋公允價值變動 − 財務費用，FY2025 年報占營收 "&TEXT(fc_nonop,"0.00%")&"），避免與淨現金重複；EPS 不變。(4) README 頁舊「重點觀察」刪除；情境驅動收斂法列名改中性、百分比格式；情境名稱統一 A（順利）／B（平平）／C（不如預期）；Val「上檔空間級距」註明六級只供分組；g 受人民幣 rf 上限，Sens 列名改「永續成長率 g −1pt／上限 rf」；HTML DCF 彙總主表直接顯示 stub 兩列，橫幅標明人民幣。DCF 目標價 487.44 → "&TEXT(Val!B{SDCF["dcf"]},"0.00")&"、加權目標價 1,080.95 → "&TEXT(Val!B{TPT["tpw"]},"#,##0.00")&"（上檔 "&TEXT({_v("up")},"+0.0%;-0.0%")&"，"&{_v("rec")}&"；原 +95.5%，強力買進）。"'); _r += 1
RD.cell(_r, 1, 'v0.4.2（2026-11-05）：換用共用模組 tools/fcff_dcf.py v2（工作單第二輪修正，Andy 2026-11-05 23:16 定案）。(1) 資產負債表更新到 2026-09-30（第三季報）：淨現金與投資 52.01（RMB B；含長期股權投資 3.00、扣少數股東權益 4.95），以 stub 期滾到評價日 2026-12-31＝＋stub FCFF（各情境 FY2027 FCFF × stub_frac 0.252 年；情境 B 5.34）− 已宣告未付股利 1.033＝56.32；股數改為股本扣庫存股 1.1723 十億股。(2) β 敏感度改 β_u ± 0.3 各自重新加槓桿。(3) 新增 Sens「美元口徑折現」：加權目標價 1,038.49（-3.9%）。DCF 目標價 490.14 → 487.44、加權目標價 1,082.30 → 1,080.95（上檔 +95.5%，強力買進）。PL、Comparable、情境權重不變；本模型沒有逐年資本支出列，資本支出、折舊維持占營收比例。'); _r += 1   # 上一版原文（定值）
RD.cell(_r, 1, '="v0.4.1（2026-11-05）：β 改用自算產業 β（Andy 2026-11-05 22:55）：CN 光通訊同業 6 家（300308、300502、300394、002281、000988、603083）無槓桿 β 中位數 "&TEXT(beta_u_med,"0.00")&"（Yahoo Finance 月報酬 2021-11～2026-10 對上證綜指迴歸，Hamada 去槓桿、現金修正），Blume 調整後 "&TEXT(beta_u,"0.000")&"，依市值 D/E 重新加槓桿 β＝"&TEXT(beta,"0.000")&"，WACC "&TEXT(wacc,"0.00%")&"；取代 Damodaran Global Telecom. Equipment 1.30。β 低／高案例改為中位數 × 0.8 再 Blume／中位數未調整。評價日維持 2026-12-31。其他輸入不變。"'); _r += 1
RD.cell(_r, 1, "v0.4（2026-11-05）：(1) DCF 改為標準版（Andy 2026-11-05 20:42、20:45；docs/plan/個股DCF標準規格.md v1.0）：無槓桿自由現金流 FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加（EBIT＝稅前利益），以 WACC 折現（ke＝rf＋β ×（ERP＋CRP），rf＝人民幣 10 年期國債 1.61%、β＝Damodaran Global Telecom. Equipment 現金修正無槓桿 β 1.30 依市值 D/E 重新加槓桿、ERP 5%、中國 CRP 0.91%），終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g），g＝MIN(3%, rf)＝1.61%、RONIC＝WACC；EV 加淨現金（含 2026-07 H 股募資）減少數股權 ÷ 股數，以 ke 推到 12 個月後並扣除期間股利。新增 DCF 頁（共用模組 tools/fcff_dcf.py），Val 0.1 節改為 WACC 與 DCF 彙總，Sens 目標價參數改為十個標準案例；刪除 tp_r、tp_roe。(2) HTML 改用個股 HTML 版面規格 v1.0（README 頁新增展示層、命題回覆與本段；html.json 改由 gen_html_json.py 產生）。PL、Comparable、情境權重不變。"); _r += 1
RD.cell(_r, 1, f"=A{_lr(RD, 'v0.3（2026-11-02）')}"); _r += 1
SO.cell(SO.max_row + 1, 1, "[Analogy] v0.4 標準版 DCF（v0.4.1 起 β 不再用 Damodaran 表，僅 CRP 沿用）：Damodaran Betas by Sector（Global、US，2026 年 1 月）Telecom. Equipment 現金修正無槓桿 β 1.30（Global）、0.89（US）；Country Risk Premium（2026-01）China 0.91%"); SO.cell(SO.max_row, 2, "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/BetasGlobal.html；https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/ctryprem.html")
SO.cell(SO.max_row + 1, 1, "[Interested-party] v0.4 標準版 DCF：資料商整理的合併財報（2026-06-30 資產負債、FY2023–FY2025 折舊、資本支出、營運資金科目）；H 股募資淨額（工商時報）；人民幣 10 年期國債 1.61%（Trading Economics）"); SO.cell(SO.max_row, 2, "https://stockanalysis.com/quote/she/300308/financials/；https://www.ctee.com.tw/news/20260731700171-430806；https://tradingeconomics.com/china/government-bond-yield")
SO.cell(SO.max_row + 1, 1, "[Derived] v0.4.1 自算產業 β：CN 光通訊同業 6 家（300308、300502、300394、002281、000988、603083）Yahoo Finance 含股利調整月收盤價 2021-11～2026-10，對上證綜指 000001.SS 迴歸；Hamada 去槓桿（稅率 25%）、現金修正，中位數 2.69；Blume 調整 0.67β＋0.33＝2.132（Andy 2026-11-05 22:55）"); SO.cell(SO.max_row, 2, "https://finance.yahoo.com（chart API 月資料；2026-11-05 讀取）")
SO.cell(SO.max_row + 1, 1, "[Verified] v0.4.2 資產負債表（2026-09-30）：中際旭創 2026 年第三季度報告（公告編號 2026-101）貨幣資金、交易性金融資產、借款、租賃負債、長期股權投資、少數股東權益、股本、庫存股、應付股利；新浪財經資產負債表同值"); SO.cell(SO.max_row, 2, "https://static.cninfo.com.cn/finalpage/2026-10-30/1225643953.PDF；https://vip.stock.finance.sina.com.cn/corp/go.php/vFD_BalanceSheet/stockid/300308/ctrl/part/displaytype/4.phtml")
SO.cell(SO.max_row + 1, 1, "[Verified] v0.4.2 美國 10 年期公債殖利率 5.00%（2026-10-23；只用於 Sens「美元口徑折現」）"); SO.cell(SO.max_row, 2, "https://home.treasury.gov/resource-center/data-chart-center/interest-rates/TextView?type=daily_treasury_yield_curve&field_tdr_date_value_month=202610；https://fred.stlouisfed.org/series/DGS10")
from openpyxl.styles import Alignment as _AL
# ---------------- 第三輪修正後處理（本資料夾 r3_post.py：只改標籤、格式與 README 舊文） ----------------
import r3_post  # noqa: E402
print(r3_post.apply(wb, stub_note='="資產負債表日 "&bs_date&"；stub 期＝4Q26（Q 頁 4Q26 假設 FCFF；stub_frac "&TEXT(stub_frac,"0.000")&" 年只用於營運資金增量）"',
                    stub_src="stub FCFF＝4Q26 FCFF（Q 頁 4Q26 假設；v0.4.3 起），不用 FY2027 全年 × 本值；本值只用於 FY2026 營運資金增量的期間比例",
                    stub_lab="stub FCFF＝4Q26（Q 頁 4Q26 假設）", g_capped=True,
                    readme_repl=[("（2026-10-30）", "（2026-11-20）")]))
# px1105（2026-11-06）：情境名稱改回樂觀／基準／保守、舊版沿革列固定文字（本資料夾 px1105_post.py）
import px1105_post  # noqa: E402
print(px1105_post.apply(wb))
# 三層協調 C4（規則 v1.4；tools/coord/）：對帳中年份並列兩讀數目標價（Coord 頁；快照 innolight/coord_alt.json）
sys.path.insert(0, os.path.join(ROOT, "tools", "coord"))
import coord as COORD  # noqa: E402
_CR = COORD.add_sheet(wb, os.path.dirname(os.path.abspath(__file__)), SIL)
if _CR and not OVR:
    # v0.4.5（2026-11-15）：個股 HTML 版面規格 v1.3、三層協調（讀取層級、C0 實績）、兩讀數（innolight/v045_post.py；只新增頁與列，既有數值格不變）
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import v045_post  # noqa: E402
    print(v045_post.apply(wb, os.path.dirname(os.path.abspath(__file__)), SIL, _CR))
    COORD.stamp(wb, "v0.4.4", "v0.4.5", "2026-11-15")
# v0.4.6（2026-11-16）：現價與同業報價改 2026-11-13 收盤（工作單 px1113）——README A1 版號與本版說明
_a1 = wb["README"]["A1"].value; _h, _t = _a1.split("；", 1)
import re as _re
assert _re.search(r"v0\.4\.[456]", _h)
wb["README"]["A1"] = _re.sub(r"v0\.4\.[456]", "v0.4.7", _h, count=1) + "；v0.4.7（2026-11-21）：現價與同業報價改 2026-11-20 收盤（工作單 px1120；只換價格，共識 EPS 與模型假設不變）；" + _t
# v0.4.8（2026-12-07，Gemini G-A01 第 10 批）：版本文字（tools/ver_note.py）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools")); import ver_note as _vn
print(_vn.apply(wb, prev='v0.4.7', ver='v0.4.8', built="2026-12-07", note='依 2026 年第三季度報告原文更正淨現金橋（Gemini G-A01 第 10 批 innolight-02）——非營業投資補其他非流動金融資產 1.084（戰略性股權投資）、長期應付款 5.063（子公司增資回購義務）以類債自現金扣除、現金排除受限資金 0.043；12 個月內股利改最近一次已發放年度（FY2025 每 10 股派 10 元 × 1,111,118,334 股 ÷ 評價用股數，原以發放率推估）；In 頁 Z 節上游版號與 Val 說明舊倍數文字改正', short='第三季報原文更正淨現金橋與股利（Gemini G-A01 第 10 批）'))
# v0.5（2026-12-24）：估值方法對照（Val 0.9）與版本文字
if _CR and not OVR:
    import v05_post  # noqa: E402
    print(v05_post.apply(wb, "中際旭創"))
print(_vn.apply(wb, prev="v0.4.8", ver="v0.5", built="2026-12-24", note="(1) 五家同業的前瞻本益比改為最新收盤 ÷ 未來 12 個月共識 EPS（多數為三季報後的共識；前版沿用 8–10 月的倍數換價，多半以 2026 年 EPS 為底）；(2) 更正 fc_nonop 正負號：2026 年前三季非營業淨損失已含在 FY2026 費用率裡，DCF 要加回，前版反而再扣 0.55%；(3) 美國 FCC 限制以份額係數放進保守情境（usC_27／28／29；樂觀、基準為 1）；(4) 上半年毛利率改全公司口徑、股數改扣庫存股；(5) Val 頁末加 0.9 節：只看 DCF、只看同業、近兩年係數、同業取捨不同時各是什麼評等；(6) 同業比較的 EPS 改由目標時點（股價日＋12 個月）起算未來 12 個月，天數由股價日自動算（Val 第 36 列），同業只留光通訊占營收一半以上的三家（華工、劍橋改為對照）；(7) 4Q26 營收季增改用最近兩季平均季增，中際旭創、新易盛同一規則；(8) 保守情境 2029 年顆數係數 0.60 → 0.51（讀上游）；現行目標價與評等見 Val 頁", short="同業倍數改最新收盤 ÷ 未來 12 個月共識 EPS；更正非營業損益正負號；美國限制進保守情境"))
import os as _o; sys.path.insert(0, _o.path.join(_o.path.dirname(_o.path.dirname(_o.path.abspath(__file__))), "tools", "weekly_px")); import hook as _wpx; _wpx.apply(wb, "innolight")  # 每週換價（tools/weekly_px/README.md）
wb.save(sys.argv[1])
if os.environ.get("INNOLIGHT_ROWMAP"):   # 除錯用：輸出列號對照（供撰寫 html.json）；CI 不設此變數
    import json
    json.dump({"PB": PB, "SUMR": {f"{k[0]}|{k[1]}": v for k, v in SUMR.items()}, "UR": UR, "CHK": CHK_ROW, "SENSN": SENS_N, "IMP": IMP, "VAL": VAL, "IMPL": {str(k): v for k, v in IMPL.items()}, "SB": SB},
              open(os.environ["INNOLIGHT_ROWMAP"], "w"), ensure_ascii=False, indent=1)
